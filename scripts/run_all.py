"""One local entry: fresh rates -> Premier sync -> four validated workbooks."""
import argparse,contextlib,json,os,re,socket,subprocess,sys,urllib.request
from datetime import datetime,timezone,timedelta
from pathlib import Path
from urllib.parse import urlsplit
from market_rates.common import load,save
from market_rates.table_validation import sha
from scripts.run_board_workflow import runtimes
from market_rates.task_recovery import Journal,stage as recovered_stage,execute

ROOT=Path(__file__).resolve().parents[1]
FX_BANKS=['BEA','BOC','CIMB','CITI','DBS','HSBC','ICBC','RHB','SBI','SCB']

def ensure_project_python():
    """Use the same installed environment for CLI and double-click runs."""
    python=ROOT/'.venv/Scripts/python.exe'
    if not python.is_file():
        raise RuntimeError('项目 Python 环境不存在；请先运行“首次安装.cmd”。')
    if Path(sys.executable).resolve()!=python.resolve():
        raise SystemExit(subprocess.run([str(python),'-m','scripts.run_all',*sys.argv[1:]],cwd=ROOT).returncode)

def paired_rainbow(report,rainbow=None,configured=None):
    """A formatted report needs the full rainbow workbook of the same batch."""
    report=Path(report).resolve()
    match=re.fullmatch(r'(\d{8})_(?:全量|格式对齐)_调研\.xlsx',report.name)
    full=report.with_name(match[1]+'_全量_彩虹表.xlsx') if match else None
    if not rainbow and not (full and full.is_file()) and not configured:
        raise ValueError('未找到与调研表同批次的全量彩虹表。')
    chosen=Path(rainbow).resolve() if rainbow else full if full and full.is_file() else Path(configured).resolve()
    if chosen.name.endswith('_格式对齐_彩虹表.xlsx'):
        if not full or not full.is_file():
            raise ValueError('格式对齐彩虹表不是完整输入；请提供同批次的全量彩虹表。')
        chosen=full
    other=re.match(r'(\d{8})_',chosen.name)
    if match and other and other[1]!=match[1]:raise ValueError('调研表和彩虹表日期不一致。')
    return str(chosen)

def _model_version(url):
    request=urllib.request.Request(url.rstrip('/')+'/api/version')
    opener=urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(request,timeout=1) as response:return json.load(response).get('version')
    except (OSError,ValueError):return None

def _port_available(port):
    with socket.socket(socket.AF_INET,socket.SOCK_STREAM) as probe:
        try:
            probe.bind(('127.0.0.1',port))
            return True
        except OSError:return False

def select_model_url(preferred=None):
    """Keep this run on one local endpoint without displacing another service."""
    from market_rates.ollama_adapter import settings
    configured=settings(load(ROOT/'config/project.local.json'))['base_url']
    url=preferred or configured
    runtime=ROOT/'config/ollama.runtime.local.json'
    expected=load(runtime).get('version') if runtime.exists() else None
    port=urlsplit(url).port or 80
    version=_model_version(url)
    if (version and (not expected or version==expected)) or (version is None and _port_available(port)):return url
    for port in range(11437,11500):
        if _port_available(port):
            fallback=f'http://127.0.0.1:{port}'
            print(f'本机端口 {urlsplit(url).port or 80} 已被其他服务占用；本次改用 {fallback}，不会关闭其他程序。',flush=True)
            return fallback
    raise RuntimeError('本机模型端口均被占用，请关闭冲突服务后重试。')

def start_model(work,env=None):
    """Start the configured local service before checking it, including on resume."""
    work=Path(work);work.mkdir(parents=True,exist_ok=True)
    env=dict(os.environ) if env is None else dict(env)
    env={k:v for k,v in env.items() if k.casefold()!='psmodulepath'}
    log_path=work/'00模型启动.log'
    # A persistent server must never inherit a PIPE that we wait to reach EOF.
    with log_path.open('a',encoding='utf8') as log:
        result=subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',str(ROOT/'scripts/start_local_model.ps1')],
                              cwd=ROOT,env=env,stdout=log,stderr=subprocess.STDOUT,timeout=90)
    if result.returncode:raise RuntimeError('本机模型启动失败，详情：'+str(log_path))

@contextlib.contextmanager
def project_lock():
    import msvcrt
    path=ROOT/'data/unified-run.lock';path.parent.mkdir(exist_ok=True)
    with path.open('a+b') as f:
        f.seek(0);f.write(b'1');f.flush();f.seek(0)
        try:msvcrt.locking(f.fileno(),msvcrt.LK_NBLCK,1)
        except OSError:raise RuntimeError('已有全量任务正在运行，请使用已有窗口查看进度。')
        try:yield
        finally:f.seek(0);msvcrt.locking(f.fileno(),msvcrt.LK_UNLCK,1)

def preflight(*, inputs=None, model_probe=False, links=None):
    from market_rates.model_adapter import provider
    from market_rates.ollama_adapter import settings
    cfg=load(ROOT/'config/project.local.json')
    try:provider(cfg);settings(cfg)
    except ValueError as exc:raise ValueError('只允许本机Ollama：'+str(exc)) from exc
    from scripts.check_environment import check
    result=check(inputs=inputs,model_probe=model_probe,links=links)
    return result

def save_preflight(path, **kwargs):
    result=preflight(**kwargs)
    save(path,result)
    for check in result['checks']:
        details=check.get('details')
        if isinstance(details,dict):
            for warning in details.get('warnings',[]):
                print('底稿提示：'+warning,flush=True)
    if not result['passed']:
        failures=[c['name']+'：'+c.get('error','') for c in result['checks'] if not c['passed']]
        raise ValueError('运行环境检查未通过：'+'；'.join(failures)+'\n检查记录：'+str(path))
    return result

def open_run_result(state, *, no_open):
    if no_open:
        return
    output=Path(state['output'])
    audit=output/'业务完整性检查.html'
    target=audit if state.get('business_status')=='completed_with_issues' and audit.is_file() else state.get('formatted_report',state['report'])
    try:
        os.startfile(target)
    except OSError as exc:
        print('文件已生成，自动打开失败。请从输出目录打开：'+str(exc),file=sys.stderr)

def seeds():
    """Read this project's existing outputs when present; first run starts empty."""
    result={}
    for name in ('workflow','board-pilot','fx-promo'):
        path=ROOT/'outputs'/('latest-'+name+'.json')
        if not path.exists():continue
        pointer=load(path)
        if name=='workflow':
            result['sgd_output']=pointer['output']
            result['sgd_source']=load(Path(pointer['output'])/'table-validation-plan.json')['source_run']
        elif name=='board-pilot':result.update(board_source=pointer['source_run'],board_output=pointer['output'])
        else:result.update(fx_source=pointer['source_run'],final_output=pointer['output'])
    return result

def resume_strategy(state,today=None):
    """Choose a safe entry path without mutating the saved historical run."""
    if state.get('status')=='complete':
        if state.get('mode')=='live' and not state.get('results',{}).get('delivery'):
            return 'fresh_live','旧版任务未包含 Premier 同步和四份交付，将保留旧任务并按当前输入设置新建完整实时采集。'
        return 'complete',''
    if state.get('mode')=='live':
        zone=timezone(timedelta(hours=8))
        today=today or datetime.now(zone).date()
        try:
            started=datetime.fromisoformat(state.get('started_at',''))
            started_day=(started.astimezone(zone) if started.tzinfo else started).date()
        except (TypeError,ValueError):
            started_day=None
        if started_day!=today:
            return 'fresh_live','原任务并非今天启动；为避免混合采集日期，将保留旧进度并按当前输入设置新建当日完整实时采集。'
    # Rebuild uses frozen historical evidence, even when the task is old.
    return 'resume',''


def run(args):
    os.chdir(ROOT)
    from market_rates.runtime import ensure_configuration
    ensure_configuration()
    with project_lock():
        if args.check:
            check_path=ROOT/'data/standalone-check.json'
            try:
                os.environ['RATE_OLLAMA_URL']=select_model_url()
                start_model(ROOT/'data')
            except Exception as exc:
                save(check_path,dict(passed=False,checks=[dict(name='本机模型启动',passed=False,error=str(exc))]))
                raise
            save_preflight(check_path,model_probe=True)
            print('本机依赖检查通过：浏览器、Excel、Python和本机模型结构化回答均可用。')
            return
        if args.resume:
            work=Path(args.resume).resolve();state=load(work/'workflow.json')
            if state['project']!=str(ROOT):raise ValueError('不是本项目的工作流')
            args.mode=state['mode']
            action,message=resume_strategy(state)
            if action=='complete':
                if state.get('results',{}).get('delivery'):
                    from market_rates.delivery import verify_delivery
                    verify_delivery(state['output'])
                    from market_rates.delivery_records import package_records
                    package_records(work,state=state)
                print('任务已经完成：'+state['output'])
                open_run_result(state,no_open=args.no_open)
                return
            if action=='fresh_live':
                print(message+'\n旧任务：'+str(work),flush=True)
                # Fall through to the existing fresh path under the same lock.
                # Never edit the old manifest or recursively acquire its lock.
                args.resume=None;args.mode='live'
                if state.get('explicit_input') and not args.report:
                    args.report=state['input_selection']['report']
                    args.rainbow=state['input_selection']['rainbow']
        if not args.resume:
            work=ROOT/'runs'/('all-'+datetime.now().strftime('%Y%m%d-%H%M%S-%f'));work.mkdir()
            selected=seeds() if args.mode=='rebuild' else {}
            if getattr(args,'sgd_source',None):
                if args.mode!='rebuild':raise ValueError('指定新元来源仅用于有证据的重建')
                source=Path(args.sgd_source).resolve()
                if not (source/'run.json').is_file() or not (source/'benchmark.json').is_file():
                    raise ValueError('指定的新元来源缺少采集记录或来源核验')
                selected['sgd_source']=str(source)
            from market_rates.input_workbooks import configuration,resolve_inputs,prepare_selected_inputs
            inputs=configuration()
            if getattr(args,'report',None):inputs=dict(mode='selected',report=str(Path(args.report).resolve()),rainbow=paired_rainbow(args.report,args.rainbow,inputs['rainbow']))
            inputs=resolve_inputs(inputs)
            selected['final_output']=prepare_selected_inputs(work,inputs)
            if args.mode=='rebuild' and any(not selected.get(k) for k in ('sgd_source','board_source','fx_source')):
                raise ValueError('本项目尚无完整采集记录，不能重建；请先运行实时采集。')
            state=dict(project=str(ROOT),mode=args.mode,status='running',completed=[],seeds=selected,input_selection=inputs,
                       explicit_input=bool(args.report),results={},started_at=datetime.now(timezone(timedelta(hours=8))).isoformat())
        state.update(status='running',stage='准备任务配置')
        manifest=work/'workflow.json';save(manifest,state)
        save(ROOT/'outputs/latest-all-run.json',dict(workflow=str(work),status=state['status']))
        import shutil
        link_snapshot=work/'bank-links.xlsx'
        journal=Journal(work)
        seed=state['seeds'];results=state['results']
        def command(key,module,*argv):
            cmd=[sys.executable,'-X','utf8','-m',module,*map(str,argv)]
            print('\n'+key,flush=True)
            execute(cmd,cwd=ROOT,env=env,log_path=work/(key+'.log'))
        def stage(key,fn):
            return recovered_stage(journal,state,manifest,key,fn,recover_model=lambda:start_model(work,env))
        try:
            from market_rates.delivery import prepare_templates
            from market_rates.runtime import bank_links
            state['format_templates']=prepare_templates(work)
            model_url=select_model_url(state.get('model_url'))
            os.environ['RATE_OLLAMA_URL']=model_url
            state['model_url']=model_url
            if not link_snapshot.exists():
                if state.get('link_snapshot_sha256'):
                    raise ValueError('本次任务的链接表快照已丢失，请恢复原快照或启动新任务。')
                pending=link_snapshot.with_suffix('.tmp')
                source_links=bank_links()
                if not source_links.is_file():
                    raise FileNotFoundError('银行链接表不存在：'+str(source_links))
                shutil.copy2(source_links,pending)
                pending.replace(link_snapshot)
            if state.get('link_snapshot_sha256') and sha(link_snapshot)!=state['link_snapshot_sha256']:
                raise ValueError('任务链接表快照被修改')
            state['link_snapshot_sha256']=sha(link_snapshot);save(manifest,state)
            env=dict(os.environ,PYTHONUTF8='1',OLLAMA_NO_CLOUD='1',PSModulePath='',RATE_RECOVERY_LOG=str(work/'network-recovery.jsonl'),
                     RATE_TASK_DB=str(work/'tasks.sqlite3'),RATE_BANK_LINKS=str(link_snapshot))
            input_plan=load(Path(seed['final_output'])/'table-validation-plan.json')
            inputs={kind:input_plan[kind+'_output'] for kind in ('report','rainbow')}
            for kind,original in input_plan.get('original_inputs',{}).items():
                snapshot=Path(inputs[kind])
                if not snapshot.is_file() or sha(snapshot)!=original['sha256']:
                    raise ValueError(f'底稿快照缺失或已修改：{snapshot}。请恢复原快照或启动新任务。')
            original_inputs=input_plan.get('original_inputs',{})
            print('\n本次调研输入：'+original_inputs.get('report',{}).get('path',inputs['report']),flush=True)
            print('本次彩虹表输入：'+original_inputs.get('rainbow',{}).get('path',inputs['rainbow']),flush=True)
            print('本次输入快照：'+str(Path(seed['final_output'])),flush=True)
            start_model(work,env)
            def check_run_inputs():
                save_preflight(work/'preflight.json',inputs=inputs,links=link_snapshot,model_probe=args.mode=='live')
            stage('本机依赖检查',check_run_inputs)
            def sgd():
                folder=work/'sgd';receipt=work/'sgd-result.json'
                argv=['--mode',args.mode,'--no-open','--receipt',receipt]
                if (folder/'workflow.json').exists():argv+=['--resume',folder]
                else:
                    argv+=['--work-dir',folder,'--template-output',seed['final_output'],'--template-current']
                    if args.mode=='rebuild':argv+=['--source-run',seed['sgd_source']]
                command('01新元促销','scripts.run_market_workflow',*argv)
                results['sgd']=load(receipt)
            stage('新元促销',sgd)
            def board():
                if args.mode=='rebuild':
                    argv=['--resume',results['board_attempt']] if results.get('board_attempt') else ['--run',seed['board_source'],'--base-output',results['sgd']['output']]
                    try:command('02全部挂牌','scripts.run_board_wide',*argv,'--no-open')
                    except Exception:
                        error=ROOT/'data/board-wide-last-error.json'
                        if error.exists():
                            failed=load(error);attempt=load(Path(failed['output'])/'table-validation-plan.json')
                            if Path(failed['source_run']).resolve()==Path(seed['board_source']).resolve() and Path(attempt.get('base_output','')).resolve()==Path(results['sgd']['output']).resolve():results['board_attempt']=failed['output']
                        raise
                    result=load(ROOT/'outputs/latest-board-pilot.json')
                    results.pop('board_attempt',None)
                else:
                    folder=work/'board';argv=['--no-open']
                    argv+=['--resume',folder] if (folder/'workflow.json').exists() else ['--work-dir',folder,'--base-output',results['sgd']['output']]
                    command('02全部挂牌','scripts.run_board_bulk',*argv);result=load(folder/'workflow.json')
                results['board']={k:result[k] for k in ['output','source_run']}
            stage('全部挂牌',board)
            def capture_fx():
                root=work/'fx-capture'
                for bank in FX_BANKS:
                    folder=root/bank
                    stage('外币采集-'+bank,lambda bank=bank:command('03外币采集-'+bank,'scripts.capture_fx_promo','--out',root,'--banks',bank))
                    stage('外币核验-'+bank,lambda bank=bank,folder=folder:command('03外币核验-'+bank,'scripts.verify_fx_wave','--run',folder))
                combined=work/'fx-combined'
                if combined.exists():
                    combined.rename(work/('fx-combined-attempt-'+datetime.now().strftime('%H%M%S%f')))
                command('03外币汇总','scripts.prepare_fx_run','--waves',*[root/b for b in FX_BANKS],'--out',combined,'--board',results['board']['source_run'])
                results['fx_source']=str(combined)
            if args.mode=='live':stage('外币促销采集',capture_fx)
            else:results['fx_source']=seed['fx_source']
            def business_check():
                from market_rates.business_completeness import write_audit
                inputs=load(Path(seed['final_output'])/'table-validation-plan.json')
                results['business']=write_audit(work,dict(sgd=results['sgd']['source_run'],board=results['board']['source_run'],fx=results['fx_source']),inputs['report_output'],expected_fx=FX_BANKS,
                    plans=[results['sgd']['output'],results['board']['output']]+([results['fx']['output']] if results.get('fx') else []))
            stage('来源业务完整性核验',business_check)
            def fx():
                command('04外币促销插表','scripts.run_fx_promo','--run',results['fx_source'],'--base-output',results['board']['output'],'--no-open')
                results['fx']=load(ROOT/'outputs/latest-fx-promo.json')
            stage('外币促销插表',fx)
            stage('交付业务完整性核验',business_check)
            p=load(Path(results['fx']['output'])/'table-validation-plan.json')
            def premier():
                from market_rates.premier_sync import sync_premier
                results['premier']=sync_premier(p['report_output'],results['sgd']['source_run'],results['fx_source'],audit_path=work/'premier-sync.json')
            stage('Premier促销同步',premier)
            from market_rates.sgd_comparison import check_saved
            stage('新元增幅检查',lambda:save(work/'sgd-comparison.json',check_saved(p['report_output'])))
            def delivery():
                from market_rates.delivery import publish_four
                results['delivery']=publish_four(p['report_output'],p['rainbow_output'],state['format_templates'],
                    ROOT/'outputs'/work.name,project_root=ROOT,started_at=state['started_at'])
            stage('格式对齐与四份输出',delivery)
            from market_rates.delivery import verify_delivery
            verify_delivery(ROOT/'outputs'/work.name)
            for name in ['business-completeness.json','rates-ledger.json','业务完整性检查.html']:
                shutil.copy2(work/name,ROOT/'outputs'/work.name/name)
            source_dates={key:load(Path(results[key]['source_run'])/'run.json')['as_of'] for key in ['sgd','board']}
            source_dates['fx']=load(Path(results['fx_source'])/'run.json')['as_of']
            files=results['delivery']['files']
            state.update(status='complete',finished_at=datetime.now().isoformat(),output=str(ROOT/'outputs'/work.name),source_dates=source_dates,
                         report=files['raw_report'],rainbow=files['raw_rainbow'],
                         formatted_report=files['formatted_report'],formatted_rainbow=files['formatted_rainbow'],
                         output_hashes=results['delivery']['hashes'])
            state.pop('error',None)
            state['business_status']=results['business']['status']
            if state['business_status']!='complete':print('运行完成，但仍有来源缺项或待核条件，请查看“业务完整性检查.html”。',flush=True)
            from market_rates.repair_feedback import write_summary
            from market_rates.delivery_records import package_records
            write_summary(work)
            save(work/'task-recovery-summary.json',journal.summary())
            record_package=package_records(work,state=state)
            save(manifest,state);save(ROOT/'outputs/latest-all.json',dict(workflow=str(work),output=state['output'],mode=args.mode,source_dates=source_dates))
            save(ROOT/'outputs/latest-all-run.json',dict(workflow=str(work),status='complete',business_status=state['business_status'],
                                                         output=state['output']))
            print('\n全量采集、Premier同步和格式对齐完成，四份Excel：'+state['output'],flush=True)
            for path in files.values():print(path,flush=True)
            print('运行记录：'+record_package['index'],flush=True)
            print('各部分资料日期：'+json.dumps(source_dates,ensure_ascii=False)+'；重建不会伪装成重新采集。',flush=True)
            open_run_result(state,no_open=args.no_open)
        except Exception as exc:
            state.update(status='failed',error=str(exc));save(manifest,state)
            save(ROOT/'outputs/latest-all-run.json',dict(workflow=str(work),status='failed'))
            print('任务已保存进度。双击“继续上次全量任务.cmd”重试失败步骤；已完成结果不需重跑。',file=sys.stderr)
            raise
        finally:
            save(work/'task-recovery-summary.json',journal.summary())
            try:
                from market_rates.repair_feedback import write_summary
                print('识别修复汇总：'+str(write_summary(work)),flush=True)
            except Exception as feedback_error:
                print('识别汇总未生成；原始银行日志仍保留：'+str(feedback_error),file=sys.stderr)

if __name__=='__main__':
    ensure_project_python()
    p=argparse.ArgumentParser();p.add_argument('--mode',choices=['live','rebuild'],default='live');p.add_argument('--resume');p.add_argument('--report');p.add_argument('--rainbow');p.add_argument('--sgd-source');p.add_argument('--check',action='store_true');p.add_argument('--no-open',action='store_true');run(p.parse_args())

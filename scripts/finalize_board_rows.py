"""Apply the user's compact board layout after native board validation."""
import argparse,subprocess,shutil,uuid,os
from datetime import datetime
from pathlib import Path
from market_rates.common import load,save
from market_rates.board_cleanup import plan
from market_rates.workbook_namespace_repair import repair_generated_workbook
from scripts.check_board_cleanup import check

def finalize(out):
    out=Path(out).resolve();base=load(out/'table-validation-plan.json')
    if base.get('cleanup_plan') and base.get('pre_cleanup_report'):
        repair_generated_workbook(base['pre_cleanup_report'],base['report_output'])
        result=check(base['cleanup_plan'],base['report_output'])
        html=out/'table-validation.html'
        if html.exists():html.write_text(html.read_text(encoding='utf8').replace(Path(base['pre_cleanup_report']).name,Path(base['report_output']).name),encoding='utf8')
        return result
    cleanup_dir=out/'row-cleanup';cleanup_dir.mkdir(exist_ok=True)
    p=plan(base['report_output'],cleanup_dir)
    target=out/(Path(base['report_output']).stem+'_合并金额行.xlsx')
    # A saved cleanup copy can survive an interrupted Excel shutdown. Repair
    # the known namespace omission, then trust it only after full readback.
    def checked_copy(path):
        repair_generated_workbook(base['report_output'],path)
        return check(cleanup_dir/'board-cleanup-plan.json',path)
    result=None
    if target.exists():
        try:result=checked_copy(target)
        except Exception as exc:
            archive=out/'attempts';archive.mkdir(exist_ok=True)
            saved=archive/(datetime.now().strftime('%Y%m%d-%H%M%S-%f')+'-incomplete-'+target.name)
            shutil.copy2(target,saved)
            print(f'已有合并金额行副本未通过回读，已保留为 {saved}：{exc}',flush=True)
    if result is None:
        # Never inspect an old incomplete target as evidence that this new
        # Excel attempt succeeded. Publish only the newly written checked file.
        candidate=cleanup_dir/('candidate-'+uuid.uuid4().hex+'.xlsx')
        try:
            subprocess.run(['powershell','-STA','-NoProfile','-ExecutionPolicy','Bypass','-File','scripts/write_board_cleanup.ps1','-PlanPath',str(cleanup_dir/'board-cleanup-plan.json'),'-ReportOutput',str(candidate)],check=True)
        except subprocess.CalledProcessError as write_error:
            # Excel can save successfully and then fail while closing. The
            # complete readback, not its exit code, decides whether to reuse.
            if not candidate.exists():raise
            try:result=checked_copy(candidate)
            except Exception as check_error:
                raise RuntimeError(f'本次合并副本未通过完整核验，停止发布：{check_error}；文件：{candidate}；Excel 错误：{write_error}') from check_error
            print('Excel 退出报错，但合并金额行副本已通过完整回读，继续使用。',flush=True)
        else:
            result=checked_copy(candidate)
        os.replace(candidate,target)
    save(out/'board-cleanup-checks.json',result)
    # Keep the pre-compaction mapping for the checks already run. A later run
    # reads row limits from this final plan and actual labels from the workbook.
    save(out/'pre-cleanup-plan.json',base)
    base['pre_cleanup_report']=base['report_output'];base['report_output']=str(target)
    base['cleanup_plan']=str(cleanup_dir/'board-cleanup-plan.json')
    for h in base['histories']:
        fix=next(s for s in p['sheets'] if s['sheet']==h['sheet']);h['max_row']-=len(fix['delete_rows'])
    for m in base['matrices']:
        if m['sheet']=='SGD挂牌':m['end']-=len(p['cimb_sgd']['delete_rows'])
    save(out/'table-validation-plan.json',base)
    # The user-facing link must open the compact final workbook.
    html=out/'table-validation.html'
    if html.exists():html.write_text(html.read_text(encoding='utf8').replace(Path(base['pre_cleanup_report']).name,target.name),encoding='utf8')
    return result

if __name__=='__main__':
    a=argparse.ArgumentParser();a.add_argument('--out',required=True);finalize(a.parse_args().out)

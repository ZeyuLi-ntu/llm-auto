"""Portable native Excel regression. Synthetic historical input, never live quotes."""
import argparse
import os
from datetime import datetime
from pathlib import Path
import subprocess
import sys
from market_rates.common import save,load
from market_rates.runtime import ROOT,ensure_configuration
from market_rates.table_validation import sha
from market_rates.input_sheets import create
from market_rates.delivery import prepare_templates,publish_four,verify_delivery
from market_rates.workbook_namespace_repair import repair_generated_report
from market_rates.multi_bank_validation import plan_multi
from market_rates.board_wide_plan import plan as board_plan
from market_rates.fx_promo_plan import plan as fx_plan
from scripts.inspect_weekly_templates import inspect
from tests.planning_fixture import prepare


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out');parser.add_argument('--resume',action='store_true');args=parser.parse_args()
    out=Path(args.out).resolve() if args.out else ROOT/'data'/('self-test-'+datetime.now().strftime('%Y%m%d-%H%M%S'))
    out.mkdir(parents=True,exist_ok=args.resume);ensure_configuration()
    state=dict(status='running',synthetic=True,live_collection_tested=False,project=str(ROOT),stages=[])
    if args.resume:
        state=load(out/'self-test.json')
        if state.get('synthetic') is not True:raise ValueError('Only synthetic self-tests can resume')
        state.update(status='running');state.pop('error',None)
    assets=[p for d in ('templates','inputs') for p in (ROOT/d).glob('*.xlsx')]
    hashes={str(p):sha(p) for p in assets}
    def call(*args):
        subprocess.run([str(a) for a in args],cwd=ROOT,check=True,env={k:v for k,v in os.environ.items() if k.lower()!='psmodulepath'})
    def done(stage):
        state['stages'].append(stage);save(out/'self-test.json',state);print(stage+' passed',flush=True)
    try:
        report=ROOT/'inputs/baseline-report.xlsx';rainbow=ROOT/'inputs/baseline-rainbow.xlsx'
        if not args.resume:
            for kind in ('sgd','board','fx'):prepare(out/'sources'/kind,kind)
            inspect(report,rainbow,out/'inspection.json')
        if len(state['stages'])<1:
            sgd=plan_multi(out/'sources/sgd',report,rainbow,out/'inspection.json',out/'sgd')
            create(out/'sgd','validation')
            call('powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',ROOT/'scripts/validate_three_bank_excel.ps1','-PlanPath',out/'sgd/table-validation-plan.json')
            repair_generated_report(out/'sgd/table-validation-plan.json')
            call(sys.executable,'-m','scripts.check_three_bank_validation','--plan',out/'sgd/table-validation-plan.json')
            done('SGD：明细、调研表、汇总、彩虹表及保存回读')
        else:sgd=load(out/'sgd/table-validation-plan.json')
        if len(state['stages'])<2:
            board=board_plan(out/'sources/board',out/'board',sgd)
            create(out/'board','board')
            call('powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',ROOT/'scripts/write_board_wide.ps1','-PlanPath',out/'board/table-validation-plan.json')
            repair_generated_report(out/'board/table-validation-plan.json')
            call(sys.executable,'-m','scripts.check_board_wide','--output',out/'board')
            done('挂牌：全部币种、金额档位、期限及保存回读')
        else:board=load(out/'board/table-validation-plan.json')
        fx=load(out/'fx/table-validation-plan.json') if (out/'fx/table-validation-plan.json').exists() else fx_plan(out/'sources/fx',out/'fx',board)
        create(out/'fx','fx')
        if not (args.resume and (out/'fx/fx-checks.json').is_file()):
            call('powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',ROOT/'scripts/write_fx_promo.ps1','-PlanPath',out/'fx/table-validation-plan.json')
        repair_generated_report(out/'fx/table-validation-plan.json')
        call(sys.executable,'-m','scripts.check_fx_promo','--out',out/'fx')
        done('外币促销：报价、DBS加点公式及保存回读')
        from market_rates.premier_sync import sync_premier
        sync_premier(fx['report_output'],out/'sources/sgd',out/'sources/fx',audit_path=out/'premier-sync.json')
        done('Premier 同步')
        templates=prepare_templates(out)
        result=publish_four(fx['report_output'],fx['rainbow_output'],templates,out/'delivery')
        verify_delivery(out/'delivery')
        assert hashes=={str(p):sha(p) for p in assets},'Source assets were modified'
        state.update(status='passed',files=result['files'],assets_unchanged=True)
        done('模板格式整理、四份 Excel 原生打开、原始资产未修改')
    except Exception as exc:
        state.update(status='failed',error=str(exc));raise
    finally:save(out/'self-test.json',state)
    print('全部测试输出为历史数值测试，不能当作新采集报价。'+str(out),flush=True)


if __name__=='__main__':main()

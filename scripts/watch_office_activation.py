"""Run the Office activation dialog guard beside an already running workflow."""
import argparse
from pathlib import Path
import time

from market_rates.office_dialog_guard import OfficeActivationGuard


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('--minutes',type=float,default=120)
    args=parser.parse_args()
    if not 0 < args.minutes <= 120:
        parser.error('minutes must be between 0 and 120')
    log=Path(__file__).resolve().parents[1]/'outputs/office-activation-manual.log'
    print('正在监视 Office 激活提示窗口。当前任务结束后可按 Ctrl+C 停止。',flush=True)
    deadline=time.monotonic()+args.minutes*60
    with OfficeActivationGuard(log):
        try:
            while time.monotonic()<deadline:
                time.sleep(0.5)
        except KeyboardInterrupt:
            pass
    print('弹窗监视已停止。记录：'+str(log),flush=True)


if __name__=='__main__':
    main()

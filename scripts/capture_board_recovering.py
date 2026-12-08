"""Entry used by the double-click workflow for resumable board capture."""
import argparse
from market_rates.source_recovery import capture_with_recovery


def run(kind, discovery, out, modern=False, ocbc=False, icbc_hlf=False):
    if kind == 'repairs':
        from scripts.capture_board_repairs import capture
        banks = ['BEA', 'Maybank', 'SCB', 'CIMB', 'HSBC']
        operation = capture
    elif kind == 'wave':
        from scripts.capture_board_wave import capture, SECTIONS
        enrolled = [s for s in SECTIONS if (not modern or s[4] not in ['maybank-sgd-board', 'scb-fx-board'])
                    and (not ocbc or s[1] != 'OCBC') and (not icbc_hlf or s[1] != 'HLF')]
        banks = list(dict.fromkeys(s[1] for s in enrolled))
        operation = lambda d, p, bs: capture(d, p, modern, ocbc, icbc_hlf, banks=bs)
    else:
        from scripts.capture_board_additions import capture
        banks = ['CITI'] + ([] if icbc_hlf else ['ICBC']) + ([] if modern else ['CIMB', 'RHB'])
        operation = lambda d, p, bs: capture(d, p, modern, icbc_hlf, banks=bs)
    return capture_with_recovery(discovery, out, banks, operation)


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('--kind', choices=['wave','extra','repairs'], required=True)
    p.add_argument('--discovery', required=True);p.add_argument('--out', required=True)
    p.add_argument('--modern-sources', action='store_true');p.add_argument('--ocbc-modern', action='store_true')
    p.add_argument('--icbc-hlf-modern', action='store_true')
    a=p.parse_args();run(a.kind,a.discovery,a.out,a.modern_sources,a.ocbc_modern,a.icbc_hlf_modern)

#!/usr/bin/env python
"""
Terminal demonstration of the MacroRaptor conditional-coexistence analysis.

Runs, without executing any macro:

  1. standard MacroRaptor vs conditional MacroRaptor on three generated
     .docm fixtures (positive / mutually-exclusive negative / unsupported),
  2. the same shared decision through olevba and oleid,
  3. the exact 24-symbol / ~2000-line performance check.

Reproduce everything with:

    python3 -I tests/conditional/demo_conditional.py

The script only depends on the oletools source tree (it inserts the repo
root on sys.path itself). Third-party packages must be importable; if they
live in a separate directory, run e.g.:

    PYTHONPATH=/path/to/deps python3 tests/conditional/demo_conditional.py
"""
import os
import sys
import time

_HERE = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.abspath(os.path.join(_HERE, '..', '..'))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from oletools import conditional, mraptor, olevba, oleid  # noqa: E402

DATA_DIR = os.path.join(_ROOT, 'tests', 'test-data', 'conditional')
FIXTURES = ('conditional_positive.docm',
            'conditional_negative.docm',
            'conditional_unsupported.docm')


def heading(text):
    print('\n' + '=' * 78)
    print(text)
    print('=' * 78)


def verdicts_for(path):
    parser = olevba.VBA_Parser(filename=path)
    try:
        modules = [m for m in parser.extract_all_macros()
                   if m[1] not in ('VBA P-code', 'xlm_macro')]
        return mraptor.scan_vba_projects_conditional(modules)
    finally:
        parser.close()


def demo_fixtures():
    heading('1) Standard MacroRaptor vs conditional-coexistence mode')
    for name in FIXTURES:
        path = os.path.join(DATA_DIR, name)
        parser = olevba.VBA_Parser(filename=path)
        standard = mraptor.MacroRaptor(
            parser.get_vba_code_all_modules())
        standard.scan()
        parser.close()

        verdict = verdicts_for(path)[0]
        print('\nFILE: %s' % name)
        print('  standard MacroRaptor : suspicious=%s flags=%s (whole text)'
              % (standard.suspicious, standard.get_flags()))
        if not verdict.supported:
            print('  conditional mode    : NOT ANALYSABLE - %s'
                  % verdict.reason)
        else:
            print('  conditional mode    : suspicious=%s'
                  % verdict.suspicious)
            if verdict.suspicious:
                print(mraptor.format_conditional_verdict(verdict))


def demo_oleid():
    heading('2) oleid VBA indicator driven by the shared decision')
    for name in FIXTURES:
        path = os.path.join(DATA_DIR, name)
        standard = {i.id: i for i in
                    oleid.OleID(filename=path).check()}
        conditional_check = {i.id: i for i in
                             oleid.OleID(filename=path,
                                         conditional=True).check()}
        print('\nFILE: %s' % name)
        print('  oleid standard    : %-18s risk=%s'
              % (standard['vba'].value, standard['vba'].risk))
        print('  oleid -C/--cond.  : %-18s risk=%s'
              % (conditional_check['vba'].value,
                 conditional_check['vba'].risk))


def demo_performance():
    heading('3) Exact performance check: 24 symbols, ~2000 lines, one CPU')
    symbols = ['S%02d' % i for i in range(24)]

    def deep_expr(syms):
        if len(syms):
            pass
        if len(syms) == 1:
            return syms[0]
        mid = len(syms) // 2
        left = deep_expr(syms[:mid])
        right = deep_expr(syms[mid:])
        return '(Not %s And %s) Or (%s And Not %s)' % (
            left, right, left, right)

    import random
    rng = random.Random(7)
    lines = []
    while len(lines) < 500:
        syms = rng.sample(symbols, rng.randint(4, 10))
        lines += ['#If %s Then' % deep_expr(syms),
                  '    Dim x%d As Integer' % len(lines),
                  '#End If']
    base = '\r\n'.join(lines) + '\r\n'
    modules = [('p.bin', 'VBA/M%d' % i, 'M%d.bas' % i, base)
               for i in range(4)]
    modules[0] = ('p.bin', 'VBA/M0', 'M0.bas',
                  '#If S00 Then\nSub AutoOpen()\nEnd Sub\n#End If\n' + base)
    modules[1] = ('p.bin', 'VBA/M1', 'M1.bas',
                  '#If Not S00 Then\nKill "a"\n#End If\n' + base)
    total = sum(m[3].count('\n') for m in modules)

    start = time.perf_counter()
    unsat = conditional.analyze_modules(modules)[0]
    unsat_time = time.perf_counter() - start

    modules[1] = ('p.bin', 'VBA/M1', 'M1.bas',
                  '#If S00 Then\nKill "a"\n#End If\n' + base)
    start = time.perf_counter()
    sat = conditional.analyze_modules(modules)[0]
    sat_time = time.perf_counter() - start

    print('  physical lines      : %d across 6 modules' % total)
    print('  unknown symbols     : %d' % len(unsat.symbols))
    print('  UNSAT variant       : suspicious=%s in %.3fs'
          % (unsat.suspicious, unsat_time))
    print('  SAT variant         : suspicious=%s in %.3fs assignment=%s'
          % (sat.suspicious, sat_time, sat.assignment))
    assert unsat_time < 60 and sat_time < 60
    assert not unsat.suspicious and sat.suspicious
    print('  -> exact (non-approximate) result, both well under the 60s '
          'budget')


def main():
    if not os.path.isdir(DATA_DIR):
        print('Fixtures missing. First build them with the fixture builder '
              '(see tests/conditional/README.md).')
        sys.exit(1)
    demo_fixtures()
    demo_oleid()
    demo_performance()
    print('\nAll demonstrations completed.')


if __name__ == '__main__':
    main()

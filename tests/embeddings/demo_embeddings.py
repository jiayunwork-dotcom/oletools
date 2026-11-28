#!/usr/bin/env python3
"""
Terminal demo of the recursive embedded-object source graph.

Builds multi-layer inputs from the repo fixtures (tests/test-data/oleobj,
tests/test-data/rtfobj) and shows, for each requirement, the library entry
point and the three CLI surfaces (oleobj, rtfobj, oleid) reporting through
one shared occurrence identity.

Run from the repo root:

    python3 tests/embeddings/demo_embeddings.py
"""

import json
import os
import shutil
import subprocess
import sys
import tempfile

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__))))
sys.path.insert(0, PROJECT_ROOT)

from tests.embeddings import builders   # noqa: E402
from oletools import embeddings         # noqa: E402


def banner(title):
    print('')
    print('=' * 79)
    print('== %s' % title)
    print('=' * 79)


def run_cli(description, args):
    print('')
    print('$ %s' % ' '.join(args))
    env = os.environ.copy()
    env['PYTHONPATH'] = PROJECT_ROOT + os.pathsep + env.get('PYTHONPATH', '')
    result = subprocess.run(args, env=env, stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT,
                            universal_newlines=True)
    print(result.stdout.rstrip())
    print('[exit code %d]' % result.returncode)


def main():
    workdir = tempfile.mkdtemp(prefix='oletools-embeddings-demo-')
    print('demo working directory: %s' % workdir)
    try:
        # --- build the multi-layer sample from repo fixtures -------------
        # RTF -> OLE 1.0 Package -> docx fixture -> OLE container
        #      -> Ole10Native stream -> OLE Package -> text file (leaf)
        multi_rtf = builders.make_multilayer_rtf()
        multi_path = os.path.join(workdir, 'multi.rtf')
        with open(multi_path, 'wb') as handle:
            handle.write(multi_rtf)

        banner('1+2. Recursive analysis: every occurrence locatable from '
               'the root')
        report = embeddings.analyze_bytes(multi_rtf, label=multi_path)
        print(report.format_tree())
        print()
        print(report.format_summary())
        print()
        deepest = report.occurrences[-1]
        print('chain query for occurrence #%d (rebuilt on demand):'
              % deepest.id)
        print('  %s' % report.format_chain(deepest.id))

        banner('3. Identical sub-document in two parents: parsed once, '
               'occurrences kept apart')
        docx = builders.docx_bytes()
        ole1 = builders.make_ole1_package(docx, 'same.docx')
        dup_rtf = builders.make_rtf([ole1, ole1])
        dup_report = embeddings.analyze_bytes(dup_rtf, label='dup.rtf')
        s = dup_report.summary
        print('occurrences: %d, unique contents: %d, real parses: %d, '
              'cache hits: %d'
              % (s['occurrences'], s['unique_contents'], s['parses'],
                 s['cache_hits']))
        for occ in dup_report:
            if occ.content.kind == 'ooxml':
                print('  #%d %s' % (occ.id,
                                    dup_report.format_chain(occ.id)))

        banner('4. Damaged recognized container: unfinished, siblings '
               'continue, root summary reflects it')
        damaged_path = os.path.join(workdir, 'damaged.zip')
        with open(damaged_path, 'wb') as handle:
            handle.write(builders.make_mixed_zip(truncated=True))
        damaged = embeddings.analyze_bytes(
            builders.make_mixed_zip(truncated=True), label=damaged_path)
        print(damaged.format_tree())
        print()
        print(damaged.format_summary())

        banner('5. One occurrence identity: oleobj, rtfobj and oleid '
               'report from the same graph')
        run_cli('oleobj --embeddings',
                [sys.executable, '-m', 'oletools.oleobj', '--embeddings',
                 damaged_path])
        run_cli('rtfobj --embeddings',
                [sys.executable, '-m', 'oletools.rtfobj', '--embeddings',
                 damaged_path])
        run_cli('oleid --json --embeddings',
                [sys.executable, '-m', 'oletools.oleid', '--json',
                 '--embeddings', damaged_path])

        banner('5b. Fixing the bad child changes library and CLI together')
        fixed_path = os.path.join(workdir, 'fixed.zip')
        with open(fixed_path, 'wb') as handle:
            handle.write(builders.make_mixed_zip(truncated=False))
        run_cli('oleid --json --embeddings (fixed input)',
                [sys.executable, '-m', 'oletools.oleid', '--json',
                 '--embeddings', fixed_path])

        banner('6. Read-only: hostile names/paths are pure data')
        sentinel = os.path.join(workdir, 'sentinel.txt')
        with open(sentinel, 'w') as handle:
            handle.write('ORIGINAL')
        evil = builders.make_rtf([builders.make_ole1_package(
            b'evil', filename='..\\..\\sentinel.txt',
            src_path='https://example.invalid/evil.exe',
            temp_path='..\\sentinel.txt')])
        evil_report = embeddings.analyze_bytes(evil, label='evil.rtf')
        print(evil_report.format_tree())
        with open(sentinel) as handle:
            print('sentinel.txt after analysis: %r (unchanged)'
                  % handle.read())

        banner('7. Default behaviour unchanged (classic oleobj extraction '
               'and oleid table)')
        run_cli('oleid (classic table)',
                [sys.executable, '-m', 'oletools.oleid',
                 os.path.join(builders.DATA_BASE_DIR, 'oleobj',
                              'embedded-simple-2007.doc')])

        banner('8. oleid --json of the multi-layer sample (full graph)')
        run_cli('oleid --json --embeddings multi.rtf',
                [sys.executable, '-m', 'oletools.oleid', '--json',
                 '--embeddings', multi_path])
    finally:
        shutil.rmtree(workdir)
    print('')
    print('demo finished.')


if __name__ == '__main__':
    main()

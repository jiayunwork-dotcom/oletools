# Tests for MacroRaptor conditional-coexistence analysis

## Contents

* `test_coexistence.py` - unit/integration tests (parser, BDD, directives,
  project verdicts, performance, binary fixtures, oleid integration).
* `build_fixtures.py` - regenerates the three `.docm` fixtures in
  `tests/test-data/conditional/` by rewriting module streams of the existing
  valid `oleform-PR314.docm` sample (MS-OVBA compressor included).
* `demo_conditional.py` - terminal walkthrough used for manual verification.

## Fixtures

All three live in `tests/test-data/conditional/`:

| file | VBA shape | expected conditional verdict |
|------|-----------|-------------------------------|
| `conditional_positive.docm` | auto-exec and execute keywords both behind `#If DEBUG` in two modules | SUSPICIOUS, `DEBUG = True` |
| `conditional_negative.docm` | auto-exec behind `#If DEBUG`, write behind `#Else` (mutually exclusive) | Macro OK (standard mraptor still says SUSPICIOUS on raw text) |
| `conditional_unsupported.docm` | contains a `#Const` | NOT ANALYSABLE |

## How to rerun

From the repository root, with the runtime dependencies
(`olefile`, `colorclass`, `pyparsing`, `msoffcrypto-tool`, `pcodedmp`)
importable:

```bash
# 1. (re)generate the binary fixtures - only needed once or after cleaning
#    tests/test-data/conditional/
python tests/conditional/build_fixtures.py

# 2. run the full test suite for this feature
python -m unittest tests.conditional.test_coexistence -v

# 3. terminal demonstration of all six requirements
python tests/conditional/demo_conditional.py

# 4. command-line checks
python -m oletools.mraptor  -C tests/test-data/conditional/conditional_negative.docm
python -m oletools.olevba   -a -C tests/test-data/conditional/conditional_positive.docm
python -m oletools.oleid    -C tests/test-data/conditional/conditional_unsupported.docm
```

In an isolated Python environment (`python -I`) where third-party packages
live outside the default site directories, put their directory on
`sys.path` first (the scripts already add the repository root themselves).

The fixtures are committed, so step 1 is optional for normal test runs.

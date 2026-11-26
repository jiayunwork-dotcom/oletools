# MacroRaptor conditional-coexistence analysis (`--conditional`)

## Problem

Standard MacroRaptor scans the *whole text* of every extracted VBA module.
The two sides of a VBA conditional-compilation block cannot both be compiled,
but plain text scanning matches keywords on both sides anyway:

```vb
#If DEBUG Then
Sub AutoOpen()          ' auto-exec keyword
End Sub
#Else
Sub Other()
    Kill "report.docx"  ' write keyword, only compiled when DEBUG is False
End Sub
#End If
```

No single boolean value of `DEBUG` ever produces code containing both
keywords, yet standard MacroRaptor reports `SUSPICIOUS` because it sees both
strings.

## What the optional mode does

`mraptor --conditional` (and the matching `-C` options of `olevba` and
`oleid`) answers a stricter, exact question:

> Does there exist **one assignment of the unknown boolean symbols** used in
> `#If` expressions such that MacroRaptor's auto-exec keywords and at least
> one write/execute keyword are all present in the code VBA would actually
> keep (the *active* source)?

Macros are never executed. Only VBA source that olevba can extract completely
is analysed; modules using unsupported constructs make the whole project
"NOT ANALYSABLE" rather than producing a guess.

### Supported grammar (first version)

* Well-formed, nested `#If` / `#ElseIf` / `#Else` / `#End If` blocks.
* Conditions containing only `True`, `False`, identifiers, `Not`, `And`,
  `Or` and parentheses, with VBA precedence: `Not` > `And` > `Or`.
* Identifiers are case-insensitive unknown booleans **shared by every module
  of the same VBA project** (but never shared between projects).
* `#Const` definitions and numeric/string/other expressions are not
  supported: their presence marks the project not analysable in this mode.

### Decision rule

A project is `SUSPICIOUS` only if one boolean assignment simultaneously
activates:

* at least one auto-exec keyword match, **and**
* at least one write or execute keyword match.

Evidence may come from different modules of the **same** project. Evidence
from different projects (different `vbaProject.bin` / VBA storage roots) can
never be combined.

Every positive result includes:

1. the complete boolean assignment (every unknown symbol of the project,
   `True`/`False`);
2. each evidence keyword with its module name and **original physical line
   number**;
3. an automatic check that feeding the materialised active source to the
   original, unmodified MacroRaptor reproduces the `SUSPICIOUS` verdict.

## How conditions and module results are stored

* Every source line gets a boolean condition represented as a node of a
  **reduced ordered binary decision diagram (ROBDD)** in
  `oletools/conditional.py`.
* One `BDDFactory` is created per project, so identically named identifiers
  in different modules are the same BDD variable (project-global unknown
  boolean). A separate factory per project guarantees projects cannot share
  symbols or evidence.
* Nodes are interned (identical sub-diagrams share one object) and every
  `And`/`Or`/`Not` operation is memoised. Satisfiability is then exact and
  constant-time on the reduced diagram, and one satisfying assignment is
  extracted by a single walk to the `True` terminal.

### Time and memory impact

* Time: parsing is linear in source size; BDD operations are linear-ish for
  the shallow conditions found in real VBA. The 24-symbol / ~2000-line
  benchmark in `tests/conditional/test_coexistence.py` (including deeply
  nested random expressions) completes in well under a second on one CPU,
  versus the 60-second requirement - and the result is exact, not
  approximated.
* Memory: O(number of distinct BDD nodes). Each `#If` condition contributes a
  handful of nodes in practice; the theoretical worst case for `n` symbols is
  O(2^n) nodes, inherent to exact Boolean representation. Per-module line
  conditions and keyword hits are retained on the verdict so active source
  can be materialised without re-parsing.
* When the mode is **not** enabled, none of this machinery runs: extraction,
  mraptor output and oleid indicators are byte-for-byte unchanged.

## Command-line usage

```bash
# mraptor: per-project table rows plus assignment/evidence report
python -m oletools.mraptor --conditional sample.docm

# olevba: standard keyword analysis plus the conditional report
python -m oletools.olevba -a -C sample.docm

# oleid: the "VBA Macros" indicator itself is driven by the same decision
python -m oletools.oleid -C sample.docm
```

Exit codes (mraptor): `2` Macro OK, `3` NOT ANALYSABLE, `20` SUSPICIOUS.

## Library API

```python
from oletools import olevba, mraptor

parser = olevba.VBA_Parser(filename='sample.docm')
modules = parser.extract_all_macros()          # project identity included
for verdict in mraptor.scan_vba_projects_conditional(modules):
    print(verdict.project_name, verdict.supported, verdict.suspicious,
          verdict.assignment, verdict.evidence)
# reproduce the positive with the original MacroRaptor:
if verdict.suspicious:
    mr, active_source = mraptor.reproduce_with_mraptor(verdict)
    assert mr.suspicious
```

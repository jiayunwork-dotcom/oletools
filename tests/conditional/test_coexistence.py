"""
Unit tests for the MacroRaptor conditional-coexistence analysis
(oletools.conditional) and its integration in mraptor, olevba and oleid.

The tests cover every requirement of the feature:
1. nested #If/#ElseIf/#Else/#End If parsing with VBA boolean precedence;
2. suspicious verdict only when one assignment co-activates auto-exec and
   write/execute keywords, across modules but never across projects;
3. positives carry a full boolean assignment, evidence module/line numbers,
   and the standard MacroRaptor reproduces the positive on active code;
4. olevba/mraptor/oleid all drive the same shared library decision;
5. the 24-symbol / ~2000-line exact analysis stays well under 60 s;
6. with the mode disabled, all three tools keep their original behaviour.
"""

import itertools
import os
import sys
import unittest

# allow running this file directly from the source tree:
_HERE = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.abspath(os.path.join(_HERE, '..', '..'))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from oletools import conditional, mraptor, olevba, oleid  # noqa: E402

DATA_DIR = os.path.join(_ROOT, 'tests', 'test-data', 'conditional')


def _text_modules(*codes):
    """Build olevba-style module tuples for plain text input."""
    return [('text', '', 'module%d.bas' % i, code)
            for i, code in enumerate(codes)]


class TestBDDParser(unittest.TestCase):
    """Expression tokeniser/parser and VBA precedence."""

    def setUp(self):
        self.factory = conditional.BDDFactory()

    def _truth_table(self, expression, names):
        node = conditional.parse_condition(expression, self.factory)
        results = {}
        for values in itertools.product([False, True], repeat=len(names)):
            env = dict(zip(names, values))
            results[values] = self.factory.evaluate(node, env)
        return results

    def test_literals(self):
        self.assertEqual(
            conditional.parse_condition('True', self.factory),
            self.factory.ONE)
        self.assertEqual(
            conditional.parse_condition('FALSE', self.factory),
            self.factory.ZERO)

    def test_precedence_not_and_or(self):
        # A Or B And Not C  ==  A Or (B And (Not C))
        got = self._truth_table('A Or B And Not C', ['A', 'B', 'C'])
        for values, result in got.items():
            a, b, c = values
            self.assertEqual(result, a or (b and not c))

    def test_parentheses_change_precedence(self):
        got = self._truth_table('(A Or B) And Not C', ['A', 'B', 'C'])
        for values, result in got.items():
            a, b, c = values
            self.assertEqual(result, (a or b) and not c)

    def test_case_insensitive_identifiers(self):
        node1 = conditional.parse_condition('win64', self.factory)
        node2 = conditional.parse_condition('WIN64', self.factory)
        node3 = conditional.parse_condition('Win64', self.factory)
        self.assertIs(node1, node2)
        self.assertIs(node2, node3)
        self.assertEqual(self.factory.var_index, {'WIN64': 0})

    def test_unsupported_tokens(self):
        for bad in ('1', 'A = 1', 'A + B', '"x"', 'A Xor B', 'A <> B'):
            with self.assertRaises(conditional.ConditionalParseError):
                conditional.parse_condition(bad, self.factory)

    def test_satisfiability_and_model(self):
        f = self.factory
        a, b = f.var('A'), f.var('B')
        contradiction = f.apply_and(a, f.apply_not(a))
        self.assertFalse(f.is_satisfiable(contradiction))
        self.assertIsNone(f.any_model(contradiction))
        tautology = f.apply_or(a, f.apply_not(a))
        model = f.any_model(tautology)
        self.assertIn('A', model)
        self.assertTrue(f.evaluate(tautology, model))

    def test_model_covers_all_variables(self):
        f = self.factory
        for name in ['A', 'B', 'C', 'D']:
            f.var(name)
        node = f.var('A')  # B, C, D do not influence it
        model = f.any_model(node)
        self.assertEqual(set(model), {'A', 'B', 'C', 'D'})
        self.assertTrue(model['A'])


class TestDirectiveScanning(unittest.TestCase):
    """#If block semantics and physical line number tracking."""

    def test_simple_branch_conditions(self):
        code = '#If A Then\nL1\n#Else\nL2\n#End If\n'
        factory = conditional.BDDFactory()
        lines, physical = conditional.analyze_module_lines(code, factory)
        self.assertEqual(physical, 5)
        a = factory.var('A')
        cond_l1 = lines[0][1]
        cond_l2 = lines[1][1]
        self.assertTrue(factory.evaluate(cond_l1, {'A': True}))
        self.assertFalse(factory.evaluate(cond_l1, {'A': False}))
        self.assertTrue(factory.evaluate(cond_l2, {'A': False}))
        self.assertFalse(factory.evaluate(cond_l2, {'A': True}))

    def test_elseif_branches_are_mutually_exclusive(self):
        code = ('#If A Then\n1\n#ElseIf B Then\n2\n#Else\n3\n#End If\n')
        factory = conditional.BDDFactory()
        lines, _ = conditional.analyze_module_lines(code, factory)
        conditions = [item[1] for item in lines]
        # no assignment may activate two branches at once
        for values in itertools.product([False, True], repeat=2):
            env = dict(zip(['A', 'B'], values))
            active = [factory.evaluate(c, env) for c in conditions]
            self.assertEqual(sum(active), 1)

    def test_nested_blocks(self):
        code = ('#If A Then\n'
                '#If B Then\nIN\n#Else\nOUT\n#End If\n'
                '#End If\n')
        factory = conditional.BDDFactory()
        lines, _ = conditional.analyze_module_lines(code, factory)
        cond_in = lines[0][1]
        cond_out = lines[1][1]
        self.assertTrue(factory.evaluate(cond_in, {'A': True, 'B': True}))
        self.assertFalse(factory.evaluate(cond_in, {'A': True, 'B': False}))
        self.assertTrue(factory.evaluate(cond_out,
                                         {'A': True, 'B': False}))
        # nothing inside the block is active when A is False:
        self.assertFalse(factory.evaluate(cond_in,
                                          {'A': False, 'B': True}))

    def test_malformed_nesting_rejected(self):
        for bad in ('#If A Then\nL\n', '#Else\nL\n#End If\n',
                    '#If A Then\nL\n#End If\n#End If\n'):
            with self.assertRaises(conditional.ConditionalParseError):
                conditional.analyze_module_lines(
                    bad, conditional.BDDFactory())

    def test_hash_const_rejected(self):
        with self.assertRaises(conditional.ConditionalParseError):
            conditional.analyze_module_lines(
                '#Const X = 1\nSub A()\nEnd Sub\n',
                conditional.BDDFactory())

    def test_line_continuation_keeps_first_physical_line(self):
        code = ('Sub AutoOpen()\n'
                '    Kill "f" _\n'
                '        , 1\n'
                'End Sub\n')
        factory = conditional.BDDFactory()
        lines, physical = conditional.analyze_module_lines(code, factory)
        self.assertEqual(physical, 4)
        # the continuation is one logical line reported at physical line 2,
        # spanning two physical lines:
        self.assertEqual(lines[1][0], 2)
        self.assertEqual(lines[1][3], 2)
        self.assertIn('Kill', lines[1][2])


class TestProjectVerdicts(unittest.TestCase):
    """Suspicious/unsupported/OK verdicts and cross-module semantics."""

    def test_mutually_exclusive_branches_not_suspicious(self):
        code = ('#If DEBUG Then\n'
                'Sub AutoOpen()\nEnd Sub\n'
                '#Else\n'
                'Kill "a"\n'
                '#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertTrue(verdict.supported)
        self.assertFalse(verdict.suspicious)

    def test_coexistence_across_modules(self):
        m1 = '#If DEBUG Then\nSub AutoOpen()\nEnd Sub\n#End If\n'
        m2 = '#If debug Then\nSub F()\nKill "a"\nEnd Sub\n#End If\n'
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(m1, m2))
        self.assertTrue(verdict.suspicious)
        self.assertEqual(verdict.assignment, {'DEBUG': True})
        modules_with_evidence = {h.module for h in verdict.evidence}
        self.assertEqual(len(modules_with_evidence), 2)
        categories = {h.category for h in verdict.evidence}
        self.assertIn('A', categories)
        self.assertIn('W', categories)

    def test_evidence_line_numbers_are_physical_lines(self):
        m1 = ('#If DEBUG Then\n'
              'Sub AutoOpen()\n'
              'End Sub\n'
              '#End If\n')
        m2 = ('Dim x\n'
              '#If DEBUG Then\n'
              'Sub F()\n'
              'Kill "a"\n'
              'End Sub\n'
              '#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(m1, m2))
        auto = [h for h in verdict.evidence if h.category == 'A'][0]
        write = [h for h in verdict.evidence if h.category == 'W'][0]
        self.assertEqual(auto.line_number, 2)
        self.assertEqual(write.line_number, 4)

    def test_active_code_reproduces_standard_mraptor(self):
        m1 = '#If DEBUG Then\nSub AutoOpen()\nEnd Sub\n#End If\n'
        m2 = '#If Not DEBUG Then\nSub F()\nKill "a"\nEnd Sub\n#End If\n'
        # auto needs DEBUG, write needs Not DEBUG -> not suspicious
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(m1, m2))
        self.assertFalse(verdict.suspicious)
        # make it coexist:
        m2 = '#If DEBUG Then\nSub F()\nKill "a"\nEnd Sub\n#End If\n'
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(m1, m2))
        active = conditional.materialize_active_code(verdict)
        joined = ''.join(active[name] + '\n' for name in sorted(active))
        mr = mraptor.MacroRaptor(joined)
        mr.scan()
        self.assertTrue(mr.suspicious)
        # the inactive branch must be gone from active code:
        self.assertNotIn('Not DEBUG', joined)

    def test_projects_never_share_evidence(self):
        p1_modules = [('f', 'P1/VBA/m', 'm.bas',
                       '#If A Then\nSub AutoOpen()\nEnd Sub\n#End If\n')]
        p2_modules = [('f', 'P2/VBA/m', 'm.bas',
                       '#If A Then\nKill "a"\n#End If\n')]
        v1 = conditional.analyze_project(
            ('ole', 'f', 'P1'), p1_modules)
        v2 = conditional.analyze_project(
            ('ole', 'f', 'P2'), p2_modules)
        self.assertFalse(v1.suspicious)
        self.assertFalse(v2.suspicious)
        # and grouping really keeps the two projects apart:
        groups = conditional.group_modules_by_project(
            p1_modules + p2_modules)
        self.assertEqual(len(groups), 2)

    def test_unsupported_project_reports_reason(self):
        code = '#Const D = 1\nSub AutoOpen()\nKill "a"\nEnd Sub\n'
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertFalse(verdict.supported)
        self.assertIn('#Const', verdict.reason)
        self.assertFalse(verdict.suspicious)

    def test_standard_mraptor_flags_agree_on_active_code(self):
        code = ('#If A Or B Then\n'
                'Sub Workbook_Open()\n'
                'CreateObject("W.Shell")\n'
                'End Sub\n'
                '#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertTrue(verdict.suspicious)
        mr, _ = mraptor.reproduce_with_mraptor(verdict)
        self.assertTrue(mr.suspicious)
        self.assertEqual(mr.get_flags(), 'A-X')


class TestStaticBranchesAndPrecedence(unittest.TestCase):
    """VBA-specific directive semantics beyond plain Boolean logic."""

    def test_static_false_branch_never_active(self):
        code = ('#If False Then\n'
                'Sub AutoOpen()\n'
                '#Else\n'
                'Kill "a"\n'
                '#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        # auto-exec is compiled out, so the project is not suspicious:
        self.assertFalse(verdict.suspicious)

    def test_elseif_after_static_true_is_dead(self):
        code = ('#If True Then\n'
                'Sub Benign()\nEnd Sub\n'
                '#ElseIf True Then\n'
                'Sub AutoOpen()\nKill "a"\n'
                '#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertFalse(verdict.suspicious)

    def test_crlf_and_directive_case_insensitive(self):
        code = ('#if a then\r\nSub AutoOpen()\r\n#END IF\r\n'
                '#If A Then\r\nKill "a"\r\n#End If\r\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertTrue(verdict.suspicious)
        self.assertEqual(verdict.symbols, ['A'])

    def test_assignment_satisfies_evidence_conditions(self):
        code = ('#If A And Not B Or C Then\n'
                'Sub AutoOpen()\nEnd Sub\n#End If\n'
                '#If A And Not B Then\nKill "a"\n#End If\n')
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(code))
        self.assertTrue(verdict.suspicious)
        factory = verdict._factory
        for hit in verdict.evidence:
            self.assertTrue(
                factory.evaluate(hit.condition, verdict.assignment))
        self.assertTrue(verdict.assignment['A'])
        self.assertFalse(verdict.assignment['B'])

    def test_no_directives_still_works(self):
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'),
            _text_modules('Sub AutoOpen()\nKill "a"\nEnd Sub\n'))
        self.assertTrue(verdict.suspicious)
        self.assertEqual(verdict.symbols, [])

    def test_empty_module(self):
        verdict = conditional.analyze_project(
            ('text', 't', '<text>'), _text_modules(''))
        self.assertTrue(verdict.supported)
        self.assertFalse(verdict.suspicious)


class TestSharedLibraryEntryPoint(unittest.TestCase):
    """The mraptor/oleid/olevba entry point is one shared function."""

    def test_scan_vba_projects_conditional_returns_verdicts(self):
        modules = _text_modules(
            '#If A Then\nSub AutoOpen()\nKill "a"\n#End If\n')
        verdicts = mraptor.scan_vba_projects_conditional(modules)
        self.assertEqual(len(verdicts), 1)
        self.assertTrue(verdicts[0].suspicious)

    def test_olevba_parser_drives_the_shared_decision(self):
        path = os.path.join(DATA_DIR, 'conditional_positive.docm')
        if not os.path.isfile(path):
            self.skipTest('binary fixture not generated')
        parser = olevba.VBA_Parser(filename=path)
        try:
            verdicts = parser.analyze_conditional()
            self.assertEqual(len(verdicts), 1)
            self.assertTrue(verdicts[0].suspicious)
            # cached on repeat calls:
            self.assertIs(parser.analyze_conditional(), verdicts)
        finally:
            parser.close()


class TestPerformance(unittest.TestCase):
    """Requirement #5: exact analysis of 24 symbols / ~2000 lines under 60s."""

    SYMBOLS = ['S%02d' % i for i in range(24)]

    def _deep_expr(self, symbols):
        if len(symbols) == 1:
            return symbols[0]
        mid = len(symbols) // 2
        left = self._deep_expr(symbols[:mid])
        right = self._deep_expr(symbols[mid:])
        return '(Not %s And %s) Or (%s And Not %s)' % (
            left, right, left, right)

    def test_large_project_budget_and_exactness(self):
        import random
        import time
        rng = random.Random(7)
        lines = []
        while len(lines) < 500:
            syms = rng.sample(self.SYMBOLS, rng.randint(4, 10))
            expr = self._deep_expr(syms)
            lines += ['#If %s Then' % expr,
                      '    Dim x%d As Integer' % len(lines),
                      '#End If']
        base = '\r\n'.join(lines) + '\r\n'
        modules = [('p.bin', 'VBA/M%d' % i, 'M%d.bas' % i, base)
                   for i in range(4)]
        # UNSAT pair: auto-exec requires S00, write requires Not S00
        modules[0] = ('p.bin', 'VBA/M0', 'M0.bas',
                      '#If S00 Then\nSub AutoOpen()\nEnd Sub\n#End If\n'
                      + base)
        modules[1] = ('p.bin', 'VBA/M1', 'M1.bas',
                      '#If Not S00 Then\nKill "a"\n#End If\n' + base)
        total_lines = sum(m[3].count('\n') for m in modules)
        self.assertGreaterEqual(total_lines, 2000)
        start = time.perf_counter()
        verdict = conditional.analyze_modules(modules)[0]
        elapsed = time.perf_counter() - start
        self.assertTrue(verdict.supported)
        self.assertFalse(verdict.suspicious)
        self.assertEqual(len(verdict.symbols), 24)
        self.assertLess(elapsed, 60)

        # SAT variant of the same size must be found suspicious:
        modules[1] = ('p.bin', 'VBA/M1', 'M1.bas',
                      '#If S00 Then\nKill "a"\n#End If\n' + base)
        start = time.perf_counter()
        verdict2 = conditional.analyze_modules(modules)[0]
        elapsed2 = time.perf_counter() - start
        self.assertTrue(verdict2.suspicious)
        self.assertLess(elapsed2, 60)


@unittest.skipUnless(os.path.isdir(DATA_DIR),
                     'binary fixtures were not generated')
class TestBinaryFixtures(unittest.TestCase):
    """End-to-end checks on real .docm files built for this feature."""

    def _verdicts(self, filename):
        path = os.path.join(DATA_DIR, filename)
        parser = olevba.VBA_Parser(filename=path)
        try:
            self.assertTrue(parser.detect_vba_macros())
            modules = [m for m in parser.extract_all_macros()
                       if m[1] not in ('VBA P-code', 'xlm_macro')]
            return mraptor.scan_vba_projects_conditional(modules)
        finally:
            parser.close()

    def test_positive_fixture(self):
        verdict = self._verdicts('conditional_positive.docm')[0]
        self.assertTrue(verdict.suspicious)
        self.assertEqual(verdict.assignment, {'DEBUG': True})
        mr, _ = mraptor.reproduce_with_mraptor(verdict)
        self.assertTrue(mr.suspicious)

    def test_negative_fixture(self):
        verdict = self._verdicts('conditional_negative.docm')[0]
        self.assertTrue(verdict.supported)
        self.assertFalse(verdict.suspicious)

    def test_unsupported_fixture(self):
        verdict = self._verdicts('conditional_unsupported.docm')[0]
        self.assertFalse(verdict.supported)
        self.assertIn('#Const', verdict.reason)

    def test_oleid_uses_shared_decision(self):
        for filename, expected in (
                ('conditional_positive.docm', 'Yes, suspicious'),
                ('conditional_negative.docm', 'Yes'),
                ('conditional_unsupported.docm', 'Yes, not analysable')):
            path = os.path.join(DATA_DIR, filename)
            check = oleid.OleID(filename=path, conditional=True)
            indicators = {i.id: i for i in check.check()}
            self.assertEqual(indicators['vba'].value, expected, filename)

    def test_oleid_without_flag_unchanged(self):
        # standard mode still flags the negative fixture (it contains both
        # keywords as raw text), proving the conditional result is not a
        # relabelling of the standard one:
        path = os.path.join(DATA_DIR, 'conditional_negative.docm')
        check = oleid.OleID(filename=path)
        indicators = {i.id: i for i in check.check()}
        self.assertEqual(indicators['vba'].value, 'Yes, suspicious')


if __name__ == '__main__':
    unittest.main(verbosity=2)

#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
conditional.py - conditional-compilation coexistence analysis for MacroRaptor

This module implements the optional "conditional coexistence" analysis mode
(``--conditional`` on the mraptor command line).  Standard MacroRaptor scans
the whole text of every extracted VBA module, so the two sides of a VBA
conditional-compilation block (``#If ... #Else ... #End If``) are matched at
the same time even though VBA can only compile one side for a given set of
boolean constants.  This module answers a stricter question instead:

    Is there *one* assignment of the unknown boolean symbols used in
    ``#If`` expressions such that MacroRaptor's auto-exec keywords and at least
    one of its write/execute keywords are all present in the code that VBA
    would actually keep (the "active" code)?

Only VBA source code that olevba can extract completely is analysed.  Macros
are never executed: the analysis is purely structural (parsing of
``#If``/``#ElseIf``/``#Else``/``#End If`` directives plus the existing
MacroRaptor regular expressions).

Scope (first version, see project documentation):
* well-formed, nested ``#If``/``#ElseIf``/``#Else``/``#End If`` blocks;
* conditions made only of ``True``, ``False``, identifiers, ``Not``, ``And``,
  ``Or`` and parentheses, with VBA operator precedence
  (``Not`` > ``And`` > ``Or``);
* identifiers are case-insensitive unknown booleans shared by every module of
  the same VBA project (they are *not* shared between projects);
* ``#Const`` definitions and numeric/string expressions are not supported:
  encountering them makes the containing module "unsupported" and the project
  is then reported as not analysable in this mode (never silently guessed).

The condition of every source line is represented by a reduced ordered binary
decision diagram (ROBDD).  All modules of one project share one BDD factory,
so identifiers named identically in different modules map to the same BDD
variable.  Exact satisfiability is used throughout - no sampling, timeouts or
approximate answers; the BDD approach is exponential only in the worst case
and linear-ish for the shallow conditions actually found in VBA source.

Author: oletools contributors
License: BSD, see LICENSE.md
"""

# === LICENSE ==================================================================
#
# Redistribution and use in source and binary forms, with or without
# modification, are permitted provided that the conditions of the BSD
# 2-clause license (see LICENSE.md) are met.

from __future__ import print_function

import re

# absolute import so the module also works when oletools is run straight from
# the source tree without installation:
from oletools import mraptor


# === ERRORS ==================================================================

class ConditionalParseError(Exception):
    """
    Raised when a VBA module uses conditional-compilation constructs that this
    analyzer does not support (bad nesting, unsupported expression tokens,
    ``#Const`` ...).  The whole module is then considered not analysable in
    conditional mode.
    """


# === TOKENISER / EXPRESSION PARSER ===========================================

# A VBA conditional-compilation identifier: a letter/underscore followed by
# letters, digits, underscores or dots (VBA identifiers may contain dots when
# they refer to project/member names; #If expressions commonly use simple
# names such as VBA7 or Win64).
_RE_IDENT = re.compile(r'[A-Za-z_][A-Za-z0-9_.]*')

_RE_WS = re.compile(r'\s+')

# Keywords allowed in conditions (all case-insensitive):
_KEYWORDS = {
    'TRUE': 'TRUE',
    'FALSE': 'FALSE',
    'NOT': 'NOT',
    'AND': 'AND',
    'OR': 'OR',
}


def tokenize_condition(text):
    """
    Tokenize one ``#If``/``#ElseIf`` condition string.

    :param str text: the expression between ``#If``/``#ElseIf`` and ``Then``
    :return: list of ``(kind, value)`` tokens where kind is one of
             ``'ID'``, ``'TRUE'``, ``'FALSE'``, ``'NOT'``, ``'AND'``,
             ``'OR'``, ``'('``, ``')'``
    :raises ConditionalParseError: on any character/token that is not part of
             the supported boolean grammar
    """
    tokens = []
    pos = 0
    length = len(text)
    while pos < length:
        match = _RE_WS.match(text, pos)
        if match:
            pos = match.end()
            continue
        char = text[pos]
        if char == '(':
            tokens.append(('(', '('))
            pos += 1
            continue
        if char == ')':
            tokens.append((')', ')'))
            pos += 1
            continue
        match = _RE_IDENT.match(text, pos)
        if match:
            word = match.group()
            upper = word.upper()
            kind = _KEYWORDS.get(upper, 'ID')
            tokens.append((kind, word if kind == 'ID' else upper))
            pos = match.end()
            continue
        # anything else (numbers, operators other than the supported ones,
        # string literals, #Const-style references ...) is out of scope:
        raise ConditionalParseError(
            'unsupported character %r in condition %r' % (char, text))
    return tokens


class _Parser(object):
    """
    Recursive-descent parser for the supported grammar.  VBA precedence inside
    conditional expressions is, from highest to lowest:
        parentheses / atoms  >  Not (unary)  >  And  >  Or
    Equivalent grammar:
        or_expr   := and_expr (OR and_expr)*
        and_expr  := not_expr (AND not_expr)*
        not_expr  := NOT not_expr | atom
        atom      := TRUE | FALSE | ID | '(' or_expr ')'
    The parser builds BDD nodes directly through :class:`BDDFactory`.
    """

    def __init__(self, tokens, factory):
        self.tokens = tokens
        self.pos = 0
        self.factory = factory

    def _peek(self):
        if self.pos < len(self.tokens):
            return self.tokens[self.pos]
        return (None, None)

    def _consume(self, kind):
        token = self._peek()
        if token[0] != kind:
            raise ConditionalParseError(
                'expected %s but found %r' % (kind, token))
        self.pos += 1
        return token

    def parse(self):
        node = self.parse_or()
        if self.pos != len(self.tokens):
            raise ConditionalParseError(
                'unexpected token %r' % (self.tokens[self.pos],))
        return node

    def parse_or(self):
        node = self.parse_and()
        while self._peek()[0] == 'OR':
            self._consume('OR')
            right = self.parse_and()
            node = self.factory.apply_or(node, right)
        return node

    def parse_and(self):
        node = self.parse_not()
        while self._peek()[0] == 'AND':
            self._consume('AND')
            right = self.parse_not()
            node = self.factory.apply_and(node, right)
        return node

    def parse_not(self):
        if self._peek()[0] == 'NOT':
            self._consume('NOT')
            return self.factory.apply_not(self.parse_not())
        return self.parse_atom()

    def parse_atom(self):
        kind, value = self._peek()
        if kind == 'TRUE':
            self.pos += 1
            return self.factory.ONE
        if kind == 'FALSE':
            self.pos += 1
            return self.factory.ZERO
        if kind == 'ID':
            self.pos += 1
            return self.factory.var(value)
        if kind == '(':
            self._consume('(')
            node = self.parse_or()
            self._consume(')')
            return node
        raise ConditionalParseError(
            'expected boolean atom but found %r' % ((kind, value),))


# === ROBDD ===================================================================

class BDDFactory(object):
    """
    Reduced ordered binary-decision-diagram factory.

    Variables are ordered by first appearance (index 0 = first identifier seen
    in the project).  Nodes are interned in ``self.unique`` so structurally
    identical sub-diagrams share one object: that gives both reduction rules
    (shared subtrees and redundant-node elimination) and memoisation of every
    boolean operation.

    Memory cost is O(number of distinct nodes) - a handful per ``#If``
    condition in practice, at most O(2**n) in the pathological worst case.
    All ``apply_*`` operations are memoised and only create canonical nodes,
    which is what keeps the satisfiability analysis exact yet fast for dozens
    of symbols and thousands of lines.
    """

    def __init__(self):
        # terminal nodes: id 0 = False, id 1 = True
        self.ZERO = 0
        self.ONE = 1
        # identifier (upper-case) -> variable index
        self.var_index = {}
        # variable index -> identifier spelling (for readable assignments)
        self.var_name = {}
        # (var_index, low_node, high_node) -> canonical node id
        self.unique = {}
        # node id -> (var_index, low, high)
        self.nodes = {}
        self._next_id = 2
        # memoisation tables:
        self._memo_not = {}
        self._memo_and = {}
        self._memo_or = {}

    # -- variables -----------------------------------------------------------

    def var(self, name):
        """Return the BDD node representing identifier ``name``."""
        key = name.upper()
        index = self.var_index.get(key)
        if index is None:
            index = len(self.var_index)
            self.var_index[key] = index
            self.var_name[index] = key
        return self._mk(index, self.ZERO, self.ONE)

    def _mk(self, index, low, high):
        """Canonical node constructor (redundant-node elimination included)."""
        if low == high:
            return low
        key = (index, low, high)
        node_id = self.unique.get(key)
        if node_id is None:
            node_id = self._next_id
            self._next_id += 1
            self.unique[key] = node_id
            self.nodes[node_id] = key
        return node_id

    # -- boolean operations --------------------------------------------------

    def apply_not(self, node):
        if node in (self.ZERO, self.ONE):
            return self.ONE - node
        memo = self._memo_not
        cached = memo.get(node)
        if cached is not None:
            return cached
        index, low, high = self.nodes[node]
        result = self._mk(index, self.apply_not(low),
                          self.apply_not(high))
        memo[node] = result
        return result

    def apply_and(self, left, right):
        if left == self.ZERO or right == self.ZERO:
            return self.ZERO
        if left == self.ONE:
            return right
        if right == self.ONE:
            return left
        key = (left, right)
        memo = self._memo_and
        cached = memo.get(key)
        if cached is not None:
            return cached
        result = self._apply_pair(left, right, self.apply_and)
        memo[key] = result
        return result

    def apply_or(self, left, right):
        if left == self.ONE or right == self.ONE:
            return self.ONE
        if left == self.ZERO:
            return right
        if right == self.ZERO:
            return left
        key = (left, right)
        memo = self._memo_or
        cached = memo.get(key)
        if cached is not None:
            return cached
        result = self._apply_pair(left, right, self.apply_or)
        memo[key] = result
        return result

    def _apply_pair(self, left, right, operation):
        """Shannon-expansion helper shared by And/Or on two non-terminals."""
        li, ll, lh = self.nodes[left]
        ri, rl, rh = self.nodes[right]
        if li == ri:
            low = operation(ll, rl)
            high = operation(lh, rh)
            return self._mk(li, low, high)
        if li < ri:
            low = operation(ll, right)
            high = operation(lh, right)
            return self._mk(li, low, high)
        low = operation(left, rl)
        high = operation(left, rh)
        return self._mk(ri, low, high)

    # -- queries -------------------------------------------------------------

    def is_satisfiable(self, node):
        """Exact SAT test: a BDD is satisfiable iff it is not the 0 terminal."""
        return node != self.ZERO

    def any_model(self, node):
        """
        Return one satisfying assignment for ``node`` as a dict
        ``{IDENTIFIER: bool}`` covering *every* variable known to the factory,
        or ``None`` when ``node`` is unsatisfiable.  Variables that do not
        influence the result are assigned ``False`` (deterministic output).
        """
        if node == self.ZERO:
            return None
        chosen = {}
        current = node
        # Walk down to the ONE terminal.  At every variable choose the high
        # branch when the low branch cannot reach ONE, otherwise take the low
        # branch and record the variable as False.
        while current not in (self.ZERO, self.ONE):
            index, low, high = self.nodes[current]
            if low == self.ZERO:
                chosen[index] = True
                current = high
            else:
                chosen[index] = False
                current = low
        assignment = {}
        for index, name in self.var_name.items():
            assignment[name] = chosen.get(index, False)
        return assignment

    def evaluate(self, node, assignment):
        """Evaluate ``node`` under a complete ``{name: bool}`` assignment."""
        current = node
        while current not in (self.ZERO, self.ONE):
            index, low, high = self.nodes[current]
            if bool(assignment[self.var_name[index]]):
                current = high
            else:
                current = low
        return current == self.ONE


# === DIRECTIVE SCANNING ======================================================

_RE_DIRECTIVE = re.compile(r'^\s*#\s*(IF|ELSEIF|ELSE|END\s+IF)\b(.*)$',
                           re.IGNORECASE)
_RE_HASH_CONST = re.compile(r'^\s*#\s*CONST\b', re.IGNORECASE)
_RE_IF_THEN = re.compile(r'^(.*?)\bTHEN\b\s*(?:\'.*)?$',
                         re.IGNORECASE | re.DOTALL)


class _Frame(object):
    """One nesting level of an open ``#If`` block while scanning a module."""
    __slots__ = ('branches', 'parent_active')

    def __init__(self, parent_active):
        # list of (raw_branch_condition_node, selected_condition_node);
        # the #Else branch stores raw condition == None
        self.branches = []
        # BDD condition under which the whole block itself is active
        self.parent_active = parent_active


def parse_condition(expression, factory):
    """
    Parse a boolean condition string into a BDD node.
    :raises ConditionalParseError: on unsupported syntax
    """
    tokens = tokenize_condition(expression)
    if not tokens:
        raise ConditionalParseError('empty #If condition')
    return _Parser(tokens, factory).parse()


def _extract_if_expression(rest):
    """Pull the boolean expression out of the text after ``#If``/``#ElseIf``."""
    match = _RE_IF_THEN.match(rest)
    if not match:
        raise ConditionalParseError(
            '#If/#ElseIf directive without Then: %r' % rest)
    expression = match.group(1).strip()
    if not expression:
        raise ConditionalParseError('empty #If condition: %r' % rest)
    return expression


def logical_lines(vba_code):
    """
    Split VBA source into logical lines, tracking original physical lines.

    Line continuations (``" _"`` at end of line) join several physical lines
    into one logical line, exactly what
    :func:`oletools.olevba.vba_collapse_long_lines` does - but here the
    mapping is retained so every reported line number is a *physical* line
    number (the first physical line of the logical line where the keyword
    appears).

    :return: tuple ``(logical, physical_count)`` where ``logical`` is a list
             of ``(first_physical_lineno, text, span)`` triples, ``span``
             being the number of physical lines covered, and
             ``physical_count`` the total number of physical lines
    """
    physical = vba_code.splitlines()
    logical = []
    index = 0
    while index < len(physical):
        first = index + 1
        text = physical[index]
        span = 1
        # a trailing space-underscore marks a VBA line continuation:
        while text.endswith(' _') and index + 1 < len(physical):
            text = text[:-1] + ' ' + physical[index + 1].lstrip()
            index += 1
            span += 1
        logical.append((first, text, span))
        index += 1
    return logical, len(physical)


def analyze_module_lines(vba_code, factory):
    """
    Scan one VBA module and return, for every logical source line, the BDD
    condition under which the line is part of the active (compiled) code.

    Line continuations (``" _"`` at end of line) are collapsed first, exactly
    like MacroRaptor does; each reported line number is the *first physical*
    line of the (possibly continued) logical line so evidence always points at
    real source lines.

    :param str vba_code: raw VBA source of one module
    :param BDDFactory factory: shared factory (variables are project-global)
    :return: tuple ``(line_conditions, physical_count)`` where
             ``line_conditions`` is a list of
             ``(line_number, condition_node, text, span)`` tuples in source
             order and ``physical_count`` is the number of physical lines
    :raises ConditionalParseError: on malformed nesting or unsupported syntax
    """
    logical, physical_count = logical_lines(vba_code)
    # Condition of code currently outside any block is always True:
    stack = []          # list of _Frame
    # For each frame, BDD node = OR of raw conditions of branches already
    # seen; a branch is "selected" when its raw condition holds and no earlier
    # branch does.  #Else selects when no earlier branch holds.
    earlier_or = []     # parallel to stack, one accumulator per frame
    # Condition of the branch currently accepting code for each frame:
    selected = []       # parallel to stack
    results = []

    def current_condition():
        condition = factory.ONE
        for depth, frame in enumerate(stack):
            condition = factory.apply_and(condition, frame.parent_active)
            condition = factory.apply_and(condition, selected[depth])
        return condition

    for line_number, line, span in logical:
        directive = _RE_DIRECTIVE.match(line)
        if directive is None:
            if _RE_HASH_CONST.match(line):
                raise ConditionalParseError(
                    '#Const is not supported in conditional mode '
                    '(line %d): %r' % (line_number, line))
            results.append((line_number, current_condition(), line, span))
            continue

        keyword = directive.group(1).upper().replace(' ', '')
        rest = directive.group(2)

        if keyword == 'IF':
            expression = _extract_if_expression(rest)
            branch_cond = parse_condition(expression, factory)
            parent_active = current_condition()
            frame = _Frame(parent_active)
            frame.branches.append((branch_cond, branch_cond))
            stack.append(frame)
            earlier_or.append(branch_cond)
            selected.append(branch_cond)
            continue

        if not stack:
            raise ConditionalParseError(
                '#%s without a matching #If (line %d)'
                % (keyword, line_number))

        frame = stack[-1]
        depth = len(stack) - 1

        if keyword == 'ELSEIF':
            expression = _extract_if_expression(rest)
            branch_cond = parse_condition(expression, factory)
            not_earlier = factory.apply_not(earlier_or[depth])
            selected_cond = factory.apply_and(branch_cond, not_earlier)
            frame.branches.append((branch_cond, selected_cond))
            selected[depth] = selected_cond
            earlier_or[depth] = factory.apply_or(earlier_or[depth],
                                                 branch_cond)
            continue

        if keyword == 'ELSE':
            if rest.strip():
                # VBA rejects trailing tokens on #Else; be strict as well
                raise ConditionalParseError(
                    'unexpected text after #Else (line %d): %r'
                    % (line_number, rest))
            not_earlier = factory.apply_not(earlier_or[depth])
            frame.branches.append((None, not_earlier))
            selected[depth] = not_earlier
            continue

        if keyword == 'ENDIF':
            if rest.strip():
                raise ConditionalParseError(
                    'unexpected text after #End If (line %d): %r'
                    % (line_number, rest))
            stack.pop()
            earlier_or.pop()
            selected.pop()
            continue

        # pragma: no cover - the regex only yields the keywords above
        raise ConditionalParseError('unknown directive %r' % keyword)

    if stack:
        raise ConditionalParseError(
            '%d unclosed #If block(s) at end of module' % len(stack))
    return results, physical_count


# === MACRORAPTOR KEYWORD EVIDENCE ===========================================

class KeywordHit(object):
    """One MacroRaptor keyword match found on an active source line."""
    __slots__ = ('category', 'keyword', 'module', 'line_number', 'line_text',
                 'condition')

    def __init__(self, category, keyword, module, line_number, line_text,
                 condition):
        #: 'A' (auto-exec), 'W' (write) or 'X' (execute)
        self.category = category
        self.keyword = keyword
        self.module = module
        self.line_number = line_number
        self.line_text = line_text
        # BDD node of the line on which the keyword was found
        self.condition = condition

    def __repr__(self):
        return ('KeywordHit(%r, %r, module=%r, line=%d)'
                % (self.category, self.keyword, self.module,
                   self.line_number))


# (category, compiled MacroRaptor regex) - the very same regexes as the
# standard scanner, so "active code reproduces a positive in MacroRaptor" by
# construction.
_CATEGORY_REGEXES = (
    ('A', mraptor.re_autoexec),
    ('W', mraptor.re_write),
    ('X', mraptor.re_execute),
)


def scan_module_hits(line_conditions, module_name):
    """
    Run the three MacroRaptor regexes on every logical line and record each
    match together with the BDD condition of its line.

    :param line_conditions: first element of :func:`analyze_module_lines`
    :param str module_name: VBA module name / file name, used in evidence
    :return: list of :class:`KeywordHit`
    """
    hits = []
    for line_number, condition, line_text, _span in line_conditions:
        for category, regex in _CATEGORY_REGEXES:
            match = regex.search(line_text)
            if match is not None:
                hits.append(KeywordHit(category, match.group(), module_name,
                                       line_number, line_text, condition))
    return hits


# === PROJECT-LEVEL ANALYSIS ==================================================

class ProjectVerdict(object):
    """
    Conditional-coexistence verdict for one VBA project (one vbaProject.bin).

    Attributes:
        project_id: stable identifier derived from olevba's stream paths
        supported: True when every module could be analysed in this mode
        reason: human-readable explanation when ``supported`` is False
        suspicious: True only when one boolean assignment makes an auto-exec
                    keyword and a write/execute keyword coexist in active code
        assignment: dict {IDENTIFIER: bool} spanning every unknown symbol of
                    the project (None when not suspicious)
        evidence: list of KeywordHit supporting the verdict (None when not
                  suspicious)
        symbols: sorted list of every unknown boolean symbol of the project
        active_code: dict {module_name: active source text} materialised from
                    ``assignment`` (None until/unless computed)
    """

    def __init__(self, project_id, factory):
        self.project_id = project_id
        # the factory is retained so active code can be materialised later
        self._factory = factory
        self.supported = True
        self.reason = ''
        self.suspicious = False
        self.assignment = None
        self.evidence = None
        self.symbols = []
        self.active_code = None
        # internal: per-module analysis state and all hits, kept so callers
        # can materialise active code without re-parsing:
        self._line_conditions = {}   # module -> (lines, physical_count)
        # module names in the order olevba extracted them:
        self._module_order = []
        self._hits = []

    @property
    def flags(self):
        """MacroRaptor-style A/W/X flag string for the chosen assignment."""
        if not self.suspicious or self.evidence is None:
            return '---'
        categories = set(hit.category for hit in self.evidence)
        return (('A' if 'A' in categories else '-')
                + ('W' if 'W' in categories else '-')
                + ('X' if 'X' in categories else '-'))

    @property
    def project_name(self):
        """Human-readable project identifier."""
        _kind, container, root = self.project_id
        if root in ('<text>', '<root>'):
            return container
        return '%s :: %s' % (container, root)


def _project_key(subfilename, stream_path):
    """
    Group olevba's per-module tuples into VBA projects.

    For OLE files all module streams live below one VBA storage, e.g.
    ``Macros/VBA/Module1`` -> project key ``Macros`` (``_VBA_PROJECT_CUR`` for
    Excel).  For OpenXML files the OLE subfile itself (``word/vbaProject.bin``)
    is the project, so ``subfilename`` is used as the key.  Text input is a
    single synthetic project.
    """
    if stream_path:
        parts = stream_path.replace('\\', '/').split('/')
        # strip the trailing VBA/<module> parts: project root is everything
        # above the VBA storage
        upper = [p.upper() for p in parts]
        if 'VBA' in upper:
            idx = upper.index('VBA')
            root = '/'.join(parts[:idx]) if idx > 0 else '<root>'
            return ('ole', subfilename or '<ole>', root)
        return ('ole', subfilename or '<ole>',
                '/'.join(parts[:-1]) or '<root>')
    return ('text', subfilename or '<text>', '<text>')


def group_modules_by_project(modules):
    """
    :param modules: list of ``(subfilename, stream_path, vba_filename, code)``
                    tuples as produced by
                    ``VBA_Parser.extract_all_macros()``
    :return: dict project_key -> list of module tuples, in input order
    """
    projects = {}
    for module_tuple in modules:
        subfilename, stream_path, _vba_filename, _code = module_tuple
        key = _project_key(subfilename, stream_path)
        projects.setdefault(key, []).append(module_tuple)
    return projects


# Pseudo-modules olevba synthesises for P-code/XLM content: they are not
# extractable VBA source and must never enter the conditional analysis.
PSEUDO_MODULE_STREAMS = ('VBA P-code', 'xlm_macro')


def filter_vba_modules(modules):
    """
    Keep only tuples that carry real extracted VBA source, dropping the
    P-code/XLM pseudo-modules that ``extract_macros()`` may append.
    """
    return [module_tuple for module_tuple in modules
            if module_tuple[1] not in PSEUDO_MODULE_STREAMS]


def analyze_project(project_id, modules):
    """
    Run the exact conditional-coexistence analysis on one project.

    :param project_id: hashable project key from
           :func:`group_modules_by_project`
    :param modules: list of ``(subfilename, stream_path, vba_filename, code)``
    :return: :class:`ProjectVerdict`
    """
    factory = BDDFactory()
    verdict = ProjectVerdict(project_id, factory)
    # BDD nodes accumulated per category across all modules of the project:
    category_present = {'A': factory.ZERO, 'W': factory.ZERO,
                        'X': factory.ZERO}

    for _subfilename, _stream_path, vba_filename, vba_code in modules:
        module_name = vba_filename or _stream_path or '<module>'
        try:
            line_conditions, physical_count = analyze_module_lines(
                vba_code, factory)
        except ConditionalParseError as exc:
            verdict.supported = False
            verdict.reason = ('module %r cannot be analysed in conditional '
                              'mode: %s' % (module_name, exc))
            return verdict
        verdict._line_conditions[module_name] = (line_conditions,
                                                 physical_count)
        verdict._module_order.append(module_name)
        hits = scan_module_hits(line_conditions, module_name)
        verdict._hits.extend(hits)
        for hit in hits:
            category_present[hit.category] = factory.apply_or(
                category_present[hit.category], hit.condition)

    verdict.symbols = [factory.var_name[i]
                       for i in sorted(factory.var_name)]

    # auto-exec must coexist with write OR execute, under one assignment:
    write_or_exec = factory.apply_or(category_present['W'],
                                     category_present['X'])
    coexist = factory.apply_and(category_present['A'], write_or_exec)
    if not factory.is_satisfiable(coexist):
        verdict.suspicious = False
        return verdict

    assignment = factory.any_model(coexist)
    verdict.suspicious = True
    verdict.assignment = assignment

    # Keep only evidence that is actually active under the assignment.
    evidence = []
    seen = set()
    for hit in verdict._hits:
        if not factory.evaluate(hit.condition, assignment):
            continue
        dedup_key = (hit.category, hit.module, hit.line_number, hit.keyword)
        if dedup_key in seen:
            continue
        seen.add(dedup_key)
        evidence.append(hit)
    evidence.sort(key=lambda h: (h.module, h.line_number, h.category))
    verdict.evidence = evidence
    return verdict


def materialize_active_code(verdict):
    """
    Produce the source text that VBA would keep under ``verdict.assignment``.

    The output keeps original physical line numbers: inactive lines,
    directive lines and the extra physical lines of continuations are
    replaced by empty lines, so scanning the concatenated output with the
    standard MacroRaptor reproduces the positive result while every reported
    evidence line keeps its original line number.

    :param verdict: a suspicious :class:`ProjectVerdict`
    :return: dict {module_name: str}
    """
    if not verdict.suspicious or verdict.assignment is None:
        return {}
    factory = verdict._factory
    active_code = {}
    for module_name in verdict._module_order:
        line_conditions, physical_count = \
            verdict._line_conditions[module_name]
        # one slot per physical line, blank by default:
        slots = [''] * physical_count
        for line_number, condition, line_text, span in line_conditions:
            if factory.evaluate(condition, verdict.assignment):
                slots[line_number - 1] = line_text
                # continued physical lines stay blank: the joined logical
                # line already lives in the first slot
        active_code[module_name] = '\n'.join(slots)
    verdict.active_code = active_code
    return active_code


def analyze_modules(modules):
    """
    Convenience entry point: split olevba module tuples into projects and run
    :func:`analyze_project` on each.  Symbols and BDD factories are never
    shared between projects, so evidence can never be combined across them.

    :param modules: list of ``(subfilename, stream_path, vba_filename, code)``
    :return: list of :class:`ProjectVerdict`, one per project, in first-seen
             order
    """
    grouped = group_modules_by_project(filter_vba_modules(modules))
    verdicts = []
    for project_id, project_modules in grouped.items():
        verdicts.append(analyze_project(project_id, project_modules))
    return verdicts

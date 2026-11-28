"""
Tests for oletools.embeddings: recursive embedded-object source graph.

Covers:
* the bytes-accepting library entry and recursive analysis of OLE in OOXML,
  OLE Package payloads and RTF objdata Packages (plain leaves not expanded),
* per-occurrence source chains (OOXML member, OLE stream path, RTF byte
  range) that distinguish same-name members and identical contents,
* parse-once reuse of identical container contents without merging
  occurrences or leaking parent paths,
* unfinished (damaged) recognized containers with sibling continuation and
  root-level summary, vs. unknown-format leaves ending normally,
* one shared occurrence identity across oleobj, rtfobj and OleID,
* read-only behaviour (sentinel files, no network, no extraction calls),
* unchanged behaviour of the existing interfaces when the mode is off.
"""

import io
import json
import os
import shutil
import socket
import struct
import tempfile
import unittest
import zipfile
from os.path import join

from tests.test_utils import DATA_BASE_DIR, call_and_capture
from tests.embeddings import builders

from oletools import embeddings, oleid, oleobj, rtfobj


# === helpers =================================================================

def kinds_of(report, kind):
    """All occurrences of a given content kind."""
    return [occ for occ in report if occ.content.kind == kind]


def parse_count(report, kind):
    """How often a kind was really parsed (parse-once proof)."""
    return sum(1 for entry in report.parse_log if entry['kind'] == kind)


# === 1+2: multilayer recursion and per-occurrence chains =====================

class TestMultilayer(unittest.TestCase):
    """Recursive analysis: RTF -> OLE1 Package -> OOXML -> OLE -> package."""

    @classmethod
    def setUpClass(cls):
        cls.rtf = builders.make_multilayer_rtf()
        cls.report = embeddings.analyze_bytes(cls.rtf, label='multi.rtf')

    def test_full_chain_kinds(self):
        """Every layer of the embedding relationship is found, in order."""
        report = self.report
        # the deepest occurrence is the text payload of the inner package
        leaf = kinds_of(report, embeddings.KIND_LEAF)[-1]
        chain = report.chain(leaf.id)
        kinds = [step['kind'] for step in chain]
        self.assertEqual(kinds, ['rtf', 'ole1', 'olepkg', 'ooxml', 'ole',
                                 'ole10native', 'leaf'])

    def test_each_layer_keeps_its_locator(self):
        """OOXML member, OLE stream path and RTF byte range are preserved."""
        report = self.report
        leaf = kinds_of(report, embeddings.KIND_LEAF)[-1]
        chain = report.chain(leaf.id)
        locators = [step['locator'] for step in chain]
        # RTF byte range within the RTF layer
        self.assertEqual(locators[1]['kind'], 'rtf-objdata')
        start, end = locators[1]['start'], locators[1]['end']
        self.assertTrue(0 < start < end <= len(self.rtf))
        # OLE 1.0 data section
        self.assertEqual(locators[2]['kind'], 'ole1-data')
        self.assertEqual(locators[2]['class_name'], 'Package')
        # package payload carrying the embedded file name as data
        self.assertEqual(locators[3]['kind'], 'package-payload')
        self.assertEqual(locators[3]['filename'],
                         'embedded-simple-2007.docx')
        # OOXML member
        self.assertEqual(locators[4]['kind'], 'ooxml-member')
        self.assertEqual(locators[4]['member'],
                         'word/embeddings/oleObject1.bin')
        # OLE stream path
        self.assertEqual(locators[5]['kind'], 'ole-stream')
        self.assertEqual(locators[5]['path'], ['\x01Ole10Native'])
        # inner OLE Package payload
        self.assertEqual(locators[6]['kind'], 'package-payload')
        self.assertEqual(locators[6]['filename'], 'simple-text-file.txt')
        self.assertEqual(locators[6]['src_path'],
                         r'C:\Users\user\Documents\simple-text-file.txt')

    def test_plain_leaf_not_expanded(self):
        """The text payload is an unknown-format leaf: recorded, complete,
        and not expanded into anything."""
        report = self.report
        leaves = kinds_of(report, embeddings.KIND_LEAF)
        # the emf image member and the text payload
        self.assertEqual(len(leaves), 2)
        for leaf in leaves:
            self.assertEqual(leaf.content.status, embeddings.STATUS_COMPLETE)
            self.assertEqual(leaf.children, [])
        self.assertEqual(report.status, embeddings.STATUS_COMPLETE)
        self.assertEqual(report.summary['unfinished'], [])

    def test_root_summary_counts(self):
        """The root summary reflects the whole descendant graph."""
        summary = self.report.summary
        self.assertEqual(summary['status'], 'complete')
        self.assertEqual(summary['containers'], 3)   # rtf, ooxml, ole
        self.assertEqual(summary['wrappers'], 3)     # ole1, olepkg, ole10native
        self.assertEqual(summary['leaves'], 2)
        self.assertEqual(summary['unfinished'], [])

    def test_every_occurrence_chain_roundtrips(self):
        """Querying ANY occurrence rebuilds its complete container chain."""
        report = self.report
        for occ in report:
            chain = report.chain(occ.id)
            # chain starts at the root and ends at the occurrence itself
            self.assertEqual(chain[0]['locator']['kind'], 'root')
            self.assertEqual(chain[-1]['id'], occ.id)
            self.assertEqual(len(chain), occ.depth + 1)
            # and the formatted chain mentions each layer's locator
            text = report.format_chain(occ.id)
            self.assertIn(str(occ.locator), text)


# === 2: same-name members and identical content at several places ============

class TestOccurrenceIdentity(unittest.TestCase):
    """Same-name members and identical contents stay distinguishable."""

    def test_same_name_zip_members(self):
        """Two zip members with the SAME name are two distinct occurrences."""
        ole_bin = builders.ole_object_bin()
        data = builders.make_zip([
            ('word/embeddings/oleObject1.bin', ole_bin),
            ('word/embeddings/oleObject1.bin', b'not an ole file at all'),
        ])
        report = embeddings.analyze_bytes(data, label='dup-names.zip')
        members = [occ for occ in report
                   if occ.locator.kind == 'ooxml-member'
                   and occ.locator.member == 'word/embeddings/oleObject1.bin']
        self.assertEqual(len(members), 2)
        # distinguished by ordinal, with independent contents and chains
        self.assertEqual(sorted(occ.locator.ordinal for occ in members),
                         [0, 1])
        self.assertNotEqual(members[0].content.kind, members[1].content.kind)
        self.assertNotEqual(report.format_chain(members[0].id),
                            report.format_chain(members[1].id))
        # the OLE member was still analysed recursively
        ole_occ = [occ for occ in members
                   if occ.content.kind == embeddings.KIND_OLE]
        self.assertEqual(len(ole_occ), 1)
        self.assertTrue(ole_occ[0].children)

    def test_same_name_in_different_parents(self):
        """Members with the same name in different sub-documents are told
        apart by their parent chains."""
        docx = builders.docx_bytes()
        # two identical packages, each containing the same docx
        rtf = builders.make_rtf([
            builders.make_ole1_package(docx, 'same.docx'),
            builders.make_ole1_package(docx, 'same.docx'),
        ])
        report = embeddings.analyze_bytes(rtf, label='two-parents.rtf')
        members = [occ for occ in report
                   if occ.locator.kind == 'ooxml-member'
                   and occ.locator.member == 'word/embeddings/oleObject1.bin']
        self.assertEqual(len(members), 2)
        chains = set(report.format_chain(occ.id) for occ in members)
        self.assertEqual(len(chains), 2)  # distinct full chains
        # same content node, though (parsed once)
        self.assertEqual(members[0].content.key, members[1].content.key)


# === 3: parse-once reuse =====================================================

class TestParseOnce(unittest.TestCase):
    """Identical contents are parsed once; occurrences are never merged."""

    @classmethod
    def setUpClass(cls):
        docx = builders.docx_bytes()
        # the same sub-document embedded twice, in two identical OLE 1.0
        # packages inside one RTF
        ole1 = builders.make_ole1_package(docx, 'same.docx')
        cls.rtf = builders.make_rtf([ole1, ole1])
        cls.report = embeddings.analyze_bytes(cls.rtf, label='dup.rtf')

    def test_real_parse_counts(self):
        """Each distinct content was parsed exactly once."""
        report = self.report
        # one parse per unique content: rtf, ole1, olepkg, ooxml, ole,
        # ole10native - and nothing else
        self.assertEqual(len(report.parse_log), 6)
        for kind in (embeddings.KIND_RTF, embeddings.KIND_OLE1,
                     embeddings.KIND_OLEPKG, embeddings.KIND_OOXML,
                     embeddings.KIND_OLE, embeddings.KIND_OLE10NATIVE):
            self.assertEqual(parse_count(report, kind), 1,
                             'kind %s parsed more than once' % kind)
        # reuses happened instead of parses
        self.assertEqual(report.summary['cache_hits'], 7)

    def test_occurrences_not_merged(self):
        """Both embedding locations appear, with their own names/ranges."""
        report = self.report
        objdatas = kinds_of(report, embeddings.KIND_OLE1)
        self.assertEqual(len(objdatas), 2)
        ranges = set((occ.locator.start, occ.locator.end)
                     for occ in objdatas)
        self.assertEqual(len(ranges), 2)  # distinct RTF byte ranges
        # every content level below appears twice as occurrences...
        self.assertEqual(len(kinds_of(report, embeddings.KIND_OOXML)), 2)
        self.assertEqual(len(kinds_of(report, embeddings.KIND_OLE)), 2)
        self.assertEqual(len(kinds_of(report, embeddings.KIND_OLE10NATIVE)),
                         2)
        # ...but shares one content node per level
        ooxmls = kinds_of(report, embeddings.KIND_OOXML)
        self.assertIs(ooxmls[0].content, ooxmls[1].content)

    def test_no_parent_path_leakage(self):
        """The reused parse does not carry the first parent path into the
        second location: each occurrence's chain goes through its own
        ancestor occurrence."""
        report = self.report
        objdatas = kinds_of(report, embeddings.KIND_OLE1)
        first, second = objdatas
        # find the ooxml occurrence below each of the two objdata objects
        for parent, other in ((first, second), (second, first)):
            descendant = None
            stack = list(parent.children)
            while stack:
                occ = stack.pop()
                if occ.content.kind == embeddings.KIND_OOXML:
                    descendant = occ
                    break
                stack.extend(occ.children)
            self.assertIsNotNone(descendant)
            chain_ids = [step['id'] for step in report.chain(descendant.id)]
            self.assertIn(parent.id, chain_ids)
            self.assertNotIn(other.id, chain_ids)

    def test_rtf_parser_runs_once_per_unique_rtf(self):
        """The expensive RTF scan itself is also done only once."""
        inner_rtf = builders.make_rtf(
            [builders.make_ole1_package(b'inner payload', 'inner.txt')])
        # embed the SAME inner rtf twice as package payloads of an outer rtf
        outer = builders.make_rtf([
            builders.make_ole1_package(inner_rtf, 'a.rtf'),
            builders.make_ole1_package(inner_rtf, 'b.rtf'),
        ])
        created = []
        real_parser_class = embeddings.RtfObjParser

        class CountingParser(real_parser_class):
            def __init__(self, data):
                created.append(len(data))
                super(CountingParser, self).__init__(data)

        original = embeddings.RtfObjParser
        embeddings.RtfObjParser = CountingParser
        try:
            report = embeddings.analyze_bytes(outer, label='outer.rtf')
        finally:
            embeddings.RtfObjParser = original
        # two distinct RTF contents (outer + inner) => exactly 2 scans,
        # although the inner RTF appears twice in the occurrence tree
        self.assertEqual(len(created), 2)
        rtf_occurrences = kinds_of(report, embeddings.KIND_RTF)
        self.assertEqual(len(rtf_occurrences), 3)  # root + 2 identical
        self.assertIs(rtf_occurrences[1].content, rtf_occurrences[2].content)


# === 4: damaged containers vs unknown leaves =================================

class TestDamagedContainers(unittest.TestCase):
    """Damaged recognized containers are unfinished; siblings continue."""

    def test_truncated_ooxml_root(self):
        """A truncated zip is recognized as ooxml and marked unfinished."""
        docx = builders.docx_bytes()
        report = embeddings.analyze_bytes(docx[:len(docx) // 2],
                                          label='truncated.docx')
        self.assertEqual(report.root.content.kind, embeddings.KIND_OOXML)
        self.assertEqual(report.root.content.status,
                         embeddings.STATUS_UNFINISHED)
        self.assertTrue(report.root.content.error)
        summary = report.summary
        self.assertEqual(summary['status'], 'unfinished')
        self.assertEqual(len(summary['unfinished']), 1)
        self.assertEqual(summary['unfinished'][0]['occurrence'],
                         report.root.id)

    def test_truncated_ole_member_siblings_continue(self):
        """Truncated OLE member: unfinished with reason + affected source;
        the good sibling is still fully analysed; root summary reflects it."""
        report = embeddings.analyze_bytes(builders.make_mixed_zip(
            truncated=True), label='mixed.zip')
        # the truncated member is unfinished, with a reason
        truncated = kinds_of(report, embeddings.KIND_OLE)[0]
        self.assertEqual(truncated.locator.member,
                         'word/embeddings/oleObject1.bin')
        self.assertTrue(truncated.is_unfinished)
        self.assertIn('truncated', truncated.content.error)
        # the good sibling was analysed down to the text payload
        good = kinds_of(report, embeddings.KIND_OLE)[1]
        self.assertFalse(good.is_unfinished)
        leaves = kinds_of(report, embeddings.KIND_LEAF)
        self.assertEqual(len(leaves), 1)
        self.assertEqual(leaves[0].locator.filename, 'simple-text-file.txt')
        # root summary: unfinished descendant, NOT "no embedded objects"
        summary = report.summary
        self.assertEqual(summary['status'], 'unfinished')
        self.assertGreater(summary['embedded_objects'], 0)
        self.assertEqual(len(summary['unfinished']), 1)
        entry = summary['unfinished'][0]
        self.assertEqual(entry['occurrence'], truncated.id)
        self.assertIn('truncated', entry['error'])
        # the affected source is given as a full chain from the root
        kinds = [loc['kind'] for loc in entry['chain']]
        self.assertEqual(kinds, ['root', 'ooxml-member'])
        # and the root occurrence carries the rollup count
        self.assertEqual(report.root.subtree_unfinished, 1)

    def test_truncated_ole1_in_rtf(self):
        """A cut OLE 1.0 object in RTF objdata is unfinished; the good
        objdata sibling is still analysed."""
        good = builders.make_ole1_package(b'hello payload', 'good.txt')
        bad = good[:20]  # cut inside the OLE 1.0 header
        rtf = builders.make_rtf([bad, good])
        report = embeddings.analyze_bytes(rtf, label='damaged.rtf')
        objdatas = kinds_of(report, embeddings.KIND_OLE1)
        self.assertEqual(len(objdatas), 2)
        bad_occ, good_occ = objdatas
        self.assertTrue(bad_occ.is_unfinished)
        self.assertTrue(bad_occ.content.error)
        self.assertFalse(good_occ.is_unfinished)
        self.assertEqual(report.summary['status'], 'unfinished')
        self.assertEqual(len(report.summary['unfinished']), 1)

    def test_truncated_package_stream(self):
        """An Ole10Native stream cut short inside an OLE container makes the
        package wrapper unfinished, not the whole analysis."""
        # build a package stream, then truncate it inside the OLE container
        # by cutting the declared payload short
        payload = builders.simple_text_payload()
        native = builders.make_native_stream(payload, 'cut.txt')
        # cut the stream in the middle of the payload but keep the declared
        # size: the wrapper parse detects the short payload
        cut = native[:-10]
        ole1 = builders.make_ole1(cut, class_name=b'Package')
        # note: make_ole1 declares len(cut) as data size, so the OLE1 object
        # itself is consistent; the OleNativeStream inside is what is short
        rtf = builders.make_rtf([ole1])
        report = embeddings.analyze_bytes(rtf, label='cut.rtf')
        packages = kinds_of(report, embeddings.KIND_OLEPKG)
        self.assertEqual(len(packages), 1)
        self.assertTrue(packages[0].is_unfinished)
        self.assertIn('payload', packages[0].content.error)
        self.assertEqual(report.summary['status'], 'unfinished')

    def test_unknown_leaf_ends_normally(self):
        """An unknown-format payload is a plain leaf: complete, not
        expanded, and does not make anything unfinished."""
        payload = b'This is just some unknown binary content \x00\x01\x02'
        rtf = builders.make_rtf([
            builders.make_ole1_package(payload, 'unknown.bin')])
        report = embeddings.analyze_bytes(rtf, label='leaf.rtf')
        leaves = kinds_of(report, embeddings.KIND_LEAF)
        self.assertEqual(len(leaves), 1)
        self.assertEqual(leaves[0].content.status, embeddings.STATUS_COMPLETE)
        self.assertEqual(leaves[0].children, [])
        self.assertEqual(report.summary['status'], 'complete')
        self.assertEqual(report.summary['unfinished'], [])

    def test_empty_and_unknown_inputs_are_plain_leaves(self):
        """Empty and unrecognized inputs end normally with no objects."""
        for data in (b'', b'plain text, definitely not a container'):
            report = embeddings.analyze_bytes(data, label='input')
            self.assertEqual(report.root.content.kind, embeddings.KIND_LEAF)
            self.assertEqual(report.summary['status'], 'complete')
            self.assertEqual(report.summary['embedded_objects'], 0)


# === 5: one occurrence identity across oleobj, rtfobj and OleID ==============

class TestSharedIdentity(unittest.TestCase):
    """oleobj/rtfobj enumeration and OleID's summary share one identity."""

    @classmethod
    def setUpClass(cls):
        cls.temp_dir = tempfile.mkdtemp(prefix='oletools-embeddings-')
        cls.damaged_zip = join(cls.temp_dir, 'damaged.zip')
        with open(cls.damaged_zip, 'wb') as handle:
            handle.write(builders.make_mixed_zip(truncated=True))
        cls.fixed_zip = join(cls.temp_dir, 'fixed.zip')
        with open(cls.fixed_zip, 'wb') as handle:
            handle.write(builders.make_mixed_zip(truncated=False))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.temp_dir)

    def test_tools_report_same_occurrence_identity(self):
        """The unfinished occurrence id and chain are identical in the
        library report and in the oleobj/rtfobj/oleid CLI outputs."""
        with open(self.damaged_zip, 'rb') as handle:
            data = handle.read()
        report = embeddings.analyze_bytes(data, label=self.damaged_zip)
        entry = report.summary['unfinished'][0]
        occ_id = entry['occurrence']
        chain_text = report.format_chain(occ_id)

        out_oleobj, _ = call_and_capture(
            'oletools.oleobj', ['--embeddings', self.damaged_zip],
            accept_nonzero_exit=True)
        out_rtfobj, _ = call_and_capture(
            'oletools.rtfobj', ['--embeddings', self.damaged_zip],
            accept_nonzero_exit=True)
        out_oleid, _ = call_and_capture(
            'oletools.oleid', ['--json', '--embeddings', self.damaged_zip],
            exclude_stderr=True)
        document = json.loads(out_oleid)

        # oleobj and rtfobj print the same tree: same occurrence id, chain
        # and error for the damaged member
        for output in (out_oleobj, out_rtfobj):
            self.assertIn('#%d ' % occ_id, output)
            self.assertIn(chain_text.split(' :: ')[-1], output)
            self.assertIn('UNFINISHED', output)
        # oleid's JSON summary names the same occurrence and error
        emb = document['embeddings']
        self.assertEqual(emb['status'], 'unfinished')
        json_entry = emb['summary']['unfinished'][0]
        self.assertEqual(json_entry['occurrence'], occ_id)
        self.assertEqual(json_entry['error'], entry['error'])
        # and the summary indicators come from the same graph
        indicators = dict((ind['id'], ind['value'])
                          for ind in document['indicators'])
        self.assertEqual(indicators['embedded_unfinished'], 1)
        self.assertEqual(indicators['embedded_objects'],
                         report.summary['embedded_objects'])

    def test_fixing_child_changes_library_and_cli_together(self):
        """After fixing the damaged member, both the library result and the
        oleid CLI summary change: one source of truth, no bypass scanner."""
        results = {}
        for path in (self.damaged_zip, self.fixed_zip):
            with open(path, 'rb') as handle:
                report = embeddings.analyze_bytes(handle.read(), label=path)
            out, _ = call_and_capture(
                'oletools.oleid', ['--json', '--embeddings', path],
                exclude_stderr=True)
            document = json.loads(out)
            indicators = dict((ind['id'], ind['value'])
                              for ind in document['indicators'])
            results[path] = (report, indicators,
                             document['embeddings']['status'])
        damaged, fixed = results[self.damaged_zip], results[self.fixed_zip]
        # damaged: unfinished everywhere
        self.assertEqual(damaged[0].summary['status'], 'unfinished')
        self.assertEqual(damaged[1]['embedded_unfinished'], 1)
        self.assertEqual(damaged[2], 'unfinished')
        # fixed: complete everywhere
        self.assertEqual(fixed[0].summary['status'], 'complete')
        self.assertEqual(fixed[1]['embedded_unfinished'], 0)
        self.assertEqual(fixed[2], 'complete')
        # in each state the CLI summary matches the library result exactly
        # (one source of truth), and both change together when the child is
        # fixed: the repaired member now contributes its own descendants
        for report, indicators, _ in (damaged, fixed):
            self.assertEqual(indicators['embedded_objects'],
                             report.summary['embedded_objects'])
        self.assertLess(damaged[0].summary['embedded_objects'],
                        fixed[0].summary['embedded_objects'])


# === 6: read-only analysis ===================================================

class TestReadOnly(unittest.TestCase):
    """The new mode never writes files, reads external files or networks."""

    def setUp(self):
        self.temp_dir = tempfile.mkdtemp(prefix='oletools-embeddings-ro-')
        self.sentinel = join(self.temp_dir, 'sentinel.txt')
        with open(self.sentinel, 'w') as handle:
            handle.write('ORIGINAL SENTINEL CONTENT')
        subdir = join(self.temp_dir, 'subdir')
        os.mkdir(subdir)
        self.sentinel2 = join(subdir, 'sentinel2.txt')
        with open(self.sentinel2, 'w') as handle:
            handle.write('SECOND SENTINEL')

    def tearDown(self):
        shutil.rmtree(self.temp_dir)

    def _snapshot(self):
        snap = {}
        for base, dirs, files in os.walk(self.temp_dir):
            for name in files:
                path = join(base, name)
                with open(path, 'rb') as handle:
                    snap[path] = (os.path.getsize(path),
                                  handle.read())
        return snap

    def _make_evil_input(self):
        """A package whose names/paths try hard to escape: traversal,
        absolute paths and URLs. They must be treated as pure data."""
        ole1 = builders.make_ole1_package(
            b'evil payload',
            filename='..\\..\\..\\sentinel.txt',
            src_path='http://169.254.169.254/latest/meta-data/evil.exe',
            temp_path='..\\..\\subdir\\sentinel2.txt')
        return builders.make_rtf([ole1])

    def test_no_filesystem_writes(self):
        """Sentinel files and the directory tree are untouched."""
        before = self._snapshot()
        report = embeddings.analyze_bytes(self._make_evil_input(),
                                          label='evil.rtf')
        # the hostile names were kept as data
        packages = kinds_of(report, embeddings.KIND_OLEPKG)
        self.assertEqual(packages[0].content.meta['filename'],
                         '..\\..\\..\\sentinel.txt')
        self.assertEqual(self._snapshot(), before)

    def test_no_extraction_and_no_network(self):
        """The analysis never calls the dump-to-disk extractors and never
        opens a socket."""
        def forbidden(*args, **kwargs):
            raise AssertionError('extraction/network must not be used')

        before = self._snapshot()
        saved = [(oleobj, 'process_file', oleobj.process_file),
                 (rtfobj, 'process_file', rtfobj.process_file),
                 (socket, 'socket', socket.socket)]
        try:
            oleobj.process_file = forbidden
            rtfobj.process_file = forbidden
            socket.socket = forbidden
            report = embeddings.analyze_bytes(self._make_evil_input(),
                                              label='evil.rtf')
            self.assertEqual(report.summary['embedded_objects'], 3)
        finally:
            for module, name, original in saved:
                setattr(module, name, original)
        self.assertEqual(self._snapshot(), before)

    def test_cli_embeddings_mode_writes_nothing(self):
        """oleobj/rtfobj --embeddings do not extract anything either."""
        sample = join(self.temp_dir, 'evil.rtf')
        with open(sample, 'wb') as handle:
            handle.write(self._make_evil_input())
        before = self._snapshot()
        for module in ('oletools.oleobj', 'oletools.rtfobj'):
            call_and_capture(module, ['--embeddings', sample],
                             accept_nonzero_exit=True)
        self.assertEqual(self._snapshot(), before)


# === 7: existing behaviour unchanged when the mode is off ====================

class TestBackwardsCompat(unittest.TestCase):
    """Without the new flag, everything behaves exactly as before."""

    EXPECTED_INDICATOR_IDS = ['ftype', 'container', 'appname', 'codepage',
                              'author', 'encrypted', 'vba', 'xlm',
                              'ext_rels', 'ObjectPool', 'flash']

    def test_oleid_indicators_unchanged_by_default(self):
        """Default OleID produces the same indicator set as before."""
        path = join(DATA_BASE_DIR, 'oleobj', 'embedded-simple-2007.doc')
        with open(path, 'rb') as handle:
            data = handle.read()
        for kwargs in ({}, {'conditional': True}):
            identifier = oleid.OleID(filename=path, data=data, **kwargs)
            indicators = identifier.check()
            self.assertEqual([ind.id for ind in indicators],
                             self.EXPECTED_INDICATOR_IDS)
            self.assertIsNone(identifier.embedding_report)

    def test_oleid_embeddings_adds_indicators_when_enabled(self):
        """With embeddings=True, two indicators are appended and the report
        is available - the other indicators stay in place."""
        path = join(DATA_BASE_DIR, 'oleobj', 'embedded-simple-2007.doc')
        with open(path, 'rb') as handle:
            data = handle.read()
        identifier = oleid.OleID(filename=path, data=data, embeddings=True)
        indicators = identifier.check()
        ids = [ind.id for ind in indicators]
        self.assertEqual(ids[:len(self.EXPECTED_INDICATOR_IDS)],
                         self.EXPECTED_INDICATOR_IDS)
        self.assertEqual(ids[len(self.EXPECTED_INDICATOR_IDS):],
                         ['embedded_objects', 'embedded_unfinished'])
        self.assertIsNotNone(identifier.embedding_report)
        values = dict((ind.id, ind.value) for ind in indicators)
        self.assertEqual(values['embedded_objects'], 2)  # stream + payload
        self.assertEqual(values['embedded_unfinished'], 0)

    def test_oleid_json_output(self):
        """oleid --json emits a clean JSON document of the indicators."""
        path = join(DATA_BASE_DIR, 'oleobj', 'embedded-simple-2007.doc')
        out, ret = call_and_capture('oletools.oleid', ['--json', path],
                                    exclude_stderr=True)
        self.assertEqual(ret, 0)
        document = json.loads(out)  # must parse: no banner on stdout
        self.assertEqual(document['filename'], path)
        ids = [ind['id'] for ind in document['indicators']]
        self.assertEqual(ids, self.EXPECTED_INDICATOR_IDS)
        self.assertNotIn('embeddings', document)  # not enabled: no section

    def test_oleid_json_with_embeddings(self):
        """oleid --json --embeddings adds the graph to the JSON document."""
        path = join(DATA_BASE_DIR, 'oleobj', 'embedded-simple-2007.doc')
        out, ret = call_and_capture(
            'oletools.oleid', ['--json', '--embeddings', path],
            exclude_stderr=True)
        self.assertEqual(ret, 0)
        document = json.loads(out)
        ids = [ind['id'] for ind in document['indicators']]
        self.assertEqual(ids, self.EXPECTED_INDICATOR_IDS +
                         ['embedded_objects', 'embedded_unfinished'])
        emb = document['embeddings']
        self.assertEqual(emb['status'], 'complete')
        self.assertEqual(emb['summary']['embedded_objects'], 2)
        # occurrence identities are present and form the chain
        by_id = dict((occ['id'], occ) for occ in emb['occurrences'])
        leaf = [occ for occ in emb['occurrences']
                if occ['kind'] == 'leaf'][0]
        self.assertEqual(by_id[leaf['parent']]['kind'], 'ole10native')
        self.assertEqual(by_id[leaf['parent']]['locator']['path'],
                         ['ObjectPool', '_1577691201', '\x01Ole10Native'])

    def test_oleobj_extraction_unchanged(self):
        """The classic oleobj extraction interface is untouched: calling it
        still dumps the embedded file to disk like before."""
        output_dir = tempfile.mkdtemp(prefix='oletools-oleobj-classic-')
        try:
            path = join(DATA_BASE_DIR, 'oleobj',
                        'sample_with_calc_embedded.doc')
            err_stream, err_dumping, did_dump = oleobj.process_file(
                path, None, output_dir=output_dir)
            self.assertTrue(did_dump)
            self.assertFalse(err_stream)
            self.assertFalse(err_dumping)
            self.assertTrue(os.path.isfile(
                join(output_dir,
                     'sample_with_calc_embedded.doc_calc.exe')))
        finally:
            shutil.rmtree(output_dir)

    def test_rtfobj_recognition_unchanged(self):
        """RtfObjParser still recognizes objects exactly as before."""
        data = builders.fixture_bytes('rtfobj/issue_251.rtf')
        parser = rtfobj.RtfObjParser(data)
        parser.parse()
        self.assertEqual(len(parser.objects), 1)
        self.assertFalse(parser.objects[0].is_ole)


# === 8: depth limits, deep nesting, chain queries ============================

class TestLimitsAndQueries(unittest.TestCase):
    """Deep nesting, safety limits and single-chain queries."""

    def _make_deep(self, levels):
        """Nest `levels` RTF+OLE1+Package wrappers around a text payload."""
        payload = b'deep innermost payload'
        for index in range(levels):
            ole1 = builders.make_ole1_package(payload,
                                              'level-%d.txt' % index)
            payload = builders.make_rtf([ole1])
        return payload

    def test_deep_nesting(self):
        """Ten nesting levels are followed to the innermost leaf."""
        data = self._make_deep(10)
        report = embeddings.analyze_bytes(data, label='deep.rtf')
        deepest = max(report.occurrences, key=lambda occ: occ.depth)
        # each level adds 3 occurrences (ole1, olepkg, payload-as-rtf);
        # the innermost text payload sits 3 levels below the last rtf
        self.assertEqual(deepest.depth, 3 * 10)
        self.assertEqual(deepest.content.kind, embeddings.KIND_LEAF)
        self.assertEqual(report.summary['status'], 'complete')
        # one parse per unique content, nothing repeated
        self.assertEqual(len(report.parse_log),
                         report.summary['unique_contents'] - 1)

    def test_max_depth_stops_expansion(self):
        """With a low max_depth, deeper contents are not even parsed."""
        data = self._make_deep(10)
        report = embeddings.analyze_bytes(data, label='deep.rtf',
                                          max_depth=4)
        deepest = max(report.occurrences, key=lambda occ: occ.depth)
        self.assertEqual(deepest.depth, 4)
        # occurrences at the depth limit that had more to give are noted
        noted = [occ for occ in report.occurrences
                 if any('max analysis depth' in note
                        for note in occ.notes)]
        self.assertTrue(noted)
        # contents at depths 0..4 were parsed (rtf, ole1, olepkg, rtf,
        # ole1); nothing from depth 5 downwards
        self.assertEqual(len(report.parse_log), 5)

    def test_chain_query_without_full_path_table(self):
        """A single chain query touches only its own ancestors (O(depth)):
        the report stores no precomputed root-to-leaf path table."""
        data = self._make_deep(6)
        report = embeddings.analyze_bytes(data, label='deep.rtf')
        # the report object only holds the occurrence list and content map;
        # chains are rebuilt on demand from parent pointers
        self.assertFalse(hasattr(report, 'paths'))
        self.assertFalse(hasattr(report, 'path_table'))
        deepest = max(report.occurrences, key=lambda occ: occ.depth)
        chain = report.chain(deepest.id)
        self.assertEqual(len(chain), deepest.depth + 1)
        self.assertEqual(chain[-1]['id'], deepest.id)
        # every step's parent is the previous step
        for prev, curr in zip(chain, chain[1:]):
            self.assertEqual(report.occurrence(curr['id']).parent.id,
                             prev['id'])


if __name__ == '__main__':
    unittest.main()

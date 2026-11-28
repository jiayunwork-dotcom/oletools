#!/usr/bin/env python
"""
embeddings.py

Recursive embedded-object analysis for MS Office file formats.

This module builds a *source graph* for embedded objects: starting from the
bytes of one input document it follows the embedding relationships down to
every embedded object, recursively:

* OLE containers (CFB files) inside OOXML/zip packages (e.g.
  ``word/embeddings/oleObject1.bin`` in a .docx),
* OLE Package (a.k.a. Ole10Native) payloads inside OLE containers,
* OLE 1.0 objects and OLE Packages found in RTF ``\\objdata`` destinations,
* and, recursively, any container found as the payload of an OLE Package.

Plain leaves (content that is not a recognized container) are recorded but
not expanded.

Design (see doc/embeddings_graph.md for the full discussion):

* A **ContentNode** is the parse result of one distinct byte content with one
  container kind, keyed by ``(kind, sha256)``.  Identical bytes of the same
  container kind are parsed only once per analysis, no matter how often or
  where they appear.
* An **Occurrence** is one appearance of a content at a given place inside a
  parent container.  Occurrences form a tree: each one knows its parent, its
  locator (OOXML member, OLE stream path, RTF byte range, OLE 1.0 data
  section, OLE Package payload) and its content node.  The full container
  chain of any occurrence is rebuilt by walking parent pointers, in O(depth),
  without enumerating all root-to-leaf paths.
* Parsing a content produces *child specs* (locator + kind + bytes), not
  child occurrences.  Occurrences are materialized per location from those
  specs, so a shared sub-document never "inherits" the parent path of the
  first location where it was seen.
* A recognized container that cannot be parsed completely (truncated,
  corrupt, encrypted) is marked *unfinished* with a reason; its sibling
  occurrences are still analysed.  The root summary aggregates unfinished
  descendants, so a damaged deep object is never reported as "no embedded
  objects".

The analysis is strictly read-only: it works on bytes in memory, never
writes to disk, never reads external files and never uses the network.
Embedded file names, source paths and links are treated as pure data.

This module reuses the existing oletools parsing chain instead of
re-implementing it: :class:`oletools.ooxml.XmlParser` for OOXML member
classification, ``olefile`` for OLE containers,
:class:`oletools.oleobj.OleNativeStream` / :class:`oletools.oleobj.OleObject`
for OLE Package / OLE 1.0 structures, and
:class:`oletools.rtfobj.RtfObjParser` for RTF object recognition.  oleobj,
rtfobj and oleid all report from this same graph when their embeddings mode
is enabled, so they share one occurrence identity.

Usage as a library::

    from oletools import embeddings
    report = embeddings.analyze_bytes(data, label='sample.docx')
    print(report.format_tree())
    for occ_id in report:
        print(report.format_chain(occ_id))

Usage as a script::

    python -m oletools.embeddings sample.docx
    python -m oletools.embeddings --json sample.docx

This module is part of the python-oletools package:
http://www.decalage.info/python/oletools
"""

# === LICENSE =================================================================

# embeddings.py is copyright (c) 2026, Philippe Lagadec (http://www.decalage.info)
# All rights reserved.
#
# Redistribution and use in source and binary forms, with or without
# modification, are permitted provided that the following conditions are met:
#
#  * Redistributions of source code must retain the above copyright notice,
#    this list of conditions and the following disclaimer.
#  * Redistributions in binary form must reproduce the above copyright notice,
#    this list of conditions and the following disclaimer in the documentation
#    and/or other materials provided with the distribution.
#
# THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS"
# AND ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE
# IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE
# ARE DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT HOLDER OR CONTRIBUTORS BE
# LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR
# CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF
# SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA, OR PROFITS; OR BUSINESS
# INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER IN
# CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE)
# ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE
# POSSIBILITY OF SUCH DAMAGE.

# -----------------------------------------------------------------------------
# CHANGELOG:
# 2026-11-28 v0.01 PL: - first version

from __future__ import print_function

__version__ = '0.01'

# === IMPORTS =================================================================

import hashlib
import io
import json
import sys
import os
from zipfile import ZipFile, BadZipfile

import olefile

# IMPORTANT: it should be possible to run oletools directly as scripts
# in any directory without installing them with pip or setup.py.
# In that case, relative imports are NOT usable.
# And to enable Python 2+3 compatibility, we need to use absolute imports,
# so we add the oletools parent folder to sys.path (absolute+normalized path):
_thismodule_dir = os.path.normpath(os.path.abspath(os.path.dirname(__file__)))
_parent_dir = os.path.normpath(os.path.join(_thismodule_dir, '..'))
if _parent_dir not in sys.path:
    sys.path.insert(0, _parent_dir)

from oletools.ooxml import XmlParser, BadOOXML
from oletools.oleobj import OleNativeStream, OleObject
from oletools.rtfobj import RtfObjParser, RTF_MAGIC
from oletools.common.log_helper import log_helper

# === LOGGING =================================================================

log = log_helper.get_or_create_silent_logger('embeddings')

# === CONSTANTS ===============================================================

#: content kinds
KIND_OOXML = 'ooxml'            #: zip/OOXML package
KIND_OLE = 'ole'                #: OLE2/CFB container
KIND_OLE10NATIVE = 'ole10native'  #: Ole10Native stream (OLE Package, with size prefix)
KIND_RTF = 'rtf'                #: RTF document
KIND_OLE1 = 'ole1'              #: OLE 1.0 object (RTF \objdata content)
KIND_OLEPKG = 'olepkg'          #: OLE Package (OleNativeStream, no size prefix)
KIND_LEAF = 'leaf'              #: anything else: recorded, not expanded

#: kinds that are real containers (recursively analysed)
CONTAINER_KINDS = (KIND_OOXML, KIND_OLE, KIND_RTF)
#: kinds that are structured wrappers parsed on the way to a payload
WRAPPER_KINDS = (KIND_OLE10NATIVE, KIND_OLE1, KIND_OLEPKG)
#: kinds that get a real parse (everything except leaves)
PARSED_KINDS = CONTAINER_KINDS + WRAPPER_KINDS

#: content status values
STATUS_COMPLETE = 'complete'
STATUS_UNFINISHED = 'unfinished'

#: name of OLE Package streams inside OLE containers (compared lowercase)
OLE10NATIVE_STREAM_NAME = '\x01ole10native'

#: default safety limits
DEFAULT_MAX_DEPTH = 64
DEFAULT_MAX_OCCURRENCES = 100000


class _Unfinished(Exception):
    """Raised internally when a recognized container cannot be parsed fully."""


# === LOCATORS ================================================================
# A locator describes how one occurrence is found inside its parent content.
# It is the per-layer addressing information that makes every occurrence
# locatable from the root.

class Locator(object):
    """Base class for all locators. kind is a short string for JSON output."""
    kind = 'locator'

    def describe(self):
        """Return a JSON-serializable dict describing this locator."""
        raise NotImplementedError

    def __str__(self):
        raise NotImplementedError


class RootLocator(Locator):
    """Locator of the root occurrence: the input itself."""
    kind = 'root'

    def __init__(self, label=None):
        self.label = label

    def describe(self):
        return {'kind': self.kind, 'label': self.label}

    def __str__(self):
        return 'root:%s' % self.label if self.label else '<root>'


class OoxmlMemberLocator(Locator):
    """A member of a zip/OOXML package. ordinal distinguishes members that
    share the same name within the same archive (0 = first one)."""
    kind = 'ooxml-member'

    def __init__(self, member, ordinal=0):
        self.member = member
        self.ordinal = ordinal

    def describe(self):
        return {'kind': self.kind, 'member': self.member,
                'ordinal': self.ordinal}

    def __str__(self):
        text = 'member:%s' % self.member
        if self.ordinal:
            text += '#%d' % self.ordinal
        return text


class OleStreamLocator(Locator):
    """A stream inside an OLE container, addressed by its full storage path
    (tuple of names from the root storage). ordinal distinguishes duplicate
    paths (should not happen in well-formed files, but malware happens)."""
    kind = 'ole-stream'

    def __init__(self, path, ordinal=0):
        self.path = tuple(path)
        self.ordinal = ordinal

    def describe(self):
        return {'kind': self.kind, 'path': list(self.path),
                'ordinal': self.ordinal}

    def __str__(self):
        text = 'stream:%s' % '/'.join(self.path)
        if self.ordinal:
            text += '#%d' % self.ordinal
        return text


class RtfObjdataLocator(Locator):
    """An \\objdata destination inside an RTF document, addressed by the byte
    range [start, end) of the destination data within that RTF layer."""
    kind = 'rtf-objdata'

    def __init__(self, start, end):
        self.start = start
        self.end = end

    def describe(self):
        return {'kind': self.kind, 'start': self.start, 'end': self.end}

    def __str__(self):
        return 'objdata@0x%x-0x%x' % (self.start, self.end)


class Ole1DataLocator(Locator):
    """The data section of an OLE 1.0 object (the content after the OLE 1.0
    header, e.g. an OLE Package for class 'Package')."""
    kind = 'ole1-data'

    def __init__(self, class_name=None, format_id=None):
        self.class_name = class_name
        self.format_id = format_id

    def describe(self):
        return {'kind': self.kind, 'class_name': self.class_name,
                'format_id': self.format_id}

    def __str__(self):
        return 'ole1-data(class=%s)' % self.class_name


class PackagePayloadLocator(Locator):
    """The payload of an OLE Package (Ole10Native/OleNativeStream). The
    package's file name and paths are kept as data only."""
    kind = 'package-payload'

    def __init__(self, filename=None, src_path=None, temp_path=None):
        self.filename = filename
        self.src_path = src_path
        self.temp_path = temp_path

    def describe(self):
        return {'kind': self.kind, 'filename': self.filename,
                'src_path': self.src_path, 'temp_path': self.temp_path}

    def __str__(self):
        return 'package:%s' % (self.filename or '<noname>')


# === GRAPH NODES =============================================================

class ChildSpec(object):
    """
    One child of a parsed content, as found during the single parse of that
    content: where it is (locator), what it is (kind) and its bytes.

    Child specs are *templates*: occurrences are materialized from them per
    location, so shared contents never carry the parent path of the first
    location into other locations.

    ``error`` is set when the child itself could not even be read (e.g. an
    unreadable zip member): occurrences built from it are unfinished.
    """
    __slots__ = ('locator', 'kind', 'data', 'error')

    def __init__(self, locator, kind, data, error=None):
        self.locator = locator
        self.kind = kind
        self.data = data
        self.error = error


class ContentNode(object):
    """
    Parse result for one distinct byte content with one container kind.

    Shared by all occurrences with identical (kind, sha256): the expensive
    parse happens once per analysis, however many places embed the content.
    """
    def __init__(self, kind, sha256, size):
        self.kind = kind
        self.sha256 = sha256
        self.size = size
        self.status = STATUS_COMPLETE
        self.error = None          # reason when status == STATUS_UNFINISHED
        self.meta = {}             # kind-specific details (names, sizes, ...)
        self.child_specs = []      # list of ChildSpec, filled by the parse

    @property
    def key(self):
        return (self.kind, self.sha256)


class Occurrence(object):
    """
    One appearance of a content at a specific place in a parent container.

    Occurrences form a tree (each has exactly one parent, except the root),
    so the complete container chain of any occurrence can be rebuilt by
    walking parent pointers - no precomputed path table is needed.
    """
    def __init__(self, occ_id, parent, locator, content, depth, error=None):
        self.id = occ_id
        self.parent = parent
        self.locator = locator
        self.content = content
        self.depth = depth
        self.error = error         # occurrence-level problem (e.g. unreadable)
        self.children = []
        self.notes = []
        self.subtree_unfinished = 0  # filled by EmbeddingAnalyzer._finalize

    @property
    def is_unfinished(self):
        """True if this occurrence itself is incomplete (damaged container
        or unreadable data)."""
        return self.error is not None or \
            self.content.status == STATUS_UNFINISHED


# === CONTENT SNIFFING ========================================================

def _is_ole_data(data):
    """
    Safe check for the OLE/CFB magic in a byte string.

    olefile.isOleFile() cannot be used here: it treats short byte strings
    (smaller than its MINIMAL_OLEFILE_SIZE) as file *paths* and tries to
    open them on disk - which would both crash on payloads and touch the
    filesystem, something this module never does on purpose.
    """
    return data[:len(olefile.MAGIC)] == olefile.MAGIC


def sniff_container_kind(data):
    """
    Determine the container kind of a byte string from its magic bytes.

    Returns one of KIND_OLE, KIND_OOXML, KIND_RTF or KIND_LEAF.  A truncated
    container keeps its magic, so it is still *recognized* here and will be
    marked unfinished when its parse fails - only truly unknown formats are
    plain leaves.
    """
    if _is_ole_data(data):
        return KIND_OLE
    # recognize zips by magic too, so a truncated zip is "damaged ooxml",
    # not an "unknown leaf" (is_zipfile needs the central directory)
    if data[:4] in (b'PK\x03\x04', b'PK\x05\x06'):
        return KIND_OOXML
    if data[:len(RTF_MAGIC)] == RTF_MAGIC:
        return KIND_RTF
    return KIND_LEAF


# === THE ANALYZER ============================================================

class EmbeddingAnalyzer(object):
    """
    Builds the occurrence tree and the content graph for one input.

    Use :func:`analyze_bytes` for the simple one-shot API.
    """

    def __init__(self, max_depth=DEFAULT_MAX_DEPTH,
                 max_occurrences=DEFAULT_MAX_OCCURRENCES):
        self.max_depth = max_depth
        self.max_occurrences = max_occurrences
        # (kind, sha256) -> ContentNode : the parse-once cache
        self.contents = {}
        # id -> Occurrence, in creation order (parents before children)
        self.occurrences = []
        # one entry per actual container/wrapper parse (proof of parse-once)
        self.parse_log = []
        # how often _content_for could reuse an existing node
        self.cache_hits = 0
        self.summary = None

    # -- main entry ----------------------------------------------------------

    def analyze(self, data, label=None):
        """
        Analyse the given bytes recursively and return an EmbeddingReport.

        :param data: bytes of the input document
        :param label: optional name for the root occurrence (e.g. file name)
        """
        if data is None:
            raise ValueError('analyze requires bytes, not None')
        if not isinstance(data, bytes):
            data = bytes(data)
        root_content = self._content_for(sniff_container_kind(data), data)
        root = self._add_occurrence(None, RootLocator(label), root_content, 0)
        # iterative depth-first expansion of the occurrence tree
        stack = [root]
        while stack:
            occ = stack.pop()
            content = occ.content
            if content.status == STATUS_UNFINISHED:
                # a damaged container produced no (trustworthy) children
                continue
            if not content.child_specs:
                continue
            if occ.depth >= self.max_depth:
                occ.notes.append('max analysis depth %d reached: not expanded'
                                 % self.max_depth)
                continue
            if len(self.occurrences) + len(content.child_specs) \
                    > self.max_occurrences:
                occ.notes.append('occurrence budget %d exhausted: not '
                                 'expanded' % self.max_occurrences)
                continue
            for spec in content.child_specs:
                child_content = self._content_for(spec.kind, spec.data)
                child = self._add_occurrence(occ, spec.locator, child_content,
                                             occ.depth + 1, spec.error)
                occ.children.append(child)
                stack.append(child)
        self._finalize()
        return EmbeddingReport(self, root)

    # -- content nodes: the parse-once cache ---------------------------------

    def _content_for(self, kind, data):
        """
        Return the ContentNode for (kind, data), parsing it if necessary.

        Identical bytes with the same kind are parsed exactly once per
        analysis; further occurrences reuse the cached node.
        """
        digest = hashlib.sha256(data).hexdigest()
        key = (kind, digest)
        node = self.contents.get(key)
        if node is not None:
            self.cache_hits += 1
            return node
        node = ContentNode(kind, digest, len(data))
        self.contents[key] = node
        if kind == KIND_LEAF:
            # plain leaf: recorded, never expanded
            return node
        log_entry = {'kind': kind, 'sha256': digest, 'size': len(data)}
        self.parse_log.append(log_entry)
        try:
            self._parse_node(node, data)
            log_entry['status'] = node.status
        except _Unfinished as exc:
            node.status = STATUS_UNFINISHED
            node.error = str(exc)
            log_entry['status'] = STATUS_UNFINISHED
            log_entry['error'] = node.error
        except Exception as exc:
            # contain any parser problem: this content is unfinished, but
            # the analysis of everything else continues
            node.status = STATUS_UNFINISHED
            node.error = 'unexpected error parsing %s: %s: %s' \
                         % (kind, type(exc).__name__, exc)
            log_entry['status'] = STATUS_UNFINISHED
            log_entry['error'] = node.error
            log.debug('error parsing %s content', kind, exc_info=True)
        if node.status == STATUS_UNFINISHED:
            log_entry['error'] = node.error
        return node

    def _parse_node(self, node, data):
        """Dispatch to the parser for the node's kind."""
        kind = node.kind
        if kind == KIND_OOXML:
            self._parse_ooxml(node, data)
        elif kind == KIND_OLE:
            self._parse_ole(node, data)
        elif kind in (KIND_OLE10NATIVE, KIND_OLEPKG):
            self._parse_native_package(node, data)
        elif kind == KIND_RTF:
            self._parse_rtf(node, data)
        elif kind == KIND_OLE1:
            self._parse_ole1(node, data)
        else:
            raise ValueError('no parser for content kind %r' % kind)

    def _add_occurrence(self, parent, locator, content, depth, error=None):
        occ = Occurrence(len(self.occurrences), parent, locator, content,
                         depth, error)
        self.occurrences.append(occ)
        return occ

    # -- container parsers ---------------------------------------------------
    # Each parser fills node.meta and node.child_specs, reusing the existing
    # oletools parsing chain. It raises _Unfinished when the recognized
    # container is damaged; any other exception is contained by _content_for.

    def _parse_ooxml(self, node, data):
        """OOXML/zip package: children are the non-XML members, exactly the
        members oleobj inspects. OLE members become OLE contents, other
        binary members are plain leaves."""
        # structural check first: a truncated/corrupt zip fails here
        try:
            zipper = ZipFile(io.BytesIO(data))
        except BadZipfile as exc:
            raise _Unfinished('cannot parse zip package: %s' % exc)
        # classify members with the same XmlParser chain oleobj uses:
        # members that are not XML are the candidate embedded objects
        parser = XmlParser(io.BytesIO(data))
        try:
            for _ in parser.iter_xml():
                pass
        except RuntimeError as exc:
            raise _Unfinished('cannot read zip members (encrypted?): %s'
                              % exc)
        except BadOOXML as exc:
            raise _Unfinished('cannot parse OOXML package: %s' % exc)
        non_xml = parser.subfiles_no_xml
        node.meta['non_xml_members'] = len(non_xml)
        # enumerate members per ZipInfo (not per name) so that members
        # sharing the same name are read and reported as distinct occurrences
        seen_names = {}
        for info in zipper.infolist():
            name = info.filename
            if name.endswith('/'):
                continue  # directory entry, not a member
            if name not in non_xml:
                continue  # XML part: structure of the container itself
            ordinal = seen_names.get(name, 0)
            seen_names[name] = ordinal + 1
            locator = OoxmlMemberLocator(name, ordinal)
            member_data = b''
            error = None
            try:
                member_data = zipper.open(info).read()
            except Exception as exc:
                error = 'cannot read zip member %r: %s' % (name, exc)
            if error is None and _is_ole_data(member_data):
                kind = KIND_OLE
            else:
                kind = KIND_LEAF
            node.child_specs.append(
                ChildSpec(locator, kind, member_data, error=error))
        zipper.close()

    def _parse_ole(self, node, data):
        """OLE/CFB container: children are the Ole10Native streams (the OLE
        Packages), found by enumerating streams like oleobj does."""
        try:
            ole = olefile.OleFileIO(io.BytesIO(data))
        except Exception as exc:
            raise _Unfinished('cannot parse OLE container: %s' % exc)
        try:
            # structural completeness: olefile tolerates truncated files and
            # silently drops directory entries, so verify that every stream's
            # sector range actually fits into the data
            struct_error = _ole_structural_error(ole, len(data))
            if struct_error is not None:
                raise _Unfinished(struct_error)
            stream_paths = ole.listdir()
            node.meta['stream_count'] = len(stream_paths)
            seen_paths = {}
            for path in stream_paths:
                if path[-1].lower() != OLE10NATIVE_STREAM_NAME:
                    continue
                path = tuple(path)
                ordinal = seen_paths.get(path, 0)
                seen_paths[path] = ordinal + 1
                locator = OleStreamLocator(path, ordinal)
                stream_data = b''
                error = None
                try:
                    stream_data = ole.openstream(path).read()
                except Exception as exc:
                    error = 'cannot read OLE stream %r: %s' \
                            % ('/'.join(path), exc)
                node.child_specs.append(
                    ChildSpec(locator, KIND_OLE10NATIVE, stream_data,
                              error=error))
            node.meta['ole10native_count'] = len(node.child_specs)
        finally:
            ole.close()

    def _parse_native_package(self, node, data):
        """OLE Package wrapper: Ole10Native stream (with size prefix) or
        OleNativeStream of an OLE 1.0 Package object (without prefix).
        Its child is the package payload."""
        package = (node.kind == KIND_OLEPKG)
        try:
            opkg = OleNativeStream(bindata=data, package=package)
        except Exception as exc:
            raise _Unfinished('cannot parse OLE Package: %s: %s'
                              % (type(exc).__name__, exc))
        node.meta['filename'] = opkg.filename
        node.meta['src_path'] = opkg.src_path
        node.meta['temp_path'] = opkg.temp_path
        node.meta['is_link'] = opkg.is_link
        if not package:
            node.meta['native_data_size'] = opkg.native_data_size
        if opkg.is_link:
            # linked (not embedded) object: no payload to analyse
            node.meta['declared_size'] = 0
            return
        payload = opkg.data if opkg.data is not None else b''
        node.meta['declared_size'] = opkg.actual_size
        node.meta['payload_size'] = len(payload)
        if len(payload) < opkg.actual_size:
            raise _Unfinished(
                'OLE Package declares %d payload bytes but only %d are '
                'present' % (opkg.actual_size, len(payload)))
        if len(payload) > opkg.actual_size:
            node.meta['trailing_bytes'] = len(payload) - opkg.actual_size
            payload = payload[:opkg.actual_size]
        locator = PackagePayloadLocator(opkg.filename, opkg.src_path,
                                        opkg.temp_path)
        node.child_specs.append(
            ChildSpec(locator, sniff_container_kind(payload), payload))

    def _parse_rtf(self, node, data):
        """RTF document: children are the \\objdata destinations, recognized
        by rtfobj's RtfObjParser (the same object recognition rtfobj uses)."""
        try:
            parser = RtfObjParser(data)
            parser.parse()
        except Exception as exc:
            raise _Unfinished('cannot parse RTF document: %s: %s'
                              % (type(exc).__name__, exc))
        node.meta['object_count'] = len(parser.objects)
        for rtf_object in parser.objects:
            locator = RtfObjdataLocator(rtf_object.start, rtf_object.end)
            rawdata = rtf_object.rawdata or b''
            node.child_specs.append(
                ChildSpec(locator, KIND_OLE1, rawdata))

    def _parse_ole1(self, node, data):
        """OLE 1.0 object (content of an RTF \\objdata destination): its
        child is the object's data section - an OLE Package for class
        'Package', an OLE container, or a plain leaf."""
        obj = OleObject()
        try:
            obj.parse(data)
        except Exception as exc:
            raise _Unfinished('not a well-formed OLE 1.0 object: %s: %s'
                              % (type(exc).__name__, exc))
        class_name = obj.class_name
        if isinstance(class_name, bytes):
            class_name = class_name.decode('latin1', errors='replace')
        node.meta['class_name'] = class_name
        node.meta['format_id'] = obj.format_id
        node.meta['data_size'] = obj.data_size
        if obj.format_id == OleObject.TYPE_LINKED or obj.data is None:
            # linked object: no embedded data to analyse
            node.meta['linked'] = True
            return
        if obj.class_name.lower().rstrip(b'\0') == b'package':
            kind = KIND_OLEPKG
        elif _is_ole_data(obj.data):
            kind = KIND_OLE
        else:
            kind = KIND_LEAF
        locator = Ole1DataLocator(class_name, obj.format_id)
        node.child_specs.append(ChildSpec(locator, kind, obj.data))

    # -- finalization ---------------------------------------------------------

    def _finalize(self):
        """Compute per-occurrence unfinished rollups and the summary."""
        # children always have higher ids than their parents, so a reverse
        # pass aggregates bottom-up in O(occurrences)
        for occ in reversed(self.occurrences):
            total = 1 if occ.is_unfinished else 0
            for child in occ.children:
                total += child.subtree_unfinished
            occ.subtree_unfinished = total
        unfinished = []
        for occ in self.occurrences:
            if not occ.is_unfinished:
                continue
            unfinished.append({
                'occurrence': occ.id,
                'kind': occ.content.kind,
                'error': occ.error if occ.error is not None
                         else occ.content.error,
                'chain': _chain_locators(occ),
            })
        self.summary = {
            'status': STATUS_UNFINISHED if unfinished else STATUS_COMPLETE,
            'occurrences': len(self.occurrences),
            'embedded_objects': len(self.occurrences) - 1,
            'containers': sum(1 for o in self.occurrences
                              if o.content.kind in CONTAINER_KINDS),
            'wrappers': sum(1 for o in self.occurrences
                            if o.content.kind in WRAPPER_KINDS),
            'leaves': sum(1 for o in self.occurrences
                          if o.content.kind == KIND_LEAF),
            'unique_contents': len(self.contents),
            'parses': len(self.parse_log),
            'cache_hits': self.cache_hits,
            'unfinished': unfinished,
        }


def _ole_structural_error(ole, filesize):
    """
    Check that every stream of an opened OLE container fits into the data.

    olefile opens truncated OLE files without error and just loses the
    directory entries that fell off, so a truncated container would look
    "complete but empty". Compare each stream's sector range with the actual
    size instead. Returns None if the structure is consistent, else a string
    describing the problem.
    """
    direntries = getattr(ole, 'direntries', None)
    if not direntries:
        return None
    sector_size = ole.sectorsize
    mini_cutoff = ole.minisectorcutoff
    for entry in direntries:
        if entry is None:
            continue
        if entry.entry_type not in (olefile.STGTY_STREAM, olefile.STGTY_ROOT):
            continue
        if entry.size == 0:
            continue
        if entry.entry_type == olefile.STGTY_STREAM \
                and entry.size < mini_cutoff:
            # small streams live inside the root entry's stream, which is
            # checked separately
            continue
        start_sector = entry.isectStart
        if start_sector >= olefile.MAXREGSECT:
            continue  # special sector marker (end of chain, free, ...)
        data_end = sector_size * (start_sector + 1) + entry.size
        if data_end > filesize:
            return ('OLE container is truncated: stream %r data ends at '
                    '%d but file size is %d'
                    % (entry.name, data_end, filesize))
    return None


def _chain_locators(occ):
    """List of locator descriptions from the root down to occ."""
    locators = []
    current = occ
    while current is not None:
        locators.append(current.locator.describe())
        current = current.parent
    locators.reverse()
    return locators


# === THE REPORT ==============================================================

class EmbeddingReport(object):
    """
    Result of one analysis: the occurrence tree, the shared content nodes
    and the summary.

    Occurrences are addressable by id; :meth:`chain` and
    :meth:`format_chain` rebuild the full container chain of any single
    occurrence on demand, in O(depth), without enumerating all paths.
    """

    def __init__(self, analyzer, root):
        self._analyzer = analyzer
        self.root = root
        self.summary = analyzer.summary

    # -- access ---------------------------------------------------------------

    @property
    def occurrences(self):
        """All occurrences, in creation order (id == index)."""
        return self._analyzer.occurrences

    @property
    def contents(self):
        """All content nodes, keyed by (kind, sha256)."""
        return self._analyzer.contents

    @property
    def parse_log(self):
        """One entry per actual container/wrapper parse (parse-once proof)."""
        return self._analyzer.parse_log

    @property
    def status(self):
        return self.summary['status']

    def __iter__(self):
        return iter(self._analyzer.occurrences)

    def occurrence(self, occ_id):
        """Return the occurrence with the given id."""
        return self._analyzer.occurrences[occ_id]

    def chain(self, occ_id):
        """
        Rebuild the complete container chain of one occurrence, from the
        root down to it, as a list of dicts (id, kind, status, locator).
        """
        occ = self.occurrence(occ_id)
        steps = []
        current = occ
        while current is not None:
            steps.append({
                'id': current.id,
                'kind': current.content.kind,
                'status': current.content.status,
                'error': current.error if current.error is not None
                         else current.content.error,
                'locator': current.locator.describe(),
            })
            current = current.parent
        steps.reverse()
        return steps

    def format_chain(self, occ_id):
        """Human-readable container chain of one occurrence."""
        occ = self.occurrence(occ_id)
        parts = []
        current = occ
        while current is not None:
            parts.append(str(current.locator))
            current = current.parent
        parts.reverse()
        return ' :: '.join(parts)

    # -- rendering --------------------------------------------------------------

    def format_tree(self):
        """Render the whole occurrence tree as indented text lines."""
        lines = []
        stack = [(self.root, 0)]
        while stack:
            occ, indent = stack.pop()
            lines.append(self._format_occurrence(occ, indent))
            for child in reversed(occ.children):
                stack.append((child, indent + 1))
        return '\n'.join(lines)

    def _format_occurrence(self, occ, indent):
        content = occ.content
        parts = ['%s#%d' % ('  ' * indent, occ.id),
                 '[%s]' % content.kind,
                 str(occ.locator)]
        if occ.error is not None:
            parts.append('(UNFINISHED: %s)' % occ.error)
        elif content.status == STATUS_UNFINISHED:
            parts.append('(UNFINISHED: %s)' % content.error)
        else:
            parts.append('(complete)')
        meta = content.meta
        if content.kind in (KIND_OLE10NATIVE, KIND_OLEPKG):
            if meta.get('is_link'):
                parts.append('link only, not embedded')
            else:
                parts.append('file=%r src=%r' % (meta.get('filename'),
                                                 meta.get('src_path')))
        elif content.kind == KIND_OLE1:
            parts.append('class=%s' % meta.get('class_name'))
        elif content.kind == KIND_LEAF:
            parts.append('%d bytes' % content.size)
        if occ.notes:
            parts.append('[%s]' % '; '.join(occ.notes))
        return ' '.join(parts)

    def format_summary(self):
        """One text block summarizing the analysis."""
        s = self.summary
        lines = [
            'status: %s' % s['status'],
            'occurrences: %d (%d embedded objects: %d containers, '
            '%d wrappers, %d leaves)'
            % (s['occurrences'], s['embedded_objects'], s['containers'],
               s['wrappers'], s['leaves']),
            'unique contents: %d, parses: %d, cache hits: %d'
            % (s['unique_contents'], s['parses'], s['cache_hits']),
        ]
        if s['unfinished']:
            lines.append('unfinished: %d' % len(s['unfinished']))
            for entry in s['unfinished']:
                lines.append('  occurrence #%d [%s]: %s'
                             % (entry['occurrence'], entry['kind'],
                                entry['error']))
                lines.append('    at %s'
                             % self.format_chain(entry['occurrence']))
        return '\n'.join(lines)

    # -- serialization ----------------------------------------------------------

    def to_dict(self):
        """JSON-serializable view of the whole report."""
        occurrences = []
        for occ in self._analyzer.occurrences:
            content = occ.content
            occurrences.append({
                'id': occ.id,
                'parent': occ.parent.id if occ.parent is not None else None,
                'depth': occ.depth,
                'kind': content.kind,
                'status': content.status,
                'error': occ.error if occ.error is not None
                         else content.error,
                'locator': occ.locator.describe(),
                'label': str(occ.locator),
                'meta': dict(content.meta),
                'sha256': content.sha256,
                'size': content.size,
                'subtree_unfinished': occ.subtree_unfinished,
                'notes': list(occ.notes),
            })
        return {
            'label': self.root.locator.label,
            'status': self.summary['status'],
            'summary': self.summary,
            'occurrences': occurrences,
        }

    def to_json(self, **kwargs):
        """The report as a JSON string."""
        if not kwargs:
            kwargs = {'indent': 2, 'sort_keys': True}
        return json.dumps(self.to_dict(), **kwargs)


# === MODULE-LEVEL ENTRY POINT ==================================================

def analyze_bytes(data, label=None, max_depth=DEFAULT_MAX_DEPTH,
                  max_occurrences=DEFAULT_MAX_OCCURRENCES):
    """
    Analyse the bytes of one document and return an EmbeddingReport.

    This is the main library entry point of the recursive embedded-object
    analysis. It is strictly read-only: nothing is written to disk, no
    external file is read, no network access is performed.

    :param data: bytes of the input document
    :param label: optional name for the root occurrence (e.g. file name)
    :param max_depth: maximum nesting depth to expand (safety limit)
    :param max_occurrences: maximum number of occurrences (safety limit)
    :return: an :class:`EmbeddingReport`
    """
    analyzer = EmbeddingAnalyzer(max_depth=max_depth,
                                 max_occurrences=max_occurrences)
    return analyzer.analyze(data, label=label)


# === MAIN ======================================================================

def main(cmd_line_args=None):
    """Called when running this file as script: analyse files and print the
    occurrence tree (or JSON with --json). Read-only: extracts nothing."""
    import argparse
    print('embeddings %s - http://decalage.info/oletools' % __version__)
    print('Recursive embedded-object analysis (read-only, nothing is '
          'extracted to disk)')
    print('')

    parser = argparse.ArgumentParser(
        description='Analyse embedded objects recursively and show their '
                    'source graph. Read-only: nothing is written to disk.')
    parser.add_argument('input', type=str, nargs='+', metavar='FILE',
                        help='files to analyse')
    parser.add_argument('--json', action='store_true', dest='as_json',
                        help='output the full report as JSON')
    parser.add_argument('--max-depth', type=int, default=DEFAULT_MAX_DEPTH,
                        help='maximum nesting depth to expand '
                             '(default=%(default)s)')
    options = parser.parse_args(cmd_line_args)

    return_code = 0
    for filename in options.input:
        with open(filename, 'rb') as handle:
            data = handle.read()
        report = analyze_bytes(data, label=filename,
                               max_depth=options.max_depth)
        if options.as_json:
            print(report.to_json())
        else:
            print('=' * 79)
            print('File: %r' % filename)
            print(report.format_tree())
            print(report.format_summary())
        if report.summary['embedded_objects'] == 0:
            return_code = max(return_code, 0)
        else:
            return_code = max(return_code, 1)
        if report.summary['unfinished']:
            return_code = max(return_code, 4)
    return return_code


if __name__ == '__main__':
    sys.exit(main())

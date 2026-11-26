#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Build synthetic .docm fixtures whose VBA projects contain #If conditional
compilation blocks, for testing the conditional-coexistence analysis.

Strategy: take a real, valid docm (oleform-PR314.docm), rewrite the compressed
source inside existing module streams of its word/vbaProject.bin (same-size
replacement via olefile), keeping every OLE/dir/PROJECT structure byte-valid.
The compressed payload is an MS-OVBA 2.4.1 "all literal tokens" container,
padded with comment chunks so the replacement is exactly the original size.

This is a test-support tool, not part of oletools itself.
"""
import os
import struct
import sys
import zipfile

# run from the source tree without requiring an installed oletools:
_HERE = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.abspath(os.path.join(_HERE, '..', '..'))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

import olefile  # noqa: E402  (third-party dependency)
from oletools.olevba import decompress_stream  # noqa: E402

SRC_DOCM = os.path.join(_ROOT, 'tests', 'test-data', 'oleform',
                        'oleform-PR314.docm')
OUT_DIR = os.path.join(_ROOT, 'tests', 'test-data', 'conditional')


def _copytoken_help(decompressed_length, chunk_start):
    """MS-OVBA 2.4.1.3.19.1 CopyToken Help (length/offset masks)."""
    difference = decompressed_length - chunk_start
    bit_count = max(4, (difference - 1).bit_length())
    bit_count = min(bit_count, 12)
    length_mask = 0xFFFF >> bit_count
    offset_mask = (~length_mask) & 0xFFFF
    return length_mask, offset_mask, bit_count, 16 - bit_count


def _compress_chunk(chunk):
    """
    Compress one <=4096-byte chunk using literal/copy token sequences.

    A copy token costs 2 bytes and replaces >=3 bytes, but choosing it
    greedily at the earliest position can block better overlapping matches.
    Here every position is evaluated for the longest available copy match;
    ties prefer a copy token, which keeps the output close to size-optimal.
    """
    body = bytearray()
    pos = 0
    n = len(chunk)
    while pos < n:
        flag_pos = len(body)
        body.append(0)
        flag_byte = 0
        for bit in range(8):
            if pos >= n:
                break
            length_mask, offset_mask, bit_count, offset_shift = \
                _copytoken_help(pos, 0)
            max_len = (0xFFFF & length_mask) + 3
            max_offset = 1 << bit_count
            window_start = max(0, pos - max_offset)
            best_len = 0
            best_off = 0
            for offset in range(1, pos - window_start + 1):
                start = pos - offset
                candidate_len = 0
                while (candidate_len < max_len
                       and pos + candidate_len < n
                       and chunk[start + (candidate_len % offset)]
                       == chunk[pos + candidate_len]):
                    candidate_len += 1
                if candidate_len > best_len and candidate_len >= 3:
                    best_len = candidate_len
                    best_off = offset
                    if candidate_len == max_len:
                        break
            if best_len >= 3:
                token = ((best_off - 1) << offset_shift) | (best_len - 3)
                body += struct.pack('<H', token)
                flag_byte |= 1 << bit
                pos += best_len
            else:
                body.append(chunk[pos])
                pos += 1
        body[flag_pos] = flag_byte
    return bytes(body)


def compress_literal(data):
    """
    Compress bytes with the MS-OVBA 2.4.1 algorithm (literal + copy tokens).

    Chunks hold at most 4096 decompressed bytes. A compressed chunk serialises
    as: header(2) + flag bytes/tokens; a raw (uncompressed) chunk is emitted
    when compression does not make it smaller.
    """
    out = bytearray([0x01])  # CompressedContainer signature
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body = _compress_chunk(chunk)
        if len(chunk) == 4096 and len(body) >= 4096:
            # use a raw chunk (fixed 4096 data bytes, flag 0)
            chunk_size = 4098
            header = (0b011 << 12) | (chunk_size - 3)
            out += struct.pack('<H', header)
            out += chunk
        else:
            chunk_size = len(body) + 2
            assert 3 <= chunk_size <= 4098
            header = (0b011 << 12) | 0x8000 | (chunk_size - 3)
            out += struct.pack('<H', header)
            out += body
    return bytes(out)


def find_compressed_offset(raw):
    """Return the offset of the MS-OVBA compressed container in a module stream."""
    for i in range(len(raw) - 3):
        if raw[i] != 0x01:
            continue
        header = struct.unpack('<H', raw[i + 1:i + 3])[0]
        if ((header >> 12) & 0x07) != 0b011:
            continue
        try:
            decompress_stream(bytearray(raw[i:]))
            return i
        except Exception:
            continue
    raise RuntimeError('no compressed container found')


def pad_to_target(payload, target_size):
    """
    Grow a compressed container to exactly target_size bytes by appending
    raw literal chunks of VBA comment text.

    A literal chunk of k decompressed bytes serialises to
    ``2 + ceil(k/8) + k`` bytes. We exhaustively choose chunk sizes so the
    appended bytes fill target_size exactly; every emitted byte is a VBA
    comment character (apostrophe/CR/LF) so it can never create keyword
    matches. Raises only when no exact decomposition exists.
    """
    data = bytearray(payload)

    def literal_chunk_size(k):
        return 2 + (k + 7) // 8 + k

    def emit_literal_chunk(blob):
        body = bytearray()
        for i in range(0, len(blob), 8):
            group = blob[i:i + 8]
            body.append(0x00)  # all tokens are literals
            body.extend(group)
        size = len(body) + 2
        header = (0b011 << 12) | 0x8000 | (size - 3)
        return struct.pack('<H', header) + bytes(body)

    filler = b"'\r\n"  # harmless VBA comment line
    while len(data) < target_size:
        room = target_size - len(data)
        if room in (1, 2, 3):
            # no legal chunk can fill this: drop the last appended chunk and
            # re-split that space together with the current remainder
            raise RuntimeError('cannot pad %d remaining bytes' % room)
        # find a literal chunk size whose serialised form fits exactly in
        # the remaining room:
        chosen = None
        for k in range(1, 4097):
            if literal_chunk_size(k) == room:
                chosen = k
                break
            if literal_chunk_size(k) > room:
                break
        if chosen is None:
            # exact single chunk impossible: use the largest chunk that
            # fits and continue (the next iteration fills the remainder)
            best = 0
            for k in range(1, 4097):
                size = literal_chunk_size(k)
                if size <= room:
                    best = k
                else:
                    break
            # avoid leaving an un-fillable 1..3 byte tail: shrink until the
            # remainder becomes reachable by another legal chunk (>=4)
            while best > 0 and room - literal_chunk_size(best) in (1, 2, 3):
                best -= 1
            if best == 0:
                raise RuntimeError('cannot pad %d remaining bytes' % room)
            chosen = best
        blob = (filler * ((chosen // 3) + 1))[:chosen]
        data += emit_literal_chunk(blob)
    return bytes(data)


def rewrite_module(ole, stream_path, new_source):
    """
    Replace the compressed VBA source inside one module stream while keeping
    the PerformanceCache prefix and exact original stream size.
    """
    raw = bytearray(ole.openstream(stream_path).read())
    offset = find_compressed_offset(raw)
    target_size = len(raw) - offset
    payload = compress_literal(new_source)
    if len(payload) > target_size:
        raise RuntimeError('new source too large for stream %s (%d > %d)'
                           % (stream_path, len(payload), target_size))
    payload = pad_to_target(payload, target_size)
    assert len(payload) == target_size
    ole.write_stream(stream_path, bytes(raw[:offset]) + payload)


def build_docm(name, module_sources):
    """
    :param name: output file name (created in OUT_DIR)
    :param module_sources: dict {stream_path: source bytes or str}; streams
           not listed are padded with a harmless comment-only source
    """
    # normalise every source to bytes:
    module_sources = {
        key: (value.encode('latin-1') if isinstance(value, str) else value)
        for key, value in module_sources.items()
    }
    if not os.path.isdir(OUT_DIR):
        os.makedirs(OUT_DIR)
    tmp_bin = os.path.join(OUT_DIR, '_vbaProject_%s.bin' % name)
    out_path = os.path.join(OUT_DIR, name)

    # extract the original vbaProject.bin
    with zipfile.ZipFile(SRC_DOCM) as zin:
        bin_bytes = zin.read('word/vbaProject.bin')
    with open(tmp_bin, 'wb') as handle:
        handle.write(bin_bytes)

    ole = olefile.OleFileIO(tmp_bin, write_mode=True)
    module_streams = ['/'.join(e) for e in ole.listdir()
                      if len(e) == 2 and e[0].upper() == 'VBA'
                      and not e[1].startswith('_')
                      and e[1].upper() != 'DIR']
    for stream_path in module_streams:
        if stream_path in module_sources:
            source = module_sources[stream_path]
        else:
            source = b"Attribute VB_Name = \"%s\"\r\n' padding module\r\n" \
                     % stream_path.split('/')[-1].encode()
        rewrite_module(ole, stream_path, source)
    ole.close()

    # rebuild the docm zip swapping only vbaProject.bin
    try:
        with zipfile.ZipFile(SRC_DOCM) as zin, \
                zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/vbaProject.bin':
                    with open(tmp_bin, 'rb') as handle:
                        data = handle.read()
                zout.writestr(item, data)
    finally:
        if os.path.isfile(tmp_bin):
            os.remove(tmp_bin)
    print('built', out_path)
    return out_path


# --- fixture source codes ----------------------------------------------------
# Streams only have room for small all-literal compressed payloads, so the
# fixtures keep one short construct per module and rely on cross-module
# evidence (identifiers are project-global unknown booleans).

# positive, module 1: auto-exec keyword only when DEBUG is True (stored in
# the roomy UserFormTEST1 stream, which olevba extracts as a normal module)
SOURCE_POS_M1 = (
    'Attribute VB_Name="UserFormTEST1"\r\n'
    '#If DEBUG Then\r\n'
    'Sub AutoOpen()\r\n'
    'End Sub\r\n'
    '#End If\r\n'
)

# positive, module 2: execute keyword only when DEBUG is True -> one shared
# assignment satisfies both modules
SOURCE_POS_M2 = (
    'Attribute VB_Name="UserFormTest2"\r\n'
    '#If DEBUG Then\r\n'
    'Sub F()\r\n'
    'CreateObject("W.Shell")\r\n'
    'End Sub\r\n'
    '#End If\r\n'
)

# negative: auto-exec only in DEBUG branch, write only in the Else branch
SOURCE_NEG = (
    'Attribute VB_Name="UserFormTEST1"\r\n'
    '#If DEBUG Then\r\n'
    'Sub AutoOpen()\r\n'
    '#Else\r\n'
    'Kill"b"\r\n'
    '#End If\r\n'
)

# unsupported: contains a #Const (text-based tests cover this too; kept here
# for a real-binary oleid demonstration)
SOURCE_UNSUPPORTED = (
    'Attribute VB_Name="UserFormTEST1"\r\n'
    '#Const D=1\r\n'
    'Sub AutoOpen()\r\n'
    'Kill"c"\r\n'
)

if __name__ == '__main__':
    build_docm('conditional_positive.docm', {
        'VBA/UserFormTEST1': SOURCE_POS_M1,
        'VBA/UserFormTest2': SOURCE_POS_M2,
    })
    build_docm('conditional_negative.docm', {
        'VBA/UserFormTEST1': SOURCE_NEG,
    })
    build_docm('conditional_unsupported.docm', {
        'VBA/UserFormTEST1': SOURCE_UNSUPPORTED,
    })

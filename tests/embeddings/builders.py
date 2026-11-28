"""
Builders to assemble multi-layer embedding test inputs from repo fixtures.

Everything is built in memory from the fixtures under tests/test-data/oleobj
and tests/test-data/rtfobj:

* the .docx fixture contributes a real OOXML package, a real OLE container
  (word/embeddings/oleObject1.bin) and a real Ole10Native stream whose
  payload is a plain text file (an unknown-format leaf),
* OLE Package (OleNativeStream) and OLE 1.0 object wrappers are constructed
  byte by byte and verified against oletools' own parsers,
* RTF documents and zip packages are assembled around those blocks.

The builders only produce bytes; each test decides how to nest them.
"""

import binascii
import io
import struct
import zipfile

from tests.test_utils import DATA_BASE_DIR

import olefile
from oletools import oleobj


#: minimal valid [Content_Types].xml so XmlParser classifies it as XML part
CONTENT_TYPES_XML = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
    b'content-types"></Types>'
)


def fixture_bytes(relpath):
    """Read a test-data fixture as bytes."""
    with open(DATA_BASE_DIR + '/' + relpath, 'rb') as handle:
        return handle.read()


def docx_bytes():
    """The embedded-simple-2007.docx fixture (an OOXML package)."""
    return fixture_bytes('oleobj/embedded-simple-2007.docx')


def ole_object_bin():
    """The real OLE container embedded in the docx fixture."""
    zipper = zipfile.ZipFile(io.BytesIO(docx_bytes()))
    return zipper.read('word/embeddings/oleObject1.bin')


def simple_text_payload():
    """The payload of the real Ole10Native stream inside ole_object_bin()
    (a plain text file: an unknown-format leaf)."""
    ole = olefile.OleFileIO(io.BytesIO(ole_object_bin()))
    stream = ole.openstream(['\x01Ole10Native'])
    opkg = oleobj.OleNativeStream(stream)
    data = opkg.data.read()
    ole.close()
    return data


def make_native_stream(payload, filename, src_path=None, temp_path=None,
                       with_size_prefix=True, declared_size=None):
    """
    Build an OleNativeStream/Ole10Native structure around payload.

    Parses back correctly with oleobj.OleNativeStream(package=not
    with_size_prefix).
    """
    if src_path is None:
        src_path = 'C:\\Payloads\\' + filename
    if temp_path is None:
        temp_path = 'C:\\Temp\\' + filename
    if declared_size is None:
        declared_size = len(payload)
    body = struct.pack('<H', 2)                     # unknown short
    body += filename.encode('utf-8') + b'\x00'      # filename
    body += src_path.encode('utf-8') + b'\x00'      # source path
    body += struct.pack('<L', 196608)               # unknown long 1
    body += struct.pack('<L', 54)                   # unknown long 2
    body += temp_path.encode('utf-8') + b'\x00'     # temp path
    body += struct.pack('<L', declared_size)        # actual size
    body += payload
    if with_size_prefix:
        return struct.pack('<L', len(body)) + body  # native data size
    return body


def make_ole1(data, class_name=b'Package'):
    """Build an OLE 1.0 object (embedded) wrapping the given data."""
    def length_prefixed(raw):
        if not raw:
            return struct.pack('<L', 0)
        return struct.pack('<L', len(raw) + 1) + raw + b'\x00'
    return (struct.pack('<L', 1)                    # ole version
            + struct.pack('<L', 2)                  # format id: embedded
            + length_prefixed(class_name)
            + length_prefixed(b'')                  # topic name
            + length_prefixed(b'')                  # item name
            + struct.pack('<L', len(data))          # data size
            + data)


def make_ole1_package(payload, filename='payload.bin', src_path=None,
                      temp_path=None, declared_size=None):
    """Build an OLE 1.0 object of class 'Package' containing payload."""
    native = make_native_stream(payload, filename, src_path, temp_path,
                                with_size_prefix=False,
                                declared_size=declared_size)
    return make_ole1(native, class_name=b'Package')


def make_rtf(objects, extra_prefix=b'', extra_suffix=b''):
    """
    Build an RTF document with one \\object\\objdata destination per entry
    of objects (each entry being the raw bytes of an OLE 1.0 object).
    """
    parts = [b'{\\rtf1\\ansi\n', extra_prefix]
    for objdata in objects:
        parts.append(b'{\\object\\objemb\\objw100\\objh100\n'
                     b'{\\*\\objclass Package}\n'
                     b'{\\objdata\n')
        parts.append(binascii.hexlify(objdata))
        parts.append(b'\n}}\n')
    parts.append(extra_suffix)
    parts.append(b'}\n')
    return b''.join(parts)


def make_zip(members):
    """
    Build a zip package in memory. members is a list of (name, bytes) pairs;
    duplicate names are allowed (and produce duplicate members on purpose).
    A minimal [Content_Types].xml is added automatically if absent.
    """
    names = [name for name, _ in members]
    buffer = io.BytesIO()
    import warnings
    with warnings.catch_warnings():
        # zipfile warns about duplicate names; that is exactly what we build
        warnings.simplefilter('ignore', UserWarning)
        with zipfile.ZipFile(buffer, 'w') as zipper:
            if '[Content_Types].xml' not in names:
                zipper.writestr('[Content_Types].xml', CONTENT_TYPES_XML)
            for name, data in members:
                zipper.writestr(name, data)
    return buffer.getvalue()


def make_multilayer_rtf(payload=None, filename='embedded-simple-2007.docx'):
    """
    The standard multi-layer sample used by several tests:

    RTF -> OLE 1.0 Package -> OOXML (docx fixture) -> OLE container
        -> Ole10Native stream -> OLE Package -> simple-text-file.txt (leaf)
    """
    if payload is None:
        payload = docx_bytes()
    ole1 = make_ole1_package(payload, filename)
    return make_rtf([ole1])


def make_mixed_zip(ole_member_bytes=None, truncated=False):
    """
    A zip with two OLE members from the docx fixture: oleObject1.bin and
    oleObject2.bin. If truncated, oleObject1.bin is cut to 2000 bytes (a
    damaged but still recognized OLE container).
    """
    if ole_member_bytes is None:
        ole_member_bytes = ole_object_bin()
    first = ole_member_bytes[:2000] if truncated else ole_member_bytes
    return make_zip([
        ('word/embeddings/oleObject1.bin', first),
        ('word/embeddings/oleObject2.bin', ole_member_bytes),
    ])

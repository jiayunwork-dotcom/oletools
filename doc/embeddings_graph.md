# Recursive embedded-object source graph (`oletools.embeddings`)

## Problem

The same attachment can be embedded several times in one document, and
attachments can contain further attachments. Classic oletools extraction
(oleobj, rtfobj) walks one container and dumps what it finds; it does not
track *where* each object came from, so two occurrences of the same payload
at different places are indistinguishable, and a deeply buried damaged
object is invisible in any summary.

`oletools.embeddings` analyses the whole embedding relationship in one pass
and answers, for **every occurrence** of every embedded object:

* where it sits, from the root down (OOXML member, OLE stream path, RTF
  byte range, OLE 1.0 data section, OLE Package payload),
* whether its container chain parsed completely, and if not, why and which
  sources are affected,
* which occurrences share the exact same bytes (parsed once, reported per
  location).

The analysis is **read-only**: it consumes bytes, never writes to disk,
never reads external files, never uses the network. Embedded file names,
source paths and links are data, never actions.

## Two kinds of nodes: contents vs. occurrences

The design separates *what* an object is from *where* it appears:

```
 Occurrence tree (one node per appearance)        Content DAG (one node per distinct content)
 ----------------------------------------         -------------------------------------------
 #0 rtf            root                           content (rtf, sha256 A)      <- #0
 #1 ole1           objdata@0x24-0x6a68  --.       content (ole1, sha256 B)     <- #1, #2
 #2 ole1           objdata@0x6a83-0xd4c7 -+---->  content (olepkg, sha256 C)   <- #3, #9
 #3 olepkg         ole1-data              -'      content (ooxml, sha256 D)    <- #4, #10
 #4 ooxml          package:same.docx      <-----  content (ole, sha256 E)      <- #5/#6, ...
 ...                                             content (ole10native, F)
 #9 olepkg         ole1-data                      content (leaf, sha256 G)
 #10 ooxml         package:same.docx
```

A **ContentNode** is the parse result of one distinct byte content with one
container kind, keyed by `(kind, sha256)`. The parse of a content produces
*child specs* — `(locator, kind, bytes)` triples — not child occurrences.

An **Occurrence** is one appearance of a content at a specific place. It
stores: `id`, `parent` pointer, `locator`, `content` reference, `children`,
`notes`. Occurrences form a true tree (exactly one parent each), so the
complete container chain of any occurrence is rebuilt by walking parent
pointers.

When the analyzer expands an occurrence, it materializes one child
occurrence per child spec of its content, with `parent` set to *that*
occurrence. A sub-document embedded in N parents therefore gets N
independent occurrence subtrees hanging off one shared content node — the
reused parse can never "carry the first parent path" into other locations,
because paths live exclusively on occurrences, never on contents.

### Why not store children on the content node?

If the shared content node owned its child occurrences, those children
would have N possible parents and the chain query would be ambiguous. By
keeping children as *specs* and instantiating them per location, each
occurrence has exactly one parent and chain queries stay O(depth) and
unambiguous — at the price of materializing the occurrence tree (see cost
discussion below).

## Parse-once reuse

`_content_for(kind, data)` is the only place parsing happens:

1. hash the bytes, look up `(kind, sha256)` in the content map;
2. on a hit, return the existing node (counted as a cache hit);
3. on a miss, parse once (recorded in `parse_log`) and cache.

The "kind" is part of the key because the same bytes could be interpreted
two ways (e.g. an OleNativeStream with vs. without the size prefix is a
different structure); identical bytes with the *same* kind are always
parsed exactly once per analysis. `report.parse_log` is the ground truth
for "how many real parses happened", and the tests assert it directly
(including a monkeypatched `RtfObjParser` proving the RTF scan itself runs
once per unique RTF).

Hashing costs one SHA-256 pass over every content including duplicates —
O(total bytes). Everything heavier (zip central directory walk, OLE
sector/FAT parsing, RTF regex scan, XML classification) is paid only for
distinct contents.

## Locators: per-layer addressing

Each occurrence's locator preserves the addressing of its layer:

| locator            | layer    | identifies by                                   |
|--------------------|----------|-------------------------------------------------|
| `root`             | input    | label (file name or `<bytes>`)                  |
| `ooxml-member`     | zip      | member name + ordinal among same-named members  |
| `ole-stream`       | OLE      | full storage path tuple + ordinal               |
| `rtf-objdata`      | RTF      | byte range `[start, end)` within that RTF layer |
| `ole1-data`        | OLE 1.0  | class name + format id                          |
| `package-payload`  | package  | embedded filename + source/temp paths (as data) |

Two zip members with the same name are enumerated per `ZipInfo` (not per
name), so they are read independently and distinguished by `ordinal`.
Identical bytes at two places share a content node but keep two
occurrences with different locators and parent chains.

## Chain queries without a path table

`report.chain(occ_id)` / `report.format_chain(occ_id)` walk `parent`
pointers from the occurrence to the root: O(depth) time, O(depth) temporary
space, zero precomputation. The report stores **no** root-to-leaf path
table — with L leaves at depth D such a table would cost O(L·D) strings,
and it is never needed to answer a single chain query. Serialization
(`to_dict`) emits occurrences as a flat list with `parent` ids, so a JSON
consumer can rebuild any chain the same way.

## Damage model: unfinished, not invisible

A **recognized** container that cannot be parsed completely is
*unfinished*; it carries a reason, and the analysis of its siblings
continues:

* truncated/corrupt zip → `ooxml` unfinished (zip structure check first),
* truncated OLE → `ole` unfinished. olefile opens truncated OLE files
  without error and silently loses directory entries, so the analyzer
  additionally verifies that every stream's sector range fits the actual
  size (`_ole_structural_error`),
* cut Ole10Native/OleNativeStream → wrapper unfinished (header parse
  failure, or declared payload size larger than the bytes present),
* malformed OLE 1.0 object in `\objdata` → `ole1` unfinished,
* unreadable zip member / OLE stream → the *occurrence* is unfinished
  (error on the occurrence, siblings unaffected).

An **unknown** format is different: it is a plain leaf, completes normally,
and is never expanded — "unknown" is not "damaged".

Every occurrence aggregates `subtree_unfinished` (computed in one reverse
pass, O(occurrences)), so the root summary reflects damaged descendants
directly: `summary['status']` is `unfinished` and lists each damaged
occurrence with its error and its full chain (the affected sources). A
damaged deep object can therefore never be mistaken for "no embedded
objects".

## Safety limits

Content cycles are impossible by construction: a container is strictly
larger than anything it contains, so sizes strictly decrease along every
chain and a `(kind, sha256)` pair can never reappear as its own ancestor.
Depth bombs (zip in zip in zip ...) are still bounded by `max_depth`
(default 64) and the report size by `max_occurrences` (default 100 000);
occurrences that hit a limit are annotated in `notes` instead of being
expanded.

## Cost model

Let U = number of distinct contents, N = number of occurrences, D = maximum
depth, B = total input bytes.

* **Parsing:** O(U) real parses (proven by `parse_log`); duplicates cost
  one SHA-256 each. Worst case for K copies of a document with E embedded
  objects: parses = 1 + E instead of K·(1 + E).
* **Memory:** O(N) occurrence records (a few hundred bytes each: id,
  parent, locator, content ref) + O(U) content nodes + the input bytes.
  Child specs hold the child bytes (sliced copies), so transient memory is
  O(B) per container level, not O(B · D).
* **Report storage:** O(N) — the occurrence list with per-occurrence
  locators. No O(L·D) path table.
* **Chain query:** O(D) per query, on demand.
* **Trade-off:** with many duplicated sub-documents, N grows as
  (copies × objects per copy) while parses stay flat — the design spends
  cheap occurrence records to buy exact per-location provenance, and never
  drops occurrences to save space. `max_occurrences` caps the worst case.

## One identity across oleobj, rtfobj and oleid

The graph reuses the existing parsing chain instead of re-implementing it:

* OOXML member classification: `oletools.ooxml.XmlParser` (the same
  iterator oleobj uses; members that are not XML are the candidate
  objects),
* OLE containers: `olefile`, enumerating `\x01Ole10Native` streams like
  oleobj,
* OLE Package / OLE 1.0 structures: `oleobj.OleNativeStream` /
  `oleobj.OleObject`,
* RTF object recognition: `rtfobj.RtfObjParser`.

`oleobj --embeddings`, `rtfobj --embeddings` and `oleid --embeddings`
(including `oleid --json`) all call `embeddings.analyze_bytes` and render
the returned report — there is exactly one occurrence identity, so the
child objects found by oleobj/rtfobj's enumeration are precisely what
OleID summarizes. Fixing a damaged child changes the library result and
the CLI summaries together; no separate scanner bypasses the chain.

Current scope (same as classic oleobj, minus PPT record walking): OLE in
OOXML, OLE Package payloads, Packages in RTF `\objdata`, recursively.
PPT-record-embedded objects and external relationships are not expanded by
this mode.

## Backwards compatibility

Everything is opt-in: `OleID(..., embeddings=False)` by default, oleid
without `--json`/`--embeddings`, oleobj/rtfobj without `--embeddings` are
byte-for-byte the old behaviour (extraction to disk, indicator set,
conditional macro analysis). The existing test suites run unchanged.

# Token-efficient structured read for OneNoteMcp — analysis & schema design

> **Status:** design only. No implementation yet. This document is the Stage-2
> deliverable preceding the compact-read parser. It confirms/corrects the
> comparison notes supplied as orientation, grounds every claim in source, and
> proposes the compact JSON schema to implement next.

---

## 1. Analysis: pp-onenote (this repo) vs. noelroehrig/onenote

### 1.1 How the two servers differ in approach

| Dimension | **pp-onenote** (this repo, C#/.NET 8) | **noelroehrig/onenote** (Python) |
|---|---|---|
| Backend | OneNote desktop COM, early-bound | OneNote desktop COM (pywin32) |
| Read output | **Raw OneNote page XML** verbatim | **Structured JSON** (title, outlines, ordered items) |
| Images | Inline in XML incl. OCR text + per-word `OCRToken` boxes | Opaque `mcpref:` handle; pixels fetched on demand |
| Tool surface | **~37 tools** (hierarchy, export, hyperlinks, merge, CRUD, binary) | ~9 tools (ping, notebooks, list_pages, get_page, image, 3 writes, validate) |
| `version` arg | **Required on every tool** (no default by design) | None |
| Tables | Supported in the XML path | Rejected by write tools; read marks `unsupported` |
| License | MIT ("OneNoteMcp contributors", 2026) | MIT (Noel Röhrig, 2026) |

The two servers are not competitors so much as two ends of a trade-off: pp-onenote
is **complete but verbose**, noelroehrig is **lean but narrow**. The goal of Stage 2
is to give pp-onenote noelroehrig's cheap read path **without giving up any of its
37 tools or its table support.**

### 1.2 Confirming/correcting the orientation notes against source

The notes supplied were from using the servers as a client. Here is what the code
actually shows:

| Claim in orientation notes | Verdict | Evidence |
|---|---|---|
| "Every tool requires a `version` parameter" | **Confirmed** | Every `[McpServerTool]` method takes `string version` as first param, e.g. `HierarchyTools.cs:38-40`, `PageReadTools.cs:18-21`. Only `onenote_list_versions` omits it. |
| "~37 tools" | **Confirmed (38 counted)** | 38 `[McpServerTool(Name=...)]` declarations across `src/OneNoteMcp/Tools/`. |
| "get_page returns raw OneNote XML" | **Confirmed** | `PageReadTools.cs:17-23` — `GetPage` returns `s.GetPageContent(...)` directly, no transformation. |
| "detail='basic' still returns full XML" | **Confirmed + nuance** | Detail maps to OneNote **PageInfo flags** (`PageInfoMapper.cs:21-31`): basic=0, selection=1, binaryData=2, fileType=4, all=7. `basic` only suppresses binary/selection/filetype *extras* — it still returns the **entire structural XML** (every `OE`, author, objectID, timestamps). That is the ~8-9k-token payload. |
| "Images arrive with OCR text + one OCRToken box per word" | **Confirmed (schema-level)** | OneNote's page schema emits `<one:OCRText>` plus per-word `<one:OCRToken>` elements under `<one:Image>`. This repo passes the XML through untouched, so those tokens reach the client. This is the single largest source of noise on image-heavy pages. |
| "find_pages hits span all notebooks" | **Confirmed** | `HierarchyTools.cs:36-43` calls COM `FindPages(query,...)` with no scope; results are whatever OneNote returns across open notebooks. |
| "find_pages returns full XML elements" | **Corrected** | It does **not** return raw XML — `ParsePages` (`HierarchyParser.cs:41-52`) already projects to compact `{id, title, sectionId}`. So the *find* path is already lean; the *get_page* path is the problem. |
| "Can handle tables" | **Confirmed** | Tables survive the raw-XML round trip (`update_page` writes arbitrary page XML, `PageWriteTools.cs:54-64`). This is the capability we must preserve and must NOT regress. |

**Net correction:** the token problem is almost entirely in **`onenote_get_page`**,
not in the search/hierarchy tools. `find_pages`, `find_pages_by_date`,
`list_notebooks` already emit compact JSON (`HierarchyParser.cs`). That narrows
Stage-2 P0 to one new read tool plus one image-fetch helper.

### 1.3 What pp-onenote already has that we can reuse

- **Namespace-agnostic XML parsing** by `LocalName` (`HierarchyParser.cs:94-95`,
  `PageInfoMapper.cs`), so a new parser works across the 2007/2010/2013 schemas
  for free.
- **On-demand binary fetch** — `onenote_get_binary_page_content` takes a page ID
  + `CallbackID` and returns the decoded bytes (`BinaryContentTools.cs:18-37`).
  This is functionally the equivalent of noelroehrig's `get_image_data`; the
  compact schema's image handle can point straight at it, so **no new fetch tool
  is strictly required** (see open question Q3).
- **Title extraction** that prefers the real title run over the `name` attribute
  (`PageInfoMapper.cs:60-65`).
- **Pure/testable** model layer — every parser is COM-free and unit-tested
  (`PageInfoMapperTests.cs`, `HierarchyParserTests.cs`), so the compact parser can
  be fully verified here with fixture XML, exactly as the date filter was.

---

## 2. Compact item schema design

### 2.1 Design principles

1. **Additive & opt-in.** New tool `onenote_get_page_structured`. `onenote_get_page`
   (raw XML) stays byte-for-byte unchanged. No existing tool regresses.
2. **Strip bookkeeping by default.** Omit `author`, `authorResolutionID`,
   `lastModifiedBy`, `objectID`, creation/modified timestamps, and style
   definitions from items. Re-enable per field via `include=[...]` or `detail="full"`.
3. **Images by reference, never by value.** Default to a handle + geometry + alt
   text. Pixels only via an explicit fetch (reusing `get_binary_page_content`).
   OCR text is **opt-in** (`include_ocr=true`); per-token boxes are **never** emitted.
4. **Tables are first-class** (the capability gap vs. noelroehrig — we keep it).
5. **Bounded payloads.** Every list truncates with an explicit `"truncated": true`
   and a continuation hint rather than silently dropping content.
6. **Lossless-enough for round-trip later.** Each item keeps its OneNote `objectID`
   under `detail="full"` so a future compact *write* path can map edits back.

### 2.2 Top-level shape

```json
{
  "id": "{page-objectID}",
  "title": "Weekly notes",
  "level": 1,
  "outlines": [
    { "position": { "x": 36.0, "y": 84.0 }, "width": 468.0, "items": [ /* items */ ] }
  ],
  "truncated": false
}
```

- `outlines` mirror OneNote's `<one:Outline>` text boxes; most pages have one.
- `items` is an **ordered** array; order == document order.
- `position`/`width` included because they carry real layout meaning at trivial
  token cost; drop them with `include` if undesired.

### 2.3 Item types (JSON examples)

**Paragraph** (plain text; inline styling flattened to text by default):
```json
{ "type": "paragraph", "text": "Shipped the date filter today." }
```

**Heading** (OneNote encodes headings as styled `OE`/quick-style refs, not a tag —
we resolve the style and surface a level):
```json
{ "type": "heading", "level": 2, "text": "Open questions" }
```

**List item** (bulleted/numbered; nesting via `indent`):
```json
{ "type": "list_item", "list": "bullet", "indent": 0, "text": "First point" }
{ "type": "list_item", "list": "number", "indent": 1, "text": "Sub-point", "number": 1 }
```

**Inline / floating image** (handle only; pixels on demand):
```json
{
  "type": "image",
  "handle": "img:{callbackID}",
  "layout": "inline",
  "width": 320, "height": 180,
  "alt": "whiteboard sketch"
}
```
- `handle` encodes the `CallbackID` the existing `get_binary_page_content` needs.
- With `include_ocr=true`, an `"ocr": "...joined text..."` field is added. Per-word
  boxes are dropped unconditionally.

**Table** (first-class; the kept capability):
```json
{
  "type": "table",
  "columns": 3,
  "has_header": true,
  "rows": [
    { "cells": [ { "items": [ {"type":"paragraph","text":"Name"} ] },
                 { "items": [ {"type":"paragraph","text":"Qty"} ] },
                 { "items": [ {"type":"paragraph","text":"Note"} ] } ] },
    { "cells": [ { "items": [ {"type":"paragraph","text":"Widget"} ] },
                 { "items": [ {"type":"paragraph","text":"4"} ] },
                 { "items": [ {"type":"paragraph","text":""} ] } ] }
  ]
}
```
- Cells hold nested `items`, so a cell can contain paragraphs, lists, even images.
- `has_header` / merged-cell flags surfaced only if the COM XML exposes them
  (`<one:Cell>` attributes) — see open question Q4.

**Attachment / embedded file:**
```json
{ "type": "attachment", "handle": "file:{callbackID}", "name": "report.pdf", "mime": "application/pdf" }
```

**Ink (stylus) — explicitly unsupported for text extraction:**
```json
{ "type": "unsupported", "kind": "ink", "note": "handwriting; not represented as text" }
```
- Matches noelroehrig's `unsupported` marker. **Important for your use case:** the
  compact format saves tokens on the *text around* diagrams, but does **not** make
  ink readable. Rendering ink still needs a separate path (export/render-to-image).

**Other unsupported kinds** (future OneNote constructs, audio/video): same
`{"type":"unsupported","kind":"..."}` marker so nothing is silently dropped.

### 2.4 Proposed tool signature

```
onenote_get_page_structured(
  version,                     // required, same as every tool
  pageId,                      // required
  detail = "compact",         // "compact" | "full"
  include = [],               // e.g. ["position","objectId","timestamps"]
  include_ocr = false,        // add joined OCR text to images
  max_items = 2000            // bound; sets truncated=true past the cap
)  -> compact JSON (section 2.2)
```

Tool **description** will state the token trade-off plainly (agents pick tools from
descriptions): *"Returns a page as compact JSON (~10x smaller than
onenote_get_page). Text, headings, lists, tables, and image handles only — no
styling/authorship. Use this for reading; use onenote_get_page for raw-XML edits."*

---

## 3. Token expectation (estimate — to be measured)

The orientation note measured one real page (4 images, ~10 paragraphs):
pp-onenote raw `get_page` ≈ **20 KB / ~8-9k tokens** vs. noelroehrig structured
≈ **2.3 KB / ~700 tokens** — roughly **10x**. That figure is **from the client-side
observation, not yet reproduced here.** Stage-2 implementation will include a
fixture-based test asserting the compact JSON is **≤ ~15 %** of the raw XML for a
typical page, and I will report real before/after bytes+tokens on a fixture then.
Until that test runs, treat 10x as an estimate.

---

## 4. Licensing / attribution

- **This repo:** MIT, "OneNoteMcp contributors" (2026).
- **noelroehrig/onenote:** MIT, Noel Röhrig (2026).

We are borrowing the **design/idea** (structured JSON shape, `mcpref:`-style image
handles, `unsupported` markers), not Python source. Reimplementing an idea in C#
needs no attribution. **However**, if any schema text, docstrings, or code are
copied verbatim, MIT requires preserving Röhrig's copyright + license notice. Plan:
implement from scratch in C# and add a one-line credit in the new file header
("compact schema inspired by noelroehrig/onenote, MIT") as good-faith
acknowledgement even though strict attribution isn't triggered.

---

## 5. Open questions & COM limitations

- **Q1 — Headings.** OneNote has no heading element; headings are quick-style refs
  on `OE` (`<one:QuickStyleDef>` at page top + `quickStyleIndex` on the `OE`). The
  parser must resolve the style table to emit `heading.level`. Low risk, needs the
  style table parsed once per page.
- **Q2 — Inline styling.** Bold/italic/links live as HTML fragments inside `<one:T>`
  CDATA. Default plan: strip to plain text. Should we instead keep lightweight
  markdown (`**bold**`, `[text](url)`)? Markdown costs a few tokens but preserves
  links — **recommend markdown for links only**, plain text otherwise. Needs your call.
- **Q3 — Image fetch tool.** `onenote_get_binary_page_content` already fetches bytes
  by `CallbackID` (`BinaryContentTools.cs:18`). Do we (a) reuse it as-is and just
  document the handle→callbackID mapping, or (b) add a thin `onenote_get_image_data`
  alias returning base64 inline for parity with noelroehrig? **Recommend (a)** — no
  new tool, less surface.
- **Q4 — Merged cells / header rows.** Whether `has_header` and merged-cell spans
  are recoverable depends on what attributes the COM `<one:Table>`/`<one:Cell>` XML
  actually carries. **Must verify against a real table page on Windows** before
  promising these fields. Will mark them "best-effort" until confirmed.
- **Q5 — `version` auto-detection (P0 item 4).** The orientation asks to make
  `version` optional. This is a **cross-cutting change to all 38 tools'** signatures
  and the `ToolVersion.Guarded` gate, with real ambiguity risk (the repo
  deliberately has no default — see README "Why no default?"). **Recommend deferring**
  out of P0: ship the compact reader with the required `version` like every other
  tool, and treat auto-detect as a separate, clearly-scoped change.
- **Q6 — Write path (P1).** Round-tripping the compact schema (esp. tables) back to
  valid OneNote XML is the high-risk, Windows-test-heavy part. **Out of scope for
  this design doc**; to be designed separately once the read path is validated on
  your machine.

---

## 6. Proposed implementation order (next steps)

1. **P0a — compact reader (verifiable here):** new `CompactPageParser` (XML→schema
   in §2), new `onenote_get_page_structured` tool, fixture-based size-ratio tests.
   No Windows needed to build/test the parser.
2. **P0b — image handles & opt-in OCR:** map handles to existing binary fetch;
   strip OCR tokens; add `include_ocr`.
3. **Windows checkpoint (you):** verify on real pages incl. a table page (resolves
   Q4) and an ink page (confirms unsupported marker).
4. **P1 — lean navigation extras** (scoped list_pages, depth-limited hierarchy,
   ping) — small, additive.
5. **P1 — compact write path** (separate design) — the heavy, risky step; decide
   after P0 is proven.

# CLAUDE.md — development spec for this fork (pp-onenote MCP)

This file tells an AI coding agent (Claude Code) how to keep developing this repo the
same way it has been developed so far. Read it fully before changing anything.
Deeper background: `docs/structured-read-design.md` (Stage-2 design; parts of its
schema were refined later — where it disagrees with this file or the code, the code
and this file win).

---

## 1. What this is

- A C#/.NET 8 MCP server exposing **Microsoft OneNote desktop (Windows, COM)** to agents.
  Fork of `PetePeter/onenote-mcp`, maintained at **`Balzarotti-Lab/onenote-mcp`**.
- Owner / QA: Francisco Balzarotti (GitHub `fbalzarotti`). He tests every build live in
  Claude Desktop, where the server is registered as **`pp-onenote`** (exe at
  `C:\temp\pp-onenote-mcp\OneNoteMcp.exe`), reached through a `remote-devices` bridge.
- Goal of the fork: keep all ~40 original tools, add a **token-cheap read path**
  (structured JSON, image handles, page render) and **make the server teach agents how to
  use it** (instructions + tool descriptions).

## 2. Hard rules (do not break without the owner's explicit OK)

1. **Git remotes:** `origin` = PetePeter upstream (NOT ours — never push there).
   `myfork` = Balzarotti-Lab (ours). Push only to `myfork`, and only when asked.
2. **Branch:** work on `feature/structured-read` (or a new `feature/*` branch off it).
   Never commit straight to `main`. No PRs, no merges, no GitHub releases unless asked.
3. Commit identity: `fbalzarotti <fbalzarotti@users.noreply.github.com>`. Stage explicit
   paths; never commit stray local files (e.g. `.abacus.donotdelete`).
4. **A5 (writing pages from compact JSON) is gated:** do not implement it until the owner
   says go. If asked to start, **propose the JSON→XML schema first** and wait for review.
5. **No regressions:** existing tools keep their names, parameters and behaviour.
   `onenote_get_page` stays raw XML byte-for-byte. New behaviour is additive/opt-in.
   Do not change defaults (render format/size, detail levels) without asking.
6. Mutation/export tools keep a **required** `version`; reading/navigation tools have it
   **optional** (auto-detected) via `ToolVersion.GuardedAuto`. Keep that split.
7. Every claim in a description/instructions must be true for the code. Measured numbers
   only — label estimates as estimates.
8. Report honestly: separate "verified (how)" from "not verified". Unit tests passing is
   not the same as working against live OneNote.

## 3. Build, test, ship

```powershell
dotnet build OneNoteMcp.sln
dotnet test  OneNoteMcp.sln                      # full suite; COM tests need OneNote
$env:ONENOTE_COM_REQUIRED=1; dotnet test OneNoteMcp.sln   # fail (not skip) without COM
```

- COM-free unit tests (run anywhere, fast): filter
  `FullyQualifiedName~ImageProcessing|FullyQualifiedName~HierarchyParser|FullyQualifiedName~ServerScaffold|FullyQualifiedName~ServerInstructions|FullyQualifiedName~ServerInitialize|FullyQualifiedName~ImageHandle|FullyQualifiedName~RenderTools|FullyQualifiedName~CompactPageParser`
  (114 passing at commit `748c970`).
- Integration tests build a fixture notebook in `%TEMP%` via COM and tear it down.
- Test build for the owner (self-contained, embeds the git hash so `onenote_ping` reports
  `1.0.0+<sha>`; delete obj/bin first or the hash can go stale):
  ```powershell
  Remove-Item -Recurse -Force src\OneNoteMcp\obj\Release, src\OneNoteMcp\bin\Release -ErrorAction SilentlyContinue
  dotnet publish src\OneNoteMcp\OneNoteMcp.csproj -c Release -r win-x64 --self-contained true -o out\onenote-mcp
  ```
  Commit BEFORE publishing so the hash matches. Deploy = copy `out\onenote-mcp\*` over
  `C:\temp\pp-onenote-mcp\` (quit Claude Desktop first — the exe is locked while running),
  then fully restart Claude Desktop so it re-fetches `tools/list`.
- `scripts/Verify-Instructions.ps1` pipes `initialize` into the exe and prints PASS if the
  `instructions` field is present.
- `deployToClaude.py` registers a published copy with Claude **Code** (user scope).

## 4. Architecture & code conventions

- .NET 8 generic host, MCP over **stdio**. **stdout is the protocol — log only to stderr.**
  SDK: `ModelContextProtocol` 1.4.0. `ServerHost.CreateBuilder` sets
  `options.ServerInstructions = ServerInstructions.Text` and registers tools from the assembly.
- Tools = static methods in `src/OneNoteMcp/Tools/*` with `[McpServerTool(Name="onenote_*")]`
  + `[Description]` on the method and every parameter. Return a string (JSON or message).
- All COM goes through `OneNoteSession` (single semaphore, STA executor, retry, recreate).
  Route via `ToolVersion.Guarded*/GuardedAuto` with a `Capability` → version gating before
  COM, and `ToolError.Guard` maps exceptions to readable errors (never throw out of a tool).
- **Parsing lives in `src/OneNoteMcp/Model/*` and is COM-free and unit-tested** with inline
  XML fixtures (match by `LocalName`, namespace-agnostic across 2007/2010/2013 schemas).
  New logic should follow this: pure parser + thin tool wrapper.
- JSON output: camelCase, omit nulls (`CompactPageParser.SerializerOptions`). Exception kept
  for compatibility: table `has_header`.
- Files (images, renders) are written to a temp/output dir and returned as
  `{path, bytes, ...}` — **never base64 in JSON**.
- Publish/export (`onenote_render_page`, `onenote_export_pdf`) is slow and can wedge
  OneNote: reuse the existing publish safeguards (`interPublishDelayMs`, file-ready wait,
  clear error + retry hint). Never loop publishes.
- Two interop assemblies in `lib/` (modern embedded, 2007 with `extern alias Legacy`) —
  see comments in `OneNoteMcp.csproj`. Early binding only; late-bound COM does not work.

## 5. Agent-guidance contract (Part B) — keep it in sync

Agents choose tools from **(a)** the server `instructions` and **(b)** tool descriptions.
Verified fact: Claude Desktop receives `instructions` but does **not** show it to the
model, so **tool descriptions are the reliable channel**. Claude also lists some tools as
*deferred* (found via ToolSearch), so the **first words of each description** matter.

- `src/OneNoteMcp/ServerInstructions.cs`: **150–400 words** (test-enforced); every
  `onenote_*` name in it must be a registered tool (test-enforced). Starts with the
  ROUTING line.
- Entry-point tools start their description with a `ROUTING:` sentence:
  `onenote_find_pages`, `onenote_get_page_structured`, `onenote_render_page`,
  `onenote_get_binary_page_content`.
- Every description states **what it returns, size/cost, and when to prefer it or a
  cheaper tool**, and names the usual next tool.
- README "For agents" section mirrors the guidance. If you rename/add a tool, update
  `ServerScaffoldTests` (expects **43** tools), instructions, README.

Canonical read path:
`find_pages` → `get_page_structured` → (ink hint or exact layout) `render_page`
(cheap: `format=jpeg`, `maxWidth` 500–800 ≈ 40 KB vs ≈146 KB default PNG) →
`get_binary_page_content` only to view one specific image. Typed pages never need a render.

## 6. Feature spec — current behaviour (as of `748c970`)

**`onenote_get_page_structured(pageId, detail="compact"|"full", includeOcr=false, keepEmpty=false, maxItems=2000, version?)`**
- Fetches page XML with PageInfo `fileType` (NOT `binaryData`, which suppresses CallbackIDs).
- Output: `{id, title, level, outlines:[{position?, width?, items:[...]}], unsupported?, hint?, truncated, truncatedReason?}`.
- Items (`type` first): `paragraph{text}` (links kept as `[text](url)`, other inline HTML
  flattened), `heading{level,text}` (from QuickStyleDef), `list_item{list:bullet|number, indent, number?, text}`,
  `image{handle, layout, width?, height?, alt?, ocr?}`, `table{columns, has_header, rows}`,
  `attachment{handle, name, mime?}`, `unsupported{kind, count?, bbox?}`.
- Tables: rows are arrays; a cell is a **string** (multi-paragraph joined by `\n`, empty =
  `""`), and an object `{items:[...]}` only when it holds non-text content.
- Defaults omit empty paragraphs/rows, author/timestamps/objectIds, OCR. `detail=full`
  adds objectId/author/lastModified. Per-word OCR boxes are never emitted.
- Ink → `unsupported{kind:"ink"}` + top-level `hint` telling the agent to render.
- Target sizes (measured live): typical page ≈10× smaller than raw; table page
  "Unlimited exposures in MF FPGA" ≤5% of raw.

**Image handles** (`Model/ImageHandle.cs`): `img:{pageId}|{callbackId}` or
`img:{pageId}|obj:{objectId}`. Agents must copy them verbatim.

**`onenote_get_binary_page_content(callbackId|img-handle, pageId?, maxDimension?, format?, quality=80, outputDir?, version?)`**
→ writes file, returns `{path, bytes, ...}`; pageId optional when given a full handle;
a bare callback id without pageId gives a clear "pageId required" error.

**`onenote_render_page(pageId, dpi=96, maxWidth?, maxHeight?, format="png", quality=80, pages="1", cropToInk=false, outputDir?, version?)`**
→ Publish API → PDF → PDFtoImage/SkiaSharp raster → `[{path, bytes, width, height, page, pageCount}]`.
`pages`: `"1"`, `"1-3"`, `"1,3"`, `"all"` (case/space-insensitive). `cropToInk` trims only
uniform blank margins (never drops content; small saving on ruled pages — by design).

**`onenote_find_pages(query, notebookId?, sectionId?, startDate?, endDate?, dateField="modified", limit=0, version?)`**
→ ranked hits (exact title first) `{id, title, lastModified, sectionId, sectionName, notebookId, notebookName}`.

**`onenote_list_pages(sectionId, limit=100, offset=0)`** → `{id, title, level, lastModified}`.

**`onenote_list_hierarchy(depth=2, startNodeId?)`** → `{type, id, name, children?}`, names+ids only.
Depth counts levels **below** the start node; **every nesting level counts, section groups
included**; unknown `startNodeId` → empty. With startNodeId the full subtree (`HsPages`) is
fetched, then cut by depth.

**`onenote_ping`** → server version (`1.0.0+<sha>`) + detected OneNote. `onenote_diagnostics` → fuller health.

## 7. History & status

- Stage 1 (find_pages_by_date) merged to fork `main`, released as `v1.1.0`.
- Stage 2 / Round 2–3 (structured read, handles, render, A1–A4, Part B) on
  `feature/structured-read`, not merged, not released.
- Live-QA issues D1–D10 (round 4): D3, D4, D5, D8, D9, D10 fixed and verified live;
  D1 resolved via tool descriptions (instructions field ignored by Claude Desktop — client
  limitation); D2 closed by design; D6 description-only; **D7 fixed in `748c970`
  (unit-tested) — live re-test pending.**

**Round-5 additions (D11/D12/D13/D15, all additive, defaults unchanged; unit-tested, live re-test pending):**
`get_page_structured(collapseInk=false)` folds ink-only outlines into one aggregate ink item (D11);
page with no content gets `"empty":true` (D15); ink hint now says to check `pageCount` and use `pages="all"` (D13);
`render_page(includeImage=false)` additionally returns inline image content, max 4 images / 3 MB (D12; the tool now returns
`CallToolResult`, text block identical to before). D14 closed by design: the "^J" in a section name is literal stored data (raw XML + file path), not an encoded newline; only real control chars are replaced in compact output. `list_hierarchy` page nodes carry `level` for sub-pages. Round 6: new tool `onenote_find_nodes` (name search over notebooks/groups/sections, full `path`, `truncated`); `find_pages` hits add `sectionGroupPath`; `render_page` `pages` accepts open ranges (`"2-"`) and now THROWS on invalid input (previously garbage silently meant "all"). Local QA loop: `scripts/Install-Build.ps1`, `scripts/qa/live_qa.py`
(see `docs/local-dev-setup.md`). The cloud session can cross-build win-x64 (`EnableWindowsTargeting=true`); a local
Claude Code session on the PC installs the zip and runs the QA.

## 8. Backlog / open items (ask before starting any)

1. Live re-test of D7 (prompt the owner; see §9).
2. Optional `ONENOTE_MCP_TRACE=1` flag: write each tool call + result summary as JSONL to
   disk so live QA returns machine logs instead of prose.
3. Optionally spread a compact ROUTING note into more high-traffic descriptions.
4. Q4: table merged-cell spans / header rows — COM XML does not expose spans; verify on a
   real page before promising anything.
5. PR `feature/structured-read` → fork `main`, then release (v1.2.0) — only when asked.
6. **A5** compact write path (gated, schema proposal first — see §2.4).

## 9. QA workflow with the owner

- Each change round: implement → COM-free tests → (on Windows) full tests → commit →
  publish → owner deploys and runs a numbered test prompt in Claude Desktop → owner reports
  results as a table → fixes become new D-numbers (D11, …).
- When handing over a build, give: commit sha, what changed, a **copy-paste test prompt**
  with explicit expected results per step, and the list of things NOT verified.
- Live tests are read-only unless the owner says otherwise; new files go to a scratch folder.

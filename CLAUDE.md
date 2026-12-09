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

1. **Git remotes:** never push to PetePeter's upstream (`PetePeter/onenote-mcp`). Ours is
   `Balzarotti-Lab/onenote-mcp`. In the original VM clone `origin` = upstream and `myfork` = ours;
   in the cloud/PC clones `origin` already points at ours — run `git remote -v` first. Push only when asked.
2. **Branch:** work on a `feature/*` branch (`feature/structured-read` is merged into `main` as of PR #2;
   branch new work off `main`). Never commit straight to `main`. No PRs, no merges, no GitHub releases unless asked.
   Cloud agent sessions are not allowed to create GitHub releases (HTTP 403) — the owner creates them.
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
  (132 passing at commit `69dc3b6`; the cloud container can run them: install `dotnet-sdk-8.0` via apt and set `EnableWindowsTargeting=true`).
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
- **Cloud→PC QA loop (preferred):** a cloud session builds (`dotnet publish -r win-x64 --self-contained`,
  `EnableWindowsTargeting=true`), sends the zip to the owner in chat; the owner downloads it; a local Claude Code
  session on the PC (reached with `send_message`; its replies do not come back, read its transcript with `list_events`)
  runs `scripts\Install-Build.ps1 -Zip <zip> -RunQA` (installs to `%LOCALAPPDATA%\onenote-mcp-test`; `-Promote` also
  replaces Claude Desktop's `%LOCALAPPDATA%\onenote-mcp`, which needs a Desktop restart). `scripts/qa/live_qa.py`
  drives the exe over stdio (read-only); config in `scripts/qa/qa.config.json` (git-ignored; see `.example`). See
  `docs/local-dev-setup.md`.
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
  `ServerScaffoldTests` (expects **45** tools), instructions, README.

Canonical read path:
`find_pages` → `get_page_structured` → (ink hint or exact layout) `render_page`
(cheap: `format=jpeg`, `maxWidth` 500–800 ≈ 40 KB vs ≈146 KB default PNG) →
`get_binary_page_content` only to view one specific image. Typed pages never need a render.

## 6. Feature spec — current behaviour (as of `69dc3b6`, merged in PR #2)

**`onenote_get_page_structured(pageId, detail="compact"|"full", includeOcr=false, keepEmpty=false, maxItems=2000, version?, collapseInk=false)`**
- Fetches page XML with PageInfo `fileType` (NOT `binaryData`, which suppresses CallbackIDs).
- Output: `{id, title, level, outlines:[{position?, width?, items:[...]}], items?, unsupported?, hint?, empty?, truncated, truncatedReason?}`.
- Items (`type` first): `paragraph{text}` (links kept as `[text](url)`, other inline HTML
  flattened), `heading{level,text}` (from QuickStyleDef), `list_item{list:bullet|number, indent, number?, text}`,
  `image{handle, layout, width?, height?, alt?, ocr?}`, `table{columns, has_header, rows}`,
  `attachment{handle, name, mime?}`, `unsupported{kind, count?, bbox?}`.
- Tables: rows are arrays; a cell is a **string** (multi-paragraph joined by `\n`, empty =
  `""`), and an object `{items:[...]}` only when it holds non-text content.
- Defaults omit empty paragraphs/rows, author/timestamps/objectIds, OCR. `detail=full`
  adds objectId/author/lastModified. Per-word OCR boxes are never emitted.
- Ink → `unsupported{kind:"ink"}` + top-level `hint` telling the agent to render (and to check `pageCount` / use `pages="all"`). `collapseInk=true` folds ink-only outlines into one `{kind:ink,count}` item (≈9.8 KB → 0.75 KB on the live test page). A page with no content at all gets `"empty":true`.
- Target sizes (measured live): typical page ≈10× smaller than raw; table page
  "Unlimited exposures in MF FPGA" ≤5% of raw.

**Image handles** (`Model/ImageHandle.cs`): `img:{pageId}|{callbackId}` or
`img:{pageId}|obj:{objectId}`. Agents must copy them verbatim.

**`onenote_get_binary_page_content(callbackId|img-handle, pageId?, maxDimension?, format?, quality=80, outputDir?, version?)`**
→ writes file, returns `{path, bytes, ...}`; pageId optional when given a full handle;
a bare callback id without pageId gives a clear "pageId required" error.

**`onenote_render_page(pageId, dpi=96, maxWidth?, maxHeight?, format="png", quality=80, pages="1", cropToInk=false, outputDir?, version?, includeImage=false)`**
→ Publish API → PDF → PDFtoImage/SkiaSharp raster → `[{path, bytes, width, height, page, pageCount}]`.
`pages`: `"1"`, `"1-3"`, `"1,3"`, `"2-"` (page 2 to the end), `"all"` (case/space-insensitive); invalid values throw a clear error (validated before the slow publish). `includeImage=true` also returns the page image(s) inline as MCP image content (max 4 images / 3 MB) — the only way a cloud-linked session can see a render, since the file path is on the PC; the tool returns `CallToolResult` with a text block identical to the string result. `cropToInk` trims only
uniform blank margins (never drops content; small saving on ruled pages — by design).

**`onenote_find_pages(query, notebookId?, sectionId?, startDate?, endDate?, dateField="modified", limit=0, version?)`**
→ ranked hits (exact title first) `{id, title, lastModified, sectionId, sectionName, notebookId, notebookName, sectionGroupPath?}` (`sectionGroupPath` only when the section sits inside a section group).

**`onenote_find_nodes(query, types="notebook,sectionGroup,section", startNodeId?, limit=20, version?)`** → `{totalMatches, truncated, hits:[{type, id, name, path}]}`; name search (case- and accent-insensitive substring, exact → prefix → substring) over notebooks / section groups / sections with the full `path`; recycle-bin groups skipped; names matched as stored. Pages are NOT searched (use `find_pages`).

**`onenote_list_pages(sectionId, limit=100, offset=0)`** → `{id, title, level, lastModified}`.

**`onenote_list_hierarchy(depth=2, startNodeId?)`** → `{type, id, name, children?, level?}`, names+ids only; `level` appears only on sub-pages (pageLevel > 1).
Depth counts levels **below** the start node; **every nesting level counts, section groups
included**; unknown `startNodeId` → empty. With startNodeId the full subtree (`HsPages`) is
fetched, then cut by depth.

**`onenote_move_page(version, pageId, targetSectionId)`** → native `UpdateHierarchy` move (verified on a throwaway notebook: same notebook, section group, other notebook; new page id, old id stops resolving). Moves the page plus its subpages (following deeper-level pages) in order keeping levels; appended at the end of the target; verifies the target shows the pages before returning; no delete involved. Returns `{oldPageId,pageId,title,level,sectionId,sectionPath,subpages}`.

**`onenote_append_to_table_cell(version, pageId, rowLabel, columnHeader, text)`** → `Model/TableCellEditor` re-sends the ONE table paragraph (all rows/cells, objectIDs kept) with paragraphs added to the target cell (fills a lone empty paragraph instead of leaving a blank line). LESSON (live QA, build 701e1d3): a partial update that lists only one Row/Cell makes OneNote REPLACE the table's rows (204 cells → 1), so never send a partial table. The update must also carry the page's `TagDef`s (else 0x80042001 invalid XML); it deliberately omits `QuickStyleDef`s (re-sending them duplicated the definition on every edit) — whether OneNote accepts that is checked by `write_qa.py`. Refuses tables containing image/attachment/ink/nested table; throws before writing on no table / missing / ambiguous row or column; reads back, and if ≠1 cell changed restores the original table and errors. `scripts/qa/write_qa.py` is the write-QA (throwaway notebooks only).

**`onenote_ping`** → server version (`1.0.0+<sha>`) + detected OneNote. `onenote_diagnostics` → fuller health.

## 7. History & status

- Stage 1 (find_pages_by_date) merged to fork `main`, released as `v1.1.0`.
- Stage 2 / Round 2–3 (structured read, handles, render, A1–A4, Part B) on
  `feature/structured-read`, not merged, not released.
- Live-QA issues D1–D10 (round 4): D3, D4, D5, D8, D9, D10 fixed and verified live;
  D1 resolved via tool descriptions (instructions field ignored by Claude Desktop — client
  limitation); D2 closed by design; D6 description-only; D7 fixed in `748c970`, **verified live**
  (group depth 1/2/3 = 7/111/160 nodes, matching raw XML).

**Round 5–6 (D11–D15 + `find_nodes`) — all additive; verified live on build `69dc3b6` (30 QA checks, 0 FAIL;
Claude Desktop smoke test 7/7):**
- D11 `collapseInk`; D12 `includeImage` (inline image content); D13 ink hint mentions `pageCount`/`pages="all"`;
  D15 `"empty":true`.
- D14 closed by design: the `^J` in the section name "Atracciones^J paseos y otros" (notebook Projekt Wien) is literal
  stored data (raw XML and file path contain it), not an encoded newline; compact output replaces only real control chars.
- `list_hierarchy` page nodes carry `level` for sub-pages; new tool `onenote_find_nodes`; `find_pages` `sectionGroupPath`;
  `render_page` `pages` open ranges and strict validation (previously garbage silently meant "all").
- Status: PR #2 merged into `main` (`c479f19`). **GitHub release v1.2.0 is created by the owner** (cloud sessions get 403).
  Still not verified: inline images displayed in a cloud-linked claude.ai session; the COM integration test suite on this build.

## 8. Backlog / open items (ask before starting any)

1. Check that inline images (`includeImage`) display in a cloud-linked claude.ai session.
2. Optional `ONENOTE_MCP_TRACE=1` flag: write each tool call + result summary as JSONL to
   disk so live QA returns machine logs instead of prose.
3. Optionally spread a compact ROUTING note into more high-traffic descriptions.
4. Q4: table merged-cell spans / header rows — COM XML does not expose spans; verify on a
   real page before promising anything.
5. Release v1.2.0 (owner creates it; PR #2 is merged). Later releases: same.
6. **A5** compact write path (gated, schema proposal first — see §2.4).

## 9. QA workflow with the owner

- Each change round: implement → COM-free tests → (on Windows) full tests → commit →
  publish → owner deploys and runs a numbered test prompt in Claude Desktop → owner reports
  results as a table → fixes become new D-numbers (D11, …).
- When handing over a build, give: commit sha, what changed, a **copy-paste test prompt**
  with explicit expected results per step, and the list of things NOT verified.
- Live tests are read-only unless the owner says otherwise; new files go to a scratch folder.

#!/usr/bin/env python3
"""Automated live QA for the OneNote MCP server. Runs on the Windows box that has
OneNote desktop; drives the real exe over stdio and writes a report.

  python scripts/qa/live_qa.py --exe C:\\path\\OneNoteMcp.exe [--config scripts/qa/qa.config.json]
                               [--expect-sha 748c970] [--only d7,routing] [--out qa-reports]

Exit code 0 = no FAIL, 1 = at least one FAIL. INFO/WARN rows never fail the run.
Read-only: only list/find/get/render tools are called.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import sys
import traceback
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mcp_stdio import McpClient, McpError  # noqa: E402

RESULTS: list[dict] = []


def rec(scenario: str, check: str, status: str, detail: str = ""):
    RESULTS.append({"scenario": scenario, "check": check, "status": status, "detail": detail})
    print(f"[{status:4}] {scenario}: {check}" + (f" -- {detail}" if detail else ""), flush=True)


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def count_by_depth(nodes, depth=1, acc=None):
    acc = acc if acc is not None else {}
    for n in nodes or []:
        acc[depth] = acc.get(depth, 0) + 1
        count_by_depth(n.get("children"), depth + 1, acc)
    return acc


def walk(nodes):
    for n in nodes or []:
        yield n
        yield from walk(n.get("children"))


def raw_counts(xml_text: str, max_depth: int):
    """Ground truth from raw get_hierarchy XML: node counts per level below the root element."""
    root = ET.fromstring(xml_text)
    kinds = {"Notebook", "SectionGroup", "Section", "Page"}
    acc: dict[int, int] = {}

    def rec_walk(el, depth):
        for ch in el:
            if local(ch.tag) in kinds:
                acc[depth] = acc.get(depth, 0) + 1
                rec_walk(ch, depth + 1)
    # root element itself is the start node
    rec_walk(root, 1)
    return {d: c for d, c in acc.items() if d <= max_depth}


def find_node(nodes, name, types=("Notebook", "SectionGroup", "Section")):
    for n in walk(nodes):
        if n.get("name") == name and n.get("type") in types:
            return n
    return None


def find_page(c: McpClient, spec: dict):
    hits, err, _ = c.call_json("onenote_find_pages", {"query": spec["title"], "limit": 10})
    if err or not isinstance(hits, list):
        return None, f"find_pages failed: {str(hits)[:200]}"
    for h in hits:
        if h.get("title") == spec["title"] and h.get("sectionName") == spec.get("section", h.get("sectionName")) \
                and h.get("notebookName") == spec.get("notebook", h.get("notebookName")):
            return h, ""
    return None, f"no exact hit for {spec} among {len(hits)} hits"


# ---------------------------------------------------------------- scenarios
def s_smoke(c, cfg, args):
    ver = c.server_info.get("version", "")
    rec("smoke", "initialize returns instructions", "PASS" if c.instructions else "FAIL",
        f"{len(c.instructions or '')} chars")
    tools = c.list_tools()
    rec("smoke", "tool count == 43", "PASS" if len(tools) == 43 else "FAIL", str(len(tools)))
    text, err, _ = c.call("onenote_ping")
    rec("smoke", "ping ok", "FAIL" if err else "PASS", text[:160].replace("\n", " "))
    if args.expect_sha:
        ok = args.expect_sha in text or args.expect_sha in ver
        rec("smoke", f"build contains {args.expect_sha}", "PASS" if ok else "FAIL", f"serverInfo.version={ver}")


def s_d7(c, cfg, args):
    h = cfg.get("hierarchy") or {}
    tree, err, _ = c.call_json("onenote_list_hierarchy", {"depth": 3})
    if err or not isinstance(tree, list):
        rec("d7", "root depth=3", "FAIL", str(tree)[:200]); return
    grp = find_node(tree, h.get("sectionGroup"), ("SectionGroup",))
    if not grp:
        rec("d7", f"locate section group {h.get('sectionGroup')}", "FAIL", "not found"); return
    xml, err, _ = c.call("onenote_get_hierarchy", {"nodeId": grp["id"], "scope": "pages"})
    if err:
        rec("d7", "raw ground truth", "FAIL", xml[:200]); return
    truth = raw_counts(xml, 3)
    for d in (1, 2, 3):
        out, err, _ = c.call_json("onenote_list_hierarchy", {"startNodeId": grp["id"], "depth": d})
        if err or not isinstance(out, list):
            rec("d7", f"group depth={d}", "FAIL", str(out)[:200]); continue
        got = count_by_depth(out)
        exp_total = sum(truth.get(i, 0) for i in range(1, d + 1))
        ok = sum(got.values()) == exp_total and max(got, default=0) <= d
        rec("d7", f"group depth={d} node count matches raw XML", "PASS" if ok else "FAIL",
            f"got {sum(got.values())} (by level {got}), expected {exp_total} ({truth})")
    sec = find_node(tree, h.get("plainSection"), ("Section",)) or find_node(list(walk(tree)), h.get("plainSection"))
    if sec:
        out, err, _ = c.call_json("onenote_list_hierarchy", {"startNodeId": sec["id"], "depth": 1})
        ok = isinstance(out, list) and all(n.get("type") == "Page" for n in out)
        rec("d7", "plain section depth=1 -> pages only", "PASS" if ok else "FAIL", f"{len(out) if isinstance(out, list) else out}")
    out, err, _ = c.call_json("onenote_list_hierarchy", {"startNodeId": "{00000000-0000-0000-0000-000000000000}{1}{B0}", "depth": 2})
    empty = (isinstance(out, list) and len(out) == 0) or err or (isinstance(out, str) and out)
    rec("d7", "bogus startNodeId -> empty/clear error (not whole notebook)", "PASS" if empty else "FAIL", str(out)[:120])
    r2, _, _ = c.call_json("onenote_list_hierarchy", {"depth": 2})
    rec("d7", "root depth=2 (report)", "INFO", str(count_by_depth(r2)) if isinstance(r2, list) else str(r2)[:100])


def s_d14(c, cfg, args):
    tree, err, _ = c.call_json("onenote_list_hierarchy", {"depth": 3})
    if isinstance(tree, list):
        subs = [n for n in walk(tree) if n.get("type") == "Page" and n.get("level")]
        rec("d14", "sub-pages carry level in list_hierarchy (report)", "INFO", f"{len(subs)} sub-pages with level")
    bad = [n["name"] for n in walk(tree) if isinstance(tree, list) and (any(ord(ch) < 32 for ch in n.get("name", "")))] \
        if isinstance(tree, list) else []
    rec("d14", "names free of real control characters (a literal ^J in a name is real data, D14 closed)", "PASS" if not bad else "FAIL", f"{len(bad)} offenders: {bad[:3]}")


def s_ink(c, cfg, args):
    spec = cfg.get("inkPage")
    if not spec: return
    hit, why = find_page(c, spec)
    if not hit: rec("ink", "locate page", "FAIL", why); return
    text, err, secs = c.call("onenote_get_page_structured", {"pageId": hit["id"]})
    rec("ink", "structured returns hint to render", "PASS" if (not err and '"hint"' in text) else "FAIL", f"{len(text)} bytes in {secs:.1f}s")
    rec("ink", "D11 structured size on ink page (lower is better)", "INFO", f"{len(text)} bytes")
    col, e3, _ = c.call("onenote_get_page_structured", {"pageId": hit["id"], "collapseInk": True})
    rec("ink", "D11 collapseInk shrinks output and keeps hint", "PASS" if (not e3 and len(col) < len(text) and '"hint"' in col) else "FAIL",
        f"{len(text)} -> {len(col)} bytes")
    rs, err, secs = c.call_json("onenote_render_page", {"pageId": hit["id"], "format": "jpeg", "maxWidth": 800, "cropToInk": True}, timeout=300)
    if err or not isinstance(rs, list) or not rs:
        rec("ink", "render page 1", "FAIL", str(rs)[:200]); return
    p = rs[0]
    exists = os.path.isfile(p["path"]) and os.path.getsize(p["path"]) == p["bytes"]
    rec("ink", "render file exists with reported size", "PASS" if exists else "FAIL", f"{p['path']} {p['bytes']}B {p['width']}x{p['height']} in {secs:.1f}s")
    inl, e4, _ = c.call("onenote_render_page", {"pageId": hit["id"], "format": "jpeg", "maxWidth": 500, "includeImage": True}, timeout=300)
    rec("ink", "D12 includeImage returns inline image content", "PASS" if (not e4 and len(c.last_images) >= 1) else "FAIL",
        f"{len(c.last_images)} image block(s)")
    pc = p.get("pageCount", 1)
    rec("ink", "D13 pageCount (hint should mention extra pages if >1)", "INFO",
        f"pageCount={pc} (informational; the hint check below is the pass/fail)")
    hint_ok = 'pages=' in (json.loads(text).get('hint', '') if text.lstrip().startswith('{') else '')
    rec("ink", "D13 hint tells the agent to check pageCount / pages=\"all\"", "PASS" if hint_ok else "FAIL")
    if pc > 1:
        rs2, err, _ = c.call_json("onenote_render_page", {"pageId": hit["id"], "format": "jpeg", "maxWidth": 800, "pages": "all"}, timeout=600)
        rec("ink", "pages=all renders every page", "PASS" if (isinstance(rs2, list) and len(rs2) == pc) else "FAIL",
            f"{len(rs2) if isinstance(rs2, list) else rs2}")


def s_typed(c, cfg, args):
    spec = cfg.get("typedPage")
    if not spec: return
    hit, why = find_page(c, spec)
    if not hit: rec("typed", "locate page", "FAIL", why); return
    raw, e1, _ = c.call("onenote_get_page", {"pageId": hit["id"], "detail": "basic"})
    st, e2, secs = c.call_json("onenote_get_page_structured", {"pageId": hit["id"]})
    if e1 or e2 or not isinstance(st, dict):
        rec("typed", "read", "FAIL", f"raw_err={e1} structured_err={e2}: {(raw if e1 else str(st))[:300]}"); return
    rec("typed", "has outlines", "PASS" if st.get("outlines") else "FAIL", f"{len(st.get('outlines', []))} outlines")
    ratio = len(json.dumps(st)) / max(1, len(raw))
    rec("typed", "structured much smaller than raw XML", "PASS" if ratio < 0.3 else "WARN", f"{ratio:.1%} of raw ({len(raw)}B raw)")


def s_empty(c, cfg, args):
    spec = cfg.get("emptyPage")
    if not spec: return
    hit, why = find_page(c, spec)
    if not hit: rec("d15", "locate page", "FAIL", why); return
    st, err, _ = c.call_json("onenote_get_page_structured", {"pageId": hit["id"]})
    flagged = isinstance(st, dict) and st.get("empty") is True
    rec("d15", "empty page flagged explicitly (\"empty\": true)", "PASS" if flagged else "WARN", json.dumps(st)[:160])


def s_nodes(c, cfg, args):
    h = cfg.get("hierarchy") or {}
    name = h.get("sectionGroup")
    if not name: return
    r, err, _ = c.call_json("onenote_find_nodes", {"query": name})
    ok = not err and isinstance(r, dict) and any(x.get("name") == name and x.get("type") == "SectionGroup" for x in r.get("hits", []))
    rec("nodes", f"find_nodes finds section group {name!r}", "PASS" if ok else "FAIL", str(r)[:200])
    if ok:
        hit = next(x for x in r["hits"] if x["name"] == name and x["type"] == "SectionGroup")
        rec("nodes", "hit carries a full path", "PASS" if " / " in hit.get("path", "") else "FAIL", hit.get("path", ""))
        r2, e2, _ = c.call_json("onenote_find_nodes", {"query": name, "types": "section", "limit": 1})
        rec("nodes", "types filter + limit + truncated flag", "PASS" if (not e2 and isinstance(r2, dict) and all(x["type"] == "Section" for x in r2.get("hits", [])) and len(r2.get("hits", [])) <= 1) else "FAIL", str(r2)[:160])
    r3, e3, _ = c.call_json("onenote_find_nodes", {"query": "Atracciones"})
    rec("nodes", "literal ^J name found (report)", "INFO", str([x.get("path") for x in r3.get("hits", [])] if isinstance(r3, dict) else r3)[:200])
    r4, e4, _ = c.call("onenote_find_nodes", {"query": "x", "types": "bogus"})
    rec("nodes", "unknown type gives a clear error", "PASS" if "Unknown type" in r4 else "FAIL", r4[:120])
    spec = cfg.get("typedPage")
    if spec:
        hit2, why = find_page(c, spec)
        rec("nodes", "find_pages hit has sectionGroupPath when in a group (report)", "INFO", json.dumps({k: hit2.get(k) for k in ("sectionName", "sectionGroupPath")}) if hit2 else why)


def s_pages_sel(c, cfg, args):
    spec = cfg.get("inkPage")
    if not spec: return
    hit, why = find_page(c, spec)
    if not hit: rec("pages", "locate page", "FAIL", why); return
    rs, e, _ = c.call_json("onenote_render_page", {"pageId": hit["id"], "format": "jpeg", "maxWidth": 400, "pages": "2-"}, timeout=300)
    ok = not e and isinstance(rs, list) and rs and all(x.get("page", 0) >= 2 for x in rs)
    rec("pages", 'pages="2-" renders page 2 to the end only', "PASS" if ok else "FAIL", str(rs)[:200])
    t, e2, _ = c.call("onenote_render_page", {"pageId": hit["id"], "pages": "x"})
    rec("pages", "invalid pages value gives a clear error (not a full render)", "PASS" if "Invalid pages" in t else "FAIL", t[:140])


SCENARIOS = {"nodes": s_nodes, "pages": s_pages_sel, "smoke": s_smoke, "d7": s_d7, "d14": s_d14, "ink": s_ink, "typed": s_typed, "empty": s_empty}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", required=True)
    ap.add_argument("--config", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "qa.config.json"))
    ap.add_argument("--expect-sha")
    ap.add_argument("--only", help="comma list: " + ",".join(SCENARIOS))
    ap.add_argument("--out", default="qa-reports")
    args = ap.parse_args()
    cfg = json.load(open(args.config, encoding="utf-8")) if os.path.isfile(args.config) else {}
    if not cfg: print(f"(no config at {args.config}; data-dependent scenarios will be skipped)")
    names = args.only.split(",") if args.only else list(SCENARIOS)
    c = McpClient(args.exe)
    try:
        c.initialize()
        for n in names:
            if n != "smoke" and not cfg:
                rec(n, "skipped", "SKIP", "no config"); continue
            try:
                SCENARIOS[n](c, cfg, args)
            except (McpError, KeyError, ET.ParseError) as e:
                rec(n, "scenario crashed", "FAIL", f"{type(e).__name__}: {e}")
            except Exception:
                rec(n, "scenario crashed", "FAIL", traceback.format_exc(limit=3))
    finally:
        stderr = list(c.stderr_lines)
        c.close()
    os.makedirs(args.out, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    base = os.path.join(args.out, f"live-qa-{stamp}")
    json.dump({"results": RESULTS, "serverStderrTail": stderr[-50:]}, open(base + ".json", "w", encoding="utf-8"), indent=2)
    with open(base + ".md", "w", encoding="utf-8") as f:
        f.write("| scenario | check | status | detail |\n|---|---|---|---|\n")
        for r in RESULTS:
            f.write(f"| {r['scenario']} | {r['check']} | {r['status']} | {r['detail'].replace('|', '/')} |\n")
    fails = sum(r["status"] == "FAIL" for r in RESULTS)
    print(f"\n{len(RESULTS)} checks, {fails} FAIL. Report: {base}.md / .json")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()

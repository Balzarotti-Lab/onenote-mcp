"""Write-QA for onenote_append_to_table_cell and onenote_move_page.

Creates a THROWAWAY notebook pair under %TEMP%, runs checks, closes and deletes them.
Never touches existing notebooks. Usage: python scripts/qa/write_qa.py --exe C:\\path\\OneNoteMcp.exe [--version 2016] [--keep]
"""
from __future__ import annotations
import argparse, base64, json, os, re, shutil, sys, tempfile, time
import xml.etree.ElementTree as ET
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mcp_stdio import McpClient

NS = "http://schemas.microsoft.com/office/onenote/2013/onenote"
results = []

def rec(check, ok, detail=""):
    results.append((check, "PASS" if ok else "FAIL", detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {check} {detail}")

def ident(text):
    return text.strip().strip('"')

def local(t): return t.split("}")[-1]

def strip_volatile(el):
    """Canonical string of an element minus volatile attrs, for before/after comparison."""
    def walk(e):
        attrs = {k: v for k, v in e.attrib.items() if k not in ("objectID", "lastModifiedTime", "lastModifiedBy", "lastModifiedByInitials", "creationTime", "author", "authorInitials")}
        return (local(e.tag), tuple(sorted(attrs.items())), (e.text or "").strip(), tuple(walk(c) for c in e))
    return walk(el)

def first_diff(a, b, path=""):
    """Describe the first difference between two strip_volatile() trees (for readable FAIL details)."""
    if a[0] != b[0]: return f"{path}: tag {a[0]} vs {b[0]}"
    if a[1] != b[1]:
        da, db = dict(a[1]), dict(b[1])
        keys = sorted(set(da) | set(db))
        return f"{path}/{a[0]}: attrs " + ", ".join(f"{k}: {da.get(k)!r} -> {db.get(k)!r}" for k in keys if da.get(k) != db.get(k))
    if a[2] != b[2]: return f"{path}/{a[0]}: text {a[2]!r} -> {b[2]!r}"
    if len(a[3]) != len(b[3]): return f"{path}/{a[0]}: {len(a[3])} children -> {len(b[3])}"
    for i, (x, y) in enumerate(zip(a[3], b[3])):
        d = first_diff(x, y, f"{path}/{a[0]}[{i}]")
        if d: return d
    return None

def normalize_styles(page_xml):
    """Replace quickStyleIndex=N by the signature of QuickStyleDef N, so a renumbering between identical definitions is not a difference."""
    root = ET.fromstring(page_xml)
    sig = {}
    for e in root.iter():
        if local(e.tag) == "QuickStyleDef":
            sig[e.get("index")] = "|".join(f"{k}={v}" for k, v in sorted(e.attrib.items()) if k != "index")
    for e in root.iter():
        if "quickStyleIndex" in e.attrib:
            e.set("quickStyleIndex", sig.get(e.get("quickStyleIndex"), "UNDEFINED:" + e.get("quickStyleIndex")))
    return ET.tostring(root, encoding="unicode")

def cells(page_xml):
    root = ET.fromstring(page_xml)
    return [c for c in root.iter() if local(c.tag) == "Cell"]

def build_table_page_xml(page_id, title):
    def cell(paras):
        return "<one:Cell><one:OEChildren>" + "".join(paras) + "</one:OEChildren></one:Cell>"
    def p(t, tag=False, bullets=None):
        inner = f'<one:T><![CDATA[{t}]]></one:T>'
        pre = '<one:Tag index="0" completed="false"/>' if tag else ""
        nested = ""
        if bullets:
            nested = "<one:OEChildren>" + "".join(f'<one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[{b}]]></one:T></one:OE>' for b in bullets) + "</one:OEChildren>"
        return f"<one:OE>{pre}{inner}{nested}</one:OE>"
    empty = lambda: cell([p("")])
    rows = ['<one:Row>' + "".join(cell([p(h)]) for h in ["Week", "Backlog", "To do", "Doing/Done"]) + "</one:Row>"]
    d = time.strptime("2026-01-05", "%Y-%m-%d")
    import datetime
    start = datetime.date(2026, 1, 5)
    for i in range(45):
        day = (start + datetime.timedelta(days=7 * i)).isoformat()
        first = [p(day)] + ([p("Event " + str(i))] if i % 5 == 0 else [])
        backlog = cell([p(f"idea {i}", bullets=[f"sub {i}a", f"sub {i}b"])]) if i % 3 == 0 else empty()
        todo = cell([p(f"task {i}", tag=True), p(f"task {i} second")]) if i % 2 == 0 else empty()
        done = cell([p(f"done {i}", bullets=[f"nested {i}"])]) if i % 4 == 0 else empty()
        rows.append("<one:Row>" + cell(first) + backlog + todo + done + "</one:Row>")
        if i % 9 == 0:  # continuation row: empty first cell
            rows.append("<one:Row>" + empty() + cell([p(f"cont {i}")]) + empty() + empty() + "</one:Row>")
    return (f'<one:Page xmlns:one="{NS}" ID="{page_id}">'
            '<one:TagDef index="0" type="0" symbol="3" fontColor="automatic" highlightColor="none" name="To Do"/>'
            f'<one:Title><one:OE><one:T><![CDATA[{title}]]></one:T></one:OE></one:Title>'
            '<one:Outline><one:OEChildren><one:OE><one:Table bordersVisible="true" hasHeaderRow="true"><one:Columns>'
            '<one:Column index="0" width="90"/><one:Column index="1" width="150"/><one:Column index="2" width="150"/><one:Column index="3" width="150"/></one:Columns>'
            + "".join(rows) + '</one:Table></one:OE></one:OEChildren></one:Outline></one:Page>')

PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="

def rich_page_xml(page_id, title, attach_path, level=None):
    lv = f' pageLevel="{level}"' if level else ""
    return (f'<one:Page xmlns:one="{NS}" ID="{page_id}"{lv}>'
            '<one:TagDef index="0" type="0" symbol="3" fontColor="automatic" highlightColor="none" name="To Do"/>'
            f'<one:Title><one:OE><one:T><![CDATA[{title}]]></one:T></one:OE></one:Title>'
            '<one:Outline><one:OEChildren>'
            '<one:OE><one:Tag index="0" completed="false"/><one:T><![CDATA[Tagged line]]></one:T></one:OE>'
            '<one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[Bullet]]></one:T><one:OEChildren><one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[Nested]]></one:T></one:OE></one:OEChildren></one:OE>'
            '<one:OE><one:Table bordersVisible="true" hasHeaderRow="true"><one:Columns><one:Column index="0" width="100"/><one:Column index="1" width="100"/></one:Columns>'
            '<one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[H1]]></one:T></one:OE></one:OEChildren></one:Cell><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[H2]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row>'
            '<one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[a]]></one:T></one:OE></one:OEChildren></one:Cell><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row></one:Table></one:OE>'
            f'<one:OE><one:Image format="png"><one:Size width="40" height="40"/><one:Data>{PNG}</one:Data></one:Image></one:OE>'
            f'<one:OE><one:InsertedFile pathSource="{attach_path}" preferredName="attach.txt"/></one:OE>'
            '</one:OEChildren></one:Outline></one:Page>')

def fingerprint(page_xml):
    root = ET.fromstring(page_xml)
    counts = {}
    for e in root.iter():
        n = local(e.tag)
        if n in ("Outline", "OE", "T", "Table", "Row", "Cell", "Image", "InsertedFile", "TagDef", "Tag", "List", "InkDrawing", "InkWord"):
            counts[n] = counts.get(n, 0) + 1
    texts = [re.sub(r"<[^>]+>", "", e.text or "") for e in root.iter() if local(e.tag) == "T"]
    return counts, texts

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", required=True)
    ap.add_argument("--version", default="")
    ap.add_argument("--keep", action="store_true")
    ap.add_argument("--ink-page", action="store_true", help="create page 'INK-TEST draw here' in QA_NB1/Src and wait (polling, up to 10 min) for the owner to draw ink, then move it")
    args = ap.parse_args()
    c = McpClient(args.exe); c.initialize()
    ver = args.version or "2016"
    root = os.path.join(tempfile.gettempdir(), "OneNoteWriteQA_" + time.strftime("%Y%m%d%H%M%S"))
    os.makedirs(root)
    attach = os.path.join(root, "attach.txt"); open(attach, "w").write("attachment bytes 12345")
    nbs = []
    try:
        tools = {t["name"] for t in c.list_tools()}
        rec("tools registered", {"onenote_append_to_table_cell", "onenote_move_page"} <= tools, f"({len(tools)} tools)")
        nb1 = ident(c.call("onenote_create_notebook", {"version": ver, "path": os.path.join(root, "QA_NB1")})[0]); nbs.append(nb1)
        nb2 = ident(c.call("onenote_create_notebook", {"version": ver, "path": os.path.join(root, "QA_NB2")})[0]); nbs.append(nb2)
        src = ident(c.call("onenote_create_section", {"version": ver, "parentId": nb1, "name": "Src"})[0])
        dst = ident(c.call("onenote_create_section", {"version": ver, "parentId": nb1, "name": "Dst"})[0])
        other = ident(c.call("onenote_create_section", {"version": ver, "parentId": nb2, "name": "Other"})[0])
        rec("setup notebooks/sections", all([nb1, nb2, src, dst, other]), f"src={src[:12]}...")

        # ---------- table append ----------
        tp = ident(c.call("onenote_create_page", {"version": ver, "sectionId": src, "title": "QA big table"})[0])
        c.call("onenote_update_page", {"version": ver, "pageXml": build_table_page_xml(tp, "QA big table")})
        def getp(pid, detail="basic"):
            return normalize_styles(c.call("onenote_get_page", {"pageId": pid, "detail": detail})[0])
        before = getp(tp)
        bc = cells(before)
        rec("table fixture built", len(bc) >= 45 * 4, f"{len(bc)} cells")

        def append(row, col, text):
            out, err, _ = c.call("onenote_append_to_table_cell", {"version": ver, "pageId": tp, "rowLabel": row, "columnHeader": col, "text": text})
            return out, err

        def other_cells_unchanged(b, a, target_idx):
            cb, ca = cells(b), cells(a)
            if len(cb) != len(ca): return False, f"cell count {len(cb)} -> {len(ca)}"
            bad = [i for i in range(len(cb)) if i != target_idx and strip_volatile(cb[i]) != strip_volatile(ca[i])]
            cols_b = [strip_volatile(e) for e in ET.fromstring(b).iter() if local(e.tag) == "Columns"]
            cols_a = [strip_volatile(e) for e in ET.fromstring(a).iter() if local(e.tag) == "Columns"]
            why = "; ".join(f"cell {i}: {first_diff(strip_volatile(cb[i]), strip_volatile(ca[i]))}" for i in bad[:3])
            return (not bad and cols_a == cols_b), f"changed other cells: {bad[:5]}; columns equal: {cols_a == cols_b}; {why}"

        def idx(row_label, col):  # 0-based index in flat cell list: header row is 0..3
            root_ = ET.fromstring(before)
            rows = [r for r in root_.iter() if local(r.tag) == "Row"]
            for ri, r in enumerate(rows[1:], 1):
                cs = [x for x in r if local(x.tag) == "Cell"]
                t = "".join(re.sub(r"<[^>]+>", "", t.text or "") for t in cs[0].iter() if local(t.tag) == "T").strip()
                if t.startswith(row_label):
                    return ri * 4 + col
            return -1

        # 1 non-empty cell, row with event name, multi-paragraph
        row = "2026-01-05"; ti = idx(row, 2)
        out, err = append(row, "To do", "added line A\nadded line B")
        a1 = getp(tp)
        ok_o, d = other_cells_unchanged(before, a1, ti)
        rec("append to non-empty cell (2 paragraphs)", (not err) and '"cellsChanged":1' in out.replace(" ", ""), out[:300])
        rec("all other cells + column widths unchanged (non-empty)", ok_o, d)
        # 2 empty cell: no blank first line
        row2 = "2026-01-12"; ti2 = idx(row2, 1)
        out, err = append(row2, "Backlog", "only line")
        a2 = getp(tp)
        parsed = json.loads(out) if out.startswith("{") else {}
        rec("append to empty cell has no blank first line", parsed.get("cell") == ["only line"], out[:200])
        ok_o, d = other_cells_unchanged(a1, a2, ti2); rec("all other cells unchanged (empty)", ok_o, d)
        # 3 cell with nested bullets: appended at end, bullets kept
        row3 = "2026-01-05"; ti3 = idx(row3, 1)
        out, err = append(row3, "Backlog", "after nested")
        a3 = getp(tp)
        parsed = json.loads(out) if out.startswith("{") else {}
        lines = parsed.get("cell", [])
        rec("nested bullets kept, new paragraph last", lines[-1:] == ["after nested"] and any("sub 0a" in l for l in lines), str(lines))
        ok_o, d = other_cells_unchanged(a2, a3, ti3); rec("all other cells unchanged (nested)", ok_o, d)
        qs = lambda x: sum(1 for e in ET.fromstring(x).iter() if local(e.tag) == "QuickStyleDef")
        rec("no duplicate QuickStyleDef added by 3 appends", qs(before) == qs(a3), f"{qs(before)} -> {qs(a3)}")
        # 4 label with continuation row: appended to labelled row, continuation row cell untouched
        cont_before = [strip_volatile(x) for x in cells(a3)]
        # 5 failures leave page untouched
        snap = getp(tp)
        for label, (r_, c_, t_) in {"missing row": ("2099-01-01", "To do", "x"), "missing column": ("2026-01-05", "Nope", "x"), "ambiguous row ('2026-0')": ("2026-0", "To do", "x")}.items():
            out, err = append(r_, c_, t_)
            same = [strip_volatile(x) for x in cells(getp(tp))] == [strip_volatile(x) for x in cells(snap)]
            rec(f"failure leaves page untouched: {label}", same and "Nothing was written" in out, out[:160])
        blank = ident(c.call("onenote_create_page", {"version": ver, "sectionId": src, "title": "QA no table"})[0])
        out, _, _ = c.call("onenote_append_to_table_cell", {"version": ver, "pageId": blank, "rowLabel": "a", "columnHeader": "b", "text": "c"})
        rec("page without table -> clear error", "no table" in out.lower(), out[:160])

        # ---------- move page ----------
        rp = ident(c.call("onenote_create_page", {"version": ver, "sectionId": src, "title": "QA rich parent"})[0])
        c.call("onenote_update_page", {"version": ver, "pageXml": rich_page_xml(rp, "QA rich parent", attach)})
        sp = ident(c.call("onenote_create_page", {"version": ver, "sectionId": src, "title": "QA subpage"})[0])
        c.call("onenote_update_page", {"version": ver, "pageXml": rich_page_xml(sp, "QA subpage", attach, level=2)})
        listing = json.loads(c.call("onenote_list_pages", {"sectionId": src})[0])
        rec("subpage fixture has level 2", any(p["title"] == "QA subpage" and p.get("level") == 2 for p in listing), str([(p["title"], p.get("level")) for p in listing]))
        fp_before = fingerprint(getp(rp, "all"))
        # find rich parent id after possible reordering
        parent_id = next(p["id"] for p in listing if p["title"] == "QA rich parent")
        out, err, _ = c.call("onenote_move_page", {"version": ver, "pageId": parent_id, "targetSectionId": dst})
        mv = json.loads(out) if out.startswith("{") else {}
        rec("move within notebook (with subpage)", (not err) and mv.get("sectionPath", "").endswith("QA_NB1 / Dst") or "Dst" in mv.get("sectionPath", ""), out[:400])
        if mv:
            rec("subpage moved along, level kept", len(mv.get("subpages", [])) == 1 and mv["subpages"][0]["level"] == 2, str(mv.get("subpages")))
            fp_after = fingerprint(getp(mv["pageId"], "all"))
            rec("content fingerprint identical after move", fp_before == fp_after, f"{fp_before[0]} vs {fp_after[0]}")
            left = json.loads(c.call("onenote_list_pages", {"sectionId": src})[0])
            rec("source no longer holds moved pages", not any(p["title"] in ("QA rich parent", "QA subpage") for p in left), str([p["title"] for p in left]))
            old, _, _ = c.call("onenote_get_page", {"pageId": parent_id, "detail": "basic"})
            rec("old page id no longer resolves", "<" not in old[:5], old[:100])
            # cross-notebook
            out, err, _ = c.call("onenote_move_page", {"version": ver, "pageId": mv["pageId"], "targetSectionId": other})
            mv2 = json.loads(out) if out.startswith("{") else {}
            rec("move across notebooks", (not err) and "QA_NB2" in mv2.get("sectionPath", "") or "Other" in mv2.get("sectionPath", ""), out[:400])
            if mv2:
                fp2 = fingerprint(getp(mv2["pageId"], "all"))
                rec("content fingerprint identical after cross-notebook move", fp_before == fp2, f"{fp2[0]}")
        # errors
        out, err, _ = c.call("onenote_move_page", {"version": ver, "pageId": tp, "targetSectionId": src})
        rec("move into same section refused", "already in that section" in out, out[:160])
        out, err, _ = c.call("onenote_move_page", {"version": ver, "pageId": tp, "targetSectionId": nb1})
        rec("move into non-section refused", "not a Section" in out, out[:160])

        if args.ink_page:
            ip = ident(c.call("onenote_create_page", {"version": ver, "sectionId": src, "title": "INK-TEST draw here"})[0])
            print("\n>>> Draw some ink on page 'INK-TEST draw here' (notebook QA_NB1, section Src) in OneNote now; waiting up to 10 minutes...", flush=True)
            deadline = time.time() + 600
            while time.time() < deadline:
                ink_before = fingerprint(getp(ip, "all"))
                if ink_before[0].get("InkDrawing", 0) > 0: break
                time.sleep(5)
            time.sleep(8)  # let OneNote flush the ink to the page
            ink_before = fingerprint(getp(ip, "all"))
            rec("ink present before move", ink_before[0].get("InkDrawing", 0) > 0, str(ink_before[0]))
            out, err, _ = c.call("onenote_move_page", {"version": ver, "pageId": ip, "targetSectionId": other})
            m = json.loads(out) if out.startswith("{") else {}
            if m:
                ink_after = fingerprint(getp(m["pageId"], "all"))
                rec("ink preserved after cross-notebook move", ink_before[0].get("InkDrawing") == ink_after[0].get("InkDrawing"), str(ink_after[0]))
            else:
                rec("ink move", False, out[:300])
    finally:
        if not args.keep:
            for nb in nbs:
                try: c.call("onenote_close_notebook", {"version": ver, "notebookId": nb})
                except Exception as e: print("close failed", e)
            time.sleep(2)
            shutil.rmtree(root, ignore_errors=True)
        c.close()
    fails = [r for r in results if r[1] == "FAIL"]
    print(f"\n{len(results)-len(fails)} PASS, {len(fails)} FAIL")
    return 1 if fails else 0

if __name__ == "__main__":
    sys.exit(main())

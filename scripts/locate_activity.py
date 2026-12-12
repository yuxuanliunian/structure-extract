# -*- coding: utf-8 -*-
"""
活性表格定位 + 无表格时全文探查。
用法: python locate_activity.py <pdf_or_txt_path> [--out result.json]
输出: {tables:[{page, table_id, header_hits, kind}], probe:[{page, keywords}], has_table:bool}
依赖: pymupdf。图片表格会标记 need_render=true，提示渲染该页识图。
"""
import sys, json, re, argparse
from pathlib import Path

ACTIVITY_KW = ["IC50", "IC₅₀", "EC50", "GI50", "pIC50", "Ki", "Kd", "抑制率", "活性",
               "抗增殖", "细胞毒", "半数抑制", "抑制浓度", "nM", "μM", "umol", "μmol",
               "微摩尔", "LD50", "无活性", "未测定", "没有活性", "不表现", "无抑制", "inactive", "ND"]
TABLE_RE = re.compile(r"(表\s*\d+|Table\s*\d+)", re.I)
FALLBACK_KW = ["实施例", "目标化合物", "终产物", "收率", "结构式", "产率", "制备"]


def read_pages(path):
    p = Path(path)
    if p.suffix.lower() == ".pdf":
        import pymupdf
        doc = pymupdf.open(str(p))
        out = []
        for i, pg in enumerate(doc, 1):
            out.append({"page": i, "text": pg.get_text("text"), "chars": len(pg.get_text("text"))})
        return out
    txt = p.read_text(encoding="utf-8", errors="ignore")
    return [{"page": 1, "text": txt, "chars": len(txt)}]


def locate(pages):
    tables, probe = [], []
    for pg in pages:
        t, n = pg["text"], pg["page"]
        tbl_ids = sorted(set(TABLE_RE.findall(t)))
        hits = [k for k in ACTIVITY_KW if k in t]
        if tbl_ids and len(hits) >= 1:
            tables.append({"page": n, "table_id": tbl_ids[:5], "activity_keywords": hits[:12],
                           "need_render": pg["chars"] < 200 or "IC50" not in t and "活性" not in t,
                           "kind": "text" if pg["chars"] >= 200 else "image"})
        elif hits:
            probe.append({"page": n, "keywords": hits[:10]})
    # 无表格 → 全文探查终产物
    fallback = []
    if not tables:
        for pg in pages:
            t, n = pg["text"], pg["page"]
            fk = [k for k in FALLBACK_KW if k in t]
            if fk and re.search(r"实施例\s*\d+", t):
                fallback.append({"page": n, "keywords": fk, "embodiments": sorted(set(re.findall(r"实施例\s*\d+", t)))[:20]})
    return {"has_table": bool(tables), "tables": tables, "probe": probe, "fallback": fallback,
            "note": "图片表格需渲染页面识图" if any(x["need_render"] for x in tables) else ""}


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--out")
    a = ap.parse_args()
    res = locate(read_pages(a.file))
    if a.out:
        Path(a.out).write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
        print("written", a.out)
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))

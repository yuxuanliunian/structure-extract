# -*- coding: utf-8 -*-
"""
统一提取引擎（skill 与命令行的唯一核心）——保证同一输入输出一致。
流程: 文件 -> 逐页文本 -> 类型判定 -> 活性表定位 -> 化合物/活性提取 -> 统一JSON -> 四项交付。
用法:
  python pipeline.py <input.pdf|txt> --out <deliver_dir> [--name 名称] [--type auto|patent|literature]
                     [--smiles-map smiles_map.json] [--no-ole]
输出: <deliver_dir>/ 下 result.json + Word/Excel/说明md/cdxml/；stdout 打印 manifest JSON。
依赖: pymupdf, rdkit, openpyxl, python-docx, olefile。
"""
import sys, json, re, argparse, io, os
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import classify_source as CLASS
import locate_activity as LOCATE
import build_deliverables as BUILD

ACT_KW = LOCATE.ACTIVITY_KW
ROW_NUM = re.compile(r"^\s*(\d{1,4})[\s\t]+(.+)$")
NUM_TOKEN = re.compile(r"(?:[<>=＞＜约]?\s*\d+(?:\.\d+)?(?:\s*[-–~]\s*\d+(?:\.\d+)?)?|/|ND|inactive|无活性|未测定|>)", re.I)


def read_pages(path):
    p = Path(path)
    if p.suffix.lower() == ".pdf":
        import pymupdf
        doc = pymupdf.open(str(p))
        pages = []
        for i, pg in enumerate(doc, 1):
            txt = pg.get_text("text")
            pages.append({"page": i, "text": txt, "chars": len(txt)})
        return pages, len(doc)
    txt = p.read_text(encoding="utf-8", errors="ignore")
    return [{"page": 1, "text": txt, "chars": len(txt)}], 1


def _clean_cell(s):
    s = re.sub(r"\s+", " ", s).strip()
    return s


SPECTRAL_RE = re.compile(r"(NMR|MHz|CDCl|\bHz\b|\bppm\b|\bMS\s*\(|m/z|\bESI\b|δ\s*\d|\.[\d]+\(m[, ]|\(s ,\d|\(d ,J)", re.I)


def parse_text_table(text):
    """从表格页文本重建行：编号 + 数值列。严格排除波谱/叙述文本，避免把 NMR 数字误当活性。"""
    rows = []
    for line in text.splitlines():
        # 波谱数据整行排除
        if SPECTRAL_RE.search(line):
            continue
        # 叙述句（含中文句号/长句）排除
        if len(line) > 120 or re.search(r"[。；.，,]", line[:8]):
            continue
        m = ROW_NUM.match(line)
        if not m:
            continue
        cid, rest = m.group(1), _clean_cell(m.group(2))
        # 数据行：主要是数字/列分隔，单词级描述很少
        if not rest or re.search(r"[\u4e00-\u9fff]{8,}", rest):
            continue
        vals = NUM_TOKEN.findall(rest)
        vals = [_clean_cell(v) for v in vals]
        vals = [v for v in vals if not re.fullmatch(r"\d{4}", v)]
        # 至少 1 个数值，且不全是年份；单行数值不超过 12 个（防止整段数字误入）
        if vals and len(vals) <= 12:
            rows.append((cid, vals))
    # 一致性过滤：保留出现次数>=2 的列数模式，剔除孤立的噪声行
    if len(rows) >= 3:
        from collections import Counter
        common = Counter(len(v) for _, v in rows).most_common(1)[0][0]
        rows = [(c, v) for c, v in rows if len(v) == common]
    return rows


def extract_narrative(pages, stype):
    """抽取叙述句中的活性（表格为图片/无表格时的重要补充）。"""
    out, seen = [], set()
    reA = re.compile(r"(?:化合物|受试化合物|目标化合物)(\d+(?:[、,]\d+)*(?:和\d+)?)[^。；]{0,120}?(IC|LD|EC|GI)\s*\d?0?[^。；]{0,30}?(?:分别为|依次为|是|为)([\d.,、和\s]+)(?:μM|nM|mg/kg|μmol)?", re.I)
    reB = re.compile(r"(\d{1,4})\s*[:：]\s*(LD|IC|EC|GI)\s*\d?0?\s*[=＝>＞]?\s*([\d.]+)\s*(mg/kg|μM|nM)?", re.I)
    for pg in pages:
        txt = re.sub(r"\s+", "", pg.get("text", ""))
        for m in reA.finditer(txt):
            ids = re.findall(r"\d+", m.group(1))
            vals = re.findall(r"\d+\.?\d*", m.group(3))
            for i, cid in enumerate(ids):
                if i < len(vals):
                    k = (pg["page"], cid, m.group(2))
                    if k in seen: continue
                    seen.add(k)
                    out.append({"compound_id": cid, "metric": m.group(2).upper() + "50",
                                "value": vals[i], "page": pg["page"]})
        for m in reB.finditer(txt):
            cid, metric, val = m.group(1), m.group(2).upper(), m.group(3)
            k = (pg["page"], cid, metric)
            if k in seen: continue
            seen.add(k)
            out.append({"compound_id": cid, "metric": metric + "50", "value": val, "page": pg["page"]})
    return out


def load_smiles_map(path):
    if not path or not Path(path).exists():
        return {}
    return json.loads(Path(path).read_text(encoding="utf-8"))


def build_compounds(pages, cls, loc, stype, smap):
    compounds = []
    table_pages = [t["page"] for t in loc.get("tables", [])]
    # 活性列名：从命中页文本推断
    header_metrics = []
    for t in loc.get("tables", []):
        txt = pages[t["page"] - 1]["text"] if t["page"] <= len(pages) else ""
        for k in ["IC50", "EC50", "GI50", "LD50", "Ki", "抑制率"]:
            if k in txt and k not in header_metrics:
                header_metrics.append(k)
    if not header_metrics:
        header_metrics = ["IC50"]

    used = set()
    for pno in table_pages:
        txt = pages[pno - 1]["text"]
        for cid, vals in parse_text_table(txt):
            if cid in used:
                continue
            used.add(cid)
            act = {}
            for i, v in enumerate(vals):
                key = header_metrics[i] if i < len(header_metrics) else f"活性{i+1}"
                act[key] = v
            smi = smap.get(str(cid), "")
            inactive = all((">" in str(v) or v in ("/", "ND") or "无活性" in str(v) or "未测定" in str(v))
                           for v in vals)
            compounds.append({
                "compound_id": cid, "name": smap.get(f"name_{cid}", ""),
                "smiles": smi, "formula": "", "activity": act,
                "activity_unit": "", "target": "", "condition": "",
                "table_id": "表1", "evidence_page": str(pno),
                "status": "无活性/未测定" if inactive else ("待复核" if not smi else "有活性"),
                "note": "结构待复核" if not smi else "",
            })
    # 叙述段补充（表格为图片或未解析到时）
    if not compounds or any(t.get("need_render") for t in loc.get("tables", [])):
        for n in extract_narrative(pages, stype):
            cid = n["compound_id"]
            exist = next((c for c in compounds if c["compound_id"] == cid), None)
            if exist:
                exist["activity"].setdefault(n["metric"], n["value"])
                exist["evidence_page"] = exist["evidence_page"] + f";p{n['page']}"
            else:
                compounds.append({
                    "compound_id": cid, "name": "", "smiles": smap.get(str(cid), ""),
                    "formula": "", "activity": {n["metric"]: n["value"]},
                    "activity_unit": "", "target": "", "condition": "",
                    "table_id": "全文探查", "evidence_page": str(n["page"]),
                    "status": "待复核", "note": "全文叙述段抽取，结构待复核",
                })
    # 无表格：全文探查终产物（实施例编号）
    if not compounds and not loc.get("has_table"):
        for fb in loc.get("fallback", []):
            for emb in fb.get("embodiments", [])[:200]:
                cid = re.search(r"\d+", emb).group(0)
                compounds.append({
                    "compound_id": cid, "name": "", "smiles": smap.get(str(cid), ""),
                    "formula": "", "activity": {}, "activity_unit": "", "target": "", "condition": "",
                    "table_id": "全文探查", "evidence_page": str(fb["page"]),
                    "status": "待复核", "note": "实施例终产物，结构待复核",
                })
    # 去重
    seen_ids = set(); uniq = []
    for c in compounds:
        if c["compound_id"] in seen_ids: continue
        seen_ids.add(c["compound_id"]); uniq.append(c)
    return uniq


def run_from_result(result, outdir, name=None, no_ole=False):
    """从已精修的 result.json 直接生成四项交付（保证端到端复现同一分表 Word/大纲级别）。
    用于：别人拿到本文献的精修结构化结果或自行组装 word_tables 后，一步复现当前交付效果。"""
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    name = name or "结构与活性提取"
    stype = result.get("source_type", "literature")
    if stype not in ("patent", "literature"):
        stype = "literature"
    (outdir / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    manifest = BUILD.main_entry(result, outdir, stype, name, ole=not no_ole)
    manifest.update({"source_type": stype, "compounds": len(result.get("compounds", [])),
                     "extraction_mode": result.get("extraction_mode", "精修结果复现"),
                     "result_json": str(outdir / "result.json")})
    (outdir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return result, manifest


def run(input_path, outdir, name=None, type_override="auto", smiles_map=None, no_ole=False):
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    name = name or Path(input_path).stem[:40]
    pages, total = read_pages(input_path)
    cls = CLASS.classify([p["text"] for p in pages])
    stype = cls["source_type"] if type_override == "auto" else type_override
    if stype not in ("patent", "literature"):
        stype = "literature"
    loc = LOCATE.locate(pages)
    smap = load_smiles_map(smiles_map)
    comps = build_compounds(pages, cls, loc, stype, smap)

    # 图片表格页渲染为证据图（数据在数据表中但无文本层，供人工复核/识图）
    evidence_imgs = []
    render_pages = [t["page"] for t in loc.get("tables", [])
                    if t.get("need_render") or t.get("kind") == "image"]
    if render_pages:
        try:
            import pymupdf
            evdir = outdir / "evidence"; evdir.mkdir(exist_ok=True)
            pdf = pymupdf.open(str(input_path))
            for pno in render_pages:
                if pno > len(pdf):
                    continue
                pix = pdf[pno - 1].get_pixmap(matrix=pymupdf.Matrix(1.6, 1.6), alpha=False)
                fn = evdir / f"page_{pno:03d}.png"
                pix.save(str(fn))
                # 相对路径：保证不同输出目录下 result.json 仍一致
                evidence_imgs.append({"page": pno, "image": f"evidence/page_{pno:03d}.png",
                                      "reason": "表格为图片/无文本层"})
            pdf.close()
        except Exception as e:
            print("WARN render evidence failed:", str(e)[:120], file=sys.stderr)

    result = {
        "source_file": Path(input_path).name,
        "source_type": stype,
        "source_confidence": cls["confidence"],
        "source_evidence": [{"page": e.get("page"), "keyword": e.get("keyword"), "kind": e.get("kind")}
                            for e in cls.get("evidence", [])],
        "tables": [{"page": t["page"], "table_id": t.get("table_id", []),
                    "kind": t.get("kind"), "need_render": t.get("need_render", False)} for t in loc.get("tables", [])],
        "extraction_mode": ("全文探查" if not loc.get("has_table") else
                            ("表格+渲染识图" if any(t.get("need_render") for t in loc["tables"]) else "文本表格解析")),
        "total_pages": total,
        "evidence_images": evidence_imgs,
        "compounds": comps,
    }
    (outdir / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    manifest = BUILD.main_entry(result, outdir, stype, name, ole=not no_ole)
    manifest["source_type"] = stype
    manifest["compounds"] = len(comps)
    manifest["extraction_mode"] = result["extraction_mode"]
    manifest["result_json"] = str(outdir / "result.json")
    (outdir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return result, manifest


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--out", required=True)
    ap.add_argument("--name")
    ap.add_argument("--type", choices=["auto", "patent", "literature"], default="auto")
    ap.add_argument("--smiles-map")
    ap.add_argument("--no-ole", action="store_true")
    ap.add_argument("--from-result", action="store_true",
                    help="输入为已精修的 result.json（含 compounds/word_tables），直接复现四项交付")
    a = ap.parse_args()
    if a.from_result:
        result, manifest = run_from_result(json.loads(Path(a.input).read_text(encoding="utf-8")),
                                           a.out, a.name, a.no_ole)
    else:
        result, manifest = run(a.input, a.out, a.name, a.type, a.smiles_map, a.no_ole)
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

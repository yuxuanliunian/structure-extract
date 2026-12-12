# -*- coding: utf-8 -*-
"""
从统一结构化结果 JSON 生成正式交付物。
用法:
  python build_deliverables.py <result.json> --type literature|patent --out <dir> [--with-docx]
输入 JSON 结构见 references/output-spec.md（至少含 compounds 列表、source_type、tables）。
生成:
  - .xlsx  （文献: 表1汇总/活性长表/活性宽表/关联对映体/溯源与校验；专利: 表1汇总/专项活性/无活性/活性长表/溯源与校验）
  - cdxml/ （每条 SMILES 一个 .cdxml）
  - <name>_数据提取说明.md（含 source_type 判定/证据/逐项数据/说明，说明段无过程描述）
  - 可选 --with-docx：按 OLE 模板生成 Word（需 assets/base.docx 与 ChemScript 环境，见 technical-notes.md）
依赖: rdkit, openpyxl。
"""
import sys, json, argparse, re
from pathlib import Path

try:
    from rdkit import Chem
    from rdkit.Chem import rdChemDraw, rdMolDescriptors
except Exception as e:
    Chem = None
    print("WARN rdkit unavailable:", e, file=sys.stderr)


def kekule(smi):
    if not smi or Chem is None:
        return smi
    m = Chem.MolFromSmiles(smi)
    if m is None:
        return smi
    try:
        return Chem.MolToSmiles(m, canonical=True, kekuleSmiles=True)
    except Exception:
        return Chem.MolToSmiles(m)


def formula(smi):
    if not smi or Chem is None:
        return ""
    m = Chem.MolFromSmiles(smi)
    return rdMolDescriptors.CalcMolFormula(m) if m else ""


def build_cdxml(compounds, outdir):
    d = outdir / "cdxml"
    d.mkdir(parents=True, exist_ok=True)
    made = []
    for c in compounds:
        cid = str(c.get("compound_id", "")).strip()
        smi = c.get("smiles", "")
        if not cid or not smi or Chem is None:
            continue
        m = Chem.MolFromSmiles(smi)
        if m is None:
            continue
        try:
            block = rdChemDraw.MolToChemDrawBlock(m, rdChemDraw.CDXFormat.CDXML)
        except Exception:
            continue
        fn = d / f"compound_{cid.zfill(3)}.cdxml"
        fn.write_text(block, encoding="utf-8")
        made.append(fn.name)
    return made


def activity_columns(compounds):
    cols = []
    for c in compounds:
        for k in c.get("activity", {}):
            if k not in cols:
                cols.append(k)
    return cols


def build_xlsx(res, outdir, stype):
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    comps = res.get("compounds", [])
    cols = activity_columns(comps)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    hfont = Font(bold=True)

    def sheet(name, headers, rows):
        ws = wb.create_sheet(name)
        ws.append(headers)
        for cell in ws[1]:
            cell.font = hfont; cell.fill = head_fill; cell.alignment = Alignment(horizontal="center")
        for r in rows:
            ws.append(r)
        widths = {}
        for row in ws.iter_rows():
            for cell in row:
                L = len(str(cell.value or ""))
                widths[cell.column_letter] = min(60, max(widths.get(cell.column_letter, 8), L + 2))
        for k, v in widths.items():
            ws.column_dimensions[k].width = v
        return ws

    # 汇总表
    headers = ["化合物编号", "名称", "SMILES", "分子式"] + cols + ["测试对象/条件", "证据位置", "身份/备注"]
    rows = []
    for c in comps:
        act = c.get("activity", {})
        rows.append([c.get("compound_id"), c.get("name", ""), kekule(c.get("smiles", "")),
                     formula(c.get("smiles", ""))] + [act.get(k, "") for k in cols] +
                    [c.get("condition", ""), c.get("evidence_page", ""),
                     (c.get("status", "") + ("；" + c.get("note", "") if c.get("note") else ""))])
    sheet("表1汇总", headers, rows)

    # 活性长表
    long_rows = []
    for c in comps:
        for k, v in c.get("activity", {}).items():
            long_rows.append([c.get("compound_id"), k, v, c.get("activity_unit", ""),
                              c.get("target", ""), c.get("evidence_page", "")])
    sheet("活性长表", ["化合物编号", "活性指标", "数值", "单位", "测试对象", "证据位置"], long_rows)

    # 活性宽表（化合物 × 指标）
    sheet("活性宽表", ["化合物编号"] + cols,
          [[c.get("compound_id")] + [c.get("activity", {}).get(k, "") for k in cols] for c in comps])

    if stype == "patent":
        inactive = [c for c in comps if "无活性" in str(c.get("status", "")) or "未测定" in str(c.get("status", ""))]
        sheet("无活性化合物", ["化合物编号", "SMILES", "备注"],
              [[c.get("compound_id"), kekule(c.get("smiles", "")), c.get("note", "")] for c in inactive])
        sheet("专项活性", ["化合物编号", "SMILES", "活性", "单位", "证据位置"],
              [[c.get("compound_id"), kekule(c.get("smiles", "")), json.dumps(c.get("activity", {}), ensure_ascii=False),
                c.get("activity_unit", ""), c.get("evidence_page", "")] for c in comps])
    else:
        # 关联对映体
        pairs = [c for c in comps if "对映体" in str(c.get("note", "")) or "关联" in str(c.get("status", ""))]
        sheet("关联对映体", ["化合物编号", "SMILES", "备注"],
              [[c.get("compound_id"), kekule(c.get("smiles", "")), c.get("note", "")] for c in pairs])

    sheet("溯源与校验", ["项目", "内容"], [
        ["source_type", res.get("source_type", "")],
        ["confidence", res.get("source_confidence", "")],
        ["判定证据", json.dumps(res.get("source_evidence", []), ensure_ascii=False)],
        ["定位表格", json.dumps(res.get("tables", []), ensure_ascii=False)],
        ["化合物数", len(comps)],
        ["待复核数", sum(1 for c in comps if "待复核" in str(c.get("status", "")))],
        ["说明", "数值按原文记录未换算；SMILES 为 Kekulé 式；取代基已并入母核"],
    ])
    fn = outdir / "结构与活性汇总.xlsx"
    wb.save(fn)
    return fn


def _tid(t):
    """表格编号可能是字符串或列表，统一为可读字符串。"""
    v = t.get("table_id", "表1")
    if isinstance(v, (list, tuple)):
        return "/".join(str(x) for x in v) if v else "表1"
    return str(v)


def build_md(res, outdir, stype, name):
    comps = res.get("compounds", [])
    cols = activity_columns(comps)
    lines = [f"# {name} — 结构与活性数据提取说明", "", "## 文献来源", "",
             f"- **文件**：`{res.get('source_file', '')}`（仅文件名）", "", "## 交付文件", "",
             "| 文件 | 说明 |", "|---|---|",
             "| `结构与活性汇总.docx` | Word 汇总表 |",
             "| `结构与活性汇总.xlsx` | Excel 汇总表 |",
             "| `<本文件>` | 数据提取说明 |",
             "| `cdxml/` | CDXML 结构文件 |", "", "## 数据内容", ""]
    lines += [f"- **文件类型判定**：{res.get('source_type','')}（置信度 {res.get('source_confidence','')}）",
              f"- **判定证据**：" + "; ".join(f"p{e.get('page')} {e.get('keyword')}" for e in res.get("source_evidence", [])[:8]),
              f"- **活性表格定位**：" + ("；".join(f"p{t.get('page')} {_tid(t)}" for t in res.get("tables", [])) or "未找到表格，已执行全文探查"),
              ""]
    for t in res.get("tables", []) or [{"table_id": "表1", "page": "", "method": "", "target": ""}]:
        lines += [f"### {_tid(t)}：活性数据", "",
                  f"- **检测方法**：{t.get('method','按原文')}",
                  f"- **测试对象**：{t.get('target','按原文')}",
                  f"- **结果**：{len(comps)} 个化合物，逐项如下。", ""]
        lines += ["| 化合物编号 | SMILES | " + " | ".join(cols) + " | 证据位置 | 身份/备注 |",
                  "|---|---|" + "---|" * (len(cols) + 2)]
        for c in comps:
            act = c.get("activity", {})
            lines.append("| " + str(c.get("compound_id")) + " | `" + kekule(c.get("smiles", "")) + "` | " +
                         " | ".join(str(act.get(k, "")) for k in cols) + " | " +
                         str(c.get("evidence_page", "")) + " | " + str(c.get("status", "")) +
                         ("；" + c.get("note", "") if c.get("note") else "") + " |")
        lines.append("")
    lines += ["### 说明", "",
              "- 数值按原文记录，未作单位换算。",
              "- SMILES 为 Kekulé 式，取代基已并入母核，不单列 R 基团。",
              "- 无活性/未测定化合物及待复核项已在身份/备注列标注。",
              "- 关键证据位置以 PDF 页码 + 表格编号 + 实施例号记录，可逐项回溯原文。"]
    fn = outdir / f"{name}_数据提取说明.md"
    fn.write_text("\n".join(lines), encoding="utf-8")
    return fn


def main_entry(res, out, stype, name, ole=True):
    """可编程入口：从已加载的 result dict 生成四项交付，返回 manifest dict。"""
    out = Path(out); out.mkdir(parents=True, exist_ok=True)
    xlsx = build_xlsx(res, out, stype)
    cdxmls = build_cdxml(res.get("compounds", []), out)
    md = build_md(res, out, stype, name)
    docx, ole_count = "", 0
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import build_docx
        docx, ole_count = build_docx.build(res, out, name, ole=ole)
    except Exception as e:
        print("ERROR build_docx failed:", e, file=sys.stderr)
    return {"docx": docx, "xlsx": str(xlsx), "md": str(md),
            "cdxml_count": len(cdxmls), "ole_objects": ole_count, "source_type": stype,
            "complete": bool(docx and Path(xlsx).exists() and Path(md).exists())}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("result")
    ap.add_argument("--type", choices=["literature", "patent"], default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--name", default="结构与活性提取")
    ap.add_argument("--with-docx", action="store_true", help=argparse.SUPPRESS)  # 向后兼容：默认已生成 Word
    ap.add_argument("--no-ole", action="store_true", help="禁用 ChemDraw OLE 升级（仅 PNG 结构）")
    a = ap.parse_args()
    res = json.loads(Path(a.result).read_text(encoding="utf-8"))
    stype = a.type or res.get("source_type", "literature")
    if stype not in ("literature", "patent"):
        stype = "literature"
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    manifest = main_entry(res, out, stype, a.name, ole=not a.no_ole)
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

# -*- coding: utf-8 -*-
"""
通用 Word 交付生成器（从统一结构化结果 JSON）。
跨环境保证"必定生成 Word"：
  - 结构列默认 RDKit Cairo 渲染 PNG（可直观查看）；
  - 若本机具备 ChemScript(py39)+OLE 模板(--ole)，则把结构升级为可双击编辑的 ChemDraw OLE 对象；
    图注始终超链接到同目录 cdxml/（可用 ChemDraw 打开编辑）。
用法:
  python build_docx.py result.json --out <dir> --name <name> [--ole]
依赖: python-docx, rdkit, olefile；--ole 另需 py39 ChemScript + assets/templates/oleObject1.bin。
"""
import sys, json, argparse, re, os, subprocess, tempfile, shutil
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT

try:
    from rdkit import Chem
    from rdkit.Chem import Draw, rdMolDescriptors, rdChemDraw
    from rdkit.Chem.Draw import rdMolDraw2D
except Exception as e:
    Chem = None
    rdMolDraw2D = None
    print("WARN rdkit unavailable:", e, file=sys.stderr)

EA_FONT = "宋体"
LAT_FONT = "Times New Roman"
HERE = Path(__file__).resolve().parent
SKILL_ROOT = HERE.parent
TPL_OLE = SKILL_ROOT / "assets" / "templates" / "oleObject1.bin"
PY39 = r"C:\Program Files\Python39\python.exe"
CDX_HELPER = HERE / "cdxml_to_cdx.py"


def set_run_font(run, size=8.5, bold=False):
    run.font.name = LAT_FONT
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for k, v in [("w:eastAsia", EA_FONT), ("w:ascii", LAT_FONT),
                 ("w:hAnsi", LAT_FONT), ("w:cs", LAT_FONT)]:
        rfonts.set(qn(k), v)


def add_hyperlink(paragraph, text, target):
    part = paragraph.part
    r_id = part.relate_to(target, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for k, v in [("w:eastAsia", EA_FONT), ("w:ascii", LAT_FONT),
                 ("w:hAnsi", LAT_FONT), ("w:cs", LAT_FONT)]:
        rfonts.set(qn(k), v)
    rPr.append(rfonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "15"); rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    run.append(t); hyperlink.append(run); paragraph._p.append(hyperlink)


def mol_png(smiles, imgpath, width=280, height=190):
    if not smiles or Chem is None:
        return False
    m = Chem.MolFromSmiles(smiles)
    if m is None:
        return False
    try:
        drawer = rdMolDraw2D.MolDraw2DCairo(width, height)
        drawer.DrawMolecule(m)
        drawer.FinishDrawing()
        Path(imgpath).write_bytes(drawer.GetDrawingText())
        return True
    except Exception:
        try:
            Draw.MolToImage(m, size=(width, height)).save(str(imgpath))
            return True
        except Exception as e:
            print("WARN png failed:", str(e)[:80], file=sys.stderr)
            return False


def mol_cdxml(smiles, cdxml_path):
    if not smiles or Chem is None:
        return False
    m = Chem.MolFromSmiles(smiles)
    if m is None:
        return False
    try:
        block = rdChemDraw.MolToChemDrawBlock(m, rdChemDraw.CDXFormat.CDXML)
        Path(cdxml_path).write_text(block, encoding="utf-8")
        return True
    except Exception as e:
        print("WARN cdxml failed:", str(e)[:80], file=sys.stderr)
        return False


def activity_columns(compounds):
    cols = []
    for c in compounds:
        for k in (c.get("activity") or {}):
            if k not in cols:
                cols.append(k)
    return cols


def build_base_docx(res, npng, outpath, name, struct_cells):
    """生成带 __STRUCT_n__ / __CAP_n__ 占位的 base.docx，并生成结构 PNG。"""
    comps = res.get("compounds", [])
    cols = activity_columns(comps)
    active = [c for c in comps if "无活性" not in str(c.get("status", ""))
              and "未测定" not in str(c.get("status", ""))]
    inactive = [c for c in comps if "无活性" in str(c.get("status", ""))
                or "未测定" in str(c.get("status", ""))]

    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.0)
    sec.top_margin = sec.bottom_margin = Cm(1.2)
    st = doc.styles["Normal"]
    st.font.name = LAT_FONT; st.font.size = Pt(9)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    rf.set(qn("w:eastAsia"), EA_FONT)

    def heading(text, lvl=2):
        p = doc.add_paragraph(); set_run_font(p.add_run(text), size=13 if lvl == 1 else 11, bold=True)

    def note(text):
        p = doc.add_paragraph(); set_run_font(p.add_run(text), size=9)

    heading(f"{name} — 化合物结构与活性数据汇总", 1)
    note(f"文件类型判定：{res.get('source_type','')}（置信度 {res.get('source_confidence','')}）。判定证据："
         + "; ".join(f"p{e.get('page')} {e.get('keyword')}" for e in res.get("source_evidence", [])[:6]))
    note("说明：仅纳入终产物，合成中间体/试剂/过程物未纳入。结构可直观查看，结构下方文件名链接指向 cdxml/ 目录，"
         "可用 ChemDraw 打开编辑。SMILES 为 Kekulé 式，数值按原文记录未换算。中文宋体、英文 Times New Roman。")

    heading("一、化合物结构与活性（逐项）")
    headers = ["化合物", "化学结构", "SMILES", "分子式"] + cols + ["证据位置", "身份/备注"]
    tbl = doc.add_table(rows=1, cols=len(headers)); tbl.style = "Table Grid"
    for i, h in enumerate(headers):
        set_run_font(tbl.rows[0].cells[i].paragraphs[0].add_run(h), size=8, bold=True)

    for c in active:
        cid = str(c.get("compound_id", "")).strip()
        smi = c.get("smiles", "")
        row = tbl.add_row()
        set_run_font(row.cells[0].paragraphs[0].add_run(cid), size=8.5, bold=True)
        seq = len(struct_cells)
        cfile = f"compound_{cid.zfill(3)}.cdxml"
        img = npng / f"compound_{cid.zfill(3)}.png"
        ok = mol_png(smi, img)
        p = row.cells[1].paragraphs[0]
        set_run_font(p.add_run(f"__STRUCT_{seq}__"), size=9)
        p.add_run().add_break()
        set_run_font(p.add_run(f"__CAP_{seq}__"), size=7.5)
        struct_cells.append({"seq": seq, "cid": cid, "cfile": cfile, "png_ok": ok, "smiles": smi})
        set_run_font(row.cells[2].paragraphs[0].add_run(smi), size=6.5)
        formula = ""
        if smi and Chem is not None:
            m = Chem.MolFromSmiles(smi)
            if m: formula = rdMolDescriptors.CalcMolFormula(m)
        set_run_font(row.cells[3].paragraphs[0].add_run(formula or c.get("formula", "")), size=8)
        act = c.get("activity") or {}
        for i, k in enumerate(cols, start=4):
            set_run_font(row.cells[i].paragraphs[0].add_run(str(act.get(k, ""))), size=8)
        set_run_font(row.cells[-2].paragraphs[0].add_run(str(c.get("evidence_page", ""))), size=7.5)
        nt = str(c.get("status", "")) + ("；" + str(c.get("note")) if c.get("note") else "")
        set_run_font(row.cells[-1].paragraphs[0].add_run(nt), size=7.5)

    if inactive:
        heading("二、无活性 / 未测定化合物（单列）")
        note("以下化合物在活性表中无具体数值（>10 / >20 / 未测定 / 无活性），按原文标注。")
        t2 = doc.add_table(rows=1, cols=4); t2.style = "Table Grid"
        for i, h in enumerate(["化合物编号", "SMILES", "证据位置", "备注"]):
            set_run_font(t2.rows[0].cells[i].paragraphs[0].add_run(h), size=8, bold=True)
        for c in inactive:
            row = t2.add_row()
            set_run_font(row.cells[0].paragraphs[0].add_run(str(c.get("compound_id", ""))), size=8.5)
            set_run_font(row.cells[1].paragraphs[0].add_run(str(c.get("smiles", ""))), size=6.5)
            set_run_font(row.cells[2].paragraphs[0].add_run(str(c.get("evidence_page", ""))), size=7.5)
            nt = str(c.get("status", "")) + ("；" + str(c.get("note")) if c.get("note") else "")
            set_run_font(row.cells[3].paragraphs[0].add_run(nt), size=7.5)

    heading("三、溯源与校验")
    for line in [
        f"source_type：{res.get('source_type','')}",
        f"extraction_mode：{res.get('extraction_mode','')}",
        "活性表格定位：" + ("；".join(f"p{t.get('page')} {t.get('table_id')}"
                                   for t in res.get("tables", [])) or "未找到表格，已执行全文探查"),
        f"化合物数：{len(comps)}（有活性 {len(active)}，无活性/未测定 {len(inactive)}）",
        "SMILES 为 Kekulé 式；取代基已并入母核；数值按原文记录未换算。",
    ]:
        note(line)
    doc.save(str(outpath))


def _table_id_str(t):
    """表格编号可能是字符串或列表，统一为可读字符串。"""
    v = t.get("table_id", "表1")
    if isinstance(v, (list, tuple)):
        return "/".join(str(x) for x in v) if v else "表1"
    return str(v)


def _belongs_table(comp, table, page):
    """判断化合物是否归属某表格：table_id 命中，或证据页码与该表页码有交集。"""
    tid = str(comp.get("table_id", "")).strip()
    if tid and tid == _table_id_str(table):
        return True
    import re as _re
    pnums = set(_re.findall(r"\d+", str(page)))
    enums = set(_re.findall(r"\d+", str(comp.get("evidence_page", ""))))
    return bool(pnums & enums)


def _auto_word_tables(res):
    """构建 Word 分表数据。优先用精修提供的 res['word_tables']；
    否则按 result['tables'] 把 compounds 自动分组（尽力而为），实现"按原文献表格分表"。
    返回 None 表示表格不足，回退单一汇总表（向后兼容）。"""
    wt = res.get("word_tables")
    if isinstance(wt, list) and wt:
        return wt
    tables = res.get("tables") or []
    comps = res.get("compounds") or []
    if len(tables) < 2 or not comps:
        return None
    out = []
    for t in tables:
        page = str(t.get("page", ""))
        tid = _table_id_str(t)
        rows_src = [c for c in comps if _belongs_table(c, t, page)]
        if not rows_src:
            continue
        cols = []
        for c in rows_src:
            for k in (c.get("activity") or {}):
                if k not in cols:
                    cols.append(k)
        if not cols:
            continue
        rows = []
        for c in rows_src:
            cid = str(c.get("compound_id", "")).strip()
            smi = c.get("smiles", "")
            act = c.get("activity") or {}
            identity = str(c.get("status", "")) + (("；" + str(c.get("note", ""))) if c.get("note") else "")
            rows.append({"compound_id": cid, "smiles": smi, "formula": c.get("formula", ""),
                         "values": [str(act.get(k, "")) for k in cols],
                         "identity": identity.strip("；"),
                         "has_structure": bool(smi)})
        out.append({"title": f"{tid} 结构与活性数据",
                    "note": f"证据页 p{page}｜检测方法/测试对象按原文表格记录｜数值未换算，自动分组请复核",
                    "columns": ["化合物", "化学结构", "SMILES", "分子式"] + cols + ["身份/备注"],
                    "rows": rows})
    return out or None


def build_base_docx_by_tables(res, wtables, npng, outpath, name, struct_cells):
    """按原文献表格分表渲染 Word；每个表标题段落设大纲 1 级（w:outlineLvl=0），便于导航跳转。
    每表列固定为 化合物｜化学结构｜SMILES｜分子式｜该表活性列…｜身份/备注（末列）。"""
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.0)
    sec.top_margin = sec.bottom_margin = Cm(1.2)
    st = doc.styles["Normal"]
    st.font.name = LAT_FONT; st.font.size = Pt(9)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    rf.set(qn("w:eastAsia"), EA_FONT)

    def heading(text, lvl=2, outline=None):
        p = doc.add_paragraph()
        set_run_font(p.add_run(text), size=13 if lvl == 1 else 11, bold=True)
        if outline is not None:
            # w:val=0 -> Word 导航窗格"1 级"标题
            pPr = p._p.get_or_add_pPr()
            ol = OxmlElement("w:outlineLvl")
            ol.set(qn("w:val"), str(outline))
            pPr.append(ol)

    def note(text):
        p = doc.add_paragraph(); set_run_font(p.add_run(text), size=9)

    heading(f"{name} — 化合物结构与活性数据（按原文献表格分表）", 1)
    note(f"文件类型判定：{res.get('source_type','')}（置信度 {res.get('source_confidence','')}）。判定证据："
         + "; ".join(f"p{e.get('page')} {e.get('keyword')}" for e in res.get("source_evidence", [])[:6]))
    note("版式说明：按原文献表格呈现方式分表，每表列依次为 化合物｜化学结构｜SMILES｜分子式｜"
         "该表活性数据列…｜身份/备注；表标题已设大纲 1 级，可在 Word 导航窗格点击跳转。"
         "对照品按原文保留并在身份列标注。结构可直观查看，图注链接指向 cdxml/ 可用 ChemDraw 打开编辑；"
         "SMILES 为 Kekulé 式，取代基已并入母核，数值按原文记录未换算。中文宋体、英文 Times New Roman。")

    for wt in wtables:
        heading(wt.get("title", "表"), 2, outline=0)
        note(wt.get("note", ""))
        headers = wt.get("columns", ["化合物", "化学结构", "SMILES", "分子式", "身份/备注"])
        tbl = doc.add_table(rows=1, cols=len(headers)); tbl.style = "Table Grid"
        for i, h in enumerate(headers):
            set_run_font(tbl.rows[0].cells[i].paragraphs[0].add_run(h), size=8, bold=True)
        for r in wt.get("rows", []):
            row = tbl.add_row()
            cid = str(r.get("compound_id", "")).strip()
            smi = r.get("smiles", "")
            set_run_font(row.cells[0].paragraphs[0].add_run(cid), size=8.5, bold=True)
            pcell = row.cells[1].paragraphs[0]
            if smi and r.get("has_structure", True):
                seq = len(struct_cells)
                cfile = f"compound_{cid.zfill(3)}.cdxml"
                ok = mol_png(smi, npng / f"compound_{cid.zfill(3)}.png")
                set_run_font(pcell.add_run(f"__STRUCT_{seq}__"), size=9)
                pcell.add_run().add_break()
                set_run_font(pcell.add_run(f"__CAP_{seq}__"), size=7.5)
                struct_cells.append({"seq": seq, "cid": cid, "cfile": cfile, "png_ok": ok, "smiles": smi})
            else:
                set_run_font(pcell.add_run("对照品（结构未提供）" if not smi else "同上"), size=7.5)
            set_run_font(row.cells[2].paragraphs[0].add_run(smi), size=6.5)
            formula = r.get("formula", "")
            if not formula and smi and Chem is not None:
                m = Chem.MolFromSmiles(smi)
                if m:
                    formula = rdMolDescriptors.CalcMolFormula(m)
            set_run_font(row.cells[3].paragraphs[0].add_run(formula), size=8)
            for i, v in enumerate(r.get("values", []), start=4):
                set_run_font(row.cells[i].paragraphs[0].add_run(str(v)), size=8)
            set_run_font(row.cells[-1].paragraphs[0].add_run(str(r.get("identity", ""))), size=7.5)
        doc.add_paragraph()

    heading("溯源与校验", 2)
    for line in [
        f"source_type：{res.get('source_type','')}",
        f"extraction_mode：{res.get('extraction_mode','')}",
        "活性表格定位：" + ("；".join(f"p{t.get('page')} {_table_id_str(t)}"
                                 for t in res.get("tables", [])) or "未找到表格，已执行全文探查"),
        f"化合物数：{len(res.get('compounds', []))}",
        "表格数：" + str(len(wtables)) + "（按原文献表格分表，各表标题大纲 1 级）",
        "SMILES 为 Kekulé 式；取代基已并入母核；数值按原文记录未换算。",
    ]:
        note(line)
    doc.save(str(outpath))


SHAPETYPE = ('<v:shapetype id="_x0000_t{id}" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
             'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
             '<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
             '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>'
             '<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @6 1 2"/>'
             '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
             '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>'
             '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
             '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>')


def inject_ole(base_docx, out_docx, struct_cells, npng, cdx_dir, ole_bytes):
    """把占位替换为 ChemDraw OLE 对象 + 图注超链接（复用已验证 OOXML/VML 链路）。"""
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    CSIZE = 4334
    from PIL import Image
    import olefile
    with ZipFile(base_docx) as z:
        document = z.read("word/document.xml").decode("utf-8")
        rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        cts = z.read("[Content_Types].xml").decode("utf-8")
        styles = z.read("word/styles.xml").decode("utf-8")
        items = {n: z.read(n) for n in z.namelist() if n not in
                 ("word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml", "word/styles.xml")}

    root_s = document.find("<w:document"); root_e = document.find(">", root_s); root = document[:root_e]
    for pre, uri in [("xmlns:v", "urn:schemas-microsoft-com:vml"),
                     ("xmlns:o", "urn:schemas-microsoft-com:office:office"),
                     ("xmlns:w10", "urn:schemas-microsoft-com:office:word")]:
        if pre not in root:
            root += f' {pre}="{uri}"'
    document = root + document[root_e:]
    if "xmlns:w14" not in document:
        document = document.replace("<w:document ", '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ', 1)

    max_rid = max(int(x) for x in re.findall(r'Id="rId(\d+)"', rels))
    next_rid = max_rid + 1
    new_rels, new_parts = [], {}
    used = []
    for sc in struct_cells:
        seq, cid = sc["seq"], sc["cid"]
        png = npng / f"compound_{cid.zfill(3)}.png"
        cdx = cdx_dir / f"compound_{cid.zfill(3)}.cdx"
        if not png.exists() or not cdx.exists():
            sc["_skip_ole"] = True
            continue
        ir = f"rId{next_rid}"; next_rid += 1
        new_rels.append(f'<Relationship Id="{ir}" Type="{REL_NS}/image" Target="media/struct_s{seq}_{cid.zfill(3)}.png"/>')
        new_parts[f"word/media/struct_s{seq}_{cid.zfill(3)}.png"] = png.read_bytes(); sc["_img"] = ir
        orid = f"rId{next_rid}"; next_rid += 1
        new_rels.append(f'<Relationship Id="{orid}" Type="{REL_NS}/oleObject" Target="embeddings/struct_s{seq}_{cid.zfill(3)}.bin"/>')
        op = Path(tempfile.mkdtemp(prefix="ole_")) / f"struct_s{seq}_{cid.zfill(3)}.bin"
        op.write_bytes(ole_bytes)
        data = cdx.read_bytes()
        if len(data) > CSIZE:
            sc["_skip_ole"] = True
            continue
        ole = olefile.OleFileIO(str(op), write_mode=True)
        ole.write_stream("CONTENTS", data + b"\x00" * (CSIZE - len(data))); ole.close()
        new_parts[f"word/embeddings/struct_s{seq}_{cid.zfill(3)}.bin"] = op.read_bytes(); sc["_ole"] = orid
        lr = f"rId{next_rid}"; next_rid += 1
        new_rels.append(f'<Relationship Id="{lr}" Type="{REL_NS}/hyperlink" Target="cdxml/{sc["cfile"]}" TargetMode="External"/>')
        sc["_link"] = lr
        used.append(sc)

    for sc in used:
        seq, cid = sc["seq"], sc["cid"]
        ph = f"__STRUCT_{seq}__"
        pos = document.find(ph)
        assert pos != -1, ph
        rs = document.rfind("<w:r>", 0, pos); re_ = document.find("</w:r>", pos) + len("</w:r>")
        run = document[rs:re_]
        m = re.search(r"<w:rPr>.*?</w:rPr>", run, re.S); rpr = m.group(0) if m else ""
        with Image.open(npng / f"compound_{cid.zfill(3)}.png") as im:
            aspect = im.width / im.height
        wp = 105.0; hp = wp / aspect; dw, dh = round(wp * 20), round(hp * 20)
        style = f"width:{wp:.1f}pt;height:{hp:.1f}pt"
        sid = f"_x0000_i{3000+seq}"; tid = 300 + seq; oid = f"_1{857797000+seq}"; aid = f"{0x40B84398+seq:08X}"
        obj = (f'<w:r>{rpr}<w:object w:dxaOrig="{dw}" w:dyaOrig="{dh}" w14:anchorId="{aid}">'
               + SHAPETYPE.format(id=tid)
               + f'<v:shape id="{sid}" type="#_x0000_t{tid}" style="{style}" o:ole=""><v:imagedata r:id="{sc["_img"]}" o:title=""/></v:shape>'
               + f'<o:OLEObject Type="Embed" ProgID="ChemDraw_x64.Document.6.0" ShapeID="{sid}" DrawAspect="Content" ObjectID="{oid}" r:id="{sc["_ole"]}"/></w:object></w:r>')
        document = document[:rs] + obj + document[re_:]

    for sc in used:
        seq = sc["seq"]; ph = f"__CAP_{seq}__"
        pos = document.find(ph)
        assert pos != -1, ph
        rs = document.rfind("<w:r>", 0, pos); re_ = document.find("</w:r>", pos) + len("</w:r>")
        run = document[rs:re_].replace(ph, sc["cfile"])
        document = document[:rs] + f'<w:hyperlink r:id="{sc["_link"]}">' + run + "</w:hyperlink>" + document[re_:]

    # 未被 OLE 升级的占位：用普通 PNG 图片 + 图注超链接替换（降级路径）
    for sc in struct_cells:
        if sc in used:
            continue
        seq, cid = sc["seq"], sc["cid"]
        ph = f"__STRUCT_{seq}__"; pos = document.find(ph)
        if pos != -1:
            rs = document.rfind("<w:r>", 0, pos); re_ = document.find("</w:r>", pos) + len("</w:r>")
            run = document[rs:re_]
            m = re.search(r"<w:rPr>.*?</w:rPr>", run, re.S); rpr = m.group(0) if m else ""
            ir = f"rId{next_rid}"; next_rid += 1
            new_rels.append(f'<Relationship Id="{ir}" Type="{REL_NS}/image" Target="media/struct_s{seq}_{cid.zfill(3)}.png"/>')
            if (npng / f"compound_{cid.zfill(3)}.png").exists():
                new_parts[f"word/media/struct_s{seq}_{cid.zfill(3)}.png"] = (npng / f"compound_{cid.zfill(3)}.png").read_bytes()
            repl = f'<w:r>{rpr}<w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="{1000+seq}" name="s{seq}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{ir}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="990600" cy="680000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></w:drawing></w:r>'
            document = document[:rs] + repl + document[re_:]
        ph2 = f"__CAP_{seq}__"; pos2 = document.find(ph2)
        if pos2 != -1:
            rs = document.rfind("<w:r>", 0, pos2); re_ = document.find("</w:r>", pos2) + len("</w:r>")
            run = document[rs:re_].replace(ph2, sc["cfile"])
            lr = f"rId{next_rid}"; next_rid += 1
            new_rels.append(f'<Relationship Id="{lr}" Type="{REL_NS}/hyperlink" Target="cdxml/{sc["cfile"]}" TargetMode="External"/>')
            document = document[:rs] + f'<w:hyperlink r:id="{lr}">' + run + "</w:hyperlink>" + document[re_:]

    FONT = 'w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"'
    def fix_fonts(xml):
        def rep(mm):
            tag = mm.group(0); hint = re.search(r'w:hint="[^"]*"', tag)
            return f"<w:rFonts {FONT}" + (f" {hint.group(0)}" if hint else "") + "/>"
        return re.sub(r"<w:rFonts\b[^>]*/>", rep, xml)
    document = fix_fonts(document); styles = fix_fonts(styles)
    rels = rels.replace("</Relationships>", "".join(new_rels) + "</Relationships>")
    if 'Extension="bin"' not in cts:
        cts = cts.replace("</Types>", '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>')
    if 'Extension="png"' not in cts:
        cts = cts.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')
    for nm, xml in [("document", document), ("rels", rels), ("cts", cts), ("styles", styles)]:
        try:
            ET.fromstring(xml)
        except Exception as e:
            raise RuntimeError(f"XML invalid {nm}: {e}")
    tmp = Path(tempfile.mkdtemp(prefix="docx_final_")) / "out.docx"
    with ZipFile(tmp, "w", ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", document)
        z.writestr("word/_rels/document.xml.rels", rels)
        z.writestr("[Content_Types].xml", cts)
        z.writestr("word/styles.xml", styles)
        for nm, d in items.items():
            z.writestr(nm, d)
        for nm, d in new_parts.items():
            z.writestr(nm, d)
    shutil.copyfile(str(tmp), str(out_docx))
    return len(used)


def build(res, outdir, name, ole=False):
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    cdxml_dir = outdir / "cdxml"; cdxml_dir.mkdir(exist_ok=True)
    npng = outdir / "_struct_png"; npng.mkdir(exist_ok=True)
    struct_cells = []
    base = outdir / f".{name}_base.docx"
    final = outdir / f"{name}_结构与活性汇总.docx"
    # 按原文献表格分表：结果含 word_tables 或定位到多个表时启用；否则回退单一汇总表
    wtables = _auto_word_tables(res)
    if wtables:
        build_base_docx_by_tables(res, wtables, npng, base, name, struct_cells)
    else:
        build_base_docx(res, npng, base, name, struct_cells)

    ole_count = 0
    can_ole = ole and TPL_OLE.exists() and os.path.exists(PY39) and CDX_HELPER.exists()
    if can_ole:
        try:
            tmpdir = Path(tempfile.mkdtemp(prefix="cdxml_for_ole_"))
            for sc in struct_cells:
                if sc["smiles"]:
                    mol_cdxml(sc["smiles"], tmpdir / f"compound_{sc['cid'].zfill(3)}.cdxml")
            cdx_dir = tmpdir / "cdx"; cdx_dir.mkdir(exist_ok=True)
            import time as _t
            cdxs = []
            for attempt in range(4):
                # 显式 cwd=scripts 目录：HTTP 服务线程的 CWD 可能让 ChemScript 初始化失败(rc=5)
                pr = subprocess.run([PY39, str(CDX_HELPER), str(tmpdir), str(cdx_dir)],
                                    capture_output=True, timeout=300, cwd=str(HERE))
                cdxs = list(cdx_dir.glob("*.cdx"))
                if cdxs:
                    break
                _t.sleep(0.4 * (attempt + 1))
            if not cdxs:
                print("WARN no cdx generated after retries:", pr.returncode,
                      pr.stdout.decode("utf-8", "ignore")[-160:],
                      pr.stderr.decode("utf-8", "ignore")[-160:], file=sys.stderr)
            if cdxs:
                ole_count = inject_ole(base, final, struct_cells, npng, cdx_dir, TPL_OLE.read_bytes())
        except Exception as e:
            print("WARN ole path failed, fallback to base:", str(e)[:200], file=sys.stderr)
    if ole_count == 0:
        # 无 OLE：仍需把占位替换为 PNG/图注。用 inject_ole 的空 OLE 分支处理。
        try:
            inject_ole(base, final, struct_cells, npng, outdir / "_no_cdx", TPL_OLE.read_bytes() if TPL_OLE.exists() else b"")
        except Exception as e:
            shutil.copyfile(str(base), str(final))
            print("WARN placeholder fallback failed:", str(e)[:150], file=sys.stderr)
    # 清理 base 与临时 PNG 目录（cdxml 是交付物，保留）
    try:
        base.unlink(missing_ok=True)
        shutil.rmtree(npng, ignore_errors=True)
    except Exception:
        pass
    return str(final), ole_count


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("result")
    ap.add_argument("--out", required=True)
    ap.add_argument("--name", default="结构与活性提取")
    ap.add_argument("--ole", action="store_true")
    a = ap.parse_args()
    res = json.loads(Path(a.result).read_text(encoding="utf-8"))
    out, ole = build(res, a.out, a.name, a.ole)
    print(json.dumps({"docx": out, "ole_objects": ole, "compounds": len(res.get("compounds", []))},
                     ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

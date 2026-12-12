# -*- coding: utf-8 -*-
"""
文件类型判定：文献(literature) / 专利(patent) / 未知(unknown)
用法: python classify_source.py <pdf_or_txt_path>
输出: JSON 到 stdout —— {source_type, confidence, score, evidence:[{page,keyword,kind}]}
依赖: pymupdf (读 PDF)；纯文本直接读取。
"""
import sys, json, re
from pathlib import Path

PATENT_STRONG = ["权利要求书", "权利要求1", "权利要求 1", "本发明", "所述的", "申请人",
                 "发明人", "说明书摘要", "专利号", "申请号", "公开号", "发明专利"]
PATENT_WEAK = ["实施例", "一种", "制备方法", "及其应用", "及其制备方法", "技术领域", "背景技术"]
PATENT_ID = [r"CN\s*\d{9}\s*[A-Z]", r"US\s*\d{7,}", r"EP\s*\d{7}", r"WO\s*\d{10}"]

LIT_STRONG = ["Supporting Information", "Author contributions", "Corresponding Author",
              "Journal of", "DOI", "doi:", "PubMed", "PMID", "ACS Pub", "Received:", "Accepted:"]
LIT_WEAK = ["Table 1.", "Table 2.", "Table 3.", "Scheme 1", " compounds", " μM", "IC50", "IC₅₀"]
LIT_ID = [r"10\.\d{4,}/[^\s]+", r"S0\d{4,}", r"\bPMID\s*[:：]?\s*\d+"]


def _scan(text, patterns, page):
    hits = []
    for p in patterns:
        for m in re.finditer(p, text, re.I):
            hits.append({"page": page, "keyword": m.group(0)[:40], "pattern": p})
            break  # each pattern at most once per page
    return hits


def classify(pages):
    ps, pw, ls, lw = [], [], [], []
    for idx, txt in enumerate(pages, 1):
        ps += _scan(txt, PATENT_STRONG, idx)
        pw += _scan(txt, PATENT_WEAK, idx)
        ls += _scan(txt, LIT_STRONG, idx)
        lw += _scan(txt, LIT_WEAK, idx)
        for p in PATENT_ID:
            ps += _scan(txt, [p], idx)
        for p in LIT_ID:
            ls += _scan(txt, [p], idx)
    patent_score = len(ps) * 3 + len(pw) * 1
    lit_score = len(ls) * 3 + len(lw) * 1
    if patent_score > lit_score * 1.5 and patent_score >= 3:
        st, conf = "patent", ("high" if patent_score >= 9 else "medium")
    elif lit_score > patent_score * 1.5 and lit_score >= 3:
        st, conf = "literature", ("high" if lit_score >= 9 else "medium")
    elif patent_score == 0 and lit_score == 0:
        st, conf = "unknown", "low"
    else:
        st, conf = "unknown", "low"
    evidence = []
    for h in ps[:8]:
        evidence.append({**h, "kind": "patent"})
    for h in ls[:8]:
        evidence.append({**h, "kind": "literature"})
    return {"source_type": st, "confidence": conf,
            "score": {"patent": patent_score, "literature": lit_score}, "evidence": evidence}


def read_pages(path):
    p = Path(path)
    if p.suffix.lower() == ".pdf":
        import pymupdf
        doc = pymupdf.open(str(p))
        return [pg.get_text("text") for pg in doc], len(doc)
    txt = p.read_text(encoding="utf-8", errors="ignore")
    return [txt], 1


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(json.dumps({"error": "usage: classify_source.py <file>"}, ensure_ascii=False))
        sys.exit(1)
    pages, n = read_pages(sys.argv[1])
    res = classify(pages)
    res["total_pages"] = n
    print(json.dumps(res, ensure_ascii=False, indent=2))

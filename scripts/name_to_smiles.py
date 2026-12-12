# -*- coding: utf-8 -*-
"""
化学名称 -> Kekulé SMILES + 分子式。
- 英文名：优先 OPSIN (https://opsin.ch.cam.ac.uk/opsin/<name>.smi)，RDKit 规范化。
- 中文名：OPSIN 不支持，需人工译为英文（脚本会提示），再走 OPSIN。
- 失败项：标记 need_manual=true，不臆造结构（符合"待复核"口径）。
用法:
  python name_to_smiles.py "name1|name2|..." [--out result.json]
  python name_to_smiles.py --file names.txt [--out result.json]
依赖: rdkit；联网时用 OPSIN（离线时仅做本地 SMILES 直读与校验）。
"""
import sys, json, argparse, urllib.request, urllib.parse, time
from pathlib import Path

try:
    from rdkit import Chem
    from rdkit.Chem import rdMolDescriptors
except Exception as e:
    Chem = None
    print("WARN rdkit unavailable:", e, file=sys.stderr)

CJK = re_cjk = __import__("re").compile(r"[\u4e00-\u9fff]")


def opsin(name):
    # OPSIN 已从剑桥迁至 EMBL-EBI：https://www.ebi.ac.uk/opsin/ws/<name>.smi
    # （旧域名 opsin.ch.cam.ac.uk 301 到 EBI，且俗名/商品名会 404，仅支持系统命名）
    base = "https://www.ebi.ac.uk/opsin/ws/"
    url = base + urllib.parse.quote(name) + ".smi"
    return urllib.request.urlopen(url, timeout=30).read().decode().strip()


def convert(name):
    name = name.strip()
    if not name:
        return None
    if CJK.search(name):
        return {"name": name, "smiles": "", "kekule": "", "formula": "",
                "need_manual": True, "reason": "中文名 OPSIN 不支持，请先人工译为英文"}
    # 若本身就是 SMILES
    if Chem is not None and Chem.MolFromSmiles(name) is not None:
        m = Chem.MolFromSmiles(name)
        return {"name": name, "smiles": Chem.MolToSmiles(m),
                "kekule": Chem.MolToSmiles(m, canonical=True, kekuleSmiles=True),
                "formula": rdMolDescriptors.CalcMolFormula(m), "need_manual": False}
    try:
        smi = opsin(name)
        if Chem is not None:
            m = Chem.MolFromSmiles(smi)
            if m is None:
                raise ValueError("OPSIN 结果 RDKit 无法解析")
            return {"name": name, "smiles": smi,
                    "kekule": Chem.MolToSmiles(m, canonical=True, kekuleSmiles=True),
                    "formula": rdMolDescriptors.CalcMolFormula(m), "need_manual": False}
        return {"name": name, "smiles": smi, "kekule": "", "formula": "", "need_manual": False}
    except Exception as e:
        return {"name": name, "smiles": "", "kekule": "", "formula": "",
                "need_manual": True, "reason": f"OPSIN 失败: {str(e)[:80]}"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("names", nargs="?")
    ap.add_argument("--file")
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.file:
        names = [l for l in Path(a.file).read_text(encoding="utf-8").splitlines() if l.strip()]
    elif a.names:
        names = a.names.split("|")
    else:
        ap.error("provide names or --file")
    out = []
    for n in names:
        out.append(convert(n))
        time.sleep(0.15)
    text = json.dumps(out, ensure_ascii=False, indent=2)
    if a.out:
        Path(a.out).write_text(text, encoding="utf-8")
        print("written", a.out)
    else:
        print(text)


if __name__ == "__main__":
    main()

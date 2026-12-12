# -*- coding: utf-8 -*-
"""ChemScript 辅助进程（必须用 C:\\Program Files\\Python39\\python.exe 运行）。
把 CDXML 批量转为二进制 CDX。关键坑（已验证）：
  - ChemScript LoadFile 读 CDXML 不带 2D 坐标 -> 必须先 CleanupStructure() 恢复坐标；
  - CleanupStructure 会清掉楔形键 -> 按 CDXML Bond Display 手动恢复 GStereo。
用法: py39.exe cdxml_to_cdx.py <cdxml_dir> <cdx_dir>
"""
import sys, os, re, tempfile
from pathlib import Path

sys.path.insert(0, r"C:\Program Files\RevvitySignalsSoftware\ChemDrawApplications\ChemScript\Lib")
import ChemScript as C

WEDGE = {"WedgeBegin": C.Bond.GStereo_Down, "WedgeEnd": C.Bond.GStereo_Down,
         "WedgedHashBegin": C.Bond.GStereo_WedgeHollow, "WedgedHashEnd": C.Bond.GStereo_WedgeHollow}


def wedges_from_cdxml(path):
    txt = Path(path).read_text(encoding="utf-8", errors="ignore")
    out = []
    for m in re.finditer(r'<b\b[^>]*?B="(\d+)"[^>]*?E="(\d+)"[^>]*?Display="(WedgeBegin|WedgedHashBegin|WedgedHashEnd|WedgeEnd)"', txt, re.S):
        out.append((int(m.group(1)), int(m.group(2)), m.group(3)))
    return out


def convert(cdxml_path, cdx_path):
    # ChemScript 中文路径会失败 -> 复制到 ASCII 临时路径
    tmp = tempfile.mkdtemp(prefix="cdx_")
    src = os.path.join(tmp, "c.cdxml")
    Path(src).write_bytes(Path(cdxml_path).read_bytes())
    m = C.StructureData.LoadFile(src)
    if m is None:
        raise ValueError("LoadFile returned None")
    m.CleanupStructure()
    for b_id, e_id, disp in wedges_from_cdxml(cdxml_path):
        for b in m.Bonds:
            if {b.Atom1.CdxIdAsReadFromFile, b.Atom2.CdxIdAsReadFromFile} == {b_id, e_id}:
                b.GStereo = WEDGE[disp]
                break
    cdx = m.WriteData("chemical/x-cdx")
    Path(cdx_path).write_bytes(cdx)
    return len(cdx)


def main():
    cdxml_dir, cdx_dir = Path(sys.argv[1]), Path(sys.argv[2])
    cdx_dir.mkdir(parents=True, exist_ok=True)
    ok, fail = 0, []
    for f in sorted(cdxml_dir.glob("*.cdxml")):
        last = ""
        for attempt in range(3):  # ChemScript 偶发失败，重试
            try:
                convert(f, cdx_dir / (f.stem + ".cdx"))
                ok += 1
                last = ""
                break
            except Exception as e:
                last = str(e)[:120]
        if last:
            fail.append({"file": f.name, "error": last})
    import json
    print(json.dumps({"ok": ok, "fail": fail}, ensure_ascii=False))
    sys.exit(0)


if __name__ == "__main__":
    main()

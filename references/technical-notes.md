# 技术要点与已知坑（ChemScript / CDX / OLE / 手性）

这些是多次迭代验证后固化的关键技术细节，**不要重新踩坑**。

## 一、ChemScript CDXML → CDX 的正确链路

Python 3.9 + ChemScript（`C:\Program Files\RevvitySignalsSoftware\ChemDrawApplications\ChemScript\Lib`）：

```
LoadFile(cdxml路径) → CleanupStructure() → 按 CDXML 的 Bond Display 恢复 GStereo → WriteData("chemical/x-cdx")
```

关键坑：

1. **中文路径失败**：ChemScript `LoadFile()` 遇中文路径返回 `None`。须先把 CDXML 复制到 ASCII 临时路径（`tempfile.mkdtemp`）再处理。
2. **CDXML 不读 2D 坐标**：`LoadFile()` 读 CDXML 时 `HasCoordinates=False`，所有原子落原点；直接 `WriteData` 会让所有原子重叠（预览 PNG 正常所以容易漏检）。必须 `CleanupStructure()` 重算坐标。
3. **`CleanupStructure()` 会清掉手性楔形键**：须在 cleanup 后按 CDXML 的 `Bond Display` 手动恢复 `GStereo`：
   - `WedgeBegin / WedgeEnd`（实楔）→ `GStereo_Down`
   - `WedgedHashBegin / WedgedHashEnd`（虚楔）→ `GStereo_WedgeHollow`
   - 经 RDKit 读回核对 R/S：用 `Down` 而非 `Up` 才与 CDXML 一致（用 `Up` 则 R/S 反相）。
4. **校验**：RDKit `rdChemDraw.MolsFromChemDrawBlock(cdx, CDXFormat.CDX)` 读回 SMILES + 手性一致、无 zero-length bond 警告；ChemScript 读回 CDX 的 `HasCoordinates=True` 且原子坐标各不相同。

## 二、手性判定的最终权威

- **不要用 RDKit 读 CDX 判手性**：RDKit 读 CDX 的 SMILES 与 CDXML 可能不一致（CIP 判定差异），但这不代表结构错。
- **用 ChemScript 自己的引擎**：`DetectAtomStereoCIP()` 验证 CDX 实际显示的 R/S（实测 70=(3R,4R)、97=(3S,4R)、102=(3R,4S)、1=(S)、106=(3R,4R) 全部与专利构型一致）。
- 结论：CDX 楔形键方向以 ChemScript CIP 判定为准。

## 三、Word OLE 结构注入

- 克隆模板 `oleObject1.bin`，用 `olefile` 以 write_mode 覆盖 `CONTENTS` 流（固定 4334 字节，短则补零；已验证补零不影响 ChemDraw 解析）。
- 按模板 VML 结构写入 `w:object`，接入 image 与 oleObject 两类关系；`[Content_Types].xml` 增加 bin 默认类型。
- **图注链接 rId 映射**：倒序分配 oleObject 时把每个编号的 `link_rid` 存入字典 `link_rid_by_num[n]`，图注阶段按编号查表。切勿用正序公式 `max_rid + 2*i` 配倒序循环——会导致编号首尾倒置（历史 bug，205 条全错）。生成后必须校验每条 `<w:hyperlink>` 的文字名与 Target 名一致。

## 四、RDKit SMILES 口径

```python
Chem.MolToSmiles(mol, canonical=True, kekuleSmiles=True)   # Kekulé 式
rdMolDescriptors.CalcMolFormula(mol)                        # 分子式
rdChemDraw.MolToChemDrawBlock(mol, rdChemDraw.CDXFormat.CDXML)  # CDXML
```

- 小写元素符号（Cl/Br/Si）不是芳香式，Kekulé 检查只看环内小写碳。
- MS 交叉验证：OPSIN 失败手工构造的 SMILES 用专利 MS（[M+H]/[M+Na]）核对分子量。

## 五、图片表格读取

- 表格若为图片（文本层无内容），需把所在页渲染为 PNG（`page.get_pixmap(dpi=200)`）后用视觉识别逐行转录，再核对数值。
- 表1 可能跨多页（如 Axtman 表1 跨 p93–p95），需连续页读取合并。

## 六、Office 预览锁文件

WorkBuddy 预览面板打开 docx/xlsx 时会锁定文件导致无法覆盖。处理：交付"修正版"文件名，或在新统一目录交付最终版，不要强行覆盖被占用文件。

## 七、环境依赖

| 工具 | 用途 | 本机路径/版本 |
|---|---|---|
| Python 3.13 | PyMuPDF/RDKit/openpyxl 主流程 | `C:\Users\yuxua\.workbuddy\binaries\python\versions\3.13.12\python` |
| Python 3.9 + ChemScript | CDXML→CDX、手性 CIP 判定 | `C:\Program Files\Python39\python.exe` + ChemScript Lib |
| OPSIN | 英文名→SMILES | `https://opsin.ch.cam.ac.uk/opsin/<name>.smi`（需联网；离线时手工构造） |
| RDKit | SMILES/CDXML/分子式 | 2026.09.x |

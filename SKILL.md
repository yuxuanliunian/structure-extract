---
name: chem-structure-activity-extractor
description: 从文献或专利 PDF 中提取化合物结构与活性数据，自动判定文件类型（文献 A / 专利 B）并按对应规则处理。文献：母核与取代基拼接为完整 Kekulé SMILES，提取表1/表2 及全文其他位置活性；专利：优先定位含活性数据的表格并提取终产物与活性，未找到表格则全文探查确定最终产物。统一引擎 pipeline.py 完成判定、定位、提取与交付。默认交付四项：Word（人工阅读交付物，必出）+ Excel + 数据提取说明 Markdown + CDXML 文件夹。当用户上传 PDF/文档要求提取化合物结构、SMILES、IC50/EC50/GI50/LD50 等活性，或要求判定文献/专利并批量提取时使用。
agent_created: true
---

# 化合物结构与活性提取（文献 A / 专利 B 双轨）

## 何时使用

- 用户上传文献或专利 PDF/TXT，要求提取化合物结构、SMILES、活性数据（IC50/EC50/GI50/Ki/LD50 等）。
- 用户要求"自动判断是文献还是专利再提取"，或要求批量提取活性表。
- 用户提供结构与活性清单，要求生成 Word/Excel/CDXML 正式交付。
- 关键词：结构提取、活性提取、patent extract、文献提取、母核拼接、Kekulé、CDXML、ChemDraw OLE。

## 首要原则：规则隔离（不可违反）

每次任务**先判定类别并在回复中显式标注**【A·文献】或【B·专利】，只加载对应一类规则：

- 判定依据：专利含"权利要求/本发明/申请人/专利号 CN/US/EP/WO"；文献含"Journal/DOI/Table 1./Supporting Information"。
- **A 类文献规则默认锁定**：只有用户明确说"修改文献提取规则"才可调整；其他任何指令（含专利任务中的调整）不得改动或套用 A 类规则。
- **B 类专利规则可在专利任务中调整**：只改 B 类，不触碰 A 类。
- 判定不明时向用户确认，不默认套用另一类。

详见 `references/rules-isolation.md`。

## 工作流决策树

```
收到文件/请求 → 提取并交付
  1. 判定类别（classify_source.py）
  2. 【A·文献】读 references/rules-literature.md
     【B·专利】读 references/rules-patent.md
  3. 定位活性表（locate_activity.py）；专利无表则全文探查
  4. 抽取：编号/名称/结构/SMILES/活性/证据位置
     - 文献：母核+取代基拼接完整 SMILES
     - 专利：只提终产物；无活性单列；中文名译英后 OPSIN
  5. 统一引擎：pipeline.py 一步完成"判定→定位→提取→四项交付"
  6. 四项交付（Word 默认必出）：Word + Excel + 数据提取说明 md + cdxml/
  7. 逐项核验（按对应类 checklist）
```

## 步骤详解

### 1. 判定文件类型

```bash
python scripts/classify_source.py <文件.pdf>        # 输出 source_type / confidence / evidence
python scripts/locate_activity.py <文件.pdf> --out tables.json
```

- classify 输出 patent/literature/unknown + 证据（关键词+页码）+ 置信度。
- locate 输出表格页、表格编号、活性关键词；图片表格标 `need_render=true`（需渲染页面识图）。
- 无表格时输出 `fallback`（终产物探查页/实施例列表）。

### 2. 结构与 SMILES

```bash
python scripts/name_to_smiles.py "name1|name2" --out smi.json     # 英文名→Kekulé SMILES+分子式
python scripts/name_to_smiles.py --file names.txt --out smi.json
```

- 输出 Kekulé SMILES（`Chem.MolToSmiles(mol, canonical=True, kekuleSmiles=True)`）。
- 中文名返回 `need_manual=true`：先人工译英再跑；仍失败则手工构造并用 MS 验证。
- 母核+取代基拼接：识别出通式母核与取代基表后，把每个取代基并入母核形成一条完整 SMILES，**不单列 R1/R2/X/Y/Z**。

### 3. 组装结构化结果

按 `references/output-spec.md` 的字段组装 JSON：

```json
{
  "source_type": "patent",
  "source_confidence": "high",
  "source_evidence": [{"page":1,"keyword":"权利要求书"}],
  "tables": [{"page":92,"table_id":["表1"],"kind":"text"}],
  "compounds": [
    {"compound_id":"69","name":"...","smiles":"...","formula":"...",
     "activity":{"A2780 IC50(μM)":"3.5"},"activity_unit":"μM",
     "target":"A2780","condition":"MTT法","table_id":"表1",
     "evidence_page":"92","status":"有活性","note":"表1终产物"}
  ]
}
```

### 4. 正式交付（一步到位：统一引擎）

```bash
python scripts/pipeline.py <输入文件> --out <交付目录> --name <名称> [--type auto|patent|literature] [--smiles-map 映射.json]
```

`pipeline.py` 是**唯一提取引擎**，命令行与 skill 均调用它，同一输入保证输出一致。生成四项交付（Word 默认必出）：

- `<名称>_结构与活性汇总.docx` — **Word（人工阅读交付物，必出）**。结构用 RDKit 渲染；本机有 ChemScript 时自动升级为可双击编辑的 ChemDraw OLE，否则用 PNG 结构图（图注链接 cdxml，仍可用 ChemDraw 打开）。
- `结构与活性汇总.xlsx` — Excel（多工作表）。
- `<名称>_数据提取说明.md` — 数据提取说明。
- `cdxml/compound_NNN.cdxml` — 结构文件夹。

底层脚本（一般无需直接调用）：`build_deliverables.py`（四项统一出口）、`build_docx.py`（Word/OLE）、`cdxml_to_cdx.py`（py39 ChemScript 辅助）。
Word 不再因缺少模板/环境而跳过。波谱数字（NMR/MS）已排除，不会误当活性；图片表格渲染为证据图供复核。

#### Word 分表呈现（A 类文献规则，已固化到通用引擎）
- 当结果定位到多个活性表（或 result.json 提供 `word_tables`）时，`build_docx.py` **按原文献表格分表**生成 Word：N 张对应表 = N 个表格，不合并成一张大宽表。
- 每个表列固定为 `化合物｜化学结构｜SMILES｜分子式｜该表活性数据列…｜身份/备注（末列）`；**各表标题段落设为大纲 1 级**（`w:outlineLvl w:val="0"`），Word 导航窗格可直接点击跳转。仅表标题设大纲级别，数据段落不设。
- 自动提取时按表格证据页码把化合物分组；如需与原文献逐表完全一致（如图片 R 基团表、字母编号 8a/9b），走"精修结构化结果"路径（见下）。

#### 精修结果一键复现
```bash
# result.json 含 compounds + word_tables（分表定义）时，从精修结果直接复现四项交付：
python scripts/pipeline.py <精修result.json> --out <交付目录> --name <名称> --from-result
```
- 随包基准样例：`examples/Ning2023_EJMC_result_refined.json`（EJMC 2023 六表文献，含 word_tables），运行 `--from-result` 可复现 6 表 / 表标题大纲 1 级 / 68 OLE / 36 cdxml 的相同 Word。

### 5. 核验（交付前必做）

按 `references/rules-literature.md` / `rules-patent.md` 末尾 checklist 逐项核验：
- 无跨类规则混用；说明 md 三节齐全、"说明"段无提取操作过程描述；
- SMILES 为 Kekulé、取代基并入母核；表格有逐项数据；
- 图注链接零错位（若生成 Word）；cdxml 与编号一一对应。

## 资源

- `references/rules-isolation.md` — 规则隔离门控（最高优先级）
- `references/rules-literature.md` — 【A·文献】规则（锁定）
- `references/rules-patent.md` — 【B·专利】规则（可调）
- `references/output-spec.md` — 输出字段/流程/异常/导出/可复核要求
- `references/technical-notes.md` — ChemScript/CDX/OLE/手性 关键坑
- `scripts/pipeline.py` — **统一引擎**：判定→定位→提取→四项交付
- `scripts/classify_source.py` — 文件类型判定
- `scripts/locate_activity.py` — 活性表定位 + 全文探查
- `scripts/name_to_smiles.py` — 名称→Kekulé SMILES
- `scripts/build_deliverables.py` / `build_docx.py` / `cdxml_to_cdx.py` — 四项交付生成（Word 默认必出）
- `assets/templates/` — Word OLE 模板（base.docx / oleObject1.bin）
- `examples/Ning2023_EJMC_result_refined.json` — 精修结构化结果基准样例
- `使用说明.md` — 安装与使用说明

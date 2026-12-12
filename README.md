# chem-structure-activity-extractor

从**文献或专利 PDF/TXT** 中提取化合物结构、SMILES 与活性数据的 WorkBuddy Skill。

核心引擎为 `scripts/pipeline.py`，一步完成「类型判定 → 活性表定位 → 结构与活性提取 → 正式交付」，默认产出四项交付物：

- `<名称>_结构与活性汇总.docx` — Word（人工阅读交付物，必出；按原文献表格分表，表标题大纲 1 级）
- `结构与活性汇总.xlsx` — Excel
- `<名称>_数据提取说明.md` — 数据提取说明
- `cdxml/compound_NNN.cdxml` — 结构文件夹

## 主要特性

- **双轨规则隔离**：【A·文献】规则默认锁定；【B·专利】规则可在专利任务中调整，互不混用。
- **完整 Kekulé SMILES**：母核与取代基拼接为一条完整 SMILES，不单列 R1/R2/X/Y/Z。
- **原表分表的 Word**：N 张活性表对应 N 个表格，列固定为「化合物｜化学结构｜SMILES｜分子式｜该表活性列…｜身份/备注」，表标题设为大纲 1 级，便于导航跳转。
- **可编辑结构**：有 ChemDraw ChemScript 时结构升级为可双击编辑的 OLE 对象；无则使用 PNG 结构图 + cdxml 链接，仍可用 ChemDraw 打开。
- **精修结果复现**：随包提供基准样例，用 `--from-result` 可复现六表文献的相同效果。
- **本机处理**：PDF 解析与交付生成均在本地完成，不需要外部服务。

## 安装

### 1. 环境依赖

```bash
# Python 3.9+（推荐 3.9，ChemDraw OLE 兼容性最好）
pip install rdkit openpyxl python-docx pymupdf olefile pillow
```

可选：安装 ChemDraw（自带 ChemScript）并确保 `C:\Program Files\Python39\python.exe` 存在，以启用 Word 内双击编辑的 ChemDraw OLE。不安装时自动降级为 PNG 结构图，四项交付仍然完整。

### 2. 安装为 Skill

```bash
git clone https://github.com/yuxuanliunian/structure-extract.git
```

本仓库根目录即为 skill 内容，将整个仓库目录放到：

- WorkBuddy 用户级：`C:\Users\<你的用户名>\.workbuddy\skills\chem-structure-activity-extractor\`
- WorkBuddy 项目级：`<项目>\.workbuddy\skills\chem-structure-activity-extractor\`
- 其他 Agent：放到其约定的 skills/plugin 目录，确保能读到 `SKILL.md`。

新开会话后，智能体会自动加载 `SKILL.md` 并按其中流程工作。

## 使用

### 方式一：在 WorkBuddy 中使用

直接上传文献/专利 PDF，说明「提取结构与活性」即可。Skill 会先判定【A·文献】或【B·专利】，再按对应规则提取并生成四项交付。

### 方式二：命令行

```bash
cd structure-extract

# 标准提取（自动判定文献/专利）
python scripts/pipeline.py 文献.pdf --out 交付目录 --name 名称 \
  [--type auto|patent|literature] [--smiles-map 映射.json]

# 从精修结果复现（随包基准样例：EJMC 2023 六表文献）
python scripts/pipeline.py examples/Ning2023_EJMC_result_refined.json \
  --out 交付目录 --name Ning2023_EJMC --from-result
```

## 目录结构

```
.
├── SKILL.md                       # 智能体入口与工作流
├── 使用说明.md                     # 安装与详细使用说明
├── scripts/
│   ├── pipeline.py                # 统一提取引擎
│   ├── classify_source.py         # 文献/专利判定
│   ├── locate_activity.py         # 活性表定位与全文探查
│   ├── name_to_smiles.py          # 名称 → Kekulé SMILES（OPSIN）
│   ├── build_deliverables.py      # 四项交付统一出口
│   ├── build_docx.py              # Word 生成（分表 / OLE / PNG）
│   └── cdxml_to_cdx.py            # ChemScript 辅助进程
├── references/
│   ├── rules-isolation.md         # 规则隔离门控（最高优先级）
│   ├── rules-literature.md        # 【A·文献】规则（锁定）
│   ├── rules-patent.md            # 【B·专利】规则（可调）
│   ├── output-spec.md             # 输出字段与规范
│   └── technical-notes.md         # ChemScript/CDX/OLE/手性 关键坑
├── assets/templates/              # Word OLE 模板（base.docx / oleObject1.bin）
└── examples/                      # 精修结果基准样例
```

## 关于网页工作台

本仓库仅包含**核心 skill**。本地的浏览器工作台（本地引擎服务、HTML 页面、PDF.js 依赖、启动脚本、运行任务目录与打包 ZIP）不在此版本内，保留在原始本地目录，不随本仓库分发。命令行与 skill 调用使用同一 `pipeline.py`，输出与本地工作台一致。

## 未纳入本仓库的内容

- `server.py`、`启动工作台.bat`
- `assets/web/` 下的页面与 PDF.js 依赖
- 顶层独立 HTML 工作台页面
- `_web_jobs/` 运行任务数据
- `dist/` 打包 ZIP
- `__pycache__/` 等缓存文件

以上文件仅保留在本地，用于网页版工作台，不影响本 skill 的四项交付能力。

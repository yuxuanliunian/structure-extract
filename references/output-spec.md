# 输出规范与字段定义

## 一、统一结构化结果（JSON / CSV 通用字段）

无论文献还是专利，中间结构化结果统一用以下字段（便于复核与交接）：

| 字段 | 含义 | 示例 |
|---|---|---|
| `source_type` | 文件类型判定 | `literature` / `patent` / `unknown` |
| `source_confidence` | 判定置信度 | `high` / `medium` / `low` |
| `source_evidence` | 判定证据（关键词+页码） | `[{page:1, keyword:"权利要求1"}]` |
| `compound_id` | 化合物编号 | `69` / `12a` |
| `name` | 化合物名称/IUPAC/实施例标题 | `(3R,4R)-1-(3,4,5-trimethoxyphenyl)...` |
| `smiles` | Kekulé 式完整 SMILES | `COC1=C(O)C=C(...)C=C1` |
| `formula` | 分子式 | `C20H21NO6` |
| `activity` | 活性数据（多列） | `{A2780_IC50_uM:0.143, ...}` |
| `activity_unit` | 单位 | `μM` / `nM` / `mg/kg` |
| `target` | 测试对象/靶点/细胞株 | `A2780` / `微管蛋白` |
| `condition` | 测试条件/方法 | `MTT法；37℃ 5%CO₂ 48h` |
| `table_id` | 来源表格 | `表1` / `Table 2` |
| `evidence_page` | 关键证据位置（PDF 页码） | `93-95` |
| `evidence_figure` | 图号（若有） | `图11` |
| `status` | 复核状态 | `有活性` / `无活性/未测定` / `待复核` / `非本发明化合物` |
| `note` | 备注（身份/标注原因） | `阳性对照，非本发明化合物` |
| `word_tables` | Word 分表定义（可选；提供则按原表分表渲染） | `[{title,note,columns,rows:[{compound_id,smiles,formula,values,identity,has_structure}]}]` |

> **Word 分表规则（A 类文献，用户 2026-12-10 指定）**：结果含 `word_tables` 或定位到多张活性表时，`build_docx.py` 按原文献表格分表生成 Word（N 表 = N 个表格），每表列为「化合物｜化学结构｜SMILES｜分子式｜该表活性列…｜身份/备注」，各表标题段落设大纲 1 级（`w:outlineLvl w:val="0"`）以便导航跳转；仅表标题设，数据段落不设。精修结果可用 `pipeline.py <result.json> --from-result` 一键复现同样的四项交付。

## 二、文件类型判定规则

### 专利特征（任一命中即倾向 patent）
- 标题/正文含 `权利要求`、`权利要求书`、`本发明`、`所述的`、`申请人`、`发明人`、`说明书摘要`
- 公开号格式 `CN\d{9}[A-Z]`、`US\d{7,}`、`EP\d{7}`、`WO\d{10}`
- 大量 `实施例\s*\d+`、`一种...及其制备方法和用途`

### 文献特征（任一命中即倾向 literature）
- `Journal of...`、`Acta Pharm`、`DOI`、`10.\d{4,}/`
- `Table 1.`、`Table 2.`、`Supporting Information`、`ACS`、`PubMed`、`PMID`
- `Author contributions`、`Corresponding Author`、`Received/Accepted/Published`

### 判定逻辑
- 专利分 > 文献分 → `patent`；文献分 > 专利分 → `literature`；接近或都为 0 → `unknown`（提示用户确认）。
- 置信度：强特征多 → `high`；仅弱特征 → `medium`；无特征 → `low`。

## 三、处理流程

```
上传文件
  → 抽取全文（PDF 用 PyMuPDF）
  → 文件类型自动判定（文献 / 专利 / 未知）
  → 按类分流：
      【文献】母核+取代基拼接完整结构 → 提取表1/表2 结构与活性 → 全文其他位置数据
      【专利】优先定位含活性数据表 → 提取终产物与活性
              → 未找到表格则全文探查确定最终产物
  → 生成结构化结果（含判定、证据位置、产物信息）
  → 复核（标记待复核项）
  → 导出
```

## 四、异常处理

| 异常 | 处理 |
|---|---|
| 非 PDF/文档文件 | 拒绝并提示支持的文件类型 |
| 文本层为空（扫描件/图片表） | 提示渲染页面识图，或转人工复核 |
| 类型判定 unknown | 提示用户手动选择文献/专利 |
| 表格未找到 | 执行全文探查流程，记录探查路径；无活性数值则标记"文字/图示结果" |
| 化合物名无法转 SMILES | 标记 `待复核`，保留名称与证据位置，不臆造结构 |
| 中文 IUPAC 名 | 翻译为英文后走 OPSIN；失败则手工构造并用 MS 验证 |
| 手性存疑 | 用 ChemScript DetectAtomStereoCIP 判定，不用 RDKit 读 CDX |
| 输出被占用 | 写临时文件原子替换，或另存 `_修正版`，不覆盖锁定文件 |

## 五、结果导出方式

### skill / 命令行（本地生成正式交付）
- 【A·文献】Word + Excel + 说明 md + cdxml（4 项）
- 【B·专利】Word + cdxml（2 项），或用户指定时按文献 4 项格式
- 所有结构文件为 CDXML，Word 内嵌可编辑 OLE，图注链接零错位

## 六、复核产物信息（可复核性要求）

每条产物必须可回溯到原文：
- **证据位置**：PDF 页码 + 表格编号 + 实施例号 + 图号
- **原文摘录**：活性数值所在行的原文（含 `>10`/`/` 等标注）
- **处理轨迹**：判定为终产物的依据（出现在实施例产物段、非中间体）
- **待复核标记**：无法自动确定的项显式标注，不静默猜测

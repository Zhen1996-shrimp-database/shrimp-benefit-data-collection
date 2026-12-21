---
name: shrimp-benefit-data-collection
description: 对虾养殖效益评估数据收集（Shrimp Aquaculture Benefit Assessment Data Collection）技能。用于对虾养殖产业数据库的检索、联网采集、效益预测模型指标计算与表格整理，并可将整理好的表格同步到数据平台。当用户需要查询/收集凡纳滨对虾养殖数据（经济、生态、社会评估三类表格），按预测模型的指标公式链递归查找下级指标、计算 20 个效益参数，或联网检索某国家/地区（如厄瓜多尔）的公开文献统计来补充完善数据库、把整理好的表格更新到平台时使用。触发词：对虾养殖效益、对虾养殖数据、效益评估数据、指标检索、经济表格、生态表格、社会评估、公式下级指标、动态模型参数、poll_daily、co2_daily、subsidy_daily、养殖密度、溶解氧、成本构成、产污系数、联网采集、补充数据库、厄瓜多尔养虾数据、同步到平台、更新平台数据库。本地 Excel 与在线工作台始终只读，联网采集的产出写入工作区新文件，绝不覆盖数据源。
agent_created: true
---

# 对虾养殖效益评估数据收集（Shrimp Aquaculture Benefit Assessment Data Collection）

## 用途

在本技能自带的对虾养殖产业数据库中**只读检索**数据，服务于三类表格的数据收集与指标整理：

1. **经济表格**：成本、收益、利润、价格、工资等
2. **生态表格**：水质、排放、碳、生长、产污等
3. **社会评估表格**：就业工资、社会收入、性别平等

两大核心能力：
1. **本地检索**：当用户想找的模型指标（如 `poll_daily`、`co2_daily`、`subsidy_daily`）在库中没有现成列时，依据 `数据库数据收集sill建立.xlsx` 提供的公式链，把指标拆解为下级指标，逐一在数据表中定位数据源并整理出"收集清单"。
2. **联网采集**（补充完善数据库）：当库中缺少某国家/地区的数据时，联网检索公开文献与统计，按数据库字段结构整理成可直接导入的补充数据。工作流、已验证来源与字段映射见 `references/web_collection.md`。
   - 同时支持**模型参数表**（`数据库数据收集sill建立.xlsx`）：按公式链计算 20 个预测模型参数，在副本新增「案例<国家>」列 + 来源/置信度/计算说明列，另建计算说明 sheet。公式与计算规则见 `references/param_formulas.md`。

## 严格边界（必须遵守）

- **只读**：仅从 `assets/*.xlsx` 读取数据。不得写入、覆盖、另存或修改这些 Excel 文件。
- **不碰在线工作台**：用户的工作台 `https://zhen1996-shrimp-database.github.io/shrimp-aqua-workbench/database.html` 只用于参考，**禁止**任何修改、上传、部署或写操作。
- 本地检索通过 `scripts/retrieve.py` 完成，不要在对话里用 pandas/openpyxl 重写检索逻辑。
- **联网采集只写新文件**：采集到的补充数据写入工作区新 Excel，绝不覆盖 `assets/` 数据源；每条数据必须带来源与置信度，不编造数值。

## 数据源

| 文件 | 内容 |
|------|------|
| `assets/shrimp_database.xlsx` | 主数据库：13 张数据表（水质、生长、产污、经济、成本、环境、工厂化等） |
| `assets/indicator_formulas.xlsx` | 指标与公式表：模型参数 → 二级指标公式 → 三级指标公式 |

指标到数据表的映射、公式链定义在 `references/indicator_map.json`（供脚本读取）。

## 如何使用

环境：`/Users/mac/.workbuddy/binaries/python/versions/3.13.12/bin/python3`（需 openpyxl）。所有命令在技能根目录执行：

```bash
cd ~/.workbuddy/skills/shrimp-benefit-data-collection
PY=/Users/mac/.workbuddy/binaries/python/versions/3.13.12/bin/python3
```

### 工作流

1. **判断需求属于哪一类**：经济 / 生态 / 社会评估。不确定时用 `category all` 展示全景再问用户。
2. **先定位指标**：用 `which` 或 `param` 看指标定义、公式与案例取值。
3. **取实际数据**：用 `search` / `col` 从数据表拉取真实行值。
4. **缺数据时按公式递归**：用 `trace` 展开公式链，得到每个下级指标的数据源位置；对标注"暂无直接列"的下级（如女性占比、碳价），在结果中明确标记"需外部收集"。
5. **整理输出**：按"指标—公式—数据源—当前值—是否缺失"结构化呈现，缺失项单列为待收集清单。

### 命令速查

```bash
# 1. 列出所有数据表 / 表头
$PY scripts/retrieve.py tables
$PY scripts/retrieve.py list
$PY scripts/retrieve.py cols 水质参数数据

# 2. 全文检索关键词（可限定表、限制行数）
$PY scripts/retrieve.py search "溶解氧" --sheet 水质参数数据 --limit 10
$PY scripts/retrieve.py search "工厂化" --limit 20

# 3. 按列名取该列所有非空值
$PY scripts/retrieve.py col "终体重" --sheet 生长参数 --limit 30

# 4. 指标定位：出现在哪些表/列
$PY scripts/retrieve.py which poll_daily

# 5. 公式链递归追溯（核心）：拆下级指标并定位数据源
$PY scripts/retrieve.py trace poll_daily
$PY scripts/retrieve.py trace "社会收入"

# 6. 按类别查看指标与公式
$PY scripts/retrieve.py category economic   # 生态: ecological / 社会: social / 全部: all

# 7. 动态模型参数（12 个案例）
$PY scripts/retrieve.py params
$PY scripts/retrieve.py params --case 案例PMC
$PY scripts/retrieve.py param "碳汇价值"
```

### 三类 ↔ 数据表对照

- **经济 economic**：经济效益分析、成本构成明细、环境成本及效率、东营工厂化数据库、调研与养殖试验数据、动态模型参数
- **生态 ecological**：水质参数数据、生长参数、产污与污染当量、环境影响、生物絮团养殖、水质参数与生长参数对应数据、动态模型参数
- **社会 social**：成本构成明细（工资项）、东营工厂化数据库、调研与养殖试验数据、动态模型参数

### 输出规范

- 数值保留数据源原始精度与单位；— 表示原库缺失。
- 公式链用树状结构展示，末端标注数据源 `表.列`；无数据源的下级标注「需外部收集」。
- 明确区分「库中已有真实数据」与「仅模型案例取值（动态模型参数表）」。
- 回答末尾给出简短结论：哪些指标准备就绪、哪些待收集。

## 联网采集命令（补充数据库）

当用户要求「联网采集 / 补充某国数据 / 找公开文献完善数据库」时：

1. 先读 `references/web_collection.md`（工作流、已验证来源、字段映射、置信度分级）。
2. 用联网搜索按"英文 + 当地语言"检索目标国的公开文献/统计（检索词模板见该文件）。
3. 抓取原文明确数值，按 `references/data_dictionary.md` 的字段结构映射，生成工作区新 Excel（多 sheet，字段对齐目标表，附来源/年份/文献/置信度列）。
4. 产出后提示用户"人工核验后导入"，不自动合并进数据源。

## 基于两份模板表格追加新批次（核心交付方式）

用户有两份**已补充厄瓜多尔数据**的表格作为固定模板，采集到新数据（新国家/新批次）时，
**必须在这些表格基础上追加**，而不是从零生成新表：

- 模板 A（主数据库）：`~/Desktop/对虾养殖产业数据库_含厄瓜多尔补充.xlsx`
- 模板 B（指标公式表）：`~/Desktop/数据库数据收集sill建立_含厄瓜多尔.xlsx`

保持与现有补充列**完全相同的结构**：
- 主数据库：补充行走原表列 + 末尾「添加时间」列 + 整行批次色高亮
- 指标公式表：新增一组案例列 `案例<批次> / <批次>数据来源 / 置信度 / 计算说明 / 添加时间`，另建「<批次>参数计算说明」sheet

工作流：
1. 联网采集/计算得到新批次数据，整理成 `--data` JSON（格式见脚本头部注释与 `references/append_template_guide.md`）。
2. 运行追加脚本（**不覆盖模板**，输出到工作区新文件）：
   ```bash
   $PY scripts/append_to_templates.py --data new_batch.json --batch <批次名> \
       --db-template ~/Desktop/对虾养殖产业数据库_含厄瓜多尔补充.xlsx \
       --param-template ~/Desktop/数据库数据收集sill建立_含厄瓜多尔.xlsx \
       --out-dir <工作区目录>
   ```
3. 脚本自动：按批次分配不同颜色（浅绿→浅蓝→浅紫→浅橙循环）、写入「添加时间」、缺失值标红。
4. 产出两份新 Excel，用户可按颜色筛选、修改、删除，确认后再用平台同步能力入库。

**关键**：模板只读；每次追加都基于用户当前指定的两份表格（路径可覆盖），保证延续其补充列结构与颜色体系。

## 连接数据平台：整理表格 → 同步到线上数据库

当用户说「把整理好的表格更新到平台 / 同步到数据库 / 同步到工作台」时，这是本 skill 的**平台同步**能力：

1. 确认用户已人工整理好表格（增删行、改值、确认），拿到 Excel 路径。
2. 先 dry-run 预览：
   ```bash
   $PY scripts/sync_to_platform.py --excel <整理好的.xlsx> --dry-run
   ```
3. 确认表与行数无误后推送（token 从环境变量 `SHRIMP_GITHUB_TOKEN` 或本地文件读取）：
   ```bash
   $PY scripts/sync_to_platform.py --excel <整理好的.xlsx> --publish \
       --repo Zhen1996-shrimp-database/shrimp-aqua-workbench --branch main
   ```
4. 脚本按表名匹配线上 `database.html` 的 `allSheets`，按列对齐追加行，新增/更新「添加时间」列，推送后 GitHub Pages 自动更新。
5. 报告本轮同步了哪些表、各多少行、添加时间、推送状态。

**安全与边界**：
- Token 绝不写进仓库/网页；只从环境变量或 `~/.workbuddy/secrets/shrimp-workbench-github.token` 读取。
- 同步前必须 dry-run；用户整理后的表格才同步，不自动把采集候选直接入库。
- 与「每周三自动检索」流程互不干扰：本能力是手动触发、用户整理后才执行。

## 安装 / Token 配置

见仓库 `README.md`。简要：克隆到 `~/.workbuddy/skills/shrimp-benefit-data-collection`；token 用环境变量或本地 secrets 文件配置。

## 参考文件

- `references/indicator_map.json`：指标别名、公式、下级指标、数据源映射（脚本依赖，勿随意改结构）。
- `references/data_dictionary.md`：13 张数据表的字段说明与三类归属，供人工查阅。
- `references/web_collection.md`：联网采集工作流、已验证来源清单、文献→字段映射、置信度规则。
- `references/param_formulas.md`：模型参数表20个参数的公式链、计算要点、置信度分级、已完成国家案例。
- `references/append_template_guide.md`：基于两份模板表格追加新批次的 JSON 格式、颜色方案、字段对照。

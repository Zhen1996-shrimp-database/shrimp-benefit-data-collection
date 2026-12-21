# shrimp-benefit-data-collection（对虾养殖效益评估数据收集）

对虾养殖产业数据库专用的 WorkBuddy Skill：**检索 + 联网采集 + 整理表格 + 同步到数据平台**。

一个 skill 打通三件事：
1. **检索**本地对虾养殖数据库（13 张表）
2. **联网采集**公开文献/统计，按公式链补全缺失指标，生成可导入表格
3. **同步**你整理好的表格到线上数据平台（GitHub Pages 工作台）

## 功能

| 能力 | 脚本 | 说明 |
|---|---|---|
| 本地检索 | `scripts/retrieve.py` | 13 张表全文检索、按列取值、指标定位、公式链追溯、分类查看 |
| 联网采集 | SKILL.md 工作流 | OpenAlex/SciELO/官方统计检索，按数据库字段结构生成候选表格 |
| 模型参数计算 | `references/param_formulas.md` | 按 20 个参数的公式链，用采集数据推算，新增「案例<国家>」列 |
| **基于模板追加** | `scripts/append_to_templates.py` | **在你两份已补充表格基础上追加新批次**，保持相同补充列结构，标注「添加时间」、不同批次不同颜色，方便筛选/修改/删除 |
| 平台同步 | `scripts/sync_to_platform.py` | 读取你整理好的 Excel，按表结构并入线上 `database.html`，标注「添加时间」并推送 |

## 安装到 WorkBuddy Agent

本 skill 有独立公开仓库：
https://github.com/Zhen1996-shrimp-database/shrimp-benefit-data-collection

### 方式一：直接安装（推荐）

在 WorkBuddy 对话里说：

```
安装 skill：从 https://github.com/Zhen1996-shrimp-database/shrimp-benefit-data-collection 安装
```

### 方式二：手动克隆

```bash
# 用户级（所有项目可用，推荐）
git clone --depth 1 https://github.com/Zhen1996-shrimp-database/shrimp-benefit-data-collection.git ~/.workbuddy/skills/shrimp-benefit-data-collection
```

### 方式三：用 GitHub API 下载（git 协议不通时）

```bash
# 见本仓库 README.md，或用 WorkBuddy 的"下载 skill"功能
```

安装后重启 WorkBuddy，skill 即可通过描述自动触发（说"检索对虾养殖数据""补充某国数据""把表格更新到平台"等）。

## 配置（连接数据平台）

平台同步需要 GitHub Token。**Token 绝不写进本仓库**，只从以下两处读取（按优先级）：

1. 环境变量 `SHRIMP_GITHUB_TOKEN`
2. 本地文件 `~/.workbuddy/secrets/shrimp-workbench-github.token`（内容就是 token 字符串）

```bash
# 方式 1：环境变量（临时）
export SHRIMP_GITHUB_TOKEN=ghp_xxxxxxxxxxxx

# 方式 2：本地文件（持久，推荐）
mkdir -p ~/.workbuddy/secrets
echo -n 'ghp_xxxxxxxxxxxx' > ~/.workbuddy/secrets/shrimp-workbench-github.token
chmod 600 ~/.workbuddy/secrets/shrimp-workbench-github.token
```

Token 需要仓库写权限（`repo` scope），用于推送 `database.html`。

## 使用工作流

### 1. 检索 / 采集

```
你：帮我检索工厂化养殖的水质数据
你：给指标公式表补厄瓜多尔数据
你：联网采集某国对虾养殖的经济/生态/社会数据
```

### 2. 基于模板表格追加（推荐）

数据会**在你两份已补充表格基础上追加**，保持相同列结构、标注添加时间、不同批次不同颜色：

```
你：联网采集巴西对虾养殖数据，补充到我的两份表格里
```

agent 整理成 JSON 后运行：

```bash
python3 scripts/append_to_templates.py --data batch.json --batch 巴西 \
  --out-dir ~/WorkBuddy/output
```

产出两份新文件（模板不动）：
- `对虾养殖产业数据库_含巴西补充.xlsx` — 新行追加到各表，整行批次色高亮，末尾「添加时间」列
- `数据库数据收集sill建立_含巴西.xlsx` — 新案例列组 + 计算说明 sheet

详见 `references/append_template_guide.md`。

### 3. 整理与同步

agent 生成的表格（Excel）由你人工核对、增删、修改（可按颜色筛选批次），确认无误后同步到平台。

### 4. 同步到平台

```
你：把整理好的表格 /path/to/整理好的.xlsx 更新到平台数据库
```

agent 调用：

```bash
python3 scripts/sync_to_platform.py --excel /path/to/整理好的.xlsx --dry-run
python3 scripts/sync_to_platform.py --excel /path/to/整理好的.xlsx --publish \
  --repo Zhen1996-shrimp-database/shrimp-aqua-workbench --branch main
```

同步逻辑：按表名匹配 `database.html` 的 `allSheets`，按列对齐追加行，新增/更新「添加时间」列，推送后 GitHub Pages 自动更新。

> 与「每周三自动检索」互不干扰：本 skill 的同步是**手动触发、你整理后才执行**；每周三的自动流程按原样运行。

## 依赖

- Python 3.9+
- `openpyxl`（`pip install openpyxl`）

## 目录结构

```
shrimp-benefit-data-collection/
├── SKILL.md                       # skill 主指令（含触发条件、工作流）
├── README.md                      # 本文件
├── LICENSE                        # MIT
├── assets/
│   ├── shrimp_database.xlsx       # 主数据库（13 表）
│   └── indicator_formulas.xlsx    # 指标公式表
├── references/
│   ├── data_dictionary.md         # 数据表字段字典
│   ├── indicator_map.json         # 指标别名/公式/下级映射
│   ├── param_formulas.md          # 20 个模型参数公式链
│   └── web_collection.md          # 联网采集工作流与来源
└── scripts/
    ├── retrieve.py                # 本地检索（10 个子命令）
    └── sync_to_platform.py        # 整理表格 → 平台同步
```

## 安全说明

- 本地 `assets/*.xlsx` 与在线工作台始终只读，除非你显式调用同步命令。
- Token 只从环境变量/本地文件读取，不会写进仓库或网页前端。
- 同步前建议先 `--dry-run`，确认表与行数无误再 `--publish`。

## License

MIT

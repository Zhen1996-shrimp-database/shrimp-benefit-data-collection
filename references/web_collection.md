# 联网采集模块（Web Collection）

本模块用于**为数据库补充新数据**：当用户所在数据库缺少某国家/地区的数据时，联网检索公开文献与统计，按数据库字段结构整理成可直接导入的补充数据。

## 严格边界

- **只读本地库**：本地 `assets/*.xlsx` 与在线工作台始终只读；联网采集的产出写入工作区新文件，**绝不覆盖**数据源。
- **不编造**：只录入原文/报告明确给出的数值。原文未报告的字段留空并标注「未报告」，禁止用经验值填充。
- **来源可追溯**：每一条采集数据必须带来源（作者、年份、标题、DOI/URL）与置信度。
- **单位先换算再入库**：换算关系写进备注，保留原始数值。

## 采集工作流

1. **明确目标**：国家/地区 + 养殖模式 + 需要的下级指标（先用 `retrieve.py trace <指标>` 得到下级指标清单）。
2. **检索公开来源**（按优先级）：
   - 同行评议论文：SciELO（scielo.org / scielo.org.bo）、ScienceDirect、FAO AGRIS、DOI 期刊页
   - 本地高校机构库：ESPOL (dspace.espol.edu.ec)、Universidad Técnica de Machala / Manabí
   - 行业/官方统计：国家水产商会（如厄瓜多尔 CNA）、FAO 渔业统计、IFC/世界银行项目披露、Sustainable Shrimp Partnership
   - 检索语言：**英文 + 当地语言（西语）** 都要搜，本地研究常只用西语发表
3. **抓取原文数值**：用网页抓取提取表格/摘要里的明确数值；PDF 抓取失败就换 AGRIS/期刊页摘要或 HTML 版本。
4. **字段映射**：把文献数值映射到数据库表字段（见下）。一个文献行通常同时贡献水质表 + 生长表 + 经济表多行。
5. **来源与置信度标注**：每条数据附 `数据来源`、`年份`、`文献`、`置信度`。
6. **输出**：生成独立 Excel（多 sheet，字段顺序与目标表一致），顶部注明"补充数据，待人工核验后导入"。

## 模型参数表采集（数据库数据收集sill建立.xlsx）

除原始数据表外，用户还有一张**模型参数表**（`数据库数据收集sill建立.xlsx`，Sheet1 第36行起），
结构为「参数(单位) | 二级指标及公式 | 三级指标及公式 | 12个案例列」。它服务于经济/生态/社会效益预测模型。

当用户要求"给指标公式表补某国数据"时，按 `references/param_formulas.md` 的公式链计算 20 个参数：
- **直接采集**：n0(养殖密度)、DO、温度、终体重、养殖天数、蛋白比例(0.25)、蛋白价格(20) 等，文献有原始值就填。
- **按公式推算**：z=0.017−0.0030×DO；生长率 r=1.067−0.0031×T；poll_daily=(氨氮+硝氮+亚硝氮+COD+TSS)×池深÷天数；cost=总成本÷天数÷面积。
- **跨源推算要标低置信度**：例如成本来自行业统计、产量来自某篇论文，二者相乘所得参数必须标「低」并在说明写清来源。
- **文献没有的绝不编造**：CO₂排放、建造期CO₂、碳汇价值、员工工资、女性占比若文献未报告，填「未获取」并写明原因。
- **输出**：在原表副本新增「案例<国家>」列 + 来源/置信度/计算说明列，另建「<国家>参数计算说明」sheet 记录每个参数的公式与来源。

## 文献数值 → 数据库字段映射

| 数据库表 | 文献中对应字段 | 备注 |
|---|---|---|
| 水质参数数据 | 水温(°C)、盐度、溶解氧(mg/L)、pH、氨氮/铵(mg/L)、硝氮(mg/L)、亚硝氮(mg/L)、COD、总氮、总悬浮物、放养密度 | 文献写"铵 N-NH4"→氨氮；"硝酸盐 N-NO3"→硝氮；"亚硝酸盐 N-NO2"→亚硝氮 |
| 生长参数 | 初体重(g)、终体重(g)、存活率(%)、特定增长率(%/day)、饵料系数FCR、产量(kg/m³) | 周增重(g/week)需注明非SGR；产量单位 kg/ha 与 kg/m³ 分开记录 |
| 经济效益分析 | 总成本、总收入、净利润、成本利润率、盈亏平衡价格、实际产量 | 注意币种与单位面积（元/亩 vs USD/ha） |
| 成本构成明细 | 成本项目、每亩投入、每千克投入、占总成本比例 | 文献按项列出成本时逐项录入 |
| 产污与污染当量 | 指标/污染物、数值、单位 | 排放系数类数据 |
| 动态模型参数 | 12 案例列 | 仅当文献能算出 poll_daily/co2_daily 等模型参数时填入 |

## 置信度分级

- **高**：同行评议论文正文表格中的明确数值（含 DOI）
- **中**：论文摘要中的明确数值、官方/行业统计报告
- **低**：新闻媒体转述、二手数据（需标注，建议人工复核后再入库）

## 已验证的来源清单（厄瓜多尔案例，2026-12 实测可用）

1. **SciELO 玻利维亚** `scielo.org.bo/scielo.php?pid=S2311-25812023000200074` — 厄瓜多尔南部低盐度养殖水质+生长全表数据（Colón Velásquez López et al. 2023, JSAAS 10(2), DOI 10.36610/j.jsaas.2023.100200074）。**HTML 全文可抓，数据极完整**。
2. **AquaTechnica / UTM** `revistas.utm.edu.ec/index.php/aquatechnica/article/view/5870` — 厄瓜多尔三阶段养殖温度/DO季节变化（Narvaez Vega et al. 2024, DOI 10.33936/at.v6i1.5870）。
3. **Reincisol** `reincisol.com/ojs/index.php/reincisol/article/view/635` — Puerto El Morro 育肥池，110天周期（Freire & Crespo 2025, DOI 10.59282/reincisol.V4(7)1620-1639）。摘要可用。
4. **ScienceDirect** — Lee, Sweeney & Richards 1986（Aquacultural Engineering 5:147-160）与 Wright 1987（Aquaculture 61:23）：厄瓜多尔 Penaeus vannamei 不同放养密度试验。**摘要有密度/周增重/成活率/产量，正文水质数值需全文权限**。
5. **行业统计**（置信度中-低）：CNA 厄瓜多尔国家水产养殖协会（22.5万公顷、2023出口近120万吨）；黄海水产研究所/SeafoodMedia 转述（平均产量4.5 t/ha/yr、密度8→15尾/m²、生长率1.1→2.5 g/week）；VnExpress 转述（厄瓜多尔养殖成本 2.3-2.4 USD/kg、成功率>90%、密度30-50尾/m²）；中工网/P+G（2023上半年虾价跌0.98 USD/lb、成本升0.28 USD/lb、3万就业岗位）。
6. **IFC 披露** `disclosures.ifc.org` Omarsa Farm — 瓜亚基尔湾养殖面积、加工厂产能等（置信度中）。

## 检索词模板（厄瓜多尔）

```
英文: Ecuador Litopenaeus vannamei water quality temperature dissolved oxygen ammonia pond
英文: Ecuador shrimp aquaculture growth survival FCR stocking density yield
英文: Ecuador shrimp farming economics cost per kg employment wages
西语: Ecuador camarón Litopenaeus vannamei calidad agua temperatura oxígeno disuelto supervivencia densidad
西语: Ecuador camarón cultivo costos producción rentabilidad dólares hectárea
站点: site:scielo.org.ec / site:dspace.espol.edu.ec / site:revistas.utm.edu.ec
```

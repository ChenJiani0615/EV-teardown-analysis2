# 工作簿规范（7 表，v1x）

文件命名：`<产品>_ShouldCost_Analysis.xlsx`　工作表名固定为下列 7 个（公式按表名引用，勿改名称）。

| # | 名称 | 作用 |
|---|---|---|
| 1 | `1-Assumptions` | **唯一参数源**：口径声明、年份、币种、产量、材料单价、VA 比例 k、隐含件比例 s |
| 2 | `2-BOM` | 逐件定价（MAT）：数量、单价、区间、价格方法、计入判定 |
| 3 | `3-ProcessCost` | VA 合计、可得分块、方法层级 |
| 4 | `4-Summary` | 第一行结论句、口径块、MAT/VA、功能域透视、方法占比、对账、待取证清单、`PPT_EXPORT` |
| 5 | `5-Opportunities` | 毛/Effort/净分列、MAT/VA/Tooling 归属、防重复计数组、HG |
| 6 | `6-Sensitivity` | 单因子三档、待取证排序 |
| 7 | `7-Evidence` | 数据缺口、待核实事项、版本说明、M5 清单 |

> 本规范随 `SKILL.md` 的 Should-Cost 节同步。列名与列序是公式引用锚点，**以 `tools/build_should_cost_workbook_v1x.py` 的 `BOM_SPEC` / `PROC_SPEC` 为唯一真源**，本文件不重复列全表。

## 0. 全局约束

- **参数唯一源**：所有费率、比例、k、s、阈值只出现在 `1-Assumptions`，其他表一律引用单元格，不写死数字。
- 空值必须为空字符串 `""`，**不得写成 0**：`IF(ISBLANK(x),"",...)`。无价件写成 0 会把"缺价"伪装成"零成本"。
- 每个透视/汇总块**必须配一行闭合差公式**（分项之和 − 合计），值域恒为 0。
- 说明性文案里的数字**必须来自生成器变量**，不得手写（手写数字会与公式脱节）。

## 1-Assumptions

列：`参数ID | 参数 | 值 | 单位 | 状态 | 来源/说明 | 备注`

至少包含：

| 组 | 参数 |
|---|---|
| 口径声明 | 报告日期 · 价格基期 · 目标年份 · 情景 · 币种 · 来源版本；价格年份混合时逐件披露 |
| 材料单价 | 各材料单价及其来源与日期 |
| 工序费率 | 当前实际使用的设备/工位费率 |
| VA | VA 比例 k（Low/Base/High）与其方法层级（L0/L1/L2/L2x） |
| 隐含件 | 各类隐含件比例 s（Low/High），仅用于定尺寸 |
| 阈值 | M5 占比分档阈值（15% / 40%，**经验设定待校准**）、`RANGE_MAX_RATIO`（1.5）、`[宽>10×]` 阈值（10） |
| 未建模输入 | 年产量、工装寿命、采购阶梯、SG&A 等不作为有效参数展示；取得数据并接入公式后再加入 |
| 派生量（回填公式） | `L_NON_HIDDEN`（实物行金额合计，排除预留）· `L_TOTAL_KG`（**仅 Row Type=汇总件** 的净重×数量）· `L_UNPRICED_KG`（其中 `Price Method="未定价"` 的净重，同样仅汇总件）。三者共用同一`SUMIFS`前缀，仅多一个条件；质量口径必须与重量闭合校核同源。**质量覆盖是物理层级口径，独立于成本计入口径**——参考件不进质量分母，与是否计入金额无关 |

## 2-BOM（逐件定价表）

数据自第 5 行起，冻结 `D5`。

| 组 | 列 |
|---|---|
| 层级与归属 | `Level` · `Row Type` · `Function` · `Category` · `Make/Buy`（**默认 Buy**）· `Cost Bucket` |
| 件与数量 | `Part No` · `Name / Model` · `Qty per Unit` · `Quantity Basis` · `Quantity Evidence` |
| **价格** | `Unit Price (= Base)` · `Price Low` · `Price High` · `Price Method`（**M1–M5 或 `未定价`**）· `Unit Price Basis` · `Price Evidence` · `Fit Check` · `Price Date` · `Purchase Qty` · `Delivery Term` · `Tooling In Price` |
| **计入判定** | `Counted In Total`（Y/N）· `Counted Amount` · `Counted Note` |

- `Row Type` 的**实际取值只有三种**：`汇总件`（实物件行）· `参考件`（父件已计入时的子件行）· `预留`（隐含件预留行）。用 `Level` 路径表达层级，不用 `Depth`。`展开项` 不在当前实现里，见下方重量闭合条目。
- **父子三口径（P0-4，不得混用）**：①**应计入**（`should_count`，业务选定的采购/成本边界，父口径下=汇总件）；②**有有效价格**（`priced`，L/B/H 齐全且非未定价）；③**当前有金额贡献**（`counted` = 应计入且有价）。**缺价不得把件从应计入分母里移走**——未定价件仍是应计入件，只是暂无金额贡献。完整性分母用①，覆盖率分母用①，金额合计用③；参考件缺价单独披露（不阻断 PPC 完整性），父缺价子有价也不自动展开并认定完整（D5：不自动切换计入口径）。
- `Cost Bucket` 的**实际取值只有四种**：`MAT-零部件` · `MAT-自制并入`（M2 自制件）· `MAT-Chem`（Chem 类预留行）· `预留`。`MAT-Scrap` 与 `MAT-外协` 当前无任何代码路径产出——外协工序的金额落在 `3-ProcessCost` 的工序行，不单开 MAT 桶。
- `Unit Price` 是本行**采用的单价**（= Base）；`Price Low` / `Price High` 是**区间**，任何情况下都要保留，不因取了 Base 而丢弃。
- **Base 从区间推导，不手填**：`High/Low ≤ 1.5×` 取算术均值；`> 1.5×` 取**几何均值**并标 `区间暂估`；`> 10×` 另标 `[宽>10×]`。宽区间**取下限不是"保守"，而是单向偏置**——会让你在所有对标里系统性低估对方成本。只有 High 时回落 High，不得返回空。
- `Counted Amount = IF(Counted In Total="Y", Unit Price × Qty per Unit, "")`。**所有汇总只对 `Counted Amount` 求和**。
- 父件按总成价计入时，子件仍显示参考估价、`Counted In Total = N`、`Counted Note = 已含在 <父行>`。子件之和与父件价不一致时**只列差额，不调平**。
- 同一件**不得**同时按总成价与展开成本计入。
- **重量闭合与价格闭合分别检查，不得互相替代**：逐行相加 ≠ 物理质量（拆解表里父件行的从属重量字段常与子件行是同一批件，逐行相加会重复计重）。去重口径要先做一次核算再谈公差。**当前实现**：v1x 的 `Row Type` 只有 `汇总件` / `参考件` / `预留` 三种——`参考件` 指"父件已计入、本行只展示参考单价且 `Counted In Total = N`"的子件，**不是**零金额去重参考行；重复计重的去重结果目前只能写在 `Counted Note` / 分析正文里，**没有**专门的零金额行承载。要做成"单列一行零金额参考行（单价恒 0、不参与任何小计）"必须先改生成器的 `Row Type` 枚举与汇总公式。采购价与模型值可以不等，但差异必须写明；**质量闭合结果只可能是 `REVIEW`，永远不能当价格验证通过**。
- 预留行：`Counted In Total = Y` 但 `Unit Price` 由 Step 3 的 `Reserve_c` 公式给出；**不计入"已出价行数"**。
- 实物行**尽可能**有 Low/Base/High 正数：无可比报价时用明确标注的 **M5 同族代理价**，`Unit Price Basis` 写清代理来源与补证要求。预留行可为 0 。
- **无同类价格族 = `未定价`（不是 M5，也不是 0）**：当件名与材料种都识别不出所属价格族、或该族只有 `CNY/set` 整套口径而清单未给套装边界、或族的计价基数（净重/长宽）缺输入时，该行必须：
  - `Price Method = 未定价`；`Unit Price` / `Price Low` / `Price High` **均留空**（不得填 0，0 会静默拉低合计）；`Counted In Total = N`；`Counted Note = 未定价：不计入合计，列入待取证清单`；`Fit Check = Unknown（无同类价格族）`；`Unit Price Basis` 以 `[Unknown]` 开头、列清每个被排除的族以及"补什么"。
  - **不得**借出其他类别/其他族的件价充当代理；旧版的“全目录件价中位数”（`跨类别代理` / `电类别代理`）已从代码中删除，不得再写进任何文档或输出。
  - 全部件都出价是**交付目标**：Agent 按 SKILL.md 的自主估价工作流（P0-1）把缺价件补成带推导的 M5 后重跑，目标覆盖率 100%；确实无合理依据的件留在 `未定价` 并披露，此时只能交阶段性结果。有未定价件时，`4-Summary` 的「成本覆盖缺口」块必须给出未定价件数（应计入口径）、按件数占比、未定价质量与按质量计的覆盖率，并把 PPC 口径写成「不完整 PPC」。
- **计价单位纯度**：单件不得套用整套价。`Basis Unit = CNY/set` 或 `Quantity Basis = per set` 的行不参与单件匹配（`catalog_v1x.match_price` 硬拦）；`CNY/kg` / `CNY/m2` 行必须乘净重 / 面积换算，并在 `Fit Check` 补上 `·按净重换算` / `·按面积换算`；`Anchor Kind = envelope` 追加 `·工程包络`。
- **`Fit Check` 必须能区分这一行的价"是谁给的"**，这是唯一可见位置。实际取值：
  `取证` / `取证·未归一` / `子档命中` / `父档命中` / `父档回退（属性缺失）` /
  `质量轴（主材族兜底）` / `材料` / `—`（预留行）/
  `类别代理，规格未核验` / `类别代理（按净重换算），规格未核验` /
  `规划暂估（证据分级）` /
  `Unknown（无同类价格族）`。
  前两组是 M5 同族兜底档，可信度最低，`Unit Price Basis` 必须写清代理来源与补证要求；`类别代理` 只允许在**同一价格族内**使用。
  `规划暂估（证据分级）` 是 `--prices` 输入带 `Price Type=Parametric Estimate`/`Unsupported Assumption` 或 `Price Class=D/E` 时的取值：价来自带推导的工程估价输入而非目录，`Unit Price Basis` 以 `[规划暂估，非采购报价]` 开头，**不冒充 M1**；显式 `Price Base (CNY)` 保留不被 `pick_base` 覆盖。
  `Unknown（无同类价格族）` 是终态：表示没有任何同族依据，价格必定为空（见上条）。
  换算后缀（`·按净重换算` / `·按面积换算` / `·工程包络`）可拼在上述任一值的后面。
- **属性先于价格**：目录行的 `Required Attribute` 必须由属性表的附加列喂入匹配。
  属性**未知时判"不匹配"**，不得当默认符合；退到父档时 `Unit Price Basis` 必须以 `[假设]` 开头并写明缺哪个属性。
- **`[假设]` 是强制前缀**，凡"看不出来的属性取了默认值"（PCB 层数/铜厚、螺纹规格、密封等级…）或质量轴兜底推断，都必须在 `Unit Price Basis` 最前面标出，不得与实测属性混写。
- 取证价缺采购数量 / 阶梯价时，`Unit Price Basis` 必须标"**未完成产量归一**"，不得默认它就是成交价。
- **EE 类别件不影子计价**：`Material Group` 为 EE 类别（EE Components/PCB/Connector/Wire Harness/Sensor…）的件，即使有材料分层也不走 M2；无匹配目录时用 M5 **同族**按件代理并标明低可信；同族也没有时标 `未定价`，**不按原料 kg 定价，也不借别的类别**。
- 清单同时出现父件价与其子件明细时，生成器默认仅计父件、子件展示参考价，并在表尾点名；改为展开计价时须手动切换计入层级。

## 3-ProcessCost（VA）

列：`VA 项 | 分块 | 金额 Low | 金额 Base | 金额 High | 方法层级 | Site | 依据 | 来源` 

- `VA 项` 至少覆盖 PDC（SMT / Soldering / Coating / FA+Testing）、PDOH `[待确认]`、PAC、MOH（LOG / 采购 / PUR tooling / Duty-Freight）。
- **VA 合计必须给 Low/Base/High 并标方法层级**（L0 自下而上 / L1 RB 基准乘因子 / L2 同类样本 `VA = MAT × k` / L2x 跨类）。
- **分块（PDC / PDOH+PAC / MOH）只在有比例依据时给**；只有合并值时不强拆。
- `Site` ∈ {in-house, outsource}；外协 OSAT 计入 **MAT**，不重复进 VA。
- 外协工序计价：`Step Cost = 外协单价 × 基数 ÷ 良率`；**外购件过手不加 OH / SG&A / 利润**（那是供应商侧已含的东西，叠加即重复计价）。**当前实现**：v1x 对外购件只写交付价、不建工序行，因此过手部分既不加 OH/SG&A/利润、也不除良率；SG&A 与利润属对外报价桥接，不在 `PPC` 内。
- **我方增值的构成（当前实现）**：`VA = L0 工序成本（人工 + 耗材）+ 未建工序部分 MAT × k + MOH 拆分`。**设备折旧与工装摊销当前未单列**——见 `1-Assumptions` 的同名注记；取得投资、寿命与产量后需单独建模，并核对件价 / 机时费是否已含。EOL 测试与工艺材料（胶 / 焊料 / 清洗）只有在工序行里被显式建模时才计入，**不得假定它们已自动覆盖**。
- **MOH 已在 VA 内**：MOH/MAT 只用于 VA 内部拆分，**不得在 VA 之上再叠一层 MOH**。
- 设备折旧与工装摊销各只计**一次**：`投资 ÷ 年限 ÷ 产量`；件价 / 机时费 / MOH 已含的不再添加。**当前状态：两项均未接入公式**——工装由 `2-BOM` 的 `Tooling In Price` 承载是否含在件价里，折旧连列都没有。要加必须同时改生成器与 `1-Assumptions` 注记，不能只在文档里宣布。

## 4-Summary

**第一行必须是结论句**（逐字模板，实现在 `4-Summary!A1` 公式）：

```
> 清单 X 个实物行,已出价 Y,待补 Z(按质量覆盖 __%);不完整 PPC ./完整 PPC ./ _____ 元/台(区间 ___-___),其中 M5 与预留占 ___%。
```

- `Z > 0` 时结论句**必须**带“不完整 PPC”与按质量的覆盖率；`Z = 0` 时才能写“完整 PPC”。
- 仅当 Z = 0 时才允许显示“逐件已出价”，且**必须同时显示 M5 占比**。“已出价”不等于“可靠”。

块顺序：

1. **口径块**：报告日期 / 价格基期 / 目标年份 · 情景 · 币种 · 来源版本 · 边界归一开关。
2. **MAT / VA / PPC**：`PPC = MAT + VA`。
3. **两个 MAT 口径各带区间**：
   - **已锚定 MAT** = M1–M4 行合计（Low 相加、High 相加）
   - **全口径 MAT** = 已锚定 + M5 + 预留
   - **PPC 标题数用全口径**，同时把已锚定值并列写出。
   - 合计区间声明"假设所有件同向偏离，偏保守"。
4. **功能域透视**：Function × Category 聚合 MAT / VA / Direct / Share%。功能域之和 = MAT；明细之和 = 小计。
   - 边界规则（唯一权威定义，实现在 `tools/domain_classify.py`）：**冷却板与 TIM 归 `Box` 不归功率级**（热管理是结构件成本，不是器件成本）；**E-Parts 独立于 PCB**（电子件是降本主战场，混进 PCB 会被大数淹没）；`Box` 是结构/集成兜底域。
   - 无规则命中的件归 `E-Parts` 且必须标记为"分类待确认"（`is_fallback_category`），不得静默并入其它域。
5. **成本覆盖缺口**（固定块标题“成本覆盖缺口（无同类价格族 = 不出价）”，8 行）：未定价件数（应计入）/ 未定价占比（按应计入件数）/ 未定价质量（kg/台）/ 质量覆盖（物理层级，非成本口径）/ 全实物行覆盖（含参考件）/ 参考件缺价数 / 其中 Fit=Unknown 行数 / **PPC 口径**（`完整 PPC` 或 `不完整 PPC（… 缺价 n 件未计入，按质量覆盖 x%）`）。质量分母来自 `1-Assumptions` 的 `L_TOTAL_KG` / `L_UNPRICED_KG`（**仅 Row Type=汇总件** 的 `SUMIFS`，物理层级去重，独立于成本计入口径）；件数分母用应计入件数（汇总件），参考件缺价单独披露、不阻断 PPC 完整性。
6. **方法占比分行披露**（**不得合并成一个数**）：M1+M2 / M3 / M4 / M5 / 预留。非锚定占比 = (M5 + 预留) ÷ 全口径 MAT。
7. **对账结果**：底层保留精度严格对账；取整差异单列（n 个取整明细误差上限 n×0.5，超过不得用舍入解释）。
8. **待取证清单**：按 `(High − Low) × Qty` 降序。
9. **`PPT_EXPORT` 固定块**（见下）。

### `PPT_EXPORT`

- 跟随结论等级与区间稳定性导出：等级 2 以下或相邻件 Low/High 区间重叠时，不导出确定的 Top-N 单件排序。
- VA 按可得粒度导出，**只有合并值时不强拆**。
- 必须带 `completeness`（`complete` / `partial`）、M5 占比、口径声明、价格基期与目标年份。
- `completeness` 只反映实物件是否全部有价；估算可靠性另由 M5/预留占比、证据等级和区间宽度表示。
- 缺价披露键（均为**公式**，不得在 Python 里算死）：`unpriced_n` / `unpriced_share` / `coverage_by_mass` / `no_family_n` / `ppc_label` / `full_row_coverage` / `ref_unpriced_n`，与 `4-Summary` 的成本覆盖缺口块同源。`full_row_coverage` = 全实物行覆盖（含参考件，分母排除预留）；`ref_unpriced_n` = 参考件缺价数（不阻断 PPC 完整性）。
- 除 `completeness` 外必须同时给出 `subtotal_label`：一个**已成品的标题字符串**（= `4-Summary` 的 `PPC 口径` 单元格），
  `complete` 时为 `全量估算（含暂估）`，`partial` 时为 `不完整小计（缺价 n 件未计入）`，
  由公式生成。禁止在幻灯片里手写这个标题，否则件数会与公式脱节。

## 5-Opportunities

列：`ID | 题目 | 现有方案 | 替代方案 | 工程依据 | 毛潜力 | Effort | 净潜力 | MAT Impact | VA Impact | Tooling Impact | 已在 DtC | 已在 RPP | Phase 增量 | 降本机制 | 防重复计数组 | HG | 证据可信度 | 风险 | 验证周期 | 状态 | 优先级`

- `净潜力 [CNY/pc] = 毛潜力 − Effort`，**仅当两者均为 CNY/pc**；单位不一致时不给净潜力。
- 工装（kCNY / mCNY）**另列，不折算进单件**；一次性投入另列，必要时另给摊销与回收期。
- `MAT Impact` 列只接受 `MAT` / `无` / 空；`VA Impact` 列只接受 `VA` / `无` / 空；`Tooling Impact` 列只接受 `Tooling` / `无` / 空。
- **同一成本项目只计一次**：一项设计变化可同时影响 MAT 与 VA，按成本项目分别计入；工时类节省须标注"是否形成实际节省"。
- 同 `防重复计数组` 的措施**不得重复计节省**；跨组叠加前先声明是否可叠加及依据。
- `HG`（0 想法 / 1 毛潜力 / 2 净潜力 / 3 时间表已排 / 4 已实施 / 5 节省已兑现）只记**实施成熟度**；证据可信度（Verified / Modeled / Hypothetical）**另记一列**。HG4/HG5 只由实施状态决定。

## 6-Sensitivity

列：`驱动因素 | 基准值 | Low | Base | High | 影响额(绝对值) | 影响占比 | 方向 | 说明 | 来源参数`

- 对已进入逐件模型的关键驱动做 Low/Base/High 与实际影响额：M2 材料价、VA 比例 k、M5 价格区间、隐含件预留；有数量暂估时另列“各 +1 件”的情景增量。年产量、PCB 层数、采购阶梯、SG&A 等未接入公式时列为待建模，不填虚构影响额。**禁止"总成本 ±10%"式假敏感性**。
- 敏感性结论里最有用的往往不是成本数字，而是**"哪个缺失数据最值得进一步调查"**——按 `(High − Low) × Qty` 排序的待取证清单即是这一结论的承载者，不要只交数字不交排序（该清单是交付必备项，见 SKILL.md 的 Should-Cost 节）。
- **影响额取绝对值**，另用 `方向` 列写清"因子↑→成本↑/↓"。取绝对值后**不得再用符号判断增减**。
- 敏感度表的"影响额"若同行方向不一致，必须取绝对值 + 单列方向说明，否则排序失效。
- 每一项必须能追到 `1-Assumptions` 里的参数；跨表引用**必须从源表的 `make_cols()` 取列字母**，不得假设列位置相同。

## 7-Evidence

列：`项 | 内容 | 来源/位置 | 状态 | 置信度 | 影响成本项 | 待确认问题 | 负责人`

- 来源写到可复核粒度：报告名 + 页码 / 照片文件名 + 拍摄面。
- 必须含：**M5 清单**及其声明"**不得用于定点谈判**"、**未定价清单**（`Price Method = 未定价` 的件及其缺什么证据）、数据缺口、待核实事项、版本说明。
- 证据状态：Verified / Estimated / Unknown，**竞品成本最高 Estimated**；计算状态 F（公式可复算）/ M（手输），**F 不代表已验证**。
- 待确认问题写"缺什么证据能回答"，不写"待补充"。

## 格式与颜色

| 状态 | 填充 | 用途 |
|---|---|---|
| Verified | 无填充 | 原始资料 |
| Calculated | 浅蓝 `DDEBF7` | 公式结果 |
| Estimated | 浅黄 `FFF2CC` | 工程假设 |
| Unknown | 浅红 `FCE4E4` | 缺失，留空 |

- 表头深蓝底白字；冻结首行；千分位；货币列 2 位小数，质量列 3 位。
- 单位写在列名里，不写在单元格值里。
- **文案以 `=` 开头时必须转全角 `＝`**，否则 Excel 判定为公式并拒开。

## 生成后必查

1. 无 `#REF!` / `#VALUE!` / `#DIV/0!`；无循环引用。
2. **出价覆盖率与未定价件已分开披露**：有价的实物行 Low/Base/High 均为正数且 M5 代理标明非报价；无同类价格族的行标 `未定价`、三价留空、不计入合计，并在 `4-Summary` 成本覆盖缺口块给出件数（应计入口径）/ 按件数占比 / 按质量覆盖率（物理层级）。**不得把不完整小计描述成完整 PPC**；Agent 已按自主估价工作流补价后覆盖率目标 100%，确实无依据的件留在 `未定价` 并只能交阶段性结果。
3. 父子件：子件有参考价且 `Counted In Total = N`，汇总未重复；子件之和与父件价的差额已单列。
4. `Counted Amount` 之和 = MAT 分桶之和 = 功能域透视合计（闭合差行恒为 0）。
5. 螺钉逐件估价（不是总量估）；预留行单列且**未计入已出价行数**。
6. M5 中 `High/Low > 10×` 的已先拆子档，拆不开的标 `[宽>10×]` 且进待取证清单前 5。
7. 前 10 大件为 M1–M4，或已标注并进待取证清单。
8. VA 有合计 Low/Base/High 与方法层级；L2 未叠加 MOH；无比例依据时未强拆分块。
9. 已锚定 / 全口径两个 MAT 与 PPC 均带区间；方法占比**分行**披露（M1+M2 / M3 / M4 / M5 / 预留）。
10. 工装只在 MOH 的 PUR tooling 计一次；件价含工装已扣减；设备折旧单次计入。
11. 套用价格点已注明来源型号与适用前提；**芯片价未跨型号套用**（TC375/TC377/TC387/TC389 各按各的价）。
12. `Typical` 只用了带 `Typical Source` 的值。目录里 `Typical` 若来自 `Calibrated` 行且其 `Basis Unit` 不是 `CNY/piece`（如 PCB 为 `CNY/m2`），**必须先按基数换算再当单价用**。
13. 降本毛 / Effort / 净分列；一次性投入另列；HG 与证据可信度分列。
14. 待确认缩写（PDOH、RPP、RBHP、EVOB、PMoC、PM5、HCi、PCi、HSP、CIPG、EAC、DCL）**原样保留**。
15. `4-Summary` 第一行结论句句式为 Step 6 逐字模板，且 Y/Z/M5 占比来自动态变量。
16. **产品无关性回归**：换一个总成跑同一份清单，功能域分类不变，只有 Function 前缀变。
17. 交付前用 Excel COM `CalculateFullRebuild` + 错误值扫描验收；openpyxl 能读 ≠ Excel 能开。
18. 公式长度逐条 < 8192 字符（超长会被 Excel 判定文件损坏）。

## Current executable contract (Phase 2)
Appended BOM fields Valid Interval, Physical Mass per Unit (kg), Mass Boundary retain historical column positions. Valid Interval is a live Excel predicate checking positive ordered numeric L/B/H and quantity; Summary, PPT_EXPORT and Evidence consume it. PPC completeness also requires ordered numeric nonnegative VA scenarios. Counted In Total is contribution, never the coverage denominator; Row Type retains the selected boundary. Reference rows are separately disclosed. Physical mass multiplies quantity; absent or unconfirmed parent containment makes mass coverage unknown. No mass threshold proves price accuracy.
The legacy unconditional evidence-input M1, direct by_key/token proxies and raw-material mass fallback are removed. Use=Fill, Species and Required Attribute are the sole catalog path; an unverified parent fallback is M5. Extreme missing prices stay blank and trigger Agent estimation, not zero or unrelated-family borrowing.

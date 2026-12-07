---
name: ev-teardown-benchmark
description: "从汽车电子总成拆解照片、零件清单和工程资料做数据核查、机械/材料/成本构成/总装工艺四表、逐件 Should-Cost 与总成价格区间。适用于逆变器、OBC、DC-DC、电驱、BMS、域控等；按用户诉求选分析路径。"
---

# EV teardown benchmark

## 选择工作路径

只执行用户需要的路径；共享一份件号与证据主表。输出格式不决定分析范围。

| 诉求 | 工作 | 默认交付 |
|---|---|---|
| 数据质量、质量占比、父子件或字段核对 | 清单核查 | 核查结果与问题清单 |
| 工程对标和设计启发 | 四表分析 | xlsx（一页签一表）+ Markdown 源文件 |
| 单件或总成成本、敏感性、降本 | Should-Cost | 可复算 xlsx |
| 汇报 | 先确定所需分析，再排版 | 按要求做 PPT；12 页参考稿仅在指定时使用 |

已有资料能确定对象时直接工作。车型、年款、配置、桥位、总成边界中缺少某项，记录未知及受影响的结论；只有它阻止计算或识别时才询问。无照片可做清单与价格分析，无报价可做明确标注的估算。输入和输出不要求同时包含四表与 Should-Cost。

## 共用的证据主表

以 `Record ID`（历史唯一件号可沿用 `CS Part`）为位置主键保留原始字段、父件、数量、数量口径、质量、材料、尺寸、接口数、照片/裁切位置、出处与版本。原始事实、人工工程输入、推断、未知分列记录。父子层级不得展平后丢失；数量为空、零或异常时保留原值并标记暂定数量，不能无提示地当 1。`Number of Interface` 是接口数，不能直接当紧固点或螺钉数。证据细则见 [evidence-rules.md](./references/evidence-rules.md)，映射见 [part-mapping.md](./references/part-mapping.md)。

有清单时先运行：

```bash
python .github/skills/ev-teardown-benchmark/scripts/part_table_check.py <清单.csv|xlsx>
```

核对重复件号、父子合计、件重与总重、单位、材料和尺寸异常。未经实测的空字段保持未知。若主表缺源数据，记录来源缺口并继续能完成的分析。

## 四表分析

先画出本产品已被证据支持的功能路径、器件集成层级与关键连接，再按下列主题选有决策价值的设计点：

- A 机械：封装、定位、压紧、密封、冷却、母排及可制造性。
- B 材料：材料牌号、复合结构、热/电/腐蚀要求和替代条件。
- C 成本构成：有证据的成本驱动与方向；没有逐件价格时不写金额、成本占比或确定降本额。
- D 总装工艺：工序、先决条件、检验点与证据。用依赖关系排顺序；未知顺序标为候选路线，不写成实测产线。

每个设计点写：本产品可核对事实 → 机制推断及替代解释 → 可比方案与适用条件 → 利弊 → 可验证启发。比较列称“可比方案／比较基准”；单一案例不得写“业界通用”。区分产品实物、供应商资料、行业方案和模型先验；资料链接、发布时间、规格与产品适配性应可追溯。关键结论要能回到件号/照片/字段；质量、外包络体积、接口数不能单独证明内部流道、壁厚、耐压、螺钉数、工时或模具数量。参考 [benchmark-sources.md](./references/benchmark-sources.md)、[architecture-discovery.md](./references/architecture-discovery.md)、[output-template.md](./references/output-template.md)。

对照片中**适用且可见**的接口面做表面特征检查。无照片或不适用时在台账注明原因、降低相关结论，不制造“无特征”记录。脚本的 `init` 建模板，`check` 验证真实照片路径与像素裁切框，`probe` 仅辅助判读：

```bash
python .github/skills/ev-teardown-benchmark/scripts/surface_scan.py init --out <台账.csv>
python .github/skills/ev-teardown-benchmark/scripts/surface_scan.py check --ledger <台账.csv>
```

整份分析无照片时，用 `surface_scan.py init --out <台账.csv> --no-photo` 生成单行缺图记录，再运行 `check`；无需逐个填九个不可观察的面。

四表写完再运行门禁；它拒绝空表、空路线/条件/出处，核对 D 表的结构化前置步骤与顺序矛盾，并核对模型先验占比与结论披露。D 表顺序列用 `前置：无`、`前置：D01,D02` 或 `前置：未知；候选路线`。把本次被拆总成专属的车型、件号前缀写进一行一个 token 的文件，用 `--ref-sample` 防止本产品被写成比较基准；没有专属 token 时须人工核对该项：

```bash
python .github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py <四表.xlsx> --ref-sample <本产品-token.txt>
```

结论按证据等级给，不把本产品的一处观察推广为行业规律。优先列能改变方案选择的补证项；表格完整格式与限制见 [output-template.md](./references/output-template.md)。

四表写完导出 xlsx 交付，Markdown 只作源文件。用短 ASCII 表名（`0-Scope`/`A-Mech`/`B-Material`/`C-Cost`/`D-Process`/`E-Conclusion`/`F-Requests`），中文长标题会被 31 字符截断并切开汉字：

```bash
python tools/export_report.py <四表.md> --xlsx <四表.xlsx> --alias-names
```

与 Should-Cost 工作簿合成一个交付件时追加上去，前缀避免与 7 表重名：

```bash
python tools/export_report.py <四表.md> --append-to <should-cost.xlsx> --sheet-prefix 8-Bench- --alias-names
```

交付前用 Excel 打开回算一遍：页签齐全、无 `#REF!`/`#VALUE!`、列宽未把内容压成 `####`。

## Should-Cost

**目标：每个实物零件有 Low/Base/High 数值单价，另给总成 Low/Base/High。** `M1` 取证价，`M2` 自制件材料影子成本，`M3` 可比校准，`M4` 有来源的目录区间，`M5` 粗估或暂估代理（含带推导的工程估价输入与目录代理包络）。目录优先于临时上网搜索，路径为 `data/benchmark/benchmark-price-catalog-v1x.csv`；高金额、宽区间、弱匹配件才定向检索并更新目录。目录记录来源、日期、Price Year、适用规格与采购口径。混合年份且无调整依据时保持逐行年份，不宣称全部价格同年可比。

**Agent 自主估价工作流（P0-1，默认由 Agent 完成，不把常规目录缺失转交用户）**：

1. 初次生成：跑生成器，读 `4-Summary` 成本覆盖缺口块与 `2-BOM` 的 `未定价`/弱匹配行。
2. 识别功能与采购对象：对每个缺价、弱匹配、高影响件，根据本次 BOM 的件名、材料、接口、上下文判断它是什么功能件、采购对象是什么。
3. 定向检索：仅对缺价、弱匹配及高影响件做外部检索（只查通用非敏感规格与公开价签，按公司政策）；目录优先于临时搜索。
4. 无可用报价时生成 M5 估价：基于结构、规格、材料、工艺及**有说明的规划假设**，给出 Low/Base/High 与推导说明。
5. 通过既有 `--prices` / `--attrs` 输入回填（不新增生成器、模块或产品专用脚本）：带推导的估价写进 `--prices`（`Price Type=Parametric Estimate` 或 `Unsupported Assumption`，可附显式 `Price Base (CNY)`），生成器按证据分级标 `M5 规划暂估`，不冒充 M1。
6. 重跑生成器并校验：覆盖率、完整性、`Fit Check`、方法占比。
7. 交付：存在未补价件时只能交阶段性结果并明说，不作为正常完成态；没有合理依据时明确说明缺什么信息，仅在极端情况下请求人工确认，**不伪造价格**。

Python 联网与模型 API 均不需要；估价是 Agent 在会话内完成的推理工作，`--prices` 只是回填通道。

取价依次为证据价 → 已知自制件材料模型 → 匹配规格的目录档 → 明确材料族的质量轴 → **同族目录档的代理价**。最后一步也只在**同族**（同名件类：紧固件 / 连接器 / 电容 / 磁件 / 保险 / 传感器……）内部做，必须写 `[规划暂估，非采购报价]`、代理来源、宽区间和下一步取证要求。

**判据只有两条：类别名对不对、计价单位对不对。** 类别对而精度低是「粗」，读者看得出来并可收窄；类别错是「假」，会一路带进合计与所有占比结论。因此**宁可 Unknown，不可假**：

- 同族档、质量轴都拿不到时，该件**标 `未定价` + `Fit Check = Unknown（无同类价格族）`**，单价留空、不计入合计、列入待取证清单，并在 `4-Summary` 的「成本覆盖缺口」块披露未定价件数、按质量计的覆盖率，把总成口径写成「**不完整 PPC**」。**不得**拿别的类别/别的族的件价当代理，哪怕只是“给个数字先占位”——那会把发电机件塞进密封件，且无法被读者看出。**`未定价` 是人工定价队列的例外态，不是常态终点**：Agent 应先走上面的自主估价工作流（第 2–5 步）把它补成带推导的 M5；只有确实无合理依据时才留在 `未定价`。
- **计价单位必须是单件**。`CNY/set`（整套）行只能成套匹配，不得直接套到单件上（匹配器已硬拦掉）；`CNY/kg` / `CNY/m2` 行必须乘净重 / 面积换算，并在 `Fit Check` 里标出 `·按净重换算` / `·按面积换算`。
- **100% 估价覆盖率是交付目标**：Agent 按自主估价工作流把缺价件补成带推导的 M5 后重跑，目标覆盖率 100%；确实无合理依据的件留在 `未定价` 并披露，此时只能交阶段性结果。不允许为了凑满每行都有正价格而伪造价格或降低取价锚点；覆盖率缺口要披露（件数与质量双口径），不得把不完整总额写成完整 PPC。电子件不按原料 kg 硬算。
- **端子与完整连接器分开识别（D4）**：端子（Terminal）不是完整连接器，目录无同类可靠档时不硬造端子价格档，标 `未定价` 走 AI 工程估价闭环；有同类可靠档才匹配。

`M3` 要实际核对可比件的功能、规格、数量、年份与交付范围；属性表需有 `fit_check=pass`、`fit_function`、`fit_spec`、`fit_volume`、`fit_year`、`fit_scope`、`fit_evidence`，缺项则降为 M5。`M2` 必须有材料单价不确定区间，并另计其加工；其它交付价已含供应商加工，不再生成同一工序。价格方法与完整区间不因 Base 值存在而丢失。

**`--prices` 证据分级（P0-2，M1–M5 语义与优先级不变）**：取证价表可带 `Price Class` / `Price Type` / `Price Status` 列。无分级列 = 默认真实报价（M1，向后兼容）；`Comparable Market Price`/报价类 = M1；`Parametric Estimate`/`Unsupported Assumption`/Class D/E = **M5 规划暂估**，`Unit Price Basis` 前缀 `[规划暂估，非采购报价]`，不冒充 M1。带显式 `Price Base (CNY)` 的输入（含合成 8/13/20 这类带推导的工程估价）**保留该 Base，不被 `pick_base` 覆盖**；`pick_base` 只用于仅有上下限的目录代理。优先级：M1 取证 > M1–M4 目录 > M5 输入（带推导）> M5 目录代理（包络）；低可信暂估不得覆盖有效 M1–M4。

父件和子件都展示参考单价，但汇总只计一层。默认父件总成价计入、子件不计；若按展开件汇总，明确切换计入口径。**父子边界不自动切换（P0-4/D5）**：三个语义分开维护——「应计入」（业务选定的采购/成本边界）、「有有效价格」（L/B/H 齐全）、「当前有金额贡献」（应计入且有价）；缺价不得把件从应计入分母里移走。父件有价且选定父口径时，参考子件仍需规划参考价，但子件缺价不阻断 PPC 完整性（全实物行覆盖单独披露）；父缺价而子有价也不自动展开并认定完整。数量口径必须是每台/每总成；缺数量可以暂定 1 以给规划数字，需单列数量假设与敏感性。已列出的紧固件、胶/密封剂从相应隐含件预留中抵扣，预留不能重复覆盖实物件。**重量闭合与价格闭合分别检查、互不替代**（去重口径与显式摆列法见 [workbook-spec.md](./references/workbook-spec.md)），质量闭合通过不代表价格已验证。

`PPC = MAT + VA` 是成本估算口径，不是 OEM 报价。`VA = 已建工序成本 + 未建工序部分 MAT × k`；`k` 已含 MOH，MOH 只能作为 VA 内部拆分，不能再加一次。工装、设备折旧、采购件交付价各只计一次。Low/Base/High 分别传播到总成；记录数量、年产量、良率、材料单价、目录匹配对结果的敏感性。口径见 [workbook-spec.md](./references/workbook-spec.md)、[process-cost-models.md](./references/process-cost-models.md)、[calibration-benchmark.md](./references/calibration-benchmark.md)。

拿不到报价、工装费或供应商费率时**不能停摆**：v1x 只有一条补位链——先用目录匹配档（M3/M4）补，匹配不上退到材料族质量轴与**同族**按件代理（M5），每一级都写 `Unit Price Basis`、`Fit Check` 与暂估标签，并把宽区间件排进待取证清单。**允许区间宽、允许低可信，不允许借别的类别填数；确实无同族依据的件标 `未定价` 并进入成本覆盖缺口披露，而不是硬造一个正价格。** 不允许改用"总成目标价反推 / 外购件合计杠杆 / 只用相对结构"之类不给逐件单价的路径替代。点值本身不违规，**不带标签的点值**（把均价写成单价、冒充报价、无来源无日期）才违规。外协工序按 [workbook-spec.md](./references/workbook-spec.md) 的外协计价规则走，不得用"费率 0 + 塞耗材列"绕过。

计算类硬约束：利润率按销售额计，`Price = Cost ÷ (1 − margin)`；成本加成 markup 是另一个公式，**混用会把加价链算错**，文案里凡"除以 (1−x)"必须写全，不能缩写成"margin x %"。良率必须逐工序记 `Step Yield`、按乘性串联 `Y_total = ∏ Yi` 累计，**不得取平均**——但当前 v1x 只有逐行 `Step Yield` 列，**尚未建 `Y_total` 乘积链**，因此不能声称总成级良率已折算进成本；要加须同时改生成器与外协计价公式。工装两本账：CapEx（一次性，kCNY）与摊销/件（`÷ MIN(工装寿命模次, 生命周期产量)`）分开记——**当前两者均未接入公式**，工装只由 `Tooling In Price` 承载是否含在件价里。

在仓库根目录运行生成器：

```bash
python tools/build_should_cost_workbook_v1x.py --bom <叶件.csv> --out <结果.xlsx> [--attrs <属性.csv>] [--prices <取证价.csv>] [--product <产品名>]
```

交付时把**价格完整性**与**可信度**分开：Agent 按自主估价工作流补价后，应计入件出价覆盖率目标是 **100%**；必须单列 M5 与预留金额占比、**未定价件数与按质量计的覆盖率（物理层级，非成本口径）**、关键件的取价等级、区间宽度、数量假设、Top-N 排名在 Low/High 下是否稳定。有未定价件时总成只能是**不完整 PPC**，不得描述成完整 PPC。M5 占比高时可以给总成规划区间，但不把单件排序写成确定结论。需要对外报价时另建 SG&A、利润、税费等桥接，不混进 PPC。生成器与目录是实际执行口径；若文档与代码冲突，先核对并修复两者。

交付里必须有**"哪个缺失数据最值得进一步追"**——按 `(High − Low) × Qty` 降序给前几项，写明追什么证据能收窄多少。这通常比成本数字本身更有用，不要只交金额不交排序。口径与降级路径见 [workbook-spec.md](./references/workbook-spec.md)、[process-cost-models.md](./references/process-cost-models.md)、[calibration-benchmark.md](./references/calibration-benchmark.md)。

## 交付检查

1. 核对件号、数量、层级和证据主表；每个事实/推断可回溯。
2. 四表核对比较对象、来源、因果边界、工艺先后；运行适用的门禁；交付的 xlsx 与 md 源文件同源，不各自手改。
3. 成本表核对每个实物件 Low/Base/High、计入层级、预留抵扣、`PPC=MAT+VA`、区间与透视闭合差。
4. 仅对用户要求的交付物排版；PPT 图表与工作簿同口径。参考稿见 [ppt-template.md](./references/ppt-template.md)。

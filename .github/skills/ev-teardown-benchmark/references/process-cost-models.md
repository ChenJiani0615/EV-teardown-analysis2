# 工艺成本子模型

> 每条只给**结构与必填参数**，不给"行业标准费率"。费率必须来自当期、当地、该供应商口径，并标状态。
> 缺失参数时保留空值，不要用"典型值"把模型填满却标成 Verified。

## 通用公式

每道工序：

```
Step Cost = ( 节拍/3600 × 设备费率 + 人数 × 人工费率 × 节拍/3600 + 耗材 ) / 工序良率
```

- 设备费率**必须**声明是否已含人工、能耗、维护、间接费；含了就不能再加人工。
- 节拍用**瓶颈节拍**（含装卸），不是纯加工时间。
- 工序良率乘性串联：`Y_total = ∏ Yi`；不要把"95% 良率"当成全流程。

## 一、压铸（Housing / Bottom Cover 类）

```
材料 = 单件毛坯重 / 材料利用率 × 合金单价 − (毛坯−净重) × 单价 × 回收率
加工 = 压铸节拍/3600 × (机时费 + 熔炼能耗) + 修边 + 机加工 + 清洗 + 检漏
摊销 = 模具费 / 合格生命周期产量
```

必填：锁模吨位、模腔数、循环时间、浇注重量（含浇口/溢流）、合金牌号单价、熔炼损耗、模具费与寿命、后续机加工余量、检漏要求。

常见错算：

- 用**净重**算材料费 → 压铸浇注重量通常显著大于净重，必须用毛坯重。
- 忽略**模具寿命**内的修模与备模成本。
- 把"检漏"当一次性开发验证 → 它是逐件工序。
- 只看单件价格，不看**模腔数**对节拍与摊销的影响。

## 二、冲压（Top Cover / 钢质屏蔽盖 / 铜板）

```
材料 = 展开料重 / 利用率 × 单价 − 废料回收
加工 = (冲次/分钟 → 节拍) × 机时费 + 去毛刺 + 平面度校形
摊销 = 模具费 / 生命周期产量；模具套数 = 工步数
```

必填：展开面积与料厚、排样利用率（常见 60–80%，须实测/供应商确认）、冲次、模具套数与寿命、平面度要求、是否需二次校形。

常见错算：

- 用成品面积算料重（漏排样废料）。
- 忽略平面度校形工序——薄板密封面往往需要额外校形或分选。
- 多工步模具只算了套模具费。

## 三、注塑（端子座 / 支架 / 连接器壳）

```
材料 = 单件重 × (1 + 浇口比例) / 回用料折价 × 单价
加工 = 循环时间/3600 × (机时费) + 后处理（去浇口/装配嵌件）
摊销 = 模具费 / 生命周期产量
```

必填：单件重、模腔数、循环时间、浇口比例与回用比例、设备吨位、嵌件数量与装配工时、是否需退火。

常见错算：

- 忽略**水口料回用**的折价（回用料不能按新料价计）。
- 嵌件装配工时没进成本。
- 玻纤增强料未考虑**熔接线强度**导致的额外验证与报废。

## 四、CNC / 机加工

```
加工 = (去除体积 / 材料去除率)/3600 × 机时费 + 装夹次数 × 装夹时间/3600 × 机时费 + 刀具费
```

必填：去除体积、材料去除率、装夹次数、刀具寿命与单价、公差要求（决定是否需要精加工工序）。

常见错算：只算切削时间不算装夹；忽略去毛刺与清洗。

## 五、SMT / PCBA（外购为主，自制时用）

```
成本 = 元器件 BOM 成本 + 贴装点数 × 单点节拍/3600 × 线体费率
     + 钢网/程序摊销 + AOI/ICT/FCT + 良率损失
```

必填：贴装点数、拼板数、线体节拍、首件与换线时间（按批量摊）、测试覆盖率、直通率、元器件采购价。

常见错算：

- 只算贴片不算测试与返修。
- 用整机产量摊钢网，忽略拼板数与换线次数。
- 元器件按目录价计，忽略量产折扣与 MOQ 溢价。

## 六、装配

```
装配成本 = Σ (工序工时 × 人数 × 人工费率) / 装配良率 + 单件耗材（胶/油脂/紧固件）
```

必填：工位数、单序标准工时、自动化程度、操作人数、耗材用量、装配良率。

工时来源必须标注：MTM/MOST 实测、秒表实测、还是工程估算。**估算不能写成 MTM 实测**。

**接口点法节拍估算**（无实测工时的降级路径，标 Estimated）：装配工时 ≈ 接口点数 × 单点时间（含取放，经验值 8–10 s/点）。接口点 = 紧固点 + 插接点 + 定位贴合面；紧固点数用拆解清单紧固件行数交叉验证（零件级 `Number of Interface` 常等于该件螺钉数，**总成级该字段不可用**）。EX90 后逆变器：123 接口点 → 19 min。

**工艺材料三件套**（上式"单件耗材"必须展开成三项，缺一项即低估——EX90 实例：只算人工 20.92 元，补齐后 76.52 元）：

| 项 | 公式 | EX90 后逆变器实例 |
|---|---|---|
| FIPG/密封胶 | 涂胶长度 × 胶槽截面积 → 克重 × 胶单价 | 40 g × 90 元/kg = 3.60 元 |
| 辅料包干 | 清洗剂/擦拭/标签等按台份包干 | 2.00 元/台 |
| 设备折旧 | 设备投资 ÷ 摊销年限 ÷ 年产量 | 5M ÷ 5 年 ÷ 20k/年 = 50 元 |

折旧是装配线最大的隐性成本（可达人工 2–3 倍）；设备投资 Unknown 时单列待确认，不得默认 0。年产量低于盈亏平衡点（折旧/件 > 外协装配报价）时，结论应为"外协装配更便宜"。

常见错算：

- 忽略**返修工时**与拆解损伤。
- 紧固件扭矩管控、点胶固化的**等待时间**不计入节拍。
- 一人多机时人工重复计入。

## 七、测试与质量

| 类型 | 计入方式 | 说明 |
|---|---|---|
| 逐件 EOL / Hi-Pot / 泄漏 | 单件成本 | 节拍 × 测试台费率 |
| 抽样（如温循、振动） | 按抽样比例摊入 | 批次成本 / 批量 |
| 研发验证 / 型式试验 | NRE 摊销 | 不得计入单件量产成本 |
| 返修与报废 | 按良率与返修率摊入 | 需区分可返修与报废 |

## 八、工装与 NRE

```
Tooling per Unit = 可摊销工装费 / 合格生命周期产量
```

- 模具、夹具、检具、专机、测试台分别列，不要合并成一个"工装费"。
- 区分：含在供应商单价里 vs 采购方另行支付（后者不进单价，但要进项目总成本）。
- 产量爬坡期良率低 → 合格产量 < 总产量，摊销分母要用**合格**产量。

## 九、费率口径对照（防止重复计入）

| 费率写法 | 通常含 | 不能再加 |
|---|---|---|
| 全包机时费（含人工） | 设备折旧、能耗、维护、操作工 | 人工费 |
| 裸机时费（不含人工） | 折旧、能耗、维护 | 必须另加人工 |
| 综合小时费率（含间接费） | 上述 + 车间管理 | 制造间接费 |

拿到供应商费率时先问口径，这一条比费率数值本身更影响结果。

**设备费率是否已含折旧必须显式记录**（Phase 2A 任务 C）：1-Assumptions 里每个费率参数的"来源/说明"必须写明折旧口径（如"全包口径，含设备折旧"或"裸机口径，折旧另计"）。折旧已含在费率里时，工装 CapEx 只记模具/夹具/检具等一次性投入，**不得把设备购置费再单列一笔摊销**——那是对同一台设备的双重计价。折旧未含时，需另列设备折旧行并声明摊销年限与残值假设。

## Engineering estimation input (M5, task-local)
Separate component delivery prices (catalog), material parameters (PARAMS), process parameters and estimation methods (this Reference). Query permanent knowledge read-only during analysis; a single task estimate never becomes a permanent generic tier without engineering evidence review.

Agent loop: inspect missing/weak/high-impact records → local catalog → public nonsensitive specification search → derive engineering scenarios if quotations unavailable → write --prices with exact Record ID → regenerate → independently check every interval, physical coverage and PPC boundary. No plausible basis means provisional partial, not a final delivery.

| Object | Required model inputs and boundary |
|---|---|
| Cold plate / liquid cooler | Verified geometry and net material mass, material grade/price and utilization; compare plausible channel forming (machining/stamping/extrusion) and joining (brazing/welding/bonding) routes; seal/cleaning/leak or pressure test; quantity, yield and delivered boundary. Do not borrow busbar CNY/kg as delivered cold-plate price; if route uncertain bracket alternatives and state evidence. |
| Metal housing/bracket | grade, net/input mass, utilization, recoverable scrap; casting/stamping/CNC and leak test separately; supplier delivery versus internal MAT/VA |
| Plastic/seal | resin, volume×density or mass, cycle/cavities, tooling lifetime/volume, molding and finishing |
| Fastener | thread/length, strength grade, coating, batch; material+cold heading+thread rolling+finish |
| Bare PCB | area, layers, copper, substrate, special processing; PCBA adds components, SMT and testing exactly once |
| Semiconductor/module | technology, voltage/current, die/discrete/module, package, substrate/interconnect/test; never raw mass pricing |
| Magnetics | core grade/geometry, winding/copper, insulation, bobbin, potting, winding/assembly/test, power/frequency; no universal single-sample CNY/kg |
| Connector/terminal/harness | full delivery scope, pins/current, shielding/sealing, terminal+housing, wire length/area, termination |
| TIM/adhesive | actual paste/pad/film form, usage mass or area×thickness×density, loss, conversion and delivery scope |
| Other | function→structure→materials→manufacturing route, justified assumptions per scenario |

For each Low/Base/High propagate its own inputs, including yield and volume. Do not invent a universal ±10%. Record year, CNY/piece unit, purchasing quantity, scope, source/derivation, uncertainty and verification needs. Supplier processing included in delivered MAT is never added to internal VA. Do not add profit/tax/SG&A to PPC by default.

Synthetic input: Price Type=Parametric Estimate; Price Status=Estimated; Basis Unit=CNY/piece; Source Date=2026; Delivery Term=finished piece; Price Basis='synthetic planning: material 4/6/9 + supplier process 3/5/8 + delivery 1/2/3'; Price Low/Base/High=8/13/20. Qty=2 gives MAT=16/26/40. These are demonstration assumptions, not market evidence. An explicit Base=13 must survive all exports.

### Structured M5 input and parameter sources (P0 trial)
New production runs use v1x `--strict-m5`. Keep one task-local price CSV; do not write planning estimates into the permanent price catalog. Add `M5 Model` (cold_plate, metal, plastic, fastener, bare_pcb, pcba, semiconductor, magnetics, connector, tim, other) and `M5 Breakdown` (JSON array). Each component requires category, name, low, base, high (CNY per delivered piece), source and calculation. Explicit Price Base and Purchase Qty are mandatory in strict mode. Each component interval is finite, nonnegative and ordered; sum the three columns and reconcile them to the declared price interval. Cold plates require material, forming and inspection categories, plus joining/sealing when the selected route requires it. Explicitly justify omitted operations or zero contributions. Example (synthetic, not market evidence):
```json
[{"category":"material","name":"net metal + verified input loss","low":4,"base":6,"high":9,"source":"synthetic scenario; no quote","calculation":"assumed input mass × unit rate"},{"category":"forming","name":"channel machining and joining","low":3,"base":5,"high":8,"source":"synthetic scenario; no quote","calculation":"assumed cycle × combined rate / 3600"},{"category":"inspection","name":"cleaning, leak test and delivery","low":1,"base":2,"high":3,"source":"synthetic scenario; no quote","calculation":"assumed test and delivery unit cost"}]
```
Use separate parameter sources: existing PARAMS material prices (AL_PRICE, CU_PRICE, ST_PRICE, PLASTIC_PRICE etc.) and rates (RATE_CAST, RATE_STAMP, RATE_CNC, RATE_INJ, RATE_ASSY, RATE_TEST) are planning inputs, not quotes; check material grade, year, region, inclusions and volume before reuse. Existing route templates provide explicitly assumed process cycles and yields. For magnetics, semiconductors, cold plates, PCB and other unmodeled processes seek authorized supplier/process evidence; otherwise record an explicit bounded engineering assumption and its verification need, not a fictitious market parameter. Record raw input quantities, rate units, utilization/yield, calculation and source for each component. Supplier-delivered costs include supplier operations once. Cost of unlisted confirmed material belongs to a separately evidenced physical BOM row, not percentage reserve. This gate validates arithmetic and presence of provenance, not source authenticity or engineering reasonableness. Legacy non-strict inputs remain labeled as not structurally verified; weak catalog proxies remain M5 and require review. Do not upgrade by changing label.

## Implemented serial route and scenarios (Phase 3)
Previously C_i = direct_i + C_(i-1); PDC summed terminal single-piece costs without Qty. Now direct_i = raw_step_i / Y_i and C_i = direct_i + C_(i-1)/Y_i only when every selected upstream step and its numeric cumulative result is valid; PDC_s = Σ Qty_j × C_terminal,j × factor_j,s. This models scrapping all upstream operations when a downstream step rejects a unit; independent rework/salvage requires a different evidenced route and is not inferred. Material remains net consumption; material process loss/recoverable scrap is not silently added by this operation model.
Hand checks: 4×1.76 + 6×2.50 = 22.04. Two steps with raw cost 2/3 and yields .8/.5: (2/.8+3)/.5=11 per finished piece; Qty=2 →22.
Process scenario factors are optional attrs: process_cost_low_factor, process_cost_high_factor, process_scenario_basis. Require 0<Low≤1≤High and a basis for nonunit factors. They scale route costs as a declared planning scenario, not a statistical confidence interval. Missing factors retain identical process scenarios and explicitly disclose unmodeled uncertainty. k uses each scenario's MAT minus that scenario's routed MAT; k contains MOH and excludes supplier processing already in delivered MAT. Subcontract rows say subcontract and use their own delivered basis, not machine rate.
Machine rate currently represents a combined rate; no extra ops×labor/energy/depreciation is added. Cavities, investment/lifetime amortization, scrap recovery and independent scenario yield inputs are not wired into the CLI. Do not claim they are implemented. Tooling In Price retains the inclusion evidence; no extra CapEx is added.

## Selected L0 validity and contribution boundary
The process sheet appends Step Inputs Valid, Route Valid, Included In PPC, Required Step Valid Source BOM Row and terminal Process Amt Low/Base/High. Internal steps require positive numeric cycle/rate, nonnegative numeric consumable and 0<yield≤1; subcontract steps require their positive unit price and actual BOM mass basis instead of an invented machine cycle. Route Valid propagates all upstream validity and numeric results; no N(previous cumulative) may turn missing work into zero.
Included In PPC reads the live BOM valid interval and contribution flag. A manually invalidated BOM price removes its process contribution; excluded process rows can retain reference costs but do not enter PDC. Selected routes remain excluded from the L2 base: a broken L0 route never silently switches to L2. Only an explicitly reviewed new input/model and regeneration can change the selected cost route.
Every active required step must be valid. The same bounded validity range gates terminal PDC sums, VA totals, Summary/PPT_EXPORT completeness and Evidence. Required PDC or L2 numeric terms are checked before addition; SUM must not swallow missing required terms. Invalid selected work yields blank VA/PPC and a partial/工序未完成 label. HTML independently checks input validity, source BOM contribution and serial numerical consistency, including when a downstream cumulative/VA cell was forcibly overwritten with a number.

Terminal scenario contributions are stored per route and summed over bounded columns to keep formulas below Excel limits for large BOMs. Structural nonterminal blanks are excluded; missing numeric terminal contributions of active valid routes fail the same process gate. This is aggregation of the existing Qty×route-cost×scenario factor, not a new estimation method.

### Current input-validation contract
M2 material splits are kg per finished piece, finite and nonnegative. If measured net mass is known, the sum must match within max(0.000001 kg, 1% of net mass); this is a screening tolerance, not a measurement specification. Never silently scale splits or discard a negative/nonfinite value. A mismatch rejects this M2 candidate; obtain corrected boundaries or use another legitimately evidenced price method. Unknown net mass permits a disclosed planning split, with closure unverified. Manufacturing loss is modeled separately.
Strict task M5 uses the actual component's functional model: unambiguous cold plates, bare PCBs, PCB assemblies, connectors/harnesses, semiconductors, magnetics, fasteners and TIM must use their corresponding models; distinguish mechanical covers/brackets/holders from the associated functional part. Ambiguous names require engineering review, not automatic category invention. A compatible label and reconciled arithmetic do not certify the actual engineering assumptions.

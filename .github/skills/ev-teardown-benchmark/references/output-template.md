# 输出模板与句式规范

## 零、交付形态

四表路径默认交付 **xlsx**（一页签一表），Markdown 作为源文件保留；两者都位于仓库根目录 reports/<本次任务目录>/；HTML/PPTX 暂停生成及开发。用固定短 ASCII 表名，中文长标题会被 Excel 的 31 字符限制截断并切开汉字：

| Markdown 二级标题 | 页签名 |
|---|---|
| `## 0. 对象、证据范围与关键不确定项` | `0-Scope` |
| `## A. 机械结构分析表` | `A-Mech` |
| `## B. 材料应用分析表` | `B-Material` |
| `## C. 成本构成分析表` | `C-Cost` |
| `## D. 总装工艺流程表` | `D-Process` |
| `## 结论` | `E-Conclusion` |
| `## 补充需求（≤5）` | `F-Requests` |

```bash
python tools/export_report.py <四表.md> --xlsx <四表.xlsx> --alias-names
python tools/export_report.py <四表.md> --append-to <should-cost.xlsx> --sheet-prefix 8-Bench- --alias-names
```

`--append-to` 用于把四表并入 Should-Cost 7 表成一个交付件；前缀防重名，已存在的同名表不覆盖，改为追加序号后缀。导出后需用 Excel 打开回算：页签齐全、无 `#REF!`/`#VALUE!`、宽表未被压成 `####`。Word/PDF 仅在用户明确要求时导出。

## 一、四表路径的精简骨架

四张表：A 机械 / B 材料 / C 成本 / D 总装工艺。

```markdown
## 0. 对象、证据范围与关键不确定项

Product ID: <与 Should-Cost --product-id 完全一致的产品ID>

Scope ID: <与 Should-Cost --scope-id 完全一致的分析范围ID>

**对象**〔工程输入〕：<车型> <年款> <配置> <桥位/位置> <总成>。
**边界**〔工程推断〕：...
**证据**〔资料事实〕：共 N 个件号，合计 X.XXX kg；数据来源 = <照片／CS 字段／CSV／工程说明>。
**核验状态**：<是否取得 OEM 资料；失败要写明>

逐行检索记录（每条独立成段，保留真实来源与失败原因）：

M01 检索：<非敏感查询词>；<渠道>；<查到的文档/日期或未找到/不可访问的原因>；<该来源适配的指标及限制>

MAT01 检索：<同上>

C01 检索：<同上；成本证据可为已核验本地成本工作簿与参考案例>


Finding Discovery: <COMPLETED 或 LIMITED；总照片数和原图复核数按 N indexed, M detail reviews 填写，另列概览覆盖、适用接口面及无法判定原因；三层 Finding 数与编号。LIMITED 表示发现范围受限，不能以结构门禁替代工程核验。>

每个重要 Finding 用 F001 等 ID 关联 A/B/C/D 实际编号行（例如在题目或工序证据中写 `F001`）。保留四表列与页签结构。结论和展示 Summary 优先选择对性能、可靠性、成本、制造或维修有实际影响的高价值 Finding，区分观察事实、设计意图假设、量化验证状态。未知不编造。

**架构维度判定**（按总成适用性选维度；功率封装等级只用于适用的功率总成。各维度独立判定，不得跨轴比较优劣）：

| 维度 | 等级 | 判定依据 | 置信度 | 该维度的上限 |
|---|---|---|---|---|
| **Packaging**（封装与集成程度） | P0 分立 / P1 裸片 / P2 模塑模块 / P3 多芯片共基板 / P4 板载功率级 | <件号粒度／基板／封装形式> | 高/中高/中/中低/低 | 受哪些未展开 Assembly 限制 |
| **Thermal**（冷却方式与热路） | T0 无主动 / T1 单面液冷 / T2 双面液冷 / T3 直接冷却 / T4 基板内流道 | <冷板件号>；冷板材料 = ?；TIM = ? 层、形态 = ?；压紧解耦 = ? | | |
| **Electrical**（电路与开关） | E-a 拓扑 = ? / E-b 器件 = ? / E-c 互连 = ? / E-d 驱动检测 = ? | <各子项的可见证据> | | |
| **Mounting**（安装与压紧） | M0 螺钉直压 / M1 弹片压板 / M2 焊接 / M3 压接 / M4 粘接 | 定位方式 = ？；界面压力是否解耦 = ？；紧固件与定位件件号 | | |

**层级上限写法（逐维度，不得只给一个总上限）**：
例：`Packaging 上限 = P?（不能区分 P3 与 P4），因 N 个 \`Assembly\` 叶子未分解（合计 X.XXX kg，占 Y%）。`
判定流程见 [architecture-discovery.md](./architecture-discovery.md) §三。

**禁止写法**：`本产品集成度为 L3，高于业界常见的 L2`——四维度不在同一刻度，不存在序关系。

| 件号 | 关键字段 | 候选定位（置信度） | 判定依据 |
|---|---|---|---|

**功能槽覆盖表**（按本总成适用功能选用；无对应件标未知或不适用，不把缺行当功能缺失）：

| 功能槽 | 承担件（件号） | 证据 | 备注 |
|---|---|---|---|
| 电能变换 | <件号 或 "未单列"> | 〔…〕 | <三种可能解释 + 区分方法> |
| 开关动作 | | | |
| 储能与滤波 | | | |
| 电流承载与分配 | | | |
| 热传导与散热 | | | |
| 电气绝缘与隔离 | | | |
| 检测与传感 | | | |
| 密封与防护 | | | |
| 紧固与定位 | | | |

| 不确定项 | 影响范围 |
|---|---|

## A. 机械结构分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **M01 <短英文题>**<br><本品事实与证据> | <具体路线>｜指标：<比较指标>；本品：<实际条件或未知>；基准：<条件或未知>；边界：<可比范围>；可比性：<直接可比/条件可比/不可比>｜<出处标注> | 本品：<相对基准的收益、机理与条件> | 本品：<相对基准的代价与限制> | <具体候选设计、机制、条件、代价、验证指标与通过条件> |

## B. 材料应用分析表
（同上，编号 MAT01…）

## C. 成本构成分析表
（同上，编号 C01…；数值成本来自同范围 Should-Cost 或其中的取证数据，注明是估算还是取证；无有效成本数据的行用定性分析。）

## D. 总装工艺流程表

> **证据边界**：<数据源是否记录工序顺序/工位/扭矩/胶量/固化条件；只有件号、数量和接口数时，工序是候选路线。先列每步先决条件，检查依赖图无环，再给一个可能的拓扑顺序。接口数不得当紧固动作数。>

| 步骤 | 对象／部件 | 工艺或操作 | 先决条件及顺序依据 | 关键控制点 | 潜在缺陷及检查方式 | 证据状态 |
|---|---|---|---|---|---|---|
| D01 | <Record ID + 名称 + 位置/数量（适用时）> | <一个主要动作；紧固件首次安装时附 首次安装：位置级 Record ID> | 前置：无／Dxx,Dyy／未知；依据：<装配可达性/物理依赖/来源或未知原因；未知时写候选路线> | <定位/压紧/可达性/工艺窗口；未知写待验证> | <缺陷模式>；检查：<方法及可用验收条件> | 〔资料事实：…〕/〔工程推断：…〕/〔待确认：…〕 |

## 结论

- <先写实际来源覆盖情况；模型先验占比>50% 时使用：本次基准主要来自模型先验，未经外部核验，不宜直接用于定点决策。>
- <取舍主线与已验证的设计发现，关联 Finding 和行号>
- <有条件的候选建议及需要的验证>
- <因证据不足暂不成立的结论>

## 补充需求（≤5）

| # | 对应部件／界面 | 需要什么（拍摄面/角度/两个测量基准/资料） | 能解决什么 |
|---|---|---|---|
```

## 二、列内容规范

正文先表达工程意义，保留结构化字段作为核验信息；统一遵循下文“语言编辑与交付可读性”。

### 1. 题目／一句话解释

句式：**部件或位置 + 结构/材料/工艺特征 + 关键工程关系**

示例（形式示范，不代表任何产品事实）：

> **Power module–cooler interface: grease accommodates assembly gap**
> 模块与冷板之间以导热脂填充装配间隙，靠胶层顺应平面度与热变形。

要求：

- 每行只讨论一个设计点。
- 带上件号、证据标签、必要来源。
- 禁止只写"采用铝合金""散热好""重量较大"。

### 2. 可比方案／比较基准

**三段式，缺一段即不合格**（第一段写自然语言描述的具体替代路线，第二段保留必要的结构化比较条件，第三段单列来源；使用 `<br>` 让长单元格分行，不拆坏 `｜` 分隔符与字段名称）：

```
<具体路线>｜指标：<指标>；本品：<实际条件或未知>；基准：<对应条件或未知>；边界：<工况/规格/统计边界>；可比性：<直接可比/条件可比/不可比>｜<出处标注>
```

- 必须写清比较对象**是什么路线**，不能只写"传统方案"。
- **选来源再标出处**：优先选近 5 年内大型 OEM / Tier-1 / 行业头部企业**已量产/实际应用/公开验证**、且与目标零件**同类产品、同应用场景**的方案；逐条带**公司 + 产品/车型 + 年份 + 来源**。过旧资料与纯学术/实验室方案不得作主要依据（详见 [benchmark-sources.md](./benchmark-sources.md) §零之二）。
- 选择同类应用、相近功能与工况的常见路线；多路线并存时说明本行选哪一个作基准。
- 单一案例写"可比方案"；有多家独立量产例证时才讨论行业普遍性。
- 明确无法保持一致的比较条件（功率等级、电压平台、产量、工况）。

**出处标注只有三种合法写法**（详见 [benchmark-sources.md](./benchmark-sources.md)）：

| 写法 | 含义 |
|---|---|
| `〔出处：<来源类型> <标识>〕` | 当次查证过，能给出公司 + 产品/车型 + 年份 + 来源（标准号/型号/文档名/报告名） |
| `〔模型先验，未核验〕` | 来自训练知识，说不出可追溯出处 |
| `〔待确认：需 <哪类证据>〕` | 连"常见路线是什么"都不确定 |

允许使用模型先验，**不允许**不标注。标了 `〔模型先验，未核验〕` 的基准不得进入结论的"已成立"部分。

反面示例：

- ✗ `业界主流采用双面水冷`（无来源、无范围、把个别方案说成主流）
- ✗ `传统方案用导热脂`（"传统方案"不是比较对象）
- ✗ `行业平均良率约 95%`（无出处的百分比）

### 3. 相对优点 / 相对缺点

- 两列都以**本次被拆解产品**为主体，相对于第二列同一基准，统一以“本品：”起始。本品名称和本品件号可以出现于这两列；不得把基准的优势写作本品优势。不可比时写条件性的机理、已观察事实和缺口，不能下净优劣结论。
- 写清机理、成立条件、受影响参数（热阻、电感、预紧力、公差链、节拍、良率、返修）。
- 无法判断时写缺什么依据。

### 4. 由此得到的启发

四要素缺一不可：

`拟借鉴或调整的设计` + `作用机制与预期效果` + `适用条件和可能代价` + `验证方法与可衡量的判据`

反面示例：
- ✗ "优化散热设计"（无动作）
- ✗ "降低材料成本"（无动作、无代价）
- ✗ "建议采用更好的密封方案"（无具体对象）

正面形式：
- ✓ "把模块压紧从 4 螺钉改为 6 螺钉对角布置 + 弹片均压，预期把界面压力不均匀度降低；代价是多 2 个工位与 2 颗紧固件；验证用压敏纸测接触压力分布。"

## 二之二、架构级发现的落表写法

架构发现结论**不新增表**，按性质回填。三类标准行如下。

**1. 架构层级/候选路线行（进 A 表）**

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **M0x 功率级封装形态：判定为 P?（列候选）**<br>清单无独立模块件号，但存在 TIM 3 件 0.107 kg，故功率级**存在**、封装形态待判。〔工程推断：中高〕 | 分立器件阵列（TO/SOT 单管，无基板，多件号分散）｜适用于中小功率、需灵活选型｜〔模型先验，未核验〕 | 本品：<相对该基准的条件化判断> | 本品：<相对该基准的条件化判断> | <四要素> |

要点：
- 四个维度的完整判定、置信度、证据上限统一放在 0-Scope 的架构维度表；题目只写本行相关维度、设计特征及核心发现，并引用相应证据。不得在每个 A 表条目重复全部架构字段。
- 基准列必须是**某一条具体替代路线**（如"模塑模块含绝缘基板"），不能写"传统方案"。
- 若无法在两条候选间取舍，就拆成两行，各按条件化结论写，不要合成模糊的一行。

**2. 功能缺失行（进 §0 缺失矩阵 + 必要时 A 表）**

> <功能>未单列。可能为 ①<解释1> ②<解释2> ③<解释3>。
> 区分方法：<看哪个面／哪个字段／哪个件号粒度>。
> 现有旁证：<已有证据> → 该功能**存在**，只缺形态证据。

三条必须齐：三种可能解释、区分方法、旁证结论。只写"未见 XX"不合格。

**3. 结构性降本路径行（进 C 表）**

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **C0x 取消一级封装/一级装配的降本路径**<br>…〔工程推断〕 | <具体替代路线>｜<适用产量区间>｜〔模型先验，未核验〕 | 省封装与基板工序 | 均流与热扩散难度上升、工艺窗口收窄 | <需什么数据才能量化；验证方法> |

要点：有同范围、已重算的 Should-Cost 数字和可比替代输入时，使用实际引用和同口径计算给条件化区间；否则只给路径与所需数据，不给降本百分比。

**4. 替代关系行（受证据阶梯约束，必须双标注）**

| 想说的 | 若只有 E0/E1 证据 | 若达到 E2+ |
|---|---|---|
| A 与 B 的关系 | 写"该功能由 A 承担"；不得写"替代了 B" | 可写"A 替代了 B"，并标 `E? / 可信度?` |

**双标注写法（强制）**：每个替代结论写 `E?（证据类型）/ 可信度?（结论可靠度）`。

```
✓ 功率级由分立 MOSFET 承担（E1 / 可信度中高）——只说明功能归属
✓ 2020 款用 6 颗分立、2024 款用 1 个模块，故模块替代了分立阵列（E2 / 可信度中高，限于该两版本）
✗ 功率级用了模块，所以替代了分立方案（E0，缺可信度，且 E0 不允许写替代）
✗ 有外部文档说明 X 厂用模块（E3 / 可信度高）→ 直接套用到本产品（E3 只对文档所指型号有效）
```

**常见组合的含义**：E0 + 可信度高 = "A 存在"很可靠，但替代推不出；
E3 + 可信度中 = 文档存在，但可能针对别的年款；E2 + 可信度低 = 有版本对比，但两版功率档不同，对比不成立。

证据阶梯与"证据类型 ≠ 结论可信度"的定义见 [architecture-discovery.md](./architecture-discovery.md) §八。

## 二之三、表面特征发现的落表写法

表面特征**不新增表、不新增章节**，但必须保证**有固定落点**，否则会被质量占比排序挤掉：
这类特征的零件质量可能为 0（形貌在零件上，不额外增重）、条数也不多，
按质量排序时天然排不进前几行。

**落点规则**：

1. 有价值的实际观察或高价值候选特征至少有一个四表落点；若没有发现，不强制虚构正例。机械功能面的形貌优先落 `A. 机械结构分析表`，编号顺排（`M0x`）。
2. 该行**不受质量占比门槛限制**——即使所在零件只有几十克，也必须占一行。
3. 台账里记为 `无特征` 的接口面，**不单独占行**，但要在 §0 的"不确定项 / 证据边界"里
   用一句话交代：哪些面已核验为无特征、用的哪张照片哪个裁切。
4. 台账里 `缺图` 的面 → 相关结论降级，并在补充需求说明所需视角；`不适用` 的面无需造一行分析。

**标准行形式**：

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **M0x <功能面>的表面形貌：<观察到什么>**<br><哪个面、什么形态、覆盖范围>。〔资料事实：照片 + 裁切框〕<br>功能判读：<候选作用 1/2/3>〔工程推断〕 /〔待确认：需 …〕 | <常见做法>｜<适用范围>｜<出处标注> | 本品：<相对该基准的条件化判断> | 本品：<相对该基准的条件化判断> | <四要素> |

**三条禁止**：

- ✗ 只写"表面有纹理"，不给功能候选——必须逐接口面各问一次（冷却液 / 器件 / TIM / 密封 / 结构 / 工艺），但**允许并鼓励**对无法判定的接口面写"该面不接触 X，故 X 类作用不成立"。
- ✗ 把"纹理存在"直接写成"已证实抑制泵出"——**存在 ≠ 功能已验证**，功能结论必须标〔工程推断〕或〔待确认〕，并给出区分方法（对比件、节距测量、侧光近拍、热循环试验）。
- ✗ 因为 `probe` 未检出周期就写"无该特征"——只能写"本次裁切未检出"，并说明光照/分辨率限制。

## 三、四表深化分析要求

**A 机械**：以功能与接口为起点，还原热、载荷、定位、绝缘、密封等路径；核对连接关系、几何、公差、接触压力、可达性、维修及制造路线。检查能否合并零件（相对运动、材料/绝缘差异、装配/维修要求），不以件数少推导更优。不强制设计创新数量。结合本品证据和真实基准，解释技术权衡；缺尺寸、边界或验证数据时保留候选。

**B 材料**：先列本品材料在该部位承担的功能、约束（温度、电压、接触压力、腐蚀、老化等）、设计目标与可调整变量（牌号、厚度、结构、界面、工艺）。逐项区分材料固有属性和零件/系统有效性能；如 TIM 的导热系数须结合厚度与接触热阻、压紧和老化工况，不能用导热率单独排序。基准性能要有牌号/测试标准/条件，替代建议要评估兼容性、失效模式、制造与验证指标。没有实测或资料时不编材料性能。

**C 成本**：联合四表与 Should-Cost 的任务先完成正式估价及 Excel 重算，再引用同 Product ID / Scope ID 的结果。已有本品估价可分析其金额、区间、材料/加工驱动，不能冒充实价；不能用质量占比代替成本占比。按功能/采购层级匹配实物行，父总成与内部参考件不重复计算，供应商交付价不再另加同一工序 VA，MOH 已含在 VA。比较路线核对需求量、年份、币种、交付范围与技术条件。分析材料、件数、成形/加工、装配、工装、检验/良率的驱动，区分制造成本与售后或商业价格。没有替代方案真实输入时只给当前成本与定性方向，不把整个现行件价当作可节省成本。量化节省须使用同口径 baseline/alternative Low/Base/High，分别计算 ΔMAT 与 ΔVA（只计一次工装）；不把跨路线差异或释放产能直接写成现金节省。

在 C 的“由此得到的启发”内保留自然叙述并加一行可解析字段：
- 定性：`成本口径：定性；缺口：<缺哪些本品/替代方案参数>`；不得附无依据金额、降本率或成本占比。
- 估算：`成本口径：估算；成本引用：2-BOM!Y5,4-Summary!B12；计算：<实际公式与数量/边界>`。此处单元格地址只是语法示意，不得照抄，必须指向同范围工作簿的真实数值缓存。若替代方案仅为候选，写出所缺输入，不给未经建模的降本率。
- 取证：`成本口径：取证；成本引用：2-BOM!M5；计算：<真实报价的数量与交付口径>`。报价必须有原证据，不得把 M2/M5 标成取证。
每条 C 的相关来源、Record ID、成本方法和不确定性均可追溯。数值门禁核查引用、身份及数值存在性，不认证公式语义、报价真实性或节省值合理性，工程师仍需复核。

**D 总装工艺**：从本次装配路径与物理依赖拆分。独立装配对象、不同连接方式、不同关键工艺窗口或不同检验节点原则上独立成行，禁止把大量部件的安装/插接/紧固/合盖/密封都合并成一个笼统步骤。允许同对象同工艺同控制点的重复操作合并；不人为规定最少步数。记录装配位置或 Record ID、适用数量、实际操作、前置和顺序依据，检查搬运/定位/方向、防错、工具可达性、接口开放/遮挡、返修、质量检查。紧固件首次安装用“首次安装：位置级ID,位置级ID”记录在工艺列；重复预紧/终拧/检验可以出现在其他步骤，但注明不是再次安装，数量只计一次。原始清单中的接口数不是螺钉数；不明确分配时注明未知，不把全部紧固件归给最后合盖。只给由物理依赖支持的拓扑顺序；没有产线证据则明确候选。工时/扭矩/胶量/固化时间不凭照片确定。前置列含“依据：”，缺陷列含“检查：”，证据状态标注原始事实或工程推断/待确认。

## 四、证据标签写法

| 标签 | 用法 |
|---|---|
| 【资料事实】 | 直接可见，注明来源（图号/字段/测量记录），必要时给出计算过程 |
| 【工程输入】 | 用户明确提供的材料类型、结构关系或设计发现，注明"工程师提供" |
| 【工程推断】 | 由证据 + 原理推出的解释，必须写推断依据 |
| 【待确认】 | 说明缺哪一项证据才能判定 |

多标签并存时按行内分句标注，例如："壳体为压铸件〔资料事实：件号 X〕；与冷板一体化〔工程推断：清单无独立冷板件号〕"。

## 五、热路径条目的写法（不新增章节）

> **纪律**：交付形态由用户指定。用户要求"四表"时，**不得新增第五个章节**。与热路径/退化相关的内容只能写进既有四表里，且只能作为**一行**，不能成章。

写法：在 A 表（机械结构）或 B 表（材料）对应条目的相对缺点/启发列里写一行，句式固定为：

```
退化风险：<机理名>；高发条件 <组合条件>；验证需 <测量方法>（不是看进出水温差）。
```

硬约束：

- **不得代入假设数值**（$\Delta T$、$\tau$、$k$、$P_{dev}$ 等）。清单里没有的量，写出来就是伪造精度，只能写"机理名 + 高风险条件 + 需要什么测量"。
- 热膨胀失配位移受特征长度影响；泵出还取决于 TIM 流变、压力、厚度、温度循环和表面形貌，不能仅凭特征长度推定泵出量。
- 若用户的交付要求里**没有**热路径内容的位置，宁可不写，也不要为了放它而改结构。

同一表面特征往往有多个接口面功能，逐面写，见 [surface-feature-matrix.md](./surface-feature-matrix.md)。

## Finding 价值分诊与四表映射（写作之前）

见 finding-discovery.md 第 3 节。先保留真实观察与路径支持的候选池，再独立评价工程影响 Priority 与机制证据 Confidence；高价值低置信度先补证，禁止强行升级为已确认的产品优势。只有处置=入表才在 A/B/C/D 实际行写入 Fxxx，候选行必须保留假设、对比条件及可执行验证。处置=优先补证的高潜力候选留在本地台账并在 0-Scope 披露 LIMITED、数量和缺口；保留观察不代表无设计意义。跨专业复核从同一份证据出发，不因五种身份重复讲述同一张图。禁止新增第五张正式分析表或为了凑行数重复 Insight。

## 六、结论段写法

必须包含三类句子：

1. **这套设计的取舍主线**（一两句说出"用 A 换 B"）。
2. **哪些结论已成立**（哪些能直接用于决策）。
3. **哪些结论暂不成立、卡在哪项证据**。

不要用"整体表现优秀""具有较强竞争力"这类无证据评价。

## 七、语言编辑与交付可读性（新报告必做）

目标读者是跨专业工程师和技术负责人，他们不一定读过原始 BOM、照片或成本模型。每个条目独立阅读时应知道：哪个部件/接口、采用什么设计、为什么值得关注、在哪些条件下有效、什么仍待确认。使用自然、完整、直接的工程语言；不要写成字段清单，也不要为了简洁牺牲证据。

### 写作规则

- **语言一致**：用户指定英文则英文正文和标题，指定中文则中文正文；未指定时短英文标题 + 中文正文。现有中文页签映射、比较字段名、证据标签、成本口径、D 表前置字段是机器接口，保持原样；不要求每句中英重复。技术专名和型号保持准确。
- **题目先给发现**：短标题包含对象与关键设计特征，例如 “Ribbed bracket improves section stiffness” 仅在证据支持改善时使用；证据不足写 “Ribbed bracket for stiffness assessment”。题目后 1–2 句解释实物如何构成及关键关系，另行列证据；不在题目塞所有尺寸、编号或架构等级。
- **优点/缺点各有侧重**：以“本品：”起始，优点说相对基准的潜在/已验证收益及其原因，缺点说对应代价或限制；未验证时用 may/could/is expected to（中文“可能/预计/待验证”）并明确条件。避免只写 Better thermal performance、Higher cost、High reliability，或倒过来评价基准。
- **Insight 面向决策**：先写一项具体候选动作；再写物理或成本作用、适用条件、主要风险及可执行验证。可用 2–3 个短句表达，不强求一个句子同时塞六个字段。与优缺点列重复的机理不再完整复述；验证判据如缺目标要求，说明需先取得哪项限值。
- **D 表按操作写**：动作列使用动词 + 对象 + 接口，例如 “Locate the bracket against the housing datum.”；前置、控制、缺陷、检查与证据各放对应列。不要用 “PCB+sensor+connector+bolt+cover assembly” 代替多个独立步骤。未知的工序不写成已测事实。
- **证据与阅读层级**：在正文后用 `<br>` 分隔证据、必要参数、机器可读字段。保留现有 M/MAT/C/D、Fxxx、Record ID、原始单位、数量、精确数值、来源和不确定性。比较列的“指标/本品/基准/边界/可比性/调整/假设”、C 表“成本口径/成本引用/计算/缺口”、D 表“前置/依据/检查/首次安装”不改名、不删字段。不得把正文改成只有标签的字段串。
- **术语与数字**：首次使用可能不熟悉的缩写给全称或短解释（如 thermal interface material (TIM)）；公认型号、工程单位不用强行展开。禁止用 w/、w/o、+、箭头、斜杠连续替代动词、介词或因果关系；正常数学公式、单位 CNY/kg、部件型号、文件引用允许。数字必须交代它是什么、分母和适用范围；不要新增数值或更换精度，不能将估算改为测量或确定结论。
- **长度只是编辑目标**：一般标题 5–12 个英文词（中文同等简洁），正文每格 1–3 个完整句子；优点/缺点优先一到两句。必要的复杂技术信息可长于目标；完整源证据在本地台账或 MD 中保留。不能机械截断，不能为了凑字数删除可比性、来源或限制。

### 四表改写示例（完全虚构的通用例句，非实物发现或产品标准答案）

| 表 | 难读的写法 | 更清晰的工程表达 |
|---|---|---|
| A | Ribbed Al bracket + 4× bolt / better stiffness | The bracket uses ribs to reinforce the section and is attached by four bolts. The ribs may improve stiffness, depending on their geometry and the applied load. |
| B | Polymer 25% GF / low mass / creep risk | The bracket uses a glass-fiber-reinforced polymer. Its lower material density may reduce mass, but long-term deformation must be checked at the actual operating temperature. |
| C | 4×2.5=10 CNY / remove 2 pcs → -50% cost | The four components cost an estimated CNY 10 in total. Removing two may reduce material expenditure, but the replacement structure and assembly costs must be included before calculating net savings. |
| D | Bracket+connector+fasteners assy; QC | Locate the bracket against the housing datum before installing the connector. Confirm clearance before fastening. Record independent operations and inspection steps on separate D rows when their controls or dependencies differ. |

这些例句只演示语言。实际 A/B/C 仍分别保留比较列、优缺点主体、证据标签、成本来源和验证条件；D 仍按七列分开，不照抄虚构参数。英文示例中的潜在收益不升级为实测。把所有数字/单位/范围/置信度与初稿及原始来源核对一遍。

### 编辑和检查顺序

1. 完成实物证据、Finding、对标来源、成本及工序分析，形成事实与候选判断。
2. 对源 Markdown 逐行重写：核对每格有明确主语、动作与因果关系，去掉跨列重复；阅读一遍优缺点是否确实评价本品。保持编号、引用、数值及边界不变。
3. 导出 Excel 后运行既有门禁。其 `readability_warnings` 为非阻断编辑提示，定位可疑超长文字或符号/缩写堆砌；门禁不判定文字或工程意义的真实质量。逐条复核源 MD，必要时修改并重新导出；合理的公式、单位、引用、技术名称或长证据可保留。不要以告警数量为优化目标。
4. Excel Summary 仍使用实际行引用，优先自然完整的英文工程句，不直接复制比较基准的结构化标签。检查关键发现、风险和证据缺口有明确的决策意义。

## Engineering content within the existing columns
Do not add a fifth analysis table or extra A/B/C/D columns. Put per-metric comparability plus adjustment/assumptions in the comparison cell. Put the evidence→choice→mechanism/alternative→benefit/penalty→target candidate→test/pass-criterion chain in the insight cell. A uses function/interfaces and minimum-part candidates; B states Function/Constraints/Objective/Free variables; C links existing Part/Opportunity IDs and the common Should-Cost model or states no numerical analysis; D keeps the dependency DAG and places handling/access/error-proofing/rework/inspection in current columns. Missing target data permits only a candidate. Run benchmark_basis_check.py with --engineering-contract --finding-contract (--analysis-contract alone is diagnostic only); add --should-cost for quantified C rows; its text checks do not certify engineering truth or require fixed words in every insight. Review the actual English mechanism, target fit, tradeoff and falsifiable check.

## Offline HTML delivery (historical reference — paused)

Do not execute or require HTML/PPTX generation in current tasks. The historical interface below is retained for future development, not part of current acceptance.
Run `python tools/build_benchmark_html.py --benchmark <Benchmark.xlsx> --should-cost <Should-Cost.xlsx> --product <identity-and-scope> --out <report.html>`. Either workbook is optional, but at least one is required. Optional --explode and --vehicle-photo accept only current local PNG/JPEG/WebP (Pillow required only for images), never remote images/SVG. --insights is a JSON list of {text, refs}; refs use benchmark:A-Mech!A3 or should_cost:2-BOM!B5 and must exist. Agent writes complete English engineering sentences tied to actual cells, never edits numeric values or HTML/CSS/JS. Reference existence is validated; semantic accuracy of the rewritten sentence still needs engineering review.
Fixed template: tools/templates/benchmark.html. Shared interface: sibling .json, schema benchmark-presentation/v1; product/scope, workbook basename+SHA256, cell/row references, four-table content, all original rows, PPT_EXPORT costs/intervals/coverage and supplied insights. No new price model; PPTX untouched. Cost data comes from Excel cached values. The parser reconciles every boundary/contribution flag, Base×Qty and Low/High amounts, reference/reserve treatment, physical-row coverage, required/reference missing counts and all necessary VA scenarios against PPT_EXPORT. Missing/error/nonfinite caches or inconsistent rows suppress cost charts; status is unavailable rather than a validated partial subtotal. A genuine partial subtotal must pass the same row/VA checks. Recalculate and save after edits. Cache freshness cannot be proven; recalculate after any edit.
Eight numbered analysis sections always appear in the prescribed order. Missing analysis/image stays visibly not provided. BOM/process evidence expands without truncation. Search filters tables; responsive tables scroll; print expands evidence. Local CSS/JS only, restrictive CSP, HTML/JSON escaping, no external runtime/network. No PDF is produced automatically.
Synthetic examples: tests/fixtures/system/*-benchmark.md and *-bom/*-prices.csv. Generate Excel with export_report.py and v1x, then HTML. Fresh openpyxl workbooks have no formula cache: this is intentionally reported as unavailable until Excel recalculates. tests/test_system_html.py separately constructs literal synthetic cached-contract workbooks to verify numeric extraction without claiming Excel recalculation. Do not use those constants as production pricing.

Workbook identity: Should-Cost core properties identifier/subject carry product_id/scope_id from src_names (display --product is not an identity fallback). Benchmark 0-Scope accepts explicit Product ID and Scope ID as label/value cells or single-line label: value. Two supplied known identities/scopes must match or report generation fails. Missing metadata is prominently unverified, never inferred from filenames. These identifiers are analysis inputs, not new cost parameters.

Summary presents readable PPC/coverage/confidence KPIs and a few complete engineering findings; source tables remain in the dedicated sections/evidence expansions. KPI labels carry CNY/unit or percentages, never raw export keys. Reproduce the stronger multi-part test with `python tests/test_review_integration.py --out <local-output> --excel`: each of the two fictional assemblies has six positions, a purchased parent/reference child and mixed M1/M2/M4/M5. Synthetic M1/M4 inputs are test facts, not actual market quotations.

正式 CLI 身份调用：`python tools/build_should_cost_workbook_v1x.py --bom <bom.csv> --out <cost.xlsx> --product <display-name> --product-id <Product-ID> --scope-id <Scope-ID>`。0-Scope 使用上方骨架的同一对明文字段，再由 `export_report.py <benchmark.md> --xlsx <benchmark.xlsx> --alias-names` 导出。旧输入可不传身份，但报告标未核实。未知身份时删相应模板行，不能保留尖括号占位符或把 unknown 当已核实ID。

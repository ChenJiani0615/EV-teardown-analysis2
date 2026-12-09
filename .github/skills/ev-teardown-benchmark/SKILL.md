---
name: ev-teardown-benchmark
description: "从汽车电子总成拆解照片、零件清单和工程资料做数据核查、机械/材料/成本构成/总装工艺四表、逐件 Should-Cost 与总成价格区间。适用于逆变器、OBC、DC-DC、电驱、BMS、域控等；按用户诉求选分析路径。"
---

# EV teardown benchmark

## 0. 启动版本预检（必须首先执行，失败则禁止正式分析）

**本节优先于一切业务操作**，适用于清单核查、Finding Discovery、四表、Should-Cost、PPT 以及中断后的恢复。比格在读取公司拆解资料或调用任何分析生成器前，必须先确认“当前实际加载的 Skill”与 GitHub 正式**开发分支 `ChenJiani0615/EV-teardown-analysis2` 的 `dev/benchmark-html` 最新提交**完全一致。仓库的默认 `main` 不视为本轮最新版。禁止根据记忆、文件名、仓库目录存在或历史检查结果直接宣称已更新。

1. 从运行器当前会话实际取得**已加载 SKILL.md 的绝对路径**；必须区分工作区 `.github/skills/...` 与用户级 `~/.copilot/skills/...` 等副本，禁止凭猜测填一个看似正确的路径。无法确认当前实际加载路径，直接报告“UNVERIFIED”，停止正式执行。
2. 在完整项目根目录调用以下**只读**脚本；若加载的是用户级副本，将 `--active-skill` 指向**真实加载路径**，不是随意指向项目目录。Git clone 安装会核对远端实时分支提交 SHA、本地 HEAD、仓库文件以及已加载 Skill 的所有 Markdown/脚本；GitHub 分支 ZIP 解压安装会通过只读 GitHub API 核对远端 HEAD 与文件 Git Blob SHA。两种模式都检查 `tools`、价格目录、运行依赖和 Skill Reference 的实际文件内容，禁止把仅一致的 `SKILL.md` 当作整个工作流已更新。

```bash
python .github/skills/ev-teardown-benchmark/scripts/verify_skill_version.py --repo-root . --active-skill .github/skills/ev-teardown-benchmark/SKILL.md --json
```

3. **只允许脚本退出码为 0 且 JSON `status` 为 `VERIFIED_LATEST` 时继续。** 记录 `branch`、`remote_commit`、`local_commit`（ZIP 可无）、`installation_mode`、`active_skill_path`、核对文件数和预检时间；在实际加载的 SKILL.md 中重新阅读本版流程，不得沿用之前会话缓存的旧规则。只有代码指向本次提交并通过字节校验，才能开始业务处理。该结果只能说明运行文件版本正确，不能证明 Agent 真实遵守流程。
4. 返回 `OUTDATED` / `MISMATCH` / `WRONG_REPOSITORY` / `UNVERIFIED` 时，**立即停止正式分析和最终交付**，说明版本、实际路径、差异文件或网络/权限原因。不得自行 `git pull`、覆盖本地改动、改用 `main`、用缓存的远端 SHA 冒充最新、编辑校验文件绕过，或把“核对失败”标为通过。需经用户或获准环境管理员更新项目/Skill、重新加载运行器并重跑预检；没有网络访问时诚实报告“无法核实最新”，不能把本地提交当远端最新。
5. 每个**新任务**、**中断/上下文压缩后恢复**、**Skill/仓库被更新**、**切换项目或运行器**时都重做版本预检。继续同一任务时仍复用原本 evidence/discovery 台账；版本更新不允许自动覆盖分析证据或重新 index。切换版本后还要重新运行相应的 Finding、成本及 PPT 门禁。

注意：若运行器实际加载的是旧版 Skill，它可能根本看不到本节。因此首次迁移时应在比格的项目级启动指令中明确要求先运行以上脚本，并由运行器给出实际加载的 Skill 路径；仅在最新版 Skill 内写规则，不能技术上保证旧版 Agent 自动遵循。

## 选择工作路径

只执行用户需要的路径；共享一份件号与证据主表。输出格式不决定分析范围。四表与成本表共同交付时，先确定同一对 Product ID / Scope ID：在 Benchmark 的 0-Scope 明文记录，并向正式 v1x CLI 传 --product-id / --scope-id；--product 仅为显示名称。身份确实未知时省略相应字段/参数，联合交付门禁不得宣称身份已核实，不用文件名或占位符冒充身份。

| 诉求 | 工作 | 默认交付 |
|---|---|---|
| 数据质量、质量占比、父子件或字段核对 | 清单核查 | 核查结果与问题清单 |
| 工程对标和设计启发 | 四表分析 | xlsx（一页签一表）+ Markdown 源文件 |
| 单件或总成成本、敏感性、降本 | Should-Cost | 可复算 xlsx |
| 汇报 | 先确定所需分析，再按固定模板排版 | Excel + Markdown；HTML 暂停，PPTX 仅按用户明确要求开展原型开发 |

已有资料能确定对象时直接工作。车型、年款、配置、桥位、总成边界中缺少某项，记录未知及受影响的结论；只有它阻止计算或识别时才询问。无照片可做清单与价格分析，无报价可做明确标注的估算。输入和输出不要求同时包含四表与 Should-Cost。

## 共用的证据主表

以 `Record ID`（历史唯一件号可沿用 `CS Part`）为位置主键保留原始字段、父件、数量、数量口径、质量、材料、尺寸、接口数、照片/裁切位置、出处与版本。原始事实、人工工程输入、推断、未知分列记录。父子层级不得展平后丢失；数量为空、零或异常时保留原值并标记暂定数量，不能无提示地当 1。`Number of Interface` 是接口数，不能直接当紧固点或螺钉数。证据细则见 [evidence-rules.md](./references/evidence-rules.md)，映射见 [part-mapping.md](./references/part-mapping.md)。

有清单时先运行：

```bash
python .github/skills/ev-teardown-benchmark/scripts/part_table_check.py <清单.csv|xlsx>
```

核对重复件号、父子合计、件重与总重、单位、材料和尺寸异常。原始宽表使用现有 `tools/build_leaf_list.py`，不要另写临时提取器；先核对 Part Weight 是单件还是整行合计，用 `--part-weight-basis per-unit|row-total` 明示（混合口径用位置级 overrides）。输出 Part Weight 统一为单件质量，Raw 字段保留源值；有独立螺钉记录且证据证实重复时才用 `--fastener-weight-role reference --mass-evidence <本地证据>`，否则标 unresolved，不能假定重量闭合。缺重、未知包含关系及原始数量保留并披露。未展开外购总成使用交付价时不得再加内部件价；若需改选采购层级，先明确边界及证据，不能自动展平或切换。未经实测的空字段保持未知。若主表缺源数据，记录来源缺口并继续能完成的分析。

## 四表分析

先画出本产品已被证据支持的功能路径、器件集成层级与关键连接，再按下列主题选有决策价值的设计点：

- A 机械：封装、定位、压紧、密封、冷却、母排及可制造性。
- B 材料：材料牌号、复合结构、热/电/腐蚀要求和替代条件。
- C 成本构成：先定位成本驱动；联合交付时先完成并重算同范围 Should-Cost，再用实物 BOM、工序、机会及敏感性数据分析 C 表，估价不冒充报价。无数值依据时只写定性方向和缺口。
- D 总装工艺：按实际装配对象、物理接口和操作拆分，检查定位/连接/紧固/固化/密封/检验及可返修性；只在前置、控制点和验证方法确实相同的情况下合并。用依赖关系排顺序；未知顺序标为候选路线，不写成实测产线。

每个设计点写：本产品可核对事实 → 机制推断及替代解释 → 可比方案与适用条件 → 利弊 → 可验证启发。A/B/C 在撰写比较基准前实际查询获准本地案例和公开非敏感通用规格的 OEM/Tier-1 产品、技术资料或已验证应用；按 benchmark-sources.md 记录取证结果及失败原因，不能只凭模型先验直接填满。若检索不可用或无可比证据，仍交候选路线/阶段性对标，并在结论明示未经核验；结构门禁通过不等于工程验证通过。假设不能写成已证实结论，冷板投影面积与 TIM 接触面积是不同物理量，不能据面积不等判定互斥冷却路线；任何数量/质量/几何关系仅在有明确物理模型与边界时用于推断。比较列称“可比方案／比较基准”；单一案例不得写“业界通用”。区分产品实物、供应商资料、行业方案和模型先验；资料链接、发布时间、规格与产品适配性应可追溯。关键结论要能回到件号/照片/字段；质量、外包络体积、接口数不能单独证明内部流道、壁厚、耐压、螺钉数、工时或模具数量。参考 [benchmark-sources.md](./references/benchmark-sources.md)、[architecture-discovery.md](./references/architecture-discovery.md)、[output-template.md](./references/output-template.md)。

### 四表工程分析契约
详细规则、示例和写法以 [output-template.md](./references/output-template.md) 为准。A/B/C 的优点、缺点都评价本次被拆产品（单元格以“本品：”起始），比较基准始终是外部路线。按具体指标检查本品与基准的各自条件，缺条件就降为不可比或候选；不能给无法证实的性能、成本排序。每条比较在 0-Scope 单独写“行号 检索：查询词；渠道；所查来源及日期/失败原因；适配结果”，沿用本地取证，不公开内部资料。A 分析功能与接口、载荷/热/电路径、装配与维修；B 用材料的功能、约束、目标、可调整变量与失效机制筛选候选；C 明确相同采购/成本边界及实际成本引用；D 用前置依据、工艺控制和缺陷检查支撑顺序。Insight 必须明确动作、物理或成本机制、预期效果、成立条件、代价和可验证的验收指标；不按关键词堆砌。模型先验披露应在写结论时完成。该契约检查结构与引用，不证明实际工程判断正确。

### Finding Discovery（四表前必须执行）
按 [finding-discovery.md](./references/finding-discovery.md) 建立本次任务的本地照片索引、接口面、功能路径与 Finding 台账；不要读取历史产品标准答案代替本轮发现。**优化后的执行顺序必须是候选发现 → 价值分诊 → 多专业复审 → Insight 生成。** 在照片/功能路径分析中先登记所有有证据的结构、接口、异常与待解释特征，不根据零件重量、造价或“看起来创新”提前淘汰。独立评估 Priority（对工程决策的潜在影响）和 Confidence（当前证据对机制/用途的支持度）：高优先级、低置信度是合法且重要的组合，应优先补证。所有候选保留稳定 Fxxx ID；只把证据和条件足以支持表达的候选写入四表；不为凑表格数目强行转为已确认 Finding。两种评估维度、价值轴与处置规则见 finding-discovery.md 第 3 节。所有照片先逐批看索引页，再打开适用关键接口面的原图；有价值的局部区域用原生像素裁切。复用 `surface_scan.py probe` 作周期性咨询而非功能分类。不能因无比例尺、质量低或无独立件号而忽略可见特征；不清晰就标无法判定。完整覆盖是执行要求，发现多少创新不设最低数量。三层 Finding（architecture/component/feature）均需检查，重要发现按物理机制和决策价值筛选，不按质量排序。用路径证据与替代解释核验宏观架构，按表面实际对合对象调用机理库，避免把一个纹理、一个材料或尺寸直接推成确定的设计意图。

```bash
python .github/skills/ev-teardown-benchmark/scripts/surface_scan.py index --photos <本地原图目录> --out-dir <新的本地发现目录> --product-id <产品ID> --scope-id <范围ID>
python .github/skills/ev-teardown-benchmark/scripts/surface_scan.py crop --discovery <发现目录> --photo-root <原图目录> --photo-id <Photo ID> --box <x0,y0,x1,y1>
python .github/skills/ev-teardown-benchmark/scripts/surface_scan.py discovery-check --discovery <发现目录> --photo-root <原图目录>
```

**读图必须分批、落盘、自动推进（可断点恢复）**：index 仅在本次任务首次执行，续跑必须复用同一发现目录与 Photo ID，禁止重新 index 覆盖已保存结果。先逐页看现有 overview（每页 12 张缩略图），再按待复核原图队列每批最多 10 张，复杂图或工具压力大时缩至 3–5 张甚至逐张；单页 overview 是一个预览批次，不一次打开全部原图。每张成功判读后尽快保存，最迟每批完成前将实际 Status、Record IDs、View、Reason 及相关表面/路径/Finding 记录写回现有 CSV；以 photo-index.csv 为进度真源，overview 已看但须原图复核的行在 Reason 中保留 `DETAIL-PENDING: <理由>`，不得当作完成。保存后检查 CSV 可读、ID 未重复，记录本次已完成和剩余队列；同一执行会话仍有工具能力时直接继续下一批，不把批次边界当作用户确认点。单图失败先减小批次、尝试一次合规重读或原生裁切；仍无法访问，记录原因、保留未完成或确实不可读状态，继续其他图。遇上下文压缩、工具次数限制或会话中断，恢复后先读 discovery.json、photo-index.csv 与已有台账，核对 Product ID/Scope ID、照片路径和哈希，按未完成队列续读，不重做已完成的图片。无法继续调用工具时保存检查点并明确待处理项；不得声称后台自动恢复。详细操作见 finding-discovery.md 第 1.1 节。只有所有照片明确处理且关键原图复核队列清空（真实不可访问须披露 LIMITED），才进入最终跨图整合、discovery-check 与四表写作。

index 后必须实际判读、填写台账，再运行 discovery-check；命令成功不等于照片已查看。无照片使用 `index --no-photo --reason <明确原因> --out-dir <发现目录>`（可同时传显式身份）；此时检查和后续门禁省略 --photo-root，仍需完成适用功能路径和三层分析。缺图、候选路线等限制写入 0-Scope。所有发现保留稳定的 Fxxx ID，不增加第五张分析表。只有 Reason 中标记为“处置：入表”的记录需要映射 M/MAT/C/D 编号行；高潜在影响但证据不足的候选允许“处置：优先补证”并保留在本地台账，不得为通过门禁虚构四表结论。存在未决候选时 0-Scope 披露 Finding Discovery: LIMITED；高优先补证队列非空时加 Finding Backlog: high-pending=N; next: <真实补证动作>，N 与 discovery-check 统计一致。台账及原图仅存获准本地环境。

四表写完导出后运行门禁；新报告的 --finding-contract 同时启用四表工程分析契约。它检查本品评价主体、指标可比性、逐行检索记录、成本引用、工序前置与检查方式、模型先验披露和 Finding 追溯。联合交付时附 --should-cost reports/<产品>_ShouldCost.xlsx（已重算），只有四表时不传，C 表不能伪造数值。D 表顺序列用 `前置：无`、`前置：D01,D02` 或 `前置：未知；候选路线`。把本次被拆总成专属的车型、件号前缀写进一行一个 token 的文件，用 `--ref-sample` 防止本产品被写成比较基准；没有专属 token 时须人工核对该项：

```bash
python .github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py <四表.xlsx> --ref-sample <本产品-token.txt> --engineering-contract --finding-contract --discovery <发现目录> --photo-root <原图目录> [--should-cost reports/<产品>_ShouldCost.xlsx]
```

四表初稿完成后、导出 Excel 前必须按 output-template.md 的“语言编辑与交付可读性”完成一次逐行编辑：先说发现与工程意义，再说具体机制、条件和证据；同一表使用用户指定的正文语言（未指定时中文正文配短英文标题），保留门禁字段、编号和精确数值。严禁把 BOM 字段、缩写串、公式或标签串直接拼成分析文字。导出后查看门禁的 readability_warnings，并逐条判断是否需重写源 MD；必要的技术长文可保留，禁止为消除告警删数据。重新导出并复查工程与 Finding 门禁。结论按证据等级给，不把本产品的一处观察推广为行业规律。优先列能改变方案选择的补证项；表格完整格式与限制见 [output-template.md](./references/output-template.md)。

当前正式交付仅 Excel 与 Markdown，统一保存在仓库根目录 reports/<本次任务目录>/。同一任务共用该目录，不同产品/范围/版本使用不同目录。首次生成不覆盖既有文件；确认更新同一任务才显式 --overwrite。追加模式必须指向 reports 内实际既有工作簿，不按文件名猜测。中间数据和照片不放入交付目录，不上传真实结果。用短 ASCII 表名（`0-Scope`/`A-Mech`/`B-Material`/`C-Cost`/`D-Process`/`E-Conclusion`/`F-Requests`），中文长标题会被 31 字符截断并切开汉字：

```bash
python tools/export_report.py <四表.md> --xlsx reports/<任务目录>/Benchmark.xlsx --alias-names
```

与 Should-Cost 工作簿合成一个交付件时追加上去，前缀避免与 7 表重名：

```bash
python tools/export_report.py <四表.md> --append-to reports/<任务目录>/Should-Cost.xlsx --sheet-prefix 8-Bench- --alias-names
```

交付前用 Excel 打开回算一遍：页签齐全、无 `#REF!`/`#VALUE!`、列宽未把内容压成 `####`。Excel 样式由生成器统一控制，不让 Agent 手工改公式、列顺序或页签。A/B/C/D 表每格优先用简短完整句，先结论再原因与条件，题目、正文和证据可用 `<br>` 分行；保留现有编号、比较字段、来源标签及 C 表成本引用。避免重复叙述、长串缩写和将原始证据全文塞入单元格；重要事实与缺口保留，长证据明示本地引用，完整内容保留在 MD 或证据台账。

## Should-Cost

**目标：每个实物零件有 Low/Base/High 数值单价，另给总成 Low/Base/High。** `M1` 取证价，`M2` 自制件材料影子成本，`M3` 可比校准，`M4` 有来源的目录区间，`M5` 粗估或暂估代理（含带推导的工程估价输入与目录代理包络）。目录优先于临时上网搜索，路径为 `data/benchmark/benchmark-price-catalog-v1x.csv`；高金额、宽区间、弱匹配件才定向检索；永久目录只经工程审核后更新，不将单次 M5 写入永久库。目录记录来源、日期、Price Year、适用规格与采购口径。混合年份且无调整依据时保持逐行年份，不宣称全部价格同年可比。

**Agent 自主估价工作流（P0-1，默认由 Agent 完成，不把常规目录缺失转交用户）**：

1. 初次生成：跑生成器，读 `4-Summary` 成本覆盖缺口块与 `2-BOM` 的 `未定价`/弱匹配行。
2. 识别功能与采购对象：对每个缺价、弱匹配、高影响件，根据本次 BOM 的件名、材料、接口、上下文判断它是什么功能件、采购对象是什么。
3. 定向检索：仅对缺价、弱匹配及高影响件做外部检索（只查通用非敏感规格与公开价签，按公司政策）；目录优先于临时搜索。
4. 无可用报价时生成 M5 估价：基于结构、规格、材料、工艺及**有说明的规划假设**，给出 Low/Base/High 与推导说明。
5. 通过既有 `--prices` / `--attrs` 输入回填（不新增生成器、模块或产品专用脚本）：带推导的估价写进 `--prices`，新任务必须使用 `--strict-m5`；`Price Type=Parametric Estimate` 或 `Unsupported Assumption`，显式 Base、采购量、`M5 Model`、`M5 Breakdown`（每项三场景、来源、计算）必填，按 process-cost-models.md 复算。禁止旧 Class A–E、质量轴兜底或另写估价脚本绕过正式生成器。冷板按独立流道/连接/检测模型估价，不套母排成品价格。
6. 重跑生成器并校验：覆盖率、完整性、`Fit Check`、方法占比。
7. 交付：存在未补价件时只能交阶段性结果并明说，不作为正常完成态；没有合理依据时明确说明缺什么信息，仅在极端情况下请求人工确认，**不伪造价格**。

Python 联网与模型 API 均不需要；估价是 Agent 在会话内完成的推理工作，`--prices` 只是回填通道。

取价顺序为有效 M1 → 明确自制 M2 → 合格 M3/M4 → 本次有推导 M5 → 经过同一目录门禁的 M5。每个候选均验证有限正数及 Low ≤ Base ≤ High、证据、单位、交付边界、采购量和年份；显式合法 Base 保留。电子功能件不得用主材 kg 价替代成品。M2 分层使用非负有限的单件净材料质量；已知单件净重时与分层合计核对（筛查公差 max(1mg,1%净重)，非测量标准）。不闭合不自动缩放、不采用该 M2，保留缺口并按既有证据链补价；净重未知的分层估价明确未核验质量闭合。严格 M5 识别明确功能件的实际对象与适用模型，机械附件不按父级名称误判。名称仅辅助匹配，禁止 token→by_key 绕过 Species/Required Attribute/Use。目录不足时执行上述补价闭环；工程模型和输入例见 [process-cost-models.md](./references/process-cost-models.md)。

缺价单价留空并进入 Agent 补价队列。全实物覆盖与应计入件覆盖分开；参考件缺价不单独阻断 PPC，必要 MAT/VA 无有效数字才是 partial。质量覆盖按明确物理边界、净重×数量核算，未知包含关系或零分母显示未知，不是成本覆盖。仅有明确同规格成套构成、件数及报价/可比证据时换算单件；目录 CNY/set 不自动转换。

`M3` 要实际核对可比件的功能、规格、数量、年份与交付范围；属性表需有 `fit_check=pass`、`fit_function`、`fit_spec`、`fit_volume`、`fit_year`、`fit_scope`、`fit_evidence`，缺项则降为 M5。`M2` 必须有材料单价不确定区间，并另计其加工；其它交付价已含供应商加工，不再生成同一工序。价格方法与完整区间不因 Base 值存在而丢失。

**`--prices` 证据输入**：M1 需要报价/合同/发票类型、出处、日期、采购量和交付范围；旧文件也须有可识别报价依据，不能默认 M1。Comparable Market Price 经完整 Fit Check 为 M3，否则仅在有解释的工程估价输入下使用 M5；未知类型拒绝。Parametric Estimate/Unsupported Assumption 须有真实推导、日期、交付边界；标 M5。Basis Unit 默认为兼容历史的 CNY/piece，非件价不擅自转换。过期/拒绝/作废状态不参与。详见 Reference 输入示例。

父件和子件都展示参考单价，但汇总只计一层。默认父件总成价计入、子件不计；若按展开件汇总，明确切换计入口径。**父子边界不自动切换（P0-4/D5）**：三个语义分开维护——「应计入」（业务选定的采购/成本边界）、「有有效价格」（L/B/H 齐全）、「当前有金额贡献」（应计入且有价）；缺价不得把件从应计入分母里移走。父件有价且选定父口径时，参考子件仍需规划参考价，但子件缺价不阻断 PPC 完整性（全实物行覆盖单独披露）；父缺价而子有价也不自动展开并认定完整。数量口径必须是每台/每总成；缺数量可以暂定 1 以给规划数字，需单列数量假设与敏感性。父级数量暂估传播至每父件换算的子件；应计入行存在暂估数量时 Summary 明示仅供规划，不把 100% 出价覆盖率当作已确认总成数量。默认拆解完整，不使用比例预留。历史 RESERVE 行固定为零，只为兼容旧导出；有证据的遗漏物料另列实物 BOM 并估价，已包含在外购总成交付价中的物料不得重复计入。不明确的遗漏只披露，不按历史比例补足；制造损耗与工序耗材单独建模。**重量闭合与价格闭合分别检查、互不替代**（去重口径与显式摆列法见 [workbook-spec.md](./references/workbook-spec.md)），质量闭合通过不代表价格已验证。

`PPC = MAT + VA` 是成本估算口径，不是 OEM 报价。`VA = 已建工序成本 + 未建工序部分 MAT × k`；`k` 已含 MOH，MOH 只能作为 VA 内部拆分，不能再加一次。工装、设备折旧、采购件交付价各只计一次。Low/Base/High 分别传播到总成；记录数量、年产量、良率、材料单价、目录匹配对结果的敏感性。口径见 [workbook-spec.md](./references/workbook-spec.md)、[process-cost-models.md](./references/process-cost-models.md)、[calibration-benchmark.md](./references/calibration-benchmark.md)。

拿不到报价时执行七步补价闭环，工程方法以 process-cost-models.md 为权威。极端缺乏依据时只交阶段性 partial，不以总成反推或无关类别数字填满。外协单独标 Site 与计价基数；供应商交付价的加工不得重复进本厂 VA。

计算类硬约束：当前工序累计按串联报废传播上游成本，终工序成本乘每总成数量；Low/High 的 k 使用各自 MAT 基数。工序区间系数须有明确场景依据，未提供则如实披露未建模不确定性。费率含项、外协、净耗/损耗及尚未接入的工装/模穴参数见 [process-cost-models.md](./references/process-cost-models.md)。不改 PPC 定义，利润、税费和 SG&A 不默认纳入。

在仓库根目录运行生成器：

```bash
python tools/build_should_cost_workbook_v1x.py --bom <叶件.csv> --out reports/<任务目录>/Should-Cost.xlsx [--attrs <属性.csv>] [--prices <取证价.csv>] [--product <产品名>] [--product-id <显式产品ID>] [--scope-id <显式范围ID>] --strict-m5
```

交付时把**价格完整性**与**可信度**分开：Agent 按自主估价工作流补价后，应计入件出价覆盖率目标是 **100%**；必须单列 M5 与预留金额占比、**未定价件数与按质量计的覆盖率（物理层级，非成本口径）**、关键件的取价等级、区间宽度、数量假设、Top-N 排名在 Low/High 下是否稳定。有应计入件缺有效区间或必要 VA 不可用时总成只能是**不完整 PPC**，不得描述成完整 PPC。M5 占比高时可以给总成规划区间，但不把单件排序写成确定结论。需要对外报价时另建 SG&A、利润、税费等桥接，不混进 PPC。生成器与目录是实际执行口径；若文档与代码冲突，先核对并修复两者。

交付里必须有**"哪个缺失数据最值得进一步追"**——按 `(High − Low) × Qty` 降序给前几项，写明追什么证据能收窄多少。这通常比成本数字本身更有用，不要只交金额不交排序。口径与降级路径见 [workbook-spec.md](./references/workbook-spec.md)、[process-cost-models.md](./references/process-cost-models.md)、[calibration-benchmark.md](./references/calibration-benchmark.md)。

## 交付检查

1. 核对件号、数量、层级和证据主表；每个事实/推断可回溯。
2. 四表核对比较对象、来源、因果边界、工艺先后；新分析必须完成 Finding Discovery 台账与 --finding-contract 门禁，结构合规不代表发现质量通过；交付的 xlsx 与 md 源文件同源，不各自手改。
3. 成本表核对每个实物件 Low/Base/High、计入层级、自动预留为零、`PPC=MAT+VA`、区间与透视闭合差；已选 L0 的每个必要工序必须有效，缺节拍/费率/上游累计时标工序未完成，不自动转 L2。BOM 单价手改无效后，核对对应工序已退出贡献。
4. Should-Cost 生成后及每次编辑后，必须本地 Excel 完整重算并保存（COM CalculateFullRebuild 或 Excel 完整重算）；扫描错误格和缺缓存。核对 BOM、VA、PPC、M5 占比、零额预留及数量假设。HTML 暂停；PPTX 仅按用户明确要求开展原型开发，保留历史代码，不作为本阶段默认交付。


## PPT 原型开发（仅用户明确要求时）
当前默认交付仍为 Excel/Markdown，HTML 暂停。PPT 已建立无历史产品内容的空白版式、Excel → presentation-data.json → presentation-plan.json 的独立接口及通用原生 PPTX 审阅稿生成器。仅用户明确要求时，按 [presentation-interface.md](../../../tools/templates/pptx/presentation-interface.md) 提取已验收 Excel、编辑计划、校验并调用 tools/build_presentation.py。比格仅编辑计划文案，不手写数值卡、图表、坐标或 Shape ID，不直接编辑历史 PPT。程序生成完整八章节与封面，自动分页，超长分析行切换整宽详情页；保留行号、证据、缺图和成本边界。PPTX、manifest 与独立质量检查 JSON 均留在 reports/本任务目录。生成后必须运行 tools/validate_presentation.py，按接口说明核验保存后的实际文件；FAIL 阻断交付，修正源数据/文案/生成器后重新生成，不修改 manifest 绕过检查。STRUCTURAL_PASS_REVIEW_REQUIRED 仅表示结构与估算版式检查通过，仍须目标 PowerPoint 实际逐页审阅与工程审核。严禁调用旧产品专属生成脚本或默认示例数据；当前仍为审阅稿，需实际 PowerPoint 逐页检查和工程审核，尚不作为默认正式交付。

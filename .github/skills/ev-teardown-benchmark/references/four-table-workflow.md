# 四表与导出执行细则

## 四表分析

先画出本产品已被证据支持的功能路径、器件集成层级与关键连接，再按下列主题选有决策价值的设计点：

- A 机械：封装、定位、压紧、密封、冷却、母排及可制造性。
- B 材料：材料牌号、复合结构、热/电/腐蚀要求和替代条件。
- C 成本构成：先定位成本驱动；联合交付时先完成并重算同范围 Should-Cost，再用实物 BOM、工序、机会及敏感性数据分析 C 表，估价不冒充报价。无数值依据时只写定性方向和缺口。
- D 总装工艺：按实际装配对象、物理接口和操作拆分，检查定位/连接/紧固/固化/密封/检验及可返修性；只在前置、控制点和验证方法确实相同的情况下合并。用依赖关系排顺序；未知顺序标为候选路线，不写成实测产线。

每个设计点写：本产品可核对事实 → 机制推断及替代解释 → 可比方案与适用条件 → 利弊 → 可验证启发。A/B/C 在撰写比较基准前实际查询获准本地案例和公开非敏感通用规格的 OEM/Tier-1 产品、技术资料或已验证应用；按 benchmark-sources.md 记录取证结果及失败原因，不能只凭模型先验直接填满。若检索不可用或无可比证据，仍交候选路线/阶段性对标，并在结论明示未经核验；结构门禁通过不等于工程验证通过。假设不能写成已证实结论，冷板投影面积与 TIM 接触面积是不同物理量，不能据面积不等判定互斥冷却路线；任何数量/质量/几何关系仅在有明确物理模型与边界时用于推断。比较列称“可比方案／比较基准”；单一案例不得写“业界通用”。区分产品实物、供应商资料、行业方案和模型先验；资料链接、发布时间、规格与产品适配性应可追溯。关键结论要能回到件号/照片/字段；质量、外包络体积、接口数不能单独证明内部流道、壁厚、耐压、螺钉数、工时或模具数量。参考 [benchmark-sources.md](./benchmark-sources.md)、[architecture-discovery.md](./architecture-discovery.md)、[output-template.md](./output-template.md)。

### 四表工程分析契约
详细规则、示例和写法以 [output-template.md](./output-template.md) 为准。A/B/C 的优点、缺点都评价本次被拆产品（单元格以“本品：”起始），比较基准始终是外部路线。按具体指标检查本品与基准的各自条件，缺条件就降为不可比或候选；不能给无法证实的性能、成本排序。每条比较在 0-Scope 单独写“行号 检索：查询词；渠道；所查来源及日期/失败原因；适配结果”，沿用本地取证，不公开内部资料。A 分析功能与接口、载荷/热/电路径、装配与维修；B 用材料的功能、约束、目标、可调整变量与失效机制筛选候选；C 明确相同采购/成本边界及实际成本引用；D 用前置依据、工艺控制和缺陷检查支撑顺序。Insight 必须明确动作、物理或成本机制、预期效果、成立条件、代价和可验证的验收指标；不按关键词堆砌。模型先验披露应在写结论时完成。该契约检查结构与引用，不证明实际工程判断正确。

按 [finding-discovery.md](./finding-discovery.md) 建立本次任务的本地照片索引、接口面、功能路径与 Finding 台账；不要读取历史产品标准答案代替本轮发现。**优化后的执行顺序必须是候选发现 → 价值分诊 → 多专业复审 → Insight 生成。** 在照片/功能路径分析中先登记所有有证据的结构、接口、异常与待解释特征，不根据零件重量、造价或“看起来创新”提前淘汰。独立评估 Priority（对工程决策的潜在影响）和 Confidence（当前证据对机制/用途的支持度）：高优先级、低置信度是合法且重要的组合，应优先补证。所有候选保留稳定 Fxxx ID；只把证据和条件足以支持表达的候选写入四表；不为凑表格数目强行转为已确认 Finding。两种评估维度、价值轴与处置规则见 finding-discovery.md 第 3 节。所有照片先逐批看索引页，再按视觉阶段要求打开所有可读原图；有价值的局部区域用原生像素裁切。复用 `surface_scan.py probe` 作周期性咨询而非功能分类。不能因无比例尺、质量低或无独立件号而忽略可见特征；不清晰就标无法判定。完整覆盖是执行要求，发现多少创新不设最低数量。三层 Finding（architecture/component/feature）均需检查，重要发现按物理机制和决策价值筛选，不按质量排序。用路径证据与替代解释核验宏观架构，按表面实际对合对象调用机理库，避免把一个纹理、一个材料或尺寸直接推成确定的设计意图。
index 后必须实际判读、填写台账，再运行 discovery-check；命令成功不等于照片已查看。无照片使用 `index --no-photo --reason <明确原因> --out-dir <发现目录>`（可同时传显式身份）；此时检查和后续门禁省略 --photo-root，仍需完成适用功能路径和三层分析。缺图、候选路线等限制写入 0-Scope。所有发现保留稳定的 Fxxx ID，不增加第五张分析表。只有 Reason 中标记为“处置：入表”的记录需要映射 M/MAT/C/D 编号行；高潜在影响但证据不足的候选允许“处置：优先补证”并保留在本地台账，不得为通过门禁虚构四表结论。存在未决候选时 0-Scope 披露 Finding Discovery: LIMITED；高优先补证队列非空时加 Finding Backlog: high-pending=N; next: <真实补证动作>，N 与 discovery-check 统计一致。台账及原图仅存获准本地环境。

四表写完导出后运行门禁；新报告的 --finding-contract 同时启用四表工程分析契约。它检查本品评价主体、指标可比性、逐行检索记录、成本引用、工序前置与检查方式、模型先验披露和 Finding 追溯。联合交付时附 --should-cost reports/<产品>_ShouldCost.xlsx（已重算），只有四表时不传，C 表不能伪造数值。D 表顺序列用 `前置：无`、`前置：D01,D02` 或 `前置：未知；候选路线`。把本次被拆总成专属的车型、件号前缀写进一行一个 token 的文件，用 `--ref-sample` 防止本产品被写成比较基准；没有专属 token 时须人工核对该项：

```bash
python .github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py <四表.xlsx> --ref-sample <本产品-token.txt> --engineering-contract --finding-contract --discovery <发现目录> --photo-root <原图目录> [--should-cost reports/<产品>_ShouldCost.xlsx]
```

四表初稿完成后、导出 Excel 前必须按 output-template.md 的“语言编辑与交付可读性”完成一次逐行编辑：先说发现与工程意义，再说具体机制、条件和证据；同一表使用用户指定的正文语言（未指定时中文正文配短英文标题），保留门禁字段、编号和精确数值。严禁把 BOM 字段、缩写串、公式或标签串直接拼成分析文字。导出后查看门禁的 readability_warnings，并逐条判断是否需重写源 MD；必要的技术长文可保留，禁止为消除告警删数据。重新导出并复查工程与 Finding 门禁。结论按证据等级给，不把本产品的一处观察推广为行业规律。优先列能改变方案选择的补证项；表格完整格式与限制见 [output-template.md](./output-template.md)。

当前正式交付仅 Excel 与 Markdown，统一保存在仓库根目录 reports/<本次任务目录>/。同一任务共用该目录，不同产品/范围/版本使用不同目录。首次生成不覆盖既有文件；确认更新同一任务才显式 --overwrite。追加模式必须指向 reports 内实际既有工作簿，不按文件名猜测。中间数据和照片不放入交付目录，不上传真实结果。用短 ASCII 表名（`0-Scope`/`A-Mech`/`B-Material`/`C-Cost`/`D-Process`/`E-Conclusion`/`F-Requests`），中文长标题会被 31 字符截断并切开汉字：

```bash
python tools/export_report.py <四表.md> --active-skill <实际加载的SKILL.md> --discovery <发现目录> --photo-root <照片根目录> --ref-sample <本产品-token.txt> --xlsx reports/<任务目录>/Benchmark.xlsx --alias-names
```

无照片且确属无图分析时以 --limited-no-photo 替换导出命令的 --photo-root 及其参数，Scope 明示 LIMITED。无专属 token 时省略 --ref-sample 并人工核对。定量成本加 --should-cost <已重算工作簿>。仅排版试验允许在 reports/_drafts/ 下免验导出，不可交付。正式导出会先重验版本和台账，再在临时副本检查工作簿。

与 Should-Cost 工作簿合成一个交付件时追加上去，前缀避免与 7 表重名：

```bash
python tools/export_report.py <四表.md> --active-skill <实际加载的SKILL.md> --discovery <发现目录> --photo-root <照片根目录> --ref-sample <本产品-token.txt> --append-to reports/<任务目录>/Should-Cost.xlsx --sheet-prefix 8-Bench- --alias-names
```

交付前用 Excel 打开回算一遍：页签齐全、无 `#REF!`/`#VALUE!`、列宽未把内容压成 `####`。Excel 样式由生成器统一控制，不让 Agent 手工改公式、列顺序或页签。A/B/C/D 表每格优先用简短完整句，先结论再原因与条件，题目、正文和证据可用 `<br>` 分行；保留现有编号、比较字段、来源标签及 C 表成本引用。避免重复叙述、长串缩写和将原始证据全文塞入单元格；重要事实与缺口保留，长证据明示本地引用，完整内容保留在 MD 或证据台账。

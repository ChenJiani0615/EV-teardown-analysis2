# Reviewer 7483969041 定向修复报告

基准：71497c03fb626fbe586280a84459907888fc5bc7；分支：dev/benchmark-html。只修改系统源码、现有 Reference、回归测试，不改 PPTX/main，不添加永久价格。
四个修复提交均由 GitHub 插件发布；远端每个 tree SHA 与对应本地测试提交逐一一致。GitHub 生成提交元数据后 SHA 变化，以下列实际远端 SHA。

| 修复 | SHA | 文件 / 增删 |
|---|---|---|
| BOM 身份兼容 | 1551fe09b0d09ffc925d375090552d3652933542 | 2 / +25 −2 |
| 稀疏表与流式缓存 | 959bb95215a7a1bbfc2458047d8281c5026cdfdf | 2 / +18 −7 |
| 成本与来源门禁 | febbaf9ade76906c9693e27e446c7df4a7ce7539 | 4 / +160 −39 |
| 混合总成与汇报展示 | 2768b88206abda4001a0333d3c1e4472d07ac472 | 7 / +205 −10 |

## 1. BOM 身份检查

tools/build_should_cost_workbook_v1x.py L231/L238：raw_part 仅来自原始 CS Part；Record ID 独立作为位置身份。2-BOM 追加 Record ID、Parent Part No、Parent Record ID；旧列位置保持兼容。唯一原件号仍可连接旧 attrs/prices，重复件号的旧输入拒绝歧义。
新增真实链路测试：合成宽表→叶件导出（ROW-5/ROW-6）→旧 CS Part 属性/报价 CSV→v1x，断言原件号 A/B、M2/M1、位置 ID 和父件 P 不丢失。两类混合案例进一步核对四表中的原件号、位置 ID 及成本表一致。
上级不在结构叶件输出范围时，per-parent 数量明确报错，不能假定一个父件。既有多层父件可解析时正确换算。
命令：python tests/test_system_bom.py；7 项通过。修改前新增用例实测得到 ROW-* 覆盖件号的失败。

## 2. HTML 稀疏行与读取检查

tools/build_benchmark_html.py L29：公式表、缓存表通过迭代器同步逐行遍历；行号来自 enumerate，不读 EmptyCell.row。移除每格 read_only worksheet 随机索引。
新增 B2 有值/A2 空及 D100 稀疏行测试，并禁止 ReadOnlyWorksheet.__getitem__，证明读取路径不再随机扫描。实际 export_report.py 四表与七表成本工作簿也通过同一读取器。

## 3. 成本、覆盖与来源检查

parse_cost L74 在展示前核对：
- 汇总件有效区间和数量对应 Y；参考件/缺价件为 N；预留单独允许合法零区间。
- 每行 Base×Qty、Low×Qty、High×Qty 与缓存金额一致；排除行金额须为空。
- MAT 与计入行同源；全实物覆盖、应计入缺价数、参考件缺价数及已有占比与实际行一致。
- 必要 VA 合计唯一，Low/Base/High 非负有序；三场景 PPC 与该场景 MAT+VA 一致。
真实 partial 小计仍可展示；缺缓存或校验错误的展示状态为 unavailable，保留 reported_status 供追溯，关闭成本图，不把错误缓存标为有效 partial。
旧 partial fixture 已增加真正缺价的第二行。新增反例覆盖伪造一致总额、错误贡献标记、虚假覆盖率、参考件、零预留/错误预留及必要 VA 缺失。
build_data L158 核对两本工作簿 product_id/scope_id：已知错配直接阻断；无法核实在报告顶部明确提示。Should-Cost core properties identifier/subject 与 Benchmark 0-Scope 的 Product ID/Scope ID 使用已有输入承载，身份字段不参与成本运算。
命令：python tests/test_system_html.py；10 项通过，包含 HTML/JSON 转义及安全检查。修改前覆盖/VA/身份反例实测失败，修复后通过。

## 4. 混合总成、工程内容及展示检查

tests/test_review_integration.py 在临时/指定目录生成真正虚构的 CSV、Markdown、xlsx、HTML、JSON，不复制业务 fixture。两种总成各六个位置：有价采购父件、参考子件、自制铝支架、12V板、工程估价磁件/阀、紧固件；同时走 M1/M2/M4/M5。案例 M1/M4 也是明确虚构的验证记录，不代表任何实际报价或市场证据。
旧 CS Part attrs/prices 经真实 loader 连接 POS-*，参考子件不重复计入。只为 M2 支架生成内部工序，不重复计供应商交付加工。
本次端到端发现附加实际缺陷：CSV 数值属性 12 变 float 12.0 后，目录等式比较误判不符。catalog_v1x.py L173 改为有限数值等值比较；枚举仍按文本比较。案例证明 M4 实际命中，而非仅测试字典整数。

实际 Excel 命令：
python tests/test_review_integration.py --out <local-output> --excel

| 合成总成 | 初次覆盖 / 状态 | 补价后覆盖 / 状态 | 初次 PPC Base | 补价后 PPC Base |
|---|---|---|---:|---:|
| Winding | 4/6，partial | 6/6，complete | 70.22160782787573 | 114.83356357076299 |
| Coolant | 4/6，partial | 6/6，complete | 70.22160782787573 | 135.5288976065902 |

每种总成 after 方法顺序实测为 M1/M5/M2/M4/M5/M1。独立物料手算：Winding =13 +4×0.1×23.9 +2×16 +3×13 +6×0.15 =94.46；Coolant 将3×13换成3×19得到112.46。参考件2×5不计。现有预留规则下 MAT=列示物料/.949−.9，均与 Excel 一致。四本 before/after 的公式缓存/错误警告均为零，产品/范围检查 verified。
两份四表都经原 Markdown→xlsx 导出与 --engineering-contract 门禁；D01→D02→D03 依赖和 O-REVIEW-01/原件号/位置 ID 对应可查。

人工内容复核与结构测试分开：磁件案例解释 bobbin 定位与 potting 收缩的备选原因、增加零件/工装的代价、热循环后间隙验证；阀案例解释防反装机制、工具/维修可达性代价、反向装配失败判据。材料行明确温度/蠕变约束；成本行没有虚构节省额。英文均为完整句，目标数据缺失时只提出候选。
现有 gate 保留可比性/调整/来源结构与 DAG 检查，移除每个 insight 强制出现“候选/目标/验证/判定”四词的规则，只拒绝空洞察。结构检查不等于工程质量验收；英文非固定措辞正例及负例共4项通过。
HTML metric_cards L215/render L225 使用可读 KPI、CNY/unit、百分比；Summary 提取关键成本/覆盖/可信度和少量完整工程发现，不默认塞整表。八章节与证据展开保持。
Chrome 实测移动 390×844：innerWidth=390、body.scrollWidth=390、sections=8；桌面1440×1100：innerWidth=1440、body.scrollWidth=1425、sections=8。两次观察外部请求=[]；实际截图人工检查过，无页面横向溢出。未改 PPTX、未生成 PDF。

## 回归与剩余限制

全量跑21个测试脚本：15个普通套件最终通过；2个可选 COM 脚本默认 SKIP，随后均以 --run 实际通过；4个旧参考 PPT 专项仍因原始参考 PPTX 缺失非零退出。清单核查首次因稀疏检出缺样本失败，恢复仓库已有文本样本后2份基线均通过，没有改写基线。
主要结果：M1–M5 236/236、产品无关性172、跨品类30、revised invariants、架构/表面/导出/通用合成PPT通过。
实际 COM 再次验证工序数量场景17.632/22.04/28.652、串联良率22/22/22以及父子/质量覆盖四场景。compileall、git diff --check通过。
保留既有未完成项：材料损耗/废料回收、模穴及独立工装摊销尚未接入；工序区间仍为有依据的路线成本系数；set价格不自动拆单件；缓存新鲜度、定性适配和英文洞察事实仍需工程复核。未知物理包含关系不伪装为已知。未声明整个 Skill 稳定，待 Reviewer 验收。

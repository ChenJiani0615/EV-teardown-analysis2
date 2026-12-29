# V3 英文报告执行规范

适用于每次新建或重新编制 PPT。版本预检通过后由比格执行，无需用户另写提示。模板 tools/templates/pptx/v3.json 仅含排版参数，生成器 tools/v3_deck.py 从空白文件渲染。禁止使用旧 PPT 做文字替换或复制历史 brief.json。不要向外部检索工具传递公司内部资料。

## 生成前先查车型

1. 从本次车型资料确认品牌和车型、年款、配置、市场，与当前 Product ID、Scope ID、照片、总成方向逐项核对。写入 job.json 的 vehicle.model（含品牌）、year、trim、market。每个新报告分配独立 task。display_name 为本次英文总成标题。缺关键资料时请用户澄清，不猜测。
2. 每次创建新报告或更换车型都主动使用公司允许的网页搜索。查询包含上述四项公开信息。打开并核实对应市场的厂商车型页、技术规格、用户手册或新闻稿。优先使用对应年款官方来源。不同配置不可混用。来源标题至少一项包括车型全称。网页受限时暂停车型页，记录缺口，不能虚构来源或借用旧参数。签名归档仅核验现有快照，不重做检索。
3. 在 REVIEW_BRIEF 的 brief.json → v3.search 记录 query、checked（本机当天 YYYY-MM-DD）、sources（每项 title、url，完整 HTTPS 原文链接）。v3.overview 的四项分别填 heading、fact、source（从 1 开始的来源序号）。建议车型定位及座位、驱动形式、功率、电池或其他适用规格。只写有证据的英文信息。程序将来源及逐条对应关系放入第 3 页备注。记录由 Agent 填写，工程师必须打开链接复核。
4. job.json.images 提供本项目 vehicle_photo_1、vehicle_photo_2、exploded_photo 三个批准的本地图片路径。核对车型和总成一致。第 3 页左图右文，第 4 页仅保留标题和当前爆炸图。缺图时审阅版留空并告警，交付前补全。不要回填模板图。

## 每次重新撰写

沿用 delivery.md 的 system_summary 和 highlights 及其证据要求。所有展示内容使用简明陈述式英文，少用重量和缩写。保留自动生成的 snapshot 与 v3.vehicle。旧快照失效时查看 brief.next.json，重新编写后替换 brief.json。每次逐页检查旧车名称、型号、金额、图片、来源、备注和英文表达。

- v3.scope 简短说明当前范围。v3.focus 选 1–3 个当前四表中的非工艺行 ID，覆盖已选重点发现。无合格重点时只概述已证实的系统事实，避免拔高为创新。封面和第 2 页由这些行生成。
- v3.summaries 分别为 C、A、B、D 各写一句本次结论。v3.cards 严格逐行，按四表本轮内容撰写。A/B/C 填 title、observation、uncertainty、decision。D 填 title、action、check。避免疑问句。机械、材料、成本每页最多四行，装配每页最多九步。每一步体现实际动作，不按样稿数量凑步数。
- v3.functions 将本轮每个工作簿 Function 映射到英文组名，按实际用途归并到最多六组。无论哪种总成，都不得预填固定产品名称。Total Cost、MAT、VA 三柱等高，每柱内色块按当次金额归一化。VA 使用当前 3-ProcessCost 可核实的工序与比例估算分项，不能把已包含的间接费重复累计，不能用旧稿数字虚构折旧或测试费用。
- 按相同命令续跑。检查本次 Validation-Report.json、quality.json 和归档状态。旧任务文件不代表本轮成功。PowerPoint 人工复核与独立签名要求继续执行。

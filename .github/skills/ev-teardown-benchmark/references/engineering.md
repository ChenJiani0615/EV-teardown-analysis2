# 工程复核与续跑

本分支按 delivery.md 的 --delivery-trial 运行。先复用原索引及现有视觉进度，在新 task 下生成审阅文件。先准备原有四表 Markdown 和成本输入。ENGINEERING_INPUT_REQUIRED 是中间状态，Agent 读取输出目录的 engineering.json，自动对照证据填充，沿用同一命令继续。变更源数据后复核 engineering.next.json 并替换原台账，禁止改 binding 规避复核。检查结果依赖结构化申报，人工核对来源仍然必要。

1. 先独立盘点每个实物的界面数量 expected_interfaces，再对照 surface-ledger.csv。按真实装配位置区分同类接口，不能按九个类别各填一项就停止。同一面多张照片不重复计数。在 instances 填 location（部位、方向、实例序号），parts.interfaces 列出对应 S 编号。一个接口可关联多个件。缺少实例时扩展原台账并复核相关照片及裁切，保留原 ID。无可核实接口时填 0 和 no_interface_reason，披露缺图。Record ID 不一致先核对后用 record_map。
2. 工序按独立动作、位置、工装切换和质量控制点拆分。不要预设总步数。区分装入、连接、紧固、检验、测试。相同零件同一位置重复动作可以合并。steps 的 operation 从 D 表提取。填 location、records（BOM ID 数组）和 kind（prepare/locate/install/apply/connect/fasten/join/inspect/test）。一个装入步骤对应一个零件组，连接和检验可引用多个已有件。复合动作请改原 D 表。未知顺序写候选及依据。
3. parts.allocations 只记首次装入，例如 {"D14":14,"D18":13}。按每台实际用量分配到位置，复紧和检验不重复计入。不能把全机螺钉归给盖板。非本级安装的供应商内件填 exclusion 和具体依据，复核排除清单。不能把不明去向写作排除。
4. rows 按 A/B/C 行填写 fact、basis（照片、图纸或 BOM 行号）、inference、uncertainty。每台总数量写入 quantities，例如 {"R01":4}。子集数量用 allocations，不能与总量混淆。材料、形状、制造工艺、实际测试性能分别核实。禁止从尺寸相近直接认定共模，从 TIM 规格数推断程序数，从冷板面积推断双面散热。没有实证的解释写为候选，写清缺什么证据。
5. 对高价值入表发现，在 decisions 填 alternative、boundary、decision、falsifier（怎样的试验结果会否定假设）。至少检验一种替代解释。能否改变本方具体设计决定是推荐依据。证据不足保留为补证，不设数量下限。
6. Native 始终披露 VISION_UNVERIFIED 和 NOT_ATTESTED。ENGINEER_REVIEW_REQUIRED 仅为待复核，proposed_tier 仅为拟归档类别，只有 archived=true 才生成签名归档。工程台账计入签名快照。不要将本地台账或客户数据发布到公开 Issue。

英文审阅要求：陈述式短标题，成本、机械、材料、装配各用一至两句总结。减少无关重量和缩写。成本拆分按实际工作簿 Function 分类汇总，不能将逆变器标签套到其他总成。VA 按已证实的项目拆分，不重复计入供应商加工费。按已批准的 [V3 模板](presentation-v3.md) 生成。

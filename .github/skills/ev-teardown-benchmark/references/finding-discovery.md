# Finding Discovery — 三层设计发现执行契约

本流程只扩展现有四表的分析前处理和交付门禁；不增加第五张分析表，不新增 Skill，不改变 v1x 或 HTML 数据契约。

## 1. 本地输入与照片索引
在仓库根目录使用 surface_scan.py（命令见 SKILL.md）。index 扫描指定照片目录中全部支持的 jpg/jpeg/png/webp/bmp/tif/tiff 文件，按路径排序生成 Photo ID、相对路径、SHA256、原始尺寸及每页12张的 overview 图片。选对本次分析范围；发现目录必须在原图目录之外且为空，禁止把生成的图当作原图。图片目录包含不支持的格式时，先在本地合规转换为可读的源文件并记录原始来源。照片原件及台账不得上传公开仓库或外部服务。需要 Pillow；无图路径不依赖图片库。index 不执行模型视觉分析。

逐页打开全部 overview，再对适用关键结构、对合面、热/电/力路径与疑似局部特征打开原图；每个 Photo ID 填 Status（overview-reviewed / detail-reviewed / excluded / unreadable）、Record IDs（本体位置或明确总成视图）、View（正/反/侧/剖面/装配位置等）。excluded/unreadable 必须写原因，不是无特征。以真实的视觉访问能力为前提；模型不能读图时不伪造已查看。必要时由工程师提供观察。不同位置/不同表面必须独立记录，照片不必每张都做定量分析。
crop 按 Photo ID 和原生像素框输出无缩放 PNG；坐标是原始存储像素（非 EXIF 自动旋转后的预览坐标）。使用原图判读后填 detail-reviewed；脚本不声称裁切即等于判读。probe 的周期咨询仅用于有需要的区域和对照区域，不自动分类或判功能；无比例尺只能限制实物尺度，不能阻止视觉发现。无图使用显式 no-photo 模式，仍需完成可由清单/图纸支持的分析。

## 2. 接口面与功能路径
surface-ledger.csv 沿用现有台账，增加 Surface ID、Record IDs、Photo ID。所有九类接口面逐项处理，多个零件或独立关键接口可以追加行、用唯一 Sxxx；不适用/缺图必须写具体原因，不得删行绕过。观察记录填实际面向对象、原图 ID、原生像素裁切、结论。有特征需要描述形态、候选功能和区分证据；无特征需要确实查看；无法判定需写图像或证据限制。不能为满足门禁虚构负例。只有实际复核原图的 Photo ID 可作视觉证据。仅无图模式允许单行缺图。
paths.csv 四类路径 thermal/electrical/load/assembly 每类至少一行，允许追加 Hxxx。状态 observed / candidate / unknown / not-applicable。记录实际节点和接口、证据（Record ID/照片/字段/授权技术说明）、替代解释、缺什么/怎么验证。不适用必须写理由。热源→实际界面→传热件→冷却介质；电路径按已观察的连接，力路径区分定位/压紧/支撑，装配路径按可核实前置关系。未知边不补想象的连接。不同物理量不能直接比较成互斥证据。

## 3. Finding 筛选与记录
findings.csv 三层均至少一个评估记录，追加唯一 Fxxx。architecture（功能拓扑、接口及集成方式）；component（单件结构、内部空腔、材料/工艺、功能复用）；feature（局部几何、纹理、涂层、台阶、槽、成形特征）。Priority=high/normal；Confidence=high/medium/low，均为工程判断而非算法评分。Status=finding（观察证据支持的设计特征，机理仍可为假设）、candidate（候选设计或待验证作用）、no-finding（有证据但未发现有价值特征或排除为加工/成像等非设计原因）、not-applicable（理由必填）。不强制每层产生正例。
有效 finding/candidate 记录 Record IDs、Observation（可核事实）、Interface（实际作用对象/位置）、Evidence（具体本地证据）、Problem（工程问题）、Mechanism、Alternative、Benefit、Trade-off、Verification（区分/验证方法）。Photo IDs / Surface IDs / Path IDs / Report Rows 使用逗号或分号分隔，引用唯一 ID。架构 Finding 必须链接功能路径；已观察局部特征必须链接对应表面；有特征的表面必须有 Finding 评估，排除时写 no-finding 与理由。对非视觉来源（图纸/BOM）写明确出处，不虚构照片。使用机制库按对象推理，而非看到形态就赋予唯一功能。对高价值候选即使尚无证明，也在四表标注候选和验证条件；不要因无法定量而省略。
先运行 discovery-check 修正缺失与引用错误，才写四表。高价值/已观察 Finding 必须链接 Report Rows 的现有编号（M01/MAT01/C01/D01 等），并在该实际行写对应 Fxxx；普通候选若暂不写入需明确理由。生成报告后以 benchmark_basis_check.py --engineering-contract --finding-contract --discovery <目录> --photo-root <原图目录> 复核；无图省略最后参数。0-Scope 写 Finding Discovery: COMPLETED 或 LIMITED 及覆盖数和限制；存在候选/未知路径、缺图/不可读/无法判定等必须 LIMITED。历史结构门禁可以单独运行，但不能称为新分析 Finding Discovery 已验收。

## 4. 人工盲测
本地获准评估集由工程师保管已确认的设计亮点和反例；不放在执行 Agent 的输入/References/公开仓库。相同原始输入、相同分析范围和模型版本，先独立出报告再匹配标准答案。分别统计完整命中、部分命中、漏检、错误发现，定义 recall=完整匹配已确认 Finding/已确认 Finding 数，precision=合理已观察 Finding/模型所报已观察 Finding 数；候选与未经确认的可能新发现单列，不能自动当错或真。逐项评估机理、证据、性能/制造权衡、迁移和验证价值。不同产品及平面、加工纹、缺图、相似结构反例并测。结构检查只能验证字段、覆盖及引用，不能证明模型实际看过照片、设计意图或科学结论真实。

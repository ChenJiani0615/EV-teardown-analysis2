# Finding Discovery — 三层设计发现执行契约

本流程只扩展现有四表的分析前处理和交付门禁；不增加第五张分析表，不新增 Skill，不改变 v1x 或 HTML 数据契约。

## 1. 本地输入与照片索引
在仓库根目录使用 surface_scan.py（命令见 SKILL.md）。index 扫描指定照片目录中全部支持的 jpg/jpeg/png/webp/bmp/tif/tiff 文件，按路径排序生成 Photo ID、相对路径、SHA256、原始尺寸及每页12张的 overview 图片。选对本次分析范围；发现目录必须在原图目录之外且为空，禁止把生成的图当作原图。图片目录包含不支持的格式时，先在本地合规转换为可读的源文件并记录原始来源。照片原件及台账不得上传公开仓库或外部服务。需要 Pillow；无图路径不依赖图片库。index 不执行模型视觉分析。

逐页打开全部 overview，再对适用关键结构、对合面、热/电/力路径与疑似局部特征打开原图；每个 Photo ID 填 Status（overview-reviewed / detail-reviewed / excluded / unreadable）、Record IDs（本体位置或明确总成视图）、View（正/反/侧/剖面/装配位置等）。excluded/unreadable 必须写原因，不是无特征。以真实的视觉访问能力为前提；模型不能读图时不伪造已查看。必要时由工程师提供观察。不同位置/不同表面必须独立记录，照片不必每张都做定量分析。
crop 按 Photo ID 和原生像素框输出无缩放 PNG；坐标是原始存储像素（非 EXIF 自动旋转后的预览坐标）。使用原图判读后填 detail-reviewed；脚本不声称裁切即等于判读。probe 的周期咨询仅用于有需要的区域和对照区域，不自动分类或判功能；无比例尺只能限制实物尺度，不能阻止视觉发现。无图使用显式 no-photo 模式，仍需完成可由清单/图纸支持的分析。

### 1.1 分批视觉判读与断点恢复（必做）

目的：把大量视觉输入拆成可完成的小任务，防止模型因为上下文或工具限制中断后从头重跑。复用现有 discovery.json、photo-index.csv、surface-ledger.csv、paths.csv、findings.csv；不新增另一份全量照片清单，不改变原有字段或最终门禁。所有中间记录仅在获准本地目录。

**初始化与恢复。** 首次执行 index 后立即保存发现目录、Product ID、Scope ID 与原图根目录的本地位置。每次恢复先读取现有 discovery.json 和台账，核对身份、原图目录、相对路径及 SHA256。原图未变且同一任务时沿用现有 Photo ID、Surface ID、Path ID、Finding ID，不能重新 index。原图变化或范围冲突时保留原台账、记录差异并由当前任务明确新范围，不将旧判读套在已变化照片上。

**两轮批次。**
1. 预览：一次打开一页现有 overview（每页 12 张缩略图），按 Photo ID 逐个核对实际可见内容，不把成功生成索引等同于已经判读。看过且足以支撑其用途的图标 overview-reviewed；尚未看过保留 pending。需要原图复核的行同样可标 overview-reviewed，但在 Reason 中写 `DETAIL-PENDING: <具体接口/疑似特征/分辨率限制>`。这只是待办标识，不改变 CSV Status 枚举。预览不足以辨认的照片不能凭缩略图确认无特征。
2. 原图复核：优先处理 DETAIL-PENDING 队列中的关键接口与高价值候选，每批最多 10 张实际原图或必要裁切；复杂照片、工具不稳定时降至 3–5 张或逐张。不是每张照片都必须打开原图，但用于视觉 Finding 的图必须实际原图判读。只有成功查看并记录实际观察后标 detail-reviewed，移除 DETAIL-PENDING 标识；保留具体理由和证据位置。不为降低调用量而跳过关键面，不盲目全图高分辨率读取或重复裁切。
3. 每批闭环：每张图判读后尽快更新记录，最迟在进入下一批前持久化该批 photo-index.csv（Status、Record IDs、View、Reason）、已观察表面、初步路径及 Finding/candidate 证据。暂未形成完整机制可留候选或 pending，不能为了填字段捏造结论。稳定 ID 不重复创建；跨图重复证据追加到原有记录。优先采用同目录临时文件写完并验证后替换的方式保存 CSV，保留原表头和未修改行；读回检查编码、行数、唯一 ID 和关联引用。先保存相关证据台账，再把照片标为已完成，防止中断留下假完成状态。保存结果不依赖对话历史。

**队列、异常与续跑。** photo-index.csv 是唯一进度真源：待预览=pending；待复核=Reason 中仍有 DETAIL-PENDING；真正已完成=overview-reviewed 且无待复核标记，或 detail-reviewed；excluded/unreadable 必须有真实具体原因。每批保存后按 Photo ID 统计总数、已预览/已复核、待预览、待复核、不可读/排除，简短输出进度与下一批 ID，立即进入下一批，不等待逐批用户确认。可在原有本地台账的备注中保留批次错误与恢复线索；不要仅在聊天中报告进度。单图或一批读取失败时先缩小批次、对失败图尝试一次重读或合规裁切；仍失败则记录错误及待办，继续能处理的其他图片，不无限重试。不把工具限额、上下文不足、会话停止或未尝试访问误标为图片 unreadable。只有确实无法读取的图才使用 unreadable 并注明实际原因。若工具整体不可用或已到会话硬限制，保存已完成工作与待办后停止，明确提示需要在同一任务中继续；Skill 不能突破运行器硬限制或自行启动后台任务。恢复时先读台账，不重复读取已经确认完成且源哈希一致的照片；只有新关联需要核验时才回看相关照片，并记录原因。

**阶段验收。** 不允许因一批结束、上下文减少或暂时找到几个设计点而提前开始最终四表。所有照片必须有真实处理结果，待预览及 DETAIL-PENDING 队列均为空；确有无法访问且已尝试合理取证的项目明确写缺图/不可读/无法判定及原因，0-Scope 标 LIMITED。完成批次后统一核对部件与接口关联、四类功能路径及三层 Finding，再执行现有 discovery-check；有待办时只能交阶段性进度，不宣称完成。原来的 discovery-check 验证既有状态和引用，DETAIL-PENDING 清空检查属于本 Skill 的强制执行步骤，不声称已有 Python 门禁能自动识别这个备注标记。最终人工盲测和工程证据要求不降低。

## 2. 接口面与功能路径
surface-ledger.csv 沿用现有台账，增加 Surface ID、Record IDs、Photo ID。所有九类接口面逐项处理，多个零件或独立关键接口可以追加行、用唯一 Sxxx；不适用/缺图必须写具体原因，不得删行绕过。观察记录填实际面向对象、原图 ID、原生像素裁切、结论。有特征需要描述形态、候选功能和区分证据；无特征需要确实查看；无法判定需写图像或证据限制。不能为满足门禁虚构负例。只有实际复核原图的 Photo ID 可作视觉证据。仅无图模式允许单行缺图。
paths.csv 四类路径 thermal/electrical/load/assembly 每类至少一行，允许追加 Hxxx。状态 observed / candidate / unknown / not-applicable。记录实际节点和接口、证据（Record ID/照片/字段/授权技术说明）、替代解释、缺什么/怎么验证。不适用必须写理由。热源→实际界面→传热件→冷却介质；电路径按已观察的连接，力路径区分定位/压紧/支撑，装配路径按可核实前置关系。未知边不补想象的连接。不同物理量不能直接比较成互斥证据。

## 3. Finding 筛选与记录
findings.csv 三层均至少一个评估记录，追加唯一 Fxxx。architecture（功能拓扑、接口及集成方式）；component（单件结构、内部空腔、材料/工艺、功能复用）；feature（局部几何、纹理、涂层、台阶、槽、成形特征）。Priority=high/normal；Confidence=high/medium/low，均为工程判断而非算法评分。Status=finding（观察证据支持的设计特征，机理仍可为假设）、candidate（候选设计或待验证作用）、no-finding（有证据但未发现有价值特征或排除为加工/成像等非设计原因）、not-applicable（理由必填）。不强制每层产生正例。
有效 finding/candidate 记录 Record IDs、Observation（可核事实）、Interface（实际作用对象/位置）、Evidence（具体本地证据）、Problem（工程问题）、Mechanism、Alternative、Benefit、Trade-off、Verification（区分/验证方法）。Photo IDs / Surface IDs / Path IDs / Report Rows 使用逗号或分号分隔，引用唯一 ID。架构 Finding 必须链接功能路径；已观察局部特征必须链接对应表面；有特征的表面必须有 Finding 评估，排除时写 no-finding 与理由。对非视觉来源（图纸/BOM）写明确出处，不虚构照片。使用机制库按对象推理，而非看到形态就赋予唯一功能。对高价值候选即使尚无证明，也在四表标注候选和验证条件；不要因无法定量而省略。
先运行 discovery-check 修正缺失与引用错误，才写四表。高价值/已观察 Finding 必须链接 Report Rows 的现有编号（M01/MAT01/C01/D01 等），并在该实际行写对应 Fxxx；普通候选若暂不写入需明确理由。生成报告后以 benchmark_basis_check.py --engineering-contract --finding-contract --discovery <目录> --photo-root <原图目录> 复核；无图省略最后参数。0-Scope 写 Finding Discovery: COMPLETED 或 LIMITED 及覆盖数和限制；存在候选/未知路径、缺图/不可读/无法判定等必须 LIMITED。历史结构门禁可以单独运行，但不能称为新分析 Finding Discovery 已验收。

## 4. 人工盲测
本地获准评估集由工程师保管已确认的设计亮点和反例；不放在执行 Agent 的输入/References/公开仓库。相同原始输入、相同分析范围和模型版本，先独立出报告再匹配标准答案。分别统计完整命中、部分命中、漏检、错误发现，定义 recall=完整匹配已确认 Finding/已确认 Finding 数，precision=合理已观察 Finding/模型所报已观察 Finding 数；候选与未经确认的可能新发现单列，不能自动当错或真。逐项评估机理、证据、性能/制造权衡、迁移和验证价值。不同产品及平面、加工纹、缺图、相似结构反例并测。结构检查只能验证字段、覆盖及引用，不能证明模型实际看过照片、设计意图或科学结论真实。

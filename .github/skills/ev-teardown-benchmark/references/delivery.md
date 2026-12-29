# Excel 与八章 PPT 联调

仅在获准环境操作。保留原任务目录、成本输入、照片、台账。配置、签名、渲染图和 reports 均为本地资料，不提交。Windows 建议单独检出，避免 Git 自动换行改变预检散列。

```powershell
git -c core.autocrlf=false clone --branch fix/benchmark-engineering --single-branch https://github.com/ChenJiani0615/EV-teardown-analysis2.git EV-delivery
cd EV-delivery
git config core.autocrlf false
python -m pip install -r requirements-ppt.txt
# 填入 Agent 在本会话确认的实际加载位置，不能凭当前目录猜测。
$active = 'D:/EV-delivery/.github/skills/ev-teardown-benchmark/SKILL.md'
python .github/skills/ev-teardown-benchmark/scripts/verify_skill_version.py --repo-root . --active-skill $active --delivery-trial --json
```

须取得 VERIFIED_DELIVERY_TRIAL。以下示例另存 D:/local/job.json。每个产品/范围用不同 task，限英文、数字、下划线、短横线。输入放在输出目录外。路径相对于仓库根目录或用绝对路径。

```json
{
  "task": "review01", "mode": "native", "session": "new-chat-01", "model": "GLM-5.3-Flash",
  "photos": "D:/local/photos", "discovery": "D:/local/discovery",
  "display_name": "Product under review", "language": "en",
  "markdown": "D:/local/analysis.md", "cost": "D:/local/cost.xlsx",
  "rebuild": true, "render_pages": true
}
```

```powershell
python tools/run_benchmark.py D:/local/job.json --active-skill $active --delivery-trial
```

每次补完资料、恢复或修改后重跑同一命令。退出 2 代表尚未归档，读控制台及 reports/_drafts/review01/Validation-Report.json。版本失败直接停，不依赖旧状态。任务目录由程序管理，仅编辑 brief.json 和 engineering.json，先按 [工程复核要求](engineering.md) 完成台账。保留证据，不用重新建索引。运行前关闭相关 Excel 与 PPT 文件。

1. INDEX_REQUIRED 先核对旧目录，仅确实为新任务才按原流程 index。VISION_UNVERIFIED 读取 queue.next_batch，按 [视觉工作流](vision-workflow.md) 逐张调用 view_image，立即用 vision_review.py record 记录本批实际结果。每批默认三张原图。遇 URI、空白、重复引用、失败按原规则保留 pending。换会话或模型更新对应字段，重做探针。程序不代替 Agent 调用模型。Trusted 设 mode 为 trusted，仍需原独立运行器和 sync。
2. 按正式研究要求填表面、路径、Finding、照片的 Record IDs 与 View。Native 不改原索引状态，仅临时映射供结构检查，0-Scope 写 Finding Discovery: LIMITED; VISION_UNVERIFIED，注明覆盖、缺口和待复核事项。禁止以此宣称正式 Discovery 完成。Trusted 仍走原完整 finding-contract。
3. 可提供 cost 成品，或移除 cost，改给 bom、product_id、scope_id 和可选 prices、attrs、parameters、catalog、opps 路径，调用原生成器及 strict-m5。若未准备 Markdown，先生成成本供写表，随后补 markdown。两份 Excel 单独存放，避免覆盖成本公式。Windows 默认在副本完整重算。无 COM 时在本机 Excel 全量重算并另存，以 cost 输入且 rebuild 为 false。缓存齐全不能证明重算新鲜度。旧正式追加路径须有 Windows Excel，失败保持原件，其他环境可分开交付。
4. REVIEW_BRIEF 时看 finding-map.json 和 data.json。Record ID 不同时用配置 record_map 显式映射，例如 {"A01":"POS-A"}。C 行关联缺失须修正，金额只是对应 BOM 行金额，不能累加当作收益。未匹配的非成本线索保留空映射。原始四表全部按顺序保留。保持 brief.json 中 snapshot，填写 system_summary.text 和 row_ids，如 ["M01"]。edits 仅填需压缩或翻译的字段，如 {"M01":{"insight":"..."}}。language 控制界面文案，不自动翻译，英文交付须逐项核对。可用 product_profile 和 vehicle_profile 的 text、refs 关联 data.context 中的真实来源。源数据变化时复核 brief.next.json 后替换 brief.json，不直接复制旧摘要。
5. 候选不设最低数量，按原七维价值规则分诊。仅有证据、入表、高优先级、置信中或高且已关联行的 finding 可选为重点。highlights 默认 {}，按工程决策影响排序。示例格式如下，禁止将示例当作实测结果。

```json
{"F003":{"baseline":"Separate support bracket","impact":"An integral rib could reduce joint count","boundary":"For equivalent support loads only","decision":"Compare the two routes before tooling","verification":"Measure deflection and casting yield against the bracket design"}}
```

工程师逐条追问对照是否同口径、影响是否有实物依据、边界外是否会反转、哪个结果会改变决策。不能回答就撤出摘要，保留台账或优先补证。系统概述只写系统事实，不借概述绕过重点筛选。结构检查不能判断工程结论真伪。

6. 八章固定为 Summary、Vehicle & Product Introduction、Exploded View、Cost Breakdown、Cost Insights、Mechanical Insights、Material Insights、Assembly Process。封面不计章节。可选 images 沿用原接口。可选 palette 如 {"teal":"005080","deep":"003B60"} 仅接收批准的六位配色，不导入公司母版、旧内容或宏。自定义配色需走本入口以相同色板复验。render_pages 为 true 时由本机 PowerPoint 导出逐页 PNG，未安装可设 false 后人工打开审阅。quality.json 结构检查通过仍须检查文字、重叠、截断、图表、工程证据及八章。未通过修改来源再运行。独立 build_presentation.py 仅允许 reports/_drafts/任务名/。
7. ENGINEER_REVIEW_REQUIRED 时 Excel 和 PPT 已可在本地审阅。可选独立归档无需服务器。由独立工程师在 Agent 无权访问的受控环境运行经核对的 approve_delivery.py，初次用 python approve_delivery.py E:/private/key.pem --init。仅把 engineer.pub 由管理员放入 C:/ProgramData/EVBenchmark/engineer.pub，目录及验证代码不可由 Agent 写入。不要复用视觉签名密钥。工程师在获准环境逐一检查 approval.json 中的文件、原始资料和证据，核对产品、范围及版本，执行 python approve_delivery.py E:/private/key.pem --approve D:/review/approval.json。只返回 approval.sig。在原命令后加 --signature D:/local/approval.sig，不重新渲染。变更后重新准备并复核。独立验收方须使用受保护的校验程序复核签名与文件散列，不能只看文件夹名称。
8. 本分支或 Native 只能归入 EngineeringReview。人工签名不证明模型收图。Trusted 归档还要求正式开发分支通过预检、完整视觉签名链和成本完整。归档保留审阅稿原始字节与标识，状态见签名清单。不得自行改标、切换无图或把普通台账当签名。

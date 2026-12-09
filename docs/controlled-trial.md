# AI Benchmark 受控试用

本开发分支包含身份、工序完整性、P0 成本口径与 Finding Discovery 改进；真实业务复验仍需本地执行。保留四表、七表 v1x、M1–M5 与 Low/Base/High；HTML 暂停；PPTX 仅用户明确要求时开展审阅稿开发与独立质量检查，默认正式交付仍只验收 Excel 和 Markdown。

## 每次任务运行前：版本预检（硬性门禁）

比格首先确定运行器实际加载的 SKILL.md 绝对路径（用户级复制安装时不要填仓库中的副本），然后在完整仓库或 ZIP 解压包根目录执行：

```powershell
python .github/skills/ev-teardown-benchmark/scripts/verify_skill_version.py --repo-root . --active-skill .github/skills/ev-teardown-benchmark/SKILL.md --json
```

此处的 `--active-skill` **只是工作区加载的示例**；如果实际加载 `C:\Users\...\.copilot\skills\ev-teardown-benchmark\SKILL.md`，替换为那个真实路径。仓库开发真源固定是 `ChenJiani0615/EV-teardown-analysis2` 的 `dev/benchmark-html`，**不是默认 main**。Git 安装验证实时远端提交、当前 HEAD、工作文件及实际加载副本；ZIP 安装通过只读 GitHub API 比较最新提交树及所有运行关键文件的哈希。两种方式均要求访问 GitHub；脚本不会发送内部数据或自动更新文件。

**只有退出码 0 且 status=VERIFIED_LATEST 才能执行**。将预检结果、实际加载路径、远端 SHA 与本地 ZIP/Git 模式存入获准本地执行记录；联网失败、不同版本、路径未知或任何文件内容不一致时停止正式分析。用户授权更新后重新加载 Skill 再检；禁止绕过、静默回退旧版或直接使用 main。断点续跑及模型上下文压缩后同样重检。旧版 Agent 不会自动读取最新版指令，因此启动配置本身也要写入这一条预检要求。

## 安装检查

解压安装包，保留 `.github/skills/ev-teardown-benchmark`、`tools`、`data/benchmark` 的相对位置，在解压根目录运行命令。使用公司批准的 Python 环境安装 `requirements.txt`；本地图片嵌入另需 Pillow。Excel 重算可由本地 Excel 完成；COM 测试另需 Windows、Excel 和 pywin32。不要只复制 Skill 子目录，否则缺少生成器与目录。

安装包的 `INSTALL-MANIFEST.json` 记录源提交、文件清单及 SHA-256；包内不含真实总成资料、图片、输出工作簿或参考 PPT 模板。旧 PPT 测试不属于本阶段；材料损耗/回收、模穴和独立工装摊销已有任务级输入，缺实际证据时不能宣称已校准。

先跑合成身份烟测：

```powershell
python tests/test_cli_identity.py
python tests/test_finding_discovery.py
python tests/test_system_benchmark.py
python tests/test_excel_readability.py
python tests/test_release_core.py
```

公司 Agent 通过当前运行器加载包内唯一 Skill；完整工具在解压根目录执行。不同公司运行器的配置与模型入口由获准环境管理员提供，不在本版自动安装或更改账户设置。

## 实际总成本地流程

由工程师指定一个已获准读取的实际总成和公司模型入口。输入与结果放在公司批准的本地目录，不加入公开仓库。先记录所用代码提交、模型/Skill 版本和结果状态，业务标识与数据留在获准环境。

1. 按 Skill 核查件号、位置身份、父子边界、数量和证据。选择同一对显式 Product ID / Scope ID；Benchmark Markdown 的 `0-Scope` 使用以下明文行，不能保留占位符：

```text
Product ID: <本次获准产品身份>
Scope ID: <本次明确分析范围>
```

2. 按 Skill 的 Finding Discovery 阶段索引原图、逐页预览并按每批最多 10 张原图复核（复杂图缩小批次），逐图/逐批保存现有 CSV 台账并自动继续；中断后复用同一发现目录，以 photo-index.csv 的 pending 和 DETAIL-PENDING 队列续跑，不重新 index。全部待办清空或真实不可访问的限制已披露后，还原功能路径，先登记三层候选，再独立评估工程价值与机制证据；对 high/low 候选保留优先补证，按 finding-discovery.md 的 Reason 三标签记录，并做适用专业复审。运行 discovery-check；联合交付时先生成并重算 Should-Cost，再撰写 C 表。四表完成后执行 --engineering-contract --finding-contract（带发现目录及原图目录；无图显式说明），量化 C 行附 --should-cost 指向同范围已重算工作簿。仅在本地保留证据；结构通过不代替工程复核。通过正式 CLI 生成两本工作簿；显示名称与身份字段独立：

```powershell
python tools/export_report.py <approved-benchmark.md> --xlsx reports/<task>/Benchmark.xlsx --alias-names
python tools/build_should_cost_workbook_v1x.py --bom <approved-bom.csv> --attrs <approved-attrs.csv> --prices <approved-prices.csv> --product <display-name> --product-id <same-product-id> --scope-id <same-scope-id> --strict-m5 --out reports/<task>/Should-Cost.xlsx
```

3. 新任务 M5 使用 --strict-m5 和结构化 M5 Model / M5 Breakdown；完整拆解不设置比例预留，遗漏物料有证据才另列。观察公司模型是否主动识别缺价/弱匹配/高影响项，查询本地目录，再按获准的公开非敏感规格取证或给有推导的任务级 M5，回填并重跑。不能把常规补价全部交回用户，也不能把单次估算写入永久价格目录。工程师核查四表的机制、目标适配、代价、证据与验证条件；结构门禁不能代替这项复核。
4. 用本地 Excel 完整重算并保存。检查选定的 L0 工序逐行有效、BOM 与工序贡献边界一致、VA/PPC 三场景和缺价状态。缺必要节拍/费率/上游累计须是工序未完成，不能吞成零或自动改走 L2。BOM 单价失效时，对应已生成工序不再贡献 PDC。
5. 本阶段交付仅 reports/<task>/Benchmark.md、Benchmark.xlsx、Should-Cost.xlsx（按实际分析范围选择）。Markdown 源文件使用 Benchmark.md 名称；不同任务分目录，显式 --overwrite 才更新同任务工作簿。核对两本 Excel 身份和范围、成本公式及门禁、数量暂估、材料分层闭合、Finding 与四表内容；HTML 暂缓，PPTX 单独按用户明确要求测试。

## 工程师反馈与公开报告边界

记录公司模型是否自主补价、工程洞察是否具体可验证、Excel 是否正确重算/识别不完整、Excel 与 Markdown 是否同源。错误按身份、数量/层级、估价、工序、缓存、展示等类别反馈。

公开 Issue 只报告获准的测试状态、问题类别和代码 SHA。真实金额、件号、内部路径、原始资料和截图均留在获准环境。没有获准实际总成与模型入口时，实际试用状态必须写“未执行”，不能以合成测试代替真实公司模型验收。用户确认试用效果前不合并 main。

### Excel 交付可读性
两类工作簿共用样式模块 tools/workbook_style.py。Benchmark A/B/C/D 冻结实际表头及题目/步骤列、可筛选、11pt 正文及适度行高；Markdown `<br>` 转为 Excel 内换行。Should-Cost 默认打开 4-Summary，BOM/工序的辅助证据与校验列可折叠（默认展开），保留全部公式、字段、单元格位置及格式语义。遇到 Excel 409pt 行高限制会输出提醒，完整内容保留在单元格及获准本地源文件；不可为缩短文本丢弃证据或数值。更新后运行样式回归，最后在 Excel 中完成重算、保存与目视检查。

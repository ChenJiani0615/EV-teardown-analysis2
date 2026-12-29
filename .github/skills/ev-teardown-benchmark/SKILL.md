---
name: ev-teardown-benchmark
description: "从汽车电子总成拆解照片、零件清单和工程资料做数据核查、机械/材料/成本构成/总装工艺四表、逐件 Should-Cost 与总成价格区间。适用于逆变器、OBC、DC-DC、电驱、BMS、域控等；按用户诉求选分析路径。"
---

# EV teardown benchmark

## 0. 启动版本预检（必须首先执行，失败则禁止正式分析）

**工程复核分支**：在本分支交付 Excel 与 PPT 时，必须走 tools/run_benchmark.py 及 [工程台账](references/engineering.md)。ENGINEERING_INPUT_REQUIRED 时由 Agent 依据本地证据填表再续跑。单独导出不构成工程验收。

**Excel + 八章 PPT 联调入口（仅 fix/benchmark-engineering）**：本段优先于下文正式分支和旧 PPT 原型路径。先用实际加载路径按下方命令追加 `--delivery-trial`，仅退出 0 且 `VERIFIED_DELIVERY_TRIAL` 可按 [交付操作说明](./references/delivery.md) 运行 `tools/run_benchmark.py`，仅允许工程复核。Native 可在本分支继续使用原生队列，永远保留 VISION_UNVERIFIED。不得冒充正式版本或通过修改索引升级。

**隔离分支的原生试读例外**：仅在 `fix/native-vision-review` 上执行 Native 辅助试读时，先按下方相同命令追加 `--native-trial`，必须退出 0 且返回 `VERIFIED_NATIVE_TRIAL`。此路径只允许按[原生队列](./references/native-review.md)实际调用 view_image、保存辅助观察和未核实候选。不要执行 Trusted 预检或把缺少 runner.pub 当成原生试读的前置失败。不得正式验收。切换模型、恢复或压缩后重验并重开探针。以下正式分支规则不变。

**本节优先于一切正式业务操作**，适用于清单核查、Finding Discovery、四表、Should-Cost、PPT 以及中断后的恢复。执行 Agent在读取公司拆解资料或调用任何分析生成器前，必须先确认“当前实际加载的 Skill”与 GitHub 正式**开发分支 `ChenJiani0615/EV-teardown-analysis2` 的 `dev/benchmark-html` 最新提交**完全一致。仓库的默认 `main` 不视为本轮最新版。禁止根据记忆、文件名、仓库目录存在或历史检查结果直接宣称已更新。

1. 从运行器当前会话实际取得**已加载 SKILL.md 的绝对路径**；必须区分工作区 `.github/skills/...` 与用户级 `~/.copilot/skills/...` 等副本，禁止凭猜测填一个看似正确的路径。无法确认当前实际加载路径，直接报告“UNVERIFIED”，停止正式执行。
2. 在完整项目根目录调用以下**只读**脚本；若加载的是用户级副本，将 `--active-skill` 指向**真实加载路径**，不是随意指向项目目录。Git clone 安装会核对远端实时分支提交 SHA、本地 HEAD、仓库文件以及已加载 Skill 的所有 Markdown/脚本；GitHub 分支 ZIP 解压安装会通过只读 GitHub API 核对远端 HEAD 与文件 Git Blob SHA。两种模式都检查 `tools`、价格目录、运行依赖和 Skill Reference 的实际文件内容，禁止把仅一致的 `SKILL.md` 当作整个工作流已更新。

```bash
python .github/skills/ev-teardown-benchmark/scripts/verify_skill_version.py --repo-root . --active-skill .github/skills/ev-teardown-benchmark/SKILL.md --json
```

3. **只允许脚本退出码为 0 且 JSON `status` 为 `VERIFIED_LATEST` 时继续。** 记录 `branch`、`remote_commit`、`local_commit`（ZIP 可无）、`installation_mode`、`active_skill_path`、核对文件数和预检时间；在实际加载的 SKILL.md 中重新阅读本版流程，不得沿用之前会话缓存的旧规则。只有代码指向本次提交并通过字节校验，才能开始业务处理。该结果只能说明运行文件版本正确，不能证明 Agent 真实遵守流程。
4. 返回 `OUTDATED` / `MISMATCH` / `WRONG_REPOSITORY` / `UNVERIFIED` 时，**立即停止正式分析和最终交付**，说明版本、实际路径、差异文件或网络/权限原因。不得自行 `git pull`、覆盖本地改动、改用 `main`、用缓存的远端 SHA 冒充最新、编辑校验文件绕过，或把“核对失败”标为通过。需经用户或获准环境管理员更新项目/Skill、重新加载运行器并重跑预检；没有网络访问时诚实报告“无法核实最新”，不能把本地提交当远端最新。
5. 每个**新任务**、**中断/上下文压缩后恢复**、**Skill/仓库被更新**、**切换项目或运行器**时都重做版本预检。继续同一任务时仍复用原本 evidence/discovery 台账；版本更新不允许自动覆盖分析证据或重新 index。切换版本后还要重新运行相应的 Finding、成本及 PPT 门禁。

注意：若运行器实际加载的是旧版 Skill，它可能根本看不到本节。因此首次迁移时应在执行 Agent的项目级启动指令中明确要求先运行以上脚本，并由运行器给出实际加载的 Skill 路径；仅在最新版 Skill 内写规则，不能技术上保证旧版 Agent 自动遵循。

## 选择工作路径

只执行用户需要的路径；共享一份件号与证据主表。输出格式不决定分析范围。四表与成本表共同交付时，先确定同一对 Product ID / Scope ID：在 Benchmark 的 0-Scope 明文记录，并向正式 v1x CLI 传 --product-id / --scope-id；--product 仅为显示名称。身份确实未知时省略相应字段/参数，联合交付门禁不得宣称身份已核实，不用文件名或占位符冒充身份。

| 诉求 | 工作 | 默认交付 |
|---|---|---|
| 数据质量、质量占比、父子件或字段核对 | 清单核查 | 核查结果与问题清单 |
| 工程对标和设计启发 | 四表分析 | xlsx（一页签一表）+ Markdown 源文件 |
| 单件或总成成本、敏感性、降本 | Should-Cost | 可复算 xlsx |
| 汇报 | 先确定所需分析，再按固定模板排版 | Excel + Markdown；HTML 暂停，PPTX 仅按用户明确要求开展原型开发 |

已有资料能确定对象时直接工作。车型、年款、配置、桥位、总成边界中缺少某项，记录未知及受影响的结论；只有它阻止计算或识别时才询问。无照片可做清单与价格分析，无报价可做明确标注的估算。输入和输出不要求同时包含四表与 Should-Cost。

## 阶段调度（只加载当前路径的详细规则）

1. 核对获准输入范围、产品和资料清单。只做清单核查或 Should-Cost 可直接走下方共用主表和对应路径。四表有照片必须先执行第 2 步。
2. 读取 [视觉执行与恢复](./references/vision-workflow.md)。已有索引禁止重建。VS Code 原生辅助试读按原生队列执行，到 AUXILIARY_ONLY 或 PAUSED 停止正式流程。正式路径首次 index，随后由可信运行器预检、逐页概览、分批读全部可读原图、登记局部表面并读必要裁切。每批用 vision_review.py next-batch 和 sync；响应、观察和输入摘要来自独立签名记录。只有 review-check 成功才开始最终整合。缺接入、占位返回或中断时保留进度并暂停视觉任务，不以 CSV 自证，不能擅自改成无图任务。
3. 关联 BOM 与照片，按 [Finding Discovery](./references/finding-discovery.md) 记录表面、路径、候选、分诊、专业复审和 Insight。新局部证据需返回视觉阶段。确实无照片才执行 surface_scan.py index --no-photo --reason <缺图原因> --out-dir <发现目录>，披露 LIMITED。两条路径均须 discovery-check。
4. 四表任务按 [四表细则与导出命令](./references/four-table-workflow.md) 完成草稿和正式导出。旧 check、独立 analysis-contract 和 reports/_drafts/ 均不能用于正式验收。
5. 成本任务必须完整读取 [Should-Cost 工作流](./references/cost-workflow.md)，沿用 v1x 与 M1–M5。联合交付按相同身份先完成成本重算，再执行四表正式导出及交付检查。

## 共用的证据主表

以 `Record ID`（历史唯一件号可沿用 `CS Part`）为位置主键保留原始字段、父件、数量、数量口径、质量、材料、尺寸、接口数、照片/裁切位置、出处与版本。原始事实、人工工程输入、推断、未知分列记录。父子层级不得展平后丢失；数量为空、零或异常时保留原值并标记暂定数量，不能无提示地当 1。`Number of Interface` 是接口数，不能直接当紧固点或螺钉数。证据细则见 [evidence-rules.md](./references/evidence-rules.md)，映射见 [part-mapping.md](./references/part-mapping.md)。

有清单时先运行：

```bash
python .github/skills/ev-teardown-benchmark/scripts/part_table_check.py <清单.csv|xlsx>
```

核对重复件号、父子合计、件重与总重、单位、材料和尺寸异常。原始宽表使用现有 `tools/build_leaf_list.py`，不要另写临时提取器；先核对 Part Weight 是单件还是整行合计，用 `--part-weight-basis per-unit|row-total` 明示（混合口径用位置级 overrides）。输出 Part Weight 统一为单件质量，Raw 字段保留源值；有独立螺钉记录且证据证实重复时才用 `--fastener-weight-role reference --mass-evidence <本地证据>`，否则标 unresolved，不能假定重量闭合。缺重、未知包含关系及原始数量保留并披露。未展开外购总成使用交付价时不得再加内部件价；若需改选采购层级，先明确边界及证据，不能自动展平或切换。未经实测的空字段保持未知。若主表缺源数据，记录来源缺口并继续能完成的分析。

## 交付检查

1. 核对件号、数量、层级和证据主表；每个事实/推断可回溯。
2. 四表核对比较对象、来源、因果边界、工艺先后；新分析必须完成 Finding Discovery 台账与 --finding-contract 门禁，结构合规不代表发现质量通过；交付的 xlsx 与 md 源文件同源，不各自手改。
3. 成本表核对每个实物件 Low/Base/High、计入层级、自动预留为零、`PPC=MAT+VA`、区间与透视闭合差；已选 L0 的每个必要工序必须有效，缺节拍/费率/上游累计时标工序未完成，不自动转 L2。BOM 单价手改无效后，核对对应工序已退出贡献。
4. Should-Cost 生成后及每次编辑后，必须本地 Excel 完整重算并保存（COM CalculateFullRebuild 或 Excel 完整重算）；扫描错误格和缺缓存。核对 BOM、VA、PPC、M5 占比、零额预留及数量假设。HTML 暂停；PPTX 仅按用户明确要求开展原型开发，保留历史代码，不作为本阶段默认交付。


## PPT 原型开发（仅用户明确要求时）
当前默认交付仍为 Excel/Markdown，HTML 暂停。PPT 已建立无历史产品内容的空白版式、Excel → presentation-data.json → presentation-plan.json 的独立接口及通用原生 PPTX 审阅稿生成器。仅用户明确要求时，按 [presentation-interface.md](../../../tools/templates/pptx/presentation-interface.md) 提取已验收 Excel、编辑计划、校验并调用 tools/build_presentation.py。比格仅编辑计划文案，不手写数值卡、图表、坐标或 Shape ID，不直接编辑历史 PPT。程序生成完整八章节与封面，自动分页，超长分析行切换整宽详情页；保留行号、证据、缺图和成本边界。PPTX、manifest 与独立质量检查 JSON 均留在 reports/_drafts/本任务目录。生成后必须运行 tools/validate_presentation.py，按接口说明核验保存后的实际文件；FAIL 阻断交付，修正源数据/文案/生成器后重新生成，不修改 manifest 绕过检查。STRUCTURAL_PASS_REVIEW_REQUIRED 仅表示结构与估算版式检查通过，仍须目标 PowerPoint 实际逐页审阅与工程审核。严禁调用旧产品专属生成脚本或默认示例数据；当前仍为审阅稿，需实际 PowerPoint 逐页检查和工程审核，尚不作为默认正式交付。

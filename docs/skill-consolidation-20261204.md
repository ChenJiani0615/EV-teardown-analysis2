# Skill 整合与 Should-Cost 历史版本清理 — 交付报告

日期：2026-12-04
恢复点：tag `pre-skill-consolidation-20261204` / branch `backup-pre-consolidation`（HEAD `edca630`）

---

## 一、结论摘要

| 项 | 结果 |
|---|---|
| Skill 数量 | 2 个（`ev-teardown-benchmark` + `frontend-slides`），Should-Cost 不再是独立 Skill |
| 正式成本生成器 | 唯一：`tools/build_should_cost_workbook_v1x.py` |
| 正式价格目录 | 唯一：`data/benchmark/benchmark-price-catalog-v1x.csv` |
| 废弃版本 | V1 / V2 / V6 生成器、`benchmark_price.py`、旧 Class A–E 三级补位、旧 `should-cost-engineering` Skill —— 全部移除 |
| v1x 输出一致性 | **本轮已按设计改变**：定价链重构（见 9.8）后两个基线 sha256 均变化，差异范围已逐单元格列明（见 9.1） |
| 测试 | 13 个测试脚本全 EXIT=0；`test_should_cost_m1m5` 199 → **256**，`test_cross_category` 12 → **34**，`test_workbook_generic` 172 |
| Excel COM 验收 | 7 表全 `err=0 hash=0`，`CalculateFullRebuild` 后 PASS |
| 规模变化（git 追踪口径） | 141 文件 / 44,515 行 → 132 文件 / 37,142 行（**净 −9 文件 / −7,373 行**） |

---

## 二、删除文件（10 个，7,518 行）

| 文件 | 行数 | 删除理由 |
|---|---:|---|
| `.github/skills/should-cost-engineering/SKILL.md` | 385 | 独立 Skill 合并进 Benchmark Skill；规则按"仅迁移必要内容"处理 |
| `.github/skills/should-cost-engineering/references/process-cost-models.md` | 149 | 与存活副本**逐字节相同**（重复文件） |
| `.github/skills/should-cost-engineering/references/workbook-spec.md` | 161 | V2 的 43 列 schema，与 v1x 的 28 列 `2-BOM` 冲突 |
| `tools/build_should_cost_workbook.py`（V1） | 1,433 | 废弃版本，不在任何正式执行路径 |
| `tools/build_should_cost_workbook_v2.py`（V2） | 2,333 | 同上 |
| `tools/build_should_cost_workbook_v6.py`（V6） | 2,470 | 同上 |
| `tools/benchmark_price.py` | 318 | 旧 Class A–E 三级补位的唯一实现；调用方只有 V2/V6 与一句 docstring |
| `tests/test_should_cost_rules.py` | 238 | 绑定 V1 生成器文件名；**覆盖已迁入 `test_should_cost_m1m5.py` G 组**（见第四节） |
| `tests/fixtures/should-cost-rules-demo.csv` | 4 | 仅被上述测试使用 |
| `data/benchmark/benchmark-price-catalog.csv` | 27 | 26 条键**全部包含于** v1x 目录的 90 条键，已被完全吸收 |

另删除未跟踪临时脚本（不占 git 行数）：`tools/_build_inv_skillv2_model.py`、`tools/_com_verify_skillv2.py`、`tools/_dump_skillv2.py`。

---

## 三、修改文件（12 个）

### 3.1 消除冗余与冲突（§3）

| 文件 | 改动 |
|---|---|
| `tools/build_should_cost_workbook_v1x.py` | 仅 docstring：删去"v2（旧）\| v1x（本文件）并存，互不改动"的对照表，改为"本文件是仓库内唯一的正式成本生成器"＋指向 Skill 规则权威定义。**无任何逻辑改动** |
| `tools/catalog_v1x.py` | 删去"与 `tools/benchmark_price.py` 的差别""旧模块保持不动"两段，改为 3 行"设计与 M1–M5 标签的关系" |
| `tools/domain_classify.py` | 删去 docstring 中 `v1 build_should_cost_workbook.py` / `v2 ...v2.py` 的文件名指向，保留完整历史叙述（53/53 vs 0/53 路由命中率、三级降级表） |
| `tests/test_workbook_generic.py` | 断言从 V2 的 `Bottom-up Model (Y/N)` 列改绑 v1x 语义等价断言（`Make/Buy = Make` + `Cost Bucket = MAT-自制并入` ↔ `3-ProcessCost` 件号覆盖），断言强度不降 |
| `README.md` / `README.en.md` | skill 树删去 `should-cost-engineering/`；补"Benchmark 与 Should-Cost 由同一 Skill 执行，只是走不同路径"与唯一正式执行路径；"模式 A/B"改为"四表路径 / Should-Cost 路径"（避免读成两个 Skill） |
| `docs/安装使用-大白话.md` | 新增"想要逐件成本表（Should-Cost）"段：7 表产出的说明 + 必须在仓库根目录运行的警告 + 最短命令 |
| `.gitignore` | 删去已删除的 `benchmark-price-catalog.csv` 放行行（验证发现残留） |
| `references/ppt-template.md` | "模式 A 四表 / 模式 B" → "四表路径 / Should-Cost 路径" |
| `scripts/benchmark_basis_check.py` | 2 处 `Mode A 基准工作簿` → `四表基准工作簿` |

### 3.2 规则迁移（§1，仅迁必要内容）

**`SKILL.md`（主文件保持简洁，只放判据与指路）**
1. 取价顺序末档改为**同类别的包络区间**，并加入唯一判据与"**宁可粗，不可假**"：类别对而精度低是「粗」，类别错是「假」。
2. 新增**降级路径 A/B/C/D** 四选一，含各自硬约束（A 只能约束合计不得拆单价；B/C 须声明"仅自制件"下限；"不带标签的点值"才违规）。
3. 新增**计算硬约束**：`Price = Cost ÷ (1 − margin)` 与 markup 不得混用，文案凡"除以 (1−x)"须写全；`Y_total = ∏ Yi`；工装两本账（CapEx 与摊销/件）。
4. 新增**重量闭合与价格闭合分别检查、互不替代**（指向参考件）。
5. 新增交付必备项**"哪个缺失数据最值得进一步追"**（按 `(High − Low) × Qty` 降序）。

**`references/workbook-spec.md`（详细规则落参考件）**
1. 功能域边界规则：**冷却板与 TIM 归 `Box` 不归功率级**；**E-Parts 独立于 PCB**；未命中件归 `E-Parts` 且须标"分类待确认"。
2. **Base 从区间推导**：`≤1.5×` 算术均值、`>1.5×` 几何均值并标 `区间暂估`、`>10×` 标 `[宽>10×]`；宽区间取下限是单向偏置。
3. **外协计价** `Step Cost = 外协单价 × 基数 ÷ 良率`；**外购件过手不加 OH/SG&A/利润、也不除良率**。
4. **我方增值四项缺一不可**：装配人工 + EOL 测试 + 工艺材料 + 设备折旧；设备投资 Unknown 须单列，不得默认 0。
5. **重量闭合与价格闭合的完整判据**：去重口径先核算再谈公差；重复部分单列零金额 `参考件` 行显式摆出；质量闭合只可能是 `REVIEW`。
6. 敏感性/待取证清单附"该清单即'最该追什么'的承载者"。
7. `references/calibration-benchmark.md` 目录路径 → v1x；`references/output-template.md` 降本金额核算指向 `## Should-Cost`。

### 3.3 刻意**不**迁移的内容及理由

| 旧内容 | 决定 | 理由 |
|---|---|---|
| **Step 4.5 三层商务成本结构**（① 自制件供应商报价 / ② 外购件我方过手 / ③ 我方增值） | **不迁**主体，只迁其中与口径无关的硬约束 | 它是"单层、我方总装"场景的**另一种成本口径**，与 §4 受保护的 `PPC = MAT + VA` 并存会形成两套口径，违反"每项业务规则只有一个权威定义"。其与口径无关的约束（②不叠 OH/SG&A/利润、③四项缺一不可）已按 v1x 语义迁入 `workbook-spec.md` |
| **A–E 取证分级** | **不迁** | 已被 v1x 的 M1–M5 取代，且目录由 `catalog_v1x.py` 单一实现 |
| **八类 price status 枚举** | **不迁** | V2 的 `Price Status` 列在 v1x 28 列 `2-BOM` 中不存在，迁入即为新抽象层 |
| Class E 3a/3b/3c 三级补位及七个前置条件 | **不迁** | 已随 `benchmark_price.py` 一并退役；"无实证锚点用同类别包络区间"的可执行内核已并入 SKILL.md |

---

## 四、测试结果

### 4.1 全量运行（13 个脚本，全 EXIT=0）

| 测试 | 结果 |
|---|---|
| `test_architecture_discovery.py` | 通过（4 场景 + 8 处变异） |
| `test_cross_category.py` | 通过（12 条跨品类不变量，覆盖 4 个品类） |
| `test_deck_generic.py` / `_identity` / `_images` / `_pages` / `_rows` | 通过 |
| `test_export_report.py` | 通过（独立导出与追加导出两条分支的表名参数均生效） |
| `test_part_table_check.py` | 通过（2 份基线） |
| `test_revised_invariants.py` | PASS |
| `test_should_cost_m1m5.py` | **234/234 通过**（清理前 199） |
| `test_surface_scan.py` | 通过 |
| `test_workbook_generic.py` | **172 条** 产品无关性不变量通过 |

### 4.2 退役测试的覆盖承接（未降低断言标准）

`test_should_cost_rules.py` 删除前，其**唯一覆盖点**（`5-Opportunities` 表规则）已按 v1x 口径重写为 `test_should_cost_m1m5.py` 的 **G 组**，且在两个层级各断言一次：

- **loader 层**：`load_opps` 读入 4 条、置信度强制 `Hypothetical`、状态强制 `Hypothetical Opportunity`、`HG` 必须匹配 `HG[0-5]`、空/不存在路径返回 `[]`。
- **工作簿层**：校验 7 个必需表头、4 条正文行、三个 Impact 列取值域合法、**`MAT Impact` 与 `VA Impact` 不得同时为 `MAT`/`VA`**（同一成本项不得重复计）、`净潜力` 必须是含 `ISNUMBER` 的活公式、`证据可信度` 全为 `Hypothetical`、`HG` 全匹配 `HG[0-5]`。

新增 fixture `tests/fixtures/m1m5-demo-opps.csv`，其中 O4 行故意把 `MAT` 塞进三个 Impact 列，用于验证越界值被强制归零到 `无` 的强制路径。**HG 阶梯的定义权威位置**为 `references/workbook-spec.md` 的 `5-Opportunities` 节。

### 4.3 v1x 输出未发生非预期变化（§6）

`tmp/_v1x_snapshot.py` 对两套输入各跑一次生成器并对全部单元格取 sha256：

```
[inv_bom_only] sha=14116b9433f93698   （基线 14116b9433f93698）
[dcdc_full]   sha=207413ed5d2aef16   （基线 207413ed5d2aef16）
```

逐位相同 ⇒ docstring 与文档改动未影响任何计算。

### 4.4 Excel COM 验收（openpyxl 能读 ≠ Excel 能开）

`CalculateFullRebuild()` 后逐单元格扫描 `#REF! #VALUE! #DIV/0! #NAME? #N/A #NUM! #NULL!` 与 `####`：

```
1-Assumptions 53x6 err=0 hash=0 OK      5-Opportunities 9x22 err=0 hash=0 OK
2-BOM         64x28 err=0 hash=0 OK     6-Sensitivity 11x10 err=0 hash=0 OK
3-ProcessCost 26x16 err=0 hash=0 OK     7-Evidence     19x8  err=0 hash=0 OK
4-Summary     93x5  err=0 hash=0 OK     RESULT: PASS
```

### 4.5 依赖扫描

删除前 54 处引用 → 现存**仅 1 处历史叙述**（`test_should_cost_m1m5.py` 中说明"该组断言原在 V1 专属测试里"），无任何活 import、无路径引用、无目录引用。额外发现并修复 `.gitignore` 中对已删目录的放行行。

---

## 五、规模统计

**口径说明**：以 git 追踪文件为准（可复现），统计 `.py/.md/.csv/.txt`。工作区另有 24 个 `tools/_*.py` 调试脚本，属既有 `.gitignore` 忽略状态、本次未引入，故不计入。

| scope | 清理前 | 清理后 | 变化 |
|---|---:|---:|---:|
| `tools/` | 21 文件 / 13,217 行 | 17 文件 / 6,672 行 | −4 文件 / **−6,545 行** |
| `tests/` | 26 文件 / 4,231 行 | 24 文件 / 4,085 行 | −2 文件 / −146 行 |
| `.github/skills/` | 94 文件 / 27,067 行 | 91 文件 / 26,385 行 | −3 文件 / −682 行 |
| **合计** | **141 文件 / 44,515 行** | **132 文件 / 37,142 行** | **−9 文件 / −7,373 行（−16.6%）** |

按 Skill 分：`ev-teardown-benchmark` 17→17 文件（+迁移内容）、`frontend-slides` 80→80 文件（未动）、`should-cost-engineering` 3→**0** 文件。

净 diff（含改动）：`23 files changed, 194 insertions(+), 7600 deletions(-)`。

---

## 六、保留不动

按 §5"不要因为整理历史版本而重写当前 v1x 的核心业务逻辑"：

- `PPC = MAT + VA`、M1–M5 取价体系、Low/Base/High 区间、实物件全量估价及可信度披露、父子件防重复计价、隐含件预留抵扣、MOH 不重复计价、本地价格目录优先、七表结构、跨产品通用性 —— **全部原样**；`sha256` 在初版修正阶段一致，Option A 重构后按设计改变（见 9.1 / 9.8）。
- `tools/build_leaf_list.py` 与 `tools/extend_leaves_with_standard_parts.py` **保留**：前者产出的是所有路径（含 v1x）的输入叶件清单，后者产出的 `dcdc-leaves-v3.csv` / `dcdc-purchased-attributes-v3.csv` 是存活测试的 fixture。二者都不是"某个版本专属模块"，删除会破坏现役管线。
- deck/export 工具（`build_dcdc_deck_from_ref.py`、`build_deck_generic.py`、`build_inverter_deck_v1x.py`、`deck_images.py`、`deck_pages.py`、`export_report.py`、`teardown_xlsx.py`）经扫描**不依赖**任何 V2/V6 专属字段（`Bottom-up Model (Y/N)`、43 列 `2-BOM`、`Price Status`、`Class E` 均 0 命中）。

---

## 七、未解决问题

1. **`tests/test_workbook_generic.py` 与 `test_should_cost_m1m5.py` 的 fixture 仍引用 `*-price-evidence-v6.csv` 文件名**。该文件是**数据文件名**（v6 代拆解产出的价格证据表），不是生成器版本；本次按"数据不随代码版本退役"保留。若后续要统一命名，需同时改 fixture 与 `extend_leaves_with_standard_parts.py` 的第 3 步输出名，属独立改动。
2. **`tools/` 下 24 个 `_*.py` 调试脚本**（含车型实测数据）仍在工作区，被 `.gitignore` 的 `/tools/_*` 排除。本次未删，因为其中部分是本轮清理用过的取证脚本。是否物理删除需二次确认。
3. **`references/ppt-template.md` 与 `scripts/benchmark_basis_check.py` 中"模式 A/B"措辞**已改为路径措辞，但 `ppt-template.md` 里仍存在"参考稿身份闸门"这一与版本无关的旧叙述，不影响正确性，未改。
4. **初版修正阶段未发现计算错误**。当时改动仅有 docstring、注释、文档、`.gitignore`、表名参数文案，生成器逻辑与参数表零改动。**Option A（见 9.8）之后此结论不再适用**：`resolve_price()` 与 `match_price()` 被有意修改，`PARAMS` 与 M1–M5 分级定义未动。

---

## 八、验收清单对照（§6）

| 要求 | 状态 | 证据 |
|---|---|---|
| 修改前建立 Git 恢复点并跑基线测试 | ✅ | tag `pre-skill-consolidation-20261204` + branch `backup-pre-consolidation`；基线 `test_should_cost_m1m5` 199 通过，`test_workbook_generic` 172 通过 |
| 所有现存测试通过 | ✅ | 13 个脚本全 EXIT=0 |
| 不再存在对已删除 Skill/生成器的引用 | ✅ | `git grep` 仅 1 处历史叙述；无活 import |
| v1x 相同输入输出一致 | ⚠️ 已变更 | 初版修正阶段两个 sha256 逐位相同；Option A 定价链重构后按设计改变，差异范围逐单元格列明（9.1） |
| 文档与实际命令/路径一致 | ✅ | README 中英、安装说明、SKILL.md、workbook-spec、ppt-template、gate 脚本均已同步 |
| 不通过删除有效测试或降低断言规避问题 | ✅ | 退役测试的覆盖以更强形式重建（G 组双层断言），`test_should_cost_m1m5` 199→256，`test_cross_category` 12→34 |

---

## 九、后续修正（commit 0698070 之后）

按用户逐条指正，对上述提交做了**定向修正**，不含架构重构、不新增生成器/兼容层。以下为与原结论的差异，**原章节保留原文不再覆盖**：

### 9.1 第四节 4.3 的 sha256 不再成立（本轮最终值）

初版修正只删了 `7-Evidence` 的 v2 版本描述，当时差异可收敛到"3 个文案单元格"。**九.7 的定价链重构（Option A）落地后**，该结论已过期，hash 需按重构后的实测值重新基线：

```
[inv_bom_only] HEAD 14116b9433f93698 → 现在 6d3ed927eb862deb
[dcdc_full]   HEAD 207413ed5d2aef16 → 现在 e221b39ad1de7597
```

变化范围（`tmp/debtsweep/_delta_report.py`，从 `git show HEAD:` 还原旧生成器，同输入各跑一次逐单元格比对）：

| 表 | inv_bom_only | dcdc_full | 变化性质 |
|---|---|---|---|
| `1-Assumptions` | 18 格（48–55 行） | 18 格（48–55 行） | 新增 `L_TOTAL_KG` / `L_UNPRICED_KG` 两行派生量，原有 ★ 备注行整体下移 2 行 |
| `2-BOM` | 14 格（`Fit Check` 列） | 0 格 | `Fit Check` 追加 `·按面积换算` / `·按净重换算` / `·工程包络` 换算溯源头 |
| `3-ProcessCost` | 0 | 0 | 未动 |
| `4-Summary` | 334 格（1–107 行） | 325 格（1–105 行） | A1 结论句加缺价披露；新增「成本覆盖缺口」6 行块，方法占比等整体下移 10 行 |
| `5-Opportunities` | 0 | 0 | 未动 |
| `6-Sensitivity` | 0 | 0 | 未动 |
| `7-Evidence` | 78 格（7–21 行） | 78 格（7–21 行） | 版本说明改为指向本生成器；新增「未定价（无同类价格族）」「计价单位纯度」两行，其余行下移 |

单元格数变化：`1-Assumptions` 255→267、`4-Summary` 273→307 / 265→299、`7-Evidence` 108→122；`2-BOM` / `3-ProcessCost` / `5-Opportunities` / `6-Sensitivity` 数量不变。**§4.2 "生成器逻辑零改动" 在本轮已不成立**——`resolve_price()` 的代理定价分支被重写（见 9.8），这是有意的行为变更，不是文案变更。

### 9.2 第四节 4.2 的 MAT/VA 互斥断言前提是错的

原文写"**`MAT Impact` 与 `VA Impact` 不得同时为 `MAT`/`VA`**（同一成本项不得重复计）"。正确规则是**同一成本项目只计一次**，而不是"一个措施只能落一列"：一项设计变化完全可以同时省料和省工。现已改为按列取值域合法 + `毛潜力` 单值 + `防重复计数组` 承载去重语义，并新增一条 O4 双归属行证明它不会被强改、一条 O5 证明越界值被强制归 `无`。断言数 234→250。

### 9.3 SKILL.md 的 A/B/C 降级路径已删除

原文"降级路径四选一 A 目标价反推 / B 合计杠杆 / C 只用相对结构 / D 行业目录补位"是从已删 Skill 迁入的，与 v1x"每个实物件都必须给数"的目标冲突（A/B/C 都给不出逐件单价）。v1x 实际只有一条补位链：目录匹配 M3/M4 → 材料族质量轴 → 按件代理 M5，每级强制写 `Unit Price Basis` / `Fit Check` / 暂估标签。文档已改为只描述这一条链。

### 9.4 测试对未被 Git 跟踪数据的依赖已解除

`test_workbook_generic.py` 与 `test_cross_category.py` 原先直接读 `data/ex90-*/derived/*.csv`，而 `.gitignore` 的 `/data/*` 使这些文件不入库，全新克隆无法复现。现新增 6 份**脱敏副本**于 `tests/fixtures/`（已入库）：

```
sc-dcdc-leaves.csv (35)  sc-dcdc-leaves-basic.csv (21)  sc-dcdc-attrs.csv (35)
sc-dcdc-prices.csv (11)  sc-obcm-leaves.csv (14)        sc-inverter-leaves.csv (53)
```

脱敏口径：件号 → `<产品>-Pnnnn`（跨文件保持同一映射以维持 join）、供应商名 → `SUPPLIER-x`、`Parent Part No` 同步改写、`Manufacturer`/`Marking Number` 清空。**判据字段全部保留**（Name / Material Group / Material Species / 重量 / 尺寸 / Part Type / 材料分层 / 全部价格字段），因此分类器、Make-Buy 门控、工艺路由的输入与真实数据完全一致，已交付基线（Make 8 / 工序 25 / 末道 8）在副本上逐条成立。测试优先读副本、副本缺失才回退真实路径，断言未做任何削弱。

验证方式：把 `data/ex90-ultra-DCDC`、`data/ex90-rear-inverter`、`data/ex90-ultra-obcm` 三个目录整体改名移走后重跑，两测试仍为 172/172 与 12/12 通过。

### 9.5 仍依赖本地资产的测试（未处理）

`test_deck_images/pages/rows.py` 读取 `data/referance/Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx`。该 `.pptx` **本身已入库**（`git ls-files` 可见），不属于"未跟踪依赖"；但它是真实产品资料，未做脱敏也未替换。若要在无该资产的环境跑，需要单独的决策（造合成 pptx 还是标注为本地必需），本轮未动。

### 9.6 未解决项与 §7 的差异

§7 第 4 条"未发现计算错误 … 由 sha256 逐位相同佐证"在本轮**不再适用**（见 9.1）。定价链重构后输出已按设计改变，证据改为：`CalculateFullRebuild` 后 7 表 `err=0 hash=0`、公式最长 783 字符（远低于 8192 上限）、`4-Summary` 成本覆盖块读数正确。

### 9.7 已决策：SKILL.md「同类别包络」与 `resolve_price()` 的冲突（Option A）

**冲突原文**：`SKILL.md` 写"取价依次为 … → **同类别的包络区间**"且"**不得用别的类别硬套**"，但生成器 `M5 暂估代理` 分支的 `pool` 取自**全部** `Use=fill` 的按件价行，`fit` 标为 `跨类别代理，低可信`。即代码里**没有**"同类别包络"这一级，最后一级就是跨类别包络。

实测影响面（重构前）：

| 产品 | 跨类别代理行 | 具体件 |
|---|---|---|
| DC-DC | 0 | —（Inductor/Ferrite Core 全部有 M1 取证价） |
| 逆变器 | 0 | —（Ferrite Core 走 `ferrite_sintered` / `ferrite_overmold` 父档） |
| OBCM | 2 | `Inductor, OBCM` 与 `Inductor 2, OBCM`，各 46.40 元 |

根因是价格目录**没有任何电感/变压器按件族**（`flyback_trafo` 的 Match Head Prefix 只含 `trafo;transformer`，不含 `inductor`），件名 `Inductor` 无档可命中，落到跨类别包络中位 46.40。

**用户选择 Option A（改代码）。** 现行实现见 9.8。

### 9.8 定价链重构（Option A 落地）

改动文件：`tools/build_should_cost_workbook_v1x.py`（`resolve_price()`）、`tools/catalog_v1x.py`（`match_price()` 计价单位纯度过滤）、`data/benchmark/benchmark-price-catalog-v1x.csv`（新增 1 行 `inductor_power_unspec`）。

1. **删除跨类别按件价包络**。原 `pool`（全部 `Use=fill` 按件价行的中位数）已删除，代码中不再存在以其他类别件价中位数出价的路径。
2. **改为同族代理**。新链路：M1 取证价 → M2 材料影子计算 → 目录 M3/M4/M5（严格同名件类）→ 材料族质量轴 → **M5 同族按件代理**（`_FASTENER_TOKENS` + token→family 表：`capacitor/film_cap_dclink`、`connector|terminal/connector_auto`、`fuse/fuse_ceramic`、`sensor/current_sensor_auto`、`mosfet/mosfet_discrete`、`thermal pad|paste|gap filler|导热/thermal_paste`、`inductor|choke|transformer|电抗|电感/inductor_power_unspec`）。同族只做三件事：按件价 × 数量、`CNY/kg` × 净重、`CNY/m2` × 长×宽。**跨族即不出价。**
3. **计价单位纯度**。`match_price()` 增加过滤：`basis_unit == "CNY/set"` 或 `qty_basis == "per set"` 的目录行不作为单件价来源（4 行 `CNY/set`：`conn_ptc_hvac_separate` / `pm_set_igbt_inverter` / `dclink_set_LCV` / `dclink_set_PTU`）。`Fit Check` 追加换算溯源：`·按净重换算` / `·按面积换算` / `·工程包络`。
4. **无同族依据 = `未定价`**。`Price Method` 写 `未定价`（**不写 M5**，否则 `COUNTIFS(...,"未定价")` 数到 0，不完整 PPC 会被误报成完整）；`Unit Price / Low / High` 留空（不写 0）；`Counted In Total = N`；`Counted Note = 未定价：不计入合计，列入待取证清单`；`Fit Check = Unknown（无同类价格族）`；`Unit Price Basis` 以 `[Unknown]` 开头并说明补什么证据。
5. **披露闭环**。`1-Assumptions` 新增 `L_TOTAL_KG` / `L_UNPRICED_KG`；`4-Summary` 新增「成本覆盖缺口（无同类价格族 = 不出价）」6 行块（未定价件数 / 占比 / 质量 / 成本覆盖 / Fit=Unknown 行数 / PPC 口径）；`A1` 结论句在有未定价件时强制写"不完整 PPC"并附按质量覆盖率；`PPT_EXPORT` 增加 5 个公式键 `unpriced_n / unpriced_share / coverage_by_mass / no_family_n / ppc_label`。
6. **100% 覆盖率降级为目标**。`SKILL.md` 与 `workbook-spec.md` 已把"每个实物件都必须有正价格"改写为"覆盖率是目标、不是验收闸门"，并明令 `跨类别代理` / `电类别代理` 两个 `Fit Check` 取值不复存在。

重构后实测（7 套输入全跑）：跨类别代理 **0 行**、`未定价` **0 行**（真实数据全部落在同族档内）；DC-DC 6 行终端/紧固件、逆变器 1 行终端走同族 `connector_auto` / `fastener_torx_unspec`，`Fit Check = 类别代理，规格未核验`；OBCM 2 颗电感改由 `inductor_power_unspec`（105–420 CNY/kg）按净重换算，不再是 46.40 的跨类别中位。

新增回归测试 `tests/test_cross_category.py` 不变量 6 / 6b / 6c：三套真实清单逐件核过 88 条同族出价、0 条跨类别、0 条"Unknown 却带价"；`CNY/set` 目录行永不被 `match_price` 返回；合成件 `Unobtainium Unknown` 必须落到 `未定价` 且三价全空。检查数 12 → 34。


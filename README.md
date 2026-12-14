# ev-teardown-analysis

汽车电子总成拆解对标分析的 Agent Skill。按请求执行清单核查、工程四表、Should-Cost 或汇报。Should-Cost 为每个实物件给出带来源和不确定区间的估算价。

与 `vehicle-data-hub-main` 无耦合，可独立使用。

> 🌐 English version: [README.en.md](README.en.md)

## 目录

```
ev-teardown-analysis/
├── README.md / README.en.md
├── .github/skills/
│   └── ev-teardown-benchmark/         # 唯一 Skill：清单核查、工程四表与逐件 Should-Cost
│       ├── SKILL.md                   # 主流程（入口，含 Should-Cost 路径）
│       ├── references/                # 输出模板、证据规则、件号映射、表面特征矩阵、机理库、基准来源、架构发现、工作簿规格、工艺成本模型
│       ├── scripts/                   # part_table_check.py 清单自检 / surface_scan.py 表面特征扫描 / benchmark_basis_check.py 四表门禁
│       └── targets/                   # 对标样本登记
├── docs/                              # 大白话安装使用说明
├── tests/                             # 脚本测试（fixtures 为脱敏演示数据）
└── tools/                             # 通用工具（工作簿生成、清单展开、报告导出、CS 记录解析等）
```

> Benchmark 与 Should-Cost 由**同一个 Skill** 执行，只是走不同路径；两份规则不重复定义。Should-Cost 唯一正式执行路径为 `tools/build_should_cost_workbook_v1x.py` + `data/benchmark/benchmark-price-catalog-v1x.csv`。

> `samples/` 含演示数据；分析新产品时提供对应清单与照片，勿把演示数据当作本项目证据。

## 安装

**装到个人环境（跨项目可用）**

```powershell
# Windows
New-Item -ItemType Directory -Force "$env:USERPROFILE\.copilot\skills" | Out-Null
Copy-Item -Recurse -Force ".github\skills\ev-teardown-benchmark" "$env:USERPROFILE\.copilot\skills\"
```

```bash
# macOS / Linux
mkdir -p ~/.copilot/skills
cp -R .github/skills/ev-teardown-benchmark ~/.copilot/skills/
```

> Skill 只能在 `.github/skills/`、`.agents/skills/`、`.claude/skills/` 或 `~/.copilot/skills/` 等位置被发现；用户级 prompts 目录不承载 skill。

> ⚠️ **Should-Cost 路径依赖仓库根目录**：上面的 `Copy-Item` 只装了 skill 目录本身。逐件成本模型（同一 Skill 的另一条路径，不是第二个 Skill）的生成器与价格目录在仓库根的 `tools/` 和 `data/benchmark/` 下（SKILL.md 里写的是 `python tools/build_should_cost_workbook_v1x.py ...`，相对仓库根）。只把 skill 目录拷到个人环境时，正式四表和成本交付都无法完成。**要完整使用两条路径，请直接 clone 整个仓库并在仓库根目录运行**，不要只拷贝 skill 子目录。

> 📖 **不想读术语？** 看大白话版安装使用说明：`docs/安装使用-大白话.md`

## 比格启动前必须校验最新版 Skill

当前开发版在 `dev/benchmark-html`，不等于 GitHub 默认 `main`。比格必须从实际运行器确认已加载的 `SKILL.md` 路径，并在本项目根目录运行：

```bash
python .github/skills/ev-teardown-benchmark/scripts/verify_skill_version.py --repo-root . --active-skill .github/skills/ev-teardown-benchmark/SKILL.md --json
```

如比格加载的是用户级 Skill 副本，`--active-skill` 改为实际路径。Git 仓库与 ZIP 解压包均可核验，须能访问 GitHub；此脚本只读取版本与公开仓库元数据，不自动修改/同步本地文件。退出码 0 且 `status=VERIFIED_LATEST` 才能进入分析；版本错误、网络不可用、实际加载文件无法确定时必须停止正式分析并说明原因。详见 `SKILL.md` 的第 0 节及 `docs/controlled-trial.md`。复制 Skill 子目录但未复制完整项目依赖，亦无法通过预检。

## 使用

1. 在对话里输入 `/ev-teardown-benchmark`，或直接描述任务（描述命中关键词时会自动加载）。
2. 提供：车型/年款/配置 + 部位 + 拆解照片或零件数据。
3. 新任务、恢复和切换模型时先执行版本预检。有照片的四表任务依次完成[运行器接入、预检、分批读图及恢复](.github/skills/ev-teardown-benchmark/references/vision-workflow.md)，再关联清单。VS Code 仅显示图片 URI 时不能通过。没有受信任的运行器签名，照片任务会暂停。安装依赖见 requirements.txt。
4. 清单核查命令如下。

```bash
python .github/skills/ev-teardown-benchmark/scripts/part_table_check.py <零件清单.csv>
```

输出会给出：件号合计质量、各件质量占比、材料组汇总、尺寸字段错位告警、缺字段件、以及"清单中未出现功率模块/散热关键词"的查漏提示。

## 典型请求

```
/ev-teardown-benchmark Volvo EX90 Ultra MY2025 后逆变器，零件清单见 parts.csv
/ev-teardown-benchmark 某车型 OBC，需要完整版（含逐项深入分析与工艺步骤表）
/ev-teardown-benchmark 核对这份拆解数据的字段一致性和质量占比
```

## 四表交付

正式导出要求版本、Discovery 与工作簿校验全部通过。仅排版测试可将目标放在 reports/_drafts/。无图任务用 --limited-no-photo 替换 --photo-root 及路径并标注 LIMITED，禁止将读图失败改成无图。参见[四表细则](.github/skills/ev-teardown-benchmark/references/four-table-workflow.md)。

```bash
python tools/export_report.py --active-skill <SKILL.md> --discovery <discovery> --photo-root <photos> reports/<四表>.md --xlsx reports/<四表>.xlsx --alias-names
```

表名固定为 `0-Scope` / `A-Mech` / `B-Material` / `C-Cost` / `D-Process` / `E-Conclusion` / `F-Requests`。中文长标题会被 Excel 的 31 字符限制从汉字中间截断，所以默认用短名。要与 Should-Cost 7 表合成一个交付件时追加进去：

```bash
python tools/export_report.py --active-skill <SKILL.md> --discovery <discovery> --photo-root <photos> reports/<四表>.md --append-to reports/<Should-Cost>.xlsx --sheet-prefix 8-Bench- --alias-names
```

Word/PDF 仅在明确要求时导出（加 `--docx`）。导出后须用 Excel 打开回算：页签齐全、无 `#REF!`/`#VALUE!`、宽表未被压成 `####`。

## 扩展

| 想加的能力 | 改哪里 |
|---|---|
| 新的总成类型（BMS、域控、热管理）常见件类 | `references/part-mapping.md` 第三节 |
| 新的字段陷阱 | `references/evidence-rules.md` 第二节 |
| 新的机理公式（如 NVH、疲劳） | `references/mechanism-library.md` |
| 新的表面特征类型或判读规则 | `references/surface-feature-matrix.md` |
| 输出格式变化 | `references/output-template.md` + `SKILL.md` 的交付检查 |
| 清单列名新增 | `scripts/part_table_check.py` 的 `FIELD_ALIASES` |

## 依赖

- 必需：Python 3.9+（仅标准库）
- 可选：`openpyxl`（读 xlsx）

## 设计取舍

- **按需执行**：核查、四表、估价和汇报各走所需步骤。
- **全件有价，可信度单列**：缺报价时用本地目录的 M5 规划暂估代理，保留 Low/Base/High 与补证要求；PPC 是成本估算，不是采购报价。
- **候选分级**：证据不足时并列 A/B/C 候选并给出"一刀切开"的证据，而不是二选一猜结论。
- **稳态之外必查退化**：热路径结论只覆盖一维稳态；厚 TIM、无基板器件、大平面界面、相变材料、功率循环等组合出现时，必须补泵出/蠕变/疲劳等寿命机制，并声明模型未覆盖项。
- **表面特征逐面判读**：同一纹理对不同对象（冷却液/器件/TIM/密封/结构/工艺）可能有完全不同的功能，只写一侧会系统性漏掉机理。

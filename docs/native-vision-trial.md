# VS Code 原生读图修复与验收记录

基线为 dev/benchmark-html 的 b358e27。隔离分支 fix/native-vision-review 仅供辅助试读，未变更正式交付标准。见[Windows 运行说明](../.github/skills/ev-teardown-benchmark/references/native-review.md)。

## 失效位置

| 代码证据 | 判断 |
|---|---|
| ff96684 的 SKILL.md 65–75、surface_scan.py 527–596、665–692 | 调度依赖 Agent。index 生成概览，crop 写 PNG，脚本没有调用 view_image，CSV 自报可通过。 |
| b358e27 的 vision_review.py 17–18、74、164–219、255–290 | 无事件时 next-batch 只产出探针，状态 VISION_UNVERIFIED、退出 2。它没有请求模型。最终 replay(finalize=True) 才强制读取可信公钥。只复制公钥也不会产生签名事件。 |
| b358e27 的 vision_recorder.py 17–47、72–95 | 调用方必须注入可信的 invoke 和密钥。没有连接 Copilot 聊天工具。 |
| b358e27 的 surface_scan.py 826–840、tools/export_report.py 516–546 | 正式输出要验证开发版本、签名视觉证据和工作簿。试验分支不满足正式版本要求，自报记录不能生成正式回执。 |
| [Issue 3](https://github.com/ChenJiani0615/EV-teardown-analysis2/issues/3) 正文及审计时唯一追加评论 | 旧会话曾读到图，也曾对原件、新副本返回占位。工具返回文本、校验码和台账无法单独证明模型消费图像。未定位到具体插件、缓存或模型故障。 |

## 设计选择

保留同一照片清单、资产路径检查和 ROI 像素核对。Native 由 Agent 执行工具调用，每项报告目标、文件摘要、会话、模型、工具引用、输入类别、观察及失败结果。进度文件可编辑且只用于恢复，完全不能证明调用或注意力。探针可被会运行 Python 的 Agent 求解。重复内容按 ID 单独排队，重复描述仅为启发式检测，有相似视角时需要复核。数据变更或签名缺失不得静默降级。未核实的候选只写辅助笔记。

[VS Code Agent Debug Logs 和 Chat Debug](https://code.visualstudio.com/docs/agents/agent-troubleshooting/chat-debug-view) 可用于本地关联工具调用与后续请求。公开的 [Language Model API](https://code.visualstudio.com/api/references/vscode-api#lm) 有 lm.tools、invokeTool、模型能力 imageInput、LanguageModelDataPart.image 和 sendRequest。未找到能向普通扩展保证旁路获得任意 Copilot 侧边栏工具的原始像素及提供方确认的稳定 API。公司版本可见的字段、GLM 是否暴露为扩展可调用模型、权限及配额待测。仅在原生试读失败且公司允许的情况下考虑受控扩展自发图像请求，不使用私有日志路径或外部模型。

强模式沿用 Ed25519。ProgramData 是现实现的公钥及受控日志目录约定，非密码学要求。可由现有获准宿主或网关提供独立记录，无需另购模型或专设服务器。仍须在 Agent 无法改写的环境固定验证代码、公钥和日志，隔离私钥，接入真实传输及返回 ID，限制正式发布权限。可编辑 JSON 或同权限进程的自签名均不足。签名能追溯受控宿主确认的请求和回复，不能证明内部注意力或工程判断。

## 测试结果

- 在独立临时目录以 Python 生成随机排列的三组图形，不生成答案文本。本次 Work 会话使用 view_image 实读六色色块探针、1 页概览、3 张原图和 1 个原生裁切。探针通过，裁切对应第一张左下黑圆。观察通过 record 保存后为 AUXILIARY_ONLY，保持 VISION_UNVERIFIED，正式 review-check 因无公钥返回 2。这是图像通路冒烟测试，不是独立签名证明。
- 模拟调用的自动化回归：test_native_review 8 项、test_vision_review 8 项、test_finding_discovery 14 项、test_skill_version_gate 11 项、test_cli_identity 2 项通过。114 张模拟队列含 10 张后换会话和 15 张后换模型，验证旧索引与原台账字节不变、伪造状态、占位、重试、无工具、无签名、重复内容与描述、原图及 ROI 变更。正式导出负例仅模拟版本通过，实际运行下一道 discovery-check，未产生工作簿。
- test_surface_scan、test_export_report、test_review_integration 通过，集成脚本跳过桌面 Excel；test_should_cost_m1m5 233/233。未做全仓库回归、真实 Excel 重算、公司插件或 GLM-5.3-Flash 测试。
- 本机验收先观察探针和 1 页概览，再复核首批 3 张原图，保存进度后新会话重验。应仅重做探针并续接下一个 ID。检查连续失败能暂停，再按相同方式处理全部照片。只在正式版本和独立签名验收均通过后进入正式 Finding Discovery 结论和四表发布。

复现自动化测试可在仓库根运行 `python tests/test_native_review.py`，其余脚本同样运行。合成控制流测试在内存里模拟模型回答，不能作为真实读图成绩。

# 视觉阶段操作手册

没有独立运行器的 VS Code Agent 可使用[原生辅助试读](./native-review.md)。明确选择 --mode native，不能自动降级正式任务。下文为 Trusted 正式路径，原生 trial 不执行下文的 migrate、sync 或签名接入。

适用范围为用户提供照片的四表任务。所有路径、照片、台账、运行器回执和测试输出仅留在获准本地环境。不要上传到公共仓库、外部服务或公开 Issue。命令从完整仓库根目录运行。以下用 PowerShell 示例，先按 SKILL.md 做版本预检。

## 1. 输入与恢复

明确本次获准照片根目录，核对总数、子目录、格式和产品范围。不要猜测照片在固定车型路径。只扫描该目录；BOM、资料和生成物分开保存。兼容 jpg/jpeg/png/webp/bmp/tif/tiff；常见不支持格式会阻断，其他后缀仍需核对。先在本地转换并保留映射。多帧图片请先拆帧。若资料缺失，不得假定这就是全量。

```powershell
$p = ".github/skills/ev-teardown-benchmark/scripts"
$root = "photos/SYN"
$d = "tmp/SYN-run-01"
python "$p/surface_scan.py" index --photos $root --out-dir $d --product-id SYN --scope-id assembly
python "$p/vision_review.py" next-batch --discovery $d --photo-root $root --limit 5
```

仅首次 index。新会话先重验版本，复用原目录；旧版无 run_id 时先备份，在原目录执行一次 `vision_review.py migrate --discovery $d --photo-root $root`。迁移保留原 CSV 和 ID，首次返回 PREFLIGHT、退出码 2 属于未验证状态。旧 reviewed 标记均不算回执。若目录、哈希或身份变化，停止并核对范围，不覆盖历史记录。已有业务记录先备份再 sync，它会以签名观察替换相应照片的 Status 和 Reason。

## 2. 阶段与退出码

| phase | 行动 |
|---|---|
| PREFLIGHT | 独立运行器发送 vision-test.png，核验六个色格。缺少运行器、可信公钥或模型图像输入时停在此处，报告 VISION_UNVERIFIED，不生成视觉结论。 |
| OVERVIEW | 顺序查看每页 12 张的联系表，使用真实图像块，保留逐页回复。 |
| ORIGINAL | 每张可解码原图单独发送，默认每批 5 张，上限 10。不得用缩略图代替原图。工具只返回 URI、标题或曾展示占位文本按失败处理。 |
| ROI | 在 surface-ledger.csv 登记有特征、无法判定的原生像素框，运行 crop 后由运行器逐个发送。ready=false 时先生成裁切。 |
| REVIEW | 当前图像队列清空。同步、补齐关联、检查内容；后续新增有特征或无法判定的表面会重新打开 ROI 队列。 |
| PAUSED | 同一目标已失败两次，排查权限、图像传输和配额。修复后由运行器显式指定 retry，禁止自动无限重试。 |

运行器每批后重读状态。next-batch 的 0 仅表示已通过预检且未暂停；**完整验收用 review-check**。2 表示需要接入、重新预检、恢复或处理错误。VISION_UNAVAILABLE 代表权限不足，VISION_INTERRUPTED 代表超时或断开，VISION_UNVERIFIED 包含失败的预检、缺失图像确认与不合规响应。会话、模型或上下文重置后使用新 session ID 并重新预检。已签收的图片保留。恢复不按 CSV 行号跳过。未成功的目标留在队列，失败后先重新预检，再减到单张。只对实际解码失败的照片标记 unreadable 并在 0-Scope 披露 LIMITED。工具故障不能改用无图任务。

```powershell
python "$p/vision_review.py" sync --discovery $d --photo-root $root
python "$p/surface_scan.py" crop --discovery $d --photo-root $root --photo-id P0001 --box 30,40,200,210
python "$p/vision_review.py" review-check --discovery $d --photo-root $root
python "$p/surface_scan.py" discovery-check --discovery $d --photo-root $root
```

sync 只写已验证原图的状态和观察，Agent 补齐 Record IDs、View。旧 DETAIL-PENDING 标记需按签名观察逐项复核并手动移除后再 sync。先观察，再与 BOM 对照。每个位置与表面分别记录，框用存储像素坐标，留意 EXIF 旋转。功能推断、对合对象、替代解释写入表面及路径台账，不在签名 Reason 内追加。跨批保持稳定 ID；先做 review-check，再按 finding-discovery.md 完成路径、候选及价值分诊，最后 discovery-check。披露格式示例为 `Finding Discovery: COMPLETED; 114 indexed, 114 detail reviews`，存在限制用 LIMITED 并保留真实计数。

## 3. 运行器接入边界（管理员）

仓库不包含 VS Code 插件或云端模型凭据。只有插件/模型网关实际支持下述接口才能完成自动验收。纯聊天窗口无法自行补签。遇到缺失时只交进度、已知错误和下一批 ID，不假装任务在后台执行。

- 在可信服务中独立部署经核对的 scripts 副本及 requirements.txt，不得由签名服务从 Agent 可写目录导入代码。安装 Ed25519 原始 32 字节公钥的单行 Base64 到 Windows 的 C:/ProgramData/EVBenchmark/runner.pub 或 Linux 的 /etc/ev-benchmark/runner.pub。私钥仅在服务密钥区。公钥和相邻 records 目录由服务管理，只有获准审阅者/Agent 可读且不可改。文件系统需支持硬链接。生产验收在可信副本复查。
- 服务自行固定授权根目录、任务范围、模型和 session。只接受已核对的输入范围，不运行 Agent 提供的代码。调用 `vision_recorder.run_batch(key, directory, root, session, model, invoke, limit=5)`，directory 和 root 为绝对 Path。每次返回一个批次的事件。一次一个请求，完成一项即持久化。按状态循环至 REVIEW、PAUSED、文件未就绪或失败；无新事件就停止。故障排除后的显式 retry 仅传入目标 ID。不得让 Agent 调用任意签名接口。
- invoke(image_bytes, prompt) 必须由可信模型传输层实现，实际发送所给字节作为单独图像内容，禁用工具、历史和答案读取。只有确认该请求携带图像块并收到模型回复时才返回三个字符串 (request_id, response_id, 原始观察文本)。只看到 URI、无法确认或发生转码时抛异常。当前严格要求原始编码字节与尺寸，不兼容自动缩图的通道；应先在合规环境处理输入并建立转换映射。回执无法证明供应商内部视觉处理精度。
- 回执为 records/<run摘要>/<六位序号>.json，签名覆盖规范化事件。绑定运行 ID、产品、范围、建账版本、原始清单、前一事件、输入摘要、尺寸、会话、目标、请求与响应及观察。测试目录只包含一次性模拟密钥和合成传输示例，禁止生产使用。挑战题是通路检测，答案可从图片计算；信任来自受控传输和签名。
- 现有命令仅控制仓库 CLI。服务端仍须限制正式发布权限并在交付前重验原始工作簿。无法阻止拥有任意文件写权限的用户另造文件。重复观察、争议性结构与对合关系必须由工程师复核。门禁不证明工程判断成立。

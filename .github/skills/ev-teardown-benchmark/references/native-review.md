# VS Code 原生辅助试读 · Windows / Agent

本分支只恢复 Agent 调用现有图像工具的路径。Python 不会访问模型、购买 API 或代替 Agent 调用工具。签名验收保持在独立路径。只允许使用公司已批准的模型和数据通道。不要上传照片、路径、响应、调试日志等到公开仓库。

## 首次准备

在原仓库根目录用 Windows PowerShell 创建单独工作树，保留原目录所有证据。如果已有试验工作树就复用它，不重复创建。确保授权工作区能读到原图、能在发现目录下新建 native-review 子目录。无需复制原图。示例目录仅在与本次输入一致时使用。

```powershell
git fetch origin refs/heads/fix/native-vision-review:refs/remotes/origin/fix/native-vision-review
if ($LASTEXITCODE -ne 0) { throw "Fetch failed" }
git -c core.autocrlf=false worktree add --detach ../EV-native-trial origin/fix/native-vision-review
if ($LASTEXITCODE -ne 0) { throw "Worktree creation failed" }
code -n ../EV-native-trial
```

在新窗口 Agent 模式选 GLM-5.3-Flash。让 Agent 明确读取本工作树的 SKILL.md，检查加载路径和工具列表。若公司插件未自动发现，明确引用本工作树中的文件。不要沿用旧 Copilot 用户副本。以下在**新工作树根目录**运行，路径示例假设原仓库目录名为 EV-teardown-analysis2。先核实实际加载位置。版本验证失败时停止，不能禁用 TLS 或跳过。原生模式只需要 Python 3.10+ 和 Pillow。

```powershell
$skill = Resolve-Path ".github/skills/ev-teardown-benchmark/SKILL.md"
$p = ".github/skills/ev-teardown-benchmark/scripts"
python "$p/verify_skill_version.py" --repo-root . --active-skill "$skill" --native-trial --json
if ($LASTEXITCODE -ne 0) { throw "Trial version not verified" }
```

确认返回 VERIFIED_NATIVE_TRIAL。原工作树若名称不同只改 $old。$root 必须是 photo-index.csv 中 Path 的相对根，例如 Path 已含 Rear Inverter/ 时不要重复附加这一层。脚本会核对清单、ID 和文件 SHA256。有 114 张索引的任务绝不再 index、migrate 或 sync。

```powershell
$old = Resolve-Path "../EV-teardown-analysis2"
$d = Join-Path $old "tmp/ex90-rear-discovery-v3"
$root = Join-Path $old "photos/ex90-rear-inverter/Rear Inverter"
$v = "$p/vision_review.py"
$sid = [guid]::NewGuid().ToString("N")
$opts = @("--mode","native","--session",$sid,"--model","GLM-5.3-Flash","--limit","3","--discovery","$d","--photo-root","$root")
python $v next-batch @opts
```

如每次 Shell 调用为独立进程，记录同一会话的 sid，在命令中复用同一组完整参数。不要每张图产生新 sid，也不要将同一会话的参数带入新会话。只用一个写入者，按顺序执行。

## 给 Agent 的执行指令

1. 读取返回 JSON。mode=native、status=VISION_UNVERIFIED、formal_accepted=false 是预期结果。退出 0 只表示辅助操作成功。依据 phase 和 next_batch 前进。首张必须是随机探针。若有现成图像工具，立即对 next_batch 中 ready=true 的路径逐个实际调用 `view_image`，不要只列路径、读取文件头或从 BOM 猜内容。工具名不同则先确认是可返回图片的等价工具，记录真实引用。没有工具时记录 no-tool 并停下。
2. PREFLIGHT 用视觉回答六个色块，依次用 R、G、B 表示红、绿、蓝。禁止脚本取色或查看答案。脚本不把探针答案写入日志，不把挑战通过当作模型图像输入证明。仅在当前上下文确实有图像时记录 pixels。$id、$observation、$ref 均来自本次实际调用，缺少调用 ID 时省略 --tool-ref，不得虚构。不要将原始 URI 或整个调试日志当作引用。
3. 每张图后立即记录。下面两种记录二选一。观察写具体可见形态和位置，分开记录证据不足，不要以编号变化伪装不同观察。空响应、工具报错、无工具分别将 uri 替换为 empty、error、no-tool。

```powershell
python $v record @opts --target $id --input pixels --observation "$observation" --tool-ref "$ref"
python $v record @opts --target $id --input uri
```

4. 以每次 record 返回的 next_batch 为准。OVERVIEW 每次一页，ORIGINAL 每批 3–5 张，推荐 3，每个 ID 都独立查看。重复内容报告 duplicate_content_ids，不共享完成标记。成功即推进，不等用户逐批确认。失败会退出 2，先读 JSON，错误目标保留，降至单图处理；任意连续两次失败或缺工具时 PAUSED。每个目标自动最多两次。不要反复改名、重存或生成验证码。PAUSED 或 BLOCKED 必须暂停并报告，不能无限重开。
5. ROI 在原图后，按 surface-ledger.csv 已登记的有特征或无法判定的原生框排队。ready=false 时先执行下例。新候选先记在辅助笔记，必要时单独看局部；不得覆盖历史台账。新登记的 ROI 再执行 next-batch 会重开队列。无有效原生框时先核实位置，不得编造坐标。

```powershell
python "$p/surface_scan.py" crop --discovery $d --photo-root $root --photo-id $photoId --box "$box"
python $v next-batch @opts
```

6. 新会话、上下文压缩、模型切换时重验版本，用新 sid 和实际模型名重跑 next-batch，重新看探针。已保存的观察保留来源，不重用旧上下文中的像素。排查后确需重试已达两次的原图、概览或裁切时，仅在新会话首次 next-batch 加 `--retry <目标ID>`，保留失败历史。压缩后同一 sid 可显式加一次 --restart-session。哈希变更时暂停核实，不重建清单。
7. AUXILIARY_ONLY 只表示可读原图和当前已登记 ROI 均有自报记录。另报 unreadable 数、各阶段待办和重复内容。可整理待验证候选，不允许宣称完成 Finding Discovery、写正式结论或用 --limited-no-photo。辅助日志在发现目录的 native-review/progress.json；它可以被 Agent 修改，independent_input_confirmation 始终为 false。正式路径不读此文件。native review-check 永远退出 2。正式验收需要 Trusted 重新校验和真实独立回执。

## 本机定位

先在合成探针上观察工具返回。若 VS Code 版本和组织策略允许，在 Agent Debug Logs 查工具调用，在 Chat Debug View 查随后模型请求中是否有图片内容或仅有文本。缺失或脱敏字段记为未知。用相同模型比较新会话与旧会话，首次与重复访问，压缩前后。调试内容可能包含内部资料，只在获准环境检查。调试日志与截图不作签名凭据。

# MultiPPT

在一台 Windows 电脑上，按规则连接不同屏幕中的 PPT 放映。每个通道都可影响其他通道或自身，没有固定主控。

当前已有 **Python 命令行、配置校验、PPTX 对象检查、联动调度、模拟适配器和 PowerPoint 原生适配器**。原生画面、动画和媒体交给本机 PowerPoint 播放。物理多屏与长期稳定性验收尚未完成，当前仍是技术原型。

**一份 YAML 文件就是一场演出**，保存 PPT 路径、运行方式和规则。默认沿用 PPT 内部的放映设置与屏幕选择；只有 YAML 明确填写的播放选项才覆盖原设置。不需要演出 ID、版本号或另一份本机配置。

## 先跑模拟演出

在项目目录中打开 PowerShell；已有 `.venv` 时可跳过创建：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m multippt validate examples\01-page-links\show.yaml
.\.venv\Scripts\python.exe -m multippt inspect examples\04-live-demo\slides\b.pptx
.\.venv\Scripts\python.exe -m multippt run examples\01-page-links\show.yaml
```

00–03 示例在 YAML 中设置了 `runtime.mode: simulate`，可直接运行；上面的 01 示例进入控制台后可输入 `goto A details`、`status`、`quit`。模拟模式不启动 Office，也不要求 PPT 文件存在，演练的是规则与虚拟页面状态；动画点击只记录，不播放真实动画。[04-live-demo](examples/04-live-demo/show.yaml) 则已附两份生成的 PPTX，供真实排练。

## 用 PowerPoint 排练

需要 Windows 和已安装的桌面 PowerPoint。04 示例在 YAML 中选择 `runtime.mode: rehearsal`，并为两个通道明确设置 `playback.showType: window2`，让真实放映窗口按各自选定屏幕分组平铺：

完成上述环境安装后，也可直接双击 [run-demo.cmd](run-demo.cmd) 启动下述排练。

```powershell
.\.venv\Scripts\python.exe -m multippt run examples\04-live-demo\show.yaml
```

`rehearsal` 只平铺最终使用 `window` 或 `window2` 模式的 PPT，不会把全屏 PPT 改成窗口。进入控制台后可输入 `goto A linked`、`status`、`pause`、`resume`、`quit`。完整命令见 [使用说明](docs/usage.md)。

普通左键点击空白处会按 PowerPoint 原生动画顺序推进；自定义点击动作、链接和禁止鼠标换页的页面仍遵循文稿设置。当前交互窗口模式已在本机 PowerPoint 16.0.20326.20318 验证，原生控件栏仍可能显示。更新后请在旧进程中输入 `quit`，再重新启动排练。

正式放映时，省略 `runtime.mode` 或填 `normal`，省略通道的 `playback` 即沿用 PPT 原设置。屏幕也默认沿用 PPT 的选择；只有需要覆盖时，才列出显示器并在对应通道填写 `displayId`。多个通道允许使用同一屏幕。

```powershell
.\.venv\Scripts\python.exe -m multippt screens
.\.venv\Scripts\python.exe -m multippt run examples\04-live-demo\show.yaml
```

`deck`、`runtime.script` 和 `runtime.log` 的相对路径均以 YAML 所在目录为基准，也接受完整 Windows 盘符或 UNC 路径。运行模式、脚本和日志统一在 YAML 中设置，启动命令只需 `run SHOW`。字段见 [配置规范](docs/configuration.md)。`validate` 与 `inspect` 均不等同于放映验收。

## 当前能力边界

| 功能 | 当前状态 |
| --- | --- |
| 对等页面联动、自作用、优先级、级联、暂停与手动接管 | 已有调度器与模拟运行入口 |
| PowerPoint 原生放映、跳页与点击动画步 | 已有适配器；点击动画仅支持推进下一步，真实多屏和稳定性验收未完成 |
| 原有形状触发器 `shapeTriggered` | 仅模拟支持；原生模式阻止启用此类规则 |
| WPS | 尚无运行适配器；真实运行会拒绝 WPS 通道 |
| 图形界面、独立 worker 进程 | 尚未实现 |
| 30 分钟、100 次操作的物理多屏验收 | 尚未完成 |

原生 `gotoClick` 目前只接受 `clickIndex = 当前点击序号 + 1`，通过一次 `View.Next()` 推进。同序号、跨步和回退请求会失败，不自动循环推进或重播。04 示例中 B 从第 0 步推进到第 1 步，已在单屏双窗口下观察到后台动画显示，无需激活 B；这不代表任意动画均已验收。schema 和模拟模式允许抽象点击序号，模拟通过不证明原生支持该序号的任意跳转。

本机探测中，原有形状触发动画能够显示，但未收到对应的 `SlideShowNextClick` 回报，因此尚不能把它作为可靠的跨 PPT 触发来源。当前不能宣称已完成原生触发器功能或 PowerPoint/WPS 双兼容首版。

继续阅读：[使用说明](docs/usage.md)、[开发与验证记录](docs/development-status.md)、[最简配置](examples/00-minimal/show.yaml)、[配置规范](docs/configuration.md)、[功能目标](docs/functional-scope.md)、[实现方案](docs/implementation-plan.md)。

## 配置编写技能

[multippt-config](skills/multippt-config/SKILL.md) 提供演出 YAML 的编写和审查指引，可将整个 `skills/multippt-config` 目录复制到 Codex 的个人技能目录后使用。动画组播放后的续页应在 PPT 内完成，不能用 `gotoSlide` 或固定等待替代动画完成；配置只负责所需联动。

## 测试与许可

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

自动化测试不启动 Office；`tools/verify_native_settings.py` 和 `tools/verify_native_recovery.py` 为需要桌面 PowerPoint 的原生验收工具。

本项目采用 [MIT License](LICENSE)。Microsoft PowerPoint、WPS 及第三方依赖各自遵循其许可，仓库不包含 Office 软件。

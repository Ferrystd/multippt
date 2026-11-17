# 使用说明

当前提供命令行原型，可离线检查配置与 PPTX、模拟联动，或通过本机 PowerPoint 运行真实文稿。物理多屏与长期稳定性验收尚未完成。

## 安装与命令入口

在项目根目录中执行以下 PowerShell 命令。已有 `.venv` 时无需重新创建：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m multippt --help
```

当前代码兼容 Python 3.8。模拟、配置校验和 PPTX 检查不需要 Office；显示器枚举与原生放映面向 Windows，原生放映还需要已安装的桌面 Microsoft PowerPoint。

每场演出只使用一份 `.yaml` 或 `.yml` 文件，不填演出 ID 或版本号。`deck`、`runtime.script` 和 `runtime.log` 的相对路径以这份文件所在目录为基准，不以启动命令时的工作目录为基准；也可使用完整 Windows 绝对路径。具体写法见 [配置规范](configuration.md)。

命令入口保留 `run SHOW`、`validate SHOW`、`inspect PPT`、`screens` 和 `--help`。运行模式、脚本与日志都写入演出 YAML，不再通过命令行选项传入。

## 检查配置与文件对象

```powershell
.\.venv\Scripts\python.exe -m multippt validate examples\04-live-demo\show.yaml
.\.venv\Scripts\python.exe -m multippt inspect examples\04-live-demo\slides\b.pptx
```

- `validate` 检查 YAML 结构、别名引用和路径规则，在内存中补齐程序默认值，不改写配置。多个通道可以使用同一显示器。
- 当 `runtime.mode` 为 `normal` 或 `rehearsal` 时，额外检查最终 PPT 路径是否存在；`simulate` 不要求实际文稿存在。文件存在不证明真实页面、形状身份或播放能力有效。
- `inspect` 直接读取 PPTX 的 OOXML，列出页面编号、`slideId`、`shapeId`、名称、文本及文件中可识别的触发关系。它不会启动 Office；读到触发关系不代表原生事件监听有效。

校验成功时的 `resource-not-verified` 表示实际页面、形状、显示器和软件能力尚未通过该命令验证，并不是配置语法错误。

## 三种运行模式

| YAML 中的 `runtime.mode` | 是否启动 Office | PPT 文件 | 屏幕与窗口 |
| --- | --- | --- | --- |
| `simulate` | 否 | 不要求实际文件存在 | 不连接物理屏幕 |
| `rehearsal` | 是，使用 PowerPoint | 必须存在 | 按最终选定屏幕分组，只平铺窗口放映 |
| `normal`（省略时的默认值） | 是，使用 PowerPoint | 必须存在 | 沿用 PPT 原设置，只应用 YAML 显式覆盖 |

每次运行只选择一种模式。模拟模式的 `observed` 表示虚拟状态已更新，不代表屏幕或原生动画通过验收。

### 模拟完整流程

```powershell
.\.venv\Scripts\python.exe -m multippt run examples\01-page-links\show.yaml
```

00–03 示例已配置 `runtime.mode: simulate`。上面的 01 示例运行后，在控制台中输入 `goto A details`、`status`，即可观察 A 带动 B。`gotoClick` 在模拟模式只记录点击动画步，不播放动画。schema 和模拟模式允许抽象点击序号，但模拟通过不证明原生支持任意序号跳转。配置 `runtime.script` 可自动执行命令，见下文。

### 单屏真实排练

```powershell
.\.venv\Scripts\python.exe -m multippt run examples\04-live-demo\show.yaml
```

[04-live-demo](../examples/04-live-demo/show.yaml) 已附 `slides/a.pptx` 和 `slides/b.pptx`；B 的第二页有一个点击动画。示例设置 `runtime.mode: rehearsal`，且每个通道明确选择 `playback.showType: window2`。进入控制台后输入：

```text
goto A linked
status
goto B back
status
quit
```

第一步按规则请求 B 跳到 `linked` 页，再从第 0 步推进到第 1 个点击动画步。`goto B back` 按另一条规则让 A 回到 `ready`。本机单屏双窗口复测中，在 A 使用右方向键进入对应页面后，已看到后台 B 的 `LINKED` 标题实际出现，无需先激活 B；这是该样例的视觉结果，不代表其他动画或物理多屏均已验收。

也可直接用普通左键点击放映画面的空白处，按 PowerPoint 原生顺序推进动画和页面。在 B 手动进入第二页、尚未播放动画时，第一次点击显示 `LINKED`，下一次才翻页；A 联动进入该页时已执行第 1 个动画步，此后点击会继续前进。程序保留文稿的自定义点击动作、链接以及禁止鼠标换页的设置，不统一改写这些行为。

这个示例使用 `ppShowTypeWindow2` 交互窗口模式；它是示例的显式选择，不是程序对所有 PPT 的默认覆盖。本机 PowerPoint 16.0.20326.20318 已验证该模式下 A/B 切换后的首击和上述动画顺序。PowerPoint 自带控件栏仍可能显示。这些结果仅覆盖本机版本与所测样例；更新代码后，旧进程须先输入 `quit` 再重新启动。

排练不会把原本全屏的 PPT 改成窗口。程序只对最终 `showType` 为 `window`（2）或 `window2`（4）的放映，按其原生或显式指定的屏幕分组平铺；`speaker`（1）与 `kiosk`（3）保持全屏行为。同一演出可混用窗口与全屏模式。

**原生点击动画目前仅支持下一步。** 目标 `clickIndex` 必须等于当前点击序号加 1，适配器只调用一次 `View.Next()`。请求当前序号、跨过多个步骤或回退都会失败，不自动循环推进或重播。此前直接调用 `GotoClick` 曾出现数字序号更新但画面不显示的情况，因此当前不会把这种数字变化当作播放成功。实际文稿仍需在真实窗口中检查，脚本和接口日志不能替代视觉验收。

其他示例目录目前只提供配置，没有附带实际 PPT；它们可以模拟运行，原生运行前须绑定真实文件和对象。

### 正常多屏运行

```powershell
.\.venv\Scripts\python.exe -m multippt screens
```

默认无需填写 `displayId`：程序沿用 PPT 内部的屏幕选择。只有需要覆盖某个通道时，才将输出的实际标识填入该通道的 `displayId`；多个通道允许使用同一屏幕。

正常运行省略 `runtime.mode`，或设为 `normal`。省略 `playback` 以保留原生放映类型、循环、计时、动画、旁白、演讲者视图和滚动条设置。04 示例含显式演练覆盖，恢复原文稿设置前应移除它的 `runtime.mode: rehearsal` 和各通道的 `playback.showType: window2`。然后仍使用同一入口：

```powershell
.\.venv\Scripts\python.exe -m multippt run examples\04-live-demo\show.yaml
```

正常模式不会强制将窗口放映撑满屏幕或去除边框；对窗口设置 `displayId` 只移动到指定屏幕并保留尺寸。移动、重接显示器后应重新核对原生屏幕选择及显式绑定。启动记录基线，不会仅因某页已经打开就执行该页规则。

## 运行中的控制命令

页面和形状参数都填写配置中的别名，例如 `linked`；不是幻灯片页码或原生对象数字 ID。

| 命令 | 作用 |
| --- | --- |
| `status` | 刷新并显示当前页、连接状态以及收发开关 |
| `pause` / `resume` | 暂停或恢复联动规则；不暂停 PPT 自身的视频、动画或自动翻页 |
| `send A off` / `send A on` | 关闭或开启 A 发出的联动 |
| `receive B off` / `receive B on` | 关闭或开启 B 接收的联动 |
| `takeover A` | 同时关闭 A 的收发，便于人工操作 |
| `release A` | 重新开启 A 的收发；只处理新事件，不补发历史动作 |
| `goto A linked` | 手动跳到 A 的配置页面；发生匹配的有效页面变化时可触发规则 |
| `trigger A intro button` | 模拟指定形状触发，仅 `runtime.mode: simulate` 可用，别名须存在且页面当前已显示 |
| `wait 2` | 等待两秒，期间继续轮询事件 |
| `help` | 查看命令帮助 |
| `quit` | 退出当前会话并执行适配器清理 |

`slide=None`、`connected=True` 可以表示当前页面没有配置别名，或者原放映窗口仍在但暂时无当前页（例如翻过最后一页后的结束画面）。后者仍能接收 `gotoSlide`，收发开关保持原值；`gotoClick` 必须先恢复到明确的目标页。页面重新可读时只重建基线，不补发缺失期间的事件；成功执行跳页命令则按命令来源产生事件。

`connected=False` 表示通道已断开，其收发会关闭。真正关闭放映窗口、原窗口身份无法确认或命令执行结果不确定时，仍会停止该通道。`release` 不能替代重新绑定窗口；当前 CLI 没有自动重连命令，应结束会话、核对文件与屏幕后重新启动。更新代码后，已经运行的旧进程也需要输入 `quit` 再重新启动。

## 命令脚本与日志

在 YAML 的 `runtime` 中填写脚本和日志路径。例如在 04 示例中设置：

```yaml
runtime:
  mode: rehearsal
  script: rehearsal.txt
  log: logs/rehearsal.log
```

`runtime.script` 读取 UTF-8 文本，每行一条上述终端命令，可用 `#` 写注释。它是终端操作的批处理，不是另一种演出配置。04 示例提供的 `rehearsal.txt` 依次演练双向联动、暂停与恢复；脚本读完或执行 `quit` 后结束会话。省略 `script` 可使用交互控制台。

`runtime.log` 向指定的文本文件追加运行记录，包含命令、事件与动作结果；省略时只输出到控制台。程序在完成路径保护检查后创建缺失的日志父目录；日志路径不能与演出 YAML、PPT 或命令脚本相同，也不能用这些文件的符号链接或硬链接。日志不用于加载配置或恢复历史动作。

这两个路径都相对 YAML 所在目录解析。没有 `seconds` 配置或命令行时限选项；需要有界运行时，可以让命令脚本包含 `wait 30` 和 `quit`。`wait` 期间继续轮询事件，但不能强行取消阻塞中的 COM 调用；当前仍未使用独立 worker 进程。

## 当前未交付的能力

- 原生 `gotoClick` 的跨步、回退和重播未支持；只支持上文说明的下一步推进。模拟模式接受的抽象序号范围不能视为原生能力承诺。
- `shapeTriggered` 仅在模拟模式可用；原生模式会阻止启用这类规则。本机探测能看到原有触发动画，但没有收到对应的 `SlideShowNextClick` 回报，不能据此驱动可靠联动。
- WPS 运行适配器未实现，真实运行会拒绝 WPS 通道；模拟 WPS 配置只演练规则，不证明 WPS 兼容。
- 图形界面、独立 worker 进程，以及 30 分钟、100 次操作的物理多屏验收尚未完成。

页面联动、指定点击动画步与原有形状触发器是不同能力。当前已有可执行代码，但尚不能宣称完成了原生触发器要求或 PowerPoint/WPS 双兼容首版。

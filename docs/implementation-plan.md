# 多屏 PPT 联动程序实现方案

日期：2026 年 11 月 16 日。当前已有 Python CLI、联动调度、模拟适配器和 PowerPoint 原生适配器；真实多屏与长期稳定性验收未完成。

当前 CLI 与 PowerPoint COM 调用运行在同一进程的主 STA 线程。下文保留目标架构及未来约定，专用线程/独立 worker、WPS 适配器和图形界面尚未实现；`shapeTriggered` 当前仅模拟支持，原生阻止启用。实际运行方式与能力边界见 [使用说明](usage.md)。

第一版主程序和规则核心使用 Python，PowerPoint 适配器通过 pywin32 调用本机已安装的桌面 PowerPoint COM 接口。首轮先做命令行与事件日志原型，关键能力通过后再完成 Python 桌面界面，界面框架尚未决定。PowerPoint 与 WPS 各自负责原生放映，WPS 仍是完整兼容交付目标；程序通过独立适配器统一管理屏幕、规则与状态。全部放映通道对等，每份 PPT 均可通过规则影响其他 PPT 及自身，不设置全局主控通道。功能交付范围见 [功能范围](functional-scope.md)。

## 模块划分

| 模块 | 职责 | 首版做法 |
| --- | --- | --- |
| 控制台 | 项目、通道、规则、运行状态和手动接管 | 首轮命令行与事件日志；之后实现 Python 桌面界面，框架另行选择 |
| 联动核心 | 按任意来源匹配规则、生成含自身在内的目标动作，处理级联、冲突、循环和重复执行 | 纯 Python 逻辑，不依赖 Office；可用模拟适配器验证 |
| PowerPoint 适配器 | 打开文稿、创建放映、订阅事件、读状态、调用目标动作 | pywin32 调用本机 COM；同一个 STA 队列串行调用，维持消息泵及事件订阅 |
| WPS 适配器 | 将 WPS 的事件和控制方式转换为统一接口 | 优先验证桌面 JS 加载项，通过本机通信桥连接控制台 |
| 屏幕管理 | 枚举显示器、绑定通道、定位窗口、处理缩放和断连 | Python 调用 Windows 显示器与窗口接口，结合软件放映窗口属性实测 |
| 项目与记录 | 在同一文件保存演出规则、文稿路径、软件和屏幕；分别记录运行状态、能力结果和执行记录 | 一场演出对应一份 YAML；用户只填必要项和例外行为，运行记录独立存储 |

沿用现有 Python YAML 解析、校验和默认值补全工具。不把业务逻辑写进各份 PPT 的宏里；规则统一保存在项目中，软件专用插件只承担必要的事件获取、明确绑定和命令执行。具体字段和执行契约见 [配置规范](configuration.md)；配置仅支持 YAML，无 JSON 配置输入、导入或导出。

演出配置不含演出 ID、版本号、文件类型、schema 地址、规则编号或防环上限；一份 YAML 包含完整演出，无本机分文件。第一版不读取或写入独立用户偏好、全局配置，也不实现跨演出的配置继承。程序控制项来自当前演出文件和内置默认值；屏幕与播放选项省略时保留 PPT 原设置，不补入固定播放值。schema 由程序加载，加载器补全程序默认值而不回写演出文件；`null` 不视为省略。未来不兼容格式须明确报错或迁移，不猜测旧格式。A、B 等通道别名只在当前文件内有效，不是全局身份。

CLI 仅接收 `run SHOW`、`validate SHOW`、`inspect PPT`、`screens` 与帮助入口。`runtime.mode` 选择 `normal`（默认）、`rehearsal` 或 `simulate`；`runtime.script` 与 `runtime.log` 统一由 YAML 提供，路径相对演出文件目录。脚本结束退出会话，没有独立的时限配置。

## PowerPoint 接入

通过 pywin32 访问 PowerPoint COM，调用 Presentations.Open 打开指定文件，通过 SlideShowSettings.Run 保留每个放映窗口的独立引用；以后按会话引用操作，不依赖 ActivePresentation，也不永久依赖可能变化的窗口索引。多放映窗口集合和 Run 的行为有[官方对象模型依据](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slideshowwindows)，实际多屏并发与失焦表现尚待原型验证。

订阅 SlideShowNextSlide、SlideShowNextClick 等事件。事件到达后，将来源窗口和相关动画信息交给适配器，再确认实际页面状态。NextSlide 是过渡前事件，因此不能立即把旧页当成新页，也不能简单用页码加一处理回退或任意跳页。[事件时序文档](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.application.slideshownextslide)

跳页动作使用 GotoSlide；`gotoClick` 当前仅支持推进到下一点击步，通过一次 View.Next 实现，直接 GotoClick 路线的本机视觉问题见 [开发记录](development-status.md)。内部页面绑定使用“已打开文稿实例加 SlideID”，执行时解析当前 SlideIndex；SlideID 在插页和重排时保持不变，但复制文件或替换文稿后仍须校验。页面和形状的原生 ID 是文稿内部定位信息，不要求用户另建演出 ID。[页面标识文档](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slide.slideid)

Office 对象模型不是线程安全的，忙碌或弹窗期间调用还可能被拒绝。Python 适配器在专用线程初始化 STA，固定在该线程创建和使用 COM 对象、订阅事件，并持续运行消息泵；事件订阅对象在会话期间保持有效引用。所有调用进入串行队列，不把 COM 引用随意交给其他线程。处理忙碌状态和有限次数的可重试失败；事件回调只收集必要信息，不在回调内等待复杂跨文稿操作。[Office 线程模型](https://learn.microsoft.com/en-us/visualstudio/vsto/threading-support-in-office?view=visualstudio)

技术验证阶段可先使用进程内 STA 队列。进入现场可用版本时，将 PowerPoint 适配器放入独立 Python worker 进程，通过本机进程通信只传递普通数据形式的命令、事件和结果；COM 对象始终留在所属 worker 的 STA 线程中，不跨进程传递。这样可以隔离阻塞调用，避免拖住控制台。命令超时只代表结果尚不明确，不代表 COM 调用已取消；重连后先核对目标状态，不盲目重放动画命令。控制台不自动终止用户的 PowerPoint 进程。

## 原有触发器的接入顺序

首先验证被动监听：读取交互动画序列、触发对象配置，观察 SlideShowNextClick 中的 Effect 是否能准确关联到用户点击的对象。对每个通道采用同一套订阅机制，需要覆盖同页多个触发器、一个触发器影响多个动画、重复点击、自动动画、失焦放映以及自身动作产生的回调。

Timing.TriggerShape 是触发关系配置，Effect.Shape 是动画作用的对象；配置存在不能证明每次运行都会收到对应事件。GotoClick 的点击序号也不能直接当作任意对象触发器编号。[点击事件](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.application.slideshownextclick)、[触发对象](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.timing.triggershape)、[动画步控制](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slideshowview.gotoclick)

如果被动监听覆盖不足，再验证显式绑定：通过 PowerPoint 加载项为演出副本中的指定形状添加联动入口。ActionSettings.Run 可以调用已加载的全局宏，并接收被点击的形状；插件将命名事件传给控制台。该方式会触及对象动作配置，必须检查现有动作，并验证与原有触发动画共存，不能直接覆盖原设置。[形状动作接口](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.actionsetting.run)

宏桥接只是候选，不预先要求每份文稿改成 PPTM，也不预先绑定到 VSTO。插件格式、加载方式和运行条件在原型通过后确定。不静默降低 Office 宏安全设置。

原型不通过时保留明确失败结论，继续调整触发采集方式；控制台按钮不作为原有触发器功能的替代验收。动画结束后联动留待后续，不能用预设时长或 GetClickIndex 冒充实际完成通知。

## WPS 接入与兼容

WPS 使用桌面 wpp 对象模型作为依据，验证 SlideShowWindows、SlideShowWindow、SlideShowView 与 ApiEvent 的实际行为。相同接口名称只用于建立统一抽象，不据此推断两款软件的时序和覆盖范围相同。[窗口接口](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wpp/SlideShowWindow/obj)、[放映控制接口](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wpp/SlideShowView/obj)、[桌面事件](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/event/wpp-event)

JS 加载项通过回环地址上的 HTTP 或 WebSocket 与本机 Python 程序通信，首轮验证确定具体机制。连接只接收本演出会话的结构化消息，以会话令牌验证来源；不开放任意代码执行入口。WPS 官方 wpsjsrpcsdk.js 可作为启动客户端、调用加载项及接收回传消息的候选，但不能把其网页接口直接当成 Python 接口。[WPS 集成 SDK](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-integration-business-system-development)

先验证目标版本能安装并持续运行加载项、接收事件、在后台控制目标窗口，再实现完整适配。部署按当前 wpsjs publish 流程；从 12.1.0.16910 起，旧的修改 oem.ini 加载方式受到限制。[加载项部署说明](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/addin-overview)

兼容结果按能力记录：多窗口放映、跳页、动画步、页变更监听、对象触发识别、窗口定位。以已测试的软件版本和实际样例限定支持范围。WebOffice 的 TriggerPlayEvent 等在线 SDK 事件不作为桌面能力的证据。

## 统一事件与命令

| 类型 | 主要内容 | 处理约定 |
| --- | --- | --- |
| 观察事件 | 会话、事件编号、来源通道、文稿、页面、触发对象、动画对象、事件类别、观测时间、执行链与父命令关联 | 区分用户操作、原生自动播放、程序命令产生的变化和来源不明的状态变化 |
| 联动规则 | 内部规则身份、任意来源条件、目标动作列表、启用状态、优先级、动画重播策略、是否接收联动事件 | 来源与目标可相同；默认由外部有效事件启动，显式配置后允许级联 |
| 执行命令 | 命令编号、执行链编号、来源事件编号、内部规则身份、目标会话、页面或动画参数、预期状态 | 目标已关闭、关闭接收联动或会话过期时拒绝执行 |
| 执行结果 | 已发送、调用返回、状态已观察到、失败或结果不明 | 将接口返回与画面实际显示区分记录，不伪造完成回执 |

Office 原始回调不会自动带上程序生成的命令编号。适配器需要结合目标会话、待执行命令和预期状态关联回报，正确关联后继承执行链，而不是创建新的根事件。来源不明的回报不自动启动新链或继续级联，并记录诊断信息；无法可靠区分的事件类型不宣称支持级联。去重按有效动作处理，不能只用较长的时间窗口吞掉用户连续点击。

调度器先生成不可变的来源状态快照，固定匹配规则与动作列表，再向目标派发。因此来源与目标为同一通道时，动作导致的跳页或状态变化不会修改本次匹配结果。原生触发动画由软件自身执行，控制台只执行规则明确增加的动作；自身跳页造成的原动画中断应在规则试运行中可见。

每条执行链记录已执行规则集合和累计动作数。内部规则身份由配置快照和规则数组位置确定，不按内容哈希合并，也不写进用户文件；重载配置不继续旧链。同一规则在同一链内最多执行一次，程序固定 `MAX_ACTIONS_PER_CHAIN = 64`，按实际尝试下发次数计数，达到上限则停止剩余排队动作并报告路径，不能撤销已下发动作。自作用规则、双向规则和多通道环使用同一机制。独立用户操作或可识别的原生自动播放事件创建新链，不受旧链的已执行集合限制。

同一事件匹配到多条规则时，按优先级和稳定配置顺序，为每个目标通道保留最高优先级规则的一组动作；被抑制规则的其他目标仍可执行。保留单条规则对同一目标的动作顺序，不承诺跨目标的视觉同时性。不同来源事件按接收顺序排队，各目标会话串行执行。自身动作不使用绕过队列的特殊调用路径。已处于目标状态且不要求重置动画的跳页可跳过；动画推进不能按最终状态相同随意合并。同一目标动作失败后跳过该规则尚未执行的该目标动作，其他目标继续；结果不明不自动重发，也不重跑整条规则。

每个通道在当前运行会话中维护发出联动和接收联动两个开关，不作为用户偏好跨演出保存或恢复。手动接管默认关闭两者，恢复时只接收新事件；显式校准必须选定规则和来源快照，不使用默认主控文稿，也不补发历史触发器事件。

一份演出 YAML 保存文稿路径、播放软件、运行方式、可选的屏幕与放映覆盖、逻辑页面与对象别名及其原生 ID。`deck` 接受相对 YAML 所在目录的路径和完整 Windows 绝对路径（盘符或 UNC），兼容 `/` 与 `\`，拒绝网址、空字符、盘符相对路径和无盘符根路径。路径只用于找到文稿，不是永久身份；改名或移动后需要更新路径，不能按同名文件猜测。运行中按已打开的文稿实例关联事件与命令。当前页面、会话及执行历史属于独立运行状态，不写入配置。文件修改后重新扫描，发现绑定失效时要求修复，不按旧页码或坐标猜测。`validate` 检查结构与引用，在正常和排练模式另检查文稿存在；模拟模式不要求文稿存在。真实页面、对象、设备及能力仍须由检查工具和适配器验证。

## 多屏与恢复

以扩展桌面为基础配置。默认沿用 PPT 原生屏幕选择，仅在通道填写 `displayId` 时覆盖，允许多个通道使用同一屏幕。可用设备信息和布局在运行时枚举，重启或热插拔后重新验证，不另存用户设备配置，也不把临时屏幕序号当成永久设备身份。

`playback` 只覆盖明确填写的 showType、loop、timings、animations、narration、presenterView 和 scrollbar，不在启动时统一改写。`rehearsal` 仅将最终 ShowType 为 2/4 的窗口按实际原生或显式指定屏幕分组平铺，不改变 1/3 的全屏行为。`normal` 不强制撑满窗口或去边框，窗口的显式屏幕覆盖只移动位置并保留尺寸。04 示例显式选择 Window2，因此历史交互测试不应被理解为所有文稿的默认播放策略。

先验证窗口化放映和软件提供的位置尺寸属性，再验证覆盖指定显示器的展示效果。Windows 提供显示器枚举和窗口定位接口，但仍须处理坐标单位、不同缩放比例与软件窗口行为；窗口集合存在不能证明所有多屏全屏组合都能正常并发。[显示器枚举](https://learn.microsoft.com/en-us/windows/win32/gdi/enumeration-and-display-control)、[窗口定位](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-setwindowpos)

断连后暂停受影响通道的收发联动并使旧会话命令失效。恢复连接不会自动按其他 PPT 的页面重定位；用户可保持当前位置，或明确选择规则与来源状态进行校准。需要重开放映时使用用户选择的恢复页面及约定的动画初始状态，不自动重放旧点击，不承诺恢复任意动画中间状态或视频进度。原生引擎故障可能影响同一引擎的其他通道，界面应反映实际影响范围。

## 实施顺序

1. 以 Python 命令行和事件日志制作最小原型，使用两份专用测试 PPT，验证两个放映窗口、任意来源的页映射、双向配置、原有对象触发器、自身动作和失焦动画。并行探测一个目标 WPS 版本的插件与接口能力。
2. 固定适配器的最小接口，使用模拟事件测试任意来源和目标、同一次动作去重、连续真实点击、显式级联、自作用与多通道循环、多源冲突、收发开关、手动接管及过期命令处理；级联原型另用三份文稿验证。
3. 原型通过后确定 Python 桌面界面框架，完成 PowerPoint 适配器和控制台，再补项目保存、屏幕绑定、规则编辑和现场状态。
4. 完成进程隔离、超时与恢复，按功能范围文档的真实多屏样例验收 PowerPoint 阶段。
5. 实现 WPS 适配器并复用同一套核心规则验收。两软件分别通过核心功能后完成首版兼容交付；同场混用单列后续验收。

首轮代码以可行性验证和事件记录为中心。技术门槛通过后再投入完整界面，避免在最关键的触发器能力尚不确定时扩展大量周边功能。

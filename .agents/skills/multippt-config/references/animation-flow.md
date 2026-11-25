# 动画流程与配置示例

在处理“播放动画组后下一页”、点击动画联动或审查已有动作列表时阅读。示例只演示配置语义，不能直接套用数字 ID 到用户文稿。

## 动画与换页的职责

示例需求：A 的讲解页有一组动画，完整播放后由 A 自己进入小结页；B 已停在等待页，希望 A 进入小结页时启动 B 的第一组点击动画。B 播完后的下一页也由 B 的原生播放流程负责。

应当这样编排：

1. 在 A 的 PPT 内设置动画先后与原生继续播放方式。自动换片是否等到整组动画完成，要检查实际文稿并试播，不能只按 YAML 中的秒数推算。
2. B 的等待页需要本来就能到达，并处于尚未执行第一个点击步骤的状态。不要假设把它列为第一个页面别名就会让 PowerPoint 从这里启动；原生起始页由 PPT 设置决定。
3. YAML 监听 A 实际进入小结页，确认 B 还在等待页后，推进 B 的下一点击步骤。
4. B 后续动画与换页继续由 B 内部处理。YAML 不补 B 的 `gotoSlide`，也不依次发一串点击来猜测动画组完成。

假设检查真实文稿后，取得 A 的小结页 `slideId: 259`、B 的等待页 `slideId: 270`；并实测 B 等待页的该组动画由第一个点击步骤启动，可写成：

```yaml
channels:
  A:
    deck: slides/a.pptx
    slides:
      summary:
        slideId: 259
  B:
    deck: slides/b.pptx
    slides:
      waiting:
        slideId: 270
rules:
  - when:
      type: slideEntered
      channel: A
      slide: summary
    conditions:
      - channel: B
        slide: waiting
    actions:
      - type: gotoClick
        channel: B
        slide: waiting
        clickIndex: 1
```

这里没有覆盖屏幕、放映类型、计时或循环。`conditions` 只检查页面，不检查点击序号；B 是否仍在第 0 个点击步骤由原生动作前置检查决定。B 已执行第 1 步时，再发 `clickIndex: 1` 会失败，不能声称此规则支持重复重播。用户若要求重复播放，应先明确如何在 PPT 内重新建立播放状态，并实测该流程。

若 A 启动时已经位于 `summary`，该规则不会自动执行。需要一次真实的页面变化才能得到 `slideEntered`。不要用同页跳转伪造启动事件。

## 必须拒绝的替代写法

以下列表即使语法合法，也不能用于“B 播完本页动画后进入下一页”：

```yaml
# 错误流程示意，不应作为可交付规则。
actions:
  - type: gotoClick
    channel: B
    slide: waiting
    clickIndex: 1
  - type: gotoSlide
    channel: B
    slide: next
```

第一条动作只核对点击步骤，不等待可见动画结束；下一条跳页可能立即中断动画。改成 `resetAnimations: false`、将跳页放到另一规则、使用自作用或级联，都没有修正时序。

同样不能用命令脚本中的 `wait 5` 再 `goto B next` 代替完成判断。脚本 `wait` 可用于人为安排测试停留，但不应承担本应在 PPT 内完成的动画后续页。

## `gotoSlide` 可以保留的用途

用户明确要求将空闲的 B 定位到目录页、按分支选择某页、使另一屏对齐指定内容，或手动复位时，可以使用 `gotoSlide`。先确认该操作没有截断需要完整播放的动画。

“明确定位到某页，再触发该页一个点击步骤”与“动画播放后自然续页”是两种需求。前者可在满足当前适配器限制时使用 `gotoSlide` → `gotoClick`；后者不能反向写成 `gotoClick` → `gotoSlide`。配置能力不等于动作的时序语义。

## 无法只靠 YAML 实现时

如果用户需要精确的动画完成事件、任意原有形状触发捕获或多屏动画帧同步，先核对当前适配器能力。当前没有已实现的原生 `animationEnded` 事件；`shapeTriggered` 仍限于模拟。说明所缺能力和需要在 PPT 内安排的流程，不增加未知字段，也不把模拟成功当作实际支持。

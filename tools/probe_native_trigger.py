"""A bounded native event experiment using a generated fixture only.

This is an integration experiment, not the production event adapter. It never
modifies the source file and closes only the document it opened.
"""

import argparse
import shutil
import time
from pathlib import Path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--seconds', type=float, default=30)
    parser.add_argument('--prepare-only', action='store_true')
    parser.add_argument('--reuse', action='store_true', help='reuse the fixture without adding another animation')
    args = parser.parse_args()
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    root = Path(__file__).resolve().parents[1]
    source = root / 'examples/04-live-demo/slides/a.pptx'
    target = root / 'artifacts/trigger-probe/trigger.pptx'
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() and not args.reuse:
        raise RuntimeError('Probe fixture already exists; use it without regenerating or choose a new path')
    if not args.reuse:
        shutil.copyfile(str(source), str(target))
    app = None
    presentation = None
    sink = None
    window = None
    try:
        app = win32com.client.DispatchEx('PowerPoint.Application')
        app.Visible = True
        presentation = app.Presentations.Open(str(target), False, False, True)
        slide = presentation.Slides(1)
        shapes = {int(shape.Id): shape for shape in slide.Shapes}
        if not args.reuse:
            sequence = slide.TimeLine.InteractiveSequences.Add()
            effect = sequence.AddEffect(shapes[3], 1, 0, 4)
            effect.Timing.TriggerShape = shapes[4]
            effect.Timing.Duration = 0.5
            presentation.Save()
        print('PROBE_FIXTURE', target, flush=True)
        print('TRIGGER slideId={} shapeId={} animationShapeId={}'.format(slide.SlideID, shapes[4].Id, shapes[3].Id), flush=True)
        if args.prepare_only:
            return

        class Events:
            def OnSlideShowNextClick(self, Wn, nEffect):
                info = {'event': 'SlideShowNextClick'}
                for key, reader in [('slideId', lambda: Wn.View.Slide.SlideID),
                                    ('targetShapeId', lambda: nEffect.Shape.Id),
                                    ('triggerShapeId', lambda: nEffect.Timing.TriggerShape.Id),
                                    ('triggerType', lambda: nEffect.Timing.TriggerType)]:
                    try:
                        info[key] = reader()
                    except Exception as exc:
                        info[key] = 'unavailable: ' + str(exc)
                print(info, flush=True)

            def OnSlideShowNextSlide(self, Wn):
                print('RAW_NEXT_SLIDE', flush=True)

        sink = win32com.client.WithEvents(app, Events)
        presentation.SlideShowSettings.ShowType = 2
        window = presentation.SlideShowSettings.Run()
        window.Left, window.Top, window.Width, window.Height = 20, 35, 800, 450
        print('READY_CLICK_CIRCLE', flush=True)
        until = time.monotonic() + args.seconds
        while time.monotonic() < until:
            pythoncom.PumpWaitingMessages()
            time.sleep(0.02)
    finally:
        if window is not None:
            try:
                window.View.Exit()
            except Exception:
                pass
        if sink is not None:
            sink.close()
        if presentation is not None:
            presentation.Close()
        # Do not quit Office: another user document could have joined its process.
        app = None
        pythoncom.CoUninitialize()


if __name__ == '__main__':
    main()

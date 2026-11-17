"""Add one native click animation to the generated demo, and export QA images."""

from pathlib import Path


def main():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    root = Path(__file__).resolve().parents[1]
    output = root / 'artifacts/demo-preview'
    output.mkdir(parents=True, exist_ok=True)
    app = win32com.client.DispatchEx('PowerPoint.Application')
    try:
        for channel in ('a', 'b'):
            path = (root / 'examples/04-live-demo/slides' / (channel + '.pptx')).resolve()
            existing = {str(p.FullName).casefold() for p in app.Presentations}
            if str(path).casefold() in existing:
                raise RuntimeError('Close the generated demo before preparing it: ' + str(path))
            pres = app.Presentations.Open(str(path), False, False, False)
            try:
                if channel == 'b':
                    slide = pres.Slides(2)
                    if slide.TimeLine.MainSequence.Count == 0:
                        title = next(s for s in slide.Shapes if int(s.Id) == 3)
                        slide.TimeLine.MainSequence.AddEffect(title, 1, 0, 1)
                        pres.Save()
                for index in range(1, pres.Slides.Count + 1):
                    image = output / '{}-{}.png'.format(channel, index)
                    pres.Slides(index).Export(str(image), 'PNG', 960, 540)
                print('PREPARED', path, flush=True)
            finally:
                pres.Close()
    finally:
        # Close only our presentations; leave the Office application alone.
        app = None
        pythoncom.CoUninitialize()


if __name__ == '__main__':
    main()

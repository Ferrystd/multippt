"""Manual native mouse QA on an in-memory copy of the generated demo.

Click the upper edge of the circle (above its overlaid number text box) to
reveal READY on page 1. Click the bottom text: jump directly
to page 3. Its blank area must not advance (AdvanceOnClick=False). Press Escape
to end the probe. No presentation changes are saved.
"""

import argparse
import hashlib
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from multippt.config import load_show
from multippt.powerpoint import PowerPointAdapter


class InteractionProbe(PowerPointAdapter):
    def _open_and_inspect(self):
        super()._open_and_inspect()
        presentation = self._sessions["A"].presentation
        slide = presentation.Slides.Item(1)
        shapes = {int(shape.Id): shape for shape in slide.Shapes}
        sequence = slide.TimeLine.InteractiveSequences.Add()
        effect = sequence.AddEffect(shapes[3], 1, 0, 4)
        effect.Timing.TriggerShape = shapes[4]
        effect.Timing.Duration = 0.5
        target = presentation.Slides.Item(3)
        link = shapes[7]
        link.TextFrame.TextRange.Text = "CLICK HERE: jump directly to page 3"
        action = link.ActionSettings.Item(1)
        action.Action = 7  # ppActionHyperlink
        action.Hyperlink.SubAddress = "{},{},{}".format(target.SlideID, target.SlideIndex, target.Name)
        target.SlideShowTransition.AdvanceOnClick = 0
        print("PROBE circle upper edge=shape4 -> reveal title; bottom text=shape7 -> page3; page3 mouse advance disabled", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seconds", type=float, default=180)
    args = parser.parse_args()
    if not 0 < args.seconds <= 600:
        parser.error("seconds must be greater than zero and at most 600")
    source = ROOT / "examples/04-live-demo/slides/a.pptx"
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    show = load_show(ROOT / "examples/04-live-demo/show.yaml")
    show["channels"] = {"A": show["channels"]["A"]}
    show["rules"] = []
    records = []
    with tempfile.TemporaryDirectory(prefix="multippt-mouse-interactions-") as directory:
        target = Path(directory) / "mouse-interactions.pptx"
        shutil.copy2(source, target)
        adapter = InteractionProbe(show, {"A": target}, rehearsal=True, log=records.append)
        try:
            print("BASELINE", adapter.start(), flush=True)
            end = time.monotonic() + args.seconds
            while time.monotonic() < end:
                for event in adapter.poll():
                    print("PAGE", event.slide, event.origin, flush=True)
                if not adapter.health()["A"]:
                    break
                time.sleep(0.02)
        finally:
            adapter.close()
            output = ROOT / "artifacts/mouse-interactions.log"
            output.parent.mkdir(exist_ok=True)
            output.write_text("\n".join(repr(record) for record in records) + "\n", encoding="utf-8")
    assert hashlib.sha256(source.read_bytes()).hexdigest() == digest
    print("SOURCE UNCHANGED", flush=True)


if __name__ == "__main__":
    main()

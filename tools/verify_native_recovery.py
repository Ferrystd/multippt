"""Opt-in real Office regression: python tools/verify_native_recovery.py.

Uses temporary copies of the generated demo, never takes over existing shows.
Requires desktop PowerPoint; intentionally not part of the unit test suite.
"""

import hashlib
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from multippt.config import load_show
from multippt.engine import Engine
from multippt.powerpoint import PowerPointAdapter


def main():
    demo = ROOT / "examples" / "04-live-demo"
    originals = {name: demo / "slides" / (name.lower() + ".pptx") for name in ("A", "B")}
    hashes = {name: hashlib.sha256(path.read_bytes()).hexdigest() for name, path in originals.items()}
    show = load_show(demo / "show.yaml")
    records = []
    with tempfile.TemporaryDirectory(prefix="multippt-recovery-") as directory:
        paths = {name: Path(directory) / ("recovery-" + name + ".pptx") for name in originals}
        for name, path in paths.items():
            shutil.copy2(originals[name], path)
        adapter = PowerPointAdapter(show, paths, rehearsal=True, log=records.append)
        engine = Engine(show, adapter, log=records.append)

        def settle(seconds=0.2):
            deadline = time.monotonic() + seconds
            while True:
                for event in adapter.poll():
                    engine.handle(event)
                if time.monotonic() >= deadline:
                    return engine.status()
                time.sleep(0.02)

        def assert_ready(status):
            for state in status["channels"].values():
                assert state == {"slide": "ready", "send": True, "receive": True, "connected": True}, status

        try:
            engine.set_baseline(adapter.start())
            a = adapter._sessions["A"].window.View
            b = adapter._sessions["B"].window.View
            assert_ready(engine.status())
            for cycle in range(3):
                # Exercise genuine end-of-show, not a fabricated COM exception.
                b.GotoSlide(3)
                settle()
                b.Next()
                status = settle(0.4)
                assert int(b.State) == 5, "This build did not enter the expected end state."
                assert status["channels"]["B"] == {
                    "slide": None, "send": True, "receive": True, "connected": True}, status
                try:
                    b.Slide.SlideID
                except Exception as exc:
                    assert adapter._is_no_current_slide(exc), repr(exc)
                else:
                    raise AssertionError("The end-of-show no-page condition was not reproduced.")
                start = len(records)
                # Same native page change as the user's A -> page 3 sequence.
                a.GotoSlide(3)
                assert_ready(settle())
                results = [record for record in records[start:] if record["kind"] == "action_result"]
                assert len(results) == 2 and all(item["status"] == "observed" for item in results), results
                print("PASS end-of-show recovery cycle {}: A and B ready; both connected".format(cycle + 1), flush=True)

            for state, label in ((3, "black-screen"), (4, "white-screen")):
                b.State = state
                assert settle()["channels"]["B"]["connected"]
                a.GotoSlide(3)
                assert_ready(settle())
                assert int(b.State) == 1
                print("PASS {} remains controllable".format(label), flush=True)

            # Observe recovery after a gap without replaying a page event from it.
            b.GotoSlide(3)
            settle()
            b.Next()
            settle()
            start = len(records)
            b.GotoSlide(2)
            status = settle()
            assert status["channels"]["B"]["slide"] == "linked", status
            assert not [r for r in records[start:] if r["kind"] in ("event", "action_result")]
            b.GotoSlide(3)
            settle()
            assert any(r["kind"] == "event" and r.get("channel") == "B" for r in records[start:])
            print("PASS readable recovery establishes baseline; later page changes link normally", flush=True)

            b.Exit()
            status = settle()
            assert status["channels"]["B"] == {
                "slide": None, "send": False, "receive": False, "connected": False}, status
            start = len(records)
            a.GotoSlide(3)
            status = settle()
            assert status["channels"]["A"]["slide"] == "ready"
            assert not [r for r in records[start:] if r["kind"] == "action_result" and r.get("channel") == "B"]
            print("PASS real window exit disconnects B; no automatic restart or replay", flush=True)
        finally:
            adapter.close()
            destination = ROOT / "artifacts" / "native-recovery.log"
            destination.parent.mkdir(exist_ok=True)
            destination.write_text("\n".join(repr(record) for record in records) + "\n", encoding="utf-8")
    assert hashes == {name: hashlib.sha256(path.read_bytes()).hexdigest() for name, path in originals.items()}
    print("PASS original demo hashes unchanged", flush=True)


if __name__ == "__main__":
    main()

"""Interactive visual diagnostic, isolated from the production command scheduler.

All commands target the bundled B fixture. reset/click/next/state/quit are read
from stdin. A successful click index is never presented as a visual assertion.
"""
import argparse
import queue
import sys
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from multippt.config import load_show, resolve_decks
from multippt.powerpoint import PowerPointAdapter


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--pair', action='store_true')
    parser.add_argument('--seconds', type=float, default=120)
    args = parser.parse_args()
    path = Path(__file__).resolve().parents[1] / 'examples/04-live-demo/show.yaml'
    show = load_show(path, check_files=True)
    if not args.pair:
        show['channels'] = {'B': show['channels']['B']}
    show['rules'] = []
    commands = queue.Queue()
    def read():
        for line in sys.stdin:
            commands.put(line.strip())
    threading.Thread(target=read, daemon=True).start()
    adapter = PowerPointAdapter(show, resolve_decks(show, path), rehearsal=True,
                                log=lambda x: print(x, flush=True))
    try:
        adapter.start()
        adapter.navigate('B', 'linked')
        print('READY: reset / click / next / state / quit. Native Right is also usable.', flush=True)
        end = time.monotonic() + args.seconds
        while time.monotonic() < end:
            adapter.poll()
            try:
                command = commands.get_nowait()
            except queue.Empty:
                time.sleep(0.02)
                continue
            view = adapter._sessions['B'].window.View
            if command == 'quit':
                break
            if command == 'reset':
                adapter.navigate('B', 'linked')
            elif command == 'click':
                print(adapter.execute({'type': 'gotoClick', 'channel': 'B', 'slide': 'linked', 'clickIndex': 1}, 'diagnostic'), flush=True)
            elif command == 'next':
                view.Next()
            elif command != 'state':
                print('UNKNOWN COMMAND', flush=True)
            print('STATE', {'State': view.State, 'clickIndex': view.GetClickIndex(),
                            'clickCount': view.GetClickCount(),
                            'ShowWithAnimation': adapter._sessions['B'].presentation.SlideShowSettings.ShowWithAnimation}, flush=True)
    finally:
        adapter.close()


if __name__ == '__main__':
    main()

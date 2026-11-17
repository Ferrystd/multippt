"""Read-only, PID-scoped WinEvent/MSAA probe for an existing PowerPoint process.

This does not launch Office, invoke a control, inspect mouse coordinates, change
Office settings, or emit MultiPPT events. Accessibility IDs/names are diagnostic
evidence only; they are NOT PowerPoint Shape.Id values or animation completion.

Sources:
https://learn.microsoft.com/windows/win32/winauto/event-constants
https://learn.microsoft.com/windows/win32/api/winuser/nf-winuser-setwineventhook
https://learn.microsoft.com/windows/win32/api/oleacc/nf-oleacc-accessibleobjectfromevent
https://mhammond.github.io/pywin32/pythoncom__ObjectFromAddress_meth.html

Example (start the show separately, then click it yourself):
  python tools/probe_accessibility.py --pid 1234 --seconds 60 --log probe.jsonl

The JSONL output is a diagnostic log, not an application configuration file.
"""

import argparse
import ctypes
import json
import math
import os
import sys
import time
from collections import Counter, deque
from ctypes import wintypes
from datetime import datetime
from pathlib import Path


EVENTS = {
    "show": 0x8002,
    "hide": 0x8003,
    "reorder": 0x8004,
    "focus": 0x8005,
    "selection": 0x8006,
    "state": 0x800A,
    "name": 0x800C,
    "value": 0x800E,
    "invoked": 0x8013,
}
DEFAULT_EVENTS = "invoked,focus,selection,state,name,value"


class _Record(ctypes.Structure):
    _fields_ = [("record", ctypes.c_void_p), ("info", ctypes.c_void_p)]


class _VariantData(ctypes.Union):
    _fields_ = [("lVal", wintypes.LONG), ("llVal", ctypes.c_longlong),
                ("pointer", ctypes.c_void_p), ("record", _Record)]


class _Variant(ctypes.Structure):
    _anonymous_ = ("data",)
    _fields_ = [("vt", wintypes.WORD), ("reserved1", wintypes.WORD),
                ("reserved2", wintypes.WORD), ("reserved3", wintypes.WORD),
                ("data", _VariantData)]


def _seconds(value):
    try:
        duration = float(value)
    except ValueError:
        raise argparse.ArgumentTypeError("seconds must be > 0 and <= 120")
    if not math.isfinite(duration) or not 0 < duration <= 120:
        raise argparse.ArgumentTypeError("seconds must be > 0 and <= 120")
    return duration


def _event_names(value):
    names = [name.strip().lower() for name in value.split(",") if name.strip()]
    unknown = sorted(set(names) - set(EVENTS))
    if not names or unknown:
        raise argparse.ArgumentTypeError("choose comma-separated events from {}".format(
            ",".join(EVENTS)))
    return list(dict.fromkeys(names))


class Probe:
    def __init__(self, pid, event_names, output):
        import pythoncom

        self.pythoncom = pythoncom
        self.pid = pid
        self.event_names = event_names
        self.output = output
        self.pending = deque()
        self.counts = Counter()
        self.hooks = []
        self.callback = None
        self.user32 = ctypes.WinDLL("user32", use_last_error=True)
        self.kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        self.oleacc = ctypes.OleDLL("oleacc")
        self.oleaut32 = ctypes.OleDLL("oleaut32")
        self._setup_api()

    def _setup_api(self):
        self.callback_type = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD,
                                               wintypes.HWND, wintypes.LONG, wintypes.LONG,
                                               wintypes.DWORD, wintypes.DWORD)
        self.user32.SetWinEventHook.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.HMODULE,
                                              self.callback_type, wintypes.DWORD, wintypes.DWORD,
                                              wintypes.DWORD]
        self.user32.SetWinEventHook.restype = wintypes.HANDLE
        self.user32.UnhookWinEvent.argtypes = [wintypes.HANDLE]
        self.user32.UnhookWinEvent.restype = wintypes.BOOL
        self.user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        self.user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        self.user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        self.user32.GetClassNameW.restype = ctypes.c_int
        self.kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        self.kernel32.OpenProcess.restype = wintypes.HANDLE
        self.kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        self.kernel32.CloseHandle.restype = wintypes.BOOL
        self.kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD,
                                                          wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        self.kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL
        self.oleacc.AccessibleObjectFromEvent.argtypes = [wintypes.HWND, wintypes.DWORD, wintypes.DWORD,
                                                        ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(_Variant)]
        self.oleacc.AccessibleObjectFromEvent.restype = ctypes.c_long
        self.oleaut32.VariantClear.argtypes = [ctypes.POINTER(_Variant)]
        self.oleaut32.VariantClear.restype = ctypes.c_long

    def check_process(self):
        if self.pid <= 0:
            raise ValueError("a nonzero existing PowerPoint PID is required")
        handle = self.kernel32.OpenProcess(0x1000, False, self.pid)  # QUERY_LIMITED_INFORMATION only
        if not handle:
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            buffer = ctypes.create_unicode_buffer(32768)
            length = wintypes.DWORD(len(buffer))
            if not self.kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(length)):
                raise ctypes.WinError(ctypes.get_last_error())
            image = buffer.value
        finally:
            self.kernel32.CloseHandle(handle)
        if Path(image).name.lower() != "powerpnt.exe":
            raise ValueError("PID {} is {}, not POWERPNT.EXE".format(self.pid, Path(image).name))
        return image

    def write(self, kind, **fields):
        record = {"kind": kind, "time": datetime.now().astimezone().isoformat(timespec="milliseconds")}
        record.update(fields)
        print(json.dumps(record, ensure_ascii=False, default=str), file=self.output, flush=True)

    def _property(self, dispatch, name, child=None):
        try:
            dispid = dispatch.GetIDsOfNames(name)
            args = () if child is None else (child,)
            value = dispatch.Invoke(dispid, 0, self.pythoncom.DISPATCH_PROPERTYGET, True, *args)
            if value is None or isinstance(value, (str, int, float, bool)):
                return value
            return str(value)
        except Exception as exc:
            return {"error": str(exc)}

    @staticmethod
    def _release_raw(pointer):
        # IUnknown::Release is vtable slot 2. ObjectFromAddress QueryInterface
        # adds its own reference; release the one returned by oleacc separately.
        vtable = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        release = ctypes.WINFUNCTYPE(wintypes.ULONG, ctypes.c_void_p)(vtable[2])
        release(pointer)

    def accessibility(self, hwnd, object_id, child_id):
        raw = ctypes.c_void_p()
        child = _Variant()
        try:
            result = self.oleacc.AccessibleObjectFromEvent(
                hwnd, object_id, child_id, ctypes.byref(raw), ctypes.byref(child))
            if result != 0 or not raw.value:
                return {"error": "AccessibleObjectFromEvent did not return an object", "hresult": result}
            if child.vt != self.pythoncom.VT_I4:
                return {"error": "unexpected child VARIANT type", "variant_type": child.vt}
            dispatch = self.pythoncom.ObjectFromAddress(raw.value, self.pythoncom.IID_IDispatch)
            identity = {"child_variant": int(child.lVal), "variant_type": int(child.vt)}
            for field, member in (("name", "accName"), ("value", "accValue"),
                                  ("description", "accDescription"), ("role", "accRole"),
                                  ("state", "accState"), ("default_action", "accDefaultAction"),
                                  ("keyboard_shortcut", "accKeyboardShortcut")):
                identity[field] = self._property(dispatch, member, int(child.lVal))
            identity["container_name"] = self._property(dispatch, "accName", 0)
            identity["container_role"] = self._property(dispatch, "accRole", 0)
            identity["container_child_count"] = self._property(dispatch, "accChildCount")
            return identity
        except Exception as exc:
            return {"error": str(exc)}
        finally:
            if raw.value:
                self._release_raw(raw)
            self.oleaut32.VariantClear(ctypes.byref(child))

    def run(self, seconds):
        image = self.check_process()
        self.pythoncom.CoInitialize()
        try:
            def callback(hook, event, hwnd, object_id, child_id, event_thread, event_time):
                # No UI action and no cross-process COM call inside the callback.
                # Keeping the callback short also prevents nested property reads.
                self.pending.append((event, hwnd, object_id, child_id, event_thread, event_time))

            self.callback = self.callback_type(callback)  # Retain until every hook is removed.
            for name in self.event_names:
                event = EVENTS[name]
                hook = self.user32.SetWinEventHook(event, event, None, self.callback, self.pid, 0, 0x0002)
                if not hook:
                    raise ctypes.WinError(ctypes.get_last_error())
                self.hooks.append(hook)  # OUTOFCONTEXT (0) | SKIPOWNPROCESS (2)
            self.write("probe_started", pid=self.pid, image=image, seconds=seconds,
                       events=self.event_names, identity_scope="MSAA only; not a PowerPoint shape ID")
            deadline = time.monotonic() + seconds
            names = {value: name for name, value in EVENTS.items()}
            while time.monotonic() < deadline:
                self.pythoncom.PumpWaitingMessages()
                while self.pending and time.monotonic() < deadline:
                    event, hwnd, object_id, child_id, event_thread, event_time = self.pending.popleft()
                    observed_pid = wintypes.DWORD()
                    if hwnd:
                        self.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(observed_pid))
                        if observed_pid.value != self.pid:
                            continue
                    name = names.get(event, hex(event))
                    self.counts[name] += 1
                    window_class = ctypes.create_unicode_buffer(256)
                    if hwnd:
                        self.user32.GetClassNameW(hwnd, window_class, len(window_class))
                    identity = self.accessibility(hwnd, object_id, child_id) if hwnd else {"error": "no window handle"}
                    self.write("winevent", event=name, event_hex=hex(event), pid=self.pid,
                               hwnd=int(hwnd or 0), window_class=window_class.value,
                               object_id=object_id, child_id=child_id, event_thread=event_thread,
                               event_time_ms=event_time, accessibility=identity)
                time.sleep(0.01)
        finally:
            for hook in reversed(self.hooks):
                self.user32.UnhookWinEvent(hook)
            self.hooks.clear()
            self.callback = None
            self.pythoncom.CoUninitialize()
            self.write("probe_stopped", pid=self.pid, counts=dict(self.counts),
                       unresolved_events=len(self.pending),
                       conclusion="Raw observations only; no trigger mapping or animation completion inferred")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--pid", type=int, required=True, help="an existing POWERPNT.EXE process ID")
    parser.add_argument("--seconds", type=_seconds, default=60.0, help="probe duration, >0 and <=120 (default 60)")
    parser.add_argument("--events", type=_event_names, default=_event_names(DEFAULT_EVENTS),
                        help="comma-separated event names (default {})".format(DEFAULT_EVENTS))
    parser.add_argument("--log", type=Path, help="create a NEW UTF-8 JSONL diagnostic log (never overwrite)")
    args = parser.parse_args(argv)
    if os.name != "nt":
        parser.error("this read-only accessibility probe requires Windows")
    output = None
    try:
        if args.log:
            output = args.log.open("x", encoding="utf-8")
        Probe(args.pid, args.events, output or sys.stdout).run(args.seconds)
        return 0
    except KeyboardInterrupt:
        print("Probe interrupted; hooks removed.", file=sys.stderr)
        return 130
    except Exception as exc:
        print("Probe error: {}".format(exc), file=sys.stderr)
        return 1
    finally:
        if output is not None:
            output.close()


if __name__ == "__main__":
    raise SystemExit(main())

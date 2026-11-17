"""Windows monitor discovery and non-activating slideshow placement.

All bounds are (left, top, right, bottom) in the same DPI-aware screen space.
Monitor identifiers are best-effort device identifiers, not permanent identities.
"""

import ctypes
import math
import os
from ctypes import wintypes

from .models import PlaybackError


def enable_dpi_awareness():
    """Use one coordinate space for monitor enumeration and window placement."""
    if os.name != "nt":
        raise PlaybackError("Display control requires Windows.")
    user32 = ctypes.windll.user32
    try:
        setter = user32.SetThreadDpiAwarenessContext
        setter.argtypes = [ctypes.c_void_p]
        setter.restype = ctypes.c_void_p
        if setter(ctypes.c_void_p(-4)):  # PER_MONITOR_AWARE_V2
            return "per-monitor-v2-thread"
    except (AttributeError, OSError):
        pass
    try:
        result = ctypes.windll.shcore.SetProcessDpiAwareness(2)
        if result == 0:
            return "per-monitor-process"
    except (AttributeError, OSError):
        pass
    try:
        if user32.SetProcessDPIAware():
            return "system-process"
    except (AttributeError, OSError):
        pass
    # The host may already have set DPI awareness. Do not pretend to know which.
    return "host-existing"


def enumerate_displays():
    """Return connected displays with device-backed IDs and explicit fallbacks."""
    mode = enable_dpi_awareness()
    try:
        import win32api
    except ImportError as exc:
        raise PlaybackError("Display control requires pywin32.") from exc
    displays = []
    seen = set()
    try:
        monitors = win32api.EnumDisplayMonitors()
        for handle, _dc, _rect in monitors:
            info = win32api.GetMonitorInfo(handle)
            device_name = info["Device"]
            device = None
            try:
                device = win32api.EnumDisplayDevices(device_name, 0, 1)
            except Exception:
                try:
                    device = win32api.EnumDisplayDevices(device_name, 0)
                except Exception:
                    pass
            native_id = getattr(device, "DeviceID", "") if device else ""
            native_key = getattr(device, "DeviceKey", "") if device else ""
            if native_id:
                display_id = "monitor:" + native_id
                source = "DeviceID"
                if native_key:
                    display_id += "|" + native_key
                    source += "+DeviceKey"
            elif native_key:
                display_id = "monitor-key:" + native_key
                source = "DeviceKey"
            else:
                display_id = "display:" + device_name
                source = "DeviceName-fallback"
            if display_id in seen:
                display_id += "|display:" + device_name
                source += "+DeviceName-fallback"
            seen.add(display_id)
            displays.append({
                "id": display_id,
                "label": getattr(device, "DeviceString", "") or device_name,
                "bounds": tuple(info["Monitor"]),
                "workArea": tuple(info.get("Work", info["Monitor"])),
                "primary": bool(info.get("Flags", 0) & 1),
                "deviceName": device_name,
                "idSource": source,
                "dpiMode": mode,
            })
    except Exception as exc:
        raise PlaybackError("Cannot enumerate Windows displays: {}".format(exc)) from exc
    return sorted(displays, key=lambda item: (not item["primary"], item["bounds"][0]))


def resolve_display_bindings(channels, displays):
    """Resolve only explicit display overrides; multiple channels may share one."""
    by_id = {item["id"]: item for item in displays}
    result = {}
    for channel, config in channels.items():
        identifier = config.get("displayId")
        if identifier is None or identifier == "":
            continue
        if identifier not in by_id:
            raise PlaybackError(
                "Channel {!r}: configured display {!r} is missing; list displays "
                "and update the explicit binding.".format(channel, identifier))
        result[channel] = by_id[identifier]
    return result


def _valid_bounds(bounds):
    try:
        left, top, right, bottom = tuple(bounds)
        if not all(math.isfinite(value) for value in (left, top, right, bottom)):
            raise ValueError("non-finite bounds")
        if right <= left or bottom <= top:
            raise ValueError("non-positive size")
    except (TypeError, ValueError):
        raise PlaybackError("Window/display bounds must have a positive finite size.")
    return left, top, right, bottom


def display_for_bounds(bounds, displays):
    """Choose the display with greatest positive overlap; never guess a fallback."""
    left, top, right, bottom = _valid_bounds(bounds)
    best, best_area = None, 0
    for display in displays:
        d_left, d_top, d_right, d_bottom = _valid_bounds(display["bounds"])
        area = max(0, min(right, d_right) - max(left, d_left)) * max(
            0, min(bottom, d_bottom) - max(top, d_top))
        if area > best_area:
            best, best_area = display, area
    if best is None:
        raise PlaybackError("The native slideshow window does not overlap any available display.")
    return best


def move_bounds_to_display(bounds, display):
    """Move into a display's work area without resizing or stripping window style."""
    left, top, right, bottom = _valid_bounds(bounds)
    d_left, d_top, d_right, d_bottom = _valid_bounds(display.get("workArea", display["bounds"]))
    if d_left <= left and d_top <= top and right <= d_right and bottom <= d_bottom:
        return left, top, right, bottom
    return d_left, d_top, d_left + right - left, d_top + bottom - top


def tiled_placements(groups, displays):
    """Tile each explicitly formed channel group in its own display's work area."""
    by_id = {item["id"]: item for item in displays}
    result = {}
    for identifier, channels in groups.items():
        channels = list(channels)
        if not channels:
            continue
        if identifier not in by_id:
            raise PlaybackError("Rehearsal display {!r} is missing; no fallback display is selected.".format(identifier))
        display = by_id[identifier]
        left, top, right, bottom = _valid_bounds(display.get("workArea", display["bounds"]))
        count = len(channels)
        width, height = right - left, bottom - top
        columns = min(count, max(1, int(math.ceil(math.sqrt(count * width / height)))))
        rows = int(math.ceil(count / columns))
        if width // columns < 160 or height // rows < 90:
            raise PlaybackError("Too many channels to tile visibly on rehearsal display {!r}.".format(identifier))
        for index, channel in enumerate(channels):
            if channel in result:
                raise PlaybackError("Channel {!r} appears in multiple rehearsal tiles.".format(channel))
            result[channel] = (
                left + (index % columns) * width // columns,
                top + (index // columns) * height // rows,
                left + ((index % columns) + 1) * width // columns,
                top + ((index // columns) + 1) * height // rows,
            )
    return result


def position_window(hwnd, bounds, borderless=False):
    """Place an owned window without activating it or changing the z-order."""
    enable_dpi_awareness()
    try:
        import win32con
        import win32gui
        hwnd = int(hwnd)
        if hwnd < 0:
            hwnd &= 0xFFFFFFFF
        if not win32gui.IsWindow(hwnd):
            raise PlaybackError("The PowerPoint slideshow window is no longer available.")
        left, top, right, bottom = (int(value) for value in bounds)
        if right <= left or bottom <= top:
            raise PlaybackError("Display bounds must have a positive width and height.")
        flags = win32con.SWP_NOACTIVATE | win32con.SWP_NOZORDER | win32con.SWP_NOOWNERZORDER
        if borderless:
            style = win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE)
            style &= ~(win32con.WS_CAPTION | win32con.WS_THICKFRAME)
            win32gui.SetWindowLong(hwnd, win32con.GWL_STYLE, style)
            flags |= win32con.SWP_FRAMECHANGED
        win32gui.SetWindowPos(hwnd, 0, left, top, right - left, bottom - top, flags)
    except PlaybackError:
        raise
    except Exception as exc:
        raise PlaybackError("Cannot place slideshow window: {}".format(exc)) from exc


def _process_image(pid):
    """Read process image identity without inspecting window titles."""
    kernel32 = ctypes.windll.kernel32
    kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel32.OpenProcess.restype = wintypes.HANDLE
    kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD,
                                                  wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
    kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return None
    try:
        buffer = ctypes.create_unicode_buffer(32768)
        size = wintypes.DWORD(len(buffer))
        if kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
            return buffer.value
        return None
    finally:
        kernel32.CloseHandle(handle)


def powerpoint_windows(pid=None):
    """Return PowerPoint top-level frame/show handles, confirmed by process image.

    This is used for a before/after Run difference when COM exposes no HWND.
    It deliberately never identifies a presentation by its title.
    """
    try:
        enable_dpi_awareness()
        import win32gui
        import win32process
        result = []
        images = {}

        def visit(hwnd, _extra):
            try:
                window_class = win32gui.GetClassName(hwnd)
                if window_class.lower() not in ("screenclass", "pptframeclass"):
                    return True
                process_id = win32process.GetWindowThreadProcessId(hwnd)[1]
                if pid is not None and process_id != pid:
                    return True
                if process_id not in images:
                    images[process_id] = _process_image(process_id)
                path = images[process_id]
                if path and os.path.basename(path).lower() == "powerpnt.exe":
                    result.append({"hwnd": int(hwnd), "pid": process_id, "class": window_class,
                                   "bounds": tuple(win32gui.GetWindowRect(hwnd))})
            except Exception:
                pass
            return True

        win32gui.EnumWindows(visit, None)
        return result
    except Exception as exc:
        raise PlaybackError("Cannot identify native PowerPoint windows: {}".format(exc)) from exc


def foreground_window():
    try:
        import win32gui
        return win32gui.GetForegroundWindow()
    except Exception:
        return None


def restore_foreground(hwnd):
    """Best effort after PowerPoint.Run, which may activate its own window."""
    if not hwnd:
        return False
    try:
        import win32gui
        if win32gui.IsWindow(hwnd):
            if win32gui.GetForegroundWindow() != hwnd:
                win32gui.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    return False

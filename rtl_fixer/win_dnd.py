"""Zero-dependency native Windows Explorer Drag & Drop helper using ctypes."""

from __future__ import annotations

import ctypes
import sys
from ctypes import wintypes
from pathlib import Path
from typing import Callable

WM_DROPFILES = 0x0233
GWLP_WNDPROC = -4
GA_ROOT = 2


def enable_windows_drag_and_drop(
    tk_window: object,
    on_drop: Callable[[list[Path]], None],
) -> bool:
    """Attach a native `WM_DROPFILES` handler to a Tk/CTk window on Windows.

    Returns True if attached successfully, False on non-Windows or unsupported builds.
    """
    if sys.platform != "win32":
        return False

    try:
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32

        is_64 = ctypes.sizeof(ctypes.c_void_p) == 8
        lresult_t = ctypes.c_ssize_t
        wparam_t = ctypes.c_size_t
        lparam_t = ctypes.c_ssize_t

        wndproc_t = ctypes.WINFUNCTYPE(
            lresult_t,
            wintypes.HWND,
            wintypes.UINT,
            wparam_t,
            lparam_t,
        )

        get_ancestor = user32.GetAncestor
        get_ancestor.argtypes = [wintypes.HWND, wintypes.UINT]
        get_ancestor.restype = wintypes.HWND

        call_window_proc = user32.CallWindowProcW
        call_window_proc.argtypes = [
            ctypes.c_void_p,
            wintypes.HWND,
            wintypes.UINT,
            wparam_t,
            lparam_t,
        ]
        call_window_proc.restype = lresult_t

        if is_64:
            set_wnd_long = user32.SetWindowLongPtrW
            set_wnd_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            set_wnd_long.restype = ctypes.c_void_p
        else:
            set_wnd_long = user32.SetWindowLongW
            set_wnd_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            set_wnd_long.restype = ctypes.c_void_p

        drag_accept = shell32.DragAcceptFiles
        drag_accept.argtypes = [wintypes.HWND, wintypes.BOOL]
        drag_accept.restype = None

        drag_query_file = shell32.DragQueryFileW
        drag_query_file.argtypes = [wintypes.HANDLE, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
        drag_query_file.restype = wintypes.UINT

        drag_finish = shell32.DragFinish
        drag_finish.argtypes = [wintypes.HANDLE]
        drag_finish.restype = None

        tk_window.update_idletasks()
        raw_id = tk_window.winfo_id()
        hwnd = get_ancestor(raw_id, GA_ROOT) or raw_id

        drag_accept(hwnd, True)

        prev_proc_holder: list[int | None] = [None]

        def _wnd_proc(h: int, msg: int, wparam: int, lparam: int) -> int:
            if msg == WM_DROPFILES:
                hdrop = wintypes.HANDLE(wparam)
                try:
                    count = drag_query_file(hdrop, 0xFFFFFFFF, None, 0)
                    paths: list[Path] = []
                    for i in range(count):
                        length = drag_query_file(hdrop, i, None, 0)
                        buf = ctypes.create_unicode_buffer(length + 2)
                        drag_query_file(hdrop, i, buf, length + 1)
                        if buf.value:
                            paths.append(Path(buf.value))
                    if paths:
                        tk_window.after(0, lambda p=paths: on_drop(p))
                finally:
                    drag_finish(hdrop)
                return 0
            return call_window_proc(prev_proc_holder[0], h, msg, wparam, lparam)

        new_proc = wndproc_t(_wnd_proc)
        new_proc_ptr = ctypes.cast(new_proc, ctypes.c_void_p).value
        old_proc = set_wnd_long(hwnd, GWLP_WNDPROC, new_proc_ptr)
        prev_proc_holder[0] = old_proc

        # Keep strong references on window object to prevent GC crash
        tk_window._win_dnd_new_proc = new_proc
        tk_window._win_dnd_old_proc = old_proc
        return True
    except Exception:
        return False

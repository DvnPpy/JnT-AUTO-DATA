"""
Native Windows Drag & Drop support for Tkinter using pure ctypes (no external DLLs).
Uses a lock-free queue.Queue handoff so WNDPROC NEVER re-enters Tcl/Tk from inside
Win32 DispatchMessageW (preventing PyEval_RestoreThread / GIL fatal crashes).
"""

import ctypes
from ctypes import wintypes
import queue
import sys

WM_DROPFILES = 0x0233
WM_COPYGLOBALDATA = 0x0049
WM_NCDESTROY = 0x0082
GWLP_WNDPROC = -4
MSGFLT_ALLOW = 1

_IS_64BIT = sys.maxsize > 2**32
LONG_PTR = ctypes.c_longlong if _IS_64BIT else ctypes.c_long
WPARAM = ctypes.c_ulonglong if _IS_64BIT else ctypes.c_uint
LPARAM = ctypes.c_longlong if _IS_64BIT else ctypes.c_long
LRESULT = LONG_PTR

WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, WPARAM, LPARAM)


def _load_winapi():
    # Use private WinDLL instances so argtypes/restype never collide globally
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    shell32 = ctypes.WinDLL("shell32", use_last_error=True)

    get_parent = user32.GetParent
    get_parent.argtypes = [wintypes.HWND]
    get_parent.restype = wintypes.HWND

    set_wnd_long = user32.SetWindowLongPtrW if _IS_64BIT else user32.SetWindowLongW
    set_wnd_long.argtypes = [wintypes.HWND, ctypes.c_int, LONG_PTR]
    set_wnd_long.restype = LONG_PTR

    call_wnd_proc = user32.CallWindowProcW
    call_wnd_proc.argtypes = [LONG_PTR, wintypes.HWND, wintypes.UINT, WPARAM, LPARAM]
    call_wnd_proc.restype = LRESULT

    def_wnd_proc = user32.DefWindowProcW
    def_wnd_proc.argtypes = [wintypes.HWND, wintypes.UINT, WPARAM, LPARAM]
    def_wnd_proc.restype = LRESULT

    change_filter = getattr(user32, "ChangeWindowMessageFilterEx", None)
    if change_filter is not None:
        change_filter.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.DWORD, ctypes.c_void_p]
        change_filter.restype = wintypes.BOOL

    drag_accept = shell32.DragAcceptFiles
    drag_accept.argtypes = [wintypes.HWND, wintypes.BOOL]
    drag_accept.restype = None

    drag_query = shell32.DragQueryFileW
    drag_query.argtypes = [wintypes.HANDLE, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
    drag_query.restype = wintypes.UINT

    drag_finish = shell32.DragFinish
    drag_finish.argtypes = [wintypes.HANDLE]
    drag_finish.restype = None

    return {
        "get_parent": get_parent,
        "set_wnd_long": set_wnd_long,
        "call_wnd_proc": call_wnd_proc,
        "def_wnd_proc": def_wnd_proc,
        "change_filter": change_filter,
        "drag_accept": drag_accept,
        "drag_query": drag_query,
        "drag_finish": drag_finish,
    }


class WindowsFileDropHook:
    """Hooks WM_DROPFILES onto a Tkinter top-level HWND safely via a Queue poller."""

    def __init__(self, widget, callback, poll_ms: int = 80):
        self.widget = widget
        self.callback = callback
        self.poll_ms = poll_ms
        self._queue: queue.Queue = queue.Queue()
        self._hwnd = None
        self._old_wndproc = 0
        self._new_wndproc = None
        self._installed = False
        self._polling = False
        self._api = None

        if sys.platform == "win32":
            self.widget.after(120, self._install)

    def _install(self):
        if self._installed:
            return
        try:
            self.widget.update_idletasks()
            api = _load_winapi()
            self._api = api

            hwnd = self.widget.winfo_id()
            parent_hwnd = api["get_parent"](hwnd)
            if parent_hwnd:
                hwnd = parent_hwnd
            self._hwnd = hwnd

            # Allow WM_DROPFILES even if app is launched elevated (UIPI)
            if api["change_filter"] is not None:
                try:
                    api["change_filter"](hwnd, WM_DROPFILES, MSGFLT_ALLOW, None)
                    api["change_filter"](hwnd, WM_COPYGLOBALDATA, MSGFLT_ALLOW, None)
                except Exception:
                    pass

            api["drag_accept"](hwnd, True)

            drag_query = api["drag_query"]
            drag_finish = api["drag_finish"]
            call_wnd_proc = api["call_wnd_proc"]
            def_wnd_proc = api["def_wnd_proc"]
            set_wnd_long = api["set_wnd_long"]
            drop_queue = self._queue

            def _wndproc(h, msg, wp, lp):
                # IMPORTANT: NEVER call Tkinter/Tcl methods inside WNDPROC!
                # Only use pure Win32 API + Python Queue to avoid GIL/Tcl re-entrancy crashes.
                if msg == WM_DROPFILES:
                    hdrop = wintypes.HANDLE(wp)
                    files = []
                    try:
                        count = drag_query(hdrop, 0xFFFFFFFF, None, 0)
                        for i in range(count):
                            length = drag_query(hdrop, i, None, 0)
                            if length > 0:
                                buf = ctypes.create_unicode_buffer(length + 1)
                                drag_query(hdrop, i, buf, length + 1)
                                if buf.value:
                                    files.append(buf.value)
                    except Exception:
                        pass
                    finally:
                        try:
                            drag_finish(hdrop)
                        except Exception:
                            pass
                    if files:
                        drop_queue.put(files)
                    return 0

                old = self._old_wndproc
                if msg == WM_NCDESTROY and old:
                    try:
                        set_wnd_long(h, GWLP_WNDPROC, old)
                    except Exception:
                        pass
                    self._old_wndproc = 0
                    self._installed = False
                    return call_wnd_proc(old, h, msg, wp, lp)

                if old:
                    return call_wnd_proc(old, h, msg, wp, lp)
                return def_wnd_proc(h, msg, wp, lp)

            self._new_wndproc = WNDPROC(_wndproc)
            ptr = ctypes.cast(self._new_wndproc, ctypes.c_void_p).value
            self._old_wndproc = set_wnd_long(hwnd, GWLP_WNDPROC, ptr)
            self._installed = True
            self._start_polling()
        except Exception:
            pass

    def _start_polling(self):
        if self._polling:
            return
        self._polling = True
        self._poll_queue()

    def _poll_queue(self):
        try:
            if not self.widget.winfo_exists():
                self._polling = False
                return
        except Exception:
            self._polling = False
            return

        batch = []
        while True:
            try:
                batch.extend(self._queue.get_nowait())
            except queue.Empty:
                break

        if batch:
            try:
                self.callback(batch)
            except Exception:
                pass

        try:
            self.widget.after(self.poll_ms, self._poll_queue)
        except Exception:
            self._polling = False

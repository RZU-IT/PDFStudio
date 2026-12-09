BACKGROUND = "#191b20"
PANEL = "#22262d"
FIELD = "#171b21"
BORDER = "#39414b"
ACCENT = "#efb58a"
ACTION = "#9d532b"
TEXT = "#f4f1ed"
MUTED = "#b3b0ac"
ERROR = "#ff9b9b"
SUCCESS = "#a4d3b5"
VERSION = "0.2.0-dev"
REPOSITORY = "https://github.com/RZU-IT/PDFStudio"


def style_window(window):
    import sys

    if sys.platform != "win32":
        return
    import ctypes
    from ctypes import wintypes

    window.update_idletasks()
    ancestor = ctypes.windll.user32.GetAncestor
    ancestor.argtypes = [wintypes.HWND, wintypes.UINT]
    ancestor.restype = wintypes.HWND
    handle = ancestor(window.winfo_id(), 2)
    enabled = ctypes.c_int(1)
    set_attribute = ctypes.windll.dwmapi.DwmSetWindowAttribute
    set_attribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
    set_attribute.restype = wintypes.LONG
    set_attribute(
        handle, 20, ctypes.byref(enabled), ctypes.sizeof(enabled)
    )

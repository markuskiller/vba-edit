# /// script
# requires-python = ">=3.11"
# dependencies = ["pillow>=13"]
# ///

"""Take the screenshots used in the docs. Each one is a capture of a single window this script opened.

- config-gen.png and config-gen-references.png : both tabs of the Excel Config Generator
- vbe-synced.png : the VBA editor of the sample workbook after an edit was synced from a source file

The windows appear on the desktop for a few seconds; nothing else on the screen is captured
(PrintWindow renders the one window, not the screen). Only the vbe capture requires Excel.

    uv run --with-editable ../.. capture_screenshots.py <new work dir> [config-gen] [vbe]
"""

from __future__ import annotations

import ctypes
import sys
import time
from pathlib import Path
from unittest.mock import patch

import win32gui
import win32ui
from PIL import Image

HERE = Path(__file__).resolve().parent
IMAGES = HERE.parent / "_static" / "img"
PW_RENDERFULLCONTENT = 2


def capture(hwnd: int, target: Path, max_width: int | None = None) -> None:
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    window_dc = win32gui.GetWindowDC(hwnd)
    source = win32ui.CreateDCFromHandle(window_dc)
    memory = source.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    bitmap.CreateCompatibleBitmap(source, width, height)
    memory.SelectObject(bitmap)
    rendered = ctypes.windll.user32.PrintWindow(hwnd, memory.GetSafeHdc(), PW_RENDERFULLCONTENT)
    info = bitmap.GetInfo()
    image = Image.frombuffer(
        "RGB", (info["bmWidth"], info["bmHeight"]), bitmap.GetBitmapBits(True), "raw", "BGRX", 0, 1
    )
    win32gui.DeleteObject(bitmap.GetHandle())
    memory.DeleteDC()
    source.DeleteDC()
    win32gui.ReleaseDC(hwnd, window_dc)
    if not rendered or image.getbbox() is None:
        raise RuntimeError(f"Could not capture {target.name}. Check the desktop session.")
    if max_width and image.width > max_width:
        image = image.resize((max_width, round(image.height * max_width / image.width)), Image.LANCZOS)
    target.parent.mkdir(parents=True, exist_ok=True)
    image.save(target, optimize=True)
    print("saved", target, image.size)


# Only the capture process omits the version in the title bar, heading and generated TOML.
@patch("vba_edit.config_gen._version_label", new=lambda: "")
def config_gen(work: Path) -> None:
    from tkinter import filedialog

    from vba_edit.config_gen import ConfigGenApp, VBA_EDIT_VERSION

    sample = work / "vba-config.toml"
    sample.write_text(
        "[general]\n"
        "file = 'Budget.xlsm'\n"
        "vba_directory = '{file.path}\\src'\n"
        "in_file_headers = true\n"
        "rubberduck_folders = true\n"
        "save_metadata = true\n"
        'exclude = ["Vendor_*", "Third Party/*"]\n'
        "\n[references]\n"
        "refs_file = '{file.path}\\budget-refs.toml'\n"
        "no_default = true\n",
        encoding="utf-8",
    )
    window = ConfigGenApp("excel")
    try:
        with patch.object(filedialog, "askopenfilename", return_value=str(sample)):
            window._load_config()
        if VBA_EDIT_VERSION in window.title() or VBA_EDIT_VERSION in window.preview_text.get("1.0", "end"):
            raise RuntimeError("The Config Generator screenshot would include the release version.")
        # Leave room for the button bar when the References tab gets a shorter window.
        paned = window.nb.master.master
        paned.configure(height=800)
        for tab, name, height, divider in (
            (0, "config-gen.png", 1734, 1414),
            (1, "config-gen-references.png", 1160, 480),
        ):
            window.nb.select(tab)
            window.geometry(f"1580x{height}+0+0")
            window.update()
            time.sleep(0.15)  # Let Tk apply its initial divider position.
            window.update()
            if window.winfo_height() < height or window.winfo_width() < 1580:
                raise RuntimeError(f"Window too small for {name}. Use a larger desktop for capture.")
            paned.sash_place(0, 0, divider)
            window.update_idletasks()
            window.preview_text.yview(window.preview_text.search("[general]", "1.0") if tab == 0 else "1.0")
            window.update()
            capture(int(window.wm_frame(), 16), IMAGES / name, max_width=1200)
    finally:
        window.destroy()


def vbe(work: Path) -> None:
    import pythoncom
    import win32com.client

    import demo_project

    path = demo_project.build(work / "vbe")
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    try:
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3
        excel.Visible = True
        excel.WindowState = -4140  # xlMinimized: only the editor window matters
        book = excel.Workbooks.Open(str(path))
        component = book.VBProject.VBComponents("Reporting")
        code = component.CodeModule
        text = code.Lines(1, code.CountOfLines).replace('"Total: "', '"Total spend: "')
        code.DeleteLines(1, code.CountOfLines)
        code.AddFromString(text)
        editor = excel.VBE
        editor.MainWindow.Visible = True
        editor.MainWindow.WindowState = 0  # vbext_ws_Normal
        hwnd = editor.MainWindow.HWnd
        # Sizes are physical pixels (the process is DPI aware); the capture is scaled down afterwards.
        win32gui.MoveWindow(hwnd, 80, 80, 2400, 1440, True)
        for tool_window in editor.Windows:
            # Watch, Locals, Immediate and Properties windows only take room away from the code.
            if int(tool_window.Type) in (3, 4, 5, 7):
                tool_window.Visible = False
        code.CodePane.Show()
        code.CodePane.Window.WindowState = 2  # maximised inside the editor
        code.CodePane.SetSelection(8, 5, 8, 5)
        time.sleep(2.5)
        capture(hwnd, IMAGES / "vbe-synced.png", max_width=1200)
        book.Close(SaveChanges=False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
    work = Path(sys.argv[1]).resolve()
    work.mkdir(parents=True)
    wanted = sys.argv[2:] or ["config-gen", "vbe"]
    if "config-gen" in wanted:
        config_gen(work)
    if "vbe" in wanted:
        vbe(work)

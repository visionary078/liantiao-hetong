"""Do not silently remove tkinter when using explicitly supplied matching Tk assets.

Some compact Python runtimes have the Python module but omit Tcl scripts. Their
bundler probe rejects tkinter before our supplied DLLs/scripts can be collected.
The complete frozen application must subsequently pass check_package.py.
"""
import os
from pathlib import Path
from PyInstaller.utils.hooks.tcl_tk import tcltk_info


def pre_find_module_path(hook_api):
    binary_dir = os.environ.get("LIANTIAO_TK_BIN")
    if binary_dir:
        required = [Path(binary_dir) / name for name in ("_tkinter.pyd", "tcl86t.dll", "tk86t.dll")]
        for variable, name in (("TCL_LIBRARY", "init.tcl"), ("TK_LIBRARY", "tk.tcl")):
            root = os.environ.get(variable)
            if not root:
                raise SystemExit(f"ERROR: {variable} must be set with LIANTIAO_TK_BIN")
            required.append(Path(root) / name)
        if any(not path.is_file() for path in required):
            raise SystemExit("ERROR: Incomplete explicit Tcl/Tk runtime assets")
        return  # Keep the standard Python tkinter package search path.
    if not tcltk_info.available:
        raise SystemExit("ERROR: tkinter/Tcl runtime is unavailable; refusing to build a broken UI package")

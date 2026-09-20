#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Windowless GUI Launcher for md_Converter
Natively executed by Windows pythonw.exe without opening a console window.
"""

import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from editor_gui import open_editor

if __name__ == '__main__':
    try:
        target = None
        if len(sys.argv) > 1:
            raw_target = " ".join(sys.argv[1:]).strip().strip('"\'')
            if raw_target.endswith('\\') and not os.path.exists(raw_target):
                raw_target = raw_target.rstrip('\\').strip('"\'')
            if os.path.isfile(raw_target):
                target = raw_target
            elif os.path.isfile(sys.argv[1].strip('"\'')):
                target = sys.argv[1].strip('"\'')
            else:
                target = raw_target
        open_editor(target)
    except Exception:
        try:
            import traceback
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("md_Converter Error", f"Startup error:\n{traceback.format_exc()}")
            root.destroy()
        except Exception:
            pass

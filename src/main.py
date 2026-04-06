from __future__ import annotations

import tkinter as tk
from tkinter import ttk

from src.ui import ExcelViewerApp


def main() -> None:
    root = tk.Tk()
    style = ttk.Style()
    if "vista" in style.theme_names():
        style.theme_use("vista")
    ExcelViewerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

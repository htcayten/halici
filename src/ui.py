from __future__ import annotations

import csv
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from src.config import (
    APP_TITLE,
    BASE_DIR,
    COLOR_ACCENT,
    COLOR_ACCENT_SOFT,
    COLOR_BG,
    COLOR_BORDER,
    COLOR_MUTED,
    COLOR_PANEL,
    COLOR_PANEL_ALT,
    COLOR_SURFACE,
    COLOR_TABLE_ALT,
    COLOR_TEXT,
    CONFIRMED_DATE_COLUMN,
    DATA_DIR,
    EXPORT_DIR,
    MIN_WINDOW_SIZE,
    ORDER_NUMBER_COLUMN,
    PRODUCT_CODE_COLUMN,
    PRODUCT_DESCRIPTION_COLUMN,
    PURCHASE_ORDER_COLUMN,
    QUANTITY_COLUMN,
    RESIDUAL_QUANTITY_COLUMN,
    STATUS_COLUMN,
    SUPPORTED_EXTENSIONS,
    WINDOW_SIZE,
)
from src.excel_reader import ExcelData, load_order_portfolio


class ExcelViewerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry(WINDOW_SIZE)
        self.root.minsize(*MIN_WINDOW_SIZE)

        self.data: ExcelData | None = None
        self.filtered_rows: list[dict[str, str]] = []
        self.sort_column: str | None = None
        self.sort_reverse = False

        self.file_var = tk.StringVar()
        self.search_var = tk.StringVar()
        self.status_filter_var = tk.StringVar(value="Tum Durumlar")
        self.status_var = tk.StringVar(value="Excel dosyasi secin.")
        self.total_rows_var = tk.StringVar(value="Toplam Kayit: 0")
        self.visible_rows_var = tk.StringVar(value="Gorunen: 0")
        self.total_residual_var = tk.StringVar(value="Toplam Kalan Adet: 0")
        self.selected_summary_var = tk.StringVar(value="Secili kayit yok.")

        self._build_ui()

        sample_file = self._find_first_excel_file()
        if sample_file is not None:
            self.open_file(sample_file)

    def _build_ui(self) -> None:
        self._configure_styles()
        self.root.configure(bg=COLOR_BG)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(3, weight=1)

        hero = tk.Frame(self.root, bg=COLOR_TEXT, padx=28, pady=22)
        hero.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 10))
        hero.columnconfigure(1, weight=1)

        brand_box = tk.Frame(hero, bg=COLOR_ACCENT, width=86, height=86)
        brand_box.grid(row=0, column=0, rowspan=2, sticky="nw")
        brand_box.grid_propagate(False)
        tk.Label(
            brand_box,
            text="HS",
            bg=COLOR_ACCENT,
            fg=COLOR_SURFACE,
            font=("Segoe UI Semibold", 26),
        ).place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(
            hero,
            text=APP_TITLE,
            bg=COLOR_TEXT,
            fg=COLOR_SURFACE,
            font=("Segoe UI Semibold", 24),
        ).grid(row=0, column=1, sticky="sw", padx=(18, 0))
        tk.Label(
            hero,
            text="Siparis portfoyunu daha okunur, filtrelenebilir ve operasyon ekibine uygun bicimde yonetin.",
            bg=COLOR_TEXT,
            fg="#E7DCD1",
            font=("Segoe UI", 11),
        ).grid(row=1, column=1, sticky="nw", padx=(18, 0), pady=(6, 0))

        summary = ttk.Frame(self.root, padding=(16, 0, 16, 0), style="App.TFrame")
        summary.grid(row=1, column=0, sticky="ew")
        for column_index in range(4):
            summary.columnconfigure(column_index, weight=1)

        self._create_info_box(summary, 0, "Toplam Kayit", self.total_rows_var)
        self._create_info_box(summary, 1, "Gorunen", self.visible_rows_var)
        self._create_info_box(summary, 2, "Toplam Kalan Adet", self.total_residual_var)
        self._create_info_box(summary, 3, "Secili Kayit", self.selected_summary_var)

        content = ttk.Panedwindow(self.root, orient="horizontal")
        content.grid(row=3, column=0, sticky="nsew", padx=16, pady=(14, 0))

        sidebar = ttk.Frame(content, style="Panel.TFrame", padding=18)
        sidebar.columnconfigure(0, weight=1)
        sidebar.rowconfigure(7, weight=1)

        ttk.Label(sidebar, text="Kontroller", style="SectionTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(sidebar, text="Dosya, arama ve durum filtrelerini buradan yonetin.", style="Muted.TLabel").grid(
            row=1, column=0, sticky="w", pady=(4, 14)
        )

        ttk.Label(sidebar, text="Excel Dosyasi", style="Field.TLabel").grid(row=2, column=0, sticky="w")
        file_entry = ttk.Entry(sidebar, textvariable=self.file_var, style="Modern.TEntry")
        file_entry.grid(row=3, column=0, sticky="ew", pady=(6, 10))

        file_actions = ttk.Frame(sidebar, style="Panel.TFrame")
        file_actions.grid(row=4, column=0, sticky="ew")
        file_actions.columnconfigure((0, 1), weight=1)
        ttk.Button(file_actions, text="Dosya Sec", command=self.pick_file, style="Accent.TButton").grid(
            row=0, column=0, sticky="ew", padx=(0, 6)
        )
        ttk.Button(file_actions, text="Yenile", command=self.reload_current_file, style="Soft.TButton").grid(
            row=0, column=1, sticky="ew"
        )

        ttk.Label(sidebar, text="Genel Arama", style="Field.TLabel").grid(row=5, column=0, sticky="w", pady=(16, 0))
        search_entry = ttk.Entry(sidebar, textvariable=self.search_var, style="Modern.TEntry")
        search_entry.grid(row=6, column=0, sticky="ew", pady=(6, 10))
        search_entry.bind("<KeyRelease>", lambda _: self.apply_filter())

        ttk.Label(sidebar, text="Durum Filtresi", style="Field.TLabel").grid(row=7, column=0, sticky="nw")
        filter_box = ttk.Combobox(
            sidebar,
            textvariable=self.status_filter_var,
            state="readonly",
            values=["Tum Durumlar"],
            style="Modern.TCombobox",
        )
        filter_box.grid(row=8, column=0, sticky="ew", pady=(6, 14))
        filter_box.bind("<<ComboboxSelected>>", lambda _: self.apply_filter())
        self.status_filter = filter_box

        secondary_actions = ttk.Frame(sidebar, style="Panel.TFrame")
        secondary_actions.grid(row=9, column=0, sticky="ew", pady=(4, 0))
        secondary_actions.columnconfigure((0, 1), weight=1)
        ttk.Button(secondary_actions, text="Filtreyi Temizle", command=self.clear_search, style="Soft.TButton").grid(
            row=0, column=0, sticky="ew", padx=(0, 6)
        )
        ttk.Button(
            secondary_actions, text="CSV Aktar", command=self.export_filtered_rows, style="Accent.TButton"
        ).grid(row=0, column=1, sticky="ew")

        tip_card = tk.Frame(sidebar, bg=COLOR_ACCENT_SOFT, padx=14, pady=14, highlightthickness=1, highlightbackground=COLOR_BORDER)
        tip_card.grid(row=10, column=0, sticky="sew", pady=(18, 0))
        tk.Label(
            tip_card,
            text="Operasyon Notu",
            bg=COLOR_ACCENT_SOFT,
            fg=COLOR_TEXT,
            font=("Segoe UI Semibold", 11),
        ).pack(anchor="w")
        tk.Label(
            tip_card,
            text="Kolon basliklarina tiklayarak siralayabilir, bir satir secerek detay panelinde tam kaydi inceleyebilirsiniz.",
            bg=COLOR_ACCENT_SOFT,
            fg=COLOR_MUTED,
            wraplength=240,
            justify="left",
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(6, 0))

        table_wrap = ttk.Frame(content, style="Surface.TFrame", padding=16)
        table_wrap.columnconfigure(0, weight=1)
        table_wrap.rowconfigure(1, weight=1)

        table_header = ttk.Frame(table_wrap, style="Surface.TFrame")
        table_header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        table_header.columnconfigure(0, weight=1)
        ttk.Label(table_header, text="Siparis Listesi", style="SectionTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            table_header,
            text="Canli tablo gorunumu, kolon bazli siralama ve secili kayit odakli calisma.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))

        table_frame = ttk.Frame(table_wrap, style="Surface.TFrame")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        table_frame.grid(row=1, column=0, sticky="nsew")

        self.tree = ttk.Treeview(table_frame, show="headings")
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<<TreeviewSelect>>", self.show_selected_row_details)

        vertical_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        vertical_scroll.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=vertical_scroll.set)

        horizontal_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        horizontal_scroll.grid(row=1, column=0, sticky="ew")
        self.tree.configure(xscrollcommand=horizontal_scroll.set)

        details_frame = ttk.Frame(content, style="PanelDark.TFrame", padding=18)
        details_frame.columnconfigure(0, weight=1)
        details_frame.rowconfigure(1, weight=1)

        ttk.Label(details_frame, text="Kayit Detayi", style="DetailTitle.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            details_frame,
            text="Secili satirin tum alanlarini tek yerde inceleyin.",
            style="DetailMuted.TLabel",
        ).grid(row=1, column=0, sticky="nw", pady=(4, 12))

        detail_body = tk.Frame(details_frame, bg=COLOR_TEXT, highlightthickness=1, highlightbackground="#4D3C2C")
        detail_body.grid(row=2, column=0, sticky="nsew")
        detail_body.columnconfigure(0, weight=1)
        detail_body.rowconfigure(0, weight=1)

        self.details_text = tk.Text(
            detail_body,
            wrap="word",
            width=36,
            height=16,
            bg=COLOR_TEXT,
            fg="#F4E9DC",
            insertbackground=COLOR_SURFACE,
            relief="flat",
            padx=10,
            pady=10,
            font=("Consolas", 10),
        )
        self.details_text.grid(row=0, column=0, sticky="nsew")
        self.details_text.configure(state="disabled")

        details_scroll = ttk.Scrollbar(detail_body, orient="vertical", command=self.details_text.yview)
        details_scroll.grid(row=0, column=1, sticky="ns")
        self.details_text.configure(yscrollcommand=details_scroll.set)

        content.add(sidebar, weight=2)
        content.add(table_wrap, weight=5)
        content.add(details_frame, weight=2)

        status_bar = ttk.Label(self.root, textvariable=self.status_var, padding=(16, 10))
        status_bar.grid(row=4, column=0, sticky="ew")

    def _configure_styles(self) -> None:
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("App.TFrame", background=COLOR_BG)
        style.configure("Panel.TFrame", background=COLOR_PANEL)
        style.configure("PanelDark.TFrame", background=COLOR_TEXT)
        style.configure("Surface.TFrame", background=COLOR_SURFACE)
        style.configure("TLabelframe", background=COLOR_SURFACE, borderwidth=0)
        style.configure("TLabelframe.Label", background=COLOR_SURFACE, foreground=COLOR_TEXT)

        style.configure("TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background=COLOR_SURFACE, foreground=COLOR_MUTED, font=("Segoe UI", 10))
        style.configure("SectionTitle.TLabel", background=COLOR_SURFACE, foreground=COLOR_TEXT, font=("Segoe UI Semibold", 14))
        style.configure("Field.TLabel", background=COLOR_PANEL, foreground=COLOR_TEXT, font=("Segoe UI Semibold", 10))
        style.configure("DetailTitle.TLabel", background=COLOR_TEXT, foreground=COLOR_SURFACE, font=("Segoe UI Semibold", 14))
        style.configure("DetailMuted.TLabel", background=COLOR_TEXT, foreground="#D8C7B4", font=("Segoe UI", 10))

        style.configure("TEntry", fieldbackground=COLOR_SURFACE, foreground=COLOR_TEXT)
        style.configure(
            "Modern.TEntry",
            fieldbackground=COLOR_SURFACE,
            foreground=COLOR_TEXT,
            bordercolor=COLOR_BORDER,
            lightcolor=COLOR_BORDER,
            darkcolor=COLOR_BORDER,
            padding=8,
        )
        style.configure(
            "Modern.TCombobox",
            fieldbackground=COLOR_SURFACE,
            background=COLOR_SURFACE,
            foreground=COLOR_TEXT,
            bordercolor=COLOR_BORDER,
            lightcolor=COLOR_BORDER,
            darkcolor=COLOR_BORDER,
            arrowsize=18,
            padding=6,
        )
        style.map("Modern.TCombobox", fieldbackground=[("readonly", COLOR_SURFACE)], selectbackground=[("readonly", COLOR_SURFACE)])

        style.configure(
            "Accent.TButton",
            background=COLOR_ACCENT,
            foreground=COLOR_SURFACE,
            borderwidth=0,
            focusthickness=0,
            padding=(14, 10),
            font=("Segoe UI Semibold", 10),
        )
        style.map("Accent.TButton", background=[("active", "#9F4C2D")], foreground=[("active", COLOR_SURFACE)])

        style.configure(
            "Soft.TButton",
            background=COLOR_PANEL_ALT,
            foreground=COLOR_TEXT,
            borderwidth=0,
            focusthickness=0,
            padding=(14, 10),
            font=("Segoe UI Semibold", 10),
        )
        style.map("Soft.TButton", background=[("active", "#C8AE8D")], foreground=[("active", COLOR_TEXT)])

        style.configure("Treeview", background=COLOR_SURFACE, foreground=COLOR_TEXT, fieldbackground=COLOR_SURFACE, rowheight=30)
        style.configure("Treeview.Heading", background=COLOR_PANEL_ALT, foreground=COLOR_TEXT, font=("Segoe UI Semibold", 10), padding=10)
        style.map("Treeview.Heading", background=[("active", COLOR_ACCENT_SOFT)])

        style.configure("TScrollbar", background=COLOR_PANEL_ALT, troughcolor=COLOR_SURFACE, bordercolor=COLOR_SURFACE)

    def _create_info_box(self, parent: ttk.Frame, column: int, title: str, variable: tk.StringVar) -> None:
        card = tk.Frame(parent, bg=COLOR_SURFACE, padx=16, pady=14, highlightthickness=1, highlightbackground=COLOR_BORDER)
        card.grid(row=0, column=column, sticky="ew", padx=(0 if column == 0 else 10, 0))
        tk.Label(card, text=title, bg=COLOR_SURFACE, fg=COLOR_MUTED, font=("Segoe UI", 10)).pack(anchor="w")
        tk.Label(card, textvariable=variable, bg=COLOR_SURFACE, fg=COLOR_TEXT, font=("Segoe UI Semibold", 15)).pack(
            anchor="w", pady=(8, 0)
        )

    def _find_first_excel_file(self) -> Path | None:
        for search_dir in (DATA_DIR, BASE_DIR):
            if not search_dir.exists():
                continue
            for pattern in SUPPORTED_EXTENSIONS:
                matches = sorted(search_dir.glob(pattern))
                if matches:
                    return matches[0]
        return None

    def pick_file(self) -> None:
        initial_dir = str(DATA_DIR if DATA_DIR.exists() else BASE_DIR)
        selected = filedialog.askopenfilename(
            title="Excel dosyasi sec",
            initialdir=initial_dir,
            filetypes=[("Excel dosyalari", "*.xlsx"), ("Tum dosyalar", "*.*")],
        )
        if selected:
            self.open_file(Path(selected))

    def reload_current_file(self) -> None:
        if not self.file_var.get():
            messagebox.showinfo("Bilgi", "Yenilemek icin once bir Excel dosyasi secin.")
            return
        self.open_file(Path(self.file_var.get()))

    def open_file(self, file_path: Path) -> None:
        try:
            data = load_order_portfolio(file_path)
        except Exception as exc:
            messagebox.showerror("Excel okunamadi", f"Dosya acilirken hata olustu:\n{exc}")
            self.status_var.set("Excel okunamadi.")
            return

        self.data = data
        self.sort_column = None
        self.sort_reverse = False
        self.file_var.set(str(file_path))
        self.search_var.set("")
        self._refresh_status_filter_values()
        self.apply_filter()
        self.total_rows_var.set(str(len(data.rows)))
        self.status_var.set(f"{len(data.rows)} satir yuklendi.")
        self._set_details_text("Kayit secerek detaylari burada gorebilirsiniz.")

    def clear_search(self) -> None:
        self.search_var.set("")
        self.status_filter_var.set("Tum Durumlar")
        self.apply_filter()

    def apply_filter(self) -> None:
        if self.data is None:
            return

        query = self.search_var.get().strip().lower()
        selected_status = self.status_filter_var.get()
        filtered = list(self.data.rows)

        if selected_status and selected_status != "Tum Durumlar":
            filtered = [row for row in filtered if row.get(STATUS_COLUMN, "") == selected_status]

        if query:
            filtered = [row for row in filtered if any(query in str(value).lower() for value in row.values())]

        if self.sort_column:
            filtered.sort(key=lambda row: self._sort_key(row.get(self.sort_column, "")), reverse=self.sort_reverse)

        self.filtered_rows = filtered

        self._render_table()
        self._update_summary()
        self.status_var.set(f"{len(self.filtered_rows)} / {len(self.data.rows)} satir goruntuleniyor.")

    def _render_table(self) -> None:
        if self.data is None:
            return

        columns = self.data.columns
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = columns

        for column in columns:
            self.tree.heading(column, text=column, command=lambda selected_column=column: self.sort_by_column(selected_column))
            self.tree.column(column, width=140, minwidth=100, stretch=True, anchor="w")

        for index, row in enumerate(self.filtered_rows):
            values = [row.get(column, "") for column in columns]
            tag = "evenrow" if index % 2 == 0 else "oddrow"
            self.tree.insert("", "end", values=values, tags=(tag,))

        self.tree.tag_configure("evenrow", background=COLOR_TABLE_ALT)
        self.tree.tag_configure("oddrow", background=COLOR_SURFACE)

    def _refresh_status_filter_values(self) -> None:
        if self.data is None:
            self.status_filter.configure(values=["Tum Durumlar"])
            self.status_filter_var.set("Tum Durumlar")
            return

        statuses = sorted({row.get(STATUS_COLUMN, "") for row in self.data.rows if row.get(STATUS_COLUMN, "")})
        self.status_filter.configure(values=["Tum Durumlar", *statuses])
        self.status_filter_var.set("Tum Durumlar")

    def _update_summary(self) -> None:
        total_rows = len(self.data.rows) if self.data else 0
        visible_rows = len(self.filtered_rows)
        residual_total = sum(self._to_number(row.get(RESIDUAL_QUANTITY_COLUMN, "")) for row in self.filtered_rows)

        self.total_rows_var.set(str(total_rows))
        self.visible_rows_var.set(str(visible_rows))
        self.total_residual_var.set(self._format_number(residual_total))
        self.selected_summary_var.set("Secili kayit yok.")

    def sort_by_column(self, column: str) -> None:
        if self.data is None:
            return

        if self.sort_column == column:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = column
            self.sort_reverse = False

        self.apply_filter()

    def show_selected_row_details(self, _: object | None = None) -> None:
        if self.data is None:
            return

        selection = self.tree.selection()
        if not selection:
            self.selected_summary_var.set("Secili kayit yok.")
            self._set_details_text("Kayit secerek detaylari burada gorebilirsiniz.")
            return

        item = self.tree.item(selection[0])
        values = item.get("values", [])
        if not values:
            return

        row = {column: values[index] for index, column in enumerate(self.data.columns)}
        summary_parts = [
            row.get(ORDER_NUMBER_COLUMN, ""),
            row.get(PRODUCT_CODE_COLUMN, ""),
            row.get(RESIDUAL_QUANTITY_COLUMN, ""),
        ]
        summary_text = " | ".join(part for part in summary_parts if part)
        self.selected_summary_var.set(summary_text or "Kayit secildi")

        detail_lines = [
            f"Siparis No: {row.get(ORDER_NUMBER_COLUMN, '-')}",
            f"Satin Alma No: {row.get(PURCHASE_ORDER_COLUMN, '-')}",
            f"Urun Kodu: {row.get(PRODUCT_CODE_COLUMN, '-')}",
            f"Urun: {row.get(PRODUCT_DESCRIPTION_COLUMN, '-')}",
            f"Adet: {row.get(QUANTITY_COLUMN, '-')}",
            f"Kalan Adet: {row.get(RESIDUAL_QUANTITY_COLUMN, '-')}",
            f"Durum: {row.get(STATUS_COLUMN, '-')}",
            f"Konfirme Tarih: {row.get(CONFIRMED_DATE_COLUMN, '-')}",
            "",
            "Tum Alanlar:",
        ]
        detail_lines.extend(f"- {column}: {row.get(column, '')}" for column in self.data.columns)
        self._set_details_text("\n".join(detail_lines))

    def export_filtered_rows(self) -> None:
        if self.data is None or not self.filtered_rows:
            messagebox.showinfo("Bilgi", "Aktarilacak veri bulunamadi.")
            return

        EXPORT_DIR.mkdir(parents=True, exist_ok=True)
        initial_name = "filtrelenmis_siparisler.csv"
        selected_path = filedialog.asksaveasfilename(
            title="CSV olarak kaydet",
            initialdir=str(EXPORT_DIR),
            initialfile=initial_name,
            defaultextension=".csv",
            filetypes=[("CSV dosyalari", "*.csv")],
        )
        if not selected_path:
            return

        with open(selected_path, "w", newline="", encoding="utf-8-sig") as csv_file:
            writer = csv.DictWriter(csv_file, fieldnames=self.data.columns)
            writer.writeheader()
            writer.writerows(self.filtered_rows)

        self.status_var.set(f"CSV disa aktarildi: {Path(selected_path).name}")
        messagebox.showinfo("Basarili", f"{len(self.filtered_rows)} satir CSV olarak kaydedildi.")

    def _set_details_text(self, text: str) -> None:
        self.details_text.configure(state="normal")
        self.details_text.delete("1.0", "end")
        self.details_text.insert("1.0", text)
        self.details_text.configure(state="disabled")

    def _sort_key(self, value: str) -> tuple[int, object]:
        number_value = self._try_parse_number(value)
        if number_value is not None:
            return (0, number_value)
        return (1, str(value).lower())

    def _try_parse_number(self, value: str) -> float | None:
        text = str(value).strip().replace(".", "").replace(",", ".")
        if not text:
            return None
        try:
            return float(text)
        except ValueError:
            return None

    def _to_number(self, value: str) -> float:
        parsed = self._try_parse_number(value)
        return parsed if parsed is not None else 0.0

    def _format_number(self, value: float) -> str:
        if float(value).is_integer():
            return str(int(value))
        return f"{value:.2f}".rstrip("0").rstrip(".")

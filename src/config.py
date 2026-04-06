from __future__ import annotations

from pathlib import Path


APP_TITLE = "Halici Stok Elektrifikasyon"
WINDOW_SIZE = "1380x760"
MIN_WINDOW_SIZE = (1080, 600)

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "veri"
SUPPORTED_EXTENSIONS = ("*.xlsx",)
EXPORT_DIR = BASE_DIR / "cikti"

COLOR_BG = "#F4EFE7"
COLOR_SURFACE = "#FFFDF8"
COLOR_PANEL = "#E8DCCB"
COLOR_PANEL_ALT = "#D8C3A5"
COLOR_TEXT = "#2C241B"
COLOR_MUTED = "#6B5B4B"
COLOR_ACCENT = "#B85C38"
COLOR_ACCENT_SOFT = "#F2D7C7"
COLOR_BORDER = "#D9C7B3"
COLOR_TABLE_ALT = "#FBF6F0"

STATUS_COLUMN = "Durum"
ORDER_NUMBER_COLUMN = "ABB Sipariş Numarası"
PURCHASE_ORDER_COLUMN = "Satın Alma Sipariş No."
PRODUCT_CODE_COLUMN = "ABB Ürün Kodu"
PRODUCT_DESCRIPTION_COLUMN = "Ürün Tanımlaması"
QUANTITY_COLUMN = "Adet"
RESIDUAL_QUANTITY_COLUMN = "Kalan Adet"
CONFIRMED_DATE_COLUMN = "Konfirme Edilen Teslim Tarihi"

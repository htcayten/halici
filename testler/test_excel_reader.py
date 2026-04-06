from __future__ import annotations

from pathlib import Path

from src.excel_reader import load_order_portfolio


def test_excel_file_can_be_loaded() -> None:
    base_dir = Path(__file__).resolve().parent.parent
    excel_files = sorted(base_dir.glob("*.xlsx"))
    assert excel_files, "Test icin kok klasorde en az bir xlsx dosyasi olmali."

    data = load_order_portfolio(excel_files[0])

    assert len(data.columns) == 16
    assert len(data.rows) > 0
    assert "ABB Sipariş Numarası" in data.columns
    assert "Durum" in data.columns
    assert "Kalan Adet" in data.columns

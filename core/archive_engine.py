"""Mükellef/dosya/ay arşivi ve çakışmasız klasör yönetimi."""
from pathlib import Path
from datetime import date
import re

MONTHS = ["OCAK", "ŞUBAT", "MART", "NİSAN", "MAYIS", "HAZİRAN", "TEMMUZ",
          "AĞUSTOS", "EYLÜL", "EKİM", "KASIM", "ARALIK"]


def safe_name(value):
    return re.sub(r'[<>:"/\\\\|?*]', "_", str(value)).strip(" .") or "KAYITSIZ"


class ArchiveManager:
    def __init__(self, root):
        self.root = Path(root)
        self.root.mkdir(parents=True, exist_ok=True)

    def taxpayer_folder(self, taxpayer_name, folder_no):
        path = self.root / f"{int(folder_no):02d} - {safe_name(taxpayer_name)}"
        path.mkdir(parents=True, exist_ok=True)
        return path

    def case_folder(self, taxpayer_path, title):
        base = Path(taxpayer_path) / safe_name(title)
        path, n = base, 2
        while path.exists():
            path = base.with_name(f"{base.name} ({n})")
            n += 1
        path.mkdir(parents=True)
        return path

    def monthly_folders(self, case_path, start, end):
        a, b = date.fromisoformat(start), date.fromisoformat(end)
        if a > b:
            raise ValueError("Başlangıç tarihi bitiş tarihinden sonra olamaz.")
        created = []
        year, month = a.year, a.month
        while (year, month) <= (b.year, b.month):
            p = Path(case_path) / f"{month:02d} - {MONTHS[month - 1]} {year}"
            p.mkdir(parents=True, exist_ok=True)
            created.append(p)
            month += 1
            if month == 13:
                year, month = year + 1, 1
        return created

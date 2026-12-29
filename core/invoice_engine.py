"""Fatura normalizasyonu, kimlik ve mükerrer kayıt kontrolü."""
from decimal import Decimal, InvalidOperation
from datetime import date
import re


def text(value):
    return re.sub(r"\\s+", " ", str(value or "")).strip()


def money(value):
    if value in (None, ""): return Decimal("0")
    if isinstance(value, (int, float, Decimal)): return Decimal(str(value))
    raw = text(value).replace("₺", "").replace("TL", "").replace(" ", "")
    # Accept Turkish 1.234,56 and invariant 1234.56 formats.
    if "," in raw: raw = raw.replace(".", "").replace(",", ".")
    try: return Decimal(raw)
    except InvalidOperation: raise ValueError(f"Geçersiz tutar: {value}")


def tax_id(value): return re.sub(r"\\D", "", text(value))


def invoice_key(row):
    ettn = text(row.get("ettn")).lower()
    if ettn: return ("ETTN", ettn)
    return ("BELGE", text(row.get("invoice_no")).upper(), tax_id(row.get("seller_tax_id")), text(row.get("invoice_date"))[:10])


def normalize_invoice(row):
    result = dict(row)
    for key in ("ettn", "invoice_no", "seller_name", "buyer_name", "description", "unit"):
        result[key] = text(result.get(key))
    for key in ("seller_tax_id", "buyer_tax_id"):
        result[key] = tax_id(result.get(key))
    for key in ("taxable_amount", "vat_rate", "vat_amount", "payable_total"):
        result[key] = money(result.get(key, 0))
    result["invoice_date"] = text(result.get("invoice_date"))[:10]
    return result


def find_duplicates(rows):
    seen, duplicates = {}, []
    for index, row in enumerate(rows):
        key = invoice_key(row)
        if key in seen: duplicates.append({"first_index": seen[key], "duplicate_index": index, "key": key})
        else: seen[key] = index
    return duplicates


def validate_invoice(row, period_start=None, period_end=None):
    errors=[]
    if not text(row.get("invoice_no")) and not text(row.get("ettn")): errors.append("Fatura numarası ve ETTN boş.")
    if not text(row.get("invoice_date")): errors.append("Fatura tarihi boş.")
    if len(tax_id(row.get("seller_tax_id"))) not in (10, 11): errors.append("Satıcı VKN/TCKN uzunluğu geçersiz veya eksik.")
    try:
        vat, base = money(row.get("vat_amount")), money(row.get("taxable_amount"))
        if vat < 0 or base < 0: errors.append("Matrah/KDV negatif olamaz; belge türü ayrıca incelenmeli.")
    except ValueError as exc: errors.append(str(exc))
    if period_start and period_end and row.get("invoice_date"):
        try:
            d=date.fromisoformat(str(row["invoice_date"])[:10])
            if d < date.fromisoformat(period_start) or d > date.fromisoformat(period_end): errors.append("Fatura tarihi iade dönemi dışında.")
        except ValueError: errors.append("Fatura tarihi okunamadı.")
    return errors

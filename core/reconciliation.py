"""İade dosyaları için sayısal, beyanname ve veri bütünlüğü kontrolleri."""
from decimal import Decimal
from .invoice_engine import money, find_duplicates, validate_invoice


def sum_field(rows, field):
    return sum((money(r.get(field, 0)) for r in rows), Decimal("0"))


def reconcile_totals(source_rows, target_rows, amount_field="vat_amount", tolerance=Decimal("0.01")):
    left, right = sum_field(source_rows, amount_field), sum_field(target_rows, amount_field)
    delta = left - right
    return {"source_total": left, "target_total": right, "difference": delta,
            "status": "Uyumlu" if abs(delta) <= tolerance else "Fark var"}


def reconcile_declaration(list_totals, declaration_totals, tolerance=Decimal("0.01")):
    """Compare app list sums with user-entered declaration figures; never infer missing figures."""
    result = {}
    for key, label in (("sales_base", "Satış matrahı"), ("sales_vat", "Hesaplanan KDV"),
                       ("deductible_vat", "İndirilecek KDV"), ("loaded_vat", "Yüklenilen KDV")):
        if key not in declaration_totals or declaration_totals[key] in (None, ""):
            result[key] = {"label": label, "status": "Kontrol edilmeli", "difference": None,
                           "list_total": list_totals.get(key)}
            continue
        listed = money(list_totals.get(key, 0))
        declared = money(declaration_totals[key])
        delta = listed - declared
        result[key] = {"label": label, "status": "Uyumlu" if abs(delta) <= tolerance else "Fark var",
                       "difference": delta, "list_total": listed, "declaration_total": declared}
    return result


def run_invoice_checks(rows, period_start=None, period_end=None):
    findings = []
    for i, row in enumerate(rows):
        for error in validate_invoice(row, period_start, period_end):
            findings.append({"row": i + 1, "severity": "Uyarı", "message": error})
    for dup in find_duplicates(rows):
        findings.append({"row": dup["duplicate_index"] + 1, "severity": "Hata",
                         "message": f"Mükerrer fatura: ilk kayıt satır {dup['first_index'] + 1}"})
    return findings

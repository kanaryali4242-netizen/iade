"""İade dosyası listeleri için sayısal ve veri bütünlüğü kontrolleri."""
from decimal import Decimal
from .invoice_engine import money, find_duplicates, validate_invoice


def sum_field(rows, field): return sum((money(r.get(field,0)) for r in rows), Decimal("0"))


def reconcile_totals(source_rows, target_rows, amount_field="vat_amount", tolerance=Decimal("0.01")):
    left,right=sum_field(source_rows,amount_field),sum_field(target_rows,amount_field)
    delta=left-right
    return {"source_total":left,"target_total":right,"difference":delta,"status":"Uyumlu" if abs(delta)<=tolerance else "Fark var"}


def run_invoice_checks(rows, period_start=None, period_end=None):
    findings=[]
    for i,row in enumerate(rows):
        for error in validate_invoice(row,period_start,period_end): findings.append({"row":i+1,"severity":"Uyarı","message":error})
    for dup in find_duplicates(rows): findings.append({"row":dup["duplicate_index"]+1,"severity":"Hata","message":f"Mükerrer fatura: ilk kayıt satır {dup['first_index']+1}"})
    return findings

"""Excel şablonunu inceleme, eşleştirme ve kaynak biçimini koruyarak doldurma."""
from pathlib import Path
from openpyxl import load_workbook


def inspect_template(path):
    wb=load_workbook(path, read_only=True, data_only=False)
    result=[]
    for ws in wb.worksheets:
        headers=[]
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10), values_only=True):
            vals=[str(v).strip() if v is not None else "" for v in row]
            if any(vals): headers=vals; break
        result.append({"sheet":ws.title,"max_row":ws.max_row,"max_column":ws.max_column,"headers":headers})
    wb.close()
    return result


def suggest_mapping(headers, canonical_fields):
    aliases={
      "invoice_no":["fatura no","belge no","fatura numarası"],
      "invoice_date":["fatura tarihi","belge tarihi","tarih"],
      "seller_tax_id":["satıcı vkn","satıcı tckn","vkn/tckn","vergi kimlik no"],
      "seller_name":["satıcı unvanı","satıcı adı","ünvan"],
      "taxable_amount":["matrah","kdv matrahı","vergiye tabi tutar"],
      "vat_rate":["kdv oranı","oran"], "vat_amount":["kdv tutarı","hesaplanan kdv"],
      "payable_total":["ödenecek tutar","genel toplam","toplam"]}
    out={}
    for field in canonical_fields:
        candidates=[field.lower(), *aliases.get(field, [])]
        matches=[h for h in headers if h and h.strip().lower() in candidates]
        if len(matches)==1: out[field]=headers.index(matches[0])+1
    return out


def populate_template(source_path, output_path, sheet_name, mapping, records, start_row=2):
    source=Path(source_path)
    wb=load_workbook(source)
    if sheet_name not in wb.sheetnames: raise ValueError(f"Sayfa bulunamadı: {sheet_name}")
    ws=wb[sheet_name]
    # Existing workbook, styles, formulas, widths, and unrelated sheets are retained.
    for offset, record in enumerate(records):
        row_no=start_row+offset
        if row_no <= ws.max_row:
            for col in range(1, ws.max_column+1):
                old=ws.cell(row_no,col)
                if old.has_style:
                    ws.cell(row_no,col)._style=old._style
        for field, col in mapping.items():
            if field in record: ws.cell(row_no, int(col)).value=record[field]
    wb.save(output_path)
    return str(output_path)

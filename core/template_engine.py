"""Excel format kütüphanesi: inceleme, alan eşleştirme ve biçimi koruyarak dışa aktarma."""
from pathlib import Path
import re
import unicodedata

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell


FIELD_LABELS = {
    "invoice_no": "Fatura / Belge No",
    "invoice_date": "Fatura Tarihi",
    "seller": "Satıcı Ünvanı",
    "tax_id": "Satıcı VKN/TCKN",
    "buyer": "Alıcı Ünvanı",
    "buyer_tax_id": "Alıcı VKN/TCKN",
    "description": "Mal / Hizmet Açıklaması",
    "base": "Matrah",
    "rate": "KDV Oranı",
    "vat": "KDV Tutarı",
    "payable": "Ödenecek / Genel Toplam",
}

ALIASES = {
    "invoice_no": ["fatura no", "fatura numarasi", "fatura belge no", "belge no", "belge numarasi", "sira no", "evrak no", "alis faturasinin sira no su", "alis faturasinin sira no'su"],
    "invoice_date": ["fatura tarihi", "belge tarihi", "duzenlenme tarihi", "fatura duzenleme tarihi", "tarih", "alis faturasinin tarihi"],
    "seller": ["satici unvani", "satici adi", "satici", "satici firma", "firma unvani", "firma adi", "unvan", "adi soyadi", "saticinin adi soyadi unvani"],
    "tax_id": ["satici vkn", "satici tckn", "satici vergi kimlik no", "vkn tckn", "vkn/tckn", "vergi kimlik no", "tc kimlik no", "vergi no", "saticinin vergi kimlik numarasi tc kimlik numarasi"],
    "buyer": ["alici unvani", "alici adi", "musteri unvani", "musteri adi", "alici", "musteri"],
    "buyer_tax_id": ["alici vkn", "alici tckn", "alici vkn tckn", "alici vergi kimlik no", "musteri vkn", "musteri tckn"],
    "description": ["mal hizmet", "mal veya hizmet", "aciklama", "mal hizmet cinsi", "urun adi", "hizmet adi", "alinan mal ve veya hizmetin cinsi"],
    "base": ["matrah", "kdv matrahi", "kdv haric tutar", "vergiye tabi tutar", "mal hizmet tutari", "mal hizmet bedeli", "tutar", "alinan mal ve veya hizmetin kdv haric tutari", "alis faturasinin kdv haric tutari"],
    "rate": ["kdv orani", "kdv %", "kdv oran (%)", "oran", "vergi orani"],
    "vat": ["kdv tutari", "hesaplanan kdv", "indirilecek kdv", "kdv miktari", "kdv", "kdv si", "alis faturasinin kdv si"],
    "payable": ["odenecek tutar", "genel toplam", "toplam tutar", "vergi dahil toplam", "fatura tutari", "kdv dahil tutar"],
}


def _normal(value):
    value = unicodedata.normalize("NFKD", str(value or "").strip().lower())
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    value = value.replace("ı", "i")
    return re.sub(r"[^a-z0-9]+", " ", value).strip()


def inspect_template(path, scan_rows=25):
    """Find a likely header row on every worksheet without changing the source."""
    wb = load_workbook(path, read_only=True, data_only=False)
    result = []
    try:
        for ws in wb.worksheets:
            candidates = []
            for row_no, row in enumerate(
                ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, scan_rows), values_only=True), 1
            ):
                headers = [str(v).strip() if v is not None else "" for v in row]
                filled = sum(bool(v) for v in headers)
                if filled:
                    candidates.append((filled, row_no, headers))
            if candidates:
                # Prefer the densest row; ties resolve to the earliest row.
                _, header_row, headers = sorted(candidates, key=lambda item: (-item[0], item[1]))[0]
            else:
                header_row, headers = 1, []
            result.append({
                "sheet": ws.title,
                "header_row": header_row,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
                "headers": headers,
            })
    finally:
        wb.close()
    return result


def suggest_mapping(headers, canonical_fields=None):
    """Suggest only unambiguous exact/alias matches; user confirms the final mapping."""
    fields = canonical_fields or list(FIELD_LABELS)
    normalized_headers = [_normal(h) for h in headers]
    result = {}
    for field in fields:
        aliases = [_normal(field), *[_normal(x) for x in ALIASES.get(field, [])]]
        matches = [i + 1 for i, h in enumerate(normalized_headers) if h and h in aliases]
        if len(matches) == 1:
            result[field] = matches[0]
    return result


def validate_mapping(mapping, max_column):
    clean = {}
    used = {}
    for field, column in mapping.items():
        if field not in FIELD_LABELS or column in (None, "", 0, "0"):
            continue
        try:
            column = int(column)
        except (TypeError, ValueError):
            raise ValueError(f"{FIELD_LABELS[field]} için sütun numarası geçersiz.")
        if column < 1 or column > int(max_column):
            raise ValueError(f"{FIELD_LABELS[field]} eşleştirmesi şablonun sütun sınırları dışında.")
        if column in used:
            raise ValueError(f"{FIELD_LABELS[field]} ve {FIELD_LABELS[used[column]]} aynı sütuna bağlanmış.")
        used[column] = field
        clean[field] = column
    if not clean:
        raise ValueError("En az bir alan eşleştirmesi yapılmalıdır.")
    return clean


def populate_template(source_path, output_path, sheet_name, mapping, records, start_row=2):
    """Fill a user-provided workbook using automatic header recognition only.

    The mapping argument is retained for backwards compatibility but is ignored:
    output templates are never configured through a manual mapping dialog.
    """
    source = Path(source_path)
    keep_vba = source.suffix.lower() == ".xlsm"
    wb = load_workbook(source, keep_vba=keep_vba)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sayfa bulunamadı: {sheet_name}")
        ws = wb[sheet_name]
        header_row = max(1, int(start_row) - 1)
        headers = [ws.cell(header_row, col).value for col in range(1, ws.max_column + 1)]
        auto_mapping = suggest_mapping(headers)
        if not auto_mapping:
            raise ValueError("Şablonun başlık satırında tanınan fatura alanı bulunamadı. Bu Excel formatının gerçek örneği incelenerek uygulamaya özel başlık tanımları eklenmeli; kullanıcıdan eşleştirme istenmeyecek.")
        prototype_row = max(1, int(start_row))
        for offset, record in enumerate(records):
            row_no = int(start_row) + offset
            if row_no > ws.max_row and prototype_row <= ws.max_row:
                for col in range(1, ws.max_column + 1):
                    src_cell = ws.cell(prototype_row, col)
                    dst_cell = ws.cell(row_no, col)
                    if not isinstance(src_cell, MergedCell) and not isinstance(dst_cell, MergedCell):
                        if src_cell.has_style:
                            dst_cell._style = src_cell._style
                        if src_cell.number_format:
                            dst_cell.number_format = src_cell.number_format
            for field, col in auto_mapping.items():
                ws.cell(row_no, int(col)).value = record.get(field, "")
        wb.save(output_path)
    finally:
        wb.close()
    return str(output_path)

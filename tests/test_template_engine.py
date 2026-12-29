import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from core.template_engine import inspect_template, suggest_mapping, validate_mapping, populate_template


class TemplateEngineTests(unittest.TestCase):
    def test_detects_header_row_and_suggests_turkish_aliases(self):
        with TemporaryDirectory() as tmp:
            path=Path(tmp)/"official.xlsx"
            wb=Workbook()
            ws=wb.active
            ws["A1"]="GİB LİSTE FORMATI"
            ws.append(["Fatura No","Fatura Tarihi","Satıcı Ünvanı","VKN/TCKN","Matrah","KDV Tutarı"])
            wb.save(path)
            result=inspect_template(path)[0]
            self.assertEqual(result["header_row"],2)
            mapping=suggest_mapping(result["headers"])
            self.assertEqual(mapping["invoice_no"],1)
            self.assertEqual(mapping["invoice_date"],2)
            self.assertEqual(mapping["seller"],3)
            self.assertEqual(mapping["tax_id"],4)
            self.assertEqual(mapping["base"],5)
            self.assertEqual(mapping["vat"],6)

    def test_rejects_two_fields_mapped_to_same_column(self):
        with self.assertRaises(ValueError):
            validate_mapping({"invoice_no":1,"invoice_date":1},4)

    def test_export_preserves_other_sheet_and_writes_mapped_columns(self):
        with TemporaryDirectory() as tmp:
            source=Path(tmp)/"source.xlsx"
            output=Path(tmp)/"out.xlsx"
            wb=Workbook()
            ws=wb.active
            ws.title="Liste"
            ws.append(["Fatura No","Tarih","Satıcı"])
            ws.append(["","",""])
            ws["A2"].number_format="@"
            extra=wb.create_sheet("Açıklama")
            extra["A1"]="Korunacak bilgi"
            wb.save(source)
            populate_template(source,output,"Liste",
                {"invoice_no":1,"invoice_date":2,"seller":3},
                [{"invoice_no":"ABC-1","invoice_date":"2026-01-01","seller":"Örnek Ltd."}],
                start_row=2)
            result=load_workbook(output,data_only=False)
            self.assertEqual(result["Liste"]["A2"].value,"ABC-1")
            self.assertEqual(result["Liste"]["C2"].value,"Örnek Ltd.")
            self.assertEqual(result["Açıklama"]["A1"].value,"Korunacak bilgi")
            self.assertEqual(result["Liste"]["A2"].number_format,"@")
            result.close()


if __name__=="__main__":
    unittest.main()

# Regression coverage for user-defined Excel format mappings.

# CI now installs requirements before these workbook tests.

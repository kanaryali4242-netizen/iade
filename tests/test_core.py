import unittest
from decimal import Decimal
from core.invoice_engine import (
    money, text, tax_id, normalize_date, invoice_key, find_duplicates
)
from core.legal_engine import Rule, active_on, evaluate_rule
from core.reconciliation import reconcile_totals


class CoreTests(unittest.TestCase):
    def test_turkish_money(self):
        self.assertEqual(money("1.234,56"), Decimal("1234.56"))

    def test_whitespace_and_tax_id_normalization(self):
        self.assertEqual(text("  ABC   LTD.  "), "ABC LTD.")
        self.assertEqual(tax_id("123 456 7890"), "1234567890")

    def test_turkish_date_normalization(self):
        self.assertEqual(normalize_date("29.12.2026"), "2026-12-29")

    def test_ettn_duplicate(self):
        rows = [{"ettn": "ABC"}, {"ettn": "ABC"}]
        self.assertEqual(len(find_duplicates(rows)), 1)

    def test_blank_invoice_identity_is_not_duplicate(self):
        rows = [{"ettn": "", "invoice_no": ""}, {"ettn": "", "invoice_no": ""}]
        self.assertEqual(find_duplicates(rows), [])

    def test_rule_unverified_never_passes(self):
        r = Rule(1, "x", "Genel", "x", "x", "GİB", "https://gib.gov.tr",
                 "2025-01-01", "2025-12-31", "Bekliyor", {})
        self.assertEqual(
            evaluate_rule(r, "Genel", "2025-01-01", "2025-12-31", {}).status,
            "Kontrol edilmeli"
        )

    def test_ui_verified_label_is_recognized(self):
        r = Rule(1, "x", "Genel", "x", "x", "Resmî kaynak", "https://gib.gov.tr",
                 "2025-01-01", "2025-12-31", "Resmî kaynakla doğrulandı", {})
        self.assertEqual(
            evaluate_rule(r, "Genel", "2025-01-01", "2025-12-31", {}).status,
            "Uygulanabilir"
        )

    def test_rule_without_validity_start_never_passes(self):
        r = Rule(1, "x", "Genel", "x", "x", "GİB", "https://gib.gov.tr",
                 "", "", "Resmî kaynakla doğrulandı", {})
        self.assertEqual(
            evaluate_rule(r, "Genel", "2025-01-01", "2025-12-31", {}).status,
            "Kontrol edilmeli"
        )

    def test_full_period_validity(self):
        r = Rule(1, "x", "Genel", "x", "x", "GİB", "https://gib.gov.tr",
                 "2025-01-01", "2025-12-31", "Doğrulandı", {})
        self.assertFalse(active_on(r, "2025-12-01", "2026-01-01"))

    def test_reconcile(self):
        result = reconcile_totals(
            [{"vat_amount": "100,00"}], [{"vat_amount": "100,00"}]
        )
        self.assertEqual(result["status"], "Uyumlu")


from core.reconciliation import reconcile_declaration
from core.archive_engine import ArchiveManager
from core.counterpart_engine import CounterpartService
import sqlite3
from pathlib import Path
from tempfile import TemporaryDirectory

class DummyDB:
    def __init__(self):
        self.conn=sqlite3.connect(":memory:")
        self.conn.row_factory=sqlite3.Row
        self.conn.executescript("""
        CREATE TABLE counterparties(id INTEGER PRIMARY KEY,case_id INTEGER,taxpayer_id TEXT,company_name TEXT,
          contact_name TEXT,phone TEXT,email TEXT,status TEXT,scope_status TEXT,scope_reason TEXT,finding TEXT,
          created_at TEXT,updated_at TEXT);
        CREATE TABLE counterpart_events(id INTEGER PRIMARY KEY,counterparty_id INTEGER,event_date TEXT,event_type TEXT,
          note TEXT,document_path TEXT,created_at TEXT);
        """)
    def execute(self,sql,params=()):
        cur=self.conn.execute(sql,params);self.conn.commit();return cur
    def rows(self,sql,params=()):return self.conn.execute(sql,params).fetchall()
    def audit(self,*args):pass

class ExtendedWorkflowTests(unittest.TestCase):
    def test_declaration_reconciliation_reports_missing_and_difference(self):
        result=reconcile_declaration(
            {"sales_base":"1000","sales_vat":"200","deductible_vat":"100","loaded_vat":"80"},
            {"sales_base":"1000","sales_vat":"199.98","deductible_vat":"100","loaded_vat":""})
        self.assertEqual(result["sales_base"]["status"],"Uyumlu")
        self.assertEqual(result["sales_vat"]["status"],"Fark var")
        self.assertEqual(result["loaded_vat"]["status"],"Kontrol edilmeli")

    def test_archive_case_names_never_overwrite_existing(self):
        with TemporaryDirectory() as tmp:
            manager=ArchiveManager(tmp)
            taxpayer=manager.taxpayer_folder("Örnek Ltd.",1)
            first=manager.case_folder(taxpayer,"2026 İhracat")
            second=manager.case_folder(taxpayer,"2026 İhracat")
            self.assertNotEqual(first,second)
            self.assertTrue(first.exists() and second.exists())

    def test_counterparty_sellers_are_created_once(self):
        db=DummyDB()
        db.conn.execute("CREATE TABLE invoices(id INTEGER PRIMARY KEY,case_id INTEGER,seller_tax_id TEXT,seller_name TEXT)")
        db.conn.executemany("INSERT INTO invoices(case_id,seller_tax_id,seller_name) VALUES(1,?,?)",
                            [("1234567890","A Ltd."),("1234567890","A Ltd."),("9876543210","B Ltd.")])
        db.conn.commit()
        service=CounterpartService(db)
        first=service.create_from_invoice_sellers(1)
        second=service.create_from_invoice_sellers(1)
        self.assertEqual(len(first),2)
        self.assertEqual(len(second),0)

    def test_counterpart_event_updates_status_and_history(self):
        db=DummyDB()
        service=CounterpartService(db)
        cid=service.create(1,"A Ltd.")
        service.add_event(cid,"2026-12-29","Telefon görüşmesi","Görüşüldü","", "Görüşüldü")
        self.assertEqual(db.rows("SELECT status FROM counterparties WHERE id=?",(cid,))[0]["status"],"Görüşüldü")
        self.assertEqual(len(service.history(cid)),1)


if __name__ == "__main__":
    unittest.main()

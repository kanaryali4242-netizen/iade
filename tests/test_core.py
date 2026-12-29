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


if __name__ == "__main__":
    unittest.main()

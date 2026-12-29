import unittest
from datetime import date
from core.invoice_engine import money, invoice_key, find_duplicates
from core.legal_engine import Rule, active_on, evaluate_rule
from core.reconciliation import reconcile_totals

class CoreTests(unittest.TestCase):
    def test_turkish_money(self): self.assertEqual(money("1.234,56"), __import__('decimal').Decimal("1234.56"))
    def test_ettn_duplicate(self):
        rows=[{"ettn":"ABC"},{"ettn":"ABC"}]
        self.assertEqual(len(find_duplicates(rows)),1)
    def test_rule_unverified_never_passes(self):
        r=Rule(1,"x","Genel","x","x","","","2025-01-01","2025-12-31","Bekliyor",{})
        self.assertEqual(evaluate_rule(r,"Genel","2025-01-01","2025-12-31",{}).status,"Kontrol edilmeli")
    def test_full_period_validity(self):
        r=Rule(1,"x","Genel","x","x","","","2025-01-01","2025-12-31","Doğrulandı",{})
        self.assertFalse(active_on(r,"2025-12-01","2026-01-01"))
    def test_reconcile(self):
        result=reconcile_totals([{"vat_amount":"100,00"}],[{"vat_amount":"100,00"}])
        self.assertEqual(result["status"],"Uyumlu")

if __name__=="__main__": unittest.main()

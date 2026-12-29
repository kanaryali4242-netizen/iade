"""Karşıt inceleme kayıtları, firma bazlı tekilleştirme ve faaliyet geçmişi."""
from datetime import datetime

STATUSES = {"Bekliyor", "Arandı/Ulaşılamadı", "Görüşüldü", "Evrak Bekleniyor",
            "Evrak Alındı", "Tamamlandı", "Sonuçlandırılamadı", "Eksik Bilgi",
            "Açıklama Gerekli", "Olumsuz Bulgu", "Kapsam Dışı"}
SCOPE = {"Kapsamda", "Kapsam dışı", "İstisna", "Kontrol edilmeli", "Tamamlandı"}


class CounterpartService:
    def __init__(self, db):
        self.db = db

    def create(self, case_id, company_name, taxpayer_id="", contact_name="", phone="",
               scope_status="Kontrol edilmeli", scope_reason=""):
        if scope_status not in SCOPE:
            raise ValueError("Geçersiz kapsam durumu")
        now = datetime.now().isoformat(timespec="seconds")
        cur = self.db.execute("""INSERT INTO counterparties
            (case_id,company_name,taxpayer_id,contact_name,phone,status,scope_status,scope_reason,created_at,updated_at)
            VALUES(?,?,?,?,?,'Bekliyor',?,?,?,?)""",
            (case_id, company_name, taxpayer_id, contact_name, phone, scope_status, scope_reason, now, now))
        return cur.lastrowid

    def create_from_invoice_sellers(self, case_id):
        """Create one follow-up file per distinct seller; existing company IDs are not duplicated."""
        invoices = self.db.rows("""SELECT DISTINCT seller_tax_id,seller_name FROM invoices
            WHERE case_id=? AND (seller_tax_id<>'' OR seller_name<>'')""", (case_id,))
        existing = self.db.rows("SELECT taxpayer_id,company_name FROM counterparties WHERE case_id=?", (case_id,))
        keys = {(str(r["taxpayer_id"] or ""), str(r["company_name"] or "").casefold()) for r in existing}
        created = []
        for row in invoices:
            taxid, name = str(row["seller_tax_id"] or ""), str(row["seller_name"] or "")
            key = (taxid, name.casefold())
            if key in keys:
                continue
            if not name:
                name = "Ünvanı okunamayan firma"
            created.append(self.create(case_id, name, taxid))
            keys.add(key)
        return created

    def add_event(self, counterpart_id, event_date, event_type, note="", document_path="", new_status=None):
        if new_status and new_status not in STATUSES:
            raise ValueError("Geçersiz takip durumu")
        datetime.strptime(event_date, "%Y-%m-%d")
        now = datetime.now().isoformat(timespec="seconds")
        with self.db.conn:
            self.db.conn.execute("""INSERT INTO counterpart_events
                (counterparty_id,event_date,event_type,note,document_path,created_at)
                VALUES(?,?,?,?,?,?)""", (counterpart_id, event_date, event_type, note, document_path, now))
            if new_status:
                self.db.conn.execute("UPDATE counterparties SET status=?,updated_at=? WHERE id=?",
                                     (new_status, now, counterpart_id))
        self.db.audit("counterparty", counterpart_id, "Faaliyet eklendi", "",
                      f"{event_date} | {event_type} | {new_status or ''}")

    def history(self, counterpart_id):
        return self.db.rows("SELECT * FROM counterpart_events WHERE counterparty_id=? ORDER BY event_date,id",
                            (counterpart_id,))

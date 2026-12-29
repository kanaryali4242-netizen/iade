"""Karşıt inceleme vaka ve faaliyet modeli; hukuki kapsam kararı kural motorundan gelir."""
from datetime import datetime

STATUSES={"Bekliyor","Arandı/Ulaşılamadı","Görüşüldü","Evrak Bekleniyor","Evrak Alındı","Tamamlandı","Sonuçlandırılamadı","Eksik Bilgi","Açıklama Gerekli","Olumsuz Bulgu","Kapsam Dışı"}
SCOPE={"Kapsamda","Kapsam dışı","İstisna","Kontrol edilmeli","Tamamlandı"}

class CounterpartService:
    def __init__(self, db): self.db=db
    def create(self, case_id, company_name, taxpayer_id="", contact_name="", phone="", scope_status="Kontrol edilmeli", scope_reason=""):
        if scope_status not in SCOPE: raise ValueError("Geçersiz kapsam durumu")
        cur=self.db.execute("INSERT INTO counterparties(case_id,company_name,taxpayer_id,contact_name,phone,status,scope_status,scope_reason,created_at,updated_at) VALUES(?,?,?,?,?,'Bekliyor',?,?,?,?)",(case_id,company_name,taxpayer_id,contact_name,phone,scope_status,scope_reason,datetime.now().isoformat(timespec="seconds"),datetime.now().isoformat(timespec="seconds")))
        return cur.lastrowid
    def add_event(self, counterpart_id, event_date, event_type, note="", document_path="", new_status=None):
        if new_status and new_status not in STATUSES: raise ValueError("Geçersiz takip durumu")
        self.db.execute("INSERT INTO counterpart_events(counterparty_id,event_date,event_type,note,document_path,created_at) VALUES(?,?,?,?,?,?)",(counterpart_id,event_date,event_type,note,document_path,datetime.now().isoformat(timespec="seconds")))
        if new_status: self.db.execute("UPDATE counterparties SET status=?,updated_at=? WHERE id=?",(new_status,datetime.now().isoformat(timespec="seconds"),counterpart_id))
        self.db.audit("counterparty",counterpart_id,"Faaliyet eklendi", "", f"{event_date} | {event_type} | {new_status or ''}")
    def history(self, counterpart_id):
        return self.db.rows("SELECT * FROM counterpart_events WHERE counterparty_id=? ORDER BY event_date,id",(counterpart_id,))

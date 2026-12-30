# -*- coding: utf-8 -*-
"""
KDV İADE ASİSTANI
Local-first Windows desktop application.
Legal rules are data-driven: no statutory thresholds are hard-coded.
"""
from __future__ import annotations

import csv
import json
import os
import re
import shutil
import sqlite3
import sys
import threading
import uuid
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
import tkinter as tk

# Shared business-rule services used by the desktop application.
from core.invoice_engine import normalize_invoice, find_duplicates, validate_invoice, money, normalize_date
from core.legal_engine import Rule as LegalRule, evaluate_rule
from core.template_engine import inspect_template, suggest_mapping, populate_template
from core.counterpart_engine import CounterpartService
from core.reconciliation import run_invoice_checks, reconcile_totals
from core.archive_engine import ArchiveManager

try:
    from openpyxl import load_workbook, Workbook
except Exception:
    load_workbook = Workbook = None

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

APP_NAME = "KDV İADE ASİSTANI"
APP_VERSION = "0.9.0"
APP_DIR = Path(os.getenv("LOCALAPPDATA", str(Path.home()))) / "KDV_Iade_Asistani"
DB_PATH = APP_DIR / "kdv_iade.db"
BACKUP_DIR = APP_DIR / "Yedekler"
APP_DIR.mkdir(parents=True, exist_ok=True)
BACKUP_DIR.mkdir(parents=True, exist_ok=True)

COLORS = {
    "navy": "#17263c", "navy2": "#223650", "bg": "#f3f5f8",
    "white": "#ffffff", "text": "#202b3c", "muted": "#697789",
    "line": "#dce2e9", "accent": "#e28a25", "green": "#23845b",
    "red": "#c94c4c", "blue": "#3978b8", "soft": "#eef2f6"
}

def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def clean_text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()

def normalize_tax_id(value):
    return re.sub(r"\D", "", clean_text(value))

class Database:
    def __init__(self, path=DB_PATH):
        self.path = Path(path)
        self.conn = sqlite3.connect(str(self.path))
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.create_schema()

    def create_schema(self):
        self.conn.executescript("""
        CREATE TABLE IF NOT EXISTS taxpayers(
          id INTEGER PRIMARY KEY, folder_no INTEGER UNIQUE, name TEXT NOT NULL,
          tax_id TEXT NOT NULL, tax_office TEXT DEFAULT '', address TEXT DEFAULT '',
          phone TEXT DEFAULT '', email TEXT DEFAULT '', notes TEXT DEFAULT '',
          created_at TEXT NOT NULL, archived INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS refund_cases(
          id INTEGER PRIMARY KEY, taxpayer_id INTEGER NOT NULL REFERENCES taxpayers(id),
          title TEXT NOT NULL, refund_type TEXT NOT NULL, period_start TEXT NOT NULL,
          period_end TEXT NOT NULL, status TEXT DEFAULT 'Hazırlanıyor',
          archive_path TEXT DEFAULT '', notes TEXT DEFAULT '', created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS invoices(
          id INTEGER PRIMARY KEY, case_id INTEGER NOT NULL REFERENCES refund_cases(id),
          source_file TEXT DEFAULT '', source_type TEXT DEFAULT 'Manuel',
          ettn TEXT DEFAULT '', invoice_no TEXT DEFAULT '', invoice_date TEXT DEFAULT '',
          seller_name TEXT DEFAULT '', seller_tax_id TEXT DEFAULT '',
          buyer_name TEXT DEFAULT '', buyer_tax_id TEXT DEFAULT '',
          description TEXT DEFAULT '', quantity TEXT DEFAULT '', unit TEXT DEFAULT '',
          taxable_amount REAL DEFAULT 0, vat_rate REAL DEFAULT 0,
          vat_amount REAL DEFAULT 0, payable_total REAL DEFAULT 0,
          raw_data TEXT DEFAULT '', created_at TEXT NOT NULL);
        CREATE UNIQUE INDEX IF NOT EXISTS ux_invoice_ettn ON invoices(case_id,ettn) WHERE ettn<>'';
        CREATE UNIQUE INDEX IF NOT EXISTS ux_invoice_identity ON invoices(case_id,invoice_no,seller_tax_id,invoice_date) WHERE invoice_no<>'';
        CREATE TABLE IF NOT EXISTS list_rows(
          id INTEGER PRIMARY KEY, case_id INTEGER NOT NULL REFERENCES refund_cases(id),
          list_type TEXT NOT NULL, row_data TEXT NOT NULL, internal_note TEXT DEFAULT '',
          source_invoice_id INTEGER REFERENCES invoices(id), review_required INTEGER DEFAULT 0,
          created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS templates(
          id INTEGER PRIMARY KEY, name TEXT NOT NULL, list_type TEXT NOT NULL,
          file_path TEXT NOT NULL, sheet_name TEXT DEFAULT '', headers_json TEXT DEFAULT '[]',
          mapping_json TEXT DEFAULT '{}', created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS counterparties(
          id INTEGER PRIMARY KEY, case_id INTEGER NOT NULL REFERENCES refund_cases(id),
          taxpayer_id TEXT DEFAULT '', company_name TEXT NOT NULL, contact_name TEXT DEFAULT '',
          phone TEXT DEFAULT '', email TEXT DEFAULT '', status TEXT DEFAULT 'Bekliyor',
          scope_status TEXT DEFAULT 'Kontrol edilmeli', scope_reason TEXT DEFAULT '',
          finding TEXT DEFAULT '', created_at TEXT NOT NULL, updated_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS counterpart_events(
          id INTEGER PRIMARY KEY, counterparty_id INTEGER NOT NULL REFERENCES counterparties(id),
          event_date TEXT NOT NULL, event_type TEXT NOT NULL, note TEXT DEFAULT '',
          document_path TEXT DEFAULT '', created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS legal_rules(
          id INTEGER PRIMARY KEY, title TEXT NOT NULL, refund_type TEXT DEFAULT 'Genel',
          rule_category TEXT NOT NULL, rule_text TEXT NOT NULL, source_name TEXT DEFAULT '',
          source_url TEXT DEFAULT '', valid_from TEXT DEFAULT '', valid_to TEXT DEFAULT '',
          verification_status TEXT DEFAULT 'Doğrulama bekliyor',
          verified_by TEXT DEFAULT '', verified_at TEXT DEFAULT '', notes TEXT DEFAULT '',
          created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS audit_log(
          id INTEGER PRIMARY KEY, entity_type TEXT NOT NULL, entity_id INTEGER,
          action TEXT NOT NULL, old_value TEXT DEFAULT '', new_value TEXT DEFAULT '',
          created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS app_settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS declaration_data(
          case_id INTEGER PRIMARY KEY REFERENCES refund_cases(id),
          totals_json TEXT NOT NULL DEFAULT '{}', notes TEXT DEFAULT '', updated_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS list_requirements(
          id INTEGER PRIMARY KEY, refund_type TEXT NOT NULL, list_type TEXT NOT NULL,
          source_name TEXT NOT NULL, source_url TEXT NOT NULL, valid_from TEXT NOT NULL,
          valid_to TEXT DEFAULT '', verification_status TEXT NOT NULL DEFAULT 'Kontrol edilmeli',
          created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS refund_definitions(id INTEGER PRIMARY KEY,name TEXT NOT NULL UNIQUE,created_at TEXT NOT NULL,updated_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS refund_definition_codes(id INTEGER PRIMARY KEY,definition_id INTEGER NOT NULL REFERENCES refund_definitions(id) ON DELETE CASCADE,declaration_section TEXT NOT NULL,code TEXT NOT NULL,description TEXT NOT NULL,UNIQUE(definition_id,declaration_section,code));
        CREATE TABLE IF NOT EXISTS refund_definition_lists(id INTEGER PRIMARY KEY,definition_id INTEGER NOT NULL REFERENCES refund_definitions(id) ON DELETE CASCADE,list_name TEXT NOT NULL,required INTEGER NOT NULL DEFAULT 1,UNIQUE(definition_id,list_name));
        CREATE TABLE IF NOT EXISTS case_transactions(id INTEGER PRIMARY KEY,case_id INTEGER NOT NULL REFERENCES refund_cases(id) ON DELETE CASCADE,definition_id INTEGER REFERENCES refund_definitions(id),declaration_section TEXT NOT NULL,code TEXT NOT NULL,description TEXT NOT NULL,refund_method TEXT DEFAULT '',created_at TEXT NOT NULL,UNIQUE(case_id,declaration_section,code));
        CREATE TABLE IF NOT EXISTS case_transaction_lists(id INTEGER PRIMARY KEY,transaction_id INTEGER NOT NULL REFERENCES case_transactions(id) ON DELETE CASCADE,list_name TEXT NOT NULL,required INTEGER NOT NULL DEFAULT 1,UNIQUE(transaction_id,list_name));
        """)
        # Backward-compatible schema migration for databases created by earlier versions.
        columns={r["name"] for r in self.conn.execute("PRAGMA table_info(legal_rules)").fetchall()}
        if "conditions_json" not in columns:
            self.conn.execute("ALTER TABLE legal_rules ADD COLUMN conditions_json TEXT NOT NULL DEFAULT '{}'")
        if self.conn.execute("SELECT COUNT(*) FROM refund_definitions").fetchone()[0] == 0:
            for nm in ("İhraç Kayıtlı Teslim","İmalatçıların Mal İhracatları"):
                self.conn.execute("INSERT OR IGNORE INTO refund_definitions(name,created_at,updated_at) VALUES(?,?,?)",(nm,now_text(),now_text()))
            for nm,sec,code,desc in [
                ("İhraç Kayıtlı Teslim","İhraç Kaydıyla Teslimlere İlişkin Bildirim","701","İhraç kayıtlı teslim"),
                ("İmalatçıların Mal İhracatları","Tam İstisna","338","İmalatçıların Mal İhracatları")]:
                did=self.conn.execute("SELECT id FROM refund_definitions WHERE name=?",(nm,)).fetchone()[0]
                self.conn.execute("INSERT OR IGNORE INTO refund_definition_codes(definition_id,declaration_section,code,description) VALUES(?,?,?,?)",(did,sec,code,desc))
            for nm,ln in [
                ("İhraç Kayıtlı Teslim","İndirilecek KDV Listesi"),
                ("İhraç Kayıtlı Teslim","İhraç Kayıtlı Satış Fatura Listesi"),
                ("İmalatçıların Mal İhracatları","İndirilecek KDV Listesi"),
                ("İmalatçıların Mal İhracatları","301 ve 338 Beyanname Kodundan İşlem Türüne Yönelik Satış Faturaları Listesi")]:
                did=self.conn.execute("SELECT id FROM refund_definitions WHERE name=?",(nm,)).fetchone()[0]
                self.conn.execute("INSERT OR IGNORE INTO refund_definition_lists(definition_id,list_name,required) VALUES(?,?,1)",(did,ln))
    
        self.conn.commit()

    def execute(self, sql, params=()):
        cur = self.conn.execute(sql, params)
        self.conn.commit()
        return cur

    def rows(self, sql, params=()):
        return self.conn.execute(sql, params).fetchall()

    def audit(self, entity, entity_id, action, old="", new=""):
        self.execute("INSERT INTO audit_log(entity_type,entity_id,action,old_value,new_value,created_at) VALUES(?,?,?,?,?,?)",
                     (entity, entity_id, action, str(old), str(new), now_text()))

    def close(self):
        self.conn.close()

class InvoiceImporter:
    """Extracts source data conservatively; uncertain mappings remain reviewable."""
    @staticmethod
    def from_xml(path):
        root=ET.parse(path).getroot()
        def local(el):return el.tag.split("}")[-1]
        def first(parent,name):
            return next((x for x in parent.iter() if local(x)==name and clean_text(x.text)),"")
        def val(parent,name,default=""):
            node=first(parent,name);return clean_text(node.text) if node is not None else default
        def amount(parent,name):
            raw=val(parent,name,"0")
            try:return float(raw.replace(",","."))
            except ValueError:return 0.0
        supplier=first(root,"AccountingSupplierParty")
        customer=first(root,"AccountingCustomerParty")
        supplier=supplier if supplier is not None else root
        customer=customer if customer is not None else root
        supplier_party=first(supplier,"Party") or supplier
        customer_party=first(customer,"Party") or customer
        supplier_tax=first(supplier_party,"PartyIdentification")
        customer_tax=first(customer_party,"PartyIdentification")
        supplier_tax_id=val(supplier_tax,"ID") if supplier_tax is not None else ""
        customer_tax_id=val(customer_tax,"ID") if customer_tax is not None else ""
        supplier_name=val(first(supplier_party,"PartyName"),"Name") if first(supplier_party,"PartyName") is not None else val(first(supplier_party,"PartyLegalEntity"),"RegistrationName")
        customer_name=val(first(customer_party,"PartyName"),"Name") if first(customer_party,"PartyName") is not None else val(first(customer_party,"PartyLegalEntity"),"RegistrationName")
        monetary=first(root,"LegalMonetaryTotal") or root
        tax_exclusive=amount(monetary,"TaxExclusiveAmount")
        vat_total=amount(monetary,"TaxInclusiveAmount")-amount(monetary,"TaxExclusiveAmount")
        payable=amount(monetary,"PayableAmount")
        if vat_total<=0:vat_total=amount(root,"TaxAmount")
        lines=[]
        for line in (x for x in root.iter() if local(x)=="InvoiceLine"):
            desc=val(first(line,"Item"),"Name") if first(line,"Item") is not None else ""
            if desc:lines.append(desc)
        rate_nodes=[x for x in root.iter() if local(x)=="Percent" and clean_text(x.text)]
        rates=[]
        for node in rate_nodes:
            try:rates.append(float(node.text))
            except ValueError:pass
        return {"source_file":str(path),"source_type":"XML","ettn":val(root,"UUID"),
            "invoice_no":val(root,"ID"),"invoice_date":val(root,"IssueDate"),
            "seller_name":supplier_name,"seller_tax_id":supplier_tax_id,
            "buyer_name":customer_name,"buyer_tax_id":customer_tax_id,
            "description":"; ".join(lines),"taxable_amount":tax_exclusive,
            "vat_rate":rates[0] if rates else 0,"vat_amount":vat_total,"payable_total":payable,
            "raw_data":ET.tostring(root,encoding="unicode")[:500000]}

    @staticmethod
    def from_pdf(path):
        """Read selectable PDF text only. Image-only PDFs are deliberately not OCRed."""
        if PdfReader is None:raise RuntimeError("PDF okumak için pypdf paketi kurulu değil.")
        reader=PdfReader(str(path))
        page_text=[]
        for page in reader.pages:
            try:page_text.append(page.extract_text(extraction_mode="layout") or "")
            except TypeError:page_text.append(page.extract_text() or "")
        text="\n".join(page_text)
        if len(re.sub(r"\s+","",text))<30:
            raise RuntimeError("Bu PDF içinde seçilebilir/kopyalanabilir metin bulunamadı. Taranmış veya resim olarak kaydedilmiş PDF olduğu için aktarılmadı. OCR kullanılmıyor.")
        def clean_line(value):return clean_text(value).strip(" :：|")
        def first(pattern,flags=re.I|re.M):
            m=re.search(pattern,text,flags)
            return clean_line(m.group(1)) if m else ""
        def parse_amount(raw):
            if not raw:return 0.0
            try:return float(money(raw))
            except Exception:return 0.0
        def labeled_amount(pattern):return parse_amount(first(pattern))
        def find_tax_id(label_pattern):return first(label_pattern+r"\s*[:：]?\s*(\d{10,11})")
        def table_description_lines():
            lines=[re.sub(r"\s{2,}"," | ",x.strip()) for x in text.splitlines() if x.strip()]
            out=[];in_table=False
            header_words=("mal hizmet","mal/hizmet","açıklama","ürün/hizmet","ürün hizmet")
            stop_words=("mal hizmet toplam","hesaplanan kdv","vergiler dahil","ödenecek tutar","genel toplam","kdv matrahı")
            for line in lines:
                low=line.casefold()
                if any(w in low for w in header_words) and any(w in low for w in ("kdv","miktar","birim fiyat","tutar","matrah")):
                    in_table=True;continue
                if in_table and any(w in low for w in stop_words):break
                if in_table:
                    nums=re.findall(r"(?<![A-Za-z])(?:\d{1,3}(?:[. ]\d{3})*|\d+)(?:,\d{2,4})?(?!\w)",line)
                    desc=re.sub(r"\s*\|\s*"," ",line)
                    for n in nums:desc=desc.replace(n," ",1)
                    desc=clean_line(desc)
                    if desc and re.search(r"[A-Za-zÇĞİÖŞÜçğıöşü]",desc):out.append(desc)
            return "; ".join(dict.fromkeys(out))
        invoice_no=first(r"(?:Fatura\s*(?:No|Numarası)|Belge\s*(?:No|Numarası)|Invoice\s*No)\s*[:：]?\s*([A-Z0-9][A-Z0-9./_-]+)")
        invoice_date=first(r"(?:Fatura\s*Tarihi|Düzenlenme\s*Tarihi|Belge\s*Tarihi|Issue\s*Date)\s*[:：]?\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4})")
        seller_tax_id=find_tax_id(r"(?:VKN|TCKN|Vergi\s*Kimlik\s*(?:No|Numarası)|Vergi\s*No)")
        buyer_tax_id=find_tax_id(r"(?:Alıcı\s*(?:VKN|TCKN)|Müşteri\s*(?:VKN|TCKN))")
        seller_name=first(r"(?:Satıcı\s*(?:Unvanı|Ünvanı)?|Firma\s*(?:Unvanı|Ünvanı)|Düzenleyen)\s*[:：]?\s*([^\n]+)")
        buyer_name=first(r"(?:Alıcı\s*(?:Unvanı|Ünvanı)?|Müşteri\s*(?:Unvanı|Ünvanı)?|Sayın)\s*[:：]?\s*([^\n]+)")
        description=table_description_lines() or first(r"(?:Mal\s*/?\s*Hizmet\s*(?:Açıklaması|Adı)?|Açıklama)\s*[:：]?\s*([^\n]+)")
        base=labeled_amount(r"(?:Mal\s*/?\s*Hizmet\s*Toplam\s*Tutarı|KDV\s*Matrahı|Vergiye\s*Tabi\s*Tutar|Matrah)\s*[:：]?\s*([\d. ]+,\d{2}|\d+(?:[.,]\d{2})?)")
        vat=labeled_amount(r"(?:Hesaplanan\s*KDV|KDV\s*Toplamı|Toplam\s*KDV)\s*[:：]?\s*([\d. ]+,\d{2}|\d+(?:[.,]\d{2})?)")
        payable=labeled_amount(r"(?:Ödenecek\s*Tutar|Vergiler\s*Dahil\s*Toplam|Genel\s*Toplam|Ödenecek\s*Toplam)\s*[:：]?\s*([\d. ]+,\d{2}|\d+(?:[.,]\d{2})?)")
        rates=[]
        for raw in re.findall(r"(\d{1,2}(?:[.,]\d+)?)\s*%",text):
            try:
                value=float(raw.replace(",", "."))
                if 0<=value<=100 and value not in rates:rates.append(value)
            except ValueError:pass
        return {"source_file":str(path),"source_type":"PDF",
            "ettn":first(r"(?:ETTN|UUID)\s*[:：]?\s*([A-F0-9-]{20,})"),
            "invoice_no":invoice_no,"invoice_date":invoice_date,
            "seller_name":seller_name,"seller_tax_id":seller_tax_id,
            "buyer_name":buyer_name,"buyer_tax_id":buyer_tax_id,
            "description":description,"taxable_amount":base,
            "vat_rate":rates[0] if len(rates)==1 else 0,
            "vat_amount":vat,"payable_total":payable,"raw_data":text[:500000]}
class KdvApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.db = Database()
        self.title(f"{APP_NAME}  |  {APP_VERSION}")
        self.geometry("1450x900")
        self.minsize(1120, 700)
        self.configure(bg=COLORS["bg"])
        self.current_case_id = None
        self.current_list_type = None
        self.dirty = False
        self.active_view = None
        self._style()
        self._build_shell()
        self.show_dashboard()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def _style(self):
        style = ttk.Style(self)
        try: style.theme_use("clam")
        except Exception: pass
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff",
                        foreground=COLORS["text"], rowheight=34, borderwidth=1, relief="solid",
                        font=("Segoe UI", 9))
        style.configure("Treeview.Heading", background="#edf2f7", foreground="#263548",
                        font=("Segoe UI", 9, "bold"), padding=(9, 10), relief="solid")
        style.map("Treeview", background=[("selected", "#dcecff")],
                  foreground=[("selected", "#17263c")])
        style.configure("TButton", font=("Segoe UI", 9), padding=(12, 8),
                        background="#ffffff", foreground="#253247", borderwidth=1)
        style.map("TButton", background=[("active", "#edf5fc")])
        style.configure("Accent.TButton", background="#1769aa", foreground="white",
                        font=("Segoe UI", 9, "bold"), padding=(13, 9))
        style.map("Accent.TButton", background=[("active", "#0f568f")])
        style.configure("TEntry", padding=7)
        style.configure("TCombobox", padding=6)

    def _build_shell(self):
        self.configure(bg="#f4f6f9")
        self.header = tk.Frame(self, bg="#ffffff", height=86,
                               highlightbackground="#dce2e9", highlightthickness=1)
        self.header.pack(fill="x")
        self.header.pack_propagate(False)
        brand = tk.Frame(self.header, bg="#ffffff")
        brand.pack(side="left", padx=22, pady=12)
        # Vector brand mark: calculator + quill, drawn natively (no external image asset).
        logo = tk.Canvas(brand, width=58, height=58, bg="#ffffff", highlightthickness=0)
        logo.pack(side="left", padx=(0, 12))
        logo.create_rectangle(5, 5, 43, 53, outline="#1769aa", width=2, fill="#f7fbff")
        logo.create_rectangle(11, 11, 37, 21, outline="#1769aa", width=1, fill="#e8f2fb")
        for yy in (28, 38, 47):
            for xx in (13, 23, 33):
                logo.create_rectangle(xx-2, yy-2, xx+2, yy+2, fill="#3978b8", outline="")
        # Quill pen crossing the calculator: dark blue shaft, teal feather and nib.
        logo.create_polygon(27, 39, 43, 7, 51, 3, 47, 18, 31, 43,
                            fill="#238b8b", outline="#1769aa", width=1)
        logo.create_line(29, 40, 47, 8, fill="#ffffff", width=1)
        logo.create_polygon(27, 39, 31, 43, 25, 49, fill="#1769aa", outline="#123b5b")
        logo.create_line(43, 7, 48, 13, fill="#ffffff", width=1)
        brand_text = tk.Frame(brand, bg="#ffffff")
        brand_text.pack(side="left")
        tk.Label(brand_text, text="KDV İADE ASİSTANI", bg="#ffffff", fg="#17263c",
                 font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(brand_text, text="Muhasebenin Güvenilir Yardımcısı", bg="#ffffff",
                 fg="#718096", font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 0))
        context = tk.Frame(self.header, bg="#ffffff")
        context.pack(side="right", padx=20, pady=14)
        latest = self.db.rows("""SELECT c.title,t.name,c.period_start,c.period_end
            FROM refund_cases c JOIN taxpayers t ON t.id=c.taxpayer_id
            ORDER BY c.id DESC LIMIT 1""")
        taxpayer = latest[0]["name"] if latest else "Seçilmedi"
        period = (f'{latest[0]["period_start"]} – {latest[0]["period_end"]}' if latest else "Henüz dosya yok")
        for caption, value in [("SEÇİLİ MÜKELLEF", taxpayer), ("İADE DÖNEMİ", period),
                               ("SON İŞLEM", datetime.now().strftime("%d.%m.%Y %H:%M"))]:
            cell = tk.Frame(context, bg="#ffffff")
            cell.pack(side="left", padx=17)
            tk.Label(cell, text=caption, bg="#ffffff", fg="#8491a2",
                     font=("Segoe UI", 8, "bold")).pack(anchor="w")
            tk.Label(cell, text=value, bg="#ffffff", fg="#253247",
                     font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(4, 0))
            tk.Frame(context, bg="#e2e7ed", width=1, height=42).pack(side="left", padx=2)
        self.body = tk.Frame(self, bg="#f4f6f9")
        self.body.pack(fill="both", expand=True)
        self.sidebar = tk.Frame(self.body, bg="#ffffff", width=68,
                                highlightbackground="#dce2e9", highlightthickness=1)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        self.workspace = tk.Frame(self.body, bg="#f4f6f9")
        self.workspace.pack(side="left", fill="both", expand=True)
        self._sidebar_expanded = False
        self._sidebar_pinned = False
        self._sidebar_collapse_job = None
        self._sidebar_width_collapsed = 68
        self._sidebar_width_expanded = 236
        self._sidebar_bg_widgets = []
        nav = [
            ("⌂", "Ana Menü", self.show_dashboard),
            ("♙", "Mükellef Yönetimi", self.show_taxpayers),
            ("▣", "İade Dosyaları", self.show_cases),
            ("⇧", "Fatura Aktarma Merkezi", self.show_import),
            ("▤", "İade Listeleri", self.show_lists),
            ("▧", "Excel Şablon Deposu", self.show_template_depot),
            ("⚙", "İade Tanımlamaları", self.show_refund_definitions),
            ("◎", "Karşıt İnceleme Takip", self.show_counterparties),
            ("§", "Mevzuat ve Kural Kütüphanesi", self.show_rules),
            ("✓", "Kontrol Merkezi", self.show_controls),
            ("▥", "Raporlama / Dışa Aktarım", self.show_reports),
            ("▣", "Yedekleme / Geri Yükleme", self.show_backup),
        ]
        self.nav_buttons = []
        first_row=tk.Frame(self.sidebar,bg="#ffffff")
        first_row.pack(fill="x",padx=5,pady=(8,5))
        self.home_button=tk.Button(first_row,text="⌂  Ana Menü",command=self.show_dashboard,
            anchor="w",bg="#ffffff",fg="#344256",activebackground="#eaf3fb",
            relief="flat",padx=10,pady=12,font=("Segoe UI",9,"bold"),cursor="hand2")
        self.home_button.pack(side="left",fill="x",expand=True)
        self.menu_toggle=tk.Button(first_row,text="☰",command=self.toggle_sidebar,
            bg="#ffffff",fg="#344256",activebackground="#eaf3fb",relief="flat",
            padx=10,pady=10,font=("Segoe UI",13,"bold"),cursor="hand2")
        self.menu_toggle.pack(side="right")
        self.nav_buttons.append(self.home_button)
        for icon,label,command in nav[1:]:
            b=tk.Button(self.sidebar,text=f"{icon}   {label}",command=command,anchor="w",
                bg="#ffffff",fg="#344256",activebackground="#eaf3fb",
                activeforeground="#155f9b",relief="flat",padx=16,pady=12,
                font=("Segoe UI",9),cursor="hand2")
            b.pack(fill="x",padx=7,pady=2)
            self.nav_buttons.append(b)
        self.sidebar_divider=tk.Frame(self.sidebar,bg="#e6ebf1",height=1)
        self.sidebar_divider.pack(fill="x",padx=12,pady=12)
        self.sidebar_status_title=tk.Label(self.sidebar,text="●  SİSTEM DURUMU",bg="#ffffff",
            fg="#23845b",font=("Segoe UI",8,"bold"))
        self.sidebar_status_title.pack(anchor="w",padx=18,pady=(4,2))
        self.sidebar_status_text=tk.Label(self.sidebar,text="Yerel veritabanı bağlı",bg="#ffffff",
            fg="#718096",font=("Segoe UI",8))
        self.sidebar_status_text.pack(anchor="w",padx=18)
        for widget in [self.sidebar,self.home_button,self.menu_toggle,*self.nav_buttons[1:]]:
            widget.bind("<Enter>",self._sidebar_pointer_enter,add="+")
            widget.bind("<Leave>",self._sidebar_pointer_leave,add="+")
        self._apply_sidebar_state()
        self.status = tk.Label(self, text=f"●  Veritabanı bağlı   |   Sürüm {APP_VERSION}   |   Yerel çalışma alanı: {APP_DIR}",
                               anchor="w", bg="#e9eef4", fg="#64748b", padx=14, pady=7,
                               font=("Segoe UI", 8))
        self.status.pack(fill="x", side="bottom")

    def _apply_sidebar_state(self):
        # Initialize the sidebar in its collapsed state before the first page is shown.
        self._set_sidebar_expanded(False)

    def _sidebar_pointer_enter(self,event=None):
        if self._sidebar_collapse_job:
            try:self.after_cancel(self._sidebar_collapse_job)
            except Exception:pass
            self._sidebar_collapse_job=None
        if not self._sidebar_pinned:self._set_sidebar_expanded(True)

    def _sidebar_pointer_leave(self,event=None):
        if self._sidebar_pinned:return
        if self._sidebar_collapse_job:
            try:self.after_cancel(self._sidebar_collapse_job)
            except Exception:pass
        self._sidebar_collapse_job=self.after(180,self._collapse_sidebar_if_outside)

    def _collapse_sidebar_if_outside(self):
        self._sidebar_collapse_job=None
        if self._sidebar_pinned:return
        try:
            widget=self.winfo_containing(self.winfo_pointerx(),self.winfo_pointery())
            while widget is not None:
                if widget is self.sidebar:
                    return
                widget=widget.master
        except Exception:pass
        self._set_sidebar_expanded(False)

    def _set_sidebar_expanded(self,expanded):
        self._sidebar_expanded=bool(expanded)
        self.sidebar.configure(width=self._sidebar_width_expanded if expanded else self._sidebar_width_collapsed)
        for index,button in enumerate(self.nav_buttons):
            if index==0:
                button.configure(text="⌂  Ana Menü" if expanded else "⌂")
                button.configure(anchor="w" if expanded else "center",padx=10 if expanded else 0)
            else:
                icon,label,_=([("♙","Mükellef Yönetimi",None),("▣","İade Dosyaları",None),
                    ("⇧","Fatura Aktarma Merkezi",None),("▤","İade Listeleri",None),
                    ("▧","Excel Şablon Deposu",None),("⚙","İade Tanımlamaları",None),
                    ("◎","Karşıt İnceleme Takip",None),("§","Mevzuat ve Kural Kütüphanesi",None),
                    ("✓","Kontrol Merkezi",None),("▥","Raporlama / Dışa Aktarım",None),
                    ("▣","Yedekleme / Geri Yükleme",None)])[index-1]
                button.configure(text=f"{icon}   {label}" if expanded else icon,
                                 anchor="w" if expanded else "center",padx=16 if expanded else 0)
        self.menu_toggle.configure(text="☰")
        if expanded:
            self.sidebar_divider.pack_configure(padx=12)
            self.sidebar_status_title.configure(text="●  SİSTEM DURUMU")
            self.sidebar_status_text.configure(text="Yerel veritabanı bağlı")
            self.sidebar_status_title.pack_configure(anchor="w",padx=18)
            self.sidebar_status_text.pack_configure(anchor="w",padx=18)
        else:
            self.sidebar_divider.pack_configure(padx=8)
            self.sidebar_status_title.configure(text="●")
            self.sidebar_status_text.configure(text="")
            self.sidebar_status_title.pack_configure(anchor="center",padx=0)
            self.sidebar_status_text.pack_configure(anchor="center",padx=0)

    def toggle_sidebar(self):
        self._sidebar_pinned=not self._sidebar_pinned
        if self._sidebar_pinned:
            self._set_sidebar_expanded(True)
        else:
            try:
                widget=self.winfo_containing(self.winfo_pointerx(),self.winfo_pointery())
                inside=False
                while widget is not None:
                    if widget is self.sidebar:inside=True;break
                    widget=widget.master
            except Exception:inside=False
            self._set_sidebar_expanded(inside)
        return "break"

    def clear_workspace(self):
        if self.dirty:
            choice = messagebox.askyesnocancel("Kaydedilmemiş değişiklikler",
                "Değişiklikler kaydedilsin mi?\n\nEvet: Kaydet\nHayır: Kaydetmeden kapat\nİptal: İşleme dön")
            if choice is None: return False
            if choice and not self.save_current_grid(): return False
            self.dirty = False
        for child in self.workspace.winfo_children(): child.destroy()
        self.grid = None
        self.active_view = None
        return True

    def page(self, title, subtitle=""):
        if not self.clear_workspace(): return None
        top = tk.Frame(self.workspace, bg=COLORS["bg"])
        top.pack(fill="x", padx=10, pady=(10, 6))
        tk.Label(top, text=title, bg=COLORS["bg"], fg=COLORS["text"],
                 font=("Segoe UI", 19, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(top, text=subtitle, bg=COLORS["bg"], fg=COLORS["muted"],
                     font=("Segoe UI", 9)).pack(anchor="w", pady=(5, 0))
        content = tk.Frame(self.workspace, bg=COLORS["white"], highlightbackground=COLORS["line"],
                           highlightthickness=1)
        content.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.active_view = title
        return content

    def card(self, parent, title, value, note=""):
        frame = tk.Frame(parent, bg="white", highlightbackground=COLORS["line"], highlightthickness=1)
        tk.Label(frame, text=title.upper(), bg="white", fg=COLORS["muted"],
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=16, pady=(13, 4))
        tk.Label(frame, text=str(value), bg="white", fg=COLORS["text"],
                 font=("Segoe UI", 22, "bold")).pack(anchor="w", padx=16)
        tk.Label(frame, text=note, bg="white", fg=COLORS["muted"],
                 font=("Segoe UI", 8)).pack(anchor="w", padx=16, pady=(2, 13))
        return frame

    def show_dashboard(self):
        c = self.page("Genel Bakış", "İade süreçlerinizin güncel durumunu tek ekrandan takip edin.")
        if c is None: return
        c.configure(bg="#f4f6f9", highlightthickness=0)
        stats = [
            ("TOPLAM İADE DOSYASI", self.db.rows("SELECT COUNT(*) n FROM refund_cases")[0]["n"], "Açılmış çalışma dosyası", "#1769aa"),
            ("TOPLAM FATURA", self.db.rows("SELECT COUNT(*) n FROM invoices")[0]["n"], "Aktarılan / kaydedilen belge", "#23845b"),
            ("KONTROL BEKLEYEN", self.db.rows("SELECT COUNT(*) n FROM invoices WHERE invoice_no='' OR invoice_date='' OR seller_tax_id=''")[0]["n"], "Eksik temel bilgisi bulunan fatura", "#d98216"),
            ("KARŞIT İNCELEME", self.db.rows("SELECT COUNT(*) n FROM counterparties WHERE status<>'Tamamlandı'")[0]["n"], "Açık takip kaydı", "#52657d"),
        ]
        cards = tk.Frame(c, bg="#f4f6f9")
        cards.pack(fill="x", padx=14, pady=(12, 10))
        for title, value, note, accent in stats:
            card = tk.Frame(cards, bg="#ffffff", highlightbackground="#dce2e9", highlightthickness=1)
            card.pack(side="left", fill="both", expand=True, padx=5)
            tk.Frame(card, bg=accent, height=4).pack(fill="x")
            tk.Label(card, text=title, bg="#ffffff", fg="#718096",
                     font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(12, 4))
            tk.Label(card, text=f"{value:,}".replace(",", "."), bg="#ffffff", fg="#1d2b3d",
                     font=("Segoe UI", 23, "bold")).pack(anchor="w", padx=14)
            tk.Label(card, text=note, bg="#ffffff", fg="#8793a2",
                     font=("Segoe UI", 8)).pack(anchor="w", padx=14, pady=(3, 13))
        quick = tk.Frame(c, bg="#ffffff", highlightbackground="#dce2e9", highlightthickness=1)
        quick.pack(fill="x", padx=19, pady=(0, 10))
        tk.Label(quick, text="HIZLI İŞLEMLER", bg="#ffffff", fg="#263548",
                 font=("Segoe UI", 10, "bold")).pack(side="left", padx=14, pady=12)
        for label, cmd in [("＋ Yeni Mükellef", self.add_taxpayer),
                           ("＋ Yeni İade Dosyası", self.add_case),
                           ("⇧ Fatura Aktar", self.show_import),
                           ("✓ Kontrol Merkezi", self.show_controls)]:
            ttk.Button(quick, text=label, command=cmd).pack(side="left", padx=5, pady=8)
        table_panel = tk.Frame(c, bg="#ffffff", highlightbackground="#dce2e9", highlightthickness=1)
        table_panel.pack(fill="both", expand=True, padx=19, pady=(0, 10))
        top = tk.Frame(table_panel, bg="#ffffff")
        top.pack(fill="x", padx=12, pady=(10, 2))
        tk.Label(top, text="Son Fatura Kayıtları", bg="#ffffff", fg="#263548",
                 font=("Segoe UI", 12, "bold")).pack(side="left")
        tk.Label(top, text="En son eklenen 8 kayıt", bg="#ffffff", fg="#8793a2",
                 font=("Segoe UI", 8)).pack(side="right", padx=8)
        searchrow = tk.Frame(table_panel, bg="#ffffff")
        searchrow.pack(fill="x", padx=10, pady=(4, 0))
        search = tk.StringVar()
        ent = ttk.Entry(searchrow, textvariable=search, width=34)
        ent.pack(side="right", padx=4, pady=5)
        tk.Label(searchrow, text="Fatura no, mükellef veya satıcı ara", bg="#ffffff",
                 fg="#718096", font=("Segoe UI", 8)).pack(side="right", padx=5)
        wrap = tk.Frame(table_panel, bg="#ffffff")
        wrap.pack(fill="both", expand=True, padx=4, pady=(0, 6))
        cols=("invoice_no","invoice_date","taxpayer","seller","base","vat","payable","case_title")
        tv=ttk.Treeview(wrap,columns=cols,show="headings",height=8)
        for col,head,width in zip(cols,("Fatura No","Tarih","Mükellef","Satıcı Ünvanı","Matrah (TL)","KDV (TL)","Ödenecek (TL)","İade Dosyası"),(165,100,180,200,120,110,130,180)):
            tv.heading(col,text=head);tv.column(col,width=width,minwidth=85,anchor="w")
        sy=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview)
        sx=ttk.Scrollbar(wrap,orient="horizontal",command=tv.xview)
        tv.configure(yscrollcommand=sy.set,xscrollcommand=sx.set)
        tv.grid(row=0,column=0,sticky="nsew");sy.grid(row=0,column=1,sticky="ns");sx.grid(row=1,column=0,sticky="ew")
        wrap.rowconfigure(0,weight=1);wrap.columnconfigure(0,weight=1)
        rows=self.db.rows("""SELECT i.*,t.name taxpayer,c.title case_title FROM invoices i
            JOIN refund_cases c ON c.id=i.case_id JOIN taxpayers t ON t.id=c.taxpayer_id
            ORDER BY i.id DESC LIMIT 8""")
        def fmt(v):
            try:return f"{float(v or 0):,.2f}".replace(",","X").replace(".",",").replace("X",".")
            except Exception:return "0,00"
        for r in rows:
            tv.insert("","end",values=(r["invoice_no"],r["invoice_date"],r["taxpayer"],r["seller_name"],
                fmt(r["taxable_amount"]),fmt(r["vat_amount"]),fmt(r["payable_total"]),r["case_title"]))
        def filter_rows(*_):
            q=search.get().casefold()
            for item in tv.get_children():
                values=tv.item(item,"values")
                tv.detach(item) if q and not any(q in str(v).casefold() for v in values) else tv.reattach(item,"","end")
        search.trace_add("write",filter_rows)
        bottom=tk.Frame(c,bg="#f4f6f9")
        bottom.pack(fill="x",padx=14,pady=(0,12))
        left=tk.Frame(bottom,bg="#ffffff",highlightbackground="#dce2e9",highlightthickness=1)
        left.pack(side="left",fill="both",expand=True,padx=5)
        tk.Label(left,text="Son İşlemler",bg="#ffffff",fg="#263548",
                 font=("Segoe UI",11,"bold")).pack(anchor="w",padx=12,pady=(10,5))
        activity=self.db.rows("SELECT action,entity_type,created_at FROM audit_log ORDER BY id DESC LIMIT 5")
        if activity:
            for a in activity:
                line=tk.Frame(left,bg="#ffffff");line.pack(fill="x",padx=12,pady=3)
                tk.Label(line,text=a["created_at"],bg="#ffffff",fg="#718096",
                         font=("Segoe UI",8),width=20,anchor="w").pack(side="left")
                tk.Label(line,text=f'{a["entity_type"]} · {a["action"]}',bg="#ffffff",
                         fg="#344256",font=("Segoe UI",9)).pack(side="left")
        else:
            tk.Label(left,text="Henüz kaydedilmiş işlem bulunmuyor.",bg="#ffffff",
                     fg="#8793a2",font=("Segoe UI",9)).pack(anchor="w",padx=12,pady=8)
        right=tk.Frame(bottom,bg="#ffffff",highlightbackground="#dce2e9",highlightthickness=1)
        right.pack(side="left",fill="both",expand=True,padx=5)
        tk.Label(right,text="Çalışma Notları",bg="#ffffff",fg="#263548",
                 font=("Segoe UI",11,"bold")).pack(anchor="w",padx=12,pady=(10,5))
        tk.Label(right,text="•  Fatura aktarımlarından sonra Kontrol Merkezi'ni çalıştırın.\n•  Resmî liste şablonlarını İade Tanımlamaları ve Şablon Kütüphanesi üzerinden yönetin.\n•  Düzenli olarak veritabanı yedeği alın.",
                 bg="#ffffff",fg="#526174",justify="left",font=("Segoe UI",9)).pack(anchor="w",padx=12,pady=(0,10))

    def tree(self, parent, columns, headings, height=16):
        wrap = tk.Frame(parent, bg="white", highlightbackground=COLORS["line"], highlightthickness=1, bd=1, relief="solid")
        wrap.pack(fill="both", expand=True, padx=8, pady=8)
        tv = ttk.Treeview(wrap, columns=columns, show="headings", height=height, selectmode="extended")
        for col, head in zip(columns, headings):
            tv.heading(col, text=head); tv.column(col, width=150, minwidth=80, anchor="w")
        sy = ttk.Scrollbar(wrap, orient="vertical", command=tv.yview)
        sx = ttk.Scrollbar(wrap, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        tv.grid(row=0, column=0, sticky="nsew"); sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1); wrap.columnconfigure(0, weight=1)
        return tv

    def show_taxpayers(self):
        c = self.page("Mükellef Yönetimi", "Mükellef kartları ve arşiv kayıtları.")
        if c is None: return
        bar = tk.Frame(c, bg="white"); bar.pack(fill="x", padx=14, pady=(12, 0))
        ttk.Button(bar, text="＋ Mükellef Ekle", command=self.add_taxpayer).pack(side="left")
        ttk.Button(bar, text="Düzenle", command=lambda: self.edit_taxpayer(tv)).pack(side="left", padx=6)
        ttk.Button(bar, text="Arşivle", command=lambda: self.archive_taxpayer(tv)).pack(side="left")
        tv = self.tree(c, ("id","name","tax_id","tax_office","phone","folder_no"),
                       ("ID","Mükellef Ünvanı","VKN / TCKN","Vergi Dairesi","Telefon","Arşiv No"))
        for r in self.db.rows("SELECT * FROM taxpayers WHERE archived=0 ORDER BY folder_no"):
            tv.insert("", "end", values=(r["id"],r["name"],r["tax_id"],r["tax_office"],r["phone"],r["folder_no"]))

    def taxpayer_dialog(self, record=None):
        win = tk.Toplevel(self); win.title("Mükellef Kartı"); win.geometry("520x500"); win.transient(self); win.grab_set()
        fields = [("Ünvan / Ad Soyad","name"),("VKN / TCKN","tax_id"),("Vergi Dairesi","tax_office"),
                  ("Adres","address"),("Telefon","phone"),("E-posta","email"),("Not","notes")]
        entries = {}
        for label,key in fields:
            tk.Label(win,text=label,anchor="w").pack(fill="x",padx=18,pady=(9,2))
            e=tk.Entry(win); e.pack(fill="x",padx=18)
            if record: e.insert(0,record[key] or "")
            entries[key]=e
        def save():
            data={k:e.get().strip() for k,e in entries.items()}
            if not data["name"] or not data["tax_id"]:
                messagebox.showwarning("Eksik bilgi","Ünvan ve VKN/TCKN zorunludur.",parent=win); return
            taxid=normalize_tax_id(data["tax_id"])
            if len(taxid) not in (10,11):
                if not messagebox.askyesno("Kimlik numarası kontrolü","VKN/TCKN 10 veya 11 haneli görünmüyor. Yine de kaydedilsin mi?",parent=win): return
            if record:
                old=dict(record)
                self.db.execute("""UPDATE taxpayers SET name=?,tax_id=?,tax_office=?,address=?,phone=?,email=?,notes=? WHERE id=?""",
                    (data["name"],taxid,data["tax_office"],data["address"],data["phone"],data["email"],data["notes"],record["id"]))
                self.db.audit("taxpayer",record["id"],"update",old,data)
            else:
                folder=(self.db.rows("SELECT COALESCE(MAX(folder_no),0)+1 n FROM taxpayers")[0]["n"])
                cur=self.db.execute("""INSERT INTO taxpayers(folder_no,name,tax_id,tax_office,address,phone,email,notes,created_at)
                    VALUES(?,?,?,?,?,?,?,?,?)""",(folder,data["name"],taxid,data["tax_office"],data["address"],data["phone"],data["email"],data["notes"],now_text()))
                self.db.audit("taxpayer",cur.lastrowid,"create","",data)
            win.destroy(); self.show_taxpayers()
        ttk.Button(win,text="Kaydet",command=save,style="Accent.TButton").pack(pady=18)

    def add_taxpayer(self): self.taxpayer_dialog()
    def edit_taxpayer(self,tv):
        sel=tv.selection()
        if not sel: return messagebox.showinfo("Seçim","Önce bir mükellef seçin.")
        rid=tv.item(sel[0],"values")[0]
        r=self.db.rows("SELECT * FROM taxpayers WHERE id=?",(rid,))
        if r: self.taxpayer_dialog(r[0])
    def archive_taxpayer(self,tv):
        sel=tv.selection()
        if not sel: return messagebox.showinfo("Seçim","Önce bir mükellef seçin.")
        rid=tv.item(sel[0],"values")[0]
        if messagebox.askyesno("Arşivle","Mükellef silinmeyecek, arşivlenecek. Devam edilsin mi?"):
            self.db.execute("UPDATE taxpayers SET archived=1 WHERE id=?",(rid,)); self.show_taxpayers()

    def show_cases(self):
        c=self.page("İade Dosyaları","Her mükellefin her iade dönemi ayrı bir çalışma dosyasıdır.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=(12,0))
        ttk.Button(bar,text="＋ Yeni İade Dosyası",command=self.add_case).pack(side="left")
        ttk.Button(bar,text="Dosyayı Aç",command=lambda:self.open_case(tv)).pack(side="left",padx=6)
        tv=self.tree(c,("id","taxpayer","title","refund_type","period","status"),
                     ("ID","Mükellef","Dosya","İade Türü","Dönem","Durum"))
        for r in self.db.rows("""SELECT c.*,t.name taxpayer FROM refund_cases c JOIN taxpayers t ON t.id=c.taxpayer_id ORDER BY c.id DESC"""):
            tv.insert("","end",values=(r["id"],r["taxpayer"],r["title"],r["refund_type"],r["period_start"]+" / "+r["period_end"],r["status"]))

    def add_case(self):
        taxpayers=self.db.rows("SELECT id,name FROM taxpayers WHERE archived=0 ORDER BY name")
        if not taxpayers:return messagebox.showinfo("Mükellef gerekli","Önce mükellef kartı oluşturun.")
        win=tk.Toplevel(self);win.title("Yeni İade Dosyası");win.geometry("500x430");win.transient(self);win.grab_set()
        tk.Label(win,text="Mükellef").pack(anchor="w",padx=18,pady=(15,2))
        tvar=tk.StringVar(value=taxpayers[0]["name"]); tmap={r["name"]:r["id"] for r in taxpayers}
        ttk.Combobox(win,textvariable=tvar,values=list(tmap),state="readonly").pack(fill="x",padx=18)
        fields={}
        for label,key,default in [("Dosya adı","title",""),("İade türü","type","İndirimli Oran"),
                                  ("Dönem başlangıcı (YYYY-AA-GG)","start",date.today().replace(day=1).isoformat()),
                                  ("Dönem bitişi (YYYY-AA-GG)","end",date.today().isoformat())]:
            tk.Label(win,text=label).pack(anchor="w",padx=18,pady=(10,2))
            if key=="type":
                defined=[x["name"] for x in self.db.rows("SELECT name FROM refund_definitions ORDER BY name")]
                e=ttk.Combobox(win,values=["Çoklu İşlem"]+defined,state="readonly")
                e.set("Çoklu İşlem")
            else:
                e=tk.Entry(win);e.insert(0,default)
            e.pack(fill="x",padx=18);fields[key]=e
        def save():
            try:
                start=date.fromisoformat(fields["start"].get());end=date.fromisoformat(fields["end"].get())
                if end<start: raise ValueError()
            except Exception:
                return messagebox.showerror("Tarih hatası","Tarihleri YYYY-AA-GG biçiminde girin; bitiş başlangıçtan önce olamaz.",parent=win)
            title=fields["title"].get().strip() or f"{tvar.get()} - {start:%Y%m}"
            folder=self.case_archive_folder(tmap[tvar.get()],title,start,end)
            cur=self.db.execute("""INSERT INTO refund_cases(taxpayer_id,title,refund_type,period_start,period_end,archive_path,created_at)
                VALUES(?,?,?,?,?,?,?)""",(tmap[tvar.get()],title,fields["type"].get(),start.isoformat(),end.isoformat(),str(folder),now_text()))
            self.db.audit("refund_case",cur.lastrowid,"create","",title)
            win.destroy();self.show_cases()
        ttk.Button(win,text="Dosyayı Oluştur",command=save,style="Accent.TButton").pack(pady=18)

    def case_archive_folder(self,taxpayer_id,title,start,end):
        setting=self.db.rows("SELECT value FROM app_settings WHERE key='archive_root'")
        root=Path(setting[0]["value"]) if setting else APP_DIR/"Arsiv"
        taxpayer=self.db.rows("SELECT * FROM taxpayers WHERE id=?",(taxpayer_id,))[0]
        manager=ArchiveManager(root)
        taxpayer_folder=manager.taxpayer_folder(taxpayer["name"],taxpayer["folder_no"])
        case_label=f"{start:%Y%m%d}_{end:%Y%m%d} - {title}"
        folder=manager.case_folder(taxpayer_folder,case_label)
        manager.monthly_folders(folder,start.isoformat(),end.isoformat())
        return folder

    def open_case(self,tv):
        sel=tv.selection()
        if not sel:return messagebox.showinfo("Seçim","Önce bir iade dosyası seçin.")
        self.current_case_id=int(tv.item(sel[0],"values")[0])
        self.show_case_workspace()

    def show_case_workspace(self):
        c=self.page("İade Dosyası Çalışma Alanı",f"Dosya no: {self.current_case_id}")
        if c is None:return
        r=self.db.rows("SELECT c.*,t.name taxpayer FROM refund_cases c JOIN taxpayers t ON t.id=c.taxpayer_id WHERE c.id=?",(self.current_case_id,))[0]
        tk.Label(c,text=f'{r["taxpayer"]}  •  {r["period_start"]} / {r["period_end"]}',bg="white",fg=COLORS["text"],font=("Segoe UI",12,"bold")).pack(anchor="w",padx=12,pady=10)
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=12,pady=8)
        ttk.Button(bar,text="＋ İade İşlem Türü Ekle",command=self.add_case_transaction,style="Accent.TButton").pack(side="left")
        ttk.Button(bar,text="Seçili İşlemin Listeleri",command=lambda:self.open_transaction_lists(tv)).pack(side="left",padx=6)
        tv=self.tree(c,("id","section","code","description","method"),("ID","Beyanname Bölümü","Kod","İşlem Açıklaması","İade Talep Şekli"),height=18)
        for tr in self.db.rows("SELECT * FROM case_transactions WHERE case_id=? ORDER BY id",(self.current_case_id,)):
            tv.insert("","end",values=(tr["id"],tr["declaration_section"],tr["code"],tr["description"],tr["refund_method"]))
        if not tv.get_children():tk.Label(c,text="Bu dosyaya henüz işlem türü eklenmedi. Aynı döneme birden fazla işlem kodu ekleyebilirsin.",bg="white",fg=COLORS["muted"]).pack(anchor="w",padx=14,pady=8)
        foot=tk.Frame(c,bg="white");foot.pack(fill="x",padx=12,pady=8)
        for label,cmd in [("Faturaları Gör",self.show_import),("Karşıt İncelemeler",self.show_counterparties),("Kontroller",self.show_controls)]:ttk.Button(foot,text=label,command=cmd).pack(side="left",padx=4)

    def show_refund_definitions(self):
        c=self.page("İade Tanımlamaları","İade türlerini, beyanname bölümlerini/kodlarını ve bağlı listeleri buradan yönet.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=12,pady=10)
        ttk.Button(bar,text="＋ Yeni Tanım",command=self.edit_refund_definition,style="Accent.TButton").pack(side="left")
        ttk.Button(bar,text="Düzenle",command=lambda:self.edit_refund_definition(tv)).pack(side="left",padx=6)
        tv=self.tree(c,("id","name","codes","lists"),("ID","İade Türü","Beyanname Bölümü / Kod","Liste Sayısı"),height=20)
        for d in self.db.rows("SELECT * FROM refund_definitions ORDER BY name"):
            codes=self.db.rows("SELECT declaration_section,code FROM refund_definition_codes WHERE definition_id=?",(d["id"],))
            n=self.db.rows("SELECT COUNT(*) n FROM refund_definition_lists WHERE definition_id=?",(d["id"],))[0]["n"]
            tv.insert("","end",values=(d["id"],d["name"],", ".join(f'{x["declaration_section"]}: {x["code"]}' for x in codes),n))

    def edit_refund_definition(self,tv=None):
        did=None
        if tv is not None:
            sel=tv.selection()
            if not sel:return messagebox.showinfo("Seçim","Önce bir tanım seçin.")
            did=int(tv.item(sel[0],"values")[0])
        old=self.db.rows("SELECT * FROM refund_definitions WHERE id=?",(did,)) if did else []
        codes=self.db.rows("SELECT * FROM refund_definition_codes WHERE definition_id=?",(did,)) if did else []
        lists=self.db.rows("SELECT * FROM refund_definition_lists WHERE definition_id=?",(did,)) if did else []
        win=tk.Toplevel(self);win.title("İade Tanımı");win.geometry("700x650");win.transient(self);win.grab_set()
        tk.Label(win,text="İade türü adı").pack(anchor="w",padx=16,pady=(12,2))
        name=tk.Entry(win);name.pack(fill="x",padx=16);name.insert(0,old[0]["name"] if old else "")
        tk.Label(win,text="Beyanname bölümü | Kod | Açıklama (her satıra bir kayıt)").pack(anchor="w",padx=16,pady=(10,2))
        ct=tk.Text(win,height=9);ct.pack(fill="both",expand=True,padx=16)
        for x in codes:ct.insert("end",f'{x["declaration_section"]} | {x["code"]} | {x["description"]}\n')
        tk.Label(win,text="Bağlı listeler (her satıra bir liste; isteğe bağlı için [opsiyonel])").pack(anchor="w",padx=16,pady=(10,2))
        lt=tk.Text(win,height=7);lt.pack(fill="both",expand=True,padx=16)
        for x in lists:lt.insert("end",x["list_name"]+(" [opsiyonel]" if not x["required"] else "")+"\n")
        def save():
            nm=name.get().strip()
            if not nm:return messagebox.showwarning("Eksik bilgi","İade türü adı zorunludur.",parent=win)
            parsed=[]
            for line in ct.get("1.0","end").splitlines():
                if not line.strip():continue
                p=[v.strip() for v in line.split("|",2)]
                if len(p)!=3 or not all(p):return messagebox.showerror("Kod biçimi","Bölüm | Kod | Açıklama biçimini kullanın.",parent=win)
                parsed.append(p)
            if not parsed:return messagebox.showwarning("Kod gerekli","En az bir beyanname kodu girin.",parent=win)
            pl=[]
            for line in lt.get("1.0","end").splitlines():
                line=line.strip()
                if line:pl.append((line[:-11].strip(),0) if line.endswith("[opsiyonel]") else (line,1))
            if not pl:return messagebox.showwarning("Liste gerekli","En az bir bağlı liste girin.",parent=win)
            try:
                with self.db.conn:
                    if did:
                        self.db.conn.execute("UPDATE refund_definitions SET name=?,updated_at=? WHERE id=?",(nm,now_text(),did))
                        self.db.conn.execute("DELETE FROM refund_definition_codes WHERE definition_id=?",(did,))
                        self.db.conn.execute("DELETE FROM refund_definition_lists WHERE definition_id=?",(did,))
                    else:did=self.db.conn.execute("INSERT INTO refund_definitions(name,created_at,updated_at) VALUES(?,?,?)",(nm,now_text(),now_text())).lastrowid
                    for sec,code,desc in parsed:self.db.conn.execute("INSERT INTO refund_definition_codes(definition_id,declaration_section,code,description) VALUES(?,?,?,?)",(did,sec,code,desc))
                    for ln,req in pl:self.db.conn.execute("INSERT INTO refund_definition_lists(definition_id,list_name,required) VALUES(?,?,?)",(did,ln,req))
                win.destroy();self.show_refund_definitions()
            except Exception as ex:messagebox.showerror("Kayıt hatası",str(ex),parent=win)
        ttk.Button(win,text="Tanımı Kaydet",command=save,style="Accent.TButton").pack(pady=10)

    def add_case_transaction(self):
        defs=self.db.rows("SELECT id,name FROM refund_definitions ORDER BY name")
        if not defs:return messagebox.showinfo("Tanım yok","Önce İade Tanımlamaları bölümünden tanım ekleyin.")
        win=tk.Toplevel(self);win.title("Dosyaya İade İşlem Türü Ekle");win.geometry("620x470");win.transient(self);win.grab_set()
        dm={x["name"]:x["id"] for x in defs};dv=tk.StringVar(value=list(dm)[0])
        tk.Label(win,text="İade türü").pack(anchor="w",padx=16,pady=(12,2))
        ttk.Combobox(win,textvariable=dv,values=list(dm),state="readonly").pack(fill="x",padx=16)
        cv=ttk.Combobox(win,state="readonly");tk.Label(win,text="Beyanname bölümü ve kod").pack(anchor="w",padx=16,pady=(10,2));cv.pack(fill="x",padx=16)
        mv=tk.StringVar(value="Mahsuben");tk.Label(win,text="İade talep şekli").pack(anchor="w",padx=16,pady=(10,2))
        ttk.Combobox(win,textvariable=mv,values=["Mahsuben","Nakden","Kısmen Mahsuben / Kısmen Nakden","Tecil-Terkin","Belirlenmedi"],state="readonly").pack(fill="x",padx=16)
        lb=tk.Listbox(win,selectmode="multiple",height=9,exportselection=False);tk.Label(win,text="Bu işlem için bağlı listeler").pack(anchor="w",padx=16,pady=(10,2));lb.pack(fill="both",expand=True,padx=16)
        codes=[]
        def refresh(*_):
            did=dm[dv.get()];codes[:]=self.db.rows("SELECT * FROM refund_definition_codes WHERE definition_id=?",(did,))
            cv["values"]=[f'{x["declaration_section"]} | {x["code"]} | {x["description"]}' for x in codes]
            if codes:cv.current(0)
            lb.delete(0,"end")
            for x in self.db.rows("SELECT list_name,required FROM refund_definition_lists WHERE definition_id=?",(did,)):
                lb.insert("end",x["list_name"]+(" [zorunlu]" if x["required"] else " [opsiyonel]"))
                if x["required"]:lb.selection_set("end")
        dv.trace_add("write",refresh);refresh()
        def save():
            ix=cv.current()
            if ix<0 or not lb.curselection():return messagebox.showwarning("Eksik seçim","Kod ve en az bir liste seçin.",parent=win)
            tr=codes[ix];did=dm[dv.get()]
            try:
                with self.db.conn:
                    cur=self.db.conn.execute("INSERT INTO case_transactions(case_id,definition_id,declaration_section,code,description,refund_method,created_at) VALUES(?,?,?,?,?,?,?)",(self.current_case_id,did,tr["declaration_section"],tr["code"],tr["description"],mv.get(),now_text()))
                    avail=self.db.conn.execute("SELECT list_name,required FROM refund_definition_lists WHERE definition_id=?",(did,)).fetchall()
                    for i in lb.curselection():
                        nm=lb.get(i).rsplit(" [",1)[0];req=next((x["required"] for x in avail if x["list_name"]==nm),1)
                        self.db.conn.execute("INSERT INTO case_transaction_lists(transaction_id,list_name,required) VALUES(?,?,?)",(cur.lastrowid,nm,req))
                win.destroy();self.show_case_workspace()
            except sqlite3.IntegrityError:messagebox.showwarning("Tekrar kayıt","Bu kod bu dosyada zaten ekli.",parent=win)
            except Exception as ex:messagebox.showerror("Kayıt hatası",str(ex),parent=win)
        ttk.Button(win,text="Dosyaya Ekle",command=save,style="Accent.TButton").pack(pady=10)

    def open_transaction_lists(self,tv):
        sel=tv.selection()
        if not sel:return messagebox.showinfo("İşlem seçin","Önce işlem türü seçin.")
        v=tv.item(sel[0],"values");tid=int(v[0]);code=str(v[2])
        rows=self.db.rows("SELECT list_name,required FROM case_transaction_lists WHERE transaction_id=?",(tid,))
        if not rows:return messagebox.showinfo("Liste yok","Bu işleme bağlı liste tanımı yok.")
        win=tk.Toplevel(self);win.title(f"{code} Kodlu İşlem Listeleri");win.geometry("600x400")
        lv=ttk.Treeview(win,columns=("name","req"),show="headings",height=12);lv.heading("name",text="Liste");lv.heading("req",text="Zorunluluk");lv.column("name",width=430);lv.pack(fill="both",expand=True,padx=12,pady=12)
        for x in rows:lv.insert("","end",values=(x["list_name"],"Zorunlu" if x["required"] else "İsteğe bağlı"))
        def op():
            chosen=lv.selection()
            if not chosen:return messagebox.showinfo("Liste seçin","Açmak için bir liste seçin.",parent=win)
            nm=lv.item(chosen[0],"values")[0];self.current_transaction_id=tid;self.current_transaction_code=code
            win.destroy();self.open_list(nm,self.current_case_id)
        ttk.Button(win,text="Seçili Listeyi Aç",command=op,style="Accent.TButton").pack(pady=10)

    def case_selector(self,parent):
        cases=self.db.rows("""SELECT c.id,t.name||' | '||c.title label FROM refund_cases c JOIN taxpayers t ON t.id=c.taxpayer_id ORDER BY c.id DESC""")
        if not cases: return None,None
        var=tk.StringVar(value=cases[0]["label"]); mp={r["label"]:r["id"] for r in cases}
        ttk.Combobox(parent,textvariable=var,values=list(mp),state="readonly",width=55).pack(side="left",padx=6)
        return var,mp

    def show_import(self):
        c=self.page("Fatura Aktarma Merkezi","XML ve metin tabanlı PDF dosyalarını klasörden toplu aktarın. Taranmış PDF'ler OCR gerektirir ve otomatik okunmuş sayılmaz.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=14)
        tk.Label(bar,text="İade dosyası:",bg="white").pack(side="left")
        var,mp=self.case_selector(bar)
        if not mp:return tk.Label(c,text="Önce bir iade dosyası oluşturun.",bg="white").pack(pady=30)
        tk.Label(bar,text="Hedef liste:",bg="white").pack(side="left",padx=(12,3))
        target=tk.StringVar(value="İndirilecek KDV")
        configured=[r["list_name"] for r in self.db.rows("SELECT DISTINCT list_name FROM refund_definition_lists ORDER BY list_name")]
        import_targets=list(dict.fromkeys(self.LIST_TYPES+configured))
        ttk.Combobox(bar,textvariable=target,values=import_targets,state="readonly",width=34).pack(side="left")
        ttk.Button(bar,text="Klasör Seç ve Tara",command=lambda:self.import_folder(mp[var.get()],target.get())).pack(side="left",padx=6)
        ttk.Button(bar,text="Tek PDF / XML",command=lambda:self.import_files(mp[var.get()],target.get())).pack(side="left")
        ttk.Button(bar,text="Excel Fatura Listesi Al",command=lambda:self.import_invoice_workbook(mp[var.get()],target.get())).pack(side="left",padx=6)
        ttk.Button(bar,text="Şablonla Liste Oluştur",command=self.create_list_from_imported_invoices).pack(side="left",padx=6)
        ttk.Button(bar,text="PDF / XML → Excel Şablonu",command=self.create_template_list_from_files,style="Accent.TButton").pack(side="left",padx=6)
        self.import_log=tk.Text(c,height=22,wrap="word",font=("Consolas",9),bg="#fbfcfd",relief="flat")
        self.import_log.pack(fill="both",expand=True,padx=14,pady=(0,14))
        self.import_log.insert("end","PDF / XML / Excel belgeleri tek merkezden seçilen listeye aktarılır.\n"
            "Taranmış PDF için OCR bileşenleri gerekir; OCR bulunamazsa belge atlanmaz, hata günlüğüne açıklama yazılır.\n"
            "Aynı ETTN veya aynı fatura kimliği tekrar kaydedilmez.\n")

    def create_list_from_imported_invoices(self):
        """Create a selected Excel list directly from saved invoice/list data."""
        if load_workbook is None:
            return messagebox.showerror("Eksik paket","Excel şablonu oluşturmak için openpyxl kurulu değil.")
        templates=self.db.rows("SELECT * FROM templates ORDER BY list_type,name,id DESC")
        if not templates:
            return messagebox.showinfo("Şablon bulunamadı","Önce İade Listeleri ekranında ilgili listeyi açıp Excel Şablonu Yükle ile resmî formatı tanımlayın.")
        win=tk.Toplevel(self);win.title("Faturalardan Şablonlu Liste Oluştur");win.geometry("760x360")
        win.transient(self);win.grab_set()
        tk.Label(win,text="İade dosyası",bg="white",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=18,pady=(18,4))
        case_var,case_map=self.case_selector(win)
        if not case_map:
            win.destroy()
            return messagebox.showinfo("İade dosyası yok","Önce bir iade dosyası oluşturun.")
        tk.Label(win,text="Kullanılacak liste ve Excel şablonu",bg="white",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=18,pady=(18,4))
        labels={f'{t["list_type"]}  —  {t["name"]}  (ID: {t["id"]})':t for t in templates}
        choice=tk.StringVar(value=next(iter(labels)))
        ttk.Combobox(win,textvariable=choice,values=list(labels),state="readonly").pack(fill="x",padx=18)
        tk.Label(win,text="Seçilen listeye aktarılmış fatura kayıtları, şablondaki kayıtlı alan eşleştirmelerine göre doldurulur.",bg="white",fg=COLORS["muted"],wraplength=700,justify="left").pack(anchor="w",padx=18,pady=12)
        def create():
            template=labels.get(choice.get())
            case_id=case_map.get(case_var.get())
            if not template or not case_id:
                return messagebox.showwarning("Seçim gerekli","İade dosyası ve şablon seçin.",parent=win)
            source_rows=self.db.rows("SELECT row_data FROM list_rows WHERE case_id=? AND list_type=? ORDER BY id",(case_id,template["list_type"]))
            records=[]
            for row in source_rows:
                try: records.append(json.loads(row["row_data"] or "{}"))
                except Exception: pass
            if not records:
                return messagebox.showwarning("Fatura bulunamadı",f'"{template["list_type"]}" listesinde aktarılmış kayıt bulunamadı. Önce faturaları Fatura Aktarma Merkezi üzerinden aynı listeye aktarın.',parent=win)
            source=Path(template["file_path"])
            if not source.exists():
                return messagebox.showerror("Şablon bulunamadı","Kayıtlı şablon dosyası bilgisayarda bulunamadı. Şablon Kütüphanesi üzerinden yeniden yükleyin.",parent=win)
            try:
                cfg=json.loads(template["mapping_json"] or "{}")
                mapping=cfg.get("mapping",cfg)
                if not mapping:
                    return messagebox.showwarning("Alan eşleştirmesi eksik","Bu şablonda alan eşleştirmesi bulunmuyor. Şablon Kütüphanesi üzerinden eşleştirmeyi tamamlayın.",parent=win)
                output=filedialog.asksaveasfilename(parent=win,defaultextension=".xlsx",initialfile=f'{template["list_type"]}.xlsx',filetypes=[("Excel çalışma kitabı","*.xlsx")])
                if not output:return
                populate_template(source,output,template["sheet_name"],mapping,records,start_row=int(cfg.get("header_row",1))+1)
                self.db.audit("template_export",template["id"],"create",f'case_id={case_id}',f'{template["list_type"]} | {len(records)} kayıt | {output}')
                win.destroy()
                messagebox.showinfo("Liste oluşturuldu",f'{len(records)} kayıt seçtiğiniz Excel şablonuna aktarıldı. Liste: {template["list_type"]}. Şablon: {template["name"]}. Şablon biçimi korundu; çıktıyı açıp kontrol edin.')
            except Exception as ex:
                messagebox.showerror("Liste oluşturma hatası",str(ex),parent=win)
        buttons=tk.Frame(win,bg="white");buttons.pack(fill="x",padx=18,pady=18)
        ttk.Button(buttons,text="Listeyi Oluştur",command=create,style="Accent.TButton").pack(side="left")
        ttk.Button(buttons,text="Vazgeç",command=win.destroy).pack(side="right")
    def create_template_list_from_files(self):
        """Import selected PDF/XML invoices and immediately create the chosen Excel template."""
        if load_workbook is None:
            return messagebox.showerror("Eksik paket","Excel şablonu için openpyxl kurulu değil.")
        templates=self.db.rows("SELECT * FROM templates ORDER BY list_type,name,id DESC")
        if not templates:
            return messagebox.showinfo("Şablon bulunamadı","Önce hedef liste için Excel şablonunu yükleyin. Sütun eşleştirmesi istenmez.")
        win=tk.Toplevel(self);win.title("PDF / XML Faturalarından Şablonlu Liste");win.geometry("760x390")
        win.transient(self);win.grab_set()
        tk.Label(win,text="İade dosyası",bg="white",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=18,pady=(18,4))
        case_var,case_map=self.case_selector(win)
        if not case_map:
            win.destroy()
            return messagebox.showinfo("İade dosyası yok","Önce bir iade dosyası oluşturun.")
        tk.Label(win,text="Hedef liste / Excel şablonu",bg="white",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=18,pady=(16,4))
        labels={f'{t["list_type"]} — {t["name"]} (ID: {t["id"]})':t for t in templates}
        choice=tk.StringVar(value=next(iter(labels)))
        ttk.Combobox(win,textvariable=choice,values=list(labels),state="readonly").pack(fill="x",padx=18)
        tk.Label(win,text="Birden fazla PDF veya XML seçebilirsiniz. Fatura alanları tanımlama sistemiyle okunur; Excel şablon başlıkları otomatik tanınır.",
                 bg="white",fg=COLORS["muted"],wraplength=700,justify="left").pack(anchor="w",padx=18,pady=14)
        def run():
            template=labels.get(choice.get());case_id=case_map.get(case_var.get())
            if not template or not case_id:
                return messagebox.showwarning("Seçim gerekli","İade dosyası ve şablon seçin.",parent=win)
            source=Path(template["file_path"])
            if not source.exists():
                return messagebox.showerror("Şablon bulunamadı","Şablon dosyası yerel kütüphanede bulunamadı. Şablonu yeniden yükleyin.",parent=win)
            try:
                cfg=json.loads(template["mapping_json"] or "{}")
            except Exception as ex:
                return messagebox.showerror("Şablon ayarı okunamadı",str(ex),parent=win)
            paths=filedialog.askopenfilenames(parent=win,title="Aktarılacak PDF / XML faturaları",
                filetypes=[("Fatura dosyaları","*.pdf *.xml"),("Tüm dosyalar","*.*")])
            if not paths:return
            period=self.db.rows("SELECT period_start,period_end FROM refund_cases WHERE id=?",(case_id,))
            pstart,pend=(period[0]["period_start"],period[0]["period_end"]) if period else ("","")
            records=[];seen=set();errors=[];added=0
            for file_path in paths:
                try:
                    raw=InvoiceImporter.from_xml(file_path) if str(file_path).lower().endswith(".xml") else InvoiceImporter.from_pdf(file_path)
                    inv=normalize_invoice(raw)
                    if not inv.get("ettn") and not inv.get("invoice_no"):
                        errors.append(f"{Path(file_path).name}: fatura no / ETTN okunamadı");continue
                    with self.db.conn:
                        existing=None
                        if inv.get("ettn"):
                            existing=self.db.conn.execute("SELECT * FROM invoices WHERE case_id=? AND ettn=?",(case_id,inv["ettn"])).fetchone()
                        if not existing and inv.get("invoice_no"):
                            existing=self.db.conn.execute("SELECT * FROM invoices WHERE case_id=? AND invoice_no=? AND invoice_date=? AND seller_tax_id=?",
                                (case_id,inv.get("invoice_no",""),normalize_date(inv.get("invoice_date","")),normalize_tax_id(inv.get("seller_tax_id","")))).fetchone()
                        if existing:
                            invoice_id=existing["id"]
                            record={"invoice_no":existing["invoice_no"],"invoice_date":existing["invoice_date"],
                                "seller":existing["seller_name"],"tax_id":existing["seller_tax_id"],
                                "buyer":existing["buyer_name"],"buyer_tax_id":existing["buyer_tax_id"],
                                "description":existing["description"],"base":existing["taxable_amount"],
                                "rate":existing["vat_rate"],"vat":existing["vat_amount"],"payable":existing["payable_total"]}
                        else:
                            self.db.conn.execute("""INSERT INTO invoices(case_id,source_file,source_type,ettn,invoice_no,invoice_date,
                                seller_name,seller_tax_id,buyer_name,buyer_tax_id,description,quantity,unit,taxable_amount,
                                vat_rate,vat_amount,payable_total,raw_data,created_at)
                                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (case_id,inv.get("source_file",""),inv.get("source_type",""),inv.get("ettn",""),
                                inv.get("invoice_no",""),normalize_date(inv.get("invoice_date","")),inv.get("seller_name",""),
                                normalize_tax_id(inv.get("seller_tax_id","")),inv.get("buyer_name",""),normalize_tax_id(inv.get("buyer_tax_id","")),
                                inv.get("description",""),inv.get("quantity",""),inv.get("unit",""),float(inv.get("taxable_amount",0)),
                                float(inv.get("vat_rate",0)),float(inv.get("vat_amount",0)),float(inv.get("payable_total",0)),
                                inv.get("raw_data",""),now_text()))
                            invoice_id=self.db.conn.execute("SELECT last_insert_rowid()").fetchone()[0];added+=1
                            record={"invoice_no":inv.get("invoice_no",""),"invoice_date":normalize_date(inv.get("invoice_date","")),
                                "seller":inv.get("seller_name",""),"tax_id":normalize_tax_id(inv.get("seller_tax_id","")),
                                "buyer":inv.get("buyer_name",""),"buyer_tax_id":normalize_tax_id(inv.get("buyer_tax_id","")),
                                "description":inv.get("description",""),"base":inv.get("taxable_amount",0),
                                "rate":inv.get("vat_rate",0),"vat":inv.get("vat_amount",0),"payable":inv.get("payable_total",0)}
                        if invoice_id not in seen:
                            seen.add(invoice_id);records.append(record)
                            already_linked=self.db.conn.execute(
                                "SELECT id FROM list_rows WHERE case_id=? AND list_type=? AND source_invoice_id=? LIMIT 1",
                                (case_id,template["list_type"],invoice_id)).fetchone()
                            if not already_linked:
                                self.db.conn.execute("""INSERT INTO list_rows(case_id,list_type,row_data,source_invoice_id,created_at)
                                    VALUES(?,?,?,?,?)""",(case_id,template["list_type"],json.dumps(record,ensure_ascii=False),invoice_id,now_text()))
                    checks=validate_invoice(inv,pstart,pend)
                    if checks:errors.append(f"{Path(file_path).name}: "+"; ".join(checks))
                except sqlite3.IntegrityError:
                    errors.append(f"{Path(file_path).name}: yinelenen kayıt")
                except Exception as ex:
                    errors.append(f"{Path(file_path).name}: {ex}")
            if not records:
                return messagebox.showwarning("Aktarılabilir fatura yok","Seçilen dosyalardan listeye aktarılabilecek kayıt okunamadı.\n"+"\n".join(errors[:12]),parent=win)
            output=filedialog.asksaveasfilename(parent=win,defaultextension=".xlsx",
                initialfile=f'{template["list_type"]}.xlsx',filetypes=[("Excel çalışma kitabı","*.xlsx")])
            if not output:return
            try:
                populate_template(str(source),output,template["sheet_name"],None,records,start_row=int(cfg.get("header_row",1))+1)
                self.db.audit("template_export",template["id"],"create",f"case_id={case_id}",
                    f'{template["list_type"]} | {len(records)} kayıt | {output}')
                win.destroy()
                detail=f"Yeni kaydedilen fatura: {added}\nŞablona aktarılan kayıt: {len(records)}"
                if errors:detail+="\n\nKontrol notları:\n"+"\n".join(errors[:12])
                messagebox.showinfo("Şablonlu liste hazır",detail+"\n\nExcel dosyasını açıp resmî formata uygunluğunu kontrol edin.")
            except Exception as ex:
                messagebox.showerror("Liste oluşturma hatası",str(ex),parent=win)
        buttons=tk.Frame(win,bg="white");buttons.pack(fill="x",padx=18,pady=16)
        ttk.Button(buttons,text="PDF / XML Seç ve Listeyi Oluştur",command=run,style="Accent.TButton").pack(side="left")
        ttk.Button(buttons,text="Vazgeç",command=win.destroy).pack(side="right")

    def import_files(self,case_id,list_type="İndirilecek KDV"):
        paths=filedialog.askopenfilenames(title="PDF / XML faturalarını seçin",filetypes=[("Fatura dosyaları","*.xml *.pdf"),("XML","*.xml"),("PDF","*.pdf"),("Tümü","*.*")])
        if paths:
            self.process_import(case_id,paths,list_type)
            if getattr(self,"template_grid_mode",False) and self.current_case_id==case_id and self.current_list_type==list_type:
                self.open_list(list_type,case_id)

    def import_folder(self,case_id,list_type="İndirilecek KDV"):
        folder=filedialog.askdirectory(title="Faturaların bulunduğu klasörü seç")
        if folder:
            paths=list(Path(folder).rglob("*.xml"))+list(Path(folder).rglob("*.pdf"))
            self.process_import(case_id,paths,list_type)

    def process_import(self,case_id,paths,list_type="İndirilecek KDV"):
        count=0
        case_rows=self.db.rows("SELECT period_start,period_end FROM refund_cases WHERE id=?",(case_id,))
        period_start,period_end=(case_rows[0]["period_start"],case_rows[0]["period_end"]) if case_rows else (None,None)
        for p in paths:
            try:
                data=InvoiceImporter.from_xml(p) if str(p).lower().endswith(".xml") else InvoiceImporter.from_pdf(p)
                normalized=normalize_invoice(data)
                if not normalized.get("ettn") and not normalized.get("invoice_no"):
                    self.import_log.insert("end",f"İNCELEME GEREKİYOR: {p} — fatura numarası/ETTN okunamadı.\n");continue
                validation=validate_invoice(normalized,period_start,period_end)
                with self.db.conn:
                    cur=self.db.conn.execute("""INSERT INTO invoices(
                        case_id,source_file,source_type,ettn,invoice_no,invoice_date,seller_name,seller_tax_id,
                        buyer_name,buyer_tax_id,description,quantity,unit,taxable_amount,vat_rate,vat_amount,
                        payable_total,raw_data,created_at)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (case_id,normalized.get("source_file",""),normalized.get("source_type",""),
                         normalized.get("ettn",""),normalized.get("invoice_no",""),normalized.get("invoice_date",""),
                         normalized.get("seller_name",""),normalized.get("seller_tax_id",""),
                         normalized.get("buyer_name",""),normalized.get("buyer_tax_id",""),
                         normalized.get("description",""),normalized.get("quantity",""),normalized.get("unit",""),
                         float(normalized.get("taxable_amount",0)),float(normalized.get("vat_rate",0)),
                         float(normalized.get("vat_amount",0)),float(normalized.get("payable_total",0)),
                         normalized.get("raw_data",""),now_text()))
                    invoice_id=cur.lastrowid
                    row={"invoice_no":normalized.get("invoice_no",""),"invoice_date":normalized.get("invoice_date",""),
                         "seller":normalized.get("seller_name",""),"tax_id":normalized.get("seller_tax_id",""),
                         "buyer":normalized.get("buyer_name",""),"buyer_tax_id":normalized.get("buyer_tax_id",""),
                         "description":normalized.get("description",""),"base":normalized.get("taxable_amount",0),
                         "rate":normalized.get("vat_rate",0),"vat":normalized.get("vat_amount",0),
                         "payable":normalized.get("payable_total",0)}
                    self.db.conn.execute("""INSERT INTO list_rows(case_id,list_type,row_data,source_invoice_id,created_at)
                        VALUES(?,?,?,?,?)""",(case_id,list_type,json.dumps(row,ensure_ascii=False),invoice_id,now_text()))
                count+=1
                suffix=(" — KONTROL: "+"; ".join(validation)) if validation else ""
                self.import_log.insert("end",f"AKTARILDI: {Path(p).name}{suffix}\n")
            except sqlite3.IntegrityError:
                self.import_log.insert("end",f"TEKRAR KAYIT: {Path(p).name}\n")
            except Exception as ex:
                self.import_log.insert("end",f"HATA: {Path(p).name} — {ex}\n")
            self.import_log.see("end");self.update_idletasks()
        self.import_log.insert("end",f"\nİşlem tamamlandı. Yeni kayıt: {count}\n")

    def import_invoice_workbook(self,case_id,list_type="İndirilecek KDV"):
        if load_workbook is None:return messagebox.showerror("Eksik paket","Excel aktarımı için openpyxl kurulu değil.")
        path=filedialog.askopenfilename(title="Mali müşavirden gelen fatura Excel listesini seçin",filetypes=[("Excel","*.xlsx *.xlsm")])
        if not path:return
        try:
            wb=load_workbook(path,read_only=True,data_only=True);imported=0;skipped=0
            aliases={
                "invoice_no":["fatura no","fatura numarası","belge no","belge numarası"],
                "invoice_date":["fatura tarihi","belge tarihi","tarih"],
                "seller":["satıcı","satıcı ünvanı","firma","firma ünvanı","ünvan","unvan"],
                "tax_id":["vkn","tckn","vkn/tckn","vergi kimlik no"],
                "buyer":["alıcı","alıcı ünvanı","müşteri","müşteri ünvanı"],
                "buyer_tax_id":["alıcı vkn","alıcı tckn","müşteri vkn","müşteri tckn"],
                "description":["açıklama","mal hizmet açıklaması","mal/hizmet"],
                "base":["matrah","kdv matrahı","vergiye tabi tutar"],
                "rate":["kdv oranı","oran","kdv %"],"vat":["kdv tutarı","hesaplanan kdv"],
                "payable":["tutar","toplam","genel toplam","ödenecek tutar","ödenecek"]}
            def norm(v):return clean_text(v).casefold().replace("ı","i")
            with self.db.conn:
                for ws in wb.worksheets:
                    header=None;mapping={}
                    for rn,vals in enumerate(ws.iter_rows(min_row=1,max_row=min(ws.max_row,15),values_only=True),1):
                        labels=[norm(v) for v in vals];candidate={}
                        for field,names in aliases.items():
                            for idx,label in enumerate(labels):
                                if label in [norm(n) for n in names]:candidate[field]=idx;break
                        if "invoice_no" in candidate and ("invoice_date" in candidate or "payable" in candidate or "base" in candidate):
                            header=rn;mapping=candidate;break
                    if not header:continue
                    for vals in ws.iter_rows(min_row=header+1,values_only=True):
                        def get(field):
                            idx=mapping.get(field);return vals[idx] if idx is not None and idx<len(vals) else ""
                        no=clean_text(get("invoice_no"));dt=clean_text(get("invoice_date"))
                        if not no and not dt and not any(clean_text(v) for v in vals):continue
                        base=float(money(get("base") or 0));rate=float(money(get("rate") or 0))
                        vat=float(money(get("vat") or 0));pay=float(money(get("payable") or 0))
                        seller=clean_text(get("seller"));taxid=normalize_tax_id(get("tax_id"))
                        buyer=clean_text(get("buyer"));buyer_taxid=normalize_tax_id(get("buyer_tax_id"));desc=clean_text(get("description"))
                        duplicate=None
                        if no:
                            duplicate=self.db.conn.execute("SELECT id FROM invoices WHERE case_id=? AND invoice_no=? AND invoice_date=? AND seller_tax_id=? LIMIT 1",
                                (case_id,no,normalize_date(dt),taxid)).fetchone()
                        if duplicate:
                            skipped+=1
                            continue
                        cur=self.db.conn.execute("""INSERT INTO invoices(case_id,source_file,source_type,invoice_no,invoice_date,seller_name,seller_tax_id,description,taxable_amount,vat_rate,vat_amount,payable_total,created_at)
                            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",(case_id,"","Excel-Liste",no,normalize_date(dt),seller,taxid,desc,base,rate,vat,pay,now_text()))
                        row={"invoice_no":no,"invoice_date":normalize_date(dt),"seller":seller,"tax_id":taxid,
                             "buyer":buyer,"buyer_tax_id":buyer_taxid,"description":desc,
                             "base":base,"rate":rate,"vat":vat,"payable":pay}
                        review_required=1 if (not no or not dt or not taxid or base<0 or vat<0) else 0
                        self.db.conn.execute("INSERT INTO list_rows(case_id,list_type,row_data,source_invoice_id,review_required,created_at) VALUES(?,?,?,?,?,?)",
                            (case_id,list_type,json.dumps(row,ensure_ascii=False),cur.lastrowid,review_required,now_text()))
                        imported+=1
            wb.close()
            review_count=self.db.rows("SELECT COUNT(*) n FROM list_rows WHERE case_id=? AND list_type=? AND review_required=1",(case_id,list_type))[0]["n"]
            messagebox.showinfo("Excel aktarımı",f"Aktarılan satır: {imported}\nMükerrer atlanan: {skipped}\nKontrol işaretli satır: {review_count}\n\nEksik veya hatalı olabilecek satırlar silinmedi; uygulama içinde açıp düzeltebilirsiniz.")
            if self.current_case_id==case_id and self.current_list_type==list_type:self.open_list(list_type,case_id)
        except Exception as ex:messagebox.showerror("Excel aktarım hatası",str(ex))

    LIST_TYPES=["Satış Fatura Listesi","İndirilecek KDV","Yüklenilen KDV","İhraç Kayıtlı Satış Listesi","Gümrük Beyannameleri","Diğer İade Listeleri"]
    def show_lists(self):
        c=self.page("İade Listeleri","Yüklediğiniz Excel şablonlarından çalışacağınız listeyi seçin.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=14)
        tk.Label(bar,text="İade dosyası:",bg="white").pack(side="left")
        var,mp=self.case_selector(bar)
        if not mp:return tk.Label(c,text="Önce iade dosyası oluşturun.",bg="white").pack(pady=30)
        ttk.Button(bar,text="Şablon Deposuna Git",command=self.show_template_depot).pack(side="right",padx=4)
        tk.Label(c,text="Yalnızca Excel Şablon Deposuna eklediğiniz listeler gösterilir.",
                 bg="white",fg=COLORS["muted"]).pack(anchor="w",padx=18,pady=(0,8))
        wrap=tk.Frame(c,bg="white");wrap.pack(fill="both",expand=True,padx=14,pady=(0,14))
        cols=("id","name","list_type","sheet","added")
        tv=ttk.Treeview(wrap,columns=cols,show="headings",selectmode="browse",height=18)
        for key,label,width in [("id","ID",55),("name","Yüklenen Excel Şablonu",300),
                                ("list_type","Liste Adı",280),("sheet","Çalışma Sayfası",190),
                                ("added","Eklenme Tarihi",160)]:
            tv.heading(key,text=label);tv.column(key,width=width,anchor="w")
        sy=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview)
        tv.configure(yscrollcommand=sy.set)
        tv.pack(side="left",fill="both",expand=True);sy.pack(side="right",fill="y")
        self.list_template_tree=tv
        def refresh_templates(*_):
            tv.delete(*tv.get_children())
            for item in self.db.rows("SELECT * FROM templates ORDER BY list_type,name,id DESC"):
                tv.insert("","end",values=(item["id"],item["name"],item["list_type"],
                                           item["sheet_name"],item["created_at"]))
        def open_selected(_event=None):
            selected=tv.selection()
            if not selected:return messagebox.showinfo("Liste seçin","Önce yüklediğiniz şablonlardan birini seçin.")
            values=tv.item(selected[0],"values")
            template_id=int(values[0])
            chosen=self.db.rows("SELECT * FROM templates WHERE id=?",(template_id,))
            if not chosen:return messagebox.showerror("Şablon bulunamadı","Seçilen şablon artık depoda bulunmuyor.")
            case_id=mp.get(var.get())
            if not case_id:return messagebox.showinfo("Dosya seçin","Önce çalışacağınız iade dosyasını seçin.")
            if self.dirty and not self.save_current_grid():return
            self.open_template_list(chosen[0]["list_type"],case_id,chosen[0])
        ttk.Button(c,text="Seçili Listeyi Aç",command=open_selected,style="Accent.TButton").pack(anchor="e",padx=18,pady=(0,12))
        tv.bind("<Double-1>",open_selected)
        refresh_templates()
        if not tv.get_children():
            tk.Label(c,text="Henüz Excel şablonu yüklenmemiş. Önce Şablon Deposundan liste şablonlarınızı ekleyin.",
                     bg="white",fg=COLORS["muted"]).pack(anchor="w",padx=18,pady=10)

    def open_template_list(self,list_type,case_id,template):
        """Open the selected official workbook's actual columns in an editable in-app grid."""
        if load_workbook is None:
            return messagebox.showerror("Eksik paket","Excel şablonu için openpyxl kurulu değil.")
        path=Path(template["file_path"])
        if not path.is_file():
            return messagebox.showerror("Şablon bulunamadı",f"Şablon dosyası bulunamadı:\n{path}")
        try:
            wb=load_workbook(path,read_only=True,data_only=False)
            if template["sheet_name"] not in wb.sheetnames:
                wb.close()
                return messagebox.showerror("Sayfa bulunamadı","Seçilen şablonun çalışma sayfası bulunamadı.")
            ws=wb[template["sheet_name"]]
            cfg=json.loads(template["mapping_json"] or "{}")
            header_row=int(cfg.get("header_row",4))
            raw_headers=[ws.cell(header_row,col).value for col in range(1,ws.max_column+1)]
            columns=[(i+1,clean_text(h)) for i,h in enumerate(raw_headers) if clean_text(h)]
            wb.close()
            if not columns:
                return messagebox.showerror("Başlık bulunamadı","Şablonun başlık satırında sütun bulunamadı.")
        except Exception as ex:
            return messagebox.showerror("Şablon açılamadı",str(ex))
        self.current_case_id=case_id
        self.current_list_type=list_type
        self.active_template_id=int(template["id"])
        self.template_path=str(path)
        self.template_sheet_name=template["sheet_name"]
        self.template_header_row=header_row
        self.template_columns=columns
        self.template_grid_mode=True
        c=self.page(list_type,f"Seçili Excel şablonu: {template['name']}  •  Şablon sütunları uygulama içinde açıldı; dışa aktarımda asıl dosyanın biçimi korunur.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=12,pady=9)
        ttk.Button(bar,text="＋ Satır Ekle",command=self.add_template_grid_row).pack(side="left")
        ttk.Button(bar,text="Satırı Sil",command=self.delete_template_grid_row).pack(side="left",padx=5)
        ttk.Button(bar,text="Kaydet",command=self.save_template_grid,style="Accent.TButton").pack(side="left",padx=5)
        ttk.Button(bar,text="PDF / XML Aktar",command=lambda:self.import_files(case_id,list_type)).pack(side="left",padx=5)
        ttk.Button(bar,text="Excel'e Aktar",command=self.export_list).pack(side="left",padx=5)
        ttk.Button(bar,text="Şablon Deposu",command=self.show_template_depot).pack(side="left",padx=5)
        hint=tk.Label(c,text="Bir hücreyi seçip Enter'a basarak yazmaya başlayın. Enter ile bir alt satırdaki aynı hücreye geçersiniz. Ctrl+C / Ctrl+V kopyalama-yapıştırma desteklenir.",bg="white",fg=COLORS["muted"],anchor="w")
        hint.pack(fill="x",padx=16,pady=(0,6))
        wrap=tk.Frame(c,bg="white");wrap.pack(fill="both",expand=True,padx=10,pady=4)
        tree_cols=("__rowid",)+tuple(f"c{col}" for col,_ in columns)
        self.template_grid=ttk.Treeview(wrap,columns=tree_cols,show="headings",selectmode="extended")
        self.template_grid.heading("__rowid",text="ID")
        self.template_grid.column("__rowid",width=0,stretch=False)
        for col,header in columns:
            key=f"c{col}"
            self.template_grid.heading(key,text=header)
            self.template_grid.column(key,width=max(125,min(260,len(header)*8+30)),minwidth=90,anchor="w")
        self.template_grid["displaycolumns"]=tuple(f"c{col}" for col,_ in columns)
        sy=ttk.Scrollbar(wrap,orient="vertical",command=self.template_grid.yview)
        sx=ttk.Scrollbar(wrap,orient="horizontal",command=self.template_grid.xview)
        self.template_grid.configure(yscrollcommand=sy.set,xscrollcommand=sx.set)
        self.template_grid.grid(row=0,column=0,sticky="nsew");sy.grid(row=0,column=1,sticky="ns");sx.grid(row=1,column=0,sticky="ew")
        wrap.rowconfigure(0,weight=1);wrap.columnconfigure(0,weight=1)
        self.template_grid.bind("<Button-1>",self.template_grid_click,add="+")
        self.template_grid.bind("<Return>",self.template_grid_begin_edit)
        self.template_grid.bind("<Double-1>",self.template_grid_begin_edit)
        for key in ("<Left>","<Right>","<Up>","<Down>"):
            self.template_grid.bind(key,self.template_grid_move)
        self.template_grid.bind("<Home>",lambda e:self.template_grid_jump("home"))
        self.template_grid.bind("<End>",lambda e:self.template_grid_jump("end"))
        self.template_grid.bind("<Control-c>",self.template_grid_copy)
        self.template_grid.bind("<Control-v>",self.template_grid_paste)
        self.template_grid.bind("<Delete>",self.template_grid_clear)
        self.template_grid.bind("<Control-s>",lambda e:(self.save_template_grid(),"break"))
        self._template_active_col=0
        self._template_editor=None
        self._template_cell_outline=None
        self._template_all_items=[]
        self._template_mapping=suggest_mapping([h for _,h in columns])
        # Convert the canonical field mapping from header positions to the visible column index.
        self._template_field_to_visible={}
        for field,one_based in self._template_mapping.items():
            # suggest_mapping indexes the compact visible-header list, not worksheet column numbers.
            self._template_field_to_visible[field]=one_based-1
        rows=self.db.rows("SELECT * FROM list_rows WHERE case_id=? AND list_type=? ORDER BY id",(case_id,list_type))
        for r in rows:
            data=json.loads(r["row_data"] or "{}")
            saved=data.get("__template_values",{}) if isinstance(data.get("__template_values",{}),dict) else {}
            vals=[str(r["id"])]
            for col,header in columns:
                value=saved.get(header,"")
                if value=="":
                    for field,visible in self._template_field_to_visible.items():
                        if columns[visible][0]==col and field in data:
                            value=data.get(field,"");break
                vals.append(value if value is not None else "")
            item=self.template_grid.insert("","end",values=vals,tags=("review",) if r["review_required"] else ())
            self._template_all_items.append(item)
        self.template_grid.tag_configure("review",background="#fff0ed")
        self.template_grid.tag_configure("stripe",background="#f6f8fb")
        for index,item in enumerate(self._template_all_items):
            if index % 2: self.template_grid.item(item,tags=("stripe",))
        if not rows:
            for _ in range(3):self.add_template_grid_row()
        self.dirty=False
        self.template_grid.focus_set()

    def template_grid_click(self,event):
        col=self.template_grid.identify_column(event.x)
        row=self.template_grid.identify_row(event.y)
        if col and col!="#0":
            try:self._template_active_col=max(0,int(col[1:])-1)
            except Exception:pass
        if row:
            self.template_grid.selection_set(row)
            self.template_grid.focus(row)
            self.template_grid.after_idle(self._template_draw_cell_outline)

    def _template_draw_cell_outline(self):
        grid=getattr(self,"template_grid",None)
        if grid is None or not grid.winfo_exists():return
        item=grid.focus() or (grid.selection()[0] if grid.selection() else None)
        if not item:return
        if self._template_cell_outline is None or not all(w.winfo_exists() for w in self._template_cell_outline):
            self._template_cell_outline=[tk.Frame(grid,bg="#2878bd",bd=0) for _ in range(4)]
        try:
            worksheet_col=self.template_columns[self._template_active_col][0]
            bbox=grid.bbox(item,f"c{worksheet_col}")
            if not bbox:
                for edge in self._template_cell_outline:edge.place_forget()
                return
            x,y,w,h=bbox
            t,b,l,r=self._template_cell_outline
            t.place(x=x,y=y,width=w,height=2)
            b.place(x=x,y=y+h-2,width=w,height=2)
            l.place(x=x,y=y,width=2,height=h)
            r.place(x=x+w-2,y=y,width=2,height=h)
            for edge in self._template_cell_outline:edge.lift()
        except Exception:
            try:
                for edge in self._template_cell_outline:edge.place_forget()
            except Exception:pass

    def template_grid_move(self,event):
        if self._template_editor is not None:
            try:self._template_editor.event_generate("<FocusOut>")
            except Exception:pass
        items=list(self.template_grid.get_children())
        if not items:return "break"
        current=self.template_grid.focus() or (self.template_grid.selection()[0] if self.template_grid.selection() else items[0])
        try:row=items.index(current)
        except ValueError:row=0
        col=self._template_active_col
        if event.keysym=="Left":col=max(0,col-1)
        elif event.keysym=="Right":col=min(len(self.template_columns)-1,col+1)
        elif event.keysym=="Up":row=max(0,row-1)
        elif event.keysym=="Down":row=min(len(items)-1,row+1)
        self._template_active_col=col
        target=items[row]
        self.template_grid.selection_set(target)
        self.template_grid.focus(target)
        self.template_grid.see(target)
        self.template_grid.after_idle(self._template_draw_cell_outline)
        return "break"

    def template_grid_jump(self,where):
        items=list(self.template_grid.get_children())
        if not items:return "break"
        current=self.template_grid.focus() or items[0]
        try:row=items.index(current)
        except ValueError:row=0
        self._template_active_col=0 if where=="home" else len(self.template_columns)-1
        self.template_grid.selection_set(items[row]);self.template_grid.focus(items[row])
        self.template_grid.after_idle(self._template_draw_cell_outline)
        return "break"

    def add_template_grid_row(self):
        if not getattr(self,"template_grid",None):return
        vals=[""]*(len(self.template_columns)+1)
        item=self.template_grid.insert("","end",values=vals)
        self._template_all_items.append(item)
        self.template_grid.selection_set(item);self.template_grid.focus(item)
        self.dirty=True
        self.template_grid.after_idle(self._template_draw_cell_outline)
        return item

    def delete_template_grid_row(self):
        selected=self.template_grid.selection()
        if not selected:return
        for item in selected:
            self.template_grid.delete(item)
            if item in self._template_all_items:self._template_all_items.remove(item)
        self.dirty=True

    def template_grid_begin_edit(self,event=None):
        if not self.template_grid:return "break"
        if self._template_editor is not None:
            try:self._template_editor.destroy()
            except Exception:pass
            self._template_editor=None
        selected=self.template_grid.selection()
        if not selected:
            children=self.template_grid.get_children()
            if not children:return "break"
            selected=(children[0],);self.template_grid.selection_set(selected)
        item=selected[0]
        col=self.template_grid.identify_column(event.x) if event is not None and hasattr(event,"x") else None
        if col and col!="#0":
            try:self._template_active_col=max(0,int(col[1:])-1)
            except Exception:pass
        visible_col=self._template_active_col+1
        tree_col=f"c{self.template_columns[self._template_active_col][0]}"
        bbox=self.template_grid.bbox(item,tree_col)
        if not bbox:return "break"
        x,y,w,h=bbox
        vals=list(self.template_grid.item(item,"values"))
        old=vals[visible_col] if visible_col<len(vals) else ""
        entry=tk.Entry(self.template_grid,font=("Segoe UI",9),relief="solid",bd=1)
        entry.place(x=x,y=y,width=w,height=h);entry.insert(0,str(old));entry.select_range(0,"end");entry.focus_set()
        self._template_editor=entry
        def commit(move_next=False):
            if not entry.winfo_exists():return
            vals=list(self.template_grid.item(item,"values"))
            vals[visible_col]=entry.get()
            self.template_grid.item(item,values=vals)
            entry.destroy();self._template_editor=None;self.dirty=True
            self.template_grid.after_idle(self._template_draw_cell_outline)
            if move_next:
                children=self.template_grid.get_children()
                try:index=children.index(item)
                except ValueError:index=-1
                if index+1>=len(children):
                    next_item=self.add_template_grid_row()
                else:next_item=children[index+1]
                self.template_grid.selection_set(next_item);self.template_grid.focus(next_item);self.template_grid.see(next_item)
                self.template_grid.after(40,lambda:self.template_grid_begin_edit())
        entry.bind("<Return>",lambda e:(commit(True),"break"))
        entry.bind("<FocusOut>",lambda e:commit(False))
        entry.bind("<Escape>",lambda e:(entry.destroy(),setattr(self,"_template_editor",None),"break"))
        entry.bind("<Tab>",lambda e:(commit(False),setattr(self,"_template_active_col",min(self._template_active_col+1,len(self.template_columns)-1)),self.template_grid.after(20,self.template_grid_begin_edit),"break"))
        entry.bind("<Control-a>",lambda e:(entry.select_range(0,"end"),"break"))
        return "break"

    def _template_row_to_data(self,values):
        data={}
        saved={}
        for i,(col,header) in enumerate(self.template_columns,1):
            value=values[i] if i<len(values) else ""
            saved[header]=value
        data["__template_values"]=saved
        for field,visible in self._template_field_to_visible.items():
            idx=visible+1
            if idx<len(values):data[field]=values[idx]
        # Preserve the official series field separately where it exists.
        for i,(col,header) in enumerate(self.template_columns,1):
            normalized=re.sub(r"[^a-z0-9]+"," ",header.casefold().replace("ı","i")).strip()
            if "faturasinin serisi" in normalized or "fatura serisi" in normalized:
                data["invoice_series"]=values[i] if i<len(values) else ""
        return data

    def save_template_grid(self):
        grid=getattr(self,"template_grid",None)
        if grid is None:return True
        try:
            retained=[]
            with self.db.conn:
                for item in self._template_all_items:
                    if not self.template_grid.exists(item):continue
                    vals=list(self.template_grid.item(item,"values"))
                    if not any(clean_text(v) for v in vals[1:]):continue
                    data=self._template_row_to_data(vals)
                    rid=str(vals[0]).strip()
                    review=1 if (not clean_text(data.get("invoice_no","")) or not clean_text(data.get("invoice_date","")) or not clean_text(data.get("tax_id",""))) else 0
                    payload=json.dumps(data,ensure_ascii=False)
                    if rid.isdigit():
                        cur=self.db.conn.execute("UPDATE list_rows SET row_data=?,review_required=? WHERE id=? AND case_id=? AND list_type=?",
                            (payload,review,int(rid),self.current_case_id,self.current_list_type))
                        if cur.rowcount:retained.append(int(rid));continue
                    cur=self.db.conn.execute("INSERT INTO list_rows(case_id,list_type,row_data,review_required,created_at) VALUES(?,?,?,?,?)",
                        (self.current_case_id,self.current_list_type,payload,review,now_text()))
                    new_id=cur.lastrowid
                    vals[0]=new_id;self.template_grid.item(item,values=vals);retained.append(new_id)
                if retained:
                    marks=",".join("?" for _ in retained)
                    self.db.conn.execute(f"DELETE FROM list_rows WHERE case_id=? AND list_type=? AND id NOT IN ({marks})",
                        [self.current_case_id,self.current_list_type,*retained])
                else:self.db.conn.execute("DELETE FROM list_rows WHERE case_id=? AND list_type=?",(self.current_case_id,self.current_list_type))
            self.dirty=False
            self.status.config(text="Şablon listesi kaydedildi  •  "+now_text())
            return True
        except Exception as ex:
            messagebox.showerror("Kayıt hatası",f"Şablon listesi kaydedilemedi:\n{ex}")
            return False

    def template_grid_copy(self,event=None):
        selected=self.template_grid.selection()
        if not selected:return "break"
        self.clipboard_clear()
        self.clipboard_append("\n".join("\t".join(str(v) for v in self.template_grid.item(i,"values")[1:]) for i in selected))
        return "break"

    def template_grid_paste(self,event=None):
        try:raw=self.clipboard_get()
        except tk.TclError:return "break"
        selected=self.template_grid.selection()
        if not selected:return "break"
        rows=[line.split("\t") for line in raw.replace("\r","").split("\n") if line]
        items=self.template_grid.get_children()
        try:start=items.index(selected[0])
        except ValueError:start=0
        self.dirty=True
        for ri,row in enumerate(rows):
            pos=start+ri
            while pos>=len(items):
                self.add_template_grid_row();items=self.template_grid.get_children()
            vals=list(self.template_grid.item(items[pos],"values"))
            for ci,value in enumerate(row):
                target=self._template_active_col+1+ci
                if target<len(vals):vals[target]=value
            self.template_grid.item(items[pos],values=vals)
        return "break"

    def template_grid_clear(self,event=None):
        for item in self.template_grid.selection():
            vals=list(self.template_grid.item(item,"values"))
            for i in range(1,len(vals)):vals[i]=""
            self.template_grid.item(item,values=vals)
        self.dirty=True
        return "break"

    def open_list(self,list_type,case_id=None):
        if case_id:self.current_case_id=case_id
        if not self.current_case_id:return messagebox.showinfo("Dosya seçin","Önce bir iade dosyası seçin.")
        active=self.db.rows("SELECT value FROM app_settings WHERE key=?",(f"active_template:{list_type}",))
        if active:
            tid=int(active[0]["value"])
            selected=self.db.rows("SELECT * FROM templates WHERE id=? AND list_type=?",(tid,list_type))
            if selected:
                if self.dirty and not self.save_current_grid():return
                return self.open_template_list(list_type,self.current_case_id,selected[0])
        self.template_grid_mode=False
        self.current_list_type=list_type
        c=self.page(list_type,"Çift tıklayarak hücreyi düzenleyin. İç not alanı resmî Excel çıktısına aktarılmaz.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=12,pady=10)
        ttk.Button(bar,text="＋ Satır Ekle",command=self.add_grid_row).pack(side="left")
        ttk.Button(bar,text="Satırı Sil",command=self.delete_grid_row).pack(side="left",padx=5)
        ttk.Button(bar,text="Kaydet",command=self.save_current_grid,style="Accent.TButton").pack(side="left",padx=5)
        ttk.Button(bar,text="Excel Şablonu Yükle",command=self.load_template).pack(side="left",padx=5)
        ttk.Button(bar,text="Şablon Kütüphanesi",command=self.show_template_library).pack(side="left",padx=5)
        ttk.Button(bar,text="Excel Fatura Listesi Al",command=lambda:self.import_invoice_workbook(self.current_case_id,self.current_list_type)).pack(side="left",padx=5)
        ttk.Button(bar,text="PDF / XML Aktar",command=lambda:self.import_files(self.current_case_id,self.current_list_type)).pack(side="left",padx=5)
        if list_type=="Yüklenilen KDV" or list_type.endswith("· Yüklenilen KDV"):
            ttk.Button(bar,text="＋ İndirilecek KDV'den Seç",command=self.select_purchases_for_loaded).pack(side="left",padx=5)
        ttk.Button(bar,text="Excel'e Aktar",command=self.export_list).pack(side="left",padx=5)
        filterbar=tk.Frame(c,bg="white");filterbar.pack(fill="x",padx=14)
        tk.Label(filterbar,text="Tabloda ara / filtrele:",bg="white").pack(side="left")
        self.grid_filter=tk.StringVar()
        filter_entry=ttk.Entry(filterbar,textvariable=self.grid_filter,width=45);filter_entry.pack(side="left",padx=6)
        self.grid_filter.trace_add("write",lambda *_:self.filter_grid_rows())
        ttk.Button(filterbar,text="Filtreyi Temizle",command=lambda:self.grid_filter.set("")).pack(side="left")
        columns=("id","invoice_no","invoice_date","seller","tax_id","description","base","rate","vat","payable","internal_note")
        headings=("Kayıt","Fatura No","Tarih","Satıcı","VKN/TCKN","Açıklama","Matrah","KDV %","KDV","Ödenecek","Karalama / Not")
        self.grid=self.tree(c,columns,headings,height=24)
        self.grid.bind("<Double-1>",self.edit_grid_cell)
        self.grid.bind("<Button-1>",self.set_grid_active_column,add="+")
        self.grid.bind("<Return>",self.edit_selected_grid_cell)
        if list_type=="Yüklenilen KDV" or list_type.endswith("· Yüklenilen KDV"): self.grid.bind("<Button-3>",self.show_invoice_context_menu)
        for key in ("<Control-c>","<Control-C>"): self.grid.bind(key,self.copy_grid_selection)
        for key in ("<Control-v>","<Control-V>"): self.grid.bind(key,self.paste_grid_clipboard)
        for key in ("<Control-f>","<Control-F>"): self.grid.bind(key,lambda e:filter_entry.focus_set())
        for key in ("<Control-s>","<Control-S>"): self.grid.bind(key,lambda e:self.save_current_grid())
        for key in ("<Control-a>","<Control-A>"): self.grid.bind(key,self.select_all_grid_rows)
        for key in ("<Control-z>","<Control-Z>"): self.grid.bind(key,self.grid_undo)
        for key in ("<Control-y>","<Control-Y>"): self.grid.bind(key,self.grid_redo)
        self.grid.bind("<Delete>",self.clear_grid_cells)
        self._grid_undo=[];self._grid_redo=[];self._active_grid_column=1
        self.grid_rows=[];self._grid_all_items=[]
        self.grid.tag_configure("review",background="#fff0ed")
        for r in self.db.rows("SELECT * FROM list_rows WHERE case_id=? AND list_type=? ORDER BY id",(self.current_case_id,list_type)):
            d=json.loads(r["row_data"])
            vals=[r["id"]]+[d.get(k,"") for k in columns[1:-1]]+[r["internal_note"]]
            item=self.grid.insert("","end",values=vals,tags=("review",) if r["review_required"] else ())
            self._grid_all_items.append(item)
            self.grid_rows.append((r["id"],d,r["internal_note"]))
        self._build_grid_totals(c)
        self.dirty=False

    def add_grid_row(self):
        vals=["YENİ","","","","","","","","","",""]
        item=self.grid.insert("","end",values=vals);self._grid_all_items.append(item)
        self.dirty=True;self.update_grid_totals()

    def filter_grid_rows(self):
        if not getattr(self,"grid",None): return
        query=(self.grid_filter.get() or "").strip().casefold()
        attached=set(self.grid.get_children())
        for item in getattr(self,"_grid_all_items",[]):
            try:
                vals=self.grid.item(item,"values")
                match=not query or any(query in str(v).casefold() for v in vals)
                if match and item not in attached:self.grid.reattach(item,"","end")
                elif not match and item in attached:self.grid.detach(item)
            except tk.TclError: pass
        self.update_grid_totals()

    def _grid_money(self,value):
        try:return float(money(value))
        except Exception:return 0.0

    def _build_grid_totals(self,parent):
        self.grid_totals=tk.Label(parent,text="",anchor="e",bg="#eef2f6",fg=COLORS["text"],padx=14,pady=9,font=("Segoe UI",9,"bold"))
        self.grid_totals.pack(fill="x",side="bottom",padx=14,pady=(0,10));self.update_grid_totals()

    def update_grid_totals(self):
        if not hasattr(self,"grid_totals") or not self.grid_totals.winfo_exists():return
        items=getattr(self,"_grid_all_items",[]);visible=set(self.grid.get_children()) if getattr(self,"grid",None) else set()
        def total(seq,col):
            return sum(self._grid_money(self.grid.item(i,"values")[col]) for i in seq)
        all_base,all_vat,all_pay=total(items,6),total(items,8),total(items,9)
        vis=[i for i in items if i in visible]
        vis_base,vis_vat,vis_pay=total(vis,6),total(vis,8),total(vis,9)
        def tr(v):return f"{v:,.2f}".replace(",","X").replace(".",",").replace("X",".")
        self.grid_totals.config(text=(f"TÜM LİSTE • Matrah: {tr(all_base)} TL | KDV: {tr(all_vat)} TL | Genel: {tr(all_pay)} TL     "
            f"GÖRÜNEN • Matrah: {tr(vis_base)} TL | KDV: {tr(vis_vat)} TL | Genel: {tr(vis_pay)} TL"))

    def _grid_snapshot(self):
        return [tuple(self.grid.item(i,"values")) for i in getattr(self,"_grid_all_items",[])]

    def _grid_restore(self,snapshot):
        for item in self.grid.get_children():self.grid.delete(item)
        self._grid_all_items=[]
        for values in snapshot:
            item=self.grid.insert("","end",values=values);self._grid_all_items.append(item)
        self.grid_filter.set("")
        self.update_grid_totals()

    def select_all_grid_rows(self,event=None):
        self.grid.selection_set(self.grid.get_children());return "break"

    def grid_undo(self,event=None):
        if not self._grid_undo:return "break"
        self._grid_redo.append(self._grid_snapshot());self._grid_restore(self._grid_undo.pop());self.dirty=True
        return "break"

    def grid_redo(self,event=None):
        if not self._grid_redo:return "break"
        self._grid_undo.append(self._grid_snapshot());self._grid_restore(self._grid_redo.pop());self.dirty=True
        return "break"

    def copy_grid_selection(self,event=None):
        selected=self.grid.selection()
        if selected:
            text="\n".join("\t".join(str(v) for v in self.grid.item(i,"values")[1:]) for i in selected)
            self.clipboard_clear();self.clipboard_append(text)
        return "break"

    def paste_grid_clipboard(self,event=None):
        try:raw=self.clipboard_get()
        except tk.TclError:return "break"
        selected=self.grid.selection()
        if not selected:return "break"
        rows=[line.split("\t") for line in raw.replace("\r","").split("\n") if line]
        self._grid_undo.append(self._grid_snapshot());self._grid_redo=[]
        items=getattr(self,"_grid_all_items",[]);start=items.index(selected[0]) if selected[0] in items else 0
        col=getattr(self,"_active_grid_column",1)
        for ri,row in enumerate(rows):
            pos=start+ri
            while pos>=len(items):self.add_grid_row();items=self._grid_all_items
            vals=list(self.grid.item(items[pos],"values"))
            for ci,value in enumerate(row):
                if col+ci<=10:vals[col+ci]=value
            self.grid.item(items[pos],values=vals)
        self.dirty=True;self.update_grid_totals();return "break"

    def clear_grid_cells(self,event=None):
        self._grid_undo.append(self._grid_snapshot());self._grid_redo=[]
        for item in self.grid.selection():
            vals=list(self.grid.item(item,"values"))
            for col in range(1,11):vals[col]=""
            self.grid.item(item,values=vals)
        self.dirty=True;self.update_grid_totals();return "break"

    def show_invoice_context_menu(self,event):
        item=self.grid.identify_row(event.y)
        if not item:return
        self.grid.selection_set(item)
        menu=tk.Menu(self,tearoff=0);menu.add_command(label="Faturayı Göster",command=lambda:self.open_linked_invoice(item))
        menu.tk_popup(event.x_root,event.y_root)

    def open_linked_invoice(self,item):
        vals=self.grid.item(item,"values")
        if not vals or not str(vals[0]).isdigit():return messagebox.showwarning("Fatura bağlantısı yok","Bu satır kayıtlı bir faturaya bağlı değil.")
        rows=self.db.rows("SELECT i.source_file FROM list_rows l LEFT JOIN invoices i ON i.id=l.source_invoice_id WHERE l.id=? AND l.case_id=? AND l.list_type=?",
            (int(vals[0]),self.current_case_id,self.current_list_type))
        if not rows or not rows[0]["source_file"]:return messagebox.showwarning("Kaynak belge yok","Bu satırın bağlı olduğu orijinal PDF/XML bulunmuyor.")
        path=Path(rows[0]["source_file"])
        if not path.is_file():return messagebox.showwarning("Dosya bulunamadı",f"Kaynak dosya taşınmış veya silinmiş:\n{path}")
        try:
            if sys.platform.startswith("win"):os.startfile(str(path))
            else:messagebox.showinfo("Kaynak dosya",str(path))
        except Exception as ex:messagebox.showerror("Açma hatası",str(ex))

    def delete_grid_row(self):
        sel=self.grid.selection()
        if not sel:return
        if messagebox.askyesno("Satır sil","Seçili satır silinsin mi?"):
            for item in sel:
                self.grid.delete(item)
                if item in getattr(self,"_grid_all_items",[]):self._grid_all_items.remove(item)
            self.dirty=True;self.update_grid_totals()

    def set_grid_active_column(self,event):
        col=self.grid.identify_column(event.x)
        if col and col!="#0":
            try:self._active_grid_column=max(1,int(col[1:])-1)
            except Exception:pass

    def edit_selected_grid_cell(self,event=None):
        selected=self.grid.selection()
        if not selected:return "break"
        item=selected[0]
        col_index=max(1,min(getattr(self,"_active_grid_column",1),len(self.grid["columns"])-1))
        col=f"#{col_index+1}"
        bbox=self.grid.bbox(item,col)
        if not bbox:return "break"
        x,y,w,h=bbox
        proxy=type("GridEditEvent",(),{"x":x+min(8,w//2),"y":y+h//2})()
        return self.edit_grid_cell(proxy)

    def edit_grid_cell(self,event):
        item=self.grid.identify_row(event.y) if hasattr(event,"y") else ""
        col=self.grid.identify_column(event.x) if hasattr(event,"x") else ""
        if not item:
            selected=self.grid.selection()
            item=selected[0] if selected else ""
        if not item:return "break"
        if not col or col=="#1":col=f"#{getattr(self,'_active_grid_column',1)+1}"
        if col=="#1":return "break"
        x,y,w,h=self.grid.bbox(item,col)
        idx=int(col[1:])-1
        self._active_grid_column=idx
        self._grid_undo.append(self._grid_snapshot());self._grid_redo=[]
        old=self.grid.item(item,"values")[idx]
        entry=tk.Entry(self.grid);entry.place(x=x,y=y,width=w,height=h);entry.insert(0,old);entry.focus()
        def commit(move_next=False):
            if not entry.winfo_exists():return
            values=list(self.grid.item(item,"values"));values[idx]=entry.get()
            self.grid.item(item,values=values);entry.destroy();self.dirty=True;self.update_grid_totals()
            if move_next:
                children=self.grid.get_children()
                try:pos=children.index(item)
                except ValueError:pos=-1
                if pos+1>=len(children):
                    self.add_grid_row();children=self.grid.get_children();next_item=children[-1]
                else:next_item=children[pos+1]
                self.grid.selection_set(next_item);self.grid.focus(next_item);self.grid.see(next_item)
                self.grid.after(40,self.edit_selected_grid_cell)
        entry.bind("<Return>",lambda e:(commit(True),"break"))
        entry.bind("<FocusOut>",lambda e:commit(False))
        entry.bind("<Escape>",lambda e:entry.destroy())
        entry.bind("<Tab>",lambda e:(commit(False),"break"))
        entry.bind("<Control-a>",lambda e:(entry.select_range(0,"end"),"break"))
        return "break"

    def save_current_grid(self):
        if getattr(self,"template_grid_mode",False) and getattr(self,"template_grid",None) is not None:
            return self.save_template_grid()
        grid=getattr(self,"grid",None)
        if grid is None or not self.current_case_id or not self.current_list_type:
            return True
        try:
            if not grid.winfo_exists():
                return not self.dirty
            keys=["invoice_no","invoice_date","seller","tax_id","description","base","rate","vat","payable"]
            retained_ids=[]
            # One transaction: a failure rolls back every row change. Existing row IDs,
            # invoice links and review flags are retained instead of delete/reinsert.
            with self.db.conn:
                for item in getattr(self,"_grid_all_items",grid.get_children()):
                    vals=list(grid.item(item,"values"))
                    if not any(clean_text(v) for v in vals[1:]):
                        continue
                    data={k:vals[i+1] for i,k in enumerate(keys)}
                    row_data=json.dumps(data,ensure_ascii=False)
                    review_required=1 if (not clean_text(data.get("invoice_no")) or not normalize_date(data.get("invoice_date")) or len(normalize_tax_id(data.get("tax_id"))) not in (10,11)) else 0
                    row_id=str(vals[0]).strip()
                    matches=self.db.conn.execute("""SELECT id FROM invoices
                        WHERE case_id=? AND invoice_no=? AND invoice_date=?
                        AND (?='' OR seller_tax_id=?) ORDER BY id""",
                        (self.current_case_id,clean_text(data["invoice_no"]),normalize_date(data["invoice_date"]),
                         normalize_tax_id(data["tax_id"]),normalize_tax_id(data["tax_id"]))).fetchall()
                    source_invoice_id=matches[0]["id"] if len(matches)==1 else None
                    if row_id.isdigit():
                        rid=int(row_id)
                        existing=self.db.conn.execute("SELECT source_invoice_id,row_data FROM list_rows WHERE id=? AND case_id=? AND list_type=?",
                            (rid,self.current_case_id,self.current_list_type)).fetchone()
                        linked_id=existing["source_invoice_id"] if existing else None
                        effective_invoice_id=linked_id or source_invoice_id
                        if linked_id:
                            inv=self.db.conn.execute("SELECT * FROM invoices WHERE id=? AND case_id=?",(linked_id,self.current_case_id)).fetchone()
                            if inv:
                                common={"invoice_no":"invoice_no","invoice_date":"invoice_date","seller":"seller_name",
                                        "tax_id":"seller_tax_id","description":"description","base":"taxable_amount",
                                        "rate":"vat_rate","vat":"vat_amount","payable":"payable_total"}
                                changes={dbkey:(inv[dbkey],data.get(listkey,"")) for listkey,dbkey in common.items()
                                         if str(inv[dbkey] if inv[dbkey] is not None else "")!=str(data.get(listkey,""))}
                                if changes:
                                    approved=messagebox.askyesno("Bağlı fatura değişikliği",
                                        f"Bu satır {inv['invoice_no']} numaralı kaynak faturaya bağlı.\n"
                                        f"{len(changes)} ortak alan değişti. Kaynak fatura ve bağlı listelerdeki ortak alanlar da güncellensin mi?\n"
                                        "Hayır seçilirse yalnızca bu liste satırı değişir ve inceleme işareti konur.")
                                    if approved:
                                        updates={"invoice_no":data["invoice_no"],"invoice_date":normalize_date(data["invoice_date"]),
                                                 "seller_name":data["seller"],"seller_tax_id":normalize_tax_id(data["tax_id"]),
                                                 "description":data["description"],"taxable_amount":float(money(data["base"] or 0)),
                                                 "vat_rate":float(money(data["rate"] or 0)),"vat_amount":float(money(data["vat"] or 0)),
                                                 "payable_total":float(money(data["payable"] or 0))}
                                        before={k:inv[k] for k in updates}
                                        self.db.conn.execute("""UPDATE invoices SET invoice_no=?,invoice_date=?,seller_name=?,seller_tax_id=?,
                                            description=?,taxable_amount=?,vat_rate=?,vat_amount=?,payable_total=? WHERE id=?""",
                                            (*updates.values(),linked_id))
                                        # Update common fields in every linked list row while preserving list-specific fields.
                                        for linked in self.db.conn.execute("SELECT id,row_data FROM list_rows WHERE source_invoice_id=?",(linked_id,)).fetchall():
                                            other=json.loads(linked["row_data"] or "{}")
                                            other.update({"invoice_no":updates["invoice_no"],"invoice_date":updates["invoice_date"],
                                                "seller":updates["seller_name"],"tax_id":updates["seller_tax_id"],
                                                "description":updates["description"],"base":updates["taxable_amount"],
                                                "rate":updates["vat_rate"],"vat":updates["vat_amount"],"payable":updates["payable_total"]})
                                            self.db.conn.execute("UPDATE list_rows SET row_data=?,review_required=0 WHERE id=?",
                                                (json.dumps(other,ensure_ascii=False),linked["id"]))
                                        self.db.audit("invoice",linked_id,"Ortak alanlar eşitlendi",before,updates)
                                    else:
                                        review_required=1
                        cur=self.db.conn.execute(
                            """UPDATE list_rows SET row_data=?,internal_note=?,
                               source_invoice_id=COALESCE(source_invoice_id,?),review_required=?
                               WHERE id=? AND case_id=? AND list_type=?""",
                            (row_data,vals[10],effective_invoice_id,review_required,rid,self.current_case_id,self.current_list_type))
                        if cur.rowcount:
                            retained_ids.append(rid)
                            continue
                    cur=self.db.conn.execute(
                        """INSERT INTO list_rows(case_id,list_type,row_data,internal_note,source_invoice_id,review_required,created_at)
                           VALUES(?,?,?,?,?,?,?)""",
                        (self.current_case_id,self.current_list_type,row_data,vals[10],source_invoice_id,review_required,now_text()))
                    new_id=cur.lastrowid
                    vals[0]=new_id
                    grid.item(item,values=vals)
                    retained_ids.append(new_id)
                if retained_ids:
                    marks=",".join("?" for _ in retained_ids)
                    self.db.conn.execute(
                        f"DELETE FROM list_rows WHERE case_id=? AND list_type=? AND id NOT IN ({marks})",
                        [self.current_case_id,self.current_list_type,*retained_ids])
                else:
                    self.db.conn.execute(
                        "DELETE FROM list_rows WHERE case_id=? AND list_type=?",
                        (self.current_case_id,self.current_list_type))
            self.dirty=False
            self.status.config(text="Liste kaydedildi  •  "+now_text())
            self.update_grid_totals()
            return True
        except Exception as ex:
            messagebox.showerror("Kayıt hatası",f"Değişiklikler kaydedilemedi. Ekran açık bırakıldı.\n{ex}")
            return False


    def load_template(self):
        """Register the user workbook as-is; no manual column mapping."""
        if load_workbook is None:return messagebox.showerror("Eksik paket","openpyxl kurulu değil.")
        path=filedialog.askopenfilename(title="Kullanılacak Excel formatını seçin",filetypes=[("Excel","*.xlsx *.xlsm")])
        if not path:return
        try:
            inspections=inspect_template(path)
            if not inspections:return messagebox.showwarning("Excel","Dosyada çalışma sayfası bulunamadı.")
            info=inspections[0]
            if len(inspections)>1:
                choices=[x["sheet"] for x in inspections]
                choice=simpledialog.askstring("Sayfa seçimi","Kullanılacak sayfanın adını yazın:\n"+"\n".join(choices),initialvalue=choices[0],parent=self)
                if not choice:return
                info=next((x for x in inspections if x["sheet"]==choice),None)
                if info is None:return messagebox.showwarning("Sayfa","Girilen sayfa adı bulunamadı.")
            template_dir=APP_DIR/"Formatlar";template_dir.mkdir(parents=True,exist_ok=True)
            safe_name=re.sub(r"[^A-Za-z0-9._-]+","_",Path(path).stem)[:70] or "format"
            local_path=template_dir/f"{safe_name}_{uuid.uuid4().hex[:8]}{Path(path).suffix.lower()}"
            shutil.copy2(path,local_path)
            list_type=self.current_list_type
            self.db.execute("""INSERT INTO templates(name,list_type,file_path,sheet_name,headers_json,mapping_json,created_at) VALUES(?,?,?,?,?,?,?)""",
                (Path(path).stem,list_type,str(local_path),info["sheet"],json.dumps(info["headers"],ensure_ascii=False),json.dumps({"header_row":info["header_row"]},ensure_ascii=False),now_text()))
            tid=self.db.conn.execute("SELECT last_insert_rowid()").fetchone()[0]
            self.db.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(f"active_template:{list_type}",str(tid)))
            messagebox.showinfo("Excel formatı kaydedildi",f"Dosyanın kendisi şablon olarak saklandı.\nListe: {list_type}\nSayfa: {info['sheet']}\nBaşlık satırı tahmini: {info['header_row']}\n\nSütun eşleştirme ekranı açılmadı.")
        except Exception as ex:messagebox.showerror("Format kaydetme hatası",str(ex))
    def show_template_depot(self):
        """Central repository for user-provided official Excel list formats."""
        c=self.page("Excel Şablon Deposu","Her liste türünün Excel dosyasını bir defa ekleyin. Şablonlar korunur; listeler uygulama içinde ayrı ayrı hazırlanır.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=12)
        ttk.Button(bar,text="＋ Excel Şablonu Ekle",command=self.add_templates_to_depot,style="Accent.TButton").pack(side="left")
        ttk.Button(bar,text="Klasörden Şablonları Tara",command=self.add_template_folder).pack(side="left",padx=6)
        ttk.Button(bar,text="Şablon Bilgisi",command=lambda:self.edit_depot_template(tv)).pack(side="left",padx=6)
        ttk.Button(bar,text="Varsayılan Yap",command=lambda:self.set_depot_template_default(tv)).pack(side="left",padx=6)
        ttk.Button(bar,text="Kaynak Excel'i Aç",command=lambda:self.open_depot_template(tv)).pack(side="left",padx=6)
        cols=("id","list_type","name","sheet","mapped","created","default")
        tv=self.tree(c,cols,("ID","Liste Türü","Excel Dosyası","Sayfa","Başlık Sayısı","Eklenme Tarihi","Varsayılan"),height=22)
        def refresh():
            tv.delete(*tv.get_children())
            for r in self.db.rows("SELECT * FROM templates ORDER BY list_type,name,id DESC"):
                try:cfg=json.loads(r["mapping_json"] or "{}");mapping=cfg.get("mapping",cfg)
                except Exception:cfg={};mapping={}
                active=self.db.rows("SELECT value FROM app_settings WHERE key=?",(f"active_template:{r['list_type']}",))
                is_default=bool(active and str(active[0]["value"])==str(r["id"]))
                tv.insert("","end",values=(r["id"],r["list_type"],r["name"],r["sheet_name"],len([h for h in json.loads(r["headers_json"] or "[]") if h]),r["created_at"],"EVET" if is_default else ""))
        self._refresh_template_depot=refresh
        refresh()

    def _depot_selected(self,tv):
        sel=tv.selection()
        if not sel:return None
        return int(tv.item(sel[0],"values")[0])

    def set_depot_template_default(self,tv):
        tid=self._depot_selected(tv)
        if tid is None:return messagebox.showinfo("Seçim","Önce bir şablon seçin.")
        row=self.db.rows("SELECT list_type FROM templates WHERE id=?",(tid,))
        if not row:return
        self.db.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (f"active_template:{row[0]['list_type']}",str(tid)))
        self.show_template_depot()

    def edit_depot_template(self,tv):
        tid=self._depot_selected(tv)
        if tid is None:return messagebox.showinfo("Seçim","Önce bir şablon seçin.")
        row=self.db.rows("SELECT name,sheet_name FROM templates WHERE id=?",(tid,))
        if row:messagebox.showinfo("Şablon bilgisi",f"{row[0]['name']}\nSayfa: {row[0]['sheet_name']}\n\nSütun eşleştirmesi kullanıcı tarafından yapılmaz. Şablon başlıkları dışa aktarım sırasında otomatik tanınır.")
    def open_depot_template(self,tv):
        tid=self._depot_selected(tv)
        if tid is None:return messagebox.showinfo("Seçim","Önce bir şablon seçin.")
        row=self.db.rows("SELECT file_path FROM templates WHERE id=?",(tid,))[0]
        path=Path(row["file_path"])
        if not path.is_file():return messagebox.showerror("Dosya bulunamadı",str(path))
        try:
            if sys.platform.startswith("win"):os.startfile(str(path))
            else:messagebox.showinfo("Şablon yolu",str(path))
        except Exception as ex:messagebox.showerror("Açılamadı",str(ex))

    def add_templates_to_depot(self):
        if load_workbook is None:return messagebox.showerror("Eksik paket","Excel şablonları için openpyxl kurulu değil.")
        paths=filedialog.askopenfilenames(title="Şablon Excel dosyalarını seçin",filetypes=[("Excel şablonları","*.xlsx *.xlsm")])
        if paths:self._register_template_files(paths)

    def add_template_folder(self):
        if load_workbook is None:return messagebox.showerror("Eksik paket","Excel şablonları için openpyxl kurulu değil.")
        folder=filedialog.askdirectory(title="Excel şablonlarının bulunduğu klasörü seçin")
        if not folder:return
        paths=[str(p) for p in Path(folder).iterdir() if p.is_file() and p.suffix.lower() in (".xlsx",".xlsm") and not p.name.startswith("~$")]
        if not paths:return messagebox.showinfo("Dosya bulunamadı","Seçilen klasörde .xlsx veya .xlsm dosyası bulunamadı.")
        self._register_template_files(paths)

    def _register_template_files(self,paths):
        """Store supplied workbooks unchanged; only classify them by list type."""
        template_dir=APP_DIR/"Formatlar";template_dir.mkdir(parents=True,exist_ok=True)
        known=[r["name"] for r in self.db.rows("SELECT DISTINCT list_name name FROM refund_definition_lists")]
        choices=list(dict.fromkeys(self.LIST_TYPES+known))
        added=0;skipped=[]
        for path in paths:
            try:
                inspections=inspect_template(path)
                if not inspections:skipped.append(f"{Path(path).name}: çalışma sayfası yok");continue
                info=inspections[0]
                if len(inspections)>1:
                    names=[x["sheet"] for x in inspections]
                    selected=simpledialog.askstring("Sayfa seçimi",f"{Path(path).name}\nSayfalar: {', '.join(names)}\nKullanılacak sayfanın adını yazın:",initialvalue=names[0],parent=self)
                    if not selected:continue
                    info=next((x for x in inspections if x["sheet"]==selected),None)
                    if info is None:skipped.append(f"{Path(path).name}: sayfa bulunamadı");continue
                pick=tk.Toplevel(self);pick.title("Şablon Liste Türü");pick.geometry("520x180");pick.transient(self);pick.grab_set()
                tk.Label(pick,text=f"{Path(path).name}\nBu Excel hangi liste türü için kullanılacak?",justify="left").pack(anchor="w",padx=16,pady=14)
                choice=tk.StringVar(value=choices[0] if choices else "Diğer İade Listeleri")
                ttk.Combobox(pick,textvariable=choice,values=choices,state="normal").pack(fill="x",padx=16)
                result={"value":None}
                def accept():result["value"]=choice.get().strip();pick.destroy()
                ttk.Button(pick,text="Devam",command=accept).pack(pady=12)
                pick.wait_window()
                list_type=result["value"]
                if not list_type:continue
                safe=re.sub(r"[^A-Za-z0-9._-]+","_",Path(path).stem)[:70] or "format"
                local=template_dir/f"{safe}_{uuid.uuid4().hex[:8]}{Path(path).suffix.lower()}"
                shutil.copy2(path,local)
                self.db.execute("INSERT INTO templates(name,list_type,file_path,sheet_name,headers_json,mapping_json,created_at) VALUES(?,?,?,?,?,?,?)",
                    (Path(path).stem,list_type,str(local),info["sheet"],json.dumps(info["headers"],ensure_ascii=False),json.dumps({"header_row":info["header_row"]},ensure_ascii=False),now_text()))
                tid=self.db.conn.execute("SELECT last_insert_rowid()").fetchone()[0]
                self.db.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(f"active_template:{list_type}",str(tid)))
                added+=1
            except Exception as ex:skipped.append(f"{Path(path).name}: {ex}")
        self.show_template_depot()
        msg=f"Depoya eklenen şablon: {added}"
        if skipped:msg+="\n\nAtlanan / tamamlanmayan dosyalar:\n"+"\n".join(skipped[:15])
        messagebox.showinfo("Şablon deposu",msg)
    def show_template_library(self):
        win=tk.Toplevel(self);win.title("Liste Formatları Kütüphanesi");win.geometry("1050x560");win.transient(self)
        top=tk.Frame(win,bg="white");top.pack(fill="x",padx=12,pady=12)
        tk.Label(top,text=f"Liste: {self.current_list_type}",bg="white",font=("Segoe UI",10,"bold")).pack(side="left")
        cols=("id","name","sheet","header","mapped","created","active")
        tv=ttk.Treeview(win,columns=cols,show="headings",selectmode="browse")
        for col,label,width in [("id","ID",55),("name","Format adı",250),("sheet","Sayfa",150),("header","Başlık satırı",100),
                                ("mapped","Başlık Sayısı",110),("created","Eklenme tarihi",170),("active","Varsayılan",100)]:
            tv.heading(col,text=label);tv.column(col,width=width,anchor="w")
        tv.pack(fill="both",expand=True,padx=12,pady=4)
        def refresh():
            tv.delete(*tv.get_children())
            active=self.db.rows("SELECT value FROM app_settings WHERE key=?",(f"active_template:{self.current_list_type}",))
            active_id=int(active[0]["value"]) if active else None
            for r in self.db.rows("SELECT * FROM templates WHERE list_type=? ORDER BY id DESC",(self.current_list_type,)):
                try:cfg=json.loads(r["mapping_json"] or "{}")
                except Exception:cfg={}
                header_count=len([h for h in json.loads(r["headers_json"] or "[]") if h])
                tv.insert("","end",values=(r["id"],r["name"],r["sheet_name"],cfg.get("header_row",1),
                    header_count,r["created_at"],"Evet" if r["id"]==active_id else ""))
        def selected():
            sel=tv.selection()
            if not sel:return None
            return int(tv.item(sel[0],"values")[0])
        def make_default():
            tid=selected()
            if tid is None:return messagebox.showinfo("Seçim","Önce bir format seçin.",parent=win)
            self.db.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (f"active_template:{self.current_list_type}",str(tid)))
            refresh();messagebox.showinfo("Varsayılan format","Seçilen format bu liste için varsayılan yapıldı.",parent=win)
        def open_source():
            tid=selected()
            if tid is None:return
            row=self.db.rows("SELECT file_path FROM templates WHERE id=?",(tid,))[0]
            p=Path(row["file_path"])
            if not p.exists():return messagebox.showerror("Dosya bulunamadı","Format dosyası yerel kütüphanede bulunamadı.",parent=win)
            try:os.startfile(str(p))
            except Exception as ex:messagebox.showerror("Açılamadı",str(ex),parent=win)
        buttons=tk.Frame(win,bg="white");buttons.pack(fill="x",padx=12,pady=12)
        ttk.Button(buttons,text="Varsayılan Yap",command=make_default,style="Accent.TButton").pack(side="left")
        
        ttk.Button(buttons,text="Kaynak Excel'i Aç",command=open_source).pack(side="left",padx=6)
        ttk.Button(buttons,text="Kapat",command=win.destroy).pack(side="right")
        refresh()

    def export_list(self):
        if not self.save_current_grid():return
        if load_workbook is None:return messagebox.showerror("Eksik paket","openpyxl kurulu değil.")
        templates=self.db.rows("SELECT * FROM templates WHERE list_type=? ORDER BY id DESC",(self.current_list_type,))
        if not templates:return messagebox.showinfo("Format gerekli","Önce ilgili listenin Excel formatını yükleyin.")
        setting=self.db.rows("SELECT value FROM app_settings WHERE key=?",(f"active_template:{self.current_list_type}",))
        template_id=int(setting[0]["value"]) if setting else templates[0]["id"]
        chosen=self.db.rows("SELECT * FROM templates WHERE id=? AND list_type=?",(template_id,self.current_list_type))
        template=chosen[0] if chosen else templates[0]
        source=Path(template["file_path"])
        if not source.exists():return messagebox.showerror("Format dosyası bulunamadı",str(source))
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",initialfile=f"{self.current_list_type}.xlsx",filetypes=[("Excel","*.xlsx")])
        if not path:return
        try:
            cfg=json.loads(template["mapping_json"] or "{}")
            header_row=int(cfg.get("header_row",4))
            rows=self.db.rows("SELECT row_data FROM list_rows WHERE case_id=? AND list_type=? ORDER BY id",
                (self.current_case_id,self.current_list_type))
            records=[json.loads(r["row_data"] or "{}") for r in rows]
            populate_template(str(source),path,template["sheet_name"],None,records,start_row=header_row+1)
            # Overlay every cell explicitly entered in the in-app template grid, including
            # official columns that are not part of the normalized invoice model.
            wb=load_workbook(path,keep_vba=source.suffix.lower()==".xlsm")
            ws=wb[template["sheet_name"]]
            headers=[clean_text(ws.cell(header_row,col).value) for col in range(1,ws.max_column+1)]
            for offset,record in enumerate(records):
                row_no=header_row+1+offset
                custom=record.get("__template_values",{}) if isinstance(record.get("__template_values",{}),dict) else {}
                for col,header in enumerate(headers,1):
                    if header and header in custom and custom[header] not in (None,""):
                        ws.cell(row_no,col).value=custom[header]
            wb.save(path);wb.close()
            messagebox.showinfo("Excel hazır",f"{len(records)} kayıt seçtiğin şablona aktarıldı.\nŞablonun tüm çalışma sayfaları ve mevcut biçimlendirmesi kaynak dosyadan korundu.\nİç notlar resmî çıktıya alınmadı.")
        except Exception as ex:messagebox.showerror("Dışa aktarma hatası",str(ex))

    def select_purchases_for_loaded(self):
        """Create loaded-VAT rows from selected deductible-VAT source invoices."""
        if not self.current_case_id:
            return messagebox.showinfo("Dosya seçin","Önce bir iade dosyası seçin.")
        win=tk.Toplevel(self);win.title("İndirilecek KDV kayıtlarından seç");win.geometry("1050x600");win.transient(self);win.grab_set()
        tk.Label(win,text="Yüklenilen KDV listesine aktarılacak faturaları seçin. Bünyeye giren tutar alanı boş bırakılır.",
                 anchor="w",wraplength=980).pack(fill="x",padx=14,pady=12)
        wrap=tk.Frame(win);wrap.pack(fill="both",expand=True,padx=14,pady=8)
        cols=("id","no","date","seller","taxid","base","vat","pay")
        tv=ttk.Treeview(wrap,columns=cols,show="headings",selectmode="extended")
        for col,head,width in [("id","ID",55),("no","Fatura No",160),("date","Tarih",100),("seller","Satıcı",230),
                               ("taxid","VKN/TCKN",110),("base","Matrah",110),("vat","KDV",100),("pay","Ödenecek",110)]:
            tv.heading(col,text=head);tv.column(col,width=width)
        sy=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview);tv.configure(yscrollcommand=sy.set)
        tv.pack(side="left",fill="both",expand=True);sy.pack(side="right",fill="y")
        existing={r["source_invoice_id"] for r in self.db.rows(
            "SELECT source_invoice_id FROM list_rows WHERE case_id=? AND list_type='Yüklenilen KDV' AND source_invoice_id IS NOT NULL",
            (self.current_case_id,))}
        purchases=self.db.rows("""SELECT i.* FROM invoices i
            WHERE i.case_id=? AND EXISTS (SELECT 1 FROM list_rows l
                WHERE l.case_id=i.case_id AND l.list_type='İndirilecek KDV' AND l.source_invoice_id=i.id)
            ORDER BY i.invoice_date,i.invoice_no""",(self.current_case_id,))
        for inv in purchases:
            if inv["id"] in existing: continue
            tv.insert("","end",values=(inv["id"],inv["invoice_no"],inv["invoice_date"],inv["seller_name"],
                inv["seller_tax_id"],inv["taxable_amount"],inv["vat_amount"],inv["payable_total"]))
        def add_selected():
            chosen=tv.selection()
            if not chosen:return messagebox.showinfo("Seçim","Aktarılacak en az bir fatura seçin.",parent=win)
            added=0
            try:
                with self.db.conn:
                    for item in chosen:
                        inv_id=int(tv.item(item,"values")[0])
                        inv=self.db.conn.execute("SELECT * FROM invoices WHERE id=? AND case_id=?",(inv_id,self.current_case_id)).fetchone()
                        if not inv: continue
                        row={"invoice_no":inv["invoice_no"],"invoice_date":inv["invoice_date"],"seller":inv["seller_name"],
                             "tax_id":inv["seller_tax_id"],"description":inv["description"],"base":inv["taxable_amount"],
                             "rate":inv["vat_rate"],"vat":inv["vat_amount"],"payable":inv["payable_total"],
                             "built_in_amount":""}
                        self.db.conn.execute("""INSERT INTO list_rows(case_id,list_type,row_data,source_invoice_id,created_at)
                            VALUES(?,?,?,?,?)""",(self.current_case_id,"Yüklenilen KDV",json.dumps(row,ensure_ascii=False),inv_id,now_text()))
                        added+=1
                win.destroy()
                messagebox.showinfo("Aktarım tamamlandı",f"{added} fatura Yüklenilen KDV listesine eklendi. Bünyeye giren tutar boş bırakıldı.")
                self.open_list("Yüklenilen KDV",self.current_case_id)
            except Exception as ex:
                messagebox.showerror("Aktarım hatası",str(ex),parent=win)
        ttk.Button(win,text="Seçilenleri Yüklenilen KDV'ye Aktar",command=add_selected,style="Accent.TButton").pack(pady=12)

    def show_case_list_requirements(self,case_id):
        case=self.db.rows("SELECT * FROM refund_cases WHERE id=?",(case_id,))
        if not case:return
        ctype=case[0]["refund_type"];start=case[0]["period_start"];end=case[0]["period_end"]
        rows=self.db.rows("""SELECT * FROM list_requirements WHERE refund_type IN ('Genel',?)
            AND verification_status='Resmî kaynakla doğrulandı'
            AND valid_from<=? AND (valid_to='' OR valid_to>=?) ORDER BY list_type""",(ctype,start,end))
        win=tk.Toplevel(self);win.title("Dönem ve iade türü için liste gereksinimleri");win.geometry("850x430")
        tv=self.tree(win,("list_type","source_name","valid_from","valid_to"),("Liste","Resmî kaynak","Başlangıç","Bitiş"),height=12)
        for r in rows:tv.insert("","end",values=(r["list_type"],r["source_name"],r["valid_from"],r["valid_to"]))
        if not rows:tk.Label(win,text="Bu iade türü ve dönemi için doğrulanmış liste gereksinimi kaydı yok. Liste zorunluluğu varsayılmayacak; mevzuat kontrol edilmeli.",wraplength=780).pack(pady=12)

    def capture_declaration(self,case_id):
        existing=self.db.rows("SELECT totals_json,notes FROM declaration_data WHERE case_id=?",(case_id,))
        saved=json.loads(existing[0]["totals_json"]) if existing else {}
        win=tk.Toplevel(self);win.title("KDV Beyannamesi Karşılaştırma Verileri");win.geometry("520x470");win.transient(self);win.grab_set()
        fields={}
        for label,key in [("Satış listesi matrah toplamı","sales_base"),("Hesaplanan KDV toplamı","sales_vat"),
                          ("İndirilecek KDV toplamı","deductible_vat"),("Yüklenilen KDV toplamı","loaded_vat")]:
            tk.Label(win,text=label).pack(anchor="w",padx=18,pady=(10,2))
            e=tk.Entry(win);e.pack(fill="x",padx=18);e.insert(0,str(saved.get(key,"")));fields[key]=e
        tk.Label(win,text="Beyanname / dönem notu").pack(anchor="w",padx=18,pady=(10,2))
        note=tk.Entry(win);note.pack(fill="x",padx=18)
        if existing:note.insert(0,existing[0]["notes"] or "")
        def save():
            vals={}
            try:
                for key,e in fields.items():
                    raw=e.get().strip()
                    if raw:vals[key]=str(money(raw))
            except Exception as ex:return messagebox.showerror("Tutar hatası",str(ex),parent=win)
            with self.db.conn:
                self.db.conn.execute("""INSERT INTO declaration_data(case_id,totals_json,notes,updated_at) VALUES(?,?,?,?)
                    ON CONFLICT(case_id) DO UPDATE SET totals_json=excluded.totals_json,notes=excluded.notes,updated_at=excluded.updated_at""",
                    (case_id,json.dumps(vals,ensure_ascii=False),note.get(),now_text()))
            win.destroy();messagebox.showinfo("Kaydedildi","Beyanname karşılaştırma tutarları kaydedildi.")
        ttk.Button(win,text="Kaydet",command=save,style="Accent.TButton").pack(pady=18)

    def run_declaration_reconciliation(self,case_id,out):
        from core.reconciliation import reconcile_declaration
        stored=self.db.rows("SELECT totals_json FROM declaration_data WHERE case_id=?",(case_id,))
        if not stored:
            out.insert("end","BEYANNAME MUTABAKATI: Beyanname tutarları henüz girilmedi. Önce 'Beyanname Tutarlarını Gir' işlemini kullanın.\n")
            return
        declared=json.loads(stored[0]["totals_json"])
        sums={"sales_base":0,"sales_vat":0,"deductible_vat":0,"loaded_vat":0}
        for r in self.db.rows("SELECT list_type,row_data FROM list_rows WHERE case_id=?",(case_id,)):
            d=json.loads(r["row_data"] or "{}")
            if r["list_type"]=="Satış Fatura Listesi":sums["sales_base"]+=float(money(d.get("base",0)));sums["sales_vat"]+=float(money(d.get("vat",0)))
            elif r["list_type"]=="İndirilecek KDV":sums["deductible_vat"]+=float(money(d.get("vat",0)))
            elif r["list_type"]=="Yüklenilen KDV":sums["loaded_vat"]+=float(money(d.get("vat",0)))
        results=reconcile_declaration(sums,declared)
        out.insert("end","\nBEYANNAME / LİSTE MUTABAKATI\n")
        for key,item in results.items():
            diff=item["difference"]
            shown="Beyanname tutarı girilmedi" if diff is None else f"Fark: {diff:,.2f} TL"
            out.insert("end",f"{item['label']}: {item['status']} — Liste: {item['list_total']} — {shown}\n")

    def create_counterparties_from_invoices(self,case_id):
        created=CounterpartService(self.db).create_from_invoice_sellers(case_id)
        messagebox.showinfo("Karşıt inceleme kayıtları",f"{len(created)} yeni firma takip kaydı oluşturuldu. Mevcut kayıtlar yinelenmedi.")
        self.show_counterparties()

    def show_counterparties(self):
        c=self.page("Karşıt İnceleme Takip Merkezi","Kapsam değerlendirmesi ve takip işlemleri ayrı tutulur. Mevzuat dayanağı doğrulanmadan otomatik kapsam sonucu verilmez.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=(12,0))
        var,mp=self.case_selector(bar)
        if not mp:return tk.Label(c,text="Önce iade dosyası oluşturun.",bg="white").pack(pady=20)
        ttk.Button(bar,text="＋ Karşıt İnceleme Kaydı",command=lambda:self.add_counterparty(mp[var.get()])).pack(side="left",padx=6)
        ttk.Button(bar,text="Görüşme / Evrak Ekle",command=lambda:self.add_counter_event(tv)).pack(side="left",padx=5)
        ttk.Button(bar,text="Fatura Satıcılarından Oluştur",command=lambda:self.create_counterparties_from_invoices(mp[var.get()])).pack(side="left",padx=5)
        ttk.Button(bar,text="Geçmişi Gör",command=lambda:self.show_counterparty_history(tv)).pack(side="left",padx=5)
        tv=self.tree(c,("id","company_name","taxpayer_id","scope_status","status","phone","updated_at"),
                     ("ID","Karşı Firma","VKN/TCKN","Mevzuat Kapsamı","Takip Durumu","Telefon","Son Güncelleme"))
        case_id = mp[var.get()]
        for r in self.db.rows("SELECT * FROM counterparties WHERE case_id=? ORDER BY id DESC",(case_id,)):
            tv.insert("","end",values=(r["id"],r["company_name"],r["taxpayer_id"],r["scope_status"],r["status"],r["phone"],r["updated_at"]))

    def show_counterparty_history(self,tv):
        sel=tv.selection()
        if not sel:return messagebox.showinfo("Seçim","Önce bir karşıt inceleme kaydı seçin.")
        rid=int(tv.item(sel[0],"values")[0])
        company=self.db.rows("SELECT company_name FROM counterparties WHERE id=?",(rid,))
        win=tk.Toplevel(self);win.title("Karşıt İnceleme Geçmişi");win.geometry("900x500")
        tk.Label(win,text=company[0]["company_name"] if company else "Firma",font=("Segoe UI",12,"bold")).pack(anchor="w",padx=14,pady=10)
        hist=self.db.rows("SELECT * FROM counterpart_events WHERE counterparty_id=? ORDER BY event_date DESC,id DESC",(rid,))
        tvh=self.tree(win,("event_date","event_type","note","document_path"),("Tarih","İşlem","Not / Açıklama","Belge yolu"),height=16)
        for h in hist:tvh.insert("","end",values=(h["event_date"],h["event_type"],h["note"],h["document_path"]))

    def add_counterparty(self,case_id):
        win=tk.Toplevel(self);win.title("Karşıt İnceleme Kaydı");win.geometry("520x500");win.transient(self);win.grab_set()
        fields={}
        for label,key in [("Karşı firma ünvanı","company"),("VKN / TCKN","taxid"),("İrtibat kişisi","contact"),("Telefon","phone"),("E-posta","email"),("Kapsam değerlendirme gerekçesi","reason"),("Bulgu / Sonuç","finding")]:
            tk.Label(win,text=label).pack(anchor="w",padx=18,pady=(9,2))
            e=tk.Entry(win);e.pack(fill="x",padx=18);fields[key]=e
        scope=tk.StringVar(value="Kontrol edilmeli")
        tk.Label(win,text="Mevzuat kapsam durumu").pack(anchor="w",padx=18,pady=(9,2))
        ttk.Combobox(win,textvariable=scope,values=["Kontrol edilmeli","Kapsamda","Kapsam dışı","İstisna değerlendirilecek","Tamamlandı"],state="readonly").pack(fill="x",padx=18)
        def save():
            if not fields["company"].get().strip():return messagebox.showwarning("Eksik bilgi","Firma ünvanı zorunludur.",parent=win)
            cur=self.db.execute("""INSERT INTO counterparties(case_id,taxpayer_id,company_name,contact_name,phone,email,scope_status,scope_reason,finding,created_at,updated_at)
                VALUES(?,?,?,?,?,?,?,?,?,?,?)""",(case_id,normalize_tax_id(fields["taxid"].get()),fields["company"].get().strip(),
                fields["contact"].get(),fields["phone"].get(),fields["email"].get(),scope.get(),fields["reason"].get(),fields["finding"].get(),now_text(),now_text()))
            self.db.audit("counterparty",cur.lastrowid,"create","",fields["company"].get())
            win.destroy();self.show_counterparties()
        ttk.Button(win,text="Kaydet",command=save,style="Accent.TButton").pack(pady=18)

    def add_counter_event(self,tv):
        sel=tv.selection()
        if not sel:return messagebox.showinfo("Seçim","Önce bir karşıt inceleme kaydı seçin.")
        rid=int(tv.item(sel[0],"values")[0])
        win=tk.Toplevel(self);win.title("Görüşme / Evrak / Takip Kaydı");win.geometry("520x390");win.transient(self);win.grab_set()
        tk.Label(win,text="İşlem türü").pack(anchor="w",padx=16,pady=(15,2))
        typ=ttk.Combobox(win,values=["Telefon görüşmesi","E-posta","Evrak talebi","Evrak alındı","Yerinde inceleme","Diğer"],state="readonly");typ.set("Telefon görüşmesi");typ.pack(fill="x",padx=16)
        tk.Label(win,text="Tarih (YYYY-AA-GG)").pack(anchor="w",padx=16,pady=(10,2))
        dt=tk.Entry(win);dt.insert(0,date.today().isoformat());dt.pack(fill="x",padx=16)
        tk.Label(win,text="Görüşme notu / açıklama").pack(anchor="w",padx=16,pady=(10,2))
        note=tk.Text(win,height=5);note.pack(fill="both",expand=True,padx=16)
        tk.Label(win,text="Yeni takip durumu").pack(anchor="w",padx=16,pady=(8,2))
        status=ttk.Combobox(win,values=["Bekliyor","Arandı/Ulaşılamadı","Görüşüldü","Evrak Bekleniyor","Evrak Alındı","Tamamlandı","Sonuçlandırılamadı","Eksik Bilgi","Açıklama Gerekli","Olumsuz Bulgu","Kapsam Dışı"],state="readonly")
        status.set("Görüşüldü");status.pack(fill="x",padx=16)
        doc=tk.StringVar()
        def choose_doc():
            p=filedialog.askopenfilename(title="Karşıt inceleme belgesi seç")
            if p:doc.set(p);doc_label.config(text=p)
        ttk.Button(win,text="Belge Ekle / Seç",command=choose_doc).pack(anchor="w",padx=16,pady=6)
        doc_label=tk.Label(win,text="",anchor="w",wraplength=460);doc_label.pack(fill="x",padx=16)
        def save():
            try:date.fromisoformat(dt.get())
            except ValueError:return messagebox.showerror("Tarih","Tarihi YYYY-AA-GG girin.",parent=win)
            try:CounterpartService(self.db).add_event(rid,dt.get(),typ.get(),note.get("1.0","end").strip(),doc.get(),status.get())
            except Exception as ex:return messagebox.showerror("Kayıt hatası",str(ex),parent=win)
            win.destroy();messagebox.showinfo("Kaydedildi","Faaliyet, belge yolu ve takip durumu kaydedildi.")
        ttk.Button(win,text="Kaydet",command=save,style="Accent.TButton").pack(pady=12)

    def show_rules(self):
        c=self.page("Mevzuat ve Kural Kütüphanesi","Her kuralın resmî kaynağı, yürürlük aralığı ve doğrulama durumu kaydedilir. Doğrulanmamış kayıtlar otomatik karar üretmez.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=(12,0))
        ttk.Button(bar,text="＋ Mevzuat Kuralı Ekle",command=self.add_rule).pack(side="left")
        ttk.Button(bar,text="＋ Liste Gereksinimi Tanımla",command=self.add_list_requirement).pack(side="left",padx=6)
        tv=self.tree(c,("id","title","refund_type","rule_category","valid_from","valid_to","verification_status"),
                     ("ID","Kural / Başlık","İade Türü","Kategori","Yürürlük Başlangıcı","Yürürlük Sonu","Doğrulama"))
        for r in self.db.rows("SELECT * FROM legal_rules ORDER BY id DESC"):
            tv.insert("","end",values=(r["id"],r["title"],r["refund_type"],r["rule_category"],r["valid_from"],r["valid_to"],r["verification_status"]))

    def add_list_requirement(self):
        win=tk.Toplevel(self);win.title("İade Türüne Göre Liste Gereksinimi");win.geometry("600x500");win.transient(self);win.grab_set()
        fields={}
        for label,key,default in [("İade türü (Genel veya dosyadaki tam tür)","type","Genel"),
            ("Liste adı","list",""),("Resmî kaynak adı","source","KDV Genel Uygulama Tebliği"),
            ("Resmî kaynak URL","url",""),("Yürürlük başlangıcı (YYYY-AA-GG)","from",""),
            ("Yürürlük sonu (boş = devam ediyor)","to","")]:
            tk.Label(win,text=label).pack(anchor="w",padx=18,pady=(9,2))
            e=tk.Entry(win);e.pack(fill="x",padx=18);e.insert(0,default);fields[key]=e
        status=ttk.Combobox(win,values=["Kontrol edilmeli","Resmî kaynakla doğrulandı"],state="readonly")
        status.set("Kontrol edilmeli");status.pack(fill="x",padx=18,pady=10)
        def save():
            vals={k:e.get().strip() for k,e in fields.items()}
            if not all(vals[k] for k in ("type","list","source","url","from")):
                return messagebox.showwarning("Eksik bilgi","İade türü, liste, kaynak, URL ve yürürlük başlangıcı zorunludur.",parent=win)
            try:
                date.fromisoformat(vals["from"])
                if vals["to"]:date.fromisoformat(vals["to"])
            except ValueError:return messagebox.showerror("Tarih","Tarihleri YYYY-AA-GG biçiminde girin.",parent=win)
            if status.get()=="Resmî kaynakla doğrulandı" and not vals["url"].startswith("https://"):
                return messagebox.showwarning("Kaynak","Doğrulanmış kural için HTTPS kaynak adresi gerekir.",parent=win)
            self.db.execute("""INSERT INTO list_requirements(refund_type,list_type,source_name,source_url,valid_from,valid_to,verification_status,created_at)
                VALUES(?,?,?,?,?,?,?,?)""",(vals["type"],vals["list"],vals["source"],vals["url"],vals["from"],vals["to"],status.get(),now_text()))
            win.destroy();self.show_rules()
        ttk.Button(win,text="Kaydet",command=save,style="Accent.TButton").pack(pady=15)

    def add_rule(self):
        win=tk.Toplevel(self);win.title("Mevzuat Kuralı");win.geometry("650x680");win.transient(self);win.grab_set()
        fields={}
        for label,key in [("Kural başlığı","title"),("İade türü (Genel veya tür adı)","type"),("Kural kategorisi","category"),
                          ("Yürürlük başlangıcı (YYYY-AA-GG)","from"),("Yürürlük sonu (boş bırakılabilir)","to"),
                          ("Resmî kaynak adı","source"),("Resmî kaynak URL","url"),("Doğrulayan kişi","verifier")]:
            tk.Label(win,text=label).pack(anchor="w",padx=18,pady=(8,2))
            e=tk.Entry(win);e.pack(fill="x",padx=18);fields[key]=e
        tk.Label(win,text="Kural açıklaması / koşullar").pack(anchor="w",padx=18,pady=(8,2))
        body=tk.Text(win,height=5);body.pack(fill="both",expand=True,padx=18)
        tk.Label(win,text='Koşul JSON (ör. {"iade_turu":"İhracat"}). Bilinmeyen olgular otomatik onaylanmaz.').pack(anchor="w",padx=18,pady=(8,2))
        condition_box=tk.Text(win,height=3);condition_box.pack(fill="x",padx=18);condition_box.insert("1.0","{}")
        tk.Label(win,text="Doğrulama durumu").pack(anchor="w",padx=18,pady=(8,2))
        status=ttk.Combobox(win,values=["Doğrulama bekliyor","Resmî kaynakla doğrulandı","Yürürlükten kalktı","İnceleme gerekli"],state="readonly");status.set("Doğrulama bekliyor");status.pack(fill="x",padx=18)
        def save():
            if not fields["title"].get().strip() or not fields["category"].get().strip() or not body.get("1.0","end").strip():
                return messagebox.showwarning("Eksik bilgi","Başlık, kategori ve kural açıklaması zorunludur.",parent=win)
            vf=fields["from"].get().strip();vt=fields["to"].get().strip()
            for d in (vf,vt):
                if d:
                    try:date.fromisoformat(d)
                    except ValueError:return messagebox.showerror("Tarih","Yürürlük tarihlerini YYYY-AA-GG girin.",parent=win)
            if status.get()=="Resmî kaynakla doğrulandı" and (not fields["source"].get().strip() or not fields["url"].get().strip() or not fields["verifier"].get().strip()):
                return messagebox.showwarning("Dayanak gerekli","Doğrulanmış olarak işaretlemek için kaynak adı, URL ve doğrulayan kişi girilmelidir.",parent=win)
            try:conditions=json.loads(condition_box.get("1.0","end").strip() or "{}")
            except Exception as ex:return messagebox.showerror("Koşul JSON hatası",str(ex),parent=win)
            if not isinstance(conditions,dict):return messagebox.showerror("Koşul biçimi","Koşullar JSON nesnesi olmalıdır.",parent=win)
            self.db.execute("""INSERT INTO legal_rules(title,refund_type,rule_category,rule_text,source_name,source_url,valid_from,valid_to,verification_status,verified_by,verified_at,created_at,conditions_json)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",(fields["title"].get(),fields["type"].get() or "Genel",fields["category"].get(),body.get("1.0","end").strip(),
                fields["source"].get(),fields["url"].get(),vf,vt,status.get(),fields["verifier"].get(),now_text() if status.get()=="Resmî kaynakla doğrulandı" else "",now_text(),json.dumps(conditions,ensure_ascii=False)))
            win.destroy();self.show_rules()
        ttk.Button(win,text="Kuralı Kaydet",command=save,style="Accent.TButton").pack(pady=14)

    def show_controls(self):
        c=self.page("Kontrol Merkezi","Bu sürüm temel veri bütünlüğü kontrollerini yapar. Mevzuat koşulları yalnızca doğrulanmış kural kayıtları üzerinden değerlendirilecektir.")
        if c is None:return
        bar=tk.Frame(c,bg="white");bar.pack(fill="x",padx=14,pady=14)
        var,mp=self.case_selector(bar)
        if not mp:return tk.Label(c,text="Kontrol için önce iade dosyası oluşturun.",bg="white").pack(pady=20)
        out=tk.Text(c,wrap="word",font=("Consolas",9),bg="#fbfcfd",relief="flat")
        out.pack(fill="both",expand=True,padx=14,pady=(0,14))
        def run():
            case_id=mp[var.get()];out.delete("1.0","end")
            case=self.db.rows("SELECT * FROM refund_cases WHERE id=?",(case_id,))[0]
            invoices=self.db.rows("SELECT * FROM invoices WHERE case_id=?",(case_id,))
            out.insert("end",f"DOSYA: {case['title']}\nDÖNEM: {case['period_start']} - {case['period_end']}\n\n")
            warnings=0
            for inv in invoices:
                missing=[]
                for key,label in [("invoice_no","Fatura no"),("invoice_date","Fatura tarihi"),("seller_tax_id","Satıcı VKN/TCKN")]:
                    if not inv[key]:missing.append(label)
                if missing:
                    warnings+=1;out.insert("end",f"İNCELE: {inv['source_file']} — Eksik: {', '.join(missing)}\n")
                if inv["invoice_date"]:
                    try:
                        d=date.fromisoformat(inv["invoice_date"][:10])
                        if not (date.fromisoformat(case["period_start"])<=d<=date.fromisoformat(case["period_end"])):
                            warnings+=1;out.insert("end",f"DÖNEM DIŞI OLABİLİR: {inv['invoice_no']} — {inv['invoice_date']}\n")
                    except Exception:
                        warnings+=1;out.insert("end",f"TARİH BİÇİMİ İNCELENSİN: {inv['invoice_no']} — {inv['invoice_date']}\n")
            rules=self.db.rows("SELECT * FROM legal_rules WHERE refund_type IN ('Genel',?)",(case["refund_type"],))
            out.insert("end",f"\nFatura sayısı: {len(invoices)}\nTemel veri uyarısı: {warnings}\n")
            evaluated=[]
            for rule in rules:
                try:
                    obj=LegalRule(rule["id"],rule["title"],rule["refund_type"],rule["rule_category"],rule["rule_text"],
                        rule["source_name"],rule["source_url"],rule["valid_from"],rule["valid_to"],
                        rule["verification_status"],json.loads(rule["conditions_json"] or "{}"))
                    result=evaluate_rule(obj,case["refund_type"],case["period_start"],case["period_end"],{"iade_turu":case["refund_type"]})
                    evaluated.append(result)
                    out.insert("end",f"MEVZUAT: {rule['title']} — {result.status}: {result.reason}\n")
                except Exception as ex:out.insert("end",f"MEVZUAT KURALI İNCELENMELİ: {rule['title']} — {ex}\n")
            if not evaluated or all(x.status!="Uygulanabilir" for x in evaluated):
                out.insert("end","\nMEVZUAT SONUCU: KONTROL EDİLMELİ — Bu dönem ve iade türü için uygulanabilirliği doğrulanmış yeterli kural yok.\n")
            self.run_declaration_reconciliation(case_id,out)
            out.insert("end","\nNot: Bu kontrol ekranı tek başına iade uygunluk raporu veya YMM tasdik sonucu değildir.\n")
        ttk.Button(bar,text="Beyanname Tutarlarını Gir",command=lambda:self.capture_declaration(mp[var.get()])).pack(side="left",padx=6)
        ttk.Button(bar,text="Kontrolleri Çalıştır",command=run,style="Accent.TButton").pack(side="left",padx=6)

    def show_reports(self):
        c=self.page("Raporlama / Dışa Aktarım","Dosya bazlı özetler ve Excel dışa aktarma.")
        if c is None:return
        var,mp=self.case_selector(c)
        if not mp:return tk.Label(c,text="Önce iade dosyası oluşturun.",bg="white").pack(pady=20)
        out=tk.Text(c,height=18,wrap="word",bg="#fbfcfd",relief="flat");out.pack(fill="both",expand=True,padx=16,pady=12)
        def report():
            cid=mp[var.get()];case=self.db.rows("SELECT * FROM refund_cases WHERE id=?",(cid,))[0]
            n=self.db.rows("SELECT COUNT(*) n FROM invoices WHERE case_id=?",(cid,))[0]["n"]
            cp=self.db.rows("SELECT COUNT(*) n FROM counterparties WHERE case_id=?",(cid,))[0]["n"]
            out.delete("1.0","end");out.insert("end",f"{case['title']}\nİade türü: {case['refund_type']}\nDönem: {case['period_start']} - {case['period_end']}\nFatura: {n}\nKarşıt inceleme kaydı: {cp}\nArşiv: {case['archive_path']}\n")
        ttk.Button(c,text="Dosya Özetini Oluştur",command=report).pack(anchor="w",padx=16,pady=10)

    def show_backup(self):
        c=self.page("Yedekleme / Geri Yükleme","Veritabanı yedeği kullanıcı tarafından başlatılır. Yedekleri güvenli bir konumda saklayın.")
        if c is None:return
        ttk.Button(c,text="Arşiv Ana Klasörünü Seç",command=self.choose_archive_root).pack(anchor="w",padx=20,pady=(18,6))
        ttk.Button(c,text="Şimdi Yedek Al",command=self.backup,style="Accent.TButton").pack(anchor="w",padx=20,pady=6)
        ttk.Button(c,text="Yedekten Geri Yükle",command=self.restore).pack(anchor="w",padx=20,pady=6)
        setting=self.db.rows("SELECT value FROM app_settings WHERE key='archive_root'")
        tk.Label(c,text=f"Arşiv kökü: {setting[0]['value'] if setting else APP_DIR/'Arsiv'}\nVeritabanı: {DB_PATH}",
            bg="white",fg=COLORS["muted"],justify="left").pack(anchor="w",padx=20,pady=15)

    def choose_archive_root(self):
        path=filedialog.askdirectory(title="Mükellef ve iade dosyası arşiv ana klasörünü seçin")
        if not path:return
        Path(path).mkdir(parents=True,exist_ok=True)
        self.db.execute("INSERT INTO app_settings(key,value) VALUES('archive_root',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(path,))
        messagebox.showinfo("Arşiv klasörü",f"Yeni arşiv kökü kaydedildi:\n{path}")

    def backup(self):
        target=filedialog.asksaveasfilename(defaultextension=".db",initialdir=str(BACKUP_DIR),initialfile=f"kdv_iade_yedek_{datetime.now():%Y%m%d_%H%M%S}.db",filetypes=[("SQLite","*.db")])
        if not target:return
        try:
            self.db.conn.commit()
            dest=sqlite3.connect(target)
            self.db.conn.backup(dest);dest.close()
            messagebox.showinfo("Yedek alındı",f"Veritabanı yedeği oluşturuldu:\n{target}")
        except Exception as ex:messagebox.showerror("Yedekleme hatası",str(ex))

    def restore(self):
        path=filedialog.askopenfilename(filetypes=[("SQLite yedek","*.db")])
        if not path:return
        if not messagebox.askyesno("Geri yükleme","Mevcut veritabanı, seçilen yedekle değiştirilecek. Önce mevcut verinin yedeği alınacak. Devam edilsin mi?"):return
        temp=DB_PATH.with_suffix(".restore.tmp")
        safety=BACKUP_DIR/f"onceki_veri_{datetime.now():%Y%m%d_%H%M%S}.db"
        try:
            check=sqlite3.connect(str(path))
            integrity=check.execute("PRAGMA integrity_check").fetchone()[0]
            check.close()
            if integrity!="ok":raise ValueError("Seçilen yedek SQLite bütünlük kontrolünden geçmedi.")
            shutil.copy2(DB_PATH,safety)
            source=sqlite3.connect(str(path));dest=sqlite3.connect(str(temp))
            source.backup(dest);dest.close();source.close()
            verify=sqlite3.connect(str(temp));integrity=verify.execute("PRAGMA integrity_check").fetchone()[0];verify.close()
            if integrity!="ok":raise ValueError("Geri yükleme geçici dosyası doğrulanamadı.")
            self.db.close()
            os.replace(temp,DB_PATH)
            self.db=Database()
            messagebox.showinfo("Geri yüklendi",f"Yedek veritabanı yüklendi. Önceki veri ayrıca saklandı:\n{safety}")
            self.show_dashboard()
        except Exception as ex:
            try:
                if temp.exists():temp.unlink()
            except Exception:pass
            try:self.db=Database()
            except Exception:pass
            messagebox.showerror("Geri yükleme hatası",str(ex))

    def on_close(self):
        if self.dirty:
            choice=messagebox.askyesnocancel("Kaydedilmemiş değişiklikler","Değişiklikler kaydedilsin mi?")
            if choice is None:return
            if choice and not self.save_current_grid():return
        try:self.db.close()
        except Exception:pass
        self.destroy()

if __name__ == "__main__":
    app=KdvApp()
    app.mainloop()

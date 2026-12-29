# -*- coding: utf-8 -*-
"""KDV İADE ASİSTANI - yerel masaüstü başlangıç uygulaması.
Python 3.10+ | SQLite | Tkinter
Bu sürüm: mükellef/dosya arşivi, aylık klasörleme, XML/PDF aktarımı,
Excel şablon envanteri, düzenlenebilir fatura tablosu ve temel Excel çıktısı.
Resmî GİB format eşleştirmeleri kullanıcı şablonlarıyla ayrıca doğrulanmalıdır.
"""
from __future__ import annotations
import os, re, sqlite3, shutil, uuid, traceback
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import xml.etree.ElementTree as ET

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "data" / "kdv_iade.db"
DB_PATH.parent.mkdir(parents=True, exist_ok=True)
DEFAULT_ARCHIVE = APP_DIR / "KDV_IADE_ARSIVI"

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    Workbook = load_workbook = None
try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None


def clean_name(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*]', '-', str(value or '').strip())
    return re.sub(r'\s+', ' ', value)[:90] or 'ISIMSIZ'


def local_name(tag: str) -> str:
    return tag.split('}')[-1].lower()


def text_of(node, names):
    names = {x.lower() for x in names}
    for child in node.iter():
        if local_name(child.tag) in names and child.text and child.text.strip():
            return child.text.strip()
    return ''


class Store:
    def __init__(self):
        self.db = sqlite3.connect(DB_PATH)
        self.db.row_factory = sqlite3.Row
        self.db.execute('PRAGMA foreign_keys=ON')
        self.init_db()

    def init_db(self):
        self.db.executescript('''
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS taxpayers(
          id INTEGER PRIMARY KEY AUTOINCREMENT, folder_no INTEGER UNIQUE NOT NULL,
          name TEXT NOT NULL, tax_id TEXT DEFAULT '', tax_office TEXT DEFAULT '',
          phone TEXT DEFAULT '', created_at TEXT NOT NULL, active INTEGER DEFAULT 1);
        CREATE TABLE IF NOT EXISTS cases(
          id INTEGER PRIMARY KEY AUTOINCREMENT, taxpayer_id INTEGER NOT NULL,
          case_no INTEGER NOT NULL, title TEXT NOT NULL, refund_type TEXT DEFAULT '',
          start_date TEXT NOT NULL, end_date TEXT NOT NULL, created_at TEXT NOT NULL,
          folder_path TEXT NOT NULL, FOREIGN KEY(taxpayer_id) REFERENCES taxpayers(id));
        CREATE TABLE IF NOT EXISTS invoices(
          id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER NOT NULL,
          invoice_date TEXT DEFAULT '', invoice_no TEXT DEFAULT '', ettn TEXT DEFAULT '',
          seller TEXT DEFAULT '', seller_tax_id TEXT DEFAULT '', buyer TEXT DEFAULT '',
          description TEXT DEFAULT '', quantity TEXT DEFAULT '', unit TEXT DEFAULT '',
          matrah TEXT DEFAULT '', vat_rate TEXT DEFAULT '', vat_amount TEXT DEFAULT '',
          payable TEXT DEFAULT '', source_file TEXT DEFAULT '', notes TEXT DEFAULT '',
          active INTEGER DEFAULT 1, created_at TEXT NOT NULL,
          FOREIGN KEY(case_id) REFERENCES cases(id));
        CREATE UNIQUE INDEX IF NOT EXISTS ux_invoice_ettn ON invoices(case_id, ettn) WHERE ettn<>'' AND active=1;
        CREATE TABLE IF NOT EXISTS templates(
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, file_path TEXT NOT NULL,
          sheet_name TEXT NOT NULL, header_row INTEGER NOT NULL, headers TEXT NOT NULL,
          list_type TEXT DEFAULT '', added_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS counter_checks(
          id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER NOT NULL,
          company TEXT NOT NULL, tax_id TEXT DEFAULT '', contact TEXT DEFAULT '',
          phone TEXT DEFAULT '', status TEXT DEFAULT 'Bekliyor', next_date TEXT DEFAULT '',
          FOREIGN KEY(case_id) REFERENCES cases(id));
        CREATE TABLE IF NOT EXISTS contact_logs(
          id INTEGER PRIMARY KEY AUTOINCREMENT, check_id INTEGER NOT NULL,
          contact_date TEXT NOT NULL, note TEXT NOT NULL, result TEXT DEFAULT '',
          FOREIGN KEY(check_id) REFERENCES counter_checks(id));
        ''')
        self.db.execute("INSERT OR IGNORE INTO settings(key,value) VALUES('archive_root',?)", (str(DEFAULT_ARCHIVE),))
        self.db.commit()

    def setting(self, key):
        r = self.db.execute('SELECT value FROM settings WHERE key=?', (key,)).fetchone()
        return r['value'] if r else ''

    def set_setting(self, key, value):
        self.db.execute('INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value', (key, str(value)))
        self.db.commit()

    def taxpayers(self):
        return self.db.execute('SELECT * FROM taxpayers WHERE active=1 ORDER BY folder_no').fetchall()

    def cases(self, taxpayer_id=None):
        if taxpayer_id:
            return self.db.execute('SELECT c.*,t.name taxpayer FROM cases c JOIN taxpayers t ON t.id=c.taxpayer_id WHERE taxpayer_id=? ORDER BY c.id DESC',(taxpayer_id,)).fetchall()
        return self.db.execute('SELECT c.*,t.name taxpayer FROM cases c JOIN taxpayers t ON t.id=c.taxpayer_id ORDER BY c.id DESC').fetchall()

    def invoices(self, case_id):
        return self.db.execute('SELECT * FROM invoices WHERE case_id=? AND active=1 ORDER BY id',(case_id,)).fetchall()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('KDV İADE ASİSTANI')
        self.geometry('1450x850')
        self.minsize(1100, 650)
        self.store = Store()
        self.current_case = None
        self.current_taxpayer = None
        self._style()
        self._build()
        self.refresh_all()

    def _style(self):
        s=ttk.Style(self)
        try: s.theme_use('clam')
        except Exception: pass
        self.configure(bg='#17191d')
        s.configure('TFrame',background='#202329')
        s.configure('TLabel',background='#202329',foreground='#f0f0f0',font=('Segoe UI',10))
        s.configure('Header.TLabel',font=('Segoe UI',18,'bold'),foreground='#ffad32')
        s.configure('TButton',font=('Segoe UI',10),padding=7)
        s.configure('Treeview',font=('Segoe UI',9),rowheight=27,background='#f4f4f4',fieldbackground='#f4f4f4',foreground='#171717')
        s.configure('Treeview.Heading',font=('Segoe UI',9,'bold'))

    def _build(self):
        top=ttk.Frame(self); top.pack(fill='x',padx=12,pady=10)
        ttk.Label(top,text='KDV İADE ASİSTANI',style='Header.TLabel').pack(side='left')
        ttk.Button(top,text='Arşiv klasörünü seç',command=self.choose_archive).pack(side='right',padx=4)
        ttk.Button(top,text='Yedek al',command=self.backup).pack(side='right',padx=4)
        body=ttk.Frame(self); body.pack(fill='both',expand=True,padx=12,pady=(0,12))
        nav=ttk.Frame(body,width=210); nav.pack(side='left',fill='y',padx=(0,10)); nav.pack_propagate(False)
        for label,cmd in [('Mükellefler',self.show_taxpayers),('İade Dosyaları',self.show_cases),('Fatura Listesi',self.show_invoices),('Karşıt İnceleme',self.show_counter),('Liste Formatları',self.show_templates),('Kontrol Merkezi',self.show_checks)]:
            ttk.Button(nav,text=label,command=cmd).pack(fill='x',pady=4)
        self.main=ttk.Frame(body); self.main.pack(side='left',fill='both',expand=True)
        self.status=tk.StringVar(value='Hazır')
        ttk.Label(self,textvariable=self.status,anchor='w').pack(fill='x',side='bottom',padx=12,pady=5)

    def clear(self):
        for w in self.main.winfo_children(): w.destroy()

    def heading(self,title,actions=()):
        bar=ttk.Frame(self.main); bar.pack(fill='x',pady=(0,8))
        ttk.Label(bar,text=title,style='Header.TLabel').pack(side='left')
        for label,cmd in actions: ttk.Button(bar,text=label,command=cmd).pack(side='right',padx=3)

    def refresh_all(self): self.show_taxpayers()

    def show_taxpayers(self):
        self.clear(); self.heading('Mükellefler', [('Yeni mükellef',self.add_taxpayer),('Pasife al',self.deactivate_taxpayer)])
        cols=('folder_no','name','tax_id','tax_office','phone')
        self.tax_tree=ttk.Treeview(self.main,columns=cols,show='headings')
        for c,t,w in [('folder_no','No',65),('name','Mükellef unvanı',360),('tax_id','VKN / TCKN',150),('tax_office','Vergi dairesi',220),('phone','Telefon',150)]: self.tax_tree.heading(c,text=t); self.tax_tree.column(c,width=w)
        self.tax_tree.pack(fill='both',expand=True)
        for r in self.store.taxpayers(): self.tax_tree.insert('', 'end', iid=str(r['id']), values=(f"{r['folder_no']:02d}",r['name'],r['tax_id'],r['tax_office'],r['phone']))
        self.tax_tree.bind('<Double-1>',lambda e:self.show_cases())

    def add_taxpayer(self):
        name=simpledialog.askstring('Yeni mükellef','Mükellef unvanı:',parent=self)
        if not name or not name.strip(): return
        tax=simpledialog.askstring('VKN/TCKN','Vergi kimlik / T.C. kimlik numarası:',parent=self) or ''
        office=simpledialog.askstring('Vergi dairesi','Vergi dairesi:',parent=self) or ''
        phone=simpledialog.askstring('Telefon','Telefon:',parent=self) or ''
        root=Path(self.store.setting('archive_root')); root.mkdir(parents=True,exist_ok=True)
        no=self.store.db.execute('SELECT COALESCE(MAX(folder_no),0)+1 n FROM taxpayers').fetchone()['n']
        folder=root/f'{no:02d} - {clean_name(name)}'; folder.mkdir(parents=True,exist_ok=False)
        self.store.db.execute('INSERT INTO taxpayers(folder_no,name,tax_id,tax_office,phone,created_at) VALUES(?,?,?,?,?,?)',(no,name.strip(),tax,office,phone,datetime.now().isoformat(timespec='seconds'))); self.store.db.commit()
        self.show_taxpayers()

    def selected_taxpayer(self):
        if not hasattr(self,'tax_tree'): return None
        sel=self.tax_tree.selection()
        if not sel: messagebox.showinfo('Seçim','Önce bir mükellef seç.'); return None
        return self.store.db.execute('SELECT * FROM taxpayers WHERE id=?',(int(sel[0]),)).fetchone()

    def deactivate_taxpayer(self):
        r=self.selected_taxpayer()
        if r and messagebox.askyesno('Onay','Mükellef pasife alınsın mı? Arşiv klasörü silinmez.'):
            self.store.db.execute('UPDATE taxpayers SET active=0 WHERE id=?',(r['id'],)); self.store.db.commit(); self.show_taxpayers()

    def show_cases(self):
        self.clear(); self.heading('İade Dosyaları',[('Yeni iade dosyası',self.add_case),('Fatura listesine git',self.show_invoices)])
        cols=('id','taxpayer','title','refund_type','start_date','end_date','folder_path')
        self.case_tree=ttk.Treeview(self.main,columns=cols,show='headings')
        labels=['ID','Mükellef','Dosya adı','İade türü','Başlangıç','Bitiş','Arşiv yolu']; widths=[55,210,230,160,100,100,380]
        for c,t,w in zip(cols,labels,widths): self.case_tree.heading(c,text=t); self.case_tree.column(c,width=w)
        self.case_tree.pack(fill='both',expand=True)
        for r in self.store.cases(): self.case_tree.insert('','end',iid=str(r['id']),values=(r['id'],r['taxpayer'],r['title'],r['refund_type'],r['start_date'],r['end_date'],r['folder_path']))
        self.case_tree.bind('<<TreeviewSelect>>',self.case_selected)

    def case_selected(self,event=None):
        if self.case_tree.selection():
            self.current_case=self.store.db.execute('SELECT * FROM cases WHERE id=?',(int(self.case_tree.selection()[0]),)).fetchone()
            self.status.set(f"Aktif dosya: {self.current_case['title']}")

    def add_case(self):
        rows=self.store.taxpayers()
        if not rows: messagebox.showwarning('Mükellef yok','Önce mükellef oluştur.'); return
        win=tk.Toplevel(self); win.title('Yeni iade dosyası'); win.geometry('480x360'); win.transient(self); win.grab_set()
        ttk.Label(win,text='Mükellef').pack(anchor='w',padx=15,pady=(15,2))
        names=[f"{r['folder_no']:02d} - {r['name']}" for r in rows]; cb=ttk.Combobox(win,values=names,state='readonly'); cb.current(0); cb.pack(fill='x',padx=15)
        fields=[]
        for label,default in [('Dosya adı','2026 6 Aylık İade Dosyası'),('İade türü','İndirimli oran'),('Başlangıç (YYYY-AA-GG)','2026-01-01'),('Bitiş (YYYY-AA-GG)','2026-06-30')]:
            ttk.Label(win,text=label).pack(anchor='w',padx=15,pady=(8,1)); e=ttk.Entry(win); e.insert(0,default); e.pack(fill='x',padx=15); fields.append(e)
        def save():
            try:
                title,kind,start,end=[x.get().strip() for x in fields]
                datetime.strptime(start,'%Y-%m-%d'); datetime.strptime(end,'%Y-%m-%d')
                if start>end: raise ValueError('Başlangıç tarihi bitişten sonra olamaz.')
                taxpayer=rows[cb.current()]
                case_no=self.store.db.execute('SELECT COALESCE(MAX(case_no),0)+1 n FROM cases WHERE taxpayer_id=?',(taxpayer['id'],)).fetchone()['n']
                root=Path(self.store.setting('archive_root'))
                taxpayer_folder=root/f"{taxpayer['folder_no']:02d} - {clean_name(taxpayer['name'])}"
                taxpayer_folder.mkdir(parents=True,exist_ok=True)
                case_folder=taxpayer_folder/f'{case_no:02d} - {clean_name(title)}'; case_folder.mkdir(parents=True,exist_ok=False)
                d1=datetime.strptime(start,'%Y-%m-%d'); d2=datetime.strptime(end,'%Y-%m-%d')
                months=[]; y,m=d1.year,d1.month
                while (y,m)<=(d2.year,d2.month):
                    months.append((y,m)); m+=1
                    if m==13: y+=1; m=1
                for i,(yy,mm) in enumerate(months,1):
                    month_name=['','OCAK','ŞUBAT','MART','NİSAN','MAYIS','HAZİRAN','TEMMUZ','AĞUSTOS','EYLÜL','EKİM','KASIM','ARALIK'][mm]
                    (case_folder/f'{i:02d} - {month_name} {yy}').mkdir(exist_ok=True)
                self.store.db.execute('INSERT INTO cases(taxpayer_id,case_no,title,refund_type,start_date,end_date,created_at,folder_path) VALUES(?,?,?,?,?,?,?,?)',(taxpayer['id'],case_no,title,kind,start,end,datetime.now().isoformat(timespec='seconds'),str(case_folder))); self.store.db.commit()
                win.destroy(); self.show_cases()
            except Exception as ex: messagebox.showerror('Hata',str(ex),parent=win)
        ttk.Button(win,text='Dosyayı oluştur ve ay klasörlerini hazırla',command=save).pack(pady=18)

    def require_case(self):
        if self.current_case: return self.current_case
        if hasattr(self,'case_tree') and self.case_tree.selection(): self.case_selected()
        if not self.current_case:
            messagebox.showinfo('İade dosyası seç','Önce İade Dosyaları bölümünden bir dosya seç.'); return None
        return self.current_case

    def show_invoices(self):
        self.clear(); self.heading('Fatura Listesi',[('XML/PDF klasörü aktar',self.import_folder),('Satır ekle',self.add_invoice),('Seçili satırı sil',self.delete_invoice),('Excel dışa aktar',self.export_invoices)])
        cases=self.store.cases()
        bar=ttk.Frame(self.main); bar.pack(fill='x',pady=4)
        self.case_combo=ttk.Combobox(bar,state='readonly',width=90,values=[f"{r['id']} | {r['taxpayer']} | {r['title']}" for r in cases]); self.case_rows=cases
        if cases:
            idx=next((i for i,r in enumerate(cases) if self.current_case and r['id']==self.current_case['id']),0); self.case_combo.current(idx); self.current_case=cases[idx]
        self.case_combo.pack(side='left'); self.case_combo.bind('<<ComboboxSelected>>',self.change_case)
        cols=('invoice_date','invoice_no','ettn','seller','seller_tax_id','description','matrah','vat_rate','vat_amount','payable','notes')
        self.inv_tree=ttk.Treeview(self.main,columns=cols,show='headings')
        titles=['Tarih','Fatura No','ETTN','Satıcı','VKN/TCKN','Mal/Hizmet Açıklaması','Matrah','KDV %','KDV Tutarı','Ödenecek Tutar','Karalama / Not']
        widths=[95,145,210,190,110,330,100,65,100,110,180]
        for c,t,w in zip(cols,titles,widths): self.inv_tree.heading(c,text=t); self.inv_tree.column(c,width=w,stretch=True)
        self.inv_tree.pack(fill='both',expand=True)
        self.inv_tree.bind('<Double-1>',self.edit_cell)
        self.refresh_invoices()
        ttk.Label(self.main,text='Not: “Karalama / Not” uygulama içinde tutulur; resmî Excel çıktısına aktarılmaz.').pack(anchor='w',pady=5)

    def change_case(self,event=None):
        i=self.case_combo.current()
        if i>=0: self.current_case=self.case_rows[i]; self.refresh_invoices()

    def refresh_invoices(self):
        if not hasattr(self,'inv_tree'): return
        self.inv_tree.delete(*self.inv_tree.get_children())
        if not self.current_case: return
        for r in self.store.invoices(self.current_case['id']):
            self.inv_tree.insert('','end',iid=str(r['id']),values=tuple(r[c] or '' for c in ('invoice_date','invoice_no','ettn','seller','seller_tax_id','description','matrah','vat_rate','vat_amount','payable','notes')))

    def add_invoice(self):
        case=self.require_case()
        if not case: return
        self.store.db.execute('INSERT INTO invoices(case_id,created_at) VALUES(?,?)',(case['id'],datetime.now().isoformat(timespec='seconds'))); self.store.db.commit(); self.refresh_invoices()

    def edit_cell(self,event):
        item=self.inv_tree.identify_row(event.y); col=self.inv_tree.identify_column(event.x)
        if not item or not col: return
        idx=int(col[1:])-1; columns=('invoice_date','invoice_no','ettn','seller','seller_tax_id','description','matrah','vat_rate','vat_amount','payable','notes')
        old=self.inv_tree.item(item,'values')[idx]
        value=simpledialog.askstring('Hücreyi düzenle',f'{self.inv_tree.heading(col,"text")}:',initialvalue=old,parent=self)
        if value is None: return
        try:
            self.store.db.execute(f'UPDATE invoices SET {columns[idx]}=? WHERE id=?',(value,int(item))); self.store.db.commit(); self.refresh_invoices()
        except sqlite3.IntegrityError: messagebox.showwarning('Mükerrer ETTN','Bu ETTN aynı dosyada zaten kayıtlı.')

    def delete_invoice(self):
        if not hasattr(self,'inv_tree') or not self.inv_tree.selection(): return
        if messagebox.askyesno('Onay','Seçili fatura satırı arşivlenecek. Devam edilsin mi?'):
            self.store.db.execute('UPDATE invoices SET active=0 WHERE id=?',(int(self.inv_tree.selection()[0]),)); self.store.db.commit(); self.refresh_invoices()

    def import_folder(self):
        case=self.require_case()
        if not case: return
        folder=filedialog.askdirectory(title='XML/PDF faturaların bulunduğu klasörü seç')
        if not folder: return
        files=[p for p in Path(folder).iterdir() if p.is_file() and p.suffix.lower() in ('.xml','.pdf')]
        if not files: messagebox.showinfo('Dosya bulunamadı','Seçilen klasörde XML veya PDF bulunamadı.'); return
        added=duplicates=errors=0
        for p in files:
            try:
                data=self.parse_xml(p) if p.suffix.lower()=='.xml' else self.parse_pdf(p)
                data['case_id']=case['id']; data['source_file']=str(p); data['created_at']=datetime.now().isoformat(timespec='seconds')
                if data.get('ettn') and self.store.db.execute('SELECT id FROM invoices WHERE case_id=? AND ettn=? AND active=1',(case['id'],data['ettn'])).fetchone(): duplicates+=1; continue
                keys=['case_id','invoice_date','invoice_no','ettn','seller','seller_tax_id','buyer','description','quantity','unit','matrah','vat_rate','vat_amount','payable','source_file','created_at']
                self.store.db.execute(f"INSERT INTO invoices({','.join(keys)}) VALUES({','.join('?' for _ in keys)})",tuple(data.get(k,'') for k in keys)); added+=1
            except Exception: errors+=1
        self.store.db.commit(); self.refresh_invoices()
        messagebox.showinfo('Aktarım tamamlandı',f'Eklenen: {added}\nMükerrer atlanan: {duplicates}\nHatalı/okunamayan: {errors}')

    def parse_xml(self,p):
        root=ET.parse(p).getroot()
        date=text_of(root,['IssueDate','issueDate']); no=text_of(root,['ID','InvoiceNumber']); ettn=text_of(root,['UUID'])
        seller_node=next((x for x in root.iter() if local_name(x.tag)=='accountingSupplierParty'),root)
        seller=text_of(seller_node,['RegistrationName','Name']); tax=text_of(seller_node,['CompanyID','ID'])
        buyer_node=next((x for x in root.iter() if local_name(x.tag)=='accountingCustomerParty'),root)
        buyer=text_of(buyer_node,['RegistrationName','Name'])
        descriptions=[]; qty=[]; units=[]; amounts=[]
        for line in [x for x in root.iter() if local_name(x.tag)=='invoiceline']:
            descriptions.append(text_of(line,['Name','Description'])); qty.append(text_of(line,['InvoicedQuantity'])); units.append(text_of(line,['unitCode'])); amounts.append(text_of(line,['LineExtensionAmount']))
        desc=' | '.join(x for x in descriptions if x)
        matrah=text_of(root,['TaxExclusiveAmount']); vat=text_of(root,['TaxAmount']); payable=text_of(root,['PayableAmount'])
        rate=text_of(root,['Percent'])
        return {'invoice_date':date,'invoice_no':no,'ettn':ettn,'seller':seller,'seller_tax_id':tax,'buyer':buyer,'description':desc,'quantity':' | '.join(qty),'unit':' | '.join(units),'matrah':matrah or ' | '.join(amounts),'vat_rate':rate,'vat_amount':vat,'payable':payable}

    def parse_pdf(self,p):
        if PdfReader is None: raise RuntimeError('PDF aktarımı için pypdf kurulu değil. requirements.txt dosyasını yükleyip pip install -r requirements.txt çalıştır.')
        reader=PdfReader(str(p)); txt='\n'.join(page.extract_text() or '' for page in reader.pages)
        def find(pattern):
            m=re.search(pattern,txt,re.I|re.M); return m.group(1).strip() if m else ''
        return {'invoice_date':find(r'(?:Fatura Tarihi|Düzenlenme Tarihi)\s*[: ]+([^\n]+)'),
                'invoice_no':find(r'(?:Fatura No|Belge No)\s*[: ]+([^\n]+)'),
                'ettn':find(r'ETTN\s*[: ]+([0-9a-fA-F-]{20,})'),
                'seller':find(r'(?:Satıcı|Düzenleyen)\s*[: ]+([^\n]+)'),
                'seller_tax_id':find(r'(?:VKN|TCKN)\s*[: ]+(\d{10,11})'),
                'description':' '.join(txt.split())[:1200],
                'matrah':find(r'(?:Mal Hizmet Toplam Tutarı|Vergi Hariç Tutar)\s*[: ]+([\d.,]+)'),
                'vat_amount':find(r'(?:Hesaplanan KDV|KDV Tutarı)\s*[: ]+([\d.,]+)'),
                'payable':find(r'(?:Ödenecek Tutar|Vergiler Dahil Toplam Tutar)\s*[: ]+([\d.,]+)')}

    def export_invoices(self):
        case=self.require_case()
        if not case: return
        if Workbook is None: messagebox.showerror('Eksik paket','Excel için openpyxl kurulu değil.'); return
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Fatura_Listesi.xlsx',filetypes=[('Excel','*.xlsx')])
        if not path: return
        wb=Workbook(); ws=wb.active; ws.title='Fatura Listesi'
        headers=['Fatura Tarihi','Fatura No','ETTN','Satıcı','VKN/TCKN','Alıcı','Mal/Hizmet Açıklaması','Miktar','Birim','Matrah','KDV Oranı','KDV Tutarı','Ödenecek Tutar']
        ws.append(headers)
        for r in self.store.invoices(case['id']): ws.append([r['invoice_date'],r['invoice_no'],r['ettn'],r['seller'],r['seller_tax_id'],r['buyer'],r['description'],r['quantity'],r['unit'],r['matrah'],r['vat_rate'],r['vat_amount'],r['payable']])
        for col in ws.columns:
            letter=col[0].column_letter; ws.column_dimensions[letter].width=min(45,max(13,max(len(str(c.value or '')) for c in col)+2))
        wb.save(path); messagebox.showinfo('Dışa aktarıldı',f'Excel dosyası oluşturuldu:\n{path}')

    def show_templates(self):
        self.clear(); self.heading('Liste Formatları Kütüphanesi',[('Excel şablonu tanıt',self.add_template)])
        cols=('id','name','sheet_name','header_row','list_type','file_path')
        tree=ttk.Treeview(self.main,columns=cols,show='headings')
        for c,t,w in [('id','ID',50),('name','Şablon',240),('sheet_name','Sayfa',160),('header_row','Başlık satırı',100),('list_type','Liste türü',170),('file_path','Dosya yolu',500)]: tree.heading(c,text=t); tree.column(c,width=w)
        tree.pack(fill='both',expand=True)
        for r in self.store.db.execute('SELECT * FROM templates ORDER BY id'): tree.insert('','end',values=(r['id'],r['name'],r['sheet_name'],r['header_row'],r['list_type'],r['file_path']))
        ttk.Label(self.main,text='Bu bölüm yüklenen çalışma kitaplarının sayfa ve başlıklarını kaydeder. Otomatik kolon eşleştirmesi ve resmî şablona güvenli yazım sonraki doğrulama aşamasıdır.').pack(anchor='w',pady=8)

    def add_template(self):
        if load_workbook is None: messagebox.showerror('Eksik paket','openpyxl kurulu değil.'); return
        path=filedialog.askopenfilename(filetypes=[('Excel dosyaları','*.xlsx *.xlsm')])
        if not path: return
        try:
            wb=load_workbook(path,read_only=True,data_only=True)
            options=[]
            for ws in wb.worksheets:
                best_row=1; best=[]
                for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,40),values_only=True):
                    vals=[str(v).strip() for v in row if v is not None and str(v).strip()]
                    if len(vals)>len(best): best=vals; best_row=ws._current_row
                options.append((ws.title,best_row,best))
            wb.close()
            win=tk.Toplevel(self); win.title('Şablonu tanıt'); win.geometry('560x360'); win.transient(self); win.grab_set()
            ttk.Label(win,text='Şablon adı').pack(anchor='w',padx=12,pady=(12,2)); en=ttk.Entry(win); en.insert(0,Path(path).stem); en.pack(fill='x',padx=12)
            ttk.Label(win,text='Liste türü (ör. İndirilecek KDV)').pack(anchor='w',padx=12,pady=(8,2)); typ=ttk.Entry(win); typ.pack(fill='x',padx=12)
            ttk.Label(win,text='Sayfa / başlık satırı').pack(anchor='w',padx=12,pady=(8,2)); cb=ttk.Combobox(win,state='readonly',values=[f'{a[0]} | Satır {a[1]}' for a in options]); cb.current(0); cb.pack(fill='x',padx=12)
            preview=tk.Text(win,height=7); preview.pack(fill='both',expand=True,padx=12,pady=8); preview.insert('1.0','Başlıklar: '+ ' | '.join(options[0][2])); preview.configure(state='disabled')
            def save():
                i=cb.current(); sheet,row,headers=options[i]
                self.store.db.execute('INSERT INTO templates(name,file_path,sheet_name,header_row,headers,list_type,added_at) VALUES(?,?,?,?,?,?,?)',(en.get().strip(),path,sheet,row,'\n'.join(headers),typ.get().strip(),datetime.now().isoformat(timespec='seconds'))); self.store.db.commit(); win.destroy(); self.show_templates()
            ttk.Button(win,text='Şablonu kaydet',command=save).pack(pady=(0,10))
        except Exception as ex: messagebox.showerror('Şablon okunamadı',str(ex))

    def show_counter(self):
        self.clear(); self.heading('Karşıt İnceleme Takip Merkezi',[('Yeni takip kaydı',self.add_counter),('Görüşme ekle',self.add_contact_log)])
        tree=ttk.Treeview(self.main,columns=('id','company','tax_id','contact','phone','status','next_date'),show='headings')
        for c,t,w in [('id','ID',45),('company','Firma',300),('tax_id','VKN/TCKN',130),('contact','İrtibat',160),('phone','Telefon',130),('status','Durum',180),('next_date','Sonraki takip',120)]: tree.heading(c,text=t); tree.column(c,width=w)
        tree.pack(fill='both',expand=True); self.counter_tree=tree
        for r in self.store.db.execute('SELECT cc.*,c.title FROM counter_checks cc JOIN cases c ON c.id=cc.case_id ORDER BY cc.id DESC'): tree.insert('','end',iid=str(r['id']),values=(r['id'],r['company'],r['tax_id'],r['contact'],r['phone'],r['status'],r['next_date']))

    def add_counter(self):
        case=self.require_case()
        if not case: return
        company=simpledialog.askstring('Karşıt inceleme','Firma unvanı:',parent=self)
        if not company: return
        tax=simpledialog.askstring('VKN/TCKN','VKN/TCKN:',parent=self) or ''
        contact=simpledialog.askstring('İrtibat','İrtibat kişisi:',parent=self) or ''
        phone=simpledialog.askstring('Telefon','Telefon:',parent=self) or ''
        self.store.db.execute('INSERT INTO counter_checks(case_id,company,tax_id,contact,phone) VALUES(?,?,?,?,?)',(case['id'],company,tax,contact,phone)); self.store.db.commit(); self.show_counter()

    def add_contact_log(self):
        if not hasattr(self,'counter_tree') or not self.counter_tree.selection(): messagebox.showinfo('Seçim','Önce takip kaydı seç.'); return
        note=simpledialog.askstring('Görüşme notu','Görüşme notu:',parent=self)
        if not note: return
        result=simpledialog.askstring('Sonuç','Görüşme sonucu:',parent=self) or ''
        cid=int(self.counter_tree.selection()[0])
        self.store.db.execute('INSERT INTO contact_logs(check_id,contact_date,note,result) VALUES(?,?,?,?)',(cid,datetime.now().strftime('%Y-%m-%d %H:%M'),note,result))
        status=simpledialog.askstring('Durum','Yeni durum (Bekliyor/Görüşüldü/Evrak Bekleniyor/Evrak Alındı/Tamamlandı):',parent=self) or 'Görüşüldü'
        self.store.db.execute('UPDATE counter_checks SET status=? WHERE id=?',(status,cid)); self.store.db.commit(); self.show_counter()

    def show_checks(self):
        self.clear(); self.heading('Kontrol Merkezi')
        ttk.Label(self.main,text='Bu başlangıç sürümünde otomatik yasal uygunluk kararı verilmez. Eksik alan, mükerrer ETTN ve dönem kontrolleri; GİB şablonları ve ilgili yılın mevzuatı doğrulanarak genişletilecektir.',wraplength=900).pack(anchor='w',pady=10)
        for r in self.store.cases():
            count=self.store.db.execute('SELECT COUNT(*) n FROM invoices WHERE case_id=? AND active=1',(r['id'],)).fetchone()['n']
            ttk.Label(self.main,text=f"{r['taxpayer']} / {r['title']} — {count} aktif fatura").pack(anchor='w',pady=3)

    def choose_archive(self):
        folder=filedialog.askdirectory(title='KDV iade arşiv ana klasörünü seç')
        if folder:
            Path(folder).mkdir(parents=True,exist_ok=True); self.store.set_setting('archive_root',folder)
            messagebox.showinfo('Arşiv konumu',f'Arşiv ana klasörü:\n{folder}')

    def backup(self):
        target=filedialog.askdirectory(title='Yedek klasörünü seç')
        if not target: return
        try:
            self.store.db.commit(); dest=Path(target)/f'KDV_IADE_YEDEK_{datetime.now():%Y%m%d_%H%M%S}'; dest.mkdir()
            shutil.copy2(DB_PATH,dest/DB_PATH.name)
            archive=Path(self.store.setting('archive_root'))
            if archive.exists(): shutil.copytree(archive,dest/'ARSIV',dirs_exist_ok=True)
            messagebox.showinfo('Yedek tamamlandı',f'Yedek oluşturuldu:\n{dest}')
        except Exception as ex: messagebox.showerror('Yedek hatası',str(ex))


if __name__ == '__main__':
    try: App().mainloop()
    except Exception:
        messagebox.showerror('Beklenmeyen hata',traceback.format_exc())

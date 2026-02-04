from fastapi import FastAPI, Form, UploadFile, File, HTTPException, Request
from fastapi.responses import HTMLResponse, FileResponse, Response, RedirectResponse
from fastapi.middleware.cors import CORSMiddleware
import sqlite3
import os
import json
import re
from datetime import datetime, timedelta
from io import BytesIO
import hashlib

app = FastAPI()
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

for d in ["database","uploads/fiyat_listeleri","uploads/musteriler","uploads/teklifler"]:
    os.makedirs(d, exist_ok=True)

def get_db():
    conn = sqlite3.connect("database/sistem.db")
    conn.row_factory = sqlite3.Row
    return conn

def hash_password(p):
    return hashlib.sha256(p.encode()).hexdigest()

def normalize_text(text):
    """Metni normalize et - karşılaştırma için"""
    if not text:
        return ""
    text = text.lower().strip()
    # Türkçe karakterleri dönüştür
    tr_map = {'ı':'i','ğ':'g','ü':'u','ş':'s','ö':'o','ç':'c','İ':'i','Ğ':'g','Ü':'u','Ş':'s','Ö':'o','Ç':'c'}
    for k,v in tr_map.items():
        text = text.replace(k,v)
    # Özel karakterleri temizle
    text = re.sub(r'[^\w\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def calculate_similarity(text1, text2):
    """İki metin arasındaki benzerlik oranını hesapla"""
    t1 = normalize_text(text1)
    t2 = normalize_text(text2)
    
    if not t1 or not t2:
        return 0
    
    # Tam eşleşme
    if t1 == t2:
        return 100
    
    # Birinde diğeri geçiyor mu
    if t1 in t2 or t2 in t1:
        return 85
    
    # Kelime bazlı karşılaştırma
    words1 = set(t1.split())
    words2 = set(t2.split())
    
    if not words1 or not words2:
        return 0
    
    common = words1.intersection(words2)
    total = words1.union(words2)
    
    return int(len(common) / len(total) * 100)

def find_best_match(search_text, products, threshold=50):
    """En iyi eşleşen ürünü bul"""
    best_match = None
    best_score = 0
    
    search_norm = normalize_text(search_text)
    
    for product in products:
        # Ürün koduna göre kontrol
        if product.get('urun_kodu'):
            code_norm = normalize_text(product['urun_kodu'])
            if code_norm and (code_norm in search_norm or search_norm in code_norm):
                return product, 95
        
        # Ürün adına göre kontrol
        name_score = calculate_similarity(search_text, product.get('urun_adi', ''))
        
        if name_score > best_score:
            best_score = name_score
            best_match = product
    
    if best_score >= threshold:
        return best_match, best_score
    
    return None, 0

def parse_excel_for_matching(file_content):
    """Excel dosyasından ürün listesi çıkar"""
    import openpyxl
    
    items = []
    wb = openpyxl.load_workbook(BytesIO(file_content))
    ws = wb.active
    
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        
        # İlk 4 sütunu kontrol et
        item = {
            'kod': str(row[0]).strip() if row[0] else '',
            'ad': str(row[1]).strip() if len(row) > 1 and row[1] else str(row[0]).strip() if row[0] else '',
            'miktar': 1,
            'birim': 'Adet'
        }
        
        # Miktar sütunu
        if len(row) > 2 and row[2]:
            try:
                item['miktar'] = float(str(row[2]).replace(',', '.'))
            except:
                pass
        
        # Birim sütunu
        if len(row) > 3 and row[3]:
            item['birim'] = str(row[3]).strip()
        
        if item['ad']:
            items.append(item)
    
    return items

def parse_pdf_for_matching(file_content):
    """PDF dosyasından ürün listesi çıkar (basit metin analizi)"""
    try:
        import pdfplumber
        items = []
        
        with pdfplumber.open(BytesIO(file_content)) as pdf:
            for page in pdf.pages:
                text = page.extract_text() or ""
                lines = text.split('\n')
                
                for line in lines:
                    line = line.strip()
                    if not line or len(line) < 3:
                        continue
                    
                    # Sayı ile başlayan satırları atla (sıra no olabilir)
                    if re.match(r'^\d+[\.\)]\s', line):
                        line = re.sub(r'^\d+[\.\)]\s*', '', line)
                    
                    # Miktar bulmaya çalış
                    miktar = 1
                    miktar_match = re.search(r'(\d+[\.,]?\d*)\s*(adet|ad|mt|metre|kg|lt|litre|paket|pk|kutu|koli)', line, re.IGNORECASE)
                    if miktar_match:
                        try:
                            miktar = float(miktar_match.group(1).replace(',', '.'))
                        except:
                            pass
                        # Miktarı satırdan çıkar
                        line = line[:miktar_match.start()] + line[miktar_match.end():]
                    
                    # Fiyat bilgisini çıkar
                    line = re.sub(r'\d+[\.,]\d+\s*(TL|₺|tl)', '', line)
                    line = re.sub(r'\s+', ' ', line).strip()
                    
                    if len(line) > 2:
                        items.append({
                            'kod': '',
                            'ad': line,
                            'miktar': miktar,
                            'birim': 'Adet'
                        })
        
        return items
    except Exception as e:
        return []

def parse_text_for_matching(text):
    """Düz metinden ürün listesi çıkar"""
    items = []
    lines = text.strip().split('\n')
    
    for line in lines:
        line = line.strip()
        if not line or len(line) < 3:
            continue
        
        # Sayı ile başlayan satırları temizle
        if re.match(r'^\d+[\.\)]\s', line):
            line = re.sub(r'^\d+[\.\)]\s*', '', line)
        
        # Miktar bulmaya çalış
        miktar = 1
        miktar_match = re.search(r'(\d+[\.,]?\d*)\s*(adet|ad|mt|metre|kg|lt|litre|paket|pk|kutu|koli)', line, re.IGNORECASE)
        if miktar_match:
            try:
                miktar = float(miktar_match.group(1).replace(',', '.'))
            except:
                pass
        
        # Satırı temizle
        clean_line = re.sub(r'\d+[\.,]?\d*\s*(adet|ad|mt|metre|kg|lt|litre|paket|pk|kutu|koli)', '', line, flags=re.IGNORECASE)
        clean_line = re.sub(r'\d+[\.,]\d+\s*(TL|₺|tl)', '', clean_line)
        clean_line = re.sub(r'\s+', ' ', clean_line).strip()
        
        if len(clean_line) > 2:
            items.append({
                'kod': '',
                'ad': clean_line,
                'miktar': miktar,
                'birim': 'Adet'
            })
    
    return items

def init_db():
    conn = get_db()
    
    conn.execute("""CREATE TABLE IF NOT EXISTS yoneticiler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        kullanici_adi TEXT UNIQUE NOT NULL,
        sifre TEXT NOT NULL,
        ad_soyad TEXT,
        email TEXT,
        rol TEXT DEFAULT 'admin',
        aktif INTEGER DEFAULT 1,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS pazarlamacilar (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        kullanici_adi TEXT UNIQUE NOT NULL,
        sifre TEXT NOT NULL,
        ad_soyad TEXT NOT NULL,
        telefon TEXT,
        email TEXT,
        aktif INTEGER DEFAULT 1,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS bayiler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        kullanici_adi TEXT UNIQUE NOT NULL,
        sifre TEXT NOT NULL,
        firma_adi TEXT NOT NULL,
        yetkili_adi TEXT,
        telefon TEXT,
        email TEXT,
        adres TEXT,
        vergi_no TEXT,
        pazarlamaci_id INTEGER,
        ozel_iskonto REAL DEFAULT 0,
        aktif INTEGER DEFAULT 1,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (pazarlamaci_id) REFERENCES pazarlamacilar(id)
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS markalar (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ad TEXT NOT NULL,
        alis_iskonto REAL DEFAULT 0,
        kar_marji REAL DEFAULT 0,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS odeme_sekilleri (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ad TEXT NOT NULL,
        iskonto REAL DEFAULT 0,
        aciklama TEXT,
        aktif INTEGER DEFAULT 1
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS urunler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        marka_id INTEGER,
        urun_kodu TEXT,
        urun_adi TEXT NOT NULL,
        birim TEXT DEFAULT 'Adet',
        liste_fiyat REAL DEFAULT 0,
        alis_fiyat REAL DEFAULT 0,
        satis_fiyat REAL DEFAULT 0,
        FOREIGN KEY (marka_id) REFERENCES markalar(id)
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS teklif_talepleri (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        bayi_id INTEGER NOT NULL,
        odeme_sekli_id INTEGER,
        pdf_dosya TEXT,
        notlar TEXT,
        durum TEXT DEFAULT 'bekliyor',
        eslesen_urunler TEXT,
        eslesmeyen_urunler TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (bayi_id) REFERENCES bayiler(id),
        FOREIGN KEY (odeme_sekli_id) REFERENCES odeme_sekilleri(id)
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS teklifler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        teklif_no TEXT UNIQUE,
        talep_id INTEGER,
        bayi_id INTEGER,
        pazarlamaci_id INTEGER,
        odeme_sekli_id INTEGER,
        urunler_json TEXT,
        eslesmeyen_urunler TEXT,
        ara_toplam REAL DEFAULT 0,
        odeme_iskontosu REAL DEFAULT 0,
        bayi_iskontosu REAL DEFAULT 0,
        kdv_oran REAL DEFAULT 20,
        kdv_tutar REAL DEFAULT 0,
        genel_toplam REAL DEFAULT 0,
        durum TEXT DEFAULT 'bekliyor',
        yonetici_onay INTEGER DEFAULT 0,
        onaylayan_id INTEGER,
        onay_tarihi DATETIME,
        red_nedeni TEXT,
        akibet TEXT DEFAULT 'beklemede',
        akibet_notu TEXT,
        akibet_tarihi DATETIME,
        pdf_dosya TEXT,
        notlar TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (talep_id) REFERENCES teklif_talepleri(id),
        FOREIGN KEY (bayi_id) REFERENCES bayiler(id),
        FOREIGN KEY (pazarlamaci_id) REFERENCES pazarlamacilar(id),
        FOREIGN KEY (odeme_sekli_id) REFERENCES odeme_sekilleri(id)
    )""")
    
    conn.execute("""CREATE TABLE IF NOT EXISTS ayarlar (
        anahtar TEXT PRIMARY KEY,
        deger TEXT
    )""")
    
    if not conn.execute("SELECT 1 FROM yoneticiler WHERE kullanici_adi='admin'").fetchone():
        conn.execute("INSERT INTO yoneticiler(kullanici_adi,sifre,ad_soyad,rol)VALUES(?,?,?,?)",
            ('admin',hash_password('admin123'),'Sistem Yöneticisi','admin'))
    
    odeme_defaults = [
        ('Peşin', 5, 'Peşin ödemede %5 iskonto'),
        ('30 Gün Vadeli', 0, '30 gün vade'),
        ('60 Gün Vadeli', -2, '60 gün vadede %2 fiyat artışı'),
        ('90 Gün Vadeli', -5, '90 gün vadede %5 fiyat artışı'),
    ]
    for ad, isk, acik in odeme_defaults:
        conn.execute("INSERT OR IGNORE INTO odeme_sekilleri(ad,iskonto,aciklama)VALUES(?,?,?)",(ad,isk,acik))
    
    demo_markalar = [
        ('Boğaziçi', 40, 25),
        ('Fırat Boru', 45, 20),
        ('Demirdöküm', 35, 30),
    ]
    for ad, alis, kar in demo_markalar:
        if not conn.execute("SELECT 1 FROM markalar WHERE ad=?",(ad,)).fetchone():
            conn.execute("INSERT INTO markalar(ad,alis_iskonto,kar_marji)VALUES(?,?,?)",(ad,alis,kar))
    
    if not conn.execute("SELECT 1 FROM bayiler WHERE kullanici_adi='demo'").fetchone():
        conn.execute("INSERT INTO bayiler(kullanici_adi,sifre,firma_adi,yetkili_adi,telefon,email)VALUES(?,?,?,?,?,?)",
            ('demo',hash_password('1234'),'Demo Bayi Ltd.','Ahmet Yılmaz','+90 555 111 2233','demo@ornek.com'))
    
    ayar_defaults = [
        ('firma_adi', 'Şahin Yatırım'),
        ('firma_adres', 'Sancak, Trabzon Cd. No:211 D:36, 61220 Yomra/Trabzon'),
        ('firma_tel', '+90 552 214 4888'),
        ('firma_email', 'info@sahinyatirim.com'),
        ('kdv_oran', '20'),
        ('eslesme_esik', '50'),
    ]
    for k, v in ayar_defaults:
        conn.execute("INSERT OR IGNORE INTO ayarlar(anahtar,deger)VALUES(?,?)",(k,v))
    
    conn.commit()
    conn.close()

init_db()

def create_pdf(teklif, bayi, ayarlar, eslesmeyen=None):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1*cm, bottomMargin=1*cm, leftMargin=1.5*cm, rightMargin=1.5*cm)
    elements = []
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle('Title', parent=styles['Heading1'], fontSize=18, textColor=colors.HexColor('#1e3a5f'), alignment=1)
    
    elements.append(Paragraph(ayarlar.get('firma_adi', 'Sahin Yatirim'), title_style))
    elements.append(Paragraph(ayarlar.get('firma_adres', ''), ParagraphStyle('Sub', fontSize=9, textColor=colors.grey, alignment=1)))
    elements.append(Spacer(1, 0.5*cm))
    
    elements.append(Paragraph(f"<b>TEKLIF NO: {teklif['teklif_no']}</b>", ParagraphStyle('TNo', fontSize=14, textColor=colors.HexColor('#f39c12'))))
    elements.append(Paragraph(f"Tarih: {teklif['created_at'][:10] if teklif.get('created_at') else datetime.now().strftime('%Y-%m-%d')}", ParagraphStyle('Normal', fontSize=10)))
    elements.append(Spacer(1, 0.3*cm))
    
    musteri_data = [
        ['MUSTERI BILGILERI', ''],
        ['Firma:', bayi.get('firma_adi', '')],
        ['Yetkili:', bayi.get('yetkili_adi', '')],
        ['Telefon:', bayi.get('telefon', '')],
    ]
    m_table = Table(musteri_data, colWidths=[4*cm, 14*cm])
    m_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e3a5f')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('SPAN', (0, 0), (-1, 0)),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ]))
    elements.append(m_table)
    elements.append(Spacer(1, 0.5*cm))
    
    urunler = json.loads(teklif.get('urunler_json', '[]')) if teklif.get('urunler_json') else []
    if urunler:
        urun_data = [['#', 'Urun Adi', 'Miktar', 'Birim', 'B.Fiyat', 'Toplam']]
        for i, u in enumerate(urunler, 1):
            urun_data.append([str(i), u.get('urun_adi', ''), str(u.get('miktar', 1)), u.get('birim', 'Adet'),
                f"{u.get('birim_fiyat', 0):,.2f}", f"{u.get('toplam', 0):,.2f}"])
        u_table = Table(urun_data, colWidths=[1*cm, 8*cm, 1.5*cm, 2*cm, 2.5*cm, 3*cm])
        u_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e3a5f')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ('ALIGN', (2, 1), (-1, -1), 'RIGHT'),
        ]))
        elements.append(u_table)
    
    # Eşleşmeyen ürünler
    if eslesmeyen:
        elements.append(Spacer(1, 0.5*cm))
        elements.append(Paragraph("<b>FIYAT BULUNAMAYAN URUNLER:</b>", ParagraphStyle('Warning', fontSize=10, textColor=colors.red)))
        for item in eslesmeyen:
            elements.append(Paragraph(f"- {item.get('ad', '')} ({item.get('miktar', 1)} {item.get('birim', 'Adet')})", ParagraphStyle('Normal', fontSize=9)))
    
    elements.append(Spacer(1, 0.3*cm))
    
    toplam_data = [
        ['Ara Toplam:', f"{float(teklif.get('ara_toplam', 0)):,.2f} TL"],
    ]
    if float(teklif.get('odeme_iskontosu', 0)) != 0:
        toplam_data.append([f'Odeme Iskontosu:', f"{float(teklif.get('odeme_iskontosu', 0)):,.2f} TL"])
    if float(teklif.get('bayi_iskontosu', 0)) != 0:
        toplam_data.append([f'Bayi Iskontosu:', f"{float(teklif.get('bayi_iskontosu', 0)):,.2f} TL"])
    toplam_data.append([f"KDV (%{int(float(teklif.get('kdv_oran', 20)))})", f"{float(teklif.get('kdv_tutar', 0)):,.2f} TL"])
    toplam_data.append(['GENEL TOPLAM:', f"{float(teklif.get('genel_toplam', 0)):,.2f} TL"])
    
    t_table = Table(toplam_data, colWidths=[14*cm, 4*cm])
    t_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'RIGHT'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#f39c12')),
        ('TEXTCOLOR', (0, -1), (-1, -1), colors.white),
    ]))
    elements.append(t_table)
    
    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()

# ==================== BAYİ GİRİŞ SAYFASI ====================
BAYI_LOGIN = """<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Bayi Girişi - Şahin Yatırım</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',Arial;background:linear-gradient(135deg,#1e3a5f,#2d5a87);min-height:100vh;display:flex;align-items:center;justify-content:center}
.card{background:white;padding:40px;border-radius:20px;width:400px;box-shadow:0 20px 60px rgba(0,0,0,0.3)}
h1{color:#1e3a5f;text-align:center;margin-bottom:10px;font-size:24px}
p{color:#666;text-align:center;margin-bottom:30px}
.form-group{margin-bottom:20px}
label{display:block;margin-bottom:8px;font-weight:600;color:#333}
input{width:100%;padding:14px;border:2px solid #e0e0e0;border-radius:10px;font-size:16px}
input:focus{outline:none;border-color:#f39c12}
button{width:100%;padding:16px;background:#f39c12;color:white;border:none;border-radius:10px;font-size:18px;cursor:pointer}
button:hover{background:#e67e22}
.links{text-align:center;margin-top:20px}
.links a{color:#3498db;text-decoration:none}
.error{background:#ffe0e0;color:#c00;padding:10px;border-radius:5px;margin-bottom:15px;display:none}
</style>
</head>
<body>
<div class="card">
<h1>🏗️ ŞAHİN YATIRIM</h1>
<p>Bayi Teklif Sistemi</p>
<div class="error" id="error"></div>
<form onsubmit="return giris(event)">
<div class="form-group"><label>Kullanıcı Adı</label><input type="text" id="user" required></div>
<div class="form-group"><label>Şifre</label><input type="password" id="pass" required></div>
<button type="submit">Giriş Yap</button>
</form>
<div class="links"><a href="/admin">Yönetici Girişi</a></div>
</div>
<script>
async function giris(e){
e.preventDefault();
const r=await fetch('/api/bayi/giris',{method:'POST',headers:{'Content-Type':'application/json'},
body:JSON.stringify({kullanici:document.getElementById('user').value,sifre:document.getElementById('pass').value})});
const d=await r.json();
if(d.ok){localStorage.setItem('bayi_id',d.bayi_id);localStorage.setItem('bayi_ad',d.firma_adi);location.href='/bayi/panel';}
else{document.getElementById('error').style.display='block';document.getElementById('error').textContent=d.hata||'Giriş başarısız';}
return false;
}
</script>
</body>
</html>"""

# ==================== BAYİ PANELİ ====================
BAYI_PANEL = """<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Bayi Paneli - Şahin Yatırım</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',Arial;background:#f5f5f5}
.header{background:linear-gradient(135deg,#1e3a5f,#2d5a87);color:white;padding:20px 30px;display:flex;justify-content:space-between;align-items:center}
.header h1{font-size:20px}
.header button{background:#e74c3c;color:white;border:none;padding:8px 15px;border-radius:5px;cursor:pointer}
.container{max-width:1200px;margin:30px auto;padding:0 20px}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;margin-bottom:30px}
.stat{background:white;padding:25px;border-radius:15px;text-align:center;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.stat h2{font-size:36px;color:#1e3a5f}
.stat p{color:#666;margin-top:5px}
.card{background:white;border-radius:15px;padding:25px;box-shadow:0 2px 10px rgba(0,0,0,0.05);margin-bottom:20px}
.card h3{color:#1e3a5f;margin-bottom:20px;padding-bottom:15px;border-bottom:2px solid #f0f2f5}
.btn{padding:12px 25px;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:600}
.btn-success{background:#27ae60;color:white}
.btn-warning{background:#f39c12;color:white}
.btn-danger{background:#e74c3c;color:white}
.btn-info{background:#17a2b8;color:white}
table{width:100%;border-collapse:collapse}
th,td{padding:12px;text-align:left;border-bottom:1px solid #f0f2f5}
th{background:#f8f9fa;color:#1e3a5f}
.badge{padding:5px 12px;border-radius:20px;font-size:12px}
.badge.bekliyor{background:#fff3cd;color:#856404}
.badge.onaylandi{background:#d4edda;color:#155724}
.badge.reddedildi{background:#f8d7da;color:#721c24}
.modal{display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.5);align-items:center;justify-content:center;z-index:1000}
.modal.show{display:flex}
.modal-content{background:white;border-radius:15px;padding:30px;width:700px;max-width:95%;max-height:90vh;overflow-y:auto}
.form-group{margin-bottom:20px}
.form-group label{display:block;margin-bottom:8px;font-weight:600;color:#333}
.form-control{width:100%;padding:12px;border:2px solid #e0e0e0;border-radius:8px;font-size:14px}
.file-upload{border:2px dashed #e0e0e0;padding:30px;text-align:center;border-radius:10px;cursor:pointer}
.file-upload:hover{border-color:#3498db;background:#f8f9fa}
.alert{padding:15px;border-radius:8px;margin:15px 0}
.alert-warning{background:#fff3cd;color:#856404;border:1px solid #ffc107}
.alert-danger{background:#f8d7da;color:#721c24;border:1px solid #f5c6cb}
.alert-success{background:#d4edda;color:#155724;border:1px solid #c3e6cb}
.eslesen-liste{background:#e8f5e9;padding:15px;border-radius:8px;margin:10px 0}
.eslesmeyen-liste{background:#ffebee;padding:15px;border-radius:8px;margin:10px 0}
.urun-item{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid rgba(0,0,0,0.1)}
.urun-item:last-child{border:none}
</style>
</head>
<body>
<div class="header">
<h1>🏗️ ŞAHİN YATIRIM - Bayi Paneli</h1>
<div style="display:flex;align-items:center;gap:15px">
<span id="bayiAd"></span>
<button onclick="cikis()">Çıkış</button>
</div>
</div>
<div class="container">
<div class="stats">
<div class="stat"><h2 id="stBekleyen">0</h2><p>Bekleyen</p></div>
<div class="stat"><h2 id="stOnaylanan">0</h2><p>Onaylanan</p></div>
<div class="stat"><h2 id="stToplam">0</h2><p>Toplam</p></div>
</div>

<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">📋 Tekliflerim</h3>
<button class="btn btn-success" onclick="yeniTalepModal()">+ Yeni Teklif Talebi</button>
</div>
<table>
<thead><tr><th>Teklif No</th><th>Tarih</th><th>Toplam</th><th>Durum</th><th>Uyarı</th><th>İşlem</th></tr></thead>
<tbody id="tekliflerTablo"></tbody>
</table>
</div>
</div>

<!-- YENİ TALEP MODAL -->
<div class="modal" id="talepModal">
<div class="modal-content">
<h3>📝 Yeni Teklif Talebi</h3>
<div class="form-group">
<label>Ödeme Şekli *</label>
<select class="form-control" id="odemeSekli"></select>
</div>
<div class="form-group">
<label>Ürün Listesi Yükle (Excel/PDF)</label>
<div class="file-upload" onclick="document.getElementById('dosya').click()">
<div style="font-size:40px;margin-bottom:10px">📄</div>
<p id="dosyaAd">Dosya seçmek için tıklayın<br><small>Excel (.xlsx) veya PDF desteklenir</small></p>
</div>
<input type="file" id="dosya" accept=".pdf,.xlsx,.xls" style="display:none" onchange="dosyaSec(this)">
</div>
<div class="form-group">
<label>Veya Manuel Ürün Listesi Yazın</label>
<textarea class="form-control" id="manuelListe" rows="5" placeholder="Her satıra bir ürün yazın:&#10;Fırat Boru 20mm 50 metre&#10;Patent Dirsek 1/2 100 adet&#10;Vaillant Kombi 24kW 2 adet"></textarea>
</div>
<div class="form-group">
<label>Ek Notlar</label>
<textarea class="form-control" id="notlar" rows="2"></textarea>
</div>
<div id="onizlemeAlani" style="display:none"></div>
<div style="display:flex;gap:10px">
<button class="btn btn-info" onclick="onIzle()">🔍 Ürünleri Kontrol Et</button>
<button class="btn btn-success" id="btnGonder" onclick="talepGonder()" disabled>📤 Teklif Talebi Gönder</button>
<button class="btn btn-danger" onclick="kapat('talepModal')">İptal</button>
</div>
</div>
</div>

<!-- DETAY MODAL -->
<div class="modal" id="detayModal">
<div class="modal-content">
<h3>📋 Teklif Detayı</h3>
<div id="teklifDetayIcerik"></div>
<button class="btn btn-warning" onclick="kapat('detayModal')">Kapat</button>
</div>
</div>

<script>
const bayiId=localStorage.getItem('bayi_id');
if(!bayiId)location.href='/';
document.getElementById('bayiAd').textContent=localStorage.getItem('bayi_ad')||'Bayi';

let onizlemeSonuc=null;

async function yukle(){
const [teklifler,odemeler]=await Promise.all([
fetch('/api/bayi/'+bayiId+'/teklifler').then(r=>r.json()),
fetch('/api/odeme-sekilleri').then(r=>r.json())
]);

document.getElementById('stToplam').textContent=teklifler.length;
document.getElementById('stBekleyen').textContent=teklifler.filter(t=>!t.yonetici_onay).length;
document.getElementById('stOnaylanan').textContent=teklifler.filter(t=>t.yonetici_onay==1).length;

document.getElementById('odemeSekli').innerHTML=odemeler.map(o=>`<option value="${o.id}">${o.ad} ${o.iskonto>0?'(%'+o.iskonto+' iskonto)':o.iskonto<0?'(%'+Math.abs(o.iskonto)+' artış)':''}</option>`).join('');

document.getElementById('tekliflerTablo').innerHTML=teklifler.map(t=>{
const eslesmeyen=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
return `<tr>
<td><b>${t.teklif_no||'Beklemede'}</b></td>
<td>${(t.created_at||'').slice(0,10)}</td>
<td>${t.genel_toplam?Number(t.genel_toplam).toLocaleString('tr-TR')+' TL':'-'}</td>
<td><span class="badge ${t.yonetici_onay?'onaylandi':t.durum=='reddedildi'?'reddedildi':'bekliyor'}">${t.yonetici_onay?'Onaylandı':t.durum=='reddedildi'?'Reddedildi':'Bekliyor'}</span></td>
<td>${eslesmeyen.length>0?'<span style="color:#e74c3c">⚠️ '+eslesmeyen.length+' ürün bulunamadı</span>':'✅'}</td>
<td>
<button class="btn btn-info" style="padding:5px 10px" onclick="detayGoster(${t.id})">Detay</button>
${t.yonetici_onay?'<a href="/api/teklif/'+t.id+'/pdf" target="_blank" class="btn btn-warning" style="padding:5px 10px">PDF</a>':''}
</td>
</tr>`;
}).join('')||'<tr><td colspan="6" style="text-align:center;color:#999">Henüz teklif yok</td></tr>';
}

function yeniTalepModal(){
document.getElementById('dosya').value='';
document.getElementById('dosyaAd').innerHTML='Dosya seçmek için tıklayın<br><small>Excel (.xlsx) veya PDF desteklenir</small>';
document.getElementById('manuelListe').value='';
document.getElementById('notlar').value='';
document.getElementById('onizlemeAlani').style.display='none';
document.getElementById('btnGonder').disabled=true;
onizlemeSonuc=null;
document.getElementById('talepModal').classList.add('show');
}

function kapat(id){document.getElementById(id).classList.remove('show');}
function dosyaSec(inp){if(inp.files[0])document.getElementById('dosyaAd').innerHTML='✅ '+inp.files[0].name;}
function cikis(){localStorage.clear();location.href='/';}

async function onIzle(){
const fd=new FormData();
fd.append('bayi_id',bayiId);
if(document.getElementById('dosya').files[0]){
fd.append('dosya',document.getElementById('dosya').files[0]);
}
fd.append('manuel_liste',document.getElementById('manuelListe').value);

const r=await fetch('/api/urun/eslesme-kontrol',{method:'POST',body:fd});
const d=await r.json();
onizlemeSonuc=d;

let html='';
if(d.eslesen && d.eslesen.length>0){
html+=`<div class="eslesen-liste"><b>✅ Eşleşen Ürünler (${d.eslesen.length})</b>`;
d.eslesen.forEach(u=>{
html+=`<div class="urun-item"><span>${u.urun_adi}</span><span>${u.miktar} ${u.birim} × ${Number(u.satis_fiyat).toLocaleString('tr-TR')} ₺ = <b>${Number(u.toplam).toLocaleString('tr-TR')} ₺</b></span></div>`;
});
html+=`</div>`;
}

if(d.eslesmeyen && d.eslesmeyen.length>0){
html+=`<div class="eslesmeyen-liste"><b>❌ Bulunamayan Ürünler (${d.eslesmeyen.length})</b><p style="font-size:12px;margin:5px 0">Bu ürünler için fiyat sorgulaması yapılacak</p>`;
d.eslesmeyen.forEach(u=>{
html+=`<div class="urun-item"><span>⚠️ ${u.ad}</span><span>${u.miktar} ${u.birim}</span></div>`;
});
html+=`</div>`;
}

if(d.eslesen.length==0 && d.eslesmeyen.length==0){
html=`<div class="alert alert-warning">Ürün bulunamadı. Lütfen dosya yükleyin veya manuel liste girin.</div>`;
}

document.getElementById('onizlemeAlani').innerHTML=html;
document.getElementById('onizlemeAlani').style.display='block';
document.getElementById('btnGonder').disabled=(d.eslesen.length==0 && d.eslesmeyen.length==0);
}

async function talepGonder(){
if(!onizlemeSonuc){await onIzle();}
if(!onizlemeSonuc || (onizlemeSonuc.eslesen.length==0 && onizlemeSonuc.eslesmeyen.length==0)){
alert('Önce ürünleri kontrol edin!');return;
}

const fd=new FormData();
fd.append('bayi_id',bayiId);
fd.append('odeme_sekli_id',document.getElementById('odemeSekli').value);
fd.append('notlar',document.getElementById('notlar').value);
fd.append('eslesen_urunler',JSON.stringify(onizlemeSonuc.eslesen));
fd.append('eslesmeyen_urunler',JSON.stringify(onizlemeSonuc.eslesmeyen));
if(document.getElementById('dosya').files[0]){
fd.append('dosya',document.getElementById('dosya').files[0]);
}

const r=await fetch('/api/bayi/talep',{method:'POST',body:fd});
if(r.ok){
let msg='Teklif talebiniz alındı!';
if(onizlemeSonuc.eslesmeyen.length>0){
msg+=`\\n\\n⚠️ ${onizlemeSonuc.eslesmeyen.length} ürün için fiyat bulunamadı. Yönetici size dönüş yapacak.`;
}
alert(msg);
kapat('talepModal');
yukle();
}else{
alert('Hata oluştu');
}
}

async function detayGoster(id){
const r=await fetch('/api/teklif/'+id+'/detay');
const t=await r.json();

let html=`<p><b>Teklif No:</b> ${t.teklif_no}</p>
<p><b>Tarih:</b> ${t.created_at}</p>
<p><b>Durum:</b> ${t.yonetici_onay?'✅ Onaylandı':'⏳ Onay Bekliyor'}</p>`;

const urunler=t.urunler_json?JSON.parse(t.urunler_json):[];
if(urunler.length>0){
html+=`<h4 style="margin-top:15px">Ürünler:</h4><div class="eslesen-liste">`;
urunler.forEach(u=>{
html+=`<div class="urun-item"><span>${u.urun_adi}</span><span>${u.miktar} × ${Number(u.birim_fiyat).toLocaleString('tr-TR')} ₺</span></div>`;
});
html+=`</div>`;
}

const eslesmeyen=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
if(eslesmeyen.length>0){
html+=`<h4 style="margin-top:15px;color:#e74c3c">⚠️ Fiyat Bulunamayan Ürünler:</h4><div class="eslesmeyen-liste">`;
eslesmeyen.forEach(u=>{
html+=`<div class="urun-item"><span>${u.ad}</span><span>${u.miktar} ${u.birim}</span></div>`;
});
html+=`</div>`;
}

html+=`<p style="margin-top:15px"><b>Toplam:</b> ${t.genel_toplam?Number(t.genel_toplam).toLocaleString('tr-TR')+' TL':'-'}</p>`;

document.getElementById('teklifDetayIcerik').innerHTML=html;
document.getElementById('detayModal').classList.add('show');
}

yukle();
</script>
</body>
</html>"""

# ==================== ADMIN PANELİ ====================
ADMIN_HTML = """<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Yönetim Paneli - Şahin Yatırım</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',Arial;background:#f0f2f5}
.login-page{min-height:100vh;display:flex;align-items:center;justify-content:center;background:linear-gradient(135deg,#1e3a5f,#0d1b2a)}
.login-box{background:white;padding:40px;border-radius:20px;width:380px}
.login-box h2{text-align:center;color:#1e3a5f;margin-bottom:30px}
.form-group{margin-bottom:20px}
.form-group label{display:block;margin-bottom:8px;font-weight:600;color:#333}
.form-control{width:100%;padding:12px;border:2px solid #e0e0e0;border-radius:8px;font-size:14px}
.btn{padding:12px 25px;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:600;margin:2px}
.btn-block{width:100%;padding:14px}
.btn-primary{background:#3498db;color:white}
.btn-success{background:#27ae60;color:white}
.btn-warning{background:#f39c12;color:white}
.btn-danger{background:#e74c3c;color:white}
.btn-info{background:#17a2b8;color:white}
.btn-sm{padding:6px 12px;font-size:12px}
.sidebar{position:fixed;left:0;top:0;width:250px;height:100vh;background:linear-gradient(180deg,#1e3a5f,#0d1b2a);padding:20px 0;overflow-y:auto}
.sidebar h2{color:white;text-align:center;padding:20px;border-bottom:1px solid rgba(255,255,255,0.1)}
.sidebar a{display:block;color:#a0aec0;padding:15px 25px;text-decoration:none;transition:0.3s}
.sidebar a:hover,.sidebar a.active{background:rgba(255,255,255,0.1);color:white;border-left:4px solid #f39c12}
.main{margin-left:250px;padding:30px}
.header{background:white;padding:20px 30px;margin:-30px -30px 30px;display:flex;justify-content:space-between;align-items:center;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:20px;margin-bottom:30px}
.stat{background:white;padding:25px;border-radius:15px;text-align:center;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.stat h2{font-size:36px;color:#1e3a5f}
.stat.warning h2{color:#e74c3c}
.stat.alert h2{color:#f39c12}
.card{background:white;border-radius:15px;padding:25px;box-shadow:0 2px 10px rgba(0,0,0,0.05);margin-bottom:20px}
.card h3{color:#1e3a5f;margin-bottom:20px;padding-bottom:15px;border-bottom:2px solid #f0f2f5}
table{width:100%;border-collapse:collapse}
th,td{padding:12px;text-align:left;border-bottom:1px solid #f0f2f5}
th{background:#f8f9fa;color:#1e3a5f}
.badge{padding:5px 12px;border-radius:20px;font-size:12px}
.badge.bekliyor{background:#fff3cd;color:#856404}
.badge.onaylandi{background:#d4edda;color:#155724}
.badge.reddedildi{background:#f8d7da;color:#721c24}
.badge.uyari{background:#f8d7da;color:#721c24}
.modal{display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.5);align-items:center;justify-content:center;z-index:1000}
.modal.show{display:flex}
.modal-content{background:white;border-radius:15px;padding:30px;width:800px;max-width:95%;max-height:90vh;overflow-y:auto}
.section{display:none}
.section.active{display:block}
.alert{padding:15px;border-radius:8px;margin-bottom:15px}
.alert-warning{background:#fff3cd;color:#856404}
.alert-danger{background:#f8d7da;color:#721c24}
.alert-success{background:#d4edda;color:#155724}
.alert-info{background:#d1ecf1;color:#0c5460}
.file-upload{border:2px dashed #e0e0e0;padding:40px;text-align:center;border-radius:10px;cursor:pointer;margin:15px 0}
.file-upload:hover{border-color:#3498db}
.search-box{padding:12px;border:2px solid #e0e0e0;border-radius:8px;width:300px}
.eslesmeyen-box{background:#fff3cd;border:2px solid #ffc107;border-radius:10px;padding:15px;margin:10px 0}
.eslesen-box{background:#d4edda;border:2px solid #28a745;border-radius:10px;padding:15px;margin:10px 0}
</style>
</head>
<body>
<div id="loginPage" class="login-page">
<div class="login-box">
<h2>🏗️ ŞAHİN YATIRIM<br><small style="font-size:14px;color:#666">Yönetim Paneli</small></h2>
<div class="form-group"><label>Kullanıcı Adı</label><input type="text" id="loginUser" class="form-control" value="admin"></div>
<div class="form-group"><label>Şifre</label><input type="password" id="loginPass" class="form-control" value="admin123"></div>
<button class="btn btn-warning btn-block" onclick="login()">Giriş Yap</button>
</div>
</div>

<div id="adminPanel" style="display:none">
<div class="sidebar">
<h2>🏗️ ŞAHİN YATIRIM</h2>
<a href="#" onclick="showSection('dashboard')" class="active" id="nav-dashboard">📊 Dashboard</a>
<a href="#" onclick="showSection('teklifler')" id="nav-teklifler">📋 Teklifler</a>
<a href="#" onclick="showSection('bayiler')" id="nav-bayiler">🏢 Bayiler</a>
<a href="#" onclick="showSection('pazarlamacilar')" id="nav-pazarlamacilar">👨‍💼 Pazarlamacılar</a>
<a href="#" onclick="showSection('markalar')" id="nav-markalar">🏷️ Markalar</a>
<a href="#" onclick="showSection('urunler')" id="nav-urunler">📦 Ürünler</a>
<a href="#" onclick="showSection('odemeler')" id="nav-odemeler">💳 Ödeme Şekilleri</a>
<a href="#" onclick="showSection('ayarlar')" id="nav-ayarlar">⚙️ Ayarlar</a>
<a href="#" onclick="logout()" style="color:#e74c3c">🚪 Çıkış</a>
</div>

<div class="main">
<div class="header">
<h1 id="pageTitle">Dashboard</h1>
<span>Hoş geldiniz, <b>Admin</b></span>
</div>

<!-- DASHBOARD -->
<div class="section active" id="sec-dashboard">
<div class="stats">
<div class="stat warning"><h2 id="stBekleyen">0</h2><p>Onay Bekleyen</p></div>
<div class="stat alert"><h2 id="stEslesmeyen">0</h2><p>⚠️ Ürün Bulunamayan</p></div>
<div class="stat"><h2 id="stTeklif">0</h2><p>Toplam Teklif</p></div>
<div class="stat"><h2 id="stUrun">0</h2><p>Ürün</p></div>
</div>

<div class="card" id="eslesmeUyariCard" style="display:none;border:2px solid #e74c3c">
<h3 style="color:#e74c3c">⚠️ ÜRÜN EŞLEŞTİRME UYARILARI</h3>
<p style="margin-bottom:15px">Aşağıdaki tekliflerde fiyat listesinde bulunamayan ürünler var:</p>
<div id="eslesmeUyariListe"></div>
</div>

<div class="card">
<h3>⏳ Onay Bekleyen Teklifler</h3>
<table>
<thead><tr><th>Teklif No</th><th>Bayi</th><th>Tarih</th><th>Tutar</th><th>Uyarı</th><th>İşlem</th></tr></thead>
<tbody id="bekleyenTablo"></tbody>
</table>
</div>
</div>

<!-- TEKLİFLER -->
<div class="section" id="sec-teklifler">
<div class="card">
<h3>📋 Tüm Teklifler</h3>
<table>
<thead><tr><th>Teklif No</th><th>Bayi</th><th>Tarih</th><th>Tutar</th><th>Durum</th><th>Uyarı</th><th>İşlem</th></tr></thead>
<tbody id="tekliflerTablo"></tbody>
</table>
</div>
</div>

<!-- BAYİLER -->
<div class="section" id="sec-bayiler">
<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">🏢 Bayiler</h3>
<button class="btn btn-success" onclick="bayiModal()">+ Yeni Bayi</button>
</div>
<table>
<thead><tr><th>Firma</th><th>Yetkili</th><th>Telefon</th><th>Pazarlamacı</th><th>İşlem</th></tr></thead>
<tbody id="bayilerTablo"></tbody>
</table>
</div>
</div>

<!-- PAZARLAMACILAR -->
<div class="section" id="sec-pazarlamacilar">
<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">👨‍💼 Pazarlamacılar</h3>
<button class="btn btn-success" onclick="pazarlamaciModal()">+ Yeni Pazarlamacı</button>
</div>
<table>
<thead><tr><th>Ad Soyad</th><th>Telefon</th><th>E-posta</th><th>Bayi Sayısı</th><th>İşlem</th></tr></thead>
<tbody id="pazarlamacilarTablo"></tbody>
</table>
</div>
</div>

<!-- MARKALAR -->
<div class="section" id="sec-markalar">
<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">🏷️ Markalar</h3>
<button class="btn btn-success" onclick="markaModal()">+ Yeni Marka</button>
</div>
<table>
<thead><tr><th>Marka</th><th>Alış İsk.</th><th>Kar Marjı</th><th>Ürün</th><th>İşlem</th></tr></thead>
<tbody id="markalarTablo"></tbody>
</table>
</div>
</div>

<!-- ÜRÜNLER -->
<div class="section" id="sec-urunler">
<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">📦 Ürünler</h3>
<div>
<button class="btn btn-success" onclick="urunModal()">+ Tek Ürün</button>
<button class="btn btn-info" onclick="excelModal()">📥 Excel Yükle</button>
</div>
</div>
<div style="margin-bottom:15px">
<input type="text" class="search-box" placeholder="Ürün ara..." id="urunAra" oninput="urunFiltrele()">
<select class="form-control" style="width:200px;display:inline-block;margin-left:10px" id="urunMarkaFiltre" onchange="urunFiltrele()"><option value="">Tüm Markalar</option></select>
</div>
<table>
<thead><tr><th>Kod</th><th>Ürün Adı</th><th>Marka</th><th>Liste</th><th>Satış</th><th>İşlem</th></tr></thead>
<tbody id="urunlerTablo"></tbody>
</table>
</div>
</div>

<!-- ÖDEME ŞEKİLLERİ -->
<div class="section" id="sec-odemeler">
<div class="card">
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px">
<h3 style="margin:0;border:0;padding:0">💳 Ödeme Şekilleri</h3>
<button class="btn btn-success" onclick="odemeModal()">+ Yeni</button>
</div>
<table>
<thead><tr><th>Ödeme Şekli</th><th>İskonto</th><th>Açıklama</th><th>İşlem</th></tr></thead>
<tbody id="odemelerTablo"></tbody>
</table>
</div>
</div>

<!-- AYARLAR -->
<div class="section" id="sec-ayarlar">
<div class="card">
<h3>⚙️ Firma Ayarları</h3>
<div class="form-group"><label>Firma Adı</label><input type="text" class="form-control" id="ayarFirmaAdi"></div>
<div class="form-group"><label>Adres</label><input type="text" class="form-control" id="ayarAdres"></div>
<div class="form-group"><label>Telefon</label><input type="text" class="form-control" id="ayarTel"></div>
<div class="form-group"><label>E-posta</label><input type="text" class="form-control" id="ayarEmail"></div>
<div class="form-group"><label>KDV %</label><input type="number" class="form-control" id="ayarKdv"></div>
<div class="form-group"><label>Eşleşme Eşiği % (benzerlik oranı)</label><input type="number" class="form-control" id="ayarEslesmeEsik" min="30" max="100"></div>
<button class="btn btn-success" onclick="ayarlariKaydet()">💾 Kaydet</button>
</div>
</div>

</div>
</div>

<!-- MODALS -->
<div class="modal" id="markaModalDiv"><div class="modal-content">
<h3>🏷️ Marka</h3>
<input type="hidden" id="markaId">
<div class="form-group"><label>Marka Adı</label><input type="text" class="form-control" id="markaAd"></div>
<div class="form-group"><label>Alış İskontosu %</label><input type="number" class="form-control" id="markaAlisIsk" value="0"></div>
<div class="form-group"><label>Kar Marjı %</label><input type="number" class="form-control" id="markaKarMarji" value="0"></div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="markaKaydet()">💾 Kaydet</button><button class="btn btn-danger" onclick="kapat('markaModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="urunModalDiv"><div class="modal-content">
<h3>📦 Ürün</h3>
<div class="form-group"><label>Marka</label><select class="form-control" id="urunMarka"></select></div>
<div class="form-group"><label>Ürün Kodu</label><input type="text" class="form-control" id="urunKod"></div>
<div class="form-group"><label>Ürün Adı</label><input type="text" class="form-control" id="urunAd"></div>
<div class="form-group"><label>Birim</label><input type="text" class="form-control" id="urunBirim" value="Adet"></div>
<div class="form-group"><label>Liste Fiyatı</label><input type="number" class="form-control" id="urunFiyat" step="0.01"></div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="urunKaydet()">💾 Kaydet</button><button class="btn btn-danger" onclick="kapat('urunModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="excelModalDiv"><div class="modal-content">
<h3>📥 Excel'den Toplu Yükle</h3>
<div class="alert alert-info">Format: Ürün Kodu | Ürün Adı | Birim | Liste Fiyatı</div>
<div class="form-group"><label>Marka</label><select class="form-control" id="excelMarka"></select></div>
<div class="form-group">
<label>Excel Dosyası</label>
<div class="file-upload" onclick="document.getElementById('excelDosya').click()">
<div style="font-size:50px">📊</div>
<p id="excelDosyaAd">Excel seçin (.xlsx)</p>
</div>
<input type="file" id="excelDosya" accept=".xlsx,.xls" style="display:none" onchange="this.previousElementSibling.querySelector('p').textContent='✅ '+this.files[0]?.name">
</div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="excelYukle()">📤 Yükle</button><button class="btn btn-danger" onclick="kapat('excelModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="odemeModalDiv"><div class="modal-content">
<h3>💳 Ödeme Şekli</h3>
<input type="hidden" id="odemeId">
<div class="form-group"><label>Ad</label><input type="text" class="form-control" id="odemeAdi"></div>
<div class="form-group"><label>İskonto % (negatif=artış)</label><input type="number" class="form-control" id="odemeIsk" value="0"></div>
<div class="form-group"><label>Açıklama</label><input type="text" class="form-control" id="odemeAcik"></div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="odemeKaydet()">💾 Kaydet</button><button class="btn btn-danger" onclick="kapat('odemeModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="bayiModalDiv"><div class="modal-content">
<h3>🏢 Bayi</h3>
<input type="hidden" id="bayiId">
<div style="display:grid;grid-template-columns:1fr 1fr;gap:15px">
<div class="form-group"><label>Kullanıcı Adı</label><input type="text" class="form-control" id="bayiKullanici"></div>
<div class="form-group"><label>Şifre</label><input type="password" class="form-control" id="bayiSifre"></div>
<div class="form-group"><label>Firma Adı</label><input type="text" class="form-control" id="bayiFirma"></div>
<div class="form-group"><label>Yetkili</label><input type="text" class="form-control" id="bayiYetkili"></div>
<div class="form-group"><label>Telefon</label><input type="text" class="form-control" id="bayiTel"></div>
<div class="form-group"><label>E-posta</label><input type="email" class="form-control" id="bayiEmail"></div>
<div class="form-group"><label>Pazarlamacı</label><select class="form-control" id="bayiPazarlamaci"></select></div>
<div class="form-group"><label>Özel İskonto %</label><input type="number" class="form-control" id="bayiIskonto" value="0"></div>
</div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="bayiKaydet()">💾 Kaydet</button><button class="btn btn-danger" onclick="kapat('bayiModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="pazarlamaciModalDiv"><div class="modal-content">
<h3>👨‍💼 Pazarlamacı</h3>
<input type="hidden" id="pazarlamaciId">
<div class="form-group"><label>Ad Soyad</label><input type="text" class="form-control" id="pazarlamaciAd"></div>
<div class="form-group"><label>Kullanıcı Adı</label><input type="text" class="form-control" id="pazarlamaciKullanici"></div>
<div class="form-group"><label>Şifre</label><input type="password" class="form-control" id="pazarlamaciSifre"></div>
<div class="form-group"><label>Telefon</label><input type="text" class="form-control" id="pazarlamaciTel"></div>
<div class="form-group"><label>E-posta</label><input type="email" class="form-control" id="pazarlamaciEmail"></div>
<div style="display:flex;gap:10px"><button class="btn btn-success" onclick="pazarlamaciKaydet()">💾 Kaydet</button><button class="btn btn-danger" onclick="kapat('pazarlamaciModalDiv')">İptal</button></div>
</div></div>

<div class="modal" id="teklifDetayModalDiv"><div class="modal-content">
<h3>📋 Teklif Detayı</h3>
<div id="teklifDetayIcerik"></div>
<div style="display:flex;gap:10px;margin-top:20px">
<button class="btn btn-success" id="btnOnayla" onclick="teklifOnayla()">✅ Onayla</button>
<button class="btn btn-danger" id="btnReddet" onclick="teklifReddet()">❌ Reddet</button>
<button class="btn btn-warning" onclick="kapat('teklifDetayModalDiv')">Kapat</button>
</div>
</div></div>

<script>
let markalar=[],urunler=[],bayiler=[],pazarlamacilar=[],teklifler=[],odemeSekilleri=[],ayarlar={};
let aktifTeklifId=null;

async function login(){
const r=await fetch('/api/admin/giris',{method:'POST',headers:{'Content-Type':'application/json'},
body:JSON.stringify({kullanici:document.getElementById('loginUser').value,sifre:document.getElementById('loginPass').value})});
if((await r.json()).ok){document.getElementById('loginPage').style.display='none';document.getElementById('adminPanel').style.display='block';yukle();}
else alert('Hatalı giriş!');
}
function logout(){location.reload();}
function showSection(s){
document.querySelectorAll('.section').forEach(x=>x.classList.remove('active'));
document.querySelectorAll('.sidebar a').forEach(x=>x.classList.remove('active'));
document.getElementById('sec-'+s).classList.add('active');
document.getElementById('nav-'+s).classList.add('active');
const titles={'dashboard':'Dashboard','teklifler':'Teklifler','bayiler':'Bayiler','pazarlamacilar':'Pazarlamacılar','markalar':'Markalar','urunler':'Ürünler','odemeler':'Ödeme Şekilleri','ayarlar':'Ayarlar'};
document.getElementById('pageTitle').textContent=titles[s]||s;
}
function kapat(id){document.getElementById(id).classList.remove('show');}

async function yukle(){
const [m,u,b,p,t,o,a]=await Promise.all([
fetch('/api/markalar').then(r=>r.json()),
fetch('/api/urunler').then(r=>r.json()),
fetch('/api/bayiler').then(r=>r.json()),
fetch('/api/pazarlamacilar').then(r=>r.json()),
fetch('/api/teklifler').then(r=>r.json()),
fetch('/api/odeme-sekilleri').then(r=>r.json()),
fetch('/api/ayarlar').then(r=>r.json())
]);
markalar=m;urunler=u;bayiler=b;pazarlamacilar=p;teklifler=t;odemeSekilleri=o;ayarlar=a;
renderAll();
}

function renderAll(){
// Eşleşmeyen ürün sayısı
const eslesmeyen_teklifler=teklifler.filter(t=>{
const e=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
return e.length>0 && !t.yonetici_onay;
});

document.getElementById('stBekleyen').textContent=teklifler.filter(t=>!t.yonetici_onay&&t.durum!='reddedildi').length;
document.getElementById('stEslesmeyen').textContent=eslesmeyen_teklifler.length;
document.getElementById('stTeklif').textContent=teklifler.length;
document.getElementById('stUrun').textContent=urunler.length;

// Eşleşme uyarı kartı
if(eslesmeyen_teklifler.length>0){
document.getElementById('eslesmeUyariCard').style.display='block';
document.getElementById('eslesmeUyariListe').innerHTML=eslesmeyen_teklifler.map(t=>{
const e=JSON.parse(t.eslesmeyen_urunler);
return `<div class="eslesmeyen-box">
<b>${t.teklif_no}</b> - ${t.firma_adi||'Bayi'}<br>
<small>Bulunamayan: ${e.map(x=>x.ad).join(', ')}</small>
<button class="btn btn-sm btn-info" style="float:right" onclick="teklifDetay(${t.id})">Detay</button>
</div>`;
}).join('');
}else{
document.getElementById('eslesmeUyariCard').style.display='none';
}

// Bekleyen teklifler
document.getElementById('bekleyenTablo').innerHTML=teklifler.filter(t=>!t.yonetici_onay&&t.durum!='reddedildi').map(t=>{
const e=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
return `<tr>
<td><b>${t.teklif_no}</b></td>
<td>${t.firma_adi||'-'}</td>
<td>${(t.created_at||'').slice(0,10)}</td>
<td>${t.genel_toplam?Number(t.genel_toplam).toLocaleString('tr-TR')+' TL':'-'}</td>
<td>${e.length>0?'<span class="badge uyari">⚠️ '+e.length+' ürün yok</span>':'✅'}</td>
<td>
<button class="btn btn-sm btn-info" onclick="teklifDetay(${t.id})">Detay</button>
<button class="btn btn-sm btn-success" onclick="hizliOnayla(${t.id})">✅</button>
<button class="btn btn-sm btn-danger" onclick="hizliReddet(${t.id})">❌</button>
</td>
</tr>`;
}).join('')||'<tr><td colspan="6" style="text-align:center;color:#999">Bekleyen teklif yok</td></tr>';

// Tüm teklifler
document.getElementById('tekliflerTablo').innerHTML=teklifler.map(t=>{
const e=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
return `<tr>
<td><b>${t.teklif_no}</b></td>
<td>${t.firma_adi||'-'}</td>
<td>${(t.created_at||'').slice(0,10)}</td>
<td>${t.genel_toplam?Number(t.genel_toplam).toLocaleString('tr-TR')+' TL':'-'}</td>
<td><span class="badge ${t.yonetici_onay?'onaylandi':t.durum=='reddedildi'?'reddedildi':'bekliyor'}">${t.yonetici_onay?'Onaylandı':t.durum=='reddedildi'?'Reddedildi':'Bekliyor'}</span></td>
<td>${e.length>0?'<span class="badge uyari">⚠️ '+e.length+'</span>':'✅'}</td>
<td>
<button class="btn btn-sm btn-info" onclick="teklifDetay(${t.id})">Detay</button>
${t.yonetici_onay?'<a href="/api/teklif/'+t.id+'/pdf" target="_blank" class="btn btn-sm btn-warning">PDF</a>':''}
</td>
</tr>`;
}).join('');

// Markalar
document.getElementById('markalarTablo').innerHTML=markalar.map(m=>`<tr>
<td><b>${m.ad}</b></td>
<td>%${m.alis_iskonto}</td>
<td>%${m.kar_marji}</td>
<td>${urunler.filter(u=>u.marka_id==m.id).length}</td>
<td>
<button class="btn btn-sm btn-primary" onclick="markaDuzenle(${m.id})">✏️</button>
<button class="btn btn-sm btn-danger" onclick="markaSil(${m.id})">🗑️</button>
</td>
</tr>`).join('');

// Ürünler
renderUrunler();

// Ödemeler
document.getElementById('odemelerTablo').innerHTML=odemeSekilleri.map(o=>`<tr>
<td><b>${o.ad}</b></td>
<td style="color:${o.iskonto>0?'green':o.iskonto<0?'red':'black'}">${o.iskonto>0?'+':''}${o.iskonto}%</td>
<td>${o.aciklama||'-'}</td>
<td><button class="btn btn-sm btn-primary" onclick="odemeDuzenle(${o.id})">✏️</button></td>
</tr>`).join('');

// Bayiler
document.getElementById('bayilerTablo').innerHTML=bayiler.map(b=>{
const paz=pazarlamacilar.find(p=>p.id==b.pazarlamaci_id);
return `<tr>
<td><b>${b.firma_adi}</b></td>
<td>${b.yetkili_adi||'-'}</td>
<td>${b.telefon||'-'}</td>
<td>${paz?paz.ad_soyad:'<span style="color:#999">-</span>'}</td>
<td>
<button class="btn btn-sm btn-primary" onclick="bayiDuzenle(${b.id})">✏️</button>
<button class="btn btn-sm btn-danger" onclick="bayiSil(${b.id})">🗑️</button>
</td>
</tr>`;
}).join('');

// Pazarlamacılar
document.getElementById('pazarlamacilarTablo').innerHTML=pazarlamacilar.map(p=>`<tr>
<td><b>${p.ad_soyad}</b></td>
<td>${p.telefon||'-'}</td>
<td>${p.email||'-'}</td>
<td>${bayiler.filter(b=>b.pazarlamaci_id==p.id).length}</td>
<td>
<button class="btn btn-sm btn-primary" onclick="pazarlamaciDuzenle(${p.id})">✏️</button>
<button class="btn btn-sm btn-danger" onclick="pazarlamaciSil(${p.id})">🗑️</button>
</td>
</tr>`).join('');

// Selectler
selectleriGuncelle();

// Ayarlar
document.getElementById('ayarFirmaAdi').value=ayarlar.firma_adi||'';
document.getElementById('ayarAdres').value=ayarlar.firma_adres||'';
document.getElementById('ayarTel').value=ayarlar.firma_tel||'';
document.getElementById('ayarEmail').value=ayarlar.firma_email||'';
document.getElementById('ayarKdv').value=ayarlar.kdv_oran||20;
document.getElementById('ayarEslesmeEsik').value=ayarlar.eslesme_esik||50;
}

function renderUrunler(){
const ara=document.getElementById('urunAra').value.toLowerCase();
const mf=document.getElementById('urunMarkaFiltre').value;
let f=urunler;
if(ara)f=f.filter(u=>(u.urun_adi||'').toLowerCase().includes(ara)||(u.urun_kodu||'').toLowerCase().includes(ara));
if(mf)f=f.filter(u=>u.marka_id==mf);
document.getElementById('urunlerTablo').innerHTML=f.slice(0,100).map(u=>{
const m=markalar.find(x=>x.id==u.marka_id);
return `<tr>
<td>${u.urun_kodu||'-'}</td>
<td>${u.urun_adi}</td>
<td>${m?m.ad:'-'}</td>
<td>${Number(u.liste_fiyat).toLocaleString('tr-TR')} ₺</td>
<td><b>${Number(u.satis_fiyat).toLocaleString('tr-TR')} ₺</b></td>
<td><button class="btn btn-sm btn-danger" onclick="urunSil(${u.id})">×</button></td>
</tr>`;
}).join('');
}
function urunFiltrele(){renderUrunler();}

function selectleriGuncelle(){
const mOpts='<option value="">Seçin</option>'+markalar.map(m=>`<option value="${m.id}">${m.ad}</option>`).join('');
const pOpts='<option value="">Seçin</option>'+pazarlamacilar.map(p=>`<option value="${p.id}">${p.ad_soyad}</option>`).join('');
['urunMarka','excelMarka','urunMarkaFiltre'].forEach(id=>{const el=document.getElementById(id);if(el)el.innerHTML=mOpts;});
if(document.getElementById('bayiPazarlamaci'))document.getElementById('bayiPazarlamaci').innerHTML=pOpts;
}

// MARKA
function markaModal(){document.getElementById('markaId').value='';document.getElementById('markaAd').value='';document.getElementById('markaAlisIsk').value='0';document.getElementById('markaKarMarji').value='0';document.getElementById('markaModalDiv').classList.add('show');}
function markaDuzenle(id){const m=markalar.find(x=>x.id==id);document.getElementById('markaId').value=m.id;document.getElementById('markaAd').value=m.ad;document.getElementById('markaAlisIsk').value=m.alis_iskonto;document.getElementById('markaKarMarji').value=m.kar_marji;document.getElementById('markaModalDiv').classList.add('show');}
async function markaKaydet(){
const id=document.getElementById('markaId').value;
await fetch(id?'/api/marka/'+id:'/api/marka',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({ad:document.getElementById('markaAd').value,alis_iskonto:+document.getElementById('markaAlisIsk').value,kar_marji:+document.getElementById('markaKarMarji').value})});
kapat('markaModalDiv');yukle();
}
async function markaSil(id){if(confirm('Sil?')){await fetch('/api/marka/'+id,{method:'DELETE'});yukle();}}

// ÜRÜN
function urunModal(){document.getElementById('urunKod').value='';document.getElementById('urunAd').value='';document.getElementById('urunBirim').value='Adet';document.getElementById('urunFiyat').value='';document.getElementById('urunModalDiv').classList.add('show');}
async function urunKaydet(){
const markaId=document.getElementById('urunMarka').value;
if(!markaId){alert('Marka seçin!');return;}
const marka=markalar.find(m=>m.id==markaId);
const liste=+document.getElementById('urunFiyat').value;
const alis=liste*(1-(marka?.alis_iskonto||0)/100);
const satis=alis*(1+(marka?.kar_marji||0)/100);
await fetch('/api/urun',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({marka_id:+markaId,urun_kodu:document.getElementById('urunKod').value,urun_adi:document.getElementById('urunAd').value,birim:document.getElementById('urunBirim').value,liste_fiyat:liste,alis_fiyat:alis,satis_fiyat:satis})});
kapat('urunModalDiv');yukle();
}
async function urunSil(id){if(confirm('Sil?')){await fetch('/api/urun/'+id,{method:'DELETE'});yukle();}}

// EXCEL
function excelModal(){document.getElementById('excelDosya').value='';document.getElementById('excelDosyaAd').textContent='Excel seçin (.xlsx)';document.getElementById('excelModalDiv').classList.add('show');}
async function excelYukle(){
const markaId=document.getElementById('excelMarka').value;
const dosya=document.getElementById('excelDosya').files[0];
if(!markaId){alert('Marka seçin!');return;}
if(!dosya){alert('Dosya seçin!');return;}
const fd=new FormData();
fd.append('marka_id',markaId);
fd.append('dosya',dosya);
const r=await fetch('/api/urun/excel-yukle',{method:'POST',body:fd});
const d=await r.json();
alert(d.mesaj||'Yüklendi');
kapat('excelModalDiv');yukle();
}

// ÖDEME
function odemeModal(){document.getElementById('odemeId').value='';document.getElementById('odemeAdi').value='';document.getElementById('odemeIsk').value='0';document.getElementById('odemeAcik').value='';document.getElementById('odemeModalDiv').classList.add('show');}
function odemeDuzenle(id){const o=odemeSekilleri.find(x=>x.id==id);document.getElementById('odemeId').value=o.id;document.getElementById('odemeAdi').value=o.ad;document.getElementById('odemeIsk').value=o.iskonto;document.getElementById('odemeAcik').value=o.aciklama||'';document.getElementById('odemeModalDiv').classList.add('show');}
async function odemeKaydet(){
const id=document.getElementById('odemeId').value;
await fetch(id?'/api/odeme-sekli/'+id:'/api/odeme-sekli',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({ad:document.getElementById('odemeAdi').value,iskonto:+document.getElementById('odemeIsk').value,aciklama:document.getElementById('odemeAcik').value})});
kapat('odemeModalDiv');yukle();
}

// BAYİ
function bayiModal(){['bayiId','bayiKullanici','bayiSifre','bayiFirma','bayiYetkili','bayiTel','bayiEmail'].forEach(id=>document.getElementById(id).value='');document.getElementById('bayiIskonto').value='0';document.getElementById('bayiModalDiv').classList.add('show');}
function bayiDuzenle(id){const b=bayiler.find(x=>x.id==id);document.getElementById('bayiId').value=b.id;document.getElementById('bayiKullanici').value=b.kullanici_adi;document.getElementById('bayiSifre').value='';document.getElementById('bayiFirma').value=b.firma_adi;document.getElementById('bayiYetkili').value=b.yetkili_adi||'';document.getElementById('bayiTel').value=b.telefon||'';document.getElementById('bayiEmail').value=b.email||'';document.getElementById('bayiPazarlamaci').value=b.pazarlamaci_id||'';document.getElementById('bayiIskonto').value=b.ozel_iskonto||0;document.getElementById('bayiModalDiv').classList.add('show');}
async function bayiKaydet(){
const id=document.getElementById('bayiId').value;
const data={kullanici_adi:document.getElementById('bayiKullanici').value,firma_adi:document.getElementById('bayiFirma').value,yetkili_adi:document.getElementById('bayiYetkili').value,telefon:document.getElementById('bayiTel').value,email:document.getElementById('bayiEmail').value,pazarlamaci_id:document.getElementById('bayiPazarlamaci').value||null,ozel_iskonto:+document.getElementById('bayiIskonto').value};
if(document.getElementById('bayiSifre').value)data.sifre=document.getElementById('bayiSifre').value;
await fetch(id?'/api/bayi/'+id:'/api/bayi',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
kapat('bayiModalDiv');yukle();
}
async function bayiSil(id){if(confirm('Sil?')){await fetch('/api/bayi/'+id,{method:'DELETE'});yukle();}}

// PAZARLAMACI
function pazarlamaciModal(){['pazarlamaciId','pazarlamaciAd','pazarlamaciKullanici','pazarlamaciSifre','pazarlamaciTel','pazarlamaciEmail'].forEach(id=>document.getElementById(id).value='');document.getElementById('pazarlamaciModalDiv').classList.add('show');}
function pazarlamaciDuzenle(id){const p=pazarlamacilar.find(x=>x.id==id);document.getElementById('pazarlamaciId').value=p.id;document.getElementById('pazarlamaciAd').value=p.ad_soyad;document.getElementById('pazarlamaciKullanici').value=p.kullanici_adi;document.getElementById('pazarlamaciSifre').value='';document.getElementById('pazarlamaciTel').value=p.telefon||'';document.getElementById('pazarlamaciEmail').value=p.email||'';document.getElementById('pazarlamaciModalDiv').classList.add('show');}
async function pazarlamaciKaydet(){
const id=document.getElementById('pazarlamaciId').value;
const data={ad_soyad:document.getElementById('pazarlamaciAd').value,kullanici_adi:document.getElementById('pazarlamaciKullanici').value,telefon:document.getElementById('pazarlamaciTel').value,email:document.getElementById('pazarlamaciEmail').value};
if(document.getElementById('pazarlamaciSifre').value)data.sifre=document.getElementById('pazarlamaciSifre').value;
await fetch(id?'/api/pazarlamaci/'+id:'/api/pazarlamaci',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
kapat('pazarlamaciModalDiv');yukle();
}
async function pazarlamaciSil(id){if(confirm('Sil?')){await fetch('/api/pazarlamaci/'+id,{method:'DELETE'});yukle();}}

// TEKLİF
async function teklifDetay(id){
aktifTeklifId=id;
const r=await fetch('/api/teklif/'+id+'/detay');
const t=await r.json();

let html=`<p><b>Teklif No:</b> ${t.teklif_no}</p>
<p><b>Bayi:</b> ${t.firma_adi||'-'}</p>
<p><b>Tarih:</b> ${t.created_at}</p>
<p><b>Durum:</b> ${t.yonetici_onay?'✅ Onaylandı':'⏳ Onay Bekliyor'}</p>`;

const urunler=t.urunler_json?JSON.parse(t.urunler_json):[];
if(urunler.length>0){
html+=`<div class="eslesen-box"><b>✅ Eşleşen Ürünler (${urunler.length})</b>`;
urunler.forEach(u=>{html+=`<div style="display:flex;justify-content:space-between;padding:5px 0;border-bottom:1px solid rgba(0,0,0,0.1)"><span>${u.urun_adi}</span><span>${u.miktar} × ${Number(u.birim_fiyat).toLocaleString('tr-TR')} ₺ = <b>${Number(u.toplam).toLocaleString('tr-TR')} ₺</b></span></div>`;});
html+=`</div>`;
}

const eslesmeyen=t.eslesmeyen_urunler?JSON.parse(t.eslesmeyen_urunler):[];
if(eslesmeyen.length>0){
html+=`<div class="eslesmeyen-box"><b>⚠️ FİYAT BULUNAMAYAN ÜRÜNLER (${eslesmeyen.length})</b><p style="font-size:12px;color:#856404">Bu ürünler için tedarikçiden fiyat sorgulaması yapılması gerekiyor!</p>`;
eslesmeyen.forEach(u=>{html+=`<div style="padding:5px 0;border-bottom:1px solid rgba(0,0,0,0.1)">❌ ${u.ad} - ${u.miktar} ${u.birim}</div>`;});
html+=`</div>`;
}

html+=`<hr><p><b>Ara Toplam:</b> ${Number(t.ara_toplam||0).toLocaleString('tr-TR')} TL</p>`;
html+=`<p><b>KDV:</b> ${Number(t.kdv_tutar||0).toLocaleString('tr-TR')} TL</p>`;
html+=`<p style="font-size:18px"><b>GENEL TOPLAM:</b> ${Number(t.genel_toplam||0).toLocaleString('tr-TR')} TL</p>`;

document.getElementById('teklifDetayIcerik').innerHTML=html;
document.getElementById('btnOnayla').style.display=t.yonetici_onay?'none':'inline-block';
document.getElementById('btnReddet').style.display=t.yonetici_onay?'none':'inline-block';
document.getElementById('teklifDetayModalDiv').classList.add('show');
}

async function hizliOnayla(id){if(confirm('Onayla?')){await fetch('/api/teklif/'+id+'/onayla',{method:'POST'});yukle();}}
async function hizliReddet(id){const n=prompt('Red nedeni:');if(n!==null){await fetch('/api/teklif/'+id+'/reddet',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({neden:n})});yukle();}}
async function teklifOnayla(){await fetch('/api/teklif/'+aktifTeklifId+'/onayla',{method:'POST'});kapat('teklifDetayModalDiv');yukle();}
async function teklifReddet(){const n=prompt('Red nedeni:');if(n!==null){await fetch('/api/teklif/'+aktifTeklifId+'/reddet',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({neden:n})});kapat('teklifDetayModalDiv');yukle();}}

// AYARLAR
async function ayarlariKaydet(){
await fetch('/api/ayarlar',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({firma_adi:document.getElementById('ayarFirmaAdi').value,firma_adres:document.getElementById('ayarAdres').value,firma_tel:document.getElementById('ayarTel').value,firma_email:document.getElementById('ayarEmail').value,kdv_oran:document.getElementById('ayarKdv').value,eslesme_esik:document.getElementById('ayarEslesmeEsik').value})});
alert('Kaydedildi!');yukle();
}
</script>
</body>
</html>"""

# ==================== API ROUTES ====================
@app.get("/",response_class=HTMLResponse)
def home():return BAYI_LOGIN

@app.get("/bayi",response_class=HTMLResponse)
def bayi_login():return BAYI_LOGIN

@app.get("/bayi/panel",response_class=HTMLResponse)
def bayi_panel():return BAYI_PANEL

@app.get("/admin",response_class=HTMLResponse)
def admin():return ADMIN_HTML

@app.post("/api/admin/giris")
def admin_giris(data:dict):
    conn=get_db()
    u=conn.execute("SELECT * FROM yoneticiler WHERE kullanici_adi=? AND sifre=?",(data['kullanici'],hash_password(data['sifre']))).fetchone()
    conn.close()
    return {"ok":bool(u)}

@app.post("/api/bayi/giris")
def bayi_giris(data:dict):
    conn=get_db()
    b=conn.execute("SELECT * FROM bayiler WHERE kullanici_adi=? AND sifre=?",(data['kullanici'],hash_password(data['sifre']))).fetchone()
    conn.close()
    if b:return {"ok":True,"bayi_id":b['id'],"firma_adi":b['firma_adi']}
    return {"ok":False,"hata":"Kullanıcı adı veya şifre hatalı"}

# MARKALAR
@app.get("/api/markalar")
def markalar_list():
    conn=get_db();rows=conn.execute("SELECT * FROM markalar ORDER BY ad").fetchall();conn.close()
    return [dict(r) for r in rows]

@app.post("/api/marka")
def marka_ekle(data:dict):
    conn=get_db()
    conn.execute("INSERT INTO markalar(ad,alis_iskonto,kar_marji)VALUES(?,?,?)",(data['ad'],data.get('alis_iskonto',0),data.get('kar_marji',0)))
    conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/marka/{id}")
def marka_guncelle(id:int,data:dict):
    conn=get_db()
    conn.execute("UPDATE markalar SET ad=?,alis_iskonto=?,kar_marji=? WHERE id=?",(data['ad'],data.get('alis_iskonto',0),data.get('kar_marji',0),id))
    conn.commit();conn.close()
    return {"ok":True}

@app.delete("/api/marka/{id}")
def marka_sil(id:int):
    conn=get_db();conn.execute("DELETE FROM markalar WHERE id=?",(id,));conn.commit();conn.close()
    return {"ok":True}

# ÜRÜNLER
@app.get("/api/urunler")
def urunler_list():
    conn=get_db();rows=conn.execute("SELECT * FROM urunler ORDER BY urun_adi").fetchall();conn.close()
    return [dict(r) for r in rows]

@app.post("/api/urun")
def urun_ekle(data:dict):
    conn=get_db()
    conn.execute("INSERT INTO urunler(marka_id,urun_kodu,urun_adi,birim,liste_fiyat,alis_fiyat,satis_fiyat)VALUES(?,?,?,?,?,?,?)",
        (data.get('marka_id'),data.get('urun_kodu'),data['urun_adi'],data.get('birim','Adet'),data.get('liste_fiyat',0),data.get('alis_fiyat',0),data.get('satis_fiyat',0)))
    conn.commit();conn.close()
    return {"ok":True}

@app.delete("/api/urun/{id}")
def urun_sil(id:int):
    conn=get_db();conn.execute("DELETE FROM urunler WHERE id=?",(id,));conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/urun/excel-yukle")
async def excel_yukle(marka_id:int=Form(...),dosya:UploadFile=File(...)):
    try:
        import openpyxl
        conn=get_db()
        marka=conn.execute("SELECT * FROM markalar WHERE id=?",(marka_id,)).fetchone()
        if not marka:
            conn.close()
            return {"mesaj":"Marka bulunamadı"}
        
        content = await dosya.read()
        wb=openpyxl.load_workbook(BytesIO(content))
        ws=wb.active
        sayac=0
        
        for row in ws.iter_rows(min_row=2,values_only=True):
            if not row or not any(row):
                continue
            
            kod=str(row[0]).strip() if row[0] else ""
            ad=str(row[1]).strip() if len(row)>1 and row[1] else kod
            if not ad:continue
            
            birim=str(row[2]).strip() if len(row)>2 and row[2] else "Adet"
            
            liste_raw = row[3] if len(row)>3 else 0
            if liste_raw is None:
                liste = 0
            elif isinstance(liste_raw, (int, float)):
                liste = float(liste_raw)
            else:
                liste_str = str(liste_raw).replace(',','.').replace(' ','').replace('TL','').replace('₺','')
                liste = float(liste_str) if liste_str else 0
            
            alis=liste*(1-float(marka['alis_iskonto'])/100)
            satis=alis*(1+float(marka['kar_marji'])/100)
            
            conn.execute("INSERT INTO urunler(marka_id,urun_kodu,urun_adi,birim,liste_fiyat,alis_fiyat,satis_fiyat)VALUES(?,?,?,?,?,?,?)",
                (marka_id,kod,ad,birim,liste,alis,satis))
            sayac+=1
        
        conn.commit()
        conn.close()
        return {"mesaj":f"✅ {sayac} ürün yüklendi!"}
    except Exception as e:
        return {"mesaj":f"❌ Hata: {str(e)}"}

# ÜRÜN EŞLEŞTİRME KONTROLÜ
@app.post("/api/urun/eslesme-kontrol")
async def eslesme_kontrol(bayi_id:int=Form(...),dosya:UploadFile=File(None),manuel_liste:str=Form("")):
    conn=get_db()
    urunler_db=conn.execute("SELECT * FROM urunler").fetchall()
    urunler_list=[dict(r) for r in urunler_db]
    
    ayar=conn.execute("SELECT deger FROM ayarlar WHERE anahtar='eslesme_esik'").fetchone()
    esik=int(ayar['deger']) if ayar else 50
    conn.close()
    
    # Dosyadan veya manuel listeden ürünleri çıkar
    items = []
    
    if dosya and dosya.filename:
        content = await dosya.read()
        if dosya.filename.lower().endswith(('.xlsx', '.xls')):
            items = parse_excel_for_matching(content)
        elif dosya.filename.lower().endswith('.pdf'):
            items = parse_pdf_for_matching(content)
    
    if manuel_liste.strip():
        items.extend(parse_text_for_matching(manuel_liste))
    
    # Eşleştirme yap
    eslesen = []
    eslesmeyen = []
    
    for item in items:
        search_text = f"{item['kod']} {item['ad']}".strip()
        match, score = find_best_match(search_text, urunler_list, esik)
        
        if match:
            eslesen.append({
                'urun_id': match['id'],
                'urun_adi': match['urun_adi'],
                'urun_kodu': match.get('urun_kodu', ''),
                'birim': match.get('birim', 'Adet'),
                'satis_fiyat': match['satis_fiyat'],
                'miktar': item['miktar'],
                'toplam': match['satis_fiyat'] * item['miktar'],
                'eslesme_skoru': score,
                'aranan': item['ad']
            })
        else:
            eslesmeyen.append({
                'ad': item['ad'],
                'kod': item['kod'],
                'miktar': item['miktar'],
                'birim': item['birim']
            })
    
    return {"eslesen": eslesen, "eslesmeyen": eslesmeyen}

# ÖDEME ŞEKİLLERİ
@app.get("/api/odeme-sekilleri")
def odeme_sekilleri():
    conn=get_db();rows=conn.execute("SELECT * FROM odeme_sekilleri WHERE aktif=1").fetchall();conn.close()
    return [dict(r) for r in rows]

@app.post("/api/odeme-sekli")
def odeme_ekle(data:dict):
    conn=get_db()
    conn.execute("INSERT INTO odeme_sekilleri(ad,iskonto,aciklama)VALUES(?,?,?)",(data['ad'],data.get('iskonto',0),data.get('aciklama')))
    conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/odeme-sekli/{id}")
def odeme_guncelle(id:int,data:dict):
    conn=get_db()
    conn.execute("UPDATE odeme_sekilleri SET ad=?,iskonto=?,aciklama=? WHERE id=?",(data['ad'],data.get('iskonto',0),data.get('aciklama'),id))
    conn.commit();conn.close()
    return {"ok":True}

# BAYİLER
@app.get("/api/bayiler")
def bayiler_list():
    conn=get_db();rows=conn.execute("SELECT * FROM bayiler WHERE aktif=1 ORDER BY firma_adi").fetchall();conn.close()
    return [dict(r) for r in rows]

@app.post("/api/bayi")
def bayi_ekle(data:dict):
    conn=get_db()
    conn.execute("INSERT INTO bayiler(kullanici_adi,sifre,firma_adi,yetkili_adi,telefon,email,pazarlamaci_id,ozel_iskonto)VALUES(?,?,?,?,?,?,?,?)",
        (data['kullanici_adi'],hash_password(data.get('sifre','1234')),data['firma_adi'],data.get('yetkili_adi'),data.get('telefon'),data.get('email'),data.get('pazarlamaci_id'),data.get('ozel_iskonto',0)))
    conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/bayi/{id}")
def bayi_guncelle(id:int,data:dict):
    conn=get_db()
    if data.get('sifre'):
        conn.execute("UPDATE bayiler SET kullanici_adi=?,sifre=?,firma_adi=?,yetkili_adi=?,telefon=?,email=?,pazarlamaci_id=?,ozel_iskonto=? WHERE id=?",
            (data['kullanici_adi'],hash_password(data['sifre']),data['firma_adi'],data.get('yetkili_adi'),data.get('telefon'),data.get('email'),data.get('pazarlamaci_id'),data.get('ozel_iskonto',0),id))
    else:
        conn.execute("UPDATE bayiler SET kullanici_adi=?,firma_adi=?,yetkili_adi=?,telefon=?,email=?,pazarlamaci_id=?,ozel_iskonto=? WHERE id=?",
            (data['kullanici_adi'],data['firma_adi'],data.get('yetkili_adi'),data.get('telefon'),data.get('email'),data.get('pazarlamaci_id'),data.get('ozel_iskonto',0),id))
    conn.commit();conn.close()
    return {"ok":True}

@app.delete("/api/bayi/{id}")
def bayi_sil(id:int):
    conn=get_db();conn.execute("UPDATE bayiler SET aktif=0 WHERE id=?",(id,));conn.commit();conn.close()
    return {"ok":True}

# PAZARLAMACILAR
@app.get("/api/pazarlamacilar")
def pazarlamacilar_list():
    conn=get_db();rows=conn.execute("SELECT * FROM pazarlamacilar WHERE aktif=1 ORDER BY ad_soyad").fetchall();conn.close()
    return [dict(r) for r in rows]

@app.post("/api/pazarlamaci")
def pazarlamaci_ekle(data:dict):
    conn=get_db()
    conn.execute("INSERT INTO pazarlamacilar(kullanici_adi,sifre,ad_soyad,telefon,email)VALUES(?,?,?,?,?)",
        (data['kullanici_adi'],hash_password(data.get('sifre','1234')),data['ad_soyad'],data.get('telefon'),data.get('email')))
    conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/pazarlamaci/{id}")
def pazarlamaci_guncelle(id:int,data:dict):
    conn=get_db()
    if data.get('sifre'):
        conn.execute("UPDATE pazarlamacilar SET kullanici_adi=?,sifre=?,ad_soyad=?,telefon=?,email=? WHERE id=?",
            (data['kullanici_adi'],hash_password(data['sifre']),data['ad_soyad'],data.get('telefon'),data.get('email'),id))
    else:
        conn.execute("UPDATE pazarlamacilar SET kullanici_adi=?,ad_soyad=?,telefon=?,email=? WHERE id=?",
            (data['kullanici_adi'],data['ad_soyad'],data.get('telefon'),data.get('email'),id))
    conn.commit();conn.close()
    return {"ok":True}

@app.delete("/api/pazarlamaci/{id}")
def pazarlamaci_sil(id:int):
    conn=get_db();conn.execute("UPDATE pazarlamacilar SET aktif=0 WHERE id=?",(id,));conn.commit();conn.close()
    return {"ok":True}

# BAYİ TEKLİF TALEBİ
@app.post("/api/bayi/talep")
async def bayi_talep(
    bayi_id:int=Form(...),
    odeme_sekli_id:int=Form(...),
    notlar:str=Form(""),
    eslesen_urunler:str=Form("[]"),
    eslesmeyen_urunler:str=Form("[]"),
    dosya:UploadFile=File(None)
):
    conn=get_db()
    
    dosya_adi=None
    if dosya and dosya.filename:
        dosya_adi=f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{dosya.filename}"
        with open(f"uploads/musteriler/{dosya_adi}","wb") as f:
            f.write(await dosya.read())
    
    bayi=conn.execute("SELECT * FROM bayiler WHERE id=?",(bayi_id,)).fetchone()
    odeme=conn.execute("SELECT * FROM odeme_sekilleri WHERE id=?",(odeme_sekli_id,)).fetchone()
    
    # Eşleşen ürünlerden teklif oluştur
    eslesen = json.loads(eslesen_urunler)
    eslesmeyen = json.loads(eslesmeyen_urunler)
    
    # Fiyat hesaplama
    urunler_json = []
    ara_toplam = 0
    
    for u in eslesen:
        item = {
            'urun_id': u.get('urun_id'),
            'urun_adi': u.get('urun_adi'),
            'birim': u.get('birim', 'Adet'),
            'miktar': u.get('miktar', 1),
            'birim_fiyat': u.get('satis_fiyat', 0),
            'toplam': u.get('toplam', 0)
        }
        urunler_json.append(item)
        ara_toplam += item['toplam']
    
    # İskontolar
    odeme_isk = ara_toplam * float(odeme['iskonto'] if odeme else 0) / 100
    bayi_isk = ara_toplam * float(bayi['ozel_iskonto'] if bayi else 0) / 100
    
    kdv_oran = 20
    net = ara_toplam - odeme_isk - bayi_isk
    kdv_tutar = net * kdv_oran / 100
    genel_toplam = net + kdv_tutar
    
    # Teklif no
    cnt = conn.execute("SELECT COUNT(*) FROM teklifler").fetchone()[0] + 1
    teklif_no = f"TEK-{datetime.now().year}-{cnt:04d}"
    
    conn.execute("""INSERT INTO teklifler(
        teklif_no,bayi_id,pazarlamaci_id,odeme_sekli_id,
        urunler_json,eslesmeyen_urunler,
        ara_toplam,odeme_iskontosu,bayi_iskontosu,
        kdv_oran,kdv_tutar,genel_toplam,
        durum,yonetici_onay,notlar
    )VALUES(?,?,?,?,?,?,?,?,?,?,?,?,'bekliyor',0,?)""",
    (teklif_no, bayi_id, bayi['pazarlamaci_id'] if bayi else None, odeme_sekli_id,
     json.dumps(urunler_json), json.dumps(eslesmeyen),
     ara_toplam, odeme_isk, bayi_isk,
     kdv_oran, kdv_tutar, genel_toplam, notlar))
    
    conn.commit()
    conn.close()
    return {"ok": True, "teklif_no": teklif_no, "eslesmeyen_sayisi": len(eslesmeyen)}

@app.get("/api/bayi/{bayi_id}/teklifler")
def bayi_teklifleri(bayi_id:int):
    conn=get_db()
    rows=conn.execute("""SELECT t.*,o.ad as odeme_adi FROM teklifler t 
        LEFT JOIN odeme_sekilleri o ON t.odeme_sekli_id=o.id 
        WHERE t.bayi_id=? ORDER BY t.created_at DESC""",(bayi_id,)).fetchall()
    conn.close()
    return [dict(r) for r in rows]

# TEKLİFLER
@app.get("/api/teklifler")
def teklifler_list():
    conn=get_db()
    rows=conn.execute("""SELECT t.*,b.firma_adi,o.ad as odeme_adi FROM teklifler t 
        LEFT JOIN bayiler b ON t.bayi_id=b.id 
        LEFT JOIN odeme_sekilleri o ON t.odeme_sekli_id=o.id 
        ORDER BY t.created_at DESC""").fetchall()
    conn.close()
    return [dict(r) for r in rows]

@app.get("/api/teklif/{id}/detay")
def teklif_detay(id:int):
    conn=get_db()
    t=conn.execute("""SELECT t.*,b.firma_adi,o.ad as odeme_adi FROM teklifler t 
        LEFT JOIN bayiler b ON t.bayi_id=b.id 
        LEFT JOIN odeme_sekilleri o ON t.odeme_sekli_id=o.id 
        WHERE t.id=?""",(id,)).fetchone()
    conn.close()
    return dict(t) if t else {}

@app.post("/api/teklif/{id}/onayla")
def teklif_onayla(id:int):
    conn=get_db()
    conn.execute("UPDATE teklifler SET yonetici_onay=1,durum='onaylandi',onay_tarihi=? WHERE id=?",(datetime.now(),id))
    conn.commit();conn.close()
    return {"ok":True}

@app.post("/api/teklif/{id}/reddet")
def teklif_reddet(id:int,data:dict):
    conn=get_db()
    conn.execute("UPDATE teklifler SET durum='reddedildi',red_nedeni=? WHERE id=?",(data.get('neden',''),id))
    conn.commit();conn.close()
    return {"ok":True}

@app.get("/api/teklif/{id}/pdf")
def teklif_pdf(id:int):
    conn=get_db()
    teklif=conn.execute("SELECT * FROM teklifler WHERE id=?",(id,)).fetchone()
    if not teklif:
        conn.close()
        raise HTTPException(404)
    bayi=conn.execute("SELECT * FROM bayiler WHERE id=?",(teklif['bayi_id'],)).fetchone()
    ayarlar_rows=conn.execute("SELECT * FROM ayarlar").fetchall()
    conn.close()
    
    ayarlar={r['anahtar']:r['deger'] for r in ayarlar_rows}
    eslesmeyen=json.loads(teklif['eslesmeyen_urunler']) if teklif['eslesmeyen_urunler'] else []
    pdf_bytes=create_pdf(dict(teklif),dict(bayi) if bayi else {},ayarlar,eslesmeyen)
    
    return Response(content=pdf_bytes,media_type="application/pdf",
        headers={"Content-Disposition":f"inline; filename=Teklif_{teklif['teklif_no']}.pdf"})

# AYARLAR
@app.get("/api/ayarlar")
def ayarlar_get():
    conn=get_db();rows=conn.execute("SELECT * FROM ayarlar").fetchall();conn.close()
    return {r['anahtar']:r['deger'] for r in rows}

@app.post("/api/ayarlar")
def ayarlar_kaydet(data:dict):
    conn=get_db()
    for k,v in data.items():
        conn.execute("INSERT OR REPLACE INTO ayarlar(anahtar,deger)VALUES(?,?)",(k,str(v)))
    conn.commit();conn.close()
    return {"ok":True}

@app.get("/uploads/{path:path}")
def uploads(path:str):
    return FileResponse(f"uploads/{path}")

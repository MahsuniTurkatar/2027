import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

import glob, os, re, html as _html

# Çalışma kitabı: klasördeki en yeni yıllı dosya (2027_SBA.xlsx, ...) otomatik seçilir
# Betiğin kendi klasörüne bakar (Streamlit Cloud depo kökünden çalıştırsa da 2027/ klasörü bulunur)
_KLASOR = os.path.dirname(os.path.abspath(__file__))
_dosyalar = sorted(glob.glob(os.path.join(_KLASOR, "*_SBA.xlsx"))) or sorted(glob.glob("*_SBA.xlsx"))
EXCEL_FILE = _dosyalar[-1] if _dosyalar else os.path.join(_KLASOR, "2027_SBA.xlsx")
try:
    YIL = int(os.path.basename(EXCEL_FILE)[:4])
except Exception:
    YIL = 2027

st.set_page_config(
    page_title=f"H.Ü. SBA Etik Kurul {YIL} Analiz Portalı",
    layout="wide", page_icon="🔬"
)

RAPORTORLER_VARSAYILAN = [
    'Prof. Dr. M. Özgür UYANIK', 'Prof. Dr. Melih Önder BABAOĞLU',
    'Prof. Dr. Ayşe KİN İŞLER', 'Prof. Dr. Yavuz AYHAN',
    'Prof. Dr. Nazmiye Ebru ORTAÇ ERSOY', 'Prof. Dr. Gözde GİRGİN',
    'Doç. Dr. Kübra AYKAÇ', 'Doç. Dr. Tolga ÇAKMAK',
    'Doç. Dr. Burcu ERSÖZ ALAN', 'Doç. Dr. Ekim GÜMELER BÜYÜKBAYRAM',
    'Dr. Öğr. Üyesi Müge DEMİR', 'Dr. Öğr. Üyesi Arda ÇETİNKAYA',
]

@st.cache_data
def _uyeleri_oku():
    """Kurul üyeleri Excel'deki Üye_1 sayfasından okunur (yeni üye eklenince portal kendiliğinden günceller)."""
    try:
        u = pd.read_excel(EXCEL_FILE, sheet_name="Üye_1", header=None, usecols="B", skiprows=2, nrows=16)
        liste = [str(x).strip() for x in u.iloc[:,0].tolist()
                 if pd.notna(x) and str(x).strip() and str(x).strip() not in ("nan","None")]
        return liste or RAPORTORLER_VARSAYILAN
    except Exception:
        return RAPORTORLER_VARSAYILAN

RAPORTORLER = _uyeleri_oku()
NIT_KEYS = ['Bireysel Araştırma','Uzmanlık Tezi','Yüksek Lisans Tezi','Doktora Tezi']
NIT_KISA = ['Bireysel','Uzm. Tezi','YL Tezi','Doktora']
KARARLAR = ['ONAY','DÜZELTME','GÖRÜŞ','KAEK','RET','KAPSAM DIŞI','DURDURULDU','MÜKERRER']
KAR_RENK = {'ONAY':'#2E7D32','DÜZELTME':'#E65100','GÖRÜŞ':'#1565C0',
             'KAEK':'#4527A0','RET':'#C62828','KAPSAM DIŞI':'#616161',
             'DURDURULDU':'#B4530F','MÜKERRER':'#7F7F7F'}
KAR_EMO  = {'ONAY':'✅','DÜZELTME':'📝','GÖRÜŞ':'💬',
             'KAEK':'🏛','RET':'❌','KAPSAM DIŞI':'🚫','DURDURULDU':'⏸','MÜKERRER':'♊'}
G_CLR    = {'ONAY':('#E8F5E9','#2E7D32'),'DÜZELTME':('#FFF8E1','#E65100'),
             'GÖRÜŞ':('#E3F2FD','#1565C0'),'KAEK':('#EDE7F6','#4527A0'),
             'RET':('#FFEBEE','#C62828'),'KAPSAM DIŞI':('#F5F5F5','#616161'),
             'GERİ ÇEKİLDİ':('#FFF9C4','#795548'),
             'DURDURULDU':('#FFE9D6','#B4530F'),'MÜKERRER':('#EEEEEE','#7F7F7F'),'':('#FFF3E0','#C8502A')}

def _ilk(d, *adlar):
    for a in adlar:
        if a in d.columns: return d[a]
    return pd.Series(pd.NaT, index=d.index)

def izin_kolonlari(d):
    """İnceleme izni süre takibi — Excel'deki formüllerle birebir aynı mantık:
    yalnızca GÜNCEL DURUM = ONAY olanlar süre takibine girer; süre, uzatılmış bitiş varsa ondan hesaplanır."""
    bas = pd.to_datetime(_ilk(d,"İNCELEME İZNİ BAŞLANGIÇ"), errors="coerce")
    bit = pd.to_datetime(_ilk(d,"İNCELEME İZNİ BİTİŞ"), errors="coerce")
    uz  = pd.to_datetime(_ilk(d,"UZATILMIŞ BİTİŞ (güncel, elle gir)","UZATILMIŞ BİTİŞ (güncel, elle)"), errors="coerce")
    rap = _ilk(d,"SONUÇ RAPORU (GELDİ / GELMEDİ)","SONUÇ RAPORU (GELDİ/GELMEDİ)").astype(str).str.strip().str.upper()
    dur = d["GÜNCEL DURUM"].astype(str).str.strip() if "GÜNCEL DURUM" in d.columns else pd.Series("", index=d.index)
    onay = dur.eq("ONAY")
    gec = uz.where(uz.notna(), bit)
    bugun = pd.Timestamp.now().normalize()
    kalan = (gec - bugun).dt.days
    sd, rp, uy, us = [], [], [], []
    for i in d.index:
        b_, bi_, u_, g_, k_ = bas[i], bit[i], uz[i], gec[i], kalan[i]
        if onay[i] and pd.notna(g_):
            if pd.notna(b_) and bugun < b_: x = "⏳ BAŞLAMADI"
            elif pd.notna(k_) and k_ < 0:   x = "🔴 SÜRESİ DOLDU"
            else:                           x = "🟢 DEVAM EDİYOR"
        else: x = ""
        sd.append(x)
        if onay[i]:
            rp.append("✔ Rapor geldi" if rap[i]=="GELDİ" else ("⚠ Süre doldu, rapor gelmedi" if x=="🔴 SÜRESİ DOLDU" else ("⏳ Çalışma sürüyor" if x else "")))
        else: rp.append("")
        anyd = pd.notna(b_) or pd.notna(bi_) or pd.notna(u_)
        if anyd and not onay[i]: w_ = "⚠ ONAY YOK"
        elif onay[i] and not anyd: w_ = "⚠ TARİH YOK"
        elif pd.notna(b_) and pd.notna(bi_) and bi_ <= b_: w_ = "⚠ TARİH SIRASI"
        elif pd.notna(bi_) and pd.notna(u_) and u_ <= bi_: w_ = "⚠ UZATMA ≤ BİTİŞ"
        else: w_ = ""
        uy.append(w_)
        if pd.notna(u_) and pd.notna(bi_) and u_ > bi_:
            yr = round((u_ - bi_).days/365.25)
            us.append(yr if yr>=1 and bi_ + pd.DateOffset(years=yr) == u_ else "?")
        else: us.append("")
    f = lambda x: x.dt.strftime("%d/%m/%Y").fillna("")
    return pd.DataFrame({
        "SÜRE DURUMU": sd, "KALAN GÜN": kalan.where(pd.Series([v!="" for v in sd], index=d.index)),
        "İZİN BAŞLANGIÇ_FMT": f(bas), "İZİN BİTİŞ_FMT": f(bit),
        "UZATILMIŞ BİTİŞ_FMT": f(uz), "GEÇERLİ BİTİŞ_FMT": f(gec),
        "UZATMA SAYISI": us, "RAPOR DURUMU": rp, "İZİN UYARI": uy}, index=d.index)

IZIN_KOLONLARI = ["SÜRE DURUMU","KALAN GÜN","İZİN BAŞLANGIÇ_FMT","İZİN BİTİŞ_FMT","UZATILMIŞ BİTİŞ_FMT",
                  "GEÇERLİ BİTİŞ_FMT","UZATMA SAYISI","RAPOR DURUMU","İZİN UYARI"]

ISIM_ESKI_YENI = {"Doç. Dr. Ekim GÜMELER": "Doç. Dr. Ekim GÜMELER BÜYÜKBAYRAM"}
def _isim_birlestir(d):
    for c in ("RAPORTÖR 1","RAPORTÖR 2"):
        if c in d.columns:
            d[c] = d[c].replace(ISIM_ESKI_YENI)
    return d

try:
    from isim_birlestir import kisi_haritasi as _kisi_haritasi
except ImportError:          # modül yoksa sorumlu adları olduğu gibi kalır
    _kisi_haritasi = None


@st.cache_data
def _sorumlu_harita():
    """Aynı kişinin farklı unvan / yazımlarını tek adda toplar (Excel'deki Kişi_Eşleştirme sayfası dikkate alınır)."""
    if _kisi_haritasi is None:
        return {}
    try:
        kay = []
        for sayfa, sabit in (("Önceki Yıllar", None), ("Başvuru", YIL)):
            t = pd.read_excel(EXCEL_FILE, sheet_name=sayfa, header=0, usecols=lambda c: c in ("YIL", "SORUMLUSU", "BİRİMİ"))
            for i, (y, s, b) in enumerate(zip(t["YIL"] if "YIL" in t else [sabit] * len(t), t["SORUMLUSU"], t["BİRİMİ"])):
                if pd.notna(s) and str(s).strip() not in ("", "0"):
                    kay.append((str(s).strip(), str(b).strip() if pd.notna(b) else "", int(y) if pd.notna(y) else (sabit or 0),
                                i + (100000 if sabit else 0)))
        try:
            e = pd.read_excel(EXCEL_FILE, sheet_name="Kişi_Eşleştirme", header=0)
            esl = [(str(a).strip(), str(b).strip(), str(k) if pd.notna(k) else "")
                   for a, b, k in zip(e.iloc[:, 0], e.iloc[:, 1], e.iloc[:, 2]) if pd.notna(a) and pd.notna(b)]
        except Exception:
            esl = []
        harita, _ = _kisi_haritasi(kay, esl, _uyeleri_oku() if callable(_uyeleri_oku) else [])
        return harita
    except Exception:
        return {}


def _sorumlu_birlestir(d):
    if "SORUMLUSU" in d.columns and len(d):
        h = _sorumlu_harita()
        if h:
            d["SORUMLUSU"] = d["SORUMLUSU"].map(lambda x: h.get(str(x).strip(), x))
    return d

@st.cache_data
def load():
    df = pd.read_excel(EXCEL_FILE, sheet_name="Başvuru", header=0)
    df = df[df["SBA NUMARASI"].notna() &
            df["SBA NUMARASI"].astype(str).str.startswith("SBA")].copy()
    df = df[df["ADI"].notna() & df["ADI"].astype(str).str.strip().ne("") &
            ~df["ADI"].astype(str).isin(["nan","None","0"])].copy()
    if "KURUL KARARI 5" not in df.columns:
        df["KURUL KARARI 5"] = ""
    # İnceleme izni (retrospektif süre) + uzatma + sonuç raporu — tarihler string'e çevrilmeden önce
    ik = izin_kolonlari(df)
    for c in ik.columns: df[c] = ik[c]

    for tc in ["KURUL TARİHİ","BAŞVURU TARİHİ"]:
        if tc in df.columns:
            df[tc] = pd.to_datetime(df[tc], errors="coerce").dt.strftime("%d/%m/%Y").fillna("")
    for c in df.columns:
        if c in IZIN_KOLONLARI:
            continue
        df[c] = df[c].apply(lambda x:
            str(x).strip() if pd.notna(x) and str(x).strip() not in ('nan','None','0.0','0','NaT') else '')
    if "DÜZELTME R" not in df.columns:
        df["DÜZELTME R"] = ""
    return _sorumlu_birlestir(_isim_birlestir(df))

@st.cache_data
def load_onceki():
    """Önceki yıllar (2023-2026): Excel'deki 'Önceki Yıllar' sayfası."""
    try:
        o = pd.read_excel(EXCEL_FILE, sheet_name="Önceki Yıllar", header=0)
    except Exception:
        return pd.DataFrame()
    o = o[o["SBA NUMARASI"].notna()].copy()
    ik = izin_kolonlari(o)
    for c in ik.columns: o[c] = ik[c]
    for c in o.columns:
        if c in IZIN_KOLONLARI or c=="YIL": continue
        o[c] = o[c].apply(lambda x: str(x).strip() if pd.notna(x) and str(x).strip() not in ('nan','None','NaT') else '')
    o["YIL"] = pd.to_numeric(o["YIL"], errors="coerce").fillna(0).astype(int)
    return _sorumlu_birlestir(o)

TUM_KOLON = ["YIL","SBA NUMARASI","SORUMLUSU","BİRİMİ","YERİ","ADI","NİTELİĞİ","RAPORTÖR 1","RAPORTÖR 2","GÜNCEL DURUM",
             "BAŞVURU TARİHİ","KURUL TARİHİ"] + IZIN_KOLONLARI

def tum_yillar():
    """Önceki yıllar + bu yıl tek tabloda (çok yıllı sorgular için)."""
    o = load_onceki()
    c = df.copy(); c["YIL"] = YIL
    parcalar = []
    for t in (o, c):
        if len(t):
            for k in TUM_KOLON:
                if k not in t.columns: t[k] = ""
            parcalar.append(t[TUM_KOLON].copy())
    return _isim_birlestir(pd.concat(parcalar, ignore_index=True)) if parcalar else pd.DataFrame(columns=TUM_KOLON)

df = load()
VERI_YOK = len(df) == 0

def pct(n, t, blk=True):
    if not t: return ""
    s = f"%{round(n/t*100,1)}"
    return f"<span class='pct'>{s}</span>" if blk else s

toplam_b     = len(df)
nit_say      = df["NİTELİĞİ"].value_counts()
bireysel     = int(nit_say.get("Bireysel Araştırma",0))
uzmanlik     = int(nit_say.get("Uzmanlık Tezi",0))
yuksek       = int(nit_say.get("Yüksek Lisans Tezi",0))
doktora      = int(nit_say.get("Doktora Tezi",0))
bekleyen     = int((df["KURUL KARARI 1"].eq("") & df["RAPORTÖR 1"].ne("")).sum())
tarihler     = df["KURUL TARİHİ"].replace('',pd.NA).dropna().unique()
kurul_sayisi = len(tarihler)
son_tarih    = ""
try:
    son = pd.to_datetime(pd.Series(tarihler), format="%d/%m/%Y", errors='coerce').dropna().max()
    if pd.notna(son): son_tarih = son.strftime("%d/%m/%Y")
except: pass

MENU = [
    ("Karar Çizelgesi", "📊"),
    ("Raportör Analizi", "👥"),
    ("Gündem Sayıları",  "🗓"),
    ("Birim Analizi",    "🏢"),
    ("Araştırmacı",      "👤"),
    ("Araştırmacı Detayı","🔍"),
    ("Sonuçlar",         "🔄"),
    ("Grafikler",        "📈"),
    ("Süre Takip",       "⏳"),
    ("Kişi Sorgusu",     "🧑‍🔬"),
    ("Yıllar",           "📚"),
    ("Kurul Dağılımı",   "🗂"),
]
if "tab" not in st.session_state:
    st.session_state.tab = 0
aktif = st.session_state.tab
if VERI_YOK and aktif not in (8, 9, 10, 11):
    aktif = st.session_state.tab = 9

# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=DM+Serif+Display:ital@0;1&family=IBM+Plex+Mono:wght@400;500&display=swap');

/* ── Reset & temel ── */
.stApp{background:#F0EEE9!important}
.block-container{padding:0!important;max-width:100%!important}
*{box-sizing:border-box}

/* ── Topbar ── */
.topbar{
  background:linear-gradient(135deg,#1A1814 0%,#2A2420 100%);
  padding:0 40px;height:56px;
  display:flex;align-items:center;justify-content:space-between;
  position:sticky;top:0;z-index:999;
  box-shadow:0 2px 12px rgba(0,0,0,.25);
}
.topbar-inner{max-width:1440px;width:100%;margin:0 auto;display:flex;align-items:center;justify-content:space-between}
.tb-brand{display:flex;align-items:center;gap:10px;font-family:'Inter',sans-serif;font-size:.72rem;font-weight:600;letter-spacing:.1em;text-transform:uppercase;color:rgba(255,255,255,.7)}
.tb-dot{width:7px;height:7px;border-radius:50%;background:#C8502A;animation:pulse 2.5s ease-in-out infinite;flex-shrink:0}
@keyframes pulse{0%,100%{transform:scale(1);opacity:1}50%{transform:scale(1.6);opacity:.6}}
.tb-center{font-family:'Inter',sans-serif;font-size:.78rem;color:rgba(255,255,255,.4);white-space:nowrap}
.tb-center b{color:rgba(255,255,255,.8);font-weight:500}
.tb-stats{display:flex;align-items:center;gap:0}
.tb-stat{display:flex;flex-direction:column;align-items:center;padding:0 18px;border-left:1px solid rgba(255,255,255,.08)}
.tb-num{font-family:'IBM Plex Mono',monospace;font-size:.95rem;font-weight:500;color:#fff;line-height:1.2}
.tb-num.accent{color:#E8714A}
.tb-lbl{font-size:.6rem;letter-spacing:.1em;text-transform:uppercase;color:rgba(255,255,255,.3);margin-top:1px}

/* ── Hero (başlık+kartlar) ── */
.hero{max-width:1440px;margin:0 auto;padding:32px 40px 0}
.hero-head{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:24px;gap:20px}
.hero-title{font-family:'DM Serif Display',serif;font-size:1.85rem;font-weight:400;color:#1A1814;line-height:1.2;max-width:600px}
.hero-meta{text-align:right;flex-shrink:0}
.hero-meta .date{font-family:'IBM Plex Mono',monospace;font-size:.82rem;color:#6B6560;line-height:1.8}
.hero-meta .badge{display:inline-block;background:#1A1814;color:#fff;font-family:'Inter',sans-serif;font-size:.68rem;font-weight:600;letter-spacing:.08em;text-transform:uppercase;padding:4px 10px;border-radius:20px;margin-top:6px}

/* ── Kartlar ── */
.karts{display:grid;grid-template-columns:repeat(6,1fr);gap:12px;margin-bottom:0}
.kart{background:#fff;border-radius:14px;padding:20px 20px 16px;position:relative;overflow:hidden;
      border:1px solid rgba(0,0,0,.06);
      box-shadow:0 1px 3px rgba(0,0,0,.04),0 4px 12px rgba(0,0,0,.04)}
.kart::before{content:'';position:absolute;top:0;left:0;right:0;height:3px;background:#E5E1DB;border-radius:3px 3px 0 0}
.kart.k-primary::before{background:linear-gradient(90deg,#C8502A,#E8714A)}
.kart-num{font-family:'IBM Plex Mono',monospace;font-size:2.1rem;font-weight:500;color:#1A1814;line-height:1;margin-bottom:10px}
.kart.k-primary .kart-num{color:#C8502A}
.kart-lbl{font-family:'Inter',sans-serif;font-size:.72rem;font-weight:600;letter-spacing:.07em;text-transform:uppercase;color:#9B9490}
.kart-sub{font-family:'IBM Plex Mono',monospace;font-size:.74rem;color:#BCB8B2;margin-top:4px}

/* ── "card" takma adı ──────────────────────────────────────────────────────
   NOT: Raportör Analizi ve Gündem Sayıları sekmeleri kartları .kart yerine
   İngilizce .card sınıf adlarıyla üretiyordu; bu sınıflar hiçbir yerde
   tanımlı değildi, dolayısıyla o iki sekmede kartlar tamamen stilsiz
   (rengi/fontu/arka planı olmadan) görünüyordu. Aşağıdaki kurallar .kart
   ile birebir aynı görünümü .card için de sağlar. */
.card{background:#fff;border-radius:14px;padding:20px 20px 16px;position:relative;overflow:hidden;
      border:1px solid rgba(0,0,0,.06);
      box-shadow:0 1px 3px rgba(0,0,0,.04),0 4px 12px rgba(0,0,0,.04)}
.card::before{content:'';position:absolute;top:0;left:0;right:0;height:3px;background:#E5E1DB;border-radius:3px 3px 0 0}
.card.primary::before{background:linear-gradient(90deg,#C8502A,#E8714A)}
.card-num{font-family:'IBM Plex Mono',monospace;font-size:2.1rem;font-weight:500;color:#1A1814;line-height:1;margin-bottom:10px}
.card.primary .card-num{color:#C8502A}
.card-label{font-family:'Inter',sans-serif;font-size:.72rem;font-weight:600;letter-spacing:.07em;text-transform:uppercase;color:#9B9490}
.card-sub{font-family:'IBM Plex Mono',monospace;font-size:.74rem;color:#BCB8B2;margin-top:4px}

/* ── Nav bar ── */
.nav-wrap{max-width:1440px;margin:24px auto 0;padding:0 40px}
.nav-bar{background:#fff;border-radius:12px;padding:6px;display:flex;gap:4px;
         box-shadow:0 1px 3px rgba(0,0,0,.06),0 4px 12px rgba(0,0,0,.04);
         overflow-x:auto}
.nav-bar::-webkit-scrollbar{height:0}
.nav-btn{display:inline-flex;align-items:center;gap:6px;padding:10px 18px;
         border:none;border-radius:8px;background:transparent;
         cursor:pointer;font-family:'Inter',sans-serif;font-size:.84rem;
         font-weight:500;color:#6B6560;letter-spacing:.01em;
         white-space:nowrap;flex-shrink:0;transition:all .15s ease}
.nav-btn:hover{background:#F5F3EE;color:#1A1814}
.nav-btn.active{background:#1A1814;color:#fff;font-weight:600;
                box-shadow:0 2px 8px rgba(26,24,20,.25)}
.nav-btn.active .nav-ikon{filter:brightness(10)}
.nav-ikon{font-size:.95rem;line-height:1}

/* ── İçerik alanı ── */
.content-wrap{max-width:1440px;margin:20px auto 0;padding:0 40px 40px}

/* ── Panel ── */
.panel{background:#fff;border-radius:14px;overflow:hidden;margin-bottom:20px;
       border:1px solid rgba(0,0,0,.06);
       box-shadow:0 1px 3px rgba(0,0,0,.04),0 4px 12px rgba(0,0,0,.04)}
.panel-head{padding:16px 22px;border-bottom:1px solid #F0EDE8;display:flex;align-items:center;justify-content:space-between;background:#FAFAF8}
.panel-title{font-family:'Inter',sans-serif;font-size:.76rem;font-weight:700;letter-spacing:.09em;text-transform:uppercase;color:#9B9490}
.panel-footer{padding:11px 22px;background:#FAFAF8;border-top:1px solid #F0EDE8;font-family:'IBM Plex Mono',monospace;font-size:.75rem;color:#9B9490;display:flex;justify-content:space-between}

/* ── Tablo ── */
.styled-table{border-collapse:collapse;width:100%!important;font-family:'Inter',sans-serif;font-size:.9rem}
.styled-table th{padding:11px 16px;text-align:left!important;font-size:.72rem;font-weight:600;letter-spacing:.08em;text-transform:uppercase;color:#9B9490!important;background:#FAFAF8!important;border-bottom:1px solid #F0EDE8!important;border-top:none!important;border-left:none!important;border-right:none!important;white-space:nowrap}
.styled-table td{padding:11px 16px;border-bottom:1px solid #F5F3EE!important;border-top:none!important;border-left:none!important;border-right:none!important;color:#1A1814!important;background:#fff!important;white-space:nowrap}
.styled-table tr:last-child td{border-bottom:none!important}
.styled-table tr:hover td{background:#FAFAF8!important;transition:background .1s}
.styled-table tr.tot td{background:#F5F3EE!important;font-family:'IBM Plex Mono',monospace;font-weight:600;border-top:2px solid #E5E1DB!important;color:#1A1814!important}
.styled-table tr.sub td{background:#FFF4F0!important;font-family:'IBM Plex Mono',monospace;font-weight:600;color:#C8502A!important}
.c-num{font-family:'IBM Plex Mono',monospace!important;font-size:.86rem!important;text-align:center!important;white-space:nowrap}
.c-idx{font-family:'IBM Plex Mono',monospace!important;font-size:.75rem!important;color:#C4BFB8;text-align:center!important;width:36px}
.styled-table td.c-num,.styled-table th.c-num{text-align:center!important}
.pct{color:#BCB8B2;font-size:.7rem;font-family:'IBM Plex Mono',monospace;display:block;line-height:1.2}
.prog-wrap{display:flex;align-items:center;gap:8px;min-width:130px}
.prog-bar{flex:1;height:5px;background:#E5E1DB;border-radius:3px;overflow:hidden}
.prog-fill{height:100%;border-radius:3px;background:#C8502A;transition:width .3s ease}
.prog-fill.green{background:#2A7A4F}
.prog-pct{font-family:'IBM Plex Mono',monospace;font-size:.76rem;color:#9B9490;width:36px;text-align:right;flex-shrink:0}
.wide-wrap{width:100%;overflow-x:auto}


/* ── NAV: st.button satırını nav görünümüne çevir ──────────────────────────
   NOT: Daha önce burada st.radio'nun iç DOM'unu (div[data-testid="stRadio"],
   [role="radiogroup"], [data-baseweb="radio"] vb.) hedefleyen bir CSS hilesi
   vardı. Streamlit'in radio bileşeni bir sürüm güncellemesinde iç yapısını
   tamamen değiştirdi (React-Aria tabanlı yeni sürüm: data-testid="stRadioGroup",
   data-baseweb kalktı, metin ve işaretçi artık aynı div içinde) — bu yüzden
   menü metinleri görünmez oldu, sadece boş radyo daireleri kaldı. Bunun yerine
   artık st.button kullanılıyor: button[kind="primary"/"secondary"] Streamlit'in
   en kararlı, en köklü HTML sözleşmelerinden biri (yıllardır değişmedi), bu
   yüzden bir sonraki Streamlit sürümünde tekrar bozulma riski çok daha düşük. */
.st-key-nav_bar{margin:0!important;padding:0!important}
.st-key-nav_bar > div{
  display:flex!important;flex-direction:row!important;gap:4px!important;
  background:#fff;border-radius:12px;padding:6px;
  box-shadow:0 1px 3px rgba(0,0,0,.06),0 4px 12px rgba(0,0,0,.04);
}
.st-key-nav_bar div[data-testid="stHorizontalBlock"]{gap:4px!important}
.st-key-nav_bar div[data-testid="stButton"]{width:100%}
.st-key-nav_bar div[data-testid="stButton"] button{
  width:100%!important;
  display:inline-flex!important;align-items:center!important;justify-content:center!important;
  gap:6px!important;padding:10px 14px!important;border-radius:8px!important;
  cursor:pointer!important;font-family:'Inter',sans-serif!important;font-size:.86rem!important;
  font-weight:500!important;white-space:nowrap!important;
  border:none!important;transition:all .15s ease;
}
.st-key-nav_bar div[data-testid="stButton"] button[kind="secondary"]{
  background:transparent!important;color:#6B6560!important;
}
.st-key-nav_bar div[data-testid="stButton"] button[kind="secondary"]:hover{
  background:#F5F3EE!important;color:#1A1814!important;border-color:transparent!important;
}
.st-key-nav_bar div[data-testid="stButton"] button[kind="primary"]{
  background:#1A1814!important;color:#fff!important;font-weight:600!important;
  box-shadow:0 2px 8px rgba(26,24,20,.2)!important;
}
.st-key-nav_bar div[data-testid="stButton"] button[kind="primary"]:hover{
  background:#2A2420!important;color:#fff!important;
}
.st-key-nav_bar div[data-testid="stButton"] button p{
  font-size:.86rem!important;font-family:'Inter',sans-serif!important;margin:0!important;
}

/* ── Scrollbar göster ── */
html,body,.stApp,.main,section.main > div{overflow-y:auto!important}
section.main{overflow-y:auto!important}

/* ── Mevcut stHorizontalBlock gizleme kuralını kaldır ── */

</style>""", unsafe_allow_html=True)

# ── TOPBAR ────────────────────────────────────────────────────────────────────
st.markdown(f"""
<div class="topbar">
  <div class="topbar-inner">
    <div class="tb-brand"><div class="tb-dot"></div>H.Ü. SBA Etik Kurul</div>
    <div class="tb-center"><b>H.Ü. Sağlık Bilimleri Araştırma Etik Kurulu</b> &nbsp;/&nbsp; {YIL} Analiz Portalı</div>
    <div class="tb-stats">
      <div class="tb-stat"><span class="tb-num accent">{toplam_b}</span><span class="tb-lbl">Başvuru</span></div>
      <div class="tb-stat"><span class="tb-num">{kurul_sayisi}</span><span class="tb-lbl">Toplantı</span></div>
      <div class="tb-stat"><span class="tb-num">{bekleyen}</span><span class="tb-lbl">Bekleyen</span></div>
    </div>
  </div>
</div>""", unsafe_allow_html=True)

# ── HERO ──────────────────────────────────────────────────────────────────────
st.markdown(f"""
<div class="hero">
  <div class="hero-head">
    <div class="hero-title">H.Ü. Sağlık Bilimleri Araştırma Etik Kurulu — {YIL} Analiz Portalı</div>
    <div class="hero-meta">
      <div class="date">Son toplantı: {son_tarih}</div>
      <div class="badge">{kurul_sayisi}. Toplantı · {YIL}</div>
    </div>
  </div>
  <div class="karts">
    <div class="kart k-primary">
      <div class="kart-num">{toplam_b}</div>
      <div class="kart-lbl">Toplam Başvuru</div>
      <div class="kart-sub">{kurul_sayisi} toplantı · {YIL}</div>
    </div>
    <div class="kart">
      <div class="kart-num">{bireysel}</div>
      <div class="kart-lbl">Bireysel Araştırma</div>
      <div class="kart-sub">{pct(bireysel,toplam_b,False)} oranı</div>
    </div>
    <div class="kart">
      <div class="kart-num">{uzmanlik}</div>
      <div class="kart-lbl">Uzmanlık Tezi</div>
      <div class="kart-sub">{pct(uzmanlik,toplam_b,False)} oranı</div>
    </div>
    <div class="kart">
      <div class="kart-num">{yuksek}</div>
      <div class="kart-lbl">Y. Lisans Tezi</div>
      <div class="kart-sub">{pct(yuksek,toplam_b,False)} oranı</div>
    </div>
    <div class="kart">
      <div class="kart-num">{doktora}</div>
      <div class="kart-lbl">Doktora Tezi</div>
      <div class="kart-sub">{pct(doktora,toplam_b,False)} oranı</div>
    </div>
    <div class="kart">
      <div class="kart-num">{bekleyen}</div>
      <div class="kart-lbl">Bekleyen Dosya</div>
      <div class="kart-sub">{pct(bekleyen,toplam_b,False)} oranı</div>
    </div>
  </div>
</div>""", unsafe_allow_html=True)

# ── NAVİGASYON — st.button satırı (st.radio'nun kırılgan iç-DOM hilesi yerine) ─
st.markdown('<div class="nav-wrap">', unsafe_allow_html=True)
with st.container(key="nav_bar"):
    nav_cols = st.columns(len(MENU))
    for i, (yazi, ikon) in enumerate(MENU):
        with nav_cols[i]:
            if st.button(f"{ikon}  {yazi}", key=f"nav_btn_{i}",
                        type=("primary" if aktif == i else "secondary"),
                        use_container_width=True):
                st.session_state.tab = i
                st.rerun()
aktif = st.session_state.tab
st.markdown('</div>', unsafe_allow_html=True)
st.markdown('<div class="content-wrap">', unsafe_allow_html=True)


# ══ TAB 1: KARAR ÇİZELGESİ ═══════════════════════════════════════════════════
if aktif == 0:
    rows = ""
    T = {k:0 for k in KARARLAR+['toplam','bekleyen']}
    T_nit = {n:0 for n in NIT_KEYS}

    for si_r, raptor in enumerate(RAPORTORLER, 1):
        mask = (df["RAPORTÖR 1"]==raptor)|(df["RAPORTÖR 2"]==raptor)
        r_df = df[mask]
        dosya = len(r_df)
        bek   = int((r_df["KURUL KARARI 1"].eq("")).sum())
        kk1_v = r_df["KURUL KARARI 1"].value_counts()
        genel = dosya - bek
        tam   = round(genel/dosya*100) if dosya else 0
        bc    = "green" if tam>=80 else ""

        nit_cells = ""
        for nit in NIT_KEYS:
            n_top = int((r_df["NİTELİĞİ"]==nit).sum())
            T_nit[nit] += n_top
            nit_cells += f'<td class="c-num">{n_top or ""}</td>'

        kar_cells = ""
        for kar in KARARLAR:
            v = int(kk1_v.get(kar,0))
            T[kar] += v
            clr = KAR_RENK.get(kar,"#9E9E9E")
            kar_cells += f'<td class="c-num" style="color:{clr if v else "#CFD8DC"}">{v or ""}</td>'

        T["toplam"]   += genel
        T["bekleyen"] += bek
        rows += f"""<tr>
          <td class="c-idx">{si_r}</td><td>{raptor}</td>
          {nit_cells}
          <td style="border-left:2px solid #E8E4DC"></td>
          {kar_cells}
          <td class="c-num" style="font-weight:500;border-left:2px solid #E8E4DC">{genel or ""}</td>
          <td class="c-num" style="color:{'#C8502A' if bek else '#CFD8DC'}">{bek or ""}</td>
          <td><div class="prog-wrap"><div class="prog-bar">
            <div class="prog-fill {bc}" style="width:{tam}%"></div>
          </div><span class="prog-pct">{tam}%</span></div></td>
        </tr>"""

    nit_tot = "".join(f'<td class="c-num">{T_nit[n] or ""}</td>' for n in NIT_KEYS)
    kar_tot = "".join(f'<td class="c-num" style="color:{KAR_RENK.get(k,"")}">{T[k] or ""}</td>' for k in KARARLAR)
    rows += f"""<tr class="tot">
      <td colspan="2">TOPLAM</td>{nit_tot}
      <td style="border-left:2px solid #D0CBC0"></td>{kar_tot}
      <td class="c-num" style="font-weight:600;border-left:2px solid #D0CBC0">{T['toplam']}</td>
      <td class="c-num" style="color:#C8502A">{T['bekleyen']}</td><td></td>
    </tr>"""
    nit_half = "".join(f'<td class="c-num">{T_nit[n]//2 or ""}</td>' for n in NIT_KEYS)
    kar_half = "".join(f'<td class="c-num">{T[k]//2 or ""}</td>' for k in KARARLAR)
    rows += f"""<tr class="sub">
      <td colspan="2">DOSYA SAYISI (Toplam / 2)</td>{nit_half}
      <td style="border-left:2px solid #D0CBC0"></td>{kar_half}
      <td class="c-num" style="font-weight:600;border-left:2px solid #D0CBC0">{T['toplam']//2}</td>
      <td class="c-num">{T['bekleyen']//2}</td><td></td>
    </tr>"""

    nit_hdrs = "".join(f'<th class="c-num">{k}</th>' for k in NIT_KISA)
    kar_hdrs = "".join(f'<th class="c-num">{k[:3]}</th>' for k in KARARLAR)
    st.markdown(f"""
    <div class="panel">
      <div class="panel-head"><span class="panel-title">Raportör Karar Çizelgesi</span>
        <span style="font-size:.72rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">
          KK1 bazlı · Her dosyaya 2 raportör atanır · /2 = gerçek dosya sayısı</span>
      </div>
      <div class="wide-wrap">
      <table class="styled-table"><thead><tr>
        <th class="c-idx">#</th><th>Adı Soyadı</th>{nit_hdrs}
        <th style="border-left:2px solid #E8E4DC"></th>{kar_hdrs}
        <th class="c-num" style="border-left:2px solid #E8E4DC">Karar<br>Verilen</th>
        <th class="c-num">Bek.</th><th class="c-num">Tamam.</th>
      </tr></thead><tbody>{rows}</tbody></table>
      </div>
      <div class="panel-footer">
        <span>Her dosyaya 2 raportör atanır · Toplam /2 = gerçek dosya sayısı</span>
        <span>Son güncelleme: {son_tarih}</span>
      </div>
    </div>""", unsafe_allow_html=True)


# ══ TAB 2: RAPORTÖR ANALİZİ ══════════════════════════════════════════════════
if aktif == 1:
    _, cm, _ = st.columns([2,1,2])
    with cm:
        sec = st.selectbox("Raportör Seçin:", RAPORTORLER)

    mask  = (df["RAPORTÖR 1"]==sec)|(df["RAPORTÖR 2"]==sec)
    r_df  = df[mask].copy()
    dosya = len(r_df)
    bek   = int((r_df["KURUL KARARI 1"].eq("")).sum())
    genel = dosya - bek
    tam   = round(genel/dosya*100) if dosya else 0

    # Nitelik × KK1 matrisi
    mrows = ""
    for kar in KARARLAR:
        kar_df = r_df[r_df["KURUL KARARI 1"]==kar]
        cells  = "".join(
            f'<td class="c-num">{int((kar_df["NİTELİĞİ"]==n).sum()) or ""}</td>'
            for n in NIT_KEYS)
        top = len(kar_df)
        mrows += f"""<tr>
          <td>{KAR_EMO.get(kar,'')} {kar}</td>{cells}
          <td class="c-num" style="font-weight:500;border-left:2px solid #E0DCD4">
            {top or ""} {pct(top,dosya)}</td></tr>"""
    nit_tot2 = "".join(
        f'<td class="c-num" style="font-weight:500">{int((r_df["NİTELİĞİ"]==n).sum())}</td>'
        for n in NIT_KEYS)
    mrows += f"""<tr class="tot">
      <td>📊 Karar Verilen</td>{nit_tot2}
      <td class="c-num" style="font-weight:600;border-left:2px solid #D0CBC0">
        {genel} {pct(genel,dosya)}</td></tr>"""
    mrows += f"""<tr style="background:#FFF0EB">
      <td style="color:#C8502A;font-weight:500">⏳ Bekleyen</td>
      <td colspan="{len(NIT_KEYS)}"></td>
      <td class="c-num" style="color:#C8502A;font-weight:500;border-left:2px solid #E0DCD4">
        {bek or ""} {pct(bek,dosya)}</td></tr>"""

    # Düzeltme takibi — KK1=DÜZELTME/GÖRÜŞ → KK2 durumu
    duz_df   = r_df[r_df["KURUL KARARI 1"].isin(["DÜZELTME","GÖRÜŞ"])]
    duz_alan = len(duz_df)
    duz_gel  = int((duz_df["KURUL KARARI 2"].ne("")).sum())
    duz_bek  = duz_alan - duz_gel
    kk2_dag  = duz_df[duz_df["KURUL KARARI 2"].ne("")]["KURUL KARARI 2"].value_counts().to_dict()
    kk2_ozet = "  ".join(f"{k}:{v}" for k,v in kk2_dag.items()) or "—"

    def drow(lbl, sub_df, clr, bg):
        cells = "".join(
            f'<td class="c-num">{int((sub_df["NİTELİĞİ"]==n).sum()) or ""}</td>'
            for n in NIT_KEYS)
        return f"""<tr style="background:{bg}">
          <td style="padding:9px 16px;color:{clr};font-weight:500">{lbl}</td>
          {cells}
          <td class="c-num" style="font-weight:600;border-left:2px solid #E0DCD4;color:{clr}">
            {len(sub_df) or ""}</td></tr>"""

    duz_rows = (
        drow("📝 Düzeltme/Görüş Alan", duz_df, "#C8502A","#FFF8EE") +
        drow("✅ Geri Gelen", duz_df[duz_df["KURUL KARARI 2"].ne("")], "#2A7A4F","#F0FBF0") +
        drow("⏳ Bekliyor",   duz_df[duz_df["KURUL KARARI 2"].eq("")], "#8C6030","#FFFBF0")
    )
    nit_hdrs2 = "".join(f'<th class="c-num">{k}</th>' for k in NIT_KISA)
    tot_hdr   = f'<th class="c-num" style="border-left:2px solid #E0DCD4">Toplam</th>'

    # DÜZELTME R hesapla (kartlar için)
    duz_r_say_kart = int((df["DÜZELTME R"] == sec).sum())
    r3_say_kart = int(
        ((df["DÜZELTME R"] == sec) &
         (df["RAPORTÖR 1"] != sec) &
         (df["RAPORTÖR 2"] != sec)).sum()
    )
    r3_kart_etiket = "R3: " + str(r3_say_kart) if r3_say_kart else "Hepsi R1/R2"
    st.markdown(f"""
    <div style="display:grid;grid-template-columns:repeat(5,1fr);gap:14px;margin-bottom:16px">
      <div class="card primary"><div class="card-num">{dosya}</div><div class="card-label">Atanan Dosya</div></div>
      <div class="card"><div class="card-num">{genel}</div><div class="card-label">Karar Verilen</div><div class="card-sub">{pct(genel,dosya,False)}</div></div>
      <div class="card"><div class="card-num">{bek}</div><div class="card-label">Bekleyen</div><div class="card-sub">{pct(bek,dosya,False)}</div></div>
      <div class="card" style="border-left:3px solid #C8502A"><div class="card-num" style="color:#C8502A">{duz_r_say_kart}</div><div class="card-label">Düzeltme Okuyan</div><div class="card-sub">{r3_kart_etiket}</div></div>
      <div class="card"><div class="card-num">{tam}%</div><div class="card-label">Tamamlanma</div></div>
    </div>
    <div class="panel" style="margin:0 0 20px">
      <div class="panel-head"><span class="panel-title">KK1 × Nitelik Matrisi</span></div>
      <table class="styled-table"><thead><tr>
        <th>Karar</th>{nit_hdrs2}{tot_hdr}
      </tr></thead><tbody>{mrows}</tbody></table>
      <div class="panel-footer"><span>{sec}</span><span>Son güncelleme: {son_tarih}</span></div>
    </div>
    <div class="panel" style="margin:0 0 20px">
      <div class="panel-head"><span class="panel-title">Düzeltme/Görüş Takibi</span>
        <span style="font-size:.72rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">
          KK1=DÜZELTME/GÖRÜŞ → KK2 durumu
        </span>
      </div>
      <table class="styled-table"><thead><tr>
        <th>Durum</th>{nit_hdrs2}{tot_hdr}
      </tr></thead><tbody>{duz_rows}</tbody></table>
      <div class="panel-footer">
        <span>Geri gelenlerin KK2 kararları: {kk2_ozet}</span>
        <span>{sec}</span>
      </div>
    </div>""", unsafe_allow_html=True)

    # ── DÜZELTME OKUYAN (DÜZELTME R) PANELİ ──────────────────────────────────
    duz_r_df = df[df["DÜZELTME R"] == sec].copy()
    duz_r_say = len(duz_r_df)

    # R3: bu raportör R1/R2 değil ama DÜZELTME R olarak atanmış
    r3_df = duz_r_df[
        (duz_r_df["RAPORTÖR 1"] != sec) &
        (duz_r_df["RAPORTÖR 2"] != sec)
    ]
    r3_say = len(r3_df)

    if duz_r_say > 0:
        duz_r_rows = ""
        for i_r, (_, sr) in enumerate(duz_r_df.iterrows(), 1):
            r1_v   = str(sr.get("RAPORTÖR 1","") or "")
            r2_v   = str(sr.get("RAPORTÖR 2","") or "")
            is_r3  = (r1_v != sec and r2_v != sec)
            bg_r   = "#EDE7F6" if is_r3 else "#FFF3E0"
            r1_k   = r1_v.split()[-1] if r1_v else ""
            r2_k   = r2_v.split()[-1] if r2_v else ""
            rol_str = "R3" if is_r3 else "R1/R2"
            r3_bg  = "background:#4527A0;color:#fff" if is_r3 else "background:#E8F5E9;color:#2E7D32"
            kk1_v  = str(sr.get("KURUL KARARI 1","") or "")
            kk2_v  = str(sr.get("KURUL KARARI 2","") or "")
            kb, kc  = G_CLR.get(kk1_v, ("#F5F5F5","#616161"))
            kb2,kc2 = G_CLR.get(kk2_v, ("#F5F5F5","#616161"))
            sba_no  = str(sr.get("SBA NUMARASI","") or "")
            ad_v    = str(sr.get("ADI","") or "")[:60]
            sor_v   = str(sr.get("SORUMLUSU","") or "")
            tar_v   = str(sr.get("KURUL TARİHİ","") or "")
            kk1_lbl = kk1_v if kk1_v else "—"
            kk2_lbl = kk2_v if kk2_v else "—"

            duz_r_rows += (
                '<tr style="background:' + bg_r + '">'
                '<td class="c-idx">' + str(i_r) + '</td>'
                '<td class="c-num" style="font-weight:600">' + sba_no + '</td>'
                '<td style="font-size:.85rem;max-width:240px;white-space:normal">' + ad_v + '</td>'
                '<td style="font-size:.82rem">' + sor_v + '</td>'
                '<td class="c-num" style="font-size:.8rem">' + r1_k + ' / ' + r2_k + '</td>'
                '<td class="c-num"><span style="background:' + kb + ';color:' + kc + ';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">' + kk1_lbl + '</span></td>'
                '<td class="c-num"><span style="background:' + kb2 + ';color:' + kc2 + ';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">' + kk2_lbl + '</span></td>'
                '<td class="c-num">' + tar_v + '</td>'
                '<td class="c-num"><span style="' + r3_bg + ';padding:2px 8px;border-radius:4px;font-size:.75rem;font-weight:600">' + rol_str + '</span></td>'
                '</tr>'
            )

        r3_uyari_html = ""
        if r3_say > 0:
            r3_uyari_html = (
                '<div style="background:#EDE7F6;border-left:3px solid #4527A0;'
                'padding:10px 16px;margin:0 0 20px;border-radius:6px;'
                'font-size:.82rem;color:#4527A0">'
                '<b>&#9888; ' + str(r3_say) + ' adet R3 dosyas&#305; var</b>'
                ' &#8212; Bu raport&#246;r, as&#305;l R1/R2 raport&#246;r de&#287;il, '
                '3. raport&#246;r olarak atanm&#305;&#351;t&#305;r.</div>'
            )

        r3_etiket_html = ""
        if r3_say:
            r3_etiket_html = (
                ' &nbsp;&middot;&nbsp; <b style="color:#4527A0">'
                + str(r3_say) + ' R3</b>'
            )

        panel_html = (
            r3_uyari_html
            + '<div class="panel" style="margin:0 0 20px">'
            + '<div class="panel-head">'
            + '<span class="panel-title">&#128203; D&uuml;zeltme Okuyan &mdash; '
            + str(duz_r_say) + ' dosya</span>'
            + '<span style="font-size:.72rem;color:#8C8880">'
            + 'D&Uuml;ZELTME R s&uuml;tunu &middot; Bu raport&ouml;r&uuml;n ad&#305;n&#305;n ge&ccedil;ti&#287;i d&uuml;zeltme dosyalar&#305;'
            + r3_etiket_html
            + '</span></div>'
            + '<div class="wide-wrap">'
            + '<table class="styled-table"><thead><tr>'
            + '<th class="c-idx">#</th>'
            + '<th class="c-num">SBA No</th>'
            + '<th>Ara&#351;t&#305;rma Ad&#305;</th>'
            + '<th>Sorumlusu</th>'
            + '<th class="c-num">R1 / R2</th>'
            + '<th class="c-num">KK1</th>'
            + '<th class="c-num">KK2</th>'
            + '<th class="c-num">Kurul Tarihi</th>'
            + '<th class="c-num">Rol</th>'
            + '</tr></thead><tbody>'
            + duz_r_rows
            + '</tbody></table></div>'
            + '<div class="panel-footer">'
            + '<span>R3 = R1/R2 raport&ouml;rlerden ba&#287;&#305;ms&#305;z, 3. raport&ouml;r olarak atanm&#305;&#351;</span>'
            + '<span>' + sec + '</span>'
            + '</div></div>'
        )
        st.markdown(panel_html, unsafe_allow_html=True)

    # ── DOSYA LİSTESİ — karara göre gruplandı ────────────────────────────────
    G_SIRA = ['ONAY','DÜZELTME','GÖRÜŞ','KAEK','RET','KAPSAM DIŞI','']
    G_LBL  = {'ONAY':'✅ ONAY','DÜZELTME':'📝 DÜZELTME','GÖRÜŞ':'💬 GÖRÜŞ',
               'KAEK':'🏛 KAEK','RET':'❌ RET','KAPSAM DIŞI':'🚫 KAPSAM DIŞI',
               '':'⏳ BEKLİYOR'}
    # G_CLR global olarak tanımlı

    satirlar = []
    for grup in G_SIRA:
        gdf = r_df[r_df["KURUL KARARI 1"] == grup]
        if gdf.empty:
            continue
        bg_g, clr_g = G_CLR.get(grup, ('#FAF8F4','#1A1814'))
        satirlar.append(
            '<tr><td colspan="10" style="background:' + bg_g + ';color:' + clr_g + ';'
            'font-family:\'IBM Plex Mono\',monospace;font-weight:600;font-size:.78rem;'
            'letter-spacing:.08em;padding:10px 16px;border-top:2px solid ' + clr_g + '40">'
            + G_LBL.get(grup, grup) + ' &nbsp;·&nbsp; ' + str(len(gdf)) + ' dosya</td></tr>'
        )
        for n_idx, (_, satir) in enumerate(gdf.iterrows(), 1):
            sba_v = satir.get("SBA NUMARASI","")
            ad_v  = satir.get("ADI","")
            sor_v = satir.get("SORUMLUSU","")
            bir_v = satir.get("BİRİMİ","")
            nit_v = satir.get("NİTELİĞİ","")
            kk1_v = satir.get("KURUL KARARI 1","")
            gd_v  = satir.get("GÜNCEL DURUM","") or kk1_v
            tar_v = satir.get("KURUL TARİHİ","")
            rol_v = "R1" if satir.get("RAPORTÖR 1","") == sec else "R2"
            kb, kc = G_CLR.get(kk1_v, ('#F5F5F5','#616161'))
            gb, gc = G_CLR.get(gd_v,  ('#F5F5F5','#616161'))
            rb = '#E3F2FD' if rol_v=='R1' else '#E8F5E9'
            rc = '#1565C0' if rol_v=='R1' else '#2E7D32'
            satirlar.append(
                '<tr>'
                '<td class="c-idx">' + str(n_idx) + '</td>'
                '<td class="c-num" style="font-weight:500">' + sba_v + '</td>'
                '<td style="max-width:260px;white-space:normal;line-height:1.4;font-size:.85rem">' + ad_v + '</td>'
                '<td style="font-size:.85rem">' + sor_v + '</td>'
                '<td style="font-size:.82rem;color:#5A7A8A">' + bir_v + '</td>'
                '<td class="c-num" style="font-size:.82rem">' + nit_v + '</td>'
                '<td class="c-num"><span style="background:' + kb + ';color:' + kc + ';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">' + (kk1_v or '—') + '</span></td>'
                '<td class="c-num"><span style="background:' + gb + ';color:' + gc + ';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">' + (gd_v or '—') + '</span></td>'
                '<td class="c-num" style="font-size:.82rem;color:#8C8880">' + tar_v + '</td>'
                '<td class="c-num"><span style="background:' + rb + ';color:' + rc + ';padding:2px 6px;border-radius:4px;font-size:.75rem;font-weight:600">' + rol_v + '</span></td>'
                '</tr>'
            )

    liste_html2 = "\n".join(satirlar)
    st.markdown(f"""
    <div class="panel" style="margin:0 0 20px">
      <div class="panel-head">
        <span class="panel-title">Dosya Listesi — {dosya} dosya</span>
        <span style="font-size:.72rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">
          Karara göre gruplandı &nbsp;·&nbsp; R1/R2 rolü
        </span>
      </div>
      <div class="wide-wrap">
      <table class="styled-table"><thead><tr>
        <th class="c-idx">#</th>
        <th class="c-num">SBA No</th>
        <th>Araştırma Adı</th>
        <th>Sorumlusu</th>
        <th>Birimi</th>
        <th class="c-num">Niteliği</th>
        <th class="c-num">KK1</th>
        <th class="c-num">Güncel</th>
        <th class="c-num">Kurul Tarihi</th>
        <th class="c-num">Rol</th>
      </tr></thead><tbody>{liste_html2}</tbody></table>
      </div>
      <div class="panel-footer">
        <span>{sec}</span><span>Son güncelleme: {son_tarih}</span>
      </div>
    </div>""", unsafe_allow_html=True)

# ══ TAB 3: GÜNDEM SAYILARI ════════════════════════════════════════════════════
if aktif == 2:
    # ── Sayılar sayfasından GÜNDEM GİRİŞLERİ (yeni + düzeltme + dilekçe) ─────
    try:
        sg = pd.read_excel(EXCEL_FILE, sheet_name="Sayılar", header=2)
        sg.columns = ["S.NO","Gündem Tarihleri","Başvuru","Düzeltme","Dilekçe","Toplam"]
        sg = sg[sg["Gündem Tarihleri"].notna() & sg["Başvuru"].notna()].copy()
        sg["_s"] = pd.to_datetime(sg["Gündem Tarihleri"], errors="coerce")
        sg = sg[sg["_s"].notna()].sort_values("_s").reset_index(drop=True)
        sg["Tarih_fmt"] = sg["_s"].dt.strftime("%d/%m/%Y")
        for c3 in ["Başvuru","Düzeltme","Dilekçe","Toplam"]:
            sg[c3] = pd.to_numeric(sg[c3], errors="coerce").fillna(0).astype(int)
    except:
        sg = pd.DataFrame(columns=["S.NO","Gündem Tarihleri","Başvuru","Düzeltme","Dilekçe","Toplam","_s","Tarih_fmt"])

    # ── Başvuru sayfasından KARARLAR (o kurula atanmış yeni dosyaların kararları) ─
    gundem_kar = df[df["KURUL TARİHİ"].ne("")].groupby("KURUL TARİHİ").agg(
        Y_Bas    =("SBA NUMARASI","count"),
        Onay     =("KURUL KARARI 1", lambda x:(x=="ONAY").sum()),
        KK1_Duz  =("KURUL KARARI 1", lambda x:(x=="DÜZELTME").sum()),
        Görüş    =("KURUL KARARI 1", lambda x:(x=="GÖRÜŞ").sum()),
        KAEK     =("KURUL KARARI 1", lambda x:(x=="KAEK").sum()),
        Ret      =("KURUL KARARI 1", lambda x:(x=="RET").sum()),
        Bekleyen =("KURUL KARARI 1", lambda x:(x=="").sum()),
    ).reset_index()
    try:
        gundem_kar["_s"] = pd.to_datetime(gundem_kar["KURUL TARİHİ"], dayfirst=True, errors="coerce")
        gundem_kar = gundem_kar.sort_values("_s")
        gundem_kar["Tarih_fmt"] = gundem_kar["_s"].dt.strftime("%d/%m/%Y")
    except: pass

    # Harita: tarih → karar bilgileri
    kar_map = {}
    for _, r in gundem_kar.iterrows():
        kar_map[r["Tarih_fmt"]] = r

    # Özet toplamlar (Sayılar sayfasından)
    top_yeni = int(sg["Başvuru"].sum())
    top_duz_g = int(sg["Düzeltme"].sum())
    top_dil   = int(sg["Dilekçe"].sum())
    top_toplam= int(sg["Toplam"].sum())
    top_ona   = int(gundem_kar["Onay"].sum())
    top_bek   = int(gundem_kar["Bekleyen"].sum())
    kararli   = top_yeni - top_bek

    # ── ÖZET KARTLAR ─────────────────────────────────────────────────────────
    kart_html = (
        '<div style="display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin-bottom:16px">'
        '<div class="card primary">'
        '<div class="card-num">' + str(top_toplam) + '</div>'
        '<div class="card-label">Toplam Gündem</div>'
        '<div class="card-sub">' + str(kurul_sayisi) + ' toplanti · ' + str(YIL) + '</div>'
        '</div>'
        '<div class="card" style="border-top:3px solid #1B3A4B">'
        '<div class="card-num" style="color:#1B3A4B">' + str(top_yeni) + '</div>'
        '<div class="card-label">Yeni Başvuru</div>'
        '<div class="card-sub">Sayılar sayfasından</div>'
        '</div>'
        '<div class="card" style="border-top:3px solid #E65100">'
        '<div class="card-num" style="color:#E65100">' + str(top_duz_g) + '</div>'
        '<div class="card-label">Düzeltme Gelen</div>'
        '<div class="card-sub">Önceki kuruldan</div>'
        '</div>'
        '<div class="card" style="border-top:3px solid #795548">'
        '<div class="card-num" style="color:#795548">' + str(top_dil) + '</div>'
        '<div class="card-label">Dilekçe</div>'
        '<div class="card-sub">Tekrar değerlendirme</div>'
        '</div>'
        '<div class="card" style="border-top:3px solid #2E7D32">'
        '<div class="card-num" style="color:#2E7D32">' + str(top_ona) + '</div>'
        '<div class="card-label">Onay (yeni dos.)</div>'
        '<div class="card-sub">%' + str(round(top_ona/kararli*100,1) if kararli else 0) + ' kararlı içinde</div>'
        '</div>'
        '</div>'
    )
    st.markdown(kart_html, unsafe_allow_html=True)

    # ── ANA TABLO ─────────────────────────────────────────────────────────────
    rows3 = ""
    for si3, (_, row) in enumerate(sg.iterrows(), 1):
        tarih  = row["Tarih_fmt"]
        yeni   = int(row["Başvuru"])
        duz_g  = int(row["Düzeltme"])
        dil    = int(row["Dilekçe"])
        toplam = int(row["Toplam"])

        # Kararlar — o tarihe atanmış yeni dosyalardan
        kr = kar_map.get(tarih, None)
        ona  = int(kr["Onay"])     if kr is not None else 0
        kk1d = int(kr["KK1_Duz"]) if kr is not None else 0
        gor  = int(kr["Görüş"])    if kr is not None else 0
        kaek = int(kr["KAEK"])     if kr is not None else 0
        ret  = int(kr["Ret"])      if kr is not None else 0
        bek  = int(kr["Bekleyen"]) if kr is not None else 0
        kar  = yeni - bek
        ona_pct  = "%" + str(round(ona/kar*100,1))  if kar else "—"
        kk1d_pct = "%" + str(round(kk1d/kar*100,1)) if kar else "—"

        bg_row = "background:#FFFBF0" if bek else ""

        rows3 += (
            '<tr style="' + bg_row + '">'
            '<td class="c-num" style="color:#8C8880">' + str(si3) + '</td>'
            '<td class="c-num" style="font-weight:500">' + tarih + '</td>'
            '<td class="c-num" style="font-weight:700;color:#1B3A4B">' + str(yeni) + '</td>'
            '<td class="c-num" style="color:#E65100;font-weight:' + ('700' if duz_g else '400') + '">' + (str(duz_g) if duz_g else '—') + '</td>'
            '<td class="c-num" style="color:#795548">' + (str(dil) if dil else '—') + '</td>'
            '<td class="c-num" style="font-weight:700;border-left:2px solid #E0DCD4">' + str(toplam) + '</td>'
            '<td class="c-num" style="color:#2E7D32;font-weight:' + ('700' if ona else '400') + ';border-left:2px solid #E0DCD4">' + (str(ona) if ona else '—') + '</td>'
            '<td class="c-num" style="color:#8C8880;font-size:.78rem">' + ona_pct + '</td>'
            '<td class="c-num" style="color:#E65100;font-weight:' + ('700' if kk1d else '400') + '">' + (str(kk1d) if kk1d else '—') + '</td>'
            '<td class="c-num" style="color:#8C8880;font-size:.78rem">' + kk1d_pct + '</td>'
            '<td class="c-num" style="color:#1565C0">' + (str(gor) if gor else '') + '</td>'
            '<td class="c-num" style="color:#4527A0">' + (str(kaek) if kaek else '') + '</td>'
            '<td class="c-num" style="color:#C62828">' + (str(ret) if ret else '') + '</td>'
            '<td class="c-num" style="color:#C8502A;font-weight:' + ('700' if bek else '400') + '">' + (str(bek) if bek else '—') + '</td>'
            '</tr>'
        )

    top_kk1d = int(gundem_kar["KK1_Duz"].sum())
    top_gor  = int(gundem_kar["Görüş"].sum())
    top_kaek = int(gundem_kar["KAEK"].sum())
    top_ret  = int(gundem_kar["Ret"].sum())

    rows3 += (
        '<tr class="tot">'
        '<td colspan="2">TOPLAM</td>'
        '<td class="c-num">' + str(top_yeni) + '</td>'
        '<td class="c-num" style="color:#E65100">' + str(top_duz_g) + '</td>'
        '<td class="c-num" style="color:#795548">' + str(top_dil) + '</td>'
        '<td class="c-num" style="font-weight:700;border-left:2px solid #D0CBC0">' + str(top_toplam) + '</td>'
        '<td class="c-num" style="color:#2E7D32;border-left:2px solid #D0CBC0">' + str(top_ona) + '</td>'
        '<td class="c-num" style="color:#8C8880;font-size:.78rem">%' + str(round(top_ona/kararli*100,1) if kararli else 0) + '</td>'
        '<td class="c-num" style="color:#E65100">' + str(top_kk1d) + '</td>'
        '<td class="c-num" style="color:#8C8880;font-size:.78rem">%' + str(round(top_kk1d/kararli*100,1) if kararli else 0) + '</td>'
        '<td class="c-num" style="color:#1565C0">' + str(top_gor) + '</td>'
        '<td class="c-num" style="color:#4527A0">' + str(top_kaek) + '</td>'
        '<td class="c-num" style="color:#C62828">' + str(top_ret) + '</td>'
        '<td class="c-num" style="color:#C8502A">' + str(top_bek) + '</td>'
        '</tr>'
    )

    panel3_html = (
        '<div class="panel" style="margin:0 0 20px">'
        '<div class="panel-head">'
        '<span class="panel-title">' + str(YIL) + ' G&#252;ndem Say&#305;lar&#305; &#8212; Kurul Bazl&#305;</span>'
        '<span style="font-size:.72rem;color:#8C8880">'
        'Say&#305;lar sayfas&#305;ndan girenler &#183; Ba&#351;vuru sayfas&#305;ndan kararlar'
        '</span></div>'
        '<div class="wide-wrap">'
        '<table class="styled-table"><thead>'
        '<tr>'
        '<th class="c-num">#</th>'
        '<th class="c-num">Tarih</th>'
        '<th class="c-num" style="color:#1B3A4B">Yeni</th>'
        '<th class="c-num" style="color:#E65100">D&#252;z. Gelen</th>'
        '<th class="c-num" style="color:#795548">Dile&#231;e</th>'
        '<th class="c-num" style="border-left:2px solid #E0DCD4;font-weight:700">Toplam Giren</th>'
        '<th class="c-num" style="color:#2E7D32;border-left:2px solid #E0DCD4">Onay</th>'
        '<th class="c-num" style="color:#8C8880;font-size:.78rem">%*</th>'
        '<th class="c-num" style="color:#E65100">D&#252;z. Karar</th>'
        '<th class="c-num" style="color:#8C8880;font-size:.78rem">%*</th>'
        '<th class="c-num" style="color:#1565C0">G&#246;r&#252;&#351;</th>'
        '<th class="c-num" style="color:#4527A0">KAEK</th>'
        '<th class="c-num" style="color:#C62828">Ret</th>'
        '<th class="c-num" style="color:#C8502A">Bekleyen</th>'
        '</tr>'
        '<tr style="background:#F7F5F2">'
        '<th colspan="2"></th>'
        '<th class="c-num" style="font-size:.7rem;color:#1B3A4B">Sayılar say.</th>'
        '<th class="c-num" style="font-size:.7rem;color:#E65100">Sayılar say.</th>'
        '<th class="c-num" style="font-size:.7rem;color:#795548">Sayılar say.</th>'
        '<th class="c-num" style="font-size:.7rem;border-left:2px solid #E0DCD4">= toplam</th>'
        '<th class="c-num" style="font-size:.7rem;color:#2E7D32;border-left:2px solid #E0DCD4">Başvuru say.</th>'
        '<th class="c-num" style="font-size:.7rem;color:#8C8880">yeni dos. %</th>'
        '<th class="c-num" style="font-size:.7rem;color:#E65100">Başvuru say.</th>'
        '<th class="c-num" style="font-size:.7rem;color:#8C8880">yeni dos. %</th>'
        '<th class="c-num" style="font-size:.7rem">Başvuru say.</th>'
        '<th class="c-num" style="font-size:.7rem">Başvuru say.</th>'
        '<th class="c-num" style="font-size:.7rem">Başvuru say.</th>'
        '<th class="c-num" style="font-size:.7rem">karar yok</th>'
        '</tr>'
        '</thead><tbody>' + rows3 + '</tbody></table>'
        '</div>'
        '<div class="panel-footer">'
        '<span>* Y&#252;zde = yeni dosyalar i&#231;inde kararl&#305; olanlar&#305;n oran&#305; (bekleyenler hari&#231;) &#183; &#x1F7E1; Bekleyen olan toplant&#305;lar</span>'
        '<span>Son g&#252;ncelleme: ' + son_tarih + '</span>'
        '</div></div>'
    )
    st.markdown(panel3_html, unsafe_allow_html=True)

# ══ TAB 4: BİRİM ANALİZİ ═════════════════════════════════════════════════════
if aktif == 3:
    bn = df.groupby("BİRİMİ")["NİTELİĞİ"].value_counts().unstack(fill_value=0)
    for n in NIT_KEYS:
        if n not in bn.columns: bn[n] = 0
    bn = bn[NIT_KEYS]; bn["Toplam"] = bn.sum(axis=1)
    bn = bn.sort_values("Toplam", ascending=False).reset_index()

    rows4 = ""
    for i, row in bn.iterrows():
        bg4 = "#F7FAFB" if i%2==0 else "#FFFFFF"
        rows4 += (
            '<tr style="background:' + bg4 + '">'
            '<td class="c-idx">' + f'{i+1:02d}' + '</td>'
            '<td style="font-size:.88rem">' + str(row['BİRİMİ']) + '</td>'
            + ''.join('<td class="c-num">' + (str(int(row[n])) if int(row[n]) else '') + '</td>' for n in NIT_KEYS)
            + '<td class="c-num" style="font-weight:600;border-left:2px solid #E0DCD4">' + str(int(row['Toplam'])) + '</td>'
            '</tr>'
        )
    rows4 += (
        '<tr class="tot"><td colspan="2">TOPLAM</td>'
        + ''.join('<td class="c-num">' + str(int(bn[n].sum())) + '</td>' for n in NIT_KEYS)
        + '<td class="c-num" style="font-weight:600;border-left:2px solid #D0CBC0">' + str(int(bn['Toplam'].sum())) + '</td>'
        '</tr>'
    )
    nit_h4 = ''.join('<th class="c-num">' + k + '</th>' for k in NIT_KISA)

    st.markdown(
        '<div class="panel" style="margin:0 0 20px">'
        '<div class="panel-head">'
        '<span class="panel-title">Birim Analizi &mdash; ' + str(len(bn)) + ' birim</span>'
        '<span style="font-size:.72rem;color:#8C8880">B&uuml;y&uuml;kten k&uuml;&ccedil;&uuml;&#287;e s&iacute;ral&iacute;</span>'
        '</div>'
        '<div style="max-height:600px;overflow-y:auto">'
        '<table class="styled-table" style="width:100%">'
        '<thead style="position:sticky;top:0;z-index:10">'
        '<tr><th class="c-idx">#</th><th>Birim Ad&#305;</th>' + nit_h4
        + '<th class="c-num" style="border-left:2px solid #E0DCD4">Toplam</th>'
        '</tr></thead>'
        '<tbody>' + rows4 + '</tbody>'
        '</table></div></div>',
        unsafe_allow_html=True
    )

# ══ TAB 5: ARAŞTIRMACI ANALİZİ ═══════════════════════════════════════════════
if aktif == 4:
    nit_p = df.groupby("SORUMLUSU")["NİTELİĞİ"].value_counts().unstack(fill_value=0)
    for n in NIT_KEYS:
        if n not in nit_p.columns: nit_p[n] = 0

    bek_p = df[df["KURUL KARARI 1"].eq("")].groupby("SORUMLUSU").size().rename("BEKLEYEN")
    ona_p = df[df["KURUL KARARI 1"].eq("ONAY")].groupby("SORUMLUSU").size().rename("ONAY_S")
    duz_p = df[df["KURUL KARARI 1"].eq("DÜZELTME")].groupby("SORUMLUSU").size().rename("DÜZELTME_S")

    sor = nit_p.copy()
    sor = sor.join(ona_p, how="left").join(duz_p, how="left").join(bek_p, how="left")
    sor["TOPLAM"] = df.groupby("SORUMLUSU").size()
    sor = sor.fillna(0)
    for c in sor.columns:
        if c != "SORUMLUSU":
            sor[c] = pd.to_numeric(sor[c], errors="coerce").fillna(0).astype(int)
    sor = sor.reset_index().sort_values("TOPLAM", ascending=False).reset_index(drop=True)
    sor = sor[sor["SORUMLUSU"].ne("")]

    rows5 = ""
    for i, row in sor.iterrows():
        ona5 = int(row.get("ONAY_S", 0))
        duz5 = int(row.get("DÜZELTME_S", 0))
        bek5 = int(row.get("BEKLEYEN", 0))
        bg5  = "#F7FAFB" if i%2==0 else "#FFFFFF"
        rows5 += (
            '<tr style="background:' + bg5 + '">'
            '<td class="c-idx">' + f'{i+1:02d}' + '</td>'
            '<td style="font-size:.85rem">' + str(row['SORUMLUSU']) + '</td>'
            + ''.join('<td class="c-num">' + (str(int(row[n])) if int(row[n]) else '') + '</td>' for n in NIT_KEYS)
            + '<td class="c-num" style="border-left:2px solid #E0DCD4;color:#2E7D32">' + (str(ona5) if ona5 else '') + '</td>'
            + '<td class="c-num" style="color:#E65100">' + (str(duz5) if duz5 else '') + '</td>'
            + '<td class="c-num" style="color:#C8502A">' + (str(bek5) if bek5 else '') + '</td>'
            + '<td class="c-num" style="font-weight:600;border-left:2px solid #E0DCD4">' + str(int(row['TOPLAM'])) + '</td>'
            '</tr>'
        )
    rows5 += (
        '<tr class="tot"><td colspan="2">TOPLAM</td>'
        + ''.join('<td class="c-num">' + str(int(sor[n].sum())) + '</td>' for n in NIT_KEYS)
        + '<td class="c-num" style="border-left:2px solid #D0CBC0">' + str(int(sor["ONAY_S"].sum())) + '</td>'
        + '<td class="c-num">' + str(int(sor["DÜZELTME_S"].sum())) + '</td>'
        + '<td class="c-num">' + str(int(sor["BEKLEYEN"].sum())) + '</td>'
        + '<td class="c-num" style="font-weight:600;border-left:2px solid #D0CBC0">' + str(int(sor["TOPLAM"].sum())) + '</td>'
        '</tr>'
    )
    nit_h5 = ''.join('<th class="c-num">' + k + '</th>' for k in NIT_KISA)

    st.markdown(
        '<div class="panel" style="margin:0 0 20px">'
        '<div class="panel-head">'
        '<span class="panel-title">Sorumlu Ara&#351;t&#305;rmac&#305; Analizi &mdash; ' + str(len(sor)) + ' ara&#351;t&#305;rmac&#305;</span>'
        '<span style="font-size:.72rem;color:#8C8880">B&uuml;y&uuml;kten k&uuml;&ccedil;&uuml;&#287;e s&iacute;ral&iacute;</span>'
        '</div>'
        '<div style="max-height:600px;overflow-y:auto">'
        '<table class="styled-table" style="width:100%">'
        '<thead style="position:sticky;top:0;z-index:10">'
        '<tr><th class="c-idx">#</th><th>Sorumlu Ara&#351;t&#305;rmac&#305;</th>' + nit_h5
        + '<th class="c-num" style="border-left:2px solid #E0DCD4">Onay</th>'
        + '<th class="c-num">D&uuml;zeltme</th>'
        + '<th class="c-num">Bekleyen</th>'
        + '<th class="c-num" style="border-left:2px solid #E0DCD4">Toplam</th>'
        '</tr></thead>'
        '<tbody>' + rows5 + '</tbody>'
        '</table></div></div>',
        unsafe_allow_html=True
    )


# ══ TAB 6: ARAŞTIRMACI DETAYI ═════════════════════════════════════════════════
if aktif == 5:
    df5 = df
    # ── ARAŞTIRMACI DETAYI — bir kişi seç, tüm başvurularını gör ─────────────
    st.markdown("""
    <div style="padding:4px 0 10px">
      <span style="font-family:'DM Serif Display',serif;font-size:1.3rem;color:#1A1814">Araştırmacı Detayı</span>
      <span style="font-family:'IBM Plex Mono',monospace;font-size:.78rem;color:#8C8880;margin-left:12px">
        Aşağıdan bir araştırmacı seçin — tüm başvuruları listelenir
      </span>
    </div>""", unsafe_allow_html=True)

    tum_arastirmacilar = sorted(df5.loc[df5["SORUMLUSU"].ne(""), "SORUMLUSU"].unique().tolist())
    _, cm5, _ = st.columns([1, 2, 1])
    with cm5:
        sec5 = st.selectbox(
            "Araştırmacı Seçin:", ["— Seçiniz —"] + tum_arastirmacilar, key="arastirmaci_sec"
        )

    if sec5 != "— Seçiniz —":
        a_df   = df5[df5["SORUMLUSU"] == sec5].copy()
        a_top  = len(a_df)
        a_ona  = int((a_df["KURUL KARARI 1"] == "ONAY").sum())
        a_duz  = int((a_df["KURUL KARARI 1"] == "DÜZELTME").sum())
        a_bek  = int((a_df["KURUL KARARI 1"] == "").sum())

        st.markdown(f"""
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:14px 0 18px">
          <div class="card primary"><div class="card-num">{a_top}</div><div class="card-label">Toplam Başvuru</div></div>
          <div class="card" style="border-top:3px solid #2E7D32"><div class="card-num" style="color:#2E7D32">{a_ona}</div><div class="card-label">Onay</div><div class="card-sub">{pct(a_ona,a_top,False)}</div></div>
          <div class="card" style="border-top:3px solid #E65100"><div class="card-num" style="color:#E65100">{a_duz}</div><div class="card-label">Düzeltme</div><div class="card-sub">{pct(a_duz,a_top,False)}</div></div>
          <div class="card" style="border-top:3px solid #C8502A"><div class="card-num" style="color:#C8502A">{a_bek}</div><div class="card-label">Bekleyen</div><div class="card-sub">{pct(a_bek,a_top,False)}</div></div>
        </div>""", unsafe_allow_html=True)

        a_rows = ""
        for i5, (_, sr5) in enumerate(a_df.sort_values("SBA NUMARASI").iterrows(), 1):
            sba5  = sr5.get("SBA NUMARASI","")
            ad5   = sr5.get("ADI","")
            bir5  = sr5.get("BİRİMİ","")
            nit5  = sr5.get("NİTELİĞİ","")
            tar5  = sr5.get("KURUL TARİHİ","")
            r15   = sr5.get("RAPORTÖR 1","")
            r25   = sr5.get("RAPORTÖR 2","")
            kk1_5 = sr5.get("KURUL KARARI 1","")
            gd_5  = sr5.get("GÜNCEL DURUM","") or kk1_5 or "BEKLİYOR"
            kb5, kc5 = G_CLR.get(gd_5 if gd_5 != "BEKLİYOR" else "", ('#F5F5F5','#616161'))
            r1_k5 = str(r15).split()[-1] if str(r15).strip() else "—"
            r2_k5 = str(r25).split()[-1] if str(r25).strip() else ""
            a_rows += (
                '<tr>'
                '<td class="c-idx">' + str(i5) + '</td>'
                '<td class="c-num" style="font-weight:500">' + str(sba5) + '</td>'
                '<td style="max-width:280px;white-space:normal;line-height:1.4;font-size:.85rem">' + str(ad5) + '</td>'
                '<td style="font-size:.82rem;color:#5A7A8A">' + str(bir5) + '</td>'
                '<td class="c-num" style="font-size:.82rem">' + str(nit5) + '</td>'
                '<td class="c-num" style="font-size:.8rem">' + r1_k5 +
                (' / ' + r2_k5 if r2_k5 else '') + '</td>'
                '<td class="c-num" style="font-size:.82rem;color:#8C8880">' + str(tar5) + '</td>'
                '<td class="c-num"><span style="background:' + kb5 + ';color:' + kc5 +
                ';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">' +
                gd_5 + '</span></td>'
                '</tr>'
            )

        st.markdown(
            '<div class="panel" style="margin:0 0 20px">'
            '<div class="panel-head">'
            '<span class="panel-title">' + sec5 + ' &mdash; ' + str(a_top) + ' ba&#351;vuru</span>'
            '<span style="font-size:.72rem;color:#8C8880">SBA numaras&#305;na g&ouml;re s&#305;ral&#305;</span>'
            '</div>'
            '<div class="wide-wrap">'
            '<table class="styled-table"><thead><tr>'
            '<th class="c-idx">#</th>'
            '<th class="c-num">SBA No</th>'
            '<th>Ara&#351;t&#305;rma Ad&#305;</th>'
            '<th>Birimi</th>'
            '<th class="c-num">Niteli&#287;i</th>'
            '<th class="c-num">R1 / R2</th>'
            '<th class="c-num">Kurul Tarihi</th>'
            '<th class="c-num">G&uuml;ncel Durum</th>'
            '</tr></thead><tbody>' + a_rows + '</tbody></table>'
            '</div>'
            '<div class="panel-footer">'
            '<span>Yeni bir ba&#351;vuru eklendi&#287;inde bu liste otomatik g&uuml;ncellenir</span>'
            '<span>Son g&uuml;ncelleme: ' + son_tarih + '</span>'
            '</div></div>',
            unsafe_allow_html=True
        )


# ══ TAB 7: SONUÇLAR ═══════════════════════════════════════════════════════════
if aktif == 6:
    KARARLAR_TUM6 = ['ONAY','DÜZELTME','GÖRÜŞ','KAEK','RET','KAPSAM DIŞI','GERİ ÇEKİLDİ','DURDURULDU','MÜKERRER']
    K_BG6 = {'ONAY':'#E8F5E9','DÜZELTME':'#FFF8E1','GÖRÜŞ':'#E3F2FD','KAEK':'#EDE7F6',
              'RET':'#FFEBEE','KAPSAM DIŞI':'#F5F5F5','GERİ ÇEKİLDİ':'#FFF9C4','DURDURULDU':'#FFE9D6','MÜKERRER':'#EEEEEE'}
    K_FG6 = {'ONAY':'#2E7D32','DÜZELTME':'#E65100','GÖRÜŞ':'#1565C0','KAEK':'#4527A0',
              'RET':'#C62828','KAPSAM DIŞI':'#616161','GERİ ÇEKİLDİ':'#795548','DURDURULDU':'#B4530F','MÜKERRER':'#7F7F7F'}

    d6 = df.copy()
    for c6 in ['KURUL KARARI 1','KURUL KARARI 2','KURUL KARARI 3','KURUL KARARI 4','KURUL KARARI 5']:
        d6[c6] = d6[c6].fillna('').astype(str).str.strip().replace({'nan':'','0':'','None':''})
    kk2_var6 = d6[d6['KURUL KARARI 2'].ne('')]

    st.markdown("""<div style="padding:20px 32px 8px">
      <div style="font-family:'DM Serif Display',serif;font-size:1.5rem;color:#1A1814;margin-bottom:4px">Karar Akış Analizi</div>
      <div style="font-size:.82rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">
        KK1 → KK2 geçiş matrisi &nbsp;·&nbsp; Birden fazla tur geçiren dosyaların tam karar zinciri
      </div></div>""", unsafe_allow_html=True)

    def rozet6(k):
        bg = K_BG6.get(k,'#F5F5F5')
        fg = K_FG6.get(k,'#616161')
        return '<span style="background:' + bg + ';color:' + fg + ';padding:3px 10px;border-radius:6px;font-weight:600;font-size:.82rem;display:inline-block">' + k + '</span>'

    mat_rows6 = ''
    for k1 in KARARLAR_TUM6:
        sub = kk2_var6[kk2_var6['KURUL KARARI 1']==k1]
        if sub.empty: continue
        cells = ''
        for k2 in KARARLAR_TUM6:
            v = int((sub['KURUL KARARI 2']==k2).sum())
            if v:
                cells += '<td class="c-num">' + rozet6(k2) + '<br><b>' + str(v) + '</b></td>'
            else:
                cells += '<td class="c-num" style="color:#E0DCD4">—</td>'
        mat_rows6 += '<tr><td>' + rozet6(k1) + '</td>' + cells + '<td class="c-num" style="font-weight:700;border-left:2px solid #E0DCD4">' + str(len(sub)) + '</td></tr>'

    k2_hdrs6 = ''.join('<th class="c-num" style="font-size:.7rem">' + k + '</th>' for k in KARARLAR_TUM6)

    st.markdown(
        '''<div class="panel" style="margin:0 0 20px">
      <div class="panel-head">
        <span class="panel-title">KK1 → KK2 Geçiş Matrisi</span>
        <span style="font-size:.72rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">''' +
        str(len(kk2_var6)) + ''' dosya 2. tura girdi &nbsp;·&nbsp; Satır = ilk karar &nbsp;·&nbsp; Sütun = 2. karar
        </span>
      </div>
      <div class="wide-wrap">
      <table class="styled-table"><thead><tr>
        <th>KK1 ↓ / KK2 →</th>''' + k2_hdrs6 + '''
        <th class="c-num" style="border-left:2px solid #E0DCD4">Toplam</th>
      </tr></thead><tbody>''' + mat_rows6 + '''</tbody></table>
      </div>
      <div class="panel-footer">
        <span>Satır: ilk karar (KK1) &nbsp;·&nbsp; Sütun: düzeltme sonrası 2. karar (KK2) &nbsp;·&nbsp; Örnek: DÜZELTME satırı → ONAY sütunu = düzeltme yapıp onay alan dosya sayısı</span>
      </div>
    </div>''',
        unsafe_allow_html=True)

    cok_tur6 = d6[d6['KURUL KARARI 2'].ne('')].sort_values('SBA NUMARASI').reset_index(drop=True)
    tur_rows6 = ''
    for i6, (_, s6) in enumerate(cok_tur6.iterrows(), 1):
        kk = [s6.get('KURUL KARARI ' + str(t),'') for t in range(1,6)]
        tur_say6 = sum(1 for k in kk if k)
        bg6 = '#F7FAFB' if i6%2==1 else '#FFFFFF'
        zincir = ''
        for ki6, kk_v in enumerate(kk):
            if kk_v:
                zincir += rozet6(kk_v)
                if ki6 < 4 and kk[ki6+1]:
                    zincir += ' <span style="color:#B0BEC5;font-size:1rem;margin:0 4px">→</span> '
        tur_rows6 += (
            '<tr style="background:' + bg6 + '">'
            '<td class="c-idx">' + str(i6) + '</td>'
            '<td class="c-num" style="font-weight:600">' + s6.get('SBA NUMARASI','') + '</td>'
            '<td style="font-size:.82rem;color:#5A7A8A">' + s6.get('NİTELİĞİ','') + '</td>'
            '<td style="font-size:.82rem">' + s6.get('SORUMLUSU','') + '</td>'
            '<td style="white-space:normal;padding:8px 16px">' + zincir + '</td>'
            '<td class="c-num" style="color:#8C8880;font-size:.8rem">' + str(tur_say6) + ' tur</td>'
            '</tr>'
        )

    st.markdown(
        '''<div class="panel" style="margin:0 0 20px">
      <div class="panel-head">
        <span class="panel-title">Dosya Tur Geçmişi — ''' + str(len(cok_tur6)) + ''' dosya</span>
        <span style="font-size:.72rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">
          2+ tur geçiren dosyalar · Karar zinciri soldan sağa
        </span>
      </div>
      <div class="wide-wrap">
      <table class="styled-table"><thead><tr>
        <th class="c-idx">#</th>
        <th class="c-num">SBA No</th>
        <th>Niteliği</th>
        <th>Sorumlusu</th>
        <th>Karar Zinciri</th>
        <th class="c-num">Tur</th>
      </tr></thead><tbody>''' + tur_rows6 + '''</tbody></table>
      </div>
      <div class="panel-footer">
        <span>KK1 → KK2 → KK3 → KK4 → KK5 sırasıyla</span>
      </div>
    </div>''',
        unsafe_allow_html=True)


# ══ TAB 8: GRAFİKLER ══════════════════════════════════════════════════════════
if aktif == 7:
    onay_s  = int(df['KURUL KARARI 1'].eq('ONAY').sum())
    duz_s   = int(df['KURUL KARARI 1'].eq('DÜZELTME').sum())
    gorus_s = int(df['KURUL KARARI 1'].eq('GÖRÜŞ').sum())
    kaek_s  = int(df['KURUL KARARI 1'].eq('KAEK').sum())
    ret_s   = int(df['KURUL KARARI 1'].eq('RET').sum())
    kap_s   = int(df['KURUL KARARI 1'].eq('KAPSAM DIŞI').sum())
    kk2_say = int(df['KURUL KARARI 2'].ne('').sum())

    d7 = df.copy()
    for c7 in ['KURUL KARARI 1','NİTELİĞİ','KURUL TARİHİ','KURUL KARARI 2']:
        d7[c7] = d7[c7].fillna('').astype(str).str.strip().replace({'nan':'','None':''})

    KARARLAR7 = ['ONAY','DÜZELTME','GÖRÜŞ','KAEK','RET','KAPSAM DIŞI','GERİ ÇEKİLDİ']
    KAR_CLR7  = {'ONAY':'#2A7A4F','DÜZELTME':'#E65100','GÖRÜŞ':'#1565C0',
                 'KAEK':'#5E35B1','RET':'#C62828','KAPSAM DIŞI':'#78909C',
                 'GERİ ÇEKİLDİ':'#6D4C41'}
    NIT_CLR7  = {'Bireysel Araştırma':'#1565C0','Uzmanlık Tezi':'#2A7A4F',
                 'Yüksek Lisans Tezi':'#E65100','Doktora Tezi':'#5E35B1'}

    # ── Özet satır ───────────────────────────────────────────────────────────
    st.markdown(f"""
    <div style="padding:20px 32px 16px;border-bottom:1px solid #E0DCD4">
      <div style="display:flex;align-items:baseline;gap:16px;margin-bottom:14px">
        <span style="font-family:'DM Serif Display',serif;font-size:1.5rem;color:#1A1814">Grafik Raporu</span>
        <span style="font-family:'IBM Plex Mono',monospace;font-size:.82rem;color:#8C8880">{toplam_b} başvuru · {kurul_sayisi} toplantı · {son_tarih}</span>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        {''.join([
            f'<div style="background:{bg};border-radius:8px;padding:10px 16px;border-top:3px solid {bc};min-width:80px;flex:1">'
            f'<div style="font-family:IBM Plex Mono,monospace;font-size:1.5rem;font-weight:700;color:{bc}">{val}</div>'
            f'<div style="font-size:.7rem;color:#8C8880;margin-top:2px;letter-spacing:.05em">{lbl}</div>'
            f'<div style="font-size:.72rem;color:{bc};font-family:IBM Plex Mono,monospace">%{round(val/toplam_b*100,1) if toplam_b else 0}</div>'
            f'</div>'
            for val, lbl, bg, bc in [
                (onay_s,  'ONAY',        '#E8F5E9','#2A7A4F'),
                (duz_s,   'DÜZELTME',    '#FFF3E0','#E65100'),
                (gorus_s, 'GÖRÜŞ',       '#E3F2FD','#1565C0'),
                (kaek_s,  'KAEK',        '#EDE7F6','#5E35B1'),
                (ret_s,   'RET',         '#FFEBEE','#C62828'),
                (kap_s,   'KAPSAM DIŞI', '#ECEFF1','#78909C'),
                (bekleyen,'BEKLİYOR',    '#FFF8E1','#F9A825'),
            ]
        ])}
      </div>
    </div>""", unsafe_allow_html=True)

    st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)

    # ── SATIR 1: Karar dağılımı (bar) + Nitelik (donut) ─────────────────────
    col_a, col_b = st.columns([3, 2])

    with col_a:
        kk1_v   = d7[d7['KURUL KARARI 1'].isin(KARARLAR7)]['KURUL KARARI 1'].value_counts()
        kk1_df7 = kk1_v.reset_index()
        kk1_df7.columns = ['Karar', 'Sayı']
        kk1_df7['Renk']  = kk1_df7['Karar'].map(KAR_CLR7)
        kk1_df7['Oran%'] = (kk1_df7['Sayı'] / kk1_df7['Sayı'].sum() * 100).round(1)
        kk1_df7 = kk1_df7.sort_values('Sayı', ascending=True)

        fig1 = go.Figure(go.Bar(
            x=kk1_df7['Sayı'], y=kk1_df7['Karar'], orientation='h',
            marker_color=kk1_df7['Renk'],
            text=kk1_df7.apply(lambda r: f"  {r['Sayı']}  (%{r['Oran%']})", axis=1),
            textposition='outside',
            textfont={'size':11,'family':'IBM Plex Mono','color':'#1A1814'},
            hovertemplate='<b>%{y}</b><br>Sayı: %{x}<extra></extra>',
            width=0.65,
        ))
        fig1.update_layout(
            title={'text':'Kurul Kararı Dağılımı (KK1)','font':{'size':13,'color':'#1A1814','family':'DM Sans'},'x':0},
            margin={'t':44,'b':10,'l':10,'r':130},
            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
            height=340,
            xaxis={'showgrid':True,'gridcolor':'#F0EDE8','showticklabels':False,'zeroline':False},
            yaxis={'tickfont':{'size':13,'family':'DM Sans','color':'#1A1814'}},
            showlegend=False,
        )
        st.plotly_chart(fig1, use_container_width=True)

    with col_b:
        nit_v   = d7[d7['NİTELİĞİ'].ne('')]['NİTELİĞİ'].value_counts()
        nit_df7 = nit_v.reset_index()
        nit_df7.columns = ['Nitelik', 'Sayı']

        fig2 = px.pie(nit_df7, names='Nitelik', values='Sayı',
                      color='Nitelik', color_discrete_map=NIT_CLR7, hole=0.5)
        fig2.update_traces(
            texttemplate='%{percent:.0%}',
            textfont_size=12,
            hovertemplate='<b>%{label}</b><br>%{value} dosya · %{percent}<extra></extra>',
            marker={'line':{'color':'#fff','width':2}}
        )
        fig2.update_layout(
            title={'text':'Başvuru Türü','font':{'size':13,'color':'#1A1814','family':'DM Sans'},'x':0},
            legend={'orientation':'v','x':1.02,'y':0.5,
                    'font':{'size':11,'family':'DM Sans'}},
            margin={'t':44,'b':10,'l':10,'r':10},
            paper_bgcolor='rgba(0,0,0,0)', height=340,
            annotations=[dict(text=f'<b>{len(d7)}</b><br><span style="font-size:10px">dosya</span>',
                              x=0.5, y=0.5, showarrow=False,
                              font={'size':16,'color':'#1A1814','family':'IBM Plex Mono'})]
        )
        st.plotly_chart(fig2, use_container_width=True)

    # ── SATIR 2: Toplantı bazında trend ──────────────────────────────────────
    st.markdown("""<div style="padding:8px 0 4px;border-top:1px solid #F0EDE8;margin:0 0 4px">
      <span style="font-size:.78rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880">
        TOPLANTI BAZINDA KARAR AKIŞI</span>
    </div>""", unsafe_allow_html=True)

    d7['_TAR7'] = pd.to_datetime(d7['KURUL TARİHİ'], errors='coerce')
    g7 = d7[d7['_TAR7'].notna()].groupby('_TAR7').agg(
        Başvuru   =('SBA NUMARASI','count'),
        Onay      =('KURUL KARARI 1', lambda x:(x=='ONAY').sum()),
        Düzeltme  =('KURUL KARARI 1', lambda x:(x=='DÜZELTME').sum()),
        Görüş     =('KURUL KARARI 1', lambda x:(x=='GÖRÜŞ').sum()),
        Diğer     =('KURUL KARARI 1', lambda x:(~x.isin(['ONAY','DÜZELTME','GÖRÜŞ',''])).sum()),
        Bekleyen  =('KURUL KARARI 1', lambda x:(x=='').sum()),
    ).reset_index().sort_values('_TAR7')
    g7['Tarih'] = g7['_TAR7'].dt.strftime('%d/%m')
    g7['Onay%'] = (g7['Onay']/g7['Başvuru']*100).round(0).astype(int).astype(str)+'%'

    fig4 = go.Figure()
    for isim, renk in [('Onay','#2A7A4F'),('Düzeltme','#E65100'),
                        ('Görüş','#1565C0'),('Diğer','#78909C'),('Bekleyen','#CFD8DC')]:
        fig4.add_trace(go.Bar(
            name=isim, x=g7['Tarih'], y=g7[isim],
            marker_color=renk,
            text=g7[isim].where(g7[isim]>0,''),
            textposition='inside', textfont={'size':9,'color':'white'},
            hovertemplate=f'<b>%{{x}}</b><br>{isim}: %{{y}}<extra></extra>'
        ))
    # Toplam annotation + onay oranı çizgisi
    fig4.add_trace(go.Scatter(
        x=g7['Tarih'], y=g7['Onay']/g7['Başvuru']*100,
        name='Onay Oranı %', yaxis='y2',
        mode='lines+markers',
        line={'color':'#C8502A','width':2,'dash':'dot'},
        marker={'size':6,'color':'#C8502A'},
        hovertemplate='%{x}<br>Onay Oranı: %{y:.0f}%<extra></extra>'
    ))
    fig4.update_layout(
        barmode='stack',
        yaxis2={'overlaying':'y','side':'right','range':[0,100],
                'ticksuffix':'%','showgrid':False,'tickfont':{'size':11,'color':'#C8502A'},
                'title':{'text':'Onay Oranı','font':{'size':10,'color':'#C8502A'}}},
        legend={'orientation':'h','y':-0.14,'font':{'size':11,'family':'DM Sans'},
                'bgcolor':'rgba(0,0,0,0)'},
        margin={'t':20,'b':70,'l':10,'r':70},
        paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', height=380,
        xaxis={'title':'Kurul Tarihi','tickfont':{'size':12,'family':'DM Sans'},
               'gridcolor':'#F0EDE8','title_font':{'size':11,'color':'#8C8880'}},
        yaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı',
               'title_font':{'size':11,'color':'#8C8880'}},
        annotations=[
            dict(x=row['Tarih'], y=row['Başvuru']+1.5,
                 text=f"<b>{row['Başvuru']}</b>",
                 showarrow=False,
                 font={'size':10,'color':'#1A1814','family':'IBM Plex Mono'})
            for _, row in g7.iterrows()
        ]
    )
    st.plotly_chart(fig4, use_container_width=True)

    # ── SATIR 3: Raportör bar + KK1→KK2 akış ────────────────────────────────
    col_c, col_d = st.columns([3, 2])

    with col_c:
        st.markdown("""<div style="padding:4px 0;border-top:1px solid #F0EDE8">
          <span style="font-size:.78rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880">
            RAPORTÖR BAZINDA DOSYA DAĞILIMI</span>
        </div>""", unsafe_allow_html=True)

        rap_data7 = []
        for raptor in RAPORTORLER:
            mask7 = (d7['RAPORTÖR 1']==raptor)|(d7['RAPORTÖR 2']==raptor)
            rtop  = int(mask7.sum())
            rona  = int((d7[mask7]['KURUL KARARI 1']=='ONAY').sum())
            rduz  = int((d7[mask7]['KURUL KARARI 1']=='DÜZELTME').sum())
            rdig  = int((d7[mask7]['KURUL KARARI 1'].isin(['GÖRÜŞ','KAEK','RET','KAPSAM DIŞI'])).sum())
            rbek  = int((d7[mask7]['KURUL KARARI 1']=='').sum())
            kisa  = raptor.split()[-1]
            rap_data7.append({'Raportör':kisa, 'Tam Ad':raptor,
                              'Onay':rona, 'Düzeltme':rduz, 'Diğer':rdig,
                              'Bekleyen':rbek, 'Toplam':rtop})
        rap_df7 = pd.DataFrame(rap_data7).sort_values('Toplam', ascending=True)

        fig3 = go.Figure()
        for isim, renk in [('Onay','#2A7A4F'),('Düzeltme','#E65100'),
                            ('Diğer','#78909C'),('Bekleyen','#CFD8DC')]:
            fig3.add_trace(go.Bar(
                name=isim, y=rap_df7['Raportör'], x=rap_df7[isim],
                orientation='h', marker_color=renk,
                text=rap_df7[isim].where(rap_df7[isim]>0,''),
                textposition='inside',
                textfont={'color':'white','size':9,'family':'IBM Plex Mono'},
                hovertemplate=f'<b>%{{y}}</b><br>{isim}: %{{x}}<extra></extra>'
            ))
        fig3.update_layout(
            barmode='stack',
            legend={'orientation':'h','y':-0.08,'font':{'size':11,'family':'DM Sans'},
                    'bgcolor':'rgba(0,0,0,0)'},
            margin={'t':10,'b':50,'l':10,'r':80},
            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', height=440,
            xaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı','zeroline':False,
                   'title_font':{'size':11,'color':'#8C8880'}},
            yaxis={'tickfont':{'size':12,'family':'DM Sans','color':'#1A1814'}},
            annotations=[
                dict(x=row['Toplam']+0.5, y=row['Raportör'],
                     text=f"<b>{row['Toplam']}</b>",
                     showarrow=False, xanchor='left',
                     font={'size':10,'color':'#1A1814','family':'IBM Plex Mono'})
                for _, row in rap_df7.iterrows()
            ]
        )
        st.plotly_chart(fig3, use_container_width=True)

    with col_d:
        st.markdown("""<div style="padding:4px 0;border-top:1px solid #F0EDE8">
          <span style="font-size:.78rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880">
            KK1 → KK2 AKIŞ (2. tur)</span>
        </div>""", unsafe_allow_html=True)

        kk2_v7    = d7[d7['KURUL KARARI 2'].ne('')]
        akis_data7 = []
        for kar7 in ['DÜZELTME','GÖRÜŞ','KAEK','RET']:
            sub7 = kk2_v7[kk2_v7['KURUL KARARI 1']==kar7]
            if sub7.empty: continue
            tot7 = len(sub7)
            ona7 = int((sub7['KURUL KARARI 2']=='ONAY').sum())
            duz7 = int((sub7['KURUL KARARI 2']=='DÜZELTME').sum())
            dig7 = tot7 - ona7 - duz7
            akis_data7.append({
                'KK1':kar7,'ONAY':ona7,'DÜZELTME':duz7,'Diğer':dig7,
                'Toplam':tot7,'ONAY%':round(ona7/tot7*100,1)
            })
        akis_df7 = pd.DataFrame(akis_data7)

        if not akis_df7.empty:
            fig5 = go.Figure()
            for isim, renk in [('ONAY','#2A7A4F'),('DÜZELTME','#E65100'),('Diğer','#78909C')]:
                vals = akis_df7[isim]
                fig5.add_trace(go.Bar(
                    name=f'→ {isim}', x=akis_df7['KK1'], y=vals,
                    marker_color=renk,
                    text=vals.where(vals>0,''),
                    textposition='inside', textfont={'color':'white','size':11},
                    hovertemplate=f'<b>%{{x}}</b> → {isim}<br>%{{y}} dosya<extra></extra>'
                ))
            fig5.update_layout(
                barmode='stack',
                legend={'orientation':'h','y':-0.14,'font':{'size':11,'family':'DM Sans'},
                        'bgcolor':'rgba(0,0,0,0)'},
                margin={'t':10,'b':60,'l':10,'r':10},
                paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', height=440,
                xaxis={'title':'1. Tur Kararı (KK1)','tickfont':{'size':13,'family':'DM Sans'},
                       'gridcolor':'#F0EDE8','title_font':{'size':11,'color':'#8C8880'}},
                yaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı',
                       'title_font':{'size':11,'color':'#8C8880'}},
                annotations=[
                    dict(x=row['KK1'], y=row['Toplam']+0.5,
                         text=f"<b>{row['Toplam']}</b> dosya<br><span style='color:#2A7A4F'>%{row['ONAY%']} onay</span>",
                         showarrow=False,
                         font={'size':10,'color':'#1A1814','family':'IBM Plex Mono'})
                    for _, row in akis_df7.iterrows()
                ]
            )
            st.plotly_chart(fig5, use_container_width=True)
        else:
            st.markdown("<div style='padding:40px;text-align:center;color:#8C8880'>Henüz 2. tur kararı girilmemiş.</div>",
                        unsafe_allow_html=True)

    # Veri hazırlık
    d7 = df.copy()
    for c7 in ['KURUL KARARI 1','NİTELİĞİ','KURUL TARİHİ','KURUL KARARI 2']:
        d7[c7] = d7[c7].fillna('').astype(str).str.strip().replace({'nan':'','None':''})

    KARARLAR7 = ['ONAY','DÜZELTME','GÖRÜŞ','KAEK','RET','KAPSAM DIŞI','GERİ ÇEKİLDİ']
    KAR_CLR7  = {'ONAY':'#2E7D32','DÜZELTME':'#E65100','GÖRÜŞ':'#1565C0',
                 'KAEK':'#4527A0','RET':'#C62828','KAPSAM DIŞI':'#616161',
                 'GERİ ÇEKİLDİ':'#795548'}
    NIT_CLR7 = {'Bireysel Araştırma':'#1565C0','Uzmanlık Tezi':'#2E7D32',
                'Yüksek Lisans Tezi':'#E65100','Doktora Tezi':'#4527A0'}

    # ── GRAFİK 1 + 2: Pasta grafikler ────────────────────────────────────────
    st.markdown("""<div style="padding:4px 32px 0">
      <div style="font-size:.78rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880;margin-bottom:4px">
        KARAR VE NİTELİK DAĞILIMI</div>
      <div style="font-size:.75rem;color:#B0BEC5;font-family:'IBM Plex Mono',monospace">
        Her dilime tıklayarak detay görebilirsiniz
      </div>
    </div>""", unsafe_allow_html=True)

    col_a, col_b = st.columns(2)

    with col_a:
        kk1_v = d7[d7['KURUL KARARI 1'].isin(KARARLAR7)]['KURUL KARARI 1'].value_counts()
        kk1_df7 = kk1_v.reset_index()
        kk1_df7.columns = ['Karar','Sayı']
        kk1_df7['%'] = (kk1_df7['Sayı'] / kk1_df7['Sayı'].sum() * 100).round(1)
        fig1 = px.pie(kk1_df7, names='Karar', values='Sayı',
                      color='Karar', color_discrete_map=KAR_CLR7, hole=0.4)
        fig1.update_traces(
            texttemplate='<b>%{label}</b><br>%{value} dosya<br>%{percent}',
            textfont_size=10, pull=[0.04]*len(kk1_df7),
            hovertemplate='<b>%{label}</b><br>Sayı: %{value}<br>Oran: %{percent}<extra></extra>'
        )
        fig1.update_layout(
            title={
                'text': f'Kurul Kararı (KK1) Dağılımı<br><sup style="color:#8C8880">Toplam {toplam_b} başvuru · İlk kurul kararı bazlı</sup>',
                'font': {'size': 13, 'color': '#1A1814'}, 'x': 0.5
            },
            showlegend=False,
            margin={'t':80,'b':20,'l':10,'r':10},
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)', height=360
        )
        st.plotly_chart(fig1, use_container_width=True)

    with col_b:
        nit_v = d7[d7['NİTELİĞİ'].ne('')]['NİTELİĞİ'].value_counts()
        nit_df7 = nit_v.reset_index()
        nit_df7.columns = ['Nitelik','Sayı']
        nit_df7['%'] = (nit_df7['Sayı'] / nit_df7['Sayı'].sum() * 100).round(1)
        fig2 = px.pie(nit_df7, names='Nitelik', values='Sayı',
                      color='Nitelik', color_discrete_map=NIT_CLR7, hole=0.4)
        fig2.update_traces(
            texttemplate='<b>%{label}</b><br>%{value} dosya<br>%{percent}',
            textfont_size=10, pull=[0.04]*len(nit_df7),
            hovertemplate='<b>%{label}</b><br>Sayı: %{value}<br>Oran: %{percent}<extra></extra>'
        )
        fig2.update_layout(
            title={
                'text': f'Başvuru Nitelik Dağılımı<br><sup style="color:#8C8880">Araştırma türüne göre dağılım</sup>',
                'font': {'size': 13, 'color': '#1A1814'}, 'x': 0.5
            },
            showlegend=False,
            margin={'t':80,'b':20,'l':10,'r':10},
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)', height=360
        )
        st.plotly_chart(fig2, use_container_width=True)

    # ── GRAFİK 3: Raportör yatay bar ─────────────────────────────────────────
    st.markdown("""<div style="padding:8px 32px 0">
      <div style="font-size:.78rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880;margin-bottom:4px">
        RAPORTÖR BAZINDA DOSYA DAĞILIMI</div>
      <div style="font-size:.75rem;color:#B0BEC5;font-family:'IBM Plex Mono',monospace">
        Her raportörün toplam dosyası — yeşil: onay verilen, turuncu: düzeltme, gri: bekleyen
      </div>
    </div>""", unsafe_allow_html=True)

    rap_data7 = []
    for raptor in RAPORTORLER:
        mask7 = (d7['RAPORTÖR 1']==raptor)|(d7['RAPORTÖR 2']==raptor)
        rtop = int(mask7.sum())
        rona = int((d7[mask7]['KURUL KARARI 1']=='ONAY').sum())
        rduz = int((d7[mask7]['KURUL KARARI 1']=='DÜZELTME').sum())
        rbek = int((d7[mask7]['KURUL KARARI 1']=='').sum())
        rduz_r = int((d7['DÜZELTME R']==raptor).sum()) if 'DÜZELTME R' in d7.columns else 0
        kisa = raptor.split()[-1]
        rap_data7.append({
            'Raportör': kisa, 'Tam Ad': raptor,
            'Onay': rona, 'Düzeltme': rduz,
            'Bekleyen': rbek, 'Toplam': rtop,
            'Düzeltme Okuyan': rduz_r
        })
    rap_df7 = pd.DataFrame(rap_data7).sort_values('Toplam')

    fig3 = go.Figure()
    fig3.add_trace(go.Bar(
        name='Onay', y=rap_df7['Raportör'], x=rap_df7['Onay'],
        orientation='h', marker_color='#2E7D32',
        text=rap_df7['Onay'], textposition='inside',
        textfont={'color':'white','size':10,'family':'IBM Plex Mono'},
        hovertemplate='<b>%{y}</b><br>Onay: %{x}<extra></extra>'
    ))
    fig3.add_trace(go.Bar(
        name='Düzeltme', y=rap_df7['Raportör'], x=rap_df7['Düzeltme'],
        orientation='h', marker_color='#E65100',
        text=rap_df7['Düzeltme'], textposition='inside',
        textfont={'color':'white','size':10,'family':'IBM Plex Mono'},
        hovertemplate='<b>%{y}</b><br>Düzeltme: %{x}<extra></extra>'
    ))
    fig3.add_trace(go.Bar(
        name='Bekleyen', y=rap_df7['Raportör'], x=rap_df7['Bekleyen'],
        orientation='h', marker_color='#B0BEC5',
        text=rap_df7['Bekleyen'], textposition='inside',
        textfont={'color':'white','size':10,'family':'IBM Plex Mono'},
        hovertemplate='<b>%{y}</b><br>Bekleyen: %{x}<extra></extra>'
    ))
    fig3.add_trace(go.Bar(
        name='Düzeltme Okuyan', y=rap_df7['Raportör'], x=rap_df7['Düzeltme Okuyan'],
        orientation='h', marker_color='#C8502A', marker_opacity=0.6,
        marker_pattern_shape='/',
        text=rap_df7['Düzeltme Okuyan'], textposition='inside',
        textfont={'color':'white','size':9},
        hovertemplate='<b>%{y}</b><br>Düzeltme Okuyan (DÜZELTME R): %{x}<extra></extra>'
    ))
    fig3.update_layout(
        barmode='stack',
        title={
            'text': 'Raportör Bazında Dosya Dağılımı<br><sup style="color:#8C8880">Her raportörün atanan dosya sayısı ve karar dağılımı</sup>',
            'font': {'size': 13, 'color': '#1A1814'}, 'x': 0.5
        },
        legend={'orientation':'h','y':-0.08,'font':{'size':11}},
        margin={'t':80,'b':80,'l':20,'r':80},
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)', height=460,
        xaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı'},
        yaxis={'gridcolor':'#F0EDE8'},
        annotations=[
            dict(x=row['Toplam']+0.5, y=row['Raportör'],
                 text=f"<b>{row['Toplam']}</b>",
                 showarrow=False, xanchor='left',
                 font={'size':10,'color':'#1A1814','family':'IBM Plex Mono'})
            for _, row in rap_df7.iterrows()
        ]
    )
    st.plotly_chart(fig3, use_container_width=True)

    # ── GRAFİK 4 + 5: Kurul + Akış ───────────────────────────────────────────
    col_c, col_d = st.columns(2)

    with col_c:
        st.markdown("""<div style="padding:0 0 4px 0">
          <div style="font-size:.75rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880">KURUL BAZINDA BAŞVURU</div>
          <div style="font-size:.72rem;color:#B0BEC5;font-family:'IBM Plex Mono',monospace">Her toplantıda gelen başvuru ve karar sayıları</div>
        </div>""", unsafe_allow_html=True)
        d7['_TAR7'] = pd.to_datetime(d7['KURUL TARİHİ'], errors='coerce')
        g7 = d7[d7['_TAR7'].notna()].groupby('_TAR7').agg(
            Başvuru=('SBA NUMARASI','count'),
            Onay=('KURUL KARARI 1', lambda x:(x=='ONAY').sum()),
            Düzeltme=('KURUL KARARI 1', lambda x:(x=='DÜZELTME').sum()),
            Bekleyen=('KURUL KARARI 1', lambda x:(x=='').sum()),
        ).reset_index().sort_values('_TAR7')
        g7['Tarih'] = g7['_TAR7'].dt.strftime('%d/%m')
        g7['Onay%'] = (g7['Onay']/g7['Başvuru']*100).round(1).astype(str) + '%'

        fig4 = go.Figure()
        fig4.add_trace(go.Bar(
            name='Onay', x=g7['Tarih'], y=g7['Onay'],
            marker_color='#2E7D32',
            text=g7.apply(lambda r: f"{r['Onay']}<br>({r['Onay%']})", axis=1),
            textposition='inside', textfont={'size':9,'color':'white'},
            hovertemplate='%{x}<br>Onay: %{y}<extra></extra>'
        ))
        fig4.add_trace(go.Bar(
            name='Düzeltme', x=g7['Tarih'], y=g7['Düzeltme'],
            marker_color='#E65100',
            text=g7['Düzeltme'], textposition='inside',
            textfont={'size':9,'color':'white'},
            hovertemplate='%{x}<br>Düzeltme: %{y}<extra></extra>'
        ))
        fig4.add_trace(go.Bar(
            name='Bekleyen', x=g7['Tarih'], y=g7['Bekleyen'],
            marker_color='#B0BEC5',
            text=g7['Bekleyen'], textposition='inside',
            textfont={'size':9,'color':'white'},
            hovertemplate='%{x}<br>Bekleyen: %{y}<extra></extra>'
        ))
        fig4.update_layout(
            barmode='stack',
            legend={'orientation':'h','y':-0.18,'font':{'size':10}},
            margin={'t':20,'b':80,'l':10,'r':10},
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)', height=340,
            xaxis={'title':'Kurul Tarihi'},
            yaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı'},
            annotations=[
                dict(x=row['Tarih'], y=row['Başvuru']+1,
                     text=f"<b>{row['Başvuru']}</b>",
                     showarrow=False,
                     font={'size':10,'color':'#1A2A34','family':'IBM Plex Mono'})
                for _, row in g7.iterrows()
            ]
        )
        st.plotly_chart(fig4, use_container_width=True)

    with col_d:
        st.markdown("""<div style="padding:0 0 4px 0">
          <div style="font-size:.75rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#8C8880">KK1 → KK2 AKIŞ ORANI</div>
          <div style="font-size:.72rem;color:#B0BEC5;font-family:'IBM Plex Mono',monospace">Düzeltme alan dosyaların 2. turda hangi kararla çıktığı</div>
        </div>""", unsafe_allow_html=True)
        kk2_v7 = d7[d7['KURUL KARARI 2'].ne('')]
        akis_data7 = []
        for kar7 in ['DÜZELTME','GÖRÜŞ','KAEK','RET']:
            sub7 = kk2_v7[kk2_v7['KURUL KARARI 1']==kar7]
            if sub7.empty: continue
            tot7 = len(sub7)
            ona7 = int((sub7['KURUL KARARI 2']=='ONAY').sum())
            duz7 = int((sub7['KURUL KARARI 2']=='DÜZELTME').sum())
            dig7 = tot7 - ona7 - duz7
            akis_data7.append({
                'KK1': kar7, 'ONAY': ona7, 'DÜZELTME': duz7, 'Diğer': dig7,
                'Toplam': tot7,
                'ONAY%': round(ona7/tot7*100,1)
            })
        akis_df7 = pd.DataFrame(akis_data7)
        fig5 = go.Figure()
        fig5.add_trace(go.Bar(
            name='2.turda ONAY', x=akis_df7['KK1'], y=akis_df7['ONAY'],
            marker_color='#2E7D32',
            text=akis_df7.apply(
                lambda r: f"{r['ONAY']}<br>%{r['ONAY%']}", axis=1),
            textposition='inside', textfont={'color':'white','size':10},
            hovertemplate='<b>%{x}</b> → ONAY<br>Sayı: %{y}<extra></extra>'
        ))
        fig5.add_trace(go.Bar(
            name='2.turda DÜZELTME', x=akis_df7['KK1'], y=akis_df7['DÜZELTME'],
            marker_color='#E65100',
            text=akis_df7['DÜZELTME'], textposition='inside',
            textfont={'color':'white','size':10},
            hovertemplate='<b>%{x}</b> → DÜZELTME<br>Sayı: %{y}<extra></extra>'
        ))
        fig5.add_trace(go.Bar(
            name='Diğer', x=akis_df7['KK1'], y=akis_df7['Diğer'],
            marker_color='#B0BEC5',
            text=akis_df7['Diğer'], textposition='inside',
            textfont={'color':'white','size':10},
            hovertemplate='<b>%{x}</b> → Diğer<br>Sayı: %{y}<extra></extra>'
        ))
        fig5.update_layout(
            barmode='stack',
            legend={'orientation':'h','y':-0.18,'font':{'size':10}},
            margin={'t':20,'b':80,'l':10,'r':10},
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)', height=340,
            xaxis={'title':'1. Tur Kararı (KK1)'},
            yaxis={'gridcolor':'#F0EDE8','title':'Dosya Sayısı'},
            annotations=[
                dict(x=row['KK1'], y=row['Toplam']+0.5,
                     text=f"<b>{row['Toplam']} dosya</b>",
                     showarrow=False,
                     font={'size':9,'color':'#1A2A34','family':'IBM Plex Mono'})
                for _, row in akis_df7.iterrows()
            ]
        )
        st.plotly_chart(fig5, use_container_width=True)

# ══ TAB 9: SÜRE TAKİP (İnceleme İzni) ═══════════════════════════════════════
def _e(x):
    return _html.escape(str(x if x is not None else ""))

def _baslik(baslik, alt):
    st.markdown(f"""<div style="padding:20px 32px 4px">
      <div style="font-family:'DM Serif Display',serif;font-size:1.5rem;color:#1A1814;margin-bottom:4px">{baslik}</div>
      <div style="font-size:.82rem;color:#8C8880;font-family:'IBM Plex Mono',monospace">{alt}</div></div>""", unsafe_allow_html=True)

def _kartlar(liste):
    """liste: (sayı, etiket, renk) — renk None ise birincil kart."""
    h = f'<div style="display:grid;grid-template-columns:repeat({len(liste)},1fr);gap:14px;margin:14px 32px 20px">'
    for i,(n,l,c) in enumerate(liste):
        if c is None: h += f'<div class="card primary"><div class="card-num">{n}</div><div class="card-label">{l}</div></div>'
        else: h += f'<div class="card" style="border-top:3px solid {c}"><div class="card-num" style="color:{c}">{n}</div><div class="card-label">{l}</div></div>'
    st.markdown(h + '</div>', unsafe_allow_html=True)

def _bos(mesaj):
    st.markdown(f'<div class="panel" style="margin:0 32px 20px"><div style="padding:40px 24px;text-align:center;color:#8C8880;font-family:\'Inter\',sans-serif">{mesaj}</div></div>', unsafe_allow_html=True)

if aktif == 8:
    SURE_CLR = {
        "🔴 SÜRESİ DOLDU":  ("#FBE5E7", "#B91C1C"),
        "🟢 DEVAM EDİYOR":  ("#E3F6E8", "#146C2E"),
        "⏳ BAŞLAMADI":     ("#FFF4DA", "#92660A"),
    }
    tum9 = tum_yillar()
    d_all = tum9[(tum9["SÜRE DURUMU"].ne("")) | (tum9["İZİN UYARI"].ne(""))].copy()
    sure9 = d_all[d_all["SÜRE DURUMU"].ne("")].copy()
    dolmus9    = int((sure9["SÜRE DURUMU"] == "🔴 SÜRESİ DOLDU").sum())
    devam9     = int((sure9["SÜRE DURUMU"] == "🟢 DEVAM EDİYOR").sum())
    baslamadi9 = int((sure9["SÜRE DURUMU"] == "⏳ BAŞLAMADI").sum())
    rapor_yok9 = int((sure9["RAPOR DURUMU"] == "⚠ Süre doldu, rapor gelmedi").sum())
    uyari9     = int(d_all["İZİN UYARI"].ne("").sum())
    yakinda9   = int(((sure9["SÜRE DURUMU"] == "🟢 DEVAM EDİYOR") & (sure9["KALAN GÜN"] <= 30)).sum())
    _baslik("İnceleme İzni Süre Takibi",
            "Tüm yıllar (2023 → bugün) · yalnızca kararı ONAY olanlar · süre, uzatılmış bitişe göre hesaplanır · Excel'deki Süre Takip ile aynı mantık")
    _kartlar([(len(sure9),"Süre Takibindeki Kayıt",None),(dolmus9,"Süresi Dolmuş","#C62828"),
              (devam9,"Devam Ediyor","#2E7D32"),(baslamadi9,"Henüz Başlamadı","#92660A"),
              (rapor_yok9,"Süresi Dolmuş · Rapor Gelmedi","#B4530F"),(uyari9,"Kontrol Gereken (⚠)","#9B9490")])
    if yakinda9:
        st.markdown(f'<div style="margin:-8px 32px 12px;color:#C8502A;font-size:.85rem">⚠ {yakinda9} çalışmanın süresi 30 gün içinde doluyor.</div>', unsafe_allow_html=True)
    if sure9.empty and d_all.empty:
        _bos("Henüz hiçbir başvuruya inceleme izni tarihi girilmemiş (kararı ONAY olanlara girilir).")
    else:
        f1, f2, f3 = st.columns(3)
        yillar9 = sorted(sure9["YIL"].unique().tolist()) if len(sure9) else []
        with f1: ys = st.multiselect("Yıl", yillar9, default=yillar9, key="s9_yil")
        with f2: ds = st.selectbox("Süre durumu", ["Tümü","🔴 SÜRESİ DOLDU","🟢 DEVAM EDİYOR","⏳ BAŞLAMADI"], key="s9_dur")
        with f3: rs = st.selectbox("Sonuç raporu", ["Tümü","⚠ Süre doldu, rapor gelmedi","✔ Rapor geldi","⏳ Çalışma sürüyor"], key="s9_rap")
        v9 = sure9[sure9["YIL"].isin(ys)] if ys else sure9.iloc[0:0]
        if ds != "Tümü": v9 = v9[v9["SÜRE DURUMU"] == ds]
        if rs != "Tümü": v9 = v9[v9["RAPOR DURUMU"] == rs]
        sira9 = {"🔴 SÜRESİ DOLDU": 0, "🟢 DEVAM EDİYOR": 1, "⏳ BAŞLAMADI": 2}
        v9 = v9.assign(_sira=v9["SÜRE DURUMU"].map(sira9)).sort_values(["_sira","KALAN GÜN"], ascending=[True,True])
        rows9 = ""
        for i9, (_, s9) in enumerate(v9.iterrows(), 1):
            durum9 = s9["SÜRE DURUMU"]; bg9, fg9 = SURE_CLR.get(durum9, ("#F5F5F5","#616161"))
            k9 = s9["KALAN GÜN"]; kv = int(k9) if pd.notna(k9) else None
            if durum9 == "🔴 SÜRESİ DOLDU": kl = f"{abs(kv)} gün önce doldu"
            elif durum9 == "🟢 DEVAM EDİYOR":
                kl = f"{kv} gün kaldı" + (' <span style="color:#C8502A;font-weight:700">⚠</span>' if kv is not None and kv <= 30 else '')
            else: kl = f"{kv} gün sonra başlıyor" if kv is not None else ""
            uz = str(s9["UZATILMIŞ BİTİŞ_FMT"])
            uz_h = (_e(uz) + f' <span style="color:#8C8880">({_e(s9["UZATMA SAYISI"])} uzatma)</span>') if uz else '<span style="color:#C0BCB6">—</span>'
            rap = str(s9["RAPOR DURUMU"]); rc = "#B4530F" if rap.startswith("⚠") else ("#146C2E" if rap.startswith("✔") else "#6B6560")
            rows9 += ('<tr><td class="c-idx">'+str(i9)+'</td><td class="c-num">'+str(s9["YIL"])+'</td>'
                '<td class="c-num" style="font-weight:500">'+_e(s9["SBA NUMARASI"])+'</td>'
                '<td style="max-width:260px;white-space:normal;line-height:1.4;font-size:.85rem">'+_e(s9["ADI"])+'</td>'
                '<td style="font-size:.85rem">'+_e(s9["SORUMLUSU"])+'</td><td style="font-size:.82rem;color:#5A7A8A">'+_e(s9["BİRİMİ"])+'</td>'
                '<td class="c-num" style="font-size:.82rem">'+_e(s9["İZİN BAŞLANGIÇ_FMT"])+'</td><td class="c-num" style="font-size:.82rem">'+_e(s9["İZİN BİTİŞ_FMT"])+'</td>'
                '<td class="c-num" style="font-size:.82rem">'+uz_h+'</td><td class="c-num" style="font-size:.82rem;font-weight:600">'+_e(s9["GEÇERLİ BİTİŞ_FMT"])+'</td>'
                '<td class="c-num"><span style="background:'+bg9+';color:'+fg9+';padding:2px 8px;border-radius:4px;font-size:.78rem;font-weight:600">'+durum9+'</span></td>'
                '<td style="font-size:.8rem;color:#6B6560">'+kl+'</td><td style="font-size:.8rem;color:'+rc+'">'+_e(rap)+'</td></tr>')
        st.markdown('<div class="panel" style="margin:0 32px 20px"><div class="panel-head"><span class="panel-title">Süre Takibi — '+str(len(v9))+' çalışma</span>'
            '<span style="font-size:.72rem;color:#8C8880;font-family:\'IBM Plex Mono\',monospace">Süresi dolmuş → devam eden (en acil üstte) → henüz başlamamış</span></div>'
            '<div class="wide-wrap"><table class="styled-table"><thead><tr><th class="c-idx">#</th><th class="c-num">Yıl</th><th class="c-num">SBA No</th><th>Araştırma Adı</th>'
            '<th>Sorumlusu</th><th>Birimi</th><th class="c-num">Başlangıç</th><th class="c-num">İlk Bitiş</th><th class="c-num">Uzatılmış</th><th class="c-num">Geçerli Bitiş</th>'
            '<th class="c-num">Durum</th><th>Kalan/Geçen</th><th>Sonuç Raporu</th></tr></thead><tbody>'+rows9+'</tbody></table></div>'
            '<div class="panel-footer"><span>5 yıl sınırı yalnızca bilgidir; uzatma sayısı sınırlı değildir</span><span>⚠ 30 gün içinde dolacaklar</span></div></div>', unsafe_allow_html=True)
        cik = v9[["YIL","SBA NUMARASI","ADI","SORUMLUSU","BİRİMİ","İZİN BAŞLANGIÇ_FMT","İZİN BİTİŞ_FMT","UZATILMIŞ BİTİŞ_FMT","GEÇERLİ BİTİŞ_FMT","SÜRE DURUMU","KALAN GÜN","RAPOR DURUMU"]]
        st.download_button("⬇ Bu listeyi CSV olarak indir", cik.to_csv(index=False).encode("utf-8-sig"), "sure_takip.csv", "text/csv")
        uy = d_all[d_all["İZİN UYARI"].ne("")]
        if len(uy):
            r_u = "".join('<tr><td class="c-num">'+str(r["YIL"])+'</td><td class="c-num">'+_e(r["SBA NUMARASI"])+'</td><td>'+_e(r["SORUMLUSU"])+'</td>'
                          '<td style="color:#B91C1C;font-weight:600">'+_e(r["İZİN UYARI"])+'</td><td class="c-num">'+_e(r["GÜNCEL DURUM"])+'</td></tr>' for _, r in uy.iterrows())
            st.markdown('<div class="panel" style="margin:0 32px 20px"><div class="panel-head"><span class="panel-title">⚠ Kontrol Gereken Kayıtlar — '+str(len(uy))+'</span></div>'
                '<div class="wide-wrap"><table class="styled-table"><thead><tr><th class="c-num">Yıl</th><th class="c-num">SBA No</th><th>Sorumlusu</th><th>Uyarı</th><th class="c-num">Güncel Durum</th></tr></thead><tbody>'+r_u+'</tbody></table></div></div>', unsafe_allow_html=True)

def _fold(x):
    return str(x).replace('İ','i').replace('I','ı').lower()

_UNVAN = ["prof. dr.","doç. dr.","dr. öğr. üyesi","öğr. gör. dr.","arş. gör. dr.","arş. gör.","öğr. gör.","uzm. dr.","uzm.","dr."]
def _anahtar(q):
    k = _fold(q).strip()
    degisti = True
    while degisti:
        degisti = False
        for u in _UNVAN:
            if k.startswith(u + " "):
                k = k[len(u)+1:].strip(); degisti = True
    return k

if aktif == 9:
    _baslik("Kişi Sorgusu", "Sorumlu · yardımcı araştırmacı / tez sahibi · raportör — 2023'ten bugüne tüm yıllar")
    tumk = tum_yillar()
    q = st.text_input("Aranan kişi", placeholder="örn. Can SEZER  veya  Arş. Gör. Dr. Can SEZER", key="kisi_q")
    if len(tumk) == 0:
        _bos("Veri bulunamadı.")
    elif not q.strip():
        _bos("Bir ad yazın; kişinin hangi yıllarda kaç araştırmada yer aldığı, rolü ve araştırma listesi gelir.<br>"
             "<span style='font-size:.85rem'>Unvan yazmanız gerekmez; büyük/küçük harf fark etmez.</span>")
    else:
        key = _anahtar(q)
        fs = tumk["SORUMLUSU"].map(_fold); fy = tumk["YERİ"].map(_fold)
        fr = tumk["RAPORTÖR 1"].map(_fold) + "|" + tumk["RAPORTÖR 2"].map(_fold)
        m_s = fs.str.contains(key, regex=False); m_y = fy.str.contains(key, regex=False) & ~m_s; m_r = fr.str.contains(key, regex=False)
        sel = tumk[m_s | m_y].copy()
        sel["ROL"] = ["SORUMLU" if a else "YARDIMCI / TEZ SAHİBİ" for a in m_s[m_s | m_y]]
        _kartlar([(len(sel),"Toplam Araştırma",None),(int(m_s.sum()),"Sorumlu Olarak","#0070C0"),
                  (int(m_y.sum()),"Yardımcı / Tez Sahibi Olarak","#2E7D32"),(int(m_r.sum()),"Raportör Olarak","#92660A")])
        if len(sel) == 0 and int(m_r.sum()) == 0:
            _bos(f"“{_e(q)}” için kayıt bulunamadı. Yazımı kontrol edin (örn. yalnızca soyadı ile deneyin).")
        else:
            yt = pd.DataFrame({"Sorumlu": m_s.groupby(tumk["YIL"]).sum(), "Yardımcı / Tez sahibi": m_y.groupby(tumk["YIL"]).sum(),
                               "Raportör": m_r.groupby(tumk["YIL"]).sum()}).astype(int)
            yt["Araştırma (sorumlu+yardımcı)"] = yt["Sorumlu"] + yt["Yardımcı / Tez sahibi"]
            yt.index.name = "Yıl"
            c1, c2 = st.columns([1,1])
            with c1:
                st.markdown("**Yıllara göre**"); st.dataframe(yt, use_container_width=True)
            with c2:
                if len(sel):
                    ort = sel[sel["ROL"]=="YARDIMCI / TEZ SAHİBİ"]["SORUMLUSU"].value_counts().head(8).rename_axis("Birlikte çalıştığı sorumlu").reset_index(name="Araştırma")
                    if len(ort):
                        st.markdown("**Yardımcı olarak en çok birlikte çalıştığı sorumlular**"); st.dataframe(ort, use_container_width=True, hide_index=True)
                    bir = sel["BİRİMİ"].value_counts().head(5).rename_axis("Birim").reset_index(name="Araştırma")
                    st.markdown("**Birimler**"); st.dataframe(bir, use_container_width=True, hide_index=True)
            if len(sel):
                g1, g2 = st.columns(2)
                with g1: rolf = st.multiselect("Rol", ["SORUMLU","YARDIMCI / TEZ SAHİBİ"], default=["SORUMLU","YARDIMCI / TEZ SAHİBİ"], key="kisi_rol")
                yl = sorted(sel["YIL"].unique().tolist())
                with g2: ylf = st.multiselect("Yıl", yl, default=yl, key="kisi_yil")
                sel = sel[sel["ROL"].isin(rolf) & sel["YIL"].isin(ylf)].sort_values(["YIL","SBA NUMARASI"], ascending=[False,True])
                rr = ""
                for i9, (_, r9) in enumerate(sel.iterrows(), 1):
                    rc = "#0070C0" if r9["ROL"]=="SORUMLU" else "#2E7D32"
                    gd = G_CLR.get(r9["GÜNCEL DURUM"], ("#F5F5F5","#616161"))
                    rr += ('<tr><td class="c-idx">'+str(i9)+'</td><td class="c-num">'+str(r9["YIL"])+'</td><td class="c-num" style="font-weight:500">'+_e(r9["SBA NUMARASI"])+'</td>'
                        '<td><span style="color:'+rc+';font-weight:600;font-size:.78rem">'+_e(r9["ROL"])+'</span></td><td style="font-size:.85rem">'+_e(r9["SORUMLUSU"])+'</td>'
                        '<td style="font-size:.82rem;color:#5A7A8A">'+_e(r9["BİRİMİ"])+'</td><td style="max-width:340px;white-space:normal;line-height:1.4;font-size:.85rem">'+_e(r9["ADI"])+'</td>'
                        '<td style="font-size:.82rem">'+_e(r9["NİTELİĞİ"])+'</td><td class="c-num">'+(('<span style="background:'+gd[0]+';color:'+gd[1]+';padding:2px 8px;border-radius:4px;font-size:.75rem;font-weight:600">'+_e(r9["GÜNCEL DURUM"])+'</span>') if r9["GÜNCEL DURUM"] else '')+'</td>'
                        '<td class="c-num" style="font-size:.8rem">'+_e(r9["GEÇERLİ BİTİŞ_FMT"])+'</td><td style="font-size:.78rem">'+_e(r9["SÜRE DURUMU"])+'</td></tr>')
                st.markdown('<div class="panel" style="margin:12px 0 20px"><div class="panel-head"><span class="panel-title">Araştırmalar — '+str(len(sel))+' kayıt</span></div>'
                    '<div class="wide-wrap"><table class="styled-table"><thead><tr><th class="c-idx">#</th><th class="c-num">Yıl</th><th class="c-num">SBA No</th><th>Rol</th><th>Sorumlusu</th><th>Birimi</th>'
                    '<th>Araştırma Adı</th><th>Niteliği</th><th class="c-num">Güncel Durum</th><th class="c-num">Geçerli Bitiş</th><th>Süre</th></tr></thead><tbody>'+rr+'</tbody></table></div>'
                    '<div class="panel-footer"><span>Yardımcı araştırmacı / tez sahibi, başvuru metnindeki YERİ alanından aranır</span></div></div>', unsafe_allow_html=True)
                st.download_button("⬇ Listeyi CSV olarak indir", sel[["YIL","SBA NUMARASI","ROL","SORUMLUSU","BİRİMİ","ADI","NİTELİĞİ","GÜNCEL DURUM"]].to_csv(index=False).encode("utf-8-sig"), "kisi_sorgusu.csv", "text/csv")

if aktif == 10:
    _baslik("Yıllar — Karşılaştırma", "2023'ten bugüne başvuru sayıları, nitelik dağılımı, birim ve araştırmacı yükü")
    ty = tum_yillar()
    ty = ty[ty["YIL"] > 0]
    if ty.empty:
        _bos("Karşılaştırma için veri yok.")
    else:
        yil_say = ty.groupby("YIL").size()
        _kartlar([(int(n), f"{int(y)} · Başvuru", None if i == len(yil_say)-1 else "#5A7A8A") for i,(y,n) in enumerate(yil_say.items())])
        c1, c2 = st.columns(2)
        with c1:
            fig = px.bar(yil_say.reset_index(name="Başvuru"), x="YIL", y="Başvuru", text="Başvuru", title="Yıllara göre başvuru sayısı")
            fig.update_xaxes(type="category"); fig.update_traces(marker_color="#C8502A"); st.plotly_chart(fig, use_container_width=True)
        with c2:
            nt = ty.groupby(["YIL","NİTELİĞİ"]).size().reset_index(name="Adet")
            fig = px.bar(nt, x="YIL", y="Adet", color="NİTELİĞİ", title="Nitelik dağılımı", barmode="stack")
            fig.update_xaxes(type="category"); st.plotly_chart(fig, use_container_width=True)
        kd = ty[ty["GÜNCEL DURUM"].ne("")]
        if len(kd):
            kp = kd.pivot_table(index="GÜNCEL DURUM", columns="YIL", values="SBA NUMARASI", aggfunc="count", fill_value=0)
            st.markdown("**Güncel karar dağılımı** (karar bilgisi bulunan yıllar)"); st.dataframe(kp, use_container_width=True)
        d1, d2 = st.columns(2)
        with d1:
            bp = ty[ty["BİRİMİ"].ne("")].pivot_table(index="BİRİMİ", columns="YIL", values="SBA NUMARASI", aggfunc="count", fill_value=0)
            bp["Toplam"] = bp.sum(axis=1); st.markdown("**En çok başvuran birimler**"); st.dataframe(bp.sort_values("Toplam", ascending=False).head(25), use_container_width=True)
        with d2:
            sp = ty[ty["SORUMLUSU"].ne("")].pivot_table(index="SORUMLUSU", columns="YIL", values="SBA NUMARASI", aggfunc="count", fill_value=0)
            sp["Toplam"] = sp.sum(axis=1); st.markdown("**En çok başvuran sorumlu araştırmacılar**"); st.dataframe(sp.sort_values("Toplam", ascending=False).head(25), use_container_width=True)
        st.caption("Not: Birim adları yıllar arasında farklı yazılmışsa ayrı satırlar olarak görünür.")

# ══ TAB 12: KURUL DAĞILIMI (anabilim dalı / birim bazında) ═══════════════════
if aktif == 11:
    _baslik("Kurul Dağılımı — Anabilim Dalı / Birim Bazında",
            "Seçilen kurul tarihinde hangi birim kaç başvuru yapmış · bu yıl + önceki yıllar (kurul tarihi bulunan kayıtlar)")
    kd = tum_yillar()
    def _tarih_coz(seri):
        a = seri.astype(str).str.strip()
        iso = pd.to_datetime(a.where(a.str.match(r"^\d{4}-\d{2}-\d{2}")).str[:10], format="%Y-%m-%d", errors="coerce")
        tr = pd.to_datetime(a.where(a.str.match(r"^\d{2}[/.]\d{2}[/.]\d{4}")).str.replace(".", "/", regex=False),
                            format="%d/%m/%Y", errors="coerce")
        return iso.fillna(tr)
    kd["_KT"] = _tarih_coz(kd["KURUL TARİHİ"])
    kd = kd[kd["_KT"].notna()].copy()
    kd["BİRİM"] = kd["BİRİMİ"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip().replace("", "(birim yazılmamış)")
    def _nit(x):
        x = str(x).lower()
        if x.startswith("bireysel"): return "Bireysel"
        if x.startswith("uzmanl"): return "Uzmanlık tezi"
        if x.startswith("yüksek lisans"): return "Y.Lisans tezi"
        if x.startswith("doktora"): return "Doktora"
        return "Diğer"
    kd["NİT"] = kd["NİTELİĞİ"].map(_nit)
    NITS = ["Bireysel", "Uzmanlık tezi", "Y.Lisans tezi", "Doktora", "Diğer"]
    if kd.empty:
        _bos("Kurul tarihi girilmiş başvuru bulunamadı.")
    else:
        tarihler_kd = sorted(kd["_KT"].unique(), reverse=True)
        etiketler = [pd.Timestamp(t).strftime("%d.%m.%Y") for t in tarihler_kd]
        TUMU = "Tüm kurullar (tarih sütunlu)"
        kc1, kc2 = st.columns([1, 3])
        with kc1:
            secim = st.selectbox("Kurul tarihi", [TUMU] + etiketler, index=1, key="kd_tarih")
        if secim == TUMU:
            tablo = pd.crosstab(kd["BİRİM"], kd["_KT"].dt.strftime("%d.%m.%Y"))
            tablo = tablo[[e for e in reversed(etiketler)]]
            tablo.insert(0, "TOPLAM", tablo.sum(axis=1))
            tablo = tablo.sort_values("TOPLAM", ascending=False)
            top_say, alt = int(tablo["TOPLAM"].sum()), len(etiketler)
            kart_ek = (alt, f"Kurul sayısı")
        else:
            alt_df = kd[kd["_KT"].dt.strftime("%d.%m.%Y") == secim]
            tablo = pd.crosstab(alt_df["BİRİM"], alt_df["NİT"]).reindex(columns=NITS, fill_value=0)
            tablo.insert(0, "TOPLAM", tablo.sum(axis=1))
            tablo = tablo.sort_values("TOPLAM", ascending=False)
            top_say = int(tablo["TOPLAM"].sum())
            kart_ek = (int(alt_df["NİT"].eq("Bireysel").sum()), "Bireysel araştırma")
        tablo.index.name = "Birim / Anabilim Dalı"
        _kartlar([(top_say, "Toplam başvuru", None), (len(tablo), "Birim sayısı", "#2D6A8A"), (kart_ek[0], kart_ek[1], "#C8502A")])
        genel = tablo.sum(numeric_only=True).to_frame().T
        genel.index = ["GENEL TOPLAM"]
        gosterim = pd.concat([genel, tablo])
        st.dataframe(gosterim, use_container_width=True, height=min(720, 38 + 35 * len(gosterim)))
        if secim != TUMU:
            top15 = tablo.head(15).reset_index()
            fig = px.bar(top15.melt(id_vars="Birim / Anabilim Dalı", value_vars=NITS, var_name="Nitelik", value_name="Adet"),
                         y="Birim / Anabilim Dalı", x="Adet", color="Nitelik", orientation="h",
                         title=f"{secim} kurulu — en çok başvuru yapan birimler")
            fig.update_yaxes(autorange="reversed"); st.plotly_chart(fig, use_container_width=True)
        st.download_button("⬇ Tabloyu indir (CSV)", gosterim.reset_index().to_csv(index=False, sep=";").encode("utf-8-sig"),
                           file_name=f"kurul_dagilimi_{secim[:10].replace('.', '-') if secim != TUMU else 'tum_kurullar'}.csv",
                           mime="text/csv")
        st.caption("Not: Birim adları yazıldığı gibi sayılır; aynı anabilim dalı farklı yazılmışsa ayrı satır görünür.")

# ── FOOTER ────────────────────────────────────────────────────────────────────
st.markdown(f"""
<div class="footer">
  <b>Mahsuni TÜRKATAR</b> &nbsp;·&nbsp; Hacettepe Üniversitesi &nbsp;·&nbsp;
  Sağlık Bilimleri Araştırma Etik Kurulu &nbsp;·&nbsp; {son_tarih}
</div>""", unsafe_allow_html=True)

st.markdown('</div>', unsafe_allow_html=True)

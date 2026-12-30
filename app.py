"""INPERTEK multi-master read-only commission optimizer. No Supabase required."""
import html, os, tempfile
from datetime import datetime, timedelta, timezone
from io import BytesIO
import pandas as pd
import streamlit as st
import xlsxwriter
from functools import partial
from engine import db_connect, sync_many, analyze, MODES, is_postgres, storage_label, delete_run, delete_master, delete_all, PARSER_VERSION, MIN_PCT, LOSS_TOLERANCE_PCT, import_ads_file, load_ads_rules, list_ads_files, delete_ads_file, apply_ads, guess_store, ADS_STORES, ads_table_info, import_ads_table_file

st.set_page_config(page_title='INPERTEK | Affiliate Optimizer V5.3',page_icon='📈',layout='wide')

# Application visual shell: premium, restrained dark-light hybrid.
st.markdown("""
<style>
/* V5.7 BENGKEL PRESISI - TAMPILAN SAJA. Warna dasar diatur di .streamlit/config.toml */
@import url('https://fonts.googleapis.com/css2?family=Archivo:wdth,wght@62..125,400..800&display=swap');
:root{
  --steel:#EDF0F2; --plate:#FFFFFF; --plate-2:#F6F8F9; --edge:#D3DAE0; --edge-soft:#E3E8EC;
  --graphite:#1C252C; --iron:#5B6770; --dim:#8A96A0;
  --amber:#E5A100; --amber-ink:#5A3E00; --teal:#0E7C7B; --signal:#C8372D; --rust:#D98E04;
  --console:#1F282F; --console-2:#2A353E; --console-edge:#3A4751; --console-ink:#E8EDF1; --console-dim:#B4C0C9;
  --ruler:repeating-linear-gradient(90deg,var(--graphite) 0 1px,transparent 1px 12px);
}
html, body, [data-testid="stApp"] { font-family:'Archivo',sans-serif; }
[data-testid="stApp"] { background:var(--steel); }
[data-testid="stHeader"] { background:transparent; }
[data-testid="stMainBlockContainer"] { max-width:1480px; padding-top:2.2rem; padding-bottom:4rem; }
[data-testid="stMain"] h2, [data-testid="stMain"] h3 { font-family:'Archivo',sans-serif; font-stretch:118%; font-weight:700; letter-spacing:-.005em; font-size:1.12rem!important; color:var(--graphite); }
[data-testid="stMain"] [data-testid="stCaptionContainer"] p { color:var(--iron)!important; }
::selection { background:rgba(229,161,0,.35); }
.num, [data-testid="stMetricValue"], .stat b { font-variant-numeric:tabular-nums; }

/* Sidebar: panel kendali mesin */
[data-testid="stSidebar"] { border-right:1px solid var(--console-edge); }
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p { color:var(--console-ink); font-weight:600; }
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p { color:var(--console-dim)!important; }
[data-testid="stSidebar"] hr { border-color:var(--console-edge); margin:1.2rem 0; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background:var(--console-2); border:1px dashed #56646F; border-radius:8px; }
.brand { display:flex; align-items:center; gap:12px; margin:.1rem 0 .5rem; }
.brand-mark { width:30px; height:30px; border-radius:5px; flex:none; background:var(--amber);
  background-image:repeating-linear-gradient(135deg,transparent 0 6px,rgba(28,37,44,.85) 6px 10px); box-shadow:inset 0 0 0 2px var(--amber); }
.brand-name { font-family:'Archivo',sans-serif; font-stretch:125%; font-weight:800; font-size:15px; color:#fff; line-height:1.1; letter-spacing:.02em; }
.brand-sub { font-size:12px; color:var(--console-dim); margin-top:2px; }
.store { display:flex; align-items:center; gap:8px; font-size:12px; font-weight:600; padding:5px 10px; border-radius:4px; margin:.2rem 0 0; width:fit-content; }
.store i { width:7px; height:7px; border-radius:50%; display:inline-block; }
.store.ok { color:#7FD8D6; background:rgba(14,124,123,.18); border:1px solid rgba(127,216,214,.35); }
.store.ok i { background:#7FD8D6; }
.store.temp { color:#F5C451; background:rgba(229,161,0,.14); border:1px solid rgba(245,196,81,.35); }
.store.temp i { background:#F5C451; }
.step { display:flex; align-items:center; gap:10px; margin:.4rem 0 .7rem; }
.step-n { width:24px; height:24px; border-radius:4px; background:var(--amber); color:var(--graphite); font:800 12px 'Archivo',sans-serif; display:grid; place-items:center; flex:none; }
.step-t { font-weight:700; font-size:15px; color:var(--console-ink); font-stretch:112%; }

/* Hero: judul + penggaris */
.hero { display:grid; grid-template-columns:minmax(0,1.5fr) minmax(0,1fr); gap:24px 48px; align-items:end; margin:0 0 30px; }
.hero h1 { font-family:'Archivo',sans-serif!important; font-stretch:125%; font-weight:800!important; font-size:clamp(26px,3vw,42px)!important; line-height:1.02!important; letter-spacing:-.015em; color:var(--graphite)!important; margin:0!important; padding:0!important; }
.hero h1 em { font-style:normal; color:var(--teal); }
.hero p { color:var(--iron); font-size:14.5px; line-height:1.65; max-width:62ch; margin:0 0 4px; }
.hero-line { grid-column:1 / -1; height:14px; position:relative; border-top:3px solid var(--graphite);
  background:linear-gradient(var(--steel),var(--steel)) 0 0/100% 0, repeating-linear-gradient(90deg,var(--graphite) 0 1px,transparent 1px 60px) 0 0/100% 10px no-repeat, var(--ruler) 0 0/100% 5px no-repeat;
  transform-origin:left; animation:draw .9s cubic-bezier(.2,.7,.1,1) both; }
.hero-line::after { content:''; position:absolute; left:0; top:-3px; width:120px; height:3px; background:var(--amber); }
@keyframes draw { from { clip-path:inset(0 100% 0 0); } to { clip-path:inset(0 0 0 0); } }

/* Panel ringkasan */
.deck { background:var(--plate); border:1px solid var(--edge); border-radius:8px; padding:24px 28px 22px; margin:8px 0 28px; }
.deck-head { display:flex; justify-content:space-between; align-items:baseline; gap:16px; flex-wrap:wrap; margin-bottom:20px; }
.deck-title { font-stretch:118%; font-weight:700; font-size:16px; color:var(--graphite); }
.deck-note { font-size:12.5px; color:var(--iron); }
.stats { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:0; margin-bottom:22px; }
.stat { padding:2px 22px; border-left:1px solid var(--edge-soft); }
.stat:first-child { padding-left:0; border-left:0; }
.stat b { display:block; font-stretch:125%; font-weight:800; font-size:clamp(24px,2.5vw,36px); color:var(--graphite); letter-spacing:-.02em; line-height:1.1; }
.stat span { font-size:13px; color:var(--iron); }
.stat.hot b { color:var(--teal); }
.stat.warn b { color:var(--rust); }
.band { display:flex; height:16px; border-radius:2px; overflow:hidden; background:var(--edge-soft); gap:2px; position:relative; }
.band i { display:block; height:100%; min-width:3px; }
.band-scale { height:7px; margin-top:4px; background:var(--ruler); opacity:.35; }
.legend { display:flex; flex-wrap:wrap; gap:8px 22px; margin:12px 0 0; padding:0; list-style:none; }
.legend li { display:flex; align-items:center; gap:8px; font-size:13px; color:var(--iron); }
.legend li i { width:10px; height:10px; border-radius:2px; display:inline-block; }
.legend li b { color:var(--graphite); font-variant-numeric:tabular-nums; }

/* Tab: garis bawah, penanda aktif kuning */
[data-testid="stTabs"] [role="tablist"] { gap:2px; background:transparent; border:0; border-bottom:2px solid var(--edge); border-radius:0; padding:0; overflow-x:auto; box-shadow:none; }
[data-testid="stTabs"] [role="tab"] { border-radius:0; min-height:42px; padding:0 16px; white-space:nowrap; color:var(--iron); display:flex; align-items:center; border:0; background:transparent; margin-bottom:-2px; border-bottom:3px solid transparent; }
[data-testid="stTabs"] [role="tab"] p { font-weight:700; font-size:13.5px; color:inherit; }
[data-testid="stTabs"] [role="tab"]:hover { color:var(--graphite); background:rgba(28,37,44,.04); }
[data-testid="stTabs"] [role="tab"][aria-selected="true"] { color:var(--graphite); border-bottom-color:var(--amber); background:transparent; box-shadow:none; }
[data-testid="stTabs"] .react-aria-SelectionIndicator, [data-testid="stTabs"] [role="tablist"]::after { display:none; }
[data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"] { display:none; }
[data-testid="stTabs"] [role="tabpanel"] { padding-top:1.2rem; }

/* Komponen */
[data-testid="stMultiSelectTagsContainer"] > span > span, [data-testid="stMultiSelectTagsContainer"] > span > span * { color:var(--graphite)!important; }
[data-baseweb="tag"] { color:var(--graphite)!important; }
[data-baseweb="tag"] span, [data-baseweb="tag"] svg { color:var(--graphite)!important; fill:var(--graphite)!important; }
[data-testid="stMetric"] { background:var(--plate); border:1px solid var(--edge); border-left:4px solid var(--teal); border-radius:6px; padding:14px 18px; }
[data-testid="stMetricValue"] { font-stretch:125%; font-weight:800; color:var(--graphite); }
[data-testid="stDataFrame"] { border:1px solid var(--edge); border-radius:6px; overflow:hidden; background:var(--plate); }
[data-testid="stMain"] [data-testid="stExpander"] { border:1px solid var(--edge); border-radius:6px; background:var(--plate); }
[data-testid="stAlert"] { border-radius:6px; }
.stButton button[kind="primary"] { background:var(--amber); border:1px solid #C98D00; color:var(--graphite); font-weight:800; letter-spacing:.01em; }
.stButton button[kind="primary"]:hover { background:#F2B11A; color:var(--graphite); border-color:#C98D00; }
.stButton button[kind="primary"]:disabled { background:var(--console-2); color:var(--console-dim); border-color:var(--console-edge); }
[class*="st-key-del_btn"] button { background:var(--signal)!important; color:#fff!important; border-color:#A82C23!important; }
[class*="st-key-del_btn"] button:disabled { background:#E3E8EC!important; color:var(--dim)!important; }
[data-testid="stDownloadButton"] button { border:1px solid var(--graphite); background:var(--plate); color:var(--graphite); font-weight:700; border-radius:6px; }
[data-testid="stDownloadButton"] button:hover { background:var(--graphite); color:#fff; border-color:var(--graphite); }
button:focus-visible, [role="tab"]:focus-visible { outline:2px solid var(--teal)!important; outline-offset:2px; }

@media (max-width:900px) {
  .hero { grid-template-columns:1fr; gap:16px; }
  .stats { grid-template-columns:repeat(2,minmax(0,1fr)); row-gap:18px; }
  .stat:nth-child(3) { padding-left:0; border-left:0; }
  .deck { padding:20px; }
}
@media (prefers-reduced-motion:reduce) { .hero-line { animation:none; } }
</style>
""",unsafe_allow_html=True)

def resolve_db():
    """DATABASE_URL (Streamlit Secrets / env) -> Postgres permanen; jika kosong -> SQLite sementara."""
    url=None
    try:url=st.secrets.get('DATABASE_URL')
    except Exception:url=None
    url=url or os.environ.get('DATABASE_URL')
    return url.strip() if url else os.path.join(os.path.dirname(__file__),'optimizer_v5.sqlite')
DB=resolve_db();PERSISTENT=is_postgres(DB)
WIB=timezone(timedelta(hours=7))

def wib(ts):
    try:return datetime.fromisoformat(str(ts)).astimezone(WIB).strftime('%d %b %Y, %H:%M WIB')
    except Exception:return str(ts)

# Snapshot (run) tidak pernah berubah setelah disimpan, jadi aman di-cache berdasarkan run_id.
@st.cache_data(show_spinner=False,max_entries=16)
def load_items(db,ids):
    con=db_connect(db)
    try:
        q=','.join('?' for _ in ids)
        return con.query_df(f'SELECT i.*, m.source_name AS master_name FROM items i JOIN masters m ON m.master_id=i.master_id WHERE i.run_id IN ({q})',list(ids))
    finally:con.close()

@st.cache_data(show_spinner=False,max_entries=16)
def load_history(db,master_ids,latest_run):
    con=db_connect(db)
    try:
        q=','.join('?' for _ in master_ids)
        runs=con.query_df(f'SELECT r.*, m.source_name AS master_name FROM runs r JOIN masters m ON m.master_id=r.master_id WHERE r.master_id IN ({q}) ORDER BY r.run_id DESC',list(master_ids))
        changes=con.query_df(f'SELECT * FROM changes WHERE master_id IN ({q}) ORDER BY run_id DESC',list(master_ids))
        return runs,changes
    finally:con.close()

MONEY=['HARGA JUAL (RP)','HPP (RP)','BIAYA ADS AWAL (RP)','MARGIN MASTER (RP)','PENYESUAIAN ADS (RP)','MARGIN DIPAKAI (RP)','MARGIN SEBELUM KOMISI (RP)','BIAYA KOMISI USULAN (RP)','SISA MARGIN USULAN (RP)','SELISIH MARGIN - KOMISI (RP)']
GUIDE={
'MASTER':'File master yang menjadi asal produk.','SHEET':'Worksheet hijau tempat data berasal.','BARIS':'Nomor baris pada worksheet asli.',
'MARKETPLACE':'TOKOPEDIA mencakup TikTok Shop sesuai keputusan internal.','SKU':'Kode produk di master.','NAMA PRODUK':'Nama asli pada master.',
'HARGA JUAL (RP)':'Harga jual pada blok marketplace.', 'HPP (RP)':'Harga pokok dari master.',
'KOMISI AWAL / ADS (%)':'Acuan komisi awal = ADS % di master (atau ADS % kategori baru bila SKU ada di file kategori ADS Shopee). Kolom AFF tidak dipakai.', 'BIAYA ADS AWAL (RP)':'Nominal ADS di master (harga jual × ADS %), dipakai sebagai acuan biaya komisi awal.',
'MARGIN MASTER (RP)':'L/R menurut master.', 'MARGIN SEBELUM KOMISI (RP)':'Margin dipakai + nominal ADS. Ruang yang tersedia untuk komisi affiliate.',
'BATAS KOMISI (%)':'Komisi tertinggi yang membuat sisa margin tetap ≥ jarak aman × komisi (1x / 1,25x / 1,5x / 2x sesuai mode). Usulan = batas ini dibulatkan ke bawah, paling kecil 2% (komisi minimum) selama rugi per unit tidak lebih dari batas rugi di sidebar; bila 2% tidak muat, dipakai 1%. Nonaktif hanya untuk produk yang margin sebelum affiliate-nya sudah minus.', 'PORSI AFFILIATE DARI MARGIN (%)':'Bagian margin sebelum affiliate yang dibayarkan ke affiliate dengan komisi usulan.', 'KOMISI USULAN (%)':'Persentase baru yang direkomendasikan.',
'BIAYA KOMISI USULAN (RP)':'Harga jual dikali persentase baru (asumsi basis = harga jual).',
'SISA MARGIN USULAN (RP)':'Margin sebelum affiliate dikurangi biaya komisi baru.', 'SELISIH MARGIN - KOMISI (RP)':'Sisa margin dikurangi biaya komisi baru.',
'PERUBAHAN KOMISI (POIN %)':'Selisih tarif usulan dengan tarif awal, dalam poin persentase.','RASIO MARGIN / KOMISI':'Rasio sisa margin terhadap biaya affiliate usulan; untuk standar minimal 1.','STATUS':'Naik/turun/tetap/nonaktif/validasi/peluang khusus sesuai perhitungan.', 'VALIDASI':'OK berarti data lolos pemeriksaan dasar, bukan verifikasi batas resmi marketplace.',
'ALASAN':'Pertimbangan sistem untuk tindakan terhadap SKU.',
'KATEGORI ADS MASTER':'Kategori ADS yang tertulis di master (mis. RYU A).','ADS MASTER (%)':'ADS % yang dipakai master saat menghitung L/R.',
'KATEGORI ADS BARU':'Kategori ADS dari file kategori ADS yang di-upload (khusus Shopee). Kosong = tidak ada perubahan. Bila SKU ada di beberapa toko, dipakai yang ADS %-nya terbesar.','KATEGORI ADS PER TOKO':'Kategori ADS dan ADS % SKU ini di tiap toko Shopee yang file-nya di-upload.','ADS BARU (%)':'ADS % kategori baru menurut tabel KATEGORI ADS (sama dengan rumus master).',
'PENYESUAIAN ADS (RP)':'Harga jual × (ADS % master − ADS % baru). Negatif = margin berkurang karena ADS naik.','MARGIN DIPAKAI (RP)':'L/R master + penyesuaian ADS. Angka inilah yang dipakai menghitung komisi.', 'SEL YANG PERLU DICEK':'Alamat sel di master yang kosong, bernilai 0, atau error sehingga baris tidak bisa dianalisis.'}

def rupiah(v):
    try:
        if pd.isna(v):return '-'
        n=float(v);return ('-Rp' if n<0 else 'Rp')+f'{abs(n):,.0f}'.replace(',','.')
    except (ValueError,TypeError):return '-'

# --- Tampilan saja: komponen visual tanpa logika bisnis ---
STATUS_STYLE=[('NAIK','Naik','#0E7C7B'),('TETAP','Tetap','#7A8A96'),('TURUNKAN','Turunkan','#D98E04'),
              ('PELUANG KHUSUS - REVIEW','Peluang khusus','#2F6FB0'),('REVIEW NONAKTIF','Review nonaktif','#C8372D'),('VALIDASI DATA','Validasi data','#B7C0C7')]

def step_header(n,title):
    st.markdown(f'<div class="step"><span class="step-n">{n}</span><span class="step-t">{html.escape(title)}</span></div>',unsafe_allow_html=True)

def render_deck(master_count,df):
    total=len(df);counts=df['STATUS'].value_counts()
    known=[(k,label,color,int(counts.get(k,0))) for k,label,color in STATUS_STYLE]
    other=total-sum(c for *_,c in known)
    if other>0:known.append(('LAINNYA','Lainnya','#D3DAE0',other))
    seg=''.join(f'<i style="flex:{c};background:{color}" title="{html.escape(label)}: {c}"></i>' for _,label,color,c in known if c>0)
    leg=''.join(f'<li><i style="background:{color}"></i>{html.escape(label)} <b>{c:,}</b></li>'.replace(',','.') for _,label,color,c in known if c>0)
    naik=int(counts.get('NAIK',0));issues=int((df['VALIDASI']!='OK').sum())
    def fmt(v):return f'{v:,}'.replace(',','.')
    st.markdown(f'''<section class="deck" aria-label="Ringkasan rekomendasi">
<div class="deck-head"><div class="deck-title">Sebaran rekomendasi</div><div class="deck-note">Sebaran status untuk {fmt(total)} baris marketplace sesuai filter</div></div>
<div class="stats">
<div class="stat"><b>{fmt(master_count)}</b><span>master dipilih</span></div>
<div class="stat"><b>{fmt(total)}</b><span>baris marketplace</span></div>
<div class="stat hot"><b>{fmt(naik)}</b><span>kandidat naik</span></div>
<div class="stat{' warn' if issues else ''}"><b>{fmt(issues)}</b><span>perlu validasi</span></div>
</div>
<div class="band" role="img" aria-label="Distribusi status rekomendasi">{seg}</div><div class="band-scale" aria-hidden="true"></div>
<ul class="legend">{leg}</ul>
</section>''',unsafe_allow_html=True)

def prepare_export(df,mode='EKSTREM',min_profit=0.0,loss_tol=LOSS_TOLERANCE_PCT):
    """Bangun file Excel review dengan RUMUS. Kolom KOMISI USULAN (%) (kuning) bisa diubah; biaya komisi, sisa margin,
    selisih, porsi, rasio, status, dan cek margin ikut terhitung ulang di Excel dengan rumus yang sama seperti program.
    Dipanggil hanya saat tombol download diklik."""
    from xlsxwriter.utility import xl_col_to_name
    k=MODES[mode]
    file=BytesIO()
    wb=xlsxwriter.Workbook(file,{'in_memory':True,'nan_inf_to_errors':True,'strings_to_numbers':False,'strings_to_formulas':False,'strings_to_urls':False})
    head=wb.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#17365D','font_name':'Calibri','font_size':10,'valign':'vcenter','text_wrap':True})
    head_in=wb.add_format({'bold':True,'font_color':'#000000','bg_color':'#FFD966','font_name':'Calibri','font_size':10,'valign':'vcenter','text_wrap':True})
    head_f=wb.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#2E75B6','font_name':'Calibri','font_size':10,'valign':'vcenter','text_wrap':True})
    money=wb.add_format({'num_format':'"Rp" #,##0;[Red]-"Rp" #,##0;"Rp" 0'})
    pct=wb.add_format({'num_format':'0.00"%"'})
    pct_in=wb.add_format({'num_format':'0.00"%"','bg_color':'#FFF2CC','border':1,'border_color':'#BF9000','locked':False})
    ratio=wb.add_format({'num_format':'0.00"x"'})
    bold=wb.add_format({'bold':True})
    inp=wb.add_format({'bg_color':'#FFF2CC','border':1,'border_color':'#BF9000','locked':False})
    inp_money=wb.add_format({'bg_color':'#FFF2CC','border':1,'border_color':'#BF9000','num_format':'"Rp" #,##0'})
    good=wb.add_format({'bg_color':'#E2EFDA','font_color':'#375623'});warnf=wb.add_format({'bg_color':'#FCE4D6','font_color':'#843C0C'})
    badf=wb.add_format({'bg_color':'#F8CBAD','font_color':'#9C0006','bold':True})

    # --- PANDUAN + angka kebijakan yang dipakai rumus (bisa diubah di sini)
    info=wb.add_worksheet('PANDUAN')
    info.write(0,0,'INPERTEK AFFILIATE OPTIMIZER V6.0 - REVIEW INTERNAL (DENGAN RUMUS)',head);info.write(0,1,'',head)
    guide=[
        ['CARA PAKAI','Ubah angka di kolom kuning KOMISI USULAN (%) pada sheet REKOMENDASI atau KANDIDAT_REVIEW. Kolom biru (biaya komisi, sisa margin, selisih, porsi, rasio, status setelah diubah, cek margin) dan sheet RINGKASAN ikut berubah otomatis.'],
        ['SARAN SISTEM','Kolom KOMISI SARAN SISTEM (%) menyimpan usulan asli dari dashboard sebagai pembanding; kolom ini tidak ikut berubah.'],
        ['RUMUS','Biaya komisi = harga jual x komisi / 100. Sisa margin = margin sebelum affiliate - biaya komisi. Margin sebelum komisi = margin dipakai (L/R master, sudah disesuaikan kategori ADS bila ada) + nominal ADS (acuan komisi awal; kolom AFF tidak dipakai).'],
        ['CEK MARGIN','AMAN = sisa margin >= jarak aman x biaya komisi dan >= margin minimum. TERLALU DEKAT = sisa margin masih positif tetapi kurang dari jarak aman. RUGI KECIL (DALAM BATAS) = rugi per unit tidak lebih dari batas rugi (dipakai untuk komisi minimum 2%). RUGI = melebihi batas rugi. Produk dengan margin awal positif tetap aktif minimal 1%; nonaktif hanya bila margin sudah minus dari awal.'],
        ['SUMBER','Snapshot master diunggah; master asli tidak diubah'],
        ['PERINGATAN','BUKAN TEMPLATE UPLOAD RESMI MARKETPLACE'],
        ['DUPLIKAT','SKU berulang antar master / sheet ditahan dari daftar kandidat'],
    ]
    for i,row in enumerate(guide,1):info.write_row(i,0,row)
    pr=len(guide)+2
    info.write(pr,0,'ANGKA KEBIJAKAN (boleh diubah)',bold)
    info.write(pr+1,0,'JARAK AMAN (x komisi)');info.write_number(pr+1,1,k,inp);info.write(pr+1,2,f'Mode {mode}. Ekstrem 1 / Agresif 1,25 / Seimbang 1,5 / Konservatif 2')
    info.write(pr+2,0,'MARGIN MINIMUM (Rp)');info.write_number(pr+2,1,float(min_profit),inp_money)
    info.write(pr+3,0,'BATAS RUGI (% harga)');info.write_number(pr+3,1,float(loss_tol),inp);info.write(pr+3,2,f'Untuk komisi minimum {MIN_PCT}%: rugi per unit sampai batas ini masih diterima')
    wb.define_name('JARAK_AMAN',f'=PANDUAN!$B${pr+2}');wb.define_name('MARGIN_MINIMUM',f'=PANDUAN!$B${pr+3}');wb.define_name('BATAS_RUGI',f'=PANDUAN!$B${pr+4}')
    info.set_column(0,0,30);info.set_column(1,1,120,wb.add_format({'text_wrap':True,'valign':'top'}));info.set_column(2,2,45);info.set_row(0,27);info.hide_gridlines(2)

    rs=wb.add_worksheet('RINGKASAN')   # diisi setelah sheet data dibuat (rumusnya merujuk ke sana)
    cand=df[(df['STATUS'].isin(['NAIK','TURUNKAN'])) & (df['VALIDASI']=='OK') & (~df['DUPLIKAT LINTAS MASTER']) & (df['KOMISI USULAN (%)']>0)]
    FORMULA_COLS=['MARGIN SEBELUM KOMISI (RP)','PERUBAHAN KOMISI (POIN %)','BIAYA KOMISI USULAN (RP)','SISA MARGIN USULAN (RP)','SELISIH MARGIN - KOMISI (RP)','PORSI AFFILIATE DARI MARGIN (%)','RASIO MARGIN / KOMISI','STATUS SETELAH DIUBAH','CEK MARGIN']
    sheet_cols={}
    for title,sub in [('REKOMENDASI',df),('KANDIDAT_REVIEW',cand)]:
        ws=wb.add_worksheet(title)
        base=[c for c in sub.columns if c!='DUPLIKAT LINTAS MASTER']
        fields=[]
        for c in base:
            if c=='KOMISI USULAN (%)':fields.append('KOMISI SARAN SISTEM (%)')
            fields.append(c)
            if c=='RASIO MARGIN / KOMISI':fields+=['STATUS SETELAH DIUBAH','CEK MARGIN']
        col={c:j for j,c in enumerate(fields)};L={c:xl_col_to_name(j) for c,j in col.items()}
        sheet_cols[title]=(L,len(sub))
        for j,c in enumerate(fields):
            ws.write(0,j,c,head_in if c=='KOMISI USULAN (%)' else (head_f if c in FORMULA_COLS else head))
            fmt=pct_in if c=='KOMISI USULAN (%)' else (ratio if c=='RASIO MARGIN / KOMISI' else (money if c in MONEY else (pct if c.endswith('(%)') else None)))
            ws.set_column(j,j,55 if c in ('NAMA PRODUK','ALASAN') else (16 if c in FORMULA_COLS or c.endswith('(%)') else 22),fmt)
        ws.set_row(0,42)
        recs=sub.assign(**{'KOMISI SARAN SISTEM (%)':sub['KOMISI USULAN (%)']}).reindex(columns=fields)
        recs=recs.astype(object).where(recs.notna(),None)
        for i,vals in enumerate(recs.itertuples(index=False,name=None),1):
            row=dict(zip(fields,vals));n=i+1
            formula_row=row.get('VALIDASI')=='OK' and row.get('MARGIN SEBELUM KOMISI (RP)') is not None and row.get('HARGA JUAL (RP)')
            for j,c in enumerate(fields):
                if formula_row and c in FORMULA_COLS:continue
                v=row[c]
                if c in ('STATUS SETELAH DIUBAH','CEK MARGIN'):v=None
                if v is None:ws.write_blank(i,j,None)
                else:ws.write(i,j,v)
            if not formula_row:continue
            U=f"{L['KOMISI USULAN (%)']}{n}";P=f"{L['HARGA JUAL (RP)']}{n}";OP=f"{L['KOMISI AWAL / ADS (%)']}{n}";OF=f"{L['BIAYA ADS AWAL (RP)']}{n}"
            MD=f"{L['MARGIN DIPAKAI (RP)']}{n}";MB=f"{L['MARGIN SEBELUM KOMISI (RP)']}{n}";BI=f"{L['BIAYA KOMISI USULAN (RP)']}{n}";SI=f"{L['SISA MARGIN USULAN (RP)']}{n}"
            # nilai awal (tampil sebelum Excel menghitung ulang) = hasil program
            price=float(row['HARGA JUAL (RP)']);before=float(row['MARGIN SEBELUM KOMISI (RP)']);up=row['KOMISI USULAN (%)'];old=row['KOMISI AWAL / ADS (%)']
            cost=price*float(up)/100 if up is not None else None;remain=before-cost if cost is not None else None
            if cost is None:chk=''
            elif remain<-0.01:chk='RUGI KECIL (DALAM BATAS)' if remain+0.01>=-price*float(loss_tol)/100 else 'RUGI'
            elif remain+0.01<float(min_profit):chk='DI BAWAH MARGIN MINIMUM'
            elif cost>0 and remain+0.01<k*cost:chk='TERLALU DEKAT'
            else:chk='AMAN'
            stt='' if up is None or old is None else ('NAIK' if up>old else ('TURUNKAN' if up<old else 'TETAP'))
            F={
             'MARGIN SEBELUM KOMISI (RP)':(f'={MD}+{OF}',before),
             'PERUBAHAN KOMISI (POIN %)':(f'=IF({U}="","",{U}-{OP})',(float(up)-float(old)) if up is not None and old is not None else ''),
             'BIAYA KOMISI USULAN (RP)':(f'=IF({U}="","",{P}*{U}/100)',cost if cost is not None else ''),
             'SISA MARGIN USULAN (RP)':(f'=IF({BI}="","",{MB}-{BI})',remain if remain is not None else ''),
             'SELISIH MARGIN - KOMISI (RP)':(f'=IF({BI}="","",{SI}-{BI})',(remain-cost) if cost is not None else ''),
             'PORSI AFFILIATE DARI MARGIN (%)':(f'=IF(OR({BI}="",{MB}<=0),"",{BI}/{MB}*100)',(cost/before*100) if cost is not None and before>0 else ''),
             'RASIO MARGIN / KOMISI':(f'=IF(OR({BI}="",{BI}=0),"",{SI}/{BI})',(remain/cost) if cost else ''),
             'STATUS SETELAH DIUBAH':(f'=IF({U}="","",IF({U}>{OP},"NAIK",IF({U}<{OP},"TURUNKAN","TETAP")))',stt),
             'CEK MARGIN':(f'=IF({BI}="","",IF({SI}<-0.01,IF({SI}+0.01>=-{P}*BATAS_RUGI/100,"RUGI KECIL (DALAM BATAS)","RUGI"),IF({SI}+0.01<MARGIN_MINIMUM,"DI BAWAH MARGIN MINIMUM",IF(AND({BI}>0,{SI}+0.01<JARAK_AMAN*{BI}),"TERLALU DEKAT","AMAN"))))',chk),
            }
            for c,(f,v) in F.items():
                if c in col:ws.write_formula(i,col[c],f,None,v)
        last=max(len(sub),1)
        if 'KOMISI USULAN (%)' in col:
            j=col['KOMISI USULAN (%)']
            ws.data_validation(1,j,last,j,{'validate':'decimal','criteria':'between','minimum':0,'maximum':100,'error_title':'Komisi tidak valid','error_message':'Isi komisi 0 sampai 100 (persen).'})
        if 'CEK MARGIN' in col:
            j=col['CEK MARGIN']
            for txt,f_ in (('AMAN',good),('TERLALU DEKAT',warnf),('RUGI KECIL (DALAM BATAS)',warnf),('RUGI',badf),('DI BAWAH MARGIN MINIMUM',badf)):
                ws.conditional_format(1,j,last,j,{'type':'cell','criteria':'==','value':f'"{txt}"','format':f_})
        ws.freeze_panes(1,5);ws.autofilter(0,0,last,len(fields)-1);ws.hide_gridlines(2)

    # --- RINGKASAN: total yang ikut berubah saat komisi diubah
    rs.write_row(0,0,['UKURAN','REKOMENDASI','KANDIDAT_REVIEW'],head)
    def rng(sh,c):
        L,_=sheet_cols[sh];return f"{sh}!${L[c]}:${L[c]}"
    rowsum=[('Jumlah baris NAIK (setelah diubah)','COUNTIF',"STATUS SETELAH DIUBAH",'"NAIK"'),
            ('Jumlah baris TETAP (setelah diubah)','COUNTIF',"STATUS SETELAH DIUBAH",'"TETAP"'),
            ('Jumlah baris TURUNKAN (setelah diubah)','COUNTIF',"STATUS SETELAH DIUBAH",'"TURUNKAN"'),
            ('Cek margin: AMAN','COUNTIF',"CEK MARGIN",'"AMAN"'),
            ('Cek margin: TERLALU DEKAT','COUNTIF',"CEK MARGIN",'"TERLALU DEKAT"'),
            ('Cek margin: DI BAWAH MARGIN MINIMUM','COUNTIF',"CEK MARGIN",'"DI BAWAH MARGIN MINIMUM"'),
            ('Cek margin: RUGI KECIL (DALAM BATAS)','COUNTIF',"CEK MARGIN",'"RUGI KECIL (DALAM BATAS)"'),
            ('Cek margin: RUGI','COUNTIF',"CEK MARGIN",'"RUGI"'),
            ('Total biaya ADS awal (Rp)','SUMIF',"BIAYA ADS AWAL (RP)",None),
            ('Total biaya komisi usulan (Rp)','SUM',"BIAYA KOMISI USULAN (RP)",None),
            ('Total margin sebelum affiliate (Rp)','SUM',"MARGIN SEBELUM KOMISI (RP)",None),
            ('Total sisa margin setelah komisi usulan (Rp)','SUM',"SISA MARGIN USULAN (RP)",None)]
    for i,(label,fn,c,crit) in enumerate(rowsum,1):
        rs.write(i,0,label)
        for j,sh in enumerate(('REKOMENDASI','KANDIDAT_REVIEW'),1):
            if c not in sheet_cols[sh][0]:continue
            r=rng(sh,c)
            if fn=='COUNTIF':f=f'=COUNTIF({r},{crit})'
            elif fn=='SUMIF':
                # biaya affiliate awal hanya untuk baris yang punya komisi usulan, supaya sebanding
                f=f'=SUMIF({rng(sh,"BIAYA KOMISI USULAN (RP)")},"<>",{r})'
            else:f=f'=SUM({r})'
            rs.write_formula(i,j,f,money if '(Rp)' in label else None)
    n=len(rowsum)+1
    rs.write(n,0,'Perubahan total biaya komisi (Rp)',bold)
    for j,cl in ((1,'B'),(2,'C')):rs.write_formula(n,j,f'={cl}{n-2}-{cl}{n-3}',money)
    rs.set_column(0,0,46);rs.set_column(1,2,22);rs.set_row(0,27);rs.hide_gridlines(2)
    rs.write(n+2,0,'Semua angka di sheet ini rumus: ikut berubah saat kolom kuning KOMISI USULAN (%) diubah.')
    wb.close();return file.getvalue()

REPORT_LABELS={'sheet':'SHEET','status':'STATUS','method':'CARA KOLOM DIKENALI','products':'PRODUK','ok_products':'PRODUK OK','issue_products':'PERLU VALIDASI','no_sku':'PRODUK TANPA SKU','components':'KOMPONEN / ISI PAKET','warning':'PERINGATAN','reason':'KETERANGAN'}

def report_view(rep):
    if rep is None or rep.empty:return pd.DataFrame(columns=list(REPORT_LABELS.values()))
    rep=rep.copy()
    for c in ('products','ok_products','issue_products','no_sku','components'):
        if c in rep.columns:rep[c]=pd.to_numeric(rep[c],errors='coerce').fillna(0).astype(int)
    for c in ('sheet','status','method','warning','reason'):
        if c in rep.columns:rep[c]=rep[c].fillna('').astype(str)
    cols=[c for c in REPORT_LABELS if c in rep.columns]
    return rep[cols].rename(columns=REPORT_LABELS)

def show_report(file,rep):
    """Peringatan pembacaan langsung terlihat; rincian per sheet di expander."""
    if rep is None or rep.empty:return
    warn=rep[rep.warning.fillna('')!='']
    hard=warn[warn.status!='TIDAK HIJAU']
    for w in hard.itertuples():st.warning(f"{file} · {w.sheet}: {w.warning}")
    soft=warn[warn.status=='TIDAK HIJAU']
    if len(soft):st.info(f"{file}: {len(soft)} sheet tidak hijau berisi data produk dan tidak diproses ({', '.join(soft.sheet.astype(str).tolist()[:8])}{'…' if len(soft)>8 else ''}).")
    with st.expander(f'Laporan pembacaan {file}',expanded=False):
        st.dataframe(report_view(rep),hide_index=True,width='stretch')

def report_workbook(rep,problems,components):
    """Excel laporan pembacaan: ringkasan per sheet, produk validasi data (dengan alamat sel), komponen yang dilewati."""
    file=BytesIO()
    with pd.ExcelWriter(file,engine='xlsxwriter') as w:
        for name,df,widths in (('RINGKASAN SHEET',rep,{0:26,1:20,2:20,3:22,7:90}),('PRODUK VALIDASI DATA',problems,{0:24,1:20,4:16,5:34,6:40,7:110}),('KOMPONEN DILEWATI',components,{0:24,1:20,3:16,4:40})):
            df.to_excel(w,sheet_name=name,index=False)
            ws=w.sheets[name];ws.freeze_panes(1,0)
            for i in range(len(df.columns)):ws.set_column(i,i,widths.get(i,13))
            if len(df):ws.autofilter(0,0,len(df),len(df.columns)-1)
    return file.getvalue()

def csv_bytes(df):
    return df.to_csv(index=False).encode('utf-8-sig')

PAGE_SIZE=500
def paged_table(df,key,money=(),**kwargs):
    """Tampilkan tabel per halaman agar halaman ringan; file download tetap berisi semua baris."""
    n=len(df)
    if n>PAGE_SIZE:
        pages=(n-1)//PAGE_SIZE+1
        c1,c2=st.columns([1,4],vertical_alignment='bottom')
        p=c1.number_input('Halaman',min_value=1,max_value=pages,value=1,step=1,key=f'pg_{key}_{n}')
        c2.caption(f'Menampilkan baris {(p-1)*PAGE_SIZE+1:,}–{min(p*PAGE_SIZE,n):,} dari {n:,} ({pages:,} halaman). File download berisi semua baris.'.replace(',','.'))
        df=df.iloc[(p-1)*PAGE_SIZE:p*PAGE_SIZE]
    if money:
        df=df.copy()
        for c in money:
            if c in df.columns:df[c]=df[c].map(rupiah)
    st.dataframe(df,**kwargs)


st.markdown('''<header class="hero">
<h1>Affiliate Commission Optimizer</h1>
<p>Hitung ulang komisi affiliate per SKU di Shopee dan Tokopedia tanpa menggerus margin. Hanya sheet hijau dengan mapping terverifikasi yang diproses, master asli tidak pernah diubah, dan file ekspor adalah bahan review, bukan template impor marketplace.</p>
<div class="hero-line"></div>
</header>''',unsafe_allow_html=True)
@st.cache_data(show_spinner=False,max_entries=8)
def analyze_all(db,ids,mode,min_profit,cap,target,step,max_raise,ads_key=None,loss_tol=LOSS_TOLERANCE_PCT):
    """Analisis per baris untuk seluruh snapshot terpilih. Di-cache: hanya dihitung ulang bila data, kebijakan, atau file kategori ADS berubah."""
    base=load_items(db,ids)
    rules=load_ads_rules(db) if ads_key else {}
    rows=[]
    for r in base.to_dict('records'):
        used,info=apply_ads(r,rules)
        result=analyze(used,mode=mode,min_profit=min_profit,max_pct=cap,target_pct=target,step=step,max_increase=max_raise,loss_tolerance_pct=loss_tol)
        if info and info.get('note'):result['reason']=info['note']+' '+result['reason']
        detail=r.get('detail') or ''
        if used.get('validation')=='ADS_MASTER_TIDAK_TERBACA':detail=(detail+'; ' if detail else '')+'ADS % Shopee master belum terbaca: upload ulang master ini'
        rows.append({'MASTER':r['master_name'],'SHEET':r['sheet'],'BARIS':r['source_row'],'MARKETPLACE':r['marketplace'],'SKU':r['sku'],'NAMA PRODUK':r['name'],
                     'HARGA JUAL (RP)':r['price'],'HPP (RP)':r['hpp'],'KOMISI AWAL / ADS (%)':r['old_pct'],'BIAYA ADS AWAL (RP)':r['old_fee'],
                     'KATEGORI ADS MASTER':r.get('ads_cat') or '','ADS MASTER (%)':r.get('ads_pct'),'KATEGORI ADS BARU':(info.get('kategori_baru') or '') if info else '','KATEGORI ADS PER TOKO':(info.get('stores') or '') if info else '','ADS BARU (%)':info['ads_baru'] if info else None,
                     'MARGIN MASTER (RP)':r['old_margin'],'PENYESUAIAN ADS (RP)':info.get('adjust') if info else None,'MARGIN DIPAKAI (RP)':used['old_margin'],
                     'MARGIN SEBELUM KOMISI (RP)':result['margin_before'],'BATAS KOMISI (%)':result['hard_cap'],'KOMISI USULAN (%)':result['proposed_pct'],
                     'PERUBAHAN KOMISI (POIN %)':(result['proposed_pct']-r['old_pct'] if result['proposed_pct'] is not None and r['old_pct'] is not None else None),'BIAYA KOMISI USULAN (RP)':result['proposed_fee'],'SISA MARGIN USULAN (RP)':result['margin_new'],'SELISIH MARGIN - KOMISI (RP)':result['balance'],'PORSI AFFILIATE DARI MARGIN (%)':(result['affiliate_share']*100 if result['affiliate_share'] is not None else None),
                     'RASIO MARGIN / KOMISI':(result['margin_new']/result['proposed_fee'] if result['proposed_fee'] and result['margin_new'] is not None else None),'STATUS':result['status'],'VALIDASI':used['validation'],'ALASAN':result['reason'],'SEL YANG PERLU DICEK':detail})
    return pd.DataFrame(rows)

try:db_connect(DB).close()
except Exception:
    if PERSISTENT:st.error('Tidak bisa terhubung ke database permanen. Periksa DATABASE_URL di Settings → Secrets Streamlit, lalu reboot app. Data lama tetap aman di Neon.')
    else:st.error('Database sementara tidak dapat dibuka.')
    st.stop()
if st.session_state.get('flash'):st.success(st.session_state.pop('flash'))

def show_sync_summary(results):
    """Satu baris ringkasan + satu tabel rincian yang bisa dibuka. Rincian per sheet ada di tab Mapping & histori."""
    rows=[];warn_masters=0;n={'IMPORTED':0,'UNCHANGED':0,'NO_GREEN_SHEETS':0,'GAGAL':0}
    for r in results:
        stt=r.get('status');n[stt if stt in n else 'GAGAL']+=1
        rep_=pd.DataFrame(r.get('report') or [])
        hard=soft=0
        if not rep_.empty and 'warning' in rep_.columns:
            w=rep_[rep_.warning.fillna('')!=''];soft=int((w.status=='TIDAK HIJAU').sum());hard=len(w)-soft
        if hard:warn_masters+=1
        note=[]
        if hard:note.append(f'{hard} sheet hijau perlu dicek')
        if soft:note.append(f'{soft} sheet tidak hijau berisi produk')
        if r.get('component_rows'):note.append(f"{r['component_rows']} baris komponen dilewati")
        rows.append({'MASTER':r.get('file'),
                     'HASIL':{'IMPORTED':'Diimpor','UNCHANGED':'Tidak berubah','NO_GREEN_SHEETS':'Tidak ada sheet hijau'}.get(stt,'Gagal dibaca'),
                     'SHEET':(f"{r.get('validated_sheets',0)}/{r.get('green_sheets',0)}" if stt=='IMPORTED' else ''),
                     'BARIS':(r.get('records') if stt=='IMPORTED' else None),
                     'CATATAN VALIDASI':(r.get('issues') if stt=='IMPORTED' else None),
                     'PERLU DICEK':'; '.join(note)})
    parts=[f"{n['IMPORTED']} diimpor"]
    if n['UNCHANGED']:parts.append(f"{n['UNCHANGED']} tidak berubah")
    if n['NO_GREEN_SHEETS']:parts.append(f"{n['NO_GREEN_SHEETS']} tanpa sheet hijau")
    if n['GAGAL']:parts.append(f"{n['GAGAL']} gagal dibaca")
    msg=f"Sinkron selesai ({len(results)} master): "+', '.join(parts)+'.'
    if warn_masters:msg+=f" {warn_masters} master punya sheet hijau yang perlu dicek."
    (st.warning if (n['GAGAL'] or warn_masters) else st.success)(msg)
    with st.expander('Rincian hasil sinkron',expanded=False):
        st.dataframe(pd.DataFrame(rows),hide_index=True,width='stretch')
        st.caption('Rincian per sheet ada di tab Mapping & histori → Laporan pembacaan.')

if st.session_state.get('sync_summary'):show_sync_summary(st.session_state.pop('sync_summary'))
if st.session_state.get('ads_warn'):st.warning(st.session_state.pop('ads_warn'))

with st.sidebar:
    st.markdown('<div class="brand"><div class="brand-mark"></div><div><div class="brand-name">INPERTEK</div><div class="brand-sub">Affiliate Optimizer v6.0</div><div class="brand-sub">Versi pembaca: '+PARSER_VERSION+'</div></div></div>',unsafe_allow_html=True)
    if PERSISTENT:st.markdown('<div class="store ok"><i></i>Riwayat tersimpan permanen</div>',unsafe_allow_html=True)
    else:st.markdown('<div class="store temp"><i></i>Riwayat sementara: hilang saat app restart</div>',unsafe_allow_html=True)
    st.divider()
    step_header(1,'Upload master')
    uploads=st.file_uploader('Pilih satu atau beberapa master (.xlsx)',type=['xlsx'],accept_multiple_files=True,key=f"uploader_{st.session_state.get('upload_round',0)}",help='Prioritas sheet tab hijau. Tidak boleh upload data sensitif ke GitHub.')
    if st.button('Analisis / sinkronkan master',disabled=not uploads,type='primary',width='stretch'):
        with tempfile.TemporaryDirectory() as d:
            paths=[]
            for u in uploads:
                safe=os.path.basename(u.name)
                p=os.path.join(d,safe)
                with open(p,'wb') as f:
                    for chunk in iter(lambda:u.read(1024*1024),b''):f.write(chunk)
                u.seek(0);paths.append(p)
            results=[];bar=st.progress(0.0,text='Menyiapkan...')
            for k,p in enumerate(paths):
                bar.progress(k/len(paths),text=f'Memproses {os.path.basename(p)} ({k+1}/{len(paths)})')
                try:results+=sync_many([p],DB)
                except Exception:results.append({'file':os.path.basename(p),'status':'GAGAL'})   # file lain tetap diproses
            bar.empty()
            load_history.clear();analyze_all.clear()
            st.session_state['upload_round']=st.session_state.get('upload_round',0)+1
            st.session_state['sync_summary']=results
            st.rerun()
    with st.expander('Kategori ADS Shopee (opsional)',expanded=False):
        st.caption('Satu file per toko Shopee. SKU yang ada di file memakai kategori ADS dari file; SKU yang tidak ada tetap memakai master. ADS % diambil dari tabel KATEGORI ADS (sama dengan rumus master). Upload ulang untuk toko yang sama menggantikan file lama toko itu. SKU yang ada di beberapa toko memakai ADS % terbesar. Hanya sheet bertab hijau 92D050 yang dibaca (sama seperti master).')
        _tn,_tu=ads_table_info(DB)
        st.caption(f'Tabel KATEGORI ADS: {_tn:,} kategori'.replace(',','.')+(f', diperbarui {wib(_tu)} (otomatis dari master yang di-upload).' if _tn else ' — belum ada. Upload ulang master agar tabelnya terbaca.'))
        ads_up=st.file_uploader('File kategori ADS (.xlsx)',type=['xlsx'],key=f"ads_up_{st.session_state.get('ads_round',0)}")
        _g=guess_store(ads_up.name) if ads_up else None
        store=st.selectbox('Untuk toko',list(ADS_STORES),index=list(ADS_STORES).index(_g) if _g in ADS_STORES else 0,key=f"ads_store_{st.session_state.get('ads_round',0)}_{_g}")
        if st.button('Simpan file kategori ADS',disabled=not ads_up,width='stretch'):
            msgs=[]
            with tempfile.TemporaryDirectory() as d:
                for u in [ads_up]:
                    p=os.path.join(d,'ads.xlsx')
                    with open(p,'wb') as f:f.write(u.getvalue())
                    try:
                        r=import_ads_file(DB,p,os.path.basename(u.name),store)
                        if r['status']!='IMPORTED':msgs.append(f"{store} · {u.name}: sudah pernah di-upload, dilewati.")
                        else:
                            m=f"{store} · {u.name}: {r['note']}."
                            d_=r.get('diff')
                            if d_:
                                m+=f" Dibanding file sebelumnya ({d_['previous']}): {len(d_['added'])} SKU baru, {len(d_['changed'])} SKU berubah kategori/ROAS, {len(d_['removed'])} SKU tidak ada lagi."
                                if d_['removed']:
                                    st.session_state['ads_warn']=(f"PERHATIAN {store}: {len(d_['removed'])} SKU yang ada di file sebelumnya tidak ada di file baru, jadi SKU itu kembali memakai kategori ADS master. "
                                        f"Pastikan file baru adalah versi lengkap. Contoh: {', '.join(d_['removed'][:10])}{' …' if len(d_['removed'])>10 else ''}. "
                                        "Kalau keliru, hapus file baru ini di daftar File tersimpan, maka file sebelumnya dipakai lagi.")
                            msgs.append(m)
                    except Exception as e:
                        msgs.append(f"{u.name}: gagal dibaca. {e}")
            analyze_all.clear();st.session_state['ads_round']=st.session_state.get('ads_round',0)+1
            st.session_state['flash']=' | '.join(msgs);st.rerun()
        tab_up=st.file_uploader('Tabel 14. KATEGORI ADS (opsional)',type=['xlsx'],key=f"ads_tab_{st.session_state.get('ads_round',0)}",help='Hanya perlu bila ada kategori baru yang belum ada di master. Tabel dari master tetap terbaca otomatis.')
        if tab_up and st.button('Perbarui tabel kategori ADS',width='stretch'):
            with tempfile.TemporaryDirectory() as d:
                p=os.path.join(d,'tabel.xlsx')
                with open(p,'wb') as f:f.write(tab_up.getvalue())
                try:n=import_ads_table_file(DB,p,os.path.basename(tab_up.name));msg=f'Tabel kategori ADS diperbarui: {n} kategori dari {tab_up.name}.'
                except Exception as e:msg=f'{tab_up.name}: gagal dibaca. {e}'
            analyze_all.clear();st.session_state['ads_round']=st.session_state.get('ads_round',0)+1
            st.session_state['flash']=msg;st.rerun()
        ads_files=list_ads_files(DB)
        if ads_files.empty:st.caption('Belum ada file kategori ADS. Analisis memakai L/R master apa adanya.')
        else:
            st.markdown('**File tersimpan** (per toko, yang dipakai = paling baru)')
            seen=set()
            for f in ads_files.itertuples():
                st_=f.store or 'SHOPEE';tag='dipakai' if st_ not in seen else 'tidak dipakai (ada yang lebih baru)';seen.add(st_)
                st.caption(f"{st_} · {f.file_name} · {f.used_rows} SKU · {wib(f.uploaded_at)} · {tag}")
            labels={f"{f.store or 'SHOPEE'} · {f.file_name} ({wib(f.uploaded_at)})":int(f.file_id) for f in ads_files.itertuples()}
            pick=st.selectbox('Hapus file',list(labels),key='ads_del_pick',help='SKU dari file yang dihapus kembali memakai L/R master (atau file lain yang masih ada).')
            if st.button('Hapus file ini',key='ads_del_btn',width='stretch'):
                delete_ads_file(DB,labels[pick]);analyze_all.clear()
                st.session_state['flash']=f'File kategori ADS {pick} dihapus.';st.rerun()
    st.divider()
    step_header(2,'Kebijakan komisi')
    st.caption('Aturan pokok: setelah komisi baru, sisa margin selalu lebih besar dari komisi dengan jarak aman. Margin master dibaca sebagai margin bersih (sudah dikurangi komisi awal).')
    mode=st.selectbox('Agresivitas',list(MODES),index=0,help='Jarak aman sisa margin terhadap komisi. Ekstrem: sisa margin ≥ 1x komisi. Agresif: ≥ 1,25x. Seimbang: ≥ 1,5x. Konservatif: ≥ 2x. Di semua mode komisi paling kecil 2%.')
    ratio=MODES[mode]
    st.caption(f'Sisa margin minimal {ratio:g}x komisi, jadi komisi paling besar {1/(1+ratio):.0%} dari margin sebelum affiliate. Komisi minimum {MIN_PCT}%, turun ke 1% bila {MIN_PCT}% tidak muat; nonaktif hanya bila margin sudah minus.')
    loss_tol=st.number_input('Batas rugi untuk komisi minimum (% harga)',min_value=0.0,max_value=5.0,value=float(LOSS_TOLERANCE_PCT),step=0.25,format='%.2f',
        help=f'Produk dengan margin tipis tetap diberi komisi {MIN_PCT}% walaupun komisinya lebih besar dari margin, selama rugi per unit tidak lebih dari batas ini (dihitung dari harga jual). Lebih dari itu komisi diturunkan ke 1% (tetap aktif). Nonaktif hanya untuk margin yang sudah minus dari awal. Contoh 1,5: produk Rp100.000 boleh rugi maksimal Rp1.500.')
    min_profit=st.number_input('Margin minimum (Rp)',min_value=0.0,value=0.0,step=1000.0)
    cap=st.number_input('Batas komisi simulasi (%)',min_value=.5,max_value=100.0,value=30.0,step=.5)
    target=st.number_input('Target maksimum komisi (%)',min_value=.5,max_value=100.0,value=30.0,step=.5)
    st.info('Kelipatan komisi usulan ditetapkan 1 poin persentase: 3% → 4% → 5%. Tidak ada opsi 0,5%.')
    step=1.0
    limit_raise=st.toggle('Batasi kenaikan per evaluasi (opsional)',value=False)
    max_raise=st.number_input('Batas kenaikan (poin persentase)',min_value=1,max_value=100,value=5,step=1,disabled=not limit_raise) if limit_raise else None
    st.caption('Batas dan kelipatan adalah ASUMSI simulasi. Periksa aturan resmi dan dasar pengenaan komisi tiap marketplace sebelum upload.')

con=db_connect(DB)
masters=con.query_df('SELECT master_id,source_name,last_run,updated_at FROM masters ORDER BY source_name')
if masters.empty:
    st.warning('Belum ada snapshot. Upload master Excel melalui sidebar lalu klik Analisis / sinkronkan master.')
    con.close();st.stop()
selected=st.multiselect('Pilih master untuk analisis',masters.source_name.tolist(),default=masters.source_name.tolist())
chosen=masters[masters.source_name.isin(selected)]
if chosen.empty:st.warning('Pilih minimal satu master.');con.close();st.stop()
ids=chosen.last_run.astype(int).tolist()
mapping=con.query_df('SELECT sm.master_id, m.source_name, sm.sheet, sm.status, sm.reason, sm.map_json FROM sheet_maps sm JOIN masters m ON m.master_id=sm.master_id')
_q=','.join('?' for _ in ids)
reports=con.query_df(f'SELECT r.*, m.source_name AS master_name FROM sheet_reports r JOIN masters m ON m.master_id=r.master_id WHERE r.run_id IN ({_q}) ORDER BY m.source_name, r.position',list(ids))
components=con.query_df(f'SELECT m.source_name AS master_name, c.sheet, c.source_row, c.sku, c.name FROM component_rows c JOIN masters m ON m.master_id=c.master_id WHERE c.run_id IN ({_q}) ORDER BY m.source_name, c.sheet, c.source_row',list(ids))
no_report=sorted(set(chosen.source_name)-set(reports.master_name)) if 'master_name' in reports else sorted(chosen.source_name)
con.close()
with st.spinner('Menghitung rekomendasi...'):
    _ads=list_ads_files(DB)
    ads_key=(tuple(_ads.file_id.astype(int).tolist()),ads_table_info(DB)) if not _ads.empty else None
    full=analyze_all(DB,tuple(sorted(ids)),mode,float(min_profit),float(cap),float(target),step,max_raise,ads_key,float(loss_tol))
    runs_all,change=load_history(DB,tuple(sorted(chosen.master_id)),int(max(ids)))
with st.sidebar:
    step_header(3,'Filter data')
    market=st.selectbox('Marketplace',['SEMUA','SHOPEE','TOKOPEDIA'])
    sheet_filter=st.selectbox('Worksheet sumber',['SEMUA']+sorted(full.SHEET.dropna().unique().tolist()))
    keyword=st.text_input('Cari SKU / nama produk')
    validity=st.selectbox('Validasi',['SEMUA','HANYA OK','BERMASALAH'])
    ads_only=st.selectbox('Kategori ADS',['SEMUA','HANYA YANG ADA DI FILE KATEGORI ADS'],disabled=ads_key is None,help='Tampilkan hanya SKU Shopee yang L/R-nya disesuaikan dari file kategori ADS.')
output=full
if market!='SEMUA':output=output[output.MARKETPLACE==market]
if sheet_filter!='SEMUA':output=output[output.SHEET==sheet_filter]
if keyword:output=output[output.SKU.fillna('').astype(str).str.contains(keyword,case=False,regex=False)|output['NAMA PRODUK'].fillna('').astype(str).str.contains(keyword,case=False,regex=False)]
if validity=='HANYA OK':output=output[output.VALIDASI=='OK']
if validity=='BERMASALAH':output=output[output.VALIDASI!='OK']
if ads_only!='SEMUA':output=output[output['KATEGORI ADS BARU'].fillna('').astype(str)!='']
if output.empty:st.info('Tidak ada produk sesuai filter.');st.stop()
output=output.reset_index(drop=True)

dups=output.duplicated(subset=['MARKETPLACE','SKU'],keep=False)
output['DUPLIKAT LINTAS MASTER']=dups
if dups.any():
    output.loc[dups,'ALASAN']=output.loc[dups,'ALASAN']+' SKU ini muncul beberapa kali pada master/sheet terpilih; kandidat ditahan dari ekspor.'
    # Sebutkan lokasi lain SKU yang sama, supaya jelas master/sheet/baris mana yang bentrok.
    _loc=output.loc[dups].assign(_l=lambda d:d.MASTER.astype(str)+' / '+d.SHEET.astype(str)+' baris '+d.BARIS.astype(str))
    _groups=_loc.groupby(['MARKETPLACE','SKU'])['_l'].apply(list).to_dict()
    def _where(row):
        others=[x for x in _groups.get((row.MARKETPLACE,row.SKU),[]) if x!=f'{row.MASTER} / {row.SHEET} baris {row.BARIS}']
        note='Juga ada di: '+', '.join(others[:5])+(' …' if len(others)>5 else '')
        return (row['SEL YANG PERLU DICEK']+'; ' if row['SEL YANG PERLU DICEK'] else '')+note
    output.loc[dups,'SEL YANG PERLU DICEK']=output.loc[dups].apply(_where,axis=1)

render_deck(len(chosen),output)
_hard=reports[(reports.warning.fillna('')!='') & (reports.status!='TIDAK HIJAU')] if not reports.empty else reports
_soft=reports[(reports.warning.fillna('')!='') & (reports.status=='TIDAK HIJAU')] if not reports.empty else reports
if len(_hard) or len(_soft) or no_report:
    _msg=[]
    if len(_hard):_msg.append(f'{len(_hard)} peringatan pembacaan sheet')
    if len(_soft):_msg.append(f'{len(_soft)} sheet tidak hijau berisi data produk')
    if no_report:_msg.append(f'{len(no_report)} master belum punya laporan pembacaan (upload ulang)')
    st.warning('Periksa laporan pembacaan master: '+'; '.join(_msg)+'. Lihat tab Mapping & histori.')

tabs=st.tabs(['Analisis komisi','Kandidat ekspor','Validasi data','Perubahan master','Detail SKU & panduan','Mapping & histori'])
with tabs[0]:
    st.caption('Bandingkan tarif komisi awal, tarif usulan, biaya affiliate, serta sisa margin dalam satu tabel. Arahkan kursor ke judul kolom untuk penjelasan.')
    states=st.multiselect('Filter rekomendasi',sorted(output.STATUS.unique().tolist()))
    shown=output[output.STATUS.isin(states)] if states else output
    display=shown.drop(columns=['DUPLIKAT LINTAS MASTER'])
    cfg={c:st.column_config.TextColumn(c,help=GUIDE.get(c,'Periksa sumber dan satuan pada kolom ini.'),width='large' if c in ('NAMA PRODUK','ALASAN') else 'medium') for c in display.columns}
    paged_table(display,'analisis',money=MONEY,column_config=cfg,hide_index=True,width='stretch',height=480)
    st.download_button('Download analisis lengkap (Excel)',data=partial(prepare_export,output.copy(),mode,float(min_profit),float(loss_tol)),file_name='INPERTEK_ANALISIS_V52.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('Angka Rupiah ditampilkan dengan pemisah ribuan Indonesia; file Excel tetap menyimpan angka numerik.')
with tabs[1]:
    valid=output[(output.STATUS.isin(['NAIK','TURUNKAN'])) & (output.VALIDASI=='OK') & (~output['DUPLIKAT LINTAS MASTER']) & (output['KOMISI USULAN (%)']>0)].copy()
    st.metric('Kandidat perubahan yang layak DIREVIEW',len(valid))
    st.warning('Ini daftar REVIEW internal, belum format upload resmi Shopee/Tokopedia. Tidak ada keputusan otomatis yang dikirim ke marketplace.')
    view_candidate=valid[['MASTER','SHEET','BARIS','MARKETPLACE','SKU','NAMA PRODUK','KOMISI AWAL / ADS (%)','KOMISI USULAN (%)','BIAYA KOMISI USULAN (RP)','SISA MARGIN USULAN (RP)','STATUS','ALASAN']]
    paged_table(view_candidate,'kandidat',money=['BIAYA KOMISI USULAN (RP)','SISA MARGIN USULAN (RP)'],width='stretch',hide_index=True)
    st.download_button('Download kandidat perubahan (Excel)',partial(prepare_export,output.copy(),mode,float(min_profit),float(loss_tol)),file_name='INPERTEK_KANDIDAT_REVIEW_V52.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('Gunakan sheet KANDIDAT_REVIEW dalam Excel. SKU ambigu lintas master ditahan.')
with tabs[2]:
    st.subheader('Validasi data dan SKU ambigu')
    st.warning('Produk dengan data bermasalah ditahan dari kandidat. Format komisi dihitung hanya jika validasi OK dan tidak ada duplikat.')
    problems=output[(output.VALIDASI!='OK') | (output['DUPLIKAT LINTAS MASTER'])].copy()
    st.metric('Baris bermasalah / ambigu dalam pilihan ini',len(problems))
    if not problems.empty:
        paged_table(problems[['MASTER','SHEET','BARIS','MARKETPLACE','SKU','SEL YANG PERLU DICEK','VALIDASI','NAMA PRODUK','DUPLIKAT LINTAS MASTER']],'validasi',hide_index=True,width='stretch')
        st.download_button('Download validasi (CSV)',partial(csv_bytes,problems.copy()),'INPERTEK_VALIDASI_V52.csv','text/csv')
    else:st.success('Tidak ada masalah pada data yang sedang dipilih.')
    if ads_key:
        st.subheader('SKU di file kategori ADS yang tidak ditemukan di master')
        _rules=load_ads_rules(DB)
        _known=set(full.loc[full.MARKETPLACE=='SHOPEE','SKU'].fillna('').astype(str).str.strip().str.upper())
        _miss=pd.DataFrame([{'SKU':k,'TOKO & KATEGORI ADS':', '.join(f"{s_} {kt or '-'} {p:g}%" for s_,kt,p in v.get('per_store',[]))} for k,v in _rules.items() if k not in _known])
        st.caption(f'{len(_rules):,} SKU ada di file kategori ADS; {len(_rules)-len(_miss):,} cocok dengan SKU Shopee di master terpilih.'.replace(',','.'))
        if _miss.empty:st.success('Semua SKU di file kategori ADS ditemukan di master terpilih.')
        else:
            st.warning(f'{len(_miss):,} SKU tidak ditemukan di master yang sedang dipilih: bisa salah ketik, SKU-nya ada di master lain yang belum dipilih/di-upload, atau belum masuk master. SKU ini tidak memengaruhi perhitungan.'.replace(',','.'))
            paged_table(_miss,'ads_miss',hide_index=True,width='stretch',height=300)
            st.download_button('Download SKU tidak ditemukan (CSV)',partial(csv_bytes,_miss.copy()),'INPERTEK_ADS_SKU_TIDAK_DITEMUKAN.csv','text/csv')
with tabs[3]:
    st.subheader('Riwayat perubahan master')
    st.caption('Setiap upload master dibandingkan dengan upload sebelumnya dari master yang sama. Riwayat ini '+('tersimpan permanen.' if PERSISTENT else 'masih sementara: hilang saat app restart. Hubungkan Neon agar permanen.'))
    FIELD={'price':'Harga jual','hpp':'HPP','old_pct':'Komisi (%)','old_fee':'Biaya affiliate','old_margin':'Margin bersih','ROW':'Produk'}
    KIND={'MODIFIED':'Berubah','ADDED':'SKU baru','REMOVED':'SKU hilang'}
    def fmt_val(field,v):
        if field=='ROW':return '-'
        try:x=float(v)
        except (TypeError,ValueError):return '-' if v in (None,'None') else str(v)
        return f'{x:.2f}%'.replace('.',',') if field=='old_pct' else rupiah(x)
    uploads_with_change=runs_all[runs_all.run_id.isin(change.run_id.unique())] if not change.empty else runs_all.iloc[0:0]
    if change.empty:
        st.info('Belum ada perubahan. Riwayat muncul setelah master yang sama di-upload lagi dengan isi berbeda.')
    else:
        opts=['Semua upload']+[f"{r.master_name}  |  {wib(r.sync_time)}" for r in uploads_with_change.itertuples()]
        run_by_label={f"{r.master_name}  |  {wib(r.sync_time)}":r.run_id for r in uploads_with_change.itertuples()}
        pick=st.selectbox('Upload',opts,index=1 if len(opts)>1 else 0,help='Pilih satu upload untuk melihat apa saja yang berubah dibanding upload sebelumnya.')
        cv=change if pick=='Semua upload' else change[change.run_id==run_by_label[pick]]
        c1,c2,c3,c4=st.columns(4)
        c1.metric('Komisi berubah',int((cv.field=='old_pct').sum()))
        c2.metric('Harga berubah',int((cv.field=='price').sum()))
        c3.metric('SKU baru',int((cv.kind=='ADDED').sum()))
        c4.metric('SKU hilang',int((cv.kind=='REMOVED').sum()))
        kinds=st.multiselect('Jenis data',[FIELD[k] for k in FIELD if k in set(cv.field)],help='Kosongkan untuk menampilkan semua.')
        times=dict(zip(runs_all.run_id,runs_all.sync_time))
        names=dict(zip(masters.master_id,masters.source_name))
        view=pd.DataFrame({'MASTER':cv.master_id.map(names),'WAKTU UPLOAD':cv.run_id.map(times).map(wib),'SHEET':cv.sheet,'MARKETPLACE':cv.marketplace,'SKU':cv.sku,
                           'DATA':cv.field.map(FIELD).fillna(cv.field),'NILAI LAMA':[fmt_val(f,v) for f,v in zip(cv.field,cv.old_value)],
                           'NILAI BARU':[fmt_val(f,v) for f,v in zip(cv.field,cv.new_value)],'JENIS':cv.kind.map(KIND).fillna(cv.kind)})
        if kinds:view=view[view.DATA.isin(kinds)]
        paged_table(view,'perubahan',hide_index=True,width='stretch',height=420)
        st.download_button('Download riwayat perubahan (CSV)',partial(csv_bytes,view.copy()),'INPERTEK_PERUBAHAN_V53.csv','text/csv')
with tabs[4]:
    st.subheader('Detail perhitungan untuk satu SKU')
    st.caption('Buka satu produk untuk melihat sumber data, alasan, dan alur hitung usulan komisi secara transparan.')
    if not output.empty:
        # Use a compact index selector and preserve source sheet and original row in its label.
        qsku=st.text_input('Cari SKU atau nama produk',key='detail_q',placeholder='Ketik sebagian SKU atau nama')
        pool=output
        if qsku:
            pool=output[output.SKU.fillna('').astype(str).str.contains(qsku,case=False,regex=False)|output['NAMA PRODUK'].fillna('').astype(str).str.contains(qsku,case=False,regex=False)]
            if pool.empty:st.warning('Tidak ada SKU yang cocok; menampilkan daftar awal.');pool=output
        opts=pool.index.tolist()[:300]
        if len(pool)>300:st.caption(f'Menampilkan 300 dari {len(pool):,} SKU. Ketik di kolom pencarian untuk mempersempit.'.replace(',','.'))
        selected_i=st.selectbox('Pilih SKU / marketplace / master',opts,format_func=lambda i:f"{output.loc[i,'MASTER']} | {output.loc[i,'SKU']} | {output.loc[i,'MARKETPLACE']} | {output.loc[i,'SHEET']} · baris {output.loc[i,'BARIS']}")
        r=output.loc[selected_i]
        a,b,c=st.columns(3)
        a.metric('Komisi awal',f"{r['KOMISI AWAL / ADS (%)']:.2f}%" if pd.notna(r['KOMISI AWAL / ADS (%)']) else '-')
        b.metric('Komisi usulan',f"{r['KOMISI USULAN (%)']:.0f}%" if pd.notna(r['KOMISI USULAN (%)']) else '-')
        c.metric('Status',r['STATUS'])
        st.write('**Sumber:**',r['MASTER'],'→',r['SHEET'],'→ Baris',r['BARIS'],'→',r['MARKETPLACE'])
        st.write('**Alasan rekomendasi:**',r['ALASAN'])
        if pd.notna(r['MARGIN SEBELUM KOMISI (RP)']):
            if pd.notna(r.get('PENYESUAIAN ADS (RP)')):
                st.write('**0. Penyesuaian kategori ADS:**',f"{r['KATEGORI ADS MASTER'] or '-'} ({r['ADS MASTER (%)']:g}%) → {r['KATEGORI ADS BARU'] or '-'} ({round(r['ADS BARU (%)'],2):g}%):",rupiah(r['HARGA JUAL (RP)']),f" × ({r['ADS MASTER (%)']:g}% − {round(r['ADS BARU (%)'],2):g}%) = ",rupiah(r['PENYESUAIAN ADS (RP)']),' → L/R dipakai ',rupiah(r['MARGIN DIPAKAI (RP)']))
            st.write('**1. Margin sebelum komisi (L/R + ADS):**',rupiah(r['MARGIN DIPAKAI (RP)']),' + ',rupiah(r['BIAYA ADS AWAL (RP)']),' = ',rupiah(r['MARGIN SEBELUM KOMISI (RP)']))
            if pd.notna(r['KOMISI USULAN (%)']):
                st.write('**2. Biaya komisi baru:**',rupiah(r['HARGA JUAL (RP)']),f" × {r['KOMISI USULAN (%)']:.0f}% = ",rupiah(r['BIAYA KOMISI USULAN (RP)']))
                st.write('**3. Margin baru:**',rupiah(r['MARGIN SEBELUM KOMISI (RP)']),' − ',rupiah(r['BIAYA KOMISI USULAN (RP)']),' = ',rupiah(r['SISA MARGIN USULAN (RP)']))
                if r['STATUS']=='PELUANG KHUSUS - REVIEW':st.warning('Peluang khusus: margin positif tetapi lebih kecil daripada biaya komisi. Tidak masuk kandidat otomatis.')
                elif r['SELISIH MARGIN - KOMISI (RP)']>=-0.01 and pd.notna(r['RASIO MARGIN / KOMISI']):
                    st.success(f"Sisa margin {r['RASIO MARGIN / KOMISI']:.2f}x biaya komisi baru. Affiliate menerima {r['PORSI AFFILIATE DARI MARGIN (%)']:.0f}% dari margin sebelum affiliate.")
    st.divider()
    st.subheader('Kamus kolom')
    st.dataframe(pd.DataFrame([{'KOLOM':k,'ARTI / CARA MEMBACA':v} for k,v in GUIDE.items()]),hide_index=True,width='stretch')
    st.markdown('**Status:** NAIK = kapasitas margin mendukung kenaikan; TURUNKAN = komisi awal terlalu besar; TETAP = komisi awal sudah pas dengan margin; REVIEW NONAKTIF = kapasitas margin belum cukup; VALIDASI DATA = sumber belum aman dihitung; PELUANG KHUSUS - REVIEW = hanya simulasi manual.')
    st.latex(r'M_{dipakai}=M_{master}+Harga\times\frac{ADS_{master}-ADS_{baru}}{100}\quad(hanya\ Shopee\ yang\ ada\ di\ file\ kategori\ ADS)')
    st.latex(r'M_{sebelum}=M_{dipakai}+C_{awal}')
    st.latex(r'C_{baru}=Harga\ Jual\times\frac{Persentase\ Komisi}{100}')
    st.latex(r'M_{baru}=M_{sebelum}-C_{baru}')
    st.latex(r'M_{baru}\geq k\cdot C_{baru}\iff C_{baru}\leq\frac{M_{sebelum}}{1+k}')
    st.latex(r'k=1{,}25\ (agresif),\quad 1{,}5\ (seimbang),\quad 2\ (konservatif)')
    st.caption('Setiap produk disesuaikan ke batas komisinya (kelipatan 1%, dibulatkan ke bawah): naik bila di bawah, turun bila di atas, tetap bila sudah pas, 1% bila 2% tidak muat, nonaktif hanya bila margin sudah minus dari awal.')
    st.caption('Tarif komisi rekomendasi selalu kelipatan 1%. Basis komisi diasumsikan harga jual dan wajib diperiksa terhadap ketentuan marketplace aktual.')
with tabs[5]:
    st.subheader('Laporan pembacaan master')
    st.caption('Cek di sini setiap kali upload: sheet yang dilewati, cara kolom dikenali, jumlah produk, dan baris komponen yang tidak dihitung sebagai produk.')
    if no_report:st.info('Belum ada laporan untuk: '+', '.join(no_report)+'. Upload ulang master tersebut untuk membuat laporannya.')
    if not reports.empty:
        rv=report_view(reports);rv.insert(0,'MASTER',reports.master_name.values)
        st.dataframe(rv,hide_index=True,width='stretch')
        prob=output[(output.VALIDASI!='OK')][['MASTER','SHEET','BARIS','MARKETPLACE','SKU','NAMA PRODUK','VALIDASI','SEL YANG PERLU DICEK']]
        comp=components.rename(columns={'master_name':'MASTER','sheet':'SHEET','source_row':'BARIS','sku':'SKU','name':'NAMA'})
        st.caption(f'{len(comp):,} baris isi paket / paket yang tidak dipakai di sheet paket bundling. Daftarnya ada di file laporan.'.replace(',','.'))
        st.download_button('Download laporan pembacaan (Excel)',partial(report_workbook,rv.copy(),prob.copy(),comp.copy()),'INPERTEK_LAPORAN_PEMBACAAN.xlsx',
                           'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',on_click='ignore')
    st.subheader('Mapping per master dan sheet')
    mapp=mapping[mapping.source_name.isin(selected)]
    st.dataframe(mapp[['source_name','sheet','status','reason','map_json']],hide_index=True,width='stretch')
    st.subheader('Snapshot terakhir per master')
    st.dataframe(masters[masters.source_name.isin(selected)],hide_index=True,width='stretch')
    st.subheader('Semua upload tersimpan')
    hist=runs_all.assign(WAKTU=runs_all.sync_time.map(wib))[['master_name','WAKTU','sheet_count','source_rows','records','issues','run_id']]
    hist.columns=['MASTER','WAKTU UPLOAD','SHEET','BARIS SUMBER','BARIS MARKETPLACE','CATATAN VALIDASI','ID SNAPSHOT']
    st.dataframe(hist,hide_index=True,width='stretch')
    st.caption(f'Penyimpanan: {storage_label(DB)}. '+('Riwayat tidak hilang saat app restart atau server berhenti.' if PERSISTENT else 'Riwayat hilang saat app restart. Isi DATABASE_URL di Secrets agar permanen.'))
    st.divider()
    with st.expander('Hapus data tersimpan'):
        st.caption('Penghapusan bersifat permanen dan tidak bisa dibatalkan. Download Excel/CSV dulu bila datanya masih diperlukan.')
        what=st.radio('Yang mau dihapus',['Satu upload','Satu master beserta riwayatnya','Semua data'],horizontal=True,key='del_what')
        dcon=db_connect(DB)
        try:all_runs=dcon.query_df('SELECT r.run_id,r.master_id,r.sync_time,r.records,m.source_name FROM runs r JOIN masters m ON m.master_id=r.master_id ORDER BY r.run_id DESC')
        finally:dcon.close()
        target=None
        if what=='Satu upload':
            labels={f"{r.source_name}  |  {wib(r.sync_time)}  |  {r.records} baris  |  ID {r.run_id}":int(r.run_id) for r in all_runs.itertuples()}
            pick=st.selectbox('Pilih upload',list(labels),key='del_run_pick')
            target=labels.get(pick);word='HAPUS'
            last_ids=set(masters.last_run.astype(int))
            if target in last_ids:
                note='Ini upload terbaru master tersebut. Setelah dihapus, analisis kembali memakai upload sebelumnya. Kalau tidak ada upload lain, masternya ikut terhapus.'
            else:
                note='Upload lama ini dihapus. Riwayat perubahan upload sesudahnya dihitung ulang terhadap upload sebelumnya.'
        elif what=='Satu master beserta riwayatnya':
            name_to_id=dict(zip(masters.source_name,masters.master_id))
            pick=st.selectbox('Pilih master',list(name_to_id),key='del_master_pick')
            target=name_to_id.get(pick);word=pick
            n=int((all_runs.master_id==target).sum())
            note=f'Semua {n} upload dan seluruh riwayat perubahan {pick} akan dihapus.'
        else:
            word='HAPUS SEMUA'
            note=f'Semua {len(masters)} master, {len(all_runs)} upload, seluruh riwayat perubahan, dan semua file kategori ADS akan dihapus.'
        st.warning(note)
        typed=st.text_input(f'Ketik  {word}  untuk konfirmasi',key=f'del_confirm_{what}',placeholder=word)
        if st.button('Hapus permanen',type='primary',disabled=typed.strip()!=word,key='del_btn'):
            try:
                if what=='Satu upload':
                    res=delete_run(DB,target)
                    msg='Upload dihapus.' if res['status']=='RUN_DELETED' else 'Upload dihapus. Itu upload satu-satunya, jadi masternya ikut terhapus.'
                elif what=='Satu master beserta riwayatnya':
                    delete_master(DB,target);msg=f'Master {word} beserta semua riwayatnya dihapus.'
                else:
                    delete_all(DB);msg='Semua data tersimpan dihapus.'
            except Exception as e:
                st.error(f'Penghapusan gagal, tidak ada data yang berubah. Detail: {e}')
            else:
                load_items.clear();load_history.clear();analyze_all.clear()
                for k in [k for k in st.session_state if str(k).startswith('del_')]:del st.session_state[k]
                st.session_state['flash']=msg;st.rerun()

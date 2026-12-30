"""Read-only multi-master engine. Sources never modified. Python 3.10+."""
from __future__ import annotations
import collections, hashlib, json, math, os, posixpath, re, sqlite3, tempfile, zipfile
from lxml import etree as LET
from datetime import datetime, timezone
from xml.etree import ElementTree as ET

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
M='{'+NS+'}'
STANDARD={'sku':'D','name':'E','hpp':'N','tok_price':'CC','tok_fee':'DA','tok_rate':'DB','tok_margin':'DH', 'shp_price':'EM','shp_fee':'FL','shp_rate':'FM','shp_margin':'FS'}
REQUIRED=['sku','name','hpp','tok_price','tok_fee','tok_rate','tok_margin','shp_price','shp_fee','shp_rate','shp_margin']
MARKETS={'TOKOPEDIA':('tok_price','tok_fee','tok_rate','tok_margin'),'SHOPEE':('shp_price','shp_fee','shp_rate','shp_margin')}

DDL='''
PRAGMA foreign_keys=ON;
CREATE TABLE IF NOT EXISTS masters(master_id TEXT PRIMARY KEY, source_name TEXT NOT NULL, last_hash TEXT, last_run INTEGER, updated_at TEXT);
CREATE TABLE IF NOT EXISTS runs(run_id INTEGER PRIMARY KEY AUTOINCREMENT,master_id TEXT NOT NULL,source_name TEXT,file_hash TEXT,sync_time TEXT,sheet_count INTEGER,source_rows INTEGER,records INTEGER,issues INTEGER);
CREATE TABLE IF NOT EXISTS items(run_id INTEGER NOT NULL,master_id TEXT NOT NULL,sheet TEXT NOT NULL,source_row INTEGER NOT NULL,marketplace TEXT NOT NULL,sku TEXT,name TEXT,hpp REAL,price REAL,old_fee REAL,old_pct REAL,old_margin REAL,validation TEXT,PRIMARY KEY(run_id,sheet,source_row,marketplace));
CREATE INDEX IF NOT EXISTS idx_items_master ON items(master_id,run_id);
CREATE INDEX IF NOT EXISTS idx_items_sku ON items(marketplace,sku);
CREATE TABLE IF NOT EXISTS sheet_maps(master_id TEXT,sheet TEXT,map_json TEXT,status TEXT,reason TEXT,updated_at TEXT,PRIMARY KEY(master_id,sheet));
CREATE TABLE IF NOT EXISTS changes(run_id INTEGER,master_id TEXT,sheet TEXT,marketplace TEXT,sku TEXT,field TEXT,old_value TEXT,new_value TEXT,kind TEXT);
CREATE INDEX IF NOT EXISTS idx_changes_master ON changes(master_id,run_id);
CREATE TABLE IF NOT EXISTS custom_maps(master_id TEXT,sheet TEXT,map_json TEXT,PRIMARY KEY(master_id,sheet));
CREATE TABLE IF NOT EXISTS sheet_reports(run_id INTEGER,master_id TEXT,position INTEGER,sheet TEXT,status TEXT,method TEXT,reason TEXT,products INTEGER,ok_products INTEGER,issue_products INTEGER,components INTEGER,warning TEXT,no_sku INTEGER);
CREATE INDEX IF NOT EXISTS idx_reports_run ON sheet_reports(run_id);
CREATE TABLE IF NOT EXISTS component_rows(run_id INTEGER,master_id TEXT,sheet TEXT,source_row INTEGER,sku TEXT,name TEXT);
CREATE INDEX IF NOT EXISTS idx_components_run ON component_rows(run_id);
CREATE TABLE IF NOT EXISTS ads_files(file_id INTEGER PRIMARY KEY AUTOINCREMENT,file_name TEXT,file_hash TEXT,marketplace TEXT,uploaded_at TEXT,total_rows INTEGER,used_rows INTEGER,note TEXT,store TEXT);
CREATE TABLE IF NOT EXISTS ads_rules(file_id INTEGER NOT NULL,sku TEXT NOT NULL,kategori TEXT,ads_pct REAL,roas REAL,source_sheet TEXT,source_row INTEGER,note TEXT);
CREATE INDEX IF NOT EXISTS idx_ads_rules ON ads_rules(sku,file_id);
CREATE TABLE IF NOT EXISTS ads_table(kategori TEXT PRIMARY KEY,pct REAL,source TEXT,updated_at TEXT);
'''

# Skema setara untuk Postgres (Neon). DOUBLE PRECISION dipakai agar angka Rupiah tidak kehilangan presisi.
PG_DDL=[
 'CREATE TABLE IF NOT EXISTS masters(master_id TEXT PRIMARY KEY, source_name TEXT NOT NULL, last_hash TEXT, last_run BIGINT, updated_at TEXT)',
 'CREATE TABLE IF NOT EXISTS runs(run_id BIGSERIAL PRIMARY KEY,master_id TEXT NOT NULL,source_name TEXT,file_hash TEXT,sync_time TEXT,sheet_count INTEGER,source_rows INTEGER,records INTEGER,issues INTEGER)',
 'CREATE TABLE IF NOT EXISTS items(run_id BIGINT NOT NULL,master_id TEXT NOT NULL,sheet TEXT NOT NULL,source_row INTEGER NOT NULL,marketplace TEXT NOT NULL,sku TEXT,name TEXT,hpp DOUBLE PRECISION,price DOUBLE PRECISION,old_fee DOUBLE PRECISION,old_pct DOUBLE PRECISION,old_margin DOUBLE PRECISION,validation TEXT,PRIMARY KEY(run_id,sheet,source_row,marketplace))',
 'CREATE INDEX IF NOT EXISTS idx_items_master ON items(master_id,run_id)',
 'CREATE INDEX IF NOT EXISTS idx_items_sku ON items(marketplace,sku)',
 'CREATE TABLE IF NOT EXISTS sheet_maps(master_id TEXT,sheet TEXT,map_json TEXT,status TEXT,reason TEXT,updated_at TEXT,PRIMARY KEY(master_id,sheet))',
 'CREATE TABLE IF NOT EXISTS changes(run_id BIGINT,master_id TEXT,sheet TEXT,marketplace TEXT,sku TEXT,field TEXT,old_value TEXT,new_value TEXT,kind TEXT)',
 'CREATE INDEX IF NOT EXISTS idx_changes_master ON changes(master_id,run_id)',
 'CREATE TABLE IF NOT EXISTS custom_maps(master_id TEXT,sheet TEXT,map_json TEXT,PRIMARY KEY(master_id,sheet))',
 'CREATE TABLE IF NOT EXISTS sheet_reports(run_id BIGINT,master_id TEXT,position INTEGER,sheet TEXT,status TEXT,method TEXT,reason TEXT,products INTEGER,ok_products INTEGER,issue_products INTEGER,components INTEGER,warning TEXT,no_sku INTEGER)',
 'ALTER TABLE sheet_reports ADD COLUMN IF NOT EXISTS no_sku INTEGER',
 'CREATE INDEX IF NOT EXISTS idx_reports_run ON sheet_reports(run_id)',
 'CREATE TABLE IF NOT EXISTS component_rows(run_id BIGINT,master_id TEXT,sheet TEXT,source_row INTEGER,sku TEXT,name TEXT)',
 'CREATE INDEX IF NOT EXISTS idx_components_run ON component_rows(run_id)',
 'ALTER TABLE items ADD COLUMN IF NOT EXISTS detail TEXT',
 'ALTER TABLE items ADD COLUMN IF NOT EXISTS ads_pct DOUBLE PRECISION',
 'ALTER TABLE items ADD COLUMN IF NOT EXISTS ads_cat TEXT',
 'CREATE TABLE IF NOT EXISTS ads_files(file_id BIGSERIAL PRIMARY KEY,file_name TEXT,file_hash TEXT,marketplace TEXT,uploaded_at TEXT,total_rows INTEGER,used_rows INTEGER,note TEXT)',
 'CREATE TABLE IF NOT EXISTS ads_rules(file_id BIGINT NOT NULL,sku TEXT NOT NULL,kategori TEXT,ads_pct DOUBLE PRECISION,roas DOUBLE PRECISION,source_sheet TEXT,source_row INTEGER,note TEXT)',
 'CREATE INDEX IF NOT EXISTS idx_ads_rules ON ads_rules(sku,file_id)',
 'ALTER TABLE ads_files ADD COLUMN IF NOT EXISTS store TEXT',
 'CREATE TABLE IF NOT EXISTS ads_table(kategori TEXT PRIMARY KEY,pct DOUBLE PRECISION,source TEXT,updated_at TEXT)',
]

ITEM_COLS=('run_id','master_id','sheet','source_row','marketplace','sku','name','hpp','price','old_fee','old_pct','old_margin','validation','detail','ads_pct','ads_cat')
REPORT_COLS=('run_id','master_id','position','sheet','status','method','reason','products','ok_products','issue_products','components','warning','no_sku')
COMPONENT_COLS=('run_id','master_id','sheet','source_row','sku','name')
CHANGE_COLS=('run_id','master_id','sheet','marketplace','sku','field','old_value','new_value','kind')

def is_postgres(target):
    return isinstance(target,str) and target.startswith(('postgres://','postgresql://'))

import threading,time as _time
_PG_SCHEMA_READY=set()      # target yang skemanya sudah disiapkan di proses ini
_PG_POOL=threading.local()  # satu koneksi Postgres per thread, dipakai ulang antar-panggilan
_PG_IDLE_CHECK=60           # detik: koneksi yang lama menganggur dicek dulu (Neon bisa memutus saat idle)

def _pg_connect(target):
    import psycopg
    from psycopg.rows import dict_row
    return psycopg.connect(target,row_factory=dict_row,connect_timeout=20,prepare_threshold=None,
                           keepalives=1,keepalives_idle=30,keepalives_interval=10,keepalives_count=3)

def _pg_get(target):
    """Koneksi Postgres yang dipakai ulang. Membuka koneksi baru ke Neon butuh beberapa kali bolak-balik
    jaringan (TLS + login), jadi koneksi disimpan dan hanya dibuat ulang bila terputus."""
    pool=getattr(_PG_POOL,'cons',None)
    if pool is None:pool=_PG_POOL.cons={}
    con,last=pool.get(target,(None,0))
    if con is not None and not con.closed and not con.broken:
        if _time.time()-last<_PG_IDLE_CHECK:
            if con.info.transaction_status!=0:con.rollback()   # 0 = IDLE: jangan bawa sisa transaksi sebelumnya
            return con
        try:
            con.rollback();con.execute('SELECT 1').fetchone();con.rollback();return con
        except Exception:
            try:con.close()
            except Exception:pass
    con=_pg_connect(target)
    if target not in _PG_SCHEMA_READY:
        # Semua perintah persiapan tabel dikirim dalam SATU kali kirim, dan hanya sekali per proses.
        con.execute(';\n'.join(PG_DDL));con.commit();_PG_SCHEMA_READY.add(target)
    pool[target]=(con,_time.time())
    return con

class Database:
    """Satu antarmuka untuk SQLite (lokal/sementara) dan Postgres (Neon, permanen).
    Query ditulis dengan placeholder '?' lalu diterjemahkan otomatis untuk Postgres."""
    def __init__(self,target):
        self.kind='postgres' if is_postgres(target) else 'sqlite'
        self.target=target
        if self.kind=='postgres':
            self.con=_pg_get(target)
        else:
            self.con=sqlite3.connect(target,timeout=30);self.con.row_factory=sqlite3.Row;self.con.executescript(DDL)
            cols=[r[1] for r in self.con.execute('PRAGMA table_info(items)')]
            for col,typ in (('detail','TEXT'),('ads_pct','REAL'),('ads_cat','TEXT')):
                if col not in cols:self.con.execute(f'ALTER TABLE items ADD COLUMN {col} {typ}');self.con.commit()
            if 'store' not in [r[1] for r in self.con.execute('PRAGMA table_info(ads_files)')]:
                self.con.execute('ALTER TABLE ads_files ADD COLUMN store TEXT');self.con.commit()
            if 'no_sku' not in [r[1] for r in self.con.execute('PRAGMA table_info(sheet_reports)')]:
                self.con.execute('ALTER TABLE sheet_reports ADD COLUMN no_sku INTEGER');self.con.commit()
    def _sql(self,sql):
        return sql.replace('?','%s') if self.kind=='postgres' else sql
    def execute(self,sql,params=()):
        if self.kind=='postgres':
            import psycopg
            fresh=self.con.info.transaction_status==0   # belum ada perintah di transaksi ini
            try:
                cur=self.con.cursor();cur.execute(self._sql(sql),params);return cur
            except psycopg.OperationalError:
                # Koneksi diputus server (mis. Neon idle). Sambung ulang dan ulangi SEKALI,
                # hanya bila ini perintah pertama transaksi (tidak ada perubahan yang bisa hilang).
                if not (fresh and (self.con.broken or self.con.closed)):raise
                pool=getattr(_PG_POOL,'cons',{});pool.pop(self.target,None)
                self.con=_pg_get(self.target)
                cur=self.con.cursor();cur.execute(self._sql(sql),params);return cur
        return self.con.execute(sql,params)
    def executemany(self,sql,rows):
        rows=list(rows)
        if not rows:return
        if self.kind=='postgres':
            with self.con.cursor() as cur:cur.executemany(self._sql(sql),rows)
        else:self.con.executemany(sql,rows)
    def bulk_insert(self,table,cols,rows):
        """Sisip banyak baris sekaligus. Postgres memakai COPY (jauh lebih cepat lewat internet)."""
        rows=list(rows)
        if not rows:return
        if self.kind=='postgres':
            with self.con.cursor() as cur:
                with cur.copy(f"COPY {table} ({','.join(cols)}) FROM STDIN") as cp:
                    for r in rows:cp.write_row(r)
        else:
            self.con.executemany(f"INSERT INTO {table}({','.join(cols)}) VALUES({','.join('?' for _ in cols)})",rows)
    def insert_id(self,sql,params,id_col):
        if self.kind=='postgres':
            return self.execute(sql+f' RETURNING {id_col}',params).fetchone()[id_col]
        return self.con.execute(sql,params).lastrowid
    def begin(self):
        if self.kind=='sqlite':self.con.execute('BEGIN')
        # Postgres: transaksi dimulai otomatis dan diakhiri commit()/rollback().
    def commit(self):self.con.commit()
    def rollback(self):self.con.rollback()
    def close(self):
        if self.kind=='postgres':
            # Koneksi tidak ditutup, hanya transaksinya diakhiri, supaya bisa dipakai ulang.
            try:
                self.con.rollback()
                pool=getattr(_PG_POOL,'cons',{})
                if self.target in pool:pool[self.target]=(self.con,_time.time())
            except Exception:
                try:self.con.close()
                except Exception:pass
            return
        self.con.close()
    def query_df(self,sql,params=()):
        import pandas as pd
        cur=self.execute(sql,params)
        cols=[d[0] for d in cur.description] if cur.description else []
        rows=cur.fetchall()
        data=[tuple(r[c] for c in cols) if self.kind=='postgres' else tuple(r) for r in rows]
        return pd.DataFrame.from_records(data,columns=cols)

def db_connect(target):
    return Database(target)

def storage_label(target):
    return 'Permanen · Neon Postgres' if is_postgres(target) else 'Sementara · SQLite di server'

def excel_col(ref):
    m=re.match(r'^([A-Z]+)',ref or '')
    return m.group(1) if m else ''

def num(v):
    try:
        if v is None or isinstance(v,bool) or str(v).strip()=='':return None
        n=float(v)
        return n if math.isfinite(n) else None
    except (ValueError,TypeError):return None

UNCALCULATED='#RUMUS_BELUM_DIHITUNG'

def cell_value(c,shared):
    v=c.find(M+'v')
    if v is not None and v.text is not None:
        if c.get('t')=='s':
            try:return shared[int(v.text)]
            except (ValueError,IndexError):return None
        return v.text
    if c.get('t')=='inlineStr':return ''.join(e.text or '' for e in c.iter(M+'t'))
    if v is None and c.find(M+'f') is not None:return UNCALCULATED   # rumus tanpa hasil tersimpan
    return None

_DIGITS='0123456789'

def _col_of(ref):
    """Huruf kolom dari referensi sel (mis. 'CC12' -> 'CC'); hasil sama persis dengan excel_col, tapi lebih cepat."""
    if not ref:return ''
    col=ref.rstrip(_DIGITS)
    if col and col.isalpha() and col.isupper() and col.isascii():return col
    return excel_col(ref)

_ROW_END=re.compile(rb'</(?:\w+:)?row>')
_V_SIMPLE=re.compile(rb'^\s*<(?:\w+:)?v>([^<&]*)</(?:\w+:)?v>\s*$')

def _cell_regex(cols):
    alt=b'|'.join(re.escape(c.encode()) for c in sorted(cols,key=len,reverse=True))
    return re.compile(rb'<(?:\w+:)?c\b([^>]*?)\br=(["\'])('+alt+rb')(\d+)\2([^>]*?)(?:/>|>(.*?)</(?:\w+:)?c>)',re.S)

_T_ATTR=re.compile(rb'\bt=(["\'])(.*?)\1')
_S_ATTR=re.compile(rb'\bs=(["\'])(\d+)\1')

class SheetRows:
    """Iterator baris sebuah sheet. Atribut `want` (set huruf kolom) dapat diisi setelah mapping
    diketahui; sejak itu hanya sel pada kolom yang dipakai yang diambil, langsung dari XML
    (jalur cepat). Sel berbentuk tidak biasa dibaca ulang dengan parser XML lengkap agar hasil identik."""
    def __init__(self,z,fn,shared):
        self.z=z;self.fn=fn;self.shared=shared;self.want=None;self._gen=None;self.last_row=0
        self.style_cols=set();self.row_styles={};self.xf_fonts=[]
    def __iter__(self):
        if self._gen is None:self._gen=self._rows()
        return self._gen
    def __next__(self):
        return next(iter(self))
    def _rows(self):
        shared=self.shared
        with self.z.open(self.fn) as fh:
            for _,el in LET.iterparse(fh,events=('end',),tag=M+'row',huge_tree=True):
                rownum=int(el.get('r','0'))
                vals={}
                for cell in el.iterchildren(M+'c'):
                    co=_col_of(cell.get('r'))
                    if co:
                        value=cell_value(cell,shared)
                        if value is not None:vals[co]=value
                        if cell.get('s'):self.row_styles.setdefault(rownum,{})[co]=int(cell.get('s'))
                el.clear(keep_tail=True)
                while el.getprevious() is not None:del el.getparent()[0]
                self.last_row=rownum
                yield rownum,vals
                if self.want is not None:break
        if self.want is not None:
            yield from self._fast_rows(self.last_row)
    def _slow_value(self,raw):
        root=LET.fromstring(b'<root xmlns="'+NS.encode()+b'">'+raw+b'</root>')
        cell=root[0] if len(root) else None
        return cell_value(cell,self.shared) if cell is not None else None
    def _fast_rows(self,after_row):
        rx=_cell_regex(self.want);shared=self.shared;import html as _h
        cur=None;vals={}
        with self.z.open(self.fn) as fh:
            buf=b''
            while True:
                chunk=fh.read(8*1024*1024)
                if chunk:
                    buf+=chunk
                    ends=list(_ROW_END.finditer(buf))
                    if not ends:continue
                    cut=ends[-1].end();part=buf[:cut];buf=buf[cut:]
                else:
                    part=buf;buf=b''
                for m in rx.finditer(part):
                    rownum=int(m.group(4))
                    if rownum<=after_row:continue
                    if rownum!=cur:
                        if cur is not None:yield cur,vals
                        cur=rownum;vals={}
                    attrs=m.group(1)+m.group(5);inner=m.group(6)
                    t=_T_ATTR.search(attrs);t=t.group(2) if t else None
                    if self.style_cols:
                        colname=m.group(3).decode()
                        if colname in self.style_cols:
                            sa=_S_ATTR.search(attrs)
                            if sa:self.row_styles.setdefault(rownum,{})[colname]=int(sa.group(2))
                    if inner is None:value=None
                    else:
                        sv=_V_SIMPLE.match(inner)
                        if sv and sv.group(1):
                            txt=sv.group(1).decode('utf-8')
                            if t==b's':
                                try:value=shared[int(txt)]
                                except (ValueError,IndexError):value=None
                            else:value=txt
                        else:
                            value=self._slow_value(m.group(0))
                    if value is not None:vals[m.group(3).decode()]=value
                if not chunk:break
        if cur is not None:yield cur,vals

INDEXED_COLORS=['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF',
 '800000','008000','000080','808000','800080','008080','C0C0C0','808080','9999FF','993366','FFFFCC','CCFFFF','660066','FF8080','0066CC','CCCCFF',
 '000080','FF00FF','FFFF00','00FFFF','800080','800000','008080','0000FF','00CCFF','CCFFFF','CCFFCC','FFFF99','99CCFF','FF99CC','CC99FF','FFCC99',
 '3366FF','33CCCC','99CC00','FFCC00','FF9900','FF6600','666699','969696','003366','339966','003300','333300','993300','993366','333399','333333']

def _theme_colors(z,targets):
    """Warna tema workbook dalam urutan indeks Excel: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink."""
    names=set(z.namelist())
    for t in targets+['theme/theme1.xml']:
        fn=t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join('xl',t))
        if fn not in names:continue
        try:root=ET.fromstring(z.read(fn))
        except ET.ParseError:continue
        scheme=next((e for e in root.iter() if e.tag.endswith('clrScheme')),None)
        if scheme is None:continue
        vals={}
        for child in scheme:
            key=child.tag.split('}')[-1];col=None
            for c in child:
                col=c.get('val') if c.tag.endswith('srgbClr') else (c.get('lastClr') or col)
            vals[key]=col
        order=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']
        return [vals.get(k) for k in order]
    return []

def _apply_tint(hexrgb,tint):
    import colorsys
    r,g,b=(int(hexrgb[i:i+2],16)/255 for i in (0,2,4))
    h,l,s=colorsys.rgb_to_hls(r,g,b)
    l=l*(1+tint) if tint<0 else l*(1-tint)+tint
    r,g,b=colorsys.hls_to_rgb(h,max(0,min(1,l)),s)
    return ''.join(f'{round(x*255):02X}' for x in (r,g,b))

def _xf_fonts(z,theme):
    """Untuk tiap gaya sel (cellXfs): (tebal?, warna huruf RRGGBB atau None)."""
    if 'xl/styles.xml' not in z.namelist():return []
    try:st=ET.fromstring(z.read('xl/styles.xml'))
    except ET.ParseError:return []
    fonts=[]
    fe=st.find(M+'fonts')
    for f in (fe if fe is not None else []):
        b=f.find(M+'b');bold=b is not None and b.get('val','1') not in ('0','false')
        c=f.find(M+'color');col=None
        if c is not None:
            attrs=' '.join(f'{k}="{v}"' for k,v in c.attrib.items()).encode()
            col=tab_color_hex(attrs,theme)
        fonts.append((bold,col))
    xe=st.find(M+'cellXfs');out=[]
    for x in (xe if xe is not None else []):
        fid=int(x.get('fontId',0))
        out.append(fonts[fid] if fid<len(fonts) else (False,None))
    return out

def is_red(hexrgb):
    if not hexrgb:return False
    import colorsys
    r,g,b=(int(hexrgb[i:i+2],16)/255 for i in (0,2,4))
    h,s,v=colorsys.rgb_to_hsv(r,g,b)
    return (h*360<=20 or h*360>=340) and s>=0.5 and v>=0.4

def tab_color_hex(attrs,theme):
    """Atribut <tabColor> (rgb / theme / indexed, opsional tint) -> RRGGBB."""
    a=dict((k.decode(),v.decode()) for k,v in re.findall(rb'(\w+)="([^"]*)"',attrs))
    col=None
    if a.get('rgb'):col=a['rgb'][-6:].upper()
    elif a.get('theme') is not None:
        try:col=theme[int(a['theme'])]
        except (ValueError,IndexError,TypeError):col=None
    elif a.get('indexed') is not None:
        try:col=INDEXED_COLORS[int(a['indexed'])]
        except (ValueError,IndexError):col=None
    if not col or not re.fullmatch('[0-9A-Fa-f]{6}',col):return None
    try:tint=float(a.get('tint',0))
    except ValueError:tint=0
    return _apply_tint(col.upper(),tint) if tint else col.upper()

def is_green(hexrgb):
    """Rona hijau apa pun. HANYA untuk laporan (tab hijau selain 92D050 tidak diproses, sama seperti program asli)."""
    if not hexrgb:return False
    import colorsys
    r,g,b=(int(hexrgb[i:i+2],16)/255 for i in (0,2,4))
    h,s,v=colorsys.rgb_to_hsv(r,g,b)
    return 70<=h*360<=170 and s>=0.15 and v>=0.25

def read_workbook(path):
    """Yield worksheet name, color flag and row iterator; zip remains open during iteration."""
    with zipfile.ZipFile(path) as z:
        shared=[]
        names=set(z.namelist())
        if 'xl/sharedStrings.xml' in names:
            with z.open('xl/sharedStrings.xml') as fh:
                for _,e in LET.iterparse(fh,events=('end',),tag=M+'si',huge_tree=True):
                    shared.append(''.join(t.text or '' for t in e.iter(M+'t')));e.clear(keep_tail=True)
                    while e.getprevious() is not None:del e.getparent()[0]
        wb=ET.fromstring(z.read('xl/workbook.xml'))
        rel=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        relmap={e.get('Id'):e.get('Target') for e in rel}
        theme=_theme_colors(z,[e.get('Target') for e in rel if (e.get('Type') or '').endswith('/theme')])
        xf_fonts=_xf_fonts(z,theme)
        for sh in wb.find(M+'sheets'):
            sheet=sh.get('name');target=relmap.get(sh.get('{'+REL+'}id'),'')
            fn=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target))
            if fn not in names:continue
            prefix=b''
            with z.open(fn) as fh:
                while len(prefix)<2_000_000:
                    chunk=fh.read(65536)
                    if not chunk:break
                    prefix+=chunk
                    if re.search(rb'<(?:\w+:)?sheetData\b',prefix):break
            head=re.split(rb'<(?:\w+:)?sheetData\b',prefix,maxsplit=1)[0]
            tc=re.search(rb'<(?:\w+:)?tabColor\b([^>]*)',head)
            color=tab_color_hex(tc.group(1),theme) if tc else None
            rgb=re.search(rb'\brgb="([0-9a-fA-F]+)"',tc.group(1)) if tc else None
            green=bool(rgb and rgb.group(1).decode().upper().endswith('92D050'))   # aturan program asli
            rows=SheetRows(z,fn,shared);rows.tab_color=color;rows.xf_fonts=xf_fonts
            yield sheet,green,rows

# Naikkan versi ini bila cara membaca/memetakan Excel berubah, agar file yang sama diproses ulang.
PARSER_VERSION='6.0-acuan-ads'

def file_sha256(path):
    h=hashlib.sha256(PARSER_VERSION.encode()+b'|')
    with open(path,'rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''):h.update(chunk)
    return h.hexdigest()

def column_index(col):
    n=0
    for c in col:n=n*26+ord(c)-64
    return n

def column_name(n):
    x=''
    while n>0:
        n,j=divmod(n-1,26);x=chr(65+j)+x
    return x

SECTION_TITLES={
    'tok':('SHOP TOKOPEDIA','TOKOPEDIA','TIKTOK','TIKTOK SHOP','TOKOPEDIA / TIKTOK','SHOP TOKOPEDIA / TIKTOK','TOKOPEDIA & TIKTOK'),
    'shp':('SHOPEE','SHOP SHOPEE'),
}

def _norm_label(v):
    return ' '.join(str(v or '').upper().split())

def header_mapping(sample):
    """Kenali kolom dari judul di baris 1-4: SKU, NAMA, HPP, lalu di tiap bagian marketplace
    (judul bagian di baris 1) cari HARGA JUAL (INC), AFF (nominal; tarif = kolom sebelahnya), dan L/R.
    Mengembalikan None bila ada judul yang tidak ditemukan."""
    head={rn:vals for rn,vals in sample if 1<=rn<=4}
    if not head:return None
    cols=sorted(set().union(*[set(v) for v in head.values()]),key=column_index)
    labels={c:[_norm_label(head.get(r,{}).get(c)) for r in (1,2,3,4)] for c in cols}
    row1={c:labels[c][0] for c in cols if labels[c][0]}
    def find(pred,start=0,end=10**9):
        for c in cols:
            i=column_index(c)
            if start<=i<end and any(pred(x) for x in labels[c] if x):return c
        return None
    sku=find(lambda x:x=='SKU');name=find(lambda x:x in('NAMA','NAMA PRODUK','NAMA BARANG'));hpp=find(lambda x:x.startswith('HPP'))
    if not (sku and name and hpp):return None
    mapping={'sku':sku,'name':name,'hpp':hpp}
    for prefix,titles in SECTION_TITLES.items():
        start=next((column_index(c) for c in cols if row1.get(c) in titles),None)
        if start is None:return None
        end=next((column_index(c) for c in cols if column_index(c)>start and c in row1),10**9)
        price=find(lambda x:x=='HARGA JUAL (INC)',start,end)
        fee=find(lambda x:x=='AFF',start,end)
        lr=find(lambda x:x=='L/R',column_index(fee) if fee else start,end)
        if not (price and fee and lr):return None
        mapping.update({f'{prefix}_price':price,f'{prefix}_fee':fee,f'{prefix}_rate':column_name(column_index(fee)+1),f'{prefix}_margin':lr})
    return mapping if set(mapping)==set(STANDARD) else None

def try_detect_mapping(sample):
    # Sama seperti program asli; tambahan: tebakan yang kolom SKU-nya jelas salah (nilai berulang) dilewati.
    for delta in range(-25,26):
        if delta==0:continue
        mapping={k:column_name(column_index(v)+delta) for k,v in STANDARD.items() if column_index(v)+delta>0}
        if len(mapping)!=len(STANDARD):continue
        ok,reason=assess_mapping(sample,mapping)
        if ok and sku_plausible(sample,mapping):return mapping,f'Geser {delta:+d} kolom; {reason}'
    return None,None

def ads_columns(sample,mapping):
    """Kolom ADS % per marketplace dan kolom KATEGORI ADS (hanya untuk informasi & penyesuaian file kategori ADS).
    Di semua master: judul 'ADS' (baris 3) ada 10 kolom sebelum L/R, ADS % tepat di sebelah kanannya.
    Dipakai hanya bila judulnya benar 'ADS'; kalau tidak, dianggap tidak ada. Tidak memengaruhi pembacaan lain."""
    head={rn:vals for rn,vals in sample if 1<=rn<=4}
    out={'TOKOPEDIA':None,'SHOPEE':None,'cat':None}
    for market,(_,_,_,mg) in MARKETS.items():
        i=column_index(mapping[mg])-10
        if i>=1 and _norm_label(head.get(3,{}).get(column_name(i)))=='ADS':out[market]=column_name(i+1)
    for c in sorted(head.get(3,{}),key=column_index):
        if _norm_label(head[3][c])=='KATEGORI ADS':out['cat']=c;break
    return out

def sku_plausible(rows,mapping):
    """Kolom SKU wajar bila baris yang berharga punya SKU yang cukup beragam (mencegah SKU terbaca '1')."""
    skus=[];
    for rn,r in rows:
        if rn<5:continue
        sku=str(r.get(mapping['sku'],'') or '').strip()
        if not sku or sku.upper() in ('SKU','NAMA SKU'):continue
        if any((num(r.get(mapping[k[0]])) or 0)>0 for k in MARKETS.values()):skus.append(sku)
    return len(skus)<5 or len(set(skus))/len(skus)>=0.5

MONEY_KEYS=('hpp','tok_price','tok_fee','tok_rate','tok_margin','shp_price','shp_fee','shp_rate','shp_margin')

def _blank(v):
    return v is None or (isinstance(v,str) and not v.strip())

def assess_mapping(rows,mapping,require_nonzero=False):
    """Validate candidate on sample product rows; reject blind cross-template offset matches."""
    inspected=0;checks=0;matched=0;sku_count=0;numeric_count=0;skus=set();priced=0
    for rn,r in rows:
        if rn<5:continue
        sku=str(r.get(mapping['sku'],'') or '').strip()
        if not sku or sku.upper() in ('SKU','NAMA SKU'):continue
        inspected+=1;sku_count+=bool(re.search('[A-Za-z0-9]',sku))
        if any((num(r.get(mapping[k[0]])) or 0)>0 for k in MARKETS.values()):skus.add(sku);priced+=1
        if num(r.get(mapping['hpp'])) is not None:numeric_count+=1
        for _,keys in MARKETS.items():
            p,f,rate,_=keys
            price=num(r.get(mapping[p]));fee=num(r.get(mapping[f]));pct=num(r.get(mapping[rate]))
            if price is None or fee is None or pct is None or price<=0:continue
            if require_nonzero and fee<=0:continue
            checks+=1
            if abs(price*pct-fee)<=max(3,abs(fee)*0.002):matched+=1
        if inspected>=65:break
    if inspected<1:return False,'Tidak ada SKU pada baris data'
    if priced==0:return False,'Sheet tidak berisi harga jual di kolom HARGA JUAL (INC), jadi tidak ada yang bisa dianalisis'
    if checks<2:return False,'Bukti hitungan komisi tidak cukup (harga × tarif = nominal)'
    ratio=matched/checks
    if ratio<0.80:return False,f'Perhitungan komisi tidak cocok ({matched}/{checks} contoh); mapping ditahan'
    if sku_count/inspected<0.8:return False,'Kolom SKU tidak meyakinkan'
    return True,f'Terverifikasi {matched}/{checks} perhitungan ({ratio:.0%}) pada sampel'

def validate(rec,ads_found=True):
    """V6.0: komisi awal = kolom ADS master (ADS Rp dan ADS %). Kolom AFF tidak dipakai dalam hitungan."""
    errs=[]
    if not rec['sku']:errs.append('SKU_KOSONG')
    if rec['price'] is None or rec['price']<=0:errs.append('HARGA_TIDAK_VALID')
    if not ads_found:errs.append('KOLOM_ADS_TIDAK_DITEMUKAN')
    else:
        if rec['old_pct'] is None or not 0<=rec['old_pct']<=100:errs.append('ADS_PERSEN_TIDAK_VALID')
        if rec['old_fee'] is None or rec['old_fee']<0:errs.append('BIAYA_ADS_TIDAK_VALID')
    if rec['old_margin'] is None:errs.append('MARGIN_TIDAK_VALID')
    if rec['hpp'] is None or rec['hpp']<0:errs.append('HPP_TIDAK_VALID')
    if not errs and abs(rec['price']*rec['old_pct']/100-rec['old_fee'])>max(3,rec['old_fee']*0.002):errs.append('BIAYA_ADS_TIDAK_COCOK')
    return 'OK' if not errs else '; '.join(errs)

# ---------------------------------------------------------------------------
# V5.3 · Algoritma "Margin Berjarak Aman"
# Margin master = margin bersih (sudah dikurangi komisi affiliate awal).
#   Margin sebelum affiliate (M) = margin master + biaya komisi awal.
# Aturan pokok: setelah komisi baru (C), SISA MARGIN >= k x KOMISI, dengan k > 1,
#   sehingga komisi tidak pernah melebihi sisa margin dan tidak mepet dengannya.
#   M - C >= k*C  ->  C <= M / (1+k)   (batas komisi per produk)
# Mode menentukan jarak aman k:
#   Agresif     k=1.25 (sisa margin >= 1,25x komisi; komisi maks ~44% margin)
#   Seimbang    k=1.50 (sisa margin >= 1,5x komisi;  komisi maks 40% margin)
#   Konservatif k=2.00 (sisa margin >= 2x komisi;    komisi maks ~33% margin)
# Setiap produk disesuaikan ke batas komisinya (dibulatkan ke bawah, kelipatan 1%):
#   NAIK bila komisi awal di bawah batas, TURUNKAN bila di atas batas,
#   TETAP bila sudah tepat, NONAKTIF bila komisi 1% pun tidak memenuhi jarak aman.
# ---------------------------------------------------------------------------
MODES={'EKSTREM':1.00,'AGRESIF':1.25,'SEIMBANG':1.50,'KONSERVATIF':2.00}
MIN_PCT=2            # komisi minimum; bila 2% tidak muat, pakai 1% (V5.9). Nonaktif hanya bila margin sudah minus dari awal
LOSS_TOLERANCE_PCT=1.5  # demi komisi minimum, rugi per unit boleh sampai 1,5% harga jual; lebih dari itu -> nonaktif (bisa diubah di sidebar)

def _rp(v):
    return 'Rp '+f'{v:,.0f}'.replace(',','.')

def analyze(rec, mode='EKSTREM', min_profit=0, max_pct=30, target_pct=30, step=1.0, max_increase=None,
            min_pct=MIN_PCT, loss_tolerance_pct=LOSS_TOLERANCE_PCT):
    if step != 1.0: raise ValueError('Kelipatan wajib 1 poin persentase')
    if mode not in MODES: raise ValueError('Mode tidak dikenal')
    k=MODES[mode]
    out={'status':'VALIDASI DATA','proposed_pct':None,'proposed_fee':None,'margin_before':None,'margin_new':None,'safe_cap':None,
         'hard_cap':None,'affiliate_share':None,'reason':'','balance':None,'auto_eligible':False}
    if rec['validation']!='OK':out['reason']=rec['validation'];return out
    if max_increase is not None and (not math.isfinite(float(max_increase)) or max_increase < 0):raise ValueError('Batas kenaikan tidak valid')
    price=float(rec['price']);old=float(rec['old_pct']);fee=float(rec['old_fee']);after=float(rec['old_margin'])
    before=after+fee;out['margin_before']=before
    min_profit=max(float(min_profit),0.0);limit=min(float(max_pct),float(target_pct))
    floor_pct=float(min_pct or 0);tol=max(float(loss_tolerance_pct or 0),0.0)
    if before<min_profit and min_profit>0:
        out.update(status='REVIEW NONAKTIF',reason=f'Margin sebelum affiliate {_rp(before)} sudah di bawah margin minimum {_rp(min_profit)}; tidak ada ruang untuk komisi.')
        return out
    margin_cap=max(before,0.0)/(1+k)*100/price
    cap=max(0.0,min(limit,margin_cap,(before-min_profit)*100/price))
    out.update(safe_cap=cap,hard_cap=cap)
    cap_i=math.floor(cap+1e-9);eps=1e-8
    floor=False
    if cap_i<floor_pct and limit+eps>=1:
        # Batas aman di bawah komisi minimum.
        # V5.9: margin sebelum affiliate sudah minus dari awal -> review nonaktif.
        #       Selain itu coba komisi minimum (2%); bila rugi melewati batas, turun ke 1% (tetap aktif).
        if before<-0.01:
            out.update(status='REVIEW NONAKTIF',reason=f'Margin sebelum affiliate {_rp(before)} sudah minus dari awal; produk direview untuk dinonaktifkan dari affiliate.')
            return out
        def _ok(p):
            rf=before-price*p/100
            return (rf+0.01>=min_profit) if min_profit>0 else (rf+0.01>=-price*tol/100)
        pick=None
        for p in ([floor_pct] if limit+eps>=floor_pct else [])+[1.0]:
            if _ok(p):pick=p;break
        if pick is None:pick=1.0   # margin masih positif: tetap 1%, tidak dinonaktifkan
        floor=True;floor_pct=pick;cap=pick;cap_i=int(round(pick));out.update(hard_cap=cap)
    elif cap_i<1:
        out.update(status='REVIEW NONAKTIF',reason=f'Margin sebelum affiliate {_rp(before)} terlalu tipis: komisi 1% pun membuat sisa margin kurang dari {k:g}x komisi.')
        return out
    if old>cap+eps:
        new=cap_i
        why='melewati batas komisi yang diatur' if limit<min(margin_cap,(before-min_profit)*100/price) else f'membuat sisa margin kurang dari {k:g}x komisi'
        reason=f'Komisi awal {old:g}% {why}; disesuaikan turun ke {new}%.'
    elif cap_i>old+eps:
        new=cap_i
        if max_increase is not None:new=max(min(new,math.floor(old+float(max_increase)+1e-9)),math.ceil(old-eps))
        if new<floor_pct-eps and cap_i>=floor_pct-eps:new=int(round(floor_pct))   # komisi minimum tetap berlaku, juga saat kenaikan dibatasi
        reason=f'Margin masih longgar; komisi disesuaikan naik ke {new}%.'
        if new<cap_i:reason+=f' Dibatasi kenaikan per evaluasi (batas margin {cap_i}%).'
    else:
        new=old
        reason='Komisi awal sudah pas dengan margin produk; tidak perlu diubah.'
    cost=price*new/100;remain=before-cost
    if floor:
        pass   # V5.9: margin positif selalu tetap aktif minimal 1%
    elif remain<-0.01 or remain+0.01<k*cost or remain+0.01<min_profit:
        out.update(status='VALIDASI DATA',reason='Pemeriksaan akhir perlindungan margin gagal');return out
    status='NAIK' if new>old+eps else ('TURUNKAN' if new<old-eps else 'TETAP')
    if floor:
        if remain>0.5:extra=f'sisa margin {_rp(remain)} lebih kecil dari {k:g}x komisi {_rp(cost)}, tetapi masih untung'
        elif remain>=-0.5:extra='impas (sisa margin Rp 0)'
        elif -remain<=price*tol/100+0.01:extra=f'rugi {_rp(-remain)} per unit ({_pct_txt(-remain/price*100)} harga), masih dalam batas rugi {_pct_txt(tol)}'
        else:extra=f'rugi {_rp(-remain)} per unit ({_pct_txt(-remain/price*100)} harga); tetap aktif di 1% karena margin awal masih positif'
        reason=(f'Komisi minimum {floor_pct:g}% diberlakukan' if floor_pct>=MIN_PCT else f'Komisi {MIN_PCT}% tidak muat; komisi diturunkan ke {floor_pct:g}% supaya tetap aktif')+f' ({_rp(cost)}): {extra}.'
        if status=='TURUNKAN':reason=f'Komisi awal {old:g}% terlalu besar untuk margin produk; '+reason[0].lower()+reason[1:]
    elif status!='TETAP' or old>0:
        reason+=f' Sisa margin {_rp(remain)} = {remain/cost:.2f}x komisi {_rp(cost)}.' if cost>0 else ''
    out['floor_applied']=floor
    out.update(status=status,proposed_pct=round(new,4),proposed_fee=cost,margin_new=remain,balance=remain-cost,
               affiliate_share=cost/before,reason=reason,auto_eligible=status in ('NAIK','TURUNKAN'))
    return out

def diff_changes(rid, master_id, prev_rows, cur_rows):
    """Bandingkan dua snapshot master yang sama. SKU duplikat diabaikan agar tidak menggabungkan baris yang salah."""
    previous={(r['sheet'],r['marketplace'],r['sku']):r for r in prev_rows if r['validation']!='SKU_DUPLIKAT_DI_MASTER'}
    current={(r['sheet'],r['marketplace'],r['sku']):r for r in cur_rows if r['validation']!='SKU_DUPLIKAT_DI_MASTER'}
    change_rows=[]
    for k in set(previous)|set(current):
        a=previous.get(k);b=current.get(k)
        if a is None or b is None:
            change_rows.append((rid,master_id,*k,'ROW',str(a is not None),str(b is not None),'ADDED' if b else 'REMOVED'))
        else:
            for fld in ('price','hpp','old_pct','old_fee','old_margin'):
                v1=a[fld];v2=b[fld]
                if v1!=v2:change_rows.append((rid,master_id,*k,fld,str(v1),str(v2),'MODIFIED'))
    return change_rows

MARKET_LABEL={'TOKOPEDIA':'Tokopedia','SHOPEE':'Shopee'}
VALIDATION_TEXT={'SKU_KOSONG':'SKU kosong','HARGA_TIDAK_VALID':'harga jual kosong/0',
                 'ADS_PERSEN_TIDAK_VALID':'ADS % kosong atau di luar 0-100%','BIAYA_ADS_TIDAK_VALID':'ADS Rp kosong/negatif',
                 'BIAYA_ADS_TIDAK_COCOK':'ADS Rp tidak sama dengan harga x ADS %','KOLOM_ADS_TIDAK_DITEMUKAN':'kolom ADS tidak ditemukan di sheet ini (judul ADS harus 10 kolom sebelum L/R)',
                 'MARGIN_TIDAK_VALID':'L/R kosong','HPP_TIDAK_VALID':'HPP kosong/negatif',
                 # kode lama (snapshot sebelum V6.0)
                 'KOMISI_TIDAK_VALID':'AFF % kosong atau di luar 0-100%','BIAYA_AFF_TIDAK_VALID':'AFF Rp kosong/negatif','BIAYA_KOMISI_TIDAK_COCOK':'AFF Rp tidak sama dengan harga x AFF %'}

def cell_detail(r,mapping,market,rn,rec,adscol=None):
    """Sebut alamat sel yang membuat baris ini tidak valid, mis. 'CC38 Harga jual Tokopedia kosong'."""
    p,f,rate,margin=MARKETS[market];mk=MARKET_LABEL.get(market,market);out=[]
    arate=(adscol or {}).get(market);afee=column_name(column_index(arate)-1) if arate else None
    cells=[('hpp',mapping['hpp'],'HPP'),(p,mapping[p],f'Harga jual {mk}')]
    if arate:cells+=[('ads_rp',afee,f'ADS Rp {mk}'),('ads_pct',arate,f'ADS % {mk}')]
    cells.append((margin,mapping[margin],f'L/R {mk}'))
    for key,col,lbl in cells:
        raw=r.get(col);ref=f'{col}{rn}';v=num(raw)
        if _blank(raw):out.append(f'{ref} {lbl} kosong')
        elif raw==UNCALCULATED:out.append(f'{ref} {lbl} berisi rumus yang belum dihitung (buka lalu simpan ulang file di Excel)')
        elif v is None:out.append(f'{ref} {lbl} = {str(raw)[:20]}')
        elif key==p and v<=0:out.append(f'{ref} {lbl} = 0')
        elif key=='hpp' and v<0:out.append(f'{ref} {lbl} negatif')
    if not out and 'BIAYA_ADS_TIDAK_COCOK' in rec['validation'] and arate:
        out.append(f'{afee}{rn} ADS Rp {mk} tidak sama dengan {mapping[p]}{rn} x {arate}{rn}')
    if not out:out=[VALIDATION_TEXT.get(x.strip(),x.strip()) for x in rec['validation'].split(';') if x.strip()!='SKU_KOSONG']
    return '; '.join(out)

def looks_like_product_sheet(head_rows):
    """Sheet tidak hijau yang punya judul SKU dan HARGA JUAL (INC): kemungkinan berisi data produk."""
    labels={_norm_label(v) for _,vals in head_rows for v in vals.values()}
    return 'SKU' in labels and 'HARGA JUAL (INC)' in labels

BUNDLE_SHEET=re.compile(r'PAKET|BUNDL',re.I)
BUNDLE_NAME=re.compile(r'PAKET|BUNDL|\bSET\b',re.I)
DO_NOT_UPLOAD=re.compile(r'JANGAN',re.I)   # penanda manual "JANGAN DI UP": tidak pernah dipilih otomatis
MAX_BUNDLE_BLOCK=12   # paket + isinya; blok lebih panjang dianggap daftar produk biasa

def looks_like_bundle(rows,mapping):
    """Sheet berbentuk daftar paket: blok-blok (dipisah baris kosong) yang baris pertamanya berharga dan
    baris di bawahnya tanpa harga, atau baris pertamanya bernama PAKET/BUNDLING/SET. Minimal 3 blok, 60% cocok."""
    def filled(r):return bool(str(r.get(mapping['sku'],'') or '').strip() or str(r.get(mapping['name'],'') or '').strip())
    def priced(r):return any((num(r.get(mapping[k[0]])) or 0)>0 for k in MARKETS.values())
    blocks=[];cur=[];last=-10
    for rn,r in rows:
        if rn<5 or not filled(r):continue
        if rn!=last+1 and cur:blocks.append(cur);cur=[]
        cur.append(r);last=rn
    if cur:blocks.append(cur)
    multi=[b for b in blocks if 2<=len(b)<=MAX_BUNDLE_BLOCK]
    if len(multi)<3:return False
    good=sum(1 for b in multi if priced(b[0]) and (not any(priced(x) for x in b[1:]) or BUNDLE_NAME.search(str(b[0].get(mapping['name'],'') or ''))))
    return good/len(multi)>=0.6

def _red_text(rows_obj,rn,mapping):
    """True bila sel SKU atau nama pada baris ini berhuruf merah."""
    if rows_obj is None or not rows_obj.xf_fonts:return False
    st=rows_obj.row_styles.get(rn,{})
    for col in (mapping['sku'],mapping['name']):
        xf=st.get(col)
        if xf is not None and xf<len(rows_obj.xf_fonts) and is_red(rows_obj.xf_fonts[xf][1]):return True
    return False

def _bundle_roles(rows,mapping,stats,rows_obj=None):
    """Beri peran tiap baris di sheet paket: baris pertama blok = 'product', sisanya = 'component'.
    Blok = baris berisi SKU/nama yang berurutan tanpa baris kosong. Blok terlalu panjang -> semua 'product'."""
    block=[];last=-10
    def flush():
        if not block:return
        if len(block)<=MAX_BUNDLE_BLOCK:
            if _red_text(rows_obj,block[0][0],mapping):
                # Paket bertanda merah (judul blok berhuruf merah) tidak dipakai, beserta isinya.
                yield block[0][0],block[0][1],'red_bundle'
                for rn,r in block[1:]:yield rn,r,'red_component'
                return
            yield block[0][0],block[0][1],'product'
            for rn,r in block[1:]:yield rn,r,'component'
        else:
            stats['long_blocks']+=1
            for rn,r in block:yield rn,r,'product'
    for rn,r in rows:
        if rn<5:continue
        filled=bool(str(r.get(mapping['sku'],'') or '').strip() or str(r.get(mapping['name'],'') or '').strip())
        if not filled:continue
        if rn!=last+1:
            yield from flush();block=[]
        block.append((rn,r));last=rn
    yield from flush()

def _margin_ratio(r):
    m,p=r.get('old_margin'),r.get('price')
    return m/p if (m is not None and p) else float('-inf')

def dup_score(r,order):
    """Urutan pilih baris dari SKU dobel: valid > L/R tidak minus > L/R/harga terbesar > paling awal."""
    m=r.get('old_margin')
    return (r['validation']=='OK', m is not None and m>=0, _margin_ratio(r), -order)

def dup_reason(best,other):
    if best['validation']=='OK' and other['validation']!='OK':return 'data lebih lengkap'
    bm,om=best.get('old_margin'),other.get('old_margin')
    if (bm is not None and bm>=0) and not (om is not None and om>=0):return 'L/R tidak minus'
    if _margin_ratio(best)>_margin_ratio(other):return 'margin lebih sehat'
    return 'baris lebih awal'

def sync_many(paths, db_path, overrides=None):
    """Independent source snapshot for each master; transaction per file. Invalid tabs skipped."""
    overrides=overrides or {};results=[];ads_known=None
    con=db_connect(db_path)
    for r in con.execute("SELECT master_id,sheet,map_json FROM custom_maps"):
        overrides.setdefault((r["master_id"],r["sheet"]),json.loads(r["map_json"]))
    try:
        for path in paths:
            filename=os.path.basename(path);master_id=filename.casefold()
            filehash=file_sha256(path)
            old=con.execute('SELECT last_hash,last_run FROM masters WHERE master_id=?',(master_id,)).fetchone()
            has_override=any(k[0]==master_id for k in overrides)
            if old and old['last_hash']==filehash and not has_override:
                results.append({'file':filename,'status':'UNCHANGED','run_id':old['last_run']});continue
            now=datetime.now(timezone.utc).isoformat()
            parsed=[];maprows=[];skipped=[];countsheet=0;source=0;issues=0;component_rows=0
            reports=[];components=[];raw_rows={};bundle_seen={}
            for position,(sheet,green,iterator) in enumerate(read_workbook(path)):
                if not green:
                    head=[]
                    for rn,r in iterator:
                        if rn>4:break
                        head.append((rn,r))
                    if looks_like_product_sheet(head):
                        col=getattr(iterator,'tab_color',None)
                        other_green=is_green(col)
                        reports.append({'position':position,'sheet':sheet,'status':'TIDAK HIJAU','method':'-',
                                        'reason':(f'Tab berwarna hijau lain (#{col}), bukan hijau 92D050; sheet tidak diproses' if other_green else 'Tab tidak berwarna hijau 92D050, sheet tidak diproses'),
                                        'products':0,'ok_products':0,'issue_products':0,'components':0,
                                        'warning':(f'Tab hijau #{col} berbeda dari hijau 92D050 yang dipakai program. Ganti ke 92D050 bila sheet ini perlu dianalisis.' if other_green else 'Berisi judul SKU dan HARGA JUAL (INC). Warnai tab hijau 92D050 bila sheet ini perlu dianalisis.')})
                    continue
                countsheet+=1
                it=iter(iterator);sample=[]
                for j,(rn,r) in enumerate(it):
                    sample.append((rn,r))
                    if j>=85:break
                # Urutan sama dengan program asli: mapping manual / posisi standar, lalu tebakan geser kolom.
                # Judul kolom hanya dipakai bila posisi standar gagal DAN (tebakan gagal atau judul kolom terverifikasi),
                # karena judul kolom adalah bukti, sedangkan geser kolom hanya tebakan (kasus CARBIDE).
                manual=(master_id,sheet) in overrides
                mapping=overrides.get((master_id,sheet)) or STANDARD
                method='Mapping manual' if manual else 'Posisi standar'
                ok,reason=assess_mapping(sample,mapping)
                if not ok and not manual:
                    hm=header_mapping(sample);hm_ok=False
                    if hm:
                        hm_ok,hm_reason=assess_mapping(sample,hm)
                    if hm_ok:
                        mapping=hm;ok=True;reason='Kolom dikenali dari judul kolom; '+hm_reason;method='Judul kolom'
                    else:
                        detected,detected_reason=try_detect_mapping(sample)
                        if detected:
                            mapping=detected;ok=True;reason=detected_reason;method='Tebakan geser kolom'
                if not ok:
                    skipped.append({'sheet':sheet,'reason':reason});maprows.append((sheet,mapping,'SKIPPED',reason))
                    reports.append({'position':position,'sheet':sheet,'status':'DILEWATI','method':'-','reason':reason,'products':0,'ok_products':0,'issue_products':0,'components':0,
                                    'warning':f'Sheet hijau TIDAK diproses: {reason}'})
                    continue
                report={'position':position,'sheet':sheet,'status':'DIPROSES','method':method,'reason':reason,'components':0,'no_sku':0,'uncalculated':0,'tab_color':getattr(iterator,'tab_color',None)};reports.append(report)
                maprows.append((sheet,mapping,'VALIDATED',reason))
                adscol=ads_columns(sample,mapping)
                if isinstance(iterator,SheetRows):
                    iterator.want=set(mapping.values())|{c for c in adscol.values() if c}|{column_name(column_index(adscol[m])-1) for m in MARKETS if adscol[m]}
                # Mode paket bundling: sheet bernama PAKET/BUNDLING berisi blok yang dipisah baris kosong.
                # Baris pertama tiap blok = produk paket; baris di bawahnya = isi paket (bukan produk yang dijual terpisah).
                report['long_blocks']=0;report['red_bundles']=0;report['dup_bundles']=0;bstats=report
                rows_iter=__import__('itertools').chain(sample,it);bundle_mode=False
                if BUNDLE_SHEET.search(sheet):
                    if isinstance(iterator,SheetRows):iterator.style_cols={mapping['sku'],mapping['name']}
                    buffered=list(rows_iter);rows_iter=iter(buffered)
                    bundle_mode=looks_like_bundle(buffered,mapping)
                    if not bundle_mode:report['reason']='Nama sheet mengandung PAKET/BUNDLING tetapi bentuknya bukan daftar paket; dibaca seperti sheet biasa. '+report['reason']
                if bundle_mode:report['method']+=' + mode paket';report['reason']='Mode paket bundling: baris pertama tiap blok = produk paket, baris di bawahnya = isi paket. '+report['reason']
                rows_iter=_bundle_roles(rows_iter,mapping,bstats,iterator if isinstance(iterator,SheetRows) else None) if bundle_mode else ((rn,r,'product') for rn,r in rows_iter)
                for rn,r,role in rows_iter:
                    if rn<5:continue
                    if role in ('component','red_bundle','red_component'):
                        label={'component':'[isi paket] ','red_bundle':'[PAKET MERAH - tidak dipakai] ','red_component':'[isi paket merah] '}[role]
                        if role=='red_bundle':report['red_bundles']+=1
                        else:component_rows+=1;report['components']+=1
                        components.append((sheet,rn,str(r.get(mapping['sku'],'') or '').strip(),label+str(r.get(mapping['name'],'') or '').strip()));continue
                    sku=str(r.get(mapping['sku'],'') or '').strip()
                    if sku.upper() in ('SKU','NAMA SKU'):continue
                    no_sku=False
                    if not sku:
                        # Baris tanpa SKU tapi berisi nilai (HPP/harga/margin bukan 0, atau error rumus) = produk yang belum punya SKU.
                        if not any(not _blank(r.get(mapping[k])) and (num(r.get(mapping[k])) is None or num(r.get(mapping[k]))!=0) for k in MONEY_KEYS):continue
                        no_sku=True;sku=f'(TANPA SKU) {sheet} baris {rn}';report['no_sku']+=1
                    blank_money=all(_blank(r.get(mapping[k])) for k in MONEY_KEYS)   # mis. komponen isi set: tetap tampil, tidak dihitung dobel
                    source+=1
                    report['uncalculated']+=sum(r.get(mapping[k])==UNCALCULATED for k in MONEY_KEYS)
                    for market,keys in MARKETS.items():
                        p,f,rate,margin=keys
                        rateval=num(r.get(mapping[rate]))
                        # V6.0: acuan komisi awal = kolom ADS (nominal + persen), bukan AFF.
                        adsv=num(r.get(adscol[market])) if adscol[market] else None
                        adsrp=num(r.get(column_name(column_index(adscol[market])-1))) if adscol[market] else None
                        rec={'master_id':master_id,'sheet':sheet,'source_row':rn,'marketplace':market,'sku':sku,'name':str(r.get(mapping['name'],'') or '').strip(),'hpp':num(r.get(mapping['hpp'])),'price':num(r.get(mapping[p])),'old_fee':adsrp,'old_pct':adsv*100 if adsv is not None else None,'old_margin':num(r.get(mapping[margin]))}
                        rec['ads_pct']=adsv*100 if adsv is not None else None
                        rec['ads_cat']=(str(r.get(adscol['cat']) or '').strip() or None) if adscol['cat'] else None
                        rec['_blank_money']=blank_money
                        rec['validation']=validate(dict(rec,sku='') if no_sku else rec,ads_found=bool(adscol[market]))
                        rec['detail']=cell_detail(r,mapping,market,rn,rec,adscol) if rec['validation']!='OK' else None
                        if no_sku:rec['detail']=f"{mapping['sku']}{rn} SKU kosong"+('; '+rec['detail'] if rec['detail'] and rec['detail']!='SKU kosong' else '')
                        parsed.append(rec)
                        if rec['validation']!='OK':issues+=1
            if not countsheet:
                results.append({'file':filename,'status':'NO_GREEN_SHEETS','sheets':0,'report':reports});continue
            # Duplicate SKU inside same master and marketplace, including cross-sheet, blocks export.
            # SKU dobel di dalam satu master (per marketplace): pilih SATU baris, sisanya ditahan (tetap tampil).
            # Prioritas: data valid > L/R tidak minus > margin paling sehat (L/R / harga) > baris paling awal.
            groups=collections.defaultdict(list)
            for i,r in enumerate(parsed):
                if not r.get('_blank_money'):groups[(r['marketplace'],r['sku'])].append((i,r))
            dup_dropped=collections.Counter()
            for (market,sku_),members in groups.items():
                if len(members)<2:continue
                locs={id(r):f"{r['sheet']} baris {r['source_row']}" for _,r in members}
                if DO_NOT_UPLOAD.search(str(sku_)) or str(sku_).startswith('#'):
                    # Penanda "jangan upload" atau SKU berisi error Excel (#N/A, #REF!): tidak pernah dipilih otomatis.
                    label='SKU penanda "jangan upload"' if DO_NOT_UPLOAD.search(str(sku_)) else f'SKU berisi error Excel {sku_}'
                    for _,r in members:
                        if r['validation']=='OK':issues+=1
                        r['validation']='SKU_DUPLIKAT_DI_MASTER'
                        r['detail']=f'{label}; juga ada di: '+', '.join(v for k,v in locs.items() if k!=id(r))
                    continue
                best_i,best=max(members,key=lambda m:dup_score(m[1],m[0]))
                reasons={id(r):dup_reason(best,r) for _,r in members if r is not best}
                for _,r in members:
                    if r is best:
                        note=f"Dipilih dari {len(members)} baris SKU dobel (lainnya: {', '.join(v for k,v in locs.items() if k!=id(r))})"
                        r['detail']=(r['detail']+'; ' if r.get('detail') else '')+note
                        continue
                    if r['validation']=='OK':issues+=1
                    r['validation']='SKU_DUPLIKAT_DI_MASTER';dup_dropped[r['sheet']]+=1
                    r['detail']=f"SKU dobel; yang dipakai: {locs[id(best)]} ({reasons[id(r)]})"
            # Ringkasan per sheet: produk = baris sumber; bermasalah bila salah satu marketplace tidak OK.
            prod=collections.defaultdict(lambda:True)
            for r in parsed:prod[(r['sheet'],r['source_row'])]&=(r['validation']=='OK')
            for rep_ in reports:
                if rep_['status']!='DIPROSES':continue
                rows_=[v for (sh,_),v in prod.items() if sh==rep_['sheet']]
                rep_['products']=len(rows_);rep_['ok_products']=sum(rows_);rep_['issue_products']=len(rows_)-sum(rows_)
                warn=[]
                if rep_['method']=='Tebakan geser kolom':warn.append('Kolom ditebak dari pola geser, bukan dari judul kolom. Cek beberapa SKU di tab Detail.')
                if rep_.get('no_sku'):warn.append(f"{rep_['no_sku']} produk punya harga/HPP tetapi SKU kosong (lihat tab Validasi).")
                if dup_dropped.get(rep_['sheet']):rep_['reason']=f"{dup_dropped[rep_['sheet']]} baris SKU dobel tidak dipakai (dipilih margin paling sehat). "+rep_['reason']
                if rep_.get('red_bundles'):rep_['reason']=f"{rep_['red_bundles']} paket bertanda merah tidak dipakai (lihat daftar di file laporan). "+rep_['reason']
                if rep_.get('long_blocks'):warn.append(f"{rep_['long_blocks']} blok lebih dari {MAX_BUNDLE_BLOCK} baris tanpa pemisah; dibaca sebagai produk biasa, bukan paket. Cek apakah sheet ini memang paket bundling.")
                if rep_.get('uncalculated'):warn.append(f"{rep_['uncalculated']} sel berisi rumus yang belum dihitung. Buka file di Excel, simpan ulang, lalu upload lagi.")
                if rep_.get('tab_color') and rep_['tab_color']!='92D050':rep_['reason']=f"Tab hijau #{rep_['tab_color']}; "+rep_['reason']
                if rep_['products']==0:warn.append('Tidak ada produk yang terbaca.')
                elif rep_['products']>=5 and rep_['issue_products']/rep_['products']>=0.2:warn.append(f"{rep_['issue_products']} dari {rep_['products']} produk berstatus validasi data.")
                rep_['warning']=' '.join(warn)
            try:
                con.begin()
                rid=con.insert_id('INSERT INTO runs(master_id,source_name,file_hash,sync_time,sheet_count,source_rows,records,issues) VALUES (?,?,?,?,?,?,?,?)',(master_id,filename,filehash,now,countsheet,source,len(parsed),issues),'run_id')
                con.bulk_insert('items',ITEM_COLS,[(rid,r['master_id'],r['sheet'],r['source_row'],r['marketplace'],r['sku'],r['name'],r['hpp'],r['price'],r['old_fee'],r['old_pct'],r['old_margin'],r['validation'],r.get('detail'),r.get('ads_pct'),r.get('ads_cat')) for r in parsed])
                con.bulk_insert('sheet_reports',REPORT_COLS,[(rid,master_id,x['position'],x['sheet'],x['status'],x['method'],x['reason'],x['products'],x['ok_products'],x['issue_products'],x['components'],x['warning'] or None,x.get('no_sku',0)) for x in reports])
                con.bulk_insert('component_rows',COMPONENT_COLS,[(rid,master_id,*c) for c in components])
                try:adstab=read_ads_table_from_master(path)
                except Exception:adstab={}
                if adstab:
                    if ads_known is None:ads_known=load_ads_table(con)
                    changed={k:v for k,v in adstab.items() if ads_known.get(k) is None or abs(ads_known[k]-v)>1e-9}
                    if changed:save_ads_table(con,changed,filename,now);ads_known.update(changed)
                con.execute('INSERT INTO masters(master_id,source_name,last_hash,last_run,updated_at) VALUES(?,?,?,?,?) ON CONFLICT(master_id) DO UPDATE SET source_name=excluded.source_name,last_hash=excluded.last_hash,last_run=excluded.last_run,updated_at=excluded.updated_at',(master_id,filename,filehash,rid,now))
                con.executemany('INSERT INTO sheet_maps VALUES(?,?,?,?,?,?) ON CONFLICT(master_id,sheet) DO UPDATE SET map_json=excluded.map_json,status=excluded.status,reason=excluded.reason,updated_at=excluded.updated_at',[(master_id,sheet,json.dumps(mapping),status,reason,now) for sheet,mapping,status,reason in maprows])
                if old:
                    # Compare only nonduplicated keys, avoiding ungrounded row merges.
                    prev=con.execute('SELECT * FROM items WHERE run_id=?',(old['last_run'],)).fetchall()
                    change_rows=diff_changes(rid,master_id,prev,parsed)
                    con.bulk_insert('changes',CHANGE_COLS,change_rows)
                con.commit()
            except Exception:
                con.rollback();raise
            results.append({'file':filename,'status':'IMPORTED','run_id':rid,'green_sheets':countsheet,'validated_sheets':sum(x[2]=='VALIDATED' for x in maprows),'source_rows':source,'records':len(parsed),'issues':issues,'component_rows':component_rows,'skipped':skipped,'report':reports})
    finally:con.close()
    return results


# ---------------------------------------------------------------------------
# Penghapusan data tersimpan. Setiap fungsi berjalan dalam satu transaksi:
# berhasil semua atau tidak sama sekali.
# ---------------------------------------------------------------------------
_MASTER_TABLES=('items','changes','sheet_reports','component_rows','runs','sheet_maps','custom_maps','masters')

def delete_run(db_path, run_id):
    """Hapus satu upload (snapshot). Riwayat perubahan di sekitarnya dihitung ulang:
    upload sesudahnya dibandingkan ulang dengan upload sebelumnya yang masih ada.
    Jika upload ini satu-satunya, master ikut terhapus."""
    con=db_connect(db_path)
    try:
        run=con.execute('SELECT run_id,master_id FROM runs WHERE run_id=?',(int(run_id),)).fetchone()
        if not run:return {'status':'NOT_FOUND'}
        master_id=run['master_id'];rid=int(run['run_id'])
        prev=con.execute('SELECT run_id,file_hash FROM runs WHERE master_id=? AND run_id<? ORDER BY run_id DESC LIMIT 1',(master_id,rid)).fetchone()
        nxt=con.execute('SELECT run_id FROM runs WHERE master_id=? AND run_id>? ORDER BY run_id LIMIT 1',(master_id,rid)).fetchone()
        con.begin()
        try:
            con.execute('DELETE FROM items WHERE run_id=?',(rid,))
            con.execute('DELETE FROM sheet_reports WHERE run_id=?',(rid,))
            con.execute('DELETE FROM component_rows WHERE run_id=?',(rid,))
            con.execute('DELETE FROM changes WHERE run_id=?',(rid,))
            con.execute('DELETE FROM runs WHERE run_id=?',(rid,))
            if nxt:
                nid=int(nxt['run_id'])
                con.execute('DELETE FROM changes WHERE run_id=?',(nid,))
                if prev:
                    a=con.execute('SELECT * FROM items WHERE run_id=?',(int(prev['run_id']),)).fetchall()
                    b=con.execute('SELECT * FROM items WHERE run_id=?',(nid,)).fetchall()
                    con.bulk_insert('changes',CHANGE_COLS,diff_changes(nid,master_id,a,b))
            remaining=con.execute('SELECT run_id,file_hash FROM runs WHERE master_id=? ORDER BY run_id DESC LIMIT 1',(master_id,)).fetchone()
            if remaining:
                con.execute('UPDATE masters SET last_run=?,last_hash=? WHERE master_id=?',(int(remaining['run_id']),remaining['file_hash'],master_id))
                status='RUN_DELETED'
            else:
                for t in ('sheet_maps','custom_maps','masters'):con.execute(f'DELETE FROM {t} WHERE master_id=?',(master_id,))
                status='MASTER_DELETED'
            con.commit()
        except Exception:
            con.rollback();raise
        return {'status':status,'master_id':master_id}
    finally:con.close()

def delete_master(db_path, master_id):
    """Hapus satu master beserta semua upload dan riwayat perubahannya."""
    con=db_connect(db_path)
    try:
        con.begin()
        try:
            for t in _MASTER_TABLES:con.execute(f'DELETE FROM {t} WHERE master_id=?',(master_id,))
            con.commit()
        except Exception:
            con.rollback();raise
        return {'status':'MASTER_DELETED','master_id':master_id}
    finally:con.close()

def delete_all(db_path):
    """Hapus semua data tersimpan (semua master, upload, dan riwayat)."""
    con=db_connect(db_path)
    try:
        con.begin()
        try:
            for t in _MASTER_TABLES+('ads_rules','ads_files','ads_table'):con.execute(f'DELETE FROM {t}')
            con.commit()
        except Exception:
            con.rollback();raise
        return {'status':'ALL_DELETED'}
    finally:con.close()


# ---------------------------------------------------------------------------
# File kategori ADS (terpisah dari master). Isinya: SKU MASTER, KATEGORI ADS, TARGET ROAS.
# ADS % baru = 100 / TARGET ROAS. Hanya untuk Shopee. Hanya SKU yang ada di file yang disesuaikan;
# SKU lain tetap memakai L/R master apa adanya.
# L/R baru = L/R master + harga jual x (ADS % master - ADS % baru) / 100
# ---------------------------------------------------------------------------
ADS_MARKET='SHOPEE'
ADS_COLS=('file_id','sku','kategori','ads_pct','roas','source_sheet','source_row','note')

def sku_key(s):
    return str(s or '').strip().upper()

ADS_SKIP_SHEET=re.compile(r'NONAKTIF|NON AKTIF|JEDA',re.I)

def kat_key(v):
    return ' '.join(str(v or '').upper().split())

def _ext_cells(xml):
    import html as _h
    rows={}
    for c,r,v in re.findall(r'<cell r="([A-Z]+)(\d+)"[^>]*>\s*<v>(.*?)</v>',xml,re.S):rows.setdefault(int(r),{})[c]=_h.unescape(v)
    return rows

def read_ads_table_from_master(path):
    """Salinan tabel '14. KATEGORI ADS.xlsx' yang tersimpan di dalam master (external link Excel).
    Kunci 'ADS-<KATEGORI>' -> ADS % (persen)."""
    from urllib.parse import unquote
    out={}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not re.match(r'xl/externalLinks/externalLink\d+\.xml$',n):continue
            rel=n.replace('externalLinks/','externalLinks/_rels/')+'.rels'
            try:tgt=unquote(re.search(r'Target="([^"]+)"',z.read(rel).decode('utf-8','ignore')).group(1)).upper()
            except Exception:continue
            if 'KATEGORI ADS' not in tgt:continue
            for d in _ext_cells(z.read(n).decode('utf-8','ignore')).values():
                k=kat_key(d.get('A'));v=num(d.get('D'))
                if k.startswith('ADS-') and v is not None:out[k]=v*100 if v<=1 else v
    return out

def read_ads_table_file(path):
    """File '14. KATEGORI ADS.xlsx' langsung: kolom A berisi ADS-<KATEGORI>, kolom PERSENTASE berisi ADS %."""
    import openpyxl
    wb=openpyxl.load_workbook(path,read_only=True,data_only=True);out={}
    try:
        for ws in wb.worksheets:
            pi=None
            for row in ws.iter_rows(values_only=True):
                if pi is None:
                    labels=[_norm_label(v) for v in row]
                    if 'PERSENTASE' in labels:pi=labels.index('PERSENTASE')
                    continue
                k=kat_key(row[0] if row else None);v=num(row[pi]) if len(row)>pi else None
                if k.startswith('ADS-') and v is not None:out[k]=v*100 if v<=1 else v
    finally:wb.close()
    return out

def save_ads_table(con,table,source,when=None):
    when=when or datetime.now(timezone.utc).isoformat()
    con.executemany('INSERT INTO ads_table(kategori,pct,source,updated_at) VALUES(?,?,?,?) ON CONFLICT(kategori) DO UPDATE SET pct=excluded.pct,source=excluded.source,updated_at=excluded.updated_at',
                    [(k,float(v),source,when) for k,v in table.items()])

def import_ads_table_file(db_path,path,display_name=None):
    t=read_ads_table_file(path)
    if not t:raise ValueError('Tidak ada baris ADS-<KATEGORI> dengan kolom PERSENTASE.')
    con=db_connect(db_path)
    try:
        con.begin()
        try:save_ads_table(con,t,display_name or os.path.basename(path));con.commit()
        except Exception:con.rollback();raise
    finally:con.close()
    return len(t)

def ads_table_info(db_path):
    con=db_connect(db_path)
    try:
        r=con.execute('SELECT COUNT(*) AS n, MAX(updated_at) AS u FROM ads_table').fetchone()
        return int(r['n'] or 0),r['u']
    finally:con.close()

def parse_ads_file(path):
    """Baca SEMUA sheet yang punya judul KATEGORI ADS dan TARGET ROAS (baris judul di 1-5).
    Kolom SKU = 'SKU MASTER' terdekat di kiri KATEGORI ADS; bila tidak ada, 'SKU ADS'/'SKU' terdekat.
    Baris tanpa SKU atau tanpa TARGET ROAS angka (mis. belum diisi / BELOM ADA DATANYA) dilewati.
    SKU yang muncul beberapa kali (di sheet sama atau beda) dengan ROAS berbeda: dipakai ADS % terbesar (paling aman untuk margin)."""
    import openpyxl
    # Hanya sheet bertab hijau 92D050 (aturan warna sama dengan master).
    green={}
    for sheet,is_g,it in read_workbook(path):green[sheet]=(is_g,getattr(it,'tab_color',None))
    wb=openpyxl.load_workbook(path,read_only=True,data_only=True)
    best={};sheets=[];skipped=[];total=nodata=nosku=0
    try:
        for ws in wb.worksheets:
            if not green.get(ws.title,(False,None))[0]:
                col=green.get(ws.title,(False,None))[1]
                skipped.append(f"{ws.title} (tab tidak hijau)" if not col else f"{ws.title} (tab #{col}, bukan hijau 92D050)");continue
            if ADS_SKIP_SHEET.search(ws.title):skipped.append(f"{ws.title} (nama NONAKTIF/JEDA)");continue
            found=None
            for hr,row in enumerate(ws.iter_rows(min_row=1,max_row=5,values_only=True),1):
                labels=[_norm_label(v) for v in row]
                if 'KATEGORI ADS' in labels and 'TARGET ROAS' in labels:
                    ki=labels.index('KATEGORI ADS');ri=labels.index('TARGET ROAS')
                    skus=[i for i,l in enumerate(labels) if l=='SKU MASTER' and i<ki] or [i for i,l in enumerate(labels) if l in ('SKU ADS','SKU') and i<ki]
                    if skus:found=(hr,skus[-1],ki,ri,labels[skus[-1]])
                    break
            if not found:continue
            hr,si,ki,ri,skulabel=found;used=0;st_total=st_nodata=st_nosku=0
            for rn,row in enumerate(ws.iter_rows(min_row=hr+1,values_only=True),hr+1):
                row=list(row)+[None]*(max(si,ki,ri)+1-len(row))
                if all(v is None or str(v).strip()=='' for v in row):continue
                st_total+=1
                sku=sku_key(row[si])
                if not sku or sku.startswith('#'):st_nosku+=1;continue   # kosong atau error Excel (#N/A, #REF!)
                roas=num(row[ri])
                if roas is None or roas<=0:st_nodata+=1;continue
                kat=kat_key(row[ki])
                if not kat:st_nodata+=1;continue
                used+=1
                best.setdefault((sku,kat),{'sku':sku,'kategori':kat,'ads_pct':round(100.0/roas,4),'roas':roas,'source_sheet':ws.title,'source_row':rn,'note':None})
            sheets.append({'sheet':ws.title,'sku_col':skulabel,'rows':st_total,'used':used,'no_data':st_nodata,'no_sku':st_nosku})
            total+=st_total;nodata+=st_nodata;nosku+=st_nosku
        if not sheets:
            raise ValueError('Tidak ada sheet bertab hijau 92D050 dengan judul kolom KATEGORI ADS, TARGET ROAS, dan SKU MASTER / SKU ADS'+(f" (dilewati: {', '.join(skipped)})" if skipped else '')+'. Warnai tab sheet yang dipakai dengan hijau 92D050.')
        skus=collections.Counter(k[0] for k in best)
        return {'sheet':', '.join(x['sheet'] for x in sheets),'sheets':sheets,'skipped_sheets':skipped,'rules':list(best.values()),'skus':len(skus),
                'total':total,'no_data':nodata,'no_sku':nosku,'conflicts':sum(1 for v in skus.values() if v>1)}
    finally:wb.close()

ADS_STORES=('SHOPEE 1','SHOPEE 2','SHOPEE 5')

def guess_store(file_name):
    """Tebak toko dari nama file, mis. ..._SHP_01_... -> SHOPEE 1. None bila tidak jelas."""
    m=re.search(r'(?:SHP|SHOPEE)[\s_\-]*0*(\d+)',str(file_name or ''),re.I)
    return f'SHOPEE {int(m.group(1))}' if m else None

def import_ads_file(db_path,path,display_name=None,store=None):
    name=display_name or os.path.basename(path)
    store=(store or guess_store(name) or 'SHOPEE').upper()
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''):h.update(chunk)
    fh=h.hexdigest()
    con=db_connect(db_path)
    try:
        dup=con.execute('SELECT file_id FROM ads_files WHERE file_hash=?',(fh,)).fetchone()
        if dup:return {'status':'UNCHANGED','file':name}
        parsed=parse_ads_file(path)
        # Bandingkan dengan file terakhir untuk toko yang sama (file baru menggantikan file lama toko itu).
        prev=con.execute('SELECT file_id,file_name FROM ads_files WHERE store=? ORDER BY file_id DESC LIMIT 1',(store,)).fetchone()
        diff=None
        if prev:
            old=collections.defaultdict(set);new=collections.defaultdict(set)
            for r in con.execute('SELECT sku,kategori FROM ads_rules WHERE file_id=?',(int(prev['file_id']),)).fetchall():old[r['sku']].add(r['kategori'] or '')
            for r in parsed['rules']:new[r['sku']].add(r['kategori'] or '')
            changed=[k for k in set(old)&set(new) if old[k]!=new[k]]
            diff={'previous':prev['file_name'],'added':sorted(set(new)-set(old)),'removed':sorted(set(old)-set(new)),'changed':sorted(changed)}
        per=', '.join(f"{x['sheet']} {x['used']}" for x in parsed['sheets'])
        note=(f"{parsed['skus']} SKU dipakai (baris per sheet: {per}); {parsed['no_sku']} baris belum ada SKU, {parsed['no_data']} baris belum ada kategori/TARGET ROAS"
              +(f"; {parsed['conflicts']} SKU punya lebih dari satu kategori (dipakai ADS % terbesar)" if parsed['conflicts'] else '')
              +(f"; sheet dilewati: {', '.join(parsed['skipped_sheets'])}" if parsed['skipped_sheets'] else ''))
        con.begin()
        try:
            fid=con.insert_id('INSERT INTO ads_files(file_name,file_hash,marketplace,uploaded_at,total_rows,used_rows,note,store) VALUES (?,?,?,?,?,?,?,?)',
                              (name,fh,ADS_MARKET,datetime.now(timezone.utc).isoformat(),parsed['total'],parsed['skus'],note,store),'file_id')
            con.bulk_insert('ads_rules',ADS_COLS,[(fid,r['sku'],r['kategori'],r['ads_pct'],r['roas'],r['source_sheet'],r['source_row'],r['note']) for r in parsed['rules']])
            con.commit()
        except Exception:
            con.rollback();raise
        return {'status':'IMPORTED','file':name,'file_id':fid,'used':parsed['skus'],'note':note,'store':store,'diff':diff}
    finally:con.close()

def load_ads_table(db_path_or_con):
    con=db_connect(db_path_or_con) if isinstance(db_path_or_con,str) else db_path_or_con
    try:return {r['kategori']:float(r['pct']) for r in con.execute('SELECT kategori,pct FROM ads_table').fetchall()}
    finally:
        if isinstance(db_path_or_con,str):con.close()

def load_ads_rules(db_path):
    """Aturan per SKU. ADS % = tabel KATEGORI ADS (sama dengan rumus master: VLOOKUP 'ADS-<kategori>').
    Per toko: file yang paling akhir di-upload untuk toko itu.
    Antar toko / kategori ganda (harga Shopee di master hanya satu): dipakai ADS % terbesar.
    Kategori yang tidak ada di tabel -> ads_pct None (SKU ditahan sebagai validasi data)."""
    con=db_connect(db_path)
    try:
        df=con.query_df('SELECT r.*, f.file_name, f.uploaded_at, f.store FROM ads_rules r JOIN ads_files f ON f.file_id=r.file_id ORDER BY r.file_id')
        table=load_ads_table(con)
    finally:con.close()
    if df.empty:return {}
    df['store']=df['store'].fillna('SHOPEE')
    latest=df.groupby(['store','sku'])['file_id'].transform('max')
    df=df[df.file_id==latest]
    out={}
    for sku,g in df.groupby('sku',sort=False):
        per=[]
        for r in g.sort_values(['store','kategori']).to_dict('records'):
            pct=table.get('ADS-'+kat_key(r['kategori']))
            per.append((r['store'],r['kategori'],pct))
        known=[p for p in per if p[2] is not None]
        missing=[p for p in per if p[2] is None]
        top=max(known,key=lambda p:p[2]) if known else None
        best={'sku':sku,'per_store':per,'missing':[f"{st} {k}" for st,k,_ in missing],
              'store':top[0] if top else per[0][0],'kategori':top[1] if top else per[0][1],
              'ads_pct':None if missing or not top else top[2],'file_name':g.iloc[-1]['file_name']}
        out[sku]=best
    return out

def list_ads_files(db_path):
    con=db_connect(db_path)
    try:return con.query_df('SELECT file_id,store,file_name,uploaded_at,total_rows,used_rows,note FROM ads_files ORDER BY file_id DESC')
    finally:con.close()

def delete_ads_file(db_path,file_id):
    con=db_connect(db_path)
    try:
        con.begin()
        try:
            con.execute('DELETE FROM ads_rules WHERE file_id=?',(int(file_id),))
            con.execute('DELETE FROM ads_files WHERE file_id=?',(int(file_id),))
            con.commit()
        except Exception:
            con.rollback();raise
        return {'status':'DELETED'}
    finally:con.close()

def _pct_txt(v):
    return f'{v:.2f}'.rstrip('0').rstrip('.').replace('.',',')+'%'

def apply_ads(rec,rules):
    """Kembalikan (rec_untuk_analisis, info). rec asli tidak diubah.
    info=None bila SKU tidak ada di file kategori ADS atau bukan Shopee."""
    if rec.get('marketplace')!=ADS_MARKET or not rules:return rec,None
    rule=rules.get(sku_key(rec.get('sku')))
    if rule is None:return rec,None
    per=rule.get('per_store') or [(rule.get('store') or 'SHOPEE',rule.get('kategori'),rule['ads_pct'])]
    stores=', '.join(f"{st} {k or '-'} "+(_pct_txt(p) if p is not None else '(tidak ada di tabel)') for st,k,p in per)
    info={'kategori_baru':rule.get('kategori'),'ads_baru':rule['ads_pct'],'file':rule.get('file_name'),'store':rule.get('store'),'stores':stores,'adjust':None,'note':None}
    if rec.get('validation')!='OK':return rec,info
    if rule['ads_pct'] is None:
        info['note']=f"Kategori ADS {', '.join(rule.get('missing') or [])} tidak ada di tabel KATEGORI ADS; L/R tidak bisa disesuaikan. Upload master terbaru atau file tabel 14. KATEGORI ADS."
        return dict(rec,validation='KATEGORI_ADS_TIDAK_ADA_DI_TABEL'),info
    cur=rec.get('ads_pct')
    try:cur=None if cur is None or (isinstance(cur,float) and math.isnan(cur)) else float(cur)
    except (TypeError,ValueError):cur=None
    if cur is None:
        out=dict(rec,validation='ADS_MASTER_TIDAK_TERBACA')
        info['note']='SKU ada di file kategori ADS, tetapi ADS % Shopee di master belum terbaca. Upload ulang master ini agar L/R bisa disesuaikan.'
        return out,info
    adj=float(rec['price'])*(cur-rule['ads_pct'])/100
    info['adjust']=adj
    # V6.0: komisi awal = ADS, jadi ikut ADS baru; margin sebelum affiliate (L/R + ADS) tetap sama.
    newp=float(rule['ads_pct'])
    out=dict(rec,old_margin=float(rec['old_margin'])+adj,old_pct=newp,old_fee=float(rec['price'])*newp/100)
    kat_lama=rec.get('ads_cat') or '-'
    src=f"dari {rule.get('store') or 'file'}" if len(per)==1 else f"dari {rule.get('store')} (ADS terbesar dari: {stores})"
    info['note']=(f"Kategori ADS Shopee {kat_lama} ({_pct_txt(cur)}) -> {rule.get('kategori') or '-'} ({_pct_txt(rule['ads_pct'])}) {src}: "
                  f"L/R {_rp(rec['old_margin'])} -> {_rp(out['old_margin'])}.")
    return out,info

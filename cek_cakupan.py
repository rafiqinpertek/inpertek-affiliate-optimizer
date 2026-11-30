"""Audit cakupan: pastikan SETIAP baris berisi data di SETIAP sheet hijau terbaca.
Membaca ulang XML Excel secara independen lalu mencocokkan dengan hasil engine.
Pakai: python cek_cakupan.py MASTER1.xlsx [MASTER2.xlsx ...]   (keluar dengan kode 1 bila ada baris tidak terbaca)"""
import sys,zipfile,re,json
from lxml import etree as LET
import engine
M='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def coverage(path,db):
    con=engine.db_connect(db)
    maps={r.sheet:json.loads(r.map_json) for r in con.query_df("SELECT sheet,map_json FROM sheet_maps WHERE status='VALIDATED'").itertuples()}
    items=set(map(tuple,con.query_df("SELECT DISTINCT sheet,source_row FROM items").values.tolist()))
    comps=set(map(tuple,con.query_df("SELECT sheet,source_row FROM component_rows").values.tolist()))
    z=zipfile.ZipFile(path);shared=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in LET.fromstring(z.read('xl/sharedStrings.xml')).iter(M+'si'):shared.append(''.join(t.text or '' for t in si.iter(M+'t')))
    wb=LET.fromstring(z.read('xl/workbook.xml'));rel=LET.fromstring(z.read('xl/_rels/workbook.xml.rels'));relmap={e.get('Id'):e.get('Target') for e in rel}
    greens=[s for s,g,_ in engine.read_workbook(path) if g]
    tot_rows=tot_missing=0
    for sh in wb.find(M+'sheets'):
        name=sh.get('name')
        if name not in greens:continue
        if name not in maps:print(f'  {name}: sheet hijau TIDAK diproses (dilaporkan sebagai DILEWATI)');continue
        m=maps[name];fn='xl/'+relmap[sh.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].lstrip('/').replace('xl/','')
        want={m['sku']}|{m[k] for k in engine.MONEY_KEYS}
        data_rows=[];missing=[]
        for row in LET.fromstring(z.read(fn)).iter(M+'row'):
            rn=int(row.get('r'))
            if rn<5:continue
            vals={}
            for c in row.iter(M+'c'):
                col=re.match(r'[A-Z]+',c.get('r','')).group(0) if c.get('r') else ''
                if col in want:
                    v=c.find(M+'v')
                    if v is not None and v.text is not None:vals[col]=shared[int(v.text)] if c.get('t')=='s' else v.text
                    elif c.get('t')=='inlineStr':vals[col]=''.join(t.text or '' for t in c.iter(M+'t'))
                    elif v is None and c.find(M+'f') is not None:vals[col]='#RUMUS'
            sku=str(vals.get(m['sku'],'')).strip()
            if sku.upper() in ('SKU','NAMA SKU'):continue
            def meaningful(x):
                x=str(x).strip()
                if not x:return False
                try:return float(x)!=0
                except ValueError:return True
            if sku or any(meaningful(vals.get(m[k],'')) for k in engine.MONEY_KEYS):
                data_rows.append(rn)
                if (name,rn) not in items and (name,rn) not in comps:missing.append(rn)
        tot_rows+=len(data_rows);tot_missing+=len(missing)
        print(f'  {name:18} baris berisi data: {len(data_rows):5} | tercatat: {len(data_rows)-len(missing):5} | TIDAK TERBACA: {len(missing)} {missing[:10]}')
    print(f'  TOTAL {path}: {tot_rows} baris berisi data, {tot_missing} tidak terbaca\n')
    return tot_missing

if __name__=='__main__':
    import os,tempfile
    bad=0
    for f in sys.argv[1:]:
        db=os.path.join(tempfile.mkdtemp(),'cek.sqlite')
        engine.sync_many([f],db);print('==',f);bad+=coverage(f,db)
    sys.exit(1 if bad else 0)

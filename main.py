from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import sqlite3, os, io, pandas as pd, math

DB_PATH = os.getenv('DB_PATH', 'ayoqsh.db')

# Акциз ставкалари (сўм/тонна) - биржа учун қайтариладиган суммалар
AKTSIZ_TONNE = {
    'АИ-80': 700000,
    'АИ-92': 621000,
    'ДИЗЕЛ': 635000,
    'ДИЗЕЛЬ': 635000
}

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS kirimlar (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sana TEXT,
        hujjat_raqami TEXT,
        ishonchnoma_raqami TEXT,
        ishonchnoma_sana TEXT,
        shartnoma_raqami TEXT,
        shartnoma_sana TEXT,
        mahsulot_nomi TEXT,
        yetkazib_beruvchi TEXT,
        inn TEXT,
        miqdor_litr REAL,
        miqdor_tonna REAL,
        narx REAL,
        ttn_summa REAL,
        nds_siz_qiymat REAL,
        nds_qiymati REAL,
        aktsiz REAL,
        jami_summa REAL,
        transport TEXT
    )""")
    conn.commit()
    conn.close()

init_db()

app = FastAPI(title='AЁҚШ — Кирим (Cloud-ready)')
if not os.path.isdir('static'):
    os.makedirs('static')
app.mount('/static', StaticFiles(directory='static'), name='static')

@app.get('/', response_class=HTMLResponse)
def root():
    return FileResponse('static/index.html')

def parse_float(v):
    try:
        return float(v)
    except:
        return 0.0

def calc_from_row(row):
    prod = str(row.get('Маҳсулот номи','')).upper()
    supplier = str(row.get('Етказиб берувчи','')).upper()
    miqdor_litr = parse_float(row.get('Миқдори (литр)', row.get('miqdor_litr',0)))
    miqdor_tonna = parse_float(row.get('Миқдори (тонна)', row.get('miqdor_tonna', 0)))
    narx = parse_float(row.get('Нархи', row.get('narx', 0)))
    ttn_summa = parse_float(row.get('ТТН бўйича сумма (НДС ва акциз ичида)', row.get('ttn_summa', 0)))
    if ttn_summa == 0 and miqdor_litr>0 and narx>0:
        ttn_summa = miqdor_litr * narx
    is_birja = 'БИРЖА' in supplier or 'EXCHANGE' in supplier or supplier.strip().upper()=='BIRJA'
    aktsiz = 0.0
    if is_birja:
        tonnes = miqdor_tonna if miqdor_tonna>0 else (miqdor_litr/1000.0)
        aktsiz_rate = 0
        for k in AKTSIZ_TONNE:
            if k in prod:
                aktsiz_rate = AKTSIZ_TONNE[k]
                break
        aktsiz = round(tonnes * aktsiz_rate,2)
        nds_siz = round((ttn_summa - aktsiz) / 1.12 if (ttn_summa - aktsiz)>0 else 0.0,2)
    else:
        aktsiz = 0.0
        nds_siz = round(ttn_summa / 1.12 if ttn_summa>0 else 0.0,2)
    nds = round(nds_siz * 0.12,2)
    jami = round(nds_siz + nds + aktsiz,2)
    return {
        'miqdor_litr': miqdor_litr,
        'miqdor_tonna': miqdor_tonna,
        'narx': narx,
        'ttn_summa': ttn_summa,
        'nds_siz_qiymat': nds_siz,
        'nds_qiymati': nds,
        'aktsiz': aktsiz,
        'jami_summa': jami,
        'is_birja': is_birja
    }

@app.post('/api/kirim/import_excel')
async def import_excel(file: UploadFile = File(...)):
    if not file.filename.endswith(('.xls','.xlsx')):
        raise HTTPException(status_code=400, detail='Фақат Excel файллар (.xls, .xlsx) қабул қилинади')
    content = await file.read()
    try:
        df = pd.read_excel(io.BytesIO(content))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f'Excel ўқишда хатолик: {e}')
    cols = {c.strip():c for c in df.columns}
    def get_val(row, names):
        for n in names:
            if n in cols:
                return row[cols[n]]
        return None
    imported = 0
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    for _, r in df.iterrows():
        row = {k:r.get(k) for k in df.columns}
        norm = {
            'Маҳсулот номи': get_val(row, ['Маҳсулот номи','Product','mahsulot','Махсулот номи']) or '',
            'Етказиб берувчи': get_val(row, ['Етказиб берувчи','Supplier','taminotchi']) or '',
            'Миқдори (литр)': get_val(row, ['Миқдори (литр)','Quantity_liter','miqdor_litr','Миқдори']) or 0,
            'Миқдори (тонна)': get_val(row, ['Миқдори (тонна)','miqdor_tonna','Quantity_tonne']) or 0,
            'Нархи': get_val(row, ['Нархи','Price','narx']) or 0,
            'ТТН бўйича сумма (НДС ва акциз ичида)': get_val(row, ['ТТН бўйича сумма (НДС ва акциз ичида)','Summa','Amount','Summasi']) or 0
        }
        calc = calc_from_row(norm)
        sana = get_val(row, ['Сана','Date']) or ''
        hujjat = get_val(row, ['Ҳужжат рақами','Document','Hujjat raqami']) or ''
        ishonch = get_val(row, ['Ишончнома №','Ishonchnoma','trust']) or ''
        ishonch_sana = get_val(row, ['Ишончнома сана','Ishonchnoma sana']) or ''
        shartnoma = get_val(row, ['Тикет/Шартнома №','Shartnoma','Contract']) or get_val(row, ['Шартнома рақами','Contract number']) or ''
        shartnoma_sana = get_val(row, ['Тикет/Шартнома сана','Shartnoma sana']) or ''
        inn = get_val(row, ['ИНН','TIN','inn']) or ''
        transport = get_val(row, ['Transport','Юк ташувчи транспорт','Транспорт']) or ''
        c.execute("""INSERT INTO kirimlar (sana,hujjat_raqami,ishonchnoma_raqami,ishonchnoma_sana,shartnoma_raqami,shartnoma_sana,
            mahsulot_nomi,yetkazib_beruvchi,inn,miqdor_litr,miqdor_tonna,narx,ttn_summa,nds_siz_qiymat,nds_qiymati,aktsiz,jami_summa,transport)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (
                str(sana), str(hujjat), str(ishonch), str(ishonch_sana), str(shartnoma), str(shartnoma_sana),
                str(norm['Маҳсулот номи']), str(norm['Етказиб берувчи']), str(inn),
                float(norm['Миқдори (литр)'] or 0), float(norm['Миқдори (тонна)'] or 0),
                float(norm['Нархи'] or 0), float(calc['ttn_summa'] or 0), float(calc['nds_siz_qiymat'] or 0),
                float(calc['nds_qiymati'] or 0), float(calc['aktsiz'] or 0), float(calc['jami_summa'] or 0),
                str(transport)
            ))
        imported += 1
    conn.commit()
    conn.close()
    return {'status':'ok','imported': imported}

@app.get('/api/kirim')
def list_kirim():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT id, sana, hujjat_raqami, mahsulot_nomi, yetkazib_beruvchi, miqdor_litr, miqdor_tonna, narx, ttn_summa, nds_siz_qiymat, nds_qiymati, aktsiz, jami_summa, transport FROM kirimlar ORDER BY id DESC")
    rows = c.fetchall()
    cols = [d[0] for d in c.description]
    conn.close()
    data = [dict(zip(cols, r)) for r in rows]
    return data

@app.get('/api/health')
def health():
    return {'status':'ok'}

#!/usr/bin/env python3
"""Ekstrak data EVA bulanan CWIS-05 (.xlsx) ke eva.json untuk tab EVA dashboard SCM.

Pakai: python3 -I extract_eva_scm.py <file_eva.xlsx> <eva.json lama atau -> <eva.json keluaran>
Data tiap periode disimpan; periode laporan diganti, periode lain dipertahankan.
Periode bulan lalu hanya diturunkan dari kolom "s.d bulan lalu" bila belum ada di data lama
(ringkasan saja, ditandai derived)."""
import sys, json, re, datetime
import openpyxl

BLN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus',
       'September', 'Oktober', 'November', 'Desember']


def num(v):
    if v is None or v == '' or v == '-':
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', ''))
    except ValueError:
        return None


def z(v):
    n = num(v)
    return 0.0 if n is None else n


def pkey(label):
    m = re.match(r'(\w+)\s+(\d{4})', str(label).strip())
    return f'{m.group(2)}-{BLN.index(m.group(1)) + 1:02d}' if m else None


def rows(ws, maxc):
    for i, r in enumerate(ws.iter_rows(max_col=maxc, values_only=True), 1):
        yield i, list(r) + [None] * (maxc - len(r))


ITEM = re.compile(r'^\d+(\.\d+)*$')


def main(src, old, out):
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
    inp = {r[2]: r[3] for _, r in rows(wb['INPUT'], 6) if r[2]}
    label = str(inp.get('Bulan Laporan (pilih dari daftar)', '')).strip()
    key = pkey(label)
    if not key:
        sys.exit('Bulan laporan di sheet INPUT tidak terbaca')
    lalu_label = str(inp.get('Bulan Lalu (otomatis)', '')).strip()
    cut = inp.get('Tanggal Cut-off Laporan')
    cut = cut.date().isoformat() if isinstance(cut, datetime.datetime) else None

    # --- Rekap EVA JO (juta rupiah -> rupiah) ---
    ws = wb['Rekap EVA JO']
    rek, ind, prog = [], {}, {}
    sec = None
    for i, r in rows(ws, 23):
        b, c = r[1], r[2]
        if i < 14:
            continue
        if c and r[3] is not None and i < 46:
            k = str(b).strip() if b is not None else ''
            if re.match(r'^[A-F]$', k):
                sec = k
            pct = sec == 'A' and k == 'A'
            f = (lambda v: z(v)) if pct else (lambda v: z(v) * 1e6)
            if 'Kontribusi terhadap' in str(c):
                f = lambda v: z(v)
            rek.append({'k': k, 'sec': sec, 'u': str(c).strip(), 'pct': bool(pct or 'Kontribusi terhadap' in str(c)),
                        'rbp': f(r[3]), 'bcws': [f(r[4]), f(r[5]), f(r[6])], 'bcwp': [f(r[7]), f(r[8]), f(r[9])],
                        'acwp': [f(r[10]), f(r[11]), f(r[12])], 'dev': [f(r[13]), f(r[14]), f(r[15])],
                        'etc': f(r[16]), 'eac': f(r[17]), 'vac': f(r[18])})
        if b and i >= 56 and r[4] is not None:
            nm = str(b).split('(')[0].split('=')[0].strip()
            mp = {'BCWS': 'bcws', 'BCWP': 'bcwp', 'ACWP': 'acwp', 'CV': 'cv', 'SV': 'sv', 'CPI': 'cpi', 'SPI': 'spi',
                  'BAC': 'bac', 'EAC': 'eac', 'VAC': 'vac', 'TCPI': 'tcpi'}
            if nm in mp:
                v = z(r[4])
                ind[mp[nm]] = v if nm in ('CPI', 'SPI', 'TCPI') else v * 1e6
            if str(b).startswith('Progress INTERN'):
                prog['intern'] = [z(r[4]) * 1e6, z(r[5])]
            elif str(b).startswith('Progress EXTERN'):
                prog['extern'] = [z(r[4]) * 1e6, z(r[5])]
            elif str(b).startswith('Progress DITAGIHKAN'):
                prog['ditagih'] = [z(r[4]) * 1e6, z(r[5])]

    # --- Kurva S (sheet Grafik) ---
    ws = wb['Grafik']
    G = {i: r for i, r in rows(ws, 41) if i in (8, 9, 15)}
    bulan = [str(x) for x in G[8][4:41] if x]
    n = len(bulan)
    kurva = {'bulan': bulan, 'rencana': [z(x) for x in G[15][4:4 + n]], 'bcws': [z(x) * 1e6 for x in G[9][4:4 + n]]}

    # --- Progress Bulanan per item ---
    pr = {}
    for i, r in rows(wb['Progress Bulanan'], 32):
        no = str(r[1]).strip() if r[1] is not None else ''
        if not ITEM.match(no) or r[6] is None:
            continue
        pr[no] = {'u': r[2], 's': r[3], 'q': z(r[4]), 'h': z(r[5]), 'nilai': z(r[6]), 'bobot': z(r[7]),
                  'vol': [z(r[8]), z(r[9]), z(r[10])], 'pdpt': [z(r[11]), z(r[12]), z(r[13])],
                  'pct': z(r[15]), 'ext_vol': z(r[20]), 'ext': z(r[21]), 'tag_vol': z(r[25]), 'tag': z(r[26])}

    # --- Eva per elemen (U/M/A/S) per item ---
    items = {}
    for el, sh in (('U', 'Eva Upah'), ('M', 'Eva Material'), ('A', 'Eva Alat'), ('S', 'Eva Subkon')):
        for i, r in rows(wb[sh], 26):
            no = str(r[1]).strip() if r[1] is not None else ''
            if not ITEM.match(no):
                continue
            d = {'rbp': z(r[6]), 'ev': z(r[12]), 'evm': z(r[11]), 'ac': z(r[15]), 'acm': z(r[14]),
                 'etc': z(r[20]), 'eac': z(r[22]), 'ket': (str(r[25]).strip() if r[25] else '')}
            if not any(abs(d[k]) > 0.5 for k in ('rbp', 'ev', 'ac', 'eac')) and not d['ket']:
                continue
            items.setdefault(no, {})[el] = d

    # --- Persiapan & Penyelesaian, BTL/BAU (plafond) ---
    def plaf(sh, tag):
        out = []
        for i, r in rows(wb[sh], 17):
            if r[0] != tag or not r[1]:
                continue
            out.append({'no': str(r[1]).strip(), 'u': str(r[2] or '').strip(), 'rbp': z(r[6]), 'ac': z(r[9]),
                        'acm': z(r[8]), 'eac': z(r[13]), 'dev': z(r[14]), 'ket': str(r[16] or '').strip()})
        return out
    pp = plaf('Eva PP', 'PP')
    btl = plaf('Eva BTL', 'BAU')

    # --- Memorial biaya: realisasi per bukti/kontrak ---
    mem, el = [], None
    ELM = {'Material': 'M', 'Upah / Mandor': 'U', 'Alat': 'A', 'Subkontraktor': 'S',
           'Persiapan & Penyelesaian': 'PP', 'Biaya Tak Langsung (BAU)': 'BTL', 'Biaya Bank': 'BANK'}
    for i, r in rows(wb['Memorial biaya'], 17):
        if i < 18:
            continue
        c = str(r[2] or '').strip()
        if r[1] is not None and str(r[1]).strip().isdigit() and c in ELM:
            el = ELM[c]
            continue
        if r[1] is not None and re.match(r'^[A-Z]$', str(r[1]).strip()):
            el = None if str(r[1]).strip() != 'C' else el
            continue
        if not el or r[4] is None:
            continue
        sd = z(r[13])
        if abs(sd) < 1 and abs(z(r[12])) < 1:
            continue
        mem.append({'el': el, 'v': c, 'no': str(r[4]).strip(), 'ur': str(r[5] or '').strip(),
                    'lalu': round(z(r[6])), 'ini': round(z(r[12])), 'sd': round(sd), 'post': str(r[14] or '').strip()})

    per = {'label': label, 'key': key, 'cutoff': cut, 'ke': num(inp.get('Periode ke- (otomatis)')),
           'kontrak': {'nilai': z(inp.get('Nilai Kontrak (IDR)')), 'usd': z(inp.get('Nilai Kontrak (USD)')),
                       'kurs': z(inp.get('Kurs Awal (Rp/USD)')), 'nomor': inp.get('Nomor Kontrak'),
                       'tgl': inp.get('Tanggal Kontrak'), 'waktu': inp.get('Waktu Pelaksanaan')},
           'porsi': {str(inp.get('Nama Mitra JO - 1')): z(inp.get('Porsi Mitra JO - 1 (%)')),
                     str(inp.get('Nama Mitra JO - 2')): z(inp.get('Porsi Mitra JO - 2 (%)'))},
           'rekap': rek, 'ind': ind, 'prog': prog, 'pr': pr, 'items': items, 'pp': pp, 'btl': btl, 'mem': mem,
           'sumber': src.split('/')[-1], 'diekstrak': datetime.datetime.utcnow().replace(microsecond=0).isoformat() + 'Z'}

    data = {'periods': {}, 'kurva': kurva}
    if old and old != '-':
        try:
            data = json.load(open(old))
        except FileNotFoundError:
            pass
    data['periods'][key] = per
    data['kurva'] = kurva
    lk = pkey(lalu_label)
    if lk and lk not in data['periods']:
        def sd_lalu(r):
            return {**r, 'bcws': [None, None, r['bcws'][0]], 'bcwp': [None, None, r['bcwp'][0]],
                    'acwp': [None, None, r['acwp'][0]], 'dev': [None, None, r['dev'][0]], 'etc': None, 'eac': None, 'vac': None}
        rk = [sd_lalu(r) for r in rek]
        t = next((r for r in rk if r['k'] == 'C'), None)
        ind2 = {}
        if t:
            ws_, wp, ac = t['bcws'][2], t['bcwp'][2], t['acwp'][2]
            ind2 = {'bcws': ws_, 'bcwp': wp, 'acwp': ac, 'cv': wp - ac, 'sv': wp - ws_,
                    'cpi': wp / ac if ac else None, 'spi': wp / ws_ if ws_ else None, 'bac': t['rbp']}
        data['periods'][lk] = {'label': lalu_label, 'key': lk, 'derived': True, 'rekap': rk, 'ind': ind2,
                               'prog': {}, 'sumber': src.split('/')[-1] + ' (kolom s.d bulan lalu)'}
    json.dump(data, open(out, 'w'), ensure_ascii=False, separators=(',', ':'))
    print('periode', key, label, '| item', len(items), '| progress', len(pr), '| memorial', len(mem),
          '| pp', len(pp), 'btl', len(btl), '| ind', {k: round(v, 3) if isinstance(v, float) else v for k, v in ind.items()})


if __name__ == '__main__':
    main(*sys.argv[1:4])

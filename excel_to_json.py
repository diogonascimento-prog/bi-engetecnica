#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Converte Consolidado Custo.xlsx + Consolidado Receita.xlsx → data.json
Uso: python excel_to_json.py
"""
import pandas as pd
import json
import unicodedata
import re
import os
import sys
from datetime import datetime

def strip_acc(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s))
                   if unicodedata.category(c) != 'Mn')

MESES = {
    'janeiro':1,'fevereiro':2,'marco':3,'abril':4,
    'maio':5,'junho':6,'julho':7,'agosto':8,
    'setembro':9,'outubro':10,'novembro':11,'dezembro':12
}

# Código numérico do projeto → nome curto canônico
CODE_MAP = {
    '1176': 'SE ASSIS(REA)',
    '1306': 'SE PGR-ENGIE',
    '1912': 'SE CWB LESTE-ANANAI',
    '1913': 'SE BATEIAS-ANANAI',
    '1914': 'SE PGR-ANANAI',
    '1915': 'SE ASSIS-ANANAI',
    '5004': 'SE POT - ENGIE',
    '5005': 'SE MND - ENGIE',
}

# Nome curto (sem acento, uppercase) → canônico
RECEITA_CANONICAL = {
    strip_acc(k).upper(): k for k in [
        'SE ASSIS(REA)', 'SE MND - ENGIE', 'SE POT - ENGIE', 'SE PGR-ENGIE',
        'SE ASSIS-ANANAI', 'SE BATEIAS-ANANAI', 'SE CWB LESTE-ANANAI', 'SE PGR-ANANAI',
    ]
}

CITIES = {
    'SE ASSIS(REA)': 'Assis',
    'SE PGR-ENGIE': 'Ponta Grossa',
    'SE CWB LESTE-ANANAI': 'Curitiba',
    'SE BATEIAS-ANANAI': 'Bateias',
    'SE PGR-ANANAI': 'Ponta Grossa',
    'SE ASSIS-ANANAI': 'Assis',
    'SE POT - ENGIE': 'Poções',
    'SE MND - ENGIE': 'Medeiros Neto',
}

COORDS = {
    'Assis':         [-22.663, -50.411],
    'Curitiba':      [-25.430, -49.271],
    'Bateias':       [-25.093, -49.651],
    'Poções':        [-14.527, -40.366],
    'Medeiros Neto': [-17.373, -40.218],
    'Ponta Grossa':  [-25.095, -50.162],
}

def parse_custo_date(val):
    if pd.isna(val): return None
    parts = str(val).strip().split('/')
    if len(parts) != 2: return None
    num = MESES.get(strip_acc(parts[0].lower().strip()))
    if num: return f"{parts[1].strip()}-{num:02d}"
    return None

def parse_receita_date(val):
    if pd.isna(val): return None
    if hasattr(val, 'strftime'): return val.strftime('%Y-%m')
    p = str(val).strip().split('/')
    if len(p) == 3: return f"{p[2]}-{p[1].zfill(2)}"
    return None

def custo_short(nome):
    if pd.isna(nome): return 'N/A'
    m = re.match(r'^(\d+)', str(nome))
    return CODE_MAP.get(m.group(1), str(nome)[:30]) if m else str(nome)[:30]

def receita_canonical(name):
    if pd.isna(name): return 'N/A'
    key = strip_acc(str(name).strip()).upper()
    return RECEITA_CANONICAL.get(key, str(name).strip())

BASE = os.path.dirname(os.path.abspath(__file__))

try:
    df_c = pd.read_excel(os.path.join(BASE, 'Consolidado Custo.xlsx'),    sheet_name='PowerBI_Data')
    df_r = pd.read_excel(os.path.join(BASE, 'Consolidado Receita.xlsx'),  sheet_name='Consolidado')
except FileNotFoundError as e:
    print(f'ERRO: {e}')
    sys.exit(1)

df_c['sh'] = df_c['Nome_Obra'].apply(custo_short)
df_c['ym'] = df_c['Data'].apply(parse_custo_date)
df_c = df_c.dropna(subset=['ym'])

df_r['ym'] = df_r['Data'].apply(parse_receita_date)
df_r = df_r.dropna(subset=['ym'])
df_r['sh'] = df_r['Nome da tarefa'].apply(receita_canonical)

# ── Série mensal agregada ──────────────────────────────────────────
cm = df_c.groupby('ym')['Valor'].sum()
rm = df_r.groupby('ym')['Valor.1'].sum()
all_dates = sorted(set(cm.index) | set(rm.index))

monthly, ar, ac = [], 0.0, 0.0
for d in all_dates:
    r = float(rm.get(d, 0))
    c = float(cm.get(d, 0))
    if r == 0 and c == 0:
        continue  # ignora meses sem movimento (placeholders futuros)
    ar += r; ac += c
    monthly.append({
        'date': d,
        'receita': round(r, 2),
        'custo':   round(c, 2),
        'acc_receita': round(ar, 2),
        'acc_custo':   round(ac, 2),
    })

# ── Totais por projeto ─────────────────────────────────────────────
cp = df_c.groupby('sh')['Valor'].sum()
rp = df_r.groupby('sh')['Valor.1'].sum()

projects = []
for p in sorted(set(cp.index) | set(rp.index)):
    r = float(rp.get(p, 0))
    c = float(cp.get(p, 0))
    e = r - c
    city = CITIES.get(p, '')
    projects.append({
        'nome':     p,
        'cidade':   city,
        'coords':   COORDS.get(city),
        'receita':  round(r, 2),
        'custo':    round(c, 2),
        'ebitda':   round(e, 2),
        'pct_custo': round(c / r * 100 if r > 0 else 0, 2),
    })
projects.sort(key=lambda x: x['receita'], reverse=True)

total_r = sum(p['receita'] for p in projects)
total_c = sum(p['custo']   for p in projects)
total_e = total_r - total_c

result = {
    'updated_at': datetime.now().isoformat(timespec='seconds'),
    'kpis': {
        'receita': round(total_r, 2),
        'custo':   round(total_c, 2),
        'ebitda':  round(total_e, 2),
        'margem':  round(total_e / total_r * 100 if total_r > 0 else 0, 2),
    },
    'monthly':  monthly,
    'projects': projects,
}

out = os.path.join(BASE, 'data.json')
with open(out, 'w', encoding='utf-8') as f:
    json.dump(result, f, ensure_ascii=False, separators=(',', ':'))

print('=' * 50)
print('  [OK] data.json gerado com sucesso')
print('=' * 50)
print(f'  Receita Total : R$ {total_r/1e6:.2f} Mi')
print(f'  Custo Total   : R$ {total_c/1e6:.2f} Mi')
print(f'  EBITDA        : R$ {total_e/1e6:.2f} Mi')
if total_r > 0:
    print(f'  Margem        : {total_e/total_r*100:.2f}%')
print(f'  Projetos      : {len(projects)}')
print(f'  Meses         : {len(monthly)}')
print('=' * 50)

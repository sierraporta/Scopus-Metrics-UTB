#!/usr/bin/env python3
"""
generar_consultas_auid.py
=========================
Lee la lista de planta ("Base de Datos Scopus 2025.xlsx") y escribe en
interno/consultas_scopus_AUID.txt las consultas de Scopus Advanced search por ID de
autor (AU-ID), en bloques de 40 IDs. Pegar cada consulta en Scopus, exportar a CSV y guardar
cada resultado, SIN renombrar ni unir, en la carpeta exports/authors/ (un CSV por consulta).

Uso:  python3 generar_consultas_auid.py
"""
import re
from pathlib import Path
import pandas as pd

BASE = Path(__file__).parent
FACULTY_XLSX = BASE / "Base de Datos Scopus 2025.xlsx"
OUT = BASE / "interno" / "consultas_scopus_AUID.txt"
DESDE = 2020      # PUBYEAR > DESDE-1
BLOQUE = 40

def _id_url(x):
    m = re.search(r"authorId=(\d+)", str(x)); return m.group(1) if m else None
def _canon(v):
    if pd.isna(v): return None
    s = re.sub(r"[^0-9]", "", str(v)); return s or None

fac = pd.read_excel(FACULTY_XLSX, sheet_name="DOCENTES DE PLANTA 2025-2")
a = fac["ID SCOPUS"].apply(_canon) if "ID SCOPUS" in fac else pd.Series([None]*len(fac))
b = fac["SCOPUS"].apply(_id_url) if "SCOPUS" in fac else pd.Series([None]*len(fac))
ids = a.where(a.notna(), b).dropna().astype(str).str.strip()
ids = [i for i in ids.drop_duplicates() if i != "0"]          # "0" = docente sin perfil Scopus
chunks = [ids[i:i+BLOQUE] for i in range(0, len(ids), BLOQUE)]
out = []
for k, c in enumerate(chunks, 1):
    q = "(" + " OR ".join(f"AU-ID({x})" for x in c) + f") AND PUBYEAR > {DESDE-1}"
    out.append(f"=== CONSULTA {k} de {len(chunks)} ({len(c)} autores) ===\n{q}\n")
OUT.parent.mkdir(exist_ok=True)
OUT.write_text("\n".join(out), encoding="utf-8")
print(f"{len(ids)} IDs de autor → {len(chunks)} consultas en {OUT}")

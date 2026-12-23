#!/usr/bin/env python3
"""
build_dashboard.py
==================
Genera index.html, una sola página con todos los indicadores, a partir de exports de Scopus.
Los filtros de años y de docentes recalculan TODAS las secciones en el navegador.

Entradas:
  - exports/utb/*.csv      export por afiliación UTB (se usa el más reciente)
  - exports/authors/*.csv  exports por AU-ID de la planta (se unen al anterior y recuperan
                           documentos con la afiliación mal escrita)
  - scimagojr 2025.csv y CiteScore 2025.xlsx  cuartiles y áreas
  - Base de Datos Scopus 2025.xlsx  lista de planta con ID de Scopus (docentes). Si falta,
                           la página se genera sin la sección ni el filtro de docentes.

Un documento es producción UTB si Scopus lo devolvió por afiliación UTB o si alguna afiliación
del registro menciona a la UTB (tolera erratas; excluye "Simón Bolívar").

Salidas: index.html y tables.xlsx (se publican) e interno/autores_pivot_cuartiles.xlsx (interno).

Ejecutar desde la carpeta ScriptScopusDef:
    python3 build_dashboard.py
"""
import pandas as pd
import numpy as np
import json, re, unicodedata
from pathlib import Path
from itertools import combinations
import openpyxl
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter

# ─── CONFIG ───────────────────────────────────────────────────────────────────
BASE_DIR      = Path(__file__).parent

# Exports de Scopus, organizados por carpetas:
#   exports/utb/      export por AFILIACIÓN UTB (1 archivo; si hay varios se usa el más reciente)
#   exports/authors/  exports por ID de autor de la planta (varios archivos, uno por consulta; se unen)
# Los nombres pueden ser los que da Scopus ("export_<id>_<fecha>.csv"): la fecha se toma del nombre
# ("Dec 14-2026" o "2026-12-14T133218") y, si no aparece, de la fecha de modificación del archivo.
from datetime import datetime as _dt
EXPORTS_DIR   = BASE_DIR / "exports"
UTB_DIR       = EXPORTS_DIR / "utb"
AUTH_DIR      = EXPORTS_DIR / "authors"
def _scopus_date(p):
    m = re.search(r"([A-Z][a-z]{2} \d{1,2}-\d{4})", p.name)
    if m:
        try: return _dt.strptime(m.group(1), "%b %d-%Y")
        except Exception: pass
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})T(\d{2})(\d{2})(\d{2})", p.name)
    if m:
        return _dt(*map(int, m.groups()))
    return _dt.fromtimestamp(p.stat().st_mtime)
_utb_candidates = sorted(UTB_DIR.glob("*.csv"), key=lambda p: (_scopus_date(p), p.stat().st_mtime)) if UTB_DIR.exists() else []
SCOPUS_CSV    = _utb_candidates[-1] if _utb_candidates else None
AUID_CSVS     = sorted(AUTH_DIR.glob("*.csv"), key=_scopus_date) if AUTH_DIR.exists() else []
FACULTY_XLSX     = BASE_DIR / "Base de Datos Scopus 2025.xlsx"
SCIMAGO_CSV      = BASE_DIR / "scimagojr 2025.csv"
CITESCORE_XLSX   = BASE_DIR / "CiteScore 2025.xlsx"
OUT_DIR       = BASE_DIR   # outputs van a la misma carpeta del script (raíz del repo)
START_YEAR    = 2020
TOP_AUTHORS   = 20
TOP_SCHOOLS   = 18
TOP_PAIRS     = 25
TOP_AREAS     = 15
DOC_TYPES     = ["Article", "Conference", "Review", "Other"]
QUARTILES     = ["Q1", "Q2", "Q3", "Q4", "No Q"]

import os
# La sección de DOCENTES (H-index, rankings, filtro de docentes) necesita la lista de planta.
# Sin ese archivo la página se genera igual, solo con la parte institucional.
HAS_ROSTER = FACULTY_XLSX.exists()
INTERNAL_DIR = BASE_DIR / "interno"   # salidas de trabajo que no se publican (pivot Excel)

if SCOPUS_CSV is None:
    raise FileNotFoundError("No se encontró el export por afiliación: coloca un CSV en exports/utb/.")
print(f"📂  Export por afiliación (exports/utb): {SCOPUS_CSV.name}")
print(f"📂  Exports por AU-ID (exports/authors): {len(AUID_CSVS)} archivo(s)")
print(f"👥  Sección de docentes: {'ACTIVADA' if HAS_ROSTER else 'desactivada (no se encontró la lista de planta)'}")

# ─── HELPERS ──────────────────────────────────────────────────────────────────
_LOWER_ES = {"de","del","la","el","las","los","y","e","a","con","en","o","por","para","al"}

def title_case(s):
    if s is None or (isinstance(s, float) and np.isnan(s)): return s
    words = str(s).strip().split()
    return " ".join(
        w.lower() if i > 0 and w.lower() in _LOWER_ES else w.capitalize()
        for i, w in enumerate(words)
    )

def norm_issns(s):
    """Return list of normalised ISSNs (digits + X only, uppercase)."""
    if s is None or (isinstance(s, float) and np.isnan(s)): return []
    return [re.sub(r"[^0-9X]", "", x.upper()) for x in str(s).split(",") if x.strip()]

def doc_type_bucket(t):
    if t is None or (isinstance(t, float) and np.isnan(t)): return "Other"
    t = str(t).lower()
    if "review" in t:                          return "Review"
    if "conference" in t or "proceeding" in t: return "Conference"
    if "article" in t or "data paper" in t or "short survey" in t: return "Article"
    return "Other"

def _extract_authorid(url):
    if url is None or (isinstance(url, float) and np.isnan(url)): return None
    m = re.search(r"authorId=(\d+)", str(url))
    return m.group(1) if m else None

def _canon_id(v):
    if v is None or (isinstance(v, float) and np.isnan(v)): return None
    s = re.sub(r"[^0-9]", "", str(v))
    return s if s else None

def _split_sc(s):
    if s is None or (isinstance(s, float) and np.isnan(s)): return []
    return [x.strip() for x in str(s).split(";") if x.strip()]

def _parse_author_entry(entry):
    if not entry or (isinstance(entry, float) and np.isnan(entry)): return None, None
    # Formato de Scopus: "Apellido I., Afiliación, País"; el nombre es lo anterior a la primera coma
    parts = [p.strip() for p in str(entry).split(",", 1)]
    return parts[0], (parts[1] if len(parts) > 1 else "")

def safe_int(x):
    try: return int(x)
    except: return 0

# ─── LOAD FACULTY ─────────────────────────────────────────────────────────────
print("Loading faculty...")
if HAS_ROSTER:
    faculty_raw = pd.read_excel(FACULTY_XLSX, sheet_name="DOCENTES DE PLANTA 2025-2")
else:
    faculty_raw = pd.DataFrame({"DOCENTE": pd.Series(dtype=str), "ESCUELA": pd.Series(dtype=str),
                                "SCOPUS": pd.Series(dtype=str), "ID SCOPUS": pd.Series(dtype=str)})
faculty_raw["_id_url"]  = faculty_raw.get("SCOPUS",   pd.Series([None]*len(faculty_raw))).apply(_extract_authorid)
faculty_raw["_id_cell"] = faculty_raw.get("ID SCOPUS",pd.Series([None]*len(faculty_raw))).apply(_canon_id)
faculty_raw["author_id"] = faculty_raw["_id_cell"].where(faculty_raw["_id_cell"].notna(), faculty_raw["_id_url"])
faculty_valid = faculty_raw[faculty_raw["author_id"].notna()].copy()
faculty_valid["author_id"] = faculty_valid["author_id"].astype(str).str.strip()
faculty_valid = faculty_valid[faculty_valid["author_id"] != "0"]   # "0" = docente sin perfil Scopus
faculty_valid = faculty_valid.drop_duplicates("author_id").reset_index(drop=True)
faculty_valid["DOCENTE"] = faculty_valid["DOCENTE"].apply(title_case)
faculty_valid["ESCUELA"] = faculty_valid["ESCUELA"].apply(title_case)
faculty_ids  = set(faculty_valid["author_id"])
name_map     = faculty_valid.set_index("author_id")["DOCENTE"].to_dict()
school_map   = faculty_valid.set_index("author_id")["ESCUELA"].to_dict()
print(f"  Faculty loaded: {len(faculty_valid)} docentes")

# ─── LOAD SCOPUS ──────────────────────────────────────────────────────────────
print("Loading Scopus...")
def _read_scopus(p):
    d = pd.read_csv(p, encoding="utf-8-sig")
    d["_src_date"] = _scopus_date(p)
    return d
_df_aff = _read_scopus(SCOPUS_CSV)
_df_aff["_src_date"] = _scopus_date(SCOPUS_CSV)
_frames = [_df_aff]
_df_auth_list = []
for _p in AUID_CSVS:
    _d = _read_scopus(_p); _d["_src_date"] = _scopus_date(_p); _df_auth_list.append(_d)
    print(f"     · {_p.name[:48]:48} {len(_d):>5} filas")
_frames += _df_auth_list
aff_eids = set(_df_aff["EID"])                     # EIDs que Scopus devolvió por afiliación UTB
# Unión por EID: si un paper está en ambos exports se conserva la fila más reciente (citas al día)
df = (pd.concat(_frames, ignore_index=True)
        .sort_values("_src_date", ascending=False, kind="stable")
        .drop_duplicates("EID", keep="first")
        .reset_index(drop=True))
df["from_aff"] = df["EID"].isin(aff_eids)
print(f"  Unión de exports: {len(df)} documentos únicos "
      f"({len(aff_eids)} por afiliación; {len(df)-len(aff_eids)} adicionales por AU-ID)")

# ── Control de completitud de los exports por AU-ID ──────────────────────────────
# Todo documento del export UTB firmado por un docente de la lista DEBE estar también en los
# exports de autores (la consulta AU-ID devuelve todos los documentos del autor). Si faltan, es
# casi seguro que falta un export de autores o quedó incompleto.
if HAS_ROSTER and len(faculty_ids):
    def _ids_of(frame):
        m = {}
        frame = frame[pd.to_numeric(frame["Year"], errors="coerce") >= START_YEAR]   # solo el periodo analizado
        for e, a in zip(frame["EID"], frame["Author(s) ID"].fillna("")):
            for i in str(a).split(";"):
                i = i.strip()
                if i in faculty_ids: m.setdefault(i, set()).add(e)
        return m
    _utb_ids  = _ids_of(_df_aff)
    _auth_ids = _ids_of(pd.concat(_df_auth_list, ignore_index=True)) if _df_auth_list else {}
    _n_esp = -(-len(faculty_ids) // 40)
    _incompl = {i: len(es - _auth_ids.get(i, set())) for i, es in _utb_ids.items()
                if len(es - _auth_ids.get(i, set())) > 0}
    if len(AUID_CSVS) != _n_esp or len(_incompl) > 5:
        print("  ⚠️  ATENCIÓN: los exports por AU-ID parecen INCOMPLETOS "
              f"(archivos en exports/authors: {len(AUID_CSVS)}, consultas esperadas: {_n_esp}; "
              f"{len(_incompl)} docentes tienen documentos en el export UTB que no aparecen en los de autores).")
        print("      Revisa exports/authors/: debe haber un CSV por cada consulta de "
              "interno/consultas_scopus_AUID.txt (sin faltantes ni duplicados de versiones viejas).")
    else:
        print(f"  ✔ Exports por AU-ID completos ({len(AUID_CSVS)} archivos; {len(_utb_ids)} docentes verificados).")
df["Year"] = pd.to_numeric(df["Year"], errors="coerce")
df = df[df["Year"].notna() & (df["Year"] >= START_YEAR)].copy()
df["Year"] = df["Year"].astype(int)
df["doc_type3"] = df["Document Type"].apply(doc_type_bucket)

# ─── AFILIACIÓN UTB POR PAPER ────────────────────────────────────────────────
# Un documento es PRODUCCIÓN UTB si Scopus lo devolvió por afiliación UTB, o si alguna
# afiliación del registro menciona a la UTB (se toleran variantes/erratas como "Tenologica
# de Bolivar" o "Bolvar"; se excluye "Universidad Simón Bolívar"). No depende de ninguna
# lista de docentes.
_UTB_RE = re.compile(r"bol[ií]?var|\bUTB\b", re.I)
_SB_RE  = re.compile(r"(sim[oó]n|colegio\s+mayor\s+de)\s+bol[ií]?var", re.I)   # otras instituciones "Bolívar"
def is_utb_aff(a):
    if a is None or (isinstance(a, float) and np.isnan(a)): return False
    t = _SB_RE.sub("", str(a))
    return bool(_UTB_RE.search(t))
# Lo que Scopus devolvió por afiliación se acepta, salvo que el único "Bolívar" sea de otra institución
_otra_bol = df["Affiliations"].apply(lambda a: bool(_SB_RE.search(str(a))) and not is_utb_aff(a))
df["utb_aff"] = (df["from_aff"] & ~_otra_bol) | df["Affiliations"].apply(is_utb_aff)
eid_utb_aff = df.drop_duplicates("EID").set_index("EID")["utb_aff"].to_dict()
actu = max(_scopus_date(p) for p in [SCOPUS_CSV] + AUID_CSVS).strftime("%b %d-%Y")   # e.g. "Dec 14-2026"
print(f"  Scopus loaded: {len(df)} papers, years {df['Year'].min()}–{df['Year'].max()}")

# ─── LOAD SCIMAGO ─────────────────────────────────────────────────────────────
print("Loading Scimago...")
scimago = pd.read_csv(SCIMAGO_CSV, sep=";")
# Build ISSN → {quartile, sjr, title, categories, areas}
scimago_lookup = {}
for _, row in scimago.iterrows():
    q   = str(row.get("SJR Best Quartile","")).strip()
    sjr = str(row.get("SJR","0")).replace(",",".").strip()
    try: sjr_f = float(sjr)
    except: sjr_f = 0.0
    areas_raw = str(row.get("Areas","")).strip()
    areas_list = [a.strip() for a in areas_raw.split(";") if a.strip()] if areas_raw and areas_raw != "nan" else []
    info = {"quartile": q if q in ("Q1","Q2","Q3","Q4") else "No Q",
            "sjr": sjr_f,
            "scimago_title": str(row.get("Title","")),
            "categories": str(row.get("Categories","")),
            "areas": areas_list}
    for issn in norm_issns(row.get("Issn","")):
        scimago_lookup[issn] = info
print(f"  Scimago lookup: {len(scimago_lookup)} ISSNs")

def get_quartile(issn_raw):
    for issn in norm_issns(issn_raw):
        if issn in scimago_lookup:
            return scimago_lookup[issn]
    return {"quartile":"No Q","sjr":0.0,"scimago_title":"","categories":"","areas":[]}

# ─── LOAD CITESCORE 2025 ──────────────────────────────────────────────────────
print("Loading CiteScore 2025...")

def _norm_cs_issn(v):
    """Normalize a CiteScore ISSN value (often stored as integer) to 8-char string."""
    if v is None or (isinstance(v, float) and np.isnan(v)): return None
    s = re.sub(r"[^0-9Xx]", "", str(v)).upper()
    # Integer ISSNs lack leading zero — zero-pad to 8 chars
    if re.fullmatch(r"[0-9]+", s) and len(s) < 8:
        s = s.zfill(8)
    return s if s else None

# Read xlsx (10 MB — use openpyxl read_only for speed)
_cs_rows = []   # (print_issn, e_issn, quartile_int, citescore, sub_area)
_cs_wb = openpyxl.load_workbook(CITESCORE_XLSX, read_only=True, data_only=True)
_cs_ws = _cs_wb.active
_cs_headers = [c.value for c in next(_cs_ws.iter_rows(min_row=1, max_row=1))]
_CI = {h:i for i,h in enumerate(_cs_headers)}
for _row in _cs_ws.iter_rows(min_row=2, values_only=True):
    _cs_rows.append((
        _norm_cs_issn(_row[_CI["Print ISSN"]]),
        _norm_cs_issn(_row[_CI["E-ISSN"]]),
        _row[_CI["Quartile"]],          # integer 1-4 or None
        _row[_CI["CiteScore"]],
        str(_row[_CI["Scopus Sub-Subject Area"]] or "").strip(),
    ))
_cs_wb.close()

# Build lookup: ISSN → {best_quartile, citescore, areas}
# A journal appears once per subject area → take best (min) quartile
_cs_tmp = {}   # issn → {q_best, cs_val, areas_set}
for print_issn, e_issn, q_int, cs_val, area in _cs_rows:
    q_str = f"Q{q_int}" if q_int in (1,2,3,4) else "No Q"
    cs_f  = float(cs_val) if cs_val is not None else 0.0
    for issn in filter(None, [print_issn, e_issn]):
        if issn not in _cs_tmp:
            _cs_tmp[issn] = {"q_best": q_str, "cs": cs_f, "areas": set()}
        else:
            # Keep best (lowest) quartile
            cur = _cs_tmp[issn]["q_best"]
            if q_str != "No Q" and (cur == "No Q" or int(q_str[1]) < int(cur[1])):
                _cs_tmp[issn]["q_best"] = q_str
        if area:
            _cs_tmp[issn]["areas"].add(area)

citescore_lookup = {
    issn: {"quartile": v["q_best"], "citescore": v["cs"],
           "areas": sorted(v["areas"])}
    for issn, v in _cs_tmp.items()
}
del _cs_tmp, _cs_rows
print(f"  CiteScore lookup: {len(citescore_lookup)} ISSNs")

def get_quartile_cs(issn_raw):
    for issn in norm_issns(issn_raw):
        if issn in citescore_lookup:
            return citescore_lookup[issn]
    # Also try zero-padded version (CiteScore ISSNs may need padding)
    for issn in norm_issns(issn_raw):
        padded = issn.zfill(8)
        if padded in citescore_lookup:
            return citescore_lookup[padded]
    return {"quartile":"No Q","citescore":0.0,"areas":[]}

# ─── BUILD UTB PAPER-LEVEL DATASET ────────────────────────────────────────────
print("Building author-paper dataset...")
records = []
for _, r in df.iterrows():
    eid   = r.get("EID")
    year  = int(r.get("Year"))
    dt3   = r.get("doc_type3")
    issn  = r.get("ISSN")
    src   = str(r.get("Source title",""))
    sci   = get_quartile(issn)

    ids   = _split_sc(r.get("Author(s) ID"))
    awas  = _split_sc(r.get("Authors with affiliations"))
    short = _split_sc(r.get("Authors"))
    n = max(len(ids), len(awas), len(short))
    ids  += [None]*(n-len(ids))
    awas += [None]*(n-len(awas))
    short+= [None]*(n-len(short))

    cs  = get_quartile_cs(issn)
    for i in range(n):
        name,_ = _parse_author_entry(awas[i]) if awas[i] else (None, None)
        if name is None and short[i]:
            name = str(short[i]).strip()
        aid = str(ids[i]).strip() if ids[i] else None
        if aid in ("","nan","None"): aid = None
        records.append({"EID":eid,"Year":year,"doc_type3":dt3,"ISSN":issn,
                        "Source":src,"quartile":sci["quartile"],"sjr":sci["sjr"],
                        "quartile_cs":cs["quartile"],
                        "author_id":aid,"author_name":name,
                        # afiliación PROPIA del autor en este paper (¿menciona a la UTB?)
                        "author_utb": bool(is_utb_aff(awas[i])) if awas[i] else False})

authors_long = pd.DataFrame(records)
authors_long = authors_long.dropna(subset=["author_id","author_name"], how="all")
authors_long["author_id"] = authors_long["author_id"].astype(str).str.strip()

# Filter to UTB planta only
planta_all = authors_long[authors_long["author_id"].isin(faculty_ids)].copy()
planta_all["DOCENTE"] = planta_all["author_id"].map(name_map).fillna(planta_all["author_name"])
planta_all["ESCUELA"] = planta_all["author_id"].map(school_map).fillna("Sin Escuela")
# Producción UTB = solo papers con afiliación UTB; planta_all = cualquier afiliación
planta = planta_all[planta_all["EID"].map(eid_utb_aff).fillna(False).astype(bool)].copy()

# ── CAPA INSTITUCIONAL: un registro por documento con afiliación UTB (sin lista de docentes) ──
_inst_rows = []
for _, _r in df[df["utb_aff"]].iterrows():
    _sci = get_quartile(_r.get("ISSN")); _cs = get_quartile_cs(_r.get("ISSN"))
    _inst_rows.append({"EID":_r["EID"], "Year":int(_r["Year"]), "doc_type3":_r["doc_type3"],
                       "quartile":_sci["quartile"], "quartile_cs":_cs["quartile"], "sjr":_sci["sjr"]})
inst_papers   = pd.DataFrame(_inst_rows, columns=["EID","Year","doc_type3","quartile","quartile_cs","sjr"])
school_papers = inst_papers      # alias histórico: ahora SIEMPRE es el conjunto institucional (por afiliación)
# Autores con afiliación UTB propia en cada documento (para KPI de autores y tooltips)
utb_author_rows = (authors_long[authors_long["author_utb"] & authors_long["author_id"].notna()
                                & ~authors_long["author_id"].isin(["None","nan",""])]
                   [["EID","Year","author_id","author_name"]].drop_duplicates(["EID","author_id"]))
# Unique-paper credit per (EID, DOCENTE) — solo para la capa de docentes
author_papers = planta[["EID","Year","author_id","DOCENTE","ESCUELA","doc_type3","quartile","quartile_cs","sjr"]].drop_duplicates()
# Todos los papers de la planta, cualquier afiliación (solo para H-index, CNA, IRC)
author_papers_all = planta_all[["EID","Year","author_id","DOCENTE","ESCUELA","doc_type3","quartile","quartile_cs","sjr"]].drop_duplicates()

# ── Citation / metadata lookups (used for Impacto section) ────────────────────
_df_dedup = df.drop_duplicates("EID")
eid_cited_by     = _df_dedup.set_index("EID")["Cited by"].apply(
    lambda x: int(pd.to_numeric(x, errors="coerce") or 0)).to_dict()
eid_source_title = _df_dedup.set_index("EID")["Source title"].fillna("").to_dict()
eid_title_full   = _df_dedup.set_index("EID")["Title"].fillna("").to_dict()
eid_doi          = _df_dedup.set_index("EID")["DOI"].fillna("").astype(str).apply(
    lambda x: x.strip() if x.strip() not in ("nan","") else "").to_dict()

# Author name list per EID (autores con afiliación UTB propia; usa el nombre de la lista si existe)
_auth_tmp = {}
for _, _rr in utb_author_rows.iterrows():
    _eid = _rr["EID"]
    # Solo el nombre que trae Scopus (no la lista de planta): así index.html sale IDÉNTICO
    # en el build local y en el de GitHub Actions (que no tiene la lista).
    _nm  = str(_rr.get("author_name") or "")
    if not _nm: continue
    if _eid not in _auth_tmp: _auth_tmp[_eid] = []
    if _nm not in _auth_tmp[_eid]: _auth_tmp[_eid].append(_nm)
eid_utb_authors_impact = _auth_tmp

# UTB unique papers for area expansion
utb_eids = set(school_papers["EID"].unique())
# Build EID → areas mapping from original df (via Scimago and CiteScore ISSN lookup)
eid_to_areas = {}       # Scimago areas
eid_to_areas_cs = {}    # CiteScore sub-subject areas
for _, r in df[df["EID"].isin(utb_eids)].iterrows():
    issn_r = r.get("ISSN")
    sci  = get_quartile(issn_r)
    cs_r = get_quartile_cs(issn_r)
    areas_sci = sci.get("areas", [])
    areas_cs  = cs_r.get("areas", [])
    eid_to_areas[r["EID"]]    = areas_sci if areas_sci else ["Sin clasificar"]
    eid_to_areas_cs[r["EID"]] = areas_cs  if areas_cs  else ["Sin clasificar"]

years_list = sorted(df["Year"].unique().tolist())
print(f"  Producción UTB (por afiliación): {inst_papers['EID'].nunique()} documentos únicos; "
      f"{utb_author_rows['author_id'].nunique()} autores con afiliación UTB")
if HAS_ROSTER:
    print(f"  Capa de docentes: {author_papers['EID'].nunique()} documentos UTB y "
          f"{author_papers_all['EID'].nunique()} (cualquier afiliación) de {author_papers_all['author_id'].nunique()} docentes")

# ─── HELPERS DE CUARTIL ───────────────────────────────────────────────────────
def _use_cs(df_in):
    """Copia con quartile_cs como columna 'quartile' (modo CiteScore) para tables.xlsx."""
    if "quartile_cs" not in df_in.columns:
        return df_in
    return df_in.drop(columns=["quartile"]).rename(columns={"quartile_cs":"quartile"})

def authors_pivot_data(q_col="quartile"):
    """
    Pivot: one row per author.
    q_col selects which quartile column to use ("quartile" for Scimago, "quartile_cs" for CiteScore).
    Q1/Q2/Q3/Q4 = any doc type whose ISSN matched the source.
    SC           = Articles with no match.
    Arts         = all Article-type documents.
    Docs         = all documents.
    """
    if q_col != "quartile":
        ap_src = author_papers.drop(columns=["quartile"]).rename(columns={q_col:"quartile"})
    else:
        ap_src = author_papers
    indexed = ap_src[ap_src["quartile"] != "No Q"].copy()
    arts    = ap_src[ap_src["doc_type3"] == "Article"].copy()
    all_ap  = ap_src.copy()

    info_df = (ap_src
               .drop_duplicates("author_id")
               [["author_id","DOCENTE","ESCUELA"]]
               .copy())

    rows = []
    for _, info in info_df.iterrows():
        aid     = info["author_id"]
        a_idx   = indexed[indexed["author_id"] == aid]  # indexed (any type)
        a_art   = arts[arts["author_id"] == aid]        # articles only
        a_all   = all_ap[all_ap["author_id"] == aid]
        row     = {"name": info["DOCENTE"], "school": info["ESCUELA"], "scopus_id": aid}
        grand_arts = 0
        for y in years_list:
            yi    = a_idx[a_idx["Year"] == y]
            ya_art = a_art[a_art["Year"] == y]
            ya    = a_all[a_all["Year"] == y]
            yd    = {}
            for q in ["Q1","Q2","Q3","Q4"]:
                yd[q] = int(yi[yi["quartile"]==q]["EID"].nunique())
            yd["SC"]         = int(ya_art[ya_art["quartile"]=="No Q"]["EID"].nunique())
            yd["total_arts"] = int(ya_art["EID"].nunique())
            yd["total_docs"] = int(ya["EID"].nunique())
            row[str(y)] = yd
            grand_arts  += yd["total_arts"]
        row["_grand_arts"] = grand_arts
        # H-index: computed from ALL papers (any type/quartile) sorted by citations desc
        idx_eids = author_papers_all[author_papers_all["author_id"] == aid]["EID"].unique()
        cites_sorted = sorted(
            [int(eid_cited_by.get(eid, 0)) for eid in idx_eids], reverse=True)
        row["h_index"] = sum(1 for i, c in enumerate(cites_sorted, 1) if c >= i)
        rows.append(row)

    rows.sort(key=lambda r: (r["school"], -r["_grand_arts"]))
    for r in rows: del r["_grand_arts"]
    return rows

# ─── Serie anual de documentos por tipo (la usa tables.xlsx) ──────────────────
timeline = []
for y in years_list:
    sub = school_papers[school_papers["Year"]==y]
    row = {"year": str(y), "total": int(sub["EID"].nunique())}
    for dt in DOC_TYPES:
        row[dt] = int(sub[sub["doc_type3"]==dt]["EID"].nunique())
    timeline.append(row)

# ─── PAYLOAD ÚNICO: un registro por documento; los agregados se calculan en el navegador ───
# Así los filtros de año y de docentes recalculan TODA la página con los mismos datos.
print("Building payload (documentos + docentes)...")
_cols = ["EID","Year","doc_type3","quartile","quartile_cs","sjr"]
_pool = [inst_papers[_cols]]
if HAS_ROSTER:
    _pool.append(author_papers_all[_cols])
_pap = pd.concat(_pool).drop_duplicates("EID")

_AREA_SCI = sorted({a for l in eid_to_areas.values()    for a in l})
_AREA_CS  = sorted({a for l in eid_to_areas_cs.values() for a in l})
_ai_sci = {a: i for i, a in enumerate(_AREA_SCI)}
_ai_cs  = {a: i for i, a in enumerate(_AREA_CS)}
_AU_IDS = sorted(utb_author_rows["author_id"].unique().tolist())
_au_ix  = {a: i for i, a in enumerate(_AU_IDS)}
_eid_authors = {}
for _e, _a in zip(utb_author_rows["EID"], utb_author_rows["author_id"]):
    _eid_authors.setdefault(_e, []).append(_au_ix[_a])

_papers = {}
for _r in _pap.itertuples(index=False):
    _e = _r.EID
    _is_utb = bool(eid_utb_aff.get(_e, False))
    _papers[str(_e)] = {
        "y": int(_r.Year), "ty": str(_r.doc_type3),
        "q": str(_r.quartile), "qc": str(_r.quartile_cs), "sjr": float(_r.sjr or 0),
        "c": int(eid_cited_by.get(_e, 0)), "u": 1 if _is_utb else 0,
        "t": str(eid_title_full.get(_e, ""))[:160], "s": str(eid_source_title.get(_e, ""))[:80],
        "d": eid_doi.get(_e, ""),
        "an": "; ".join(eid_utb_authors_impact.get(_e, []))[:120],
        "ai": _eid_authors.get(_e, []),
        "a":  [_ai_sci[x] for x in eid_to_areas.get(_e, [])],
        "ac": [_ai_cs[x]  for x in eid_to_areas_cs.get(_e, [])],
    }

payload = {
    "meta": {"updated": actu, "start_year": START_YEAR, "cur_year": int(pd.Timestamp.now().year),
             "years": [str(y) for y in years_list], "top_areas": TOP_AREAS},
    "areas_sci": _AREA_SCI, "areas_cs": _AREA_CS, "authors": _AU_IDS,
    "papers": _papers, "prof": None,
}

# ─── CAPA DE DOCENTES: pivot para Excel + docentes del payload ────────────────
authors_pivot = authors_pivot_cs = []
if HAS_ROSTER:
    print("Building authors pivot (Scimago / CiteScore)...")
    authors_pivot    = authors_pivot_data(q_col="quartile")
    authors_pivot_cs = authors_pivot_data(q_col="quartile_cs")
    print(f"  Pivot: {len(authors_pivot)} docentes × {len(years_list)} años")
    _ap_all = author_papers_all.drop_duplicates(["EID","author_id"])
    _prof_eids = {}
    for _aid, _g in _ap_all.groupby("author_id"):
        _prof_eids[str(_aid)] = [str(x) for x in _g["EID"]]
    _profs = []
    for _, _fr in faculty_valid.iterrows():
        _aid = str(_fr["author_id"])
        if _aid in _prof_eids:
            _profs.append({"id": _aid, "name": _fr["DOCENTE"], "school": _fr["ESCUELA"]})
    _profs.sort(key=lambda x: x["name"])
    payload["prof"] = {"professors": _profs, "prof_papers": _prof_eids}
    print(f"  docentes: {len(_profs)} · documentos del payload: {len(_papers)}")
print(f"Data payload ready ({len(_papers)} documentos).")

# ─── HTML TEMPLATE ────────────────────────────────────────────────────────────
DATA_JSON = json.dumps(payload, ensure_ascii=False, separators=(",",":"))

HTML = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>UTB Scopus Dashboard</title>
<script>
// Aviso visible si algo falla (en vez de dejar la página en blanco sin explicación)
(function(){
  function banner(msg){
    var b=document.getElementById('errBanner');
    if(!b){ b=document.createElement('div'); b.id='errBanner';
      b.style.cssText='position:fixed;left:0;right:0;top:0;z-index:9999;background:#B91C1C;color:#fff;padding:10px 16px;font:13px/1.4 system-ui,sans-serif';
      (document.body||document.documentElement).appendChild(b); }
    b.textContent=msg;
  }
  window.addEventListener('error',function(e){ banner('Error en la página: '+(e.message||'desconocido')+(e.lineno?' (línea '+e.lineno+')':'')); });
  window.addEventListener('load',function(){ if(typeof Chart==='undefined') banner('No se pudo cargar la librería de gráficos (Chart.js). Revisa la conexión a internet y recarga.'); });
})();
</script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
/* ── RESET & BASE ─────────────────────────────────────────────── */
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
html{font-size:15px}
html.smooth{scroll-behavior:smooth}
body{font-family:'Segoe UI',system-ui,-apple-system,Arial,sans-serif;
     background:#F0F4F9;color:#1E293B;-webkit-font-smoothing:antialiased}
/* ── HERO ─────────────────────────────────────────────────────── */
.hero{
  background:linear-gradient(135deg,#F3F8FC 0%,#D6E9F2 38%,#A7D2E4 70%,#F5D7A3 130%);
  padding:52px 72px 76px;position:relative;overflow:hidden;color:#203888}
.hero::before{content:'';position:absolute;inset:0;pointer-events:none;
  background-image:url("data:image/svg+xml,%3Csvg width='40' height='40' viewBox='0 0 40 40' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='%23203888' fill-opacity='0.035'%3E%3Ccircle cx='20' cy='20' r='1.5'/%3E%3C/g%3E%3C/svg%3E")}
.hero::after{content:'';position:absolute;bottom:-80px;right:0;pointer-events:none;
  width:640px;height:420px;
  background:radial-gradient(ellipse at right bottom,rgba(225,156,102,.30) 0%,rgba(245,215,163,.35) 38%,transparent 68%)}
.hero-deco{position:absolute;right:0;top:0;bottom:0;width:58%;
  pointer-events:none;z-index:1;overflow:hidden;color:#518DDD}
.hero-deco svg{width:100%;height:100%;display:block}
.hero-inner{position:relative;z-index:2;max-width:1180px;margin:0 auto;
  display:flex;align-items:flex-start;justify-content:space-between;gap:32px;flex-wrap:wrap}
.hero-text{flex:1;min-width:280px}
.hero-badge{display:inline-flex;align-items:center;gap:7px;
  background:#203888;color:#fff;
  border-radius:999px;padding:5px 16px;font-size:11.5px;font-weight:700;
  letter-spacing:.4px;margin-bottom:18px}
.hero-title{font-size:36px;font-weight:800;letter-spacing:-1px;line-height:1.1;margin-bottom:14px;color:#203888}
.hero-title span{color:#E19C66}
.hero-desc{font-size:13.5px;line-height:1.8;color:rgba(32,56,136,.82);max-width:620px}
.hero-desc strong{color:#203888}
[data-theme="dark"] .hero{background:linear-gradient(140deg,#0B1A25 0%,#16264A 45%,#203888 100%);color:#fff}
[data-theme="dark"] .hero::before{background-image:url("data:image/svg+xml,%3Csvg width='40' height='40' viewBox='0 0 40 40' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='%23fff' fill-opacity='0.018'%3E%3Ccircle cx='20' cy='20' r='1.5'/%3E%3C/g%3E%3C/svg%3E")}
[data-theme="dark"] .hero-deco{color:#A7D2E4}
[data-theme="dark"] .hero-badge{background:#F5D7A3;color:#203888}
[data-theme="dark"] .hero-title{color:#fff}
[data-theme="dark"] .hero-desc{color:rgba(255,255,255,.78)}
[data-theme="dark"] .hero-desc strong{color:#fff}
/* ── KPI STRIP ────────────────────────────────────────────────── */
.kpi-strip{margin-bottom:24px;max-width:1180px;margin:-32px auto 0;padding:0 72px;position:relative;z-index:10}
.kpi-grid{display:grid;grid-template-columns:repeat(5,1fr);gap:13px}
.kpi-card{background:#fff;border-radius:13px;overflow:hidden;
  box-shadow:0 6px 28px rgba(15,23,42,.10);
  transition:transform .16s,box-shadow .16s;animation:riseIn .5s ease both}
.kpi-card:hover{transform:translateY(-3px);box-shadow:0 14px 40px rgba(15,23,42,.15)}
.kpi-stripe{background:var(--ac);color:#fff;padding:10px 16px;
  display:flex;align-items:center;gap:8px;}
.kpi-stripe-lbl{font-size:9px;font-weight:700;text-transform:uppercase;
  letter-spacing:.7px;color:rgba(255,255,255,.9);line-height:1.3;white-space:normal;}
.kpi-body{padding:14px 18px 12px;}
.kpi-card:nth-child(1){--ac:#518DDD;animation-delay:.04s}
.kpi-card:nth-child(2){--ac:#203888;animation-delay:.08s}
.kpi-card:nth-child(3){--ac:#203888;animation-delay:.12s}
.kpi-card:nth-child(4){--ac:#518DDD;animation-delay:.16s}
.kpi-card:nth-child(5){--ac:#E19C66;animation-delay:.20s}
.kpi-card:nth-child(6){--ac:#518DDD;animation-delay:.24s}
.kpi-card:nth-child(5) .kpi-stripe,.kpi-card:nth-child(5) .kpi-stripe-lbl{color:#203888}
.kpi-lbl{font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.8px;
  color:#94A3B8;margin-bottom:5px}
.kpi-val{font-size:38px;font-weight:800;line-height:1;color:#0F172A}
.kpi-val.sm{font-size:26px}
.kpi-sub{font-size:10.5px;color:#94A3B8;margin-top:5px}
/* ── BARRA DE FILTROS (dentro de la barra fija) ────────────────── */
.fbar{max-width:1180px;margin:0 auto;padding:6px 60px 10px;display:flex;flex-wrap:wrap;gap:8px 20px;align-items:center;
  border-top:1px solid #EEF1F5}
.fg{display:flex;align-items:center;gap:7px;flex-wrap:wrap}
.fl{font-size:10px;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:.6px}
.chips{display:flex;flex-wrap:wrap;gap:4px}
.chip{border:1.5px solid #CBD5E1;background:#fff;border-radius:14px;padding:2px 9px;font-size:11.5px;font-weight:600;color:#475569;cursor:pointer;user-select:none}
.chip.on{background:#518DDD;border-color:#518DDD;color:#fff}
.fbtn{border:1.5px solid #CBD5E1;background:#fff;border-radius:8px;padding:3px 10px;font-size:11.5px;font-weight:600;color:#334155;cursor:pointer;font-family:inherit}
.fbtn:hover{border-color:#94A3B8}
.fsel,.pf-panel select{border:1.5px solid #CBD5E1;border-radius:8px;padding:4px 8px;font-size:12px;background:#fff;color:#1E293B;font-family:inherit}
.fsum{margin-left:auto;font-size:11.5px;font-weight:700;color:#518DDD}
.pf{position:relative}
.pf-btn{min-width:170px;display:flex;justify-content:space-between;gap:8px;align-items:center;background:#fff;border:1.5px solid #CBD5E1;border-radius:8px;padding:3px 10px;font-size:12px;cursor:pointer;color:#1E293B;font-family:inherit}
.pf-panel{display:none;position:absolute;top:calc(100% + 6px);left:0;z-index:80;width:350px;background:#fff;border:1px solid #CBD5E1;border-radius:10px;box-shadow:0 10px 30px rgba(15,23,42,.18);padding:10px}
.pf-panel.open{display:block}
.pf-panel select{width:100%;margin-bottom:6px}
.pf-panel input[type=text]{width:100%;padding:6px 9px;border:1.5px solid #CBD5E1;border-radius:8px;font-size:12.5px;margin-bottom:7px;background:#fff;color:#1E293B}
.pf-acts{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:7px}
.pf-list{max-height:260px;overflow:auto;border-top:1px solid #E2E8F0;padding-top:4px}
.pf-list label{display:flex;gap:7px;align-items:center;font-size:12.5px;font-weight:400;color:#1E293B;margin:0;padding:3px 2px;cursor:pointer}
.pf-list label:hover{background:#F1F5F9}
.pf-sub,.small{font-size:11.5px;color:#64748B}
.pf-sub{margin-top:6px}
/* ── MAPA DE CALOR ── */
.hm th,.hm td{padding:7px 10px;text-align:center;white-space:nowrap;border-bottom:1px solid #EEF1F5}
.hm td.l,.hm th.l{text-align:left;position:sticky;left:0;background:#fff;z-index:1;min-width:230px}
.hm td.c{font-weight:700;min-width:58px}
.hm .off{opacity:.35}
.hm tr.tot td{font-weight:800;border-top:2px solid #CBD5E1}
[data-theme="dark"] .hm td.l,[data-theme="dark"] .hm th.l{background:#1E293B}
/* ── SECCIÓN DOCENTES ─────────────────────────────────────────── */
.seg{display:inline-flex;border:1.5px solid #CBD5E1;border-radius:8px;overflow:hidden}
.seg button{border:0;background:#fff;padding:5px 12px;font-size:12px;font-weight:600;color:#475569;cursor:pointer;font-family:inherit}
.seg button.on{background:#203888;color:#fff}
.d-aff{display:flex;align-items:center;gap:10px;margin-bottom:14px;flex-wrap:wrap}
.d-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:14px}
.d-kpi{background:#fff;border-radius:12px;padding:12px 16px;border-top:4px solid #518DDD;box-shadow:0 2px 12px rgba(15,23,42,.07)}
.d-kpi b{display:block;font-size:26px;font-weight:800;color:#0F172A;line-height:1.15}
.d-kpi span{font-size:11px;color:#64748B}
.d-tw{max-height:560px;overflow:auto;border:1px solid #E2E8F0;border-radius:10px}
.d-tw table{border-collapse:collapse;width:100%;font-size:12.5px}
.d-tw th,.d-tw td{padding:7px 10px;border-bottom:1px solid #EEF1F5;text-align:center;white-space:nowrap}
.d-tw th{background:#F8FAFC;font-weight:700;color:#475569;position:sticky;top:0;z-index:2}
.d-tw td.l,.d-tw th.l{text-align:left}
.d-tw tbody tr:hover td{background:#F8FAFC}
.d-tw table.pv th,.d-tw table.pv td{font-size:11.5px;padding:5px 7px}
.d-tw .yr{background:#EEF3F8;border-left:2px solid #CBD5E1}
.d-tw td.fx,.d-tw th.fx{position:sticky;left:0;background:#fff;z-index:3;text-align:left;min-width:230px}
.d-tw th.fx{background:#F8FAFC;z-index:4}
.cat{display:inline-block;min-width:34px;border-radius:6px;padding:1px 8px;font-size:11.5px;font-weight:800;color:#fff}
.c3{background:#203888}.c2{background:#518DDD}.c1{background:#A7D2E4;color:#0F172A}.c0{background:#E2E8F0;color:#64748B}
.catcards{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px}
.catcard{flex:1;min-width:150px;border-radius:10px;padding:10px 14px;color:#fff}
.catcard b{font-size:28px;display:block;line-height:1.1}
[data-theme="dark"] .fbar{border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .fl,[data-theme="dark"] .small,[data-theme="dark"] .pf-sub{color:#94A3B8}
[data-theme="dark"] .chip,[data-theme="dark"] .fbtn,[data-theme="dark"] .fsel,[data-theme="dark"] .pf-btn,[data-theme="dark"] .pf-panel,
[data-theme="dark"] .pf-panel select,[data-theme="dark"] .pf-panel input[type=text],[data-theme="dark"] .seg button{background:#1E293B;color:#E2E8F0;border-color:#475569}
[data-theme="dark"] .chip.on{background:#518DDD;border-color:#518DDD;color:#fff}
[data-theme="dark"] .seg button.on{background:#518DDD}
[data-theme="dark"] .pf-list label{color:#E2E8F0}
[data-theme="dark"] .pf-list label:hover{background:#334155}
[data-theme="dark"] .fsum{color:#A7D2E4}
[data-theme="dark"] .d-kpi{background:#1E293B}
[data-theme="dark"] .d-kpi b{color:#F1F5F9}
[data-theme="dark"] .d-tw{border-color:#334155}
[data-theme="dark"] .d-tw th{background:#0F172A;color:#94A3B8}
[data-theme="dark"] .d-tw td{border-color:#334155;color:#E2E8F0}
[data-theme="dark"] .d-tw tbody tr:hover td{background:#334155}
[data-theme="dark"] .d-tw td.fx{background:#1E293B}
[data-theme="dark"] .d-tw th.fx{background:#0F172A}
[data-theme="dark"] .d-tw .yr{background:#273449;border-color:#475569}
/* ── NAV BAR ──────────────────────────────────────────────────── */
.nav-bar{margin-top:24px;position:sticky;top:0;z-index:50;background:rgba(255,255,255,.92);
  backdrop-filter:blur(10px);border-bottom:1px solid #E2E8F0;
  box-shadow:0 2px 12px rgba(15,23,42,.06)}
.nav-inner{max-width:1180px;margin:0 auto;padding:0 60px;
  display:flex;gap:2px;overflow-x:auto;align-items:center;min-height:52px}
.nav-link{display:inline-flex;align-items:center;gap:5px;padding:6px 13px;font-size:10px;font-weight:600;
  color:var(--nav-fg,#fff);text-decoration:none;white-space:nowrap;border-radius:20px;margin:0 2px;
  transition:opacity .15s,box-shadow .15s,transform .1s;letter-spacing:.1px;border:none;
  background:var(--nav-clr,#518DDD);opacity:.68;}
.nav-link:hover{opacity:1;box-shadow:0 3px 12px rgba(0,0,0,.22);transform:translateY(-1px)}
.nav-link.active{opacity:1;box-shadow:0 3px 14px rgba(0,0,0,.25)}
/* ── SECTIONS ─────────────────────────────────────────────────── */
.section{padding:52px 72px;max-width:1180px;margin:0 auto;scroll-margin-top:120px}
.section-hd{margin-bottom:28px}
.section-eye{display:inline-flex;align-items:center;gap:5px;
  background:var(--sec-clr,#518DDD);color:var(--sec-fg,#fff);
  font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:1.2px;
  padding:3px 11px;border-radius:999px;margin-bottom:10px;}
.section-title{font-size:22px;font-weight:800;color:#0F172A;letter-spacing:-.4px}
.section-sub{font-size:13.5px;color:#64748B;margin-top:6px;line-height:1.6}
/* ── CHART CARDS ──────────────────────────────────────────────── */
.card{background:#fff;border-radius:16px;padding:28px 28px 20px;
  box-shadow:0 3px 20px rgba(15,23,42,.07);border:1px solid rgba(226,232,240,.8);
  margin-bottom:24px;animation:riseIn .5s ease both;
  transition:box-shadow .18s}
.card:hover{box-shadow:0 10px 40px rgba(15,23,42,.12)}
.card-hd{display:flex;align-items:center;justify-content:space-between;margin-bottom:20px}
.card-title{font-size:14px;font-weight:700;color:#1E293B;letter-spacing:-.1px}
.card-dot{width:8px;height:8px;border-radius:50%;display:inline-block;margin-right:7px}
.card-note{font-size:11.5px;color:#94A3B8;background:#F8FAFC;
  padding:4px 10px;border-radius:6px}
.card-hd-right{display:flex;align-items:center;gap:8px}
.chart-wrap{position:relative}
/* ── 2-COL GRID for small charts ─────────────────────────────── */
.grid-2{display:grid;grid-template-columns:1fr 1fr;gap:24px;margin-bottom:24px}
/* ── NOTE BOXES ───────────────────────────────────────────────── */
.note{border-radius:9px;padding:13px 17px;font-size:13px;line-height:1.7;margin-bottom:18px}
.note-y{background:#FEFCE8;border-left:10px solid #F5D7A3;color:#78350F}
.note-b{background:#E8F3FA;border-left:10px solid #518DDD;color:#203888}
.note-s{background:#F8FAFC;border-left:10px solid #64748B;color:#334155}
.note ul{margin-left:16px;margin-top:6px}.note li{margin:4px 0}
/* ── CREDITS ──────────────────────────────────────────────────── */
.credits{background:#0F172A;border-radius:14px;padding:22px 26px;
  color:rgba(255,255,255,.7);font-size:13px;line-height:1.7;margin-bottom:24px}
.credits strong{color:#fff}
/* ── FOOTER ───────────────────────────────────────────────────── */
footer{background:#0F172A;color:rgba(255,255,255,.45);padding:28px 72px;
  font-size:12.5px;line-height:1.7;margin-top:40px}
footer strong{color:rgba(255,255,255,.75)}
/* ── DIVIDER ──────────────────────────────────────────────────── */
hr.div{border:none;border-top:1px solid #E2E8F0;margin:8px 0 28px}
/* ── IMPACT KPI CARDS ─────────────────────────────────────────── */
.ik-card{background:#fff}
.ik-body{padding:14px 18px 12px}
.ik-val{font-size:42px;font-weight:800;color:#0F172A;line-height:1;letter-spacing:-1px}
.ik-sub{font-size:10.5px;color:#94A3B8;margin-top:6px}
.ik-cite{font-size:28px;font-weight:800;line-height:1;margin-top:6px}
[data-theme="dark"] .ik-card{background:#1E293B!important;border-color:rgba(255,255,255,.08)!important}
[data-theme="dark"] .ik-val{color:#F1F5F9!important}
[data-theme="dark"] .ik-sub{color:#64748B!important}
[data-theme="dark"] .ik-cite{opacity:.9}
/* ── SECTION DIVIDER ──────────────────────────────────────────────── */
.sec-divider{display:flex;align-items:center;padding:0 72px;max-width:1180px;margin:0 auto;gap:0}
.sec-divider::before,.sec-divider::after{content:'';flex:1;height:1px;
  background:linear-gradient(to var(--dir,right),transparent,#D1D8E0)}
.sec-divider::after{--dir:left}
.sec-divider-gems{display:flex;gap:6px;padding:0 14px;align-items:center}
.sec-divider-gems span{width:6px;height:6px;border-radius:1px;
  transform:rotate(45deg);display:inline-block}
.sec-divider-gems span:nth-child(1){background:#F5D7A3;opacity:.5}
.sec-divider-gems span:nth-child(2){background:#E19C66;opacity:.7}
.sec-divider-gems span:nth-child(3){background:#F5D7A3;opacity:.5}
/* ── DARK MODE ─────────────────────────────────────────────────── */
[data-theme="dark"]{color-scheme:dark}
[data-theme="dark"] body{background:#0F172A;color:#E2E8F0}
[data-theme="dark"] .card{background:#1E293B;border-color:rgba(255,255,255,.06);
  box-shadow:0 3px 20px rgba(0,0,0,.4)}
[data-theme="dark"] .card:hover{box-shadow:0 10px 40px rgba(0,0,0,.55)}
[data-theme="dark"] .nav-bar{background:rgba(15,23,42,.96);border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .nav-link{color:var(--nav-fg,#fff);opacity:.6}
[data-theme="dark"] .nav-link:hover{opacity:1;color:var(--nav-fg,#fff)}
[data-theme="dark"] .nav-link.active{opacity:1;color:var(--nav-fg,#fff)}
[data-theme="dark"] .kpi-card{background:#1E293B;box-shadow:0 6px 28px rgba(0,0,0,.35)}
[data-theme="dark"] .kpi-body{background:#1E293B}
[data-theme="dark"] .kpi-stripe-lbl{color:rgba(255,255,255,.9)}
[data-theme="dark"] .kpi-val{color:#F1F5F9}
[data-theme="dark"] .kpi-sub{color:#94A3B8}
[data-theme="dark"] .kpi-lbl{color:#94A3B8}
[data-theme="dark"] .section-title{color:#F1F5F9}
[data-theme="dark"] .section-sub{color:#94A3B8}
[data-theme="dark"] .section-eye:not([style*="color:#203888"]){color:#fff}
[data-theme="dark"] .card-title{color:#E2E8F0}
[data-theme="dark"] .card-note{background:#0F172A;color:#64748B}
[data-theme="dark"] .note-y{background:#2D1D02;border-color:#F5D7A3;color:#FDE68A}
[data-theme="dark"] .note-b{background:#0D1E2C;border-color:#518DDD;color:#BAE6FD}
[data-theme="dark"] .note-s{background:#1E293B;border-color:#475569;color:#94A3B8}
[data-theme="dark"] hr.div{border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .zerv{color:#334155}
/* ── THEME TOGGLE SWITCH ───────────────────────────────────────── */
.theme-btn{
  margin-left:auto;padding:6px 12px 6px 10px;
  background:#F8FAFC;border:1.5px solid #E2E8F0;border-radius:20px;
  cursor:pointer;color:#64748B;display:flex;align-items:center;gap:9px;
  transition:border-color .2s,background .2s,box-shadow .2s;flex-shrink:0;
  font-family:inherit;align-self:center;font-size:13px;font-weight:600}
.theme-btn:hover{border-color:#93C5FD;background:#E8F3FA;box-shadow:0 2px 10px rgba(37,99,235,.1)}
.theme-track{display:inline-block;width:34px;height:19px;background:#A7D2E4;
  border-radius:10px;position:relative;transition:background .25s;flex-shrink:0}
.theme-thumb{position:absolute;top:2.5px;left:2.5px;width:14px;height:14px;
  background:#fff;border-radius:50%;transition:transform .25s cubic-bezier(.4,0,.2,1);
  box-shadow:0 1px 4px rgba(0,0,0,.18)}
[data-theme="dark"] .theme-btn{border-color:#334155;color:#94A3B8;background:#1E293B}
[data-theme="dark"] .theme-btn:hover{border-color:#518DDD;background:#0D1E2C;box-shadow:0 2px 10px rgba(59,130,246,.15)}
[data-theme="dark"] .theme-track{background:#518DDD}
[data-theme="dark"] .theme-thumb{transform:translateX(15px)}
/* ── KPI ICON ─────────────────────────────────────────────────── */
.kpi-icon{display:flex;align-items:center;opacity:.92;transition:transform .2s}
.kpi-card:hover .kpi-icon{transform:scale(1.12)}
/* ── BACK TO TOP ──────────────────────────────────────────────── */
.back-top{
  position:fixed;bottom:28px;right:28px;width:44px;height:44px;
  border-radius:50%;background:#203888;color:#fff;border:none;
  font-size:18px;font-weight:800;cursor:pointer;
  box-shadow:0 4px 20px rgba(29,78,216,.35);
  opacity:0;transform:translateY(10px);
  transition:opacity .22s,transform .22s,background .15s;
  z-index:999;display:flex;align-items:center;justify-content:center}
.back-top.visible{opacity:1;transform:translateY(0)}
.back-top:hover{background:#203888;box-shadow:0 6px 28px rgba(29,78,216,.45)}
[data-theme="dark"] .back-top{background:#518DDD;box-shadow:0 4px 20px rgba(59,130,246,.35)}
[data-theme="dark"] .back-top:hover{background:#518DDD}
/* ── ANIMATIONS ───────────────────────────────────────────────── */
@keyframes riseIn{from{opacity:0;transform:translateY(18px)}to{opacity:1;transform:translateY(0)}}
/* ── RESPONSIVE ───────────────────────────────────────────────── */
@media(max-width:1000px){
  .hero{padding:40px 28px 70px}.kpi-strip{padding:0 28px}
  .kpi-grid{grid-template-columns:repeat(3,1fr)}
  .nav-inner,.section{padding-left:28px;padding-right:28px}
  .grid-2{grid-template-columns:1fr}}
@media(max-width:580px){
  .hero-title{font-size:26px}.kpi-grid{grid-template-columns:repeat(2,1fr)}
  .grid-2{grid-template-columns:1fr}}
@media(max-width:900px){
  .nav-bar{position:relative}
  .nav-inner{padding:0 16px}
  .fbar{padding:6px 16px 10px}
  .section{padding:36px 20px}
}
/* ── RICH CHART TOOLTIPS ──────────────────────────────────────── */
.ch-tt{
  position:fixed;z-index:9999;pointer-events:none;
  background:#fff;border:1px solid #E2E8F0;border-radius:10px;
  box-shadow:0 8px 28px rgba(0,0,0,.14);padding:10px 13px;
  width:680px;max-height:420px;overflow-y:auto;
  font-size:10px;color:#334155;opacity:0;transition:opacity .18s;
}
.ch-tt.tt-vis{opacity:1;pointer-events:auto}
.ch-tt .tt-hdr{
  font-weight:700;font-size:11px;color:#1e293b;
  border-bottom:1px solid #E2E8F0;padding-bottom:5px;margin-bottom:7px;
}
.ch-tt .tt-row{
  display:flex;gap:6px;align-items:flex-start;
  padding:3px 0;border-bottom:1px solid #F1F5F9;
}
.ch-tt .tt-row:last-child{border-bottom:none}
.tt-q{flex-shrink:0;font-size:8px;font-weight:700;padding:2px 4px;
  border-radius:3px;color:#fff;margin-top:2px;line-height:1.3}
.tt-q.Q1{background:#203888}.tt-q.Q2{background:#518DDD}
.tt-q.Q3{background:#F5D7A3}.tt-q.Q4{background:#E19C66}
.tt-q.NoQ{background:#94A3B8}
.tt-title{font-size:9.5px;color:#1e293b;line-height:1.4}
.tt-jrnl{font-size:8.5px;color:#64748B;margin-top:1px}
.tt-more{text-align:center;color:#94A3B8;font-size:8.5px;padding-top:5px}
[data-theme="dark"] .ch-tt{background:#1E293B;border-color:#334155;color:#A7D2E4}
[data-theme="dark"] .ch-tt .tt-hdr{color:#F1F5F9;border-color:#334155}
[data-theme="dark"] .ch-tt .tt-row{border-color:#2D3F55}
[data-theme="dark"] .tt-title{color:#F1F5F9}
[data-theme="dark"] .tt-jrnl{color:#94A3B8}
</style>
</head>
<body>

<!-- HERO -->
<header class="hero">
  <div class="hero-deco" aria-hidden="true">
  <svg viewBox='0 0 620 380' xmlns='http://www.w3.org/2000/svg' preserveAspectRatio='xMidYMid slice'>
    <defs>
      <radialGradient id='hg1' cx='78%' cy='60%' r='40%'>
        <stop offset='0%' stop-color='#F5D7A3' stop-opacity='0.20'/>
        <stop offset='100%' stop-color='#F5D7A3' stop-opacity='0'/>
      </radialGradient>
      <radialGradient id='hg2' cx='80%' cy='65%' r='24%'>
        <stop offset='0%' stop-color='#E19C66' stop-opacity='0.15'/>
        <stop offset='100%' stop-color='#E19C66' stop-opacity='0'/>
      </radialGradient>
    </defs>
    <rect x='0' y='0' width='620' height='380' fill='url(#hg1)'/>
    <rect x='0' y='0' width='620' height='380' fill='url(#hg2)'/>
    <!-- Globe/knowledge arcs (honey bronze) -->
    <circle cx='490' cy='220' r='222' fill='none' stroke='#F5D7A3' stroke-width='1.2' opacity='0.12'/>
    <circle cx='490' cy='220' r='172' fill='none' stroke='#F5D7A3' stroke-width='0.8' opacity='0.10'/>
    <circle cx='490' cy='220' r='122' fill='none' stroke='#F5D7A3' stroke-width='0.7' opacity='0.11'/>
    <circle cx='490' cy='220' r='74' fill='#F5D7A3' opacity='0.08'/>
    <circle cx='490' cy='220' r='38' fill='#F5D7A3' opacity='0.14'/>
    <!-- Globe latitude/longitude grid (sky blue) -->
    <ellipse cx='490' cy='220' rx='122' ry='30' fill='none' stroke='currentColor' stroke-width='0.6' opacity='0.20'/>
    <ellipse cx='490' cy='220' rx='122' ry='72' fill='none' stroke='currentColor' stroke-width='0.5' opacity='0.15'/>
    <ellipse cx='490' cy='220' rx='122' ry='110' fill='none' stroke='currentColor' stroke-width='0.4' opacity='0.10'/>
    <line x1='490' y1='98' x2='490' y2='342' stroke='currentColor' stroke-width='0.6' opacity='0.16'/>
    <line x1='368' y1='220' x2='612' y2='220' stroke='currentColor' stroke-width='0.6' opacity='0.16'/>
    <!-- Bar chart silhouette (bottom-left accent) -->
    <rect x='28' y='272' width='18' height='88' fill='#E19C66' opacity='0.28' rx='2'/>
    <rect x='53' y='244' width='18' height='116' fill='#E19C66' opacity='0.35' rx='2'/>
    <rect x='78' y='210' width='18' height='150' fill='#E19C66' opacity='0.41' rx='2'/>
    <rect x='103' y='180' width='18' height='180' fill='#F5D7A3' opacity='0.33' rx='2'/>
    <rect x='128' y='217' width='18' height='143' fill='#E19C66' opacity='0.28' rx='2'/>
    <rect x='153' y='254' width='18' height='106' fill='#E19C66' opacity='0.23' rx='2'/>
    <!-- Citation network — hub node -->
    <circle cx='280' cy='118' r='9' fill='currentColor' opacity='0.72'/>
    <circle cx='280' cy='118' r='18' fill='none' stroke='currentColor' stroke-width='1' opacity='0.28'/>
    <!-- Satellite nodes -->
    <circle cx='222' cy='76'  r='5.5' fill='currentColor' opacity='0.58'/>
    <circle cx='336' cy='72'  r='5'   fill='currentColor' opacity='0.52'/>
    <circle cx='364' cy='132' r='4.5' fill='currentColor' opacity='0.48'/>
    <circle cx='320' cy='178' r='5'   fill='currentColor' opacity='0.52'/>
    <circle cx='228' cy='170' r='4'   fill='currentColor' opacity='0.48'/>
    <circle cx='186' cy='118' r='4'   fill='currentColor' opacity='0.44'/>
    <!-- Peripheral nodes -->
    <circle cx='195' cy='52'  r='3'   fill='#F5D7A3' opacity='0.50'/>
    <circle cx='383' cy='62'  r='3'   fill='#E19C66' opacity='0.45'/>
    <circle cx='407' cy='160' r='3.5' fill='currentColor' opacity='0.38'/>
    <circle cx='347' cy='210' r='3'   fill='#F5D7A3' opacity='0.44'/>
    <circle cx='170' cy='182' r='3'   fill='currentColor' opacity='0.38'/>
    <circle cx='148' cy='96'  r='2.5' fill='currentColor' opacity='0.34'/>
    <!-- Hub edges -->
    <line x1='280' y1='118' x2='222' y2='76'  stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='336' y2='72'  stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='364' y2='132' stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='320' y2='178' stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='228' y2='170' stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='186' y2='118' stroke='currentColor' stroke-width='0.9' opacity='0.26'/>
    <!-- Peripheral edges -->
    <line x1='222' y1='76'  x2='195' y2='52'  stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='222' y1='76'  x2='148' y2='96'  stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='336' y1='72'  x2='383' y2='62'  stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='364' y1='132' x2='407' y2='160' stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='320' y1='178' x2='347' y2='210' stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='228' y1='170' x2='170' y2='182' stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <line x1='186' y1='118' x2='148' y2='96'  stroke='currentColor' stroke-width='0.6' opacity='0.18'/>
    <!-- Rising trend line (dashed honey bronze) -->
    <polyline points='28,342 94,306 168,264 252,220 358,180 464,146 570,112'
      fill='none' stroke='#F5D7A3' stroke-width='1.5' opacity='0.20' stroke-dasharray='5,8'/>
    <!-- Scatter publication dots -->
    <circle cx='64'  cy='180' r='2'   fill='currentColor' opacity='0.22'/>
    <circle cx='100' cy='154' r='1.5' fill='currentColor' opacity='0.18'/>
    <circle cx='132' cy='134' r='2'   fill='currentColor' opacity='0.18'/>
    <circle cx='430' cy='86'  r='2'   fill='#F5D7A3' opacity='0.24'/>
    <circle cx='460' cy='56'  r='1.5' fill='currentColor' opacity='0.18'/>
    <circle cx='538' cy='90'  r='2'   fill='#E19C66' opacity='0.20'/>
    <circle cx='570' cy='58'  r='1.5' fill='currentColor' opacity='0.18'/>
    <circle cx='594' cy='150' r='2'   fill='currentColor' opacity='0.18'/>
  </svg>
  </div>
  <div class="hero-inner">
    <div class="hero-text">
      <div class="hero-badge"><svg width='15' height='15' viewBox='0 0 16 16' fill='currentColor' style='vertical-align:-2px' aria-hidden='true'><rect x='1' y='9' width='3' height='6' rx='0.5'/><rect x='6.5' y='5' width='3' height='10' rx='0.5'/><rect x='12' y='1' width='3' height='14' rx='0.5'/></svg> Scopus · Scimago JR 2025 · CiteScore 2025</div>
      <h1 class="hero-title">UTB Scopus Dashboard <span>&#8805; __START_YEAR__</span></h1>
      <p class="hero-desc">
        Caracterización bibliométrica de la producción científica de la
        <strong>Universidad Tecnológica de Bolívar</strong>, medida por afiliación institucional en Scopus. Incorpora dos clasificadores
        internacionales de revistas: <strong>Scimago JR 2025</strong> (SJR — índice de
        prestigio ponderado por citas) y <strong>CiteScore 2025</strong> (índice Scopus
        basado en citas sobre un período de cuatro años). Ambos asignan cuartiles Q1–Q4
        y pueden alternarse desde el selector <em>Clasificador</em> del panel superior.
        <strong>Datos actualizados al __ACTU__</strong> (fecha del export Scopus).
        Un documento cuenta como producción UTB cuando alguna de sus afiliaciones registradas en Scopus menciona a la UTB, sin depender de ninguna lista de profesores.
        Use la <strong>barra de filtros</strong> (años y docentes) para recalcular toda la página, incluidos los indicadores individuales de la sección <em>Docentes</em>.
      </p>
    </div>
  </div>
</header>

<!-- KPI STRIP -->
<div class="kpi-strip">
  <div class="kpi-grid">
<div class="kpi-card">
      <div class="kpi-stripe"><span class="kpi-icon"><svg width='22' height='22' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='2' y='1' width='12' height='14' rx='1'/><rect x='4' y='5' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='8' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='11' width='5' height='1.5' rx='0.5' fill='white'/></svg></span><span class="kpi-stripe-lbl">Docs únicos</span></div>
      <div class="kpi-body">
        <div class="kpi-val" id="k-docs">—</div>
        <div class="kpi-sub">desde __START_YEAR__</div>
      </div>
    </div>
<div class="kpi-card">
      <div class="kpi-stripe"><span class="kpi-icon"><svg width='22' height='22' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='1' y='1' width='14' height='14' rx='1.5'/><rect x='3' y='3' width='5' height='5' rx='0.5' fill='white'/><rect x='9.5' y='3' width='4' height='1.5' rx='0.5' fill='white'/><rect x='9.5' y='6' width='2.5' height='1.5' rx='0.5' fill='white'/><rect x='3' y='10' width='10' height='1.5' rx='0.5' fill='white'/><rect x='3' y='12.5' width='7' height='1.5' rx='0.5' fill='white'/></svg></span><span class="kpi-stripe-lbl">Artículos</span></div>
      <div class="kpi-body">
        <div class="kpi-val" id="k-arts">—</div>
        <div class="kpi-sub">en revistas indexadas</div>
      </div>
    </div>
<div class="kpi-card">
      <div class="kpi-stripe"><span class="kpi-icon"><svg width='22' height='22' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M8 1l1.8 3.6 4 .6-2.9 2.8.7 4-3.6-1.9-3.6 1.9.7-4L2.2 5.2l4-.6z'/></svg></span><span class="kpi-stripe-lbl">% Cuartil Q1</span></div>
      <div class="kpi-body">
        <div class="kpi-val" id="k-q1">—</div>
        <div class="kpi-sub">de artículos con cuartil</div>
      </div>
    </div>
<div class="kpi-card">
      <div class="kpi-stripe"><span class="kpi-icon"><svg width='22' height='22' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M8 1 15 4v5c0 4-3.1 6.4-7 7-3.9-.6-7-3-7-7V4z'/><path d='M5 8l2 2 4-4' fill='none' stroke='white' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'/></svg></span><span class="kpi-stripe-lbl">% Q1 + Q2</span></div>
      <div class="kpi-body">
        <div class="kpi-val" id="k-q1q2">—</div>
        <div class="kpi-sub">de artículos con cuartil</div>
      </div>
    </div>
<div class="kpi-card">
      <div class="kpi-stripe"><span class="kpi-icon"><svg width='22' height='22' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><circle cx='8' cy='5' r='3.5'/><path d='M1.5 15.5c0-3.6 2.9-6.5 6.5-6.5s6.5 2.9 6.5 6.5z'/></svg></span><span class="kpi-stripe-lbl">Autores UTB</span></div>
      <div class="kpi-body">
        <div class="kpi-val" id="k-auth">—</div>
        <div class="kpi-sub">autores con afiliación UTB</div>
      </div>
    </div>
  </div>
</div>

<!-- NAV -->
<nav class="nav-bar" id="navBar">
  <div class="nav-inner">
    <a class="nav-link active" href="#sec-prod" style="--nav-clr:#518DDD"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='1' y='11' width='3' height='4' rx='0.5'/><rect x='6.5' y='7' width='3' height='8' rx='0.5'/><rect x='12' y='3' width='3' height='12' rx='0.5'/></svg> Producción</a>
    <a class="nav-link" href="#sec-calidad" style="--nav-clr:#203888" id="nav-calidad"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M8 1 15 4v5c0 4-3.1 6.4-7 7-3.9-.6-7-3-7-7V4z'/></svg> Calidad</a>
    <a class="nav-link" href="#sec-areas" style="--nav-clr:#F5D7A3;--nav-fg:#203888"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='1' y='1' width='6' height='6' rx='1'/><rect x='9' y='1' width='6' height='6' rx='1'/><rect x='1' y='9' width='6' height='6' rx='1'/><rect x='9' y='9' width='6' height='6' rx='1'/></svg> Áreas</a>
    <a class="nav-link" href="#sec-impact" style="--nav-clr:#E19C66"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M9 1 3 9h5l-1 6 7-9H9z'/></svg> Impacto</a>
    <a class="nav-link" href="#sec-metodo" style="--nav-clr:#A7D2E4;--nav-fg:#203888"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='2' y='1' width='12' height='14' rx='1'/><rect x='4' y='5' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='8' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='11' width='5' height='1.5' rx='0.5' fill='white'/></svg> Metodología</a>
    <a class="nav-link" data-prof href="#sec-docentes" style="--nav-clr:#203888"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><circle cx='8' cy='5' r='3'/><path d='M2 15c0-3.3 2.7-5.5 6-5.5s6 2.2 6 5.5z'/></svg> Docentes</a>
    <button class="theme-btn" id="themeBtn" onclick="toggleTheme()" title="Cambiar tema">
      <span class="theme-track"><span class="theme-thumb"></span></span>
      <span id="themeLbl">🌙 Oscuro</span>
    </button>
  </div>
  <div class="fbar">
    <div class="fg"><span class="fl">Años</span>
      <div class="chips" id="yrChips"></div>
      <button class="fbtn" onclick="setYearsMode('all')">Todos</button>
      <button class="fbtn" onclick="setYearsMode('2021-2025')">2021–2025</button>
    </div>
    <div class="fg pf" data-prof><span class="fl">Docentes</span>
      <button class="pf-btn" id="pfBtn" onclick="togglePanel(event)"><span id="pfLbl">Todos</span><span>▾</span></button>
      <div class="pf-panel" id="pfPanel" onclick="event.stopPropagation()">
        <select id="pfSch" onchange="pfSchool(this.value)"></select>
        <input type="text" id="pfQ" placeholder="Buscar por nombre…" oninput="drawProfList()">
        <div class="pf-acts">
          <button class="fbtn" onclick="pfSelect('vis')">Marcar visibles</button>
          <button class="fbtn" onclick="pfSelect('none')">Quitar todos</button>
        </div>
        <div class="pf-list" id="pfList"></div>
        <div class="pf-sub">Sin ninguno marcado se muestran todos (o los de la escuela elegida).</div>
      </div>
    </div>
    <div class="fg"><span class="fl">Clasificador</span>
      <select id="srcFilter" class="fsel" onchange="setSource(this.value)">
        <option value="scimago">Scimago JR 2025</option>
        <option value="scopus">CiteScore 2025</option>
      </select>
    </div>
    <button class="fbtn" onclick="resetFilters()">Restablecer</button>
    <span class="fsum" id="fSum"></span>
  </div>
</nav>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 1: PRODUCCIÓN GENERAL                                 -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-prod">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#518DDD">Producción científica</div>
    <h2 class="section-title">Producción General</h2>
    <p class="section-sub">
      Seguimiento de la producción científica con afiliación UTB registrada en Scopus,
      desagregada por tipo de documento (artículos, conferencias, revisiones y otros).
      El crecimiento sostenido en el volumen de publicaciones es un indicador clave de la
      madurez investigativa institucional y uno de los criterios centrales en procesos de
      acreditación y rankings académicos nacionales e internacionales.
    </p>
  </div>

  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#518DDD"></span>
        <span class="card-title">Documentos por año — apilado por tipo</span></span>
      <span class="card-hd-right">
        <span class="card-note">Serie completa</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:300px"><canvas id="c-timeline"></canvas></div>
  </div>

  <div class="card" data-prof>
    <div class="card-hd">
      <span><span class="card-dot" style="background:#518DDD"></span>
        <span class="card-title">Producción por escuela y año — mapa de calor</span></span>
      <span class="card-hd-right">
        <select id="schHeatMode" class="fsel" onchange="drawSchoolHeat()">
          <option value="n">Número de documentos</option>
          <option value="pct">% del total de la escuela</option>
        </select>
      </span>
    </div>
    <p class="small" style="margin:-8px 0 12px">Documentos con afiliación UTB según la escuela de los docentes de la lista que los firman. Un documento firmado por docentes de varias escuelas cuenta en cada una; "Sin docente de la lista" agrupa los documentos sin ningún docente de planta. Responde al filtro de docentes y al clasificador; muestra todos los años (los no seleccionados aparecen atenuados).</p>
    <div class="d-tw"><table id="schHeat" class="hm"></table></div>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 2: CALIDAD (SCIMAGO)                                  -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-calidad">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#203888">Calidad de revistas</div>
    <h2 class="section-title">Calidad de Publicaciones — <span id="src-lbl-quality">Scimago JR</span></h2>
    <p class="section-sub" id="src-desc-quality">
      El clasificador activo asigna cuartiles Q1–Q4 a las revistas según su impacto relativo
      dentro de cada área temática: Q1 agrupa el 25&nbsp;% de revistas con mayor impacto.
      <strong>Scimago JR 2025</strong> utiliza el SJR (Scimago Journal Rank), un índice
      de prestigio que pondera las citas recibidas según la influencia de la revista citante.
      <strong>CiteScore 2025</strong>, desarrollado por Scopus, mide el promedio de citas
      por documento en un ventana de cuatro años e incluye más tipos de documentos.
      Ambas métricas son ampliamente aceptadas en convocatorias de Minciencias,
      acreditación institucional y evaluación docente. Los cuartiles aplican a cualquier
      documento cuyo ISSN esté indexado en el clasificador seleccionado.
    </p>
  </div>

  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#203888"></span>
        <span class="card-title">Evolución de cuartiles por año — docs clasificados</span></span>
      <span class="card-hd-right">
        <span class="card-note">Serie completa</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:250px"><canvas id="c-q-trend"></canvas></div>
  </div>

  <div class="grid-2">
    <div class="card">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#518DDD"></span>
          <span class="card-title">Composición por tipo de documento</span></span>
        <span class="card-note" id="lbl-donut-type">ALL</span>
      </div>
      <div class="chart-wrap" style="height:230px"><canvas id="c-type-donut"></canvas></div>
    </div>
    <div class="card">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#203888"></span>
          <span class="card-title">Distribución de cuartiles</span></span>
        <span class="card-note" id="lbl-q-donut">ALL</span>
      </div>
      <div class="chart-wrap" style="height:230px"><canvas id="c-q-donut"></canvas></div>
    </div>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->



<!-- ══════════════════════════════════════════════════════════════ -->



<!-- ══════════════════════════════════════════════════════════════ -->



<!-- ══════════════════════════════════════════════════════════════ -->

<div class="sec-divider" aria-hidden="true"><div class="sec-divider-gems"><span></span><span></span><span></span></div></div>
<!-- SECCIÓN 6: ÁREAS SCIMAGO                                      -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-areas">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#F5D7A3;--sec-fg:#203888">Áreas temáticas</div>
    <h2 class="section-title">Áreas Temáticas — <span id="src-lbl-areas">Scimago JR</span></h2>
    <p class="section-sub" id="src-desc-areas">
      Distribución de los artículos por área temática según el clasificador activo.
      <strong>Scimago JR</strong> organiza las revistas en <strong>27 grandes áreas</strong>
      disciplinares; <strong>CiteScore</strong> utiliza la taxonomía ASJC de Scopus con
      <strong>~180 sub-áreas</strong> más granulares, por lo que la vista de áreas cambia
      significativamente al cambiar de fuente. Dado que una revista puede estar clasificada
      en varias áreas simultáneamente, un mismo artículo puede contabilizarse en más de un
      campo (doble conteo intencional, aclarado en metodología). Esta vista permite
      identificar las fortalezas disciplinares de la UTB y comparar el perfil temático
      institucional según cada clasificador.
    </p>
  </div>

  <!-- Stacked bar: articles per area × quartile -->
  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#203888"></span>
        <span class="card-title">Artículos por área — apilado por cuartil</span></span>
      <span class="card-hd-right">
        <span class="card-note" id="lbl-area-q">ALL</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:350px"><canvas id="c-area-q"></canvas></div>
  </div>

  <!-- % Q1 per area (traffic-light) -->
  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#518DDD"></span>
        <span class="card-title">% Artículos Q1 por área temática</span></span>
      <span class="card-hd-right">
        <span class="card-note" id="lbl-area-pct">ALL</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:350px"><canvas id="c-area-pct"></canvas></div>
  </div>

  
</section>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 7: TABLA PIVOT AUTORES                                -->
<!-- ══════════════════════════════════════════════════════════════ -->
<!-- ══════════════════════════════════════════════════════════════ -->

<div class="sec-divider" aria-hidden="true"><div class="sec-divider-gems"><span></span><span></span><span></span></div></div>
<!-- SECCIÓN 7: IMPACTO Y VISIBILIDAD                              -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-impact">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#E19C66;--sec-fg:#203888">Impacto y citas</div>
    <h2 class="section-title">Impacto y Visibilidad</h2>
    <p class="section-sub">
      Análisis de citas recibidas por los artículos UTB según Scopus. Las citas son acumuladas
      desde la publicación hasta la fecha del último export. Al filtrar por año se muestra el
      impacto de los artículos publicados en ese período. La clasificación de cuartil depende
      del clasificador activo (Scimago JR o CiteScore).
    </p>
  </div>

  <!-- KPIs de impacto -->
  <div id="impact-kpis" style="display:flex;gap:14px;flex-wrap:wrap;margin-bottom:18px;"></div>

  <!-- Top papers citados -->
  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#203888"></span>
        <span class="card-title">Top 15 artículos más citados</span></span>
      <span class="card-hd-right"><span class="card-note" id="lbl-top-papers">ALL</span></span>
    </div>
    <div class="chart-wrap" style="height:420px"><canvas id="c-top-papers"></canvas></div>
  </div>

  <!-- Top journals + donut en fila -->
  <div style="display:grid;grid-template-columns:2fr 1fr;gap:16px;margin-top:16px;">
    <div class="card" style="margin-top:0">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#518DDD"></span>
          <span class="card-title">Top 15 revistas — artículos UTB</span></span>
        <span class="card-hd-right"><span class="card-note" id="lbl-top-journals">ALL</span></span>
      </div>
      <div class="chart-wrap" style="height:380px"><canvas id="c-top-journals"></canvas></div>
    </div>
    <div class="card" style="margin-top:0">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#F5D7A3"></span>
          <span class="card-title">Citas por cuartil</span></span>
        <span class="card-hd-right"><span class="card-note" id="lbl-cits-q">ALL</span></span>
      </div>
      <div class="chart-wrap" style="height:380px"><canvas id="c-cits-q"></canvas></div>
    </div>
  </div>

  <!-- Impacto por área temática -->
  <div class="card">
    <div class="card-hd">
      <span><span class="card-dot" style="background:#E19C66"></span>
        <span class="card-title">Impacto por área temática</span></span>
      <span class="card-hd-right">
        <select id="areaImpMetric" class="fsel" onchange="drawAreaImpact()">
          <option value="cpd">Citas por documento</option>
          <option value="cites">Citas totales</option>
          <option value="cna">CNA</option>
          <option value="irc">IRC</option>
        </select>
        <span class="card-note" id="lbl-area-imp">ALL</span></span>
    </div>
    <p class="small" style="margin:-8px 0 14px">Áreas del clasificador activo; un documento cuenta en cada área de su revista. <b>CNA</b>: promedio de citas ÷ antigüedad (años desde la publicación, contando el año actual). <b>IRC</b>: promedio de citas ÷ mediana de citas de los documentos UTB del mismo año y tipo (1 = mediana institucional). Se muestran las 15 áreas con más documentos.</p>
    <div class="chart-wrap" style="height:520px"><canvas id="c-area-imp"></canvas></div>
    <div class="d-tw" style="margin-top:16px"><table id="areaImpTbl"></table></div>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->



<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN: DOCENTES                                              -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-docentes" data-prof>
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#203888">Docentes</div>
    <h2 class="section-title">Indicadores por docente</h2>
    <p class="section-sub">
      Docentes de la lista de planta con ID de Scopus. Responde a los filtros de años, docentes y clasificador de la barra superior.
      El H-index, el CNA y el IRC se calculan con <strong>todos los documentos</strong> del docente en Scopus dentro de los años elegidos,
      con la afiliación que se indique aquí abajo.
    </p>
  </div>

  <div class="d-aff"><span class="fl">Afiliación de los documentos</span>
    <div class="seg" id="affSeg">
      <button data-v="any" class="on" onclick="setAff('any')">Cualquiera</button>
      <button data-v="utb" onclick="setAff('utb')">Solo afiliación UTB</button>
    </div>
  </div>

  <div class="d-kpis" id="d-kpis"></div>
  <div class="d-kpis" id="d-qkpis"></div>

  <div class="card">
    <div class="card-hd"><span><span class="card-dot" style="background:#203888"></span><span class="card-title">Categorías por H-index</span></span></div>
    <p class="small" style="margin:-8px 0 12px">H-index con los documentos de los años y la afiliación seleccionados (citas acumuladas a la fecha del export).
       Clases: <b>C1</b> H 5–9 · <b>C2</b> H 10–12 · <b>C3</b> H ≥ 13. Para el periodo 2021–2025 use el atajo de la barra superior.</p>
    <div class="catcards" id="catCards"></div>
    <div style="display:flex;gap:10px;align-items:center;margin-bottom:8px;flex-wrap:wrap">
      <label class="small"><input type="checkbox" id="dShowAll" onchange="drawBon()"> Mostrar también docentes sin categoría</label>
      <button class="fbtn" onclick="dlCSV()">Descargar CSV</button>
      <span class="small" id="catInfo"></span>
    </div>
    <div class="d-tw"><table id="bonTbl"></table></div>
  </div>

  <div class="card"><div class="card-hd"><span class="card-title">Documentos por tipo</span></div><div class="chart-wrap" style="height:520px"><canvas id="dc-type"></canvas></div></div>
  <div class="card"><div class="card-hd"><span class="card-title">Documentos por cuartil</span></div><div class="chart-wrap" style="height:520px"><canvas id="dc-q"></canvas></div></div>

  <div class="grid-2">
    <div class="card"><div class="card-hd"><span class="card-title">H-index</span></div><div class="chart-wrap" style="height:560px"><canvas id="dc-h"></canvas></div></div>
    <div class="card"><div class="card-hd"><span class="card-title">Colaboración entre docentes (documentos en común)</span></div><div class="chart-wrap" style="height:560px"><canvas id="dc-pairs"></canvas></div></div>
    <div class="card"><div class="card-hd"><span class="card-title">CNA — citas normalizadas por antigüedad</span></div><div class="chart-wrap" style="height:560px"><canvas id="dc-cna"></canvas></div></div>
    <div class="card"><div class="card-hd"><span class="card-title">IRC — impacto relativo al corpus</span></div><div class="chart-wrap" style="height:560px"><canvas id="dc-irc"></canvas></div></div>
  </div>

  <div class="card">
    <div class="card-hd"><span><span class="card-dot" style="background:#518DDD"></span><span class="card-title">Tabla pivot — documentos por docente, año y cuartil</span></span></div>
    <p class="small" style="margin:-8px 0 12px">SC = artículo sin cuartil en el clasificador activo. Arts = artículos; Docs = todos los documentos.</p>
    <div class="d-tw"><table class="pv" id="pvTbl"></table></div>
  </div>

  <div class="note note-b">
    <strong>Cómo leer estos indicadores:</strong>
    <ul>
      <li><strong>Lista de docentes:</strong> solo aparecen docentes de la lista de planta con ID de Scopus. Quien no esté en la lista, o no tenga ID, no aparece aquí aunque tenga producción UTB (sí cuenta en las secciones institucionales).</li>
      <li><strong>Afiliación:</strong> “Cualquiera” cuenta todos los documentos del docente, aunque los haya firmado bajo otra institución; “Solo afiliación UTB” cuenta los documentos cuya afiliación menciona a la UTB. Los dos escenarios sirven para cotejar con los cálculos de Investigaciones. Esta opción afecta solo a esta sección.</li>
      <li><strong>H-index:</strong> mayor h tal que el docente tiene h documentos con al menos h citas, con todos los tipos de documento, con o sin cuartil.</li>
      <li><strong>CNA:</strong> promedio de citas ÷ (año actual − año de publicación + 1). <strong>IRC:</strong> promedio de citas ÷ mediana de citas de los documentos del mismo año y tipo en el corpus de la planta. No equivalen al FWCI de Scopus.</li>
      <li><strong>% Q1, Q2, Q3, Q4:</strong> sobre los documentos únicos de los docentes que tienen cuartil en el clasificador activo. “Sin cuartil” es el porcentaje respecto al total de documentos.</li>
      <li><strong>Citas:</strong> acumuladas a la fecha del export; si Investigaciones calcula en otra fecha puede haber diferencias de una o dos citas.</li>
    </ul>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 8: METODOLOGÍA                                        -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-metodo">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#A7D2E4;color:#203888!important">Metodología</div>
    <h2 class="section-title">Metodología y Notas</h2>
  </div>

  <div class="note note-b">
    <strong>Fuentes de datos:</strong>
    <ul>
      <li><strong>Scopus (exports CSV).</strong> Se unen cuatro exports: uno por <strong>afiliación UTB</strong> y tres por <strong>ID de autor</strong> (AU-ID) de los docentes de la lista de planta. Los exports por AU-ID recuperan documentos cuya afiliación UTB quedó mal escrita o registrada bajo otra variante del nombre, y alimentan los indicadores individuales. Periodo: desde __START_YEAR__. <strong>Datos actualizados al __ACTU__</strong>: las cifras corresponden a lo presente en los archivos descargados en esa fecha; no se actualizan en tiempo real. Las citas son las acumuladas a esa fecha.</li>
      <li><strong>Scimago JR 2025</strong> — <em>Scimago Journal Rank</em>: cruce por ISSN normalizado que asigna cuartil SJR (Q1–Q4) y área temática (27 grandes áreas) a cada documento cuyo ISSN figure en el ranking. El SJR es un índice de prestigio que pondera las citas según la influencia de la revista citante.</li>
      <li><strong>CiteScore 2025</strong> (Elsevier/Scopus): cruce por ISSN que asigna cuartil CiteScore (Q1–Q4) y sub-área ASJC (~180 categorías, más granulares que Scimago). CiteScore mide el promedio de citas por documento en una ventana de cuatro años. Ambos clasificadores se alternan con el selector <em>Clasificador</em> de la barra de filtros.</li>
      <li><strong>Lista de planta</strong> (docentes con ID de Scopus): se usa únicamente para la sección <em>Docentes</em> y para el filtro de docentes. Quien no figure en la lista, o no tenga ID de Scopus, no aparece allí aunque su producción sí cuente en las secciones institucionales.</li>
    </ul>
  </div>

  <div class="note note-y">
    <strong>Notas metodológicas:</strong>
    <ul>
      <li><strong>Producción UTB:</strong> un documento cuenta si Scopus lo devolvió por afiliación UTB o si alguna de sus afiliaciones menciona a la UTB (se toleran errores de escritura como "Tenologica de Bolivar" o "Bolvar"; se excluyen "Universidad Simón Bolívar" y "Colegio Mayor de Bolívar"). Incluye documentos de estudiantes, colaboradores, personal administrativo o exprofesores que declaren la UTB: es la definición que usan Scopus y SciVal.</li>
      <li><strong>Unidad de conteo:</strong> documentos únicos por <code>EID</code>. "Autores UTB" cuenta identificadores de autor distintos cuya afiliación en el documento menciona a la UTB.</li>
      <li><strong>Filtros:</strong> los años y los docentes elegidos en la barra superior recalculan todas las secciones, y el contador muestra cuántos documentos quedan. Con docentes (o una escuela) seleccionados, las secciones institucionales muestran los documentos con afiliación UTB firmados por esos docentes. Las series por año (documentos por año, evolución de cuartiles) siguen mostrando todos los años. Sin docentes seleccionados se muestra toda la producción UTB.</li>
      <li><strong>Validación:</strong> el conteo anual de la producción UTB coincide con el que reporta Elsevier (SciVal), con diferencias de pocos documentos por año; en el último año la diferencia depende de la fecha de corte de cada fuente.</li>
      <li><strong>Cuartiles:</strong> aplican a cualquier tipo de documento cuyo ISSN figure en el clasificador activo (artículos, conferencias en series indexadas, etc.). Los documentos sin coincidencia de ISSN aparecen como "No Q" / SC (sin cuartil). <strong>% Q1 y % Q1+Q2</strong> se calculan sobre los documentos con cuartil asignado en la fuente activa (se excluyen los "No Q").</li>
      <li><strong>Áreas múltiples:</strong> si una revista pertenece a varias áreas del clasificador activo, el documento se contabiliza en cada una (doble conteo intencional). Scimago JR maneja 27 áreas amplias; CiteScore usa ~180 sub-áreas ASJC, por lo que los gráficos de áreas varían notablemente entre clasificadores.</li>
      <li><strong>Impacto:</strong> las citas son las acumuladas desde la publicación hasta la fecha del export. <strong>CNA</strong> (citas normalizadas por antigüedad) es el promedio de citas ÷ (año actual − año de publicación + 1). <strong>IRC</strong> (impacto relativo al corpus) es el promedio de citas ÷ la mediana de citas de los documentos del mismo año y tipo; vale 1 cuando se está en la mediana. En <em>Impacto por área</em> la mediana es la de la producción UTB; en la sección <em>Docentes</em>, la del corpus de los docentes de la lista. Ninguno equivale al FWCI de Scopus.</li>
      <li><strong>Docentes:</strong> el <strong>H-index</strong> es el mayor h tal que el docente tiene h documentos con al menos h citas, con todos los tipos de documento (con o sin cuartil), dentro de los años elegidos. La afiliación "Cualquiera" cuenta todos sus documentos aunque los haya firmado bajo otra institución; "Solo afiliación UTB" cuenta los que declaran la UTB (afecta solo a esa sección; sirve para cotejar con los cálculos de Investigaciones). Categorías: <strong>C1</strong> H 5–9, <strong>C2</strong> H 10–12, <strong>C3</strong> H ≥ 13. Con el atajo 2021–2025 se obtiene el periodo de referencia. Las diferencias de una o dos citas con otros reportes pueden deberse a la fecha de corte.</li>
    </ul>
  </div>

  <div class="note note-s">
    <strong>Alcance e interpretación:</strong>
    Este tablero es un ejercicio técnico de análisis bibliométrico basado en un export puntual de Scopus.
    Los resultados son <em>referenciales</em> y pueden diferir de cifras institucionales oficiales.
    No constituye un reporte oficial ni representa una posición institucional de la UTB.
  </div>

  <a class="card" href="tables.xlsx" style="display:flex;align-items:center;gap:18px;
    text-decoration:none;color:inherit;border-left:4px solid #203888">
    <svg width='36' height='36' viewBox='0 0 16 16' fill='currentColor' style='opacity:.25;flex-shrink:0' aria-hidden='true'><rect x='1' y='8' width='3' height='7' rx='0.5'/><rect x='6.5' y='4' width='3' height='11' rx='0.5'/><rect x='12' y='1' width='3' height='14' rx='0.5'/></svg>
    <div>
      <div style="font-weight:700;color:#0F172A;margin-bottom:3px">Tablas de datos (Excel)</div>
      <div style="font-size:13px;color:#64748B">
        Archivo <code>tables.xlsx</code> con el listado de documentos UTB y resúmenes por año (con los clasificadores Scimago y CiteScore), para auditoría y reportes.
      </div>
    </div>
  </a>


  <div class="credits">
    <strong>Créditos</strong> &mdash;
    Desarrollado por <strong>D. Sierra-Porta</strong> &copy; 2026 &middot;
    Universidad Tecnológica de Bolívar &middot;
    <em>Datos: Scopus + Scimago JR 2025 + CiteScore 2025 &middot; Actualizado: __ACTU__</em>
  </div>
</section>

<footer>
  <strong>© 2026 D. Sierra-Porta — UTB</strong> &nbsp;·&nbsp;
  Período: desde __START_YEAR__ &nbsp;·&nbsp;
  Fuente: Scopus + <span id="footer-src">Scimago JR 2025</span> &nbsp;·&nbsp;
  Conteos sobre documentos únicos (EID)
</footer>

<script>
// ── DATA ────────────────────────────────────────────────────────
const D = __DATA_JSON__;

// ── PALETTE ─────────────────────────────────────────────────────
const C = {
  Article:'#518DDD', Conference:'#E19C66', Review:'#203888', Other:'#A7D2E4',
  Q1:'#203888', Q2:'#518DDD', Q3:'#F5D7A3', Q4:'#E19C66', 'No Q':'#A7D2E4',
};
const TYPE_LABELS = ['Article','Conference','Review','Other'];
const Q_LABELS    = ['Q1','Q2','Q3','Q4','No Q'];
const FONT = "'Segoe UI','Inter',Arial,sans-serif";

// Chart.js defaults
// Register datalabels plugin globally but keep it off by default
// (enabled explicitly only in CNA / IRC charts)
if(typeof ChartDataLabels !== 'undefined'){
  Chart.register(ChartDataLabels);
  Chart.defaults.set('plugins.datalabels', { display: false });
}
Chart.defaults.font.family = FONT;
// Barras: un solo criterio en toda la página. Esquinas redondeadas (RB px); en las apiladas se
// redondean solo los extremos del conjunto, no cada segmento.
const RB = 4;
function _stackRadius(ctx){
  const ds=ctx.chart.data.datasets, i=ctx.dataIndex, k=ctx.datasetIndex;
  const vis=[]; ds.forEach((d,j)=>{ if(ctx.chart.isDatasetVisible(j) && (d.data[i]||0)>0) vis.push(j); });
  if(!vis.includes(k)) return 0;
  const first=vis[0]===k, last=vis[vis.length-1]===k;
  return {topLeft:first?RB:0, bottomLeft:first?RB:0, topRight:last?RB:0, bottomRight:last?RB:0};
}
// En modo oscuro el azul marino se aclara para que se distinga sobre el fondo oscuro
const _DARKMAP = {'#203888':'#8FA8F0'};
function _mapC(c,dark){ return Array.isArray(c) ? c.map(x=>_mapC(x,dark)) : (dark && typeof c==='string' && _DARKMAP[c.toLowerCase()]) || c; }
Chart.register({id:'utbStyle',
  beforeUpdate(chart){
    const dark = document.documentElement.getAttribute('data-theme')==='dark';
    const stacked = chart.options.scales && ((chart.options.scales.x&&chart.options.scales.x.stacked)||(chart.options.scales.y&&chart.options.scales.y.stacked));
    chart.data.datasets.forEach(ds=>{
      if(ds._bg===undefined) ds._bg = ds.backgroundColor;
      ds.backgroundColor = _mapC(ds._bg, dark);
      if(chart.config.type==='bar'){ ds.borderRadius = stacked ? _stackRadius : RB; ds.borderSkipped = false; }
    });
  }});
Chart.defaults.color = '#64748B';
Chart.defaults.plugins.legend.labels.boxWidth = 11;
Chart.defaults.plugins.legend.labels.padding  = 14;

// ── STATE ────────────────────────────────────────────────────────
let year   = 'Todos los años';   // etiqueta del periodo activo (se usa en títulos y claves)
let source = 'scimago';
const ALLY = D.meta.years;
const HAS_PROF = !!D.prof;
const FS = {years:new Set(ALLY), profs:new Set(), school:'ALL'};   // filtros globales
const DS = {aff:'any'};                                             // afiliación (solo sección docentes)
const QK = ()=> source==='scimago' ? 'q' : 'qc';
const AK = ()=> source==='scimago' ? 'a' : 'ac';
const ANAMES = ()=> source==='scimago' ? D.areas_sci : D.areas_cs;
const CUR = D.meta.cur_year;
const r1 = x => Math.round(x*10)/10;

// Documentos (uno por EID) con la lista de docentes de la planta que los firman
const PAP  = Object.entries(D.papers).map(([id,p])=>Object.assign({id,p:[]},p));
const BYID = Object.fromEntries(PAP.map(p=>[p.id,p]));
if(HAS_PROF) Object.entries(D.prof.prof_papers).forEach(([aid,l])=>l.forEach(e=>{ if(BYID[e]) BYID[e].p.push(aid); }));
function _median(a){ a=[...a].sort((x,y)=>x-y); const n=a.length; return n ? (n%2 ? a[(n-1)/2] : (a[n/2-1]+a[n/2])/2) : 0; }
function _medians(list){
  const g={}; list.forEach(p=>{ const k=p.y+'|'+p.ty; (g[k]=g[k]||[]).push(p.c); });
  return Object.fromEntries(Object.entries(g).map(([k,v])=>[k,_median(v)]));
}
const ROSTER = PAP.filter(p=>p.p.length);
// Medianas de citas por (año|tipo): corpus institucional y corpus de docentes (para el IRC)
const MED = { inst:_medians(PAP.filter(p=>p.u===1)), all:_medians(ROSTER), utb:_medians(ROSTER.filter(p=>p.u===1)) };

function selYears(){ return FS.years.size ? FS.years : new Set(ALLY); }
function yearLabel(){
  const ys=[...selYears()].map(Number).sort((a,b)=>a-b);
  if(ys.length===ALLY.length) return 'Todos los años';
  const out=[]; let a=ys[0], b=a;
  for(let k=1;k<=ys.length;k++){
    if(ys[k]===b+1){ b=ys[k]; continue; }
    out.push(a===b ? String(a) : (b===a+1 ? a+', '+b : a+'–'+b)); a=ys[k]; b=a;
  }
  return out.join(', ');
}
// Conjunto efectivo de docentes del filtro (null = sin filtro de docentes)
function docSet(){
  if(!HAS_PROF) return null;
  if(FS.profs.size) return FS.profs;
  if(FS.school!=='ALL') return new Set(D.prof.professors.filter(f=>f.school===FS.school).map(f=>f.id));
  return null;
}
// Documentos con afiliación UTB que cumplen los filtros (ignoreYear: para las series por año)
function basePapers(ignoreYear){
  const fs=docSet(), ys=selYears();
  return PAP.filter(p=>p.u===1 && (ignoreYear || ys.has(String(p.y))) && (!fs || p.p.some(a=>fs.has(a))));
}

// ── AGREGADOS (se calculan en el navegador con los filtros activos) ──
function computeSlice(ps){
  const qk=QK(), ak=AK(), AN=ANAMES();
  const Q=p=>p[qk], n=ps.length;
  const idx=ps.filter(p=>Q(p)!=='No Q');
  const q1=idx.filter(p=>Q(p)==='Q1').length, q1q2=idx.filter(p=>Q(p)==='Q1'||Q(p)==='Q2').length, hasQ=idx.length;
  const sj=idx.filter(p=>p.sjr>0);
  const au=new Set(); ps.forEach(p=>p.ai.forEach(k=>au.add(k)));
  const kp={n_docs:n, n_articles:ps.filter(p=>p.ty==='Article').length, n_authors:au.size,
    q1, q1q2, has_q:hasQ, pct_q1:hasQ?r1(q1/hasQ*100):0, pct_q1q2:hasQ?r1(q1q2/hasQ*100):0,
    avg_sjr: sj.length ? Math.round(sj.reduce((a,p)=>a+p.sjr,0)/sj.length*1000)/1000 : 0};
  const doc_types={}; TYPE_LABELS.forEach(t=>doc_types[t]=ps.filter(p=>p.ty===t).length);
  const quartiles={}; Q_LABELS.forEach(q=>quartiles[q]=ps.filter(p=>Q(p)===q).length);

  // Áreas: un documento cuenta en cada área de su revista
  const am={};
  ps.forEach(p=>{
    const as = p[ak].length ? p[ak].map(i=>AN[i]) : ['Sin clasificar'];
    as.forEach(nm=>{ (am[nm]=am[nm]||[]).push(p); });
  });
  const areas=Object.entries(am).map(([name,l])=>({name,a:l.filter(p=>p.ty==='Article')}))
    .filter(x=>x.a.length)
    .sort((x,y)=>y.a.length-x.a.length || x.name.localeCompare(y.name))
    .slice(0,D.meta.top_areas)
    .map(({name,a})=>{
      const row={name,total:a.length}; Q_LABELS.forEach(q=>row[q]=a.filter(p=>Q(p)===q).length);
      const h=row.Q1+row.Q2+row.Q3+row.Q4; row.pct_q1=h?r1(row.Q1/h*100):0; return row;
    });
  const QP={Q1:0,Q2:1,Q3:2,Q4:3,'No Q':4}, areaPapers={};
  Object.entries(am).forEach(([name,l])=>{
    areaPapers[name]={[year]:[...l].sort((x,y)=>(QP[Q(x)]-QP[Q(y)])||(y.y-x.y)).slice(0,20)
      .map(p=>({t:p.t.length>120?p.t.slice(0,117)+'…':p.t, j:p.s, y:p.y, q:Q(p), d:p.d}))};
  });

  // Impacto
  const byC=[...ps].sort((x,y)=>y.c-x.c);
  const tp=byC.map(p=>({title:p.t.slice(0,140), source:p.s.slice(0,70), year:p.y, quartile:Q(p), sjr:p.sjr,
                        cited_by:p.c, authors_utb:p.an, doi:p.d}));
  let top_papers=tp.slice(0,15).filter(r=>r.cited_by>0); if(!top_papers.length) top_papers=tp.slice(0,15);
  const jm={};
  ps.forEach(p=>{
    const s=p.s||'Sin fuente';
    const o=jm[s]=jm[s]||{name:s.slice(0,65),total:0,cited_by:0,Q1:0,Q2:0,Q3:0,Q4:0,'No Q':0};
    o.total++; o.cited_by+=p.c; o[Q(p)]++;
  });
  const top_journals=Object.values(jm).sort((a,b)=>b.total-a.total||a.name.localeCompare(b.name)).slice(0,15);
  const cbq={Q1:0,Q2:0,Q3:0,Q4:0,'No Q':0}; ps.forEach(p=>{ cbq[Q(p)]+=p.c; });
  cbq.total=Object.values(cbq).reduce((a,b)=>a+b,0);
  const tot=ps.reduce((a,p)=>a+p.c,0);
  const impact_kpis={total_citations:tot, avg_citations:n?r1(tot/n):0,
    top_paper_title: byC.length?byC[0].t.slice(0,90):'', top_paper_cited: byC.length?byC[0].c:0, n_papers:n};
  return {kpis:kp, doc_types, quartiles, areas, areaPapers, top_papers, top_journals,
          citations_by_q:cbq, impact_kpis, am};
}
let _SL=null;
function SL(){ return _SL || (_SL=computeSlice(basePapers(false))); }
function SBY(){ return {[year]:SL()}; }
function SPR(){ return SL().areaPapers; }
function TL(){
  const ps=basePapers(true);
  return ALLY.map(y=>{ const sub=ps.filter(p=>String(p.y)===y); const row={year:y,total:sub.length};
    TYPE_LABELS.forEach(t=>row[t]=sub.filter(p=>p.ty===t).length); return row; });
}
function SQT(){
  const ps=basePapers(true), qk=QK();
  return ALLY.map(y=>{ const sub=ps.filter(p=>String(p.y)===y); const row={year:y,total:sub.filter(p=>p[qk]!=='No Q').length};
    Q_LABELS.forEach(q=>row[q]=sub.filter(p=>p[qk]===q).length); return row; });
}
function clearChart(id){ if(charts[id]){ charts[id].destroy(); delete charts[id]; } }

function setSource(s){
  source = s;
  const isSci = s === 'scimago';
  const srcShort = isSci ? 'Scimago JR' : 'CiteScore';
  const srcFull  = isSci ? 'Scimago JR 2025' : 'CiteScore 2025';
  // Nav label
  const navLbl = document.getElementById('nav-calidad');
  if(navLbl) navLbl.textContent = 'Calidad (' + srcShort + ')';
  // Footer
  const srcLine = document.getElementById('footer-src');
  if(srcLine) srcLine.textContent = srcFull;
  // Section titles (dynamic spans)
  const lblQuality = document.getElementById('src-lbl-quality');
  if(lblQuality) lblQuality.textContent = srcShort;
  const lblAreas = document.getElementById('src-lbl-areas');
  if(lblAreas) lblAreas.textContent = srcShort;
  applyFilters();
}
const charts = {};

// ── UTILITIES ────────────────────────────────────────────────────
// ── RICH TOOLTIP SYSTEM ─────────────────────────────────────────
const _ttEls = {};
function _getTtEl(canvasId){
  if(!_ttEls[canvasId]){
    const el = document.createElement('div');
    el.className = 'ch-tt';
    document.body.appendChild(el);
    _ttEls[canvasId] = el;
  }
  return _ttEls[canvasId];
}
const _QB = {
  Q1:'<span class="tt-q Q1">Q1</span>',
  Q2:'<span class="tt-q Q2">Q2</span>',
  Q3:'<span class="tt-q Q3">Q3</span>',
  Q4:'<span class="tt-q Q4">Q4</span>',
};
function qBadge(q){ return _QB[q]||'<span class="tt-q NoQ">SC</span>'; }

function _buildTtHTML(header, papers){
  // Sort by year descending (most recent first), then slice to 10
  const sorted = [...papers].sort((a,b)=>(b.y||0)-(a.y||0));
  const shown  = sorted.slice(0,10);
  const total  = papers.length;
  const extra  = total>10
    ? `<div class="tt-more">Mostrando 10 más recientes de ${total} documentos</div>` : '';
  const rows = shown.map(p=>{
    const title = p.t||'(sin título)';
    const titleHtml = p.d
      ? `<a href="https://doi.org/${p.d}" target="_blank" rel="noopener"
            style="color:inherit;text-decoration:underline;text-decoration-color:rgba(0,0,0,.25);text-underline-offset:2px"
            onclick="event.stopPropagation()">${title}</a>`
      : title;
    const doiHtml = p.d
      ? `<span style="font-size:9px;color:#94A3B8;margin-left:4px">
           <a href="https://doi.org/${p.d}" target="_blank" rel="noopener"
              style="color:#64748B;text-decoration:none" onclick="event.stopPropagation()">
             doi:${p.d}
           </a>
         </span>`
      : '';
    return `
    <div class="tt-row">
      ${qBadge(p.q)}
      <div style="min-width:0">
        <div class="tt-title">${titleHtml}</div>
        <div class="tt-jrnl">${p.j||''} · ${p.y}${doiHtml}</div>
      </div>
    </div>`;
  }).join('');
  return `<div class="tt-hdr">${header}</div>${rows}${extra}`;
}

/**
 * makeExternalTooltip(getPapers)
 * getPapers(dp, chart) → {label, papers, total}
 *   label  : string shown in header
 *   papers : array of {t,j,y,q,d}
 *   total  : overall count for the subject
 *
 * The tooltip stays visible when the cursor moves into it (clickable links).
 * A hide-delay of 220 ms lets the cursor travel from the bar to the tooltip
 * without the tooltip disappearing mid-way.
 */
const _ttHideTimers = {};
function makeExternalTooltip(getPapers){
  return function(context){
    const {chart, tooltip} = context;
    const el = _getTtEl(chart.canvas.id);
    const cid = chart.canvas.id;

    if(tooltip.opacity===0){
      // Delay hiding so the cursor can reach the tooltip
      if(!_ttHideTimers[cid]){
        _ttHideTimers[cid] = setTimeout(()=>{
          if(!el.matches(':hover')) el.classList.remove('tt-vis');
          _ttHideTimers[cid] = null;
        }, 220);
      }
      return;
    }
    // Cancel any pending hide
    if(_ttHideTimers[cid]){ clearTimeout(_ttHideTimers[cid]); _ttHideTimers[cid]=null; }

    const dp = tooltip.dataPoints && tooltip.dataPoints[0];
    if(!dp){ el.classList.remove('tt-vis'); return; }
    const {label, papers, total} = getPapers(dp, chart);
    if(!papers || !papers.length){ el.classList.remove('tt-vis'); return; }
    const shown = Math.min(10, papers.length);
    const hdr = `Últimos ${shown} de ${total} doc${total!==1?'s':''} · <em>${label}</em>`;
    el.innerHTML = _buildTtHTML(hdr, papers);
    // Hide when cursor leaves the tooltip itself
    el.onmouseleave = ()=>{ el.classList.remove('tt-vis'); };
    el.classList.add('tt-vis');
    // Position: fixed coords relative to viewport
    const rect = chart.canvas.getBoundingClientRect();
    const cx   = rect.left + tooltip.caretX + 16;
    const cy   = rect.top  + tooltip.caretY - 24;
    const ttW  = 680;
    el.style.top  = Math.max(4, cy) + 'px';
    el.style.left = (cx + ttW > window.innerWidth - 8
                     ? rect.left + tooltip.caretX - ttW - 16
                     : cx) + 'px';
  };
}

function mkChart(id, cfg){
  const ctx = document.getElementById(id);
  if(!ctx) return;
  if(charts[id]) charts[id].destroy();
  charts[id] = new Chart(ctx, cfg);
}
function hBar(labels, datasets, opts={}){
  return {type:'bar',
    data:{labels, datasets},
    options:{
      indexAxis:'y', responsive:true, maintainAspectRatio:false,
      animation:{duration:420, easing:'easeOutQuart'},
      plugins:{
        legend:{position:'top', display:opts.legend!==false},
        tooltip:{callbacks:{label: ctx => ` ${ctx.dataset.label||''}: ${ctx.parsed.x}`}}
      },
      scales:{
        x:{stacked:!!opts.stacked, grid:{color:'rgba(0,0,0,0.05)'},
           ticks:{font:{size:11}}},
        y:{stacked:!!opts.stacked, grid:{display:false},
           ticks:{font:{size:11}, maxRotation:0}}
      },
      ...opts.extra
    }
  };
}
function doughnut(labels, data, colors, opts={}){
  const total = data.reduce((a,b)=>a+b,0);
  return {type:'doughnut',
    data:{labels, datasets:[{data, backgroundColor:colors,
      borderWidth:2, borderColor:'#fff', hoverBorderColor:'#fff'}]},
    options:{
      responsive:true, maintainAspectRatio:false, cutout:'68%',
      animation:{duration:420},
      plugins:{
        legend:{position:'right', labels:{font:{size:11}, padding:10}},
        tooltip:{callbacks:{label: ctx => {
          const pct = total>0?(ctx.parsed/total*100).toFixed(1):'0';
          return ` ${ctx.label}: ${ctx.parsed} (${pct}%)`;
        }}}
      },
      ...opts
    }
  };
}
function label(id, text){ const el=document.getElementById(id); if(el) el.textContent=text; }

// ── DARK / LIGHT THEME ───────────────────────────────────────────
let darkMode = localStorage.getItem('utb-theme') === 'dark';
function applyTheme(dark){
  document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
  const lbl = document.getElementById('themeLbl');
  if(lbl) lbl.textContent = dark ? '☀️ Claro' : '🌙 Oscuro';
  // Update Chart.js color defaults
  const col  = dark ? '#94A3B8' : '#64748B';
  const grid = dark ? 'rgba(255,255,255,0.05)' : 'rgba(0,0,0,0.05)';
  Chart.defaults.color = col;
  // Re-apply to existing charts
  Object.values(charts).forEach(ch=>{
    if(ch.config && ch.config.type === 'bar'){
      ['x','y'].forEach(ax=>{
        if(ch.options.scales[ax]){
          if(ch.options.scales[ax].grid) ch.options.scales[ax].grid.color = grid;
          if(ch.options.scales[ax].ticks) ch.options.scales[ax].ticks.color = col;
        }
      });
    }
    if(ch.options.plugins && ch.options.plugins.legend && ch.options.plugins.legend.labels)
      ch.options.plugins.legend.labels.color = col;
    ch.update('none');
  });
}
function toggleTheme(){
  darkMode = !darkMode;
  localStorage.setItem('utb-theme', darkMode ? 'dark' : 'light');
  applyTheme(darkMode);
}


// ── COUNT-UP ANIMATION ───────────────────────────────────────────
function countUp(el, target, suffix='', decimals=0){
  if(!el) return;
  const start = 0, duration = 800;
  const t0 = performance.now();
  function step(now){
    const p = Math.min((now - t0) / duration, 1);
    const ease = 1 - Math.pow(1 - p, 3);
    const val  = ease * target;
    el.textContent = (decimals ? val.toFixed(decimals) : Math.round(val)) + suffix;
    if(p < 1) requestAnimationFrame(step);
  }
  requestAnimationFrame(step);
}

// ── KPI UPDATE ───────────────────────────────────────────────────
function updateKPIs(){
  const k = SBY()[year].kpis;
  countUp(document.getElementById('k-docs'),  k.n_docs);
  countUp(document.getElementById('k-arts'),  k.n_articles);
  countUp(document.getElementById('k-q1'),    parseFloat(k.pct_q1),  '%', 1);
  countUp(document.getElementById('k-q1q2'),  parseFloat(k.pct_q1q2),'%', 1);
  countUp(document.getElementById('k-auth'),  k.n_authors);
}

// ── CHART 1: TIMELINE (fixed, all years) ────────────────────────
function drawTimeline(){
  const tl = TL();
  const labels   = tl.map(r=>r.year);
  const datasets = TYPE_LABELS.map(t=>({
    label:t, data:tl.map(r=>r[t]||0),
    backgroundColor:C[t], borderRadius:0, borderSkipped:false,
  }));
  mkChart('c-timeline', hBar(labels, datasets, {stacked:true}));
}

// ── CHART 2: TYPE DONUT ─────────────────────────────────────────
function drawTypeDonut(){
  const dt   = SBY()[year].doc_types;
  const vals = TYPE_LABELS.map(t=>dt[t]||0);
  label('lbl-donut-type', year);
  mkChart('c-type-donut', doughnut(TYPE_LABELS, vals, TYPE_LABELS.map(t=>C[t])));
}

// ── CHART 4: QUARTILE TREND (fixed, all years) ──────────────────
function drawQTrend(){
  const qt = SQT();
  const labels   = qt.map(r=>r.year);
  const datasets = Q_LABELS.map(q=>({
    label:q, data:qt.map(r=>r[q]||0),
    backgroundColor:C[q], borderRadius:0, borderSkipped:false,
  }));
  mkChart('c-q-trend', hBar(labels, datasets, {stacked:true}));
}

// ── CHART 5: QUARTILE DONUT ─────────────────────────────────────
function drawQDonut(){
  const q    = SBY()[year].quartiles;
  const vals = Q_LABELS.map(l=>q[l]||0);
  label('lbl-q-donut', year);
  mkChart('c-q-donut', doughnut(Q_LABELS, vals, Q_LABELS.map(l=>C[l])));
}

// ── CHART 12: AREAS × QUARTILE ──────────────────────────────────
function drawAreaQ(){
  const areas = SBY()[year].areas;
  if(!areas || !areas.length){ label('lbl-area-q', year+' (sin datos)'); clearChart('c-area-q'); return; }
  const labels   = areas.map(a=>a.name).reverse();
  label('lbl-area-q', year);
  const datasets = Q_LABELS.map(q=>({
    label:q, data:areas.map(a=>a[q]||0).reverse(),
    backgroundColor:C[q], borderRadius:0, borderSkipped:false,
  }));
  const cfg = hBar(labels, datasets, {stacked:true});
  cfg.options.plugins.tooltip = {
    enabled:false,
    external: makeExternalTooltip((dp)=>{
      const aName = dp.label;
      const slot  = SPR()[aName]||{};
      const papers = slot[year]||[];
      return {label:aName, papers, total:papers.length};
    })
  };
  mkChart('c-area-q', cfg);
}

// ── CHART 13: % Q1 POR ÁREA ─────────────────────────────────────
function drawAreaPct(){
  const areas = SBY()[year].areas;
  if(!areas || !areas.length){ label('lbl-area-pct', year+' (sin datos)'); clearChart('c-area-pct'); return; }
  const sorted = [...areas].sort((a,b)=>(b.pct_q1||0)-(a.pct_q1||0));
  const labels = sorted.map(a=>a.name).reverse();
  const vals   = sorted.map(a=>a.pct_q1||0).reverse();
  label('lbl-area-pct', year);
  mkChart('c-area-pct',{type:'bar',
    data:{labels, datasets:[{
      label:'% Q1', data:vals,
      backgroundColor: vals.map(v=>
        v>=60?'#203888':v>=40?'#518DDD':v>=20?'#F5D7A3':'#E19C66'),
      borderRadius:4, borderSkipped:false,
    }]},
    options:{
      indexAxis:'y', responsive:true, maintainAspectRatio:false,
      animation:{duration:420},
      plugins:{
        legend:{display:false},
        tooltip:{
          enabled:false,
          external: makeExternalTooltip((dp)=>{
            const aName = dp.label;
            const slot  = SPR()[aName]||{};
            const all   = slot[year]||[];
            // For pct chart show only Q1 papers
            const papers = all.filter(p=>p.q==='Q1');
            return {label:aName, papers, total:all.length};
          })
        }
      },
      scales:{
        x:{max:100, grid:{color:'rgba(0,0,0,0.05)'},
           ticks:{callback:v=>v+'%', font:{size:11}}},
        y:{grid:{display:false}, ticks:{font:{size:11}}}
      }
    }
  });
}

// ── IMPACTO Y VISIBILIDAD ────────────────────────────────────────
function renderImpactKpis(){
  const ik = SBY()[year].impact_kpis || {};
  const wrap = document.getElementById('impact-kpis');
  if(!wrap) return;
  const fmt = n => n >= 1000 ? (n/1000).toFixed(1)+'k' : String(n);
  const title = (ik.top_paper_title||'—').slice(0,72) + (ik.top_paper_title && ik.top_paper_title.length>72?'…':'');
  const _fg = clr => (clr==='#E19C66'||clr==='#F5D7A3'||clr==='#A7D2E4') ? '#203888' : '#fff';
  const IK_CARD_S = (clr,hdr,val,sub) =>
    `<div class="ik-card" style="flex:1;min-width:150px;border-radius:12px;overflow:hidden;`+
    `box-shadow:0 4px 24px rgba(15,23,42,.09);border:1px solid #E8EDF2;">`+
    `<div style="background:${clr};color:${_fg(clr)};padding:10px 16px;font-size:9px;font-weight:700;`+
    `text-transform:uppercase;letter-spacing:1.1px;">${hdr}</div>`+
    `<div class="ik-body">`+
    `<div class="ik-val">${val}</div>`+
    `<div class="ik-sub">${sub}</div>`+
    `</div></div>`;
  const IK_CARD_L = (clr,hdr,val,sub) =>
    `<div class="ik-card" style="flex:2;min-width:240px;border-radius:12px;overflow:hidden;`+
    `box-shadow:0 4px 24px rgba(15,23,42,.09);border:1px solid #E8EDF2;">`+
    `<div style="background:${clr};color:${_fg(clr)};padding:10px 16px;font-size:9px;font-weight:700;`+
    `text-transform:uppercase;letter-spacing:1.1px;">${hdr}</div>`+
    `<div class="ik-body">`+
    `<div class="ik-val" style="font-size:17px;margin-bottom:8px;">${val}</div>`+
    `<div class="ik-cite" style="color:${clr};">${sub} citas</div>`+
    `</div></div>`;
  wrap.innerHTML =
    IK_CARD_S('#203888','Total de citas recibidas',fmt(ik.total_citations||0),`${ik.n_papers||0} artículos · ${year}`) +
    IK_CARD_S('#518DDD','Promedio por artículo',ik.avg_citations||0,'citas por paper indexado') +
    IK_CARD_L('#E19C66','Artículo más citado',title,ik.top_paper_cited||0);
}

function drawTopPapers(){
  const papers = SBY()[year].top_papers || [];
  label('lbl-top-papers', year);
  if(!papers.length){ clearChart('c-top-papers'); return; }
  const shown  = papers.slice(0,15);
  const labels = shown.map(p => p.title.length>52 ? p.title.slice(0,50)+'…' : p.title).reverse();
  const vals   = shown.map(p => p.cited_by).reverse();
  const bgs    = shown.map(p => C[p.quartile]||C['No Q']).reverse();
  mkChart('c-top-papers',{
    type:'bar',
    data:{labels, datasets:[{
      label:'Citas', data:vals,
      backgroundColor: bgs, borderRadius:4, borderSkipped:false,
    }]},
    options:{
      indexAxis:'y', responsive:true, maintainAspectRatio:false,
      animation:{duration:420},
      plugins:{
        legend:{display:false},
        tooltip:{
          enabled: false,
          external: function(context){
            const {chart, tooltip} = context;
            const el = _getTtEl(chart.canvas.id);
            const cid = chart.canvas.id;
            if(tooltip.opacity===0){
              if(!_ttHideTimers[cid]){
                _ttHideTimers[cid] = setTimeout(()=>{
                  if(!el.matches(':hover')) el.classList.remove('tt-vis');
                  _ttHideTimers[cid] = null;
                }, 220);
              }
              return;
            }
            if(_ttHideTimers[cid]){ clearTimeout(_ttHideTimers[cid]); _ttHideTimers[cid]=null; }
            const dp = tooltip.dataPoints && tooltip.dataPoints[0];
            if(!dp){ el.classList.remove('tt-vis'); return; }
            const idx = shown.length - 1 - dp.dataIndex;
            const p = shown[idx];
            if(!p){ el.classList.remove('tt-vis'); return; }
            const titleHtml = p.doi
              ? `<a href="https://doi.org/${p.doi}" target="_blank" rel="noopener"
                    style="color:inherit;text-decoration:underline;cursor:pointer"
                    onclick="event.stopPropagation()">${p.title}</a>`
              : p.title;
            const doiHtml = p.doi
              ? `<div class="tt-jrnl" style="margin-top:2px">
                   <a href="https://doi.org/${p.doi}" target="_blank" rel="noopener"
                      style="color:#64748B;text-decoration:none;font-size:10px"
                      onclick="event.stopPropagation()">doi:${p.doi}</a>
                 </div>` : '';
            el.innerHTML = `
              <div class="tt-hdr" style="display:flex;align-items:center;gap:8px;">
                ${qBadge(p.quartile)}
                <span>${p.cited_by} cita${p.cited_by!==1?'s':''} recibidas</span>
              </div>
              <div class="tt-row" style="display:flex;flex-direction:column;gap:4px;padding-top:4px;">
                <div class="tt-title" style="font-size:13px;line-height:1.4;white-space:normal;max-width:500px;">${titleHtml}</div>
                <div class="tt-jrnl"><em>${p.source}</em> &nbsp;·&nbsp; ${p.year}</div>
                ${doiHtml}
                ${p.authors_utb ? `<div class="tt-jrnl">Autores UTB: ${p.authors_utb}</div>` : ''}
              </div>`;
            el.onmouseleave = ()=>{ el.classList.remove('tt-vis'); };
            el.classList.add('tt-vis');
            const rect = chart.canvas.getBoundingClientRect();
            const cx = rect.left + tooltip.caretX + 16;
            const cy = rect.top  + tooltip.caretY - 24;
            const ttW = 540;
            el.style.top  = Math.max(4, cy) + 'px';
            el.style.left = (cx + ttW > window.innerWidth - 8
                             ? rect.left + tooltip.caretX - ttW - 16
                             : cx) + 'px';
          }
        }
      },
      scales:{
        x:{grid:{color:'rgba(0,0,0,0.05)'}, ticks:{font:{size:11}},
           title:{display:true,text:'Citas recibidas',font:{size:11}}},
        y:{grid:{display:false}, ticks:{font:{size:11}}}
      }
    }
  });
}

function drawTopJournals(){
  const journals = SBY()[year].top_journals || [];
  label('lbl-top-journals', year);
  if(!journals.length){ clearChart('c-top-journals'); return; }
  const shown  = journals.slice(0,15);
  const labels = shown.map(j => j.name.length>40 ? j.name.slice(0,38)+'…' : j.name).reverse();
  const cfg = hBar(labels,
    ['Q1','Q2','Q3','Q4','No Q'].map(q=>({
      label:q,
      data: shown.map(j=>j[q]||0).reverse(),
      backgroundColor: C[q], borderRadius:0, borderSkipped:false,
    })),
    {stacked:true, legend:true}
  );
  cfg.options.plugins.tooltip = {callbacks:{
    title: ctx => {
      const j = shown[shown.length-1-ctx[0].dataIndex];
      return j ? j.name : '';
    },
    label: ctx => ` ${ctx.dataset.label}: ${ctx.raw} artículos`,
    afterBody: ctx => {
      const j = shown[shown.length-1-ctx[0].dataIndex];
      return j ? [`Total: ${j.total} · Citas: ${j.cited_by}`] : [];
    }
  }};
  mkChart('c-top-journals', cfg);
}

function drawCitsByQ(){
  const cbq = SBY()[year].citations_by_q || {};
  label('lbl-cits-q', year);
  const qs = ['Q1','Q2','Q3','Q4','No Q'];
  const vals = qs.map(q => cbq[q]||0);
  const total = cbq.total || vals.reduce((a,b)=>a+b,0);
  mkChart('c-cits-q',{
    type:'doughnut',
    data:{
      labels: qs,
      datasets:[{
        data: vals,
        backgroundColor: qs.map(q=>C[q]),
        borderWidth: 2, borderColor:'#FFFFFF', hoverOffset:6,
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false,
      animation:{duration:420},
      cutout:'62%',
      plugins:{
        legend:{position:'bottom', labels:{font:{size:11},boxWidth:14,padding:10}},
        tooltip:{callbacks:{
          label: ctx => {
            const v = ctx.raw; const pct = total ? (v/total*100).toFixed(1) : 0;
            return ` ${ctx.label}: ${v} citas (${pct}%)`;
          }
        }}
      }
    }
  });
}

// ── PIVOT TABLE ─────────────────────────────────────────────────

// ── RENDER ALL (sensibles a los filtros) ─────────────────────────
function renderAll(){
  updateKPIs();
  drawTypeDonut();
  drawQDonut();
  drawAreaQ();
  drawAreaPct();
  renderImpactKpis();
  drawTopPapers();
  drawTopJournals();
  drawCitsByQ();
  drawAreaImpact();
  drawSchoolHeat();
}

// ── MAPA DE CALOR: ESCUELA × AÑO ──────────────────────────────────
function drawSchoolHeat(){
  const tb=document.getElementById('schHeat'); if(!HAS_PROF||!tb) return;
  const sch={}; D.prof.professors.forEach(f=>sch[f.id]=f.school);
  const NONE='Sin docente de la lista', mode=document.getElementById('schHeatMode').value;
  const cnt={}, ys=selYears();
  basePapers(true).forEach(p=>{
    const ss=new Set(p.p.map(a=>sch[a]).filter(Boolean)); if(!ss.size) ss.add(NONE);
    ss.forEach(x=>{ const r=cnt[x]=cnt[x]||{}; r[p.y]=(r[p.y]||0)+1; });
  });
  const names=Object.keys(cnt).sort((a,b)=>(a===NONE)-(b===NONE) ||
     Object.values(cnt[b]).reduce((x,y)=>x+y,0)-Object.values(cnt[a]).reduce((x,y)=>x+y,0));
  if(!names.length){ tb.innerHTML=''; return; }
  const tot=n=>Object.values(cnt[n]).reduce((x,y)=>x+y,0);
  const val=(n,y)=>{ const v=cnt[n][y]||0; return mode==='pct' ? (tot(n)?v/tot(n)*100:0) : v; };
  let mx=0; names.forEach(n=>ALLY.forEach(y=>{ mx=Math.max(mx,val(n,y)); }));
  const col=v=>{ const t=mx?Math.min(v/mx,1):0, c=(a,b)=>Math.round(a+(b-a)*t);
    return {bg:`rgb(${c(243,32)},${c(248,56)},${c(252,136)})`, fg:t>.5?'#fff':'#203888'}; };
  const colT={}; ALLY.forEach(y=>{ colT[y]=names.reduce((a,n)=>a+(cnt[n][y]||0),0); });
  let h='<thead><tr><th class="l">Escuela</th>'+ALLY.map(y=>`<th class="${ys.has(y)?'':'off'}">${y}</th>`).join('')+'<th>Total</th></tr></thead><tbody>';
  names.forEach(n=>{
    h+=`<tr><td class="l">${n}</td>`+ALLY.map(y=>{
      const v=val(n,y), c=col(v), raw=cnt[n][y]||0;
      return `<td class="c ${ys.has(y)?'':'off'}" style="background:${c.bg};color:${c.fg}" title="${raw} documentos">${raw?(mode==='pct'?v.toFixed(0)+'%':raw):'·'}</td>`;
    }).join('')+`<td class="c">${tot(n)}</td></tr>`;
  });
  h+='<tr class="tot"><td class="l">Total (documentos únicos)</td>'+ALLY.map(y=>`<td class="${ys.has(y)?'':'off'}">${basePapers(true).filter(p=>String(p.y)===y).length}</td>`).join('')+`<td>${basePapers(true).length}</td></tr>`;
  tb.innerHTML=h+'</tbody>';
}

// ── IMPACTO POR ÁREA TEMÁTICA ─────────────────────────────────────
function areaImpactRows(){
  return Object.entries(SL().am).map(([name,l])=>{
    const n=l.length; let c=0,cna=0,irc=0;
    l.forEach(p=>{ c+=p.c; cna+=p.c/Math.max(1,CUR-p.y+1); irc+=p.c/Math.max(1,(MED.inst[p.y+'|'+p.ty]||1)); });
    return {name,n,cites:c,cpd:c/n,cna:cna/n,irc:irc/n};
  }).sort((a,b)=>b.n-a.n||a.name.localeCompare(b.name)).slice(0,D.meta.top_areas);
}
function drawAreaImpact(){
  const rows=areaImpactRows(), m=document.getElementById('areaImpMetric').value;
  const META={cites:['Citas totales',0],cpd:['Citas por documento',1],cna:['CNA',2],irc:['IRC',2]};
  const [lab,dec]=META[m];
  label('lbl-area-imp', year);
  const tbl=document.getElementById('areaImpTbl');
  if(!rows.length){ clearChart('c-area-imp'); tbl.innerHTML=''; return; }
  const sorted=[...rows].sort((a,b)=>b[m]-a[m]);
  mkChart('c-area-imp',{type:'bar',
    data:{labels:sorted.map(r=>r.name).reverse(),datasets:[{label:lab,data:sorted.map(r=>r[m]).reverse(),
      backgroundColor: m==='irc' ? sorted.map(r=>r.irc>2?'rgba(32,56,136,.88)':r.irc>1?'rgba(81,141,221,.85)':'rgba(167,210,228,.95)').reverse()
                       : (m==='cna' ? 'rgba(81,141,221,.85)' : '#E19C66'),
      borderRadius:4,borderSkipped:false}]},
    options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,animation:{duration:420},layout:{padding:{right:48}},
      plugins:{legend:{display:false},
        datalabels:{display:true,anchor:'end',align:'end',formatter:v=>v.toFixed(dec),font:{size:10,weight:'600'},color:'#64748B'},
        tooltip:{callbacks:{label:c=>{const r=sorted[sorted.length-1-c.dataIndex];
          return [` ${lab}: ${r[m].toFixed(dec)}`,` Documentos ${r.n} · Citas ${r.cites.toLocaleString('es')}`];}}}},
      scales:{x:{grid:{color:'rgba(0,0,0,0.05)'},ticks:{font:{size:11}}},y:{grid:{display:false},ticks:{font:{size:11}}}}}});
  tbl.innerHTML='<thead><tr><th class="l">Área</th><th>Documentos</th><th>Citas</th><th>Citas / doc</th><th>CNA</th><th>IRC</th></tr></thead><tbody>'+
    rows.map(r=>`<tr><td class="l">${r.name}</td><td>${r.n}</td><td>${r.cites.toLocaleString('es')}</td><td>${r.cpd.toFixed(1)}</td><td>${r.cna.toFixed(2)}</td><td>${r.irc.toFixed(2)}</td></tr>`).join('')+'</tbody>';
}

// ── FILTROS GLOBALES (años + docentes) ────────────────────────────
function applyFilters(){
  _SL=null; year=yearLabel();
  drawYearChips(); drawProfList(); pfLabel();
  drawTimeline(); drawQTrend(); renderAll(); renderDocentes();
  const f=document.getElementById('fSum'); if(f) f.textContent = SL().kpis.n_docs.toLocaleString('es')+' documentos';
}
function drawYearChips(){
  document.getElementById('yrChips').innerHTML = ALLY.map(y=>
    `<span class="chip ${FS.years.has(y)?'on':''}" onclick="toggleYear('${y}')">${y}</span>`).join('');
}
function toggleYear(y){
  if(FS.years.size===ALLY.length) FS.years=new Set([y]);       // todos activos: el clic enfoca ese año
  else if(FS.years.has(y)) FS.years.delete(y); else FS.years.add(y);
  applyFilters();
}
function setYearsMode(m){
  FS.years = new Set(m==='all' ? ALLY : ALLY.filter(y=>y>='2021'&&y<='2025'));
  applyFilters();
}
function resetFilters(){
  FS.years=new Set(ALLY); FS.profs.clear(); FS.school='ALL';
  const sc=document.getElementById('pfSch'); if(sc) sc.value='ALL';
  const q=document.getElementById('pfQ'); if(q) q.value='';
  applyFilters();
}
const _nrm = t=>(t||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase();
function togglePanel(ev){ ev.stopPropagation(); document.getElementById('pfPanel').classList.toggle('open'); }
document.addEventListener('click',()=>{ const e=document.getElementById('pfPanel'); if(e) e.classList.remove('open'); });
function visProfs(){
  if(!HAS_PROF) return [];
  const q=_nrm(document.getElementById('pfQ').value);
  return D.prof.professors.filter(f=>(FS.school==='ALL'||f.school===FS.school) && (!q||_nrm(f.name).includes(q)))
    .sort((a,b)=>a.name.localeCompare(b.name,'es'));
}
function drawProfList(){
  if(!HAS_PROF) return;
  document.getElementById('pfList').innerHTML = visProfs().map(f=>
    `<label><input type="checkbox" ${FS.profs.has(f.id)?'checked':''} onchange="pfToggle('${f.id}',this.checked)"> ${f.name}</label>`).join('')
    || '<div class="small" style="padding:6px">Sin coincidencias</div>';
}
function pfLabel(){
  if(!HAS_PROF) return;
  const n=FS.profs.size, el=document.getElementById('pfLbl');
  el.textContent = n>0 ? (n===1 ? (D.prof.professors.find(f=>FS.profs.has(f.id))||{}).name : n+' docentes')
                       : (FS.school!=='ALL' ? 'Escuela: '+FS.school : 'Todos');
}
function pfToggle(id,on){ if(on) FS.profs.add(id); else FS.profs.delete(id); applyFilters(); }
function pfSelect(mode){
  if(mode==='none') FS.profs.clear(); else visProfs().forEach(f=>FS.profs.add(f.id));
  applyFilters();
}
function pfSchool(v){ FS.school=v; applyFilters(); }

// ── SECCIÓN DOCENTES (H-index, CNA, IRC, rankings, pivot) ─────────
const CATS = [{k:'C3',min:13,max:1e9,lbl:'C3 · H ≥ 13',bg:'#203888'},
              {k:'C2',min:10,max:12,lbl:'C2 · H 10–12',bg:'#518DDD'},
              {k:'C1',min:5,max:9,lbl:'C1 · H 5–9',bg:'#A7D2E4'}];
function catOf(h){ for(const c of CATS) if(h>=c.min && h<=c.max) return c.k; return ''; }
const TYPES = ['Article','Conference','Review','Other'];
const TYPE_ES = {Article:'Artículo',Conference:'Conferencia',Review:'Revisión',Other:'Otro'};
const TYPE_C = {Article:'#518DDD',Conference:'#F5D7A3',Review:'#203888',Other:'#C7CED6'};
const QC = {Q1:'#203888',Q2:'#518DDD',Q3:'#F5D7A3',Q4:'#E19C66',SC:'#C7CED6'};
function setAff(v){
  DS.aff=v;
  document.querySelectorAll('#affSeg button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
  renderDocentes();
}
function selPapers(aid){
  const ys=selYears();
  return (D.prof.prof_papers[aid]||[]).map(e=>BYID[e])
    .filter(p=>p && ys.has(String(p.y)) && (DS.aff==='any' || p.u===1)).map(p=>[p.id,p]);
}
function hIndex(c){ c=[...c].sort((a,b)=>b-a); let h=0; c.forEach((x,i)=>{ if(x>=i+1) h=i+1; }); return h; }
function buildRows(){
  const med = DS.aff==='any' ? MED.all : MED.utb, qk=QK(), fs=docSet();
  return D.prof.professors.filter(f=>!fs || fs.has(f.id)).map(f=>{
    const sp = selPapers(f.id); if(!sp.length) return null;
    const ps = sp.map(x=>x[1]);
    const r = {id:f.id,name:f.name,school:f.school,docs:ps.length,Article:0,Conference:0,Review:0,Other:0,
               Q1:0,Q2:0,Q3:0,Q4:0,NQ:0,cites:0,otra:0};
    let cna=0, irc=0;
    ps.forEach(p=>{
      r[p.ty]++; const q=p[qk]; if(q==='No Q') r.NQ++; else r[q]++;
      r.cites+=p.c; if(!p.u) r.otra++;
      cna += p.c/Math.max(1,CUR-p.y+1);
      irc += p.c/Math.max(1,(med[p.y+'|'+p.ty]||1));
    });
    r.cna=cna/ps.length; r.irc=irc/ps.length; r.h=hIndex(ps.map(p=>p.c)); r.cat=catOf(r.h);
    r.eids=sp.map(x=>x[0]);
    return r;
  }).filter(Boolean);
}
let ROWS=[];
function renderDocentes(){
  if(!HAS_PROF) return;
  ROWS = buildRows();
  const eids = new Set(); let cites=0;
  ROWS.forEach(r=>r.eids.forEach(e=>{ if(!eids.has(e)){ eids.add(e); cites+=BYID[e].c; } }));
  const nCat = k=>ROWS.filter(r=>r.cat===k).length;
  const kbox = ([l,v])=>`<div class="d-kpi"><b>${v}</b><span>${l}</span></div>`;
  document.getElementById('d-kpis').innerHTML =
    [['Docentes con producción',ROWS.length],['Documentos únicos',eids.size.toLocaleString('es')],['Citas acumuladas',cites.toLocaleString('es')],
     ['Docentes en C1/C2/C3',nCat('C1')+nCat('C2')+nCat('C3')],
     ['H máximo',ROWS.reduce((m,r)=>Math.max(m,r.h),0)]].map(kbox).join('');
  // Distribución de cuartiles de los documentos de los docentes (sobre documentos con cuartil)
  const qk=QK(), up=[...eids].map(e=>BYID[e]), idx=up.filter(p=>p[qk]!=='No Q'), h=idx.length;
  const pc = f => h ? r1(idx.filter(f).length/h*100)+'%' : '—';
  document.getElementById('d-qkpis').innerHTML =
    [['% Q1',pc(p=>p[qk]==='Q1')],['% Q2',pc(p=>p[qk]==='Q2')],['% Q3',pc(p=>p[qk]==='Q3')],['% Q4',pc(p=>p[qk]==='Q4')],
     ['% Q1 + Q2',pc(p=>p[qk]==='Q1'||p[qk]==='Q2')],
     ['Sin cuartil',up.length ? r1((up.length-h)/up.length*100)+'%' : '—']].map(kbox).join('');
  drawBon(); drawTop(); drawPivot();
}
function drawBon(){
  document.getElementById('catCards').innerHTML = CATS.map(c=>
    `<div class="catcard" style="background:${c.bg};${c.k==='C1'?'color:#0F172A':''}"><b>${ROWS.filter(r=>r.cat===c.k).length}</b>${c.lbl}</div>`).join('');
  const all = document.getElementById('dShowAll').checked;
  const rows = ROWS.filter(r=>all||r.cat).sort((a,b)=>b.h-a.h||b.cites-a.cites);
  document.getElementById('catInfo').textContent =
    `${rows.length} docentes · años: ${yearLabel()} · afiliación: ${DS.aff==='any'?'cualquiera':'solo UTB'}`;
  document.getElementById('bonTbl').innerHTML =
    '<thead><tr><th>#</th><th class="l">Docente</th><th class="l">Escuela</th><th>H</th><th>Categoría</th><th>Documentos</th><th>Con otra afiliación</th><th>Citas</th></tr></thead><tbody>'+
    rows.map((r,i)=>`<tr><td>${i+1}</td><td class="l">${r.name}</td><td class="l">${r.school}</td><td><b>${r.h}</b></td>
      <td><span class="cat ${r.cat?'c'+r.cat.slice(1):'c0'}">${r.cat||'—'}</span></td><td>${r.docs}</td><td>${r.otra}</td><td>${r.cites}</td></tr>`).join('')+'</tbody>';
}
function dlCSV(){
  const all = document.getElementById('dShowAll').checked;
  const rows = ROWS.filter(r=>all||r.cat).sort((a,b)=>b.h-a.h||b.cites-a.cites);
  const esc = v=>`"${String(v).replace(/"/g,'""')}"`;
  const csv = ['Docente,Escuela,Scopus ID,H,Categoria,Documentos,Con otra afiliacion,Citas',
    ...rows.map(r=>[esc(r.name),esc(r.school),r.id,r.h,r.cat,r.docs,r.otra,r.cites].join(','))].join('\n');
  const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob(['﻿'+csv],{type:'text/csv'}));
  a.download='categorias_h_index.csv'; a.click();
}
function topN(rows,key,n=20){ return [...rows].sort((a,b)=>b[key]-a[key]||b.docs-a.docs).slice(0,n); }
function shortN(s){ return s.length>30 ? s.slice(0,28)+'…' : s; }
function dBar(id,labels,datasets,opts={}){
  mkChart(id,{type:'bar',data:{labels,datasets},options:{
    indexAxis:'y',responsive:true,maintainAspectRatio:false,animation:{duration:300},
    plugins:{legend:{display:!!opts.legend,position:'bottom'},tooltip:opts.rows?{enabled:false,external:makeExternalTooltip(docPapers(opts.rows))}:(opts.tooltip||{}), datalabels:opts.dl||{display:false}},
    layout:{padding:{right:opts.dl?40:0}},
    scales:{x:{stacked:!!opts.stacked,grid:{color:'rgba(0,0,0,.05)'},title:{display:!!opts.xt,text:opts.xt||''}},
            y:{stacked:!!opts.stacked,grid:{display:false},ticks:{font:{size:10}}}}}});
}
// Ventana flotante con los documentos más recientes del docente (respeta años, afiliación y clasificador)
function docPapers(rows){
  return dp=>{
    const r=rows[dp.dataIndex]; if(!r) return {label:'',papers:[],total:0};
    const qk=QK();
    const papers=selPapers(r.id).map(x=>x[1]).map(p=>({t:p.t.length>120?p.t.slice(0,117)+'…':p.t, j:p.s, y:p.y, q:p[qk], d:p.d}));
    return {label:`${r.name} — H ${r.h} · ${r.docs} documentos`, papers, total:papers.length};
  };
}
function drawTop(){
  const byDocs = topN(ROWS,'docs');
  const L = byDocs.map(r=>shortN(r.name)).reverse();
  dBar('dc-type',L,TYPES.map(t=>({label:TYPE_ES[t],data:byDocs.map(r=>r[t]).reverse(),backgroundColor:TYPE_C[t]})),{stacked:true,legend:true,rows:[...byDocs].reverse()});
  dBar('dc-q',L,['Q1','Q2','Q3','Q4','NQ'].map(q=>({label:q==='NQ'?'Sin cuartil':q,data:byDocs.map(r=>r[q]).reverse(),
        backgroundColor:q==='NQ'?QC.SC:QC[q]})),{stacked:true,legend:true,rows:[...byDocs].reverse()});
  const byH = topN(ROWS.filter(r=>r.h>0),'h');
  dBar('dc-h',byH.map(r=>shortN(r.name)).reverse(),[{label:'H-index',data:byH.map(r=>r.h).reverse(),
        backgroundColor:byH.map(r=>r.cat==='C3'?'#203888':r.cat==='C2'?'#518DDD':r.cat==='C1'?'#A7D2E4':'#C7CED6').reverse(),borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',font:{size:10,weight:'700'},color:'#64748B'},rows:[...byH].reverse()});
  const byC = topN(ROWS.filter(r=>r.cna>0),'cna');
  dBar('dc-cna',byC.map(r=>shortN(r.name)).reverse(),[{label:'CNA',data:byC.map(r=>r.cna).reverse(),backgroundColor:'rgba(81,141,221,.85)',borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',formatter:v=>v.toFixed(2),font:{size:10,weight:'600'},color:'#64748B'},xt:'citas / antigüedad (promedio)',
         rows:[...byC].reverse()});
  const byI = topN(ROWS.filter(r=>r.irc>0),'irc');
  dBar('dc-irc',byI.map(r=>shortN(r.name)).reverse(),[{label:'IRC',data:byI.map(r=>r.irc).reverse(),
        backgroundColor:byI.map(r=>r.irc>2?'rgba(32,56,136,.88)':r.irc>1?'rgba(81,141,221,.85)':'rgba(167,210,228,.95)').reverse(),borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',formatter:v=>v.toFixed(2),font:{size:10,weight:'600'},color:'#64748B'},xt:'relativo a la mediana del corpus (1 = mediana)',
         rows:[...byI].reverse()});
  const nm = Object.fromEntries(ROWS.map(r=>[r.id,r.name])), byE={};
  ROWS.forEach(r=>r.eids.forEach(e=>{ (byE[e]=byE[e]||[]).push(r.id); }));
  const cnt={};
  Object.values(byE).forEach(a=>{ for(let i=0;i<a.length;i++) for(let j=i+1;j<a.length;j++){ const k=[a[i],a[j]].sort().join('|'); cnt[k]=(cnt[k]||0)+1; } });
  const pairs = Object.entries(cnt).sort((a,b)=>b[1]-a[1]).slice(0,20);
  dBar('dc-pairs',pairs.map(([k])=>{const [a,b]=k.split('|'); return shortN(nm[a])+' — '+shortN(nm[b]);}).reverse(),
       [{label:'Documentos en común',data:pairs.map(p=>p[1]).reverse(),backgroundColor:'#518DDD',borderRadius:4}],
       {dl:{display:true,anchor:'end',align:'end',font:{size:10,weight:'700'},color:'#64748B'}});
}
function drawPivot(){
  const ys = ALLY.filter(y=>selYears().has(y)), qk=QK();
  const sub = ['Q1','Q2','Q3','Q4','SC','Arts','Docs'];
  let h1='<thead><tr><th class="fx" rowspan="2">Docente</th><th rowspan="2">H</th>', h2='<tr>';
  ys.forEach(y=>{ h1+=`<th class="yr" colspan="7">${y}</th>`; sub.forEach(s=>{h2+=`<th>${s}</th>`;}); });
  h1+='<th class="yr" colspan="2">Total</th></tr>'; h2+='<th class="yr">Arts</th><th>Docs</th></tr>';
  const rows = [...ROWS].sort((a,b)=>b.docs-a.docs);
  let body='<tbody>';
  rows.forEach(r=>{
    let tA=0,tD=0; body+=`<tr><td class="fx">${r.name}</td><td><b>${r.h}</b></td>`;
    ys.forEach(y=>{
      const ps = selPapers(r.id).map(x=>x[1]).filter(p=>String(p.y)===y);
      const c={Q1:0,Q2:0,Q3:0,Q4:0,SC:0,Arts:0,Docs:ps.length};
      ps.forEach(p=>{ const q=p[qk]; if(q!=='No Q') c[q]++; else if(p.ty==='Article') c.SC++; if(p.ty==='Article') c.Arts++; });
      tA+=c.Arts; tD+=c.Docs;
      sub.forEach((s,i)=>{ body+=`<td class="${i===0?'yr':''}" style="${c[s]&&s!=='Docs'&&s!=='Arts'?'color:'+QC[s]+';font-weight:700':''}">${c[s]||'·'}</td>`; });
    });
    body+=`<td class="yr">${tA}</td><td>${tD}</td></tr>`;
  });
  document.getElementById('pvTbl').innerHTML = h1+h2+'</thead>'+body+'</tbody>';
}

// ── NAV HIGHLIGHT ────────────────────────────────────────────────
function setupNav(){
  const links = document.querySelectorAll('.nav-link');
  const observer = new IntersectionObserver(entries=>{
    entries.forEach(en=>{
      if(en.isIntersecting){
        links.forEach(l=>l.classList.remove('active'));
        const active = document.querySelector(`.nav-link[href="#${en.target.id}"]`);
        if(active) active.classList.add('active');
      }
    });
  },{rootMargin:'-40% 0px -55% 0px'});
  document.querySelectorAll('section[id]').forEach(s=>observer.observe(s));
}

// ── INIT ─────────────────────────────────────────────────────────
// Al recargar, empezar siempre arriba (o en la sección del #ancla): evita que el navegador
// restaure una posición vieja antes de que los gráficos fijen la altura de la página.
if('scrollRestoration' in history) history.scrollRestoration='manual';
function _toStart(){
  const t = location.hash && document.querySelector(location.hash);
  window.scrollTo(0, t ? t.getBoundingClientRect().top + window.scrollY - 120 : 0);
}
window.addEventListener('load',()=>{ _toStart(); setTimeout(()=>{ _toStart(); document.documentElement.classList.add('smooth'); },400); });
document.addEventListener('DOMContentLoaded',()=>{
  _toStart();
  if(!HAS_PROF) document.querySelectorAll('[data-prof]').forEach(e=>{ e.style.display='none'; });
  else { const sc=document.getElementById('pfSch');
         sc.innerHTML='<option value="ALL">Todas las escuelas</option>'+[...new Set(D.prof.professors.map(f=>f.school))].sort().map(x=>`<option>${x}</option>`).join(''); }
  setupNav();
  applyTheme(darkMode);  // restore saved theme
  applyFilters();        // dibuja todo con los filtros iniciales
  // Back-to-top visibility
  window.addEventListener('scroll',()=>{
    const btn = document.getElementById('backTop');
    if(btn) btn.classList.toggle('visible', window.scrollY > 320);
  },{passive:true});
});
</script>

<!-- BACK TO TOP -->
<button class="back-top" id="backTop" title="Volver al inicio"
  onclick="window.scrollTo({top:0,behavior:'smooth'})">&#8679;</button>



</body>
</html>
"""

# ─── ALTURAS DINÁMICAS ────────────────────────────────────────────────────────
n_areas = min(TOP_AREAS, len(_AREA_SCI))
area_h  = max(300, n_areas * 30 + 80)

# ─── INDEX.HTML (capa institucional, pública) ─────────────────────────────────
OUT_DIR.mkdir(parents=True, exist_ok=True)
out_html = (HTML
    .replace("__DATA_JSON__",   DATA_JSON)
    .replace("__START_YEAR__",  str(START_YEAR))
    .replace("__ACTU__",        str(actu))
    .replace("__TOP_AREAS__",   str(TOP_AREAS))
    .replace("__AREA_H__",      str(area_h))
)
# Librerías de gráficos incrustadas en la página: no dependen de internet ni de un CDN
# (evita páginas en blanco si el CDN falla o un bloqueador lo corta). Archivos en vendor/.
_CDN_TAGS = [
    ('<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>', "chart.umd.min.js"),
    ('<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>', "chartjs-plugin-datalabels.min.js"),
]
for _tag, _fn in _CDN_TAGS:
    _f = BASE_DIR / "vendor" / _fn
    if _f.exists() and _tag in out_html:
        _js = _f.read_text(encoding="utf-8").replace("</script", "<\\/script")
        out_html = out_html.replace(_tag, "<script>" + _js + "</script>", 1)
    else:
        print(f"⚠️  vendor/{_fn} no encontrado: la página usará el CDN (necesita internet).")
out_path = OUT_DIR / "index.html"
out_path.write_text(out_html, encoding="utf-8")
size_kb = out_path.stat().st_size // 1024
print(f"\n✅  Dashboard → {out_path}  ({size_kb} KB)")
print(f"   Producción por afiliación UTB: {inst_papers['EID'].nunique()} documentos · {START_YEAR}–{years_list[-1]}")

# ─── EXCEL PIVOT (INTERNO: requiere la lista de planta) ───────────────────────
if HAS_ROSTER:
    print("\nGenerating Excel pivot...")

    # ── Style helpers ──────────────────────────────────────────────────────────────
    def _fill(hex_color):
        return PatternFill("solid", fgColor=hex_color.lstrip("#"))
    def _font(bold=False, color="1E293B", size=11):
        return Font(bold=bold, color=color.lstrip("#"), size=size, name="Calibri")
    def _align(h="center", v="center", wrap=False):
        return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    def _border_thin(sides="all"):
        thin = Side(style="thin", color="E2E8F0")
        thick = Side(style="medium", color="A7D2E4")
        b = {"left": thin, "right": thin, "top": thin, "bottom": thin}
        if sides == "left_thick":  b["left"]  = thick
        if sides == "top_thick":   b["top"]   = thick
        return Border(**b)

    # Color palettes
    HDR_FILL  = _fill("#F0F4F9")
    YR_FILLS  = [_fill("#E8F3FA"), _fill("#F0FDF4"), _fill("#FEF9C3"),
                 _fill("#FFF1F2"), _fill("#F5F3FF")]
    Q_COLORS  = {"Q1":"203888","Q2":"518DDD","Q3":"F5D7A3","Q4":"E19C66","SC":"A7D2E4"}
    TOT_FILL  = _fill("#F5F3FF")
    SCH_FILL  = _fill("#C8E3F2")
    ROW_EVEN  = _fill("#FAFBFC")

    FIXED_COLS = 3  # Docente, Escuela, Scopus ID
    Q_SUB      = ["Q1","Q2","Q3","Q4","SC","Arts","Docs"]  # 7 per year
    TOTAL_COLS = FIXED_COLS + len(years_list) * len(Q_SUB) + 2  # +2 for grand total

    def _write_pivot_sheet(ws, pivot_src):
        """Write a full pivot sheet into ws using pivot_src as data rows."""
        # ── Row 1: top headers ─────────────────────────────────────────────────────
        row1 = [None, None, None]  # fixed cols (will merge vertically)
        for yi, y in enumerate(years_list):
            row1 += [str(y)] + [None]*6   # 7 cols per year, merged
        row1 += ["Total", None]           # grand total, merged
        ws.append(row1)

        # ── Row 2: sub-headers ────────────────────────────────────────────────────
        row2 = ["Docente", "Escuela", "Scopus ID"]
        for y in years_list:
            row2 += Q_SUB
        row2 += ["Arts", "Docs"]
        ws.append(row2)

        # ── Merge year-group headers ───────────────────────────────────────────────
        for c in range(1, FIXED_COLS+1):
            ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
        for yi in range(len(years_list)):
            c_start = FIXED_COLS + yi * len(Q_SUB) + 1
            c_end   = c_start + len(Q_SUB) - 1
            ws.merge_cells(start_row=1, start_column=c_start, end_row=1, end_column=c_end)
        tot_start = FIXED_COLS + len(years_list) * len(Q_SUB) + 1
        ws.merge_cells(start_row=1, start_column=tot_start, end_row=1, end_column=tot_start+1)

        # ── Style header rows ─────────────────────────────────────────────────────
        for r_idx in [1, 2]:
            for c_idx in range(1, TOTAL_COLS + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font      = _font(bold=True, color="1E293B", size=11)
                cell.alignment = _align()
                cell.border    = _border_thin()
                col_in_data = c_idx - FIXED_COLS
                if col_in_data > 0:
                    yi = (col_in_data - 1) // len(Q_SUB)
                    if yi < len(years_list):
                        cell.fill = YR_FILLS[yi % len(YR_FILLS)]
                    else:
                        cell.fill = TOT_FILL
                else:
                    cell.fill = HDR_FILL
                if r_idx == 2 and col_in_data > 0:
                    sub_idx = (col_in_data - 1) % len(Q_SUB)
                    if sub_idx < 5:
                        q = Q_SUB[sub_idx]
                        cell.font = _font(bold=True, color=Q_COLORS[q], size=11)

        # ── Data rows ─────────────────────────────────────────────────────────────
        current_school = None
        for r in pivot_src:
            if r["school"] != current_school:
                current_school = r["school"]
                sep_row = [f" {current_school}"] + [""] * (TOTAL_COLS - 1)
                ws.append(sep_row)
                sr = ws.max_row
                ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=TOTAL_COLS)
                c = ws.cell(row=sr, column=1)
                c.fill      = SCH_FILL
                c.font      = _font(bold=True, color="203888", size=11)
                c.alignment = _align(h="left")
                c.border    = _border_thin("top_thick")

            grand_arts = grand_docs = 0
            row_data = [r["name"], r["school"], r["scopus_id"]]
            for y in years_list:
                yd = r.get(str(y), {})
                for q in Q_SUB:
                    row_data.append(yd.get(q, 0) if q in ["Q1","Q2","Q3","Q4","SC"]
                                    else yd.get("total_arts",0) if q=="Arts"
                                    else yd.get("total_docs",0))
                grand_arts += yd.get("total_arts", 0)
                grand_docs += yd.get("total_docs", 0)
            row_data += [grand_arts, grand_docs]
            ws.append(row_data)

            dr = ws.max_row
            is_even = (dr % 2 == 0)
            for c_idx in range(1, TOTAL_COLS + 1):
                cell     = ws.cell(row=dr, column=c_idx)
                col_data = c_idx - FIXED_COLS
                cell.border    = _border_thin()
                cell.alignment = _align(h="left" if c_idx <= FIXED_COLS else "center")
                if c_idx <= FIXED_COLS:
                    cell.fill = ROW_EVEN if is_even else PatternFill()
                    cell.font = _font(bold=(c_idx==1), color="0F172A")
                elif col_data > len(years_list)*len(Q_SUB):
                    cell.fill = TOT_FILL
                    cell.font = _font(bold=True, color="4F46E5" if (col_data % 2 == 1) else "0891B2")
                else:
                    yi      = (col_data - 1) // len(Q_SUB)
                    sub_idx = (col_data - 1) % len(Q_SUB)
                    cell.fill = YR_FILLS[yi % len(YR_FILLS)] if is_even else _fill("FFFFFF")
                    v = cell.value or 0
                    if sub_idx < 5 and v > 0:
                        q = Q_SUB[sub_idx]
                        cell.font = _font(bold=(sub_idx<4), color=Q_COLORS[q])
                    elif v == 0:
                        cell.value = "—"
                        cell.font  = _font(color="A7D2E4")
                    elif sub_idx == 5:
                        cell.font = _font(bold=True, color="4F46E5")
                    else:
                        cell.font = _font(bold=False, color="0891B2")

        # ── Column widths ──────────────────────────────────────────────────────────
        ws.column_dimensions[get_column_letter(1)].width = 28
        ws.column_dimensions[get_column_letter(2)].width = 22
        ws.column_dimensions[get_column_letter(3)].width = 14
        for c_idx in range(FIXED_COLS+1, TOTAL_COLS+1):
            ws.column_dimensions[get_column_letter(c_idx)].width = 7

        # ── Freeze panes + row heights ─────────────────────────────────────────────
        ws.freeze_panes = get_column_letter(FIXED_COLS+1) + "3"
        ws.row_dimensions[1].height = 22
        ws.row_dimensions[2].height = 18

    # ── Build workbook with two source sheets ──────────────────────────────────────
    wb = openpyxl.Workbook()
    ws_sjr = wb.active
    ws_sjr.title = "Scimago JR 2025"
    _write_pivot_sheet(ws_sjr, authors_pivot)

    ws_cs = wb.create_sheet("CiteScore 2025")
    _write_pivot_sheet(ws_cs, authors_pivot_cs)

    # ── Save ──────────────────────────────────────────────────────────────────────
    INTERNAL_DIR.mkdir(parents=True, exist_ok=True)
    pivot_path = INTERNAL_DIR / "autores_pivot_cuartiles.xlsx"
    wb.save(pivot_path)
    pivot_kb = pivot_path.stat().st_size // 1024
    print(f"✅  Pivot Excel → {pivot_path}  ({pivot_kb} KB)")
    print(f"   {len(authors_pivot)} autores (SJR) · {len(authors_pivot_cs)} autores (CS) · {len(years_list)} años")


# ─── GENERATE tables.xlsx ────────────────────────────────────────────────────
print("Generating tables.xlsx...")

def _hdr(ws, vals, fill_hex, font_hex="FFFFFF", height=22):
    ws.append(vals)
    r = ws.max_row
    for ci, _ in enumerate(vals, 1):
        c = ws.cell(row=r, column=ci)
        c.font      = Font(bold=True, color=font_hex, name="Calibri", size=10)
        c.fill      = PatternFill("solid", fgColor=fill_hex)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = Border(
            left=Side(style="thin", color="D1D5DB"),
            right=Side(style="thin", color="D1D5DB"),
            bottom=Side(style="thin", color="D1D5DB"))
    ws.row_dimensions[r].height = height

def _row(ws, vals, even=True):
    ws.append(vals)
    r  = ws.max_row
    bg = PatternFill("solid", fgColor="F9FAFB" if even else "FFFFFF")
    for ci, _ in enumerate(vals, 1):
        c = ws.cell(row=r, column=ci)
        c.fill      = bg
        c.font      = Font(name="Calibri", size=10, color="1E293B")
        c.alignment = Alignment(vertical="center", wrap_text=(ci in [2,3,5]))
        c.border    = Border(
            left=Side(style="thin", color="E5E7EB"),
            right=Side(style="thin", color="E5E7EB"),
            bottom=Side(style="thin", color="E5E7EB"))
    ws.row_dimensions[r].height = 16

tb = openpyxl.Workbook()

# Lookups por EID para la hoja de artículos (todo por afiliación, sin lista de docentes)
eid_issn = df.drop_duplicates("EID").set_index("EID")["ISSN"].fillna("").astype(str).to_dict()

def _write_articulos_sheet(ws, sp, q_col, metric_label, fill_hex):
    """Write an Artículos sheet using sp (school_papers) and the given quartile column."""
    _hdr(ws, ["EID","Año","Tipo","Título","Revista","ISSN","Cuartil",metric_label,"Citas","Autores UTB"],
         fill_hex, height=26)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 55
    ws.column_dimensions["E"].width = 38
    ws.column_dimensions["F"].width = 12
    ws.column_dimensions["G"].width = 8
    ws.column_dimensions["H"].width = 9
    ws.column_dimensions["I"].width = 8
    ws.column_dimensions["J"].width = 50
    seen = set()
    for i, (_, rr) in enumerate(sp.drop_duplicates("EID").sort_values(["Year","EID"]).iterrows()):
        eid = rr["EID"]
        if eid in seen: continue
        seen.add(eid)
        _iss = eid_issn.get(eid,"")
        if metric_label == "SJR":
            metric_val = get_quartile(_iss).get("sjr","") or ""
        else:
            metric_val = get_quartile_cs(_iss).get("citescore","") or ""
        _row(ws, [
            eid,
            int(rr["Year"]) if pd.notna(rr["Year"]) else "",
            rr.get("doc_type3",""),
            str(eid_title_full.get(eid,""))[:200],
            str(eid_source_title.get(eid,""))[:120],
            _iss[:20],
            rr.get(q_col,"No Q"),
            metric_val,
            int(eid_cited_by.get(eid,0)),
            "; ".join(eid_utb_authors_impact.get(eid,[]))[:200],
        ], even=(i%2==0))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{ws.max_row}"

def _write_resumen_anio_sheet(ws, sp, fill_hex):
    """Write Resumen por año using the quartile column in sp."""
    _hdr(ws, ["Año","Total docs","Artículos","Conferencias","Reviews","Otros",
               "Arts Q1","Arts Q2","Arts Q3","Arts Q4","Arts No Q","% Q1","% Q1+Q2"],
         fill_hex, height=28)
    for ci, w in enumerate([8,10,10,12,10,8,9,9,9,9,10,8,9],1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    for i, row in enumerate(timeline):
        y   = row["year"]
        sub = sp[sp["Year"]==int(y)]
        art = sub[sub["doc_type3"]=="Article"]
        q1  = int(art[art["quartile"]=="Q1"]["EID"].nunique())
        q2  = int(art[art["quartile"]=="Q2"]["EID"].nunique())
        q3  = int(art[art["quartile"]=="Q3"]["EID"].nunique())
        q4  = int(art[art["quartile"]=="Q4"]["EID"].nunique())
        nq  = int(art[art["quartile"]=="No Q"]["EID"].nunique())
        has = q1+q2+q3+q4
        _row(ws, [
            y, row["total"], row["Article"], row["Conference"],
            row["Review"], row["Other"],
            q1, q2, q3, q4, nq,
            f"{round(q1/has*100,1)}%" if has else "—",
            f"{round((q1+q2)/has*100,1)}%" if has else "—",
        ], even=(i%2==0))
    ws.freeze_panes = "A2"

# Prepare a CS-renamed copy of school_papers for the "Resumen por año (CS)" sheet
school_papers_cs = _use_cs(school_papers.copy())

# ── Sheet 1: Artículos UTB (SJR) ─────────────────────────────────────────────
ws1 = tb.active
ws1.title = "Artículos UTB (SJR)"
_write_articulos_sheet(ws1, school_papers, "quartile", "SJR", "203888")

# ── Sheet 2: Artículos UTB (CS) ──────────────────────────────────────────────
ws1cs = tb.create_sheet("Artículos UTB (CS)")
_write_articulos_sheet(ws1cs, school_papers, "quartile_cs", "CiteScore", "518DDD")

# ── Sheet 3: Resumen por año (SJR) ───────────────────────────────────────────
ws2 = tb.create_sheet("Resumen por año (SJR)")
_write_resumen_anio_sheet(ws2, school_papers, "203888")

# ── Sheet 4: Resumen por año (CS) ────────────────────────────────────────────
ws2cs = tb.create_sheet("Resumen por año (CS)")
_write_resumen_anio_sheet(ws2cs, school_papers_cs, "518DDD")

tables_path = OUT_DIR / "tables.xlsx"
tb.save(tables_path)
tables_kb = tables_path.stat().st_size // 1024
print(f"✅  Tables Excel → {tables_path}  ({tables_kb} KB)")
print(f"   Hojas: Artículos UTB (SJR/CS) · Resumen por año (SJR/CS)")

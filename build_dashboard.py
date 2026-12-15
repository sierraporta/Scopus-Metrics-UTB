#!/usr/bin/env python3
"""
build_dashboard.py
==================
Genera dos salidas a partir de exports de Scopus:

  1. index.html (PÚBLICO) — producción institucional de la UTB, medida por AFILIACIÓN.
     No depende de ninguna lista de docentes. Entradas:
       - scopus_export_<fecha>.csv  export por afiliación UTB (el más reciente)
       - scopus_auid_<fecha>.csv    (opcional) export por AU-ID de la planta; se une al anterior
                                    y recupera documentos con afiliación mal escrita
       - scimagojr 2025.csv y CiteScore 2025.xlsx para cuartiles y áreas
     Un documento es producción UTB si Scopus lo devolvió por afiliación UTB o si alguna
     afiliación del registro menciona a la UTB (tolera erratas; excluye "Simón Bolívar").

  2. docentes.html (se publica con tu push; GitHub Actions no la regenera) — H-index, CNA, IRC, pivot y categorías de
     categorías por H-index por docente. Requiere "Base de Datos Scopus 2025.xlsx" (lista de planta
     con ID de Scopus). Se omite con PUBLIC_BUILD=1 (p. ej. en GitHub Actions) o si falta la lista.
     También genera interno/autores_pivot_cuartiles.xlsx.

También escribe tables.xlsx (listado de documentos UTB y resúmenes por año).

Ejecutar desde la carpeta ScriptScopusDef:
    python3 build_dashboard.py              # genera todo (capa interna incluida)
    PUBLIC_BUILD=1 python3 build_dashboard.py   # solo la capa pública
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
# La capa de DOCENTES (H-index, rankings) necesita la lista de planta y es INTERNA.
# Con PUBLIC_BUILD=1 (p. ej. en GitHub Actions) o sin el archivo de planta, solo se genera
# la capa institucional (index.html), que depende únicamente de la afiliación.
HAS_ROSTER = FACULTY_XLSX.exists() and os.environ.get("PUBLIC_BUILD", "") != "1"
INTERNAL_DIR = BASE_DIR / "interno"   # salida de la capa de docentes (no se publica)

if SCOPUS_CSV is None:
    raise FileNotFoundError("No se encontró el export por afiliación: coloca un CSV en exports/utb/.")
print(f"📂  Export por afiliación (exports/utb): {SCOPUS_CSV.name}")
print(f"📂  Exports por AU-ID (exports/authors): {len(AUID_CSVS)} archivo(s)")
print(f"👥  Capa de docentes: {'ACTIVADA' if HAS_ROSTER else 'desactivada (build público o sin lista de planta)'}")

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
    parts = [p.strip() for p in str(entry).split(",", 2)]
    if len(parts) >= 2:
        return parts[0] + ", " + parts[1], parts[2] if len(parts) > 2 else ""
    return entry, ""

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
unique_utb = df[df["EID"].isin(utb_eids)][["EID","Year","doc_type3","ISSN","quartile"]
    if "quartile" in df.columns else ["EID","Year","doc_type3","ISSN"]].drop_duplicates("EID").copy()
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

# utb_q with both quartile columns
utb_q = school_papers[["EID","Year","doc_type3","quartile","quartile_cs"]].drop_duplicates("EID")

# Build area_papers (Scimago) and area_papers_cs (CiteScore)
def _build_area_papers(utq, eid_areas_map, q_col):
    rows = []
    for _, r in utq.iterrows():
        for area in eid_areas_map.get(r["EID"], ["Sin clasificar"]):
            rows.append({"EID":r["EID"],"Year":r["Year"],
                         "doc_type3":r["doc_type3"],"quartile":r[q_col],
                         "area":area})
    return (pd.DataFrame(rows) if rows
            else pd.DataFrame(columns=["EID","Year","doc_type3","quartile","area"]))

area_papers    = _build_area_papers(utb_q, eid_to_areas,    "quartile")
area_papers_cs = _build_area_papers(utb_q, eid_to_areas_cs, "quartile_cs")

years_list = sorted(df["Year"].unique().tolist())
year_sels  = ["ALL"] + [str(y) for y in years_list]
print(f"  Producción UTB (por afiliación): {inst_papers['EID'].nunique()} documentos únicos; "
      f"{utb_author_rows['author_id'].nunique()} autores con afiliación UTB")
if HAS_ROSTER:
    print(f"  Capa de docentes: {author_papers['EID'].nunique()} documentos UTB y "
          f"{author_papers_all['EID'].nunique()} (cualquier afiliación) de {author_papers_all['author_id'].nunique()} docentes")

# ─── AGGREGATION HELPERS ──────────────────────────────────────────────────────
def filter_year(df_in, ys):
    if ys == "ALL": return df_in
    return df_in[df_in["Year"] == int(ys)]

def _use_cs(df_in):
    """Return a copy with quartile_cs as the active 'quartile' column (for CiteScore mode)."""
    if "quartile_cs" not in df_in.columns:
        return df_in
    return df_in.drop(columns=["quartile"]).rename(columns={"quartile_cs":"quartile"})

def doc_type_counts(base):
    return {dt: int(base[base["doc_type3"]==dt]["EID"].nunique()) for dt in DOC_TYPES}

def quartile_counts(base):
    # Any doc (any type) whose ISSN matched Scimago gets its quartile counted
    return {q: int(base[base["quartile"]==q]["EID"].nunique()) for q in QUARTILES}

def kpis(base_ap, base_sp=None):
    n_docs    = int(base_ap["EID"].nunique())
    arts      = base_ap[base_ap["doc_type3"]=="Article"]
    n_arts    = int(arts["EID"].nunique())
    # Quality metrics: any doc whose ISSN matched Scimago (not just Articles)
    indexed   = base_ap[base_ap["quartile"]!="No Q"]
    q1        = int(indexed[indexed["quartile"]=="Q1"]["EID"].nunique())
    q1q2      = int(indexed[indexed["quartile"].isin(["Q1","Q2"])]["EID"].nunique())
    has_q     = int(indexed["EID"].nunique())
    avg_sjr   = round(float(indexed[indexed["sjr"]>0]["sjr"].mean()),3) if indexed[indexed["sjr"]>0].shape[0]>0 else 0
    pct_q1    = round(q1/has_q*100,1)   if has_q > 0 else 0
    pct_q1q2  = round(q1q2/has_q*100,1) if has_q > 0 else 0
    n_authors = int(utb_author_rows[utb_author_rows["EID"].isin(base_ap["EID"])]["author_id"].nunique())
    return dict(n_docs=n_docs, n_articles=n_arts, n_authors=n_authors,
                q1=q1, q1q2=q1q2, has_q=has_q,
                pct_q1=pct_q1, pct_q1q2=pct_q1q2, avg_sjr=avg_sjr)

def schools_data(base_ap, base_sp):
    tot = (base_sp[["EID","ESCUELA"]].drop_duplicates()
           .groupby("ESCUELA").size().reset_index(name="total")
           .sort_values("total", ascending=False))
    top = tot.head(TOP_SCHOOLS)["ESCUELA"].tolist()
    rows = []
    for esc in top:
        sub = base_sp[base_sp["ESCUELA"]==esc]
        art = sub[sub["doc_type3"]=="Article"]
        row = {"name": esc, "total": int(sub["EID"].nunique())}
        for dt in DOC_TYPES:
            row[dt] = int(sub[sub["doc_type3"]==dt]["EID"].nunique())
        # Quartile counts: any doc (any type) whose ISSN matched Scimago
        indexed = sub[sub["quartile"]!="No Q"]
        for q in ["Q1","Q2","Q3","Q4"]:
            row[q] = int(indexed[indexed["quartile"]==q]["EID"].nunique())
        row["No Q"] = int(sub[sub["quartile"]=="No Q"]["EID"].nunique())
        has_q = sum(row[q] for q in ["Q1","Q2","Q3","Q4"])
        row["pct_q1"] = round(row["Q1"]/has_q*100, 1) if has_q > 0 else 0
        rows.append(row)
    return rows

def authors_data(base_ap, ap_all=None):
    """base_ap = papers con afiliación UTB (producción). ap_all = todos los papers de la
    planta, cualquier afiliación: se usa SOLO para H-index, CNA e IRC."""
    if ap_all is None: ap_all = base_ap
    CURR_YEAR = pd.Timestamp.now().year
    # Pre-compute IRC median cites per (year, doc_type3) across the corpus (todas las afiliaciones)
    _sp_uniq = ap_all.drop_duplicates("EID")[["EID","Year","doc_type3"]].copy()
    _sp_uniq["cites"] = _sp_uniq["EID"].map(lambda e: int(eid_cited_by.get(e, 0)))
    _irc_med = (_sp_uniq.groupby(["Year","doc_type3"])["cites"]
                .median().to_dict())   # (year, doc_type3) → float
    tot = (base_ap.drop_duplicates(["EID","author_id"])
           .groupby(["author_id","DOCENTE","ESCUELA"])["EID"].nunique()
           .reset_index(name="total")
           .sort_values("total", ascending=False)
           .head(TOP_AUTHORS))
    rows = []
    for _, r in tot.iterrows():
        sub     = base_ap[base_ap["author_id"]==r["author_id"]].drop_duplicates("EID")
        indexed = sub[sub["quartile"]!="No Q"]  # any type with Scimago match
        row = {"name": r["DOCENTE"], "school": r["ESCUELA"],
               "scopus_id": r["author_id"], "total": int(r["total"])}
        for dt in DOC_TYPES:
            row[dt] = int(sub[sub["doc_type3"]==dt].shape[0])
        for q in ["Q1","Q2","Q3","Q4"]:
            row[q] = int(indexed[indexed["quartile"]==q].shape[0])
        row["No Q"] = int(sub[sub["quartile"]=="No Q"].shape[0])
        has_q = sum(row[q] for q in ["Q1","Q2","Q3","Q4"])
        row["pct_q1"] = round(row["Q1"]/has_q*100,1) if has_q>0 else 0
        # H-index: ALL papers (any type/quartile) sorted by citations desc
        # (same convention as Scopus / Investigaciones: includes conference papers and No Q)
        sub_all = ap_all[ap_all["author_id"]==r["author_id"]].drop_duplicates("EID")
        row["total_all"] = int(sub_all.shape[0])
        all_eids = sub_all["EID"].unique()
        cites_s = sorted([int(eid_cited_by.get(e,0)) for e in all_eids], reverse=True)
        row["h_index"] = sum(1 for i,c in enumerate(cites_s,1) if c>=i)
        # CNA: promedio de citas / (año_actual - año_pub + 1)
        # IRC: promedio de citas / mediana(citas mismo año+tipo en el corpus)
        cna_vals, irc_vals = [], []
        for _, pr in sub_all.iterrows():
            eid   = pr["EID"]
            yr    = int(pr["Year"]) if pd.notna(pr.get("Year")) else CURR_YEAR
            dt3   = pr.get("doc_type3", "")
            cites = int(eid_cited_by.get(eid, 0))
            age   = max(1, CURR_YEAR - yr + 1)
            cna_vals.append(cites / age)
            med = _irc_med.get((yr, dt3), 1.0)
            irc_vals.append(cites / max(1.0, float(med)))
        row["cna"] = round(float(np.mean(cna_vals)), 3) if cna_vals else 0.0
        row["irc"] = round(float(np.mean(irc_vals)), 3) if irc_vals else 0.0
        rows.append(row)
    return rows

def pairs_data(base_ap):
    pfac = base_ap[["EID","Year","author_id"]].drop_duplicates()
    pair_rows = []
    for eid, g in pfac.groupby("EID"):
        ids = sorted(set(g["author_id"].astype(str).tolist()))
        if len(ids) < 2: continue
        for a, b in combinations(ids, 2):
            pair_rows.append((a, b, eid))
    if not pair_rows:
        return []
    pairdf = pd.DataFrame(pair_rows, columns=["a","b","EID"])
    counts = (pairdf.groupby(["a","b"])
              .agg(n=("EID","nunique"))
              .reset_index()
              .sort_values("n", ascending=False)
              .head(TOP_PAIRS))
    rows = []
    for _, r in counts.iterrows():
        na = name_map.get(r["a"], r["a"])
        nb = name_map.get(r["b"], r["b"])
        rows.append({"pair": f"{na} — {nb}", "a": na, "b": nb, "n": int(r["n"])})
    return rows

def areas_data(area_sub):
    """Top areas by article count, with quartile breakdown. Each paper can appear in multiple areas."""
    art_sub = area_sub[area_sub["doc_type3"] == "Article"]
    if art_sub.empty:
        return []
    tot = (art_sub.groupby("area")["EID"].nunique()
           .reset_index(name="total")
           .sort_values("total", ascending=False)
           .head(TOP_AREAS))
    rows = []
    for _, r in tot.iterrows():
        sub = art_sub[art_sub["area"] == r["area"]]
        row = {"name": r["area"], "total": int(r["total"])}
        for q in QUARTILES:
            row[q] = int(sub[sub["quartile"]==q]["EID"].nunique())
        has_q = sum(row[q] for q in ["Q1","Q2","Q3","Q4"])
        row["pct_q1"] = round(row["Q1"] / has_q * 100, 1) if has_q > 0 else 0
        rows.append(row)
    return rows

def areas_by_school_data(area_sub, sp_sub, n=10):
    """Top N areas broken down by school (% within each school's total papers)."""
    art_sub = area_sub[area_sub["doc_type3"] == "Article"]
    if art_sub.empty or sp_sub.empty:
        return {"top_areas": [], "schools": [], "data": {}}
    eid_school = sp_sub[["EID","ESCUELA"]].drop_duplicates()
    joined = art_sub.merge(eid_school, on="EID", how="left").dropna(subset=["ESCUELA"])
    if joined.empty:
        return {"top_areas": [], "schools": [], "data": {}}
    top_areas = (joined.groupby("area")["EID"].nunique()
                 .sort_values(ascending=False).head(n).index.tolist())
    schools = sorted(sp_sub["ESCUELA"].unique().tolist())
    data = {}
    for sch in schools:
        sch_art = joined[joined["ESCUELA"] == sch]
        sch_total = max(int(sch_art["EID"].nunique()), 1)  # total articles in top areas (avoid /0)
        data[sch] = {
            "total": sch_total,
            "areas": {area: round(int(sch_art[sch_art["area"]==area]["EID"].nunique()) / sch_total * 100, 1)
                      for area in top_areas}
        }
    return {"top_areas": top_areas, "schools": schools, "data": data}

def top_papers_data(sp_sub, n=15):
    """Top N papers by citation count with metadata."""
    rows = []
    for _, r in sp_sub.drop_duplicates("EID").iterrows():
        eid = r["EID"]
        rows.append({
            "title":       str(eid_title_full.get(eid,""))[:140],
            "source":      str(eid_source_title.get(eid,""))[:70],
            "year":        int(r["Year"]) if pd.notna(r.get("Year")) else 0,
            "quartile":    r.get("quartile","No Q"),
            "sjr":         float(r.get("sjr") or 0),
            "cited_by":    int(eid_cited_by.get(eid,0)),
            "authors_utb": "; ".join(eid_utb_authors_impact.get(eid,[]))[:120],
            "doi":         eid_doi.get(eid,""),
        })
    rows.sort(key=lambda x: x["cited_by"], reverse=True)
    return [r for r in rows[:n] if r["cited_by"] > 0] or rows[:n]

def top_journals_data(sp_sub, n=15):
    """Top N journals by paper count, with per-quartile breakdown."""
    rows = []
    for _, r in sp_sub.drop_duplicates("EID").iterrows():
        eid = r["EID"]
        src = str(eid_source_title.get(eid,"")) or "Sin fuente"
        rows.append({"source": src, "quartile": r.get("quartile","No Q"),
                     "cited_by": int(eid_cited_by.get(eid,0))})
    if not rows: return []
    jdf = pd.DataFrame(rows)
    grp = (jdf.groupby("source")
           .agg(total=("source","count"), cited_by_sum=("cited_by","sum"))
           .reset_index().sort_values("total", ascending=False).head(n))
    result = []
    for _, jr in grp.iterrows():
        src = jr["source"]
        sub = jdf[jdf["source"]==src]
        row = {"name": src[:65], "total": int(jr["total"]),
               "cited_by": int(jr["cited_by_sum"])}
        for q in ["Q1","Q2","Q3","Q4","No Q"]:
            row[q] = int((sub["quartile"]==q).sum())
        result.append(row)
    return result

def citations_by_q_data(sp_sub):
    """Total citations per quartile bucket."""
    result = {q: 0 for q in ["Q1","Q2","Q3","Q4","No Q"]}
    for _, r in sp_sub.drop_duplicates("EID").iterrows():
        cb = int(eid_cited_by.get(r["EID"],0))
        q  = r.get("quartile","No Q")
        result[q] = result.get(q,0) + cb
    result["total"] = sum(result.values())
    return result

def impact_kpis_data(sp_sub):
    """KPIs: total citations, avg, top paper."""
    cited = [(r["EID"], int(eid_cited_by.get(r["EID"],0)))
             for _, r in sp_sub.drop_duplicates("EID").iterrows()]
    cited.sort(key=lambda x: x[1], reverse=True)
    total = sum(c for _,c in cited)
    n     = len(cited)
    top_eid, top_cb = cited[0] if cited else ("",0)
    return {
        "total_citations":  total,
        "avg_citations":    round(total/n, 1) if n else 0,
        "top_paper_title":  str(eid_title_full.get(top_eid,""))[:90],
        "top_paper_cited":  top_cb,
        "n_papers":         n,
    }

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

def build_papers_index(q_col="quartile", ap_src=None, area_pap_src=None):
    """Build paper-detail lookup tables for rich HTML tooltips.

    Structure: {id: {"ALL": [...], "2022": [...], "2023": [...], ...}}
    q_col selects which quartile column to use for sorting/labelling.
    """
    eid_info = (df[["EID","Title","Source title","DOI"]]
                .drop_duplicates("EID")
                .set_index("EID"))
    Q_PRIO = {"Q1":0,"Q2":1,"Q3":2,"Q4":3,"No Q":4}

    if area_pap_src is None: area_pap_src = area_papers

    def _rows(grp, cap):
        out = []
        for _, r in grp.head(cap).iterrows():
            t = str(r.get("Title","") or "").strip()
            if len(t) > 120: t = t[:117] + "…"
            doi_raw = str(r.get("DOI","") or "").strip()
            doi = doi_raw if doi_raw not in ("nan","") else ""
            out.append({"t":t,
                        "j":str(r.get("Source title","") or "").strip(),
                        "y":int(r["Year"]),
                        "q":str(r["quartile"]),
                        "d":doi})
        return out

    # ── papers_by_author ─────────────────────────────────────────
    papers_by_author = {}
    if ap_src is not None and len(ap_src):
        ap = ap_src.drop_duplicates(["EID","author_id"]).copy()
        if q_col != "quartile" and q_col in ap.columns:
            ap = ap.drop(columns=["quartile"]).rename(columns={q_col:"quartile"})
        ap = ap.join(eid_info, on="EID", how="left")
        ap["_q"] = ap["quartile"].map(Q_PRIO).fillna(4)
        for aid, grp in ap.groupby("author_id"):
            slot = {"ALL": _rows(grp.sort_values(["_q","Year"],
                                                  ascending=[True,False]), 30)}
            for yr, ygrp in grp.groupby("Year"):
                slot[str(yr)] = _rows(ygrp.sort_values("_q"), 30)
            papers_by_author[str(aid)] = slot

    # ── papers_by_area ───────────────────────────────────────────
    area_pap = area_pap_src.drop_duplicates(["EID","area"]).copy()
    area_pap = area_pap.join(eid_info, on="EID", how="left")
    area_pap["_q"] = area_pap["quartile"].map(Q_PRIO).fillna(4)
    papers_by_area = {}
    for area_name, grp in area_pap.groupby("area"):
        slot = {"ALL": _rows(grp.sort_values(["_q","Year"],
                                              ascending=[True,False]), 20)}
        for yr, ygrp in grp.groupby("Year"):
            slot[str(yr)] = _rows(ygrp.sort_values("_q"), 20)
        papers_by_area[str(area_name)] = slot

    return papers_by_author, papers_by_area

# ─── BUILD TIMELINE (always all years, fixed) ─────────────────────────────────
print("Computing timeline aggregations...")
timeline = []
for y in years_list:
    sub = school_papers[school_papers["Year"]==y]
    row = {"year": str(y), "total": int(sub["EID"].nunique())}
    for dt in DOC_TYPES:
        row[dt] = int(sub[sub["doc_type3"]==dt]["EID"].nunique())
    timeline.append(row)

# Quartile trend: any doc with Scimago match (not just Articles)
q_trend    = []
q_trend_cs = []
for y in years_list:
    sub   = school_papers[school_papers["Year"]==y]
    sub_c = _use_cs(sub)
    row   = {"year":str(y),"total":int(sub[sub["quartile"]!="No Q"]["EID"].nunique())}
    row_c = {"year":str(y),"total":int(sub_c[sub_c["quartile"]!="No Q"]["EID"].nunique())}
    for q in QUARTILES:
        row[q]   = int(sub[sub["quartile"]==q]["EID"].nunique())
        row_c[q] = int(sub_c[sub_c["quartile"]==q]["EID"].nunique())
    q_trend.append(row)
    q_trend_cs.append(row_c)

# ─── BUILD BY-YEAR DATA (capa institucional: solo afiliación UTB) ─────────────
print("Computing per-year slices (Scimago + CiteScore)...")
by_year    = {}
by_year_cs = {}
for ys in year_sels:
    sp_sub      = filter_year(school_papers, ys)      # = inst_papers
    area_sub    = filter_year(area_papers,    ys)
    area_sub_cs = filter_year(area_papers_cs, ys)
    by_year[ys] = {
        "kpis":             kpis(sp_sub),
        "doc_types":        doc_type_counts(sp_sub),
        "quartiles":        quartile_counts(sp_sub),
        "areas":            areas_data(area_sub),
        "top_papers":       top_papers_data(sp_sub),
        "top_journals":     top_journals_data(sp_sub),
        "citations_by_q":   citations_by_q_data(sp_sub),
        "impact_kpis":      impact_kpis_data(sp_sub),
    }
    sp_cs = _use_cs(sp_sub)
    by_year_cs[ys] = {
        "kpis":             kpis(sp_cs),
        "doc_types":        doc_type_counts(sp_cs),
        "quartiles":        quartile_counts(sp_cs),
        "areas":            areas_data(area_sub_cs),
        "top_papers":       top_papers_data(sp_cs),
        "top_journals":     top_journals_data(sp_cs),
        "citations_by_q":   citations_by_q_data(sp_cs),
        "impact_kpis":      impact_kpis_data(sp_cs),
    }

# ─── FINAL PAYLOAD ────────────────────────────────────────────────────────────
payload = {
    "meta": {
        "updated":    actu,
        "start_year": START_YEAR,
        "years":      year_sels,
    },
    "timeline":       timeline,      # doc-type counts (source-independent)
    "quartile_trend": q_trend,       # Scimago
    "cs_q_trend":     q_trend_cs,    # CiteScore
    "by_year":        by_year,       # Scimago
    "cs_by_year":     by_year_cs,    # CiteScore
}

print("Building papers index for tooltips (áreas)...")
_, papers_by_area    = build_papers_index(q_col="quartile",    area_pap_src=area_papers)
_, papers_by_area_cs = build_papers_index(q_col="quartile_cs", area_pap_src=area_papers_cs)
payload["papers_by_area"]    = papers_by_area
payload["cs_papers_by_area"] = papers_by_area_cs
print(f"  Índice de áreas: {len(papers_by_area)} (Scimago), {len(papers_by_area_cs)} (CiteScore)")
print("Data payload ready.")

# ─── CAPA DE DOCENTES (INTERNA): pivot para Excel + payload de docentes.html ────
authors_pivot = authors_pivot_cs = []
payload_doc = None
if HAS_ROSTER:
    print("Building authors pivot (Scimago / CiteScore)...")
    authors_pivot    = authors_pivot_data(q_col="quartile")
    authors_pivot_cs = authors_pivot_data(q_col="quartile_cs")
    print(f"  Pivot: {len(authors_pivot)} docentes × {len(years_list)} años")

    # Todos los documentos de la planta (cualquier afiliación), con bandera de afiliación UTB
    _ap_all = author_papers_all.drop_duplicates(["EID","author_id"])
    _pap_u  = _ap_all.drop_duplicates("EID")
    _doc_papers = {}
    for _, _r in _pap_u.iterrows():
        _e = _r["EID"]
        _doc_papers[str(_e)] = {
            "y":  int(_r["Year"]), "ty": str(_r["doc_type3"]),
            "q":  str(_r["quartile"]), "qc": str(_r["quartile_cs"]),
            "c":  int(eid_cited_by.get(_e, 0)),
            "u":  1 if eid_utb_aff.get(_e, False) else 0,
            "t":  str(eid_title_full.get(_e, ""))[:160],
            "s":  str(eid_source_title.get(_e, ""))[:80],
            "d":  eid_doi.get(_e, ""),
        }
    _prof_eids = {}
    for _aid, _g in _ap_all.groupby("author_id"):
        _prof_eids[str(_aid)] = [str(x) for x in _g["EID"]]
    _profs = []
    for _, _fr in faculty_valid.iterrows():
        _aid = str(_fr["author_id"])
        if _aid in _prof_eids:
            _profs.append({"id": _aid, "name": _fr["DOCENTE"], "school": _fr["ESCUELA"]})
    _profs.sort(key=lambda x: x["name"])
    # Medianas de referencia para el IRC: (año|tipo) sobre los documentos de la planta, por modo de afiliación
    def _medians(frame):
        t = frame.copy(); t["c"] = t["EID"].map(lambda e: int(eid_cited_by.get(e, 0)))
        return {f"{int(y)}|{ty}": float(g["c"].median()) for (y, ty), g in t.groupby(["Year","doc_type3"])}
    _med = {"all": _medians(_pap_u),
            "utb": _medians(_pap_u[_pap_u["EID"].map(lambda e: bool(eid_utb_aff.get(e, False)))])}
    payload_doc = {"actu": str(actu), "start_year": START_YEAR, "cur_year": int(pd.Timestamp.now().year),
                   "years": [str(y) for y in years_list], "professors": _profs,
                   "papers": _doc_papers, "prof_papers": _prof_eids, "med": _med}
    print(f"  docentes.html payload: {len(_profs)} docentes, {len(_doc_papers)} documentos")

# ─── HTML TEMPLATE ────────────────────────────────────────────────────────────
DATA_JSON = json.dumps(payload, ensure_ascii=False, separators=(",",":"))

HTML = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>UTB Scopus Dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
/* ── RESET & BASE ─────────────────────────────────────────────── */
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
html{scroll-behavior:smooth;font-size:15px}
body{font-family:'Segoe UI',system-ui,-apple-system,Arial,sans-serif;
     background:#F0F4F9;color:#1E293B;-webkit-font-smoothing:antialiased}
/* ── HERO ─────────────────────────────────────────────────────── */
.hero{
  background:linear-gradient(140deg,#0B1A25 0%,#1C3448 38%,#2F4858 68%,#1E3040 100%);
  padding:52px 72px 76px;position:relative;overflow:hidden;color:#fff}
.hero::before{content:'';position:absolute;inset:0;pointer-events:none;
  background-image:url("data:image/svg+xml,%3Csvg width='40' height='40' viewBox='0 0 40 40' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='%23fff' fill-opacity='0.018'%3E%3Ccircle cx='20' cy='20' r='1.5'/%3E%3C/g%3E%3C/svg%3E")}
.hero::after{content:'';position:absolute;bottom:-80px;right:0;pointer-events:none;
  width:640px;height:420px;
  background:radial-gradient(ellipse at right bottom,rgba(242,100,25,.18) 0%,rgba(246,174,45,.10) 38%,transparent 68%)}
.hero-deco{position:absolute;right:0;top:0;bottom:0;width:58%;
  pointer-events:none;z-index:1;overflow:hidden}
.hero-deco svg{width:100%;height:100%;display:block}
.hero-inner{position:relative;z-index:2;max-width:1180px;margin:0 auto;
  display:flex;align-items:flex-start;justify-content:space-between;gap:32px;flex-wrap:wrap}
.hero-text{flex:1;min-width:280px}
.hero-badge{display:inline-flex;align-items:center;gap:7px;
  background:#F6AE2D;color:#1A2A35;
  border-radius:999px;padding:5px 16px;font-size:11.5px;font-weight:700;
  letter-spacing:.4px;margin-bottom:18px}
.hero-title{font-size:36px;font-weight:800;letter-spacing:-1px;line-height:1.1;margin-bottom:14px}
.hero-title span{color:#F6AE2D}
.hero-desc{font-size:13.5px;line-height:1.8;color:rgba(255,255,255,.75);max-width:620px}
.hero-desc strong{color:rgba(255,255,255,.95)}
/* Year / source filter in hero */
.year-filter-wrap{display:flex;flex-direction:column;align-items:flex-end;gap:6px;flex-shrink:0;padding-top:4px}
.year-filter-label{font-size:11px;font-weight:700;text-transform:uppercase;
  letter-spacing:.8px;color:rgba(246, 174, 45,.99)}
#yearFilter,#srcFilter{
  appearance:none;background:#2F4858 url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%2386BBD8' stroke-width='2.5'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E") no-repeat right 10px center;
  border:1.5px solid rgba(134,187,216,.4);border-radius:8px;
  color:#fff;font-size:14px;font-weight:600;padding:8px 36px 8px 14px;
  cursor:pointer;min-width:110px;transition:border-color .15s}
#yearFilter:hover,#srcFilter:hover{border-color:rgba(134,187,216,.75)}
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
.kpi-card:nth-child(1){--ac:#33658A;animation-delay:.04s}
.kpi-card:nth-child(2){--ac:#2F4858;animation-delay:.08s}
.kpi-card:nth-child(3){--ac:#2F4858;animation-delay:.12s}
.kpi-card:nth-child(4){--ac:#33658A;animation-delay:.16s}
.kpi-card:nth-child(5){--ac:#F26419;animation-delay:.20s}
.kpi-card:nth-child(6){--ac:#0891B2;animation-delay:.24s}
.kpi-lbl{font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.8px;
  color:#94A3B8;margin-bottom:5px}
.kpi-val{font-size:38px;font-weight:800;line-height:1;color:#0F172A}
.kpi-val.sm{font-size:26px}
.kpi-sub{font-size:10.5px;color:#94A3B8;margin-top:5px}
/* ── NAV BAR ──────────────────────────────────────────────────── */
.nav-bar{margin-top:24px;position:sticky;top:0;z-index:50;background:rgba(255,255,255,.92);
  backdrop-filter:blur(10px);border-bottom:1px solid #E2E8F0;
  box-shadow:0 2px 12px rgba(15,23,42,.06)}
.nav-inner{max-width:1180px;margin:0 auto;padding:0 60px;
  display:flex;gap:2px;overflow-x:auto;align-items:center;min-height:52px}
.nav-link{display:inline-flex;align-items:center;gap:5px;padding:6px 13px;font-size:10px;font-weight:600;
  color:#fff;text-decoration:none;white-space:nowrap;border-radius:20px;margin:0 2px;
  transition:opacity .15s,box-shadow .15s,transform .1s;letter-spacing:.1px;border:none;
  background:var(--nav-clr,#33658A);opacity:.68;}
.nav-link:hover{opacity:1;box-shadow:0 3px 12px rgba(0,0,0,.22);transform:translateY(-1px)}
.nav-link.active{opacity:1;box-shadow:0 3px 14px rgba(0,0,0,.25)}
/* ── SECTIONS ─────────────────────────────────────────────────── */
.section{padding:52px 72px;max-width:1180px;margin:0 auto}
.section-hd{margin-bottom:28px}
.section-eye{display:inline-flex;align-items:center;gap:5px;
  background:var(--sec-clr,#33658A);color:#fff;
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
.note-y{background:#FEFCE8;border-left:10px solid #F6AE2D;color:#78350F}
.note-b{background:#E8F3FA;border-left:10px solid #33658A;color:#2F4858}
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
.sec-divider-gems span:nth-child(1){background:#F6AE2D;opacity:.5}
.sec-divider-gems span:nth-child(2){background:#F26419;opacity:.7}
.sec-divider-gems span:nth-child(3){background:#F6AE2D;opacity:.5}
/* ── PIVOT TABLE ──────────────────────────────────────────────── */
.pivot-controls{display:flex;align-items:center;gap:14px;margin-bottom:18px;flex-wrap:wrap}
.pivot-controls label{font-size:12px;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:.5px}
.pivot-filter{appearance:none;padding:8px 36px 8px 14px;font-size:13px;font-weight:600;
  border:1.5px solid #E2E8F0;border-radius:8px;background:#fff url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10' viewBox='0 0 24 24' fill='none' stroke='%2394A3B8' stroke-width='2.5'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E") no-repeat right 10px center;
  color:#1E293B;cursor:pointer;transition:border-color .15s;font-family:inherit}
.pivot-filter:hover{border-color:#94A3B8}
.pivot-wrap{overflow-x:auto;border-radius:12px;border:1px solid #E2E8F0;
  box-shadow:0 2px 12px rgba(15,23,42,.06)}
.pivot-tbl{border-collapse:collapse;width:max-content;min-width:100%;font-size:12.5px}
.pivot-tbl th,.pivot-tbl td{padding:8px 11px;white-space:nowrap;
  border-bottom:1px solid #F1F5F9;border-right:1px solid #F1F5F9}
.pivot-tbl th{font-weight:700;color:#475569;background:#F8FAFC;
  position:sticky;top:0;z-index:2;text-align:center;font-size:11.5px}
.pivot-tbl thead tr:first-child th{top:0}
.pivot-tbl thead tr:nth-child(2) th{top:35px;border-top:2px solid #E2E8F0}
/* Sticky first 3 cols */
.c-fix-1{position:sticky!important;left:0;z-index:4!important;
  min-width:180px;max-width:180px;text-align:left!important}
.c-fix-2{position:sticky!important;left:180px;z-index:4!important;
  min-width:155px;max-width:155px;text-align:left!important;
  border-right:2px solid #E2E8F0!important}
.c-fix-3{position:sticky!important;left:335px;z-index:4!important;
  min-width:120px;max-width:120px;text-align:left!important}
.c-fix-4{position:sticky!important;left:455px;z-index:4!important;
  min-width:60px;max-width:60px;text-align:center!important;
  border-right:2px solid #E2E8F0!important}
.h-idx{color:#c47a10;font-weight:700}
.pivot-tbl thead .c-fix-1,.pivot-tbl thead .c-fix-2,.pivot-tbl thead .c-fix-3,.pivot-tbl thead .c-fix-4{z-index:6!important;background:#F8FAFC}
.pivot-tbl tbody tr:hover td{background:#F8FAFC}
.pivot-tbl tbody td{color:#334155;text-align:center}
.pivot-tbl tbody .c-fix-1,.pivot-tbl tbody .c-fix-2,.pivot-tbl tbody .c-fix-3,.pivot-tbl tbody .c-fix-4{
  background:#fff;color:#0F172A}
.pivot-tbl tbody .c-fix-1,.pivot-tbl tbody .c-fix-2{text-align:left}
/* School group header */
.school-hdr td{background:#E8F3FA!important;color:#2F4858;font-weight:700;
  font-size:12px;letter-spacing:.3px;border-top:2px solid #BFDBFE!important}
/* Cell colors */
.q1v{color:#2F4858;font-weight:700}
.q2v{color:#33658A;font-weight:600}
.q3v{color:#F6AE2D;font-weight:600}
.q4v{color:#F26419;font-weight:600}
.scv{color:#94A3B8;font-weight:500}
.zerv{color:#E2E8F0}
.tot-art{color:#33658A;font-weight:700}
.tot-doc{color:#0891B2;font-weight:600}
/* Year group separator */
.yr-sep{border-left:2px solid #E2E8F0!important}
/* Pivot stat row */
.pivot-stat{font-size:12px;color:#64748B;margin-top:10px;text-align:right}
/* ── DARK MODE ─────────────────────────────────────────────────── */
[data-theme="dark"]{color-scheme:dark}
[data-theme="dark"] body{background:#0F172A;color:#E2E8F0}
[data-theme="dark"] .card{background:#1E293B;border-color:rgba(255,255,255,.06);
  box-shadow:0 3px 20px rgba(0,0,0,.4)}
[data-theme="dark"] .card:hover{box-shadow:0 10px 40px rgba(0,0,0,.55)}
[data-theme="dark"] .nav-bar{background:rgba(15,23,42,.96);border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .nav-link{color:#fff;opacity:.6}
[data-theme="dark"] .nav-link:hover{opacity:1;color:#fff}
[data-theme="dark"] .nav-link.active{opacity:1;color:#fff}
[data-theme="dark"] .kpi-card{background:#1E293B;box-shadow:0 6px 28px rgba(0,0,0,.35)}
[data-theme="dark"] .kpi-body{background:#1E293B}
[data-theme="dark"] .kpi-stripe-lbl{color:rgba(255,255,255,.9)}
[data-theme="dark"] .kpi-val{color:#F1F5F9}
[data-theme="dark"] .kpi-sub{color:#94A3B8}
[data-theme="dark"] .kpi-lbl{color:#94A3B8}
[data-theme="dark"] .section-title{color:#F1F5F9}
[data-theme="dark"] .section-sub{color:#94A3B8}
[data-theme="dark"] .section-eye:not([style*="color:#2F4858"]){color:#fff}
[data-theme="dark"] .card-title{color:#E2E8F0}
[data-theme="dark"] .card-note{background:#0F172A;color:#64748B}
[data-theme="dark"] .note-y{background:#2D1D02;border-color:#F6AE2D;color:#FDE68A}
[data-theme="dark"] .note-b{background:#0D1E2C;border-color:#33658A;color:#BAE6FD}
[data-theme="dark"] .note-s{background:#1E293B;border-color:#475569;color:#94A3B8}
[data-theme="dark"] hr.div{border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .pivot-wrap{border-color:rgba(255,255,255,.08)}
[data-theme="dark"] .pivot-tbl th{background:#1E293B;color:#94A3B8}
[data-theme="dark"] .pivot-tbl th,[data-theme="dark"] .pivot-tbl td{border-color:rgba(255,255,255,.06)}
[data-theme="dark"] .pivot-tbl thead .c-fix-1,[data-theme="dark"] .pivot-tbl thead .c-fix-2,[data-theme="dark"] .pivot-tbl thead .c-fix-3,[data-theme="dark"] .pivot-tbl thead .c-fix-4{background:#1E293B}
[data-theme="dark"] .pivot-tbl tbody .c-fix-1,[data-theme="dark"] .pivot-tbl tbody .c-fix-2,[data-theme="dark"] .pivot-tbl tbody .c-fix-3,[data-theme="dark"] .pivot-tbl tbody .c-fix-4{background:#0F172A}
[data-theme="dark"] .pivot-tbl tbody td{color:#94A3B8}
[data-theme="dark"] .pivot-tbl tbody tr:hover td{background:#1E293B}
[data-theme="dark"] .school-hdr td{background:#0D1E2C!important;color:#93C5FD;border-color:#2F4858!important}
[data-theme="dark"] .pivot-filter{background-color:#1E293B;border-color:#334155;color:#E2E8F0}
[data-theme="dark"] .zerv{color:#334155}
/* ── THEME TOGGLE SWITCH ───────────────────────────────────────── */
.theme-btn{
  margin-left:auto;padding:6px 12px 6px 10px;
  background:#F8FAFC;border:1.5px solid #E2E8F0;border-radius:20px;
  cursor:pointer;color:#64748B;display:flex;align-items:center;gap:9px;
  transition:border-color .2s,background .2s,box-shadow .2s;flex-shrink:0;
  font-family:inherit;align-self:center;font-size:13px;font-weight:600}
.theme-btn:hover{border-color:#93C5FD;background:#E8F3FA;box-shadow:0 2px 10px rgba(37,99,235,.1)}
.theme-track{display:inline-block;width:34px;height:19px;background:#86BBD8;
  border-radius:10px;position:relative;transition:background .25s;flex-shrink:0}
.theme-thumb{position:absolute;top:2.5px;left:2.5px;width:14px;height:14px;
  background:#fff;border-radius:50%;transition:transform .25s cubic-bezier(.4,0,.2,1);
  box-shadow:0 1px 4px rgba(0,0,0,.18)}
[data-theme="dark"] .theme-btn{border-color:#334155;color:#94A3B8;background:#1E293B}
[data-theme="dark"] .theme-btn:hover{border-color:#33658A;background:#0D1E2C;box-shadow:0 2px 10px rgba(59,130,246,.15)}
[data-theme="dark"] .theme-track{background:#33658A}
[data-theme="dark"] .theme-thumb{transform:translateX(15px)}
/* ── KPI ICON ─────────────────────────────────────────────────── */
.kpi-icon{display:flex;align-items:center;opacity:.92;transition:transform .2s}
.kpi-card:hover .kpi-icon{transform:scale(1.12)}
/* ── BACK TO TOP ──────────────────────────────────────────────── */
.back-top{
  position:fixed;bottom:28px;right:28px;width:44px;height:44px;
  border-radius:50%;background:#2F4858;color:#fff;border:none;
  font-size:18px;font-weight:800;cursor:pointer;
  box-shadow:0 4px 20px rgba(29,78,216,.35);
  opacity:0;transform:translateY(10px);
  transition:opacity .22s,transform .22s,background .15s;
  z-index:999;display:flex;align-items:center;justify-content:center}
.back-top.visible{opacity:1;transform:translateY(0)}
.back-top:hover{background:#1E40AF;box-shadow:0 6px 28px rgba(29,78,216,.45)}
[data-theme="dark"] .back-top{background:#33658A;box-shadow:0 4px 20px rgba(59,130,246,.35)}
[data-theme="dark"] .back-top:hover{background:#33658A}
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
.tt-q.Q1{background:#2F4858}.tt-q.Q2{background:#33658A}
.tt-q.Q3{background:#F6AE2D}.tt-q.Q4{background:#F26419}
.tt-q.NoQ{background:#94A3B8}
.tt-title{font-size:9.5px;color:#1e293b;line-height:1.4}
.tt-jrnl{font-size:8.5px;color:#64748B;margin-top:1px}
.tt-more{text-align:center;color:#94A3B8;font-size:8.5px;padding-top:5px}
[data-theme="dark"] .ch-tt{background:#1E293B;border-color:#334155;color:#86BBD8}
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
        <stop offset='0%' stop-color='#F6AE2D' stop-opacity='0.20'/>
        <stop offset='100%' stop-color='#F6AE2D' stop-opacity='0'/>
      </radialGradient>
      <radialGradient id='hg2' cx='80%' cy='65%' r='24%'>
        <stop offset='0%' stop-color='#F26419' stop-opacity='0.15'/>
        <stop offset='100%' stop-color='#F26419' stop-opacity='0'/>
      </radialGradient>
    </defs>
    <rect x='0' y='0' width='620' height='380' fill='url(#hg1)'/>
    <rect x='0' y='0' width='620' height='380' fill='url(#hg2)'/>
    <!-- Globe/knowledge arcs (honey bronze) -->
    <circle cx='490' cy='220' r='222' fill='none' stroke='#F6AE2D' stroke-width='1.2' opacity='0.12'/>
    <circle cx='490' cy='220' r='172' fill='none' stroke='#F6AE2D' stroke-width='0.8' opacity='0.10'/>
    <circle cx='490' cy='220' r='122' fill='none' stroke='#F6AE2D' stroke-width='0.7' opacity='0.11'/>
    <circle cx='490' cy='220' r='74' fill='#F6AE2D' opacity='0.08'/>
    <circle cx='490' cy='220' r='38' fill='#F6AE2D' opacity='0.14'/>
    <!-- Globe latitude/longitude grid (sky blue) -->
    <ellipse cx='490' cy='220' rx='122' ry='30' fill='none' stroke='#86BBD8' stroke-width='0.6' opacity='0.20'/>
    <ellipse cx='490' cy='220' rx='122' ry='72' fill='none' stroke='#86BBD8' stroke-width='0.5' opacity='0.15'/>
    <ellipse cx='490' cy='220' rx='122' ry='110' fill='none' stroke='#86BBD8' stroke-width='0.4' opacity='0.10'/>
    <line x1='490' y1='98' x2='490' y2='342' stroke='#86BBD8' stroke-width='0.6' opacity='0.16'/>
    <line x1='368' y1='220' x2='612' y2='220' stroke='#86BBD8' stroke-width='0.6' opacity='0.16'/>
    <!-- Bar chart silhouette (bottom-left accent) -->
    <rect x='28' y='272' width='18' height='88' fill='#F26419' opacity='0.28' rx='2'/>
    <rect x='53' y='244' width='18' height='116' fill='#F26419' opacity='0.35' rx='2'/>
    <rect x='78' y='210' width='18' height='150' fill='#F26419' opacity='0.41' rx='2'/>
    <rect x='103' y='180' width='18' height='180' fill='#F6AE2D' opacity='0.33' rx='2'/>
    <rect x='128' y='217' width='18' height='143' fill='#F26419' opacity='0.28' rx='2'/>
    <rect x='153' y='254' width='18' height='106' fill='#F26419' opacity='0.23' rx='2'/>
    <!-- Citation network — hub node -->
    <circle cx='280' cy='118' r='9' fill='#86BBD8' opacity='0.72'/>
    <circle cx='280' cy='118' r='18' fill='none' stroke='#86BBD8' stroke-width='1' opacity='0.28'/>
    <!-- Satellite nodes -->
    <circle cx='222' cy='76'  r='5.5' fill='#86BBD8' opacity='0.58'/>
    <circle cx='336' cy='72'  r='5'   fill='#86BBD8' opacity='0.52'/>
    <circle cx='364' cy='132' r='4.5' fill='#86BBD8' opacity='0.48'/>
    <circle cx='320' cy='178' r='5'   fill='#86BBD8' opacity='0.52'/>
    <circle cx='228' cy='170' r='4'   fill='#86BBD8' opacity='0.48'/>
    <circle cx='186' cy='118' r='4'   fill='#86BBD8' opacity='0.44'/>
    <!-- Peripheral nodes -->
    <circle cx='195' cy='52'  r='3'   fill='#F6AE2D' opacity='0.50'/>
    <circle cx='383' cy='62'  r='3'   fill='#F26419' opacity='0.45'/>
    <circle cx='407' cy='160' r='3.5' fill='#86BBD8' opacity='0.38'/>
    <circle cx='347' cy='210' r='3'   fill='#F6AE2D' opacity='0.44'/>
    <circle cx='170' cy='182' r='3'   fill='#86BBD8' opacity='0.38'/>
    <circle cx='148' cy='96'  r='2.5' fill='#86BBD8' opacity='0.34'/>
    <!-- Hub edges -->
    <line x1='280' y1='118' x2='222' y2='76'  stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='336' y2='72'  stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='364' y2='132' stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='320' y2='178' stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='228' y2='170' stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <line x1='280' y1='118' x2='186' y2='118' stroke='#86BBD8' stroke-width='0.9' opacity='0.26'/>
    <!-- Peripheral edges -->
    <line x1='222' y1='76'  x2='195' y2='52'  stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='222' y1='76'  x2='148' y2='96'  stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='336' y1='72'  x2='383' y2='62'  stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='364' y1='132' x2='407' y2='160' stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='320' y1='178' x2='347' y2='210' stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='228' y1='170' x2='170' y2='182' stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <line x1='186' y1='118' x2='148' y2='96'  stroke='#86BBD8' stroke-width='0.6' opacity='0.18'/>
    <!-- Rising trend line (dashed honey bronze) -->
    <polyline points='28,342 94,306 168,264 252,220 358,180 464,146 570,112'
      fill='none' stroke='#F6AE2D' stroke-width='1.5' opacity='0.20' stroke-dasharray='5,8'/>
    <!-- Scatter publication dots -->
    <circle cx='64'  cy='180' r='2'   fill='#86BBD8' opacity='0.22'/>
    <circle cx='100' cy='154' r='1.5' fill='#86BBD8' opacity='0.18'/>
    <circle cx='132' cy='134' r='2'   fill='#86BBD8' opacity='0.18'/>
    <circle cx='430' cy='86'  r='2'   fill='#F6AE2D' opacity='0.24'/>
    <circle cx='460' cy='56'  r='1.5' fill='#86BBD8' opacity='0.18'/>
    <circle cx='538' cy='90'  r='2'   fill='#F26419' opacity='0.20'/>
    <circle cx='570' cy='58'  r='1.5' fill='#86BBD8' opacity='0.18'/>
    <circle cx='594' cy='150' r='2'   fill='#86BBD8' opacity='0.18'/>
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
        Un documento cuenta como producción UTB cuando alguna de sus afiliaciones registradas en Scopus menciona a la UTB, sin depender de ninguna lista de profesores. Los indicadores por docente (H-index, CNA, IRC) están en la página <a href="docentes.html" style="color:#fff;font-weight:700">Docentes</a>.
      </p>
    </div>
    <div class="year-filter-wrap">
      <span class="year-filter-label">Filtro de año</span>
      <select id="yearFilter"></select>
    </div>
    <div class="year-filter-wrap">
      <span class="year-filter-label">Clasificador</span>
      <select id="srcFilter" onchange="setSource(this.value)">
        <option value="scimago">Scimago JR 2025</option>
        <option value="scopus">CiteScore 2025</option>
      </select>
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
    <a class="nav-link active" href="#sec-prod" style="--nav-clr:#33658A"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='1' y='11' width='3' height='4' rx='0.5'/><rect x='6.5' y='7' width='3' height='8' rx='0.5'/><rect x='12' y='3' width='3' height='12' rx='0.5'/></svg> Producción</a>
    <a class="nav-link" href="#sec-calidad" style="--nav-clr:#2F4858" id="nav-calidad"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M8 1 15 4v5c0 4-3.1 6.4-7 7-3.9-.6-7-3-7-7V4z'/></svg> Calidad</a>
    <a class="nav-link" href="#sec-areas" style="--nav-clr:#F6AE2D"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='1' y='1' width='6' height='6' rx='1'/><rect x='9' y='1' width='6' height='6' rx='1'/><rect x='1' y='9' width='6' height='6' rx='1'/><rect x='9' y='9' width='6' height='6' rx='1'/></svg> Áreas</a>
    <a class="nav-link" href="#sec-impact" style="--nav-clr:#F26419"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><path d='M9 1 3 9h5l-1 6 7-9H9z'/></svg> Impacto</a>
    <a class="nav-link" href="#sec-metodo" style="--nav-clr:#86BBD8"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><rect x='2' y='1' width='12' height='14' rx='1'/><rect x='4' y='5' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='8' width='8' height='1.5' rx='0.5' fill='white'/><rect x='4' y='11' width='5' height='1.5' rx='0.5' fill='white'/></svg> Metodología</a>
    <a class="nav-link" href="docentes.html" style="--nav-clr:#2F4858"><svg width='14' height='14' viewBox='0 0 16 16' fill='currentColor' aria-hidden='true'><circle cx='8' cy='5' r='3'/><path d='M2 15c0-3.3 2.7-5.5 6-5.5s6 2.2 6 5.5z'/></svg> Docentes ↗</a>
    <button class="theme-btn" id="themeBtn" onclick="toggleTheme()" title="Cambiar tema">
      <span class="theme-track"><span class="theme-thumb"></span></span>
      <span id="themeLbl">🌙 Oscuro</span>
    </button>
  </div>
</nav>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 1: PRODUCCIÓN GENERAL                                 -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-prod">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#33658A">Producción científica</div>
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
      <span><span class="card-dot" style="background:#33658A"></span>
        <span class="card-title">Documentos por año — apilado por tipo</span></span>
      <span class="card-hd-right">
        <span class="card-note">Serie completa</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:250px"><canvas id="c-timeline"></canvas></div>
  </div>

  <div class="grid-2">
    <div class="card">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#33658A"></span>
          <span class="card-title">Composición por tipo</span></span>
        <span class="card-note" id="lbl-donut-type">ALL</span>
      </div>
      <div class="chart-wrap" style="height:200px"><canvas id="c-type-donut"></canvas></div>
    </div>
    <div class="card">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#2F4858"></span>
          <span class="card-title">Artículos en Q1 y Q2</span></span>
        <span class="card-note" id="lbl-q1q2-mini">ALL</span>
      </div>
      <div class="chart-wrap" style="height:200px"><canvas id="c-q1q2-mini"></canvas></div>
    </div>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 2: CALIDAD (SCIMAGO)                                  -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-calidad">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#2F4858">Calidad de revistas</div>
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
      <span><span class="card-dot" style="background:#2F4858"></span>
        <span class="card-title">Evolución de cuartiles por año — docs clasificados</span></span>
      <span class="card-hd-right">
        <span class="card-note">Serie completa</span>
      </span>
    </div>
    <div class="chart-wrap" style="height:250px"><canvas id="c-q-trend"></canvas></div>
  </div>

  <div class="grid-2" style="grid-template-columns:1fr">
    <div class="card">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#2F4858"></span>
          <span class="card-title">Distribución de cuartiles</span></span>
        <span class="card-note" id="lbl-q-donut">ALL</span>
      </div>
      <div class="chart-wrap" style="height:200px"><canvas id="c-q-donut"></canvas></div>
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
    <div class="section-eye" style="--sec-clr:#F6AE2D">Áreas temáticas</div>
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
      <span><span class="card-dot" style="background:#2F4858"></span>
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
      <span><span class="card-dot" style="background:#33658A"></span>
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
    <div class="section-eye" style="--sec-clr:#F26419">Impacto y citas</div>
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
      <span><span class="card-dot" style="background:#2F4858"></span>
        <span class="card-title">Top 15 artículos más citados</span></span>
      <span class="card-hd-right"><span class="card-note" id="lbl-top-papers">ALL</span></span>
    </div>
    <div class="chart-wrap" style="height:420px"><canvas id="c-top-papers"></canvas></div>
  </div>

  <!-- Top journals + donut en fila -->
  <div style="display:grid;grid-template-columns:2fr 1fr;gap:16px;margin-top:16px;">
    <div class="card" style="margin-top:0">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#33658A"></span>
          <span class="card-title">Top 15 revistas — artículos UTB</span></span>
        <span class="card-hd-right"><span class="card-note" id="lbl-top-journals">ALL</span></span>
      </div>
      <div class="chart-wrap" style="height:380px"><canvas id="c-top-journals"></canvas></div>
    </div>
    <div class="card" style="margin-top:0">
      <div class="card-hd">
        <span><span class="card-dot" style="background:#F6AE2D"></span>
          <span class="card-title">Citas por cuartil</span></span>
        <span class="card-hd-right"><span class="card-note" id="lbl-cits-q">ALL</span></span>
      </div>
      <div class="chart-wrap" style="height:380px"><canvas id="c-cits-q"></canvas></div>
    </div>
  </div>
</section>

<!-- ══════════════════════════════════════════════════════════════ -->



<!-- ══════════════════════════════════════════════════════════════ -->
<!-- SECCIÓN 8: METODOLOGÍA                                        -->
<!-- ══════════════════════════════════════════════════════════════ -->
<section class="section" id="sec-metodo">
  <div class="section-hd">
    <div class="section-eye" style="--sec-clr:#86BBD8;color:#2F4858!important">Metodología</div>
    <h2 class="section-title">Metodología y Notas</h2>
  </div>

  <div class="note note-b">
    <strong>Fuentes de datos:</strong>
    <ul>
      <li>Export CSV de Scopus (EID, año, tipo, autores, ISSN) filtrado desde __START_YEAR__. <strong>Datos actualizados al __ACTU__</strong>: las cifras corresponden exclusivamente a las publicaciones presentes en el archivo de export descargado en esa fecha — no se actualizan en tiempo real.</li>
            <li><strong>Scimago JR 2025</strong> — <em>Scimago Journal Rank</em>: cruce por ISSN
          normalizado que asigna cuartil SJR (Q1–Q4) y área temática (27 grandes áreas) a cada
          documento cuyo ISSN figure en el ranking. El SJR es un índice de prestigio que
          pondera las citas según la influencia de la revista citante.</li>
      <li><strong>CiteScore 2025</strong> (Elsevier/Scopus): cruce por ISSN que asigna
          cuartil CiteScore (Q1–Q4) y sub-área ASJC (~180 categorías, más granulares que
          Scimago) a cada documento indexado. CiteScore mide el promedio de citas por
          documento en una ventana de cuatro años e incluye artículos, conferencias y
          revisiones. Ambos clasificadores pueden alternarse desde el selector
          <em>Clasificador</em> del panel superior.</li>
    </ul>
  </div>

  <div class="note note-y">
    <strong>Notas metodológicas:</strong>
    <ul>
      <li><strong>Unidad de conteo:</strong> documentos únicos por <code>EID</code>. "Autores" cuenta identificadores de autor distintos cuya afiliación en el documento menciona a la UTB.</li>
      <li><strong>Alcance de los datos:</strong> producción institucional por <strong>afiliación</strong>. Se unen dos exports de Scopus: uno por afiliación UTB y otro por ID de autor de profesores (que recupera documentos cuya afiliación UTB quedó mal escrita o registrada bajo otra variante del nombre). Un documento cuenta como producción UTB si Scopus lo devolvió por afiliación UTB o si alguna de sus afiliaciones menciona a la UTB (se toleran errores de escritura como "Tenologica de Bolivar" o "Bolvar"; se excluye "Universidad Simón Bolívar"). Esto incluye documentos firmados por estudiantes, colaboradores, personal administrativo o exprofesores, siempre que declaren la UTB: es la misma definición que usan Scopus y SciVal. No depende de listas de docentes; por eso este tablero no muestra rankings ni indicadores individuales.</li>
      <li><strong>Validación:</strong> el conteo anual coincide con el que reporta Elsevier (SciVal) para la UTB. Las diferencias del último año se deben a la fecha de corte de cada fuente.</li>
      
      
      <li><strong>Cuartiles:</strong> aplican a cualquier tipo de documento cuyo ISSN figure
          en el clasificador activo (artículos, conferencias en series indexadas, etc.).
          Los documentos sin coincidencia de ISSN aparecen como "No Q" / SC (sin cuartil).</li>
      <li><strong>Áreas múltiples:</strong> si una revista pertenece a varias áreas del
          clasificador activo, el artículo se contabiliza en cada área (doble conteo
          intencional). Scimago JR maneja 27 áreas amplias; CiteScore usa ~180 sub-áreas
          ASJC, por lo que el gráfico de áreas varía notablemente entre clasificadores.</li>
      <li><strong>% Q1 / Q1+Q2:</strong> calculado sobre documentos con cuartil asignado
          en la fuente activa (excluye "No Q" / SC).</li>
    </ul>
  </div>

  <div class="note note-s">
    <strong>Alcance e interpretación:</strong>
    Este tablero es un ejercicio técnico de análisis bibliométrico basado en un export puntual de Scopus.
    Los resultados son <em>referenciales</em> y pueden diferir de cifras institucionales oficiales.
    No constituye un reporte oficial ni representa una posición institucional de la UTB.
  </div>

  <a class="card" href="tables.xlsx" style="display:flex;align-items:center;gap:18px;
    text-decoration:none;color:inherit;border-left:4px solid #2F4858">
    <svg width='36' height='36' viewBox='0 0 16 16' fill='currentColor' style='opacity:.25;flex-shrink:0' aria-hidden='true'><rect x='1' y='8' width='3' height='7' rx='0.5'/><rect x='6.5' y='4' width='3' height='11' rx='0.5'/><rect x='12' y='1' width='3' height='14' rx='0.5'/></svg>
    <div>
      <div style="font-weight:700;color:#0F172A;margin-bottom:3px">Tablas de datos (Excel)</div>
      <div style="font-size:13px;color:#64748B">
        Archivo <code>tables.xlsx</code> con el listado de documentos UTB y resúmenes por año, para auditoría y reportes.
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
  Article:'#33658A', Conference:'#F26419', Review:'#2F4858', Other:'#86BBD8',
  Q1:'#2F4858', Q2:'#33658A', Q3:'#F6AE2D', Q4:'#F26419', 'No Q':'#86BBD8',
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
Chart.defaults.color = '#64748B';
Chart.defaults.plugins.legend.labels.boxWidth = 11;
Chart.defaults.plugins.legend.labels.padding  = 14;

// ── STATE ────────────────────────────────────────────────────────
let year   = 'ALL';
let source = 'scimago';

// ── SOURCE HELPERS ────────────────────────────────────────────────
// Returns the active by_year data for the selected classifier source
function SBY(){ return source==='scimago' ? D.by_year : D.cs_by_year; }
function SQT(){ return source==='scimago' ? D.quartile_trend : D.cs_q_trend; }
function SPR(){ return source==='scimago' ? D.papers_by_area   : D.cs_papers_by_area; }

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
  drawQTrend();
  renderAll();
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
  const tl = D.timeline;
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

// ── CHART 3: Q1+Q2 mini donut ───────────────────────────────────
function drawQ1Q2Mini(){
  const k   = SBY()[year].kpis;
  const q1  = k.q1  || 0;
  const q2  = (SBY()[year].quartiles['Q2']||0);
  const q3  = (SBY()[year].quartiles['Q3']||0);
  const q4  = (SBY()[year].quartiles['Q4']||0);
  const noq = (SBY()[year].quartiles['No Q']||0);
  label('lbl-q1q2-mini', year);
  mkChart('c-q1q2-mini', doughnut(
    ['Q1','Q2','Q3','Q4','No Q'],
    [q1,q2,q3,q4,noq],
    [C.Q1,C.Q2,C.Q3,C.Q4,C['No Q']]
  ));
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

// ── CHART 6: % Q1 POR ESCUELA ───────────────────────────────────
// ── CHART 7: SCHOOL × QUARTILE ──────────────────────────────────
// ── CHART 8: SCHOOL × TYPE ──────────────────────────────────────
// ── CHART 9: AUTHORS × TYPE ─────────────────────────────────────
// ── CHART 10: AUTHORS × Q1 ──────────────────────────────────────
// ── CHART 10b: AUTHORS × H-INDEX ────────────────────────────────
// ── CHART 11: PAIRS ─────────────────────────────────────────────
// ── CHART 12: AREAS × QUARTILE ──────────────────────────────────
function drawAreaQ(){
  const areas = SBY()[year].areas;
  if(!areas || !areas.length){ label('lbl-area-q', year+' (sin datos)'); return; }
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
  if(!areas || !areas.length){ label('lbl-area-pct', year+' (sin datos)'); return; }
  const sorted = [...areas].sort((a,b)=>(b.pct_q1||0)-(a.pct_q1||0));
  const labels = sorted.map(a=>a.name).reverse();
  const vals   = sorted.map(a=>a.pct_q1||0).reverse();
  label('lbl-area-pct', year);
  mkChart('c-area-pct',{type:'bar',
    data:{labels, datasets:[{
      label:'% Q1', data:vals,
      backgroundColor: vals.map(v=>
        v>=60?'#2F4858':v>=40?'#33658A':v>=20?'#F6AE2D':'#F26419'),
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

// ── HEATMAP: TOP 10 ÁREAS × ESCUELA ─────────────────────────────
function _heatColor(pct, maxPct){
  // white → indigo: interpolate RGB
  if(!maxPct) return '#F8FAFC';
  const t = Math.min(pct / maxPct, 1);
  // from #F8FAFC (248,250,252) → #2F4858 (47,72,88)
  const r = Math.round(248 + (47  - 248) * t);
  const g = Math.round(250 + (72  - 250) * t);
  const b = Math.round(252 + (88  - 252) * t);
  return `rgb(${r},${g},${b})`;
}
// ── IMPACTO Y VISIBILIDAD ────────────────────────────────────────
function renderImpactKpis(){
  const ik = SBY()[year].impact_kpis || {};
  const wrap = document.getElementById('impact-kpis');
  if(!wrap) return;
  const fmt = n => n >= 1000 ? (n/1000).toFixed(1)+'k' : String(n);
  const title = (ik.top_paper_title||'—').slice(0,72) + (ik.top_paper_title && ik.top_paper_title.length>72?'…':'');
  const IK_CARD_S = (clr,hdr,val,sub) =>
    `<div class="ik-card" style="flex:1;min-width:150px;border-radius:12px;overflow:hidden;`+
    `box-shadow:0 4px 24px rgba(15,23,42,.09);border:1px solid #E8EDF2;">`+
    `<div style="background:${clr};color:#fff;padding:10px 16px;font-size:9px;font-weight:700;`+
    `text-transform:uppercase;letter-spacing:1.1px;">${hdr}</div>`+
    `<div class="ik-body">`+
    `<div class="ik-val">${val}</div>`+
    `<div class="ik-sub">${sub}</div>`+
    `</div></div>`;
  const IK_CARD_L = (clr,hdr,val,sub) =>
    `<div class="ik-card" style="flex:2;min-width:240px;border-radius:12px;overflow:hidden;`+
    `box-shadow:0 4px 24px rgba(15,23,42,.09);border:1px solid #E8EDF2;">`+
    `<div style="background:${clr};color:#fff;padding:10px 16px;font-size:9px;font-weight:700;`+
    `text-transform:uppercase;letter-spacing:1.1px;">${hdr}</div>`+
    `<div class="ik-body">`+
    `<div class="ik-val" style="font-size:17px;margin-bottom:8px;">${val}</div>`+
    `<div class="ik-cite" style="color:${clr};">${sub} citas</div>`+
    `</div></div>`;
  wrap.innerHTML =
    IK_CARD_S('#2F4858','Total de citas recibidas',fmt(ik.total_citations||0),`${ik.n_papers||0} artículos · ${year}`) +
    IK_CARD_S('#33658A','Promedio por artículo',ik.avg_citations||0,'citas por paper indexado') +
    IK_CARD_L('#F26419','Artículo más citado',title,ik.top_paper_cited||0);
}

function drawTopPapers(){
  const papers = SBY()[year].top_papers || [];
  label('lbl-top-papers', year);
  if(!papers.length) return;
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
  if(!journals.length) return;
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
// P is declared in SOURCE HELPERS above as `let P = D.authors_pivot`
const Q_COLS = ['Q1','Q2','Q3','Q4','SC'];
const Q_CSS  = {Q1:'q1v',Q2:'q2v',Q3:'q3v',Q4:'q4v',SC:'scv'};

// ── RENDER ALL (year-sensitive charts) ───────────────────────────
function renderAll(){
  updateKPIs();
  drawTypeDonut();
  drawQ1Q2Mini();
  drawQDonut();
  drawAreaQ();
  drawAreaPct();
  renderImpactKpis();
  drawTopPapers();
  drawTopJournals();
  drawCitsByQ();
}

// ── YEAR FILTER SETUP ────────────────────────────────────────────
function setupYearFilter(){
  const sel = document.getElementById('yearFilter');
  D.meta.years.forEach(y=>{
    const opt = document.createElement('option');
    opt.value = opt.textContent = y;
    sel.appendChild(opt);
  });
  sel.addEventListener('change', e=>{ year = e.target.value; renderAll(); });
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
document.addEventListener('DOMContentLoaded',()=>{
  setupYearFilter();
  setupNav();
  applyTheme(darkMode);  // restore saved theme
  drawTimeline();  // fixed (all years)
  drawQTrend();    // fixed (all years)
  renderAll();     // year-sensitive charts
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

# ─── PLANTILLA DE LA PÁGINA INTERNA DE DOCENTES ─────────────────────────────────
DOCENTES_HTML = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex,nofollow">
<title>UTB · Docentes — Indicadores individuales</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;background:#E9ECF2;color:#1E293B;font-size:14px;line-height:1.5}
header{background:linear-gradient(135deg,#2F4858,#33658A);color:#fff;padding:26px 32px 20px}
.badge{display:inline-block;background:#F26419;color:#fff;font-size:11px;font-weight:800;letter-spacing:.8px;padding:3px 10px;border-radius:20px;margin-bottom:10px}
h1{font-size:26px;font-weight:800;letter-spacing:-.5px}
header p{font-size:13px;color:rgba(255,255,255,.8);max-width:900px;margin-top:8px}
.ctrl{background:#fff;border-bottom:1px solid #E2E8F0;padding:14px 32px;display:flex;flex-wrap:wrap;gap:18px;align-items:flex-end;position:sticky;top:0;z-index:50}
.ctrl label{display:block;font-size:10.5px;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:.6px;margin-bottom:5px}
.chips{display:flex;flex-wrap:wrap;gap:5px}
.chip{border:1.5px solid #CBD5E1;background:#fff;border-radius:16px;padding:3px 11px;font-size:12px;font-weight:600;color:#475569;cursor:pointer;user-select:none}
.chip.on{background:#33658A;border-color:#33658A;color:#fff}
.btn{border:1.5px solid #CBD5E1;background:#fff;border-radius:8px;padding:5px 11px;font-size:12px;font-weight:600;color:#334155;cursor:pointer}
.btn:hover{border-color:#94A3B8}
.seg{display:inline-flex;border:1.5px solid #CBD5E1;border-radius:8px;overflow:hidden}
.seg button{border:0;background:#fff;padding:6px 12px;font-size:12px;font-weight:600;color:#475569;cursor:pointer}
.seg button.on{background:#2F4858;color:#fff}
select,input[type=text]{border:1.5px solid #CBD5E1;border-radius:8px;padding:6px 10px;font-size:13px;background:#fff;color:#1E293B;min-width:150px}
main{max-width:1380px;margin:0 auto;padding:22px 24px 60px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-bottom:18px}
.kpi{background:#fff;border-radius:12px;padding:14px 16px;border-top:4px solid #33658A;box-shadow:0 1px 3px rgba(0,0,0,.05)}
.kpi b{display:block;font-size:30px;font-weight:800;color:#0F172A;line-height:1.1}
.kpi span{font-size:11.5px;color:#64748B}
.sec{margin:26px 0 10px}
.sec h2{font-size:19px;font-weight:800;color:#2F4858}
.sec p{font-size:13px;color:#64748B;margin-top:3px;max-width:980px}
.card{background:#fff;border-radius:12px;padding:16px 18px;box-shadow:0 1px 3px rgba(0,0,0,.05);margin-bottom:14px}
.card h3{font-size:14px;font-weight:700;color:#2F4858;margin-bottom:10px}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
@media(max-width:1000px){.grid2{grid-template-columns:1fr}}
.cv{position:relative;height:560px}
table{border-collapse:collapse;width:100%;font-size:12.5px}
th,td{padding:7px 10px;border-bottom:1px solid #EEF1F5;text-align:center;white-space:nowrap}
th{background:#F8FAFC;font-weight:700;color:#475569;position:sticky;top:0}
td.l,th.l{text-align:left}
tbody tr:hover td{background:#F8FAFC}
.tw{max-height:560px;overflow:auto;border:1px solid #E2E8F0;border-radius:10px}
.cat{display:inline-block;min-width:34px;border-radius:6px;padding:1px 8px;font-size:11.5px;font-weight:800;color:#fff}
.c3{background:#2F4858}.c2{background:#33658A}.c1{background:#86BBD8;color:#0F172A}.c0{background:#E2E8F0;color:#64748B}
.catcards{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px}
.catcard{flex:1;min-width:150px;border-radius:10px;padding:10px 14px;color:#fff}
.catcard b{font-size:28px;display:block;line-height:1.1}
.note{background:#FFF7ED;border:1px solid #FED7AA;color:#7C2D12;border-radius:10px;padding:11px 15px;font-size:12.5px;margin:12px 0}
.meth{font-size:12.5px;color:#475569}
.meth li{margin:5px 0 5px 18px}
.small{font-size:11.5px;color:#64748B}
.pv th,.pv td{font-size:11.5px;padding:5px 7px}
.pf{position:relative}
.pf-btn{min-width:210px;text-align:left;display:flex;justify-content:space-between;gap:8px;align-items:center;background:#fff;border:1px solid #CBD5E1;border-radius:8px;padding:6px 10px;font-size:13px;cursor:pointer;color:#1E293B}
.pf-panel{display:none;position:absolute;top:calc(100% + 4px);left:0;z-index:80;width:340px;background:#fff;border:1px solid #CBD5E1;border-radius:10px;box-shadow:0 10px 30px rgba(15,23,42,.18);padding:10px}
.pf-panel.open{display:block}
.pf-panel input[type=text]{width:100%;padding:6px 9px;border:1px solid #CBD5E1;border-radius:7px;font-size:13px;margin-bottom:7px}
.pf-acts{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:7px}
.pf-list{max-height:260px;overflow:auto;border-top:1px solid #E2E8F0;padding-top:4px}
.pf-list label{display:flex;gap:7px;align-items:center;font-size:12.5px;font-weight:400;color:#1E293B;text-transform:none;letter-spacing:0;margin:0;padding:3px 2px;cursor:pointer}
.pf-list label:hover{background:#F1F5F9}
.pf-sub{font-size:11px;color:#64748B;margin-top:6px}
.pv .yr{background:#EEF3F8;border-left:2px solid #CBD5E1}
.pv td.fx,.pv th.fx{position:sticky;left:0;background:#fff;z-index:2;text-align:left;min-width:230px}
.pv th.fx{background:#F8FAFC;z-index:3}
</style>
</head>
<body>
<header>
  <a class="badge" href="index.html" style="text-decoration:none">← Dashboard institucional</a>
  <h1>Docentes — indicadores individuales de producción e impacto</h1>
  <p>Vista por docente de la lista de planta con ID de Scopus. Datos de Scopus al <b>__ACTU__</b>, desde __START_YEAR__.
  Muestra los indicadores individuales (H-index, CNA, IRC) calculados con todos los documentos de cada docente en Scopus.
  La producción institucional de la UTB está en el <a href="index.html" style="color:#fff;font-weight:700">dashboard institucional</a> y <b>no depende</b> de esta lista.</p>
</header>

<div class="ctrl">
  <div><label>Años incluidos</label><div class="chips" id="yrChips"></div></div>
  <div><label>Atajos</label>
    <button class="btn" onclick="setYears('all')">Todos</button>
    <button class="btn" onclick="setYears('2021-2025')">2021–2025</button>
  </div>
  <div><label>Afiliación de los documentos</label>
    <div class="seg" id="affSeg">
      <button data-v="any" class="on" onclick="setAff('any')">Cualquiera</button>
      <button data-v="utb" onclick="setAff('utb')">Solo afiliación UTB</button>
    </div>
  </div>
  <div><label>Clasificador</label>
    <select id="srcSel" onchange="S.src=this.value;render()">
      <option value="q">Scimago JR 2025</option><option value="qc">CiteScore 2025</option>
    </select>
  </div>
  <div><label>Escuela (de la lista)</label><select id="schSel" onchange="S.school=this.value;drawProfList();render()"></select></div>
  <div class="pf" id="pf"><label>Docentes</label>
    <button class="pf-btn" id="pfBtn" onclick="togglePanel(event)"><span id="pfLbl">Todos</span><span>▾</span></button>
    <div class="pf-panel" id="pfPanel" onclick="event.stopPropagation()">
      <input type="text" id="pfQ" placeholder="Buscar por nombre…" oninput="drawProfList()">
      <div class="pf-acts">
        <button class="btn" onclick="pfSelect('vis')">Marcar visibles</button>
        <button class="btn" onclick="pfSelect('none')">Quitar todos</button>
      </div>
      <div class="pf-list" id="pfList"></div>
      <div class="pf-sub">Sin ninguno marcado se muestran todos los docentes (de la escuela elegida).</div>
    </div>
  </div>
</div>

<main>
  <div class="kpis" id="kpis"></div>

  <div class="sec"><h2>Categorías por H-index</h2>
    <p>H-index calculado con los documentos del periodo y la afiliación seleccionados (citas acumuladas a la fecha del export).
       Clases: <b>C1</b> H 5–9 · <b>C2</b> H 10–12 · <b>C3</b> H ≥ 13.</p></div>
  <div class="card">
    <div class="catcards" id="catCards"></div>
    <div style="display:flex;gap:10px;align-items:center;margin-bottom:8px;flex-wrap:wrap">
      <label class="small"><input type="checkbox" id="showAll" onchange="render()"> Mostrar también docentes sin categoría</label>
      <button class="btn" onclick="dlCSV()">Descargar CSV</button>
      <span class="small" id="catInfo"></span>
    </div>
    <div class="tw"><table id="bonTbl"></table></div>
  </div>

  <div class="sec"><h2>Rankings de docentes</h2><p>Top 20 según el filtro activo. Los gráficos de CNA e IRC usan todos los documentos del periodo y afiliación elegidos.</p></div>
  <div class="grid2">
    <div class="card"><h3>Documentos por tipo</h3><div class="cv"><canvas id="cType"></canvas></div></div>
    <div class="card"><h3>Documentos por cuartil</h3><div class="cv"><canvas id="cQ"></canvas></div></div>
    <div class="card"><h3>H-index</h3><div class="cv"><canvas id="cH"></canvas></div></div>
    <div class="card"><h3>Colaboración entre docentes (documentos en común)</h3><div class="cv"><canvas id="cPairs"></canvas></div></div>
    <div class="card"><h3>CNA — citas normalizadas por antigüedad</h3><div class="cv"><canvas id="cCNA"></canvas></div></div>
    <div class="card"><h3>IRC — impacto relativo al corpus</h3><div class="cv"><canvas id="cIRC"></canvas></div></div>
  </div>

  <div class="sec"><h2>Tabla pivot — documentos por docente, año y cuartil</h2>
    <p>SC = artículo sin cuartil en el clasificador activo. Arts = artículos; Docs = todos los documentos.</p></div>
  <div class="card"><div class="tw"><table class="pv" id="pvTbl"></table></div></div>

  <div class="sec"><h2>Cómo leer estos indicadores</h2></div>
  <div class="card meth"><ul>
    <li><b>Lista de docentes:</b> solo se muestran docentes de la lista de planta con ID de Scopus (hoja “DOCENTES DE PLANTA 2025-2”). Docentes que no están en la lista, o que no tienen ID, no aparecen aquí aunque tengan producción UTB. Se recomienda mantener la lista como histórica (sin borrar a quienes terminan contrato).</li>
    <li><b>Afiliación:</b> “Cualquiera” cuenta todos los documentos del docente, aunque los haya firmado bajo otra institución; “Solo afiliación UTB” cuenta los documentos cuya afiliación menciona a la UTB (se toleran errores de escritura del nombre). Los dos escenarios sirven para cotejar con los cálculos de Investigaciones.</li>
    <li><b>H-index:</b> mayor h tal que el docente tiene h documentos con al menos h citas, tomando solo los documentos de los años y la afiliación seleccionados. Incluye todos los tipos de documento, con o sin cuartil.</li>
    <li><b>CNA:</b> promedio de citas ÷ (año actual − año de publicación + 1). <b>IRC:</b> promedio de citas ÷ mediana de citas de los documentos del mismo año y tipo en el corpus de la planta (con la misma afiliación elegida). No equivalen al FWCI de Scopus.</li>
    <li><b>Citas:</b> acumuladas a la fecha del export. Si Investigaciones calcula en otra fecha, puede haber diferencias de una o dos citas.</li>
  </ul></div>
</main>

<script>
const D = __DATA_DOC__;
const CUR = D.cur_year;
const TYPES = ['Article','Conference','Review','Other'];
const TYPE_ES = {Article:'Artículo',Conference:'Conferencia',Review:'Revisión',Other:'Otro'};
const TYPE_C = {Article:'#33658A',Conference:'#F6AE2D',Review:'#2F4858',Other:'#C7CED6'};
const QC = {Q1:'#2F4858',Q2:'#33658A',Q3:'#F6AE2D',Q4:'#F26419',SC:'#C7CED6'};
const CATS = [{k:'C3',min:13,max:1e9,lbl:'C3 · H ≥ 13',bg:'#2F4858'},
              {k:'C2',min:10,max:12,lbl:'C2 · H 10–12',bg:'#33658A'},
              {k:'C1',min:5,max:9,lbl:'C1 · H 5–9',bg:'#86BBD8'}];
function catOf(h){ for(const c of CATS) if(h>=c.min && h<=c.max) return c.k; return ''; }

Chart.register(ChartDataLabels);
Chart.defaults.set('plugins.datalabels',{display:false});
Chart.defaults.font.family = '-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif';

const S = {years:new Set(), aff:'any', src:'q', school:'ALL', profs:new Set()};
const charts = {};
function mk(id,cfg){ if(charts[id]) charts[id].destroy(); charts[id]=new Chart(document.getElementById(id),cfg); }

function setYears(mode){
  S.years = new Set(mode==='all' ? D.years : D.years.filter(y=>y>='2021'&&y<='2025'));
  drawChips(); render();
}
function toggleYear(y){ if(S.years.has(y)) S.years.delete(y); else S.years.add(y); drawChips(); render(); }
function drawChips(){
  document.getElementById('yrChips').innerHTML = D.years.map(y=>
    `<span class="chip ${S.years.has(y)?'on':''}" onclick="toggleYear('${y}')">${y}</span>`).join('');
}
function setAff(v){
  S.aff=v;
  document.querySelectorAll('#affSeg button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
  render();
}

// ── Filtro de docentes (selección múltiple) ─────────────────────────────
const _nrm = t=>(t||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
function togglePanel(ev){ ev.stopPropagation(); document.getElementById('pfPanel').classList.toggle('open'); }
document.addEventListener('click',()=>document.getElementById('pfPanel').classList.remove('open'));
function visProfs(){
  const q=_nrm(document.getElementById('pfQ').value);
  return D.professors.filter(f=>(S.school==='ALL'||f.school===S.school) && (!q||_nrm(f.name).includes(q)))
    .sort((a,b)=>a.name.localeCompare(b.name,'es'));
}
function drawProfList(){
  document.getElementById('pfList').innerHTML = visProfs().map(f=>
    `<label><input type="checkbox" ${S.profs.has(f.id)?'checked':''} onchange="pfToggle('${f.id}',this.checked)"> ${f.name}</label>`).join('')
    || '<div class="small" style="padding:6px">Sin coincidencias</div>';
}
function pfLabel(){
  const n=S.profs.size, el=document.getElementById('pfLbl');
  el.textContent = n===0 ? 'Todos' : n===1 ? (D.professors.find(f=>S.profs.has(f.id))||{}).name : n+' docentes';
}
function pfToggle(id,on){ if(on) S.profs.add(id); else S.profs.delete(id); pfLabel(); render(); }
function pfSelect(mode){
  if(mode==='none') S.profs.clear(); else visProfs().forEach(f=>S.profs.add(f.id));
  drawProfList(); pfLabel(); render();
}

function selPapers(aid){
  return (D.prof_papers[aid]||[]).map(e=>[e,D.papers[e]])
    .filter(([e,p])=>p && S.years.has(String(p.y)) && (S.aff==='any' || p.u===1));
}
function hIndex(c){ c=[...c].sort((a,b)=>b-a); let h=0; c.forEach((x,i)=>{ if(x>=i+1) h=i+1; }); return h; }

function buildRows(){
  const med = D.med[S.aff==='any' ? 'all' : 'utb'];
  return D.professors
    .filter(f=>(S.school==='ALL'||f.school===S.school) && (S.profs.size===0 || S.profs.has(f.id)))
    .map(f=>{
      const sp = selPapers(f.id); if(!sp.length) return null;
      const ps = sp.map(x=>x[1]);
      const r = {id:f.id,name:f.name,school:f.school,docs:ps.length,Article:0,Conference:0,Review:0,Other:0,
                 Q1:0,Q2:0,Q3:0,Q4:0,NQ:0,cites:0,otra:0};
      let cna=0, irc=0;
      ps.forEach(p=>{
        r[p.ty]++; const q=p[S.src]; if(q==='No Q') r.NQ++; else r[q]++;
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
function render(){
  ROWS = buildRows();
  // KPIs
  const eids = new Set(); let cites=0;
  ROWS.forEach(r=>r.eids.forEach(e=>{ if(!eids.has(e)){ eids.add(e); cites+=D.papers[e].c; } }));
  const nCat = k=>ROWS.filter(r=>r.cat===k).length;
  document.getElementById('kpis').innerHTML =
    [['Docentes con producción',ROWS.length],['Documentos únicos',eids.size],['Citas acumuladas',cites],
     ['Docentes en C1/C2/C3',nCat('C1')+nCat('C2')+nCat('C3')],
     ['H máximo',ROWS.reduce((m,r)=>Math.max(m,r.h),0)]]
    .map(([l,v])=>`<div class="kpi"><b>${v.toLocaleString('es')}</b><span>${l}</span></div>`).join('');
  drawBon(); drawTop(); drawPivot();
}

// ── Categorías por H-index ─────────────────────────────────────────────────
function drawBon(){
  document.getElementById('catCards').innerHTML = CATS.map(c=>
    `<div class="catcard" style="background:${c.bg};${c.k==='C1'?'color:#0F172A':''}"><b>${ROWS.filter(r=>r.cat===c.k).length}</b>${c.lbl}</div>`).join('');
  const all = document.getElementById('showAll').checked;
  const rows = ROWS.filter(r=>all||r.cat).sort((a,b)=>b.h-a.h||b.cites-a.cites);
  document.getElementById('catInfo').textContent =
    `${rows.length} docentes · años: ${[...S.years].sort().join(', ')||'ninguno'} · afiliación: ${S.aff==='any'?'cualquiera':'solo UTB'}`;
  document.getElementById('bonTbl').innerHTML =
    '<thead><tr><th>#</th><th class="l">Docente</th><th class="l">Escuela</th><th>H</th><th>Categoría</th><th>Documentos</th><th>Con otra afiliación</th><th>Citas</th></tr></thead><tbody>'+
    rows.map((r,i)=>`<tr><td>${i+1}</td><td class="l">${r.name}</td><td class="l">${r.school}</td><td><b>${r.h}</b></td>
      <td><span class="cat ${r.cat?'c'+r.cat.slice(1):'c0'}">${r.cat||'—'}</span></td><td>${r.docs}</td><td>${r.otra}</td><td>${r.cites}</td></tr>`).join('')+'</tbody>';
}
function dlCSV(){
  const all = document.getElementById('showAll').checked;
  const rows = ROWS.filter(r=>all||r.cat).sort((a,b)=>b.h-a.h||b.cites-a.cites);
  const esc = v=>`"${String(v).replace(/"/g,'""')}"`;
  const csv = ['Docente,Escuela,Scopus ID,H,Categoria,Documentos,Con otra afiliacion,Citas',
    ...rows.map(r=>[esc(r.name),esc(r.school),r.id,r.h,r.cat,r.docs,r.otra,r.cites].join(','))].join('\n');
  const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob(['﻿'+csv],{type:'text/csv'}));
  a.download='categorias_h_index.csv'; a.click();
}

// ── Rankings ─────────────────────────────────────────────────────
function topN(rows,key,n=20){ return [...rows].sort((a,b)=>b[key]-a[key]||b.docs-a.docs).slice(0,n); }
function short(s){ return s.length>30 ? s.slice(0,28)+'…' : s; }
function hbar(id,labels,datasets,opts={}){
  mk(id,{type:'bar',data:{labels,datasets},options:{
    indexAxis:'y',responsive:true,maintainAspectRatio:false,animation:{duration:300},
    plugins:{legend:{display:!!opts.legend,position:'bottom'},tooltip:opts.tooltip||{}, datalabels:opts.dl||{display:false}},
    layout:{padding:{right:opts.dl?40:0}},
    scales:{x:{stacked:!!opts.stacked,grid:{color:'rgba(0,0,0,.05)'},title:{display:!!opts.xt,text:opts.xt||''}},
            y:{stacked:!!opts.stacked,grid:{display:false},ticks:{font:{size:10}}}}}});
}
function drawTop(){
  const byDocs = topN(ROWS,'docs');
  const L = byDocs.map(r=>short(r.name)).reverse();
  hbar('cType',L,TYPES.map(t=>({label:TYPE_ES[t],data:byDocs.map(r=>r[t]).reverse(),backgroundColor:TYPE_C[t]})),{stacked:true,legend:true});
  hbar('cQ',L,['Q1','Q2','Q3','Q4','NQ'].map(q=>({label:q==='NQ'?'Sin cuartil':q,data:byDocs.map(r=>r[q]).reverse(),
        backgroundColor:q==='NQ'?QC.SC:QC[q]})),{stacked:true,legend:true});
  const byH = topN(ROWS.filter(r=>r.h>0),'h');
  hbar('cH',byH.map(r=>short(r.name)).reverse(),[{label:'H-index',data:byH.map(r=>r.h).reverse(),
        backgroundColor:byH.map(r=>r.cat==='C3'?'#2F4858':r.cat==='C2'?'#33658A':r.cat==='C1'?'#86BBD8':'#C7CED6').reverse(),borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',font:{size:10,weight:'700'},color:'#334155'}});
  const byC = topN(ROWS.filter(r=>r.cna>0),'cna');
  hbar('cCNA',byC.map(r=>short(r.name)).reverse(),[{label:'CNA',data:byC.map(r=>r.cna).reverse(),backgroundColor:'rgba(99,102,241,.75)',borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',formatter:v=>v.toFixed(2),font:{size:10,weight:'600'},color:'#4F46E5'},xt:'citas / antigüedad (promedio)',
         tooltip:{callbacks:{label:c=>{const r=byC[byC.length-1-c.dataIndex];return [` CNA ${r.cna.toFixed(3)}`,` Documentos ${r.docs} · H ${r.h}`];}}}});
  const byI = topN(ROWS.filter(r=>r.irc>0),'irc');
  hbar('cIRC',byI.map(r=>short(r.name)).reverse(),[{label:'IRC',data:byI.map(r=>r.irc).reverse(),
        backgroundColor:byI.map(r=>r.irc>2?'rgba(8,145,178,.85)':r.irc>1?'rgba(6,182,212,.7)':'rgba(100,116,139,.55)').reverse(),borderRadius:4}],
        {dl:{display:true,anchor:'end',align:'end',formatter:v=>v.toFixed(2),font:{size:10,weight:'600'},color:'#0E7490'},xt:'relativo a la mediana del corpus (1 = mediana)',
         tooltip:{callbacks:{label:c=>{const r=byI[byI.length-1-c.dataIndex];return [` IRC ${r.irc.toFixed(3)}`,` Documentos ${r.docs} · H ${r.h}`];}}}});
  // Pares de colaboración
  const nm = Object.fromEntries(ROWS.map(r=>[r.id,r.name])), byE={};
  ROWS.forEach(r=>r.eids.forEach(e=>{ (byE[e]=byE[e]||[]).push(r.id); }));
  const cnt={};
  Object.values(byE).forEach(a=>{ for(let i=0;i<a.length;i++) for(let j=i+1;j<a.length;j++){ const k=[a[i],a[j]].sort().join('|'); cnt[k]=(cnt[k]||0)+1; } });
  const pairs = Object.entries(cnt).sort((a,b)=>b[1]-a[1]).slice(0,20);
  hbar('cPairs',pairs.map(([k])=>{const [a,b]=k.split('|'); return short(nm[a])+' — '+short(nm[b]);}).reverse(),
       [{label:'Documentos en común',data:pairs.map(p=>p[1]).reverse(),backgroundColor:'#33658A',borderRadius:4}],
       {dl:{display:true,anchor:'end',align:'end',font:{size:10,weight:'700'},color:'#334155'}});
}

// ── Pivot ────────────────────────────────────────────────────────
function drawPivot(){
  const ys = D.years.filter(y=>S.years.has(y));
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
      ps.forEach(p=>{ const q=p[S.src]; if(q!=='No Q') c[q]++; else if(p.ty==='Article') c.SC++; if(p.ty==='Article') c.Arts++; });
      tA+=c.Arts; tD+=c.Docs;
      sub.forEach((s,i)=>{ body+=`<td class="${i===0?'yr':''}" style="${c[s]&&s!=='Docs'&&s!=='Arts'?'color:'+QC[s]+';font-weight:700':''}">${c[s]||'·'}</td>`; });
    });
    body+=`<td class="yr">${tA}</td><td>${tD}</td></tr>`;
  });
  document.getElementById('pvTbl').innerHTML = h1+h2+'</thead>'+body+'</tbody>';
}

// ── init ─────────────────────────────────────────────────────────
(function init(){
  const schools=[...new Set(D.professors.map(p=>p.school))].sort();
  document.getElementById('schSel').innerHTML='<option value="ALL">Todas</option>'+schools.map(s=>`<option>${s}</option>`).join('');
  drawProfList(); pfLabel();
  setYears('2021-2025');
})();
</script>
</body>
</html>
"""


# ─── ALTURAS DINÁMICAS ────────────────────────────────────────────────────────
n_areas = min(TOP_AREAS, len(by_year["ALL"]["areas"]))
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
out_path = OUT_DIR / "index.html"
out_path.write_text(out_html, encoding="utf-8")
size_kb = out_path.stat().st_size // 1024
print(f"\n✅  Dashboard institucional → {out_path}  ({size_kb} KB)")
print(f"   Producción por afiliación UTB: {by_year['ALL']['kpis']['n_docs']} documentos · {START_YEAR}–{years_list[-1]}")

# ─── DOCENTES.HTML (capa interna; requiere la lista de planta) ────────────────
if payload_doc is not None:
    doc_html = (DOCENTES_HTML
        .replace("__DATA_DOC__",   json.dumps(payload_doc, ensure_ascii=False, separators=(",",":")))
        .replace("__START_YEAR__", str(START_YEAR))
        .replace("__ACTU__",       str(actu)))
    doc_path = OUT_DIR / "docentes.html"
    doc_path.write_text(doc_html, encoding="utf-8")
    print(f"✅  Vista de docentes → {doc_path}  ({doc_path.stat().st_size//1024} KB)")
    print(f"   Docentes: {len(payload_doc['professors'])} · Documentos: {len(payload_doc['papers'])}")
else:
    print("ℹ️  Capa de docentes omitida (sin lista de planta o PUBLIC_BUILD=1).")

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
        thick = Side(style="medium", color="86BBD8")
        b = {"left": thin, "right": thin, "top": thin, "bottom": thin}
        if sides == "left_thick":  b["left"]  = thick
        if sides == "top_thick":   b["top"]   = thick
        return Border(**b)

    # Color palettes
    HDR_FILL  = _fill("#F0F4F9")
    YR_FILLS  = [_fill("#E8F3FA"), _fill("#F0FDF4"), _fill("#FEF9C3"),
                 _fill("#FFF1F2"), _fill("#F5F3FF")]
    Q_COLORS  = {"Q1":"2F4858","Q2":"33658A","Q3":"F6AE2D","Q4":"F26419","SC":"86BBD8"}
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
                c.font      = _font(bold=True, color="2F4858", size=11)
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
                        cell.font  = _font(color="86BBD8")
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
_write_articulos_sheet(ws1, school_papers, "quartile", "SJR", "0D2158")

# ── Sheet 2: Artículos UTB (CS) ──────────────────────────────────────────────
ws1cs = tb.create_sheet("Artículos UTB (CS)")
_write_articulos_sheet(ws1cs, school_papers, "quartile_cs", "CiteScore", "1E3A5F")

# ── Sheet 3: Resumen por año (SJR) ───────────────────────────────────────────
ws2 = tb.create_sheet("Resumen por año (SJR)")
_write_resumen_anio_sheet(ws2, school_papers, "2F4858")

# ── Sheet 4: Resumen por año (CS) ────────────────────────────────────────────
ws2cs = tb.create_sheet("Resumen por año (CS)")
_write_resumen_anio_sheet(ws2cs, school_papers_cs, "33658A")

tables_path = OUT_DIR / "tables.xlsx"
tb.save(tables_path)
tables_kb = tables_path.stat().st_size // 1024
print(f"✅  Tables Excel → {tables_path}  ({tables_kb} KB)")
print(f"   Hojas: Artículos UTB (SJR/CS) · Resumen por año (SJR/CS)")

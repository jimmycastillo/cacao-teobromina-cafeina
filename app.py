"""
🍫 Visor y Analizador de Teobromina y Cafeína en Cacao (Cacao T/C)
==================================================================
Aplicación Streamlit para la exploración, mapeo geográfico y análisis
quimiométrico de teobromina (T), cafeína (C) y relación T/C en muestras
de cacao venezolano.
"""

from __future__ import annotations

import io
import re
import unicodedata
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

try:
    import folium
    from streamlit_folium import st_folium

    HAS_FOLIUM = True
except Exception:
    HAS_FOLIUM = False


# ============================================================
# CONFIGURACIÓN GENERAL Y RUTAS
# ============================================================

APP_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL_CANDIDATES = [
    APP_DIR / "data" / "data.xlsx",
    APP_DIR / "data.xlsx",
    APP_DIR / "Caracteristicas de las muestras.xlsx",
]
DEFAULT_IMAGE_DIR = APP_DIR / "imagenes"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}

# Alias conocidos por ligeras diferencias entre el código en Excel y el archivo de foto
IMAGE_CODE_ALIASES = {
    "M68764": ["M68761"],
    "M57497": ["M54797"],
}

# Rangos bibliográficos orientativos para relación T/C en cacao
TC_BANDS = {
    "Criollo (< 3.5)": (0.0, 3.5, "rgba(46, 139, 87, 0.12)", "#2E8B57"),
    "Trinitario / Híbrido (3.5 – 6.5)": (3.5, 6.5, "rgba(218, 165, 32, 0.12)", "#B8860B"),
    "Forastero (> 6.5)": (6.5, 16.0, "rgba(139, 69, 19, 0.12)", "#8B4513"),
}

st.set_page_config(
    page_title="Cacao T/C · Teobromina y Cafeína",
    page_icon="🍫",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2.5rem;
    }
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E6D8C8;
        border-radius: 12px;
        padding: 14px 16px;
        box-shadow: 0 1px 3px rgba(43, 27, 23, 0.06);
    }
    div[data-testid="stMetricLabel"] {
        font-weight: 600;
        color: #6B4423;
    }
    .tc-badge {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 600;
        margin-top: 4px;
    }
    .tc-criollo { background: #E3F4EA; color: #1E6B42; border: 1px solid #A7DEC0; }
    .tc-trinitario { background: #FDF4DC; color: #8A6100; border: 1px solid #EED48B; }
    .tc-forastero { background: #F5E6DC; color: #7A3812; border: 1px solid #DDB69C; }
    .tc-sin-datos { background: #EFECE8; color: #5E554F; border: 1px solid #D8CFC7; }
    .sample-card {
        background: #FFFFFF;
        border: 1px solid #E6D8C8;
        border-radius: 12px;
        padding: 18px 20px;
        box-shadow: 0 1px 4px rgba(43, 27, 23, 0.05);
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# FUNCIONES AUXILIARES
# ============================================================

def norm_text(value: Any) -> str:
    """Normaliza texto: minúsculas, sin acentos y espacios simples."""
    if pd.isna(value):
        return ""
    s = str(value).strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = re.sub(r"\s+", " ", s)
    return s


def base_code(value: Any) -> str:
    """
    Extrae el código base de una muestra.
    Ejemplos:
      'MCKW01 Santo niño. Merida' -> 'MCKW01'
      'MCKW11-(1)'                -> 'MCKW11'
      'MCKW03 400'                -> 'MCKW03'
      'MP01'                      -> 'MP01'
    """
    if pd.isna(value):
        return ""
    s = str(value).strip().upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    parts = s.split()
    return parts[0] if parts else ""


def extract_sample_name(raw_code: Any, code: str) -> str:
    """Extrae el nombre descriptivo que acompaña al código en la hoja Muestras."""
    if pd.isna(raw_code):
        return ""
    s = str(raw_code).strip()
    if not s or not code:
        return ""
    rest = re.sub(rf"^{re.escape(code)}[\s.\-_:]*", "", s, flags=re.IGNORECASE).strip()
    return rest


def fmt(value: Any, digits: int = 2) -> str:
    """Formatea números para métricas."""
    try:
        if pd.isna(value):
            return "—"
        return f"{float(value):.{digits}f}"
    except Exception:
        return str(value)


def classify_tc(tc_value: float | None) -> tuple[str, str]:
    """
    Clasificación orientativa del perfil genético según la relación T/C.
    Retorna (etiqueta, clase_css).
    """
    if tc_value is None or pd.isna(tc_value):
        return "Sin perfil T/C", "tc-sin-datos"
    if tc_value < 3.5:
        return "Perfil tipo Criollo (T/C < 3.5)", "tc-criollo"
    if tc_value <= 6.5:
        return "Perfil tipo Trinitario / Híbrido (3.5 – 6.5)", "tc-trinitario"
    return "Perfil tipo Forastero (T/C > 6.5)", "tc-forastero"


def parse_coords(value: Any) -> tuple[float, float] | None:
    """Convierte texto tipo 'lat, lon' en una tupla (lat, lon)."""
    if pd.isna(value):
        return None
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "null"}:
        return None

    s = s.replace("\u2212", "-").replace("\n", " ").replace("\r", " ").replace("\u00a0", " ")
    s = re.sub(r"[\[\]()\"'`]", " ", s)

    def valid(lat: float, lon: float) -> bool:
        return -90.0 <= lat <= 90.0 and -180.0 <= lon <= 180.0

    parts = re.split(r"[,;，、]+", s)
    nums: list[float] = []
    for p in parts:
        p = p.strip()
        if not p:
            continue
        try:
            nums.append(float(p))
        except ValueError:
            continue
        if len(nums) == 2:
            break

    if len(nums) == 2 and valid(nums[0], nums[1]):
        return nums[0], nums[1]

    clean_parts = [p.strip() for p in parts if p.strip()]
    if len(clean_parts) >= 4:
        try:
            lat = float(f"{clean_parts[0]}.{clean_parts[1]}")
            lon = float(f"{clean_parts[2]}.{clean_parts[3]}")
            if valid(lat, lon):
                return lat, lon
        except Exception:
            pass

    decimals = re.findall(r"[-+]?\d+\.\d+", s)
    if len(decimals) >= 2:
        try:
            lat, lon = float(decimals[0]), float(decimals[1])
            if valid(lat, lon):
                return lat, lon
        except Exception:
            pass
    return None


def find_header_row(raw: pd.DataFrame, keywords: list[str], max_rows: int = 20) -> int | None:
    """Busca la fila de encabezado que mejor coincide con las palabras clave."""
    norm_keys = [norm_text(k) for k in keywords]
    best_i = None
    best_score = 0

    for i in range(min(max_rows, len(raw))):
        text = " | ".join(norm_text(v) for v in raw.iloc[i].tolist() if pd.notna(v))
        score = sum(1 for k in norm_keys if k in text)
        if score > best_score:
            best_i = i
            best_score = score

    return best_i if best_score >= 2 else None


def promote_header(raw: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Promueve la fila detectada a encabezados únicos."""
    df = raw.copy()
    cols: list[str] = []
    seen: dict[str, int] = {}

    for j, value in enumerate(df.iloc[header_row]):
        name = "" if pd.isna(value) else str(value).strip()
        if not name:
            name = f"col_{j}"
        key = norm_text(name)
        if key in seen:
            seen[key] += 1
            name = f"{name}_{seen[key]}"
        else:
            seen[key] = 0
        cols.append(name)

    df.columns = cols
    df = df.iloc[header_row + 1 :].reset_index(drop=True)
    df = df.dropna(how="all")
    return df


def find_col(df: pd.DataFrame, candidates: list[str], exclude: tuple[str, ...] = ()) -> str | None:
    """Busca una columna por palabras clave normalizadas."""
    for candidate in candidates:
        cand = norm_text(candidate)
        for col in df.columns:
            colname = norm_text(col)
            if cand in colname and not any(norm_text(x) in colname for x in exclude):
                return col
    return None


def find_sheet(sheets: dict[str, pd.DataFrame], keywords: list[str]) -> str | None:
    """Busca la hoja que contiene los encabezados esperados."""
    for name, raw in sheets.items():
        if isinstance(raw, pd.DataFrame) and find_header_row(raw, keywords) is not None:
            return name
    return None


def find_images(code: str, image_dir: Path | str) -> list[Path]:
    """Busca imágenes locales asociadas a un código de muestra (incluyendo alias)."""
    if not code or not image_dir:
        return []
    image_path = Path(image_dir)
    if not image_path.is_absolute():
        image_path = APP_DIR / image_path
    if not image_path.exists():
        return []

    codes_to_try = [code] + IMAGE_CODE_ALIASES.get(code.upper(), [])
    targets = [re.sub(r"[^A-Z0-9]", "", str(c).upper()) for c in codes_to_try if c]

    matches: list[Path] = []
    for file_path in sorted(image_path.iterdir()):
        if not file_path.is_file() or file_path.suffix.lower() not in IMAGE_EXTS:
            continue
        stem = re.sub(r"[^A-Z0-9]", "", file_path.stem.upper())
        if any(t and (stem == t or stem.startswith(t)) for t in targets):
            matches.append(file_path)
    return matches


def marker_color(categoria: str) -> str:
    """Color del marcador en el mapa según categoría/origen."""
    cat = norm_text(categoria)
    if "cakawa" in cat:
        return "#E67E22"  # Naranja
    if "patanemo" in cat:
        return "#27AE60"  # Verde
    if "tachira" in cat or "tapucaparo" in cat:
        return "#8E44AD"  # Morado
    if "lab" in cat:
        return "#2980B9"  # Azul
    if "cenidic" in cat:
        return "#16A085"  # Turquesa
    return "#C0392B"      # Rojo


# ============================================================
# CARGA CACHEADA CON SOPORTE DE CELDAS COMBINADAS
# ============================================================

def _read_xlsx_with_merged(file_bytes: bytes) -> dict[str, pd.DataFrame]:
    """
    Lee un archivo .xlsx con openpyxl propagando automáticamente el valor de
    las celdas combinadas (fundamental para categorías y orígenes en este Excel).
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheets: dict[str, pd.DataFrame] = {}

    for name in wb.sheetnames:
        ws = wb[name]
        # Construir mapa de celdas combinadas -> valor de celda superior izquierda
        merged_map: dict[tuple[int, int], Any] = {}
        for rng in ws.merged_cells.ranges:
            top_val = ws.cell(rng.min_row, rng.min_col).value
            if top_val is not None:
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        merged_map[(r, c)] = top_val

        # Determinar límites reales con datos para evitar cientos de filas vacías
        rows_data: list[list[Any]] = []
        max_col = ws.max_column or 0
        for r in range(1, (ws.max_row or 0) + 1):
            row_vals = []
            has_val = False
            for c in range(1, max_col + 1):
                v = ws.cell(r, c).value
                if v is None and (r, c) in merged_map:
                    v = merged_map[(r, c)]
                if v is not None:
                    has_val = True
                row_vals.append(v)
            if has_val or rows_data:
                rows_data.append(row_vals)

        # Recortar filas totalmente vacías al final
        while rows_data and all(v is None for v in rows_data[-1]):
            rows_data.pop()

        sheets[name] = pd.DataFrame(rows_data) if rows_data else pd.DataFrame()

    return sheets


@st.cache_data(show_spinner=False)
def load_excel_sheets(file_bytes: bytes, filename: str) -> dict[str, pd.DataFrame]:
    """Carga y cachea todas las hojas de un Excel."""
    if filename.lower().endswith(".xlsx"):
        try:
            return _read_xlsx_with_merged(file_bytes)
        except Exception:
            pass
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=None, header=None)


# ============================================================
# PARSEO Y CONSTRUCCIÓN DE TABLAS
# ============================================================

def build_muestras(sheets: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Construye la tabla limpia de características de las muestras."""
    if not sheets:
        return pd.DataFrame()

    sheet_name = next((n for n in sheets if norm_text(n) in {"muestras", "muestra"}), None)
    if sheet_name is None:
        sheet_name = find_sheet(sheets, ["muestra", "caracteristicas", "localizacion", "contactos"])
    if sheet_name is None:
        sheet_name = list(sheets.keys())[0]

    raw = sheets[sheet_name]
    if raw.empty or raw.shape[1] == 0:
        return pd.DataFrame()

    header_row = None
    for i in range(min(10, len(raw))):
        text = " | ".join(norm_text(v) for v in raw.iloc[i].tolist() if pd.notna(v))
        if "muestra" in text and "caracteristicas" in text:
            header_row = i
            break
    if header_row is None:
        header_row = 1 if len(raw) > 1 else 0

    header = [norm_text(v) for v in raw.iloc[header_row].tolist()]

    def col_idx(keywords: list[str], default: int | None) -> int | None:
        for i, h in enumerate(header):
            if any(k in h for k in keywords):
                return i
        if default is not None and default < raw.shape[1]:
            return default
        return None

    code_idx = col_idx(["muestra"], 2)
    car_idx = col_idx(["caracteristicas"], 3)
    desc_idx = col_idx(["cascaras y semillas"], 4)
    if desc_idx is None or desc_idx == car_idx:
        desc_idx = (car_idx + 1) if (car_idx is not None and car_idx + 1 < raw.shape[1]) else car_idx
    loc_idx = col_idx(["localizacion", "ubicacion", "coordenadas"], 10)
    contact_idx = col_idx(["contactos", "contacto"], 11)

    data = raw.iloc[header_row + 1 :].copy()

    # Detectar dinámicamente la columna de categoría (primera columna con datos antes de `code_idx`)
    cat_idx = None
    if code_idx is not None and code_idx > 0:
        for candidate_i in range(code_idx - 1, -1, -1):
            col_vals = data.iloc[:, candidate_i].dropna().astype(str).str.strip()
            col_vals = col_vals[col_vals != ""]
            if not col_vals.empty:
                cat_idx = candidate_i
                break

    def safe_col(idx: int | None) -> pd.Series:
        if idx is not None and idx < data.shape[1]:
            return data.iloc[:, idx]
        return pd.Series([""] * len(data), index=data.index)

    out = pd.DataFrame(index=data.index)
    cat_series = safe_col(cat_idx).replace("", np.nan).ffill()
    out["Categoria"] = cat_series
    out["Codigo"] = safe_col(code_idx)
    out["Caracteristicas"] = safe_col(car_idx)
    out["Descripcion"] = safe_col(desc_idx)
    out["Localizacion"] = safe_col(loc_idx)
    out["Contactos"] = safe_col(contact_idx)

    # Buscar coordenadas en toda la fila si no aparecieron en la columna esperada
    ok_coords = out["Localizacion"].map(parse_coords).notna()
    if (~ok_coords).any():
        for idx in out.index[~ok_coords]:
            for val in data.loc[idx]:
                coords = parse_coords(val)
                if coords is not None:
                    out.loc[idx, "Localizacion"] = f"{coords[0]}, {coords[1]}"
                    break

    out = out[out["Codigo"].notna()].copy()
    out["Codigo"] = out["Codigo"].astype(str).str.strip()
    out = out[~out["Codigo"].str.upper().isin(["MUESTRAS", "MUESTRA", ""])].copy()

    out["base_code"] = out["Codigo"].map(base_code)
    out = out[out["base_code"].str.contains(r"\d", regex=True, na=False)].copy()
    out["Nombre"] = [extract_sample_name(c, b) for c, b in zip(out["Codigo"], out["base_code"])]

    for col in ["Categoria", "Caracteristicas", "Descripcion", "Localizacion", "Contactos"]:
        out[col] = out[col].fillna("").astype(str).str.strip()
        out[col] = out[col].apply(lambda x: "" if x.lower() == "nan" else x)

    has_text = (out["Caracteristicas"] != "") | (out["Descripcion"] != "")
    has_coords = out["Localizacion"].map(parse_coords).notna()
    out = out[has_text | has_coords].copy()

    return out.reset_index(drop=True)


def build_analisis(sheets: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Construye la tabla limpia de resultados analíticos HPLC/UV (teobromina y cafeína)."""
    sheet_name = find_sheet(sheets, ["fecha", "muestra", "codigo", "teobromina", "cafeina"])
    if sheet_name is None:
        return pd.DataFrame()

    raw = sheets[sheet_name]
    header_row = find_header_row(raw, ["fecha", "muestra", "codigo", "teobromina", "cafeina"])
    if header_row is None:
        return pd.DataFrame()

    df = promote_header(raw, header_row)

    mapping = {
        "fecha": find_col(df, ["fecha"]),
        "muestra": find_col(df, ["muestra"], exclude=["codigo"]),
        "codigo": find_col(df, ["codigo"]),
        "area_teobromina": find_col(df, ["area teobromina"]),
        "area_cafeina": find_col(df, ["area cafeina"]),
        "t_ppm": find_col(df, ["tppm", "[tppm]", "t ppm"]),
        "c_ppm": find_col(df, ["cppm", "[cppm]", "c ppm"]),
        "t_mg": find_col(df, ["t (mg)", "t(mg)"]),
        "c_mg": find_col(df, ["c (mg)", "c(mg)"]),
        "t_mg_g": find_col(df, ["mg/g t cacao", "mg/g t"]),
        "c_mg_g": find_col(df, ["mg/g c cacao", "mg/g c"]),
        "tc": find_col(df, ["t/c"], exclude=["promedio"]),
        "promedio_tc": find_col(df, ["promedio t/c", "promedio"]),
    }

    out = pd.DataFrame(index=df.index)
    for std_name, orig_col in mapping.items():
        if orig_col is not None:
            out[std_name] = df[orig_col]

    if "codigo" not in out.columns:
        return pd.DataFrame()

    # Si `muestra` tiene celdas vacías por formato sin combinar (ej. .xls), propagar origen hacia abajo
    if "muestra" in out.columns:
        out["muestra"] = out["muestra"].replace(r"^\s*$", np.nan, regex=True).ffill()
    else:
        out["muestra"] = ""

    out["codigo"] = out["codigo"].astype("string").str.strip()
    out = out[out["codigo"].notna() & (out["codigo"] != "")].copy()

    numeric_cols = [
        "area_teobromina",
        "area_cafeina",
        "t_ppm",
        "c_ppm",
        "t_mg",
        "c_mg",
        "t_mg_g",
        "c_mg_g",
        "tc",
        "promedio_tc",
    ]
    for col in numeric_cols:
        if col not in out.columns:
            out[col] = np.nan
        out[col] = pd.to_numeric(out[col], errors="coerce")

    key_cols = ["area_teobromina", "area_cafeina", "t_ppm", "c_ppm", "t_mg_g", "c_mg_g"]
    out = out.dropna(subset=key_cols, how="all").copy()

    out["muestra"] = out["muestra"].fillna("").astype(str).str.strip()
    out["origen"] = out["muestra"].replace("", "Sin origen")
    out["base_code"] = out["codigo"].map(base_code)
    out = out[out["base_code"].str.contains(r"\d", regex=True, na=False)].copy()

    # Relación T/C calculada si falta
    ratio_ppm = out["t_ppm"] / out["c_ppm"]
    ratio_mg_g = out["t_mg_g"] / out["c_mg_g"]
    out["tc_calc"] = out["tc"].fillna(ratio_mg_g).fillna(ratio_ppm)
    out["tc_calc"] = out["tc_calc"].replace([np.inf, -np.inf], np.nan)

    if "fecha" in out.columns:
        try:
            out["fecha_dt"] = pd.to_datetime(out["fecha"], errors="coerce", format="mixed")
        except Exception:
            out["fecha_dt"] = pd.to_datetime(out["fecha"], errors="coerce")
        out["fecha_str"] = out["fecha_dt"].dt.strftime("%Y-%m-%d").fillna(out["fecha"].astype(str))
    else:
        out["fecha_dt"] = pd.NaT
        out["fecha_str"] = ""

    return out.reset_index(drop=True)


def build_samples(df_m: pd.DataFrame, df_a: pd.DataFrame) -> pd.DataFrame:
    """Tabla maestra combinando catálogo de muestras y resumen analítico."""
    codes_m = df_m["base_code"].tolist() if not df_m.empty else []
    codes_a = df_a["base_code"].tolist() if not df_a.empty else []
    all_codes = sorted(set(c for c in codes_m + codes_a if c))

    records = []
    for code in all_codes:
        m = df_m[df_m["base_code"] == code] if not df_m.empty else pd.DataFrame()
        a = df_a[df_a["base_code"] == code] if not df_a.empty else pd.DataFrame()

        if not m.empty:
            r = m.iloc[0]
            categoria = str(r.get("Categoria", "")).strip()
            nombre = str(r.get("Nombre", "")).strip()
            caracteristicas = str(r.get("Caracteristicas", "")).strip()
            descripcion = str(r.get("Descripcion", "")).strip()
            localizacion = str(r.get("Localizacion", "")).strip()
            contactos = str(r.get("Contactos", "")).strip()
        else:
            origen_vals = (
                [x for x in a["origen"].dropna().unique() if str(x).strip() and str(x) != "Sin origen"]
                if not a.empty and "origen" in a.columns
                else []
            )
            categoria = origen_vals[0] if origen_vals else "Sin categoría"
            nombre = ""
            caracteristicas = ""
            descripcion = ""
            localizacion = ""
            contactos = ""

        tc_mean = float(a["tc_calc"].mean()) if not a.empty and a["tc_calc"].notna().any() else np.nan
        records.append(
            {
                "base_code": code,
                "Nombre": nombre,
                "Categoria": categoria or "Sin categoría",
                "Caracteristicas": caracteristicas,
                "Descripcion": descripcion,
                "Localizacion": localizacion,
                "Contactos": contactos,
                "registros": len(a),
                "tc_mean": tc_mean,
            }
        )

    return pd.DataFrame(records)


def build_geo(df_m: pd.DataFrame, df_a: pd.DataFrame, agg_func: str = "mean") -> pd.DataFrame:
    """Construye la tabla georreferenciada con estadísticas de análisis por muestra."""
    if df_m.empty or "Localizacion" not in df_m.columns:
        return pd.DataFrame()

    rows = []
    for _, r in df_m.iterrows():
        coords = parse_coords(r.get("Localizacion", ""))
        if coords is None:
            continue
        rows.append(
            {
                "base_code": r["base_code"],
                "Nombre": r.get("Nombre", ""),
                "Categoria": r["Categoria"] or "Sin categoría",
                "Caracteristicas": r["Caracteristicas"],
                "lat": coords[0],
                "lon": coords[1],
            }
        )

    geo = pd.DataFrame(rows)
    if geo.empty:
        return geo

    if not df_a.empty:
        agg = (
            df_a.groupby("base_code")
            .agg(
                t_ppm=("t_ppm", agg_func),
                c_ppm=("c_ppm", agg_func),
                t_mg_g=("t_mg_g", agg_func),
                c_mg_g=("c_mg_g", agg_func),
                tc=("tc_calc", agg_func),
                tc_sd=("tc_calc", "std"),
                registros=("base_code", "size"),
            )
            .reset_index()
        )
        geo = geo.merge(agg, on="base_code", how="left")
    else:
        for col in ["t_ppm", "c_ppm", "t_mg_g", "c_mg_g", "tc", "tc_sd", "registros"]:
            geo[col] = np.nan

    return geo


def build_sample_summary(df_a: pd.DataFrame, t_col: str, c_col: str, unit: str) -> pd.DataFrame:
    """Genera tabla resumen estadística (n, Media, DE, CV%) por muestra."""
    if df_a.empty:
        return pd.DataFrame()

    rows = []
    for code, grp in df_a.groupby("base_code"):
        orig_vals = [x for x in grp["origen"].dropna().unique() if x != "Sin origen"]
        origen = orig_vals[0] if orig_vals else "Sin origen"
        t_vals = grp[t_col].dropna()
        c_vals = grp[c_col].dropna()
        tc_vals = grp["tc_calc"].dropna()

        t_mean = t_vals.mean() if len(t_vals) else np.nan
        t_sd = t_vals.std(ddof=1) if len(t_vals) > 1 else 0.0
        c_mean = c_vals.mean() if len(c_vals) else np.nan
        c_sd = c_vals.std(ddof=1) if len(c_vals) > 1 else 0.0
        tc_mean = tc_vals.mean() if len(tc_vals) else np.nan
        tc_sd = tc_vals.std(ddof=1) if len(tc_vals) > 1 else 0.0
        cv_tc = (tc_sd / tc_mean * 100.0) if (pd.notna(tc_mean) and tc_mean > 0 and len(tc_vals) > 1) else np.nan
        perfil, _ = classify_tc(tc_mean)

        rows.append(
            {
                "Muestra": code,
                "Origen": origen,
                "n": len(grp),
                f"Teobromina Media ({unit})": round(t_mean, 3) if pd.notna(t_mean) else np.nan,
                f"Teobromina DE ({unit})": round(t_sd, 3) if pd.notna(t_sd) else np.nan,
                f"Cafeína Media ({unit})": round(c_mean, 3) if pd.notna(c_mean) else np.nan,
                f"Cafeína DE ({unit})": round(c_sd, 3) if pd.notna(c_sd) else np.nan,
                "T/C Media": round(tc_mean, 3) if pd.notna(tc_mean) else np.nan,
                "T/C DE": round(tc_sd, 3) if pd.notna(tc_sd) else np.nan,
                "CV% T/C": round(cv_tc, 2) if pd.notna(cv_tc) else np.nan,
                "Perfil orientativo": perfil.split("(")[0].strip(),
            }
        )

    return pd.DataFrame(rows).sort_values("T/C Media", ascending=False).reset_index(drop=True)


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Datos") -> bytes:
    """Exporta un DataFrame a bytes .xlsx para descarga directa."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buf.getvalue()


# ============================================================
# GRÁFICOS PLOTLY
# ============================================================

def apply_clean_layout(fig: go.Figure) -> go.Figure:
    fig.update_layout(
        template="plotly_white",
        font=dict(family="sans-serif", color="#2B1B17"),
        title_font=dict(size=16, color="#3E2318"),
        margin=dict(l=40, r=25, t=55, b=45),
        legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
    )
    return fig


def make_scatter_tc(
    df: pd.DataFrame,
    t_col: str,
    c_col: str,
    color_col: str | None = "origen",
    title: str = "Teobromina vs Cafeína",
    unit: str = "",
    show_iso_ratios: bool = False,
) -> go.Figure:
    """Gráfico de dispersión Teobromina vs Cafeína con línea de tendencia y líneas iso-T/C."""
    d = df.dropna(subset=[t_col, c_col]).copy()
    if d.empty:
        return go.Figure()

    hover_cols = [c for c in ["fecha_str", "codigo", "origen", "base_code", "tc_calc"] if c in d.columns]
    color = color_col if color_col and color_col in d.columns else None

    x_label = f"Cafeína ({unit})" if unit else "Cafeína"
    y_label = f"Teobromina ({unit})" if unit else "Teobromina"

    fig = px.scatter(
        d,
        x=c_col,
        y=t_col,
        color=color,
        hover_data=hover_cols if hover_cols else None,
        labels={c_col: x_label, t_col: y_label, "tc_calc": "T/C", "fecha_str": "Fecha"},
        title=title,
        color_discrete_sequence=px.colors.qualitative.Dark24,
    )
    fig.update_traces(marker=dict(size=9, line=dict(width=1, color="white")))

    # Líneas de iso-relación T/C (pendientes constantes)
    x_max = float(d[c_col].max()) * 1.08
    y_max = float(d[t_col].max()) * 1.12
    if show_iso_ratios and x_max > 0:
        for ratio_val, label_txt, col_line in [
            (3.5, "T/C = 3.5 (límite Criollo)", "#2E8B57"),
            (6.5, "T/C = 6.5 (límite Trinitario)", "#B8860B"),
            (10.0, "T/C = 10.0 (Forastero alto)", "#8B4513"),
        ]:
            x_end = min(x_max, y_max / ratio_val)
            if x_end > 0:
                fig.add_scatter(
                    x=[0, x_end],
                    y=[0, x_end * ratio_val],
                    mode="lines",
                    name=label_txt,
                    line=dict(dash="dot", width=1.4, color=col_line),
                    hoverinfo="name",
                )

    # Línea de regresión lineal con R²
    x = d[c_col].astype(float)
    y = d[t_col].astype(float)
    if len(x) >= 3 and x.std() > 0:
        slope, intercept = np.polyfit(x, y, 1)
        r = x.corr(y)
        r2 = r ** 2 if pd.notna(r) else np.nan
        x_line = np.linspace(float(x.min()), float(x.max()), 100)
        fig.add_scatter(
            x=x_line,
            y=slope * x_line + intercept,
            mode="lines",
            name=f"Tendencia (R² = {r2:.2f})",
            line=dict(dash="dash", width=2, color="#4A2C2A"),
        )

    return apply_clean_layout(fig)


def make_bar_average(
    df: pd.DataFrame,
    value_col: str,
    label: str,
    agg_func: str = "mean",
    color_by_origin: bool = True,
) -> go.Figure:
    """Barras de promedio (± DE) o mediana por muestra."""
    d = df.dropna(subset=["base_code", value_col]).copy()
    if d.empty:
        return go.Figure()

    agg_dict: dict[str, tuple[str, Any]] = {
        "val": (value_col, agg_func),
        "sd": (value_col, "std"),
        "n": (value_col, "size"),
    }
    if "origen" in d.columns:
        agg_dict["origen"] = ("origen", lambda s: s.mode().iloc[0] if not s.mode().empty else "Sin origen")

    g = d.groupby("base_code", as_index=False).agg(**agg_dict)
    g["sd"] = g["sd"].fillna(0.0)
    g = g.sort_values("val", ascending=False)
    stat_word = "Mediana" if agg_func == "median" else "Promedio"

    fig = px.bar(
        g,
        x="base_code",
        y="val",
        error_y="sd" if agg_func == "mean" else None,
        color="origen" if (color_by_origin and "origen" in g.columns) else None,
        text_auto=".2f",
        hover_data=["n", "sd"],
        labels={"base_code": "Muestra", "val": label, "origen": "Origen", "sd": "DE"},
        title=f"{stat_word} de {label}" + (" (± DE)" if agg_func == "mean" else ""),
        color_discrete_sequence=px.colors.qualitative.Set2,
    )
    fig.update_layout(xaxis_tickangle=-35)
    return apply_clean_layout(fig)


# ============================================================
# ENCABEZADO
# ============================================================

st.title("🍫 Cacao T/C — Análisis de Teobromina y Cafeína")
st.caption(
    "Plataforma interactiva para la caracterización físico-química, mapeo geográfico y "
    "evaluación de la relación teobromina/cafeína (T/C) en muestras de cacao."
)


# ============================================================
# BARRA LATERAL
# ============================================================

st.sidebar.title("⚙️ Configuración")

uploaded_file = st.sidebar.file_uploader(
    "Cargar archivo Excel propio (.xlsx / .xls)",
    type=["xlsx", "xls"],
    help="Si no subes un archivo, se cargará automáticamente el dataset incluido del proyecto.",
)

image_dir_input = st.sidebar.text_input(
    "Carpeta de imágenes",
    value="imagenes",
    help="Ruta relativa a la app o absoluta donde se encuentran las fotos de las muestras.",
)

st.sidebar.markdown("### 📐 Unidades y Estadística")

metric = st.sidebar.radio(
    "Unidad de concentración",
    options=["mg/g", "ppm"],
    horizontal=True,
    help="mg/g = mg por gramo de cacao seco; ppm = concentración medida en el extracto.",
)

use_median = st.sidebar.checkbox(
    "Usar mediana en lugar de promedio",
    value=False,
    help="Recomendado cuando existen réplicas con dispersión asimétrica.",
)

show_tc_bands = st.sidebar.checkbox(
    "Mostrar bandas referenciales T/C",
    value=True,
    help="Superpone rangos bibliográficos orientativos (Criollo, Trinitario, Forastero).",
)

st.sidebar.markdown("### 🧹 Filtro de valores extremos")

exclude_extremos = st.sidebar.checkbox(
    "Excluir valores extremos (outliers)",
    value=True,
    help="Filtra registros anómalos con concentraciones fuera de rango analítico.",
)

max_conc = st.sidebar.number_input(
    "Concentración máxima permitida",
    min_value=1.0,
    value=100.0,
    step=10.0,
    help="Excluye registros donde teobromina o cafeína superen este umbral (en ppm o mg/g).",
)

agg_func = "median" if use_median else "mean"
if metric == "mg/g":
    t_col, c_col, unit = "t_mg_g", "c_mg_g", "mg/g"
else:
    t_col, c_col, unit = "t_ppm", "c_ppm", "ppm"


# ============================================================
# CARGA DEL EXCEL
# ============================================================

sheets: dict[str, pd.DataFrame] = {}

if uploaded_file is not None:
    try:
        sheets = load_excel_sheets(uploaded_file.getvalue(), uploaded_file.name)
        st.sidebar.success(f"Excel cargado: {uploaded_file.name}")
    except Exception as e:
        st.sidebar.error(f"Error leyendo el Excel: {e}")
else:
    excel_path = next((p for p in DEFAULT_EXCEL_CANDIDATES if p.exists()), None)
    if excel_path is not None:
        try:
            sheets = load_excel_sheets(excel_path.read_bytes(), excel_path.name)
            st.sidebar.success(f"Dataset activo: {excel_path.name}")
        except Exception as e:
            st.sidebar.error(f"Error leyendo {excel_path.name}: {e}")
    else:
        st.info(
            "No se encontró el archivo Excel por defecto (`data/data.xlsx`). "
            "Sube un archivo `.xlsx` desde la barra lateral para comenzar."
        )
        st.stop()

if not sheets:
    st.warning("No se pudo leer ninguna hoja del Excel.")
    st.stop()

df_m = build_muestras(sheets)
df_a_all = build_analisis(sheets)

# Filtro de valores extremos con trazabilidad de registros excluidos
df_a = df_a_all.copy()
df_excluded = pd.DataFrame()

if exclude_extremos and not df_a.empty:
    mask = pd.Series(True, index=df_a.index)
    for col in ["t_ppm", "c_ppm", "t_mg_g", "c_mg_g"]:
        if col in df_a.columns:
            mask &= df_a[col].isna() | ((df_a[col] >= 0) & (df_a[col] <= max_conc))
    df_excluded = df_a[~mask].copy()
    df_a = df_a[mask].copy()

# Filtro global por origen en barra lateral
if not df_a.empty:
    all_origenes = sorted(df_a["origen"].dropna().unique().tolist())
    st.sidebar.markdown("### 🌎 Filtro global por origen")
    selected_origenes_global = st.sidebar.multiselect(
        "Orígenes activos",
        options=all_origenes,
        default=all_origenes,
    )
    if selected_origenes_global:
        df_a = df_a[df_a["origen"].isin(selected_origenes_global)].copy()

if not df_excluded.empty:
    st.sidebar.warning(
        f"Se excluyeron **{len(df_excluded)}** registros por valores extremos (> {max_conc:g}). "
        "Puedes inspeccionarlos en la pestaña *Análisis*."
    )

st.sidebar.markdown("---")
st.sidebar.caption(
    f"Hojas detectadas: **{len(sheets)}** · Muestras catalogadas: **{len(df_m)}** · "
    f"Registros activos: **{len(df_a)}**"
)

df_samples = build_samples(df_m, df_a)
df_geo = build_geo(df_m, df_a, agg_func=agg_func)
df_summary = build_sample_summary(df_a, t_col, c_col, unit)


# ============================================================
# PESTAÑAS PRINCIPALES
# ============================================================

(
    tab_resumen,
    tab_mapa,
    tab_muestras,
    tab_comparar,
    tab_analisis,
    tab_relacion,
) = st.tabs(
    [
        "📊 Resumen",
        "🗺️ Mapa",
        "🫘 Muestras",
        "⚖️ Comparador",
        "🧪 Análisis",
        "📈 Relación T/C",
    ]
)


# ============================================================
# TAB 1: RESUMEN
# ============================================================

with tab_resumen:
    if df_a.empty:
        st.info("No hay registros analíticos disponibles con los filtros actuales.")
    else:
        k1, k2, k3, k4, k5 = st.columns(5)

        t_summary = df_a[t_col].median() if use_median else df_a[t_col].mean()
        c_summary = df_a[c_col].median() if use_median else df_a[c_col].mean()
        ratio_summary = df_a["tc_calc"].median() if use_median else df_a["tc_calc"].mean()
        stat_lbl = "mediana" if use_median else "promedio"

        k1.metric("Muestras analizadas", int(df_a["base_code"].nunique()))
        k2.metric("Réplicas / registros", len(df_a))
        k3.metric(f"Teobromina {stat_lbl} ({unit})", fmt(t_summary))
        k4.metric(f"Cafeína {stat_lbl} ({unit})", fmt(c_summary))
        k5.metric(f"Relación T/C {stat_lbl}", fmt(ratio_summary))

        st.markdown("---")

        col_a, col_b = st.columns(2)
        with col_a:
            st.plotly_chart(
                make_bar_average(df_a, t_col, f"Teobromina ({unit})", agg_func=agg_func),
                width="stretch",
            )
        with col_b:
            st.plotly_chart(
                make_bar_average(df_a, c_col, f"Cafeína ({unit})", agg_func=agg_func),
                width="stretch",
            )

        st.plotly_chart(
            make_scatter_tc(
                df_a,
                t_col=t_col,
                c_col=c_col,
                color_col="origen",
                title=f"Dispersión Teobromina vs Cafeína por origen ({unit})",
                unit=unit,
                show_iso_ratios=show_tc_bands,
            ),
            width="stretch",
        )

        st.subheader("📋 Resumen estadístico por muestra")
        st.dataframe(df_summary, width="stretch", hide_index=True)

        dl1, dl2, _ = st.columns([1, 1, 3])
        with dl1:
            st.download_button(
                "📥 Descargar resumen (CSV)",
                data=df_summary.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"resumen_cacao_tc_{metric.replace('/', '_')}.csv",
                mime="text/csv",
                width="stretch",
            )
        with dl2:
            st.download_button(
                "📥 Descargar resumen (Excel)",
                data=to_excel_bytes(df_summary, sheet_name="Resumen_TC"),
                file_name=f"resumen_cacao_tc_{metric.replace('/', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )


# ============================================================
# TAB 2: MAPA GEOGRÁFICO
# ============================================================

with tab_mapa:
    if not HAS_FOLIUM:
        st.error("Falta instalar `folium` y `streamlit-folium`.")
    elif df_geo.empty:
        st.info("No hay muestras con coordenadas válidas (`lat, lon`). Revisa el diagnóstico abajo.")
    else:
        st.markdown("### 🗺️ Distribución geográfica de las muestras de cacao")
        map_c1, map_c2 = st.columns([2, 1])
        with map_c1:
            st.caption(
                "Haz clic sobre cualquier marcador para ver concentraciones de teobromina, "
                "cafeína, relación T/C y características de la muestra."
            )
        with map_c2:
            tile_choice = st.selectbox(
                "Capa base del mapa",
                options=["OpenStreetMap", "CartoDB Positron", "Satélite (Esri)"],
                index=0,
            )

        center_lat = float(df_geo["lat"].mean())
        center_lon = float(df_geo["lon"].mean())

        if tile_choice == "CartoDB Positron":
            mapa = folium.Map(location=[center_lat, center_lon], zoom_start=7, tiles="CartoDB positron")
        elif tile_choice == "Satélite (Esri)":
            mapa = folium.Map(
                location=[center_lat, center_lon],
                zoom_start=7,
                tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
                attr="Esri World Imagery",
            )
        else:
            mapa = folium.Map(location=[center_lat, center_lon], zoom_start=7, tiles="OpenStreetMap")

        for _, r in df_geo.iterrows():
            color = marker_color(r["Categoria"])
            tiene_datos = pd.notna(r.get("tc", np.nan))
            nombre_txt = f" — {r['Nombre']}" if str(r.get("Nombre", "")).strip() else ""

            if tiene_datos:
                t_val = r.get(t_col, np.nan)
                c_val = r.get(c_col, np.nan)
                tc_val = r.get("tc", np.nan)
                perfil_txt, _ = classify_tc(tc_val)
                radius = float(np.clip(7 + (tc_val if pd.notna(tc_val) else 2) * 0.7, 7, 16))
                popup_html = f"""
                <div style="font-family:Arial,sans-serif;font-size:12px;line-height:1.55;min-width:210px;">
                  <b style="font-size:14px;color:#4A2C2A;">{r['base_code']}{nombre_txt}</b><br>
                  <i style="color:#666;">{r['Categoria']}</i>
                  <hr style="margin:5px 0;">
                  <b>Teobromina:</b> {fmt(t_val)} {unit}<br>
                  <b>Cafeína:</b> {fmt(c_val)} {unit}<br>
                  <b>Relación T/C:</b> {fmt(tc_val)}<br>
                  <b>Perfil:</b> {perfil_txt}<br>
                  <b>Réplicas:</b> {int(r['registros']) if pd.notna(r['registros']) else 0}
                </div>
                """
            else:
                radius = 7.0
                popup_html = f"""
                <div style="font-family:Arial,sans-serif;font-size:12px;line-height:1.55;min-width:200px;">
                  <b style="font-size:14px;color:#4A2C2A;">{r['base_code']}{nombre_txt}</b><br>
                  <i style="color:#666;">{r['Categoria']}</i>
                  <hr style="margin:5px 0;">
                  Sin datos analíticos activos.
                </div>
                """

            folium.CircleMarker(
                location=[r["lat"], r["lon"]],
                radius=radius,
                color=color,
                weight=2,
                fill=True,
                fill_color=color,
                fill_opacity=0.8,
                tooltip=f"{r['base_code']}{nombre_txt} · T/C: {fmt(r.get('tc', np.nan))}",
                popup=folium.Popup(popup_html, max_width=320),
            ).add_to(mapa)

        st_folium(mapa, height=580, use_container_width=True, returned_objects=[])

        st.caption(
            "Colores por origen: 🟠 CAKAWA · 🟢 PATANEMO · 🟣 Táchira · 🔵 Muestras Lab · "
            "🟢 CENIDIC · El tamaño del círculo refleja la relación T/C."
        )

        sin_coords = sorted(set(df_m["base_code"]) - set(df_geo["base_code"]))
        if sin_coords:
            with st.expander(f"Muestras sin coordenadas geográficas ({len(sin_coords)})"):
                st.write(", ".join(sin_coords))
                st.caption(
                    "Agrega coordenadas `lat, lon` en la columna `Localizacion Geografica` "
                    "del Excel para visualizarlas en el mapa."
                )

    with st.expander("🔎 Diagnóstico de coordenadas"):
        if df_m.empty:
            st.write("No hay datos de la hoja Muestras.")
        else:
            diag = df_m[["base_code", "Nombre", "Categoria", "Localizacion"]].copy()
            diag["coordenadas_parseadas"] = diag["Localizacion"].map(parse_coords)
            diag["ok"] = diag["coordenadas_parseadas"].notna()
            st.dataframe(diag, width="stretch", hide_index=True)
            st.caption(
                f"Con coordenadas válidas: **{int(diag['ok'].sum())}** | "
                f"Sin coordenadas: **{int((~diag['ok']).sum())}**"
            )


# ============================================================
# TAB 3: FICHA DE MUESTRAS
# ============================================================

with tab_muestras:
    if df_samples.empty:
        st.warning("No se encontraron muestras válidas en el Excel.")
    else:
        df_samples_sorted = df_samples.sort_values("base_code")

        label_map: dict[str, str] = {}
        for _, r in df_samples_sorted.iterrows():
            nombre = str(r.get("Nombre", "")).strip()
            extra = nombre if nombre else str(r["Caracteristicas"]).strip()
            if len(extra) > 65:
                extra = extra[:65] + "…"
            lbl = f"{r['base_code']} · {r['Categoria']}"
            if extra:
                lbl += f" — {extra}"
            label_map[r["base_code"]] = lbl

        selected_code = st.selectbox(
            "Selecciona una muestra para ver su ficha completa",
            options=df_samples_sorted["base_code"].tolist(),
            format_func=lambda x: label_map.get(x, x),
        )

        row = df_samples_sorted[df_samples_sorted["base_code"] == selected_code].iloc[0]
        sub = df_a[df_a["base_code"] == selected_code].copy() if not df_a.empty else pd.DataFrame()
        images = find_images(selected_code, image_dir_input)

        col_img, col_info = st.columns([1, 2], gap="large")

        with col_img:
            if images:
                st.image(str(images[0]), caption=f"Muestra {selected_code}", width="stretch")
                if len(images) > 1:
                    with st.expander(f"Ver {len(images) - 1} imagen(es) adicional(es)"):
                        for img_p in images[1:]:
                            st.image(str(img_p), caption=img_p.name, width="stretch")
            else:
                st.info(
                    f"No se encontró fotografía para `{selected_code}` en `{image_dir_input}`."
                )

        with col_info:
            titulo = f"{selected_code}" + (f" — {row['Nombre']}" if str(row["Nombre"]).strip() else "")
            st.subheader(titulo)

            tc_sample = sub["tc_calc"].mean() if not sub.empty and sub["tc_calc"].notna().any() else np.nan
            perfil_lbl, perfil_css = classify_tc(tc_sample)
            st.markdown(
                f'<span class="tc-badge {perfil_css}">{perfil_lbl}</span>',
                unsafe_allow_html=True,
            )
            st.markdown("")

            st.markdown(f"**Categoría / Origen:** {row['Categoria']}")
            if str(row["Caracteristicas"]).strip():
                st.markdown(f"**Características generales:** {row['Caracteristicas']}")
            if str(row["Descripcion"]).strip():
                st.markdown(f"**Cáscaras y semillas:** {row['Descripcion']}")

            coords = parse_coords(row.get("Localizacion", ""))
            if coords:
                maps_url = f"https://www.google.com/maps?q={coords[0]},{coords[1]}"
                st.markdown(
                    f"**Coordenadas:** `{coords[0]:.5f}, {coords[1]:.5f}` · "
                    f"[Abrir en Google Maps]({maps_url})"
                )
            elif str(row["Localizacion"]).strip():
                st.markdown(f"**Localización:** {row['Localizacion']}")

            if str(row["Contactos"]).strip():
                st.markdown(f"**Contactos:** {row['Contactos']}")

        st.markdown("---")

        if sub.empty:
            st.info("No hay registros analíticos para esta muestra con los filtros actuales.")
        else:
            sm1, sm2, sm3, sm4 = st.columns(4)
            t_m, t_s = sub[t_col].mean(), sub[t_col].std(ddof=1)
            c_m, c_s = sub[c_col].mean(), sub[c_col].std(ddof=1)
            tc_m, tc_s = sub["tc_calc"].mean(), sub["tc_calc"].std(ddof=1)
            cv_val = (tc_s / tc_m * 100) if (len(sub) > 1 and pd.notna(tc_m) and tc_m > 0) else np.nan

            sm1.metric(f"Teobromina ({unit})", f"{fmt(t_m)} ± {fmt(t_s)}" if len(sub) > 1 else fmt(t_m))
            sm2.metric(f"Cafeína ({unit})", f"{fmt(c_m)} ± {fmt(c_s)}" if len(sub) > 1 else fmt(c_m))
            sm3.metric("Relación T/C", f"{fmt(tc_m)} ± {fmt(tc_s)}" if len(sub) > 1 else fmt(tc_m))
            sm4.metric("Réplicas / CV% T/C", f"n={len(sub)} · {fmt(cv_val, 1)}%" if pd.notna(cv_val) else f"n={len(sub)}")

            table_cols = [c for c in ["fecha_str", "origen", "codigo", t_col, c_col, "tc_calc"] if c in sub.columns]
            display_names = {
                "fecha_str": "Fecha",
                "origen": "Origen",
                "codigo": "Código réplica",
                t_col: f"Teobromina ({unit})",
                c_col: f"Cafeína ({unit})",
                "tc_calc": "T/C",
            }
            st.dataframe(sub[table_cols].rename(columns=display_names), width="stretch", hide_index=True)

            ch1, ch2 = st.columns(2)
            with ch1:
                st.plotly_chart(
                    make_scatter_tc(
                        sub,
                        t_col=t_col,
                        c_col=c_col,
                        color_col="codigo",
                        title=f"Dispersión T vs C · {selected_code}",
                        unit=unit,
                    ),
                    width="stretch",
                )
            with ch2:
                d_plot = sub.dropna(subset=[t_col, c_col]).reset_index(drop=True)
                if not d_plot.empty:
                    x_labels = [
                        f"R{i + 1} ({row_p['fecha_str']})" if row_p["fecha_str"] else f"Réplica {i + 1}"
                        for i, row_p in d_plot.iterrows()
                    ]
                    fig_rep = go.Figure()
                    fig_rep.add_bar(x=x_labels, y=d_plot[t_col], name="Teobromina", marker_color="#7B3F00")
                    fig_rep.add_bar(x=x_labels, y=d_plot[c_col], name="Cafeína", marker_color="#D4A373")
                    fig_rep.update_layout(
                        barmode="group",
                        title=f"Concentraciones por réplica · {selected_code}",
                        xaxis_title="Réplica / Fecha",
                        yaxis_title=unit,
                    )
                    st.plotly_chart(apply_clean_layout(fig_rep), width="stretch")


# ============================================================
# TAB 4: COMPARADOR DE MUESTRAS
# ============================================================

with tab_comparar:
    st.subheader("⚖️ Comparación lado a lado entre muestras")
    if df_a.empty:
        st.info("No hay datos analíticos disponibles para comparar.")
    else:
        available_codes = sorted(df_a["base_code"].unique().tolist())
        default_cmp = available_codes[: min(4, len(available_codes))]
        cmp_codes = st.multiselect(
            "Selecciona entre 2 y 6 muestras para comparar",
            options=available_codes,
            default=default_cmp,
            max_selections=6,
        )

        if len(cmp_codes) < 2:
            st.info("Selecciona al menos 2 muestras para visualizar la comparación.")
        else:
            cmp_df = df_a[df_a["base_code"].isin(cmp_codes)].copy()
            cmp_agg = (
                cmp_df.groupby("base_code", as_index=False)
                .agg(
                    Teobromina=(t_col, agg_func),
                    Cafeina=(c_col, agg_func),
                    TC=("tc_calc", agg_func),
                    n=("tc_calc", "size"),
                )
                .sort_values("TC", ascending=False)
            )

            # Miniaturas de las muestras seleccionadas
            cols_thumb = st.columns(len(cmp_codes))
            for col_w, code in zip(cols_thumb, cmp_agg["base_code"].tolist()):
                with col_w:
                    imgs = find_images(code, image_dir_input)
                    if imgs:
                        st.image(str(imgs[0]), caption=code, width="stretch")
                    else:
                        st.markdown(f"**{code}**")
                    r_cmp = cmp_agg[cmp_agg["base_code"] == code].iloc[0]
                    st.caption(f"T/C: **{fmt(r_cmp['TC'])}** (n={int(r_cmp['n'])})")

            c_g1, c_g2 = st.columns(2)
            with c_g1:
                fig_grp = go.Figure()
                fig_grp.add_bar(
                    x=cmp_agg["base_code"],
                    y=cmp_agg["Teobromina"],
                    name=f"Teobromina ({unit})",
                    marker_color="#6F3715",
                    text=cmp_agg["Teobromina"].round(2),
                    textposition="outside",
                )
                fig_grp.add_bar(
                    x=cmp_agg["base_code"],
                    y=cmp_agg["Cafeina"],
                    name=f"Cafeína ({unit})",
                    marker_color="#C9975B",
                    text=cmp_agg["Cafeina"].round(2),
                    textposition="outside",
                )
                fig_grp.update_layout(
                    barmode="group",
                    title=f"Teobromina vs Cafeína ({unit})",
                    yaxis_title=unit,
                )
                st.plotly_chart(apply_clean_layout(fig_grp), width="stretch")

            with c_g2:
                fig_tc_cmp = px.bar(
                    cmp_agg,
                    x="base_code",
                    y="TC",
                    color="base_code",
                    text_auto=".2f",
                    title="Comparación de relación T/C",
                    labels={"base_code": "Muestra", "TC": "Relación T/C"},
                    color_discrete_sequence=px.colors.qualitative.Set2,
                )
                if show_tc_bands:
                    fig_tc_cmp.add_hline(y=3.5, line_dash="dot", line_color="#2E8B57", annotation_text="3.5 Criollo")
                    fig_tc_cmp.add_hline(y=6.5, line_dash="dot", line_color="#B8860B", annotation_text="6.5 Trinitario")
                st.plotly_chart(apply_clean_layout(fig_tc_cmp), width="stretch")

            st.dataframe(
                df_summary[df_summary["Muestra"].isin(cmp_codes)],
                width="stretch",
                hide_index=True,
            )


# ============================================================
# TAB 5: TABLA DE ANÁLISIS Y EXPORTACIÓN
# ============================================================

with tab_analisis:
    if df_a.empty:
        st.info("No hay registros analíticos disponibles.")
    else:
        f1, f2, f3 = st.columns([2, 2, 1.5])
        origenes_opt = sorted(df_a["origen"].dropna().unique().tolist())
        codigos_opt = sorted(df_a["base_code"].dropna().unique().tolist())

        with f1:
            sel_origen = st.multiselect("Filtrar por origen", options=origenes_opt, default=origenes_opt)
        with f2:
            sel_codigos = st.multiselect("Filtrar por muestra", options=codigos_opt, default=codigos_opt)
        with f3:
            tc_min_val = float(df_a["tc_calc"].min()) if df_a["tc_calc"].notna().any() else 0.0
            tc_max_val = float(df_a["tc_calc"].max()) if df_a["tc_calc"].notna().any() else 15.0
            if tc_max_val > tc_min_val:
                tc_range = st.slider(
                    "Rango de T/C",
                    min_value=round(tc_min_val, 2),
                    max_value=round(tc_max_val, 2),
                    value=(round(tc_min_val, 2), round(tc_max_val, 2)),
                )
            else:
                tc_range = (tc_min_val, tc_max_val)

        sub_a = df_a[
            df_a["origen"].isin(sel_origen)
            & df_a["base_code"].isin(sel_codigos)
            & (df_a["tc_calc"].isna() | df_a["tc_calc"].between(tc_range[0], tc_range[1]))
        ].copy()

        table_cols = [
            c
            for c in [
                "fecha_str",
                "origen",
                "base_code",
                "codigo",
                "area_teobromina",
                "area_cafeina",
                t_col,
                c_col,
                "tc_calc",
            ]
            if c in sub_a.columns
        ]
        display_names = {
            "fecha_str": "Fecha",
            "origen": "Origen",
            "base_code": "Muestra",
            "codigo": "Código réplica",
            "area_teobromina": "Área Teobromina",
            "area_cafeina": "Área Cafeína",
            t_col: f"Teobromina ({unit})",
            c_col: f"Cafeína ({unit})",
            "tc_calc": "T/C",
        }
        export_df = sub_a[table_cols].rename(columns=display_names)

        st.dataframe(export_df, width="stretch", hide_index=True)

        d1, d2, _ = st.columns([1, 1, 3])
        with d1:
            st.download_button(
                "📥 Descargar tabla filtrada (CSV)",
                data=export_df.to_csv(index=False).encode("utf-8-sig"),
                file_name="analisis_cacao_filtrado.csv",
                mime="text/csv",
                width="stretch",
            )
        with d2:
            st.download_button(
                "📥 Descargar tabla filtrada (Excel)",
                data=to_excel_bytes(export_df, sheet_name="Analisis_Filtrado"),
                file_name="analisis_cacao_filtrado.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )

        if not sub_a.empty:
            st.plotly_chart(
                make_scatter_tc(
                    sub_a,
                    t_col=t_col,
                    c_col=c_col,
                    color_col="base_code",
                    title=f"Teobromina vs Cafeína (datos filtrados, {unit})",
                    unit=unit,
                ),
                width="stretch",
            )

    if not df_excluded.empty:
        with st.expander(f"⚠️ Ver {len(df_excluded)} registro(s) excluidos por valores extremos"):
            st.caption(
                f"Estos registros superaron el límite configurado ({max_conc:g}) y se excluyeron de los gráficos "
                "para evitar distorsiones. Puedes desactivar el filtro en la barra lateral."
            )
            excl_cols = [c for c in ["fecha_str", "origen", "codigo", "t_ppm", "c_ppm", "t_mg_g", "c_mg_g", "tc_calc"] if c in df_excluded.columns]
            st.dataframe(df_excluded[excl_cols], width="stretch", hide_index=True)


# ============================================================
# TAB 6: RELACIÓN T/C Y QUIMIOMETRÍA
# ============================================================

with tab_relacion:
    if df_a.empty:
        st.info("No hay datos de análisis para calcular la relación T/C.")
    else:
        st.caption(
            "La relación Teobromina/Cafeína (T/C) es un marcador quimiométrico clásico en cacao: "
            "valores bajos (< 3.5) suelen asociarse a perfiles tipo **Criollo**, intermedios (3.5–6.5) "
            "a **Trinitario / Híbrido** y altos (> 6.5) a **Forastero** (rangos referenciales)."
        )

        d = df_a.dropna(subset=[t_col, c_col]).copy()
        corr = float(d[t_col].corr(d[c_col])) if len(d) >= 3 else np.nan
        r2 = corr ** 2 if pd.notna(corr) else np.nan
        mean_ratio = df_a["tc_calc"].median() if use_median else df_a["tc_calc"].mean()
        sd_ratio = df_a["tc_calc"].std(ddof=1) if len(df_a) > 1 else np.nan

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Registros analizados", len(d))
        m2.metric("Correlación Pearson (r)", fmt(corr, 3))
        m3.metric("Coeficiente R²", fmt(r2, 3))
        m4.metric(f"T/C {'mediana' if use_median else 'promedio'} ± DE", f"{fmt(mean_ratio)} ± {fmt(sd_ratio)}")

        st.plotly_chart(
            make_scatter_tc(
                df_a,
                t_col=t_col,
                c_col=c_col,
                color_col="origen",
                title=f"Relación Teobromina vs Cafeína con líneas iso-T/C ({unit})",
                unit=unit,
                show_iso_ratios=show_tc_bands,
            ),
            width="stretch",
        )

        # Gráfico de relación T/C por muestra con bandas referenciales
        ratio_df = (
            df_a.dropna(subset=["tc_calc", "base_code"])
            .groupby("base_code", as_index=False)
            .agg(
                tc=("tc_calc", agg_func),
                sd=("tc_calc", "std"),
                origen=("origen", lambda s: s.mode().iloc[0] if not s.mode().empty else "Sin origen"),
                n=("tc_calc", "size"),
            )
            .sort_values("tc", ascending=False)
        )
        ratio_df["sd"] = ratio_df["sd"].fillna(0.0)

        if not ratio_df.empty:
            fig_ratio = px.bar(
                ratio_df,
                x="base_code",
                y="tc",
                error_y="sd" if agg_func == "mean" else None,
                color="origen",
                text_auto=".2f",
                hover_data=["n", "sd"],
                labels={"base_code": "Muestra", "tc": "Relación T/C", "origen": "Origen"},
                title=f"Relación T/C ({'mediana' if use_median else 'promedio ± DE'}) por muestra",
                color_discrete_sequence=px.colors.qualitative.Set2,
            )
            if show_tc_bands:
                y_top = max(float((ratio_df["tc"] + ratio_df["sd"]).max()) * 1.12, 8.0)
                fig_ratio.add_hrect(y0=0, y1=3.5, fillcolor="rgba(46,139,87,0.10)", line_width=0, annotation_text="Criollo", annotation_position="top left")
                fig_ratio.add_hrect(y0=3.5, y1=6.5, fillcolor="rgba(218,165,32,0.10)", line_width=0, annotation_text="Trinitario / Híbrido", annotation_position="top left")
                fig_ratio.add_hrect(y0=6.5, y1=y_top, fillcolor="rgba(139,69,19,0.08)", line_width=0, annotation_text="Forastero", annotation_position="top left")
            fig_ratio.update_layout(xaxis_tickangle=-35)
            st.plotly_chart(apply_clean_layout(fig_ratio), width="stretch")

        box = df_a.dropna(subset=["tc_calc", "origen"]).copy()
        if not box.empty:
            fig_box = px.box(
                box,
                x="origen",
                y="tc_calc",
                color="origen",
                points="all",
                hover_data=["base_code", "codigo"],
                labels={"origen": "Origen", "tc_calc": "Relación T/C"},
                title="Distribución de la relación T/C por origen",
                color_discrete_sequence=px.colors.qualitative.Set2,
            )
            st.plotly_chart(apply_clean_layout(fig_box), width="stretch")

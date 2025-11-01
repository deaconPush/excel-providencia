import mimetypes
import streamlit as st
import pandas as pd
from pathlib import Path
import html as html_escape  # para escapar valores

# Asegurar tipos mime comunes en móviles
mimetypes.add_type("application/vnd.ms-excel", ".xls")
mimetypes.add_type("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx")

st.set_page_config(page_title="Consultas rápidas", layout="wide")

# ===========================
# Estilos responsive (mobile-first)
# ===========================
BASE_CSS = """
<style>
:root{
  --bg:#ffffff; --ink:#0f172a; --muted:#475569; --line:#e2e8f0; --card:#f8fafc;
}
html, body, [data-testid="stAppViewContainer"]{
  background:var(--bg);
  font-family: Inter, system-ui, -apple-system, Segoe UI, Roboto, sans-serif;
}

/* Títulos */
.h1{font-size:26px; font-weight:800; color:var(--ink)}
.hr{height:1px; background:var(--line); margin:12px 0 16px}

/* KPI grid */
.kpi-grid{
  display:grid; gap:16px;
  grid-template-columns:repeat(4, minmax(240px,1fr));
}
.kpi{background:var(--card); border:1px solid var(--line); border-radius:16px; padding:18px 20px}
.kpi .label{font-size:15px; font-weight:600; color:var(--muted); margin-bottom:6px}
.kpi .value{font-size:32px; font-weight:800; color:var(--ink); line-height:1.2}

/* Cards grid */
.cards{
  display:grid; gap:16px;
  grid-template-columns:repeat(4, minmax(260px,1fr));
}
.card{background:var(--card); border:1px solid var(--line); border-radius:18px; padding:20px 22px}
.label{font-size:18px; font-weight:800; color:var(--muted); margin-bottom:6px; text-transform:uppercase; letter-spacing:.5px}
.value{font-size:34px; font-weight:800; color:var(--ink); line-height:1.2}
.small{font-size:15px; color:var(--muted); margin-top:6px}

/* Breakpoints */
@media (max-width: 1400px){
  .cards{grid-template-columns:repeat(3, minmax(260px,1fr));}
}
@media (max-width: 1000px){
  .kpi-grid{grid-template-columns:repeat(2, minmax(220px,1fr));}
  .cards{grid-template-columns:repeat(2, minmax(240px,1fr));}
}
@media (max-width: 680px){
  .h1{font-size:22px}
  .kpi-grid{grid-template-columns:repeat(1, minmax(0,1fr)); gap:12px}
  .cards{grid-template-columns:repeat(1, minmax(0,1fr)); gap:12px}
  .kpi{padding:14px 16px}
  .card{padding:16px 18px}
  .kpi .label{font-size:14px}
  .kpi .value{font-size:28px}
  .label{font-size:17px}
  .value{font-size:30px}
  .small{font-size:14px}
}
</style>
"""
st.markdown(BASE_CSS, unsafe_allow_html=True)

st.title("🔎 Consultas rápidas")
st.caption("Tarjetas horizontales y responsive — sin tablas ni gráficos.")

# ===========================
# Helpers
# ===========================
def find_col(df, candidates):
    """Encuentra columna por nombre exacto/variantes o 'contiene'."""
    cols_l = {c.lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in cols_l:
            return cols_l[cand.lower()]
    for c in df.columns:
        if any(k.lower() in c.lower() for k in candidates):
            return c
    return None

def parse_date_safe(s):
    if pd.isna(s): 
        return pd.NaT
    return pd.to_datetime(s, errors="coerce", dayfirst=True)

# Colores accesibles por estado
def status_color(text):
    t = str(text).upper()
    if "APROB" in t: return "#16A34A"                           # verde
    if any(k in t for k in ["ANUL","RECH","DEVUEL"]): return "#DC2626"  # rojo
    if any(k in t for k in ["CONCL","COORD"]): return "#EA580C"         # naranja
    if any(k in t for k in ["RECIB","NOTIFIC","DESPACH"]): return "#2563EB" # azul
    return "#475569"                                             # gris

def kpi_grid_html(items):
    parts = ['<div class="kpi-grid">']
    for label, value in items:
        parts.append(
            '<div class="kpi">'
            f'<div class="label">{html_escape.escape(str(label))}</div>'
            f'<div class="value">{html_escape.escape(str(value))}</div>'
            '</div>'
        )
    parts.append('</div>')
    return ''.join(parts)

# Cards grid (un solo bloque HTML -> responsive sin altura fija)
def cards_grid_html(items, color_by_label=True):
    parts = ['<div class="cards">']
    for it in items:
        label_raw = str(it.get("label","-"))
        value_raw = str(it.get("value","-"))
        extra_raw = it.get("extra")
        label = html_escape.escape(label_raw)
        value = html_escape.escape(value_raw)
        extra = f"<div class='small'>{html_escape.escape(str(extra_raw))}</div>" if extra_raw else ""
        c = status_color(label_raw) if color_by_label else "#475569"
        parts.append(
            f'<div class="card" style="background:{c}22;border-color:{c}55">'
            f'<div class="label" style="color:{c}">{label}</div>'
            f'<div class="value" style="color:{c}">{value}</div>'
            f'{extra}'
            '</div>'
        )
    parts.append('</div>')
    return ''.join(parts)

def render_html_grid(html_str):
    st.markdown(html_str, unsafe_allow_html=True)

def read_uploaded_any(f):
    """Lectura server-side para móvil (xlsx/xls; opcional csv)."""
    if not f:
        return None
    ext = Path(getattr(f, "name", "")).suffix.lower()
    if ext == ".xlsx":
        return pd.read_excel(f, engine="openpyxl")
    if ext == ".xls":
        return pd.read_excel(f, engine="xlrd")
    # Si querés habilitar CSV, descomenta:
    # if ext == ".csv":
    #     return pd.read_csv(f, encoding="utf-8", sep=None, engine="python")
    st.error("Formato no soportado. Subí un archivo .xlsx o .xls.")
    st.stop()

# ===========================
# App
# ===========================
# Uploader sin filtro de tipos (mejor en Android/iOS); valida server-side
file = st.file_uploader("Subir .xlsx / .xls", type=None, accept_multiple_files=False)

if file:
    df = read_uploaded_any(file)

    # Mapear columnas (separando Supervisor y Fiscal)
    col_status      = find_col(df, ["ultimo status", "último status", "status"])
    col_rif         = find_col(df, ["RIF", "rif"])
    col_nombre      = find_col(df, ["nombre del contribuyente", "contribuyente", "nombre"])
    col_anio_prov   = find_col(df, ["año de providencia", "anio de providencia", "ano de providencia", "año", "anio"])
    col_fecha_notif = find_col(df, ["fecha de notificacion", "fecha notificación", "fecha_notificacion", "notificación", "notificacion"])
    col_programa    = find_col(df, ["programa", "program"])
    # columnas independientes
    col_supervisor  = find_col(df, ["nombre del supervisor", "supervisor"])
    col_fiscal      = find_col(df, ["nombre del fiscal", "fiscal"])

    # 1) Casos por "último status"
    st.markdown('<div class="h1">1) Casos por "último status"</div>', unsafe_allow_html=True)
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    if not col_status:
        st.warning("No se encontró una columna equivalente a **'ultimo status'**.")
    else:
        serie = df[col_status].dropna().astype(str)
        vc = serie.value_counts()
        total = int(serie.shape[0])

        render_html_grid(kpi_grid_html([
            ("Total de casos", f"{total:,}"),
            ("Status únicos", f"{vc.shape[0]}"),
            ("Top status", f"{(vc.index[0] if not vc.empty else '-')}"),
            ("% del Top", f"{(vc.iloc[0]/total*100 if total and not vc.empty else 0):.1f}%"),
        ]))

        items = [{"label": name, "value": f"{qty}", "extra": f"Participación: {(qty/total*100 if total else 0):.1f}%"} for name, qty in vc.items()]
        render_html_grid(cards_grid_html(items, color_by_label=True))

    # 2) Consulta por RIF (solo seleccionar de la lista) + Programa
    st.markdown('<div class="h1" style="margin-top:10px">2) Consulta por RIF</div>', unsafe_allow_html=True)
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    if not col_rif:
        st.info("No se encontró columna **RIF** en el archivo.")
    else:
        rif_uniques_sorted = sorted(df[col_rif].dropna().astype(str).str.strip().unique().tolist())
        selected_rif = st.selectbox("Elegí un RIF", rif_uniques_sorted, index=None, placeholder="Buscar o seleccionar…")

        if selected_rif:
            tmp = df.copy()
            tmp["_rif_norm"] = tmp[col_rif].astype(str).str.strip()
            if col_fecha_notif:
                tmp["_fecha_norm"] = tmp[col_fecha_notif].apply(parse_date_safe)
                res = tmp[tmp["_rif_norm"] == selected_rif].sort_values("_fecha_norm", ascending=False).head(1)
            else:
                res = tmp[tmp["_rif_norm"] == selected_rif].head(1)

            if res.empty:
                st.warning("No se encontraron registros para ese RIF.")
            else:
                r = res.iloc[0]
                items = [
                    {"label":"RIF", "value": str(selected_rif)},
                    {"label":"Nombre del contribuyente", "value": str(r[col_nombre] if col_nombre else "-")},
                    {"label":"Año de providencia", "value": str(r[col_anio_prov] if col_anio_prov else "-")},
                    {"label":"Último status", "value": str(r[col_status] if col_status else "-")},
                    {"label":"Fecha de notificación", "value": str(r[col_fecha_notif] if col_fecha_notif else "-")},
                    {"label":"Programa", "value": str(r[col_programa] if col_programa else "-")},
                ]
                # Neutro en RIF
                render_html_grid(cards_grid_html(items, color_by_label=False))

    # 3) Casos por Supervisor (sección independiente)
    st.markdown('<div class="h1" style="margin-top:10px">3) Casos por Supervisor</div>', unsafe_allow_html=True)
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    if not col_supervisor or not col_status:
        st.info("Falta columna de **Supervisor** o **último status**.")
    else:
        sup_list = sorted(df[col_supervisor].dropna().astype(str).unique().tolist())
        sel_sup = st.selectbox("Supervisor", ["Seleccionar"] + sup_list, key="sel_sup")
        if sel_sup != "Seleccionar":
            sdf = df[df[col_supervisor].astype(str) == sel_sup]
            serie = sdf[col_status].dropna().astype(str)
            vc = serie.value_counts()
            total_sup = int(serie.shape[0])

            render_html_grid(kpi_grid_html([
                ("Total casos", f"{total_sup:,}"),
                ("Status únicos", f"{vc.shape[0]}"),
                ("Top status", f"{(vc.index[0] if not vc.empty else '-')}"),
                ("% del Top", f"{(vc.iloc[0]/total_sup*100 if total_sup and not vc.empty else 0):.1f}%"),
            ]))

            items = [{"label": name, "value": f"{qty}", "extra": f"Participación: {(qty/total_sup*100 if total_sup else 0):.1f}%"} for name, qty in vc.items()]
            render_html_grid(cards_grid_html(items, color_by_label=True))

    # 4) Casos por Fiscal (sección independiente)
    st.markdown('<div class="h1" style="margin-top:10px">4) Casos por Fiscal</div>', unsafe_allow_html=True)
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    if not col_fiscal or not col_status:
        st.info("Falta columna de **Fiscal** o **último status**.")
    else:
        fis_list = sorted(df[col_fiscal].dropna().astype(str).unique().tolist())
        sel_fis = st.selectbox("Fiscal", ["Seleccionar"] + fis_list, key="sel_fis")
        if sel_fis != "Seleccionar":
            fdf = df[df[col_fiscal].astype(str) == sel_fis]
            serie_f = fdf[col_status].dropna().astype(str)
            vcf = serie_f.value_counts()
            total_f = int(serie_f.shape[0])

            render_html_grid(kpi_grid_html([
                ("Total casos", f"{total_f:,}"),
                ("Status únicos", f"{vcf.shape[0]}"),
                ("Top status", f"{(vcf.index[0] if not vcf.empty else '-')}"),
                ("% del Top", f"{(vcf.iloc[0]/total_f*100 if total_f and not vcf.empty else 0):.1f}%"),
            ]))

            items_f = [{"label": name, "value": f"{qty}", "extra": f"Participación: {(qty/total_f*100 if total_f else 0):.1f}%"} for name, qty in vcf.items()]
            render_html_grid(cards_grid_html(items_f, color_by_label=True))

else:
    st.info("Sube un Excel para comenzar.")

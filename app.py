import glob
import json
import math
import os
import re
import time

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_cari = sorted(glob.glob(os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi*.xlsx")))
DATA_PATH = _cari[0] if _cari else os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi.xlsx")
GEO_PATH = os.path.join(BASE_DIR, "semarang_kecamatan.geojson")

RENAME = {
    "Jumlah Sekolah SD (Negeri)": "sekolah_negeri",
    "Jumlah Sekolah SD (Swasta)": "sekolah_swasta",
    "Jumlah Sekolah SD (Negeri+Swasta)": "sekolah",
    "Jumlah Guru SD (Negeri)": "guru_negeri",
    "Jumlah Guru SD (Swasta)": "guru_swasta",
    "Jumlah Guru SD (Negeri+Swasta)": "guru",
    "Jumlah Murid SD (Negeri)": "murid_negeri",
    "Jumlah Murid SD (Swasta)": "murid_swasta",
    "Jumlah Murid SD (Negeri+Swasta)": "murid",
}
COL_KODE = "Kode Kecamatan"
COL_KUNCI = "Kunci Kecamatan"
COL_TAHUN = "Tahun_Ajaran"
COL_KEC = "Kecamatan"
COL_STATUS = "K1_Status"
COL_RASIO = "K5_Rasio_Murid_per_Guru"
COL_STATUS_RASIO = "K5_Status"
COL_PRIORITAS = "CBQ4_Jumlah_Indikator_Evaluasi"
COL_PERINGKAT = "CBQ4_Peringkat_Prioritas"
COL_K1 = "K1_Rata_Murid_per_Sekolah"
PRIORITAS_MAX = 3

C_KURANG = "#C48A1E"
C_NORMAL = "#2E7D5B"
C_PADAT = "#A8384B"
C_MERAH = "#A8384B"
C_ABU = "#CCCCCC"
C_TEKS = "#1A1A1A"
C_REDUP = "#6E6E6E"
C_GARIS = "#E6E6E6"
STATUS_COLOR = {"Kurang": C_KURANG, "Normal": C_NORMAL, "Padat": C_PADAT}
STATUS_HURUF = {"Kurang": "K", "Normal": "N", "Padat": "P"}
STATUS_SKALA = {
    "Kurang": ("#F3E2BA", "#B57914"),
    "Normal": ("#D4ECE0", "#236B4B"),
    "Padat": ("#F2CFD5", "#9B2C40"),
}
C_NEGERI = "#1F4E78"
C_SWASTA = "#C55A11"


def _is_mobile():
    try:
        ua = (st.context.headers.get("User-Agent") or "").lower()
    except Exception:
        return False
    return any(k in ua for k in ("mobi", "android", "iphone", "ipad"))


MOBILE = _is_mobile()

st.set_page_config(
    page_title="Distribusi Sekolah Dasar - Kota Semarang",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {{
    color-scheme: light;
}}
.stApp {{
    background-color: #FFFFFF !important;
    font-family: 'Inter', sans-serif;
    color: {C_TEKS} !important;
}}
.block-container {{
    padding-top: 1.4rem;
    padding-bottom: 1.8rem;
    max-width: 1440px;
}}
header[data-testid="stHeader"],
div[data-testid="stToolbar"],
div[data-testid="stDecoration"],
#MainMenu,
footer {{
    display: none !important;
    visibility: hidden !important;
}}

/* Header & Filter */
.crumb {{ font-size: 11px; letter-spacing: .06em; color: {C_REDUP}; font-weight: 500; text-transform: uppercase; }}
.page-title {{ font-size: 32px; font-weight: 700; line-height: 1.15; margin: 4px 0; color: {C_TEKS}; }}
.page-sub {{ font-size: 13px; color: {C_REDUP}; }}

div[data-testid="stSelectbox"] label p {{
    font-size: 12px !important;
    color: {C_REDUP} !important;
    font-weight: 400 !important;
}}
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {{
    background-color: #FFFFFF !important;
    border: 1px solid {C_GARIS} !important;
    border-radius: 8px !important;
    color: {C_TEKS} !important;
    min-height: 38px !important;
}}
div[data-testid="stSelectbox"] div[data-baseweb="select"] span,
div[data-testid="stSelectbox"] div[data-baseweb="select"] div {{
    color: {C_TEKS} !important;
    font-size: 13px !important;
}}
div[data-testid="stSelectbox"] svg {{
    fill: {C_REDUP} !important;
}}

/* KPI Cards */
.kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 1rem; }}
.kpi {{ border: 1px solid {C_GARIS}; border-radius: 12px; padding: 16px 20px; background: #FFFFFF; min-height: 110px; }}
.kpi-label {{ font-size: 13px; color: {C_REDUP}; }}
.kpi-value {{ font-size: 32px; font-weight: 600; line-height: 1.2; margin: 4px 0 6px 0; color: {C_TEKS}; }}
.kpi-unit {{ font-size: 14px; font-weight: 400; color: {C_REDUP}; margin-left: 6px; }}
.kpi-sub {{ font-size: 12px; color: {C_REDUP}; }}
.dot {{ display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: 5px; vertical-align: middle; }}
.kpi-status span {{ margin-right: 14px; font-size: 12px; font-weight: 500; }}

/* Card Container */
div[data-testid="stVerticalBlockBorderWrapper"] {{
    border-color: {C_GARIS} !important;
    border-radius: 12px !important;
    background-color: #FFFFFF !important;
    overflow: hidden;
}}
.card-head-row {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; }}
.card-title {{ font-size: 17px; font-weight: 600; margin: 0; color: {C_TEKS}; line-height: 1.3; }}
.card-sub {{ font-size: 12px; color: {C_REDUP}; margin: 2px 0 8px 0; line-height: 1.4; }}
.card-badge {{ font-size: 11px; color: {C_REDUP}; white-space: nowrap; padding-top: 2px; }}
.card-badge .merah {{ color: {C_MERAH}; font-size: 12px; margin-right: 2px; }}
.card-foot {{
    display: flex;
    justify-content: space-between;
    gap: 12px;
    border-top: 1px solid #EEEEEE;
    margin-top: 6px;
    padding-top: 8px;
    font-size: 11px;
    color: {C_REDUP};
}}
.card-foot .merah {{ color: {C_MERAH}; }}

/* Map Right Column */
.map-subhead {{ font-size: 12px; font-weight: 600; color: {C_TEKS}; margin: 0 0 12px 0; }}
.legend-peta {{ display: flex; flex-direction: column; gap: 9px; margin-bottom: 14px; }}
.legend-row {{ display: grid; grid-template-columns: 108px 1fr; align-items: center; gap: 10px; }}
.legend-row .lab {{ font-size: 12px; font-weight: 500; white-space: nowrap; }}
.legend-bar {{ height: 10px; border-radius: 2px; width: 100%; }}
.map-note {{ font-size: 12px; color: {C_REDUP}; line-height: 1.45; margin-bottom: 14px; }}
.map-callout {{
    border: 1px solid {C_GARIS};
    border-radius: 10px;
    padding: 11px 14px;
    background: #FFFFFF;
    font-size: 12px;
    color: {C_TEKS};
    box-shadow: 0 1px 3px rgba(0,0,0,.04);
}}

/* Legenda peta rata tengah vertikal terhadap peta */
div[data-testid="stHorizontalBlock"]:has(.map-subhead) {{ align-items: center; }}

/* Tren Card */
.tren-top-bar {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 12px;
    margin-bottom: 4px;
}}
.tren-info {{ font-size: 12px; color: {C_REDUP}; margin-bottom: 8px; }}
.legend-tren {{ display: flex; gap: 22px; font-size: 12px; font-weight: 500; margin-bottom: 2px; }}
.tren-hint {{ font-size: 11px; color: {C_REDUP}; margin-top: 2px; margin-bottom: 12px; }}
.yoy-box {{
    border: 1px solid #EFEFEF;
    border-radius: 10px;
    padding: 12px 16px 8px 16px;
    background: #FFFFFF;
    margin-bottom: 10px;
}}
.yoy-title {{ font-size: 12px; font-weight: 600; color: {C_TEKS}; margin-bottom: 6px; }}
.yoy-grid {{
    display: grid;
    grid-template-columns: 76px repeat(3, minmax(0, 1fr));
    font-size: 12px;
    align-items: stretch;
}}
.yoy-cell {{
    display: flex;
    align-items: center;
    padding: 8px 8px;
    border-bottom: 1px solid #F2F2F2;
    color: {C_TEKS};
}}
.yoy-head {{
    color: {C_REDUP};
    font-weight: 400;
    padding-top: 6px;
    padding-bottom: 8px;
}}
.yoy-lbl-negeri {{ color: {C_NEGERI}; font-weight: 500; }}
.yoy-lbl-swasta {{ color: {C_SWASTA}; font-weight: 500; }}
.yoy-no-border {{ border-bottom: none !important; }}

/* Reset Button */
div[data-testid="stButton"] {{ display: flex; justify-content: flex-end; }}
div[data-testid="stButton"] > button {{
    padding: 0.25rem 0.7rem !important;
    font-size: 12px !important;
    border-radius: 8px !important;
    border: 1px solid {C_GARIS} !important;
    background-color: #FFFFFF !important;
    color: {C_TEKS} !important;
    white-space: nowrap !important;
}}
div[data-testid="stButton"] > button:hover {{
    border-color: #CCCCCC !important;
    background-color: #FAFAFA !important;
}}

/* Expander tabel */
div[data-testid="stExpander"] {{
    border: 1px solid {C_GARIS} !important;
    border-radius: 12px !important;
    background: #FFFFFF !important;
}}
div[data-testid="stExpander"] summary p {{
    font-size: 14px !important;
    font-weight: 600 !important;
    color: {C_TEKS} !important;
}}

/* Footer */
.foot {{
    display: flex;
    flex-direction: column;
    align-items: flex-end;
    gap: 2px;
    font-size: 11px;
    color: {C_REDUP};
    margin-top: 12px;
}}

@media (max-width: 900px) {{
  .kpi-grid {{ grid-template-columns: repeat(2, 1fr); gap: .6rem; }}
}}
@media (max-width: 640px) {{
  .block-container {{ padding: 1rem .75rem 1.5rem .75rem; }}
  .page-title {{ font-size: 24px; }}
  .kpi {{ min-height: 92px; padding: 12px 14px; }}
  .kpi-value {{ font-size: 24px; }}
  .card-foot {{ flex-direction: column; gap: 2px; }}
  .foot {{ align-items: flex-start; }}
}}
</style>
""",
    unsafe_allow_html=True,
)


def fmt_int(n):
    return f"{int(round(n)):,}".replace(",", ".")


def fmt_dec(x, digits=1):
    return f"{x:,.{digits}f}".replace(",", "X").replace(".", ",").replace("X", ".")


@st.cache_data
def load_data(path):
    fakta = pd.read_excel(path, sheet_name="Fakta_Tahunan").rename(columns=RENAME)
    ringkas = pd.read_excel(path, sheet_name="Ringkasan_Periode")
    dim = pd.read_excel(path, sheet_name="Dim_Kecamatan")
    for t in (fakta, ringkas, dim):
        t[COL_KEC] = t[COL_KEC].astype(str).str.strip()
    fakta = fakta.merge(dim[[COL_KODE, COL_KUNCI]], on=COL_KODE, how="left")
    return fakta, ringkas


def card_header(title, sub="", kanan_html=""):
    kanan = f'<div class="card-badge">{kanan_html}</div>' if kanan_html else ""
    st.markdown(
        f'<div class="card-head-row"><div>'
        f'<p class="card-title">{title}</p><p class="card-sub">{sub}</p>'
        f"</div>{kanan}</div>",
        unsafe_allow_html=True,
    )


def card_foot(kiri, kanan, merah=True):
    kelas = ' class="merah"' if merah else ""
    return f'<div class="card-foot"><span{kelas}>{kiri}</span><span>{kanan}</span></div>'


def kpi_card(label, value_html, sub_html):
    return (
        f'<div class="kpi"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value_html}</div>'
        f'<div class="kpi-sub">{sub_html}</div></div>'
    )


def base_layout(fig, height, top_margin=34, bottom_margin=32):
    fig.update_layout(
        height=height,
        margin=dict(l=0, r=10, t=top_margin, b=bottom_margin),
        paper_bgcolor="white",
        plot_bgcolor="white",
        font=dict(family="Inter, sans-serif", size=11, color="#444"),
        showlegend=False,
        bargap=0.34,
        dragmode=False,
        clickmode="event+select",
    )
    return fig


def fig_rasio(d_filter, d_tahun, sorot=None):
    d = d_filter.sort_values(COL_RASIO, ascending=False)
    ambang = float(d_tahun[COL_RASIO].quantile(0.75))
    tinggi = (d[COL_STATUS_RASIO] == "Tinggi").tolist()
    opasitas = [1.0 if (sorot is None or k == sorot) else 0.32 for k in d[COL_KEC]]
    n_rows = len(d)

    fig = go.Figure(
        go.Bar(
            x=d[COL_RASIO],
            y=d[COL_KEC],
            orientation="h",
            marker=dict(color=[C_MERAH if t else C_ABU for t in tinggi], opacity=opasitas),
            text=[fmt_dec(v) + (" · Tinggi" if t else "") for v, t in zip(d[COL_RASIO], tinggi)],
            textposition="outside",
            textfont=dict(size=10, color=[C_MERAH if t else "#666" for t in tinggi]),
            cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>Murid per guru: %{x:.1f}<extra></extra>",
        )
    )
    fig.add_vline(x=ambang, line_dash="dash", line_color="#999999", line_width=1)
    fig.add_annotation(
        x=ambang,
        y=-0.72,
        xref="x",
        yref="y",
        text="Ambang: Q3 sebaran kecamatan",
        showarrow=False,
        xanchor="left",
        yanchor="middle",
        xshift=4,
        font=dict(size=10, color="#666"),
    )
    fig.add_annotation(
        x=20,
        y=n_rows - 0.15,
        xref="x",
        yref="y",
        text="Murid per 1 guru",
        showarrow=False,
        xanchor="center",
        yanchor="top",
        font=dict(size=10, color="#444"),
    )
    base_layout(fig, max(350, 24 * n_rows + 82), top_margin=34, bottom_margin=32)
    fig.update_xaxes(
        side="top",
        range=[0, 42],
        tickvals=[0, 10, 20, 30, 40],
        showgrid=True,
        gridcolor="#F2F2F2",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=11, color="#333"))
    return fig, ambang


def fig_prioritas(r_filter, sorot=None):
    d = r_filter.sort_values([COL_PRIORITAS, COL_PERINGKAT], ascending=[False, True])
    prioritas = (d[COL_PRIORITAS] >= PRIORITAS_MAX).tolist()
    opasitas = [1.0 if (sorot is None or k == sorot) else 0.32 for k in d[COL_KEC]]
    n_rows = len(d)

    fig = go.Figure(
        go.Bar(
            x=d[COL_PRIORITAS],
            y=d[COL_KEC],
            orientation="h",
            marker=dict(color=[C_MERAH if p else C_ABU for p in prioritas], opacity=opasitas),
            text=[f"{int(v)}" + (" · Prioritas" if p else "") for v, p in zip(d[COL_PRIORITAS], prioritas)],
            textposition="outside",
            textfont=dict(size=10, color=[C_MERAH if p else "#666" for p in prioritas]),
            cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>Indikator di luar Normal: %{x}<extra></extra>",
        )
    )
    fig.add_vline(x=PRIORITAS_MAX, line_dash="dash", line_color="#999999", line_width=1)
    fig.add_annotation(
        x=PRIORITAS_MAX / 2,
        y=n_rows - 0.15,
        xref="x",
        yref="y",
        text="Jumlah indikator di luar Normal (0–3)",
        showarrow=False,
        xanchor="center",
        yanchor="top",
        font=dict(size=10, color="#444"),
    )
    base_layout(fig, max(350, 24 * n_rows + 82), top_margin=34, bottom_margin=32)
    fig.update_xaxes(
        side="top",
        range=[0, PRIORITAS_MAX + 0.85],
        tickvals=list(range(PRIORITAS_MAX + 1)),
        showgrid=True,
        gridcolor="#F2F2F2",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=11, color="#333"))
    return fig


@st.cache_data
def load_geo(path):
    from shapely.geometry import shape

    with open(path, encoding="utf-8") as f:
        geo = json.load(f)
    titik = {}
    for ft in geo["features"]:
        poly = shape(ft["geometry"])
        p = poly.representative_point()
        titik[ft["id"]] = (p.x, p.y, poly.area)
    return geo, titik


def _hex_ke_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def _campur(c1, c2, t):
    a, b = _hex_ke_rgb(c1), _hex_ke_rgb(c2)
    return tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))


def _rgb(c, alpha=1.0):
    return f"rgba({c[0]},{c[1]},{c[2]},{alpha})"


def _intensitas(d):
    hasil = pd.Series(0.5, index=d.index)
    for st_, g in d.groupby(COL_STATUS):
        v = g[COL_K1]
        lo, hi = v.min(), v.max()
        if hi == lo:
            continue
        if st_ == "Kurang":
            x = (hi - v) / (hi - lo)
        elif st_ == "Padat":
            x = (v - lo) / (hi - lo)
        else:
            x = (v - (lo + hi) / 2).abs() / ((hi - lo) / 2)
        hasil[g.index] = 0.25 + 0.75 * x
    return hasil


def _singkat(nama):
    return nama.replace("Semarang ", "Sem. ")


def _pilih_dari_bar(key):
    sel = st.session_state.get(key) or {}
    pts = (sel.get("selection") or {}).get("points", [])
    nama = pts[0].get("y") if pts else None
    if nama:
        st.session_state["kec"] = "Semua kecamatan" if st.session_state.get("kec") == nama else nama


def _pilih_dari_peta():
    sel = st.session_state.get("peta_pilih")
    pts = (sel or {}).get("selection", {}).get("points", []) if sel else []
    if not pts:
        return
    cd = pts[0].get("customdata")
    nama = cd[0] if cd else None
    if nama:
        st.session_state["kec"] = "Semua kecamatan" if st.session_state.get("kec") == nama else nama


def render_peta(d_tahun, d_status, sorot):
    geo, titik = load_geo(GEO_PATH)
    d = d_tahun.reset_index(drop=True).copy()
    d["_int"] = _intensitas(d)
    aktif_kode = set(d_status[COL_KODE])

    warna, label_pts = [], []
    luas_urut = sorted(v[2] for v in titik.values())
    ambang_luas = luas_urut[len(luas_urut) // 2]

    for _, r in d.iterrows():
        terang, pekat = STATUS_SKALA[r[COL_STATUS]]
        c = _campur(terang, pekat, r["_int"])
        aktif = r[COL_KODE] in aktif_kode and (sorot is None or r[COL_KEC] == sorot)
        alpha = 1.0 if aktif else 0.25
        warna.append(_rgb(c, alpha))
        lx, ly, luas = titik[r[COL_KUNCI]]
        huruf = STATUS_HURUF[r[COL_STATUS]]
        gelap = (r["_int"] > 0.45 and r[COL_STATUS] != "Kurang") or (r[COL_STATUS] == "Kurang" and r["_int"] > 0.72)
        wt = _rgb((255, 255, 255) if gelap else (31, 31, 31), 1.0 if aktif else 0.45)
        if luas >= ambang_luas:
            label_pts.append((lx, ly + 0.0065, _singkat(r[COL_KEC]), wt, 9))
            label_pts.append((lx, ly - 0.0055, huruf, wt, 11))
        else:
            label_pts.append((lx, ly, huruf, wt, 10))

    n = len(d)
    skala = [[i / max(1, n - 1), warna[i]] for i in range(n)]
    custom = d[[COL_KEC, COL_STATUS, COL_K1]].values

    fig = go.Figure()
    fig.add_trace(
        go.Choroplethmap(
            geojson=geo,
            locations=d[COL_KUNCI],
            z=list(range(n)),
            zmin=0,
            zmax=max(1, n - 1),
            colorscale=skala,
            showscale=False,
            marker=dict(line=dict(color="white", width=1.4)),
            selected=dict(marker=dict(opacity=1)),
            unselected=dict(marker=dict(opacity=1)),
            customdata=custom,
            hovertemplate="<b>%{customdata[0]}</b> · Rata-rata murid per sekolah: %{customdata[2]:.1f}<extra></extra>",
        )
    )
    if sorot is not None:
        kunci_sorot = d.loc[d[COL_KEC] == sorot, COL_KUNCI]
        fig.add_trace(
            go.Choroplethmap(
                geojson=geo,
                locations=kunci_sorot,
                z=[0] * len(kunci_sorot),
                colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]],
                showscale=False,
                marker=dict(line=dict(color=C_TEKS, width=2.4)),
                hoverinfo="skip",
            )
        )
    for warna_teks, ukuran in dict.fromkeys((p[3], p[4]) for p in label_pts):
        pts = [p for p in label_pts if p[3] == warna_teks and p[4] == ukuran]
        fig.add_trace(
            go.Scattermap(
                lon=[p[0] for p in pts],
                lat=[p[1] for p in pts],
                text=[p[2] for p in pts],
                mode="text",
                textfont=dict(size=ukuran, color=warna_teks),
                hoverinfo="skip",
            )
        )

    lons = [x for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for x, _ in ring]
    lats = [y for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for _, y in ring]
    pusat = dict(lon=(min(lons) + max(lons)) / 2, lat=(min(lats) + max(lats)) / 2)
    zoom = (
        min(
            math.log2(360 * (300 if MOBILE else 410) / (512 * (max(lons) - min(lons)))),
            math.log2(360 * (320 if MOBILE else 520) / (512 * (max(lats) - min(lats)) * 1.05)),
        )
        - 0.18
    )
    # Tinggi peta dinaikkan (560) supaya dasar kartu peta sejajar dengan kartu tren.
    # Kalau masih kurang tinggi, naikkan angkanya; kalau kelebihan, turunkan.
    base_layout(fig, 340 if MOBILE else 560, top_margin=0, bottom_margin=0)
    fig.update_layout(
        map=dict(style="white-bg", center=pusat, zoom=zoom),
        margin=dict(l=0, r=0, t=0, b=0),
        clickmode="event+select",
        hoverlabel=dict(bgcolor="white", bordercolor=C_GARIS, font=dict(family="Inter, sans-serif", size=12, color=C_TEKS)),
    )

    col_map, col_info = st.columns([1.45, 1])
    with col_map:
        st.plotly_chart(
            fig,
            use_container_width=True,
            config={"displayModeBar": False},
            on_select=_pilih_dari_peta,
            selection_mode="points",
            key="peta_pilih",
        )
    with col_info:
        st.markdown('<div class="map-subhead">Status distribusi (murid per sekolah)</div>', unsafe_allow_html=True)
        hitung = d[COL_STATUS].value_counts()
        legenda = "".join(
            f'<div class="legend-row">'
            f'<div class="lab" style="color:{STATUS_COLOR[s]}">{STATUS_HURUF[s]} · {s} ({int(hitung.get(s, 0))})</div>'
            f'<div class="legend-bar" style="background:linear-gradient(90deg,{STATUS_SKALA[s][0]},{STATUS_SKALA[s][1]})"></div>'
            f"</div>"
            for s in ["Kurang", "Normal", "Padat"]
        )
        st.markdown(f'<div class="legend-peta">{legenda}</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="map-note">K / N / P menunjukkan status distribusi, bukan jumlah murid.<br><br>'
            "Makin pekat = makin ekstrem dalam statusnya</div>",
            unsafe_allow_html=True,
        )
        if sorot is not None and sorot in set(d[COL_KEC]):
            r_sorot = d[d[COL_KEC] == sorot].iloc[0]
            st.markdown(
                f'<div class="map-callout"><b>{r_sorot[COL_KEC]}</b> · Rata-rata murid per sekolah: '
                f"<b>{fmt_dec(r_sorot[COL_K1])}</b></div>",
                unsafe_allow_html=True,
            )


def _tick_ribuan(ymax):
    langkah = next((k for k in [100, 250, 500, 1000, 2500, 5000, 10000, 25000, 50000] if ymax / k <= 5), 50000)
    vals = list(range(0, int(ymax) + langkah, langkah))

    def f(v):
        return "0" if v == 0 else (f"{v / 1000:g}".replace(".", ",") + " rb" if v >= 1000 else str(v))

    return vals, [f(v) for v in vals]


def _fmt_yoy_rb(val):
    if abs(val) >= 1000:
        s = fmt_dec(abs(val) / 1000, 1)
        sign = "+" if val > 0 else ("−" if val < 0 else "")
        return f"{sign}{s} rb"
    sign = "+" if val > 0 else ("−" if val < 0 else "")
    return f"{sign}{fmt_int(abs(val))}"


def render_tren(df_all, kecamatan, tahun=None):
    d = df_all if kecamatan in (None, "Semua kecamatan") else df_all[df_all[COL_KEC] == kecamatan]
    t = d.groupby(COL_TAHUN)[["murid_negeri", "murid_swasta", "murid"]].sum().reset_index().sort_values(COL_TAHUN)
    x = [s[:5] + s[7:] if re.fullmatch(r"\d{4}/\d{4}", s) else s for s in t[COL_TAHUN]]
    ukuran = [10 if th == tahun else 8 for th in t[COL_TAHUN]]

    seri_cfg = [
        ("murid_negeri", "Negeri", C_NEGERI, "top center"),
        ("murid_swasta", "Swasta", C_SWASTA, "bottom center"),
    ]

    fig = go.Figure()
    for kol, nama, warna, posisi_teks in seri_cfg:
        teks = [fmt_int(v) for v in t[kol]]
        fig.add_trace(
            go.Scatter(
                x=x,
                y=t[kol],
                name=nama,
                mode="lines+markers+text",
                line=dict(color=warna, width=2.2),
                marker=dict(symbol="circle-open", size=ukuran, color=warna, line=dict(width=2, color=warna)),
                text=teks,
                textposition=posisi_teks,
                textfont=dict(size=10 if MOBILE else 11, color=warna),
                cliponaxis=False,
                hoverinfo="skip",
            )
        )

    ymax = max(t["murid_negeri"].max(), t["murid_swasta"].max()) * 1.18
    ymin = min(0, t["murid_swasta"].min() * 0.72)
    tv, tt = _tick_ribuan(ymax)
    base_layout(fig, 215 if MOBILE else 235, top_margin=14, bottom_margin=6)
    fig.update_layout(margin=dict(l=0, r=16, t=14, b=6), hovermode=False)
    fig.update_xaxes(type="category", showgrid=False, tickfont=dict(size=11, color="#555"), linecolor=C_GARIS)
    fig.update_yaxes(
        range=[ymin, tv[-1]],
        tickvals=tv,
        ticktext=tt,
        showgrid=True,
        gridcolor="#F2F2F2",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
        title=dict(text="Jumlah murid", font=dict(size=10, color="#666")),
    )

    st.markdown(
        f'<div class="tren-info">Menampilkan: <b>{"seluruh kota" if kecamatan in (None, "Semua kecamatan") else kecamatan}</b></div>'
        f'<div class="legend-tren"><span style="color:{C_NEGERI}">○ Negeri</span>'
        f'<span style="color:{C_SWASTA}">○ Swasta</span></div>',
        unsafe_allow_html=True,
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False, "staticPlot": True})
    st.markdown('<div class="tren-hint">Klik tepat pada titik garis untuk memilih tahun ajaran</div>', unsafe_allow_html=True)

    if len(t) >= 2:
        n_trans = len(t) - 1
        cols_css = f"grid-template-columns: 76px repeat({n_trans}, minmax(0, 1fr));"
        headers_html = "".join(f'<div class="yoy-cell yoy-head">{x[i]} → {x[i+1]}</div>' for i in range(n_trans))
        neg_cells = "".join(
            f'<div class="yoy-cell">{_fmt_yoy_rb(int(t.iloc[i+1]["murid_negeri"]) - int(t.iloc[i]["murid_negeri"]))}</div>'
            for i in range(n_trans)
        )
        swa_cells = "".join(
            f'<div class="yoy-cell yoy-no-border">{_fmt_yoy_rb(int(t.iloc[i+1]["murid_swasta"]) - int(t.iloc[i]["murid_swasta"]))}</div>'
            for i in range(n_trans)
        )
        st.markdown(
            f'<div class="yoy-box">'
            f'<div class="yoy-title">Perubahan dari tahun sebelumnya</div>'
            f'<div class="yoy-grid" style="{cols_css}">'
            f'<div class="yoy-cell yoy-head"></div>{headers_html}'
            f'<div class="yoy-cell yoy-lbl-negeri">Negeri</div>{neg_cells}'
            f'<div class="yoy-cell yoy-lbl-swasta yoy-no-border">Swasta</div>{swa_cells}'
            f"</div></div>",
            unsafe_allow_html=True,
        )

    baris = t[t[COL_TAHUN] == tahun].iloc[0] if tahun in set(t[COL_TAHUN]) else t.iloc[-1]
    pertama = t.iloc[0]

    def delta(kol):
        v = (baris[kol] / pertama[kol] - 1) * 100 if pertama[kol] else 0
        return ("+" if v > 0 else "−" if v < 0 else "") + fmt_dec(abs(v)) + "%"

    st.markdown(
        card_foot(
            f"{baris[COL_TAHUN]} · {fmt_int(baris['murid'])} murid (negeri + swasta)",
            f"Sejak {pertama[COL_TAHUN]}: negeri {delta('murid_negeri')} · swasta {delta('murid_swasta')}",
            merah=False,
        ),
        unsafe_allow_html=True,
    )


try:
    df, ringkas = load_data(DATA_PATH)
except FileNotFoundError:
    st.error(f"File data tidak ditemukan: {DATA_PATH}. Letakkan di folder yang sama dengan app.py.")
    st.stop()

tahun_opsi = sorted(df[COL_TAHUN].unique())
kec_opsi = sorted(df[COL_KEC].unique())


# ---------------------------------------------------------------- MODE MISI (uji kinerja)
TAHUN_MISI = "2025/2026"
MISI_DEF = {
    "M1": dict(
        teks="Pada peta, temukan kecamatan dengan rata-rata murid per sekolah tertinggi (terpadat) "
        "pada tahun ajaran 2025/2026, lalu pilih kecamatan tersebut.",
        jenis="pilih",
        target="Tembalang",
    ),
    "M2": dict(
        teks="Pada grafik rasio murid-guru, temukan kecamatan dengan rasio murid per guru tertinggi "
        "pada tahun ajaran 2025/2026, lalu pilih kecamatan tersebut.",
        jenis="pilih",
        target="Genuk",
    ),
    "M3": dict(
        teks="Pilih Kecamatan Gunung Pati, lihat grafik tren jumlah murid, lalu jawab: berapa jumlah "
        "murid SD swasta pada tahun ajaran 2025/2026?",
        jenis="jawab",
        kec="Gunung Pati",
        opsi=["1.066", "1.192", "1.313", "1.422"],
        target="1.422",
    ),
}
MISI = st.query_params.get("misi")
SID = st.query_params.get("sid", "")


def _apps_url():
    try:
        return os.environ.get("APPS_URL") or st.secrets["APPS_URL"]
    except Exception:
        return ""


def _kirim_misi(hasil, jawaban=""):
    if "selesai" in st.session_state:
        return
    jejak = st.session_state.get("jejak", [])
    payload = dict(
        aksi="misi",
        sid=SID,
        misi=MISI,
        hasil=hasil,
        jawaban=jawaban,
        detik=round(time.time() - st.session_state["t0"], 1),
        klik=len(jejak),
        jejak=" > ".join(jejak),
    )
    url = _apps_url()
    if url:
        try:
            requests.post(url, json=payload, timeout=10)
        except Exception:
            pass
    st.session_state["selesai"] = hasil


if MISI in MISI_DEF:
    m = MISI_DEF[MISI]
    st.session_state.setdefault("t0", time.time())
    jejak = st.session_state.setdefault("jejak", [])
    for k_ in ("tahun", "status", "kec"):
        sebelum = st.session_state.get("_prev", {}).get(k_)
        sekarang = st.session_state.get(k_)
        if sebelum is not None and sekarang is not None and sebelum != sekarang:
            jejak.append(f"{k_}={sekarang}")

    if m["jenis"] == "pilih" and st.session_state.get("kec") == m["target"] and st.session_state.get("tahun") == TAHUN_MISI:
        _kirim_misi("berhasil")

    if "selesai" in st.session_state:
        ok = st.session_state["selesai"] == "berhasil"
        st.markdown(
            f'<div style="border:1px solid {C_NORMAL if ok else C_REDUP};background:{"#EAF4EE" if ok else "#F3F3F3"};'
            f'border-radius:12px;padding:18px 20px;font-size:15px;font-weight:600;">'
            f'{"✓ Misi selesai." if ok else "Misi dicatat."} Kembali ke halaman kuesioner untuk melanjutkan.</div>',
            unsafe_allow_html=True,
        )
        st.stop()

    st.markdown(
        f'<div style="border:1px solid {C_GARIS};border-left:5px solid {C_NEGERI};border-radius:12px;'
        f'padding:12px 16px;margin-bottom:10px;font-size:14px;"><b>Misi {MISI[1:]} dari 3</b><br>{m["teks"]}</div>',
        unsafe_allow_html=True,
    )
    jawaban = None
    if m["jenis"] == "jawab":
        jawaban = st.radio("Jawaban", m["opsi"], index=None, horizontal=True, key="jawaban_misi")
    bc1, bc2, _ = st.columns([1.2, 1.4, 4])
    with bc1:
        if m["jenis"] == "jawab" and st.button("Kirim jawaban", type="primary", disabled=jawaban is None):
            benar = jawaban == m["target"] and st.session_state.get("kec") == m["kec"]
            _kirim_misi("berhasil" if benar else "salah", jawaban)
            st.rerun()
    with bc2:
        if st.button("Saya tidak menemukan"):
            _kirim_misi("menyerah")
            st.rerun()


def _reset_filter():
    st.session_state["tahun"] = tahun_opsi[-1]
    st.session_state["status"] = "Semua status"
    st.session_state["kec"] = "Semua kecamatan"


# ---------------------------------------------------------------- HEADER & FILTER
h_kiri, h_tahun, h_status, h_kec = st.columns([4.4, 1.25, 1.25, 1.5])
with h_kiri:
    st.markdown(
        '<div class="crumb">PENDIDIKAN DASAR / KOTA SEMARANG</div>'
        '<div class="page-title">Distribusi Sekolah Dasar</div>'
        '<div class="page-sub">Gambaran pemerataan sekolah, guru, dan murid antar-kecamatan</div>',
        unsafe_allow_html=True,
    )
with h_tahun:
    tahun = st.selectbox("Tahun", tahun_opsi, index=len(tahun_opsi) - 1, key="tahun")
with h_status:
    status = st.selectbox("Status", ["Semua status", "Kurang", "Normal", "Padat"], key="status")
with h_kec:
    kec = st.selectbox("Kecamatan", ["Semua kecamatan"] + kec_opsi, key="kec")

st.session_state["_prev"] = {"tahun": tahun, "status": status, "kec": kec}
d_tahun = df[df[COL_TAHUN] == tahun]
d_status = d_tahun if status == "Semua status" else d_tahun[d_tahun[COL_STATUS] == status]
r_status = ringkas[ringkas[COL_KODE].isin(d_status[COL_KODE])]
sorot = None if kec == "Semua kecamatan" else kec

st.write("")

# ---------------------------------------------------------------- KPI CARDS
n_sekolah = d_tahun["sekolah"].sum()
n_guru = d_tahun["guru"].sum()
n_murid = d_tahun["murid"].sum()
hitung_status = d_tahun[COL_STATUS].value_counts()
dot_abu = '<span class="dot" style="background:#888"></span>'

dots = "".join(
    f'<span style="color:{STATUS_COLOR[s]}"><span class="dot" style="background:{STATUS_COLOR[s]}"></span>'
    f"{int(hitung_status.get(s, 0))} {s}</span>"
    for s in ["Kurang", "Normal", "Padat"]
)
st.markdown(
    '<div class="kpi-grid">'
    + kpi_card(
        "Total sekolah",
        fmt_int(n_sekolah),
        f'{dot_abu}Negeri {fmt_int(d_tahun["sekolah_negeri"].sum())} | Swasta {fmt_int(d_tahun["sekolah_swasta"].sum())}',
    )
    + kpi_card("Total guru", fmt_int(n_guru), f"{dot_abu}{fmt_dec(n_murid / n_guru)} murid per guru")
    + kpi_card("Total murid", fmt_int(n_murid), f"{dot_abu}{fmt_dec(n_murid / n_sekolah)} murid per sekolah")
    + kpi_card(
        "Kecamatan menurut status",
        f'{len(d_tahun)}<span class="kpi-unit">kecamatan</span>',
        f'<div class="kpi-status">{dots}</div>',
    )
    + "</div>",
    unsafe_allow_html=True,
)

st.write("")

# ---------------------------------------------------------------- PETA & TREN
t_kiri, t_kanan = st.columns([1.45, 1])
with t_kiri:
    with st.container(border=True):
        card_header("Sebaran status per kecamatan", f"{len(d_tahun)} kecamatan · Kota Semarang · {tahun}")
        render_peta(d_tahun, d_status, sorot)
with t_kanan:
    with st.container(border=True):
        st.markdown(
            '<div class="tren-top-bar">'
            '<div><p class="card-title">Tren jumlah murid</p>'
            f'<p class="card-sub" style="margin-bottom:4px;">Perbandingan SD negeri dan swasta · {tahun_opsi[0]} sampai {tahun_opsi[-1]} · '
            + ("seluruh kota" if kec == "Semua kecamatan" else kec)
            + "</p></div></div>",
            unsafe_allow_html=True,
        )
        st.button("Reset filter", key="btn_reset_filter", on_click=_reset_filter)
        render_tren(df, kec, tahun)

st.write("")

# ---------------------------------------------------------------- BAR CHARTS
badge_merah = '<span class="merah">■</span> Merah = melewati ambang'
b_kiri, b_kanan = st.columns(2)
with b_kiri:
    with st.container(border=True):
        card_header(
            "Rasio murid-guru per kecamatan",
            "Murid per 1 guru · urutan tertinggi ke terendah",
            kanan_html=badge_merah,
        )
        fig1, ambang = fig_rasio(d_status, d_tahun, sorot)
        st.plotly_chart(
            fig1,
            use_container_width=True,
            config={"displayModeBar": False},
            on_select=lambda: _pilih_dari_bar("bar_rasio"),
            selection_mode="points",
            key="bar_rasio",
        )
        st.markdown(
            card_foot(
                f"Ambang: di atas Q3 sebaran {len(d_tahun)} kecamatan ({fmt_dec(ambang)})",
                f"{len(d_status)} kecamatan",
            ),
            unsafe_allow_html=True,
        )
with b_kanan:
    with st.container(border=True):
        card_header(
            "Peringkat prioritas per kecamatan",
            f"Jumlah indikator di luar Normal (K1, K5, K8), skala 0–{PRIORITAS_MAX} · urutan tertinggi ke terendah",
            kanan_html=badge_merah,
        )
        st.plotly_chart(
            fig_prioritas(r_status, sorot),
            use_container_width=True,
            config={"displayModeBar": False},
            on_select=lambda: _pilih_dari_bar("bar_prioritas"),
            selection_mode="points",
            key="bar_prioritas",
        )
        st.markdown(
            card_foot(f"Ambang: {PRIORITAS_MAX} indikator = Prioritas", f"{len(r_status)} kecamatan"),
            unsafe_allow_html=True,
        )

# ---------------------------------------------------------------- TABEL LENGKAP
# Disembunyikan saat mode misi supaya tidak membocorkan jawaban (mis. urutan rasio murid per guru).
if MISI not in MISI_DEF:
    st.write("")
    with st.expander("Lihat data lengkap per kecamatan"):
        kolom_periode = [
            COL_KODE,
            "K4_Lama_Status_Kurang_Padat",
            "K7_Perubahan_Rasio_Murid_per_Guru",
            "K8_CAGR_Murid_Negeri",
            "K8_Status",
            "K10_Pergeseran_Proporsi_Swasta",
            "K11_Perubahan_Jumlah_Sekolah",
            COL_PRIORITAS,
        ]
        tabel = (
            d_status.merge(ringkas[kolom_periode], on=COL_KODE, how="left")
            .sort_values(COL_RASIO, ascending=False)[
                [
                    COL_KEC, "sekolah", "guru", "murid", COL_RASIO, COL_STATUS, COL_STATUS_RASIO, COL_PRIORITAS,
                    "K4_Lama_Status_Kurang_Padat", "K7_Perubahan_Rasio_Murid_per_Guru", "K8_CAGR_Murid_Negeri",
                    "K8_Status", "K10_Pergeseran_Proporsi_Swasta", "K11_Perubahan_Jumlah_Sekolah",
                ]
            ]
            .rename(
                columns={
                    COL_KEC: "Kecamatan",
                    "sekolah": "Sekolah",
                    "guru": "Guru",
                    "murid": "Murid",
                    COL_RASIO: "Murid per guru",
                    COL_STATUS: "Status sebaran",
                    COL_STATUS_RASIO: "Status rasio",
                    COL_PRIORITAS: "Indikator di luar Normal",
                    "K4_Lama_Status_Kurang_Padat": "Tahun Kurang/Padat",
                    "K7_Perubahan_Rasio_Murid_per_Guru": "Perubahan murid per guru",
                    "K8_CAGR_Murid_Negeri": "Pertumbuhan murid negeri (%/tahun)",
                    "K8_Status": "Status tren murid negeri",
                    "K10_Pergeseran_Proporsi_Swasta": "Pergeseran proporsi swasta (poin)",
                    "K11_Perubahan_Jumlah_Sekolah": "Perubahan jumlah sekolah",
                }
            )
        )
        st.dataframe(
            tabel,
            hide_index=True,
            use_container_width=True,
            column_config={
                "Murid per guru": st.column_config.NumberColumn(format="%.1f"),
                "Perubahan murid per guru": st.column_config.NumberColumn(format="%.2f"),
                "Pertumbuhan murid negeri (%/tahun)": st.column_config.NumberColumn(format="%.2f"),
                "Pergeseran proporsi swasta (poin)": st.column_config.NumberColumn(format="%.2f"),
            },
        )
        st.caption(
            f"Kolom Tahun Kurang/Padat sampai Perubahan jumlah sekolah, serta Indikator di luar Normal, "
            f"adalah ringkasan seluruh periode {tahun_opsi[0]} sampai {tahun_opsi[-1]}, bukan nilai tahun {tahun}."
        )

st.markdown(
    '<div class="foot">'
    "<span>Batas wilayah: OSM / HOT 2018 · disederhanakan</span>"
    "<span>Sumber data: BPS Kota Semarang</span>"
    "</div>",
    unsafe_allow_html=True,
)
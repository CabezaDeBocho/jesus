"""
Análisis de Defecto Lomo — Galvanizado
Streamlit app: sube tus CSVs y el xlsx, genera el reporte automáticamente.
"""

import streamlit as st
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import io
import re
import warnings
warnings.filterwarnings('ignore')

# ══════════════════════════════════════
# CONFIG
# ══════════════════════════════════════
st.set_page_config(
    page_title="Análisis Lomo",
    page_icon="🔬",
    layout="wide",
)

AZUL    = '#1a2f4e'
ROJO    = '#c0392b'
VERDE   = '#27ae60'
AMBAR   = '#e67e22'
GRIS    = '#555e6e'
BG_FIG  = '#f4f6f9'
BG_AX   = '#f9fafb'
WHITE   = '#ffffff'

# ── Tabla de capas ────────────────────────────────────────
CAPAS = {
    'F30':     dict(min=92,    obj=106.6, max=121.3, min_ctrl=99.3,  max_ctrl=114.0),
    'AUT_G40': dict(min=123,   obj=137.7, max=152.4, min_ctrl=130.4, max_ctrl=145.1),
    'A60':     dict(min=184.0, obj=189,   max=195,   min_ctrl=186.5, max_ctrl=191.5),
    'A50':     dict(min=153,   obj=160.2, max=167.4, min_ctrl=156.6, max_ctrl=163.8),
    'A46':     dict(min=141,   obj=152.4, max=163.9, min_ctrl=146.7, max_ctrl=158.2),
    'G46':     dict(min=141,   obj=148.8, max=156.6, min_ctrl=144.9, max_ctrl=152.7),
    'G40':     dict(min=123,   obj=132.4, max=141.8, min_ctrl=127.7, max_ctrl=137.1),
    'G36':     dict(min=110,   obj=120.1, max=130.2, min_ctrl=115.0, max_ctrl=125.1),
    'G33':     dict(min=101,   obj=113.6, max=126.2, min_ctrl=107.3, max_ctrl=119.9),
    'UL90':    dict(min=275,   obj=328,   max=381,   min_ctrl=301.5, max_ctrl=354.5),
    'UL60':    dict(min=184,   obj=210.4, max=236.8, min_ctrl=197.2, max_ctrl=223.6),
    'UL40':    dict(min=123,   obj=133.8, max=144.6, min_ctrl=131.2, max_ctrl=136.5),
    'UL30':    dict(min=92,    obj=116.6, max=141.2, min_ctrl=104.3, max_ctrl=128.9),
    'AUT_G125':dict(min=382.0, obj=410.3, max=439.8, min_ctrl=395.8, max_ctrl=416.3),
    'AUT_G50': dict(min=153.0, obj=181.5, max=200.0, min_ctrl=167.0, max_ctrl=187.5),
    'AUT_G60': dict(min=184.0, obj=212.0, max=240.0, min_ctrl=197.5, max_ctrl=218.0),
    'AUT_G65': dict(min=199.0, obj=227.3, max=272.0, min_ctrl=212.8, max_ctrl=233.3),
    'AUT_G70': dict(min=214.0, obj=242.5, max=272.0, min_ctrl=228.0, max_ctrl=248.5),
    'G120':    dict(min=367,   obj=394.2, max=421.4, min_ctrl=380.6, max_ctrl=407.8),
    'A36':     dict(min=110,   obj=118.0, max=126.0, min_ctrl=114.0, max_ctrl=122.0),
    'A30':     dict(min=92,    obj=102.8, max=113.6, min_ctrl=97.4,  max_ctrl=108.2),
    'G90':     dict(min=275,   obj=289,   max=303,   min_ctrl=282,   max_ctrl=296),
    'G60':     dict(min=184,   obj=195.4, max=206.8, min_ctrl=189.7, max_ctrl=201.1),
    'AUT_G46': dict(min=141.0, obj=152.4, max=163.8, min_ctrl=146.7, max_ctrl=158.1),
    'AUT_G30': dict(min=92.0,  obj=111.5, max=120.0, min_ctrl=101.5, max_ctrl=117.5),
    'A40':     dict(min=123,   obj=131.7, max=140.4, min_ctrl=127.4, max_ctrl=136.1),
    'A33':     dict(min=101,   obj=115.6, max=130.3, min_ctrl=108.3, max_ctrl=123.0),
    'G70':     dict(min=214,   obj=225.2, max=236.5, min_ctrl=219.6, max_ctrl=230.8),
    'G50':     dict(min=153,   obj=161.3, max=169.6, min_ctrl=157.2, max_ctrl=165.5),
    'G30':     dict(min=92,    obj=111.7, max=131.4, min_ctrl=101.9, max_ctrl=121.6),
    'AUT_G33': dict(min=101.0, obj=129.7, max=140.0, min_ctrl=115.2, max_ctrl=135.7),
    'AUT_G90': dict(min=275.0, obj=294.5, max=304.8, min_ctrl=284.5, max_ctrl=300.5),
}

def detectar_capa(nombre_archivo):
    nombre = nombre_archivo.upper()
    for capa in sorted(CAPAS.keys(), key=len, reverse=True):
        if capa.upper() in nombre:
            return capa
    return None

def clasificar_nivel(val, lim):
    if val < lim['min']:
        return 'Paro bajo'
    elif val < lim['min_ctrl']:
        return 'Aviso bajo'
    elif val <= lim['max_ctrl']:
        return 'OK'
    elif val <= lim['max']:
        return 'Aviso alto'
    else:
        return 'Paro alto'

# ══════════════════════════════════════
# ESTILO CSS
# ══════════════════════════════════════
st.markdown("""
<style>
    .main-title { font-size: 2rem; font-weight: 800; color: #1a2f4e; margin-bottom: 0; }
    .sub-title  { font-size: 1rem; color: #6B7280; margin-top: 0; margin-bottom: 1.5rem; }
    .kpi-box    { background: white; border-radius: 10px; padding: 1rem 1.2rem;
                  border-left: 4px solid #1a2f4e; box-shadow: 0 1px 4px rgba(0,0,0,0.07); }
    .kpi-val    { font-size: 1.6rem; font-weight: 800; margin: 0; }
    .kpi-lbl    { font-size: 0.78rem; color: #6B7280; margin: 0; }
    .section-hdr{ font-size: 1.1rem; font-weight: 700; color: #1a2f4e;
                  border-bottom: 2px solid #E5E7EB; padding-bottom: .3rem; margin: 1.5rem 0 .8rem; }
</style>
""", unsafe_allow_html=True)

st.markdown('<p class="main-title">🔬 Análisis de Defecto Lomo</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-title">Sube los archivos del rollo y genera el reporte automáticamente</p>', unsafe_allow_html=True)

# ══════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════
with st.sidebar:
    st.markdown("## 📂 Archivos del rollo")
    st.markdown("Descarga los CSVs de tu sistema y súbelos aquí.")

    st.markdown("**Obligatorios**")
    f_pm400 = st.file_uploader("PM400 Caliente (.csv)",          type=['csv'], key='pm400')
    f_ts    = st.file_uploader("Triple Spot PG100 (.csv)",       type=['csv'], key='ts')

    st.markdown("**Opcionales**")
    f_rec   = st.file_uploader("Perfil Recubrimiento PG100 (.csv)", type=['csv'], key='rec')

    st.markdown("---")
    ancho_galv = st.number_input("Ancho galvanizada (mm)", value=1483, step=1,
                                  help="Ancho del rollo galvanizado.")

    st.markdown("---")
    st.markdown("**Capa de recubrimiento**")
    capa_auto = None
    if f_ts is not None:
        capa_auto = detectar_capa(f_ts.name)
    capa_sel = st.selectbox(
        "Capa (para límites)",
        options=['— Seleccionar —'] + sorted(CAPAS.keys()),
        index=0 if capa_auto is None else (sorted(CAPAS.keys()).index(capa_auto) + 1
                                           if capa_auto in CAPAS else 0),
        help="Se detecta automáticamente del nombre del archivo."
    )
    if capa_auto and capa_sel == '— Seleccionar —':
        st.info(f"Detectada automáticamente: **{capa_auto}**")
    elif capa_auto:
        st.success(f"Detectada: **{capa_auto}**")

    st.markdown("---")
    st.markdown("**ℹ️ Lados del rollo**")
    st.markdown("Los lados corresponden a las columnas del Triple Spot:\n- **Motor** = TRIPLE SPOT LADO MOTOR\n- **Operador** = TRIPLE SPOT LADO OPERADOR")

# ══════════════════════════════════════
# FUNCIONES
# ══════════════════════════════════════
def procesar_pd200_manual(df_raw):
    """Limpia y prepara el DataFrame capturado manualmente en la tabla editable."""
    df = df_raw.copy()
    df = df.dropna(subset=['Pos_mm'])
    df['Pos_mm']   = pd.to_numeric(df['Pos_mm'],   errors='coerce')
    df['Galv_mm']  = pd.to_numeric(df['Galv_mm'],  errors='coerce')
    df['Decap_mm'] = pd.to_numeric(df['Decap_mm'], errors='coerce')
    df = df.dropna(subset=['Pos_mm'])
    df['Recub_um'] = (df['Galv_mm'] - df['Decap_mm']) * 1000
    return df.sort_values('Pos_mm').reset_index(drop=True)

def style_ax(ax, title, subtitle=''):
    ax.set_facecolor(BG_AX)
    ax.figure.set_facecolor(BG_FIG)
    full_title = f'{title}\n{subtitle}' if subtitle else title
    ax.set_title(full_title, fontsize=9, fontweight='bold', color=AZUL, pad=5, loc='left')
    ax.tick_params(labelsize=7.5, colors=GRIS)
    ax.spines[['top','right']].set_visible(False)
    ax.spines[['left','bottom']].set_color('#cccccc')
    ax.grid(color='#dde1e7', lw=0.5, linestyle='-')
    ax.set_axisbelow(True)

def racha_mas_larga(serie_bool):
    max_len, max_start = 0, 0
    cur_len, cur_start = 0, 0
    for i, v in enumerate(serie_bool):
        if v:
            if cur_len == 0:
                cur_start = i
            cur_len += 1
            if cur_len > max_len:
                max_len, max_start = cur_len, cur_start
        else:
            cur_len = 0
    return max_start, max_start + max_len - 1, max_len

def add_zona_spans(ax, largo_total):
    p_lim = largo_total * 0.15
    c_lim = largo_total * 0.85
    ax.axvspan(0,     p_lim,       alpha=0.06, color=AMBAR, zorder=0)
    ax.axvspan(c_lim, largo_total, alpha=0.06, color=AMBAR, zorder=0)

# ══════════════════════════════════════
# LÓGICA PRINCIPAL
# ══════════════════════════════════════
if f_pm400 is None or f_ts is None:
    st.info("👈 Sube al menos el **PM400 caliente** y el **Triple Spot** en el panel izquierdo para generar el análisis.")
    st.markdown("### ¿Qué archivos necesito?")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""
**Obligatorios (mínimo para el análisis)**
- `Curvas - XXXXXXPM400 CALIENTE.csv` — perfil de espesor del molino caliente
- `Curvas - XXXXXXPG100 triple spot.csv` — zinc en 3 puntos a lo largo del largo
        """)
    with col2:
        st.markdown("""
**Opcionales (añaden más gráficas)**
- `Curvas - XXXXXXPG100 perfil recubrimiento.csv` — zinc transversal Sup/Inf por zona
- `XXXXXXPD200_*.xlsx` — medición manual de perfil frío (galv vs decapada)
        """)
    st.stop()

# Leer archivos
pm400 = pd.read_csv(f_pm400)
ts    = pd.read_csv(f_ts)

nombre_rollo = f_ts.name.replace('Curvas - ', '').replace('PG100 triple spot.csv', '').strip()
if not nombre_rollo:
    nombre_rollo = "Rollo"

# Determinar capa activa
capa_activa = capa_auto if (capa_sel == '— Seleccionar —' and capa_auto) else (
    capa_sel if capa_sel != '— Seleccionar —' else None
)
lim = CAPAS.get(capa_activa) if capa_activa else None

# ── Métricas base ──────────────────────────────────────────
ts_motor    = ts['TRIPLE SPOT LADO MOTOR'].mean()
ts_centro   = ts['TRIPLE SPOT CENTRO LINEA'].mean()
ts_operador = ts['TRIPLE SPOT LADO OPERADOR'].mean()
desbalance  = ts_motor - ts_operador
largo_total = ts['x'].max()

p_lim = largo_total * 0.15
c_lim = largo_total * 0.85
punta_m  = ts['x'] / largo_total <= 0.15
cuerpo_m = (ts['x'] / largo_total > 0.15) & (ts['x'] / largo_total < 0.85)
cola_m   = ts['x'] / largo_total >= 0.85

des_punta  = (ts.loc[punta_m,  'TRIPLE SPOT LADO MOTOR'] - ts.loc[punta_m,  'TRIPLE SPOT LADO OPERADOR']).mean()
des_cuerpo = (ts.loc[cuerpo_m, 'TRIPLE SPOT LADO MOTOR'] - ts.loc[cuerpo_m, 'TRIPLE SPOT LADO OPERADOR']).mean()
des_cola   = (ts.loc[cola_m,   'TRIPLE SPOT LADO MOTOR'] - ts.loc[cola_m,   'TRIPLE SPOT LADO OPERADOR']).mean()

desbal_serie = ts['TRIPLE SPOT LADO MOTOR'] - ts['TRIPLE SPOT LADO OPERADOR']
crown_serie  = ts['TRIPLE SPOT CENTRO LINEA'] - (ts['TRIPLE SPOT LADO MOTOR'] + ts['TRIPLE SPOT LADO OPERADOR']) / 2
acumulado    = desbal_serie.cumsum()

# ── Encabezado ────────────────────────────────────────────
capa_txt = f" · Capa: {capa_activa}" if capa_activa else ""
st.markdown(f'<p class="section-hdr">Reporte: {nombre_rollo}{capa_txt}</p>', unsafe_allow_html=True)

# ── KPIs ──────────────────────────────────────────────────
k1, k2, k3, k4, k5 = st.columns(5)
def kpi(col, label, valor, color="#1a2f4e"):
    col.markdown(f"""
    <div class="kpi-box" style="border-left-color:{color}">
        <p class="kpi-val" style="color:{color}">{valor}</p>
        <p class="kpi-lbl">{label}</p>
    </div>""", unsafe_allow_html=True)

kpi(k1, "Zinc Motor",      f"{ts_motor:.1f} g/m²",    ROJO)
kpi(k2, "Zinc Centro",     f"{ts_centro:.1f} g/m²",   AZUL)
kpi(k3, "Zinc Operador",   f"{ts_operador:.1f} g/m²", VERDE)
kpi(k4, "Desbalance M−Op", f"{desbalance:+.1f} g/m²", ROJO if desbalance > 0 else VERDE)
kpi(k5, "Largo bobina",    f"{largo_total:.0f} m",    GRIS)

st.markdown("---")

# ══════════════════════════════════════
# SECCIÓN 1: Zinc longitudinal (triple spot)
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Zinc longitudinal — Triple Spot</p>', unsafe_allow_html=True)
col_g1, col_g2 = st.columns(2)

with col_g1:
    fig2, ax2 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
    sm = 10
    ax2.plot(ts['x'], ts['TRIPLE SPOT LADO OPERADOR'].rolling(sm,center=True,min_periods=1).mean(),
             color='#2196f3', lw=1.5, label=f'Operador · {ts_operador:.1f}', zorder=4)
    ax2.plot(ts['x'], ts['TRIPLE SPOT CENTRO LINEA'].rolling(sm,center=True,min_periods=1).mean(),
             color='#212121', lw=1.5, label=f'Centro · {ts_centro:.1f}', zorder=4)
    ax2.plot(ts['x'], ts['TRIPLE SPOT LADO MOTOR'].rolling(sm,center=True,min_periods=1).mean(),
             color='#f44336', lw=1.5, label=f'Motor · {ts_motor:.1f}', zorder=4)
    prom_total_s = ((ts['TRIPLE SPOT LADO MOTOR'] + ts['TRIPLE SPOT CENTRO LINEA'] + ts['TRIPLE SPOT LADO OPERADOR']) / 3
                    ).rolling(sm,center=True,min_periods=1).mean()
    ax2.plot(ts['x'], prom_total_s, color='#9C27B0', lw=1.5, ls='--',
             label=f'Promedio M+C+Op · {(ts_motor+ts_centro+ts_operador)/3:.1f}', zorder=4)

    if lim:
        ymax_band = max(ts['TRIPLE SPOT LADO MOTOR'].max(), lim['max']) * 1.03
        ymin_band = min(ts['TRIPLE SPOT LADO OPERADOR'].min(), lim['min']) * 0.97
        ax2.axhspan(lim['max'],      ymax_band,       alpha=0.08, color=ROJO,  zorder=0)
        ax2.axhspan(lim['max_ctrl'], lim['max'],      alpha=0.08, color=AMBAR, zorder=0)
        ax2.axhspan(lim['min_ctrl'], lim['max_ctrl'], alpha=0.05, color=VERDE, zorder=0)
        ax2.axhspan(lim['min'],      lim['min_ctrl'], alpha=0.08, color=AMBAR, zorder=0)
        ax2.axhspan(ymin_band,       lim['min'],      alpha=0.08, color=ROJO,  zorder=0)
        ax2.axhline(lim['obj'],      color='#1565c0', lw=1.3, ls='-',  alpha=0.8, zorder=3, label=f"Obj {lim['obj']:.1f}")
        ax2.axhline(lim['min_ctrl'], color=AMBAR, lw=1.0, ls='--', alpha=0.8, zorder=3, label=f"Min Ctrl {lim['min_ctrl']:.1f}")
        ax2.axhline(lim['max_ctrl'], color=AMBAR, lw=1.0, ls='--', alpha=0.8, zorder=3, label=f"Max Ctrl {lim['max_ctrl']:.1f}")
        ax2.axhline(lim['min'],      color=ROJO,  lw=1.0, ls='--', alpha=0.7, zorder=3, label=f"Min {lim['min']:.1f}")
        ax2.axhline(lim['max'],      color=ROJO,  lw=1.0, ls='--', alpha=0.7, zorder=3, label=f"Max {lim['max']:.1f}")

    add_zona_spans(ax2, largo_total)
    ax2.set_xlabel('Metros de rollo', fontsize=8, color=GRIS)
    ax2.set_ylabel('Capa (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax2, 'Operador / Centro / Motor — distribución de capa en el ANCHO del rollo')
    ax2.legend(fontsize=7, loc='lower center', ncol=2, framealpha=0.9,
               edgecolor='#cccccc', fancybox=False, bbox_to_anchor=(0.5, -0.32))
    fig2.tight_layout()
    fig2.subplots_adjust(bottom=0.22)
    st.pyplot(fig2, use_container_width=True)
    plt.close(fig2)

with col_g2:
    fig_nivel_ts, ax_nivel_ts = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
    ts['zinc_total_tmp'] = (ts['TRIPLE SPOT LADO MOTOR'] + ts['TRIPLE SPOT CENTRO LINEA'] + ts['TRIPLE SPOT LADO OPERADOR']) / 3
    ax_nivel_ts.plot(ts['x'], ts['zinc_total_tmp'], color=AZUL, lw=1.2, alpha=0.85, zorder=3, label='Zinc total (prom 3 lados)')

    if lim:
        ymin_tmp = min(ts['zinc_total_tmp'].min(), lim['min']) * 0.97
        ymax_tmp = max(ts['zinc_total_tmp'].max(), lim['max']) * 1.03
        ax_nivel_ts.axhspan(lim['max'],      ymax_tmp,              alpha=0.10, color=ROJO,  zorder=0, label='Paro alto')
        ax_nivel_ts.axhspan(lim['max_ctrl'], lim['max'],            alpha=0.10, color=AMBAR, zorder=0, label='Aviso alto')
        ax_nivel_ts.axhspan(lim['min_ctrl'], lim['max_ctrl'],       alpha=0.07, color=VERDE, zorder=0, label='OK')
        ax_nivel_ts.axhspan(lim['min'],      lim['min_ctrl'],       alpha=0.10, color=AMBAR, zorder=0)
        ax_nivel_ts.axhspan(ymin_tmp,        lim['min'],            alpha=0.10, color=ROJO,  zorder=0)
        ax_nivel_ts.axhline(lim['obj'], color='#1565c0', lw=1.3, ls='-',  alpha=0.8, zorder=4, label=f"Obj {lim['obj']:.1f}")
        ax_nivel_ts.axhline(lim['min'], color=ROJO,      lw=1.0, ls='--', alpha=0.7, zorder=4, label=f"Min {lim['min']:.1f}")
        ax_nivel_ts.axhline(lim['max'], color=ROJO,      lw=1.0, ls='--', alpha=0.7, zorder=4, label=f"Max {lim['max']:.1f}")
        ax_nivel_ts.set_ylim(ymin_tmp, ymax_tmp)

    add_zona_spans(ax_nivel_ts, largo_total)
    ax_nivel_ts.set_xlabel('Metros de rollo', fontsize=8, color=GRIS)
    ax_nivel_ts.set_ylabel('Zinc total (g/m²)', fontsize=8, color=GRIS)
    capa_lbl_ts = f" [{capa_activa}]" if capa_activa else " [sin capa seleccionada]"
    style_ax(ax_nivel_ts, f'Nivel de capa a lo largo del rollo{capa_lbl_ts}')
    ax_nivel_ts.legend(fontsize=7, loc='upper right', framealpha=0.9, edgecolor='#cccccc', fancybox=False, ncol=2)
    fig_nivel_ts.tight_layout()
    st.pyplot(fig_nivel_ts, use_container_width=True)
    plt.close(fig_nivel_ts)

# ══════════════════════════════════════
# SECCIÓN 2: Desbalance + Perfil promedio ANCHO
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Desbalance Motor − Operador</p>', unsafe_allow_html=True)
col_g3, col_g4 = st.columns(2)

with col_g3:
    fig3, ax3 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)

    racha_bool = desbal_serie > 0
    r_ini, r_fin, r_len = racha_mas_larga(racha_bool.values)
    x_arr = ts['x'].values
    desbal_smooth = desbal_serie.rolling(30, center=True, min_periods=1).mean()

    ax3.fill_between(ts['x'], desbal_serie, 0, where=(desbal_serie > 0), alpha=0.15, color=ROJO, zorder=1)
    ax3.fill_between(ts['x'], desbal_serie, 0, where=(desbal_serie < 0), alpha=0.15, color=VERDE, zorder=1)
    ax3.plot(ts['x'], desbal_serie,  color='#5555aa', lw=0.8, alpha=0.5, zorder=2, label='Motor−Op por lectura')
    ax3.plot(ts['x'], desbal_smooth, color='#2196f3', lw=1.8, zorder=3, label='Motor−Op suavizado (×30)')
    ax3.axhline(0, color=AZUL, lw=1.0, alpha=0.6, zorder=4)
    ax3.axhline(desbalance, color=ROJO, lw=1.0, ls='--', alpha=0.7, zorder=4,
                label=f'Prom {desbalance:+.1f} g/m²')

    if r_len > 0:
        x_ini_r = x_arr[r_ini]
        x_fin_r = x_arr[min(r_fin, len(x_arr)-1)]
        ax3.axvspan(x_ini_r, x_fin_r, alpha=0.20, color='#e91e63', zorder=1,
                    label=f'Racha más larga: {x_fin_r - x_ini_r:.0f}m')

    add_zona_spans(ax3, largo_total)
    ax3.set_xlabel('Metros de rollo', fontsize=8, color=GRIS)
    ax3.set_ylabel('Motor − Operador (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax3, 'Desbalance Motor−Operador → ¿cuál lado tiene más capa?')
    ax3.legend(fontsize=7, loc='lower right', framealpha=0.9, edgecolor='#cccccc', fancybox=False)
    fig3.tight_layout()
    st.pyplot(fig3, use_container_width=True)
    plt.close(fig3)

with col_g4:
    fig4, ax4 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)

    lados     = ['Operador', 'Centro', 'Motor']
    promedios = [ts_operador, ts_centro, ts_motor]
    colores_b = ['#2196f3', '#4caf50', '#f44336']
    bars = ax4.bar(lados, promedios, color=colores_b, width=0.5, edgecolor='white', lw=1.8, zorder=3)

    for bar, v, col_b in zip(bars, promedios, colores_b):
        ax4.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(promedios)*0.008,
                 f'{v:.1f}', ha='center', va='bottom', fontsize=14, fontweight='bold', color=col_b)

    if lim:
        ax4.axhline(lim['obj'],      color='#1565c0', lw=1.5, ls='-',  alpha=0.9, zorder=4, label=f"Obj {lim['obj']:.1f}")
        ax4.axhline(lim['min_ctrl'], color=AMBAR,     lw=1.2, ls='--', alpha=0.8, zorder=4, label=f"Min Ctrl {lim['min_ctrl']:.1f}")
        ax4.axhline(lim['max_ctrl'], color=AMBAR,     lw=1.2, ls='--', alpha=0.8, zorder=4, label=f"Max Ctrl {lim['max_ctrl']:.1f}")
        ax4.legend(fontsize=7, loc='lower right', framealpha=0.9, edgecolor='#cccccc', fancybox=False)

    delta = ts_motor - ts_operador
    ax4.annotate(f'D={delta:+.1f} g/m²', xy=(1, (ts_motor + ts_operador)/2),
                 fontsize=11, color=ROJO, fontweight='bold', ha='center',
                 bbox=dict(boxstyle='round,pad=0.3', facecolor='#fff3f3', edgecolor=ROJO, alpha=0.85))

    ax4.set_ylabel('Capa promedio (g/m²)', fontsize=8, color=GRIS)
    ax4.set_ylim(min(promedios)*0.92, max(promedios)*1.08)
    style_ax(ax4, 'Perfil promedio del ANCHO')
    ax4.grid(axis='x', visible=False)
    fig4.tight_layout()
    st.pyplot(fig4, use_container_width=True)
    plt.close(fig4)

# ══════════════════════════════════════
# SECCIÓN 3: Acumulado + Crown
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Acumulado y Crown</p>', unsafe_allow_html=True)
col_g5, col_g6 = st.columns(2)

with col_g5:
    fig5, ax5 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)

    acum_final = acumulado.iloc[-1]
    ax5.fill_between(ts['x'], acumulado, 0, where=(acumulado >= 0), alpha=0.18, color='#2196f3', zorder=1)
    ax5.fill_between(ts['x'], acumulado, 0, where=(acumulado < 0),  alpha=0.18, color='#f44336', zorder=1)
    ax5.plot(ts['x'], acumulado, color='#1a237e', lw=1.8, zorder=3,
             label=f'Acumulado Motor−Op (Final: {acum_final:+.0f})')
    ax5.axhline(0, color=AZUL, lw=1.0, alpha=0.5, zorder=4)

    add_zona_spans(ax5, largo_total)
    ax5.set_xlabel('Metros de rollo', fontsize=8, color=GRIS)
    ax5.set_ylabel('Acumulado Motor−Op (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax5, 'Motor−Op ACUMULADO — señal de lomo',
             subtitle='Si la línea baja/sube consistentemente → desbalance sistemático (lomo)')
    ax5.legend(fontsize=7, loc='upper right', framealpha=0.9, edgecolor='#cccccc', fancybox=False)
    ax5.text(0.02, 0.04,
             'Si oscila cerca de cero → variación natural del proceso',
             transform=ax5.transAxes, fontsize=6.5, color=GRIS,
             bbox=dict(boxstyle='round,pad=0.3', facecolor='white', alpha=0.7, edgecolor='#cccccc'))
    fig5.tight_layout()
    st.pyplot(fig5, use_container_width=True)
    plt.close(fig5)

with col_g6:
    fig6, ax6 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
    crown_prom   = crown_serie.mean()
    crown_smooth = crown_serie.rolling(30, center=True, min_periods=1).mean()

    ax6.fill_between(ts['x'], crown_serie, 0, where=(crown_serie < 0),  alpha=0.12, color='#9c27b0', zorder=1, label='corona (−)')
    ax6.fill_between(ts['x'], crown_serie, 0, where=(crown_serie >= 0), alpha=0.12, color=AMBAR,     zorder=1, label='build-up (+)')
    ax6.plot(ts['x'], crown_serie,  color='#ce93d8', lw=0.8, alpha=0.6, zorder=2)
    ax6.plot(ts['x'], crown_smooth, color='#7b1fa2', lw=2.0, zorder=3, label='Crown suavizado (×30)')
    ax6.axhline(0,          color=GRIS,     lw=1.0, alpha=0.5, zorder=4)
    ax6.axhline(crown_prom, color='#7b1fa2', lw=1.2, ls='--', alpha=0.8, zorder=4,
                label=f'Prom {crown_prom:+.1f} g/m²')

    add_zona_spans(ax6, largo_total)
    ax6.set_xlabel('Metros', fontsize=8, color=GRIS)
    ax6.set_ylabel('Crown (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax6, 'Crown = Centro − (Motor+Op)/2  · corona / build-up')
    ax6.legend(fontsize=7.5, loc='upper right', framealpha=0.9, edgecolor='#cccccc', fancybox=False)
    fig6.tight_layout()
    st.pyplot(fig6, use_container_width=True)
    plt.close(fig6)

# ══════════════════════════════════════
# SECCIÓN 4: Distribución pie (capa) — centrado y chico
# ══════════════════════════════════════
ts['zinc_total'] = (ts['TRIPLE SPOT LADO MOTOR'] + ts['TRIPLE SPOT CENTRO LINEA'] + ts['TRIPLE SPOT LADO OPERADOR']) / 3

st.markdown('<p class="section-hdr">Distribución de lecturas por nivel de capa</p>', unsafe_allow_html=True)
col_pie_l, col_pie_c, col_pie_r = st.columns([1, 2, 1])

with col_pie_c:
    fig8, ax8 = plt.subplots(figsize=(4, 3.2), facecolor=BG_FIG)

    if lim:
        niveles_orden = ['OK', 'Aviso bajo', 'Aviso alto', 'Paro bajo', 'Paro alto']
        colores_nivel = {'OK': VERDE, 'Aviso bajo': AMBAR, 'Aviso alto': '#e65100',
                         'Paro bajo': ROJO, 'Paro alto': '#7B0000'}
        clasificaciones = ts['zinc_total'].apply(lambda v: clasificar_nivel(v, lim))
        conteo = clasificaciones.value_counts()
        total  = len(clasificaciones)

        etiquetas, tamanios, colores_pie = [], [], []
        for nv in niveles_orden:
            if nv in conteo:
                cnt = conteo[nv]
                etiquetas.append(f'{nv}\n{cnt/total*100:.0f}%')
                tamanios.append(cnt)
                colores_pie.append(colores_nivel[nv])

        wedges, texts = ax8.pie(tamanios, labels=etiquetas, colors=colores_pie,
                                 startangle=90, wedgeprops=dict(edgecolor='white', linewidth=1.8),
                                 radius=0.85)
        for t in texts:
            t.set_fontsize(7.5)
        ax8.set_title(f'Distribución de lecturas · {capa_activa}',
                      fontsize=9, fontweight='bold', color=AZUL, pad=4)
    else:
        ax8.text(0.5, 0.5,
                 'Selecciona la capa\nen el panel izquierdo\npara ver la distribución',
                 ha='center', va='center', fontsize=10, color=GRIS,
                 transform=ax8.transAxes)
        ax8.set_title('Distribución de lecturas (sin capa seleccionada)',
                      fontsize=9, fontweight='bold', color=AZUL, pad=4)
        ax8.axis('off')

    fig8.tight_layout()
    st.pyplot(fig8, use_container_width=True)
    plt.close(fig8)

# ══════════════════════════════════════
# SECCIÓN 5: Perfiles (caliente + recubrimiento + PD200 frío)
# ══════════════════════════════════════
tiene_rec = f_rec is not None

# ══════════════════════════════════════
# CAPTURA MANUAL PD200
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Datos PD200 — Medición manual (opcional)</p>', unsafe_allow_html=True)

with st.expander("📋 Capturar datos del perfil frío PD200", expanded=False):
    st.markdown(
        "Copia los datos de la columna **CÁLCULOS PERFIL** del xlsx (Pos. mm · Galv. mm · Decap. mm). "
        "Puedes editar las celdas directamente o pegar desde Excel."
    )

    # Tabla con datos de ejemplo vacíos (90 filas, posiciones típicas)
    _default_rows = [
        {'Pos_mm': float(i*16), 'Galv_mm': None, 'Decap_mm': None}
        for i in range(90)
    ]
    _df_default = pd.DataFrame(_default_rows)

    df_pd200_input = st.data_editor(
        _df_default,
        column_config={
            'Pos_mm':   st.column_config.NumberColumn('Pos. (mm)',   format='%.1f', min_value=0),
            'Galv_mm':  st.column_config.NumberColumn('Galv. (mm)',  format='%.4f'),
            'Decap_mm': st.column_config.NumberColumn('Decap. (mm)', format='%.4f'),
        },
        num_rows='dynamic',
        use_container_width=True,
        key='pd200_editor',
        height=300,
    )

    _tiene_datos = df_pd200_input['Galv_mm'].notna().any()
    if _tiene_datos:
        st.success(f"✅ {df_pd200_input['Galv_mm'].notna().sum()} lecturas cargadas")
    else:
        st.info("Llena al menos la columna Galv. (mm) para ver la gráfica.")

tiene_pd200 = df_pd200_input['Galv_mm'].notna().any() if 'pd200_editor' in st.session_state else False

st.markdown('<p class="section-hdr">Perfiles de espesor y recubrimiento</p>', unsafe_allow_html=True)

# Siempre mostramos PM400 caliente; recubrimiento y PD200 son opcionales al lado
num_cols = 1 + (1 if tiene_rec else 0) + (1 if tiene_pd200 else 0)
perfil_cols = st.columns(num_cols)

# ── Perfil caliente PM400 ──────────────────────────────────
with perfil_cols[0]:
    fig1, ax1 = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
    ax1r = ax1.twinx()

    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 1ER TERCIO'], color='#3A86FF', lw=1.2, label='1er tercio', alpha=0.85)
    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 2DO TERCIO'], color=AMBAR,     lw=1.2, label='2do tercio', alpha=0.85)
    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 3ER TERCIO'], color=VERDE,     lw=1.2, label='3er tercio', alpha=0.85)
    ax1.plot(pm400['x'], pm400['PERFIL_ESPESOR'],             color=AZUL,      lw=2.0, ls='--', label='Promedio')
    ax1.axvline(750, color='#8338EC', lw=1, ls=':', alpha=0.6)
    ax1.set_xlim(1540, 0)

    for xi, yi, lbl, col_pt in [(1450, ts_motor,'Motor',ROJO), (750, ts_centro,'Centro',AZUL), (50, ts_operador,'Operador',VERDE)]:
        ax1r.scatter(xi, yi, color=col_pt, s=90, zorder=5, edgecolors='white', lw=1.5)
        ax1r.annotate(f'{lbl}\n{yi:.0f}', (xi, yi), textcoords='offset points',
                      xytext=(-28, 5), fontsize=7, color=col_pt, fontweight='bold')
    ax1r.set_ylabel('Zinc promedio (g/m²)', fontsize=8, color=GRIS)
    ax1r.tick_params(labelsize=7, colors=GRIS)
    ax1r.spines['top'].set_visible(False)
    ax1.set_xlabel('← Motor      Ancho (mm)      Operador →', fontsize=8, color=GRIS)
    ax1.set_ylabel('Perfil espesor relativo (µm)', fontsize=8, color=GRIS)
    style_ax(ax1, 'Perfil caliente PM400 + Zinc triple spot')
    ax1.legend(fontsize=7, loc='lower center', ncol=2, framealpha=0.9, edgecolor='#cccccc', fancybox=False)
    fig1.tight_layout()
    st.pyplot(fig1, use_container_width=True)
    plt.close(fig1)

# ── Perfil recubrimiento (opcional) ───────────────────────
if tiene_rec:
    rec = pd.read_csv(f_rec)
    idx_rec = 1
    with perfil_cols[idx_rec]:
        fig_r, ax_r = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
        x_pct = rec['x']
        for zona, col_z, nombre in [
            ('PUNTA', AMBAR, 'Punta'),
            ('CUERPO', AZUL, 'Cuerpo'),
            ('COLA', '#FB8500', 'Cola'),
        ]:
            sup_col = f'CURVA PERFIL {zona} SUPERIOR'
            inf_col = f'CURVA PERFIL {zona} INFERIOR'
            if sup_col in rec.columns:
                ax_r.plot(x_pct, rec[sup_col], color=col_z, lw=1.2, ls='-',  label=f'{nombre} Sup')
                ax_r.plot(x_pct, rec[inf_col], color=col_z, lw=1.2, ls='--', label=f'{nombre} Inf')
                ax_r.fill_between(x_pct, rec[sup_col], rec[inf_col], alpha=0.07, color=col_z)
        ax_r.set_xlabel('Ancho (% · 0=Operador, 100=Motor)', fontsize=8, color=GRIS)
        ax_r.set_ylabel('Zinc (g/m²)', fontsize=8, color=GRIS)
        style_ax(ax_r, 'Perfil recubrimiento Superior vs Inferior por zona')
        ax_r.legend(fontsize=6.5, ncol=3, loc='lower center', framealpha=0.85, bbox_to_anchor=(0.5,-0.35))
        fig_r.tight_layout()
        st.pyplot(fig_r, use_container_width=True)
        plt.close(fig_r)

# ── PD200 frío (opcional) ──────────────────────────────────
if tiene_pd200:
    pd200 = procesar_pd200_manual(df_pd200_input)
    idx_pd = (2 if tiene_rec else 1)
    with perfil_cols[idx_pd]:
        fig_p, ax_p = plt.subplots(figsize=(7, 4), facecolor=BG_FIG)
        df_galv  = pd200.dropna(subset=['Galv_mm'])
        df_decap = pd200.dropna(subset=['Decap_mm'])
        if not df_galv.empty:
            ax_p.plot(df_galv['Pos_mm'],  df_galv['Galv_mm']*1000,
                      color=AZUL,  lw=1.4, label='Galvanizada (µm)')
        if not df_decap.empty:
            ax_p.plot(df_decap['Pos_mm'], df_decap['Decap_mm']*1000,
                      color=AMBAR, lw=1.4, ls='--', label='Decapada (µm)')
        df_ambos = pd200.dropna(subset=['Galv_mm', 'Decap_mm'])
        if not df_ambos.empty:
            ax_p.fill_between(df_ambos['Pos_mm'],
                              df_ambos['Galv_mm']*1000,
                              df_ambos['Decap_mm']*1000,
                              alpha=0.15, color=ROJO, label='Capa de zinc')
        ancho_real = pd200['Pos_mm'].max()
        ax_p.axvspan(0,               80,         alpha=0.08, color=ROJO)
        ax_p.axvspan(ancho_real - 80, ancho_real, alpha=0.08, color=ROJO)
        y_top = df_galv['Galv_mm'].max() * 1000 if not df_galv.empty else 1.3
        ax_p.text(40,              y_top, 'Operador', ha='center', fontsize=7.5, color=ROJO, fontweight='bold')
        ax_p.text(ancho_real - 40, y_top, 'Motor',    ha='center', fontsize=7.5, color=ROJO, fontweight='bold')
        ax_p.set_xlabel('Posición transversal (mm · desde borde Operador)', fontsize=8, color=GRIS)
        ax_p.set_ylabel('Espesor (µm)', fontsize=8, color=GRIS)
        style_ax(ax_p, 'Perfil frío PD200 — Galvanizada vs Decapada')
        ax_p.legend(fontsize=7.5, loc='lower center', framealpha=0.85)
        fig_p.tight_layout()
        st.pyplot(fig_p, use_container_width=True)
        plt.close(fig_p)

# ══════════════════════════════════════
# TABLA RESUMEN
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Resumen numérico</p>', unsafe_allow_html=True)

st.markdown("**Promedio zinc por lado — bobina completa**")
col_lado1, col_lado2, col_lado3, col_lado4 = st.columns(4)
def kpi_lado(col, label, valor, color="#1a2f4e"):
    col.markdown(f"""
    <div class="kpi-box" style="border-left-color:{color}">
        <p class="kpi-val" style="color:{color}">{valor}</p>
        <p class="kpi-lbl">{label}</p>
    </div>""", unsafe_allow_html=True)

kpi_lado(col_lado1, "Promedio Motor",    f"{ts_motor:.2f} g/m²",    ROJO)
kpi_lado(col_lado2, "Promedio Centro",   f"{ts_centro:.2f} g/m²",   AZUL)
kpi_lado(col_lado3, "Promedio Operador", f"{ts_operador:.2f} g/m²", VERDE)
kpi_lado(col_lado4, "Desbalance M−Op",  f"{desbalance:+.2f} g/m²", ROJO if desbalance > 0 else VERDE)

st.markdown("<br>", unsafe_allow_html=True)

st.markdown("**Detalle por zona**")
resumen = pd.DataFrame({
    'Zona':            ['Punta (0–15%)', 'Cuerpo (15–85%)', 'Cola (85–100%)', '📌 TOTAL bobina'],
    'Motor (g/m²)':    [
        ts.loc[punta_m,  'TRIPLE SPOT LADO MOTOR'].mean(),
        ts.loc[cuerpo_m, 'TRIPLE SPOT LADO MOTOR'].mean(),
        ts.loc[cola_m,   'TRIPLE SPOT LADO MOTOR'].mean(),
        ts_motor
    ],
    'Centro (g/m²)':   [
        ts.loc[punta_m,  'TRIPLE SPOT CENTRO LINEA'].mean(),
        ts.loc[cuerpo_m, 'TRIPLE SPOT CENTRO LINEA'].mean(),
        ts.loc[cola_m,   'TRIPLE SPOT CENTRO LINEA'].mean(),
        ts_centro
    ],
    'Operador (g/m²)': [
        ts.loc[punta_m,  'TRIPLE SPOT LADO OPERADOR'].mean(),
        ts.loc[cuerpo_m, 'TRIPLE SPOT LADO OPERADOR'].mean(),
        ts.loc[cola_m,   'TRIPLE SPOT LADO OPERADOR'].mean(),
        ts_operador
    ],
    'Desbalance M−Op': [des_punta, des_cuerpo, des_cola, desbalance],
}).round(2)

st.dataframe(
    resumen.style.format({
        'Motor (g/m²)': '{:.2f}', 'Centro (g/m²)': '{:.2f}',
        'Operador (g/m²)': '{:.2f}', 'Desbalance M−Op': '{:+.2f}'
    }),
    use_container_width=True, hide_index=True
)

st.markdown("---")
st.markdown(
    "<small style='color:#9CA3AF'>Lados según columnas Triple Spot: Motor = TRIPLE SPOT LADO MOTOR · Operador = TRIPLE SPOT LADO OPERADOR</small>",
    unsafe_allow_html=True
)

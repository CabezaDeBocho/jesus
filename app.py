"""
Análisis de Defecto Lomo — Galvanizado Ternium
Streamlit app: sube tus CSVs y el xlsx, genera el reporte automáticamente.

Archivos necesarios:
  - PM400 caliente .csv
  - Triple spot PG100 .csv
  - Perfil recubrimiento PG100 .csv   (opcional)
  - PD200 medición manual .xlsx        (opcional)
"""

import streamlit as st
import pandas as pd
import numpy as np
import openpyxl
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
import io
import warnings
warnings.filterwarnings('ignore')

# ══════════════════════════════════════
# CONFIG
# ══════════════════════════════════════
st.set_page_config(
    page_title="Análisis Lomo — Ternium",
    page_icon="🔬",
    layout="wide",
)

# Colores corporativos del reporte
AZUL   = '#1D3557'
ROJO   = '#E63946'
VERDE  = '#2DC653'
AMBAR  = '#F4A261'
GRIS   = '#6B7280'
BG     = '#F8F9FB'
WHITE  = '#FFFFFF'

# ══════════════════════════════════════
# HEADER
# ══════════════════════════════════════
st.markdown("""
<style>
    .main-title { font-size: 2rem; font-weight: 800; color: #1D3557; margin-bottom: 0; }
    .sub-title  { font-size: 1rem; color: #6B7280; margin-top: 0; margin-bottom: 1.5rem; }
    .kpi-box    { background: white; border-radius: 10px; padding: 1rem 1.2rem;
                  border-left: 4px solid #1D3557; box-shadow: 0 1px 4px rgba(0,0,0,0.07); }
    .kpi-val    { font-size: 1.6rem; font-weight: 800; margin: 0; }
    .kpi-lbl    { font-size: 0.78rem; color: #6B7280; margin: 0; }
    .section-hdr{ font-size: 1.1rem; font-weight: 700; color: #1D3557;
                  border-bottom: 2px solid #E5E7EB; padding-bottom: .3rem; margin: 1.5rem 0 .8rem; }
</style>
""", unsafe_allow_html=True)

st.markdown('<p class="main-title">🔬 Análisis de Defecto Lomo</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-title">Galvanizado Ternium · Sube los archivos del rollo y genera el reporte automáticamente</p>', unsafe_allow_html=True)

# ══════════════════════════════════════
# SIDEBAR — CARGA DE ARCHIVOS
# ══════════════════════════════════════
with st.sidebar:
    st.markdown("## 📂 Archivos del rollo")
    st.markdown("Descarga los CSVs de tu sistema y súbelos aquí.")

    st.markdown("**Obligatorios**")
    f_pm400 = st.file_uploader("PM400 Caliente (.csv)",          type=['csv'], key='pm400')
    f_ts    = st.file_uploader("Triple Spot PG100 (.csv)",       type=['csv'], key='ts')

    st.markdown("**Opcionales**")
    f_rec   = st.file_uploader("Perfil Recubrimiento PG100 (.csv)", type=['csv'], key='rec')
    f_pd200 = st.file_uploader("PD200 Medición Manual (.xlsx)",      type=['xlsx'], key='pd200')

    st.markdown("---")
    ancho_galv = st.number_input("Ancho galvanizada (mm)", value=1483, step=1,
                                  help="Ancho del rollo galvanizado. Ajusta si difiere.")
    st.markdown("---")
    st.markdown("**ℹ️ Convención de lados**")
    st.markdown("- Operador MC4 = Motor GLV\n- Motor MC4 = Operador GLV\n- El rollo se enrolla en sentido inverso")

# ══════════════════════════════════════
# FUNCIONES DE LECTURA
# ══════════════════════════════════════
@st.cache_data
def leer_pd200(archivo, ancho):
    wb = openpyxl.load_workbook(archivo, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 9: continue
        if isinstance(row[0], (int,float)) and isinstance(row[2], (float,int)) and row[2] is not None:
            rows.append({'Pos_pulg': row[1], 'Galv_mm': row[2], 'Decap_mm': row[3], 'Bloque': 'Op'})
        if isinstance(row[5], (int,float)) and isinstance(row[7], (float,int)) and row[7] is not None:
            rows.append({'Pos_pulg': row[6], 'Galv_mm': row[7], 'Decap_mm': row[8], 'Bloque': 'Centro'})
        if isinstance(row[10], (int,float)) and isinstance(row[12], (float,int)) and row[12] is not None:
            rows.append({'Pos_pulg': row[11], 'Galv_mm': row[12], 'Decap_mm': row[13], 'Bloque': 'Motor'})
    df = pd.DataFrame(rows).dropna(subset=['Galv_mm'])
    def calc_pos(r):
        return ancho - r['Pos_pulg']*25.4 if r['Bloque'] == 'Motor' else r['Pos_pulg']*25.4
    df['Pos_mm'] = df.apply(calc_pos, axis=1)
    df['Recub_um'] = (df['Galv_mm'] - df['Decap_mm']) * 1000
    return df.sort_values('Pos_mm').dropna(subset=['Recub_um'])

def style_ax(ax, title):
    ax.set_facecolor(WHITE)
    ax.set_title(title, fontsize=9.5, fontweight='bold', color=AZUL, pad=6, loc='left')
    ax.tick_params(labelsize=7.5, colors=GRIS)
    ax.spines[['top','right']].set_visible(False)
    ax.spines[['left','bottom']].set_color('#DDE1E7')
    ax.grid(color='#EEEFF2', lw=0.5)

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

# Leer archivos obligatorios
pm400 = pd.read_csv(f_pm400)
ts    = pd.read_csv(f_ts)

# Detectar ID del rollo desde el nombre del archivo
nombre_rollo = f_ts.name.replace('Curvas - ', '').replace('PG100 triple spot.csv', '').strip()
if not nombre_rollo:
    nombre_rollo = "Rollo"

# ── Métricas ──────────────────────────────────────────────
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

# ── Encabezado del reporte ────────────────────────────────
st.markdown(f'<p class="section-hdr">Reporte: {nombre_rollo}</p>', unsafe_allow_html=True)

# KPIs
k1, k2, k3, k4, k5 = st.columns(5)
def kpi(col, label, valor, color="#1D3557"):
    col.markdown(f"""
    <div class="kpi-box" style="border-left-color:{color}">
        <p class="kpi-val" style="color:{color}">{valor}</p>
        <p class="kpi-lbl">{label}</p>
    </div>""", unsafe_allow_html=True)

kpi(k1, "Zinc Motor",         f"{ts_motor:.1f} g/m²",    ROJO)
kpi(k2, "Zinc Centro",        f"{ts_centro:.1f} g/m²",   AZUL)
kpi(k3, "Zinc Operador",      f"{ts_operador:.1f} g/m²", VERDE)
kpi(k4, "Desbalance M−Op",    f"+{desbalance:.1f} g/m²", ROJO if desbalance > 7 else VERDE)
kpi(k5, "Largo bobina",       f"{largo_total:.0f} m",    GRIS)

st.markdown("---")

# ══════════════════════════════════════
# GRÁFICAS
# ══════════════════════════════════════

# ── Fila 1: PM400 + Triple spot longitudinal ──────────────
st.markdown('<p class="section-hdr">Perfil caliente y zinc longitudinal</p>', unsafe_allow_html=True)
col_g1, col_g2 = st.columns(2)

with col_g1:
    fig1, ax1 = plt.subplots(figsize=(7, 4), facecolor=BG)
    ax1r = ax1.twinx()
    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 1ER TERCIO'], color='#3A86FF', lw=1.2, label='1er tercio', alpha=0.8)
    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 2DO TERCIO'], color=AMBAR,     lw=1.2, label='2do tercio', alpha=0.8)
    ax1.plot(pm400['x'], pm400['PERFIL PROMEDIO 3ER TERCIO'], color=VERDE,     lw=1.2, label='3er tercio', alpha=0.8)
    ax1.plot(pm400['x'], pm400['PERFIL_ESPESOR'],             color=AZUL,      lw=1.8, ls='--', label='Promedio')
    ax1.axvline(750, color='#8338EC', lw=1, ls=':', alpha=0.6)
    ax1.set_xlim(1540, 0)
    for xi, yi, lbl in [(1450, ts_motor,'Motor'), (750, ts_centro,'Centro'), (50, ts_operador,'Op')]:
        ax1r.scatter(xi, yi, color=ROJO if lbl=='Motor' else (AZUL if lbl=='Centro' else VERDE),
                     s=80, zorder=5, edgecolors='white', lw=1.2)
        ax1r.annotate(f'{lbl}\n{yi:.0f}', (xi, yi), textcoords='offset points',
                      xytext=(-28, 5), fontsize=7, color=GRIS, fontweight='bold')
    ax1r.set_ylabel('Zinc promedio (g/m²)', fontsize=8, color=GRIS)
    ax1r.tick_params(labelsize=7, colors=GRIS)
    ax1r.spines['top'].set_visible(False)
    ax1.set_xlabel('← Motor GLV      Ancho (mm)      Operador GLV →', fontsize=8, color=GRIS)
    ax1.set_ylabel('Perfil espesor relativo (µm)', fontsize=8, color=GRIS)
    style_ax(ax1, 'Perfil caliente PM400 + Zinc triple spot')
    ax1.legend(fontsize=7, loc='lower center', ncol=2, framealpha=0.85)
    fig1.tight_layout()
    st.pyplot(fig1, use_container_width=True)
    plt.close(fig1)

with col_g2:
    fig2, ax2 = plt.subplots(figsize=(7, 4), facecolor=BG)
    ax2.fill_between(ts['x'], ts['TRIPLE SPOT LADO MOTOR'],    alpha=0.1, color=ROJO)
    ax2.fill_between(ts['x'], ts['TRIPLE SPOT LADO OPERADOR'], alpha=0.1, color=VERDE)
    ax2.plot(ts['x'], ts['TRIPLE SPOT LADO MOTOR'],    color=ROJO,  lw=1.3, label=f'Motor ({ts_motor:.1f} g/m²)')
    ax2.plot(ts['x'], ts['TRIPLE SPOT CENTRO LINEA'],  color=AZUL,  lw=1.3, label=f'Centro ({ts_centro:.1f} g/m²)')
    ax2.plot(ts['x'], ts['TRIPLE SPOT LADO OPERADOR'], color=VERDE, lw=1.3, label=f'Operador ({ts_operador:.1f} g/m²)')
    ax2.axhline(ts_motor,    color=ROJO,  lw=0.8, ls='--', alpha=0.5)
    ax2.axhline(ts_operador, color=VERDE, lw=0.8, ls='--', alpha=0.5)
    ax2.axvspan(0,     p_lim,       alpha=0.07, color=AMBAR)
    ax2.axvspan(c_lim, largo_total, alpha=0.07, color='#FB8500')
    ax2.set_xlabel('Largo de la bobina (m)', fontsize=8, color=GRIS)
    ax2.set_ylabel('Zinc (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax2, 'Zinc triple spot — largo completo')
    ax2.legend(fontsize=8, loc='upper right', framealpha=0.85)
    fig2.tight_layout()
    st.pyplot(fig2, use_container_width=True)
    plt.close(fig2)

# ── Fila 2: Desbalance longitudinal + barras por zona ─────
st.markdown('<p class="section-hdr">Desbalance Motor − Operador</p>', unsafe_allow_html=True)
col_g3, col_g4 = st.columns(2)

with col_g3:
    fig3, ax3 = plt.subplots(figsize=(7, 4), facecolor=BG)
    desbal = ts['TRIPLE SPOT LADO MOTOR'] - ts['TRIPLE SPOT LADO OPERADOR']
    ax3.fill_between(ts['x'], desbal, 0, where=(desbal > 0), alpha=0.22, color=ROJO, label='Motor > Op')
    ax3.fill_between(ts['x'], desbal, 0, where=(desbal < 0), alpha=0.22, color=VERDE, label='Op > Motor')
    ax3.plot(ts['x'], desbal, color=ROJO, lw=1.3)
    ax3.axhline(0,          color=AZUL, lw=1.0, alpha=0.5)
    ax3.axhline(desbalance, color=ROJO, lw=1.0, ls='--', alpha=0.7, label=f'Prom +{desbalance:.1f} g/m²')
    ax3.axvspan(0,     p_lim,       alpha=0.06, color=AMBAR)
    ax3.axvspan(c_lim, largo_total, alpha=0.06, color='#FB8500')
    ax3.set_xlabel('Largo de la bobina (m)', fontsize=8, color=GRIS)
    ax3.set_ylabel('Desbalance Motor − Op (g/m²)', fontsize=8, color=GRIS)
    style_ax(ax3, 'Desbalance Motor − Operador (causa del lomo)')
    ax3.legend(fontsize=8, loc='upper right', framealpha=0.85)
    fig3.tight_layout()
    st.pyplot(fig3, use_container_width=True)
    plt.close(fig3)

with col_g4:
    fig4, ax4 = plt.subplots(figsize=(7, 4), facecolor=BG)
    zonas = ['Punta\n(0–15%)', 'Cuerpo\n(15–85%)', 'Cola\n(85–100%)']
    vals  = [des_punta, des_cuerpo, des_cola]
    colores_barra = [AMBAR, AZUL, '#FB8500']
    bars = ax4.bar(zonas, vals, color=colores_barra, width=0.5, edgecolor='white', lw=1.2)
    for bar, v in zip(bars, vals):
        prefix = '+' if v >= 0 else ''
        ax4.text(bar.get_x() + bar.get_width()/2,
                 (bar.get_height() if v >= 0 else 0) + abs(max(vals))*0.03,
                 f'{prefix}{v:.1f}', ha='center', va='bottom',
                 fontsize=11, fontweight='bold', color=bar.get_facecolor())
    ax4.axhline(0, color=GRIS, lw=0.8)
    ax4.set_ylabel('Desbalance Motor − Op (g/m²)', fontsize=8, color=GRIS)
    ymax = max(abs(v) for v in vals) * 1.35
    ax4.set_ylim(-ymax*0.1, ymax)
    style_ax(ax4, 'Desbalance por zona de la bobina')
    ax4.grid(axis='x', visible=False)
    fig4.tight_layout()
    st.pyplot(fig4, use_container_width=True)
    plt.close(fig4)

# ── Fila 3: Opcionales ────────────────────────────────────
tiene_rec   = f_rec   is not None
tiene_pd200 = f_pd200 is not None

if tiene_rec or tiene_pd200:
    st.markdown('<p class="section-hdr">Perfil de recubrimiento y espesor frío</p>', unsafe_allow_html=True)
    col_g5, col_g6 = st.columns(2)

if tiene_rec:
    rec = pd.read_csv(f_rec)
    with col_g5:
        fig5, ax5 = plt.subplots(figsize=(7, 4), facecolor=BG)
        x_pct = rec['x']
        for zona, col_z, nombre in [
            ('PUNTA', AMBAR, 'Punta'),
            ('CUERPO', AZUL, 'Cuerpo'),
            ('COLA', '#FB8500', 'Cola'),
        ]:
            sup_col = f'CURVA PERFIL {zona} SUPERIOR'
            inf_col = f'CURVA PERFIL {zona} INFERIOR'
            if sup_col in rec.columns:
                ax5.plot(x_pct, rec[sup_col], color=col_z, lw=1.2, ls='-',  label=f'{nombre} Sup')
                ax5.plot(x_pct, rec[inf_col], color=col_z, lw=1.2, ls='--', label=f'{nombre} Inf')
                ax5.fill_between(x_pct, rec[sup_col], rec[inf_col], alpha=0.07, color=col_z)
        ax5.set_xlabel('Ancho (% · 0=Operador, 100=Motor)', fontsize=8, color=GRIS)
        ax5.set_ylabel('Zinc (g/m²)', fontsize=8, color=GRIS)
        style_ax(ax5, 'Perfil recubrimiento Superior vs Inferior por zona')
        ax5.legend(fontsize=6.5, ncol=3, loc='lower center', framealpha=0.85, bbox_to_anchor=(0.5,-0.35))
        fig5.tight_layout()
        st.pyplot(fig5, use_container_width=True)
        plt.close(fig5)

if tiene_pd200:
    pd200 = leer_pd200(f_pd200, ancho_galv)
    with (col_g6 if tiene_rec else col_g5):
        fig6, ax6 = plt.subplots(figsize=(7, 4), facecolor=BG)
        ax6.plot(pd200['Pos_mm'], pd200['Galv_mm']*1000,  color=AZUL,  lw=1.4, label='Galvanizada (µm)')
        ax6.plot(pd200['Pos_mm'], pd200['Decap_mm']*1000, color=AMBAR, lw=1.4, ls='--', label='Decapada (µm)')
        ax6.fill_between(pd200['Pos_mm'], pd200['Galv_mm']*1000, pd200['Decap_mm']*1000,
                         alpha=0.15, color=ROJO, label='Capa de zinc')
        ax6.axvspan(0,              80,        alpha=0.08, color=ROJO)
        ax6.axvspan(ancho_galv-80, ancho_galv, alpha=0.08, color=ROJO)
        y_top = pd200['Galv_mm'].max() * 1000
        ax6.text(40,          y_top, 'Op',    ha='center', fontsize=7.5, color=ROJO, fontweight='bold')
        ax6.text(ancho_galv-40, y_top, 'Motor', ha='center', fontsize=7.5, color=ROJO, fontweight='bold')
        ax6.set_xlabel('Posición transversal (mm · desde borde Op)', fontsize=8, color=GRIS)
        ax6.set_ylabel('Espesor (µm)', fontsize=8, color=GRIS)
        style_ax(ax6, 'Perfil frío PD200 — Galvanizada vs Decapada')
        ax6.legend(fontsize=7.5, loc='lower center', framealpha=0.85)
        fig6.tight_layout()
        st.pyplot(fig6, use_container_width=True)
        plt.close(fig6)

# ══════════════════════════════════════
# TABLA RESUMEN NUMÉRICO
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Resumen numérico</p>', unsafe_allow_html=True)

# ── Promedio por lado (toda la bobina) ───────────────────
st.markdown("**Promedio zinc por lado — bobina completa**")
col_lado1, col_lado2, col_lado3, col_lado4 = st.columns(4)
def kpi_lado(col, label, valor, color="#1D3557"):
    col.markdown(f"""
    <div class="kpi-box" style="border-left-color:{color}">
        <p class="kpi-val" style="color:{color}">{valor}</p>
        <p class="kpi-lbl">{label}</p>
    </div>""", unsafe_allow_html=True)

kpi_lado(col_lado1, "Promedio Motor",    f"{ts_motor:.2f} g/m²",             ROJO)
kpi_lado(col_lado2, "Promedio Centro",   f"{ts_centro:.2f} g/m²",            AZUL)
kpi_lado(col_lado3, "Promedio Operador", f"{ts_operador:.2f} g/m²",          VERDE)
kpi_lado(col_lado4, "Desbalance M−Op",  f"{desbalance:+.2f} g/m²",          ROJO if desbalance > 0 else VERDE)

st.markdown("<br>", unsafe_allow_html=True)

# ── Tabla por zona ────────────────────────────────────────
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

# ══════════════════════════════════════
# BOTÓN: DESCARGAR REPORTE COMPLETO
# ══════════════════════════════════════
st.markdown('<p class="section-hdr">Exportar reporte</p>', unsafe_allow_html=True)

if st.button("📥 Generar imagen del reporte completo (PNG)"):
    # Replicar el reporte de 6 gráficas en una sola imagen
    fig_rep = plt.figure(figsize=(18, 20), facecolor=BG)
    fig_rep.suptitle(f'REPORTE LOMO — {nombre_rollo}\n{dx_texto}',
                     fontsize=14, fontweight='bold', color=AZUL, y=0.99)

    gs_rep = gridspec.GridSpec(3, 2, figure=fig_rep,
                               top=0.95, bottom=0.04,
                               left=0.07, right=0.97,
                               hspace=0.50, wspace=0.30)

    # G1
    a1 = fig_rep.add_subplot(gs_rep[0, 0])
    a1r = a1.twinx()
    a1.plot(pm400['x'], pm400['PERFIL PROMEDIO 1ER TERCIO'], color='#3A86FF', lw=1.1, label='1er T', alpha=0.8)
    a1.plot(pm400['x'], pm400['PERFIL PROMEDIO 2DO TERCIO'], color=AMBAR,     lw=1.1, label='2do T', alpha=0.8)
    a1.plot(pm400['x'], pm400['PERFIL PROMEDIO 3ER TERCIO'], color=VERDE,     lw=1.1, label='3er T', alpha=0.8)
    a1.plot(pm400['x'], pm400['PERFIL_ESPESOR'],             color=AZUL,      lw=1.6, ls='--', label='Prom')
    a1.set_xlim(1540, 0)
    for xi, yi, lbl in [(1450, ts_motor,'M'), (750, ts_centro,'C'), (50, ts_operador,'O')]:
        a1r.scatter(xi, yi, color=ROJO if lbl=='M' else (AZUL if lbl=='C' else VERDE), s=70, zorder=5)
        a1r.annotate(f'{lbl}:{yi:.0f}', (xi, yi), xytext=(-22, 4), textcoords='offset points', fontsize=7, color=GRIS)
    a1r.tick_params(labelsize=7, colors=GRIS); a1r.spines['top'].set_visible(False)
    style_ax(a1, 'G1 · PM400 + Zinc triple spot'); a1.legend(fontsize=6.5, ncol=2, loc='lower center', framealpha=0.8)
    a1.set_xlabel('← Motor GLV   Ancho (mm)   Op GLV →', fontsize=7.5, color=GRIS)

    # G2
    a2 = fig_rep.add_subplot(gs_rep[0, 1])
    a2.plot(ts['x'], ts['TRIPLE SPOT LADO MOTOR'],    color=ROJO,  lw=1.2, label=f'Motor {ts_motor:.1f}')
    a2.plot(ts['x'], ts['TRIPLE SPOT CENTRO LINEA'],  color=AZUL,  lw=1.2, label=f'Centro {ts_centro:.1f}')
    a2.plot(ts['x'], ts['TRIPLE SPOT LADO OPERADOR'], color=VERDE, lw=1.2, label=f'Op {ts_operador:.1f}')
    a2.axvspan(0, p_lim, alpha=0.07, color=AMBAR); a2.axvspan(c_lim, largo_total, alpha=0.07, color='#FB8500')
    style_ax(a2, 'G2 · Triple spot longitudinal'); a2.legend(fontsize=7.5, loc='upper right', framealpha=0.85)
    a2.set_xlabel('Largo (m)', fontsize=7.5, color=GRIS); a2.set_ylabel('Zinc (g/m²)', fontsize=7.5, color=GRIS)

    # G3
    a3 = fig_rep.add_subplot(gs_rep[1, 0])
    db = ts['TRIPLE SPOT LADO MOTOR'] - ts['TRIPLE SPOT LADO OPERADOR']
    a3.fill_between(ts['x'], db, 0, where=(db>0), alpha=0.2, color=ROJO, label='Motor > Op')
    a3.fill_between(ts['x'], db, 0, where=(db<0), alpha=0.2, color=VERDE, label='Op > Motor')
    a3.plot(ts['x'], db, color=ROJO, lw=1.2)
    a3.axhline(desbalance, color=ROJO, lw=1, ls='--', alpha=0.7, label=f'Prom +{desbalance:.1f}')
    a3.axvspan(0, p_lim, alpha=0.06, color=AMBAR); a3.axvspan(c_lim, largo_total, alpha=0.06, color='#FB8500')
    style_ax(a3, 'G3 · Desbalance Motor − Op'); a3.legend(fontsize=7.5, loc='upper right', framealpha=0.85)
    a3.set_xlabel('Largo (m)', fontsize=7.5, color=GRIS); a3.set_ylabel('g/m²', fontsize=7.5, color=GRIS)

    # G4
    a4 = fig_rep.add_subplot(gs_rep[1, 1])
    brs = a4.bar(['Punta\n0–15%','Cuerpo\n15–85%','Cola\n85–100%'],
                  [des_punta, des_cuerpo, des_cola],
                  color=[AMBAR, AZUL, '#FB8500'], width=0.5, edgecolor='white')
    for b, v in zip(brs, [des_punta, des_cuerpo, des_cola]):
        a4.text(b.get_x()+b.get_width()/2, b.get_height()+0.2, f'+{v:.1f}',
                ha='center', fontsize=10, fontweight='bold', color=b.get_facecolor())
    a4.set_ylim(0, max(des_punta, des_cuerpo, des_cola)*1.3)
    style_ax(a4, 'G4 · Desbalance por zona')
    a4.grid(axis='x', visible=False); a4.set_ylabel('g/m²', fontsize=7.5, color=GRIS)

    # G5 — recubrimiento (si existe)
    a5 = fig_rep.add_subplot(gs_rep[2, 0])
    if tiene_rec:
        for zona, col_z, nombre in [('PUNTA', AMBAR,'Punta'),('CUERPO',AZUL,'Cuerpo'),('COLA','#FB8500','Cola')]:
            sup_c = f'CURVA PERFIL {zona} SUPERIOR'; inf_c = f'CURVA PERFIL {zona} INFERIOR'
            if sup_c in rec.columns:
                a5.plot(rec['x'], rec[sup_c], color=col_z, lw=1.1, ls='-',  label=f'{nombre} Sup')
                a5.plot(rec['x'], rec[inf_c], color=col_z, lw=1.1, ls='--', label=f'{nombre} Inf')
                a5.fill_between(rec['x'], rec[sup_c], rec[inf_c], alpha=0.07, color=col_z)
        style_ax(a5, 'G5 · Perfil recubrimiento Sup vs Inf')
        a5.legend(fontsize=6, ncol=3, loc='lower center', framealpha=0.85, bbox_to_anchor=(0.5,-0.32))
        a5.set_xlabel('Ancho (% · 0=Op, 100=Motor)', fontsize=7.5, color=GRIS)
    else:
        a5.text(0.5, 0.5, 'Perfil recubrimiento\nno cargado', ha='center', va='center',
                fontsize=11, color=GRIS, transform=a5.transAxes)
        style_ax(a5, 'G5 · Perfil recubrimiento (no disponible)')

    # G6 — PD200 (si existe)
    a6 = fig_rep.add_subplot(gs_rep[2, 1])
    if tiene_pd200:
        a6.plot(pd200['Pos_mm'], pd200['Galv_mm']*1000,  color=AZUL,  lw=1.3, label='Galvanizada')
        a6.plot(pd200['Pos_mm'], pd200['Decap_mm']*1000, color=AMBAR, lw=1.3, ls='--', label='Decapada')
        a6.fill_between(pd200['Pos_mm'], pd200['Galv_mm']*1000, pd200['Decap_mm']*1000,
                        alpha=0.15, color=ROJO, label='Capa zinc')
        style_ax(a6, 'G6 · PD200 Galv vs Decapada')
        a6.legend(fontsize=7.5, loc='lower center', framealpha=0.85)
        a6.set_xlabel('Posición transversal (mm)', fontsize=7.5, color=GRIS)
        a6.set_ylabel('Espesor (µm)', fontsize=7.5, color=GRIS)
    else:
        a6.text(0.5, 0.5, 'PD200\nno cargado', ha='center', va='center',
                fontsize=11, color=GRIS, transform=a6.transAxes)
        style_ax(a6, 'G6 · PD200 (no disponible)')

    buf = io.BytesIO()
    fig_rep.savefig(buf, format='png', dpi=160, bbox_inches='tight', facecolor=BG)
    buf.seek(0)
    plt.close(fig_rep)

    st.download_button(
        label="⬇️ Descargar reporte PNG",
        data=buf,
        file_name=f"reporte_lomo_{nombre_rollo}.png",
        mime="image/png"
    )
    st.success("✅ Reporte generado. Haz clic en el botón para descargarlo.")

st.markdown("---")
st.markdown(
    "<small style='color:#9CA3AF'>Análisis de Defecto Lomo · Galvanizado Ternium · "
    "Motor GLV = Operador MC4 · Operador GLV = Motor MC4</small>",
    unsafe_allow_html=True
)

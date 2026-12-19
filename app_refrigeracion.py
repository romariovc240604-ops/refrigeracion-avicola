import base64
from datetime import date, datetime
from io import BytesIO
import os
from pathlib import Path
import pandas as pd
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.shared import Inches
from storage_json import cargar_rondas_json, diagnosticar_ronda, guardar_ronda_json

st.set_page_config(
    page_title="Monitor de Confiabilidad — Refrigeración Avícola",
    page_icon="❄️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --- ESTILO VISUAL INDUSTRIAL + RESPONSIVE MÓVIL ---
st.markdown(
    """
    <style>
        .block-container { padding-top: 1.0rem; padding-bottom: 2.6rem; max-width: 1280px; }
        .hero-banner {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 58%, #0c4a6e 100%);
            border: 1px solid #334155;
            border-left: 6px solid #38bdf8;
            border-radius: 14px;
            padding: 16px 20px;
            margin-bottom: 14px;
        }
        .hero-title { font-size: 1.45rem; font-weight: 800; color: #f8fafc; margin: 0; line-height: 1.25; }
        .hero-sub { font-size: 0.88rem; color: #cbd5e1; margin-top: 4px; }
        .kpi-card {
            background: #111827;
            border: 1px solid #334155;
            border-top: 4px solid #38bdf8;
            border-radius: 12px;
            padding: 12px 14px;
            margin-bottom: 8px;
        }
        .kpi-ok { border-top-color: #10b981; }
        .kpi-warn { border-top-color: #f59e0b; }
        .kpi-crit { border-top-color: #ef4444; }
        .kpi-label { font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.06em; color: #94a3b8; font-weight: 700; }
        .kpi-val { font-size: 1.45rem; font-weight: 800; color: #f8fafc; margin: 2px 0; }
        .kpi-sub { font-size: 0.8rem; color: #cbd5e1; }
        .alert-card {
            background: #111827;
            border: 1px solid #334155;
            border-left: 5px solid #38bdf8;
            border-radius: 10px;
            padding: 11px 14px;
            margin-bottom: 10px;
            font-size: 0.9rem;
        }
        .alert-crit { border-left-color: #ef4444; background: rgba(239, 68, 68, 0.10); }
        .alert-warn { border-left-color: #f59e0b; background: rgba(245, 158, 11, 0.10); }
        .alert-ok { border-left-color: #10b981; background: rgba(16, 185, 129, 0.10); }
        .flow-box {
            background: #0f172a;
            border: 1px dashed #475569;
            border-radius: 12px;
            padding: 12px 14px;
            margin: 10px 0 14px 0;
            font-size: 0.86rem;
            color: #e2e8f0;
            line-height: 1.45;
        }
        div[data-testid="stTabs"] [data-baseweb="tab-list"] {
            flex-wrap: wrap;
            gap: 4px;
        }
        div[data-testid="stTabs"] button {
            font-weight: 700;
            border-radius: 8px 8px 0 0;
            padding: 8px 12px;
            font-size: 0.88rem;
        }
        .stButton > button, .stDownloadButton > button {
            min-height: 46px;
            font-weight: 700;
            border-radius: 10px;
            touch-action: manipulation;
        }
        input, textarea, select, [data-baseweb="select"] > div {
            font-size: 16px !important;
            min-height: 44px;
            touch-action: manipulation;
        }
        @media (max-width: 768px) {
            .block-container {
                padding-left: 0.75rem !important;
                padding-right: 0.75rem !important;
                padding-top: 0.65rem !important;
                padding-bottom: 4.5rem !important;
            }
            .hero-banner { padding: 12px 14px; border-radius: 12px; }
            .hero-title { font-size: 1.15rem; }
            .hero-sub { font-size: 0.78rem; }
            .kpi-val { font-size: 1.2rem; }
            .kpi-card { padding: 10px 12px; }
            div[data-testid="stTabs"] button {
                font-size: 0.78rem;
                padding: 6px 8px;
            }
            [data-testid="stHorizontalBlock"] {
                gap: 0.55rem !important;
            }
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- RUTAS BASE, LOGO Y PERSISTENCIA POR TURNO ---
BASE_DIR = Path(__file__).parent
logo_candidates = [BASE_DIR / "logo_rv.png", BASE_DIR / "logo_rv"]
LOGO_PATH = next((p for p in logo_candidates if p.exists() and p.is_file()), None)
HISTORIAL_CSV = BASE_DIR / "historial_turnos.csv"

HISTORIAL_COLS = [
    "Fecha_Guardado",
    "Turno",
    "Momento",
    "Responsable",
    "MOON_TECH_A",
    "Tubos_dP",
    "Placas_C",
    "SRMTEC_C",
    "NH3_bar",
    "Alarmas_Activas",
    "Arrastre",
    "Frigorista",
    "Senior",
    "Supervisor",
]


def cargar_historial() -> pd.DataFrame:
    if HISTORIAL_CSV.exists():
        try:
            df = pd.read_csv(HISTORIAL_CSV)
            for col in HISTORIAL_COLS:
                if col not in df.columns:
                    df[col] = ""
            return df[HISTORIAL_COLS]
        except Exception:
            pass
    return pd.DataFrame(columns=HISTORIAL_COLS)


def guardar_ronda_disco(fila: dict) -> pd.DataFrame:
    df = cargar_historial()
    df = pd.concat([df, pd.DataFrame([fila])], ignore_index=True)
    df.to_csv(HISTORIAL_CSV, index=False, encoding="utf-8-sig")
    return df


def obtener_codigos_turno() -> dict:
    defaults = {
        "Turno A (Mañana)": "1010",
        "Turno B (Tarde)": "2020",
        "Turno C (Noche)": "3030",
    }
    env_map = {
        "Turno A (Mañana)": os.getenv("PIN_TURNO_A"),
        "Turno B (Tarde)": os.getenv("PIN_TURNO_B"),
        "Turno C (Noche)": os.getenv("PIN_TURNO_C"),
    }
    codigos = {}
    for turno, def_pin in defaults.items():
        pin = env_map.get(turno)
        if not pin:
            try:
                pin = st.secrets["pins"].get(turno)
            except Exception:
                pin = None
        codigos[turno] = str(pin).strip() if pin else def_pin
    return codigos


def cols_movil(n_desktop: int = 4):
    """Divide en columnas compactas para que los inputs no se aplasten en celular."""
    return st.columns(2 if n_desktop >= 3 else n_desktop)


CODIGOS_TURNO = obtener_codigos_turno()

if "rondas" not in st.session_state:
    st.session_state.rondas = cargar_historial().to_dict("records")

st.session_state.setdefault("acceso_ok", False)
st.session_state.setdefault("turno_autorizado", "")
st.session_state.setdefault("ultimo_estado_nube", "")

# --- COMPONENTE BIDIRECCIONAL DE FIRMA ---
FIRMA_COMP_DIR = BASE_DIR / "firma_comp"
_firma_component = components.declare_component("firma_pad", path=str(FIRMA_COMP_DIR))


def _normalizar_firma_png(raw_bytes: bytes) -> bytes:
    """Asegura un PNG limpio con fondo blanco para previsualización y Word (.docx)."""
    img = Image.open(BytesIO(raw_bytes)).convert("RGBA")
    bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
    comp = Image.alpha_composite(bg, img).convert("RGB")
    out = BytesIO()
    comp.save(out, format="PNG")
    return out.getvalue()


def firma_canvas(key_id: str):
    state_key = f"firma_png_{key_id}"
    st.session_state.setdefault(state_key, None)

    data_url = _firma_component(key=f"pad_{key_id}", default="")
    if isinstance(data_url, str) and data_url.startswith("data:image/png;base64,"):
        try:
            decoded = base64.b64decode(data_url.split(",", 1)[1])
            st.session_state[state_key] = _normalizar_firma_png(decoded)
        except Exception:
            pass
    elif data_url == "" and f"pad_init_{key_id}" in st.session_state:
        st.session_state[state_key] = None
    st.session_state[f"pad_init_{key_id}"] = True

    uploaded = st.file_uploader(
        f"Respaldo PNG ({key_id})",
        type=["png"],
        key=f"up_{key_id}",
        label_visibility="collapsed",
    )
    if uploaded is not None:
        try:
            st.session_state[state_key] = _normalizar_firma_png(uploaded.getvalue())
        except Exception:
            st.session_state[state_key] = uploaded.getvalue()

    if st.session_state[state_key]:
        st.success("Firma guardada para el .docx")
        st.image(st.session_state[state_key], width=220)
        if st.button("Quitar firma", key=f"del_{key_id}", use_container_width=True):
            st.session_state[state_key] = None
            st.rerun()

    return st.session_state[state_key]


# --- SIDEBAR ---
with st.sidebar:
    if LOGO_PATH:
        st.image(str(LOGO_PATH), use_container_width=True)

    st.markdown("### 🔐 Código de Acceso por Turno")
    turno_acceso = st.selectbox("Turno a habilitar", list(CODIGOS_TURNO.keys()), key="turno_acceso")
    pin_ingresado = st.text_input("Código PIN", type="password", max_chars=8, key="pin_ingresado")

    b_ing, b_bloq = st.columns(2)
    if b_ing.button("Ingresar", use_container_width=True):
        if pin_ingresado.strip() == CODIGOS_TURNO[turno_acceso]:
            st.session_state.acceso_ok = True
            st.session_state.turno_autorizado = turno_acceso
            st.success(f"Habilitado: {turno_acceso}")
        else:
            st.session_state.acceso_ok = False
            st.session_state.turno_autorizado = ""
            st.error("PIN incorrecto")

    if b_bloq.button("Bloquear", use_container_width=True):
        st.session_state.acceso_ok = False
        st.session_state.turno_autorizado = ""

    if st.session_state.acceso_ok:
        st.caption(f"Sesión activa: **{st.session_state.turno_autorizado}**")
    else:
        st.caption("Modo lectura: ingresa PIN para registrar.")

    st.divider()
    st.markdown("### 📋 Control de Guardia")
    idx_turno = (
        list(CODIGOS_TURNO.keys()).index(st.session_state.turno_autorizado)
        if st.session_state.acceso_ok and st.session_state.turno_autorizado in CODIGOS_TURNO
        else 0
    )
    turno_guardia = st.selectbox("Turno", list(CODIGOS_TURNO.keys()), index=idx_turno)
    nom_turno = st.text_input("Área / Sala", value="Guardia Refrigeración — NH₃/Glicol")
    responsable_registro = st.text_input("Registrado por", value="Frigorista de Turno")
    momento_turno = st.selectbox("Momento del registro", ["Recepción", "Ronda", "Cierre de Turno"])
    hora_lectura = st.text_input("Fecha y hora", value=datetime.now().strftime("%Y-%m-%d %H:%M"))
    st.divider()
    st.caption("Separar siempre fallas activas confirmadas de alarmas de arrastre y discrepancias Cmd/FB.")

puede_registrar = bool(st.session_state.acceso_ok)

# --- BANNER ---
st.markdown(
    """
    <div class="hero-banner">
        <div class="hero-title">❄️ Monitor de Confiabilidad — Sala de Frío</div>
        <div class="hero-sub">NH₃-Glicol · MOON-TECH LA · Tubos · Placas · SRMTEC · Bitácora Móvil</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if not puede_registrar:
    with st.expander("🔐 Habilitar registro por PIN (acceso rápido en celular)", expanded=True):
        e1, e2 = st.columns([2, 1])
        turno_rapido = e1.selectbox("Turno", list(CODIGOS_TURNO.keys()), key="turno_rapido")
        pin_rapido = e2.text_input("PIN", type="password", max_chars=8, key="pin_rapido")
        if st.button("Desbloquear turno", use_container_width=True):
            if pin_rapido.strip() == CODIGOS_TURNO[turno_rapido]:
                st.session_state.acceso_ok = True
                st.session_state.turno_autorizado = turno_rapido
                st.rerun()
            else:
                st.error("PIN incorrecto")
else:
    st.success(f"Turno habilitado: **{st.session_state.turno_autorizado}**")

# --- PESTAÑAS ---
tab_resumen, tab_moontech, tab_tubos, tab_placas, tab_packing, tab_firmas, tab_glos = st.tabs([
    "📊 Resumen",
    "⚙️ MOON-TECH",
    "🧪 Tubos",
    "🧊 Placas",
    "📦 Glicol",
    "✍️ Firmas",
    "📚 Glosario",
])

with tab_moontech:
    st.subheader("MOON-TECH LA (SIMATIC HMI)")
    c1, c2 = cols_movil(4)
    mt_modo = c1.selectbox("Modo de control", ["Auto", "Manual", "Local"])
    mt_psuc_sp = c2.number_input("P_Suc_SP (bar)", value=3.20, step=0.05)

    c3, c4 = cols_movil(4)
    mt_psuc = c3.number_input("Front P_Suc (bar)", value=3.25, step=0.05)
    mt_pdis = c4.number_input("P_Discharge (bar)", value=10.73, step=0.10)

    c5, c6 = cols_movil(4)
    mt_poil = c5.number_input("P_Oil (bar)", value=14.25, step=0.10)
    mt_oil_dif = c6.number_input("Oil/Exh Dif (bar)", value=3.53, step=0.05)

    c7, c8 = cols_movil(4)
    mt_loc = c7.number_input("Location / Carga (%)", value=77.5, step=0.5)
    mt_toil = c8.number_input("T_Oil (°C)", value=39.2, step=0.5)

    st.markdown("**Corrientes trifásicas**")
    i1, i2 = cols_movil(2)
    mt_l1 = i1.number_input("Corriente L1 (A)", value=168.0, step=0.5)
    mt_l2 = i2.number_input("Corriente L2 (A)", value=167.5, step=0.5)

    i3, i4 = cols_movil(2)
    mt_l3 = i3.number_input("Corriente L3 (A)", value=167.6, step=0.5)
    mt_curr = round((mt_l1 + mt_l2 + mt_l3) / 3, 2)
    i4.metric("Promedio (A)", f"{mt_curr} A")

    calc_dif = round(mt_poil - mt_pdis, 2)
    mt_warn = abs(calc_dif - mt_oil_dif) > 0.25
    st.markdown(
        f'<div class="alert-card {"alert-warn" if mt_warn else "alert-ok"}">'
        f'<b>Diagnóstico MOON-TECH ({mt_modo}):</b> '
        f'{f"Dif. aceite ({mt_oil_dif} bar) difiere de P_Oil - P_Dis ({calc_dif} bar). " if mt_warn else f"Dif. aceite coherente ({mt_oil_dif} bar). "}'
        f"Succión {mt_psuc} bar (SP {mt_psuc_sp}) · Promedio {mt_curr} A."
        f"</div>",
        unsafe_allow_html=True,
    )

with tab_tubos:
    st.subheader("Intercambiador de Tubos (Inundado)")
    c1, c2 = cols_movil(2)
    tb_dp = c1.number_input("ΔP Agua (bar)", value=1.87, step=0.05)
    tb_pevap = c2.number_input("P_Evap (bar)", value=7.45, step=0.05)

    c3, c4 = cols_movil(2)
    tb_tin = c3.number_input("T_Entrada Agua (°C)", value=8.5, step=0.1)
    tb_tout = c4.number_input("T_Salida Agua (°C)", value=6.2, step=0.1)

    c5, c6 = cols_movil(2)
    tb_cmd = c5.number_input("Cmd Retorno (%)", value=79.9, step=0.5)
    tb_fb = c6.number_input("FB Retorno (%)", value=0.7, step=0.5)

    c7, c8 = cols_movil(2)
    tb_pump = c7.number_input("Bomba 1# (A)", value=0.0, step=0.1)
    tb_pump_state = c8.selectbox("Estado Bomba 1#", ["Detenida", "Marcha", "Arrastre/Falla"])

    tb_crit = abs(tb_cmd - tb_fb) > 15
    tb_warn = (tb_pump == 0 and tb_dp > 1.0) or tb_pump_state != "Marcha"
    st.markdown(
        f'<div class="alert-card {"alert-crit" if tb_crit else ("alert-warn" if tb_warn else "alert-ok")}">'
        f"<b>Diagnóstico Tubos:</b> ΔT {round(tb_tin - tb_tout, 2)} °C · ΔP {tb_dp} bar · "
        f"Cmd {tb_cmd}% vs FB {tb_fb}% · Bomba 1#: {tb_pump_state} ({tb_pump} A)."
        f"</div>",
        unsafe_allow_html=True,
    )

with tab_placas:
    st.subheader("Intercambiador de Placas (PHE)")
    c1, c2 = cols_movil(2)
    pl_tin = c1.number_input("T_Entrada PHE (°C)", value=4.8, step=0.1)
    pl_tout = c2.number_input("T_Salida PHE (°C)", value=1.2, step=0.1)

    c3, c4 = cols_movil(2)
    pl_sp = c3.number_input("SP Salida (°C)", value=1.5, step=0.1)
    pl_lvl = c4.number_input("Nivel Separador (%)", value=48.2, step=0.5)

    pl_pret = st.number_input("P_Retorno (bar)", value=3.25, step=0.05)
    pl_obs = st.text_input("Observación PHE", value="Antecedente: congelamiento previo por succión ~3 bar sin ajuste de SP.")
    pl_crit = pl_tout <= 1.2
    st.markdown(
        f'<div class="alert-card {"alert-crit" if pl_crit else "alert-ok"}">'
        f"<b>Diagnóstico Placas:</b> Salida {pl_tout} °C (SP {pl_sp} °C) · ΔT {round(pl_tin - pl_tout, 2)} °C · "
        f"Nivel {pl_lvl}% · {pl_obs}"
        f"</div>",
        unsafe_allow_html=True,
    )

with tab_packing:
    st.subheader("SRMTEC & Circuito de Glicol Friopacking")
    c1, c2 = cols_movil(2)
    pk_curr = c1.number_input("SRMTEC Current (A)", value=105.1, step=0.5)
    pk_out = c2.number_input("SRMTEC Out_Tem (°C)", value=-6.1, step=0.1)

    c3, c4 = cols_movil(2)
    pk_nh3 = c3.number_input("NH₃ Descarga (bar)", value=9.9, step=0.1)
    pk_alarm = c4.selectbox("Alarma Aceite Bomba 1 (Arrastre)", ["Sí (no confirmada en campo)", "No"])

    c5, c6 = cols_movil(2)
    gly_usr_bar = c5.number_input("Glicol Usr (bar)", value=2.5, step=0.1)
    gly_usr_hz = c6.number_input("Glicol Usr (Hz)", value=46.8, step=0.1)

    c7, c8 = cols_movil(2)
    gly_int_bar = c7.number_input("Glicol Int (bar)", value=0.7, step=0.1)
    gly_int_hz = c8.number_input("Glicol Int (Hz)", value=60.1, step=0.1)

    alarmas_activas = st.text_input("Alarmas activas confirmadas en campo", value="Ninguna confirmada en campo")
    gly_warn = (gly_usr_bar / max(gly_int_bar, 0.1)) > 2.2
    st.markdown(
        f'<div class="alert-card {"alert-warn" if gly_warn else "alert-ok"}">'
        f"<b>Diagnóstico Packing/Glicol:</b> {pk_curr} A · Out {pk_out} °C · "
        f"Glicol {gly_usr_bar} bar ({gly_usr_hz} Hz) vs {gly_int_bar} bar ({gly_int_hz} Hz) · "
        f"Activas: {alarmas_activas} · Arrastre: {pk_alarm}."
        f"</div>",
        unsafe_allow_html=True,
    )

with tab_firmas:
    st.subheader("✍️ Firmas Táctiles de Cierre de Turno")
    st.caption("Dibuja con el dedo en el lienzo; si el dedo se sale, usa el respaldo PNG.")

    with st.expander("1. Frigorista de Turno", expanded=True):
        f1a, f1b = st.columns(2)
        frigo_nom = f1a.text_input("Nombre", key="frigo_nom")
        frigo_hora = f1b.text_input("Hora", key="frigo_hora", value=datetime.now().strftime("%H:%M"))
        frigo_img = firma_canvas("frigorista")

    with st.expander("2. Frigorista Senior", expanded=False):
        f2a, f2b = st.columns(2)
        senior_nom = f2a.text_input("Nombre", key="senior_nom")
        senior_hora = f2b.text_input("Hora", key="senior_hora", value="")
        senior_img = firma_canvas("senior")

    with st.expander("3. Supervisor", expanded=False):
        f3a, f3b = st.columns(2)
        sup_nom = f3a.text_input("Nombre", key="sup_nom")
        sup_hora = f3b.text_input("Hora", key="sup_hora", value="")
        sup_img = firma_canvas("supervisor")

    conformidad_turno = st.checkbox(
        "Confirmo que las lecturas corresponden a la ronda física y que las alarmas de arrastre están separadas de fallas activas.",
        value=True,
    )

# --- CONSOLIDADO Y DIAGNÓSTICO AUTOMÁTICO ---
payload_diagnostico = {
    "mt_poil": mt_poil,
    "mt_pdis": mt_pdis,
    "mt_oil_dif": mt_oil_dif,
    "tb_cmd": tb_cmd,
    "tb_fb": tb_fb,
    "tb_pump": tb_pump,
    "tb_dp": tb_dp,
    "pl_tout": pl_tout,
    "pl_sp": pl_sp,
    "mt_psuc": mt_psuc,
    "gly_usr_bar": gly_usr_bar,
    "gly_int_bar": gly_int_bar,
}

try:
    hallazgos_ronda = diagnosticar_ronda(payload_diagnostico)
except Exception:
    hallazgos_ronda = []

resultados_aud = {
    "MOON-TECH LA": f"{mt_modo} | Prom {mt_curr} A (L1:{mt_l1}, L2:{mt_l2}, L3:{mt_l3}) | P_Suc {mt_psuc} (SP {mt_psuc_sp}) | Dif {mt_oil_dif} bar",
    "Tubos (Inundado)": f"ΔP {tb_dp} bar | P_Evap {tb_pevap} | ΔT {round(tb_tin - tb_tout, 2)} °C | Cmd {tb_cmd}% vs FB {tb_fb}% | Bomba {tb_pump_state} ({tb_pump} A)",
    "Placas (PHE)": f"Salida {pl_tout} °C (SP {pl_sp} °C) | Nivel {pl_lvl}% | {pl_obs}",
    "SRMTEC & Glicol": f"{pk_curr} A | Out {pk_out} °C | NH₃ {pk_nh3} bar | Glicol {gly_usr_bar} ({gly_usr_hz} Hz) vs {gly_int_bar} ({gly_int_hz} Hz)",
    "Alarmas": f"Activas: {alarmas_activas} | Arrastre Bomba 1: {pk_alarm}",
}

reporte_3_lineas = (
    f"Hecho ({turno_guardia} · {momento_turno} · {hora_lectura}): Monitoreo NH₃-glicol en modo {mt_modo} con antecedente de congelamiento en placas por succión ~3 bar.\n"
    f"Dato: Placas {pl_tout} °C (SP {pl_sp}); Tubos FB {tb_fb}% vs Cmd {tb_cmd}% (ΔP {tb_dp} bar); Glicol {gly_usr_bar} vs {gly_int_bar} bar; Activas: {alarmas_activas}; Arrastre: {pk_alarm}.\n"
    f"Acción: Validar margen anti-congelamiento, revisar actuador/mapeo de retorno y completar firmas de cierre de guardia."
)

firmas_data = [
    ("Frigorista de Turno", frigo_nom or "________________", frigo_hora or "--:--", frigo_img),
    ("Frigorista Senior", senior_nom or "________________", senior_hora or "--:--", senior_img),
    ("Supervisor", sup_nom or "________________", sup_hora or "--:--", sup_img),
]


def generar_informe_refrigeracion_docx(nombre_turno: str, datos: dict, reporte: str, firmas: list) -> bytes:
    doc = Document()
    if LOGO_PATH:
        try:
            doc.add_picture(str(LOGO_PATH), width=Inches(1.35))
        except Exception:
            pass
    doc.add_heading("Informe de Inspección y Confiabilidad — Sala de Frío", level=1)
    doc.add_paragraph(
        f"Turno: {turno_guardia}  |  Área: {nombre_turno}  |  Registrado por: {responsable_registro}  |  "
        f"Momento: {momento_turno}  |  Fecha/Hora: {hora_lectura}"
    )
    doc.add_paragraph(f"Conformidad operativa: {'Sí' if conformidad_turno else 'Pendiente'}")

    doc.add_heading("1. Registro Técnico por Equipo", level=2)
    table = doc.add_table(rows=1, cols=2)
    hdr = table.rows[0].cells
    hdr[0].text = "Equipo / Rubro"
    hdr[1].text = "Lectura / Estado"
    for eq, est in datos.items():
        row = table.add_row().cells
        row[0].text = eq
        row[1].text = est

    doc.add_heading("2. Reporte de 3 Líneas (Hecho / Dato / Acción)", level=2)
    doc.add_paragraph(reporte)

    doc.add_heading("3. Conformidad y Firmas de Cierre de Turno", level=2)
    ftable = doc.add_table(rows=1, cols=4)
    fhdr = ftable.rows[0].cells
    fhdr[0].text = "Cargo"
    fhdr[1].text = "Nombre"
    fhdr[2].text = "Firma"
    fhdr[3].text = "Hora"
    for cargo, nom, hr, img_bytes in firmas:
        row = ftable.add_row().cells
        row[0].text = cargo
        row[1].text = nom
        if img_bytes:
            row[2].paragraphs[0].add_run().add_picture(BytesIO(img_bytes), width=Inches(1.4))
        else:
            row[2].text = "________________"
        row[3].text = hr

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


with tab_resumen:
    k1, k2 = cols_movil(2)
    k1.markdown(
        f'<div class="kpi-card {"kpi-warn" if mt_warn else "kpi-ok"}"><div class="kpi-label">MOON-TECH LA</div>'
        f'<div class="kpi-val">{mt_curr} A</div><div class="kpi-sub">P_Suc {mt_psuc} bar · {mt_modo}</div></div>',
        unsafe_allow_html=True,
    )
    k2.markdown(
        f'<div class="kpi-card {"kpi-crit" if tb_crit else "kpi-warn"}"><div class="kpi-label">Tubos (Inundado)</div>'
        f'<div class="kpi-val">{tb_dp} bar</div><div class="kpi-sub">FB {tb_fb}% vs Cmd {tb_cmd}%</div></div>',
        unsafe_allow_html=True,
    )
    k3, k4 = cols_movil(2)
    k3.markdown(
        f'<div class="kpi-card {"kpi-crit" if pl_crit else "kpi-ok"}"><div class="kpi-label">Placas (PHE)</div>'
        f'<div class="kpi-val">{pl_tout} °C</div><div class="kpi-sub">SP {pl_sp} °C · Nivel {pl_lvl}%</div></div>',
        unsafe_allow_html=True,
    )
    k4.markdown(
        f'<div class="kpi-card {"kpi-warn" if gly_warn else "kpi-ok"}"><div class="kpi-label">SRMTEC / NH₃</div>'
        f'<div class="kpi-val">{pk_out} °C</div><div class="kpi-sub">NH₃ {pk_nh3} bar · {pk_curr} A</div></div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        f'<div class="flow-box"><b>Sinóptico:</b> '
        f"NH₃ {pk_nh3} bar → MOON-TECH ({mt_curr} A, {mt_psuc} bar) → Placas ({pl_tout} °C / SP {pl_sp}) "
        f"| Tubos ({tb_dp} bar) → SRMTEC ({pk_out} °C) &amp; Glicol ({gly_usr_bar} vs {gly_int_bar} bar)</div>",
        unsafe_allow_html=True,
    )

    if hallazgos_ronda:
        with st.expander(f"🩺 Diagnóstico automático ({len(hallazgos_ronda)} hallazgos)", expanded=True):
            st.dataframe(pd.DataFrame(hallazgos_ronda), use_container_width=True, hide_index=True)

    st.markdown("### 📝 Reporte de Guardia (Hecho → Dato → Acción)")
    st.code(reporte_3_lineas, language="text")

    if st.button("💾 Guardar ronda del turno", use_container_width=True, disabled=not puede_registrar):
        nueva_ronda = {
            "Fecha_Guardado": hora_lectura,
            "Turno": turno_guardia,
            "Momento": momento_turno,
            "Responsable": responsable_registro,
            "MOON_TECH_A": mt_curr,
            "Tubos_dP": tb_dp,
            "Placas_C": pl_tout,
            "SRMTEC_C": pk_out,
            "NH3_bar": pk_nh3,
            "Alarmas_Activas": alarmas_activas,
            "Arrastre": pk_alarm,
            "Frigorista": frigo_nom or "-",
            "Senior": senior_nom or "-",
            "Supervisor": sup_nom or "-",
        }
        st.session_state.rondas = guardar_ronda_disco(nueva_ronda).to_dict("records")

        payload_nube = {
            **nueva_ronda,
            **payload_diagnostico,
            "hallazgos": hallazgos_ronda,
        }
        ok_nube, msg_nube = guardar_ronda_json(payload_nube)
        st.session_state.ultimo_estado_nube = msg_nube
        if ok_nube:
            st.success(f"Guardado local + nube: {msg_nube}")
            st.toast(f"Ronda guardada en disco y nube")
        else:
            st.warning(f"Guardado local OK, nube pendiente: {msg_nube}")
            st.toast(f"Ronda guardada en {HISTORIAL_CSV.name}")

    if st.session_state.ultimo_estado_nube:
        st.caption(f"Último estado Supabase: {st.session_state.ultimo_estado_nube}")

    st.download_button(
        "📥 Descargar informe Word (.docx) con firmas",
        data=generar_informe_refrigeracion_docx(nom_turno, resultados_aud, reporte_3_lineas, firmas_data),
        file_name=f"Informe_Refrigeracion_{date.today()}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )

    with st.expander("✍️ Estado de Firmas del Turno", expanded=False):
        for cargo, nom, hr, img_bytes in firmas_data:
            st.markdown(f"**{cargo}** — {nom} ({hr})")
            if img_bytes:
                st.image(img_bytes, width=180)
            else:
                st.caption("Pendiente de firma")

    df_comp = pd.DataFrame({
        "Parámetro": ["P_Suc / P_Ret (bar)", "Descarga / NH₃ (bar)", "Salida / Aceite (°C)", "Carga / Nivel (%)"],
        "MOON-TECH": [mt_psuc, mt_pdis, mt_toil, mt_loc],
        "Placas (PHE)": [pl_pret, pk_nh3, pl_tout, pl_lvl],
        "SRMTEC": [gly_usr_bar, pk_nh3, pk_out, gly_int_bar * 20],
    }).set_index("Parámetro")
    with st.expander("📈 Comparativa Rápida", expanded=False):
        st.bar_chart(df_comp, use_container_width=True)

    with st.expander("☁️ Historial y tendencias en Supabase", expanded=False):
        df_nube = cargar_rondas_json()
        if df_nube.empty:
            st.info("Aún no hay rondas JSON en la nube o revisa la configuración en Secrets.")
        else:
            cols_tend = [c for c in ["mt_psuc", "pl_tout"] if c in df_nube.columns]
            if cols_tend:
                st.line_chart(df_nube[cols_tend], use_container_width=True)
            st.dataframe(df_nube.head(20), use_container_width=True, hide_index=True)

    df_hist = cargar_historial()
    if not df_hist.empty:
        st.markdown("### 🗂️ Bitácora por Turno")
        opciones_turno = ["Todos"] + sorted(df_hist["Turno"].dropna().astype(str).unique().tolist())
        idx_def = opciones_turno.index(turno_guardia) if turno_guardia in opciones_turno else 0
        filtro_turno = st.selectbox("Filtrar bitácora", opciones_turno, index=idx_def)
        df_vista = df_hist if filtro_turno == "Todos" else df_hist[df_hist["Turno"] == filtro_turno]
        st.dataframe(df_vista, use_container_width=True, hide_index=True)
        st.download_button(
            "📊 Descargar bitácora CSV",
            data=df_vista.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"Bitacora_Refrigeracion_{date.today()}.csv",
            mime="text/csv",
            use_container_width=True,
        )

with tab_glos:
    st.subheader("📚 Glosario Práctico Explicado en Fácil")
    busqueda = st.text_input("🔎 Buscar concepto (ej. NH3, PHE, ΔP, Cmd, FB, arrastre)")
    glosario = [
        {"Término": "NH₃ (Amoniaco)", "Explicación en fácil": "Refrigerante eficiente; exige control de presiones, fugas y LOTO."},
        {"Término": "P_Suc (Succión)", "Explicación en fácil": "Presión a la entrada del compresor; si cae (~3 bar) sin ajuste de SP sube el riesgo de hielo."},
        {"Término": "PHE (Placas)", "Explicación en fácil": "Intercambiador compacto muy sensible a bajo caudal o consignas estrechas."},
        {"Término": "ΔP (Diferencial)", "Explicación en fácil": "Diferencia entre entrada y salida; ayuda a detectar restricciones o lecturas cruzadas."},
        {"Término": "Cmd vs FB", "Explicación en fácil": "Comando pedido por el PLC vs retroalimentación real de la válvula."},
        {"Término": "Alarma de arrastre", "Explicación en fácil": "Aviso heredado desde el arranque que debe separarse de un disparo activo hasta confirmarlo en campo."},
    ]
    df_glos = pd.DataFrame(glosario)
    if busqueda.strip():
        mask = (
            df_glos["Término"].str.contains(busqueda, case=False, na=False)
            | df_glos["Explicación en fácil"].str.contains(busqueda, case=False, na=False)
        )
        df_glos = df_glos[mask]
    st.dataframe(df_glos, use_container_width=True, hide_index=True)

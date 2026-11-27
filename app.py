# -*- coding: utf-8 -*-
"""
Asignación de horas — Concurso Cerrado de Incremento de Horas
Dirección de Formación Continua · Comisión Dictaminadora Interna

El código no contiene ningún dato personal: los archivos se cargan en el
momento, se procesan en memoria y no se guardan en disco ni en el repositorio.

Archivos del proyecto:
    app.py         esta interfaz
    nucleo.py      lectura de archivos y reglas de cupo (se prueba sin la interfaz)
    docx_merge.py  motor de los dictámenes en Word (no cambió)
    recursos/dfc_logo.png, recursos/dfc_leds.png

La asignación está armada para que se opere sin saber de computación:
tres pasos numerados, la app dice a quién le toca según la prelación y solo
hay que confirmar o pasar al siguiente. No hay tablas en las que haya que
adivinar que se les da clic, ni listas de 41 nombres donde buscar a mano.
"""

import base64
import io
import json
import pathlib
from datetime import date

import pandas as pd
import streamlit as st

import docx_merge
import nucleo
from nucleo import TOPE_PROCESO, TOPE_TOTAL, entero, vacio

st.set_page_config(page_title="Asignación de horas · DFC", layout="wide")


def _ancho():
    """Streamlit cambió 'use_container_width' por width='stretch'. Se elige el
    parámetro según la versión instalada, para que corra en las dos."""
    try:
        import re as _re
        mayor, menor = (int(x) for x in _re.findall(r"\d+", st.__version__)[:2])
    except Exception:
        return {"use_container_width": True}
    return {"width": "stretch"} if (mayor, menor) >= (1, 49) else {"use_container_width": True}


ANCHO = _ancho()          # se pasa como **ANCHO a tablas y botones


def _secreto(nombre):
    """Las credenciales viven en los secrets de la app, NUNCA en el repo ni en
    este archivo. En Streamlit Cloud se capturan en Settings -> Secrets, en
    renglones con los nombres usuario_admin y clave_admin. En local irían en
    .streamlit/secrets.toml, que no se sube al repo.
    Sin secrets configurados st.secrets truena; por eso el try."""
    try:
        return str(st.secrets.get(nombre, "")).strip()
    except Exception:
        return ""


def _url_pide_admin():
    """El formulario de administrador solo aparece si la URL trae ?admin=1.

    Es lo que hace que el operador no sepa siquiera que existe una cuenta de
    administrador: él abre la liga normal y solo ve un botón de entrar. Saber
    el nombre del parámetro no abre nada: la contraseña sigue siendo la puerta.
    """
    try:
        return "admin" in dict(st.query_params)
    except Exception:
        try:
            return "admin" in st.experimental_get_query_params()
        except Exception:
            return False

# ---------------------------------------------------------------------------
# Textos del proceso
# ---------------------------------------------------------------------------

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

LEYENDA_RENUNCIA = ("El interesado renuncia a su plaza de otras áreas por exceder las "
                    "48 horas permitidas, a fin de incrementar horas como asesor.")

LEYENDA_DESIERTA = ("La presente convocatoria se declara DESIERTA al no haberse asignado "
                    "horas a ningún participante.")

# ---------------------------------------------------------------------------
# Identidad visual
# ---------------------------------------------------------------------------

RECURSOS = pathlib.Path(__file__).parent / "recursos"


@st.cache_data(show_spinner=False)
def _imagen(nombre):
    """Streamlit no sirve rutas locales dentro de <img>: el PNG se embebe en base64."""
    ruta = RECURSOS / nombre
    return base64.b64encode(ruta.read_bytes()).decode() if ruta.exists() else ""


def identidad():
    st.markdown("""
<style>
  .stApp {
      background:
        radial-gradient(1100px 380px at 10% -6%, #FFF1E4 0%, rgba(255,241,228,0) 58%),
        radial-gradient(900px 340px at 92% -4%, #E9F8FD 0%, rgba(233,248,253,0) 52%),
        #FBFAF8;
  }
  /* Espacio suficiente para que el título no quede debajo de la barra de Streamlit */
  .block-container { padding-top: 3.2rem; max-width: 1180px; }

  /* ---- logotipo en la barra lateral ---- */
  .marco-logo { position: relative; width: 100%; margin: 0 0 6px; }
  .capa { width: 100%; display: block; }
  /* La capa de LED se encima en la misma posición y parpadea; la opacidad baja
     pero nunca a cero, así los diodos se atenúan en vez de apagarse. */
  .capa-leds { position: absolute; top: 0; left: 0;
               animation: destello 2.6s ease-in-out infinite; }
  @keyframes destello {
      0%, 100% { opacity: 1;   filter: brightness(1.5) drop-shadow(0 0 6px #22C7F0); }
      45%, 55% { opacity: .3;  filter: brightness(.85); }
  }
  @media (prefers-reduced-motion: reduce) { .capa-leds { animation: none; } }
  .pie-marca { color: #6B7688; font-size: .76rem; text-align: center;
               letter-spacing: .4px; margin: 0 0 14px; }

  /* ---- encabezado ---- */
  .titulo { font-size: 1.7rem; font-weight: 700; color: #1B2432;
            letter-spacing: -.4px; margin: 0; }
  .bajada { color: #6B7688; font-size: .95rem; margin: 4px 0 0; }
  .proceso { display: inline-block; margin: 10px 0 4px; padding: 4px 12px;
             border-radius: 999px; font-size: .72rem; font-weight: 700;
             letter-spacing: .6px; text-transform: uppercase; color: #8A3B00;
             background: linear-gradient(90deg,#FFE2C7,#FFF0DF);
             border: 1px solid #FFD2AC; }

  /* ---- pestañas, indicadores, botones ---- */
  .stTabs [data-baseweb="tab-list"] { gap: 4px; border-bottom: 1px solid #E3E6EC; }
  .stTabs [data-baseweb="tab"] { height: 46px; padding: 0 20px; font-weight: 600;
                                 color: #6B7688; background: transparent;
                                 font-size: 1rem; }
  .stTabs [aria-selected="true"] { color: #F2720C; }
  .stTabs [data-baseweb="tab-highlight"] { background: #F2720C; height: 3px; }
  div[data-testid="stMetric"] { background:#fff; border:1px solid #E3E6EC;
      border-radius:12px; padding:14px 18px; box-shadow:0 1px 2px rgba(27,36,50,.05); }
  div[data-testid="stMetric"] [data-testid="stMetricValue"] { color:#F2720C; font-weight:700; }
  .stButton > button, .stDownloadButton > button { border-radius:9px; font-weight:600; }
  .stButton > button[kind="primary"] {
      background: linear-gradient(135deg,#F2720C,#FF9A3C); border:0; color:#fff;
      font-size: 1.02rem; padding: .6rem 1rem; }
  .stDownloadButton > button { width:100%; text-align:left; }
  section[data-testid="stSidebar"] { background:#fff; border-right:1px solid #E3E6EC; }
  section[data-testid="stSidebar"] h2 { font-size:.76rem; text-transform:uppercase;
      letter-spacing:.8px; color:#F2720C; margin-top:1.1rem; }
  .tarjeta { background:#fff; border:1px solid #E3E6EC; border-left:3px solid #F2720C;
             border-radius:10px; padding:12px 16px; margin-bottom:10px; }
  .tarjeta span { color:#6B7688; font-size:.88rem; }

  /* ---- pasos de la asignación ---- */
  .paso { display:flex; align-items:center; gap:10px; margin:18px 0 8px; }
  .paso-num { width:30px; height:30px; flex:0 0 30px; border-radius:50%;
              background:#F2720C; color:#fff; font-weight:700; font-size:.95rem;
              display:flex; align-items:center; justify-content:center; }
  .paso-txt { font-size:1.12rem; font-weight:700; color:#1B2432; }
  .paso-hecho .paso-num { background:#22C7F0; }

  /* ---- ficha del asesor al que le toca ---- */
  .ficha { background:#fff; border:1px solid #FFD2AC; border-left:6px solid #F2720C;
           border-radius:12px; padding:16px 20px; margin:6px 0 14px;
           box-shadow:0 2px 10px rgba(242,114,12,.10); }
  .ficha-cinta { font-size:.74rem; font-weight:700; letter-spacing:.7px;
                 text-transform:uppercase; color:#8A3B00; }
  .ficha-nombre { font-size:1.5rem; font-weight:700; color:#1B2432;
                  line-height:1.2; margin:2px 0 8px; }
  .ficha-datos { color:#3C4657; font-size:.95rem; line-height:1.65; }
  .ficha-datos b { color:#1B2432; }
  .ficha-cupo { display:inline-block; margin-top:10px; padding:6px 14px;
                border-radius:999px; background:#E9F8FD; border:1px solid #9FE4F7;
                color:#0A5C73; font-weight:700; font-size:.95rem; }
  .nota-cat { color:#8A3B00; background:#FFF6EC; border:1px solid #FFD2AC;
              border-radius:8px; padding:8px 12px; font-size:.88rem; margin:2px 0 10px; }

  /* ---- pantalla de entrada ---- */
  .portada-logo { width:160px; display:block; margin:8vh auto 18px; }
  .portada-titulo { font-size:1.45rem; font-weight:700; color:#1B2432;
                    text-align:center; margin:0; }
  .portada-sub { color:#6B7688; font-size:.9rem; text-align:center;
                 margin:6px 0 22px; }
</style>
""", unsafe_allow_html=True)


def logotipo():
    """Logotipo con sus LED parpadeando, arriba de la barra lateral."""
    base, leds = _imagen("dfc_logo.png"), _imagen("dfc_leds.png")
    if not base:
        # Falla a la vista, no en silencio: así se sabe qué archivo falta.
        st.sidebar.warning("No encuentro recursos/dfc_logo.png junto a app.py.")
        return
    capas = '<img src="data:image/png;base64,%s" class="capa">' % base
    if leds:
        capas += '<img src="data:image/png;base64,%s" class="capa capa-leds">' % leds
    st.sidebar.markdown(
        '<div class="marco-logo">%s</div>'
        '<p class="pie-marca">Comisión Dictaminadora Interna</p>' % capas,
        unsafe_allow_html=True)


def paso(numero, texto, hecho=False):
    st.markdown('<div class="paso %s"><div class="paso-num">%s</div>'
                '<div class="paso-txt">%s</div></div>'
                % ("paso-hecho" if hecho else "", numero, texto),
                unsafe_allow_html=True)


def corto(categoria):
    return (categoria or "").replace("HORAS DE ", "").strip() or "—"


# ---------------------------------------------------------------------------
# Carga de archivos (en caché: solo se vuelve a leer si cambia el archivo)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _vacancia(contenido, nombre, anio, formato_folio):
    return nucleo.cargar_vacancia(contenido, nombre, anio, formato_folio)


@st.cache_data(show_spinner=False)
def _prelacion(contenido, nombre):
    return nucleo.cargar_prelacion(contenido, nombre)


# ---------------------------------------------------------------------------
# Estado de la sesión
# ---------------------------------------------------------------------------

@st.cache_resource(show_spinner=False)
def _almacen():
    """El avance vive en el proceso del servidor, no en la sesión del navegador
    ni en disco. Así sobrevive a recargar la página, a cerrar la pestaña y a que
    se caiga la conexión, que es lo que borra el trabajo a media asignación.
    Lo que NO sobrevive es un reinicio del servidor: para eso está el respaldo
    en JSON de la pestaña Salidas."""
    return {}


def estado():
    clave = st.session_state.get("clave_sesion") or "comision"
    return _almacen().setdefault(clave, {
        "asignaciones": [],   # lista de asignaciones hechas
        "renuncias": set(),   # RFC de quien renuncia a horas de otras áreas
        "capturas": {},       # RFC -> {actuales, solicitadas, conserva}
        "saltados": {},       # id de clave -> [RFC que se pasaron por alto]
        "aviso": "",          # mensaje para mostrar una vez, después de recargar
    })


def asignado_rfc(rfc):
    return sum(a["hrs"] for a in estado()["asignaciones"] if a["rfc"] == rfc)


def asignado_clave(id_clave):
    return sum(a["hrs"] for a in estado()["asignaciones"] if a["id_clave"] == id_clave)


def avisar(texto):
    estado()["aviso"] = texto
    st.rerun()


# ---------------------------------------------------------------------------
# Barra lateral: archivos y parámetros
# ---------------------------------------------------------------------------

identidad()


def entrar(papel):
    st.session_state["sesion"] = papel
    st.rerun()


def portada():
    """Pantalla de entrada.

    Al operador le aparece un solo botón: entra sin capturar nada y sin ver
    rastro de que haya otra forma de entrar. El formulario de usuario y
    contraseña únicamente se dibuja cuando la URL trae ?admin=1.
    """
    marca = _imagen("dfc_logo.png")
    c1, c2, c3 = st.columns([1, 1.5, 1])
    with c2:
        if marca:
            st.markdown('<img src="data:image/png;base64,%s" class="portada-logo">'
                        % marca, unsafe_allow_html=True)
        st.markdown('<p class="portada-titulo">Asignación de horas</p>'
                    '<p class="portada-sub">Dirección de Formación Continua · '
                    'Comisión Dictaminadora Interna</p>', unsafe_allow_html=True)

        if not _url_pide_admin():
            if st.button("Iniciar sesión", type="primary", **ANCHO):
                entrar("operador")
            return

        usuario = st.text_input("Usuario", key="login_usuario")
        clave = st.text_input("Contraseña", type="password", key="login_clave")
        if st.button("Iniciar sesión", type="primary", **ANCHO):
            u, c = _secreto("usuario_admin"), _secreto("clave_admin")
            if not c:
                st.error("No hay cuenta de administrador configurada en los "
                         "secrets de la app.")
            elif usuario == u and clave == c:
                entrar("admin")
            else:
                st.error("Usuario o contraseña incorrectos.")


if st.session_state.get("sesion") not in ("operador", "admin"):
    portada()
    st.stop()

es_admin = st.session_state["sesion"] == "admin"

with st.sidebar:
    logotipo()
    st.header("Archivos")
    f_vac = st.file_uploader("Vacancia", type=["xlsx", "csv"])
    f_pre = st.file_uploader("Prelación", type=["xlsx", "csv"])

    st.header("Sesión")
    st.text_input("Nombre de la sesión de trabajo", "comision", key="clave_sesion",
                  help="El avance se guarda bajo este nombre. Si se recarga la "
                       "página o se cae la conexión, se recupera solo al volver "
                       "a entrar con el mismo nombre.")

    st.header("Parámetros")
    anio = st.text_input("Año del proceso", "2026")
    formato_folio = st.text_input("Formato del folio",
                                  "IN-{n}-Dirección de Formación Continua/{anio}")
    fecha_conv = st.text_input("Fecha de la convocatoria", "7 de octubre de 2026")

    # Lo de los dictámenes solo existe para el administrador. El operador no ve
    # este bloque ni ninguna señal de que haya otra cuenta.
    f_est = f_int = f_ind = None
    fecha_dict, prefijo, sufijo = date.today(), "D", "-DFC/%s" % anio

    if es_admin:
        st.header("Dictámenes")
        st.caption("Plantillas de Word")
        f_est = st.file_uploader("Dictamen estatal", type="docx")
        f_int = st.file_uploader("Dictamen interno", type="docx")
        f_ind = st.file_uploader("Dictamen individual", type="docx")
        fecha_dict = st.date_input("Fecha de los dictámenes", date.today())
        prefijo = st.text_input("Prefijo del dictamen individual", "D")
        sufijo = st.text_input("Sufijo del dictamen individual", "-DFC/2026")

    st.divider()
    if es_admin:
        st.caption("Sesión de administrador")
    if st.button("Cerrar sesión", **ANCHO):
        for k in ("sesion", "login_usuario", "login_clave"):
            st.session_state.pop(k, None)
        st.rerun()

if not (f_vac and f_pre):
    st.markdown('<p class="titulo">Asignación de horas</p>'
                '<p class="bajada">Vacancia, prelación y asignación del concurso cerrado.</p>',
                unsafe_allow_html=True)
    st.info("Para comenzar, carga a la izquierda el archivo de **vacancia** y el "
            "de **prelación**. Pueden ser Excel o CSV.")
    st.stop()

try:
    vac = _vacancia(f_vac.getvalue(), f_vac.name, anio, formato_folio)
    pre = _prelacion(f_pre.getvalue(), f_pre.name)
except ValueError as e:
    st.error(str(e))
    st.stop()

st.markdown('<p class="titulo">Asignación de horas</p>'
            '<p class="bajada">Vacancia, prelación y asignación del concurso cerrado.</p>'
            '<div class="proceso">Incremento de horas %s</div>' % anio,
            unsafe_allow_html=True)

t_asig, t_prel, t_datos, t_sal = st.tabs(
    ["ASIGNAR HORAS", "Prelación", "Datos", "Salidas"])


# ---------------------------------------------------------------------------
# Cálculos que usan las pestañas
# ---------------------------------------------------------------------------

def cupo(persona, extra=0):
    return nucleo.cupo_de(persona, estado()["capturas"], estado()["renuncias"],
                          asignado_rfc(persona["rfc"]) + extra)


def libres_de(id_clave, horas):
    return int(horas) - asignado_clave(id_clave)


def resumen_convocatorias():
    """Una línea por convocatoria con lo que sigue libre en cada una."""
    filas = []
    for conv in dict.fromkeys(vac["_conv"]):
        sub = vac[vac["_conv"] == conv]
        total = int(sub["_hrs"].sum())
        por_cat, libres = {}, 0
        for _, r in sub.iterrows():
            queda = libres_de(r["_id"], r["_hrs"])
            if queda > 0:
                por_cat[corto(r["_cat"])] = por_cat.get(corto(r["_cat"]), 0) + queda
                libres += queda
        base = sub.iloc[0]
        filas.append({
            "conv": conv, "libres": libres, "total": total, "claves": len(sub),
            "cats": " · ".join("%d hrs %s" % (h, c) for c, h in por_cat.items()),
            "sustituido": base["_sustituido"], "escuela": base["_escuela"],
            "motivo": base["_motivo"],
        })
    return filas


def cola_de(id_clave):
    """Los asesores en el orden de la prelación, con su cupo y si ya se saltaron
    en esta clave. El primero de la lista con cupo es al que le toca."""
    saltados = estado()["saltados"].get(id_clave, [])
    lista = []
    for _, r in pre.iterrows():
        c, nota = cupo(r)
        lista.append({"p": r, "cupo": c, "nota": nota,
                      "saltado": r["rfc"] in saltados})
    return lista


def alerta_perfil(persona, fila_clave):
    """Avisa cuando se van a asignar horas de una categoría a quien no cubre el
    perfil de formación académica del artículo 13. No bloquea: la prelación se
    respeta tal como viene del archivo y la decisión es de la Comisión."""
    cat = fila_clave["_cat"]
    como, texto = nucleo.cumple_formacion(persona, cat)
    if como == "cumple":
        st.caption("✓ Cubre el perfil del artículo 13 para %s. %s" % (corto(cat), texto))
    elif como == "no":
        st.error("🚫 **ALERTA — %s no cubre el perfil para horas de %s.**\n\n%s\n\n"
                 "Si de todas formas se le asignan, queda a criterio de la Comisión "
                 "y hay que justificarlo en el acta."
                 % (persona["nombre"], corto(cat), texto))
    else:
        st.warning("⚠ No se puede revisar el perfil de %s para horas de %s. %s"
                   % (persona["nombre"], corto(cat), texto))


def registrar(conv, fila_clave, persona, horas, extra_nota=""):
    actuales, solicitadas, _ = nucleo.datos_efectivos(
        persona, estado()["capturas"], estado()["renuncias"])
    estado()["asignaciones"].append({
        "prelacion": int(persona["prelacion"]),
        "nombre": persona["nombre"],
        "rfc": persona["rfc"],
        "convocatoria": conv,
        "id_clave": fila_clave["_id"],
        "clave": fila_clave["_clave"],
        "categoria": fila_clave["_cat"],
        "hrs": int(horas),
        "categoria_actual": persona["categoria"],
        "clave_actual": persona["plaza"],
        "puntaje": persona["puntaje"],
        "horas_actuales": None if vacio(actuales) else int(actuales),
        "ostenta": persona["ostenta"],
    })
    avisar("Listo: %d horas para %s en la clave %s.%s"
           % (int(horas), persona["nombre"], fila_clave["_clave"], extra_nota))


# ---------------------------------------------------------------------------
# PESTAÑA 1 · ASIGNAR HORAS
# ---------------------------------------------------------------------------

with t_asig:
    if estado()["aviso"]:
        st.success(estado()["aviso"])
        estado()["aviso"] = ""

    resumen = resumen_convocatorias()
    total_ofertado = int(vac["_hrs"].sum())
    total_asignado = sum(a["hrs"] for a in estado()["asignaciones"])
    agotadas = sum(1 for r in resumen if r["libres"] == 0)

    st.progress(total_asignado / total_ofertado if total_ofertado else 0.0,
                text="**%d de %d horas asignadas** · %d de %d convocatorias "
                     "terminadas" % (total_asignado, total_ofertado,
                                     agotadas, len(resumen)))

    # ---------------- Paso 1: la convocatoria ----------------
    paso(1, "¿Qué convocatoria vas a asignar?")

    c1, c2 = st.columns([3, 2])
    busca = c1.text_input("Buscar", "", placeholder="Buscar por folio, escuela o nombre…",
                          label_visibility="collapsed")
    ocultar = c2.checkbox("Ocultar las que ya terminé", True)

    def coincide(r):
        if not busca.strip():
            return True
        t = " ".join([r["conv"], r["sustituido"], r["escuela"], r["cats"]]).lower()
        return busca.strip().lower() in t

    visibles = [r for r in resumen
                if coincide(r) and not (ocultar and r["libres"] == 0)]

    if not visibles:
        if total_asignado and agotadas == len(resumen):
            st.success("Todas las convocatorias quedaron terminadas. "
                       "Pasa a la pestaña **Salidas** para descargar el cierre.")
        elif busca.strip():
            st.warning("Ninguna convocatoria coincide con «%s»." % busca)
        else:
            st.info("No hay convocatorias que mostrar con este filtro.")
        st.stop()

    etiquetas = {}
    for r in visibles:
        if r["libres"] == 0:
            marca, detalle = "✅", "terminada"
        elif r["libres"] == r["total"]:
            marca, detalle = "⬜", "%d hrs libres · %s" % (r["libres"], r["cats"])
        else:
            marca, detalle = "🟡", "%d de %d hrs libres · %s" % (
                r["libres"], r["total"], r["cats"])
        extra = (" · vacante de %s" % r["sustituido"]) if r["sustituido"] else ""
        etiquetas[r["conv"]] = "%s  %s  —  %s%s" % (marca, r["conv"], detalle, extra)

    folios = [r["conv"] for r in visibles]
    # Si la convocatoria elegida desapareció del filtro (porque se terminó),
    # se brinca sola a la siguiente pendiente en lugar de dar error.
    if st.session_state.get("sel_conv") not in folios:
        st.session_state["sel_conv"] = folios[0]

    with st.container(height=min(260, 56 + 36 * len(folios)), border=True):
        conv = st.radio("Convocatoria", folios, key="sel_conv",
                        format_func=lambda f: etiquetas[f],
                        label_visibility="collapsed")

    sub = vac[vac["_conv"] == conv]
    base = sub.iloc[0]
    st.markdown('<div class="tarjeta"><b>%s</b><br><span>%s</span></div>'
                % (conv, " · ".join([x for x in (base["_sustituido"], base["_motivo"],
                                                 base["_escuela"], base["_cct"]) if x])
                   or "Sin datos de la vacante en el archivo"),
                unsafe_allow_html=True)

    # ---------------- Paso 2: la clave ----------------
    claves = list(sub["_id"])
    etiq_clave = {}
    for _, r in sub.iterrows():
        libre = libres_de(r["_id"], r["_hrs"])
        etiq_clave[r["_id"]] = "%s  ·  %s  ·  %s" % (
            r["_clave"], corto(r["_cat"]),
            "ya está completa" if libre == 0
            else "%d de %d horas libres" % (libre, int(r["_hrs"])))

    if len(claves) == 1:
        id_clave = claves[0]
        paso(2, "Clave: %s" % etiq_clave[id_clave], hecho=True)
    else:
        paso(2, "¿En qué clave presupuestal?")
        k = "sel_clave_%s" % conv
        if st.session_state.get(k) not in claves:
            st.session_state[k] = next(
                (c for c in claves if libres_de(c, sub[sub["_id"] == c].iloc[0]["_hrs"]) > 0),
                claves[0])
        id_clave = st.radio("Clave", claves, key=k,
                            format_func=lambda i: etiq_clave[i],
                            label_visibility="collapsed", horizontal=False)

    fila_clave = sub[sub["_id"] == id_clave].iloc[0]
    libre_clave = libres_de(id_clave, fila_clave["_hrs"])

    # ---------------- Paso 3: a quién le toca ----------------
    paso(3, "¿A quién le toca?")
    st.caption("El orden es el del archivo de prelación. La alerta de perfil "
               "revisa el requisito 1 del artículo 13, Formación Académica; los "
               "años de experiencia docente y el desempeño previo en la categoría "
               "anterior no vienen en el archivo y los verifica la Comisión.")

    if libre_clave <= 0:
        st.success("Esta clave ya está completa. Elige otra clave arriba o la "
                   "siguiente convocatoria.")
    else:
        lista = cola_de(id_clave)
        turno = next((x for x in lista if x["cupo"] > 0 and not x["saltado"]), None)

        if turno is None:
            st.warning("Ya no queda nadie con cupo para esta clave: todos los que "
                       "podían tomar horas o ya las tomaron, o se pasaron por alto.")
            if estado()["saltados"].get(id_clave):
                if st.button("Regresar a la lista completa (deshacer los que pasé por alto)"):
                    estado()["saltados"].pop(id_clave, None)
                    avisar("Se restableció la lista completa para esta clave.")
        else:
            p = turno["p"]
            actuales, solicitadas, renuncia = nucleo.datos_efectivos(
                p, estado()["capturas"], estado()["renuncias"])
            ya = asignado_rfc(p["rfc"])
            tope = int(min(libre_clave, turno["cupo"]))

            renglones = [
                "<b>%s</b>%s" % (corto(p["categoria"]),
                                 "" if vacio(p["puntaje"]) else
                                 " · %s puntos" % p["puntaje"]),
                "Hoy tiene <b>%s</b> horas%s · solicitó <b>%s</b>" % (
                    "sin dato" if vacio(actuales) else entero(actuales),
                    (" (%s)" % p["ostenta"]) if p["ostenta"] else "",
                    "sin dato" if vacio(solicitadas) else entero(solicitadas)),
            ]
            if ya:
                renglones.append("Ya lleva <b>%d</b> horas asignadas en este concurso" % ya)
            if renuncia:
                renglones.append("Renunció a sus horas de otras áreas")

            st.markdown(
                '<div class="ficha">'
                '<div class="ficha-cinta">Le toca al lugar %d de la prelación</div>'
                '<div class="ficha-nombre">%s</div>'
                '<div class="ficha-datos">%s</div>'
                '<div class="ficha-cupo">Puede recibir hasta %d horas en esta clave</div>'
                '</div>' % (int(p["prelacion"]), p["nombre"],
                            "<br>".join(renglones), tope),
                unsafe_allow_html=True)

            if turno["nota"]:
                st.markdown('<div class="nota-cat">⚠ %s. Revísalo en la pestaña '
                            '<b>Datos</b> antes de asignar.</div>' % turno["nota"],
                            unsafe_allow_html=True)
            alerta_perfil(p, fila_clave)

            k_hrs = "hrs_%s_%s" % (id_clave, p["rfc"])
            if k_hrs in st.session_state and not (1 <= st.session_state[k_hrs] <= tope):
                st.session_state[k_hrs] = tope        # evita quedarse fuera de rango
            c1, c2, c3 = st.columns([1, 2, 2])
            horas = c1.number_input("Horas", 1, tope, tope, 1, key=k_hrs)
            if c2.button("✅  Asignar %d horas" % horas, type="primary",
                         **ANCHO):
                registrar(conv, fila_clave, p, horas)
            if c3.button("⏭  Pasar al siguiente de la lista", **ANCHO,
                         help="Úsalo cuando el asesor no acepta estas horas. "
                              "Queda registrado y se puede deshacer."):
                estado()["saltados"].setdefault(id_clave, []).append(p["rfc"])
                avisar("Se pasó por alto a %s en esta clave." % p["nombre"])

            saltados = estado()["saltados"].get(id_clave, [])
            if saltados:
                nombres = {r["p"]["rfc"]: r["p"]["nombre"] for r in lista}
                c1, c2 = st.columns([3, 1])
                c1.caption("Pasados por alto en esta clave: "
                           + ", ".join(nombres.get(x, x) for x in saltados))
                if c2.button("↩ Deshacer el último", **ANCHO):
                    estado()["saltados"][id_clave].pop()
                    avisar("Se regresó a la lista al último asesor que se pasó por alto.")

            with st.expander("Asignar a otro asesor, fuera del orden de la prelación"):
                st.caption("La lista está en orden de prelación. Úsala solo cuando "
                           "haya razón para no seguir el turno; la razón se anota "
                           "en el acta, no aquí.")
                elegibles = [x for x in lista if x["cupo"] > 0]
                if not elegibles:
                    st.caption("Nadie tiene cupo en este momento.")
                else:
                    i = st.selectbox(
                        "Asesor", range(len(elegibles)),
                        format_func=lambda j: "%d.  %s  —  puede tomar %d hrs%s" % (
                            int(elegibles[j]["p"]["prelacion"]),
                            elegibles[j]["p"]["nombre"],
                            min(libre_clave, elegibles[j]["cupo"]),
                            "  (pasado por alto)" if elegibles[j]["saltado"] else ""),
                        key="otro_%s" % id_clave)
                    otro = elegibles[i]
                    if otro["p"]["rfc"] != p["rfc"]:   # no repetir la alerta del turno
                        alerta_perfil(otro["p"], fila_clave)
                    tope_otro = int(min(libre_clave, otro["cupo"]))
                    c1, c2 = st.columns([1, 3])
                    h2 = c1.number_input("Horas ", 1, tope_otro, tope_otro, 1,
                                         key="hrs_otro_%s_%s" % (id_clave, otro["p"]["rfc"]))
                    if c2.button("Asignar %d horas a %s" % (h2, otro["p"]["nombre"]),
                                 **ANCHO):
                        registrar(conv, fila_clave, otro["p"], h2,
                                  " (fuera del orden de prelación)")

    # ---------------- Lo asignado ----------------
    st.divider()
    de_esta = [(i, a) for i, a in enumerate(estado()["asignaciones"])
               if a["convocatoria"] == conv]
    c1, c2 = st.columns([3, 1])
    c1.subheader("Asignado en esta convocatoria")
    if estado()["asignaciones"] and c2.button("↩ Deshacer la última asignación",
                                              **ANCHO):
        fuera = estado()["asignaciones"].pop()
        avisar("Se quitaron las %d horas de %s." % (fuera["hrs"], fuera["nombre"]))

    if not de_esta:
        st.caption("Todavía nada en esta convocatoria.")
    for i, a in de_esta:
        c1, c2 = st.columns([8, 1])
        c1.markdown('<div class="tarjeta"><b>%s</b> · %d horas<br>'
                    '<span>Lugar %d de la prelación · clave %s · %s</span></div>'
                    % (a["nombre"], a["hrs"], a["prelacion"], a["clave"],
                       corto(a["categoria"])), unsafe_allow_html=True)
        if c2.button("Quitar", key="q_%d" % i, **ANCHO):
            estado()["asignaciones"].pop(i)
            avisar("Se quitaron las %d horas de %s." % (a["hrs"], a["nombre"]))

    if estado()["asignaciones"]:
        with st.expander("Ver todo lo asignado en el proceso (%d registros)"
                         % len(estado()["asignaciones"])):
            st.dataframe(pd.DataFrame([{
                "Lugar": a["prelacion"], "Asesor": a["nombre"],
                "Convocatoria": a["convocatoria"], "Clave": a["clave"],
                "Categoría": corto(a["categoria"]), "Horas": a["hrs"],
            } for a in estado()["asignaciones"]]).sort_values("Lugar"),
                **ANCHO, hide_index=True)


# ---------------------------------------------------------------------------
# PESTAÑA 2 · Prelación
# ---------------------------------------------------------------------------

with t_prel:
    if bool(pre["orden_del_archivo"].iloc[0]):
        st.caption("Este es el orden que trae el archivo de prelación "
                   "(columna «Lugar»). La app no lo reordena.")
    else:
        st.warning("El archivo no trae la columna «Lugar», así que la lista se "
                   "ordenó por puntaje de mayor a menor. Verifícala antes de asignar.")

    filas = []
    for _, r in pre.iterrows():
        ya = asignado_rfc(r["rfc"])
        c, nota = cupo(r)
        actuales, solicitadas, renuncia = nucleo.datos_efectivos(
            r, estado()["capturas"], estado()["renuncias"])
        filas.append({
            "Lugar": int(r["prelacion"]),
            "Asesor": r["nombre"],
            "Categoría": corto(r["categoria"]),
            "Puntaje": r["puntaje"],
            "Horas hoy": None if vacio(actuales) else entero(actuales),
            "Solicitó": None if vacio(solicitadas) else entero(solicitadas),
            "Asignadas": ya,
            "Puede tomar": c,
            # Informativo: la categoría más alta cuyo perfil cubre (art. 13).
            "Perfil alcanza": nucleo.alcanza_hasta(r).replace("HORAS DE ", "") or "sin dato",
            "Renuncia": "sí" if renuncia else "",
            "Situación": nota,
        })
    st.dataframe(pd.DataFrame(filas), **ANCHO, hide_index=True,
                 height=420)

    st.subheader("Renuncia a horas de otras áreas")
    st.caption("Aquí aparece quien trae tantas horas que el tope de %d ya no le "
               "deja llegar a las %d del proceso. Al marcarlo, se captura con "
               "cuántas horas se queda y su cupo se recalcula; la renuncia "
               "queda registrada en el cierre." % (TOPE_TOTAL, TOPE_PROCESO))
    candidatos = [r for _, r in pre.iterrows()
                  if nucleo.tope_48_lo_limita(r, estado()["capturas"])]
    if not candidatos:
        st.caption("Nadie está en ese caso con los datos cargados.")
    for r in candidatos:
        c1, c2 = st.columns([3, 1])
        marcado = c1.checkbox(
            "Lugar %d · %s — hoy tiene %s horas%s"
            % (int(r["prelacion"]), r["nombre"], entero(r["horas_actuales"]),
               (" (%s)" % r["ostenta"]) if r["ostenta"] else ""),
            value=r["rfc"] in estado()["renuncias"], key="ren_" + r["rfc"])
        if marcado:
            estado()["renuncias"].add(r["rfc"])
            conserva = c2.number_input(
                "Se queda con", 0, TOPE_TOTAL,
                int(estado()["capturas"].get(r["rfc"], {}).get(
                    "conserva", entero(r["horas_actuales"]))),
                key="cons_" + r["rfc"], label_visibility="collapsed")
            estado()["capturas"].setdefault(r["rfc"], {})["conserva"] = float(conserva)
            # Se muestra el resultado en el momento: si no se mueve el cupo, que
            # se vea por qué. Casi siempre lo topa lo que la persona solicitó.
            nuevo_cupo, _ = cupo(r)
            _, solicitadas_r, _ = nucleo.datos_efectivos(
                r, estado()["capturas"], estado()["renuncias"])
            c1.caption("Quedándose con %d horas, su cupo es de **%d**. Topes: "
                       "%d del proceso · %s que solicitó · %d que le faltan para %d."
                       % (conserva, nuevo_cupo, TOPE_PROCESO,
                          "sin dato" if vacio(solicitadas_r) else str(entero(solicitadas_r)),
                          max(0, TOPE_TOTAL - conserva), TOPE_TOTAL))
        else:
            estado()["renuncias"].discard(r["rfc"])
            estado()["capturas"].get(r["rfc"], {}).pop("conserva", None)


# ---------------------------------------------------------------------------
# PESTAÑA 3 · Datos
# ---------------------------------------------------------------------------

with t_datos:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Convocatorias", len(dict.fromkeys(vac["_conv"])))
    c2.metric("Claves", len(vac))
    c3.metric("Horas ofertadas", int(vac["_hrs"].sum()))
    c4.metric("Asesores en prelación", len(pre))

    if not bool(pre["con_puntaje"].iloc[0]):
        st.warning("El archivo de prelación no trae columna de puntaje (Total). "
                   "El orden no se afecta, pero la columna de puntaje saldrá "
                   "vacía en el cierre.")

    corregidos = vac[vac["_folio_origen"] != vac["_conv"]]["_folio_origen"].nunique()
    if corregidos:
        st.warning("Se emparejó el año de %d folio(s) con %s (arrastre del "
                   "autorrelleno de Excel)." % (corregidos, anio))

    st.subheader("Datos que el archivo de prelación no trae")
    st.caption("Sin estos números el cupo se calcula con supuestos. Captúralos "
               "contra el expediente; no se guardan en ningún lado al cerrar.")

    pendientes = [r for _, r in pre.iterrows()
                  if vacio(r["horas_solicitadas"]) or r["horas_derivadas"]]
    if not pendientes:
        st.success("La prelación trae horas actuales y horas solicitadas de todos.")
    else:
        for r in pendientes:
            cap = estado()["capturas"].get(r["rfc"], {})
            listo = "actuales" in cap and "solicitadas" in cap
            c1, c2, c3 = st.columns([3, 1, 1])
            c1.write("%s**%s** · lugar %d · %s"
                     % ("✅ " if listo else "", r["nombre"], int(r["prelacion"]),
                        r["ostenta"] or "no ostenta categoría en el archivo"))
            c2.number_input("Horas que tiene hoy", 0, 60,
                            int(cap.get("actuales", entero(r["horas_actuales"]))),
                            key="cap_act_" + r["rfc"])
            c3.number_input("Horas que solicitó", 0, TOPE_PROCESO,
                            int(cap.get("solicitadas", TOPE_PROCESO)),
                            key="cap_sol_" + r["rfc"])
        if st.button("Guardar estos datos y usarlos en el cupo", type="primary"):
            for r in pendientes:
                estado()["capturas"].setdefault(r["rfc"], {}).update({
                    "actuales": float(st.session_state["cap_act_" + r["rfc"]]),
                    "solicitadas": float(st.session_state["cap_sol_" + r["rfc"]]),
                })
            st.rerun()

    with st.expander("Ver la tabla de formación académica del artículo 13"):
        st.caption("Años de titulado que se piden por grado para poder tener horas "
                   "de cada categoría. Son requisitos **alternativos**: basta "
                   "cumplir uno de los tres. «Poseer el grado» significa que no se "
                   "piden años de antigüedad del título. Esta tabla no reordena la "
                   "prelación; solo dispara la alerta al momento de asignar.")
        st.dataframe(pd.DataFrame([{
            "Categoría": cat,
            "Doctorado": ("poseer el grado" if nucleo.PERFIL[cat].get("doctorado") == 0
                          else "%d años" % nucleo.PERFIL[cat]["doctorado"]
                          if "doctorado" in nucleo.PERFIL[cat] else "—"),
            "Maestría": ("poseer el grado" if nucleo.PERFIL[cat].get("maestria") == 0
                         else "%d años" % nucleo.PERFIL[cat]["maestria"]
                         if "maestria" in nucleo.PERFIL[cat] else "—"),
            "Licenciatura": "%d años" % nucleo.PERFIL[cat]["licenciatura"],
        } for cat in reversed(nucleo.CATEGORIAS)]),
            **ANCHO, hide_index=True)

    with st.expander("Ver la vacancia tal como se leyó del archivo"):
        st.dataframe(vac[[c for c in vac.columns if not c.startswith("_")]],
                     **ANCHO, hide_index=True)


# ---------------------------------------------------------------------------
# PESTAÑA 4 · Salidas
# ---------------------------------------------------------------------------

def excel_de(dataframes):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for hoja, df in dataframes.items():
            df.to_excel(w, sheet_name=hoja, index=False)
    return buf.getvalue()


def bloques_por_convocatoria():
    """Un bloque por convocatoria para los dictámenes estatal e interno."""
    bloques = []
    for conv in dict.fromkeys(vac["_conv"]):
        sub = vac[vac["_conv"] == conv]
        base = sub.iloc[0]
        ganadores = [a for a in estado()["asignaciones"] if a["convocatoria"] == conv]
        motivo, sustituido = base["_motivo"], base["_sustituido"]
        valores = {
            "CONVOCATORIA": conv,
            "Fecha convocatoria": fecha_conv,
            "Motivo": ("la %s de %s" % (motivo, sustituido)) if motivo
                      else ("el %s" % sustituido),
            "RFC sustituido": base["_rfc_sust"],
            "Plaza": "%d %s" % (int(sub["_hrs"].sum()), base["_cat"]),
            "Clave": ", ".join(sub["_clave"]),
            "Escuela": base["_escuela"],
            "CCT": base["_cct"],
            "Leyenda": "" if ganadores else LEYENDA_DESIERTA,
        }
        filas = [{
            "N": str(i), "Nombre": g["nombre"], "RFC": g["rfc"],
            "Categoría actual": corto(g["categoria_actual"]),
            "Clave actual": g["clave_actual"],
            # Antes aquí se repetían las horas asignadas; van las que ya tenía.
            "Hrs actuales": "" if g["horas_actuales"] is None else str(g["horas_actuales"]),
            "Categoría asignada": corto(g["categoria"]),
            "Clave asignada": g["clave"], "Hrs asignadas": str(g["hrs"]),
            "Puntaje": "" if vacio(g["puntaje"]) else g["puntaje"],
        } for i, g in enumerate(ganadores, 1)]
        bloques.append((valores, {"N": filas}))
    return bloques


def asesores_con_horas():
    """(n, rfc, asignaciones) de quienes ganaron horas, en el orden con que se
    numeran los dictámenes individuales: por lugar de prelación. Lo usan el
    Word y el Excel de cierre, para que el folio D01, D02… sea el mismo."""
    por_rfc = {}
    for a in estado()["asignaciones"]:
        por_rfc.setdefault(a["rfc"], []).append(a)
    orden = sorted(por_rfc, key=lambda r: min(a["prelacion"] for a in por_rfc[r]))
    return [(n, rfc, por_rfc[rfc]) for n, rfc in enumerate(orden, 1)]


def horas_por_categoria(asigs):
    suma = {}
    for a in asigs:
        suma[a["categoria"]] = suma.get(a["categoria"], 0) + a["hrs"]
    return suma


def bloques_por_asesor():
    """Un bloque por asesor que ganó horas, numerado D01, D02… en prelación."""
    bloques = []
    for n, rfc, asigs in asesores_con_horas():
        primera = asigs[0]
        # Una línea por categoría asignada, sumando las horas de esa categoría.
        suma = horas_por_categoria(asigs)
        actuales = ("" if primera["horas_actuales"] is None
                    else str(primera["horas_actuales"]))
        filas = [{"Categoría actual": corto(primera["categoria_actual"]),
                  "Horas actuales": actuales,
                  "Categoría asignada": corto(cat), "Horas asignadas": str(hrs)}
                 for cat, hrs in suma.items()]
        valores = {
            "Dictamen": "%s%02d%s" % (prefijo, n, sufijo),
            "Asesor": primera["nombre"],
            "Convocatorias": nucleo.enlistar(sorted({a["convocatoria"] for a in asigs})),
            "Puntaje": "" if vacio(primera["puntaje"]) else "%.2f" % primera["puntaje"],
            "Día": str(fecha_dict.day),
            "Mes": MESES[fecha_dict.month - 1],
            "Año": str(fecha_dict.year),
            "Fecha convocatoria": fecha_conv,
            "Nota": LEYENDA_RENUNCIA if rfc in estado()["renuncias"] else "",
        }
        bloques.append((valores, {"Categoría actual": filas}))
    return bloques


ESTADO_PERFIL = {"cumple": "Sí", "no": "NO CUBRE EL PERFIL",
                 "falta": "sin años de titulación en el archivo",
                 "?": "categoría fuera de la tabla del art. 13"}


def cadena_de_asignacion():
    """Las tres hojas del Excel de cierre.

    1) Cadena: un renglón por asignación, en el orden en que se hicieron. Es lo
       que deja ver cómo se repartió cada clave: si una plaza de 10 horas se fue
       en dos asignaciones de 5, salen dos renglones de esa misma clave con el
       acumulado y lo que quedó libre después de cada uno. Y si un asesor tomó
       horas de dos claves distintas, salen sus dos renglones.
    2) Por convocatoria: lo que cierra el dictamen estatal y el interno.
    3) Por asesor: lo que cierra el dictamen individual, con su mismo folio.
    """
    por_clave = {r["_id"]: r for _, r in vac.iterrows()}
    ficha = {r["rfc"]: r for _, r in pre.iterrows()}

    cadena, acumulado = [], {}
    for i, a in enumerate(estado()["asignaciones"], 1):
        v = por_clave.get(a["id_clave"])
        total_clave = int(v["_hrs"]) if v is not None else 0
        acumulado[a["id_clave"]] = acumulado.get(a["id_clave"], 0) + a["hrs"]
        p = ficha.get(a["rfc"])
        perfil = ("" if (p is None or v is None)
                  else ESTADO_PERFIL[nucleo.cumple_formacion(p, v["_cat"])[0]])
        cadena.append({
            "#": i,
            "Convocatoria": a["convocatoria"],
            "Vacante de": v["_sustituido"] if v is not None else "",
            "Motivo de la baja": v["_motivo"] if v is not None else "",
            "Escuela": v["_escuela"] if v is not None else "",
            "CCT": v["_cct"] if v is not None else "",
            "Clave": a["clave"],
            "Categoría de la clave": corto(a["categoria"]),
            "Horas de la clave": total_clave,
            "Lugar": a["prelacion"],
            "Asesor": a["nombre"],
            "RFC": a["rfc"],
            "Categoría que ostenta": corto(a["categoria_actual"]),
            "Clave que ostenta": a["clave_actual"],
            "Horas que tenía": a["horas_actuales"],
            "Horas asignadas": a["hrs"],
            "Acumulado en la clave": acumulado[a["id_clave"]],
            "Libres en la clave": total_clave - acumulado[a["id_clave"]],
            "Cubre el perfil (art. 13)": perfil,
        })

    convocatorias = []
    for conv in dict.fromkeys(vac["_conv"]):
        sub = vac[vac["_conv"] == conv]
        base = sub.iloc[0]
        gan = [a for a in estado()["asignaciones"] if a["convocatoria"] == conv]
        total = int(sub["_hrs"].sum())
        asignadas = sum(a["hrs"] for a in gan)
        convocatorias.append({
            "Convocatoria": conv,
            "Vacante de": base["_sustituido"],
            "Motivo de la baja": base["_motivo"],
            "RFC del sustituido": base["_rfc_sust"],
            "Escuela": base["_escuela"], "CCT": base["_cct"],
            "Claves": ", ".join(sub["_clave"]),
            "Categorías": " · ".join(dict.fromkeys(corto(c) for c in sub["_cat"])),
            "Horas ofertadas": total,
            "Horas asignadas": asignadas,
            "Horas que quedaron libres": total - asignadas,
            "Asesores que ganaron": len({a["rfc"] for a in gan}),
            "Resultado": ("DESIERTA" if not gan
                          else "Completa" if asignadas == total else "Parcial"),
        })

    asesores = []
    for n, rfc, asigs in asesores_con_horas():
        primera = asigs[0]
        ganadas = sum(a["hrs"] for a in asigs)
        tenia = primera["horas_actuales"]
        asesores.append({
            "Dictamen": "%s%02d%s" % (prefijo, n, sufijo),
            "Lugar": primera["prelacion"],
            "Asesor": primera["nombre"],
            "RFC": rfc,
            "Categoría que ostenta": corto(primera["categoria_actual"]),
            "Clave que ostenta": primera["clave_actual"],
            "Horas que tenía": tenia,
            "Horas ganadas": ganadas,
            "Horas al cierre": None if tenia is None else tenia + ganadas,
            "Detalle por categoría": " · ".join(
                "%d hrs de %s" % (h, corto(c))
                for c, h in horas_por_categoria(asigs).items()),
            "Claves": ", ".join(dict.fromkeys(a["clave"] for a in asigs)),
            "Convocatorias": nucleo.enlistar(sorted({a["convocatoria"] for a in asigs})),
            "Puntaje": "" if vacio(primera["puntaje"]) else primera["puntaje"],
            "Renuncia a otras áreas": "Sí" if rfc in estado()["renuncias"] else "",
        })

    return {"Cadena de asignación": pd.DataFrame(cadena),
            "Por convocatoria": pd.DataFrame(convocatorias),
            "Por asesor": pd.DataFrame(asesores)}


with t_sal:
    libres = []
    for _, r in vac.iterrows():
        queda = libres_de(r["_id"], r["_hrs"])
        if queda > 0:
            fila = {c: r[c] for c in vac.columns if not c.startswith("_")}
            # En la columna de horas van las que siguen libres, no las del archivo.
            fila[r["_hrs_col"]] = queda
            libres.append(fila)

    asignadas = sum(a["hrs"] for a in estado()["asignaciones"])
    c1, c2, c3 = st.columns(3)
    c1.metric("Horas asignadas", asignadas)
    c2.metric("Horas libres", int(vac["_hrs"].sum()) - asignadas)
    c3.metric("Asesores con horas", len({a["rfc"] for a in estado()["asignaciones"]}))

    st.download_button(
        "Excel · vacancia que quedó libre",
        excel_de({"vacancia libre": pd.DataFrame(libres)}),
        "vacancia_libre_%s.xlsx" % anio,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.download_button(
        "Excel · cadena de asignación y cierre",
        excel_de(cadena_de_asignacion()),
        "cadena_asignacion_%s.xlsx" % anio,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Tres hojas: el renglón por renglón de cómo se repartió cada "
             "clave, el resumen por convocatoria y el resumen por asesor.")

    st.divider()
    st.subheader("Respaldo del avance")
    st.caption("El avance se conserva solo mientras el servidor siga encendido. "
               "Descarga este archivo de vez en cuando: devuelve la asignación "
               "tal como iba, aunque la app se haya reiniciado.")
    c1, c2 = st.columns(2)
    c1.download_button(
        "Descargar avance (JSON)",
        json.dumps({"asignaciones": estado()["asignaciones"],
                    "renuncias": sorted(estado()["renuncias"]),
                    "capturas": estado()["capturas"],
                    "saltados": estado()["saltados"]},
                   ensure_ascii=False, indent=1).encode("utf-8"),
        "avance_%s.json" % anio, "application/json")
    respaldo = c2.file_uploader("Restaurar avance", type="json",
                                label_visibility="collapsed")
    if respaldo is not None and c2.button("Restaurar este archivo"):
        datos = json.loads(respaldo.getvalue().decode("utf-8"))
        estado()["asignaciones"] = datos.get("asignaciones", [])
        estado()["renuncias"] = set(datos.get("renuncias", []))
        estado()["saltados"] = datos.get("saltados", {})
        estado()["capturas"] = datos.get("capturas", {})
        # Respaldos de la versión anterior guardaban 'base_manual'.
        for rfc, v in (datos.get("base_manual") or {}).items():
            estado()["capturas"].setdefault(rfc, {})["actuales"] = float(v)
        st.rerun()

    if es_admin:
        st.divider()
        st.subheader("Dictámenes")
        MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        for etiqueta, archivo, generador, nombre in (
                ("Word · dictamen estatal", f_est, bloques_por_convocatoria,
                 "dictamen_estatal"),
                ("Word · dictamen interno", f_int, bloques_por_convocatoria,
                 "dictamen_interno"),
                ("Word · dictámenes individuales", f_ind, bloques_por_asesor,
                 "dictamenes_individuales")):
            if archivo is None:
                st.caption("%s — falta cargar su plantilla en la barra lateral."
                           % etiqueta)
                continue
            bloques = generador()
            if not bloques:
                st.caption("%s — todavía no hay nada que dictaminar." % etiqueta)
                continue
            datos, faltantes = docx_merge.generar(archivo.getvalue(), bloques)
            st.download_button(etiqueta, datos, "%s_%s.docx" % (nombre, anio), MIME)
            if faltantes:
                st.caption("Marcadores sin dato: " + ", ".join(sorted(faltantes)))

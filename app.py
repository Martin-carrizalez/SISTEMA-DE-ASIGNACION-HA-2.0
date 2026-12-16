# -*- coding: utf-8 -*-
"""
Asignación de horas — Concurso Cerrado de Incremento de Horas
Dirección de Formación Continua · Comisión Dictaminadora Interna

El código no contiene ningún dato personal: los archivos se cargan en el
momento, se procesan en memoria y no se guardan en disco ni en el repositorio.

Archivos del proyecto:
    app.py         esta interfaz
    nucleo.py      lectura de archivos y reglas de cupo (se prueba sin la interfaz)
    docx_merge.py  motor de los dictámenes en Word (acepta {{CAMPO}} y <<Campo>>)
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
import re
from datetime import date

import pandas as pd
import streamlit as st

import docx_merge
import nucleo
import sheets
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
# Respaldo y bitácora en Google Sheets (opcional)
# ---------------------------------------------------------------------------
# Si no hay secrets configurados, la app trabaja exactamente igual que antes:
# en memoria, con el respaldo JSON manual. Nada de esto detiene la mesa.

def _config_google():
    """Lo que hay en Settings -> Secrets. None si no está configurado, y
    entonces la app trabaja como siempre: con archivos y respaldo JSON.

        sheet_id           la hoja donde se escriben avance, bitácora y cadena
        sheet_id_datos     opcional: si la vacancia y la prelación viven en
                           otra hoja; si no se pone, se leen de la misma
        pestana_vacancia   opcional, por defecto «vacancia»
        pestana_prelacion  opcional, por defecto «prelacion» (con o sin acento)
    """
    try:
        cred = st.secrets.get("gcp_service_account")
        principal = str(st.secrets.get("sheet_id", "")).strip()
        datos = str(st.secrets.get("sheet_id_datos", "")).strip() or principal
        p_vac = str(st.secrets.get("pestana_vacancia", "")).strip() or "vacancia"
        p_pre = str(st.secrets.get("pestana_prelacion", "")).strip() or "prelacion"
    except Exception:
        return None
    if not cred or not principal:
        return None
    return {"cred": cred, "principal": principal, "datos": datos,
            "p_vac": p_vac, "p_pre": p_pre}


@st.cache_resource(show_spinner=False)
def _libro(sheet_id):
    """Abre una hoja de cálculo una sola vez por proceso.

    Si falla LANZA la excepción en vez de devolver el error: Streamlit no
    guarda en caché lo que lanza, así que al siguiente clic se reintenta. Si
    se devolviera el error, quedaría guardado y el respaldo se apagaría hasta
    el próximo reinicio del servidor por un tropiezo de red de un segundo."""
    return sheets.abrir(_config_google()["cred"], sheet_id)


def _enlace():
    """(enlace, problema) de la hoja donde se escribe."""
    cfg = _config_google()
    if cfg is None:
        return None, ""
    try:
        return _libro(cfg["principal"]), ""
    except Exception as e:
        return None, str(e)[:200]


def enlace():
    return _enlace()[0]


# --- Vacancia y prelación leídas del Sheet ----------------------------------

@st.cache_data(ttl=300, show_spinner="Leyendo vacancia y prelación de Google…")
def _leer_de_google(sheet_id, p_vac, p_pre):
    """Lee las dos pestañas y las devuelve como .xlsx en memoria, para que las
    interprete exactamente el mismo código que lee los archivos subidos: no
    hay dos maneras de entender las columnas. Se vuelve a leer cada 5 minutos
    o al oprimir «Volver a leer de Google»."""
    libro = _libro(sheet_id)
    vac = _a_xlsx(libro.leer_pestana(p_vac), p_vac)
    pre = _a_xlsx(libro.leer_pestana(p_pre), p_pre)
    return vac, pre


def _a_xlsx(filas, nombre):
    utiles = [f for f in filas if any(str(c).strip() for c in f)]
    if len(utiles) < 2:
        raise ValueError("la pestaña «%s» está vacía o solo trae encabezados" % nombre)
    enc = [str(c).strip() for c in utiles[0]]
    cuerpo = [list(f) + [""] * (len(enc) - len(f)) for f in utiles[1:]]
    buf = io.BytesIO()
    pd.DataFrame([f[:len(enc)] for f in cuerpo], columns=enc).to_excel(buf, index=False)
    return buf.getvalue()


@st.cache_resource(show_spinner=False)
def _ultima_lectura():
    """La última lectura buena, por si Google no responde a media mesa: así la
    pantalla del operador no se vacía de repente pidiéndole archivos."""
    return {}


def datos_de_google():
    """((bytes_vacancia, bytes_prelacion), aviso).
    (None, "") si no hay Sheets configurado; (None, motivo) si falló y no hay
    copia previa; (datos, aviso) si se usó la última copia buena."""
    cfg = _config_google()
    if cfg is None:
        return None, ""
    llave = (cfg["datos"], cfg["p_vac"], cfg["p_pre"])
    try:
        par = _leer_de_google(*llave)
        _ultima_lectura()[llave] = (par, sheets.ahora()[:16])
        return par, ""
    except Exception as e:
        guardada = _ultima_lectura().get(llave)
        if guardada:
            return guardada[0], ("Google no respondió; se usa la copia leída el %s."
                                 % guardada[1])
        return None, str(e)[:200]


# Cada ejecución del archivo es un movimiento: aquí se juntan los tropiezos
# de ese movimiento, para no borrar el aviso de la bitácora cuando el avance
# sí se guardó. Si algo no quedó registrado, el operador tiene que saberlo.
_TROPIEZOS = []


def _marcar_respaldo(error=""):
    """El aviso vive en la sesión y no en una variable del módulo: Streamlit
    vuelve a ejecutar este archivo completo en cada interacción, así que una
    variable de módulo se borraría antes de que a nadie le diera tiempo de
    leerla."""
    st.session_state["fallo_respaldo"] = error


def fallo_respaldo():
    return st.session_state.get("fallo_respaldo", "")


def respaldar():
    """Guarda el avance y la cadena de asignación en la hoja. Si falla, se
    anota el motivo y la mesa sigue: el trabajo nunca se detiene por Google."""
    e = enlace()
    if e is None:
        return
    est = estado()
    try:
        e.guardar_avance(st.session_state.get("clave_sesion") or "comision", {
            "asignaciones": est["asignaciones"],
            "renuncias": sorted(est["renuncias"]),
            "capturas": est["capturas"],
            "saltados": est["saltados"],
            "atendidos": sorted(est["atendidos"]),
            "rfc_actual": est.get("rfc_actual", ""),
        })
        e.volcar_asignaciones(filas_de_cadena())
    except Exception as err:
        _TROPIEZOS.append(str(err)[:200])
    # Se decide hasta el final del movimiento, ya con la bitácora incluida.
    _marcar_respaldo(_TROPIEZOS[0] if _TROPIEZOS else "")


def anotar(accion, **campos):
    """Un renglón en la bitácora, con fecha y hora. Solo crece."""
    e = enlace()
    if e is None:
        return
    try:
        e.anotar(st.session_state.get("clave_sesion") or "comision",
                 "administrador" if st.session_state.get("sesion") == "admin"
                 else "operador", accion, campos)
    except Exception as err:
        _TROPIEZOS.append(str(err)[:200])
        _marcar_respaldo(_TROPIEZOS[0])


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
    alm = _almacen()
    if clave not in alm:
        alm[clave] = _mesa_nueva()
        _recuperar_de_la_hoja(clave, alm[clave])
    return alm[clave]


def _mesa_nueva():
    return {
        "asignaciones": [],   # lista de asignaciones hechas
        "renuncias": set(),   # RFC de quien renuncia a horas de otras áreas
        "capturas": {},       # RFC -> {actuales, solicitadas, conserva}
        "saltados": {},       # id de clave -> [RFC que se pasaron por alto]
        "atendidos": set(),   # RFC cuyo turno ya se cerró (modo por asesor)
        "rfc_actual": "",     # a quién se está atendiendo (modo por asesor)
        "aviso": "",          # mensaje para mostrar una vez, después de recargar
    }


def _recuperar_de_la_hoja(clave, mesa):
    """Si el servidor se reinició, el trabajo sigue en la hoja: se trae tal
    como iba. Se hace una sola vez, al crear la mesa en memoria."""
    e = enlace()
    if e is None:
        return
    try:
        d = e.leer_avance(clave)
    except Exception as err:
        _TROPIEZOS.append(str(err)[:200])
        _marcar_respaldo(_TROPIEZOS[0])
        return
    if not d:
        return
    mesa["asignaciones"] = d.get("asignaciones", [])
    mesa["renuncias"] = set(d.get("renuncias", []))
    mesa["capturas"] = d.get("capturas", {})
    mesa["saltados"] = d.get("saltados", {})
    mesa["atendidos"] = set(d.get("atendidos", []))
    mesa["rfc_actual"] = d.get("rfc_actual", "")


def asignado_rfc(rfc):
    return sum(a["hrs"] for a in estado()["asignaciones"] if a["rfc"] == rfc)


def asignado_clave(id_clave):
    return sum(a["hrs"] for a in estado()["asignaciones"] if a["id_clave"] == id_clave)


def avisar(texto):
    estado()["aviso"] = texto
    respaldar()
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
    # Con Google configurado, la vacancia y la prelación se leen solas y el
    # operador no sube nada. Los cargadores solo aparecen si no hay Google o
    # si falló sin una copia previa: la mesa nunca se queda sin forma de operar.
    st.header("Datos")
    datos_google, aviso_google = datos_de_google()
    f_vac = f_pre = None
    if datos_google:
        st.caption("✓ Vacancia y prelación se leen de Google Sheets.")
        if aviso_google:
            st.caption("⚠ " + aviso_google)
        if st.button("↻ Volver a leer de Google", **ANCHO):
            _leer_de_google.clear()
            anotar("volvió a leer vacancia y prelación de Google")
            st.rerun()
    else:
        if aviso_google:
            st.caption("⚠ No se pudieron leer de Google: %s. Mientras, "
                       "cárgalos a mano." % aviso_google)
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
    # Las plantillas se suben aquí cada vez y no van en el repositorio: traen
    # los nombres de quienes firman.
    f_est = f_est_d = f_int = f_int_d = f_ind = None
    fecha_dict, prefijo, sufijo = date.today(), "D", "-DFC/%s" % anio
    fecha_interno = date.today()

    if es_admin:
        st.header("Dictámenes")
        st.caption("Plantillas de Word")
        f_est = st.file_uploader("Estatal · asignada", type="docx")
        f_est_d = st.file_uploader("Estatal · desierta", type="docx")
        f_int = st.file_uploader("Interno · asignada", type="docx")
        f_int_d = st.file_uploader("Interno · desierta", type="docx")
        f_ind = st.file_uploader("Individual", type="docx")
        fecha_dict = st.date_input("Fecha de los dictámenes individuales", date.today())
        # Va en la hoja de firmas del interno y del individual.
        fecha_interno = st.date_input("Fecha del dictamen interno", date.today())
        prefijo = st.text_input("Prefijo del dictamen individual", "D")
        sufijo = st.text_input("Sufijo del dictamen individual", "-DFC/2026")

    st.divider()
    if enlace() is None:
        if _enlace()[1]:
            st.caption("⚠ No se pudo abrir la hoja de respaldo: %s" % _enlace()[1])
        else:
            st.caption("Respaldo en Google: sin configurar")
    elif fallo_respaldo():
        st.caption("⚠ El último respaldo no se guardó: %s" % fallo_respaldo())
    else:
        st.caption("✓ Respaldo en Google activo")
    if es_admin:
        st.caption("Sesión de administrador")
    if st.button("Cerrar sesión", **ANCHO):
        for k in ("sesion", "login_usuario", "login_clave"):
            st.session_state.pop(k, None)
        st.rerun()

if datos_google:
    (b_vac, b_pre), n_vac, n_pre = datos_google, "vacancia.xlsx", "prelacion.xlsx"
elif f_vac and f_pre:
    b_vac, b_pre, n_vac, n_pre = f_vac.getvalue(), f_pre.getvalue(), f_vac.name, f_pre.name
else:
    st.markdown('<p class="titulo">Asignación de horas</p>'
                '<p class="bajada">Vacancia, prelación y asignación del concurso cerrado.</p>',
                unsafe_allow_html=True)
    st.info("Para comenzar, carga a la izquierda el archivo de **vacancia** y el "
            "de **prelación**. Pueden ser Excel o CSV.")
    st.stop()

try:
    vac = _vacancia(b_vac, n_vac, anio, formato_folio)
    pre = _prelacion(b_pre, n_pre)
except ValueError as e:
    st.error(str(e))
    st.stop()

# Lo guardado (de la memoria, del Sheet o de un respaldo) se ajusta a la
# vacancia de hoy: si alguien movió renglones en el Sheet, cada asignación
# sigue apuntando a SU clave. Lo que ya no existe se avisa, no se esconde.
_huerfanas = nucleo.reconciliar(estado(), vac)

st.markdown('<p class="titulo">Asignación de horas</p>'
            '<p class="bajada">Vacancia, prelación y asignación del concurso cerrado.</p>'
            '<div class="proceso">Incremento de horas %s</div>' % anio,
            unsafe_allow_html=True)

# Lo que no cuadra en la prelación se dice arriba, antes de asignar a nadie.
if pre.attrs.get("avisos"):
    st.error("**Revisa la pestaña de prelación antes de asignar.**\n\n"
             + "\n\n".join("· " + a for a in pre.attrs["avisos"]))

def _faltan_datos(fila):
    cap = estado()["capturas"].get(fila["rfc"], {})
    return (("actuales" not in cap or "solicitadas" not in cap)
            and (vacio(fila["horas_solicitadas"]) or fila["horas_derivadas"])) or (
        all(k not in cap for k in ("anios_lic", "anios_mae", "anios_doc"))
        and all(vacio(v) for v in nucleo.anios_por_grado(fila).values()))


_pendientes = sum(1 for _, r in pre.iterrows() if _faltan_datos(r))
t_asig, t_prel, t_datos, t_sal = st.tabs([
    "1 · ASIGNAR HORAS",
    "2 · Prelación",
    "3 · Datos (%d por revisar)" % _pendientes if _pendientes else "3 · Datos",
    "4 · Salidas"])


# ---------------------------------------------------------------------------
# Cálculos que usan las pestañas
# ---------------------------------------------------------------------------

def cupo(persona, extra=0):
    return nucleo.cupo_de(persona, estado()["capturas"], estado()["renuncias"],
                          asignado_rfc(persona["rfc"]) + extra)


def libres_de(id_clave, horas):
    return int(horas) - asignado_clave(id_clave)


ESTADO_PERFIL = {"cumple": "Sí", "no": "NO CUBRE EL PERFIL",
                 "falta": "sin años de titulación en el archivo",
                 "?": "categoría fuera de la tabla del art. 13"}


def al_dia(asignaciones):
    """Las asignaciones con los datos de origen del asesor como están HOY.

    Al asignar se guarda una foto de su categoría, horas actuales, plaza y
    puntaje. Si después se completan en la pestaña de prelación (o se capturan
    en la app), los dictámenes, el Excel y la hoja de Google deben usar lo
    nuevo, no la foto vacía. Si el asesor ya no está en la prelación, se deja
    la foto tal cual."""
    ficha = dict(zip(pre["rfc"], pre.to_dict("records")))
    salida = []
    for a in asignaciones:
        b, p = dict(a), ficha.get(a["rfc"])
        if p is not None:
            for campo, origen in (("categoria_actual", "categoria"), ("ostenta", "ostenta"),
                                  ("clave_actual", "plaza"), ("puntaje", "puntaje"),
                                  ("nombre", "nombre")):
                if not vacio(p.get(origen)):
                    b[campo] = p[origen]
            actuales = nucleo.datos_efectivos(p, estado()["capturas"],
                                              estado()["renuncias"])[0]
            if not vacio(actuales):
                b["horas_actuales"] = int(actuales)
        salida.append(b)
    return salida


def filas_de_cadena():
    """Un renglón por asignación, en el orden en que se hicieron, con el
    acumulado y lo que quedó libre en cada clave. La usan el Excel de cierre
    y la hoja de Google, para que las dos digan exactamente lo mismo."""
    por_clave = {r["_id"]: r for _, r in vac.iterrows()}
    ficha = {r["rfc"]: r for _, r in pre.iterrows()}
    cadena, acumulado = [], {}
    # Folio del dictamen individual: D01, D02… por lugar de prelación entre
    # quienes ganaron horas (el mismo que usan el Word y el Excel de cierre).
    lugares = {}
    for a in estado()["asignaciones"]:
        lugares[a["rfc"]] = min(lugares.get(a["rfc"], a["prelacion"]), a["prelacion"])
    folio = {rfc: n for n, rfc in enumerate(sorted(lugares, key=lugares.get), 1)}
    for i, a in enumerate(al_dia(estado()["asignaciones"]), 1):
        v = por_clave.get(a["id_clave"])
        total_clave = int(v["_hrs"]) if v is not None else 0
        acumulado[a["id_clave"]] = acumulado.get(a["id_clave"], 0) + a["hrs"]
        p = ficha.get(a["rfc"])
        perfil = ("" if (p is None or v is None)
                  else ESTADO_PERFIL[nucleo.cumple_formacion(
                      p, v["_cat"], estado()["capturas"])[0]])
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
            "RFC del sustituido": v["_rfc_sust"] if v is not None else "",
            "Puntaje": "" if vacio(a["puntaje"]) else a["puntaje"],
            "Dictamen individual": "%s%02d%s" % (prefijo, folio[a["rfc"]], sufijo),
        })
    return cadena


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
    como, texto = nucleo.cumple_formacion(persona, cat, estado()["capturas"])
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
    anotar("asignó horas", **{
        "Lugar": int(persona["prelacion"]), "Asesor": persona["nombre"],
        "RFC": persona["rfc"], "Convocatoria": conv,
        "Clave": fila_clave["_clave"], "Categoría": corto(fila_clave["_cat"]),
        "Horas": int(horas), "Detalle": extra_nota.strip(" ()") or
        nucleo.cumple_formacion(persona, fila_clave["_cat"],
                                estado()["capturas"])[1]})
    avisar("Listo: %d horas para %s en la clave %s.%s"
           % (int(horas), persona["nombre"], fila_clave["_clave"], extra_nota))


# ---------------------------------------------------------------------------
# PESTAÑA 1 · ASIGNAR HORAS
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Piezas que comparten los dos modos de la mesa
# ---------------------------------------------------------------------------

def pedir_quitar(indice):
    """No se borra de inmediato: primero se pregunta con nombre y horas."""
    st.session_state["confirmar_quitar"] = indice
    st.rerun()


def confirmar_quitar():
    i = st.session_state.get("confirmar_quitar")
    if i is None:
        return
    if not (0 <= i < len(estado()["asignaciones"])):
        st.session_state["confirmar_quitar"] = None
        return
    a = estado()["asignaciones"][i]
    st.warning("¿Seguro que quieres quitarle **%d horas** de la clave **%s** "
               "a **%s**? La convocatoria es %s."
               % (a["hrs"], a["clave"], a["nombre"], a["convocatoria"]))
    c1, c2, _ = st.columns([1.3, 1, 3])
    if c1.button("Sí, quitar esas horas", type="primary", **ANCHO):
        fuera = estado()["asignaciones"].pop(i)
        estado()["atendidos"].discard(fuera["rfc"])
        st.session_state["confirmar_quitar"] = None
        anotar("quitó horas", **{
            "Lugar": fuera["prelacion"], "Asesor": fuera["nombre"],
            "RFC": fuera["rfc"], "Convocatoria": fuera["convocatoria"],
            "Clave": fuera["clave"], "Categoría": corto(fuera["categoria"]),
            "Horas": fuera["hrs"]})
        avisar("Se devolvieron %d horas a la clave %s." % (fuera["hrs"], fuera["clave"]))
    if c2.button("No, dejarlo así", **ANCHO):
        st.session_state["confirmar_quitar"] = None
        st.rerun()


def editor_de_ficha(p, abierto=False):
    """Capturar horas, años de titulación y renuncia sin salir de la mesa."""
    cap = estado()["capturas"].get(p["rfc"], {})
    with st.expander("Corregir los datos de este asesor (horas, titulación, renuncia)",
                     expanded=abierto):
        c = st.columns(5)
        n_act = c[0].number_input("Horas que tiene hoy", 0, 60,
                                  int(cap.get("actuales", entero(p["horas_actuales"]))),
                                  key="ed_act_" + p["rfc"])
        n_sol = c[1].number_input("Horas que solicitó", 0, TOPE_PROCESO,
                                  int(cap.get("solicitadas", TOPE_PROCESO)),
                                  key="ed_sol_" + p["rfc"])
        grados = {}
        for i, (campo, etq) in enumerate((("anios_lic", "Años de licenciatura"),
                                          ("anios_mae", "Años de maestría"),
                                          ("anios_doc", "Años de doctorado")), start=2):
            v = cap.get(campo, p[campo])
            grados[campo] = c[i].number_input(
                etq, min_value=0, max_value=60,
                value=None if vacio(v) else int(v), step=1,
                key="ed_%s_%s" % (campo, p["rfc"]))
        st.caption("En los años de titulación, vacío = no acreditó ese grado. "
                   "Un 0 significa que sí lo posee y se tituló este año.")

        renuncia = st.checkbox("Renuncia a sus horas de otras áreas para no pasar "
                               "de %d" % TOPE_TOTAL,
                               value=p["rfc"] in estado()["renuncias"],
                               key="ed_ren_" + p["rfc"])
        conserva = n_act
        if renuncia:
            conserva = st.number_input("¿Con cuántas horas se queda?", 0, TOPE_TOTAL,
                                       int(cap.get("conserva", n_act)),
                                       key="ed_cons_" + p["rfc"])
        if st.button("Guardar y recalcular su cupo", key="ed_btn_" + p["rfc"]):
            guardado = {"actuales": float(n_act), "solicitadas": float(n_sol)}
            for campo, v in grados.items():
                guardado[campo] = None if v is None else float(v)
            estado()["capturas"].setdefault(p["rfc"], {}).update(guardado)
            if renuncia:
                estado()["renuncias"].add(p["rfc"])
                estado()["capturas"][p["rfc"]]["conserva"] = float(conserva)
            else:
                estado()["renuncias"].discard(p["rfc"])
                estado()["capturas"][p["rfc"]].pop("conserva", None)
            anotar("capturó datos del expediente", **{
                "Lugar": int(p["prelacion"]), "Asesor": p["nombre"],
                "RFC": p["rfc"],
                "Detalle": "horas hoy %d · solicitó %d · lic %s · mtr %s · doc %s%s"
                % (n_act, n_sol, grados["anios_lic"], grados["anios_mae"],
                   grados["anios_doc"],
                   " · RENUNCIA, se queda con %d" % conserva if renuncia else "")})
            avisar("Datos actualizados.")


def lista_de_asignadas(filtro=None, titulo="Asignado hasta ahora", marca="a"):
    filas = [(i, a) for i, a in enumerate(estado()["asignaciones"])
             if filtro is None or filtro(a)]
    st.subheader(titulo)
    if not filas:
        st.caption("Todavía nada.")
        return
    for i, a in filas:
        c1, c2 = st.columns([8, 1])
        c1.markdown('<div class="tarjeta"><b>%s</b> · %d horas<br>'
                    '<span>Lugar %d · clave %s · %s · %s</span></div>'
                    % (a["nombre"], a["hrs"], a["prelacion"], a["clave"],
                       corto(a["categoria"]), a["convocatoria"]),
                    unsafe_allow_html=True)
        if c2.button("Quitar", key="q_%s_%d" % (marca, i), **ANCHO):
            pedir_quitar(i)


# ---------------------------------------------------------------------------
# MODO B · por asesor: llamas al lugar 1 y él escoge de lo que le sirve
# ---------------------------------------------------------------------------

def asesor_en_turno():
    """El RFC que se está atendiendo.

    Solo se respeta un turno elegido a mano EN ESTA SESIÓN (Anterior,
    Siguiente, la lista o al cerrar un turno). Al entrar de nuevo o reiniciar
    la app, el turno es siempre el primer lugar de la prelación que sigue
    abierto y con cupo. Antes se recordaba el último turno guardado en el Sheet
    y, si ese turno venía de una prelación mal ordenada, se quedaba pegado."""
    rfcs = list(pre["rfc"])
    actual = st.session_state.get("turno_manual")
    if actual in rfcs:
        estado()["rfc_actual"] = actual
        return actual
    for _, r in pre.iterrows():
        if r["rfc"] not in estado()["atendidos"] and cupo(r)[0] > 0:
            estado()["rfc_actual"] = r["rfc"]
            return r["rfc"]
    estado()["rfc_actual"] = rfcs[0]
    return rfcs[0]


def siguiente_pendiente(rfc):
    """El siguiente lugar hacia abajo que todavía puede tomar horas."""
    rfcs = list(pre["rfc"])
    i = rfcs.index(rfc) if rfc in rfcs else -1
    for j in range(i + 1, len(rfcs)):
        fila = pre.iloc[j]
        if fila["rfc"] not in estado()["atendidos"] and cupo(fila)[0] > 0:
            return fila
    return None


def mesa_por_asesor():
    rfcs = list(pre["rfc"])
    rfc = asesor_en_turno()
    i = rfcs.index(rfc)

    def etiqueta(r):
        fila = pre[pre["rfc"] == r].iloc[0]
        lleva = asignado_rfc(r)
        resta = cupo(fila)[0]
        if r in estado()["atendidos"]:
            est = "turno cerrado · %d hrs" % lleva
        elif lleva and resta:
            est = "lleva %d, puede tomar %d más" % (lleva, resta)
        elif lleva:
            est = "completo con %d hrs" % lleva
        elif resta:
            est = "puede tomar hasta %d" % resta
        else:
            est = "sin cupo"
        return "Lugar %d · %s  —  %s" % (int(fila["prelacion"]), fila["nombre"], est)

    c1, c2, c3 = st.columns([1, 4, 1])
    if c1.button("⬅ Anterior", disabled=(i == 0), **ANCHO):
        estado()["rfc_actual"] = st.session_state["turno_manual"] = rfcs[i - 1]
        st.rerun()
    elegido = c2.selectbox("Asesor en turno", rfcs, index=i, format_func=etiqueta,
                           label_visibility="collapsed")
    if elegido != rfc:
        estado()["rfc_actual"] = st.session_state["turno_manual"] = elegido
        st.rerun()
    if c3.button("Siguiente ➔", disabled=(i >= len(rfcs) - 1), **ANCHO):
        estado()["rfc_actual"] = st.session_state["turno_manual"] = rfcs[i + 1]
        st.rerun()

    p = pre.iloc[i]
    actuales, solicitadas, renuncia = nucleo.datos_efectivos(
        p, estado()["capturas"], estado()["renuncias"])
    lleva = asignado_rfc(p["rfc"])
    resta, nota = cupo(p)
    cerrado = p["rfc"] in estado()["atendidos"]
    techo = nucleo.alcanza_hasta(p, estado()["capturas"])

    renglones = [
        "<b>%s</b>%s · perfil del artículo 13 hasta <b>%s</b>" % (
            corto(p["categoria"]),
            "" if vacio(p["puntaje"]) else " · %s puntos" % p["puntaje"],
            corto(techo) if techo else "sin dato"),
        "Hoy tiene <b>%s</b> horas%s · solicitó <b>%s</b> · ya le asignaste <b>%d</b>" % (
            "sin dato" if vacio(actuales) else entero(actuales),
            (" (%s)" % p["ostenta"]) if p["ostenta"] else "",
            "sin dato" if vacio(solicitadas) else entero(solicitadas), lleva),
    ]
    if renuncia:
        renglones.append("Renunció a sus horas de otras áreas")

    st.markdown('<div class="ficha">'
                '<div class="ficha-cinta">Turno · lugar %d de la prelación</div>'
                '<div class="ficha-nombre">%s</div>'
                '<div class="ficha-datos">%s</div>'
                '<div class="ficha-cupo">%s</div>'
                '</div>' % (int(p["prelacion"]), p["nombre"], "<br>".join(renglones),
                            "Turno cerrado" if cerrado else
                            ("Le faltan %d horas por tomar" % resta if resta
                             else "Ya no puede tomar más horas")),
                unsafe_allow_html=True)

    if nota:
        st.markdown('<div class="nota-cat">⚠ %s.</div>' % nota, unsafe_allow_html=True)
    editor_de_ficha(p, abierto=bool(nota))

    if lleva:
        lista_de_asignadas(lambda a: a["rfc"] == p["rfc"],
                           "Lo que ya tomó en este concurso", marca="mio")

    c1, c2 = st.columns(2)
    if cerrado:
        if c1.button("Reabrir el turno de este asesor", **ANCHO):
            estado()["atendidos"].discard(p["rfc"])
            anotar("reabrió el turno", **{"Lugar": int(p["prelacion"]),
                                          "Asesor": p["nombre"], "RFC": p["rfc"]})
            avisar("Turno reabierto.")
    else:
        etq = ("Terminar su turno y llamar al siguiente ➔" if lleva
               else "No toma horas · pasar al siguiente ➔")
        if c1.button(etq, type="primary" if resta == 0 else "secondary", **ANCHO):
            estado()["atendidos"].add(p["rfc"])
            anotar("cerró el turno", **{
                "Lugar": int(p["prelacion"]), "Asesor": p["nombre"],
                "RFC": p["rfc"], "Horas": lleva,
                "Detalle": "sin tomar horas" if not lleva else ""})
            sig = siguiente_pendiente(p["rfc"])
            if sig is not None:
                estado()["rfc_actual"] = st.session_state["turno_manual"] = sig["rfc"]
                avisar("Turno cerrado. Ahora en pantalla: lugar %d."
                       % int(sig["prelacion"]))
            else:
                avisar("Turno cerrado. Ya no queda nadie con cupo hacia abajo.")

    if cerrado:
        st.info("Este turno está cerrado. Reábrelo arriba o avanza al siguiente.")
        return
    if resta <= 0:
        st.success("Ya no le caben más horas en este concurso.")
        return

    st.divider()
    st.subheader("Qué puedes ofrecerle · necesita hasta %d horas" % resta)

    opciones = []
    for _, r in vac.iterrows():
        libre = libres_de(r["_id"], r["_hrs"])
        if libre <= 0:
            continue
        como, detalle = nucleo.cumple_formacion(p, r["_cat"], estado()["capturas"])
        opciones.append({"r": r, "libre": libre, "cat": corto(r["_cat"]),
                         "como": como, "detalle": detalle})
    if not opciones:
        st.success("Ya no quedan horas libres en ninguna convocatoria.")
        return

    f1, f2, f3 = st.columns([1.5, 1.5, 2])
    carga = f1.selectbox(
        "Horas de la clave", ["todas", "exactas", "parte", "menores"],
        format_func=lambda x: {
            "todas": "Todas",
            "exactas": "Justo %d horas libres" % resta,
            "parte": "De %d o más (se parten)" % resta,
            "menores": "De %d o menos" % resta}[x])
    cats = list(dict.fromkeys(o["cat"] for o in opciones))
    perfil = f2.selectbox(
        "Categoría", ["cubre"] + cats + ["todas"],
        format_func=lambda x: {"cubre": "Solo las que sí cubre su perfil",
                               "todas": "Todas, incluso las que no cubre"}.get(
                                   x, "Solo %s" % x))
    texto = f3.text_input("Buscar", "", placeholder="Folio, escuela, clave o CCT…",
                          label_visibility="collapsed")

    def pasa(o):
        if perfil == "cubre" and o["como"] == "no":
            return False
        if perfil not in ("cubre", "todas") and o["cat"] != perfil:
            return False
        if carga == "exactas" and o["libre"] != resta:
            return False
        if carga == "parte" and o["libre"] < resta:
            return False
        if carga == "menores" and o["libre"] > resta:
            return False
        if texto.strip():
            r = o["r"]
            bolsa = " ".join([r["_conv"], r["_clave"], o["cat"], r["_escuela"],
                              r["_cct"], r["_sustituido"]]).lower()
            if texto.strip().lower() not in bolsa:
                return False
        return True

    vistas = [o for o in opciones if pasa(o)]
    # Primero lo que sí cubre; dentro de eso, lo que encaja exacto.
    vistas.sort(key=lambda o: (o["como"] == "no", abs(o["libre"] - resta)))
    if not vistas:
        st.warning("Ninguna clave coincide con esos filtros. Prueba con "
                   "«Todas» en horas de la clave.")
        return

    TOPE_TARJETAS = 20
    if len(vistas) > TOPE_TARJETAS:
        st.caption("Hay %d claves que le sirven; se muestran las %d que mejor "
                   "encajan. Usa el buscador para acotar."
                   % (len(vistas), TOPE_TARJETAS))
        vistas = vistas[:TOPE_TARJETAS]

    for o in vistas:
        r, libre = o["r"], o["libre"]
        dar = int(min(libre, resta))
        if o["como"] == "no":
            sello = "🚫 No cubre el perfil para %s" % o["cat"]
        elif o["como"] == "cumple":
            sello = "✓ Cubre el perfil · %s" % o["cat"]
        else:
            sello = "⚠ Perfil sin revisar · %s" % o["cat"]
        encaje = ("🎯 encaja exacto" if libre == resta
                  else "✂️ toma %d y sobran %d para otro" % (dar, libre - dar)
                  if libre > resta
                  else "🧩 toma %d y le faltarían %d en otra clave" % (libre, resta - libre))
        detalles = " · ".join(x for x in (r["_escuela"], r["_cct"],
                                          ("vacante de " + r["_sustituido"])
                                          if r["_sustituido"] else "") if x)

        ci, cn, cb = st.columns([4.5, 1, 1.6])
        ci.markdown('<div class="tarjeta"><b>%s</b> · clave %s<br>'
                    '<span>%s</span><br><span>%s · %d de %d horas libres · %s</span>'
                    '</div>' % (r["_conv"], r["_clave"],
                                detalles or "sin datos de escuela en el archivo",
                                sello, libre, int(r["_hrs"]), encaje),
                    unsafe_allow_html=True)
        k = "dar_%s_%s" % (r["_id"], p["rfc"])
        if k in st.session_state and not (1 <= st.session_state[k] <= dar):
            st.session_state[k] = dar
        horas = cn.number_input("Horas", 1, dar, dar, 1, key=k)
        if cb.button("Asignar %d" % horas, key="b_" + k,
                     type="secondary" if o["como"] == "no" else "primary", **ANCHO):
            if o["como"] == "no":
                st.session_state["confirmar_sin_perfil"] = (r["_id"], p["rfc"], horas)
                st.rerun()
            registrar(r["_conv"], r, p, horas)

    pend = st.session_state.get("confirmar_sin_perfil")
    if pend:
        id_c, rfc_c, hrs_c = pend
        fila = vac[vac["_id"] == id_c].iloc[0]
        st.error("**%s no cubre el perfil del artículo 13 para horas de %s.** "
                 "Asignárselas queda a criterio de la Comisión y hay que "
                 "justificarlo en el acta." % (p["nombre"], corto(fila["_cat"])))
        c1, c2, _ = st.columns([1.6, 1, 3])
        if c1.button("Aun así, asignar %d horas" % hrs_c, type="primary", **ANCHO):
            st.session_state["confirmar_sin_perfil"] = None
            registrar(fila["_conv"], fila, p, hrs_c)
        if c2.button("Cancelar", key="cancel_perfil", **ANCHO):
            st.session_state["confirmar_sin_perfil"] = None
            st.rerun()


# ---------------------------------------------------------------------------
# MODO A · por convocatoria: vas plaza por plaza y la app dice a quién le toca
# ---------------------------------------------------------------------------

def mesa_por_convocatoria():
    resumen = resumen_convocatorias()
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
        st.info("No hay convocatorias que mostrar con este filtro.")
        return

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
                (c for c in claves
                 if libres_de(c, sub[sub["_id"] == c].iloc[0]["_hrs"]) > 0), claves[0])
        id_clave = st.radio("Clave", claves, key=k,
                            format_func=lambda i: etiq_clave[i],
                            label_visibility="collapsed")

    fila_clave = sub[sub["_id"] == id_clave].iloc[0]
    libre_clave = libres_de(id_clave, fila_clave["_hrs"])

    paso(3, "¿A quién le toca?")
    st.caption("El orden es el del archivo de prelación. La alerta de perfil revisa "
               "el requisito 1 del artículo 13, Formación Académica; la experiencia "
               "docente y el desempeño previo los verifica la Comisión.")

    if libre_clave <= 0:
        st.success("Esta clave ya está completa. Elige otra arriba.")
        lista_de_asignadas(lambda a: a["convocatoria"] == conv,
                           "Asignado en esta convocatoria", marca="conv")
        return

    lista = cola_de(id_clave)
    turno = next((x for x in lista if x["cupo"] > 0 and not x["saltado"]), None)
    if turno is None:
        st.warning("Ya no queda nadie con cupo para esta clave.")
        if estado()["saltados"].get(id_clave) and st.button(
                "Regresar a la lista completa en esta clave"):
            estado()["saltados"].pop(id_clave, None)
            avisar("Lista restablecida para esta clave.")
        lista_de_asignadas(lambda a: a["convocatoria"] == conv,
                           "Asignado en esta convocatoria", marca="conv")
        return

    p = turno["p"]
    actuales, solicitadas, renuncia = nucleo.datos_efectivos(
        p, estado()["capturas"], estado()["renuncias"])
    ya = asignado_rfc(p["rfc"])
    tope = int(min(libre_clave, turno["cupo"]))

    renglones = [
        "<b>%s</b>%s" % (corto(p["categoria"]),
                         "" if vacio(p["puntaje"]) else " · %s puntos" % p["puntaje"]),
        "Hoy tiene <b>%s</b> horas%s · solicitó <b>%s</b>" % (
            "sin dato" if vacio(actuales) else entero(actuales),
            (" (%s)" % p["ostenta"]) if p["ostenta"] else "",
            "sin dato" if vacio(solicitadas) else entero(solicitadas)),
    ]
    if ya:
        renglones.append("Ya lleva <b>%d</b> horas asignadas en este concurso" % ya)
    if renuncia:
        renglones.append("Renunció a sus horas de otras áreas")

    st.markdown('<div class="ficha">'
                '<div class="ficha-cinta">Le toca al lugar %d de la prelación</div>'
                '<div class="ficha-nombre">%s</div>'
                '<div class="ficha-datos">%s</div>'
                '<div class="ficha-cupo">Puede recibir hasta %d horas en esta clave</div>'
                '</div>' % (int(p["prelacion"]), p["nombre"],
                            "<br>".join(renglones), tope),
                unsafe_allow_html=True)

    if turno["nota"]:
        st.markdown('<div class="nota-cat">⚠ %s.</div>' % turno["nota"],
                    unsafe_allow_html=True)
    alerta_perfil(p, fila_clave)
    editor_de_ficha(p, abierto=bool(turno["nota"]))

    k_hrs = "hrs_%s_%s" % (id_clave, p["rfc"])
    if k_hrs in st.session_state and not (1 <= st.session_state[k_hrs] <= tope):
        st.session_state[k_hrs] = tope
    c1, c2, c3 = st.columns([1, 2, 2])
    horas = c1.number_input("Horas", 1, tope, tope, 1, key=k_hrs)
    if c2.button("✅  Asignar %d horas" % horas, type="primary", **ANCHO):
        registrar(conv, fila_clave, p, horas)
    if c3.button("⏭  Pasar al siguiente de la lista", **ANCHO,
                 help="Úsalo cuando el asesor no acepta estas horas."):
        estado()["saltados"].setdefault(id_clave, []).append(p["rfc"])
        anotar("pasó por alto", **{
            "Lugar": int(p["prelacion"]), "Asesor": p["nombre"], "RFC": p["rfc"],
            "Convocatoria": conv, "Clave": fila_clave["_clave"]})
        avisar("Se pasó por alto a %s en esta clave." % p["nombre"])

    saltados = estado()["saltados"].get(id_clave, [])
    if saltados:
        nombres = {r["p"]["rfc"]: r["p"]["nombre"] for r in lista}
        c1, c2 = st.columns([3, 1])
        c1.caption("Pasados por alto en esta clave: "
                   + ", ".join(nombres.get(x, x) for x in saltados))
        if c2.button("↩ Deshacer el último", **ANCHO):
            estado()["saltados"][id_clave].pop()
            anotar("deshizo un pase por alto", **{"Clave": fila_clave["_clave"],
                                                  "Convocatoria": conv})
            avisar("Se regresó a la lista al último que se pasó por alto.")

    with st.expander("Asignar a otro asesor, fuera del orden de la prelación"):
        st.caption("La lista está en orden de prelación. Úsala solo cuando haya "
                   "razón para no seguir el turno; la razón se anota en el acta.")
        elegibles = [x for x in lista if x["cupo"] > 0]
        if not elegibles:
            st.caption("Nadie tiene cupo en este momento.")
        else:
            i = st.selectbox("Asesor", range(len(elegibles)),
                             format_func=lambda j: "%d.  %s  —  puede tomar %d hrs" % (
                                 int(elegibles[j]["p"]["prelacion"]),
                                 elegibles[j]["p"]["nombre"],
                                 min(libre_clave, elegibles[j]["cupo"])),
                             key="otro_%s" % id_clave)
            otro = elegibles[i]
            if otro["p"]["rfc"] != p["rfc"]:
                alerta_perfil(otro["p"], fila_clave)
            tope_otro = int(min(libre_clave, otro["cupo"]))
            c1, c2 = st.columns([1, 3])
            h2 = c1.number_input("Horas ", 1, tope_otro, tope_otro, 1,
                                 key="hrs_otro_%s_%s" % (id_clave, otro["p"]["rfc"]))
            if c2.button("Asignar %d horas a %s" % (h2, otro["p"]["nombre"]), **ANCHO):
                registrar(conv, fila_clave, otro["p"], h2,
                          " (fuera del orden de prelación)")

    st.divider()
    lista_de_asignadas(lambda a: a["convocatoria"] == conv,
                       "Asignado en esta convocatoria", marca="conv")


with t_asig:
    if _huerfanas:
        st.error("**%d asignación(es) guardada(s) apuntan a claves que ya no están "
                 "en la vacancia:** %s. No se descuentan de ninguna clave. "
                 "Revisa si se borró o se cambió ese renglón en el Sheet."
                 % (len(_huerfanas), "; ".join(
                     "%s · clave %s · %d hrs" % (h.get("convocatoria"), h.get("clave"),
                                                 h.get("hrs", 0))
                     for h in _huerfanas[:5])))
    if estado()["aviso"]:
        st.success(estado()["aviso"])
        estado()["aviso"] = ""
    confirmar_quitar()

    total_ofertado = int(vac["_hrs"].sum())
    total_asignado = sum(a["hrs"] for a in estado()["asignaciones"])
    st.progress(total_asignado / total_ofertado if total_ofertado else 0.0,
                text="**%d de %d horas asignadas**" % (total_asignado, total_ofertado))

    # Las dos formas de trabajar la mesa, en la misma app y sobre el mismo
    # avance: lo que asignes en una se ve en la otra.
    modo = st.radio(
        "Cómo quieres trabajar", ["convocatoria", "asesor"], horizontal=True,
        key="modo_mesa",
        format_func=lambda m: {
            "convocatoria": "Por convocatoria — vas plaza por plaza y la app dice a quién le toca",
            "asesor": "Por asesor — llamas al lugar 1 y escoge de lo que le sirve"}[m])

    if modo == "convocatoria":
        mesa_por_convocatoria()
    else:
        mesa_por_asesor()

    if estado()["asignaciones"]:
        with st.expander("Ver y corregir todo lo asignado en el proceso "
                         "(%d registros)" % len(estado()["asignaciones"])):
            st.caption("Aquí sale todo, de cualquier convocatoria. Es el lugar "
                       "para quitar algo que ya no está en pantalla.")
            lista_de_asignadas(None, "Todas las asignaciones", marca="todo")


with t_prel:
    if bool(pre["orden_del_archivo"].iloc[0]):
        st.caption("Este es el orden que trae el archivo de prelación "
                   "(columna «Lugar»). La app no lo reordena.")
    else:
        st.caption("Este es el orden de los renglones del archivo de prelación. "
                   "La app no lo reordena.")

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
            "Perfil alcanza": nucleo.alcanza_hasta(
                r, estado()["capturas"]).replace("HORAS DE ", "") or "sin dato",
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
    st.caption("Sin estos números el cupo se calcula con supuestos y el perfil "
               "del artículo 13 no se puede revisar. Captúralos contra el "
               "expediente; se conservan en la sesión y en el respaldo JSON.")
    st.caption("**En los años de titulación, déjalo vacío si no acreditó ese "
               "grado.** Un 0 no es lo mismo: significa que sí lo posee y se "
               "tituló este año, que es lo que pide el artículo 13 cuando dice "
               "«poseer el grado».")

    pendientes = [r for _, r in pre.iterrows()
                  if vacio(r["horas_solicitadas"]) or r["horas_derivadas"]
                  or all(vacio(v) for v in nucleo.anios_por_grado(r).values())]
    if not pendientes:
        st.success("La prelación trae horas y años de titulación de todos.")
    else:
        CAMPOS = (("actuales", "cap_act_", "Horas que tiene hoy", 60),
                  ("solicitadas", "cap_sol_", "Horas que solicitó", TOPE_PROCESO),
                  ("anios_lic", "cap_lic_", "Años de licenciatura", 60),
                  ("anios_mae", "cap_mae_", "Años de maestría", 60),
                  ("anios_doc", "cap_doc_", "Años de doctorado", 60))
        for r in pendientes:
            cap = estado()["capturas"].get(r["rfc"], {})
            listo = all(k in cap for k, _, _, _ in CAMPOS)
            st.markdown("%s**%s** · lugar %d · %s"
                        % ("✅ " if listo else "", r["nombre"], int(r["prelacion"]),
                           r["ostenta"] or "no ostenta categoría en el archivo"))
            cols = st.columns(5)
            for i, (campo, llave, etiqueta, tope) in enumerate(CAMPOS):
                if campo == "actuales":
                    valor = int(cap.get("actuales", entero(r["horas_actuales"])))
                elif campo == "solicitadas":
                    valor = int(cap.get("solicitadas", TOPE_PROCESO))
                else:
                    # None deja la casilla vacía: no acreditó ese grado.
                    v = cap.get(campo, r[campo])
                    valor = None if vacio(v) else int(v)
                cols[i].number_input(etiqueta, min_value=0, max_value=tope,
                                     value=valor, step=1, key=llave + r["rfc"])
            st.divider()

        if st.button("Guardar estos datos y usarlos en el cupo", type="primary"):
            for r in pendientes:
                guardado = {}
                for campo, llave, _, _ in CAMPOS:
                    v = st.session_state.get(llave + r["rfc"])
                    guardado[campo] = None if v is None else float(v)
                estado()["capturas"].setdefault(r["rfc"], {}).update(guardado)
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


def bloques_por_convocatoria(desiertas=False):
    """Un bloque por convocatoria para los dictámenes estatal e interno.

    Las convocatorias con ganadores van en la plantilla «asignada» y las que
    nadie tomó en la «desierta»: desiertas=True devuelve solo esas.
    Los nombres de campo son los de las plantillas de la Comisión ({{CAMPO}});
    no importa si están en mayúsculas o minúsculas."""
    bloques = []
    for conv in dict.fromkeys(vac["_conv"]):
        sub = vac[vac["_conv"] == conv]
        base = sub.iloc[0]
        ganadores = [a for a in al_dia(estado()["asignaciones"]) if a["convocatoria"] == conv]
        if bool(ganadores) == desiertas:
            continue
        valores = {
            "CONVOCATORIA": conv,
            # «derivado de la {{MOTIVO}} de {{NOMBRE_BAJA}}»
            "MOTIVO": (base["_motivo"] or "baja").lower(),
            "NOMBRE_BAJA": base["_sustituido"],
            "RFC_BAJA": base["_rfc_sust"],
            # «la plaza de HORAS DE {{CATEGORIA}}»
            "CATEGORIA": " Y ".join(dict.fromkeys(corto(c) for c in sub["_cat"])),
            "CLAVE_PRESUPUESTAL": ", ".join(sub["_clave"]),
            "CCT": ", ".join(dict.fromkeys(c for c in sub["_cct"] if c)),
            "FECHA_DICTAMEN_INTERNO": fecha_interno.strftime("%d/%m/%Y"),
            # Campos de plantillas anteriores, por si se vuelve a usar alguna.
            "Fecha convocatoria": fecha_conv,
            "Plaza": "%d %s" % (int(sub["_hrs"].sum()), base["_cat"]),
            "Escuela": base["_escuela"],
            "Leyenda": "" if ganadores else LEYENDA_DESIERTA,
        }
        filas = [{
            "N": str(i), "NOMBRE": g["nombre"], "RFC": g["rfc"],
            "CATEGORIA_ACTUAL": (corto(g["categoria_actual"]) if not vacio(g["categoria_actual"])
                                 else (nucleo.categorias_de(g.get("ostenta")) or [("",)])[0][0]),
            "CLAVE_ACTUAL": g["clave_actual"],
            "HRS_ACTUALES": "" if g["horas_actuales"] is None else str(g["horas_actuales"]),
            "CATEGORIA_ASIGNADA": corto(g["categoria"]),
            "CLAVE_ASIGNADA": g["clave"], "HRS_ASIGNADAS": str(g["hrs"]),
            "PUNTAJE": "" if vacio(g["puntaje"]) else "%.2f" % g["puntaje"],
        } for i, g in enumerate(ganadores, 1)]
        bloques.append((valores, {"N": filas}))
    return bloques


def asesores_con_horas():
    """(n, rfc, asignaciones) de quienes ganaron horas, en el orden con que se
    numeran los dictámenes individuales: por lugar de prelación. Lo usan el
    Word y el Excel de cierre, para que el folio D01, D02… sea el mismo."""
    por_rfc = {}
    for a in al_dia(estado()["asignaciones"]):
        por_rfc.setdefault(a["rfc"], []).append(a)
    orden = sorted(por_rfc, key=lambda r: min(a["prelacion"] for a in por_rfc[r]))
    return [(n, rfc, por_rfc[rfc]) for n, rfc in enumerate(orden, 1)]


def horas_por_categoria(asigs):
    suma = {}
    for a in asigs:
        suma[a["categoria"]] = suma.get(a["categoria"], 0) + a["hrs"]
    return suma


def numeros_de_convocatoria(convocatorias):
    """'IN-53-Dirección de Formación Continua/2026' -> '53'.

    Ordenadas de menor a mayor y en lista: '03, 20 y 53'. Si alguna no trae
    el formato IN-NN, se deja su nombre completo para no perderla."""
    numeros = {}
    for c in convocatorias:
        m = re.match(r"\s*IN\s*-?\s*(\d+)", c or "", re.I)
        numeros[m.group(1) if m else c] = int(m.group(1)) if m else float("inf")
    return nucleo.enlistar(sorted(numeros, key=lambda k: (numeros[k], k)))


def bloques_por_asesor():
    """Un bloque por asesor que ganó horas, numerado D01, D02… en prelación."""
    bloques = []
    for n, rfc, asigs in asesores_con_horas():
        primera = asigs[0]
        # Una línea por categoría asignada, sumando las horas de esa categoría.
        suma = horas_por_categoria(asigs)
        actuales = ("" if primera["horas_actuales"] is None
                    else str(primera["horas_actuales"]))
        # Lo que tiene HOY va una sola vez. Solo si de origen ostenta 2 o más
        # categorías ('Titular B 13 · Titular C 2') sale un renglón por cada
        # una, siempre que ese desglose sume lo mismo que sus horas actuales
        # (si se corrigieron a mano, el desglose ya no es confiable).
        desglose = nucleo.categorias_de(primera.get("ostenta"))
        cuadra = desglose and (primera["horas_actuales"] is None or
                               sum(h for _, h in desglose) == float(primera["horas_actuales"]))
        cat_hoy = corto(primera["categoria_actual"])
        if cat_hoy == "—" and desglose:
            cat_hoy = desglose[0][0]          # sin «Categoría mayor»: la de origen
        if cuadra:
            tiene = [("HORAS DE " + c, "%g" % h) for c, h in desglose]
        else:
            tiene = [("HORAS DE " + cat_hoy if cat_hoy != "—" else "", actuales)]
        gana = [("HORAS DE " + corto(cat), str(hrs)) for cat, hrs in suma.items()]
        # La tabla del dictamen escribe las categorías completas: «HORAS DE TITULAR B».
        # Renglón i: lo que tiene (si hay) junto a lo que gana (si hay); el
        # lado que se acaba antes queda en blanco.
        filas = [{"CATEGORIA_ACTUAL": tiene[i][0] if i < len(tiene) else "",
                  "HORAS_ACTUALES": tiene[i][1] if i < len(tiene) else "",
                  "CATEGORIA_ASIGNADA": gana[i][0] if i < len(gana) else "",
                  "HORAS_ASIGNADAS": gana[i][1] if i < len(gana) else ""}
                 for i in range(max(len(tiene), len(gana)))]
        # Centro de trabajo de las claves que ganó (sale de la vacancia). Si ganó
        # en convocatorias de dos centros (p. ej. la DFC y el Centro Estatal),
        # salen los dos y la frase pasa a plural.
        cct_de = dict(zip(vac["_id"], vac["_cct"]))
        ccts = list(dict.fromkeys(c for c in (cct_de.get(a["id_clave"], "")
                                              for a in asigs) if c))
        centro = ("de los centros de trabajo de clave %s" % nucleo.enlistar(ccts)
                  if len(ccts) > 1 else
                  "del centro de trabajo de clave %s" % (ccts[0] if ccts else ""))
        valores = {
            "DICTAMEN": "%s%02d%s" % (prefijo, n, sufijo),
            "NOMBRE": primera["nombre"],
            # Solo el número, como en los dictámenes de 2025: «03, 20 y 53».
            # Con el nombre completo, 8 convocatorias no caben en el párrafo.
            "CONVOCATORIAS": numeros_de_convocatoria(a["convocatoria"] for a in asigs),
            "CCT": nucleo.enlistar(ccts),
            # «, {{CENTRO_DE_TRABAJO}} y con fundamento…» en singular o plural.
            "CENTRO_DE_TRABAJO": centro if ccts else "",
            "PUNTAJE": "" if vacio(primera["puntaje"]) else "%.2f" % primera["puntaje"],
            "DIA": str(fecha_dict.day),
            "MES": MESES[fecha_dict.month - 1],
            "ANIO": str(fecha_dict.year),
            "FECHA_DICTAMEN_INTERNO": "%d de %s de %d" % (
                fecha_interno.day, MESES[fecha_interno.month - 1], fecha_interno.year),
            "Fecha convocatoria": fecha_conv,
            "Nota": LEYENDA_RENUNCIA if rfc in estado()["renuncias"] else "",
        }
        bloques.append((valores, {"CATEGORIA_ACTUAL": filas}))
    return bloques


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
    cadena = filas_de_cadena()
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
                    "saltados": estado()["saltados"],
                    "atendidos": sorted(estado()["atendidos"]),
                    "rfc_actual": estado().get("rfc_actual", "")},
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
        estado()["atendidos"] = set(datos.get("atendidos", []))
        estado()["rfc_actual"] = datos.get("rfc_actual", "")
        # Respaldos de la versión anterior guardaban 'base_manual'.
        for rfc, v in (datos.get("base_manual") or {}).items():
            estado()["capturas"].setdefault(rfc, {})["actuales"] = float(v)
        anotar("restauró un respaldo",
               **{"Detalle": "%d asignaciones" % len(estado()["asignaciones"])})
        avisar("Respaldo restaurado.")

    if es_admin:
        st.divider()
        st.subheader("Dictámenes")
        MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        desiertas = lambda: bloques_por_convocatoria(desiertas=True)
        for etiqueta, archivo, generador, nombre in (
                ("Word · individuales", f_ind, bloques_por_asesor,
                 "dictamenes_individuales"),
                ("Word · estatal, asignadas", f_est, bloques_por_convocatoria,
                 "dictamen_estatal_asignadas"),
                ("Word · estatal, desiertas", f_est_d, desiertas,
                 "dictamen_estatal_desiertas"),
                ("Word · interno, asignadas", f_int, bloques_por_convocatoria,
                 "dictamen_interno_asignadas"),
                ("Word · interno, desiertas", f_int_d, desiertas,
                 "dictamen_interno_desiertas")):
            if archivo is None:
                st.caption("%s — falta cargar su plantilla en la barra lateral."
                           % etiqueta)
                continue
            bloques = generador()
            if not bloques:
                st.caption("%s — todavía no hay nada que dictaminar." % etiqueta)
                continue
            try:
                datos, faltantes = docx_merge.generar(archivo.getvalue(), bloques)
            except ValueError as e:
                st.error("%s — %s." % (etiqueta, e))
                continue
            st.download_button(etiqueta, datos, "%s_%s.docx" % (nombre, anio), MIME)
            if faltantes:
                st.warning("%s — campos de la plantilla que la app no conoce y "
                           "quedaron sin llenar: %s" % (etiqueta, ", ".join(sorted(faltantes))))
            vacios = sorted({k for v, _ in bloques for k, x in v.items()
                             if k.isupper() and not str(x).strip()})
            if vacios:
                st.warning("%s — sin dato en la vacancia o la prelación: %s"
                           % (etiqueta, ", ".join(vacios)))
            # Quién sale sin categoría actual en su tabla: se completa en la
            # pestaña de prelación («Categoría mayor» o «Categorías que ostenta»)
            # y luego «Volver a leer de Google».
            # En el individual solo el 1er renglón lleva la categoría actual (los
            # demás van en blanco a propósito); en estatal/interno, cada renglón.
            sin_cat = []
            for v, anclas in bloques:
                for ancla, filas in anclas.items():
                    revisar = filas[:1] if ancla == "CATEGORIA_ACTUAL" else filas
                    sin_cat += [f.get("NOMBRE") or v.get("NOMBRE", "") for f in revisar
                                if not str(f.get("CATEGORIA_ACTUAL", "x")).strip()]
            sin_cat = list(dict.fromkeys(sin_cat))
            if sin_cat:
                st.warning("%s — sin categoría actual en la prelación: %s"
                           % (etiqueta, "; ".join(sin_cat)))

# -*- coding: utf-8 -*-
"""
sheets.py — respaldo, bitácora y trazabilidad en una hoja de Google.

POR QUÉ EXISTE
    El avance vive en la memoria del servidor y se pierde si el servidor se
    reinicia, se duerme o se redespliega. La hoja vive fuera: aguanta que se
    vaya la luz, que se caiga la red o que la mesa siga otro día.

DOS PESTAÑAS QUE SE LEEN (las llenas tú; el código no las modifica):
    vacancia      las mismas columnas que el Excel de vacancia
    prelacion     las mismas columnas que el Excel de prelación

TRES PESTAÑAS QUE SE ESCRIBEN, que el código crea solo la primera vez:
    avance        un renglón por mesa con el estado completo en JSON. Es lo
                  que devuelve el trabajo exactamente como iba.
    bitacora      un renglón por movimiento, con fecha y hora al segundo. Es
                  la trazabilidad: qué se hizo, a quién y cuándo. Solo crece,
                  nunca se borra ni se reescribe.
    asignaciones  la cadena de asignación legible. Es la que alimenta la
                  generación de dictámenes.

REGLA DE ORO: nada de aquí detiene la mesa. Si Google tarda o falla, la
función devuelve el error y la app sigue trabajando en memoria.
"""

import json
import unicodedata
from datetime import datetime, timedelta, timezone

# Jalisco ya no cambia de horario desde 2022, así que el desfase es fijo.
# Se intenta la zona del sistema y, si la imagen del servidor no trae la base
# de zonas horarias, se usa el desfase fijo en lugar de fallar.
try:
    from zoneinfo import ZoneInfo
    _ZONA = ZoneInfo("America/Mexico_City")
except Exception:
    _ZONA = timezone(timedelta(hours=-6))


ENCABEZADOS = {
    "avance": ["Mesa", "Actualizado", "Estado"],
    "bitacora": ["Fecha y hora", "Mesa", "Quién", "Acción", "Lugar", "Asesor",
                 "RFC", "Convocatoria", "Clave", "Categoría", "Horas", "Detalle"],
    "asignaciones": ["#", "Convocatoria", "Vacante de", "Motivo de la baja",
                     "Escuela", "CCT", "Clave", "Categoría de la clave",
                     "Horas de la clave", "Lugar", "Asesor", "RFC",
                     "Categoría que ostenta", "Clave que ostenta",
                     "Horas que tenía", "Horas asignadas",
                     "Acumulado en la clave", "Libres en la clave",
                     "Cubre el perfil (art. 13)",
                     # Lo que además pide el dictamen y no estaba arriba.
                     "RFC del sustituido", "Puntaje", "Dictamen individual"],
}


def _norm(texto):
    t = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in t if not unicodedata.combining(c)).strip().lower()


def ahora():
    """Fecha y hora de Jalisco, al segundo, para la bitácora."""
    return datetime.now(_ZONA).strftime("%Y-%m-%d %H:%M:%S")


class Enlace(object):
    """Una hoja de cálculo abierta. Se construye con abrir()."""

    def __init__(self, libro):
        self.libro = libro
        self._hojas = {}

    def hoja(self, nombre):
        """Devuelve la pestaña; la crea con sus encabezados si no existe."""
        if nombre in self._hojas:
            return self._hojas[nombre]
        try:
            h = self.libro.worksheet(nombre)
        except Exception:
            enc = ENCABEZADOS[nombre]
            h = self.libro.add_worksheet(title=nombre, rows=200, cols=len(enc))
            h.update(values=[enc], range_name="A1")
        self._hojas[nombre] = h
        return h

    # -- lectura de los datos de entrada -------------------------------
    def pestana(self, *nombres):
        """Busca una pestaña sin importar mayúsculas ni acentos: «Prelación»,
        «prelacion» y «PRELACION» son la misma. Devuelve None si no está."""
        buscados = {_norm(n) for n in nombres if n}
        for h in self.libro.worksheets():
            if _norm(h.title) in buscados:
                return h
        return None

    def leer_pestana(self, *nombres):
        """Todos los renglones de la pestaña, como texto. El primero son los
        encabezados. Lanza LookupError con un mensaje legible si no existe."""
        h = self.pestana(*nombres)
        if h is None:
            raise LookupError("no encuentro la pestaña «%s» en la hoja" % nombres[0])
        # Los números se piden SIN formato. Con formato llegan según el idioma
        # de la hoja: en una configurada con coma decimal, un puntaje de 93.2
        # llegaría como "93,2" y se leería como 932.
        # Y las fechas como texto («29/05/2026»): si Google convirtió un 29.5 en
        # fecha, sin esto llegaría como el número 46171 y pasaría por puntaje.
        return h.get_all_values(value_render_option="UNFORMATTED_VALUE",
                                date_time_render_option="FORMATTED_STRING")

    # -- avance: un renglón por mesa, se sobrescribe --------------------
    def guardar_avance(self, mesa, datos):
        h = self.hoja("avance")
        fila = [mesa, ahora(), json.dumps(datos, ensure_ascii=False)]
        try:
            celda = h.find(mesa, in_column=1)
        except Exception:
            celda = None
        if celda is None:
            h.append_row(fila, value_input_option="RAW")
        else:
            h.update(values=[fila], range_name="A%d" % celda.row,
                     value_input_option="RAW")

    def leer_avance(self, mesa):
        h = self.hoja("avance")
        try:
            celda = h.find(mesa, in_column=1)
        except Exception:
            celda = None
        if celda is None:
            return None
        crudo = h.cell(celda.row, 3).value
        return json.loads(crudo) if crudo else None

    # -- bitácora: solo crece ------------------------------------------
    def anotar(self, mesa, quien, accion, campos=None):
        campos = campos or {}
        enc = ENCABEZADOS["bitacora"]
        fila = [ahora(), mesa, quien, accion]
        for col in enc[4:]:
            v = campos.get(col, "")
            fila.append("" if v is None else str(v))
        self.hoja("bitacora").append_row(fila, value_input_option="RAW")

    # -- asignaciones: se reescribe completa ----------------------------
    def volcar_asignaciones(self, renglones):
        """renglones = lista de diccionarios con las claves de ENCABEZADOS."""
        h = self.hoja("asignaciones")
        enc = ENCABEZADOS["asignaciones"]
        cuerpo = [[("" if r.get(c) is None else r.get(c, "")) for c in enc]
                  for r in renglones]
        # Una pestaña creada con la versión anterior tiene menos columnas; si
        # no se amplía, Google rechaza la escritura de las nuevas.
        faltan_col = len(enc) - getattr(h, "col_count", len(enc))
        faltan_ren = len(cuerpo) + 1 - getattr(h, "row_count", len(cuerpo) + 1)
        if faltan_col > 0:
            h.add_cols(faltan_col)
        if faltan_ren > 0:
            h.add_rows(faltan_ren)
        h.clear()
        h.update(values=[enc] + cuerpo, range_name="A1", value_input_option="RAW")


def abrir(credenciales, sheet_id):
    """Conecta con la hoja. Lanza excepción si no se puede; quien llama decide
    qué hacer con eso. gspread se importa aquí adentro para que la app corra
    igual aunque el paquete no esté instalado."""
    import gspread
    from google.oauth2.service_account import Credentials

    alcance = ["https://www.googleapis.com/auth/spreadsheets"]
    cred = Credentials.from_service_account_info(dict(credenciales),
                                                 scopes=alcance)
    cliente = gspread.authorize(cred)
    # Sin límite, una respuesta lenta de Google congelaría la mesa. Con 15 s,
    # si no contesta se marca el aviso y el operador sigue trabajando.
    cliente.set_timeout(15)
    return Enlace(cliente.open_by_key(sheet_id))

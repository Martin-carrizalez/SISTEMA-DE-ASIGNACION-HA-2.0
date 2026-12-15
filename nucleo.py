# -*- coding: utf-8 -*-
"""
nucleo.py — lectura de los dos archivos del proceso y reglas de cupo.

Aquí no se importa Streamlit a propósito: esta parte se puede probar sola, sin
levantar la interfaz, que es donde se escondió el error del arranque.

QUÉ SE ARREGLÓ, Y POR QUÉ ESTABA MAL
    La prelación ya viene ordenada en el archivo que genera el módulo de
    dictaminación (columna "Lugar"). La versión anterior la volvía a ordenar
    por categoría —Titular C, luego B, luego A— y después por puntaje; como el
    lugar 1 es Titular B, los siete Titular C se le brincaban encima y el
    selector lo mostraba en la posición 8.
    Ahora el archivo manda: si trae "Lugar", ese es el orden y no se recalcula
    nada. Si "Lugar" viene incompleto o no viene, manda el orden de los
    renglones del archivo. Nunca por puntaje ni por categoría.
"""

import io
import re
import unicodedata

import pandas as pd

# ---------------------------------------------------------------------------
# Reglas del concurso
# ---------------------------------------------------------------------------

TOPE_PROCESO = 15      # máximo de horas que un asesor puede tomar en este concurso
TOPE_TOTAL = 48        # máximo de horas que puede tener un empleado en total

VACIOS = ("", "nan", "none", "n/a", "na", "#n/a", "-", "--", "s/d", "sd",
          "sin dato", "null")

# Columnas de la prelación que son números y que pueden venir vacías.
# «29/05/2026», «2026-05-29 00:00:00», «29-05-26»: una fecha donde va un número.
PARECE_FECHA = re.compile(r"^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}")

NUMERICAS = ("lugar", "horas_actuales", "horas_solicitadas", "puntaje",
             "anios_lic", "anios_mae", "anios_doc")

# De menor a mayor. El orden decide hasta qué categoría alcanza cada quien.
CATEGORIAS = ["ASOCIADO A", "ASOCIADO B", "ASOCIADO C",
              "TITULAR A", "TITULAR B", "TITULAR C"]

# PERFIL DE FORMACIÓN ACADÉMICA — artículo 13, verificado contra el
# ACUERDO SNTE-47 (hojas 2 a 5), categorías Asociado y Titular.
#   Años de titulado que se piden por grado para poder TENER horas de cada
#   categoría. Son requisitos ALTERNATIVOS: basta cumplir uno de los renglones.
#   Un 0 significa "poseer el grado", sin años de antigüedad.
#   El artículo no distingue si el grado es en educación o en otra área: dice
#   "el título en alguna carrera profesional a nivel de licenciatura", "el grado
#   de maestro", "el grado de doctor". Por eso son tres renglones y no seis.
#   Asociado A y B no traen renglón de doctorado en el texto del Acuerdo; se
#   deja tal cual está escrito y no se "completa" por lógica.
#   El mismo artículo deja la vía de licenciatura como formación EQUIVALENTE,
#   que opera en segunda instancia. Eso NO se programa: el orden de asignación
#   es el del archivo de prelación y esta tabla solo dispara una alerta.
PERFIL = {
    "ASOCIADO A": {"maestria": 0, "licenciatura": 3},
    "ASOCIADO B": {"maestria": 1, "licenciatura": 5},
    "ASOCIADO C": {"doctorado": 0, "maestria": 3, "licenciatura": 7},
    "TITULAR A":  {"doctorado": 1, "maestria": 5, "licenciatura": 9},
    "TITULAR B":  {"doctorado": 1, "maestria": 7, "licenciatura": 11},
    "TITULAR C":  {"doctorado": 3, "maestria": 9, "licenciatura": 14},
}

# La tabla NO reordena la prelación: el orden es el del archivo. El perfil solo
# sirve para avisarle al operador cuando va a asignar horas de una categoría a
# quien no cubre el perfil. La decisión sigue siendo de la Comisión.
GRADOS = ("doctorado", "maestria", "licenciatura")

ETIQUETA_GRADO = {"doctorado": "doctorado", "maestria": "maestría",
                  "licenciatura": "licenciatura"}


def vacio(v):
    """True si la celda no trae dato.

    Hay que preguntarlo así y no con 'is None': al armar el DataFrame, pandas
    convierte los None de una columna numérica en NaN, y NaN no es None. Ese
    detalle es el que hace que un cálculo salga 'nan' en pantalla.
    """
    return v is None or (isinstance(v, float) and v != v)


def limpiar(v):
    """Texto de una celda, sin dobles espacios y con los 's/d' como vacío."""
    if v is None:
        return ""
    t = re.sub(r"\s+", " ", str(v)).strip()
    return "" if t.lower() in VACIOS else t


def numero(v, por_defecto=None):
    """Número de una celda. Vacío, 's/d' o texto cuentan como sin dato."""
    t = limpiar(v).replace(",", "")
    if t == "":
        return por_defecto
    try:
        return float(t)
    except ValueError:
        return por_defecto


def horas_de_categorias(texto):
    """Suma las horas que aparecen en 'Categorías que ostenta'.

    'Titular A 12 · Titular B 3' -> 15.0 ;  '' -> 0.0 (no ostenta nada).
    Sirve de respaldo cuando 'Horas actuales' viene vacío en el archivo.
    """
    t = limpiar(texto)
    if t == "":
        return 0.0
    return float(sum(float(n) for n in re.findall(r"\d+(?:\.\d+)?", t)))


def categorias_de(texto):
    """Desglosa 'Categorías que ostenta' en (categoría, horas).

    'Titular B 13 · Titular C 2' -> [('TITULAR B', 13.0), ('TITULAR C', 2.0)]
    'Titular A 9' -> [('TITULAR A', 9.0)] ;  '' -> []
    """
    return [(re.sub(r"\s+", " ", c).strip().upper(), float(h))
            for c, h in re.findall(r"([^\d·,;]+?)\s*(\d+(?:\.\d+)?)", limpiar(texto))
            if c.strip()]


def enlistar(xs, union="y"):
    xs = [x for x in xs if x]
    if not xs:
        return ""
    if len(xs) == 1:
        return xs[0]
    return ", ".join(xs[:-1]) + " %s " % union + xs[-1]


def entero(v, por_defecto=0):
    """Para pintar en pantalla: 15.0 -> '15' y el vacío -> por_defecto."""
    return por_defecto if vacio(v) else int(v)


# ---------------------------------------------------------------------------
# Lectura de archivos: los módulos exportan .xlsx o .csv, se aceptan ambos
# ---------------------------------------------------------------------------

def _normaliza(nombre):
    """'R.F.C.' -> 'r f c' ; 'Categoría mayor' -> 'categoria mayor'.

    Quita acentos, puntos y guiones para reconocer la columna aunque cambie
    la forma de escribirla entre un módulo y otro.
    """
    # El CSV de la prelación empieza con un BOM invisible (\ufeff); al
    # importarlo a Google se queda pegado a «Lugar» y la columna no se
    # reconocía. Se quitan ese y los demás caracteres invisibles.
    t = re.sub("[\ufeff\u200b\u200c\u200d\u2060\xa0]", " ", str(nombre))
    t = unicodedata.normalize("NFKD", t)
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = t.lower().replace(".", " ").replace("_", " ").replace("-", " ")
    return re.sub(r"\s+", " ", t).strip()


def columna(df, *alias, **kw):
    """Nombre real de la primera columna que coincida con alguno de los alias.

    Primero busca coincidencia exacta con todos los alias y solo después por
    prefijo; así 'Categoría mayor' gana sobre 'Categorías que ostenta' cuando
    se pide la categoría, sin importar el orden de las columnas.
    """
    excluir = {c for c in (kw.get("excluir") or ()) if c}
    mapa = {_normaliza(c): c for c in df.columns if c not in excluir}
    for a in alias:
        if a in mapa:
            return mapa[a]
    for a in alias:
        for k, real in mapa.items():
            if k.startswith(a):
                return real
    return None


def _texto_de(df, *alias, **kw):
    """Columna de texto ya limpia; si el archivo no la trae, devuelve vacíos."""
    col = columna(df, *alias, **kw)
    if col is None:
        return pd.Series([""] * len(df), index=df.index)
    return df[col].map(limpiar)


def _leer_csv(contenido):
    for codigo in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            # sep=None deja que pandas detecte si el separador es coma o punto y coma
            return pd.read_csv(io.BytesIO(contenido), encoding=codigo,
                               sep=None, engine="python")
        except Exception:
            continue
    raise ValueError("No pude leer el archivo: no parece ni Excel ni CSV.")


def leer_tabla(contenido, nombre=""):
    """Lee .xlsx o .csv. La extensión solo decide por dónde empezar: si falla se
    intenta el otro formato, para que un archivo mal nombrado no detenga todo."""
    ext = (nombre or "").lower().rsplit(".", 1)[-1]
    orden = ((_leer_csv, pd.read_excel) if ext in ("csv", "txt")
             else (pd.read_excel, _leer_csv))
    for leer in orden:
        try:
            df = leer(io.BytesIO(contenido)) if leer is pd.read_excel else leer(contenido)
            if len(df.columns):
                return df
        except Exception:
            continue
    raise ValueError("No pude leer el archivo: no parece ni Excel ni CSV.")


# ---------------------------------------------------------------------------
# Vacancia
# ---------------------------------------------------------------------------

def cargar_vacancia(contenido, nombre, anio, formato_folio=""):
    """Las columnas originales no se tocan, para que el Excel de vacancia libre
    salga con los mismos encabezados del archivo de origen. Lo que la app
    necesita se agrega en columnas auxiliares que empiezan con '_'."""
    df = leer_tabla(contenido, nombre)
    df.columns = [str(c).strip() for c in df.columns]
    for c in df.columns:
        df[c] = df[c].map(limpiar)

    c_conv = columna(df, "convocatoria", "folio de convocatoria", "folio")
    c_clave = columna(df, "clave", "clave presupuestal", "clave de la plaza")
    c_hrs = columna(df, "hrs", "horas", "horas de la clave", "horas vacantes")
    c_cat = columna(df, "categoria", "categoria de la clave", excluir=[c_clave])

    faltan = [etq for etq, col in (("CONVOCATORIA", c_conv), ("Clave", c_clave),
                                   ("hrs", c_hrs), ("Categoria", c_cat))
              if col is None]
    if faltan:
        raise ValueError("Al archivo de vacancia le faltan columnas: %s.\n"
                         "El archivo trae estas: %s"
                         % (", ".join(faltan), ", ".join(map(str, df.columns))))

    # El autorrelleno de Excel arrastró el año de algunos folios (/2027, /2028…).
    df["_folio_origen"] = df[c_conv]
    df[c_conv] = df[c_conv].str.replace(r"/\d{4}$", "/" + str(anio), regex=True)
    if formato_folio:
        def reformar(f):
            m = re.search(r"[A-Za-z]+-(\d+)", f)
            return formato_folio.format(n=m.group(1), anio=anio) if m else f
        df[c_conv] = df[c_conv].map(reformar)

    df["_conv"] = df[c_conv]
    df["_clave"] = df[c_clave]
    df["_cat"] = df[c_cat]
    df["_hrs"] = df[c_hrs].map(lambda v: int(numero(v, 0)))
    df["_hrs_col"] = c_hrs          # cómo se llama esa columna en el archivo original
    # Identificador de cada clave que NO depende de la posición del renglón.
    # Con la vacancia en un Sheet que cualquiera puede editar, insertar o mover
    # un renglón es fácil; si el identificador fuera la posición (como antes,
    # C000, C001…), al reanudar las asignaciones guardadas apuntarían a otra
    # clave y la app calcularía mal las horas libres. Se usa el folio tal como
    # viene en el archivo (antes de corregir el año) más la clave, y un número
    # por si esa misma clave aparece dos veces en la misma convocatoria.
    vistos, ids = {}, []
    for folio, clave in zip(df["_folio_origen"], df[c_clave]):
        base = "%s|%s" % (folio, clave)
        vistos[base] = vistos.get(base, 0) + 1
        ids.append("%s|%d" % (base, vistos[base]))
    df["_id"] = ids

    # Datos de la vacante que piden los dictámenes. Si el archivo no los trae,
    # quedan en blanco y el marcador se nota en el Word.
    df["_sustituido"] = _texto_de(df, "sustituido", "nombre del sustituido", "vacante de")
    df["_motivo"] = _texto_de(df, "motivo baja", "motivo de baja", "motivo")
    df["_rfc_sust"] = _texto_de(df, "rfc", "r f c")
    df["_escuela"] = _texto_de(df, "escuela", "centro de trabajo", "plantel")
    df["_cct"] = _texto_de(df, "cct", "clave del centro de trabajo")
    return df


# ---------------------------------------------------------------------------
# Prelación
# ---------------------------------------------------------------------------

def cargar_prelacion(contenido, nombre=""):
    df = leer_tabla(contenido, nombre)
    df.columns = [str(c).strip() for c in df.columns]

    c_nom = columna(df, "nombre", "nombre del participante", "participante", "asesor")
    if c_nom is None:
        raise ValueError("Al archivo de prelación le falta la columna de nombre.\n"
                         "El archivo trae estas: %s" % ", ".join(map(str, df.columns)))

    c_lugar = columna(df, "lugar", "prelacion", "lugar de prelacion", "#")
    c_rfc = columna(df, "rfc", "r f c")
    c_folio = columna(df, "folio")
    c_exp = columna(df, "no exp", "num exp", "numero de expediente", "expediente",
                    excluir=[columna(df, "expediente valorado")])
    c_cat = columna(df, "categoria mayor", "puesto", "categoria con mayor", "categoria")
    c_ost = columna(df, "categorias que ostenta", "categorias", excluir=[c_cat])
    c_act = columna(df, "horas actuales", "horas asesor", "horas de base", "horas que tiene")
    c_sol = columna(df, "horas solicitadas", "horas que solicita", "horas pedidas")
    c_pun = columna(df, "puntaje", "puntaje total", "total")
    c_plaza = columna(df, "plaza", "clave actual", "clave presupuestal")
    # Años de titulado por grado: con esto se revisa el artículo 13.
    c_lic = columna(df, "anos de licenciatura", "anos licenciatura", "anos de lic")
    c_mae = columna(df, "anos de maestria", "anos maestria", "anos de mae")
    c_doc = columna(df, "anos de doctorado", "anos doctorado", "anos de doc")
    c_tit = columna(df, "titulos y anos", "titulos")

    gente, fechas = [], []
    for i, (_, r) in enumerate(df.iterrows()):
        nom = limpiar(r.get(c_nom))
        if not nom:
            continue
        # Google Sheets, según la configuración regional de la hoja, convierte
        # un 29.5 pegado o importado de CSV en la fecha 29/05. Ese dato ya no
        # es confiable: no se usa y se avisa quién y en qué columna.
        for col in (c_pun, c_act, c_sol, c_lic, c_mae, c_doc, c_lugar):
            if col and PARECE_FECHA.match(limpiar(r.get(col))):
                fechas.append("%s de %s (%s)" % (col, nom, limpiar(r.get(col))[:10]))

        ostenta = limpiar(r.get(c_ost)) if c_ost else ""
        actuales = numero(r.get(c_act)) if c_act else None
        derivado = False
        if actuales is None and c_ost is not None:
            # Respaldo: las horas salen de 'Categorías que ostenta'. Si esa
            # columna viene vacía es porque no ostenta categoría: 0 horas.
            actuales = horas_de_categorias(ostenta)
            derivado = True

        gente.append({
            "rfc": (limpiar(r.get(c_rfc)) if c_rfc else "")
                   or (limpiar(r.get(c_folio)) if c_folio else "")
                   or "P%03d" % i,
            "nombre": nom,
            "lugar": numero(r.get(c_lugar)) if c_lugar else None,
            "folio": limpiar(r.get(c_folio)) if c_folio else "",
            "expediente": limpiar(r.get(c_exp)) if c_exp else "",
            "categoria": limpiar(r.get(c_cat)) if c_cat else "",
            "ostenta": ostenta,
            "horas_actuales": actuales,
            "horas_derivadas": derivado,
            "horas_solicitadas": numero(r.get(c_sol)) if c_sol else None,
            "puntaje": numero(r.get(c_pun)) if c_pun else None,
            "plaza": limpiar(r.get(c_plaza)) if c_plaza else "",
            # Vacío = no acreditó ese grado. 0 = titulado este año.
            "anios_lic": numero(r.get(c_lic)) if c_lic else None,
            "anios_mae": numero(r.get(c_mae)) if c_mae else None,
            "anios_doc": numero(r.get(c_doc)) if c_doc else None,
            "titulos": limpiar(r.get(c_tit)) if c_tit else "",
            "con_grados": bool(c_lic or c_mae or c_doc),
            "con_puntaje": bool(c_pun),
            "_fila": i,               # posición en el archivo / pestaña
        })

    if not gente:
        raise ValueError("El archivo de prelación no trae ningún renglón con nombre.")

    p = pd.DataFrame(gente)
    # Se fuerzan a object para que lo que venía vacío siga siendo None y no NaN.
    for c in NUMERICAS:
        p[c] = pd.Series([None if vacio(v) else float(v) for v in p[c]],
                         index=p.index, dtype=object)

    # EL ORDEN. Manda el archivo, nunca el puntaje (un puntaje que Google volvió
    # fecha valía 46171 y se iba hasta arriba).
    # · 'Lugar' completo y sin repetidos: ese es el orden, tal cual.
    # · 'Lugar' con huecos o repetidos: los que sí traen lugar van en su lugar,
    #   los que no, al final, y entre iguales manda el renglón del archivo.
    # · Sin columna 'Lugar': el orden de los renglones del archivo.
    avisos = []
    validos = [l for l in p["lugar"] if not vacio(l)]
    repetidos = sorted({int(l) for l in validos if validos.count(l) > 1})
    sin_lugar = [n for n, l in zip(p["nombre"], p["lugar"]) if vacio(l)]
    del_archivo = c_lugar is not None and not sin_lugar and not repetidos
    if c_lugar is not None and sin_lugar:
        avisos.append("Sin número en «Lugar» (quedaron al final de la lista): "
                      + "; ".join(sin_lugar[:8]) + ("…" if len(sin_lugar) > 8 else ""))
    if repetidos:
        avisos.append("Lugar repetido: " + ", ".join(map(str, repetidos[:8])))
    if fechas:
        avisos.append("Google convirtió en fecha estos datos y no se usan: "
                      + "; ".join(fechas[:8]) + ("…" if len(fechas) > 8 else ""))

    p["_lugar"] = [float(l) if not vacio(l) else float("inf") for l in p["lugar"]]
    p = (p.sort_values(["_lugar", "_fila"]) if c_lugar is not None
         else p.sort_values("_fila")).drop(columns=["_lugar", "_fila"])

    p = p.reset_index(drop=True)
    p["orden_del_archivo"] = del_archivo
    p["prelacion"] = [int(l) if del_archivo else i + 1
                      for i, l in enumerate(p["lugar"])]
    # Viaja con la tabla (también por la caché de Streamlit) para mostrarse.
    p.attrs["avisos"] = avisos
    return p


# ---------------------------------------------------------------------------
# Formación académica: qué categoría de horas puede recibir cada asesor
# ---------------------------------------------------------------------------

def categoria_normal(texto):
    """'HORAS DE TITULAR C' o 'Titular C' -> 'TITULAR C'."""
    t = _normaliza(texto).upper().replace("HORAS DE ", "").strip()
    return t


def anios_por_grado(persona, capturas=None):
    """Lo capturado a mano en la app gana sobre lo que trae el archivo. Un
    valor guardado como None significa 'no acreditó ese grado', que no es lo
    mismo que 0 años: 0 es 'posee el grado, titulado este año'."""
    cap = (capturas or {}).get(persona["rfc"], {})
    return {"licenciatura": cap.get("anios_lic", persona["anios_lic"]),
            "maestria": cap.get("anios_mae", persona["anios_mae"]),
            "doctorado": cap.get("anios_doc", persona["anios_doc"])}


def requisito_legible(categoria):
    req = PERFIL.get(categoria_normal(categoria))
    if not req:
        return ""
    partes = []
    for g in GRADOS:
        if g in req:
            partes.append("%s%s" % (ETIQUETA_GRADO[g],
                                    " con %d año(s)" % req[g] if req[g] else " (poseer el grado)"))
    return enlistar(partes, union="o")       # son alternativos: basta uno


def trae_legible(persona, capturas=None):
    partes = []
    for g in ("licenciatura", "maestria", "doctorado"):
        v = anios_por_grado(persona, capturas)[g]
        if not vacio(v):
            partes.append("%s %d año(s)" % (ETIQUETA_GRADO[g], int(v)))
    return enlistar(partes) or "sin grados acreditados en el archivo"


def cumple_formacion(persona, categoria, capturas=None):
    """¿Cubre el perfil de formación académica para esta categoría de horas?

    Devuelve (estado, texto) y NO decide nada: con esto la app pinta la alerta
    y el operador resuelve.
      "cumple" cubre alguno de los tres renglones del artículo 13
      "no"     no cubre ninguno -> alerta
      "falta"  el archivo no trae sus años de titulación -> no se puede revisar
      "?"      la categoría de la clave no está en la tabla del artículo 13

    OJO: esto cubre el requisito 1 del artículo 13, Formación Académica, y nada
    más. El mismo artículo pide además años de experiencia docente y desempeño
    previo en la categoría anterior; esos datos no vienen en el archivo de
    prelación y los verifica la Comisión.
    """
    cat = categoria_normal(categoria)
    req = PERFIL.get(cat)
    if req is None:
        return "?", "La categoría «%s» no aparece en la tabla del artículo 13." % categoria

    anios = anios_por_grado(persona, capturas)
    if all(vacio(v) for v in anios.values()):
        return "falta", ("No hay años de titulación para revisar el perfil del "
                         "artículo 13: el archivo de prelación no los trae y "
                         "todavía no se capturan en la pestaña Datos.")

    # Requisitos alternativos: basta cumplir uno de los tres renglones.
    for g in GRADOS:
        if g in req and not vacio(anios[g]) and anios[g] >= req[g]:
            return "cumple", ("Posee el grado de %s." % ETIQUETA_GRADO[g] if not req[g]
                              else "Cumple con %s de %d año(s)." % (ETIQUETA_GRADO[g],
                                                                    int(anios[g])))

    return "no", ("Para %s el artículo 13 pide %s. Trae %s."
                  % (cat, requisito_legible(cat), trae_legible(persona, capturas)))


def alcanza_hasta(persona, capturas=None):
    """La categoría más alta cuyo perfil cubre la persona. Es informativo: se
    muestra en la pestaña de prelación, no altera el orden ni bloquea nada."""
    tope = ""
    for cat in CATEGORIAS:
        if cumple_formacion(persona, cat, capturas)[0] == "cumple":
            tope = cat
    return tope


# ---------------------------------------------------------------------------
# Cupo: cuántas horas puede tomar todavía un asesor
# ---------------------------------------------------------------------------

def datos_efectivos(persona, capturas=None, renuncias=None):
    """Lo capturado a mano en la app gana sobre lo que trae el archivo."""
    cap = (capturas or {}).get(persona["rfc"], {})
    actuales = cap.get("actuales", persona["horas_actuales"])
    solicitadas = cap.get("solicitadas", persona["horas_solicitadas"])
    renuncia = persona["rfc"] in (renuncias or set())
    if renuncia:
        # Al renunciar a otras áreas conserva solo las horas que se capturaron.
        actuales = cap.get("conserva", actuales)
    return actuales, solicitadas, renuncia


def cupo_de(persona, capturas=None, renuncias=None, asignado=0):
    """Devuelve (cupo, nota). El cupo es el menor de tres techos:
         · el tope del proceso (15 horas)
         · lo que la persona solicitó en su expediente
         · lo que le falta para llegar a 48 horas en total
       menos lo que ya se le asignó en este concurso.
    """
    actuales, solicitadas, renuncia = datos_efectivos(persona, capturas, renuncias)

    faltan = []
    if vacio(actuales):
        actuales = 0.0
        faltan.append("sus horas actuales")
    if vacio(solicitadas):
        solicitadas = float(TOPE_PROCESO)
        faltan.append("cuántas horas solicitó")

    if actuales >= TOPE_TOTAL and not renuncia:
        return 0, ("Ya tiene %d horas. Puede renunciar a las de otras áreas "
                   "para incrementar." % TOPE_TOTAL)

    cupo = int(min(TOPE_PROCESO, solicitadas, TOPE_TOTAL - actuales)) - int(asignado)

    if faltan:
        return max(0, cupo), "Falta capturar " + enlistar(faltan)
    if cupo <= 0:
        if asignado > 0:
            return 0, "Ya tomó las %d horas que podía en este concurso" % int(asignado)
        if solicitadas <= 0:
            return 0, "No solicitó horas"
        return 0, "Sin cupo"
    return cupo, ""


def tope_48_lo_limita(persona, capturas=None, renuncias=None):
    """True si el tope de 48 horas le impide llegar a las 15 del proceso.

    Con esto se arma la lista de quién puede renunciar a horas de otras áreas:
    son los que traen tantas horas que ya no les caben las 15, aunque en su
    solicitud hayan pedido menos justo por eso.
    """
    actuales, _, _ = datos_efectivos(persona, capturas, renuncias)
    if vacio(actuales):
        return False
    return TOPE_TOTAL - actuales < TOPE_PROCESO


# ---------------------------------------------------------------------------
# Reanudar: que lo guardado apunte a las claves de la vacancia de hoy
# ---------------------------------------------------------------------------

_POSICIONAL = re.compile(r"^C(\d{3,})$")


def reconciliar(mesa, vac):
    """Ajusta, en su lugar, lo guardado de una mesa a la vacancia cargada.

    Cubre tres casos que al reanudar harían calcular mal en silencio:
      · un respaldo de la versión anterior, cuyos identificadores eran la
        posición del renglón (C000, C001…);
      · una vacancia a la que se le insertaron, borraron o movieron renglones;
      · un cambio de año o de formato de folio entre una sesión y otra.

    Cada asignación guarda el texto de su convocatoria y su clave, así que se
    puede volver a encontrar. Lo que no se encuentra se devuelve como
    "huérfano" para que la app lo diga en pantalla.

    Los "pasados por alto" no guardan texto, solo el identificador. Si son del
    formato viejo, se traducen por posición SOLO cuando todas las asignaciones
    viejas confirmaron que la vacancia no se movió; si no, se descartan: es
    preferible que alguien vuelva a aparecer en su turno a que se le salte por
    error, que sería brincarse la prelación.
    """
    ids = set(vac["_id"])
    renglones = list(zip(vac["_id"], vac["_conv"], vac["_clave"]))
    por_texto = {}
    for _id, conv, clave in renglones:
        por_texto.setdefault((conv, clave), []).append(_id)

    huerfanas = []
    posicion_confiable = True
    for a in mesa.get("asignaciones", []):
        actual = a.get("id_clave")
        if actual in ids:
            continue
        m = _POSICIONAL.match(str(actual or ""))
        if m:
            i = int(m.group(1))
            if (i < len(renglones) and renglones[i][1] == a.get("convocatoria")
                    and renglones[i][2] == a.get("clave")):
                a["id_clave"] = renglones[i][0]
                continue
            posicion_confiable = False
        candidatos = por_texto.get((a.get("convocatoria"), a.get("clave")), [])
        if candidatos:
            a["id_clave"] = candidatos[0]
        else:
            huerfanas.append(a)

    saltados = mesa.get("saltados", {})
    for k in list(saltados):
        if k in ids:
            continue
        m = _POSICIONAL.match(str(k))
        lista = saltados.pop(k)
        if m and posicion_confiable and int(m.group(1)) < len(renglones):
            saltados.setdefault(renglones[int(m.group(1))][0], []).extend(lista)
    return huerfanas

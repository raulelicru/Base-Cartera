"""Lógica de generación de la Base de Gestión por Campaña de Trabajo.

Implementa la especificación técnica "Generación Automática de Base de Cartera
por Campaña de Trabajo". Este módulo no depende de Streamlit para poder
probarse y reutilizarse de forma independiente.
"""

from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# Constantes
# --------------------------------------------------------------------------

COLUMNAS_SALIDA = [
    "ZONA",
    "REGION",
    "RUTA",
    "DIVISION",
    "ID COBRADOR",
    "NoDama",
    "Direccion",
    "Direccion Calle",
    "Colonia",
    "Municipio / Poblacion",
    "Cp",
    "Estado",
    "Zona (Urbano/Rural)",
    "Referencia",
    "AnioSaldo",
    "CampaniaSaldo",
    "DigitoVerificador",
    "Concatenado",
    "Fecha de cierre",
    "Morosidad",
    "Campaña de trabajo",
    "Referencia de Pago",
]

COLUMNAS_BASE = COLUMNAS_SALIDA + ["requiere_revision", "motivo_revision", "_fila_excel"]

COLUMNAS_CARTERA = [
    "ZONA",
    "NoDama",
    "Direccion",
    "Referencia",
    "AnioSaldo",
    "CampaniaSaldo",
    "DigitoVerificador",
]

RE_CP = re.compile(r"CP\s*(\d{1,5})\s*$", re.IGNORECASE)
RE_CP_FINAL = re.compile(r"\s*CP\s*\d*\s*$", re.IGNORECASE)
PALABRAS_CLAVE = ("No", "Mza", "Int", "Lt")
RE_CLAVE = re.compile(r"\b(No|Mza|Int|Lt)\b\.?", re.IGNORECASE)
RE_TOKEN = re.compile(r"\s*([0-9A-Za-zÀ-ÿ]+(?:[-/][0-9A-Za-zÀ-ÿ]+)*)")

REGLAS_TIPO_ASENTAMIENTO = {
    "fraccionamiento": "Urbano",
    "colonia": "Urbano",
    "unidad habitacional": "Urbano",
    "condominio": "Urbano",
    "rancheria": "Rural",
    "rancho": "Rural",
    "ejido": "Rural",
    "congregacion": "Rural",
    "pueblo": "Semiurbano",
    "barrio": "Semiurbano",
}
ZONAS_VALIDAS = {"urbano": "Urbano", "semiurbano": "Semiurbano", "rural": "Rural"}


# --------------------------------------------------------------------------
# Utilidades
# --------------------------------------------------------------------------


def normalizar_texto(valor) -> str:
    """Minúsculas, sin acentos, sin puntuación y con espacios simples."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"[^0-9a-zA-Z]+", " ", texto.lower())
    return re.sub(r"\s+", " ", texto).strip()


def es_vacio(valor) -> bool:
    if valor is None:
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    return isinstance(valor, str) and valor.strip() == ""


def clave(valor) -> str | None:
    """Normaliza un valor para usarlo como llave de cruce (12, 12.0, '12' → '12')."""
    if es_vacio(valor):
        return None
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, (int,)):
        return str(valor)
    if isinstance(valor, float):
        return str(int(valor)) if valor.is_integer() else str(valor)
    texto = re.sub(r"\s+", " ", str(valor)).strip().upper()
    if re.fullmatch(r"-?\d+\.0+", texto):
        texto = texto.split(".")[0]
    return texto or None


def valor_limpio(valor):
    """Convierte floats enteros en int y NaN en None para la salida."""
    if es_vacio(valor):
        return None
    if isinstance(valor, float) and valor.is_integer():
        return int(valor)
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime()
    return valor


def texto_llave(valor) -> str:
    """Representación en texto para concatenados (7601974.0 → '7601974')."""
    v = valor_limpio(valor)
    return "" if v is None else str(v).strip()


def inferir_campania(nombre_archivo: str | None) -> int | None:
    """'Cartera_Campaña_19.xlsx' → 19."""
    if not nombre_archivo:
        return None
    base = normalizar_texto(re.sub(r"\.[^.]+$", "", nombre_archivo))
    m = re.search(r"campana\s*(\d+)", base)
    if m:
        return int(m.group(1))
    numeros = re.findall(r"\d+", base)
    return int(numeros[-1]) if numeros else None


# --------------------------------------------------------------------------
# 4.1 Código postal
# --------------------------------------------------------------------------


def extraer_cp(direccion) -> str | None:
    if es_vacio(direccion):
        return None
    m = RE_CP.search(str(direccion).strip())
    if not m:
        return None
    cp = m.group(1).zfill(5)
    return None if cp == "00000" else cp


# --------------------------------------------------------------------------
# 4.3 / 4.4 Segmentación de la dirección
# --------------------------------------------------------------------------


@dataclass
class DireccionSegmentada:
    vialidad: str = ""
    no: str = ""
    interior: str = ""
    mza: str = ""
    lt: str = ""
    colonia: str = ""

    def direccion_calle(self) -> str:
        """Dirección calle en MAYÚSCULAS, ej. 'TULE NO. 79 INTERIOR B MZ 3 L- 12'."""
        partes = []
        if self.vialidad:
            partes.append(self.vialidad)
        if self.no:
            partes.append(f"No. {self.no}")
        if self.interior:
            partes.append(f"Interior {self.interior}")
        if self.mza:
            partes.append(f"Mz {self.mza}")
        if self.lt:
            partes.append(f"L- {self.lt}")
        return re.sub(r"\s+", " ", " ".join(partes)).upper()


def segmentar_direccion(direccion) -> DireccionSegmentada:
    """Separa Vialidad, No, Int, Mza, Lt y Colonia (mejor esfuerzo, sin inventar)."""
    seg = DireccionSegmentada()
    if es_vacio(direccion):
        return seg
    texto = RE_CP_FINAL.sub("", str(direccion)).strip()

    primera = RE_CLAVE.search(texto)
    if not primera:
        # Sin palabras clave: no se puede distinguir vialidad de colonia.
        seg.vialidad = re.sub(r"\s+", " ", texto).strip()
        return seg

    seg.vialidad = re.sub(r"\s+", " ", texto[: primera.start()]).strip()
    resto = texto[primera.start():]

    atributos = {"no": "no", "int": "interior", "mza": "mza", "lt": "lt"}
    for palabra in PALABRAS_CLAVE:
        m = re.search(rf"\b{palabra}\b\.?", resto, re.IGNORECASE)
        if not m:
            continue
        token = RE_TOKEN.match(resto, m.end())
        if token:
            setattr(seg, atributos[palabra.lower()], token.group(1))
            resto = resto[: m.start()] + " " + resto[token.end():]
        else:
            resto = resto[: m.start()] + " " + resto[m.end():]

    seg.colonia = re.sub(r"\s+", " ", resto).strip(" ,.-")
    return seg


# --------------------------------------------------------------------------
# Catálogo de códigos postales (SEPOMEX)
# --------------------------------------------------------------------------


def _buscar_columna(columnas, candidatos) -> str | None:
    norm = {normalizar_texto(c): c for c in columnas}
    for cand in candidatos:
        if cand in norm:
            return norm[cand]
    for cand in candidatos:
        for n, original in norm.items():
            if cand in n:
                return original
    return None


def zona_desde_tipo_asentamiento(tipo) -> str | None:
    t = normalizar_texto(tipo)
    if not t:
        return None
    if t in ZONAS_VALIDAS:
        return ZONAS_VALIDAS[t]
    for patron, zona in REGLAS_TIPO_ASENTAMIENTO.items():
        if t == patron or t.startswith(patron + " "):
            return zona
    return None


def _leer_txt_sepomex(contenido: bytes) -> pd.DataFrame:
    texto = None
    for codificacion in ("utf-8", "latin-1"):
        try:
            texto = contenido.decode(codificacion)
            break
        except UnicodeDecodeError:
            continue
    lineas = texto.splitlines()
    inicio = 0
    for i, linea in enumerate(lineas[:20]):
        separadores = max(linea.count("|"), linea.count("\t"), linea.count(","))
        encabezado = normalizar_texto(linea)
        if separadores >= 2 and ("codigo" in encabezado or re.search(r"\bcp\b", encabezado)):
            inicio = i
            break
    separador = "|" if "|" in lineas[inicio] else ("\t" if "\t" in lineas[inicio] else ",")
    return pd.read_csv(
        io.StringIO("\n".join(lineas[inicio:])),
        sep=separador,
        dtype=str,
        keep_default_na=False,
        on_bad_lines="skip",
    )


def _hay_calamine() -> bool:
    import importlib.util

    return importlib.util.find_spec("python_calamine") is not None


def _hojas_excel(contenido: bytes):
    """Genera las filas (listas de valores) de cada hoja. Usa python-calamine (muy rápido, lee
    .xlsx y .xls) si está instalado; si no, openpyxl en modo de sólo lectura."""
    try:
        from python_calamine import CalamineWorkbook
    except ImportError:
        CalamineWorkbook = None
    if CalamineWorkbook is not None:
        wb = CalamineWorkbook.from_filelike(io.BytesIO(contenido))
        for nombre in wb.sheet_names:
            yield iter(wb.get_sheet_by_name(nombre).to_python(skip_empty_area=False))
        return
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            yield ws.iter_rows(values_only=True)
    finally:
        wb.close()


def _leer_excel_sepomex(contenido: bytes) -> pd.DataFrame:
    """Lee el catálogo SEPOMEX en Excel (una hoja por estado, ~150 mil filas) conservando sólo las
    columnas necesarias: mucho más rápido y con menos memoria que pandas.read_excel."""

    buscadas = {
        "cp": ["d codigo", "codigo postal", "cp", "codigo"],
        "mun": ["d mnpio", "municipio", "mnpio", "poblacion"],
        "edo": ["d estado", "estado"],
        "zona": ["d zona", "zona"],
        "tipo": ["d tipo asenta", "tipo asentamiento", "tipo asenta"],
    }
    datos = {k: [] for k in buscadas}
    for filas in _hojas_excel(contenido):
        indices = None
        for fila in filas:
            encabezados = [normalizar_texto(v) for v in fila]
            if not any(e in ("d codigo", "codigo postal", "cp") for e in encabezados):
                continue
            indices = {}
            for k, cands in buscadas.items():
                col = _buscar_columna(encabezados, cands)
                indices[k] = encabezados.index(col) if col is not None else None
            break
        if not indices or indices["cp"] is None:
            continue  # hoja de notas u otra sin catálogo
        for fila in filas:
            if not fila:
                continue
            for k, i in indices.items():
                v = fila[i] if i is not None and i < len(fila) else None
                datos[k].append(None if v == "" else v)
    if not datos["cp"]:
        raise ValueError("No se encontró una columna de código postal en el catálogo.")
    return pd.DataFrame(
        {
            "d_codigo": [None if v is None else str(v).split(".")[0].strip() for v in datos["cp"]],
            "D_mnpio": datos["mun"],
            "d_estado": datos["edo"],
            "d_zona": datos["zona"],
            "d_tipo_asenta": datos["tipo"],
        }
    )


def leer_catalogo_cp(contenido: bytes, nombre: str) -> pd.DataFrame:
    """Lee el catálogo SEPOMEX (TXT, XLS/XLSX con una hoja por estado, CSV o ZIP)
    y lo reduce a una fila por código postal: Cp, Municipio, Estado, Zona."""
    nombre_l = nombre.lower()
    if nombre_l.endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(contenido)) as z:
            internos = [n for n in z.namelist() if re.search(r"\.(txt|csv|xlsx?|)$", n.lower())]
            internos = [n for n in internos if not n.endswith("/")]
            if not internos:
                raise ValueError("El ZIP no contiene un archivo TXT/CSV/XLS del catálogo.")
            return leer_catalogo_cp(z.read(internos[0]), internos[0])

    if nombre_l.endswith((".xlsx", ".xlsm")):
        crudo = _leer_excel_sepomex(contenido)
    elif nombre_l.endswith(".xls") and _hay_calamine():
        crudo = _leer_excel_sepomex(contenido)
    elif nombre_l.endswith(".xls"):
        hojas = pd.read_excel(io.BytesIO(contenido), sheet_name=None, dtype=str)
        partes = [h for n, h in hojas.items() if _buscar_columna(h.columns, ["d codigo", "codigo postal", "cp"])]
        if not partes:
            raise ValueError("No se encontró una columna de código postal en el catálogo.")
        crudo = pd.concat(partes, ignore_index=True)
    else:
        crudo = _leer_txt_sepomex(contenido)

    col_cp = _buscar_columna(crudo.columns, ["d codigo", "codigo postal", "cp", "codigo"])
    col_mun = _buscar_columna(crudo.columns, ["d mnpio", "municipio", "mnpio", "poblacion"])
    col_edo = _buscar_columna(crudo.columns, ["d estado", "estado"])
    col_zona = _buscar_columna(crudo.columns, ["d zona", "zona"])
    col_tipo = _buscar_columna(crudo.columns, ["d tipo asenta", "tipo asentamiento", "tipo asenta"])
    if not col_cp:
        raise ValueError("No se encontró la columna de código postal en el catálogo.")

    def texto(col):
        if not col:
            return pd.Series(None, index=crudo.index, dtype=object)
        serie = crudo[col].astype(object).where(crudo[col].notna(), None)
        return serie.map(lambda v: None if v is None or str(v).strip() == "" else str(v).strip())

    df = pd.DataFrame(
        {
            "Cp": crudo[col_cp].astype(str).str.strip().str.replace(r"\.0+$", "", regex=True),
            "Municipio": texto(col_mun),
            "Estado": texto(col_edo),
            "_zona": texto(col_zona),
            "_tipo": texto(col_tipo),
        }
    )
    df = df[df["Cp"].str.fullmatch(r"\d{1,5}", na=False)].copy()
    df["Cp"] = df["Cp"].str.zfill(5)

    # Zona: la del catálogo (Urbano/Semiurbano/Rural) o, si no viene, inferida del tipo de asentamiento.
    # Se calcula sobre los valores únicos (pocos) en lugar de fila por fila.
    zona_directa = df["_zona"].map({z: ZONAS_VALIDAS.get(normalizar_texto(z)) for z in df["_zona"].dropna().unique()})
    zona_tipo = df["_tipo"].map({t: zona_desde_tipo_asentamiento(t) for t in df["_tipo"].dropna().unique()})
    df["Zona"] = zona_directa.where(zona_directa.notna(), zona_tipo)

    def mas_frecuente(col):
        """Valor más frecuente por CP (vectorizado)."""
        v = df[["Cp", col]].dropna()
        if v.empty:
            return pd.Series(dtype=object, name=col)
        conteo = v.groupby(["Cp", col], sort=False).size().reset_index(name="_n")
        conteo = conteo.sort_values(["Cp", "_n"], ascending=[True, False], kind="stable")
        return conteo.drop_duplicates("Cp").set_index("Cp")[col]

    catalogo = pd.DataFrame(index=pd.Index(sorted(df["Cp"].unique()), name="Cp"))
    for col in ("Municipio", "Estado", "Zona"):
        catalogo[col] = mas_frecuente(col)
    catalogo = catalogo.astype(object).where(catalogo.notna(), None).reset_index()
    return catalogo


CATALOGO_INCLUIDO = Path(__file__).parent / "datos" / "catalogo_cp_sepomex.txt.gz"


def catalogo_cp_incluido() -> pd.DataFrame | None:
    """Catálogo SEPOMEX que viene con la app (una fila por CP: Cp, Municipio, Estado, Zona)."""
    if not CATALOGO_INCLUIDO.exists():
        return None
    df = pd.read_csv(CATALOGO_INCLUIDO, sep="|", dtype=str, keep_default_na=False, compression="gzip")
    df["Cp"] = df["Cp"].str.strip().str.zfill(5)
    df = df.replace({"": None})
    return df[["Cp", "Municipio", "Estado", "Zona"]].drop_duplicates("Cp").reset_index(drop=True)


# --------------------------------------------------------------------------
# Estructura General de Bases
# --------------------------------------------------------------------------


@dataclass
class EstructuraGeneral:
    zonas: pd.DataFrame  # ZONA, REGION, DIVISION, RUTA, ID COBRADOR, _clave
    calendario: pd.DataFrame  # hoja cruda (header=None)
    campanias: pd.DataFrame  # hoja cruda (header=None)
    advertencias: list[str] = field(default_factory=list)
    # ZONA → filas con datos distintos (p. ej. la ruta anterior y la nueva), en el orden de la hoja
    conflictos: dict[str, list[dict]] = field(default_factory=dict)

    def campanias_disponibles(self) -> list[int]:
        """Campañas de trabajo que tienen bloque en ambas hojas."""
        a = set(_bloques(self.calendario))
        b = set(_bloques(self.campanias))
        return sorted(a & b) if a and b else sorted(a | b)

    def tiene_calendario(self, n: int) -> bool:
        return n in _bloques(self.calendario)

    def tiene_morosidad(self, n: int) -> bool:
        return n in _bloques(self.campanias)

    def diagnostico_campania(self, n: int) -> str | None:
        """Explica en qué hoja falta el bloque 'Campaña de Trabajo N' (None si está en ambas)."""
        faltan = []
        for hoja, crudo in (("Calendario de Cierre", self.calendario), ("Campaña de Trabajo", self.campanias)):
            bloques = sorted(_bloques(crudo))
            if n not in bloques:
                ultimo = f"la última es la {bloques[-1]}" if bloques else "no se encontró ninguna"
                faltan.append(f"la hoja **{hoja}** no tiene el bloque 'Campaña de Trabajo {n}' ({ultimo})")
        if not faltan:
            return None
        return (
            f"La Campaña de Trabajo {n} no está en la Estructura General cargada: " + "; ".join(faltan) + ". "
            f"Agregue el bloque 'Campaña de Trabajo {n}' en esa hoja del archivo Estructura_General_de_Bases.xlsx "
            "y vuelva a cargarlo en la barra lateral (Reemplazar Estructura General)."
        )


def _hoja(hojas: dict, nombre: str) -> pd.DataFrame:
    objetivo = normalizar_texto(nombre)
    for n, df in hojas.items():
        if normalizar_texto(n) == objetivo:
            return df
    for n, df in hojas.items():
        if objetivo in normalizar_texto(n):
            return df
    raise ValueError(f"No se encontró la hoja '{nombre}' en el archivo de Estructura General.")


RE_ENCABEZADO_CAMPANIA = re.compile(r"^campana\s*(?:de\s*)?trabajo\s*(?:no\s*|num\s*|n\s*)?(\d+)$")


def _ocurrencias(crudo: pd.DataFrame) -> dict[int, list[tuple[int, int]]]:
    """Todas las celdas con encabezado 'Campaña de Trabajo N' → {N: [(fila, columna), ...]}, en el
    orden de la hoja (acepta variantes como 'CAMPAÑA DE TRABAJO 21', 'Campaña Trabajo 21')."""
    encontrados: dict[int, list[tuple[int, int]]] = {}
    for r in range(len(crudo)):
        for c in range(crudo.shape[1]):
            v = crudo.iat[r, c]
            if not isinstance(v, str):
                continue
            m = RE_ENCABEZADO_CAMPANIA.match(normalizar_texto(v))
            if m:
                encontrados.setdefault(int(m.group(1)), []).append((r, c))
    return encontrados


def _bloques(crudo: pd.DataFrame) -> dict[int, tuple[int, int]]:
    """Primera celda con encabezado 'Campaña de Trabajo N' → {N: (fila, columna)}."""
    return {n: posiciones[0] for n, posiciones in _ocurrencias(crudo).items()}


def _rango_bloque(
    crudo: pd.DataFrame, n: int, hoja: str, posicion: tuple[int, int] | None = None
) -> tuple[int, int, int, int]:
    """(fila del encabezado, columna inicial, columna final exclusiva, fila final exclusiva) del
    bloque N; ``posicion`` elige una de sus apariciones si está más de una vez."""
    ocurrencias = _ocurrencias(crudo)
    if n not in ocurrencias:
        disponibles = ", ".join(str(k) for k in sorted(ocurrencias)) or "ninguna"
        raise ValueError(
            f"No existe el bloque 'Campaña de Trabajo {n}' en la hoja '{hoja}'. "
            f"Campañas disponibles en esa hoja: {disponibles}."
        )
    fila, col = posicion or ocurrencias[n][0]
    todas = [p for lista in ocurrencias.values() for p in lista]
    siguientes = [c for (r, c) in todas if r == fila and c > col]
    fin = min(siguientes) if siguientes else crudo.shape[1]
    # Si hay otro renglón de bloques más abajo en las mismas columnas, los datos terminan ahí
    abajo = [r for (r, c) in todas if r > fila and col <= c < fin]
    fin_fila = min(abajo) if abajo else len(crudo)
    return fila, col, fin, fin_fila


def _fila_subencabezado(crudo, fila, col, fin, palabras) -> int:
    for r in range(fila + 1, min(fila + 4, len(crudo))):
        textos = [normalizar_texto(crudo.iat[r, c]) for c in range(col, fin)]
        if any(any(p in t for p in palabras) for t in textos):
            return r
    return fila + 1


def clave_ruta(valor) -> str | None:
    """Llave para cruzar rutas aunque estén escritas distinto: 1, '01', 'R-01', 'R1', 'Ruta 1',
    'RUTA-01' → '1'. Las rutas con nombre (p. ej. 'CONDOR') se comparan tal cual."""
    k = clave(valor)
    if k is None:
        return None
    m = re.fullmatch(r"(?:RUTA|R)?\s*[-_#:.]?\s*0*(\d+)", k)
    return str(int(m.group(1))) if m else k


@dataclass
class BloqueCalendario:
    """Bloque 'Campaña de Trabajo N' del Calendario de Cierre que se usó, para diagnóstico."""

    celda: str  # celda del encabezado, p. ej. 'BZ1'
    apariciones: int  # cuántas veces está el bloque en la hoja
    col_ruta: str  # encabezado y columna de Ruta, p. ej. 'Ruta (BZ)'
    col_fecha: str  # encabezado y columna de la fecha usada
    tabla: dict  # clave_ruta → fecha de cierre (None si la celda está vacía)
    vista: pd.DataFrame | None = None  # las celdas del bloque tal como están en la hoja (primeros renglones)
    problemas: list = field(default_factory=list)  # fechas sospechosas: textos para mostrar


def _fmt_fecha(v) -> str:
    return v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v)


def _problema_fecha(fecha, inicio) -> str | None:
    """Describe una Fecha Cierre sospechosa (texto, año 1900, muy lejos de la Fecha Inicio) o None."""
    if fecha is None:
        return None
    if not hasattr(fecha, "year"):
        return f"la fecha está escrita como texto ('{fecha}'), no como fecha"
    if fecha.year < 2000:
        return (f"la Fecha Cierre dice {_fmt_fecha(fecha)}: le falta el año (Excel la guardó en 1900; con el "
                "formato d-mmm no se nota)")
    if hasattr(inicio, "year") and inicio.year >= 2000:
        dias = (fecha - inicio).days
        if dias < 0 or dias > 60:
            return (f"la Fecha Cierre {_fmt_fecha(fecha)} está {abs(dias)} días "
                    f"{'antes' if dias < 0 else 'después'} de la Fecha Inicio {_fmt_fecha(inicio)}; "
                    "revise el año")
    return None


def _leer_bloque_calendario(crudo, n, posicion) -> BloqueCalendario:
    from openpyxl.utils import get_column_letter

    fila, col, fin, fin_fila = _rango_bloque(crudo, n, "Calendario de Cierre", posicion)
    sub = _fila_subencabezado(crudo, fila, col, fin, ["ruta", "fecha"])
    nombres = {c: normalizar_texto(crudo.iat[sub, c]) for c in range(col, fin)}

    col_ruta = next((c for c, t in nombres.items() if t == "ruta"), None)
    col_ruta = col_ruta if col_ruta is not None else next((c for c, t in nombres.items() if "ruta" in t), col)
    col_fecha = next((c for c, t in nombres.items() if "cierre" in t), None)
    if col_fecha is None:
        fechas = [c for c, t in nombres.items() if "fecha" in t]
        col_fecha = fechas[-1] if fechas else min(col + 2, fin - 1)

    col_inicio = next((c for c, t in nombres.items() if "inicio" in t and c != col_fecha), None)

    tabla: dict[str, object] = {}
    problemas: list[str] = []
    for r in range(sub + 1, fin_fila):
        ruta = crudo.iat[r, col_ruta]
        k = clave_ruta(ruta)
        if k is None:
            continue
        fecha = valor_limpio(crudo.iat[r, col_fecha])
        inicio = valor_limpio(crudo.iat[r, col_inicio]) if col_inicio is not None else None
        problema = _problema_fecha(fecha, inicio)
        if problema:
            problemas.append(
                f"Ruta {texto_llave(ruta)}, celda {get_column_letter(col_fecha + 1)}{r + 1}: {problema}"
            )
        if tabla.get(k) is not None:
            continue  # si la ruta está repetida, se queda la primera que sí trae fecha
        tabla[k] = fecha

    def etiqueta(c):
        texto = crudo.iat[sub, c]
        return f"{texto if not es_vacio(texto) else '(sin encabezado)'} (columna {get_column_letter(c + 1)})"

    filas_vista = list(range(fila, min(fin_fila, sub + 16)))
    vista = pd.DataFrame(
        [[valor_limpio(crudo.iat[r, c]) for c in range(col, fin)] for r in filas_vista],
        index=[f"Fila {r + 1}" for r in filas_vista],
        columns=[get_column_letter(c + 1) for c in range(col, fin)],
        dtype=object,
    ).map(lambda v: "" if v is None else (v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v)))
    vista = vista.loc[:, (vista != "").any()]  # sin columnas totalmente vacías

    return BloqueCalendario(
        problemas=problemas,
        vista=vista,
        celda=f"{get_column_letter(col + 1)}{fila + 1}",
        apariciones=len(_ocurrencias(crudo).get(n, [])),
        col_ruta=etiqueta(col_ruta),
        col_fecha=etiqueta(col_fecha),
        tabla=tabla,
    )


def bloque_calendario(estructura: EstructuraGeneral, n: int) -> BloqueCalendario:
    """Bloque del Calendario de Cierre para la Campaña de Trabajo N. Si el bloque está más de una
    vez en la hoja (p. ej. el del año anterior y el nuevo), usa el que tiene más fechas; si empatan,
    el último (el que se agregó después)."""
    crudo = estructura.calendario
    posiciones = _ocurrencias(crudo).get(n) or [None]
    mejores = [_leer_bloque_calendario(crudo, n, p) for p in posiciones]
    return max(reversed(mejores), key=lambda b: sum(v is not None for v in b.tabla.values()))


def tabla_calendario(estructura: EstructuraGeneral, n: int) -> dict[str, object]:
    """RUTA (normalizada con clave_ruta) → Fecha Cierre para la Campaña de Trabajo N (sección 4.7)."""
    return bloque_calendario(estructura, n).tabla


def diagnostico_fechas(estructura: EstructuraGeneral, n: int, resultado: "Resultado") -> list[str]:
    """Explica por qué hay filas sin Fecha de cierre: qué bloque se leyó y qué rutas no cruzaron."""
    bloque = bloque_calendario(estructura, n)
    base = resultado.base
    sin_fecha = base[base["Fecha de cierre"].isna() & base["RUTA"].notna()]
    lineas = [
        f"Se leyó el bloque 'Campaña de Trabajo {n}' de la hoja Calendario de Cierre que empieza en la celda "
        f"{bloque.celda}" + (f" (está {bloque.apariciones} veces en la hoja; se usó el que tiene más fechas)."
                             if bloque.apariciones > 1 else "."),
        f"Columna de rutas: {bloque.col_ruta}. Columna de fecha: {bloque.col_fecha}.",
    ]
    con_fecha = sorted(k for k, v in bloque.tabla.items() if v is not None)
    vacias = sorted(k for k, v in bloque.tabla.items() if v is None)
    lineas.append(
        f"El bloque tiene {len(bloque.tabla)} rutas, {len(con_fecha)} con fecha"
        + (f" (ej. {', '.join(con_fecha[:8])})" if con_fecha else "")
        + (f" y {len(vacias)} con la fecha vacía ({', '.join(vacias[:8])})" if vacias else "") + "."
    )
    if len(sin_fecha):
        conteo = sin_fecha["RUTA"].map(clave_ruta).value_counts()
        faltan = [f"{r} ({c:,} cuentas)" for r, c in conteo.head(15).items()]
        lineas.append(
            "Estas rutas sí están en Base de Zonas, pero no tienen Fecha Cierre en ese bloque del Calendario "
            "de Cierre: " + ", ".join(faltan) + ("…" if len(conteo) > 15 else "") + ". Revise que el bloque "
            f"'Campaña de Trabajo {n}' tenga esas rutas en la columna de rutas y su fecha en la columna de fecha."
        )
    return lineas


def tabla_morosidad(estructura: EstructuraGeneral, n: int) -> dict[str, object]:
    """CampaniaSaldo → Mora para la Campaña de Trabajo N (sección 4.8)."""
    crudo = estructura.campanias
    fila, col, fin, fin_fila = _rango_bloque(crudo, n, "Campaña de Trabajo")
    sub = _fila_subencabezado(crudo, fila, col, fin, ["campana", "mora"])
    nombres = {c: normalizar_texto(crudo.iat[sub, c]) for c in range(col, fin)}

    col_camp = next((c for c, t in nombres.items() if "campana" in t), col)
    col_mora = next((c for c, t in nombres.items() if "mora" in t), min(col + 1, fin - 1))

    tabla: dict[str, object] = {}
    for r in range(sub + 1, fin_fila):
        k = clave(crudo.iat[r, col_camp])
        if k is None or k in tabla:
            continue
        tabla[k] = valor_limpio(crudo.iat[r, col_mora])
    return tabla


CAMPANIAS_POR_ANIO = 26


def sugerir_morosidad(estructura: EstructuraGeneral, n: int, campanias_saldo) -> dict[str, object]:
    """Propone la tabla CampaniaSaldo → Mora para la Campaña de Trabajo N cuando la hoja
    'Campaña de Trabajo' no la trae. Toma la última campaña anterior que sí existe (M) y recorre
    su tabla N-M campañas: Mora_N(c) = Mora_M(c - (N-M)), con campañas cíclicas 1..26.
    Es sólo una sugerencia: el usuario debe revisarla y confirmarla en la app."""
    anteriores = [m for m in _bloques(estructura.campanias) if m < n]
    base = tabla_morosidad(estructura, max(anteriores)) if anteriores else {}
    salto = n - max(anteriores) if anteriores else 0
    sugerida: dict[str, object] = {}
    for c in campanias_saldo:
        k = clave(c)
        if k is None or k in sugerida:
            continue
        mora = None
        if base and k.isdigit():
            origen = (int(k) - salto - 1) % CAMPANIAS_POR_ANIO + 1
            mora = base.get(str(origen))
        sugerida[k] = mora
    return dict(sorted(sugerida.items(), key=lambda kv: (len(kv[0]), kv[0])))


COLUMNAS_ZONA = ["REGION", "RUTA", "DIVISION", "ID COBRADOR"]


def _leer_base_zonas(crudo: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, list[dict]]]:
    """Tabla con una fila por ZONA y las zonas repetidas con datos distintos (conflictos)."""
    fila_enc = None
    for r in range(min(15, len(crudo))):
        if "zona" in [normalizar_texto(v) for v in crudo.iloc[r].tolist()]:
            fila_enc = r
            break
    if fila_enc is None:
        raise ValueError("La hoja 'Base de Zonas' no tiene una columna 'ZONA'.")

    encabezados = [str(v) if not es_vacio(v) else f"_col{i}" for i, v in enumerate(crudo.iloc[fila_enc])]
    df = crudo.iloc[fila_enc + 1:].copy()
    df.columns = encabezados

    def col(cands):
        c = _buscar_columna(df.columns, cands)
        if c is None:
            raise ValueError(f"En 'Base de Zonas' falta la columna {cands[0].upper()}.")
        return c

    zonas = pd.DataFrame(
        {
            "ZONA": df[col(["zona"])],
            "REGION": df[col(["region"])],
            "DIVISION": df[col(["division"])],
            "RUTA": df[col(["ruta"])],
            "ID COBRADOR": df[col(["no cobrador", "id cobrador", "cobrador"])],
        }
    )
    zonas["_clave"] = zonas["ZONA"].map(clave)
    zonas = zonas[zonas["_clave"].notna()]
    conflictos: dict[str, list[dict]] = {}
    for k, grupo in zonas[zonas["_clave"].duplicated(keep=False)].groupby("_clave", sort=False):
        distintas = {tuple(clave(f[c]) for c in COLUMNAS_ZONA): f for f in reversed(grupo.to_dict("records"))}
        if len(distintas) > 1:
            conflictos[k] = [{c: valor_limpio(f[c]) for c in COLUMNAS_ZONA} for f in reversed(distintas.values())]
    return zonas.drop_duplicates("_clave", keep="first").reset_index(drop=True), conflictos


def leer_estructura(contenido: bytes) -> EstructuraGeneral:
    hojas = pd.read_excel(io.BytesIO(contenido), sheet_name=None, header=None)
    advertencias: list[str] = []
    zonas, conflictos = _leer_base_zonas(_hoja(hojas, "Base de Zonas"))
    if conflictos:
        nombres = list(conflictos)
        advertencias.append(
            f"'Base de Zonas' tiene {len(nombres)} ZONA(s) repetida(s) con datos distintos: "
            f"{', '.join(nombres[:10])}{'…' if len(nombres) > 10 else ''}. "
            "Deje una sola fila por zona, con la ruta vigente, y vuelva a cargar el archivo."
        )
    return EstructuraGeneral(
        zonas=zonas,
        calendario=_hoja(hojas, "Calendario de Cierre"),
        campanias=_hoja(hojas, "Campaña de Trabajo"),
        advertencias=advertencias,
        conflictos=conflictos,
    )


# --------------------------------------------------------------------------
# Cartera
# --------------------------------------------------------------------------


def elegir_hoja_cartera(nombres: list[str]) -> str:
    """Hoja 'BASE' si existe; si no, la primera."""
    return next((h for h in nombres if normalizar_texto(h) == "base"), nombres[0])


def ubicar_encabezado(filas) -> int:
    """Índice (0-based) de la fila de encabezados: la primera que contiene 'NoDama'."""
    for i, fila in enumerate(filas):
        if i >= 20:
            break
        if any(normalizar_texto(v) == "nodama" for v in fila):
            return i
    return 0


def es_excel_openpyxl(nombre: str) -> bool:
    return nombre.lower().endswith((".xlsx", ".xlsm"))


def leer_cartera(contenido: bytes, nombre: str = "") -> pd.DataFrame:
    """Lee la cartera. La columna '_fila_excel' guarda la fila original de cada cuenta en
    la hoja, para poder devolver después el mismo archivo con las columnas anexadas."""
    if nombre.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(contenido), dtype=object)
        df["_fila_excel"] = None
        return _normalizar_columnas_cartera(df)
    if not es_excel_openpyxl(nombre):  # .xls
        hojas = pd.ExcelFile(io.BytesIO(contenido)).sheet_names
        df = pd.read_excel(io.BytesIO(contenido), sheet_name=elegir_hoja_cartera(hojas), dtype=object)
        df["_fila_excel"] = None
        return _normalizar_columnas_cartera(df)

    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    try:
        ws = wb[elegir_hoja_cartera(wb.sheetnames)]
        filas = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not filas:
        raise ValueError("La hoja de la cartera está vacía.")
    h = ubicar_encabezado(filas)
    encabezados, vistos = [], {}
    for i, v in enumerate(filas[h]):
        nombre_col = str(v).strip() if not es_vacio(v) else f"_col{i + 1}"
        if nombre_col in vistos:
            vistos[nombre_col] += 1
            nombre_col = f"{nombre_col}.{vistos[nombre_col]}"
        else:
            vistos[nombre_col] = 0
        encabezados.append(nombre_col)
    ancho = len(encabezados)
    datos = [list(f[:ancho]) + [None] * (ancho - len(f)) for f in filas[h + 1:]]
    df = pd.DataFrame(datos, columns=encabezados, dtype=object)
    df["_fila_excel"] = list(range(h + 2, h + 2 + len(datos)))
    return _normalizar_columnas_cartera(df)


def _normalizar_columnas_cartera(df: pd.DataFrame) -> pd.DataFrame:
    """Renombra columnas a su nombre canónico sin importar mayúsculas/acentos.
    Si existe 'ZONA' y un duplicado 'Zona', se conserva 'ZONA'."""
    df = df.copy()
    renombres = {}
    usados = set()
    for canon in COLUMNAS_CARTERA:
        objetivo = normalizar_texto(canon)
        candidatas = [c for c in df.columns if normalizar_texto(c) == objetivo and c not in usados]
        if not candidatas:
            continue
        # Preferir coincidencia exacta (p.ej. 'ZONA' sobre 'Zona')
        elegida = canon if canon in candidatas else candidatas[0]
        renombres[elegida] = canon
        usados.update(candidatas)
    df = df.rename(columns=renombres)
    faltantes = [c for c in COLUMNAS_CARTERA if c not in df.columns]
    if faltantes:
        raise ValueError("La cartera no contiene las columnas: " + ", ".join(faltantes))
    df = df[~df[COLUMNAS_CARTERA].map(es_vacio).all(axis=1)]
    return df.reset_index(drop=True)


# --------------------------------------------------------------------------
# Proceso principal
# --------------------------------------------------------------------------


@dataclass
class Resultado:
    base: pd.DataFrame  # COLUMNAS_BASE
    resumen: dict
    advertencias: list[str]


def zonas_en_conflicto(cartera: pd.DataFrame, estructura: EstructuraGeneral) -> list[str]:
    """Zonas de la cartera que están repetidas con datos distintos en 'Base de Zonas'."""
    presentes = set(cartera["ZONA"].map(clave))
    return [z for z in estructura.conflictos if z in presentes]


def generar_base(
    cartera: pd.DataFrame,
    estructura: EstructuraGeneral,
    catalogo_cp: pd.DataFrame | None,
    campania_trabajo: int,
    morosidad_manual: dict | None = None,
    zonas_elegidas: dict[str, dict] | None = None,
) -> Resultado:
    """``morosidad_manual`` (CampaniaSaldo → Mora) sustituye a la tabla de la hoja 'Campaña de
    Trabajo' cuando esa hoja no trae el bloque de la campaña y el usuario la confirma en la app. ``zonas_elegidas`` (ZONA → fila de ``estructura.conflictos``)
    indica qué fila usar en las zonas repetidas con datos distintos; sin ella el cálculo se detiene."""
    advertencias = list(estructura.advertencias)
    zonas_elegidas = zonas_elegidas or {}
    sin_elegir = [z for z in zonas_en_conflicto(cartera, estructura) if z not in zonas_elegidas]
    if sin_elegir:
        raise ValueError(
            "Estas zonas están repetidas con datos distintos en 'Base de Zonas' y falta indicar cuál es la "
            f"vigente: {', '.join(sin_elegir)}."
        )
    bloque_cal = bloque_calendario(estructura, campania_trabajo)
    calendario = bloque_cal.tabla
    if bloque_cal.problemas:
        advertencias.append(
            f"El bloque 'Campaña de Trabajo {campania_trabajo}' del Calendario de Cierre tiene "
            f"{len(bloque_cal.problemas)} fecha(s) sospechosa(s); se usaron tal cual vienen. Corríjalas en el "
            "archivo y vuelva a cargarlo: " + "; ".join(bloque_cal.problemas[:10])
            + ("…" if len(bloque_cal.problemas) > 10 else "")
        )
    if morosidad_manual is not None:
        morosidad = {clave(k): valor_limpio(v) for k, v in morosidad_manual.items() if clave(k) and not es_vacio(v)}
        advertencias.append(
            f"La Morosidad se calculó con la tabla capturada en la app, porque la hoja 'Campaña de Trabajo' "
            f"no tiene el bloque 'Campaña de Trabajo {campania_trabajo}'. Agréguelo a la Estructura General."
        )
    else:
        morosidad = tabla_morosidad(estructura, campania_trabajo)
    zonas = estructura.zonas.set_index("_clave")[COLUMNAS_ZONA].to_dict("index")
    zonas.update(zonas_elegidas)

    cps: dict[str, dict] = {}
    if catalogo_cp is not None and len(catalogo_cp):
        cps = catalogo_cp.set_index("Cp")[["Municipio", "Estado", "Zona"]].to_dict("index")
    else:
        advertencias.append(
            "No hay catálogo de códigos postales cargado: Municipio, Estado y Zona (Urbano/Rural) quedarán vacíos."
        )

    filas = []
    for _, r in cartera.iterrows():
        motivos = []

        # 4.1 / 4.2
        cp = extraer_cp(r["Direccion"])
        info_cp = cps.get(cp) if cp else None
        if not cp:
            motivos.append("CP no identificado")
        elif not info_cp:
            motivos.append("CP no encontrado en catálogo")

        # 4.3 / 4.4
        seg = segmentar_direccion(r["Direccion"])

        # 4.5
        info_zona = zonas.get(clave(r["ZONA"]))
        if not info_zona:
            motivos.append("ZONA no encontrada en Base de Zonas")
        ruta = valor_limpio(info_zona["RUTA"]) if info_zona else None

        # 4.7
        fecha_cierre = calendario.get(clave_ruta(ruta)) if ruta is not None else None
        if fecha_cierre is None:
            motivos.append(f"Ruta sin Fecha de Cierre en Campaña {campania_trabajo}")

        # 4.8
        mora = morosidad.get(clave(r["CampaniaSaldo"]))
        if mora is None:
            motivos.append(f"CampaniaSaldo sin Morosidad en Campaña {campania_trabajo}")

        nodama = texto_llave(r["NoDama"])
        filas.append(
            {
                "ZONA": valor_limpio(r["ZONA"]),
                "REGION": valor_limpio(info_zona["REGION"]) if info_zona else None,
                "RUTA": ruta,
                "DIVISION": valor_limpio(info_zona["DIVISION"]) if info_zona else None,
                "ID COBRADOR": valor_limpio(info_zona["ID COBRADOR"]) if info_zona else None,
                "NoDama": valor_limpio(r["NoDama"]),
                "Direccion": valor_limpio(r["Direccion"]),
                "Direccion Calle": seg.direccion_calle() or None,
                "Colonia": seg.colonia or None,
                "Municipio / Poblacion": info_cp["Municipio"] if info_cp else None,
                "Cp": cp,
                "Estado": info_cp["Estado"] if info_cp else None,
                "Zona (Urbano/Rural)": info_cp["Zona"] if info_cp else None,
                "Referencia": valor_limpio(r["Referencia"]),
                "AnioSaldo": valor_limpio(r["AnioSaldo"]),
                "CampaniaSaldo": valor_limpio(r["CampaniaSaldo"]),
                "DigitoVerificador": valor_limpio(r["DigitoVerificador"]),
                "Concatenado": f"{nodama}-{texto_llave(r['CampaniaSaldo'])}",
                "Fecha de cierre": fecha_cierre,
                "Morosidad": mora,
                "Campaña de trabajo": campania_trabajo,
                "Referencia de Pago": f"{nodama}-{texto_llave(r['DigitoVerificador'])}",
                "requiere_revision": bool(motivos),
                "motivo_revision": "; ".join(motivos),
                "_fila_excel": valor_limpio(r["_fila_excel"]) if "_fila_excel" in r else None,
            }
        )

    base = pd.DataFrame(filas, columns=COLUMNAS_BASE, dtype=object)
    base["requiere_revision"] = base["requiere_revision"].astype(bool)
    total = len(base)
    cp_ok = int(base["Cp"].notna().sum())
    motivos = base["motivo_revision"].astype(str)
    cp_cat = int((~motivos.str.contains("CP no", regex=False)).sum())
    zona_ok = int((~motivos.str.contains("ZONA no encontrada", regex=False)).sum())
    fecha_ok = int(base["Fecha de cierre"].notna().sum())
    mora_ok = int(base["Morosidad"].notna().sum())
    resumen = {
        "Total de filas procesadas": total,
        "CP identificado": cp_ok,
        "CP no identificado": total - cp_ok,
        "CP encontrado en catálogo": cp_cat,
        "CP no encontrado en catálogo": cp_ok - cp_cat,
        "Zona encontrada": zona_ok,
        "Zona no encontrada": total - zona_ok,
        "Fecha de cierre calculada": fecha_ok,
        "Fecha de cierre no calculada": total - fecha_ok,
        "Morosidad calculada": mora_ok,
        "Morosidad no calculada": total - mora_ok,
        "Filas que requieren revisión": int(base["requiere_revision"].sum()),
    }
    return Resultado(base=base, resumen=resumen, advertencias=advertencias)


# --------------------------------------------------------------------------
# Exportación
# --------------------------------------------------------------------------


def exportar_excel(resultado: Resultado, campania_trabajo: int) -> bytes:
    """Excel con la base (filas a revisar en amarillo), hoja de revisión y resumen."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = resultado.base
    salida = base[COLUMNAS_SALIDA]
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        salida.to_excel(writer, sheet_name="Base de Gestion", index=False)
        revision = base[base["requiere_revision"]][["NoDama", "ZONA", "Direccion", "Cp", "motivo_revision"]]
        revision = revision.rename(columns={"motivo_revision": "Motivo de revisión"})
        revision.to_excel(writer, sheet_name="Revision", index=False)
        resumen = pd.DataFrame(
            [("Campaña de trabajo", campania_trabajo), ("Fecha de generación", datetime.now().strftime("%d/%m/%Y %H:%M"))]
            + list(resultado.resumen.items()),
            columns=["Concepto", "Valor"],
        )
        resumen.to_excel(writer, sheet_name="Resumen", index=False)

        ws = writer.sheets["Base de Gestion"]
        amarillo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        ncols = len(COLUMNAS_SALIDA)
        for i, revisar in enumerate(base["requiere_revision"].tolist(), start=2):
            if revisar:
                for c in range(1, ncols + 1):
                    ws.cell(row=i, column=c).fill = amarillo
        col_fecha = COLUMNAS_SALIDA.index("Fecha de cierre") + 1
        for fila in ws.iter_rows(min_row=2, min_col=col_fecha, max_col=col_fecha):
            for celda in fila:
                celda.number_format = "DD/MM/YYYY"
        for c in range(1, ncols + 1):
            ws.cell(row=1, column=c).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(c)].width = 18
        for nombre in ("Direccion", "Direccion Calle", "Colonia", "Referencia"):
            letra = get_column_letter(COLUMNAS_SALIDA.index(nombre) + 1)
            ws.column_dimensions[letra].width = 40
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for nombre_hoja, anchos in (("Revision", [14, 10, 60, 8, 70]), ("Resumen", [34, 22])):
            h = writer.sheets[nombre_hoja]
            for i, ancho in enumerate(anchos, start=1):
                h.column_dimensions[get_column_letter(i)].width = ancho
                h.cell(row=1, column=i).font = Font(bold=True)
    return buffer.getvalue()


def exportar_csv(resultado: Resultado) -> bytes:
    df = resultado.base.drop(columns=["_fila_excel"], errors="ignore")
    df["Fecha de cierre"] = pd.to_datetime(df["Fecha de cierre"], errors="coerce").dt.strftime("%d/%m/%Y")
    return df.to_csv(index=False).encode("utf-8-sig")


# --------------------------------------------------------------------------
# Exportación sobre el archivo original de la cartera
# --------------------------------------------------------------------------

# Columnas que calcula el sistema (las demás de COLUMNAS_SALIDA vienen de la cartera)
COLUMNAS_SISTEMA = [c for c in COLUMNAS_SALIDA if c not in COLUMNAS_CARTERA]
COLUMNA_MOTIVO = "Motivo de revisión"
COLOR_SISTEMA = "#BDD7EE"  # azul claro por defecto
COLOR_REVISION = "#FFFF00"


def _argb(color: str) -> str:
    c = color.strip().lstrip("#").upper()
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    if not re.fullmatch(r"[0-9A-F]{6}", c):
        raise ValueError(f"Color inválido: {color}")
    return "FF" + c


def _nombre_hoja_libre(wb, nombre: str) -> str:
    candidato, i = nombre, 2
    while candidato in wb.sheetnames:
        candidato, i = f"{nombre} ({i})", i + 1
    return candidato


def exportar_excel_original(
    contenido: bytes,
    nombre: str,
    resultado: Resultado,
    campania_trabajo: int,
    color_sistema: str = COLOR_SISTEMA,
    colorear_llenadas: bool = False,
) -> bytes:
    """Devuelve la cartera tal como se envió (mismas columnas, orden, colores y formato),
    llenando las columnas vacías que el sistema calcula y anexando al final las que no
    existían. Las columnas anexadas llevan ``color_sistema``; las celdas anexadas de las
    filas que requieren revisión van en amarillo. Si ``colorear_llenadas`` es True, las
    columnas que ya existían y llenó el sistema también se pintan con ``color_sistema``."""
    from copy import copy

    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    if not es_excel_openpyxl(nombre):
        raise ValueError("Sólo se puede conservar el formato de archivos .xlsx o .xlsm.")

    base = resultado.base
    if base["_fila_excel"].isna().any():
        raise ValueError("La base no tiene la ubicación de las filas en el archivo original.")

    wb = load_workbook(io.BytesIO(contenido), keep_vba=nombre.lower().endswith(".xlsm"))
    ws = wb[elegir_hoja_cartera(wb.sheetnames)]
    filas_enc = [
        [c.value for c in fila]
        for fila in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20))
    ]
    fila_enc = ubicar_encabezado(filas_enc) + 1  # 1-based

    encabezados = {}
    ultima = 0
    for celda in ws[fila_enc]:
        if not es_vacio(celda.value):
            ultima = max(ultima, celda.column)
            encabezados.setdefault(normalizar_texto(celda.value), celda.column)

    relleno_sistema = PatternFill(start_color=_argb(color_sistema), end_color=_argb(color_sistema), fill_type="solid")
    relleno_revision = PatternFill(start_color=_argb(COLOR_REVISION), end_color=_argb(COLOR_REVISION), fill_type="solid")
    modelo_enc = ws.cell(row=fila_enc, column=max(ultima, 1))

    destino: dict[str, int] = {}
    anexadas: set[int] = set()
    siguiente = ultima + 1
    for col in COLUMNAS_SISTEMA + [COLUMNA_MOTIVO]:
        existente = encabezados.get(normalizar_texto(col))
        if existente and col != COLUMNA_MOTIVO:
            destino[col] = existente
            continue
        destino[col] = siguiente
        anexadas.add(siguiente)
        enc = ws.cell(row=fila_enc, column=siguiente, value=col)
        enc.font = copy(modelo_enc.font) if modelo_enc.has_style else Font(bold=True)
        enc.border = copy(modelo_enc.border)
        enc.alignment = copy(modelo_enc.alignment)
        enc.fill = relleno_sistema
        ancho = 40 if col in ("Direccion Calle", "Colonia", COLUMNA_MOTIVO) else 18
        ws.column_dimensions[get_column_letter(siguiente)].width = ancho
        siguiente += 1

    pintar = set(anexadas)
    if colorear_llenadas:
        pintar |= {c for n, c in destino.items() if c not in anexadas}
        for c in pintar - anexadas:
            ws.cell(row=fila_enc, column=c).fill = relleno_sistema

    col_fecha = destino["Fecha de cierre"]
    for fila in base.to_dict("records"):
        r = int(fila["_fila_excel"])
        revisar = bool(fila["requiere_revision"])
        for col, c in destino.items():
            valor = (fila["motivo_revision"] or None) if col == COLUMNA_MOTIVO else fila[col]
            celda = ws.cell(row=r, column=c, value=valor)
            if c == col_fecha and valor is not None:
                celda.number_format = "DD/MM/YYYY"
            if c in anexadas:
                celda.fill = relleno_revision if revisar else relleno_sistema
            elif c in pintar:
                celda.fill = relleno_sistema

    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A{fila_enc}:{get_column_letter(siguiente - 1)}{ws.max_row}"

    # Hojas adicionales de revisión y resumen (las hojas originales no se tocan)
    rev = wb.create_sheet(_nombre_hoja_libre(wb, "Revision"))
    rev.append(["Fila", "NoDama", "ZONA", "Direccion", "Cp", COLUMNA_MOTIVO])
    for fila in base[base["requiere_revision"]].to_dict("records"):
        rev.append([fila["_fila_excel"], fila["NoDama"], fila["ZONA"], fila["Direccion"], fila["Cp"], fila["motivo_revision"]])
    res = wb.create_sheet(_nombre_hoja_libre(wb, "Resumen"))
    res.append(["Concepto", "Valor"])
    res.append(["Campaña de trabajo", campania_trabajo])
    res.append(["Fecha de generación", datetime.now().strftime("%d/%m/%Y %H:%M")])
    for k, v in resultado.resumen.items():
        res.append([k, v])
    for hoja, anchos in ((rev, [8, 14, 10, 60, 8, 70]), (res, [34, 22])):
        for i, ancho in enumerate(anchos, start=1):
            hoja.column_dimensions[get_column_letter(i)].width = ancho
            hoja.cell(row=1, column=i).font = Font(bold=True)

    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()


# --------------------------------------------------------------------------
# Base para visitas de gestores
# --------------------------------------------------------------------------

PLANTILLA_VISITAS = Path(__file__).parent / "plantillas" / "Base_para_visitas.xlsx"

COLUMNAS_VISITAS = [
    "FECHA DE ASIGNACION",
    "ZONA",
    "ASIGNACION",  # única columna que se entrega en blanco (la llena el supervisor)
    "NoDama",
    "DIGITO VERIFICADOR",
    "NOMBRE",
    "DIRECCION",
    "COLONIA",
    "CP Extraido",
    "LOCALIDAD",
    "REFERENCIA",
    "TEMPORALIDAD",
    "CAMPANA",
    "IMPORTE NETO FACTURA",
    "TELEFONO CELULAR",
    "DescSituacionCie",
]

# Columnas de visitas que se toman directo de la cartera: nombres aceptados en orden de
# preferencia (se comparan sin acentos, mayúsculas, espacios ni signos: "SaldoDama" = "Saldo Dama").
CAMPOS_CARTERA_VISITAS = {
    "NOMBRE": ["nombre", "nombrecliente", "nombrecompleto", "nombredama", "cliente"],
    "IMPORTE NETO FACTURA": ["saldodama", "importenetofactura", "importeneto", "importefactura"],
    "TELEFONO CELULAR": ["telefonocelular", "celular", "telcelular"],
    "DescSituacionCie": ["descsituacioncie", "situacioncie", "descsituacion"],
}
# Nombre de la columna de la cartera que se muestra en los avisos
FUENTE_VISITAS = {
    "NOMBRE": "NOMBRE",
    "IMPORTE NETO FACTURA": "SaldoDama",
    "TELEFONO CELULAR": "TelefonoCelular",
    "DescSituacionCie": "DescSituacionCie",
}

MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]
RE_PREFIJO_COLONIA = re.compile(r"^(COLONIA|COL)\b\.?\s*", re.IGNORECASE)


def _compacto(valor) -> str:
    return normalizar_texto(valor).replace(" ", "")


def _columna_cartera(columnas, candidatos) -> str | None:
    norm = {}
    for c in columnas:
        if not str(c).startswith("_"):
            norm.setdefault(_compacto(c), c)
    for cand in candidatos:
        if cand in norm:
            return norm[cand]
    for n, original in norm.items():
        if n.startswith(candidatos[0]):
            return original
    return None


def columnas_visitas_faltantes(cartera: pd.DataFrame | None) -> list[str]:
    """Columnas de visitas que dependen de la cartera y no vienen en ella."""
    if cartera is None:
        return list(CAMPOS_CARTERA_VISITAS)
    return [k for k, cands in CAMPOS_CARTERA_VISITAS.items() if _columna_cartera(cartera.columns, cands) is None]


def _colonia_visitas(colonia) -> str | None:
    if es_vacio(colonia):
        return None
    return RE_PREFIJO_COLONIA.sub("", str(colonia)).strip() or None


def _localidad(municipio) -> str | None:
    if es_vacio(municipio):
        return None
    texto = unicodedata.normalize("NFKD", str(municipio))
    texto = "".join(c for c in texto if not unicodedata.combining(c)).replace(".", "")
    return re.sub(r"\s+", " ", texto).strip().upper()


def _temporalidad(mora) -> str | None:
    m = valor_limpio(mora)
    if m is None:
        return None
    return str(m) if normalizar_texto(m).startswith("mora") else f"Mora {m}"


def _campana(anio, campania):
    """AnioSaldo 2025 + CampaniaSaldo 12 → 202512."""
    a, c = clave(anio), clave(campania)
    if a and c and a.isdigit() and c.isdigit():
        return int(f"{a}{int(c):02d}")
    return None


def _cp_numero(cp):
    return int(cp) if cp and str(cp).isdigit() else None


def cartera_alineada(resultado: Resultado, cartera: pd.DataFrame | None) -> pd.DataFrame | None:
    """Filas de la cartera original en el mismo orden que ``resultado.base`` (o None)."""
    if cartera is None:
        return None
    base = resultado.base.reset_index(drop=True)
    cart = cartera.reset_index(drop=True)
    if "_fila_excel" in cart and cart["_fila_excel"].notna().all() and base["_fila_excel"].notna().all():
        return cart.set_index("_fila_excel").reindex(base["_fila_excel"].astype(int)).reset_index(drop=True)
    return cart if len(cart) == len(base) else None


def tabla_visitas(
    resultado: Resultado, cartera: pd.DataFrame | None, fecha_asignacion
) -> pd.DataFrame:
    """Arma la base para visitas: una fila por cuenta, todas las columnas llenas con datos de
    la base (y de la cartera original para nombre, importe, teléfono y situación), excepto
    ASIGNACION, que se entrega en blanco."""
    base = resultado.base.reset_index(drop=True)
    extras = pd.DataFrame(index=base.index)
    if cartera is not None:
        cart = cartera_alineada(resultado, cartera)
        if cart is not None:
            for campo, cands in CAMPOS_CARTERA_VISITAS.items():
                col = _columna_cartera(cart.columns, cands)
                if col is not None:
                    extras[campo] = cart[col].map(valor_limpio)

    fecha = pd.Timestamp(fecha_asignacion).to_pydatetime() if fecha_asignacion is not None else None
    filas = []
    registros_extra = extras.to_dict("records") if len(extras.columns) else [{}] * len(base)
    for f, extra in zip(base.to_dict("records"), registros_extra):
        filas.append(
            {
                "FECHA DE ASIGNACION": fecha,
                "ZONA": f["ZONA"],
                "ASIGNACION": None,
                "NoDama": f["NoDama"],
                "DIGITO VERIFICADOR": f["DigitoVerificador"],
                "NOMBRE": extra.get("NOMBRE"),
                # Dirección que genera el sistema (Direccion Calle); si no se pudo armar, la original
                "DIRECCION": f["Direccion Calle"] or f["Direccion"],
                "COLONIA": _colonia_visitas(f["Colonia"]),
                "CP Extraido": _cp_numero(f["Cp"]),
                "LOCALIDAD": _localidad(f["Municipio / Poblacion"]),
                "REFERENCIA": f["Referencia"],
                "TEMPORALIDAD": _temporalidad(f["Morosidad"]),
                "CAMPANA": _campana(f["AnioSaldo"], f["CampaniaSaldo"]),
                "IMPORTE NETO FACTURA": extra.get("IMPORTE NETO FACTURA"),
                "TELEFONO CELULAR": extra.get("TELEFONO CELULAR"),
                "DescSituacionCie": extra.get("DescSituacionCie"),
            }
        )
    return pd.DataFrame(filas, columns=COLUMNAS_VISITAS, dtype=object)


def nombre_hoja_visitas(fecha_asignacion) -> str:
    if fecha_asignacion is None:
        return "VISITAS"
    f = pd.Timestamp(fecha_asignacion)
    return f"VISITAS {f.day} {MESES[f.month - 1]}"


def exportar_visitas(tabla: pd.DataFrame, fecha_asignacion=None) -> bytes:
    """Escribe la base de visitas sobre la plantilla (mismo encabezado, colores, anchos y
    formato de fecha que la base de visitas que usan los gestores)."""
    from copy import copy

    from openpyxl import load_workbook

    wb = load_workbook(PLANTILLA_VISITAS)
    ws = wb.active
    ws.title = nombre_hoja_visitas(fecha_asignacion)
    encabezados = [c.value for c in ws[1]]
    if encabezados[: len(COLUMNAS_VISITAS)] != COLUMNAS_VISITAS:
        raise ValueError("La plantilla de visitas no coincide con las columnas esperadas.")
    # Estilo de la fila modelo (fila 2 de la plantilla); copiar el índice de estilo es mucho más
    # rápido que copiar fuente, relleno, bordes, etc. celda por celda.
    estilos = {c.column: c._style for c in ws[2]}
    for i, fila in enumerate(tabla[COLUMNAS_VISITAS].itertuples(index=False), start=2):
        for j, valor in enumerate(fila, start=1):
            celda = ws.cell(row=i, column=j, value=valor_limpio(valor))
            celda._style = copy(estilos[j])
    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()


# --------------------------------------------------------------------------
# Base de gestión con el formato acordado (plantilla EJEMPLO DE ESTRUCTURA DE BASE)
# --------------------------------------------------------------------------

PLANTILLA_GESTION = Path(__file__).parent / "plantillas" / "Base_gestion.xlsx"

# Columnas que llena el sistema: encabezado de la plantilla → columna de la base calculada
GESTION_SISTEMA = {
    "ZONA": "ZONA",
    "REGION": "REGION",
    "RUTA": "RUTA",
    "DIVISION": "DIVISION",
    "ID COBRADOR": "ID COBRADOR",
    "Direccion Calle": "Direccion Calle",
    "Colonia": "Colonia",
    "Municipio / Poblacion": "Municipio / Poblacion",
    "Cp": "Cp",
    "Estado": "Estado",
    "CONCATENADO": "Concatenado",
    "FECHA DE CIERRE": "Fecha de cierre",
    "MOROCIDAD": "Morosidad",
    "CAMPAÑA DE TRABAJO": "Campaña de trabajo",
    "REFERENCIA DE PAGO": "Referencia de Pago",
}
# Columnas de la cartera que, si faltan en ella, se toman de la base calculada
GESTION_RESPALDO = {
    "Zona": "ZONA",
    "NoDama": "NoDama",
    "Referencia": "Referencia",
    "AnioSaldo": "AnioSaldo",
    "CampaniaSaldo": "CampaniaSaldo",
    "DigitoVerificador": "DigitoVerificador",
    "Direccion": "Direccion",
}
# Nombres (compactos) de columnas de la cartera que el sistema ya reemplaza: no se repiten al final
_CARTERA_YA_USADAS = {
    _compacto(c)
    for c in list(GESTION_SISTEMA) + list(GESTION_SISTEMA.values()) + ["Morosidad", "Zona (Urbano/Rural)"]
}


def _valor_gestion(encabezado: str, fila_base: dict, fila_cartera: dict | None, columnas_cartera: dict):
    enc = encabezado.strip()
    if enc in GESTION_SISTEMA:
        v = fila_base.get(GESTION_SISTEMA[enc])
        if enc == "MOROCIDAD":
            return _temporalidad(v)
        return valor_limpio(v)
    col = columnas_cartera.get(_compacto(enc))
    if fila_cartera is not None and col is not None:
        return valor_limpio(fila_cartera.get(col))
    if enc in GESTION_RESPALDO:
        return valor_limpio(fila_base.get(GESTION_RESPALDO[enc]))
    return None


def exportar_excel_gestion(resultado: Resultado, cartera: pd.DataFrame | None, campania_trabajo: int) -> bytes:
    """Base de gestión con el orden de columnas, colores y letra de la plantilla acordada
    (plantillas/Base_gestion.xlsx). Los datos de la cartera van bajo su encabezado; las columnas de
    la cartera que no estén en la plantilla se agregan al final. En las filas que requieren revisión,
    las celdas calculadas que quedaron vacías se marcan en amarillo."""
    from copy import copy

    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = load_workbook(PLANTILLA_GESTION)
    ws = wb.active
    encabezados = [c.value for c in ws[1]]
    estilo_enc = {c.column: c._style for c in ws[1]}
    estilo_dato = {c.column: c._style for c in ws[2]}
    col_direccion = encabezados.index("Direccion") + 1  # modelo para columnas extra (encabezado azul)

    cart = cartera_alineada(resultado, cartera)
    columnas_cartera: dict[str, str] = {}
    extra: list[str] = []
    if cart is not None:
        for c in cart.columns:
            if str(c).startswith("_"):
                continue
            columnas_cartera.setdefault(_compacto(c), c)
        en_plantilla = {_compacto(e) for e in encabezados if e}
        for c in cart.columns:
            k = _compacto(c)
            if (
                str(c).startswith("_")
                or k in en_plantilla
                or k in _CARTERA_YA_USADAS
                or columnas_cartera.get(k) != c
                or cart[c].map(es_vacio).all()
            ):
                continue
            extra.append(c)

    # Encabezados extra al final, con el estilo de las columnas de la cartera (azul)
    for j, nombre in enumerate(extra, start=len(encabezados) + 1):
        celda = ws.cell(row=1, column=j, value=nombre)
        celda._style = copy(estilo_enc[col_direccion])
        estilo_enc[j] = estilo_enc[col_direccion]
        estilo_dato[j] = estilo_dato[col_direccion]

    amarillo = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    sistema = {i + 1 for i, e in enumerate(encabezados) if e and e.strip() in GESTION_SISTEMA}
    base_filas = resultado.base.reset_index(drop=True).to_dict("records")
    cart_filas = cart.to_dict("records") if cart is not None else [None] * len(base_filas)
    for i, (fb, fc) in enumerate(zip(base_filas, cart_filas), start=2):
        revisar = bool(fb.get("requiere_revision"))
        for j, enc in enumerate(encabezados, start=1):
            valor = _valor_gestion(enc, fb, fc, columnas_cartera) if enc else None
            celda = ws.cell(row=i, column=j, value=valor)
            celda._style = copy(estilo_dato[j])
            if revisar and valor is None and j in sistema:
                celda.fill = amarillo
        for j, c in enumerate(extra, start=len(encabezados) + 1):
            celda = ws.cell(row=i, column=j, value=valor_limpio(fc.get(c)) if fc else None)
            celda._style = copy(estilo_dato[j])

    # Hojas de revisión y resumen (la hoja principal queda con el formato de la plantilla)
    base = resultado.base
    rev = wb.create_sheet("Revision")
    rev.append(["Fila", "NoDama", "ZONA", "Direccion", "Cp", COLUMNA_MOTIVO])
    for n, fila in enumerate(base.to_dict("records"), start=2):
        if fila["requiere_revision"]:
            rev.append([n, fila["NoDama"], fila["ZONA"], fila["Direccion"], fila["Cp"], fila["motivo_revision"]])
    res = wb.create_sheet("Resumen")
    res.append(["Concepto", "Valor"])
    res.append(["Campaña de trabajo", campania_trabajo])
    res.append(["Fecha de generación", datetime.now().strftime("%d/%m/%Y %H:%M")])
    for k, v in resultado.resumen.items():
        res.append([k, v])
    for hoja, anchos in ((rev, [8, 14, 10, 60, 8, 70]), (res, [34, 22])):
        for i, ancho in enumerate(anchos, start=1):
            hoja.column_dimensions[get_column_letter(i)].width = ancho
            hoja.cell(row=1, column=i).font = Font(bold=True)

    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()

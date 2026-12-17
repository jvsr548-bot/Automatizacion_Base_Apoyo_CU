# -*- coding: utf-8 -*-
"""
Generación automática de la BASE DE APOYO del Censo de Coordenada Urbana
Juanis <3 

Pasos que automatiza:
  1. Lee el listado de proyectos descargado de la plataforma (Listado Proyectos.csv).
  2. Marca las alertas: punto de equilibrio, lanzamiento, inicio de obra,
     informe comercial por constructora y proyectados (recolección total).
     Genera la hoja Inconsistencias-Completitud con las reglas de completitud
     y de consistencia (sección 2A) y marca en rojo esos proyectos.
  3. Inserta las columnas de actualización (encabezado amarillo) y de
     clasificación de la gestión (encabezado verde) con sus listas desplegables.
  4. Agrega el responsable de recolección, el responsable del informe y las campañas.
  5. Genera la base de apoyo general y, si se activa, una base para la gestión
     de campo y otra para la gestión telefónica.

Insumos (todos en CARPETA):
  - Listado Proyectos.csv            -> descargado de la plataforma
  - Asignacion_Formulario_<Mes>.xlsx -> resultado de la asignación del censo
  - base_total_<mes><aa>.csv         -> solo se usan unidades proyecto y unidades etapa

Uso:  python base_apoyo_censo_cu.py
"""

import glob
import os
import re
import sys
import unicodedata
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# sebas debes tener la ruta de tu carpeta y directorio donde tienes los documentos
CARPETA = r"C:\Users\JuanitaValeriaSalama\OneDrive - CAMACOL\Blocs de notas\Documentos\Automatizació base de apoyo"

# Patrones de búsqueda de los insumos. Si hay varios, se toma el más reciente.
PATRON_LISTADO = "Listado*Proyectos*.csv"
PATRON_ASIGNACION = "Asignacion_Formulario*.xlsx"
PATRON_BASE_TOTAL = "base_total*.csv"

# Mes de recolección. None = se calcula como (fecha de corte del listado + 1 mes).
# Ejemplo para forzarlo: MES_RECOLECCION = (2026, 12)
MES_RECOLECCION = None

# Columnas de la base total. None = detección automática.
# Si la detección falla, el script imprime los encabezados de la base total
# para que se escriban aquí los nombres exactos.
BT_COL_CODIGO = "codigo_proyecto"          # código del proyecto (ej. 1_10015)
BT_COL_CODIGO_ETAPA = "codigo_etapa"       # código de la etapa
BT_COL_UNI_PROYECTO = "numunidades"        # unidades proyecto
BT_COL_UNI_ETAPA = "numero_unidades"       # unidades etapa
BT_COL_ID_PROYECTO = "idproyecto"          # id interno del proyecto (para la hoja de inconsistencias)

# Compañías vendedoras que entregan informe comercial. Si alguna etapa del proyecto tiene
# una de estas vendedoras, todo el proyecto queda con X en "Informe comercial".
COMPANIAS_INFORME_COMERCIAL = [
    "AMARILO S.A.S",
    "CONSTRUCTORA BOLIVAR S A",
    "CONSTRUCTORA CAPITAL BOGOTA SAS",
    "CONSTRUCCIONES BUEN VIVIR S.A.S",
    "CUSEZAR S.A.",
    "CONSTRUCTORA LAS GALIAS S A",
    "CAJA DE COMPENSACION FAMILIAR COMPENSAR",
    "INGEURBE S.A.S.",
    "URBANIZADORA SANTA FE DE BOGOTA URBANSA S A - URBANSA S A",
    "APIROS S.A.S.",
    "INVERSIONES ALCABAMA S A",
    "ONCE CONSTRUCTORA SAS",
    "ARTIS URBANO SAS",
]
RESPONSABLE_INFORME = "Maritza"   # quien recibe y carga los informes comerciales

# Campañas del mes: se agregan después de "Observaciones", bajo el título CAMPAÑAS.
# tipo "lista": desplegable con las opciones; tipo "formula": validación personalizada
# ({col} se reemplaza por la letra de la columna); tipo "libre": sin validación.
CAMPANAS = [
    {
        "encabezado": "TIPOLOGÍAS A ACTUALIZAR POR INTERCAMBIO (Solo marcar el tipo al que no realizó nigun cambio en CU)",
        "tipo": "lista",
        "opciones": ["POR INTERCAMBIO"],
        "ancho": 22,
    },
    {
        "encabezado": "¿En promedio, cuántas personas visitan esta sala de ventas cada mes para conocer o solicitar información sobre el proyecto?",
        "tipo": "formula",
        "formula": 'OR(AND(ISNUMBER({col}3),{col}3>=0,{col}3<=1000),{col}3="No tiene sala de ventas",{col}3="No sabe/No responde")',
        "mensaje_error": 'Escriba un número entre 0 y 1000, "No tiene sala de ventas" o "No sabe/No responde".',
        "ancho": 20,
    },
]

# Listas desplegables de la gestión
OPCIONES_ESTADO_ACTUALIZACION = ["Actualizado", "No actualizado", "Actualizado solo obra", "Actualizado solo comercial"]
OPCIONES_AJUSTE_REQUERIDO = ["Historial de estados y/o fases", "Historial de inventarios", "Ajuste de coordenadas", "Otro tipo de ajuste"]

# Bases separadas por modalidad de recolección (columna "Modalidad recolección" de la asignación)
GENERAR_BASES_POR_MODALIDAD = True
MODALIDADES = {
    "CAMPO": ["Presencial"],
    "TELEFONICA": ["Telefónico", "Digital"],
}


# CONSTANTES DE FORMATO
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

AZUL_TEXTO = "FF0E2841"
FILL_AMARILLO = PatternFill("solid", fgColor="FFFFFF00")      # el encuestador registra cambios
FILL_VERDE = PatternFill("solid", fgColor="FF3C7D22")         # el encuestador clasifica la gestión
FILL_NARANJA_CLARO = PatternFill("solid", fgColor="FFF2AA84") # alertas
FILL_CIAN = PatternFill("solid", fgColor="FF00FFFF")          # informe comercial
FILL_INICIO_OBRA = PatternFill("solid", fgColor="FFFFC000")   # código: alerta inicio de obra
FILL_PROYECTADO = PatternFill("solid", fgColor="FFD9AAD4")    # nombre: recolección total
FILL_CAMPANAS = PatternFill("solid", fgColor="FF3A7D22")
FONT_ROJA = Font(color="FFC00000")                            # proyectos con inconsistencias
BORDE = Border(*(Side(style="thin"),) * 4)


# UTILIDADES
def buscar_archivo(patron, obligatorio=True):
    archivos = [f for f in glob.glob(os.path.join(CARPETA, patron)) if not os.path.basename(f).startswith("~$")]
    if not archivos:
        if obligatorio:
            sys.exit(f"[ERROR] No se encontró ningún archivo con el patrón '{patron}' en {CARPETA}")
        return None
    return max(archivos, key=os.path.getmtime)


def normalizar(txt):
    txt = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", txt.lower())


def detectar_encoding(ruta):
    with open(ruta, "rb") as f:
        ini = f.read(4)
    if ini.startswith(b"\xff\xfe") or ini.startswith(b"\xfe\xff"):
        return "utf-16"
    if len(ini) >= 2 and ini[1] == 0:
        return "utf-16-le"
    if len(ini) >= 2 and ini[0] == 0:
        return "utf-16-be"
    if ini.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    try:
        with open(ruta, encoding="utf-8") as f:
            f.read(2_000_000)
        return "utf-8"
    except UnicodeDecodeError:
        return "latin-1"


def detectar_separador(ruta, encoding):
    with open(ruta, encoding=encoding) as f:
        linea = f.readline()
    return max([";", ",", "\t", "|"], key=linea.count)


def a_numero(serie):
    s = serie.astype(str).str.strip().replace({"": None, "nan": None, "None": None})
    s = s.str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


def a_entero(serie):
    n = a_numero(serie)
    return n.round().astype("Int64")


def a_fecha(serie):
    return pd.to_datetime(serie, format="%Y/%m/%d", errors="coerce")


def telefono(v):
    """Teléfonos de un solo número quedan numéricos (como en la base histórica)."""
    if isinstance(v, str) and v.strip().isdigit() and len(v.strip()) <= 15:
        return int(v.strip())
    return v


def limpiar(valor):
    """Valor apto para Excel: quita caracteres de control y convierte NA en vacío."""
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(valor, str):
        valor = ILLEGAL_CHARACTERS_RE.sub("-", valor).strip()
        return valor if valor else None
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime()
    if hasattr(valor, "item"):
        return valor.item()
    return valor


# 1. LECTURA DE INSUMOS
def leer_listado(ruta):
    enc = detectar_encoding(ruta)
    sep = detectar_separador(ruta, enc)
    df = pd.read_csv(ruta, sep=sep, encoding=enc, dtype=str, keep_default_na=False, na_values=[""])
    df = df.loc[:, ~df.columns.str.startswith("Unnamed")]
    print(f"  Listado: {len(df):,} filas, {df['Código'].nunique():,} proyectos ({enc}, sep '{sep}')")
    return df


def contactos_listado(df):
    """Bloques de contacto (Nombre, Cargo, Teléfono, Email, ...) en el orden de la plataforma."""
    cols = list(df.columns)
    pos = [i for i, c in enumerate(cols) if c.split(".")[0] == "NombreContacto"]
    bloques = []
    for i in pos[:6]:
        bloques.append({"nombre": cols[i], "cargo": cols[i + 1], "telefono": cols[i + 2], "correo": cols[i + 3]})
    return bloques


def leer_asignacion(ruta):
    xls = pd.ExcelFile(ruta)
    for hoja in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=hoja)
        if {"codigo", "Encuestadora"}.issubset(df.columns):
            print(f"  Asignación: hoja '{hoja}', {len(df):,} proyectos")
            return df
    sys.exit(f"[ERROR] Ninguna hoja de {os.path.basename(ruta)} tiene las columnas 'codigo' y 'Encuestadora'.")


def _buscar_col(columnas, forzada, candidatos):
    if forzada:
        return forzada if forzada in columnas else None
    norm = {normalizar(c): c for c in columnas}
    for cand in candidatos:
        if cand in norm:
            return norm[cand]
    return None


def leer_unidades_base_total(ruta):
    """Lee solo las 4 columnas necesarias de la base total (archivo muy pesado)."""
    if ruta is None:
        return None, None, None
    enc = detectar_encoding(ruta)
    sep = detectar_separador(ruta, enc)
    encabezados = list(pd.read_csv(ruta, sep=sep, encoding=enc, nrows=0).columns)

    c_cod = _buscar_col(encabezados, BT_COL_CODIGO, ["codigo", "codigoproyecto", "codproyecto", "idproyecto"])
    c_eta = _buscar_col(encabezados, BT_COL_CODIGO_ETAPA, ["codigoetapa", "codetapa", "idetapa"])
    c_up = _buscar_col(encabezados, BT_COL_UNI_PROYECTO, ["unidadesproyecto", "unidadesdelproyecto", "uniproyecto", "totalunidadesproyecto"])
    c_ue = _buscar_col(encabezados, BT_COL_UNI_ETAPA, ["unidadesetapa", "unidadesdelaetapa", "unietapa", "totalunidadesetapa"])
    c_id = _buscar_col(encabezados, BT_COL_ID_PROYECTO, ["idproyecto", "proyectoid"])

    if not all([c_cod, c_eta, c_up, c_ue]):
        print("\n  [AVISO] No se identificaron todas las columnas de unidades en la base total.")
        print(f"          Detectadas -> código: {c_cod} | etapa: {c_eta} | uni. proyecto: {c_up} | uni. etapa: {c_ue}")
        posibles = [c for c in encabezados if any(k in normalizar(c) for k in ("codigo", "etapa", "unidad"))]
        print(f"          Columnas candidatas: {posibles[:40]}")
        print("          Escriba los nombres en BT_COL_* (configuración). Se usará el respaldo.\n")
        return None, None, None

    partes = []
    usar = [c_cod, c_eta, c_up, c_ue] + ([c_id] if c_id and c_id != c_cod else [])
    for trozo in pd.read_csv(ruta, sep=sep, encoding=enc, usecols=usar,
                             dtype=str, chunksize=500_000):
        partes.append(trozo.drop_duplicates(subset=[c_eta]))
    bt = pd.concat(partes, ignore_index=True)
    bt[c_cod] = bt[c_cod].str.strip()
    bt[c_eta] = a_entero(bt[c_eta])
    uni_proy = bt.drop_duplicates(c_cod).set_index(c_cod)[c_up].pipe(a_entero)
    uni_etapa = bt.dropna(subset=[c_eta]).drop_duplicates(c_eta).set_index(c_eta)[c_ue].pipe(a_entero)
    id_proy = (bt.drop_duplicates(c_cod).set_index(c_cod)[c_id].pipe(a_entero)
               if c_id and c_id != c_cod else None)
    print(f"  Base total: {len(uni_proy):,} proyectos y {len(uni_etapa):,} etapas con unidades")
    return uni_proy, uni_etapa, id_proy


# 2A. VALIDACIÓN DE COMPLETITUD E INCONSISTENCIAS
# Cada regla produce registros con: nivel (proyecto, etapa o tipo), variable,
# tipo de validación (Incompleta / Inconsistente / Verificar) y el detalle del valor.
# Los estados a los que aplica cada regla se cambian en REGLAS_COMPLETITUD.

ESTADOS_ACTIVOS = ["Preventa", "Construcción"]

# variable de salida: (nivel, columna del listado, valores que cuentan como vacío, estados, usos, solo destino Venta)
# nivel "proyecto": la regla aplica si ALGUNA etapa del proyecto está en los estados indicados.
REGLAS_COMPLETITUD = {
    "area_lote":                      ("proyecto", "ÁreaLote", ["0"], ["Construcción"], None, False),
    "area_construida":                ("proyecto", "ÁreaConstruida", ["0"], ["Construcción"], None, False),
    "numero_bloques":                 ("proyecto", "NumBloques", ["0"], ["Preventa", "Construcción"], "no_lote", False),
    "barrio":                         ("proyecto", "Barrio", ["SIN DEFINIR"], ["Preventa", "Construcción", "Proyectado"], None, False),
    "localidad_comuna":               ("proyecto", "Localidad", [], ["Preventa", "Construcción", "Proyectado"], "bogota", False),
    "entidad_credito_constructor":    ("etapa", "EntidadCréditoConstructor", ["SIN DEFINIR"], ["Construcción"], None, False),
    "entidad_fiduciaria":             ("etapa", "EntidadFiduciaria", ["SIN DEFINIR"], ["Preventa", "Construcción"], None, True),
    "pisos_por_bloque_r":             ("etapa", "PisosXBloque_ÁreaConstruida", ["0"], ["Preventa", "Construcción"], ["Apartamento", "Casa"], False),
    "aptos_por_piso_r":               ("etapa", "AptosXPiso_ÁreaVendible", ["0"], ["Preventa", "Construcción"], ["Apartamento"], False),
    "fecha_inicio_venta":             ("etapa", "FechaInicioVentas", [], ["Preventa", "Construcción"], None, True),
    "fecha_inicio_construccion":      ("etapa", "FechaInicioConstrucción", [], ["Preventa", "Construcción"], None, False),
    "fecha_terminacion_construccion": ("etapa", "FechaFinConstrucción", [], ["Preventa", "Construcción"], None, False),
    "fecha_entrega":                  ("etapa", "FechaEntregaConstrucción", [], ["Preventa", "Construcción"], None, False),
    "compania_constructora":          ("etapa", "CompConstructora", ["SIN DEFINIR", "PROVISIONAL", "NINGUNA"], ["Preventa", "Construcción", "Proyectado"], None, False),
    "compania_vendedora":             ("etapa", "CompVendedora", ["SIN DEFINIR", "PROVISIONAL"], ["Preventa", "Construcción", "Proyectado"], None, True),
    "area_tipo":                      ("tipo", "TP_Área", ["0"], ["Preventa", "Construcción"], None, False),
    "unidades_tipo":                  ("tipo", "TP_NumUnidades", ["0"], ["Preventa", "Construcción"], None, False),
    "tipo_vivienda":                  ("tipo", "TP_TipoVivienda", ["SIN ASIGNAR"], ["Preventa", "Construcción", "Proyectado"], ["Apartamento", "Casa"], True),
    "alcobas":                        ("tipo", "_alcobas", ["0"], ["Preventa", "Construcción"], ["Apartamento", "Casa"], False),
    "baños":                          ("tipo", "_banos", ["0"], ["Preventa", "Construcción"], ["Apartamento", "Casa"], False),
}

# Validaciones de consistencia (información ingresada que debe revisarse). True = activa.
REGLAS_CONSISTENCIA = {
    "fechas_construccion_invertidas": True,   # fin de construcción anterior al inicio
    "entrega_antes_de_terminacion": True,     # entrega anterior al fin de construcción
    "estado_vs_fecha_inicio_obra": True,      # en Construcción con inicio de obra posterior al corte
    "estado_vs_fase": True,                   # Preventa/Proyectado con fase de obra, o Construcción sin iniciar
    "terminado_con_fecha_futura": True,       # fase Terminado con fin de construcción posterior al corte
    "proyectado_con_ventas": True,            # etapa Proyectada con ventas registradas
    "inventario_tipo": True,                  # saldo mayor a unidades del tipo, o valores negativos
    "precio_vacio_con_saldo": True,           # tipo en venta con saldo y sin precio
    "coordenadas": True,                      # vacías o fuera de la región
    "estrato": True,                          # vacío o fuera de 1 a 6 en proyectos residenciales
    "telefono_proyecto": True,                # número repetido (1111111) o muy corto
    "direccion_proyecto": True,               # dirección en formato Plus Code o sin nomenclatura
    "contactos": True,                        # sin ningún contacto con teléfono, o correos mal escritos
}

CAJA_COORDENADAS = {"lon": (-75.3, -72.8), "lat": (3.5, 6.0)}   # Bogotá, Cundinamarca y municipios vecinos
USOS_RESIDENCIALES = {"Apartamento", "Casa", "Habitaciones"}


def numeros_telefono(t):
    """Números de 7 o más dígitos dentro de un texto, ignorando espacios, puntos y paréntesis."""
    if t is None or (isinstance(t, float) and pd.isna(t)):
        return []
    limpio = re.sub(r"[\s().]", "", str(t))
    return re.findall(r"\d{7,}", limpio)


def _vacio(serie, extra):
    s = serie.astype(str).str.strip()
    vac = serie.isna() | s.eq("") | s.str.upper().isin(["NAN", "NONE"])
    num = a_numero(serie)
    if "0" in extra:
        vac |= num.eq(0)
    otros = [e.upper() for e in extra if e != "0"]
    if otros:
        vac |= s.str.upper().isin(otros)
    return vac


def _dotacion(lp, nombre):
    cols_n = [c for c in lp.columns if c.split(".")[0] == "DOT_Nombre"]
    res = pd.Series(pd.NA, index=lp.index, dtype="object")
    for cn in cols_n:
        cc = cn.replace("DOT_Nombre", "DOT_Cantidad")
        m = lp[cn].astype(str).str.strip().eq(nombre) & res.isna()
        res[m] = lp.loc[m, cc]
    return res


def generar_inconsistencias(lp, corte):
    """Devuelve el detalle de variables incompletas o inconsistentes por proyecto, etapa y tipo."""
    d = lp.copy()
    d["Código"] = d["Código"].str.strip()
    d["_etapa"] = a_entero(d["CódigoEtapa"])
    d["_idtipo"] = a_entero(d["Id_TIpo"])
    d["_alcobas"] = _dotacion(d, "Alcobas")
    d["_banos"] = _dotacion(d, "Baños")
    corte = pd.Timestamp(corte)

    estados_proy = d.groupby("Código")["ES_Estado"].agg(lambda s: set(s.dropna()))
    usos_proy = d.groupby("Código")["UsoEtapa"].agg(lambda s: set(s.dropna()))
    d["_estados_proy"] = d["Código"].map(estados_proy)
    d["_usos_proy"] = d["Código"].map(usos_proy)
    d["_bogota"] = d["Ciudad"].astype(str).str.upper().str.contains("BOGOT")

    claves = {"proyecto": ["Código"], "etapa": ["Código", "_etapa"], "tipo": ["Código", "_etapa", "_idtipo"]}
    registros = []

    def agregar(df, nivel, variable, tipo, detalle):
        if df.empty:
            return
        x = df.drop_duplicates(claves[nivel]).copy()
        x["_nivel"], x["_variable"], x["_tipo"] = nivel, variable, tipo
        x["_detalle"] = detalle(x) if callable(detalle) else detalle
        registros.append(x)

    # ---- Completitud
    for var, (nivel, col, vacios, estados, usos, solo_venta) in REGLAS_COMPLETITUD.items():
        if col not in d.columns:
            print(f"  [AVISO] La columna '{col}' no está en el listado; se omite la regla '{var}'.")
            continue
        base = d.drop_duplicates(claves[nivel])
        m = _vacio(base[col], vacios)
        if nivel == "proyecto":
            m &= base["_estados_proy"].map(lambda s: bool(s & set(estados)))
            if usos == "no_lote":
                m &= base["_usos_proy"].map(lambda s: s != {"Lote"})
            elif usos == "bogota":
                m &= base["_bogota"]
        else:
            m &= base["ES_Estado"].isin(estados)
            if usos:
                uso_col = "TP_Uso" if nivel == "tipo" else "UsoEtapa"
                m &= base[uso_col].isin(usos)
            if solo_venta:
                m &= base["DestinoEtapa"].eq("Venta")
        agregar(base[m], nivel, var, "Incompleta",
                lambda x, col=col: "Valor registrado: " + x[col].fillna("vacío").astype(str))

    # ---- Consistencia
    rc = REGLAS_CONSISTENCIA
    et = d.drop_duplicates(claves["etapa"]).copy()
    fiv, fic = a_fecha(et["FechaInicioVentas"]), a_fecha(et["FechaInicioConstrucción"])
    ffc, fen = a_fecha(et["FechaFinConstrucción"]), a_fecha(et["FechaEntregaConstrucción"])
    fmt = lambda s: s.dt.strftime("%Y-%m-%d")
    vigente = ~et["ES_Estado"].isin(["Cancelado", "TE", "TVE"])

    if rc.get("fechas_construccion_invertidas"):
        m = vigente & (ffc < fic)
        agregar(et[m], "etapa", "fecha_terminacion_construccion", "Inconsistente",
                "Fin de construcción " + fmt(ffc[m]) + " anterior al inicio " + fmt(fic[m]))
    if rc.get("entrega_antes_de_terminacion"):
        m = vigente & (fen < ffc)
        agregar(et[m], "etapa", "fecha_entrega", "Inconsistente",
                "Entrega " + fmt(fen[m]) + " anterior al fin de construcción " + fmt(ffc[m]))
    if rc.get("estado_vs_fecha_inicio_obra"):
        m = et["ES_Estado"].eq("Construcción") & (fic > corte)
        agregar(et[m], "etapa", "fecha_inicio_construccion", "Inconsistente",
                "Etapa en Construcción con inicio de obra futuro " + fmt(fic[m]))
    if rc.get("estado_vs_fase"):
        m1 = et["ES_Estado"].isin(["Preventa", "Proyectado"]) & et["FA_Fase"].notna() & ~et["FA_Fase"].eq("Sin Iniciar")
        agregar(et[m1], "etapa", "fase", "Inconsistente", "Estado " + et.loc[m1, "ES_Estado"] + " con fase " + et.loc[m1, "FA_Fase"])
        m2 = et["ES_Estado"].eq("Construcción") & et["FA_Fase"].eq("Sin Iniciar")
        agregar(et[m2], "etapa", "fase", "Inconsistente", "Estado Construcción con fase Sin Iniciar")
    if rc.get("terminado_con_fecha_futura"):
        m = et["FA_Fase"].eq("Terminado") & (ffc > corte)
        agregar(et[m], "etapa", "fecha_terminacion_construccion", "Inconsistente",
                "Fase Terminado con fin de construcción futuro " + fmt(ffc[m]))
    if rc.get("proyectado_con_ventas"):
        ventas_et = a_numero(d["Ventas"]).groupby(d["_etapa"]).sum()
        m = et["ES_Estado"].eq("Proyectado") & et["_etapa"].map(ventas_et).gt(0)
        agregar(et[m], "etapa", "ventas", "Inconsistente",
                lambda x: "Etapa Proyectada con " + x["_etapa"].map(ventas_et).astype(int).astype(str) + " ventas")

    tp = d[d["_idtipo"].notna()].copy()
    tp["_saldo"], tp["_uni"] = a_numero(tp["Saldo"]), a_numero(tp["TP_NumUnidades"])
    tp["_ventas"], tp["_ren"] = a_numero(tp["Ventas"]), a_numero(tp["Renuncias"])
    tp["_precio"], tp["_area"] = a_numero(tp["Precio"]), a_numero(tp["TP_Área"])
    activo_t = tp["ES_Estado"].isin(["Preventa", "Construcción", "Proyectado"])

    if rc.get("inventario_tipo"):
        m = activo_t & (tp["_saldo"] > tp["_uni"])
        agregar(tp[m], "tipo", "saldo", "Inconsistente",
                "Saldo " + tp.loc[m, "_saldo"].astype(int).astype(str) + " mayor a las unidades del tipo " + tp.loc[m, "_uni"].astype(int).astype(str))
        m = (tp["_saldo"] < 0) | (tp["_ventas"] < 0) | (tp["_ren"] < 0)
        agregar(tp[m], "tipo", "inventario", "Inconsistente", "Saldo, ventas o renuncias negativos")
    if rc.get("precio_vacio_con_saldo"):
        m = tp["ES_Estado"].isin(ESTADOS_ACTIVOS) & tp["DestinoEtapa"].eq("Venta") & (tp["_saldo"] > 0) & (tp["_precio"].fillna(0) <= 0)
        agregar(tp[m], "tipo", "precio", "Incompleta", "Tipo con saldo disponible y sin precio")

    pr = d.drop_duplicates("Código").copy()
    if rc.get("coordenadas"):
        lon, lat = a_numero(pr["Longitud"]), a_numero(pr["Latitud"])
        (lo1, lo2), (la1, la2) = CAJA_COORDENADAS["lon"], CAJA_COORDENADAS["lat"]
        m = lon.isna() | lat.isna() | ~lon.between(lo1, lo2) | ~lat.between(la1, la2)
        txt = lambda v: v.map(lambda z: "vacía" if pd.isna(z) else f"{z:.6f}")
        agregar(pr[m], "proyecto", "coordenadas", "Inconsistente",
                "Longitud " + txt(lon[m]) + ", latitud " + txt(lat[m]))
    if rc.get("estrato"):
        est = a_numero(pr["Estrato"])
        resid = pr["_usos_proy"].map(lambda s: bool(s & USOS_RESIDENCIALES))
        m = resid & (est.isna() | ~est.between(1, 6))
        agregar(pr[m], "proyecto", "estrato", "Incompleta",
                "Valor registrado: " + pr.loc[m, "Estrato"].fillna("vacío").astype(str))
    if rc.get("telefono_proyecto"):
        def tel_malo(t):
            nums = numeros_telefono(t)
            return not nums or all(len(set(n)) == 1 for n in nums)
        m = pr["Teléfono"].map(tel_malo)
        agregar(pr[m], "proyecto", "telefono_del_proyecto", "Inconsistente",
                "Valor registrado: " + pr.loc[m, "Teléfono"].fillna("vacío").astype(str))
    if rc.get("direccion_proyecto"):
        dirc = pr["DirecciónDelProyecto"].fillna("").astype(str)
        m = dirc.str.strip().eq("") | dirc.str.contains(r"\b[0-9A-Z]{4}\+[0-9A-Z]{2,3}\b", regex=True)
        agregar(pr[m], "proyecto", "direccion_proyecto", "Inconsistente",
                "Dirección sin nomenclatura: " + dirc[m].replace("", "vacía"))
    if rc.get("contactos"):
        bloques = contactos_listado(pr)
        tiene_tel = pd.Series(False, index=pr.index)
        malos = pd.Series("", index=pr.index)
        patron_mail = r"^[\w.\-+]+@[\w\-]+(\.[\w\-]+)+$"
        for bl in bloques:
            tiene_tel |= pr[bl["telefono"]].map(lambda t: any(len(set(n)) > 1 for n in numeros_telefono(t)))
            mail = pr[bl["correo"]].fillna("").astype(str).str.strip()
            mal = mail.ne("") & ~mail.str.match(patron_mail)
            malos[mal] = malos[mal] + mail[mal] + " "
        agregar(pr[~tiene_tel], "proyecto", "contactos", "Incompleta", "Ningún contacto con teléfono válido")
        m = malos.ne("")
        agregar(pr[m], "proyecto", "correo_contacto", "Inconsistente", "Correo mal escrito: " + malos[m].str.strip())

    if not registros:
        return pd.DataFrame()
    r = pd.concat(registros, ignore_index=True)
    nivel_orden = {"proyecto": 0, "etapa": 1, "tipo": 2}
    salida = pd.DataFrame({
        "longitud": a_numero(r["Longitud"]),
        "latitud": a_numero(r["Latitud"]),
        "codigo_proyecto": r["Código"],
        "nombre_proyecto": r["Proyecto"],
        "ciudad": r["Ciudad"],
        "codigo_etapa": r["_etapa"].where(r["_nivel"] != "proyecto"),
        "nombre_etapa": r["Etapa"].where(r["_nivel"] != "proyecto"),
        "estado_etapa": r["ES_Estado"].where(r["_nivel"] != "proyecto"),
        "idtipo": r["_idtipo"].where(r["_nivel"] == "tipo"),
        "nombre_tipo": r["TP_Tipo"].where(r["_nivel"] == "tipo"),
        "variable incompleta y/o inconsistente": r["_variable"],
        "nivel variable incompleta y/o inconsistente": r["_nivel"],
        "tipo de validación": r["_tipo"],
        "detalle": r["_detalle"],
    })
    salida["_o"] = r["_nivel"].map(nivel_orden)
    salida = salida.sort_values(["codigo_proyecto", "_o", "codigo_etapa", "idtipo"], kind="stable").drop(columns="_o")
    return salida.reset_index(drop=True)


# 2. CONSTRUCCIÓN DE LA BASE
def mes_recoleccion(listado):
    if MES_RECOLECCION:
        return MES_RECOLECCION
    corte = a_fecha(listado["FechaCorteCenso"]).mode().iloc[0]
    sig = corte + pd.DateOffset(months=1)
    return sig.year, sig.month


def construir_base(lp, asg, uni_proy, uni_etapa, inc, anio, mes):
    lp = lp.copy()
    lp["Código"] = lp["Código"].str.strip()
    lp["_orden"] = range(len(lp))
    lp["_etapa"] = a_entero(lp["CódigoEtapa"])

    corte = a_fecha(lp["FechaCorteCenso"]).mode().iloc[0].strftime("%Y-%m-%d")
    nom_mes = MESES[mes - 1]

    # ---- Asignación a nivel proyecto
    asg = asg.copy()
    asg["codigo"] = asg["codigo"].astype(str).str.strip()
    a = asg.drop_duplicates("codigo").set_index("codigo")
    num = lambda c: pd.to_numeric(a[c], errors="coerce").fillna(0) if c in a.columns else pd.Series(0, index=a.index)

    cod = lp["Código"]
    b = pd.DataFrame(index=lp.index)
    b["Responsable recolección"] = cod.map(a["Encuestadora"]).fillna("Sin asignar")
    norm_cia = lambda x: x.fillna("").astype(str).str.upper().str.replace(r"\s+", " ", regex=True).str.strip()
    cias = set(norm_cia(pd.Series(COMPANIAS_INFORME_COMERCIAL)))
    vend_ok = norm_cia(lp["CompVendedora"]).isin(cias)
    proy_informe = set(cod[vend_ok])
    con_informe = cod.isin(proy_informe)
    b["Responsable Informe"] = con_informe.map({True: RESPONSABLE_INFORME, False: None})
    b["Código"] = cod
    b["PUNTO DE EQUILIBRIO"] = cod.map(num("Preventa_Equi").gt(0)).fillna(False).map({True: "X", False: None})
    b["ALERTA LANZAMIENTO"] = cod.map(num("Uni_IniVentas").gt(0)).fillna(False).map({True: "X", False: None})
    b["Informe comercial"] = con_informe.map({True: "X", False: None})
    b["Nombre Proyecto"] = lp["Proyecto"]

    # Unidades: base total; respaldo = asignación (proyecto) y suma de tipos (etapa)
    resp_proy = cod.map(pd.to_numeric(a["Unidades"], errors="coerce")) if "Unidades" in a.columns else None
    resp_etapa = lp["_etapa"].map(a_numero(lp["TP_NumUnidades"]).groupby(lp["_etapa"]).sum())
    if uni_proy is not None:
        b["Unidades Proyecto"] = cod.map(uni_proy).astype("Float64").fillna(resp_proy)
        b["Unidades etapa_tmp"] = lp["_etapa"].map(uni_etapa).astype("Float64").fillna(resp_etapa)
    else:
        b["Unidades Proyecto"] = resp_proy
        b["Unidades etapa_tmp"] = resp_etapa

    b["Ciudad"] = lp["Ciudad"]
    b["Zona"] = lp["Zona"]
    b["Dirección Proyecto"] = lp["DirecciónDelProyecto"]
    b["Dirección Sala de Ventas"] = lp["DirecciónSalaVentas"]
    b["Teléfono proyecto"] = lp["Teléfono"].map(telefono)
    b["Longitud"] = a_numero(lp["Longitud"])
    b["Latitud"] = a_numero(lp["Latitud"])
    b["Error de Coordenada"] = None
    b["Estrato"] = a_entero(lp["Estrato"])
    b["Compañia constructora"] = lp["CompConstructora"]
    b["Compania vendedora"] = lp["CompVendedora"]
    b["Código etapa"] = lp["_etapa"]
    b["Nombre De La Etapa"] = lp["Etapa"]
    b["Unidades etapa"] = b.pop("Unidades etapa_tmp")
    b["destino_etapa"] = lp["DestinoEtapa"]
    b["Estado"] = lp["ES_Estado"]
    b["Estado actual"] = None
    b["Fase"] = lp["FA_Fase"]
    b["Fase actual"] = None
    b["% Avance de obra"] = None
    b["Fecha inicio Ventas"] = a_fecha(lp["FechaInicioVentas"])
    b["Fecha inicio Ventas (actualizada)"] = None
    b["Fecha Inicio Construcción"] = a_fecha(lp["FechaInicioConstrucción"])
    b["Fecha Inicio Construcción (actualizada)"] = None
    b["Fecha fin construcción"] = a_fecha(lp["FechaFinConstrucción"])
    b["Fecha fin construcción (actualizada)"] = None
    b["Fecha entrega"] = a_fecha(lp["FechaEntregaConstrucción"])
    b["Fecha entrega (actualizada)"] = None
    b["nombre tipo"] = lp["TP_Tipo"].map(lambda v: int(v) if isinstance(v, str) and v.strip().isdigit() else v)
    b["Id_Tipo"] = a_entero(lp["Id_TIpo"])
    b["uso"] = lp["TP_Uso"]
    b["unidades por tipo"] = a_entero(lp["TP_NumUnidades"])
    b["unidades por tipo (actualizada)"] = None
    b["Área tipo"] = a_numero(lp["TP_Área"])
    b["area por tipo (actualizada)"] = None
    b["Tipo Vivienda"] = lp["TP_TipoVivienda"]
    b["Verificación Tipo de Vivienda"] = None
    b[f"Precio {corte}"] = a_numero(lp["Precio"])
    b["Precio (actualizado)"] = None
    b[f"ventas {corte}"] = a_entero(lp["Ventas"])
    b[f"Ventas {nom_mes} {anio}"] = None
    b[f"Renuncias {corte}"] = a_entero(lp["Renuncias"])
    b[f"Renuncias {nom_mes} {anio}"] = None
    b[f"Saldo {corte}"] = a_entero(lp["Saldo"])
    b[f"Saldo {nom_mes.capitalize()} {anio}"] = None
    b["Estado de actualización"] = None
    b["Ajuste Requerido"] = None
    b["Observaciones"] = None
    for camp in CAMPANAS:
        b[camp["encabezado"]] = None

    for k, bl in enumerate(contactos_listado(lp), start=1):
        sfx = "" if k <= 2 else " "     # mismos encabezados de la base histórica
        b[f"Nombre Contacto {k}"] = lp[bl["nombre"]]
        b[f"Cargo{sfx}#{k}"] = lp[bl["cargo"]]
        b[f"Teléfono{sfx}#{k}"] = lp[bl["telefono"]].map(telefono)
        b[f"Correo{sfx}#{k}"] = lp[bl["correo"]]
        b[f"Verificación contacto {k}"] = None

    # ---- Marcas de formato (no son columnas de la salida)
    marcas = pd.DataFrame(index=lp.index)
    marcas["inicio_obra"] = cod.map(num("Uni_IniConstr").gt(0)).fillna(False).astype(bool)
    todas_proy = lp.groupby("Código")["ES_Estado"].agg(lambda s: s.notna().all() and (s == "Proyectado").all())
    marcas["proyectado"] = cod.map(todas_proy).fillna(False).astype(bool)
    proy_inc = set(inc["codigo_proyecto"].astype(str).str.strip()) if inc is not None and len(inc) else set()
    marcas["inconsistencia"] = cod.isin(proy_inc)
    marcas["modalidad"] = cod.map(a["Modalidad recolección"]) if "Modalidad recolección" in a.columns else None

    # ---- Orden: por código de proyecto, conservando el orden de la plataforma dentro del proyecto
    orden = pd.DataFrame({"c": cod, "o": lp["_orden"]}).sort_values(["c", "o"], kind="stable").index
    b, marcas = b.loc[orden].reset_index(drop=True), marcas.loc[orden].reset_index(drop=True)

    # ---- Proyectos de la plataforma que no están en la asignación
    nuevos = sorted(set(cod) - set(a.index))
    if nuevos:
        print(f"  [AVISO] {len(nuevos)} proyectos del listado no están en la asignación (quedan 'Sin asignar'): {', '.join(nuevos[:20])}{' ...' if len(nuevos) > 20 else ''}")

    # ---- Hoja de inconsistencias con su asignación
    if inc is not None and len(inc):
        c_inc = inc["codigo_proyecto"].astype(str).str.strip()
        inc = inc.copy()
        inc["Asignación"] = c_inc.map(a["Encuestadora"]).fillna("Sin asignar")
        inc["Asignación compartida"] = c_inc.isin(proy_informe).map({True: RESPONSABLE_INFORME, False: 0})

    return b, marcas, inc, corte


# 3. ESCRITURA DEL EXCEL
COLUMNAS_AMARILLAS = {
    "Longitud", "Latitud", "Error de Coordenada", "Estado actual", "Fase actual", "% Avance de obra",
    "Fecha inicio Ventas (actualizada)", "Fecha Inicio Construcción (actualizada)",
    "Fecha fin construcción (actualizada)", "Fecha entrega (actualizada)",
    "unidades por tipo (actualizada)", "area por tipo (actualizada)",
    "Verificación Tipo de Vivienda", "Precio (actualizado)",
}
COLUMNAS_VERDES = {"Estado de actualización", "Ajuste Requerido"}
COLUMNAS_ALERTA = {"PUNTO DE EQUILIBRIO", "ALERTA LANZAMIENTO", "Estrato"}
ANCHOS = {
    "Responsable recolección": 17.5, "Responsable Informe": 11.7, "Código": 9.5, "PUNTO DE EQUILIBRIO": 12.4,
    "ALERTA LANZAMIENTO": 14.2, "Informe comercial": 11.2, "Nombre Proyecto": 14.3, "Unidades Proyecto": 10,
    "Dirección Proyecto": 14.7, "Observaciones": 17.5,
}


def es_amarilla(enc):
    return enc in COLUMNAS_AMARILLAS or bool(re.match(r"^(Ventas|Renuncias|Saldo) [a-zA-Z]+ \d{4}$", enc))


def escribir_hoja_base(wb, nombre_hoja, b, marcas):
    ws = wb.create_sheet(nombre_hoja)
    encabezados = [re.sub(r"#\d+$", "", c) for c in b.columns]
    n_col = len(encabezados)
    ult = len(b) + 2
    idx = {c: i + 1 for i, c in enumerate(b.columns)}
    letra = {c: get_column_letter(i) for c, i in idx.items()}

    # Fila 1: convenciones
    ws.cell(1, idx["Código"], "ALERTA INICIO DE OBRA").fill = FILL_INICIO_OBRA
    ws.cell(1, idx["Nombre Proyecto"], "PROYECTADOS - RECOLECCIÓN TOTAL DEL PROYECTO").fill = FILL_PROYECTADO
    if CAMPANAS:
        c1 = idx[CAMPANAS[0]["encabezado"]]
        c2 = idx[CAMPANAS[-1]["encabezado"]]
        ws.cell(1, c1, "CAMPAÑAS").fill = FILL_CAMPANAS
        ws.cell(1, c1).font = Font(bold=True, color="FFFFFFFF")
        ws.cell(1, c1).alignment = Alignment(horizontal="center")
        if c2 > c1:
            ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
    for c in (idx["Código"], idx["Nombre Proyecto"]):
        ws.cell(1, c).font = Font(bold=True)
    if marcas["inconsistencia"].any():
        cel = ws.cell(1, idx["Compañia constructora"], "LETRA ROJA EN CÓDIGO Y NOMBRE: PROYECTO CON INCONSISTENCIAS")
        cel.font = Font(bold=True, color="FFC00000")

    # Fila 2: encabezados
    nombres_campana = {c["encabezado"] for c in CAMPANAS}
    for j, enc in enumerate(encabezados, start=1):
        col = b.columns[j - 1]
        cel = ws.cell(2, j, enc)
        color = AZUL_TEXTO
        if col in ("Responsable Informe", "Informe comercial"):
            color = "FFC00000" if col == "Responsable Informe" else "FFFF0000"
        if es_amarilla(col):
            cel.fill = FILL_AMARILLO
        elif col in COLUMNAS_VERDES or col in nombres_campana:
            cel.fill = FILL_VERDE
            color = "FFFFFFFF"
        elif col in COLUMNAS_ALERTA:
            cel.fill = FILL_NARANJA_CLARO
        elif col == "Informe comercial":
            cel.fill = FILL_CIAN
        cel.font = Font(bold=True, color=color)
        cel.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        if not (re.search(r"#\d+$", col) or col.startswith(("Nombre Contacto", "Verificación contacto"))):
            cel.border = BORDE
        ws.column_dimensions[get_column_letter(j)].width = ANCHOS.get(
            col, 22 if col.startswith(("Verificación contacto", "Nombre Contacto")) else
            next((c.get("ancho", 20) for c in CAMPANAS if c["encabezado"] == col), 12.5))
    ws.row_dimensions[2].height = 43

    # Datos
    for fila in b.itertuples(index=False, name=None):
        ws.append([limpiar(v) for v in fila])

    # Formatos de número
    formatos = {}
    for c in b.columns:
        if c.startswith("Fecha") and "actualizada" not in c:
            formatos[c] = "dd/mm/yyyy"
        elif c.startswith("Precio") and "actualizado" not in c:
            formatos[c] = "#,##0"
    for c, fmt in formatos.items():
        j = idx[c]
        for r in range(3, ult + 1):
            ws.cell(r, j).number_format = fmt

    # Marcas: inicio de obra, proyectados e inconsistencias
    jc, jg = idx["Código"], idx["Nombre Proyecto"]
    for i, m in enumerate(marcas.itertuples(index=False)):
        r = i + 3
        if m.inicio_obra:
            ws.cell(r, jc).fill = FILL_INICIO_OBRA
        if m.proyectado:
            ws.cell(r, jg).fill = FILL_PROYECTADO
        if m.inconsistencia:
            ws.cell(r, jc).font = FONT_ROJA
            ws.cell(r, jg).font = FONT_ROJA

    # Listas desplegables
    def lista(col, opciones):
        dv = DataValidation(type="list", formula1='"' + ",".join(opciones) + '"', allow_blank=True)
        dv.error, dv.errorTitle, dv.showErrorMessage = "Seleccione una opción de la lista.", "Valor no válido", True
        ws.add_data_validation(dv)
        dv.add(f"{letra[col]}3:{letra[col]}{ult}")

    lista("Estado de actualización", OPCIONES_ESTADO_ACTUALIZACION)
    lista("Ajuste Requerido", OPCIONES_AJUSTE_REQUERIDO)
    lista("Error de Coordenada", ["SI"])
    for camp in CAMPANAS:
        col = camp["encabezado"]
        if camp["tipo"] == "lista":
            lista(col, camp["opciones"])
        elif camp["tipo"] == "formula":
            dv = DataValidation(type="custom", formula1=camp["formula"].format(col=letra[col]), allow_blank=True)
            dv.error = camp.get("mensaje_error", "Valor no válido.")
            dv.errorTitle, dv.showErrorMessage = "Valor no válido", True
            ws.add_data_validation(dv)
            dv.add(f"{letra[col]}3:{letra[col]}{ult}")

    # Verificación de contactos: OK en verde, REVISAR en rojo
    verif = [letra[c] for c in b.columns if c.startswith("Verificación contacto")]
    rango = " ".join(f"{l}3:{l}{ult}" for l in verif)
    primera = verif[0]
    ws.conditional_formatting.add(rango, FormulaRule(
        formula=[f'NOT(ISERROR(SEARCH("OK",{primera}3)))'],
        fill=PatternFill("solid", bgColor="FFC6EFCE"), font=Font(color="FF006100")))
    ws.conditional_formatting.add(rango, CellIsRule(
        operator="equal", formula=['"REVISAR"'],
        fill=PatternFill("solid", bgColor="FFFFC7CE"), font=Font(color="FFC00000")))

    ws.freeze_panes = "L3"
    ws.auto_filter.ref = f"A2:{get_column_letter(n_col)}{ult}"
    ws.sheet_view.zoomScale = 80
    return ws


def escribir_hoja_inconsistencias(wb, inc):
    ws = wb.create_sheet("Inconsistencias-Completitud")
    ws.append(list(inc.columns))
    for fila in inc.itertuples(index=False, name=None):
        ws.append([limpiar(v) for v in fila])
    anchos = {"nombre_proyecto": 28, "nombre_etapa": 20, "nombre_tipo": 16, "detalle": 55,
              "variable incompleta y/o inconsistente": 30, "nivel variable incompleta y/o inconsistente": 14,
              "tipo de validación": 14}
    colores = {"Incompleta": "FFFFEB9C", "Inconsistente": "FFFFC7CE", "Verificar": "FFDDEBF7"}
    j_tipo = list(inc.columns).index("tipo de validación") + 1
    for j, c in enumerate(inc.columns, start=1):
        cel = ws.cell(1, j)
        cel.font = Font(bold=True, color="FFFFFFFF")
        cel.fill = PatternFill("solid", fgColor="FF002060")
        cel.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = anchos.get(c, 13)
    for r in range(2, len(inc) + 2):
        cel = ws.cell(r, j_tipo)
        if cel.value in colores:
            cel.fill = PatternFill("solid", fgColor=colores[cel.value])
    ws.row_dimensions[1].height = 45
    ws.freeze_panes = "F2"
    ws.auto_filter.ref = f"A1:{get_column_letter(inc.shape[1])}{len(inc) + 1}"


def guardar(ruta, nombre_hoja, b, marcas, inc):
    wb = Workbook()
    wb.remove(wb.active)
    escribir_hoja_base(wb, nombre_hoja, b, marcas)
    if inc is not None and len(inc):
        escribir_hoja_inconsistencias(wb, inc)
    wb.save(ruta)
    print(f"  Guardado: {os.path.basename(ruta)} ({len(b):,} filas)")


# 4. PROCESO PRINCIPAL
def main():
    t0 = datetime.now()
    print("=" * 70)
    print("BASE DE APOYO - CENSO COORDENADA URBANA")
    print("=" * 70)

    print("\n[1/4] Lectura de insumos")
    r_listado = buscar_archivo(PATRON_LISTADO)
    r_asig = buscar_archivo(PATRON_ASIGNACION)
    r_bt = buscar_archivo(PATRON_BASE_TOTAL, obligatorio=False)
    for etiqueta, r in [("Listado", r_listado), ("Asignación", r_asig), ("Base total", r_bt)]:
        print(f"  - {etiqueta}: {os.path.basename(r) if r else 'no encontrado'}")

    lp = leer_listado(r_listado)
    asg = leer_asignacion(r_asig)
    uni_proy, uni_etapa, id_proy = leer_unidades_base_total(r_bt)
    if uni_proy is None:
        print("  [AVISO] Unidades proyecto se toman de la asignación y unidades etapa de la suma de tipos del listado.")

    print("\n[2/4] Validación de completitud e inconsistencias")
    corte_ts = a_fecha(lp["FechaCorteCenso"]).mode().iloc[0]
    inc = generar_inconsistencias(lp, corte_ts)
    if id_proy is not None and len(inc):
        inc.insert(0, "id proyecto", inc["codigo_proyecto"].map(id_proy))
    if len(inc):
        print(f"  {len(inc):,} registros en {inc['codigo_proyecto'].nunique():,} proyectos")
        resumen = inc.groupby(["tipo de validación", "variable incompleta y/o inconsistente"]).agg(
            registros=("codigo_proyecto", "size"), proyectos=("codigo_proyecto", "nunique"))
        for (tv, var), r in resumen.iterrows():
            print(f"     {tv:<14}{var:<34}{r.registros:>6} registros {r.proyectos:>5} proyectos")

    print("\n[3/4] Construcción de la base")
    anio, mes = mes_recoleccion(lp)
    nom_mes = MESES[mes - 1].capitalize()
    b, marcas, inc, corte = construir_base(lp, asg, uni_proy, uni_etapa, inc, anio, mes)
    print(f"  Corte de la información: {corte} | Mes de recolección: {nom_mes} {anio}")

    print("\n  Resumen de la base")
    proy = lambda m: b.loc[m, "Código"].nunique()
    print(f"  Proyectos: {b['Código'].nunique():,} | Etapas: {b['Código etapa'].nunique():,} | Filas: {len(b):,}")
    print(f"  Punto de equilibrio:            {proy(b['PUNTO DE EQUILIBRIO'].notna()):>5} proyectos")
    print(f"  Alerta lanzamiento:             {proy(b['ALERTA LANZAMIENTO'].notna()):>5} proyectos")
    print(f"  Alerta inicio de obra:          {proy(marcas['inicio_obra']):>5} proyectos")
    print(f"  Informe comercial (constructora):{proy(b['Informe comercial'].notna()):>4} proyectos")
    print(f"  Proyectados (recolección total): {proy(marcas['proyectado']):>4} proyectos")
    print(f"  Con inconsistencias:            {proy(marcas['inconsistencia']):>5} proyectos")
    print("  Proyectos por responsable:")
    for k, v in b.drop_duplicates("Código")["Responsable recolección"].value_counts().items():
        print(f"     {k:<15}{v:>5}")

    print("\n[4/4] Escritura")
    salida = os.path.join(CARPETA, f"BASE DE APOYO GENERAL {nom_mes.upper()}.xlsx")
    guardar(salida, nom_mes, b, marcas, inc)
    if GENERAR_BASES_POR_MODALIDAD and marcas["modalidad"].notna().any():
        for nombre, modalidades in MODALIDADES.items():
            filtro = marcas["modalidad"].isin(modalidades)
            if not filtro.any():
                continue
            b_m = b[filtro].reset_index(drop=True)
            m_m = marcas[filtro].reset_index(drop=True)
            inc_m = inc[inc["codigo_proyecto"].astype(str).isin(set(b_m["Código"]))] if inc is not None and len(inc) else None
            ruta = os.path.join(CARPETA, f"BASE DE APOYO {nombre} {nom_mes.upper()}.xlsx")
            guardar(ruta, nom_mes, b_m, m_m, inc_m)

    print(f"\nProceso terminado en {(datetime.now() - t0).seconds} s.")


if __name__ == "__main__":
    main()

"""
migracion_lre_dt.py
Migración desde LRE DT — Etapa 1: Armado del maestro.

1. Pide todos los CSV del Libro de Remuneraciones Electrónico descargados desde la DT.
2. Verifica que el nombre de CADA archivo incluya año-mes; si alguno no cumple,
   aborta todo el proceso ("Nombre de archivo no cumple los requisitos").
   Todos los archivos deben ser del mismo año; si no, aborta ("Los archivos son de años distintos").
3. En cada archivo busca el encabezado y, si no está arriba, lo deja como primera fila.
4. Consolida todos los archivos en uno solo con "Mes de proceso" (yyyy-mm) como primera columna.
   Agrega MpRut_entrada (Mes de proceso + Rut) después de Rut trabajador(1101), en verde claro.
5. Descarga el consolidado en Excel.

6. El usuario elige el rango de meses corridos a procesar (uno, varios o todos). Los cálculos usan
   todos los meses subidos como historia; el maestro solo trae el rango elegido.

7. Valida la cuadratura del Total líquido (5501) con dos fórmulas (Totales DT y Detalle por Tipo de
   equiv_conceptos.xlsx). Si no cuadra: advertencia, celda en rojo y registro en el log; el proceso sigue.

Ejecutar:  streamlit run migracion_lre_dt.py
"""

import io
import os
import re
import traceback
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ─────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────
MSG_NOMBRE_INVALIDO = "Nombre de archivo no cumple los requisitos"
MSG_ANIOS_DISTINTOS = "Los archivos son de años distintos"
COL_MES_PROCESO = "Mes de proceso"
COL_RUT = "Rut trabajador(1101)"
COL_MP_RUT = "MpRut_entrada"            # Mes de proceso + Rut trabajador (concatenados)

# Columnas agregadas por el programa (no vienen de la DT) → se pintan verde claro en el Excel
COL_AFP_DT = "(1141)"                   # código AFP en el LRE → columna 'AFP(1141)'
COL_NOMBRE_AFP = "nombreafp_entrada"    # afp_id_rex buscado en Instituciones.xlsx, hoja AFP

COL_PORC_AFP = "porcafp_entrada"        # cot_hist_afp de cot_afp_hist.xlsx
COL_SIS = "Sis_entrada"                 # sis_hist de cot_afp_hist.xlsx

COL_SALUD_DT = "(1143)"                 # código salud en el LRE → 'FONASA - ISAPRE(1143)'
COL_NOMBRE_SALUD = "nombresalud_entrada"  # salud_id_rex de Instituciones.xlsx, hoja SALUD
COL_CAJA_DT = "(1110)"                  # código CCAF en el LRE → 'CCAF(1110)'
COL_NOMBRE_CAJA = "nombrecaja_entrada"  # caja_id_rex de Instituciones.xlsx, hoja CAJAS
COL_MUTUAL_DT = "(1152)"                # código mutual en el LRE → 'Org. administrador ley 16.744(1152)'
COL_NOMBRE_MUTUAL = "nombreMUTUALa_entrada"  # mutual_id_rex de Instituciones.xlsx, hoja MUTUALES
COL_PORC_MUTUAL = "Porcmutual_entrada"  # 'Cotización Mutual' de listado_empresas, buscando Empresa_entrada

# Columnas desde Parámetros mensuales (buscando por Mes de proceso = mes_Proc); van después de (5565), en este orden
COL_ULTIMA_LRE = "(5565)"               # 'Total indemnizaciones no tributables(5565)'
PARAMETROS_A_TRAER = [                  # (columna en parametrosMesuales, columna nueva)
    ("topeImp_pesos_afp",   "topeimp_entrada"),
    ("topeCes_pesos",       "topeces_entrada"),
    ("topeSalud_pesos",     "topesalud_entrada"),
    ("aporte_Ccaf",         "porcAportecaja_entrada"),
    ("Aporte AFP",          "aporteAfp_entrada"),
    ("Seg Social Exp vida", "aporteExpvida_entrada"),
    ("aporteFAPPBAC",       "aporteFappbac_entrada"),
]
COL_REBAJA_LLSS = "rebajallss_entrada"
COL_IMPO_VALIDADO = "impo_validado_entrada"   # min(5210 + 5220, topeimp_entrada [− impoMesAnt si 1116 > 0]); va justo después de (5565)
COL_BASECES_VALIDADO = "baseces_validado_entrada"   # min(5210 + 5220, topeces_entrada [− impoMesAnt si 1116 > 0]); va después de topeces_entrada

# Último mes imponible sin licencia (va después de 'Nro días de licencia médica en el mes(1116)')
COL_DIAS_LIC_DT = "(1116)"
COL_IMP_TRIB_DT = "(5210)"              # 'Total haberes imponibles y tributables(5210)'
COL_ULT_IMP_SIN_LIC = "ultImpSinLic_entrada"
COL_IMP_MES_ANT_LIC = "impoMesAntporDdeLic_entrada"   # (ultImpSinLic_entrada / 30) × días licencia(1116); va después de ultImpSinLic_entrada
COL_IMPONIBLE_LIC = "imponibleLic_entrada"   # si 1116 > 0: impoMesAntporDdeLic_entrada + 5210 + 5220 (con tope); si no, 0
COL_IMP_NO_TRIB_DT = "(5220)"           # 'Total haberes imponibles no tributables(5220)'
TXT_IMP_NO_ENCONTRADO = "imponible no encontrado"
AMARILLO = "FFFF00"

# Sueldo de contrato (va después de 'Tasa indemnización a todo evento(1132)')
COL_TASA_IND_DT = "(1132)"
COL_SUELDO_DT = "(2101)"
COL_DIAS_TRAB_DT = "(1115)"
COL_SUELDO_CONTRATO = "sueldoContrato_entrada"
TXT_SUELDO_NO_ENCONTRADO = "sueldo no encontrado"

# Datos que pueden quedar "no encontrados" y completarse a mano en la ventana emergente
DATOS_MANUALES = {
    # pedir=False: no se pide en la ventana; se resuelve al ingresar el sueldo de contrato del mismo Rut
    COL_ULT_IMP_SIN_LIC: {"texto": TXT_IMP_NO_ENCONTRADO, "etiqueta": "Último imponible sin licencia", "pedir": False},
    COL_SUELDO_CONTRATO: {"texto": TXT_SUELDO_NO_ENCONTRADO, "etiqueta": "Sueldo de contrato", "pedir": True},
}
NARANJO_CLARO = "FCE4D6"                # celda ultImpSinLic_entrada ingresada manualmente
CLAVE_IMP_MANUAL = "imponibles_manuales"  # st.session_state: {rut normalizado: imponible}
# Último imponible sin licencia ingresado por el usuario (registros con licencia sin mes anterior sin licencia)
CLAVE_ULT_IMP_MANUAL = "ult_imp_manuales"   # st.session_state: {rut normalizado: último imponible sin licencia}
CLAVE_ULT_IMP_MODO = "ult_imp_modo"         # st.session_state: None (sin elegir) | "manual" | "contrato"
FILAS_ULT_IMP_MANUAL = "__ult_imp_manual__"  # clave interna de filas_manuales (posiciones con imponible ingresado)
COL_PLANT_RUT = "Rut trabajador"
COL_PLANT_ULT_IMP = "Último imponible sin licencia"
ORIGEN_ULT_IMP_MANUAL = "Último imponible ingresado manualmente (con tope)"
CODIGOS_REBAJA_LLSS = ["(3141)", "(3143)", "(3151)", "(3156)", "(3158)", "(3167)", "(3154)"]

# Validación inicial de la Lista de conceptos (Rex+): estos aportes del empleador NO deben tener Código LRE
CONCEPTOS_SIN_LRE = ["aporteAFPemp", "aporteFAPPCEV", "aporteFAPPBAC", "aportesegurocovid",
                     "reliquidaAporteAFP", "reliquidaAporteCEV", "reliquidaAporteBAC"]
COL_LC_CONCEPTO = "Concepto"
COL_LC_CODIGO_LRE = "Código LRE"

# Búsquedas simples en Instituciones.xlsx: (columna LRE, hoja, columna clave, campo a traer, columna nueva)
BUSQUEDAS_INSTITUCIONES = [
    (COL_SALUD_DT, "SALUD", "salud_cod_dt", "salud_id_rex", COL_NOMBRE_SALUD),
    (COL_CAJA_DT,  "CAJAS", "caja_cod_dt",  "caja_id_rex",  COL_NOMBRE_CAJA),
    (COL_MUTUAL_DT, "MUTUALES", "mutual_cod_dt", "mutual_id_rex", COL_NOMBRE_MUTUAL),
]

COL_FECHA_INI_DT = "(1102)"             # 'Fecha inicio contrato(1102)'
COL_EMPRESA = "Empresa_entrada"         # listado_empleados: columna BG (Empresa)
COL_NUM_CONTRATO = "Numcontrato_entrada"  # listado_empleados: columna BE (Contrato)
COL_HORAS_SEM = "horasSema_entrada"     # listado_empleados: Horas Semanales (col. CE), misma búsqueda Rut + Fecha inicio
COL_TIPO_CONTRATO = "tipo_cont_entrada"         # listado_empleados: 'Tipo contr.', misma búsqueda Rut + Fecha inicio
COL_CAMBIO_INDEF = "fecha_camIndef_entrada"      # listado_empleados: 'Cambio a Indefin.' (fecha dd/mm/aaaa), misma búsqueda
# Columnas opcionales del listado de empleados (por nombre de encabezado) → (nombre interno, columna del maestro)
COLUMNAS_OPC_EMPLEADOS = [("Tipo contr.", COL_TIPO_CONTRATO), ("Cambio a Indefin.", COL_CAMBIO_INDEF)]
TIPO_CONTRATO_EXCLUIDO = "H"   # honorarios: se excluyen del listado de empleados

# Consulta directa de Rex+ que genera el listado de empleados en formato "Consulta Emp y Contratos"
NOMBRE_CONSULTA_EMPLEADOS = "Empleados para migrar LRE desde DT"
SQL_CONSULTA_EMPLEADOS = """Select
c.empleado as "Rut",
(select e."apellidoPate" ||' ' || e."apellidoMate" || ' ' || e.nombre ) as "Nombre Colaborador",
TO_CHAR(c."fechaInic", 'DD-MM-YYYY') as "Fecha inicio contrato",
c.contrato AS "N° Contrato",
emp.nombre as "Empresa",
c."horasSema" as "Horas semanales",
c."tipoCont" as "Tipo contr.",
TO_CHAR(c."fechaCambInde", 'DD-MM-YYYY') as "Cambio a Indefin."

From T$empleadoscontr as c
inner join T$empleados e on e.empleado = c.empleado
inner join T$empresas emp on emp.empresa = c.empresa"""
COL_ID_EMPRESA = "idEmpresa_entrada"    # listado_empresas: Empresa (código), buscando Empresa_entrada en Nombre

COLUMNAS_NUEVAS = [COL_MP_RUT, COL_ID_EMPRESA, COL_EMPRESA, COL_NUM_CONTRATO, COL_TIPO_CONTRATO, COL_CAMBIO_INDEF, COL_HORAS_SEM, COL_NOMBRE_AFP, COL_PORC_AFP, COL_SIS,
                   COL_NOMBRE_SALUD, COL_NOMBRE_CAJA, COL_NOMBRE_MUTUAL, COL_PORC_MUTUAL] \
                  + [nueva for _, nueva in PARAMETROS_A_TRAER] + [COL_REBAJA_LLSS, COL_ULT_IMP_SIN_LIC, COL_IMP_MES_ANT_LIC, COL_IMPONIBLE_LIC, COL_SUELDO_CONTRATO]
COLUMNAS_TASA = [COL_PORC_AFP, COL_SIS, COL_PORC_MUTUAL]  # en porcentaje (x 100), 2 decimales en el Excel

# Cuadratura del Total líquido (5501) — van después de 'Total líquido(5501)'
COL_LIQUIDO_DT = "(5501)"
COL_TOTAL_DESC_DT = "(5301)"
CODIGOS_HABERES_TOT = ["(5210)", "(5220)", "(5230)", "(5240)"]
COL_DIF_LIQ_TOT = "difLiqTotales_entrada"    # (5210+5220+5230+5240) − 5301 − 5501
COL_DIF_LIQ_DET = "difLiqDetalle_entrada"    # (Haber afecto + Haber exento) − (Descuento + Descuento Legal) − 5501
COL_COMPENSA = "compensaSobre_entrada"      # ajuste: si 5501 = 0 y difLiqTotales < 0 → −difLiqTotales (haber compensaSobre)
COLUMNAS_NUEVAS += [COL_COMPENSA, COL_DIF_LIQ_TOT, COL_DIF_LIQ_DET, COL_IMPO_VALIDADO, COL_BASECES_VALIDADO]
CLAVE_COMPENSA = "ajuste_compensa_sobre"     # st.session_state: firma de los casos con el ajuste aplicado

# Desglose del AFC - Aporte empleador (4151) — van inmediatamente después de la columna 4151
COL_AFC_EMPLEADOR_DT = "(4151)"
COL_FACTOR_CES = "factor_ces_entrada"          # 2.4 contrato indefinido ("I"); 3 plazo fijo ("F") u obra ("O")
COL_BASE_CES_CALC = "base_ces_calc_entrada"    # round(4151 × 100 / factor_ces_entrada)
COL_CES_APORTE_CI = "cesAporteCi"              # base_ces_calc_entrada × tasa CI (1,6% si factor 2,4; 2,8% si factor 3)
COL_CES_APORTE_SOL = "cesAporteSol"            # base_ces_calc_entrada × tasa Sol (0,8% si factor 2,4; 0,2% si factor 3)
FACTOR_CES_INDEFINIDO = 2.4
FACTOR_CES_PLAZO_FIJO = 3
# factor → (tasa cuenta individual %, tasa fondo solidario %)
TASAS_CES_POR_FACTOR = {FACTOR_CES_INDEFINIDO: (1.6, 0.8), FACTOR_CES_PLAZO_FIJO: (2.8, 0.2)}
TOLERANCIA_CES = 1   # ± pesos en la validación 4151 = cesAporteCi + cesAporteSol
COLUMNAS_NUEVAS += [COL_FACTOR_CES, COL_BASE_CES_CALC, COL_CES_APORTE_CI, COL_CES_APORTE_SOL]
TIPOS_SUMA = {"Haber afecto": 1, "Haber exento": 1, "Descuento": -1, "Descuento Legal": -1}
CODIGOS_NO_SUMAN = {"5501", "3164", "3167"}  # 5501 = control · 3164 informativo · 3167 rebaja zona extrema
TOLERANCIA_LIQ = 1
ROJO_CLARO = "F8CBAD"
VERDE_CLARO = "C6EFCE"
MARCA_ENCABEZADO = "Rut trabajador"      # texto que identifica la fila de encabezado del LRE
SEPARADOR = ";"

MESES = {
    "enero": "01", "ene": "01",
    "febrero": "02", "feb": "02",
    "marzo": "03", "mar": "03",
    "abril": "04", "abr": "04",
    "mayo": "05", "may": "05",
    "junio": "06", "jun": "06",
    "julio": "07", "jul": "07",
    "agosto": "08", "ago": "08",
    "septiembre": "09", "setiembre": "09", "sept": "09", "sep": "09", "set": "09",
    "octubre": "10", "oct": "10",
    "noviembre": "11", "nov": "11",
    "diciembre": "12", "dic": "12",
}
_RE_MES = "|".join(sorted(MESES, key=len, reverse=True))   # más largas primero


# ─────────────────────────────────────────────
# TABLA DE INSTITUCIONES (data/Instituciones.xlsx)
# ─────────────────────────────────────────────
DIR_DATA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
RUTA_INSTITUCIONES = os.path.join(DIR_DATA, "Instituciones.xlsx")
RUTA_EQUIV = os.path.join(DIR_DATA, "equiv_conceptos.xlsx")
COLS_COT_AFP_HIST = ["id_afp_hist", "cot_hist_afp", "sis_hist"]
COLS_PARAMETROS = ["mes_Proc"] + [col for col, _ in PARAMETROS_A_TRAER]

# hoja → (columnas obligatorias, columna código DT)
HOJAS_INSTITUCIONES = {
    "AFP":      (["afp_cod_dt", "afp_id_rex", "afp_nombre", "afp_rut", "afp_codPrev", "afp_cot"], "afp_cod_dt"),
    "SALUD":    (["salud_cod_dt", "salud_id_rex", "salud_nombre", "salud_rut", "salud_cod_prev"], "salud_cod_dt"),
    "CAJAS":    (["caja_cod_dt", "caja_id_rex", "caja_nombre", "caja_rut", "caja_cod_prev"], "caja_cod_dt"),
    "MUTUALES": (["mutual_cod_dt", "mutual_id_rex", "mutual_nombre", "mutual_rut", "mutual_cod_prev"], "mutual_cod_dt"),
}


class ErrorArchivo(Exception):
    """Error de estructura en un archivo DT."""


def _cod(valor):
    """Normaliza un código a texto sin decimales ni espacios: 31 / 31.0 / ' 31 ' → '31'."""
    if pd.isna(valor):
        return ""
    txt = str(valor).strip()
    return txt[:-2] if txt.endswith(".0") else txt


def cargar_instituciones(ruta=RUTA_INSTITUCIONES):
    """
    Lee Instituciones.xlsx (hojas AFP, SALUD, CAJAS, MUTUALES).
    Todo se lee como texto para conservar ceros a la izquierda (códigos Previred '03', '08').
    Solo afp_cot se convierte a número (tasa %).
    Retorna dict {hoja: DataFrame}. Lanza ErrorArchivo si falta el archivo, una hoja o una columna.
    """
    if not os.path.exists(ruta):
        raise ErrorArchivo(f"No se encontró el archivo de instituciones: {ruta}")
    hojas = pd.read_excel(ruta, sheet_name=None, dtype=str)
    tablas = {}
    for hoja, (cols_req, col_cod) in HOJAS_INSTITUCIONES.items():
        if hoja not in hojas:
            raise ErrorArchivo(f"Instituciones.xlsx no tiene la hoja '{hoja}'.")
        df = hojas[hoja]
        df.columns = [str(c).strip() for c in df.columns]
        faltan = [c for c in cols_req if c not in df.columns]
        if faltan:
            raise ErrorArchivo(f"Instituciones.xlsx, hoja '{hoja}': faltan columnas {faltan}.")
        df = df.dropna(how="all").fillna("")
        for c in df.columns:
            df[c] = df[c].astype(str).str.strip()
        df[col_cod] = df[col_cod].map(_cod)
        if "afp_cot" in df.columns:
            df["afp_cot"] = pd.to_numeric(df["afp_cot"].str.replace(",", ".", regex=False), errors="coerce")
        tablas[hoja] = df.reset_index(drop=True)
    return tablas


def cargar_cot_afp_hist(archivo):
    """
    Lee el archivo subido de cotizaciones históricas AFP y SIS (ej. cot_afp_hist.xlsx).
    Clave id_afp_hist = mes + id AFP (ej. '2026-01capital'). cot_hist_afp y sis_hist como número.
    """
    archivo.seek(0)
    df = pd.read_excel(archivo, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    faltan = [c for c in COLS_COT_AFP_HIST if c not in df.columns]
    if faltan:
        raise ErrorArchivo(f"{archivo.name}: faltan columnas {faltan}.")
    df = df.dropna(subset=["id_afp_hist"]).copy()
    df["id_afp_hist"] = df["id_afp_hist"].astype(str).str.strip().str.lower()
    for c in ("cot_hist_afp", "sis_hist"):
        df[c] = pd.to_numeric(df[c].astype(str).str.replace(",", ".", regex=False), errors="coerce")
    duplicados = df.loc[df["id_afp_hist"].duplicated(), "id_afp_hist"].unique().tolist()
    if duplicados:
        raise ErrorArchivo(f"{archivo.name}: id_afp_hist duplicados {duplicados[:10]}.")
    return df.reset_index(drop=True)


def _leer_excel_con_encabezado(archivo, columnas_clave, max_filas=10):
    """
    Lee un Excel exportado desde Rex+ detectando la fila de encabezado
    (la primera, dentro de las primeras 'max_filas', que contiene todas las columnas_clave).
    Así funciona tanto si el archivo trae un título arriba como si no.
    """
    archivo.seek(0)
    crudo = pd.read_excel(archivo, header=None, dtype=object)
    claves = [c.lower() for c in columnas_clave]
    for i in range(min(max_filas, len(crudo))):
        fila = [str(v).strip().lower() for v in crudo.iloc[i].tolist()]
        if all(c in fila for c in claves):
            df = crudo.iloc[i + 1:].reset_index(drop=True)
            df.columns = _nombres_unicos(crudo.iloc[i].tolist())
            return df.dropna(how="all")
    raise ErrorArchivo(f"{archivo.name}: no se encontró la fila de encabezado con {columnas_clave}.")


def _nombres_unicos(nombres):
    """Evita columnas con el mismo nombre (Rex+ repite, p. ej., 'Empresa'): 'Empresa', 'Empresa (2)', ..."""
    vistos, salida = {}, []
    for n in nombres:
        n = "" if pd.isna(n) else str(n).strip()
        if n in vistos:
            vistos[n] += 1
            salida.append(f"{n} ({vistos[n]})")
        else:
            vistos[n] = 1
            salida.append(n)
    return salida


def _indice_letra(letra):
    """'A' → 0, 'BE' → 56, 'BG' → 58."""
    idx = 0
    for ch in letra.upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _col_por_letra(df, letra, nombre_esperado):
    """Columna por letra de Excel. Avisa (en attrs) si el encabezado no se parece al esperado."""
    idx = _indice_letra(letra)
    if idx >= len(df.columns):
        raise ErrorArchivo(f"El archivo no tiene columna {letra} ({nombre_esperado}); tiene {len(df.columns)} columnas.")
    return df.columns[idx]


def _col_por_nombre_o_letra(df, nombre, letra):
    """Columna por nombre (sin distinguir mayúsculas); si no existe, por letra de Excel (ej. 'BG')."""
    for c in df.columns:
        if str(c).strip().lower() == nombre.lower():
            return c
    idx = 0
    for ch in letra.upper():
        idx = idx * 26 + (ord(ch) - 64)
    if idx - 1 < len(df.columns):
        return df.columns[idx - 1]
    raise ErrorArchivo(f"No se encontró la columna '{nombre}' (columna {letra}).")


def normalizar_rut(valor):
    """'12.458.987-8' / ' 12458987-8 ' / '9271991-k' → '12458987-8' / '9271991-K'."""
    if pd.isna(valor):
        return ""
    return str(valor).replace(".", "").replace(" ", "").strip().upper()


def normalizar_fecha(valor):
    """Fecha a texto dd/mm/aaaa. Acepta fecha de Excel, '04/03/2021', '04-03-2021' o '2021-03-04'."""
    if pd.isna(valor) or str(valor).strip() == "":
        return ""
    if isinstance(valor, (datetime, pd.Timestamp)):
        return valor.strftime("%d/%m/%Y")
    txt = str(valor).strip()
    formato_iso = re.fullmatch(r"\d{4}-\d{2}-\d{2}( .*)?", txt) is not None
    fecha = pd.to_datetime(txt, dayfirst=not formato_iso, errors="coerce")
    return fecha.strftime("%d/%m/%Y") if pd.notna(fecha) else txt


def _norm_encabezado(t):
    """Encabezado comparable: sin espacios, puntos ni símbolos °/º, en minúsculas. 'N° Contrato' → 'ncontrato'."""
    return re.sub(r"[\s.°º]+", "", str(t)).lower()


def _col_por_nombre(df, nombres, obligatoria=True, archivo=""):
    """Primera columna cuyo encabezado normalizado coincide con alguno de 'nombres'. Si es obligatoria y no está → error."""
    buscados = [_norm_encabezado(n) for n in nombres]
    for b in buscados:
        col = next((c for c in df.columns if _norm_encabezado(c) == b), None)
        if col is not None:
            return col
    if obligatoria:
        raise ErrorArchivo(f"{archivo}: no se encontró la columna '{nombres[0]}' en el listado de empleados.")
    return None


def cargar_empleados(archivo):
    """
    Lee el listado de empleados de Rex+. Acepta dos formatos:
      - Formato nuevo "Consulta Emp y Contratos" (se reconoce por la columna 'N° Contrato'): todas las columnas
        se buscan por nombre — Rut, Fecha inicio contrato, N° Contrato, Empresa, Horas semanales (obligatorias),
        Tipo contr., Cambio a Indefin. (opcionales).
      - Formato antiguo (listado completo): Contrato en col. BE y Empresa en col. BG (posición fija),
        Rut por nombre o col. A, Horas Semanales por nombre o col. CE.
    Los contratos con Tipo contr. = "H" (honorarios) se excluyen.
    Devuelve DataFrame con clave (Rut + Fecha inicio contrato, normalizados), Empresa, Contrato, Horas Semanales,
    Tipo contr., Cambio a Indefin.
    """
    nombre_arch = getattr(archivo, "name", "")
    df = _leer_excel_con_encabezado(archivo, ["Rut"])
    col_ini = next((c for c in df.columns if "inicio" in str(c).lower() and "contrato" in str(c).lower()), None)
    if col_ini is None:
        raise ErrorArchivo(f"{nombre_arch}: no se encontró la columna 'Fecha inicio contrato'.")
    col_con_nuevo = _col_por_nombre(df, ["N° Contrato", "Nº Contrato", "Nro Contrato", "Número Contrato"],
                                    obligatoria=False)
    if col_con_nuevo is not None:
        formato = "Consulta Emp y Contratos"
        col_rut = _col_por_nombre(df, ["Rut"], archivo=nombre_arch)
        col_con = col_con_nuevo
        col_emp = _col_por_nombre(df, ["Empresa"], archivo=nombre_arch)
        col_horas = _col_por_nombre(df, ["Horas semanales"], archivo=nombre_arch)
        usadas = {"Rut": col_rut, "Fecha inicio": col_ini, "Empresa": col_emp,
                  "Contrato": col_con, "Horas Semanales": col_horas}
    else:
        formato = "Listado de empleados (completo)"
        col_rut = _col_por_nombre_o_letra(df, "Rut", "A")
        col_emp = _col_por_letra(df, "BG", "Empresa")    # posición fija indicada: BG
        col_con = _col_por_letra(df, "BE", "Contrato")   # posición fija indicada: BE
        col_horas = _col_por_nombre_o_letra(df, "Horas Semanales", "CE")
        usadas = {"Rut": col_rut, "Fecha inicio": col_ini, "Empresa (BG)": col_emp,
                  "Contrato (BE)": col_con, "Horas Semanales": col_horas}
    out = pd.DataFrame({
        "clave": df[col_rut].map(normalizar_rut) + df[col_ini].map(normalizar_fecha),
        "Empresa": df[col_emp].values,
        "Contrato": df[col_con].values,
        "Horas Semanales": df[col_horas].values,
    })
    # Columnas opcionales por nombre de encabezado (sin distinguir mayúsculas, espacios ni puntos)
    faltantes = []
    for nombre, _ in COLUMNAS_OPC_EMPLEADOS:
        col = _col_por_nombre(df, [nombre], obligatoria=False)
        if col is None:
            out[nombre] = None
            faltantes.append(nombre)
        else:
            out[nombre] = df[col].values
            usadas[nombre] = col
    out = out[out["clave"] != ""].reset_index(drop=True)
    # Honorarios (Tipo contr. = "H"): se excluyen del cruce
    tipo = out["Tipo contr."].map(lambda v: "" if pd.isna(v) else str(v).strip().upper())
    excluidos = out.loc[tipo == TIPO_CONTRATO_EXCLUIDO, "clave"].tolist()
    out = out[tipo != TIPO_CONTRATO_EXCLUIDO].reset_index(drop=True)
    out.attrs["formato"] = formato
    out.attrs["columnas_usadas"] = usadas
    out.attrs["columnas_faltantes"] = faltantes
    out.attrs["excluidos_honorarios"] = excluidos
    return out


def cargar_parametros(archivo):
    """
    Lee parametrosMesuales.xlsx (una fila por mes, clave mes_Proc = 'yyyy-mm').
    Por ahora solo se carga y valida.
    """
    archivo.seek(0)
    df = pd.read_excel(archivo, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    faltan = [c for c in COLS_PARAMETROS if c not in df.columns]
    if faltan:
        raise ErrorArchivo(f"{archivo.name}: faltan columnas {faltan}.")
    df = df.dropna(subset=["mes_Proc"]).copy()
    df["mes_Proc"] = df["mes_Proc"].astype(str).str.strip().str[:7]   # '2026-01-01 00:00:00' → '2026-01'
    for col, _ in PARAMETROS_A_TRAER:
        df[col] = pd.to_numeric(df[col].astype(str).str.replace(",", ".", regex=False), errors="coerce")
    duplicados = df.loc[df["mes_Proc"].duplicated(), "mes_Proc"].unique().tolist()
    if duplicados:
        raise ErrorArchivo(f"{archivo.name}: meses repetidos en mes_Proc {duplicados}.")
    return df.reset_index(drop=True)


def cargar_empresas(archivo):
    """Lee listado_empresas.xlsx (Rex+). Por ahora solo se carga y valida."""
    df = _leer_excel_con_encabezado(archivo, ["Empresa", "Nombre"])
    if df.empty:
        raise ErrorArchivo(f"{archivo.name}: no tiene registros.")
    if "Cotización Mutual" not in df.columns:
        raise ErrorArchivo(f"{archivo.name}: falta la columna 'Cotización Mutual'.")
    df["Cotización Mutual"] = pd.to_numeric(df["Cotización Mutual"].astype(str).str.replace(",", ".", regex=False),
                                            errors="coerce")
    return df.reset_index(drop=True)


def cargar_lista_conceptos(archivo):
    """Lee la Lista de conceptos exportada desde Rex+ (con o sin fila de título arriba del encabezado)."""
    df = _leer_excel_con_encabezado(archivo, [COL_LC_CONCEPTO, COL_LC_CODIGO_LRE])
    df.columns = [str(c).strip() for c in df.columns]
    df[COL_LC_CONCEPTO] = df[COL_LC_CONCEPTO].astype(str).str.strip()
    return df.reset_index(drop=True)


def validar_conceptos_sin_lre(lista):
    """
    Busca en la columna Concepto los aportes del empleador de CONCEPTOS_SIN_LRE y revisa la columna Código LRE.
    Retorna (con_codigo, no_encontrados): con_codigo = DataFrame de los que SÍ tienen Código LRE (no debería pasar),
    no_encontrados = conceptos que no aparecen en la lista.
    """
    sub = lista[lista[COL_LC_CONCEPTO].isin(CONCEPTOS_SIN_LRE)].copy()
    codigo = sub[COL_LC_CODIGO_LRE].map(lambda v: "" if pd.isna(v) else str(v).strip())
    con_codigo = sub[codigo.ne("") & codigo.str.lower().ne("nan")]
    cols = [c for c in (COL_LC_CONCEPTO, "Nombre", "Tipo", COL_LC_CODIGO_LRE) if c in sub.columns]
    con_codigo = con_codigo[cols].reset_index(drop=True)
    no_encontrados = [c for c in CONCEPTOS_SIN_LRE if c not in set(sub[COL_LC_CONCEPTO])]
    return con_codigo, no_encontrados


def excel_conceptos_con_lre(df):
    """Excel descargable con los conceptos que tienen Código LRE asignado."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Conceptos con Código LRE")
        ws = writer.sheets["Conceptos con Código LRE"]
        for celda in ws[1]:
            celda.fill = PatternFill("solid", fgColor="C53030")
            celda.font = Font(bold=True, color="FFFFFF", size=10)
        for col, ancho in zip("ABCD", (24, 48, 20, 60)):
            ws.column_dimensions[col].width = ancho
        ws.freeze_panes = "A2"
    return output.getvalue()


def buscar_institucion(tablas, hoja, cod_dt, campo):
    """
    Devuelve el valor de 'campo' para el código DT dado en la hoja indicada, o "" si no existe.
    Ej: buscar_institucion(inst, "AFP", 31, "afp_id_rex") → 'capital'
    """
    df = tablas.get(hoja)
    if df is None or campo not in df.columns:
        return ""
    col_cod = HOJAS_INSTITUCIONES[hoja][1]
    fila = df[df[col_cod] == _cod(cod_dt)]
    return fila.iloc[0][campo] if not fila.empty else ""


# ─────────────────────────────────────────────
# 1. PERÍODO DESDE EL NOMBRE DEL ARCHIVO
# ─────────────────────────────────────────────
def _anio4(txt):
    return f"20{txt}" if len(txt) == 2 else txt


def extraer_periodo(nombre_archivo):
    """
    Devuelve 'yyyy-mm' si el nombre del archivo incluye año-mes, o None.

    Formatos aceptados (sin distinguir mayúsculas; separador _ - espacio o punto):
      Ene_26_declaracion.csv · Julio_2026.csv · 2026_enero.csv · 26-ene.csv
      2026-01.csv · 2026_01.csv · 202601.csv
    """
    nombre = os.path.splitext(os.path.basename(str(nombre_archivo)))[0].lower()

    # Mes + año   (ene_26, julio_2026)
    m = re.search(rf"(?<![a-z])({_RE_MES})[_\-\s\.]*(\d{{4}}|\d{{2}})(?!\d)", nombre)
    if m:
        return f"{_anio4(m.group(2))}-{MESES[m.group(1)]}"

    # Año + mes   (2026_enero, 26-ene)
    m = re.search(rf"(?<!\d)(\d{{4}}|\d{{2}})[_\-\s\.]*({_RE_MES})(?![a-z])", nombre)
    if m:
        return f"{_anio4(m.group(1))}-{MESES[m.group(2)]}"

    # Numérico    (2026-01, 2026_01, 202601) — no debe ser parte de un número más largo
    m = re.search(r"(?<!\d)(20\d{2})[_\-\.]?(0[1-9]|1[0-2])(?!\d)", nombre)
    if m:
        return f"{m.group(1)}-{m.group(2)}"

    return None


def validar_nombres(archivos):
    """Retorna (validos, invalidos): validos = [(archivo, 'yyyy-mm')], invalidos = [nombre]."""
    validos, invalidos = [], []
    for f in archivos:
        periodo = extraer_periodo(f.name)
        if periodo:
            validos.append((f, periodo))
        else:
            invalidos.append(f.name)
    return validos, invalidos


# ─────────────────────────────────────────────
# 2. LECTURA DE CADA ARCHIVO (encabezado como primera fila)
# ─────────────────────────────────────────────
def _decodificar(contenido):
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return contenido.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ErrorArchivo("No se pudo leer la codificación del archivo.")


def _buscar_col_rut(df):
    """Nombre real de la columna Rut (1101), tolerando espacios: 'Rut trabajador(1101)' / 'Rut trabajador (1101)'."""
    return next((c for c in df.columns if "(1101)" in str(c)), None)


def _a_numero(serie):
    """Convierte a número solo los valores que son números puros (enteros o con coma decimal).
    RUT, fechas y textos se mantienen como texto."""
    s = serie.fillna("").astype(str).str.strip()
    no_vacios = s[s != ""]
    if no_vacios.empty or not no_vacios.str.fullmatch(r"-?\d+(,\d+)?").all():
        return serie
    if no_vacios.str.contains(",").any():
        return pd.to_numeric(s.str.replace(",", ".", regex=False), errors="coerce")
    return pd.to_numeric(s, errors="coerce").astype("Int64")


def leer_archivo_dt(archivo):
    """
    Lee un CSV de la DT. Busca la fila de encabezado (la que contiene 'Rut trabajador'),
    la deja como primera fila y el resto como datos (sin líneas vacías).
    Retorna (DataFrame, posicion_encabezado) — posición 1-based en el archivo original.
    """
    archivo.seek(0)
    lineas = _decodificar(archivo.read()).splitlines()

    idx_enc = next((i for i, l in enumerate(lineas) if MARCA_ENCABEZADO in l), None)
    if idx_enc is None:
        raise ErrorArchivo(f"No se encontró la fila de encabezado ('{MARCA_ENCABEZADO}...').")

    datos = [l for i, l in enumerate(lineas) if i != idx_enc and l.strip()]
    contenido = "\n".join([lineas[idx_enc]] + datos)
    df = pd.read_csv(io.StringIO(contenido), sep=SEPARADOR, dtype=str, keep_default_na=False)

    for col in df.columns:
        df[col] = _a_numero(df[col])
    return df, idx_enc + 1


# ─────────────────────────────────────────────
# 3. CONSOLIDACIÓN
# ─────────────────────────────────────────────
def consolidar(validos, instituciones, cot_afp_hist, empleados, empresas, parametros):
    """
    Une todos los archivos en un DataFrame con 'Mes de proceso' como primera columna,
    ordenado por mes. Retorna (df_consolidado, resumen).
    """
    partes, resumen, descartadas = [], [], []
    for f, periodo in sorted(validos, key=lambda x: (x[1], x[0].name)):
        try:
            df, pos_enc = leer_archivo_dt(f)
            # Si el CSV ya trae columnas con el nombre de las que genera el programa, se descartan
            repetidas = [c for c in [COL_MES_PROCESO] + COLUMNAS_NUEVAS if c in df.columns]
            if repetidas:
                df = df.drop(columns=repetidas)
                descartadas.append((f.name, repetidas))
            df.insert(0, COL_MES_PROCESO, periodo)
        except Exception as e:  # noqa: BLE001
            e.archivo_origen = f.name   # para indicar en el log qué archivo falló
            raise
        partes.append(df)
        resumen.append({
            "Archivo": f.name,
            COL_MES_PROCESO: periodo,
            "Registros": len(df),
            "Encabezado estaba en": "primera fila" if pos_enc == 1 else f"fila {pos_enc} (movido)",
        })
    df_cons = pd.concat(partes, ignore_index=True, sort=False)
    df_cons = agregar_columnas_nuevas(df_cons, instituciones, cot_afp_hist, empleados, empresas, parametros)
    df_cons.attrs["columnas_descartadas"] = descartadas
    return df_cons, resumen


def _buscar_col_codigo(df, codigo):
    """Nombre real de la columna que contiene '(codigo)', ej. '(1141)' → 'AFP(1141)'."""
    return next((c for c in df.columns if codigo in str(c)), None)


def agregar_columnas_nuevas(df, instituciones, cot_afp_hist, empleados, empresas, parametros):
    """
    Agrega las columnas calculadas por el programa (se pintan verde claro en el Excel):
      - MpRut_entrada    : Mes de proceso (col. A) + Rut trabajador; va después de Rut trabajador(1101).
      - nombreafp_entrada: afp_id_rex de Instituciones.xlsx (hoja AFP) buscando AFP(1141) en afp_cod_dt;
                           va después de AFP(1141). Queda vacío si el código no existe en la tabla.
      - porcafp_entrada / Sis_entrada: cot_hist_afp y sis_hist (x 100) de cot_afp_hist.xlsx, buscando por
                           id_afp_hist = Mes de proceso + nombreafp_entrada; van después de nombreafp_entrada.
                           Quedan vacías si la clave no existe.
      - nombresalud_entrada: salud_id_rex (hoja SALUD, por salud_cod_dt); va después de FONASA - ISAPRE(1143).
      - nombrecaja_entrada : caja_id_rex  (hoja CAJAS, por caja_cod_dt);  va después de CCAF(1110).
      - nombreMUTUALa_entrada: mutual_id_rex (hoja MUTUALES, por mutual_cod_dt);
                           va después de Org. administrador ley 16.744(1152).
      - Porcmutual_entrada : 'Cotización Mutual' de listado_empresas, buscando Empresa_entrada en la
                           columna Nombre (o, si no está, en Empresa); va después de nombreMUTUALa_entrada.
      - Después de Total indemnizaciones no tributables(5565), en orden:
          impo_validado_entrada → min(5210 + 5220, topeimp_entrada)
          topeimp_entrada, topeces_entrada,
          baseces_validado_entrada → min(5210 + 5220, topeces_entrada),
          topesalud_entrada, porcAportecaja_entrada,
          aporteAfp_entrada, aporteExpvida_entrada, aporteFappbac_entrada  → Parámetros mensuales por Mes de proceso
          rebajallss_entrada → 3141 + 3143 + 3151 + 3156 + 3158 + 3167 + 3154
    """
    col_rut = _buscar_col_rut(df)
    if col_rut is None:
        raise ErrorArchivo("No se encontró la columna Rut trabajador (1101).")
    valor = df[COL_MES_PROCESO].astype(str) + df[col_rut].astype(str).str.strip()
    df.insert(df.columns.get_loc(col_rut) + 1, COL_MP_RUT, valor)

    # Empresa_entrada / Numcontrato_entrada: búsqueda en listado_empleados por Rut + Fecha inicio contrato
    col_ini = _buscar_col_codigo(df, COL_FECHA_INI_DT)
    if col_ini is None:
        raise ErrorArchivo("No se encontró la columna Fecha inicio contrato (1102).")
    clave_emp = df[col_rut].map(normalizar_rut) + df[col_ini].map(normalizar_fecha)  # ej. 12458987-804/03/2021
    emp_unicos = empleados.drop_duplicates("clave", keep="first").set_index("clave")
    pos = df.columns.get_loc(col_ini)
    df.insert(pos + 1, COL_EMPRESA, clave_emp.map(emp_unicos["Empresa"]).fillna(""))
    num_contrato = clave_emp.map(emp_unicos["Contrato"])
    num_contrato_num = pd.to_numeric(num_contrato, errors="coerce")
    if num_contrato.notna().sum() == num_contrato_num.notna().sum():   # todos numéricos → entero
        num_contrato = num_contrato_num.astype("Int64")
    df.insert(pos + 2, COL_NUM_CONTRATO, num_contrato)
    horas = pd.to_numeric(clave_emp.map(emp_unicos["Horas Semanales"]), errors="coerce")
    # tipo_cont_entrada (texto tal cual) y fecha_camIndef_entrada (fecha dd/mm/aaaa), después de Numcontrato_entrada;
    # vacías si no hay coincidencia
    tipo = clave_emp.map(emp_unicos["Tipo contr."])
    df.insert(pos + 3, COL_TIPO_CONTRATO, tipo.map(lambda v: "" if pd.isna(v) else str(v).strip()))
    cambio = clave_emp.map(emp_unicos["Cambio a Indefin."])
    df.insert(pos + 4, COL_CAMBIO_INDEF, cambio.map(normalizar_fecha))
    df.insert(pos + 5, COL_HORAS_SEM, horas.round(2) if (horas.dropna() % 1 != 0).any() else horas.astype("Int64"))
    df.attrs["empleados_sin_match"] = sorted(clave_emp[df[COL_EMPRESA] == ""].unique().tolist())
    df.attrs["empleados_duplicados"] = sorted(empleados.loc[empleados["clave"].duplicated(), "clave"].unique().tolist())

    col_afp = _buscar_col_codigo(df, COL_AFP_DT)
    if col_afp is None:
        raise ErrorArchivo("No se encontró la columna AFP (1141).")
    tabla_afp = instituciones["AFP"]
    mapa_afp = dict(zip(tabla_afp["afp_cod_dt"], tabla_afp["afp_id_rex"]))
    df.insert(df.columns.get_loc(col_afp) + 1, COL_NOMBRE_AFP, df[col_afp].map(lambda v: mapa_afp.get(_cod(v), "")))

    # Variable de memoria (no se guarda como columna): Mes de proceso + nombreafp_entrada
    clave_afp_hist = (df[COL_MES_PROCESO].astype(str) + df[COL_NOMBRE_AFP].astype(str)).str.lower()
    hist = cot_afp_hist.set_index("id_afp_hist")
    pos = df.columns.get_loc(COL_NOMBRE_AFP)
    # Se expresan en porcentaje (x 100): 0.1145 → 11.45
    df.insert(pos + 1, COL_PORC_AFP, (clave_afp_hist.map(hist["cot_hist_afp"]) * 100).round(4))
    df.insert(pos + 2, COL_SIS, (clave_afp_hist.map(hist["sis_hist"]) * 100).round(4))
    df.attrs["afp_hist_sin_match"] = sorted(
        clave_afp_hist[df[COL_PORC_AFP].isna() & (df[COL_NOMBRE_AFP] != "")].unique().tolist()
    )

    for col_lre, hoja, col_clave, campo, col_nueva in BUSQUEDAS_INSTITUCIONES:
        col_origen = _buscar_col_codigo(df, col_lre)
        if col_origen is None:
            raise ErrorArchivo(f"No se encontró la columna {col_lre}.")
        tabla = instituciones[hoja]
        mapa = dict(zip(tabla[col_clave], tabla[campo]))
        df.insert(df.columns.get_loc(col_origen) + 1, col_nueva,
                  df[col_origen].map(lambda v, mapa=mapa: mapa.get(_cod(v), "")))

    # Porcmutual_entrada: Empresa_entrada → listado_empresas (Nombre o Empresa) → Cotización Mutual
    def _clave(v):
        return "" if pd.isna(v) else str(v).strip().upper()
    mapa_mutual = {}
    for col_busca in ("Empresa", "Nombre"):   # Nombre al final: tiene prioridad si hay coincidencia en ambas
        for k, v in zip(empresas[col_busca], empresas["Cotización Mutual"]):
            if _clave(k):
                mapa_mutual[_clave(k)] = v
    df.insert(df.columns.get_loc(COL_NOMBRE_MUTUAL) + 1, COL_PORC_MUTUAL,
              df[COL_EMPRESA].map(lambda v: mapa_mutual.get(_clave(v))))
    df.attrs["empresas_sin_match"] = sorted(
        {str(v) for v, p in zip(df[COL_EMPRESA], df[COL_PORC_MUTUAL]) if _clave(v) and pd.isna(p)}
    )

    # idEmpresa_entrada: Empresa_entrada → listado_empresas.Nombre → listado_empresas.Empresa; va después de (1102)
    mapa_id = {_clave(n): str(e).strip() for n, e in zip(empresas["Nombre"], empresas["Empresa"])
               if _clave(n) and pd.notna(e)}
    df.insert(df.columns.get_loc(_buscar_col_codigo(df, COL_FECHA_INI_DT)) + 1, COL_ID_EMPRESA,
              df[COL_EMPRESA].map(lambda v: mapa_id.get(_clave(v), "")))
    df.attrs["id_empresa_sin_match"] = sorted(
        {str(v) for v, i in zip(df[COL_EMPRESA], df[COL_ID_EMPRESA]) if _clave(v) and i == ""}
    )

    # Parámetros mensuales por Mes de proceso → después de (5565)
    col_ultima = _buscar_col_codigo(df, COL_ULTIMA_LRE)
    if col_ultima is None:
        raise ErrorArchivo("No se encontró la columna Total indemnizaciones no tributables (5565).")
    par = parametros.set_index("mes_Proc")
    pos = df.columns.get_loc(col_ultima)
    for i, (col_par, col_nueva) in enumerate(PARAMETROS_A_TRAER, start=1):
        df.insert(pos + i, col_nueva, df[COL_MES_PROCESO].map(par[col_par]))

    # rebajallss_entrada: suma de cotizaciones del trabajador que rebajan la base tributable
    cols_rebaja = []
    for cod in CODIGOS_REBAJA_LLSS:
        c = _buscar_col_codigo(df, cod)
        if c is None:
            raise ErrorArchivo(f"No se encontró la columna {cod} para calcular {COL_REBAJA_LLSS}.")
        cols_rebaja.append(c)
    rebaja = df[cols_rebaja].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1)
    df.insert(pos + len(PARAMETROS_A_TRAER) + 1, COL_REBAJA_LLSS, rebaja.round(0).astype("Int64"))

    # sueldoContrato_entrada
    df.insert(df.columns.get_loc(_buscar_col_codigo(df, COL_TASA_IND_DT)) + 1, COL_SUELDO_CONTRATO,
              calcular_sueldo_contrato(df))

    # ultImpSinLic_entrada
    df.insert(df.columns.get_loc(_buscar_col_codigo(df, COL_DIAS_LIC_DT)) + 1, COL_ULT_IMP_SIN_LIC,
              calcular_ult_imp_sin_lic(df))

    # impoMesAntporDdeLic_entrada
    df.insert(df.columns.get_loc(COL_ULT_IMP_SIN_LIC) + 1, COL_IMP_MES_ANT_LIC, calcular_impo_mes_ant_lic(df))

    # imponibleLic_entrada
    df.insert(df.columns.get_loc(COL_IMP_MES_ANT_LIC) + 1, COL_IMPONIBLE_LIC, calcular_imponible_lic(df))

    # impo_validado_entrada (justo después de (5565)) y baseces_validado_entrada (después de topeces_entrada).
    # Se calculan al final porque, con licencia, usan impoMesAntporDdeLic_entrada.
    df.insert(df.columns.get_loc(col_ultima) + 1, COL_IMPO_VALIDADO, calcular_impo_validado(df))
    df.insert(df.columns.get_loc("topeces_entrada") + 1, COL_BASECES_VALIDADO,
              calcular_impo_validado(df, "topeces_entrada", COL_BASECES_VALIDADO))

    # factor_ces_entrada y base_ces_calc_entrada: inmediatamente después de AFC - Aporte empleador(4151)
    col_4151 = _buscar_col_codigo(df, COL_AFC_EMPLEADOR_DT)
    if col_4151 is None:
        raise ErrorArchivo("No se encontró la columna AFC - Aporte empleador (4151).")
    factor = calcular_factor_ces(df)
    pos = df.columns.get_loc(col_4151)
    df.insert(pos + 1, COL_FACTOR_CES, factor)
    df.insert(pos + 2, COL_BASE_CES_CALC, calcular_base_ces(df, col_4151))
    ci, sol = calcular_ces_aportes(df)
    df.insert(pos + 3, COL_CES_APORTE_CI, ci)
    df.insert(pos + 4, COL_CES_APORTE_SOL, sol)
    return df


def calcular_ces_aportes(df):
    """
    Desglose del 4151 a partir de base_ces_calc_entrada (enteros, redondeo al peso):
      - factor 2,4 → cesAporteCi = base × 1,6/100 ; cesAporteSol = base × 0,8/100
      - factor 3   → cesAporteCi = base × 2,8/100 ; cesAporteSol = base × 0,2/100
      - sin factor → ambos vacíos
    """
    ci, sol = [], []
    for b, f in zip(df[COL_BASE_CES_CALC], df[COL_FACTOR_CES]):
        tasas = None if f is None or pd.isna(f) else TASAS_CES_POR_FACTOR.get(f)
        if tasas is None or b is None or pd.isna(b):
            ci.append(None)
            sol.append(None)
        else:
            ci.append(int(round(b * tasas[0] / 100)))
            sol.append(int(round(b * tasas[1] / 100)))
    return pd.Series(ci, index=df.index, dtype=object), pd.Series(sol, index=df.index, dtype=object)


def diferencia_ces(df):
    """4151 − (cesAporteCi + cesAporteSol). Vacío si no hay desglose."""
    col_4151 = _buscar_col_codigo(df, COL_AFC_EMPLEADOR_DT)
    monto = pd.to_numeric(df[col_4151], errors="coerce").fillna(0)
    ci = pd.to_numeric(df[COL_CES_APORTE_CI], errors="coerce")
    sol = pd.to_numeric(df[COL_CES_APORTE_SOL], errors="coerce")
    return monto - (ci + sol)


def calcular_factor_ces(df):
    """
    factor_ces_entrada según tipo_cont_entrada:
      - "I" (indefinido)            → 2.4
          · salvo que fecha_camIndef_entrada tenga fecha y el Mes de proceso (aaaa-mm) sea ANTERIOR al
            mes-año de esa fecha: en ese mes el contrato aún era a plazo/obra → 3
            (el mismo mes del cambio ya usa 2.4)
      - "F" (plazo fijo) / "O" (obra o faena) → 3
      - vacío u otro valor → vacío (se informa en el log)
    """
    resultado = []
    for tipo, fecha, mes in zip(df[COL_TIPO_CONTRATO], df[COL_CAMBIO_INDEF], df[COL_MES_PROCESO]):
        t = "" if pd.isna(tipo) else str(tipo).strip().upper()
        if t == "I":
            f = FACTOR_CES_INDEFINIDO
            fecha_txt = "" if pd.isna(fecha) else str(fecha).strip()
            m_ = re.fullmatch(r"\d{2}/(\d{2})/(\d{4})", fecha_txt)
            if m_ and str(mes) < f"{m_.group(2)}-{m_.group(1)}":
                f = FACTOR_CES_PLAZO_FIJO
            resultado.append(f)
        elif t in ("F", "O"):
            resultado.append(FACTOR_CES_PLAZO_FIJO)
        else:
            resultado.append(None)
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_base_ces(df, col_4151):
    """base_ces_calc_entrada = round(AFC - Aporte empleador(4151) × 100 / factor_ces_entrada), entero.
    Vacía si el factor está vacío."""
    monto = pd.to_numeric(df[col_4151], errors="coerce").fillna(0)
    resultado = []
    for v, f in zip(monto, df[COL_FACTOR_CES]):
        resultado.append(None if f is None or pd.isna(f) else int(round(v * 100 / f)))
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_impo_validado(df, col_tope="topeimp_entrada", col_resultado=COL_IMPO_VALIDADO):
    """
    Base imponible del mes validada contra un tope (entero):
      - impo_validado_entrada    → tope = topeimp_entrada
      - baseces_validado_entrada → tope = topeces_entrada
      - Sin licencia (1116 = 0): min(5210 + 5220, tope).
      - Con licencia (1116 > 0): min(5210 + 5220, tope − impoMesAntporDdeLic_entrada), mínimo 0
        (la parte de los días de licencia ocupa el tope primero; misma regla que imponibleLic_entrada).
        Si impoMesAntporDdeLic_entrada está vacío ('imponible no encontrado') → vacío; se recalcula al
        ingresar el sueldo de contrato a mano.
      - Si el tope viene vacío (mes sin parámetros) → 5210 + 5220 sin tope.
    """
    cols = {}
    for cod in (COL_IMP_TRIB_DT, COL_IMP_NO_TRIB_DT):
        cols[cod] = _buscar_col_codigo(df, cod)
        if cols[cod] is None:
            raise ErrorArchivo(f"No se encontró la columna {cod} para calcular {col_resultado}.")
    imponible = (pd.to_numeric(df[cols[COL_IMP_TRIB_DT]], errors="coerce").fillna(0)
                 + pd.to_numeric(df[cols[COL_IMP_NO_TRIB_DT]], errors="coerce").fillna(0))
    tope = pd.to_numeric(df[col_tope], errors="coerce").astype(float)
    dias_lic = pd.to_numeric(df[_buscar_col_codigo(df, COL_DIAS_LIC_DT)], errors="coerce").fillna(0)
    impo_lic = pd.to_numeric(df[COL_IMP_MES_ANT_LIC], errors="coerce")
    resultado = []
    for h, t, dl, i in zip(imponible, tope, dias_lic, impo_lic):
        if dl > 0:
            if pd.isna(i):
                resultado.append(None)
                continue
            if pd.notna(t):
                t = max(t - i, 0)   # el tope que queda después de la parte de licencia
        valor = h if pd.isna(t) else min(h, t)
        resultado.append(int(round(valor)))
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_imponible_lic(df):
    """
    imponibleLic_entrada = impoMesAntporDdeLic_entrada
                           + Total haberes imponibles y tributables(5210)
                           + Total haberes imponibles no tributables(5220)   (entero), solo si 1116 > 0.
      - Si 1116 = 0 → 0.
      - Si impoMesAntporDdeLic_entrada está vacío (imponible no encontrado) → vacío (se calcula al ingresarlo a mano).
      - Tope: si el resultado > topeimp_entrada →
              topeimp_entrada - ((ultImpSinLic_entrada / 30) × 1116)   (= topeimp_entrada - impoMesAntporDdeLic_entrada)
        si no, se mantiene el resultado.
        No da negativo: ultImpSinLic_entrada siempre viene topado (mes anterior o sueldo de contrato,
        ambos con min(..., topeimp_entrada)), por lo que impoMesAntporDdeLic_entrada no supera el tope.
    """
    cols = {}
    for cod in (COL_IMP_TRIB_DT, COL_IMP_NO_TRIB_DT):
        cols[cod] = _buscar_col_codigo(df, cod)
        if cols[cod] is None:
            raise ErrorArchivo(f"No se encontró la columna {cod} para calcular {COL_IMPONIBLE_LIC}.")
    haberes = (pd.to_numeric(df[cols[COL_IMP_TRIB_DT]], errors="coerce").fillna(0)
               + pd.to_numeric(df[cols[COL_IMP_NO_TRIB_DT]], errors="coerce").fillna(0))
    impo_lic = pd.to_numeric(df[COL_IMP_MES_ANT_LIC], errors="coerce")
    dias_lic = pd.to_numeric(df[_buscar_col_codigo(df, COL_DIAS_LIC_DT)], errors="coerce").fillna(0)
    tope = pd.to_numeric(df["topeimp_entrada"], errors="coerce")
    resultado = []
    for dl, i, h, t in zip(dias_lic, impo_lic, haberes, tope):
        if dl <= 0:
            resultado.append(0)
        elif pd.isna(i):
            resultado.append(None)
        else:
            valor = i + h
            if pd.notna(t) and valor > t:
                valor = max(t - i, 0)   # i = (ultImpSinLic_entrada / 30) × días licencia(1116); i ≤ tope
            resultado.append(int(round(valor)))
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_impo_mes_ant_lic(df):
    """
    impoMesAntporDdeLic_entrada = (ultImpSinLic_entrada / 30) × Nro días de licencia médica en el mes(1116)  (entero).
      - Si 1116 = 0 → 0.
      - Si 1116 > 0 y ultImpSinLic_entrada = 'imponible no encontrado' → vacío (se calcula al ingresarlo a mano).
    """
    dias_lic = pd.to_numeric(df[_buscar_col_codigo(df, COL_DIAS_LIC_DT)], errors="coerce").fillna(0)
    ult = pd.to_numeric(df[COL_ULT_IMP_SIN_LIC], errors="coerce")
    resultado = []
    for dl, u in zip(dias_lic, ult):
        if dl <= 0:
            resultado.append(0)
        elif pd.isna(u):
            resultado.append(None)
        else:
            resultado.append(int(round(u / 30 * dl)))
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_sueldo_contrato(df):
    """
    sueldoContrato_entrada = Sueldo(2101) / Nro días trabajados(1115) × 30  (entero), para todos los registros.
    Si 1115 = 0 (licencia mes completo): se busca hacia atrás, en el mismo Rut, el último mes con 1115 > 0
    y se usa su resultado. Si no hay ninguno → 'sueldo no encontrado'.
    """
    col_rut = _buscar_col_rut(df)
    cols = {}
    for cod in (COL_DIAS_TRAB_DT, COL_SUELDO_DT):
        cols[cod] = _buscar_col_codigo(df, cod)
        if cols[cod] is None:
            raise ErrorArchivo(f"No se encontró la columna {cod} para calcular {COL_SUELDO_CONTRATO}.")
    trab = pd.to_numeric(df[cols[COL_DIAS_TRAB_DT]], errors="coerce").fillna(0)
    sueldo = pd.to_numeric(df[cols[COL_SUELDO_DT]], errors="coerce").fillna(0)
    calculado = (sueldo / trab.where(trab > 0) * 30).round(0)
    rut = df[col_rut].map(normalizar_rut)

    # Por Rut y mes: primer valor calculable
    historia = {}
    for r, mes, v in sorted(zip(rut, df[COL_MES_PROCESO], calculado), key=lambda x: (x[0], x[1])):
        if pd.notna(v):
            historia.setdefault(r, {}).setdefault(mes, v)

    resultado = []
    for r, mes, v in zip(rut, df[COL_MES_PROCESO], calculado):
        if pd.notna(v):
            resultado.append(int(v))
            continue
        valor = TXT_SUELDO_NO_ENCONTRADO
        for mes_ant in sorted((m_ for m_ in historia.get(r, {}) if m_ < mes), reverse=True):
            valor = int(historia[r][mes_ant])
            break
        resultado.append(valor)
    return pd.Series(resultado, index=df.index, dtype=object)


def calcular_ult_imp_sin_lic(df, manuales_ult=None):
    """
    manuales_ult: {rut normalizado: último imponible sin licencia ingresado por el usuario} (opcional).
    Último mes imponible sin licencia, por registro:
      - Si el registro tiene licencia (1116 > 0): se busca el mismo Rut en el mes anterior; si ese mes
        no tiene licencia (1116 = 0) → min(5210 + 5220, topeimp_entrada) de ese mes. Si también tiene licencia,
        o el Rut no aparece ese mes, se sigue hacia atrás.
        Si no se encuentra ninguno: si el usuario ingresó el último imponible del Rut → min(valor ingresado,
        topeimp_entrada); si no → min(sueldoContrato_entrada, topeimp_entrada) del mismo registro.
        Si el sueldo tampoco se encontró ('sueldo no encontrado') → 'imponible no encontrado'
        (se resuelve al ingresar el sueldo de contrato a mano en la ventana emergente; también se topa).
      - Si el registro no tiene licencia (1116 = 0): queda vacío.
    """
    col_rut = _buscar_col_rut(df)
    col_lic = _buscar_col_codigo(df, COL_DIAS_LIC_DT)
    col_imp = _buscar_col_codigo(df, COL_IMP_TRIB_DT)
    col_imp_nt = _buscar_col_codigo(df, COL_IMP_NO_TRIB_DT)
    for c, n in ((col_lic, "1116"), (col_imp, "5210"), (col_imp_nt, "5220")):
        if c is None:
            raise ErrorArchivo(f"No se encontró la columna ({n}) para calcular {COL_ULT_IMP_SIN_LIC}.")
    rut = df[col_rut].map(normalizar_rut)
    dias_lic = pd.to_numeric(df[col_lic], errors="coerce").fillna(0)
    imponible = (pd.to_numeric(df[col_imp], errors="coerce").fillna(0)
                 + pd.to_numeric(df[col_imp_nt], errors="coerce").fillna(0))   # 5210 + 5220
    tope = pd.to_numeric(df["topeimp_entrada"], errors="coerce")
    valor_mes = imponible.where(tope.isna(), imponible.clip(upper=tope))   # min(5210 + 5220, tope)

    # Por Rut y mes: primer registro del mes (días de licencia y valor)
    historia = {}
    for r, mes, dl, v in sorted(zip(rut, df[COL_MES_PROCESO], dias_lic, valor_mes), key=lambda x: (x[0], x[1])):
        historia.setdefault(r, {}).setdefault(mes, (dl, v))

    sueldo = pd.to_numeric(df[COL_SUELDO_CONTRATO], errors="coerce")   # 'sueldo no encontrado' → NaN

    resultado = []
    for r, mes, dl, sc, t in zip(rut, df[COL_MES_PROCESO], dias_lic, sueldo, tope):
        if dl <= 0:
            resultado.append(None)
            continue
        # Sin mes anterior sin licencia → último imponible ingresado por el usuario o, si no hay,
        # sueldo de contrato del mismo registro; en ambos casos con tope del mes
        if manuales_ult and r in manuales_ult:
            v_man = manuales_ult[r]
            valor = int(round(min(v_man, t))) if pd.notna(t) else int(v_man)
        elif pd.notna(sc):
            valor = int(round(min(sc, t))) if pd.notna(t) else int(sc)
        else:
            valor = TXT_IMP_NO_ENCONTRADO
        for mes_ant in sorted((m_ for m_ in historia.get(r, {}) if m_ < mes), reverse=True):
            dl_ant, v_ant = historia[r][mes_ant]
            if dl_ant == 0:
                valor = int(round(v_ant))
                break
        resultado.append(valor)
    return pd.Series(resultado, index=df.index, dtype=object)


def sin_mes_anterior_sin_lic(df):
    """
    True para los registros con licencia (1116 > 0) en que NO se encontró un mes anterior sin licencia
    (1116 = 0) del mismo Rut entre los meses subidos (misma búsqueda que calcular_ult_imp_sin_lic).
    En esos casos ultImpSinLic_entrada sale del sueldo de contrato o queda 'imponible no encontrado'.
    """
    rut = df[_buscar_col_rut(df)].map(normalizar_rut)
    dias_lic = pd.to_numeric(df[_buscar_col_codigo(df, COL_DIAS_LIC_DT)], errors="coerce").fillna(0)
    meses_sin_lic = {}
    for r, mes, dl in zip(rut, df[COL_MES_PROCESO], dias_lic):
        meses_sin_lic.setdefault(r, {}).setdefault(mes, dl)   # primer registro del mes
    resultado = []
    for r, mes, dl in zip(rut, df[COL_MES_PROCESO], dias_lic):
        if dl <= 0:
            resultado.append(False)
            continue
        hay = any(m_ < mes and d == 0 for m_, d in meses_sin_lic.get(r, {}).items())
        resultado.append(not hay)
    return pd.Series(resultado, index=df.index)


def informe_licencias_sin_imponible(df, sin_mes_ant, filas_manuales=None, filas_ult_manual=None):
    """
    Informe de registros con días de licencia (1116) > 0 sin último imponible sin licencia
    (no hay un mes anterior sin licencia del mismo Rut). Columna 'Origen ultImpSinLic_entrada':
    último imponible ingresado manualmente, sueldo de contrato del listado, sueldo ingresado manualmente o pendiente.
    filas_ult_manual: posiciones con último imponible sin licencia ingresado por el usuario.
    """
    ult_manual = set(filas_ult_manual or [])
    manuales = set((filas_manuales or {}).get(COL_ULT_IMP_SIN_LIC, [])) - ult_manual
    cols = [COL_MES_PROCESO, _buscar_col_rut(df), _buscar_col_codigo(df, COL_FECHA_INI_DT), COL_NUM_CONTRATO,
            COL_EMPRESA, _buscar_col_codigo(df, COL_DIAS_TRAB_DT), _buscar_col_codigo(df, COL_DIAS_LIC_DT),
            _buscar_col_codigo(df, COL_IMP_TRIB_DT), _buscar_col_codigo(df, COL_IMP_NO_TRIB_DT),
            "topeimp_entrada", COL_SUELDO_CONTRATO, COL_ULT_IMP_SIN_LIC]
    cols = [c for c in dict.fromkeys(cols) if c is not None and c in df.columns]
    posiciones = [i for i, v in enumerate(sin_mes_ant.tolist()) if v]
    out = df.iloc[posiciones][cols].copy()

    def origen(pos, valor):
        if pos in ult_manual:
            return ORIGEN_ULT_IMP_MANUAL
        if valor == TXT_IMP_NO_ENCONTRADO:
            return "Pendiente: imponible no encontrado (falta sueldo de contrato)"
        if pos in manuales:
            return "Sueldo de contrato ingresado manualmente (con tope)"
        return "Sueldo de contrato (con tope)"

    out["Origen ultImpSinLic_entrada"] = [origen(p, v) for p, v in zip(posiciones, out[COL_ULT_IMP_SIN_LIC])]
    return out.reset_index(drop=True)


def excel_informe_licencias(df_inf):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_inf.to_excel(writer, index=False, sheet_name="Licencias sin imponible")
        ws = writer.sheets["Licencias sin imponible"]
        relleno = PatternFill("solid", fgColor="1A2744")
        fuente = Font(bold=True, color="FFFFFF", size=10)
        amarillo = PatternFill("solid", fgColor=AMARILLO)
        for celda in ws[1]:
            celda.fill, celda.font = relleno, fuente
            celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[celda.column_letter].width = 18
        ws.column_dimensions[ws.cell(1, ws.max_column).column_letter].width = 55
        col_ult = list(df_inf.columns).index(COL_ULT_IMP_SIN_LIC) + 1 if COL_ULT_IMP_SIN_LIC in df_inf.columns else None
        for fila in ws.iter_rows(min_row=2):
            if col_ult and fila[col_ult - 1].value == TXT_IMP_NO_ENCONTRADO:
                for c in fila:
                    c.fill = amarillo
            for c in fila:
                if isinstance(c.value, (int, float)):
                    c.number_format = "#,##0"
        ws.freeze_panes = "A2"
    return output.getvalue()


def cargar_equiv_conceptos(ruta=RUTA_EQUIV):
    """
    Lee data/equiv_conceptos.xlsx: formato nuevo (cod_lre_dt, id_concepto, tipo_concepto, nombre_concepto)
    o antiguo (cod_lre, concepto_detalle, Tipo).
    Retorna {código LRE de 4 dígitos: Tipo}. Un código con dos Tipos distintos es error.
    """
    if not os.path.exists(ruta):
        raise ErrorArchivo(f"No se encontró el archivo de equivalencias: {ruta}")
    df = pd.read_excel(ruta, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    # Formato nuevo (cod_lre_dt, id_concepto, tipo_concepto, nombre_concepto) → nombres internos
    df = df.rename(columns={"cod_lre_dt": "cod_lre", "id_concepto": "concepto_detalle", "tipo_concepto": "Tipo"})
    faltan = [c for c in ("cod_lre", "Tipo") if c not in df.columns]
    if faltan:
        raise ErrorArchivo(f"equiv_conceptos.xlsx: faltan columnas {faltan}.")
    df["cod"] = df["cod_lre"].astype(str).str.extract(r"\((\d{4})\)")[0]
    df["Tipo"] = df["Tipo"].astype(str).str.strip()
    df = df.dropna(subset=["cod"])
    tipos = df.groupby("cod")["Tipo"].agg(lambda t: sorted(set(t)))
    conflictos = {c: t for c, t in tipos.items() if len(t) > 1}
    if conflictos:
        raise ErrorArchivo(f"equiv_conceptos.xlsx: códigos con más de un Tipo {conflictos}.")
    return {c: t[0] for c, t in tipos.items()}


def agregar_cuadratura_liquido(df, tipos_lre, compensa=None):
    """
    Cuadratura del Total líquido (5501), por registro. Agrega después de 'Total líquido(5501)':
      - difLiqTotales_entrada = (5210 + 5220 + 5230 + 5240) − 5301 − 5501
      - difLiqDetalle_entrada = Σ columnas 2xxx/3xxx con signo según Tipo de equiv_conceptos
                                (Haber afecto/Haber exento suman; Descuento/Descuento Legal restan) − 5501.
                                No suman 5501 (control), 3164 (informativo) ni 3167 (zona extrema).
    0 = cuadra (tolerancia ±1). Registros con días trabajados (1115) = 0 no se validan → vacío.
    compensa: Serie (mismo índice) con el haber compensaSobre aplicado por el usuario; se agrega como
    compensaSobre_entrada (después de 5501, antes de las diferencias) y suma como haber en ambas fórmulas.
    attrs['cols_sin_tipo']: {columna: n° registros con monto} de columnas 2xxx/3xxx sin Tipo.
    """
    def num(col):
        return pd.to_numeric(df[col], errors="coerce").fillna(0)

    col_liq = _buscar_col_codigo(df, COL_LIQUIDO_DT)
    faltan = [c for c in [COL_LIQUIDO_DT, COL_TOTAL_DESC_DT] + CODIGOS_HABERES_TOT if _buscar_col_codigo(df, c) is None]
    if faltan:
        raise ErrorArchivo(f"No se encontraron las columnas {faltan} para la cuadratura del Total líquido.")
    liquido = num(col_liq)
    if compensa is None:
        compensa = pd.Series(None, index=df.index, dtype=object)
    comp = pd.to_numeric(compensa, errors="coerce").fillna(0)

    # 1) Totales DT
    haberes = sum(num(_buscar_col_codigo(df, c)) for c in CODIGOS_HABERES_TOT)
    dif_tot = haberes + comp - num(_buscar_col_codigo(df, COL_TOTAL_DESC_DT)) - liquido

    # 2) Detalle por Tipo
    calc_det = pd.Series(0.0, index=df.index)
    sin_tipo = {}
    for col in df.columns:
        m = re.search(r"\((\d{4})\)\s*$", str(col))
        if not m or m.group(1) in CODIGOS_NO_SUMAN or m.group(1)[0] not in "23":
            continue
        signo = TIPOS_SUMA.get(tipos_lre.get(m.group(1)))
        if signo is None:
            n = int((num(col) != 0).sum())
            if n:
                sin_tipo[col] = n
            continue
        calc_det += signo * num(col)
    dif_det = calc_det + comp - liquido

    col_trab = _buscar_col_codigo(df, COL_DIAS_TRAB_DT)
    valida = num(col_trab) != 0 if col_trab else pd.Series(True, index=df.index)

    def serie(dif):
        return pd.Series([int(round(d)) if v else None for d, v in zip(dif, valida)], index=df.index, dtype=object)

    pos = df.columns.get_loc(col_liq)
    df.insert(pos + 1, COL_COMPENSA, compensa.map(lambda v: None if pd.isna(v) or v == 0 else int(v)))
    df.insert(pos + 2, COL_DIF_LIQ_TOT, serie(dif_tot))
    df.insert(pos + 3, COL_DIF_LIQ_DET, serie(dif_det))
    df.attrs["cols_sin_tipo"] = sin_tipo
    df.attrs["cuadratura_no_validados"] = int((~valida).sum())
    return df


def casos_compensa_sobre(df):
    """
    Registros que califican para el ajuste compensaSobre (después de agregar_cuadratura_liquido, sin ajuste):
    días trabajados (1115) ≠ 0, Total líquido (5501) = 0 y difLiqTotales_entrada negativo (más allá de ±1).
    Retorna DataFrame con la posición del registro y el monto propuesto (= −difLiqTotales_entrada).
    """
    col_liq = _buscar_col_codigo(df, COL_LIQUIDO_DT)
    liq = pd.to_numeric(df[col_liq], errors="coerce").fillna(0)
    dif = pd.to_numeric(df[COL_DIF_LIQ_TOT], errors="coerce")
    mascara = dif.notna() & (liq == 0) & (dif < -TOLERANCIA_LIQ)
    pos = [i for i, m_ in enumerate(mascara.tolist()) if m_]
    col_rut, col_desc = _buscar_col_rut(df), _buscar_col_codigo(df, COL_TOTAL_DESC_DT)
    haberes = sum(pd.to_numeric(df[_buscar_col_codigo(df, c)], errors="coerce").fillna(0) for c in CODIGOS_HABERES_TOT)
    out = pd.DataFrame({
        "_pos": pos,
        COL_MES_PROCESO: df[COL_MES_PROCESO].iloc[pos].values,
        "Rut trabajador": df[col_rut].iloc[pos].values,
        "Total haberes (5210+5220+5230+5240)": haberes.iloc[pos].round(0).astype("int64").values,
        "Total descuentos (5301)": pd.to_numeric(df[col_desc], errors="coerce").fillna(0).iloc[pos].round(0).astype("int64").values,
        "Total líquido (5501)": liq.iloc[pos].round(0).astype("int64").values,
        COL_DIF_LIQ_TOT: dif.iloc[pos].astype("int64").values,
    })
    out["compensaSobre propuesto"] = -out[COL_DIF_LIQ_TOT]
    return out


def firma_compensa(casos):
    """Identifica el conjunto de casos (si cambian los archivos o el rango, el ajuste ya no aplica)."""
    return "|".join(f"{m}:{r}:{v}" for m, r, v in zip(casos[COL_MES_PROCESO], casos["Rut trabajador"],
                                                     casos["compensaSobre propuesto"]))


def codigos_sin_match(df, col_codigo, col_resultado):
    """Códigos (únicos) cuya búsqueda quedó vacía, para avisar al usuario."""
    col = _buscar_col_codigo(df, col_codigo)
    if col is None or col_resultado not in df.columns:
        return []
    return sorted({_cod(v) for v, r in zip(df[col], df[col_resultado]) if r == ""})


# ─────────────────────────────────────────────
# 4. EXCEL DE SALIDA
# ─────────────────────────────────────────────
def generar_excel(df, filas_manuales=None):
    """filas_manuales: {columna: [posiciones 0..n-1]} con valores ingresados a mano → celda naranjo claro."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Maestro")
        ws = writer.sheets["Maestro"]
        relleno = PatternFill("solid", fgColor="1A2744")
        fuente = Font(bold=True, color="FFFFFF", size=10)
        relleno_verde = PatternFill("solid", fgColor=VERDE_CLARO)
        fuente_verde = Font(bold=True, color="1A2744", size=10)
        for celda in ws[1]:
            nueva = celda.value in COLUMNAS_NUEVAS
            celda.fill = relleno_verde if nueva else relleno
            celda.font = fuente_verde if nueva else fuente
            celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[celda.column_letter].width = 16
            if nueva:
                # toda la columna en verde claro para diferenciarla de las originales
                for (c,) in ws.iter_rows(min_row=2, min_col=celda.column, max_col=celda.column):
                    c.fill = relleno_verde
                ws.column_dimensions[celda.column_letter].width = 20
            if celda.value in COLUMNAS_TASA:
                for (c,) in ws.iter_rows(min_row=2, min_col=celda.column, max_col=celda.column):
                    c.number_format = "0.00"
        # Filas con datos no encontrados → fila completa en amarillo
        relleno_amarillo = PatternFill("solid", fgColor=AMARILLO)
        for col_dato, info in DATOS_MANUALES.items():
            if col_dato not in df.columns:
                continue
            for i, v in enumerate(df[col_dato].tolist(), start=2):
                if v == info["texto"]:
                    for c in ws[i]:
                        c.fill = relleno_amarillo
        # Celdas ingresadas a mano → naranjo claro
        relleno_naranjo = PatternFill("solid", fgColor=NARANJO_CLARO)
        for col_dato, posiciones in (filas_manuales or {}).items():
            col_idx = list(df.columns).index(col_dato) + 1
            for pos in posiciones:
                ws.cell(pos + 2, col_idx).fill = relleno_naranjo
        # Cuadratura del Total líquido: diferencias fuera de tolerancia → celda en rojo claro
        relleno_rojo = PatternFill("solid", fgColor=ROJO_CLARO)
        for col_dif in (COL_DIF_LIQ_TOT, COL_DIF_LIQ_DET):
            if col_dif in df.columns:
                col_idx = list(df.columns).index(col_dif) + 1
                for i, v in enumerate(pd.to_numeric(df[col_dif], errors="coerce").tolist(), start=2):
                    if pd.notna(v) and abs(v) > TOLERANCIA_LIQ:
                        ws.cell(i, col_idx).fill = relleno_rojo
        # Validación 4151 = cesAporteCi + cesAporteSol: si no cuadra → ambas celdas en rojo claro
        if COL_CES_APORTE_CI in df.columns and COL_CES_APORTE_SOL in df.columns:
            dif_ces = diferencia_ces(df)
            idx_ci = list(df.columns).index(COL_CES_APORTE_CI) + 1
            idx_sol = list(df.columns).index(COL_CES_APORTE_SOL) + 1
            for i, v in enumerate(dif_ces.tolist(), start=2):
                if pd.notna(v) and abs(v) > TOLERANCIA_CES:
                    ws.cell(i, idx_ci).fill = relleno_rojo
                    ws.cell(i, idx_sol).fill = relleno_rojo
        ws.row_dimensions[1].height = 45
        ws.freeze_panes = "D2"   # fija Mes de proceso, Rut trabajador y MpRut_entrada
    return output.getvalue()


# ─────────────────────────────────────────────
# LOG DE ERRORES Y ADVERTENCIAS
# ─────────────────────────────────────────────
class LogProceso:
    """Acumula errores/advertencias (hoja Resumen) y registros afectados (hoja Detalle registros)."""

    def __init__(self):
        self.resumen = []
        self.detalle = []

    def _agregar(self, tipo, etapa, detalle, archivo="", tecnico=""):
        self.resumen.append({
            "Fecha y hora": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            "Tipo": tipo, "Etapa": etapa, "Archivo": archivo,
            "Detalle": detalle, "Detalle técnico": tecnico,
        })

    def error(self, etapa, detalle, archivo="", tecnico=""):
        self._agregar("ERROR", etapa, detalle, archivo, tecnico)

    def advertencia(self, etapa, detalle, archivo=""):
        self._agregar("ADVERTENCIA", etapa, detalle, archivo)

    def info(self, etapa, detalle, archivo=""):
        self._agregar("INFO", etapa, detalle, archivo)

    def registros(self, df, mascara, problema, col_valor=None, etiqueta_valor=""):
        """Agrega al detalle cada fila del consolidado donde 'mascara' es True."""
        col_rut = _buscar_col_rut(df)
        col_ini = _buscar_col_codigo(df, COL_FECHA_INI_DT)
        for _, fila in df[mascara].iterrows():
            self.detalle.append({
                COL_MES_PROCESO: fila.get(COL_MES_PROCESO, ""),
                "Rut trabajador": fila.get(col_rut, "") if col_rut else "",
                "Fecha inicio contrato": fila.get(col_ini, "") if col_ini else "",
                "Problema": problema,
                "Valor buscado": (f"{etiqueta_valor}{fila.get(col_valor, '')}" if col_valor else ""),
            })

    def hay_datos(self):
        return bool(self.resumen or self.detalle)

    def excel(self):
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            hojas = {
                "Resumen": pd.DataFrame(self.resumen, columns=["Fecha y hora", "Tipo", "Etapa", "Archivo",
                                                               "Detalle", "Detalle técnico"]),
                "Detalle registros": pd.DataFrame(self.detalle, columns=[COL_MES_PROCESO, "Rut trabajador",
                                                                         "Fecha inicio contrato", "Problema",
                                                                         "Valor buscado"]),
            }
            for nombre, df in hojas.items():
                df.to_excel(writer, index=False, sheet_name=nombre)
                ws = writer.sheets[nombre]
                for celda in ws[1]:
                    celda.fill = PatternFill("solid", fgColor="C53030")
                    celda.font = Font(bold=True, color="FFFFFF", size=10)
                    ws.column_dimensions[celda.column_letter].width = 22
                if nombre == "Resumen":
                    ws.column_dimensions["E"].width = 90
                    ws.column_dimensions["F"].width = 60
                    rojo, amarillo = PatternFill("solid", fgColor="FDE2E2"), PatternFill("solid", fgColor="FEF3C7")
                    verde = PatternFill("solid", fgColor=VERDE_CLARO)
                    for fila in ws.iter_rows(min_row=2):
                        relleno = {"ERROR": rojo, "INFO": verde}.get(fila[1].value, amarillo)
                        for c in fila:
                            c.fill = relleno
                            c.alignment = Alignment(wrap_text=True, vertical="top")
                else:
                    ws.column_dimensions["D"].width = 60
                ws.freeze_panes = "A2"
        return output.getvalue()


def boton_log(log, clave):
    if log.hay_datos():
        n_err = sum(1 for r in log.resumen if r["Tipo"] == "ERROR")
        n_adv = sum(1 for r in log.resumen if r["Tipo"] == "ADVERTENCIA")
        st.download_button(
            f"📄 Descargar log de errores ({n_err} error(es), {n_adv} advertencia(s), "
            f"{len(log.detalle)} registro(s) afectados)",
            data=log.excel(),
            file_name=f"log_errores_lre_dt_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=clave,
        )


def abortar(log, etapa, mensaje, archivo="", excepcion=None):
    """Muestra el error, lo registra en el log, ofrece la descarga del log y detiene el proceso."""
    tecnico = ""
    if excepcion is not None and not isinstance(excepcion, ErrorArchivo):
        tecnico = "".join(traceback.format_exception(type(excepcion), excepcion, excepcion.__traceback__))[-3000:]
    log.error(etapa, mensaje, archivo, tecnico)
    st.error(f"❌ {'Archivo `' + archivo + '`: ' if archivo else ''}{mensaje} Proceso abortado.")
    boton_log(log, "dt_log_abort")
    st.stop()


def advertir(log, etapa, mensaje_pantalla, mensaje_log=None, archivo=""):
    st.warning(f"⚠️ {mensaje_pantalla}")
    log.advertencia(etapa, mensaje_log or mensaje_pantalla.replace("**", ""), archivo)


def _leer_con_nombre(funcion, archivo):
    """Ejecuta un lector y, si falla, deja el nombre del archivo en la excepción."""
    try:
        return funcion(archivo)
    except Exception as e:  # noqa: BLE001
        e.archivo_origen = getattr(archivo, "name", "")
        raise


# ─────────────────────────────────────────────
# INGRESO MANUAL DE IMPONIBLES NO ENCONTRADOS (ventana emergente)
# ─────────────────────────────────────────────
def tabla_pendientes(df):
    """Una fila por (dato, Rut) con registros 'no encontrado' (meses y cantidad de registros)."""
    col_rut = _buscar_col_rut(df)
    filas = []
    for col_dato, info in DATOS_MANUALES.items():
        if not info.get("pedir", True):
            continue
        sin = df[df[col_dato] == info["texto"]]
        for rut, g in sin.groupby(sin[col_rut].map(normalizar_rut), sort=True):
            filas.append({"Dato": col_dato, "Etiqueta": info["etiqueta"], "Rut trabajador": rut,
                          "Meses": ", ".join(sorted(g[COL_MES_PROCESO].unique())), "Registros": len(g)})
    return pd.DataFrame(filas, columns=["Dato", "Etiqueta", "Rut trabajador", "Meses", "Registros"])


def aplicar_manuales(df, manuales):
    """
    manuales: {'columna|rut': valor}. Reemplaza el texto 'no encontrado' de esa columna y Rut por el valor.
    Retorna (df, {columna: [posiciones modificadas]}).
    """
    if not manuales:
        return df, {}
    df = df.copy()
    ruts = df[_buscar_col_rut(df)].map(normalizar_rut)
    modificadas = {}
    for clave, valor in manuales.items():
        col_dato, rut = clave.split("|", 1)
        mascara = (df[col_dato] == DATOS_MANUALES[col_dato]["texto"]) & (ruts == rut)
        if mascara.any():
            df.loc[mascara, col_dato] = int(valor)
            modificadas.setdefault(col_dato, []).extend(i for i, m_ in enumerate(mascara.tolist()) if m_)
    if COL_SUELDO_CONTRATO in modificadas and COL_ULT_IMP_SIN_LIC in df.columns:
        # El sueldo ingresado a mano completa ultImpSinLic_entrada (cuando no hay mes anterior sin licencia)
        antes = (df[COL_ULT_IMP_SIN_LIC] == TXT_IMP_NO_ENCONTRADO).tolist()
        df[COL_ULT_IMP_SIN_LIC] = calcular_ult_imp_sin_lic(df)
        despues = (df[COL_ULT_IMP_SIN_LIC] == TXT_IMP_NO_ENCONTRADO).tolist()
        resueltas = [i for i, (a, d) in enumerate(zip(antes, despues)) if a and not d]
        if resueltas:
            modificadas.setdefault(COL_ULT_IMP_SIN_LIC, []).extend(resueltas)
    return _recalcular_dependientes(df), modificadas


def _recalcular_dependientes(df):
    """Vuelve a calcular las columnas que dependen de ultImpSinLic_entrada."""
    if COL_IMP_MES_ANT_LIC in df.columns:
        df[COL_IMP_MES_ANT_LIC] = calcular_impo_mes_ant_lic(df)
    if COL_IMPONIBLE_LIC in df.columns:
        df[COL_IMPONIBLE_LIC] = calcular_imponible_lic(df)
    if COL_IMPO_VALIDADO in df.columns:
        df[COL_IMPO_VALIDADO] = calcular_impo_validado(df)
    if COL_BASECES_VALIDADO in df.columns:
        df[COL_BASECES_VALIDADO] = calcular_impo_validado(df, "topeces_entrada", COL_BASECES_VALIDADO)
    return df


def tabla_ult_imp_pendientes(df, mascara):
    """
    Una fila por Rut con registros con licencia sin un mes anterior sin licencia (mascara), con los meses,
    la cantidad de registros y el sueldo de contrato que se usaría si no se ingresa el último imponible.
    """
    columnas = [COL_PLANT_RUT, "Meses", "Registros", "Sueldo de contrato"]
    sub = df[mascara.values]
    if sub.empty:
        return pd.DataFrame(columns=columnas)
    col_rut = _buscar_col_rut(df)
    filas = []
    for rut, g in sub.groupby(sub[col_rut].map(normalizar_rut), sort=True):
        sc = pd.to_numeric(g[COL_SUELDO_CONTRATO], errors="coerce").dropna()
        filas.append({COL_PLANT_RUT: rut, "Meses": ", ".join(sorted(g[COL_MES_PROCESO].unique())),
                      "Registros": len(g), "Sueldo de contrato": int(sc.iloc[0]) if len(sc) else None})
    out = pd.DataFrame(filas, columns=columnas)
    out["Sueldo de contrato"] = out["Sueldo de contrato"].astype("Int64")
    return out


def aplicar_ult_imp_manual(df, valores):
    """
    valores: {rut normalizado: último imponible sin licencia ingresado por el usuario}.
    En los registros con licencia sin mes anterior sin licencia de esos Rut, ultImpSinLic_entrada pasa a ser
    min(valor ingresado, tope del mes); los demás Rut siguen con la lógica actual (sueldo de contrato).
    Retorna (df, posiciones modificadas).
    """
    if not valores or COL_ULT_IMP_SIN_LIC not in df.columns:
        return df, []
    df = df.copy()
    ruts = df[_buscar_col_rut(df)].map(normalizar_rut).tolist()
    sin_ant = sin_mes_anterior_sin_lic(df).tolist()
    df[COL_ULT_IMP_SIN_LIC] = calcular_ult_imp_sin_lic(df, valores)
    posiciones = [i for i, (s_, r) in enumerate(zip(sin_ant, ruts)) if s_ and r in valores]
    return _recalcular_dependientes(df), posiciones


def excel_plantilla_ult_imp(pend, guardados=None):
    """Plantilla Excel con los Rut pendientes para completar el último imponible sin licencia."""
    guardados = guardados or {}
    wb = Workbook()
    ws = wb.active
    ws.title = "Imponibles"
    encabezado = [COL_PLANT_RUT, "Meses con licencia", "Registros", "Sueldo de contrato (referencia)",
                  COL_PLANT_ULT_IMP]
    ws.append(encabezado)
    for _, f in pend.iterrows():
        sc = f["Sueldo de contrato"]
        ws.append([f[COL_PLANT_RUT], f["Meses"], int(f["Registros"]),
                   None if sc is None or pd.isna(sc) else int(sc), guardados.get(f[COL_PLANT_RUT])])
    relleno, fuente = PatternFill("solid", fgColor="1A2744"), Font(bold=True, color="FFFFFF", size=10)
    relleno_ing = PatternFill("solid", fgColor=VERDE_CLARO)
    for j, celda in enumerate(ws[1], start=1):
        celda.fill, celda.font = relleno, fuente
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[celda.column_letter].width = [16, 30, 11, 20, 22][j - 1]
    for fila in ws.iter_rows(min_row=2):
        fila[3].number_format = "#,##0"
        fila[4].number_format = "#,##0"
        fila[4].fill = relleno_ing
    ws.cell(1, 5).fill = PatternFill("solid", fgColor="00B4FF")
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ins = wb.create_sheet("Instrucciones")
    for linea in [
        "Último imponible sin licencia",
        "",
        "Estos trabajadores tienen licencia médica y en los CSV subidos no hay un mes anterior sin licencia,",
        "por lo que el programa no puede calcular su último imponible sin licencia.",
        "",
        f"1. Completa la columna '{COL_PLANT_ULT_IMP}' (en pesos, sin decimales) de los trabajadores que tengas.",
        "2. Deja en blanco los que no tengas: para ellos se usa el sueldo de contrato (con tope).",
        "3. No cambies los Rut ni el nombre de las columnas.",
        "4. Sube el archivo en la ventana 'Último imponible sin licencia' del paso 2.",
        "",
        "Al valor ingresado se le aplica el tope imponible de cada mes.",
    ]:
        ins.append([linea])
    ins["A1"].font = Font(bold=True, size=12, color="1E5591")
    ins.column_dimensions["A"].width = 110
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _monto_desde_texto(v):
    """Convierte un valor de la plantilla a entero (acepta 1.234.567, $ 1.234.567, 1234567,0). None si no sirve."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return int(round(v))
    txt = re.sub(r"[\s$]", "", str(v))
    if not txt:
        return None
    txt = txt.split(",")[0].replace(".", "")
    return int(txt) if txt.isdigit() else None


def leer_plantilla_ult_imp(archivo, ruts_pendientes):
    """
    Lee la plantilla completada. Retorna (valores {rut: monto > 0}, avisos [texto]).
    Ignora Rut que no están pendientes, montos vacíos, en 0 o no numéricos (con aviso).
    """
    df = _leer_excel_con_encabezado(archivo, [COL_PLANT_RUT, COL_PLANT_ULT_IMP])
    pend = set(ruts_pendientes)
    valores, avisos, fuera, malos, repetidos = {}, [], [], [], []
    for rut_txt, monto in zip(df[COL_PLANT_RUT], df[COL_PLANT_ULT_IMP]):
        if rut_txt is None or (isinstance(rut_txt, float) and pd.isna(rut_txt)):
            continue
        rut = normalizar_rut(rut_txt)
        v = _monto_desde_texto(monto)
        if monto is not None and not (isinstance(monto, float) and pd.isna(monto)) and (v is None or v <= 0) \
                and str(monto).strip() not in ("", "0"):
            malos.append(rut)
            continue
        if not v or v <= 0:
            continue
        if rut not in pend:
            fuera.append(rut)
            continue
        if rut in valores:
            repetidos.append(rut)
            continue
        valores[rut] = v
    if fuera:
        avisos.append(f"Rut que no están pendientes (se ignoraron): {', '.join(fuera)}")
    if malos:
        avisos.append(f"Montos que no son un número válido (se ignoraron): {', '.join(malos)}")
    if repetidos:
        avisos.append(f"Rut repetidos (se usó la primera fila): {', '.join(repetidos)}")
    return valores, avisos


def _usar_sueldo_contrato():
    """Acción 'Usar sueldo de contrato': lógica actual para todos los Rut pendientes."""
    for r in st.session_state.get(CLAVE_ULT_IMP_MANUAL, {}):
        st.session_state.pop(f"ultimp_{r}", None)
    st.session_state[CLAVE_ULT_IMP_MANUAL] = {}
    st.session_state[CLAVE_ULT_IMP_MODO] = "contrato"


def ventana_ult_imp(pend):
    """Ventana emergente para ingresar el último imponible sin licencia por Rut (en pantalla o con plantilla Excel)."""
    guardados = st.session_state.get(CLAVE_ULT_IMP_MANUAL, {})
    ruts = pend[COL_PLANT_RUT].tolist()

    def guardar(valores):
        for r in ruts:
            st.session_state.pop(f"ultimp_{r}", None)
        st.session_state[CLAVE_ULT_IMP_MANUAL] = valores
        st.session_state[CLAVE_ULT_IMP_MODO] = "manual" if valores else "contrato"
        st.rerun()

    def contenido():
        st.markdown("Estos trabajadores tienen licencia y en los CSV subidos no hay un mes anterior sin licencia. "
                    "Ingresa su **último imponible sin licencia** si lo tienes; a los que dejes en blanco se les "
                    "aplica la lógica actual (**sueldo de contrato**). En ambos casos se aplica el tope imponible "
                    "del mes.")
        with st.expander("📄 Completar con una plantilla Excel", expanded=len(ruts) > 10):
            c1, c2 = st.columns(2)
            c1.download_button("⬇️ Descargar plantilla", data=excel_plantilla_ult_imp(pend, guardados),
                               file_name=f"plantilla_ultimo_imponible_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key="dl_plantilla_ultimp", use_container_width=True)
            arch = st.file_uploader("Sube la plantilla completada", type=["xlsx"], key="up_plantilla_ultimp")
            if c2.button("📥 Cargar desde Excel", disabled=arch is None, use_container_width=True,
                         key="btn_cargar_ultimp"):
                try:
                    valores, avisos = leer_plantilla_ult_imp(arch, ruts)
                except Exception as e:  # noqa: BLE001
                    st.error(f"No se pudo leer la plantilla: {e}")
                else:
                    for a in avisos:
                        st.warning(a)
                    if not valores:
                        st.error("La plantilla no trae ningún último imponible para los Rut pendientes.")
                    elif not avisos:
                        guardar(valores)
                    else:
                        st.session_state["ultimp_excel_ok"] = valores
            if st.session_state.get("ultimp_excel_ok"):
                n = len(st.session_state["ultimp_excel_ok"])
                if st.button(f"Usar los {n} imponible(s) de la plantilla", type="primary", key="btn_ultimp_excel_ok"):
                    guardar(st.session_state.pop("ultimp_excel_ok"))
        with st.form("form_ultimp", border=False):
            valores = {}
            for _, fila in pend.iterrows():
                r = fila[COL_PLANT_RUT]
                sc = fila["Sueldo de contrato"]
                ref = (f"sueldo de contrato ${_miles(sc)}" if sc is not None and not pd.isna(sc)
                       else "sin sueldo de contrato")
                c_rut, c_val = st.columns([3, 2])
                c_rut.markdown(f"**{r}**  \n{fila['Registros']} registro(s): {fila['Meses']} · {ref}")
                valores[r] = c_val.number_input(
                    f"Último imponible {r}", min_value=0, step=1, value=guardados.get(r),
                    placeholder="En blanco: sueldo de contrato", label_visibility="collapsed", key=f"ultimp_{r}")
            c1, c2 = st.columns(2)
            ok = c1.form_submit_button("💾 Guardar", type="primary", use_container_width=True)
            borrar = c2.form_submit_button("🗑️ Borrar ingresos", use_container_width=True)
        if ok:
            guardar({r: int(v) for r, v in valores.items() if v is not None and v > 0})
        if borrar:
            for r in ruts:
                st.session_state.pop(f"ultimp_{r}", None)
            st.session_state[CLAVE_ULT_IMP_MANUAL] = {}
            st.session_state.pop(CLAVE_ULT_IMP_MODO, None)
            st.rerun()

    deco = _dialogo("✍️ Último imponible sin licencia")
    if deco:
        deco(contenido)()
    else:   # Streamlit antiguo: se muestra en la página
        with st.container(border=True):
            contenido()


def _dialogo(titulo):
    """st.dialog (ventana emergente) si la versión de Streamlit lo tiene; si no, experimental_dialog."""
    deco = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
    return deco(titulo, width="large") if deco else None


def ventana_manual(pendientes):
    """Ventana emergente para ingresar a mano los datos no encontrados (imponible / sueldo)."""
    guardados = st.session_state.get(CLAVE_IMP_MANUAL, {})

    def contenido():
        st.markdown("Ingresa los datos que el programa no pudo encontrar. "
                    "Cada valor se aplica a todos los registros de ese Rut. Deja en blanco los que no tengas.")
        with st.form("form_manuales", border=False):
            valores = {}
            for etiqueta, grupo in pendientes.groupby("Etiqueta", sort=False):
                st.markdown(f"#### {etiqueta}")
                for _, fila in grupo.iterrows():
                    clave = f"{fila['Dato']}|{fila['Rut trabajador']}"
                    c_rut, c_val = st.columns([3, 2])
                    c_rut.markdown(f"**{fila['Rut trabajador']}**  \n{fila['Registros']} registro(s): {fila['Meses']}")
                    valores[clave] = c_val.number_input(
                        f"{etiqueta} {fila['Rut trabajador']}", min_value=0, step=1, value=guardados.get(clave),
                        placeholder="Ej: 850000", label_visibility="collapsed", key=f"manual_{clave}",
                    )
            c1, c2 = st.columns(2)
            guardar = c1.form_submit_button("💾 Guardar", type="primary", use_container_width=True)
            borrar = c2.form_submit_button("🗑️ Borrar ingresos", use_container_width=True)
        if guardar:
            st.session_state[CLAVE_IMP_MANUAL] = {k: int(v) for k, v in valores.items() if v is not None and v > 0}
            st.rerun()
        if borrar:
            st.session_state[CLAVE_IMP_MANUAL] = {}
            for k in valores:
                st.session_state.pop(f"manual_{k}", None)
            st.rerun()

    deco = _dialogo("✍️ Datos no encontrados")
    if deco:
        deco(contenido)()
    else:   # Streamlit antiguo: se muestra en la página
        with st.container(border=True):
            contenido()


# ─────────────────────────────────────────────
# SELECCIÓN DE MESES A PROCESAR
# ─────────────────────────────────────────────
def selector_rango_meses(meses):
    """
    El usuario elige un rango de meses corridos (desde – hasta) entre los meses subidos.
    Un solo mes = desde y hasta iguales; todos = rango completo (valor por defecto).
    Retorna (mes_desde, mes_hasta).
    """
    if len(meses) == 1:
        st.markdown(f"📅 **Mes a procesar:** {meses[0]}")
        return meses[0], meses[0]
    desde, hasta = st.select_slider(
        "📅 Meses a procesar (desde – hasta)",
        options=meses,
        value=(meses[0], meses[-1]),
        key=f"rango_meses_{meses[0]}_{meses[-1]}_{len(meses)}",
        help="Rango de meses corridos. Para un solo mes, deja ambos extremos en el mismo mes. "
             "Los meses subidos fuera del rango se usan solo como historia (meses anteriores).",
    )
    return desde, hasta


def filtrar_rango(df, en_rango, filas_manuales):
    """
    Deja en el maestro solo los registros del rango elegido. Los cálculos ya se hicieron con todos los
    meses subidos (historia). Reajusta las posiciones de celdas manuales y las listas de advertencias.
    """
    posiciones = [i for i, m_ in enumerate(en_rango.tolist()) if m_]
    nueva_pos = {p: j for j, p in enumerate(posiciones)}
    filas = {c: [nueva_pos[p] for p in ps if p in nueva_pos] for c, ps in (filas_manuales or {}).items()}
    filas = {c: ps for c, ps in filas.items() if ps}

    attrs = dict(df.attrs)
    out = df[en_rango.values].reset_index(drop=True)

    col_rut, col_ini = _buscar_col_rut(out), _buscar_col_codigo(out, COL_FECHA_INI_DT)
    sin_emp = out[COL_EMPRESA] == ""
    attrs["empleados_sin_match"] = sorted(
        (out.loc[sin_emp, col_rut].map(normalizar_rut) + out.loc[sin_emp, col_ini].map(normalizar_fecha)).unique().tolist()
    )
    empresas_rango = {str(v) for v in out[COL_EMPRESA]}
    for clave in ("id_empresa_sin_match", "empresas_sin_match"):
        attrs[clave] = [e for e in attrs.get(clave, []) if e in empresas_rango]
    sin_hist = out[COL_PORC_AFP].isna() & (out[COL_NOMBRE_AFP] != "")
    attrs["afp_hist_sin_match"] = sorted(
        (out.loc[sin_hist, COL_MES_PROCESO].astype(str) + out.loc[sin_hist, COL_NOMBRE_AFP].astype(str))
        .str.lower().unique().tolist()
    )
    out.attrs = attrs
    return out, filas


def nombre_archivo_maestro(mes_desde, mes_hasta, meses_subidos):
    """
    maestro_lre_dt_<periodo>_<fecha hora>.xlsx
      - Todos los meses subidos: todos_2026  (todos los archivos son del mismo año)
      - Un mes:                   2026-03
      - Rango:                    2026-01_a_2026-03
    """
    if mes_desde == meses_subidos[0] and mes_hasta == meses_subidos[-1]:
        periodo = f"todos_{meses_subidos[0][:4]}"
    elif mes_desde == mes_hasta:
        periodo = mes_desde
    else:
        periodo = f"{mes_desde}_a_{mes_hasta}"
    return f"maestro_lre_dt_{periodo}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"




# ─────────────────────────────────────────────
# INTERFAZ POR PASOS (1 Archivos · 2 Revisión · 3 Maestro · 4 Archivo de carga · 5 Descargas)
# Los cálculos son los mismos de siempre; aquí solo se ordena la presentación.
# ─────────────────────────────────────────────
CLAVE_PASO = "lre_dt_paso"            # paso visible (1 a 5)
CLAVE_RONDA = "lre_dt_ronda"          # cambia al "Empezar otra migración" (reinicia los cargadores)
CLAVE_RANGO = "lre_dt_rango"          # último rango de meses elegido (se conserva al cambiar de paso)

# (clave, número, tipo, título, extensiones, varios archivos, ayuda)
CARGADORES = [
    ("up_csv", 1, "CSV, uno por mes", "LRE descargados desde la DT", ["csv"], True,
     "El nombre de cada archivo debe incluir año-mes. Ej: Ene_26_declaracion.csv, 2026-01.csv, 202601.csv"),
    ("up_empleados", 2, "Excel de Rex+", "Listado de empleados", ["xlsx"], False,
     "Acepta la Consulta Emp y Contratos (columnas por nombre: Rut, Fecha inicio contrato, N° Contrato, Empresa, "
     "Horas semanales, Tipo contr., Cambio a Indefin.) o el listado completo (Contrato col. BE, Empresa col. BG). "
     "Se cruza por Rut + Fecha inicio contrato. Los contratos de honorarios (H) se excluyen."),
    ("up_empresas", 3, "Excel de Rex+", "Listado de empresas", ["xlsx"], False, None),
    ("up_cot_hist", 4, "tabla de referencia", "Cotizaciones históricas AFP y SIS", ["xlsx"], False,
     "Columnas requeridas: id_afp_hist, cot_hist_afp, sis_hist."),
    ("up_parametros", 5, "tabla de referencia", "Parámetros mensuales", ["xlsx"], False,
     "Una fila por mes (mes_Proc = yyyy-mm) con topes AFP, cesantía y salud."),
    ("up_lista_conceptos", 6, "Excel de Rex+", "Lista de conceptos", ["xlsx"], False,
     "Se valida que los aportes del empleador (aporteAFPemp, aporteFAPPCEV, aporteFAPPBAC, "
     "aportesegurocovid y sus reliquidaciones) no tengan Código LRE."),
]

# Temas de "Revisiones por tema" y de qué etapas del log vienen sus avisos
TEMAS = ["Archivos de la DT", "Cruce con listados de empleados y empresas", "Instituciones y tasas",
         "Parámetros mensuales", "Licencias médicas y sueldos", "Cuadraturas"]
TEMA_DE_ETAPA = {
    "Lectura de CSV de la DT": TEMAS[0], "Consolidación": TEMAS[0], "Selección de meses": TEMAS[0],
    "Lectura de archivos de referencia": TEMAS[1], "Cruce con listado de empleados": TEMAS[1],
    "Cruce con listado de empresas": TEMAS[1], "Validación Lista de conceptos": TEMAS[1],
    "Cruce con Instituciones.xlsx": TEMAS[2], "Cruce con cotizaciones históricas AFP/SIS": TEMAS[2],
    "Parámetros mensuales": TEMAS[3],
    "Último imponible sin licencia": TEMAS[4], "Sueldo de contrato": TEMAS[4],
    "Cuadratura Total líquido (5501)": TEMAS[5], "Desglose AFC aporte empleador (4151)": TEMAS[5],
}


class Avisos:
    """Junta los avisos por tema para mostrarlos agrupados (y los anota en el log como siempre)."""

    def __init__(self, log):
        self.log = log
        self.items = {t: [] for t in TEMAS}

    def advertir(self, etapa, texto, texto_log=None, archivo=""):
        self.items[TEMA_DE_ETAPA.get(etapa, TEMAS[0])].append(("aviso", texto))
        self.log.advertencia(etapa, texto_log or texto.replace("**", ""), archivo)

    def ok(self, tema, texto):
        self.items[tema].append(("ok", texto))

    def nota(self, tema, texto):
        self.items[tema].append(("nota", texto))

    def n_avisos(self, tema):
        return sum(1 for tipo, _ in self.items[tema] if tipo == "aviso")


def _ir_a(paso):
    st.session_state[CLAVE_PASO] = paso


def _empezar_otra():
    ronda = st.session_state.get(CLAVE_RONDA, 0) + 1
    for k in [CLAVE_PASO, CLAVE_RANGO, CLAVE_IMP_MANUAL, CLAVE_COMPENSA, CLAVE_ULT_IMP_MANUAL, CLAVE_ULT_IMP_MODO]:
        st.session_state.pop(k, None)
    st.session_state[CLAVE_RONDA] = ronda


def _miles(n):
    return f"{int(round(n)):,}".replace(",", ".")


def _cargadores(paso, ronda, ui):
    """
    Dibuja los 6 cargadores (en el paso 1 como tarjetas; en los demás dentro de un desplegable, para que los
    archivos no se pierdan al cambiar de paso). Retorna ({clave: archivo(s)}, {clave: espacio para el estado}).
    """
    claves = {c[0]: f"{c[0]}_{ronda}" for c in CARGADORES}
    cargados = sum(1 for c in CARGADORES if st.session_state.get(claves[c[0]]))
    destino = st.container() if paso == 1 else st.expander(
        f"📁 Archivos cargados ({cargados} de 6) — abre aquí para cambiar alguno")
    archivos, espacios = {}, {}
    with destino:
        if paso == 1:
            espacios["_progreso"] = st.empty()
        cols = st.columns(2)
        for i, (clave, num, tipo, titulo, ext, varios, ayuda) in enumerate(CARGADORES):
            with cols[i % 2]:
                with st.container(border=True):
                    espacios[clave] = st.empty()
                    archivos[clave] = st.file_uploader(
                        f"Archivo {num} · {titulo}", type=ext, accept_multiple_files=varios,
                        key=claves[clave], help=ayuda, label_visibility="collapsed")
                    if clave == "up_empleados":
                        _ayuda_consulta_empleados(ronda)
    for clave, num, tipo, titulo, *_ in CARGADORES:
        espacios[clave].markdown(ui.tarjeta_archivo_titulo(num, tipo, titulo, bool(archivos[clave]))
                                 + ('<div class="rx-up-st">Arrastra el archivo aquí o búscalo en tu computador.</div>'
                                    if not archivos[clave] else ""), unsafe_allow_html=True)
    return archivos, espacios


def _ayuda_consulta_empleados(ronda):
    """Botón con las instrucciones y la consulta directa de Rex+ para obtener el listado de empleados (se copia con
    el ícono de la esquina del cuadro de código). Popover: funciona también dentro del desplegable de los pasos 2–5."""
    with st.popover("📋 Cómo obtener este archivo (consulta directa en Rex+)", use_container_width=True):
        st.markdown(
            f"1. En Rex+, crea una **consulta directa** con el nombre sugerido **{NOMBRE_CONSULTA_EMPLEADOS}**.\n"
            "2. Copia la consulta de abajo (ícono de copiar, arriba a la derecha del cuadro) y pégala en la consulta directa.\n"
            "3. Ejecuta la consulta y descarga el resultado en Excel.\n"
            "4. Sube ese Excel en esta tarjeta.")
        st.code(SQL_CONSULTA_EMPLEADOS, language="sql")
        st.caption("También se acepta el listado de empleados completo de Rex+ (Contrato en la columna BE y Empresa "
                   "en la BG). Los contratos de honorarios (H) se excluyen.")


def _estado_cargador(espacios, clave, ui, detalle_html):
    num, tipo, titulo = next((c[1], c[2], c[3]) for c in CARGADORES if c[0] == clave)
    espacios[clave].markdown(ui.tarjeta_archivo_titulo(num, tipo, titulo, True)
                             + f'<div class="rx rx-up-st">{detalle_html}</div>', unsafe_allow_html=True)


def _selector_meses(meses, contenedor):
    """Rango de meses (desde – hasta). Se recuerda al cambiar de paso."""
    guardado = st.session_state.get(CLAVE_RANGO)
    valor = guardado if guardado and guardado[0] in meses and guardado[1] in meses else (meses[0], meses[-1])
    if len(meses) == 1:
        contenedor.markdown(f"📅 **Mes a procesar:** {meses[0]}")
        return meses[0], meses[0]
    desde, hasta = contenedor.select_slider(
        "📅 Meses a procesar (desde – hasta)", options=meses, value=valor,
        key=f"rango_meses_{meses[0]}_{meses[-1]}_{len(meses)}",
        help="Rango de meses corridos. Para un solo mes, deja ambos extremos en el mismo mes. "
             "Los meses subidos fuera del rango se usan solo como historia (meses anteriores).")
    st.session_state[CLAVE_RANGO] = (desde, hasta)
    return desde, hasta


def _navegacion(paso, siguiente=None, texto_sig="", anterior=True, clave=""):
    st.write("")
    c1, _, c3 = st.columns([1.4, 1, 1.4])
    if anterior and paso > 1:
        c1.button(f"← Volver a {ui_pasos()[paso - 2]}", key=f"nav_back_{clave}", on_click=_ir_a, args=(paso - 1,),
                  use_container_width=True)
    if siguiente:
        c3.button(texto_sig, type="primary", key=f"nav_next_{clave}", on_click=_ir_a, args=(siguiente,),
                  use_container_width=True)


def ui_pasos():
    import migracion_lre_dt_ui as ui
    return ui.PASOS


def main():
    st.set_page_config(page_title="Migración desde LRE DT", page_icon="🏛️", layout="wide")
    from salir import boton_salir  # noqa: E402
    import migracion_lre_dt_ui as ui  # noqa: E402
    from migracion_lre_dt_etapa2 import (calcular_etapa2, excel_carga, mostrar_etapa2,  # noqa: E402
                                         nombre_archivo_carga)
    boton_salir()
    ui.estilos()
    log = LogProceso()
    av = Avisos(log)
    ronda = st.session_state.get(CLAVE_RONDA, 0)
    paso = st.session_state.get(CLAVE_PASO, 1)

    # Encabezado, indicador de pasos y rango de meses se llenan más abajo, cuando ya hay datos
    zona_enc = st.container()
    zona_pasos = st.empty()

    try:
        instituciones = cargar_instituciones()
    except Exception as e:  # noqa: BLE001
        abortar(log, "Carga de Instituciones.xlsx", str(e), "Instituciones.xlsx", e)
    try:
        tipos_lre = cargar_equiv_conceptos()
    except Exception as e:  # noqa: BLE001
        abortar(log, "Carga de equiv_conceptos.xlsx", str(e), "equiv_conceptos.xlsx", e)

    # ── Cargadores (siempre se dibujan, para que los archivos se mantengan)
    archivos_up, espacios = _cargadores(paso, ronda, ui)
    archivos = archivos_up["up_csv"]
    archivo_empleados, archivo_empresas = archivos_up["up_empleados"], archivos_up["up_empresas"]
    archivo_cot_hist, archivo_parametros = archivos_up["up_cot_hist"], archivos_up["up_parametros"]
    archivo_lista = archivos_up["up_lista_conceptos"]
    faltantes = [c[3] for c in CARGADORES if not archivos_up[c[0]]]
    if faltantes:
        paso = 1
        st.session_state[CLAVE_PASO] = 1

    with zona_enc:
        if paso == 1:
            ui.encabezado("Carga los archivos",
                          "Sube los seis archivos. Cuando estén todos, revisa los datos con el botón de abajo.")
    zona_pasos.empty()
    with zona_pasos.container():
        ui.indicador_pasos(paso)

    if paso == 1:
        espacios["_progreso"].empty()
        with espacios["_progreso"].container():
            ui.progreso(6 - len(faltantes), 6, faltantes)
    if archivos:
        chips = "".join(
            f'<span class="rx-chip{"" if extraer_periodo(f.name) else " err"}">{ui.esc(f.name)} · '
            f'{extraer_periodo(f.name) or "sin año-mes"}</span>' for f in archivos)
        _estado_cargador(espacios, "up_csv", ui, chips)

    if faltantes:
        st.info("ℹ️ El nombre de cada CSV debe traer el año y el mes (por ejemplo **2026-07.csv**) y todos deben ser "
                "del mismo año. Sube también los meses anteriores si hay licencias: se usan como historia.")
        with st.expander("🏦 Instituciones que reconoce el programa: "
                         + " · ".join(f"{h} {len(d)}" for h, d in instituciones.items())):
            for hoja, df_inst in instituciones.items():
                st.markdown(f"**{hoja}**")
                st.dataframe(df_inst, use_container_width=True, hide_index=True)
        st.button(f"Revisar datos (falta{'n' if len(faltantes) > 1 else ''} {len(faltantes)} archivo"
                  f"{'s' if len(faltantes) > 1 else ''})", disabled=True, key="btn_revisar_off")
        return

    # ── Lectura de archivos de referencia
    try:
        empleados = _leer_con_nombre(cargar_empleados, archivo_empleados)
        empresas = _leer_con_nombre(cargar_empresas, archivo_empresas)
        cot_afp_hist = _leer_con_nombre(cargar_cot_afp_hist, archivo_cot_hist)
        parametros = _leer_con_nombre(cargar_parametros, archivo_parametros)
        lista_conceptos = _leer_con_nombre(cargar_lista_conceptos, archivo_lista)
    except Exception as e:  # noqa: BLE001
        st.session_state[CLAVE_PASO] = 1
        abortar(log, "Lectura de archivos de referencia",
                f"No se pudo leer el archivo: {e}", getattr(e, "archivo_origen", ""), e)
    _estado_cargador(espacios, "up_empleados", ui, f"{ui.esc(archivo_empleados.name)} · <b>{len(empleados)} empleados</b> leídos"
                     + (f" · {len(empleados.attrs.get('excluidos_honorarios', []))} honorarios excluidos"
                        if empleados.attrs.get("excluidos_honorarios") else ""))
    _estado_cargador(espacios, "up_empresas", ui, f"{ui.esc(archivo_empresas.name)} · <b>{len(empresas)} empresa(s)</b> leída(s)")
    _estado_cargador(espacios, "up_cot_hist", ui, f"{ui.esc(archivo_cot_hist.name)} · <b>{len(cot_afp_hist)} tasas</b> leídas")
    _estado_cargador(espacios, "up_parametros", ui, f"{ui.esc(archivo_parametros.name)} · <b>{len(parametros)} meses</b> leídos")
    _estado_cargador(espacios, "up_lista_conceptos", ui, f"{ui.esc(archivo_lista.name)} · <b>{len(lista_conceptos)} conceptos</b> leídos")
    usadas = empleados.attrs.get("columnas_usadas", {})
    excl_h = empleados.attrs.get("excluidos_honorarios", [])
    if excl_h:
        log.info("Lectura de archivos de referencia",
                 f"Listado de empleados — {len(excl_h)} contrato(s) de honorarios (Tipo contr. = H) excluidos: "
                 + ", ".join(excl_h), archivo_empleados.name)
    log.info("Lectura de archivos de referencia", f"Listado de empleados — formato: {empleados.attrs.get('formato', '')}",
             archivo_empleados.name)
    log.info("Lectura de archivos de referencia", "Listado de empleados — columnas usadas: "
             + ", ".join(f"{k} → '{v}'" for k, v in usadas.items()), archivo_empleados.name)
    for faltante in empleados.attrs.get("columnas_faltantes", []):
        av.advertir("Lectura de archivos de referencia",
                    f"El listado de empleados no tiene la columna **'{faltante}'**; ese dato quedará vacío en el maestro.",
                    archivo=archivo_empleados.name)

    con_codigo, no_encontrados = validar_conceptos_sin_lre(lista_conceptos)
    if con_codigo.empty:
        log.info("Validación Lista de conceptos",
                 "Ningún aporte del empleador revisado tiene Código LRE: " + ", ".join(CONCEPTOS_SIN_LRE),
                 archivo_lista.name)
    else:
        for _, fila in con_codigo.iterrows():
            log.error("Validación Lista de conceptos",
                      f"{fila[COL_LC_CONCEPTO]} tiene Código LRE '{fila[COL_LC_CODIGO_LRE]}' y no debería tenerlo.",
                      archivo_lista.name)
    if no_encontrados:
        av.advertir("Validación Lista de conceptos",
                    f"Conceptos que no aparecen en la Lista de conceptos: **{', '.join(no_encontrados)}**.",
                    archivo=archivo_lista.name)

    # ── Validaciones de los CSV (si una falla, se detiene todo)
    validos, invalidos = validar_nombres(archivos)
    if invalidos:
        st.session_state[CLAVE_PASO] = 1
        for n in invalidos:
            log.error("Validación de nombres", f"{MSG_NOMBRE_INVALIDO}: no incluye año-mes en el nombre.", n)
        abortar(log, "Validación de nombres",
                f"**{MSG_NOMBRE_INVALIDO}.** Archivos sin año-mes en el nombre: " + ", ".join(f"`{n}`" for n in invalidos))
    por_anio = {}
    for f, periodo in validos:
        por_anio.setdefault(periodo[:4], []).append(f.name)
    if len(por_anio) > 1:
        st.session_state[CLAVE_PASO] = 1
        for anio, nombres in sorted(por_anio.items()):
            log.error("Validación de año", f"{MSG_ANIOS_DISTINTOS}: archivo(s) del año {anio}.", ", ".join(nombres))
        abortar(log, "Validación de año",
                f"**{MSG_ANIOS_DISTINTOS}.** Sube solo archivos de un mismo año. "
                + " · ".join(f"{anio}: " + ", ".join(f"`{n}`" for n in sorted(nombres))
                             for anio, nombres in sorted(por_anio.items())))
    for f, _ in validos:
        try:
            leer_archivo_dt(f)
        except Exception as e:  # noqa: BLE001
            st.session_state[CLAVE_PASO] = 1
            abortar(log, "Lectura de CSV de la DT", f"Error en la estructura del archivo: {e}", f.name, e)
    try:
        df_cons, resumen = consolidar(validos, instituciones, cot_afp_hist, empleados, empresas, parametros)
    except Exception as e:  # noqa: BLE001
        st.session_state[CLAVE_PASO] = 1
        abortar(log, "Consolidación", f"No se pudieron consolidar los archivos: {e}",
                getattr(e, "archivo_origen", ""), e)

    df_resumen = pd.DataFrame(resumen)
    meses_subidos = sorted(df_cons[COL_MES_PROCESO].unique())

    # ── Encabezado de los pasos 2 a 5 con el rango de meses
    titulos = {2: "Revisión de los datos", 3: "Maestro", 4: "Archivo de carga", 5: "Listo para cargar en Rex+"}
    if paso == 1:
        guardado = st.session_state.get(CLAVE_RANGO)
        mes_desde, mes_hasta = (guardado if guardado and guardado[0] in meses_subidos and guardado[1] in meses_subidos
                                else (meses_subidos[0], meses_subidos[-1]))
    else:
        with zona_enc:
            c_t, c_r = st.columns([3, 2])
            espacio_titulo = c_t.empty()
            mes_desde, mes_hasta = _selector_meses(meses_subidos, c_r)

    en_rango = df_cons[COL_MES_PROCESO].between(mes_desde, mes_hasta)
    df_resumen["En el maestro"] = df_resumen[COL_MES_PROCESO].between(mes_desde, mes_hasta).map(
        {True: "Sí", False: "No (solo historia)"})
    faltan_csv = [str(p) for p in pd.period_range(mes_desde, mes_hasta, freq="M")
                  if str(p) not in set(meses_subidos)]

    # ── Cálculos (los mismos de siempre)
    pendientes = tabla_pendientes(df_cons[en_rango])
    claves_pend = {f"{d}|{r}" for d, r in zip(pendientes["Dato"], pendientes["Rut trabajador"])}
    manuales = {k: v for k, v in st.session_state.get(CLAVE_IMP_MANUAL, {}).items() if k in claves_pend}
    df_cons, filas_manuales = aplicar_manuales(df_cons, manuales)
    # Último imponible sin licencia: ingresado por el usuario (por Rut) o lógica actual (sueldo de contrato)
    sin_ant_todo = sin_mes_anterior_sin_lic(df_cons)
    pend_ult = tabla_ult_imp_pendientes(df_cons, sin_ant_todo & en_rango.values)
    ruts_pend_ult = set(pend_ult[COL_PLANT_RUT])
    modo_ult = st.session_state.get(CLAVE_ULT_IMP_MODO)
    ult_manuales = ({r: v for r, v in st.session_state.get(CLAVE_ULT_IMP_MANUAL, {}).items() if r in ruts_pend_ult}
                    if modo_ult == "manual" else {})
    df_cons, pos_ult = aplicar_ult_imp_manual(df_cons, ult_manuales)
    if pos_ult:
        filas_manuales[COL_ULT_IMP_SIN_LIC] = sorted(set(filas_manuales.get(COL_ULT_IMP_SIN_LIC, [])) | set(pos_ult))
        filas_manuales[FILAS_ULT_IMP_MANUAL] = pos_ult
    sin_mes_ant = sin_ant_todo[en_rango.values].reset_index(drop=True)
    df_cons, filas_manuales = filtrar_rango(df_cons, en_rango, filas_manuales)
    filas_ult_manual = filas_manuales.pop(FILAS_ULT_IMP_MANUAL, [])
    try:
        df_sin_cuad = df_cons
        df_cons = agregar_cuadratura_liquido(df_sin_cuad.copy(), tipos_lre)
        casos_comp = casos_compensa_sobre(df_cons)
        firma_comp = firma_compensa(casos_comp) if not casos_comp.empty else ""
        ajuste_aplicado = bool(firma_comp) and st.session_state.get(CLAVE_COMPENSA) == firma_comp
        if ajuste_aplicado:
            compensa = pd.Series(None, index=df_sin_cuad.index, dtype=object)
            compensa.iloc[casos_comp["_pos"].tolist()] = casos_comp["compensaSobre propuesto"].tolist()
            df_cons = agregar_cuadratura_liquido(df_sin_cuad.copy(), tipos_lre, compensa)
    except Exception as e:  # noqa: BLE001
        abortar(log, "Cuadratura Total líquido (5501)", str(e), excepcion=e)
    meses = sorted(df_cons[COL_MES_PROCESO].unique())
    col_rut = _buscar_col_rut(df_cons)
    ruts = df_cons[col_rut].map(normalizar_rut)
    n_trab = ruts.nunique()

    # ── Avisos agrupados por tema (pantalla) + log
    if faltan_csv:
        av.advertir("Selección de meses",
                    f"El rango {mes_desde} a {mes_hasta} incluye meses sin CSV subido: **{', '.join(faltan_csv)}**.")
    for nombre_arch, cols in df_cons.attrs.get("columnas_descartadas", []):
        av.advertir("Lectura de CSV de la DT",
                    f"`{nombre_arch}` trae columnas que genera el programa (**{', '.join(cols)}**); se descartaron "
                    f"y se usaron las calculadas.", archivo=nombre_arch)
    duplicados = sorted(df_resumen.loc[df_resumen[COL_MES_PROCESO].duplicated(), COL_MES_PROCESO].unique())
    for mm in duplicados:
        arch = ", ".join(df_resumen.loc[df_resumen[COL_MES_PROCESO] == mm, "Archivo"])
        av.advertir("Consolidación", f"Hay más de un archivo para **{mm}**: {arch}. Revisa si alguno es una copia.")

    emp_dup = df_cons.attrs.get("empleados_duplicados", [])
    if emp_dup:
        av.advertir("Cruce con listado de empleados",
                    f"{len(emp_dup)} trabajador(es) aparecen repetidos en el listado de empleados (mismo Rut y fecha "
                    f"de inicio); se usó la primera fila: **{', '.join(emp_dup[:10])}**{' …' if len(emp_dup) > 10 else ''}",
                    f"{len(emp_dup)} combinación(es) Rut + Fecha inicio repetidas (se usó la primera): {', '.join(emp_dup)}",
                    archivo_empleados.name)
    emp_sin = df_cons.attrs.get("empleados_sin_match", [])
    emp_sin_h = [k for k in emp_sin if k in set(empleados.attrs.get("excluidos_honorarios", []))]
    if emp_sin_h:
        av.advertir("Cruce con listado de empleados",
                    f"{len(emp_sin_h)} trabajador(es) del LRE solo tienen contrato de honorarios (H) en el listado de "
                    f"empleados, que se excluye; quedan sin empresa, contrato ni jornada: **{', '.join(emp_sin_h[:10])}**"
                    f"{' …' if len(emp_sin_h) > 10 else ''}",
                    f"{len(emp_sin_h)} Rut + Fecha inicio con contrato de honorarios excluido: {', '.join(emp_sin_h)}",
                    archivo_empleados.name)
    if emp_sin:
        av.advertir("Cruce con listado de empleados",
                    f"{len(emp_sin)} trabajador(es) no están en el listado de empleados con esa fecha de inicio de "
                    f"contrato; quedan sin empresa, contrato ni jornada: **{', '.join(emp_sin[:10])}**"
                    f"{' …' if len(emp_sin) > 10 else ''}",
                    f"{len(emp_sin)} combinación(es) Rut + Fecha inicio no encontradas: {', '.join(emp_sin)}",
                    archivo_empleados.name)
        log.registros(df_cons, df_cons[COL_EMPRESA] == "",
                      f"Rut + Fecha inicio contrato no existe en el listado de empleados ({COL_EMPRESA} y {COL_NUM_CONTRATO} vacías)")
    sin_factor = (df_cons[COL_FACTOR_CES].isna() if COL_FACTOR_CES in df_cons.columns
                  else pd.Series(False, index=df_cons.index))
    if sin_factor.any():
        av.advertir("Cruce con listado de empleados",
                    f"{int(sin_factor.sum())} registro(s) sin tipo de contrato (I, F u O) en el listado de empleados: "
                    f"no se puede separar el AFC del empleador (4151).",
                    f"{int(sin_factor.sum())} registro(s) sin tipo de contrato válido en {COL_TIPO_CONTRATO} — "
                    f"{COL_FACTOR_CES} y {COL_BASE_CES_CALC} vacías.")
        log.registros(df_cons, sin_factor,
                      f"{COL_TIPO_CONTRATO} vacío o distinto de I/F/O ({COL_FACTOR_CES} y {COL_BASE_CES_CALC} vacías)",
                      COL_TIPO_CONTRATO, "Tipo contrato: ")
    id_sin = df_cons.attrs.get("id_empresa_sin_match", [])
    if id_sin:
        av.advertir("Cruce con listado de empresas",
                    f"Empresas que no están en el listado de empresas (columna Nombre): **{', '.join(id_sin)}**; "
                    f"quedan sin código de empresa.", archivo=archivo_empresas.name)
        log.registros(df_cons, df_cons[COL_EMPRESA].isin(id_sin),
                      f"Empresa no existe en Nombre del listado de empresas ({COL_ID_EMPRESA} vacía)", COL_EMPRESA, "Empresa: ")
    emp_sin_mutual = df_cons.attrs.get("empresas_sin_match", [])
    if emp_sin_mutual:
        av.advertir("Cruce con listado de empresas",
                    f"Empresas sin cotización de mutual en el listado de empresas: **{', '.join(emp_sin_mutual)}**.",
                    archivo=archivo_empresas.name)
        log.registros(df_cons, df_cons[COL_EMPRESA].isin(emp_sin_mutual),
                      f"Empresa no existe en el listado de empresas ({COL_PORC_MUTUAL} vacía)", COL_EMPRESA, "Empresa: ")
    if not (emp_dup or emp_sin or sin_factor.any() or id_sin or emp_sin_mutual):
        av.ok(TEMAS[1], f"Los {n_trab} trabajador(es) se encontraron en el listado de empleados y su empresa en el "
                        f"listado de empresas.")

    meses_sin_param = [mm for mm in meses if mm not in set(parametros["mes_Proc"])]
    if meses_sin_param:
        av.advertir("Parámetros mensuales",
                    f"Meses sin fila en Parámetros mensuales: **{', '.join(meses_sin_param)}**; quedan sin topes ni "
                    f"porcentajes.", archivo=archivo_parametros.name)
        log.registros(df_cons, df_cons[COL_MES_PROCESO].isin(meses_sin_param),
                      "Mes de proceso no existe en Parámetros mensuales (columnas de parámetros vacías)", COL_MES_PROCESO, "Mes: ")
    else:
        av.ok(TEMAS[3], f"Los {len(meses)} mes(es) tienen topes y porcentajes en Parámetros mensuales.")

    hist_sin_match = df_cons.attrs.get("afp_hist_sin_match", [])
    if hist_sin_match:
        av.advertir("Cruce con cotizaciones históricas AFP/SIS",
                    f"Mes + AFP sin tasa en cotizaciones históricas: **{', '.join(hist_sin_match)}**.",
                    f"Mes + AFP sin tasa en cotizaciones históricas: {', '.join(hist_sin_match)} — {COL_PORC_AFP} y "
                    f"{COL_SIS} vacías.", archivo_cot_hist.name)
        log.registros(df_cons, df_cons[COL_PORC_AFP].isna() & (df_cons[COL_NOMBRE_AFP] != ""),
                      f"Mes + AFP no existe en cotizaciones históricas ({COL_PORC_AFP} y {COL_SIS} vacías)",
                      COL_NOMBRE_AFP, "AFP: ")
    hubo_inst = False
    for col_lre, hoja, _, _, col_nueva in [(COL_AFP_DT, "AFP", None, None, COL_NOMBRE_AFP)] + BUSQUEDAS_INSTITUCIONES:
        sin_match = codigos_sin_match(df_cons, col_lre, col_nueva)
        if sin_match:
            hubo_inst = True
            av.advertir("Cruce con Instituciones.xlsx",
                        f"Códigos de {hoja.lower()} del LRE que el programa no conoce: **{', '.join(sin_match)}**. "
                        f"Avisa al administrador del programa.",
                        f"Códigos {col_lre} que no existen en Instituciones.xlsx (hoja {hoja}): {', '.join(sin_match)} — "
                        f"{col_nueva} vacía.", "Instituciones.xlsx")
            log.registros(df_cons, df_cons[col_nueva] == "",
                          f"Código {col_lre} no existe en Instituciones.xlsx hoja {hoja} ({col_nueva} vacía)",
                          _buscar_col_codigo(df_cons, col_lre), "Código: ")
    if not (hist_sin_match or hubo_inst):
        av.ok(TEMAS[2], "Todas las AFP, salud, cajas y mutuales del LRE se reconocieron, con sus tasas del mes.")

    # Licencias y sueldos
    for clave, v in manuales.items():
        col_dato, rut = clave.split("|", 1)
        log.advertencia(DATOS_MANUALES[col_dato]["etiqueta"],
                        f"{col_dato} ingresado manualmente para Rut {rut}: {v:,}".replace(",", "."))
    for rut, v in ult_manuales.items():
        log.advertencia("Último imponible sin licencia",
                        f"{COL_ULT_IMP_SIN_LIC} ingresado manualmente para Rut {rut}: {v:,} (con tope del mes)".replace(",", "."))
    if not pend_ult.empty and modo_ult == "contrato":
        log.info("Último imponible sin licencia",
                 f"El usuario eligió usar el sueldo de contrato (con tope) para los {len(pend_ult)} trabajador(es) "
                 f"con licencia sin un mes anterior sin licencia.")
    for col_dato, posiciones in filas_manuales.items():
        mascara_man = pd.Series(False, index=df_cons.index)
        mascara_man.iloc[posiciones] = True
        log.registros(df_cons, mascara_man, f"{col_dato} ingresado manualmente", col_dato, "Valor: ")
    faltan_datos = sum(int((df_cons[c] == i["texto"]).sum()) for c, i in DATOS_MANUALES.items())
    for col_dato, info in DATOS_MANUALES.items():
        sin = df_cons[col_dato] == info["texto"]
        if sin.any():
            log.advertencia(info["etiqueta"], f"{int(sin.sum())} registro(s) con {col_dato} = '{info['texto']}' "
                                              f"(filas marcadas en amarillo en el Excel).")
            log.registros(df_cons, sin, f"{col_dato} = '{info['texto']}'",
                          _buscar_col_codigo(df_cons, COL_DIAS_LIC_DT), "Días licencia: ")
    df_inf_lic = informe_licencias_sin_imponible(df_cons, sin_mes_ant, filas_manuales, filas_ult_manual)
    if not df_inf_lic.empty:
        n_pend_inf = int((df_inf_lic[COL_ULT_IMP_SIN_LIC] == TXT_IMP_NO_ENCONTRADO).sum())
        n_man_inf = int((df_inf_lic["Origen ultImpSinLic_entrada"] == ORIGEN_ULT_IMP_MANUAL).sum())
        n_sc_inf = len(df_inf_lic) - n_man_inf - n_pend_inf
        partes = ([f"{n_man_inf} con último imponible ingresado a mano"] if n_man_inf else []) + \
                 ([f"{n_sc_inf} con sueldo de contrato"] if n_sc_inf else []) + \
                 ([f"{n_pend_inf} aún sin sueldo"] if n_pend_inf else [])
        msg_inf = (f"{len(df_inf_lic)} registro(s) con licencia sin un mes anterior sin licencia: "
                   f"{', '.join(partes)} (todos con tope del mes).")
        av.items[TEMAS[4]].append(("aviso", msg_inf + " Revísalos en el informe de licencias."))
        log.info("Informe licencias sin último imponible", msg_inf)
    n_no_val = df_cons.attrs.get("cuadratura_no_validados", 0)
    if n_no_val:
        av.nota(TEMAS[4], f"{n_no_val} registro(s) con licencia de mes completo (0 días trabajados): no entran en la "
                          f"cuadratura del líquido.")
    if df_inf_lic.empty and not n_no_val:
        av.ok(TEMAS[4], "Todos los registros con licencia tienen un mes anterior sin licencia.")

    # Cuadraturas
    formulas = {
        COL_DIF_LIQ_TOT: "Totales DT (5210+5220+5230+5240−5301)",
        COL_DIF_LIQ_DET: "Detalle por Tipo (Haber afecto + Haber exento − Descuento − Descuento Legal)",
    }
    for col_dif, formula in formulas.items():
        dif = pd.to_numeric(df_cons[col_dif], errors="coerce")
        malos = dif.abs() > TOLERANCIA_LIQ
        if malos.any():
            av.advertir("Cuadratura Total líquido (5501)",
                        f"{int(malos.sum())} registro(s) no cuadran con el Total líquido (5501) según la fórmula "
                        f"**{formula}** (celdas en rojo en el Excel).",
                        f"{int(malos.sum())} registro(s) no cuadran: {formula} ≠ Total líquido (5501). "
                        f"Diferencia en {col_dif}.")
            log.registros(df_cons, malos, f"{formula} ≠ Total líquido (5501)", col_dif, "Diferencia: ")
    dif_t = pd.to_numeric(df_cons[COL_DIF_LIQ_TOT], errors="coerce")
    dif_d = pd.to_numeric(df_cons[COL_DIF_LIQ_DET], errors="coerce")
    validados = int(dif_t.notna().sum())
    cuadran_n = int((dif_t.notna() & (dif_t.abs() <= TOLERANCIA_LIQ) & (dif_d.abs() <= TOLERANCIA_LIQ)).sum())
    if validados and cuadran_n == validados:
        msg = f"Total líquido (5501): {validados} registro(s) validados, todos cuadran con ambas fórmulas."
        av.ok(TEMAS[5], msg)
        log.info("Cuadratura Total líquido (5501)", msg)
    sin_tipo = df_cons.attrs.get("cols_sin_tipo", {})
    if sin_tipo:
        av.advertir("Cuadratura Total líquido (5501)",
                    "Columnas con montos que el programa no sabe si son haber o descuento (no entran en la cuadratura "
                    "por detalle): **" + ", ".join(f"{c} ({n} reg.)" for c, n in sin_tipo.items()) + "**. "
                    "Avisa al administrador.", archivo="equiv_conceptos.xlsx")
    validados_ces, ok_ces = 0, 0
    if COL_CES_APORTE_CI in df_cons.columns:
        dif_ces = diferencia_ces(df_cons)
        validados_ces = int(dif_ces.notna().sum())
        malos_ces = dif_ces.notna() & (dif_ces.abs() > TOLERANCIA_CES)
        ok_ces = validados_ces - int(malos_ces.sum())
        if malos_ces.any():
            av.advertir("Desglose AFC aporte empleador (4151)",
                        f"{int(malos_ces.sum())} registro(s): el AFC del empleador (4151) no es igual a la suma de "
                        f"sus partes (celdas en rojo en el Excel).",
                        f"{int(malos_ces.sum())} registro(s) no cuadran: {COL_CES_APORTE_CI} + {COL_CES_APORTE_SOL} ≠ 4151.")
            df_cons["_dif_ces"] = dif_ces
            log.registros(df_cons, malos_ces, f"{COL_CES_APORTE_CI} + {COL_CES_APORTE_SOL} ≠ 4151", "_dif_ces", "Diferencia: ")
            df_cons.drop(columns="_dif_ces", inplace=True)
        elif validados_ces:
            msg = f"AFC aporte empleador (4151): {validados_ces} registro(s) validados, todos cuadran."
            av.ok(TEMAS[5], msg)
            log.info("Desglose AFC aporte empleador (4151)", msg)

    # Ajuste compensaSobre (log)
    n_comp = len(casos_comp)
    total_comp = int(casos_comp["compensaSobre propuesto"].sum()) if n_comp else 0
    if n_comp and not ajuste_aplicado:
        log.advertencia("Ajuste compensaSobre",
                        f"{n_comp} registro(s) con Total líquido (5501) = 0 y {COL_DIF_LIQ_TOT} negativo: ajuste "
                        f"compensaSobre propuesto (total ${_miles(total_comp)}), NO aplicado.")
    elif n_comp:
        log.info("Ajuste compensaSobre", f"Ajuste aplicado a {n_comp} registro(s): compensaSobre total ${_miles(total_comp)}.")
        mascara_comp = pd.Series(False, index=df_cons.index)
        mascara_comp.iloc[casos_comp["_pos"].tolist()] = True
        log.registros(df_cons, mascara_comp, "Ajuste compensaSobre aplicado (5501 = 0, cuadratura negativa)",
                      COL_COMPENSA, "compensaSobre: ")

    # Etapa 2 (se calcula siempre; se muestra en el paso 4 y se descarga en el paso 5)
    res_e2 = calcular_etapa2(df_cons, con_codigo, log)

    # Acciones pendientes: (clave, resuelta)
    acciones = [("conceptos", con_codigo.empty)]
    if not pend_ult.empty:
        acciones.append(("ultimp", modo_ult in ("manual", "contrato")))
    if not pendientes.empty:
        acciones.append(("manuales", faltan_datos == 0))
    if n_comp:
        acciones.append(("compensa", ajuste_aplicado))
    n_pend_acc = sum(1 for _, ok in acciones if not ok)

    # ── Encabezado común
    empresas_txt = ", ".join(sorted({str(e) for e in df_cons[COL_EMPRESA] if str(e).strip()})) or "Empresa sin cruce"
    sub = f"{empresas_txt} · {len(archivos)} CSV de la DT · {mes_desde} a {mes_hasta}"
    if paso == 1:
        pass
    else:
        with espacio_titulo.container():
            ui.encabezado(titulos[paso], sub)

    # ── PASO 1: Archivos listos
    if paso == 1:
        st.success(f"✅ Los seis archivos están cargados: {len(df_cons)} registros de {len(meses_subidos)} mes(es) "
                   f"({meses_subidos[0]} a {meses_subidos[-1]}).")
        with st.expander("🏦 Instituciones que reconoce el programa: "
                         + " · ".join(f"{h} {len(d)}" for h, d in instituciones.items())):
            for hoja, df_inst in instituciones.items():
                st.markdown(f"**{hoja}**")
                st.dataframe(df_inst, use_container_width=True, hide_index=True)
        _navegacion(1, 2, "Revisar datos →", clave="p1")
        return

    # ── PASO 2: Revisión
    if paso == 2:
        con_emp = int(df_cons.loc[df_cons[COL_EMPRESA] != "", col_rut].map(normalizar_rut).nunique())
        ui.tarjetas_resumen([
            ("Registros", _miles(len(df_cons)), f"{len(meses)} mes(es) · {n_trab} trabajador(es)", ""),
            ("Cruce con Rex+", f"{con_emp} / {n_trab}",
             "Todos encontrados" if con_emp == n_trab else f"{n_trab - con_emp} sin cruce",
             "ok" if con_emp == n_trab else "warn"),
            ("Cuadratura líquido", f"{cuadran_n} / {validados}",
             "Cuadra" if cuadran_n == validados else f"{validados - cuadran_n} por revisar",
             "ok" if cuadran_n == validados else "warn"),
            ("AFC empleador (4151)", f"{ok_ces} / {validados_ces}",
             "Cuadra" if ok_ces == validados_ces else f"{validados_ces - ok_ces} por revisar",
             "ok" if ok_ces == validados_ces else "warn"),
            ("Por resolver", str(n_pend_acc), "acciones pendientes" if n_pend_acc else "nada pendiente",
             "warn-card" if n_pend_acc else "ok"),
        ])

        with st.container(border=True):
            c1, c2 = st.columns([4, 1])
            with c1:
                ui.titulo_seccion("Acciones pendientes",
                                  "Resuélvelas antes de generar el archivo de carga. Cada una pasa a verde al completarla.")
            c2.markdown(f'<div style="text-align:right;padding-top:8px">'
                        f'{ui.pill(f"{n_pend_acc} de {len(acciones)} pendientes" if n_pend_acc else "Todo resuelto", "warn" if n_pend_acc else "ok")}'
                        f'</div>', unsafe_allow_html=True)
            for clave_acc, resuelta in acciones:
                st.divider()
                if clave_acc == "conceptos":
                    if resuelta:
                        ui.item("Lista de conceptos de Rex+ correcta",
                                f"Ninguno de los {len(CONCEPTOS_SIN_LRE)} aportes del empleador tiene Código LRE.", "ok")
                    else:
                        a, b = st.columns([3, 1])
                        with a:
                            ui.item(f"{len(con_codigo)} aporte(s) del empleador tienen Código LRE en la Lista de conceptos",
                                    f"**{', '.join(con_codigo[COL_LC_CONCEPTO])}** no debería tener código. Pide que se lo "
                                    f"quiten en Rex+, vuelve a exportar la lista y súbela en el archivo 6.", "err", "lista")
                        b.download_button("Descargar lista", data=excel_conceptos_con_lre(con_codigo),
                                          file_name=f"conceptos_con_codigo_lre_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
                                          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                          key="dl_conceptos_lre", use_container_width=True)
                        with st.expander("Ver conceptos con código"):
                            st.dataframe(con_codigo, use_container_width=True, hide_index=True)
                elif clave_acc == "ultimp":
                    n_ult, n_man = len(pend_ult), len(ult_manuales)
                    ruts_txt = ", ".join(pend_ult[COL_PLANT_RUT].head(5)) + (" …" if n_ult > 5 else "")
                    a, b = st.columns([3, 1])
                    with a:
                        if modo_ult == "manual":
                            ui.item(f"Último imponible sin licencia ingresado para {n_man} de {n_ult} trabajador(es)",
                                    ("Los demás usan el sueldo de contrato. " if n_man < n_ult else "")
                                    + "Se aplica el tope imponible del mes. Puedes modificarlos.", "ok")
                        elif modo_ult == "contrato":
                            ui.item(f"Se usa el sueldo de contrato como último imponible ({n_ult} trabajador(es))",
                                    "Con tope imponible del mes. Si consigues los últimos imponibles reales, "
                                    "puedes ingresarlos.", "ok")
                        else:
                            ui.item(f"{n_ult} trabajador(es) con licencia sin un mes anterior sin licencia en los CSV",
                                    f"**{ruts_txt}**. Si tienes su último imponible sin licencia, ingrésalo (en pantalla "
                                    f"o con una plantilla Excel). Si no, usa el sueldo de contrato (lógica actual).",
                                    "warn", "persona")
                    with b:
                        if st.button("Modificar imponibles" if modo_ult == "manual" else "Ingresar imponibles",
                                     key="btn_ultimp", type="primary" if modo_ult is None else "secondary",
                                     use_container_width=True):
                            ventana_ult_imp(pend_ult)
                        if modo_ult != "contrato":
                            st.button("Usar sueldo de contrato", key="btn_ultimp_contrato", use_container_width=True,
                                      on_click=_usar_sueldo_contrato)
                    with st.expander(f"Ver trabajadores ({n_ult})"):
                        vista_ult = pend_ult.copy()
                        vista_ult["Último imponible ingresado"] = vista_ult[COL_PLANT_RUT].map(ult_manuales)
                        st.dataframe(vista_ult, use_container_width=True, hide_index=True)
                elif clave_acc == "manuales":
                    n_rut = pendientes["Rut trabajador"].nunique()
                    ruts_txt = ", ".join(sorted(pendientes["Rut trabajador"].unique())[:5])
                    a, b = st.columns([3, 1])
                    with a:
                        if resuelta:
                            ui.item(f"Sueldo de contrato ingresado para {n_rut} trabajador(es)",
                                    f"{ruts_txt}. Puedes modificarlo si te equivocaste.", "ok")
                        else:
                            ui.item(f"Falta el sueldo de contrato de {n_rut} trabajador(es)",
                                    f"**{ruts_txt}** estuvo con licencia en todos los meses subidos. Sin su sueldo no se "
                                    f"puede calcular el imponible de {faltan_datos} registro(s).", "warn", "persona")
                    if b.button("Modificar" if resuelta else "Ingresar sueldo", key="btn_manual",
                                type="secondary" if resuelta else "primary", use_container_width=True):
                        ventana_manual(pendientes)
                elif clave_acc == "compensa":
                    fila = casos_comp.iloc[0]
                    detalle_1 = (f"Rut {fila['Rut trabajador']}, {fila[COL_MES_PROCESO]}: haberes "
                                 f"${_miles(fila['Total haberes (5210+5220+5230+5240)'])}, descuentos "
                                 f"${_miles(fila['Total descuentos (5301)'])}." if n_comp == 1 else
                                 f"{n_comp} registros con Total líquido (5501) = 0 y más descuentos que haberes.")
                    a, b = st.columns([3, 1])
                    with a:
                        if resuelta:
                            ui.item(f"Ajuste compensaSobre aplicado ({n_comp} registro(s), ${_miles(total_comp)})",
                                    "La cuadratura se volvió a validar. En el archivo de carga va una fila compensaSobre "
                                    "por cada registro ajustado.", "ok")
                        else:
                            ui.item("Líquido en cero con más descuentos que haberes",
                                    f"{detalle_1} Se propone agregar el haber **compensaSobre** por "
                                    f"**${_miles(total_comp)}** para que cuadre.", "warn", "balanza")
                    if resuelta:
                        b.button("Deshacer ajuste", key="btn_compensa_deshacer", use_container_width=True,
                                 on_click=lambda: st.session_state.pop(CLAVE_COMPENSA, None))
                    else:
                        b.button("Aplicar ajuste", type="primary", key="btn_compensa", use_container_width=True,
                                 on_click=lambda f=firma_comp: st.session_state.__setitem__(CLAVE_COMPENSA, f))
                    with st.expander(f"Ver detalle ({n_comp} registro(s))"):
                        st.dataframe(casos_comp.drop(columns="_pos"), use_container_width=True, hide_index=True)

        st.write("")
        ui.titulo_seccion("Revisiones por tema", "El detalle técnico de cada revisión queda en el log de errores (paso 5).")
        for tema in TEMAS:
            items = av.items[tema]
            n_av = av.n_avisos(tema)
            if not items:
                continue
            etiqueta = f"⚠️ {tema} — {n_av} aviso(s)" if n_av else f"✅ {tema} — sin problemas"
            with st.expander(etiqueta, expanded=False):
                for tipo, texto in items:
                    icono = {"aviso": "⚠️", "ok": "✅", "nota": "ℹ️"}[tipo]
                    st.markdown(f"{icono} {texto}")
                if tema == TEMAS[4] and not df_inf_lic.empty:
                    st.download_button(
                        "⬇️ Descargar informe de licencias",
                        data=excel_informe_licencias(df_inf_lic),
                        file_name=nombre_archivo_maestro(mes_desde, mes_hasta, meses_subidos).replace(
                            "maestro_lre_dt_", "licencias_sin_ult_imponible_"),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_informe_lic_tema")
        _navegacion(2, 3, "Continuar al maestro →", clave="p2")
        return

    # ── PASO 3: Maestro
    if paso == 3:
        ui.banner(f"Maestro armado: {_miles(len(df_cons))} registros",
                  f"Meses {', '.join(meses)}"
                  + (f" · los otros {len(meses_subidos) - len(meses)} mes(es) subidos se usaron solo como historia"
                     if len(meses) < len(meses_subidos) else "")
                  + (f" · {n_pend_acc} acción(es) pendiente(s) en la revisión" if n_pend_acc else ""),
                  "warn" if n_pend_acc else "ok")
        ui.titulo_seccion("Archivos de la DT incluidos")
        st.dataframe(df_resumen, use_container_width=True, hide_index=True)
        with st.expander("👁️ Vista previa del maestro (primeras 100 filas; en verde, las columnas del programa)"):
            previa = df_cons.head(100).copy()
            for col_dato in list(DATOS_MANUALES) + [COL_IMP_MES_ANT_LIC, COL_IMPONIBLE_LIC,
                                                     COL_IMPO_VALIDADO, COL_BASECES_VALIDADO]:
                previa[col_dato] = previa[col_dato].map(lambda v: "" if v is None else str(v))
            vista = previa.style.set_properties(
                subset=[c for c in COLUMNAS_NUEVAS if c in df_cons.columns],
                **{"background-color": f"#{VERDE_CLARO}"})
            st.dataframe(vista, use_container_width=True, hide_index=True)
        st.caption("El maestro se descarga en el paso 5, junto con los demás archivos.")
        _navegacion(3, 4, "Continuar al archivo de carga →", clave="p3")
        return

    # ── PASO 4: Archivo de carga
    if paso == 4:
        mostrar_etapa2(res_e2, mes_desde, mes_hasta)
        st.caption("El archivo de carga se descarga en el paso 5.")
        _navegacion(4, 5 if res_e2["estado"] != "error" else None, "Continuar a descargas →", clave="p4")
        return

    # ── PASO 5: Descargas
    if res_e2["estado"] == "error":
        ui.banner("No se pudo generar el archivo de carga", res_e2["mensaje"], "err")
    else:
        df_carga = res_e2["df_carga"]
        extras = []
        if n_comp and ajuste_aplicado:
            extras.append(f"{n_comp} ajuste(s) compensaSobre")
        if manuales:
            extras.append(f"{len(manuales)} sueldo(s) ingresado(s) a mano")
        if ult_manuales:
            extras.append(f"{len(ult_manuales)} último(s) imponible(s) ingresado(s) a mano")
        detalle = (f"{_miles(len(df_carga))} filas · {df_carga['Id empleado'].nunique()} trabajador(es) · "
                   f"{len(meses)} mes(es)" + ("".join(f" · {x}" for x in extras)))
        if res_e2["estado"] == "ok":
            ui.banner("Archivo de carga generado sin observaciones", detalle, "ok")
        else:
            ui.banner(f"Archivo de carga generado con {len(res_e2['problemas'])} observación(es)",
                      detalle + " · revisa el paso 4 antes de importar", "warn")

    nombre_maestro = nombre_archivo_maestro(mes_desde, mes_hasta, meses_subidos)
    nombre_inf = nombre_maestro.replace("maestro_lre_dt_", "licencias_sin_ult_imponible_")
    nombre_log = f"log_errores_lre_dt_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    datos_maestro = generar_excel(df_cons, filas_manuales)
    datos_log = log.excel()
    descargas = []   # (etiqueta, clase, nombre, descripción, archivo, datos, principal)
    if res_e2["estado"] != "error":
        nombre_carga = nombre_archivo_carga(mes_desde, mes_hasta)
        descargas.append(("Para importar en Rex+", "main", "Archivo de carga de liquidaciones",
                          "Una fila por concepto, trabajador y mes, en el formato de liquidaciones en detalle.",
                          nombre_carga, excel_carga(res_e2["df_carga"], res_e2["marcadas"]), True))
    descargas.append(("Respaldo", "info", "Maestro",
                      "Todos los meses juntos, con las columnas que agregó el programa en verde.",
                      nombre_maestro, datos_maestro, False))
    if not df_inf_lic.empty:
        descargas.append((f"Para revisar · {len(df_inf_lic)} registro(s)", "warn",
                          "Informe de licencias sin último imponible",
                          "Registros con licencia sin mes anterior sin licencia y de dónde salió su último imponible.",
                          nombre_inf, excel_informe_licencias(df_inf_lic), False))
    n_err = sum(1 for r in log.resumen if r["Tipo"] == "ERROR")
    n_adv = sum(1 for r in log.resumen if r["Tipo"] == "ADVERTENCIA")
    descargas.append((f"Respaldo · {n_err} error(es), {n_adv} advertencia(s)", "info", "Log de errores",
                      "Todo lo que el programa revisó, con el detalle técnico por trabajador y mes.",
                      nombre_log, datos_log, False))

    import zipfile
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        for *_, archivo_n, datos, _p in descargas:
            z.writestr(archivo_n, datos)
    c1, c2 = st.columns([3, 1])
    with c1:
        ui.titulo_seccion("Tus archivos")
    c2.download_button("⬇️ Descargar todo (.zip)", data=zbuf.getvalue(),
                       file_name=f"migracion_lre_dt_{mes_desde}_a_{mes_hasta}_{datetime.now():%Y%m%d_%H%M%S}.zip",
                       mime="application/zip", type="primary", key="dl_zip", use_container_width=True)
    cols = st.columns(2)
    for i, (etq, clase, nombre, desc, archivo_n, datos, principal) in enumerate(descargas):
        with cols[i % 2]:
            with st.container(border=True):
                ui.tarjeta_descarga(etq, clase, nombre, desc, archivo_n)
                st.download_button("⬇️ Descargar", data=datos, file_name=archivo_n,
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   type="primary" if principal else "secondary", key=f"dl_final_{i}")
    if res_e2["estado"] != "error":
        with st.expander(f"📊 Resumen por concepto ({len(res_e2['resumen'])} conceptos)"):
            st.dataframe(res_e2["resumen"], use_container_width=True, hide_index=True)
    st.warning("⚠️ Descarga los archivos antes de salir: los sueldos e imponibles ingresados a mano y el ajuste "
               "compensaSobre se pierden al cerrar o recargar la página.")
    c1, _, c3 = st.columns([1.4, 1, 1.4])
    c1.button("← Volver a Archivo de carga", key="nav_back_p5", on_click=_ir_a, args=(4,), use_container_width=True)
    c3.button("Empezar otra migración", key="nav_otra", on_click=_empezar_otra, use_container_width=True)


if __name__ == "__main__":
    main()

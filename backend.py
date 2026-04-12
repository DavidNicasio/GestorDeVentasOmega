"""
backend.py — Motor de datos Farmacia ERP
Lectura universal: .xlsx / .xls / .xlsm
Incluye módulo de Rotación automática.
"""

import pandas as pd
import os
from datetime import datetime
from pathlib import Path
import warnings
warnings.filterwarnings("ignore")

# ──────────────────────────────────────────────────────────────
# CONSTANTES
# ──────────────────────────────────────────────────────────────
SUCURSALES = [
    'ABASTOS', 'ATZOMPA', 'CENTRO', 'ETLA', 'MATRIZ',
    'MOLL', 'REFORMA', 'ROSARIO', 'SANTA ROSA', 'TLACOLULA',
    'TORRE MEDICA', 'VIGUERA', 'XOXO',
]

# Mapeo de nombres cortos de hojas → nombre completo de sucursal
# (cubre las variantes reales encontradas en los archivos del cliente)
MAPA_HOJA_SUCURSAL = {
    'AB': 'ABASTOS', 'ATZ': 'ATZOMPA', 'CTRO': 'CENTRO',
    'ETL': 'ETLA', 'ET': 'ETLA',
    'MAT': 'MATRIZ',
    'MOLL': 'MOLL', 'MO': 'MOLL',
    'REF': 'REFORMA',
    'RS': 'ROSARIO',
    'SRO': 'SANTA ROSA', 'SR': 'SANTA ROSA',
    'TLAC': 'TLACOLULA', 'TEL': 'TLACOLULA',
    'TORRE': 'TORRE MEDICA', 'TOR': 'TORRE MEDICA',
    'VIG': 'VIGUERA',
    'XOX': 'XOXO', 'XOXO': 'XOXO',
    # nombres completos por si acaso
    'ABASTOS': 'ABASTOS', 'ATZOMPA': 'ATZOMPA', 'CENTRO': 'CENTRO',
    'ETLA': 'ETLA', 'MATRIZ': 'MATRIZ', 'REFORMA': 'REFORMA',
    'ROSARIO': 'ROSARIO', 'SANTA ROSA': 'SANTA ROSA', 'TLACOLULA': 'TLACOLULA',
    'TORRE MEDICA': 'TORRE MEDICA', 'VIGUERA': 'VIGUERA',
}

MESES = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN',
         'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']

MAPA_COLUMNAS = {
    'Código': 'Clave', 'Codigo': 'Clave', 'CLAVE': 'Clave', 'SKU': 'Clave',
    'ARTICULO': 'Artículo', 'ARTÍCULO': 'Artículo',
    'Articulo': 'Artículo', 'Articulos': 'Artículo', 'ARTICULOS': 'Artículo',
    'EXIST': 'Exist', 'EXISTENCIA': 'Exist', 'EXISTENCIAS': 'Exist',
}

BASURA_CLAVE = {'nan', 'none', '', '0', '000xxx', 'unnamed: 0', 'null'}
COLS_TEXTO   = {'Clave', 'Artículo', 'Descripción', 'U. med.', 'SUCURSAL'}
STOCK_BAJO   = 2
STOCK_SOBRA  = 5


# ──────────────────────────────────────────────────────────────
# LECTURA UNIVERSAL DE EXCEL
# Prueba motores: openpyxl → xlrd → sin especificar
# Compatible con .xlsx, .xls, .xlsm
# ──────────────────────────────────────────────────────────────

def _abrir_excel(ruta: str) -> pd.ExcelFile:
    """Abre un ExcelFile probando motores hasta encontrar uno que funcione."""
    ultimo_error = None
    for engine in ('openpyxl', 'xlrd', None):
        try:
            kwargs = {'engine': engine} if engine else {}
            return pd.ExcelFile(ruta, **kwargs)
        except Exception as e:
            ultimo_error = e
    nombre = Path(ruta).name
    raise RuntimeError(
        f"No se pudo abrir '{nombre}'.\n"
        f"Verifica que no esté abierto en Excel y sea un archivo válido.\n"
        f"Error: {ultimo_error}"
    )


def _nombres_hojas(ruta: str) -> list:
    xls = _abrir_excel(ruta)
    nombres = list(xls.sheet_names)
    xls.close()
    return nombres


def _leer_hoja_raw(ruta: str, hoja, nrows=None) -> pd.DataFrame:
    """Lee una hoja sin procesar el header, probando motores."""
    ultimo_error = None
    for engine in ('openpyxl', 'xlrd', None):
        try:
            kwargs = {'engine': engine} if engine else {}
            return pd.read_excel(ruta, sheet_name=hoja,
                                 header=None, nrows=nrows, **kwargs)
        except Exception as e:
            ultimo_error = e
    raise RuntimeError(f"No se pudo leer la hoja '{hoja}': {ultimo_error}")


def _leer_hoja(ruta: str, hoja, header=0) -> pd.DataFrame:
    """Lee una hoja con el header en la fila indicada."""
    ultimo_error = None
    for engine in ('openpyxl', 'xlrd', None):
        try:
            kwargs = {'engine': engine} if engine else {}
            return pd.read_excel(ruta, sheet_name=hoja, header=header, **kwargs)
        except Exception as e:
            ultimo_error = e
    raise RuntimeError(f"No se pudo leer '{hoja}': {ultimo_error}")


def _detectar_fila_header(df_raw: pd.DataFrame) -> int:
    """Detecta la fila que contiene los encabezados (busca 'clave', 'codigo', 'articulo', etc.)"""
    claves = {'clave', 'articulo', 'artículo', 'codigo', 'sku', 'código', 'clave'}
    for i, row in df_raw.head(20).iterrows():
        texto = " ".join(str(v).lower() for v in row if pd.notna(v))
        if any(k in texto for k in claves):
            return i
    return 0


def _limpiar_df(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza nombres de columnas, asegura 'Clave', elimina filas basura."""
    df = df.copy()
    df.columns = [str(c).strip().replace('\n', '').replace('\r', '')
                  for c in df.columns]
    df.rename(columns=MAPA_COLUMNAS, inplace=True)

    if 'Clave' not in df.columns and len(df.columns) > 0:
        df.rename(columns={df.columns[0]: 'Clave'}, inplace=True)

    if 'Clave' in df.columns:
        df['Clave'] = (df['Clave'].astype(str)
                       .str.strip()
                       .str.replace(r'\.0$', '', regex=True))
        df = df[~df['Clave'].str.lower().isin(BASURA_CLAVE)]
        df = df.dropna(subset=['Clave'])
        df = df[df['Clave'].str.strip() != '']
        df = df.drop_duplicates(subset=['Clave'], keep='first')

    return df.reset_index(drop=True)


def _cargar_hoja_limpia(ruta: str, hoja) -> pd.DataFrame | None:
    """Carga una hoja detectando header automáticamente + limpieza."""
    try:
        df_raw = _leer_hoja_raw(ruta, hoja, nrows=20)
        fila_h = _detectar_fila_header(df_raw)
        df     = _leer_hoja(ruta, hoja, header=fila_h)
        return _limpiar_df(df)
    except Exception:
        return None


# ──────────────────────────────────────────────────────────────
# CARGA DEL ARCHIVO MAESTRO
# ──────────────────────────────────────────────────────────────

def _preparar_numeros(df: pd.DataFrame) -> pd.DataFrame:
    """Convierte columnas de datos a numérico donde corresponde."""
    df = df.copy()
    for col in df.columns:
        if col in COLS_TEXTO or 'unnamed' in str(col).lower():
            df[col] = df[col].astype(str).replace('nan', '').fillna('')
            continue
        if df[col].dtype == object:
            df[col] = (df[col].astype(str)
                       .str.replace(',', '', regex=False)
                       .str.replace(' ', '', regex=False))
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    return df


def cargar_excel_inteligente(ruta: str):
    """
    Carga el archivo maestro de inventario.
    Retorna (DataFrame, mensaje) o (None, mensaje_error).
    """
    try:
        hojas       = _nombres_hojas(ruta)
        hojas_lower = [str(h).lower() for h in hojas]

        necesita_fusion = any(
            any(k in h for k in ['vtas', 'actual', 'venta'])
            for h in hojas_lower
        )

        # ── MODO SIMPLE ──────────────────────────────────────────
        if not necesita_fusion:
            hoja_obj = next(
                (h for h in hojas if 'report' not in str(h).lower()),
                hojas[0]
            )
            df = _cargar_hoja_limpia(ruta, hoja_obj)
            if df is None or df.empty:
                return None, "No se pudo leer la hoja principal del archivo."
            df = _preparar_numeros(df)
            return df, f"⚡ Cargado — {len(df):,} productos"

        # ── MODO MULTI-HOJA ──────────────────────────────────────
        p_ext  = ['moll', 'reforma', 'general', 'abastos']
        p_viej = ['jun', 'jul', 'ago', 'sep']
        p_nue  = ['ene', 'feb', 'mar']

        df_ext = df_viej = df_nue = None
        h_ext  = h_viej  = h_nue  = None

        for hoja in hojas:
            if 'report' in str(hoja).lower():
                continue
            try:
                df_prev = _leer_hoja_raw(ruta, hoja, nrows=20)
                texto   = " ".join(
                    str(v).lower() for row in df_prev.values
                    for v in row if pd.notna(v)
                )
                if df_ext is None and any(p in texto for p in p_ext):
                    df_ext = _cargar_hoja_limpia(ruta, hoja); h_ext = hoja
                elif df_viej is None and any(p in texto for p in p_viej):
                    df_viej = _cargar_hoja_limpia(ruta, hoja); h_viej = hoja
                elif df_nue is None and any(p in texto for p in p_nue):
                    df_nue = _cargar_hoja_limpia(ruta, hoja); h_nue = hoja
            except Exception:
                continue

        if df_ext is None:
            for hoja in hojas:
                if 'report' not in str(hoja).lower():
                    df_ext = _cargar_hoja_limpia(ruta, hoja); h_ext = hoja; break

        if df_ext is None or df_ext.empty:
            return None, "No se encontró la tabla de inventario en el archivo."

        df_master = df_ext.copy()

        def fusionar(base, nuevo, h_nuevo, h_base):
            if nuevo is None or nuevo.empty or h_nuevo == h_base:
                return base
            ignorar  = {'artículo', 'articulo', 'articulos', 'descripción', 'u. med.', 'sucursal'}
            cols_ok  = [c for c in nuevo.columns
                        if c.lower() not in ignorar and 'unnamed' not in c.lower()]
            nuevo    = nuevo[cols_ok]
            solapadas = [c for c in cols_ok if c != 'Clave' and c in base.columns]
            base     = base.drop(columns=solapadas, errors='ignore')
            return pd.merge(base, nuevo, on='Clave', how='left')

        df_master = fusionar(df_master, df_viej, h_viej, h_ext)
        df_master = fusionar(df_master, df_nue,  h_nue,  h_ext)
        df_master = _preparar_numeros(df_master)
        df_master = df_master[[c for c in df_master.columns
                               if not c.endswith('_x') and not c.endswith('_y')
                               and 'unnamed' not in c.lower()]]

        return df_master, f"🤖 Inventario fusionado — {len(df_master):,} productos"

    except Exception as e:
        import traceback
        return None, f"Error al leer:\n{str(e)}\n\n{traceback.format_exc()}"


# ──────────────────────────────────────────────────────────────
# ANÁLISIS DE ALERTAS (inventario maestro)
# ──────────────────────────────────────────────────────────────

def calcular_analisis_completo(df: pd.DataFrame):
    """Genera tabla visual con emojis y lista de alertas para el inventario maestro."""
    suc_validas   = [s for s in df.columns if s.upper() in [x.upper() for x in SUCURSALES]]
    meses_validos = [m for m in df.columns
                     if any(x.lower() in str(m).lower() for x in MESES + ['ventas'])]
    col_nombre    = next(
        (c for c in ['Artículo', 'Articulos', 'Descripción'] if c in df.columns), 'Clave'
    )

    alertas   = []
    registros = df.to_dict('records')

    for row in registros:
        nombre = str(row.get(col_nombre, 'Producto'))
        if nombre.lower() in ('nan', ''):
            continue

        necesitados, donadores, total_stock = [], [], 0

        for suc in suc_validas:
            try:    cant = int(float(row.get(suc, 0) or 0))
            except: cant = 0
            total_stock += cant

            if cant <= 0:
                row[suc] = f"❌ {cant}";  necesitados.append(suc)
            elif cant <= STOCK_BAJO:
                row[suc] = f"⚠️ {cant}";  necesitados.append(suc)
            elif cant >= STOCK_SOBRA:
                row[suc] = f"✅ {cant}";  donadores.append((suc, cant))
            else:
                row[suc] = f"➖ {cant}"

        ventas_totales = 0
        for m in meses_validos:
            try:    ventas_totales += float(row.get(m, 0) or 0)
            except: pass

        clave = str(row.get('Clave', ''))

        if necesitados and donadores:
            donadores.sort(key=lambda x: x[1], reverse=True)
            alertas.append({
                'tipo': 'TRASPASO', 'producto': nombre,
                'origen': donadores[0][0], 'destino': necesitados[0],
                'cantidad': 2, 'clave': clave
            })
        elif necesitados and not donadores and total_stock < 5:
            if ventas_totales > 0 or total_stock == 0:
                alertas.append({
                    'tipo': 'COMPRA', 'producto': nombre,
                    'origen': 'PROVEEDOR',
                    'destino': necesitados[0] if len(necesitados) == 1 else "VARIAS",
                    'cantidad': 'REVISAR', 'clave': clave
                })

    return pd.DataFrame(registros), alertas


# ──────────────────────────────────────────────────────────────
# SINCRONIZACIÓN (actualizar sucursal / ventas del mes)
# ──────────────────────────────────────────────────────────────

def _extraer_clave_cantidad(ruta: str):
    """Extrae {Clave → cantidad} del archivo de una sucursal."""
    try:
        df_raw = _leer_hoja_raw(ruta, 0, nrows=20)
        fila_h = _detectar_fila_header(df_raw)
        df     = _leer_hoja(ruta, 0, header=fila_h)
    except Exception as e:
        return None, f"No se pudo abrir: {e}"

    df.columns = [str(c).strip().replace('\n', '') for c in df.columns]
    df.rename(columns=MAPA_COLUMNAS, inplace=True)
    if 'Clave' not in df.columns:
        df.rename(columns={df.columns[0]: 'Clave'}, inplace=True)

    df['Clave'] = (df['Clave'].astype(str).str.strip()
                   .str.replace(r'\.0$', '', regex=True))

    col_cant = None
    candidatos = [c for c in df.columns
                  if 'art' not in c.lower() and 'clav' not in c.lower()
                  and 'unnamed' not in c.lower()]
    for c in candidatos:
        if any(k in c.lower() for k in ['exist', 'total', 'final', 'cant', 'sald', 'venta', 'monto']):
            col_cant = c; break
    if col_cant is None and candidatos:
        col_cant = candidatos[-1]
    if col_cant is None:
        return None, "No se encontró columna de cantidad."

    return dict(zip(df['Clave'], df[col_cant])), None


def actualizar_sucursal(df: pd.DataFrame, ruta: str, sucursal: str):
    mapa, err = _extraer_clave_cantidad(ruta)
    if err:
        return None, err
    df = df.copy()
    if sucursal not in df.columns:
        df[sucursal] = 0.0
    claves  = df['Clave'].astype(str).str.strip().str.replace('.0', '', regex=False)
    vals    = claves.map(mapa)
    mask    = vals.notna()
    cambios = mask & (pd.to_numeric(vals, errors='coerce') !=
                      pd.to_numeric(df[sucursal], errors='coerce'))
    df.loc[mask, sucursal] = pd.to_numeric(vals[mask], errors='coerce').fillna(0)
    return df, f"✅ {int(cambios.sum()):,} productos actualizados en {sucursal}"


def actualizar_ventas_mes(df: pd.DataFrame, ruta: str, col_nombre: str):
    mapa, err = _extraer_clave_cantidad(ruta)
    if err:
        return None, err
    df = df.copy()
    claves = df['Clave'].astype(str).str.strip().str.replace('.0', '', regex=False)
    df[col_nombre] = pd.to_numeric(claves.map(mapa), errors='coerce').fillna(0)
    return df, f"✅ Ventas insertadas en '{col_nombre}'"


# ──────────────────────────────────────────────────────────────
# ★ MÓDULO DE ROTACIÓN
# Replica el proceso manual del cliente:
#   1. Toma el archivo de existencias (EXIS_ABAST)
#   2. Lee ventas por sucursal de uno o dos archivos (VTAS_año1, VTAS_año2)
#   3. Detecta productos sin movimiento en los últimos N meses
#   4. Genera Excel con colores como el ROTACION manual
# ──────────────────────────────────────────────────────────────

def _leer_ventas_multihoja(ruta: str, meses_filtro: list = None) -> dict:
    """
    Lee un archivo de ventas con hojas por sucursal.
    Retorna: { 'SUCURSAL': { 'clave': { 'MES': cantidad } } }
    """
    try:
        hojas = _nombres_hojas(ruta)
    except Exception as e:
        return {}

    resultado = {}
    for hoja in hojas:
        suc = MAPA_HOJA_SUCURSAL.get(str(hoja).strip().upper(), '')
        if not suc:
            continue
        try:
            df_raw = _leer_hoja_raw(ruta, hoja, nrows=20)
            fila_h = _detectar_fila_header(df_raw)
            df     = _leer_hoja(ruta, hoja, header=fila_h)
            df.columns = [str(c).strip() for c in df.columns]
            df.rename(columns=MAPA_COLUMNAS, inplace=True)

            col_clave = next((c for c in df.columns
                              if c.upper() in ('CLAVE', 'CODIGO', 'CÓDIGO')), None)
            if col_clave is None:
                col_clave = df.columns[0]

            df[col_clave] = (df[col_clave].astype(str).str.strip()
                             .str.replace(r'\.0$', '', regex=True))

            meses_disp = [m for m in MESES if m in [c.upper() for c in df.columns]]
            if meses_filtro:
                meses_disp = [m for m in meses_disp if m in meses_filtro]

            # Mapeo col real → mes (case-insensitive)
            col_mes_map = {m: next((c for c in df.columns if c.upper() == m), None)
                           for m in meses_disp}

            ventas_suc = {}
            for _, row in df.iterrows():
                clave = row[col_clave]
                if not clave or str(clave).lower() in ('nan', 'none', '', 'clave', 'codigo'):
                    continue
                d = {}
                for mes, col in col_mes_map.items():
                    if col:
                        try:    d[mes] = int(float(row[col] or 0))
                        except: d[mes] = 0
                    else:
                        d[mes] = 0
                ventas_suc[str(clave)] = d
            resultado[suc] = ventas_suc
        except Exception:
            continue

    return resultado


def generar_rotacion(
        ruta_existencias: str,
        ruta_ventas_lista: list,          # lista de rutas de archivos de ventas
        meses_sin_movimiento: int = 3,    # cuántos meses recientes sin venta = sin movimiento
        ruta_salida: str = None
) -> tuple:
    """
    Genera el reporte de Rotación automáticamente.

    Parámetros:
        ruta_existencias    : archivo con Codigo, Artículo, Exist (ej. EXIS_ABAST)
        ruta_ventas_lista   : lista de archivos de ventas multi-hoja (año1, año2…)
        meses_sin_movimiento: cantidad de meses recientes a revisar para clasificar sin movimiento
        ruta_salida         : donde guardar el Excel (si None, genera nombre automático)

    Retorna: (True, ruta_salida, resumen_dict) o (False, None, mensaje_error)
    """
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    try:
        # ── 1. Cargar existencias ─────────────────────────────────
        df_raw = _leer_hoja_raw(ruta_existencias, 0, nrows=20)
        fila_h = _detectar_fila_header(df_raw)
        df_ex  = _leer_hoja(ruta_existencias, 0, header=fila_h)
        df_ex.columns = [str(c).strip() for c in df_ex.columns]
        df_ex.rename(columns=MAPA_COLUMNAS, inplace=True)

        col_cod = next((c for c in df_ex.columns
                        if c.upper() in ('CLAVE', 'CODIGO', 'CÓDIGO')), df_ex.columns[0])
        col_art = next((c for c in df_ex.columns if 'art' in c.lower()), None)
        col_exs = next((c for c in df_ex.columns
                        if any(k in c.lower() for k in ['exist', 'exi'])), None)

        df_ex[col_cod] = (df_ex[col_cod].astype(str).str.strip()
                          .str.replace(r'\.0$', '', regex=True))
        df_ex = df_ex[~df_ex[col_cod].str.lower().isin(BASURA_CLAVE)].copy()
        df_ex = df_ex.dropna(subset=[col_cod]).reset_index(drop=True)

        # ── 2. Cargar ventas de todos los archivos ────────────────
        # Consolidar en estructura: {sucursal: {clave: {MES_ETIQUETA: cantidad}}}
        # La etiqueta incluye el año para distinguir: "ENE'25", "ENE'26", etc.
        todos_ventas = {}   # { suc: { clave: { etiqueta: cant } } }
        meses_por_archivo = []   # lista de (etiqueta, suc) para saber las columnas

        for idx_arch, ruta_v in enumerate(ruta_ventas_lista):
            anio_label = str(2024 + idx_arch)[-2:]   # '25', '26', etc.
            ventas_arch = _leer_ventas_multihoja(ruta_v)

            for suc, datos_suc in ventas_arch.items():
                if suc not in todos_ventas:
                    todos_ventas[suc] = {}
                for clave, meses_d in datos_suc.items():
                    if clave not in todos_ventas[suc]:
                        todos_ventas[suc][clave] = {}
                    for mes, cant in meses_d.items():
                        etiqueta = f"{mes}'{anio_label}"
                        todos_ventas[suc][clave][etiqueta] = cant

        # Construir lista ordenada de etiquetas de meses (columnas del reporte)
        etiquetas_usadas = []
        etiquetas_por_archivo = []
        for idx_arch, ruta_v in enumerate(ruta_ventas_lista):
            anio_label = str(2024 + idx_arch)[-2:]
            ventas_arch = _leer_ventas_multihoja(ruta_v)
            meses_en_arch = set()
            for datos_suc in ventas_arch.values():
                for meses_d in datos_suc.values():
                    meses_en_arch.update(meses_d.keys())
            # Ordenar por orden de MESES
            meses_ord = [m for m in MESES if m in meses_en_arch]
            etiquetas_ord = [f"{m}'{anio_label}" for m in meses_ord]
            etiquetas_por_archivo.append((anio_label, etiquetas_ord))
            for e in etiquetas_ord:
                if e not in etiquetas_usadas:
                    etiquetas_usadas.append(e)

        # Detectar los N meses más recientes (para clasificar sin movimiento)
        etiquetas_recientes = etiquetas_usadas[-meses_sin_movimiento:] \
            if len(etiquetas_usadas) >= meses_sin_movimiento else etiquetas_usadas

        sucursales_presentes = [s for s in SUCURSALES if s in todos_ventas]

        # ── 3. Construir Excel ────────────────────────────────────
        def fill(hex6):
            return PatternFill("solid", fgColor="FF" + hex6.lstrip("#").upper())

        def font(hex6="000000", bold=False, size=9):
            return Font(bold=bold, color="FF" + hex6.lstrip("#").upper(),
                        name="Arial", size=size)

        thin   = Side(style='thin',   color='FFCCCCCC')
        medium = Side(style='medium', color='FF888888')
        borde  = Border(left=thin, right=thin, top=thin, bottom=thin)
        borde_suc_ini = Border(left=medium, right=thin, top=thin, bottom=thin)
        alin_c = Alignment(horizontal="center", vertical="center")
        alin_l = Alignment(horizontal="left",   vertical="center")

        COLORES_SUC = [
            "1F538D","2E75B6","375623","538135","7030A0",
            "833C00","C55A11","0070C0","156082","7B3F00",
            "C00000","4B2F8C","BF9000",
        ]

        wb  = Workbook()
        ws  = wb.active
        ws.title = "ROTACION"

        COLS_POR_SUC = len(etiquetas_usadas)
        COL_CLAVE    = 1
        COL_ART      = 2
        COL_EXIS     = 3
        COL_DATOS    = 4
        COL_TOTAL    = COL_DATOS + len(sucursales_presentes) * COLS_POR_SUC
        COL_ULT_VTA  = COL_TOTAL + 1
        COL_OBS      = COL_ULT_VTA + 1

        # ── Fila 1: nombres de sucursales ──────────────────────────
        for col, txt in [
            (COL_CLAVE, "CÓDIGO"),
            (COL_ART,   "ARTÍCULO"),
            (COL_EXIS,  "EXIST"),
        ]:
            c = ws.cell(row=1, column=col, value=txt)
            c.fill = fill("1F538D"); c.font = font("FFFFFF", bold=True)
            c.alignment = alin_c; c.border = borde
            ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)

        for i, suc in enumerate(sucursales_presentes):
            col_ini = COL_DATOS + i * COLS_POR_SUC
            col_fin = col_ini + COLS_POR_SUC - 1
            color   = COLORES_SUC[i % len(COLORES_SUC)]

            c = ws.cell(row=1, column=col_ini, value=suc)
            c.fill = fill(color); c.font = font("FFFFFF", bold=True)
            c.alignment = alin_c; c.border = borde
            ws.merge_cells(start_row=1, start_column=col_ini, end_row=1, end_column=col_fin)

            # Fila 2: etiquetas de meses por archivo
            for j, etiq in enumerate(etiquetas_usadas):
                col = col_ini + j
                # Color fila 2 según año
                anio = etiq[-2:]
                bg_mes = "D6E4F7" if anio == etiquetas_por_archivo[0][0] else "E2EFDA"
                fg_mes = "1F538D" if anio == etiquetas_por_archivo[0][0] else "375623"
                c2 = ws.cell(row=2, column=col, value=etiq)
                c2.fill = fill(bg_mes); c2.font = font(fg_mes, bold=True, size=8)
                c2.alignment = alin_c; c2.border = borde

        for col, txt in [
            (COL_TOTAL,   "TOTAL\nVENTAS"),
            (COL_ULT_VTA, "ÚLT. VENTA"),
            (COL_OBS,     "OBSERVACIONES"),
        ]:
            c = ws.cell(row=1, column=col, value=txt)
            c.fill = fill("404040"); c.font = font("FFFFFF", bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = borde
            ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)

        ws.row_dimensions[1].height = 22
        ws.row_dimensions[2].height = 17

        # ── Filas de datos ──────────────────────────────────────────
        contadores = {'sin_mov': 0, 'con_mov': 0, 'nulo': 0}

        for fila_df, row_ex in df_ex.iterrows():
            fila = fila_df + 3
            clave = str(row_ex[col_cod])
            art   = str(row_ex[col_art]) if col_art else ""
            try:    exis = int(float(row_ex[col_exs] or 0)) if col_exs else 0
            except: exis = 0

            par     = (fila % 2 == 0)
            bg_fila = "F5F5F5" if par else "FFFFFF"

            # Ventas por sucursal y etiqueta
            v = {s: todos_ventas.get(s, {}).get(clave, {}) for s in sucursales_presentes}

            # ¿Tiene movimiento en etiquetas recientes?
            suc_recientes = [s for s in sucursales_presentes
                             if any(v[s].get(e, 0) > 0 for e in etiquetas_recientes)]
            tiene_mov = bool(suc_recientes)

            # Sucursales con venta en TODO el periodo (para sugerir traspaso)
            suc_con_venta = [s for s in sucursales_presentes
                             if any(v[s].get(e, 0) > 0 for e in etiquetas_usadas)]

            total_ventas = sum(
                v[s].get(e, 0)
                for s in sucursales_presentes
                for e in etiquetas_usadas
            )

            # Última venta
            ult_venta = None
            for etiq in reversed(etiquetas_usadas):
                if any(v[s].get(etiq, 0) > 0 for s in sucursales_presentes):
                    ult_venta = etiq; break

            # Observación
            if not tiene_mov:
                if suc_con_venta:
                    obs = " - ".join(suc_con_venta[:4])
                else:
                    obs = "NULO DESPLAZAMIENTO"
                    contadores['nulo'] += 1
                contadores['sin_mov'] += 1
            else:
                obs = " - ".join(suc_recientes[:4])
                contadores['con_mov'] += 1

            fila_amarilla = not tiene_mov
            bg_row = "FFFF00" if fila_amarilla else bg_fila

            # Clave
            c = ws.cell(row=fila, column=COL_CLAVE, value=clave)
            c.fill = fill(bg_row); c.font = font("000000", bold=fila_amarilla)
            c.alignment = alin_l; c.border = borde

            # Artículo
            c = ws.cell(row=fila, column=COL_ART, value=art)
            c.fill = fill(bg_row); c.font = font("000000", bold=fila_amarilla)
            c.alignment = alin_l; c.border = borde

            # Existencias
            ex_bg = "FFC7CE" if exis <= 0 else ("FFEB9C" if exis <= 2 else "BDD7EE")
            c = ws.cell(row=fila, column=COL_EXIS, value=exis)
            c.fill = fill(ex_bg); c.font = font("000000", bold=True)
            c.alignment = alin_c; c.border = borde

            # Ventas por sucursal
            for i, suc in enumerate(sucursales_presentes):
                col_ini = COL_DATOS + i * COLS_POR_SUC
                for j, etiq in enumerate(etiquetas_usadas):
                    col = col_ini + j
                    val = v[suc].get(etiq, 0)
                    c   = ws.cell(row=fila, column=col, value=val if val > 0 else None)
                    anio = etiq[-2:]
                    if val > 0:
                        if anio == etiquetas_por_archivo[0][0]:
                            c.fill = fill("D6E4F7"); c.font = font("1F538D", bold=True)
                        else:
                            c.fill = fill("C6EFCE"); c.font = font("375623", bold=True)
                    else:
                        c.fill = fill(bg_fila); c.font = font("BBBBBB")
                    c.alignment = alin_c; c.border = borde

            # Total ventas
            c = ws.cell(row=fila, column=COL_TOTAL, value=total_ventas if total_ventas > 0 else None)
            c.fill = fill(bg_row); c.font = font("000000", bold=True)
            c.alignment = alin_c; c.border = borde

            # Última venta
            c = ws.cell(row=fila, column=COL_ULT_VTA, value=ult_venta or "—")
            c.fill = fill(bg_row); c.font = font("000000")
            c.alignment = alin_c; c.border = borde

            # Observaciones
            es_nulo = (obs == "NULO DESPLAZAMIENTO")
            c = ws.cell(row=fila, column=COL_OBS, value=obs)
            c.fill = fill("C00000") if es_nulo else fill(bg_row)
            c.font = font("FFFFFF" if es_nulo else "000000", bold=fila_amarilla)
            c.alignment = alin_l; c.border = borde

            ws.row_dimensions[fila].height = 15

        # ── Anchos ──────────────────────────────────────────────────
        ws.column_dimensions[get_column_letter(COL_CLAVE)].width = 16
        ws.column_dimensions[get_column_letter(COL_ART)].width   = 46
        ws.column_dimensions[get_column_letter(COL_EXIS)].width  = 7
        for i in range(len(sucursales_presentes)):
            for j in range(COLS_POR_SUC):
                col = COL_DATOS + i * COLS_POR_SUC + j
                ws.column_dimensions[get_column_letter(col)].width = 5.5
        ws.column_dimensions[get_column_letter(COL_TOTAL)].width   = 8
        ws.column_dimensions[get_column_letter(COL_ULT_VTA)].width = 12
        ws.column_dimensions[get_column_letter(COL_OBS)].width     = 34

        ws.freeze_panes = f"D3"
        ws.auto_filter.ref = (
            f"A2:{get_column_letter(COL_OBS)}{len(df_ex) + 2}"
        )

        # ── Hoja Leyenda ──────────────────────────────────────────
        ws_l = wb.create_sheet("LEYENDA")
        ws_l.column_dimensions['A'].width = 26
        ws_l.column_dimensions['B'].width = 66
        leyenda = [
            ("LEYENDA DEL REPORTE ROTACIÓN", "",                                       "1F538D", "FFFFFF", True),
            ("FILAS", "",                                                               "404040", "FFFFFF", True),
            ("🟡 Fila amarilla",    f"Sin movimiento en los últimos {meses_sin_movimiento} meses → candidato a traspaso", "FFFF00", "000000", False),
            ("Fila blanca / gris", "Producto activo con ventas recientes",             "FFFFFF", "000000", False),
            ("CELDAS DE VENTAS", "",                                                   "404040", "FFFFFF", True),
            ("🔵 Azul",  f"Venta en {etiquetas_por_archivo[0][0] if etiquetas_por_archivo else 'año 1'}",  "D6E4F7", "1F538D", False),
            ("🟢 Verde", f"Venta en {etiquetas_por_archivo[1][0] if len(etiquetas_por_archivo)>1 else 'año 2'}", "C6EFCE", "375623", False),
            ("EXISTENCIAS", "",                                                        "404040", "FFFFFF", True),
            ("🔵 Azul",  "Normal (3+)",                                               "BDD7EE", "000000", False),
            ("🟡 Amarillo", "Bajo (1-2)",                                             "FFEB9C", "000000", False),
            ("🔴 Rojo",  "Sin existencia (0)",                                        "FFC7CE", "000000", False),
            ("OBSERVACIONES", "",                                                      "404040", "FFFFFF", True),
            ("🔴 NULO DESPLAZAMIENTO", "Sin venta en ninguna sucursal en todo el periodo",  "C00000", "FFFFFF", False),
            ("Nombre(s) de sucursal", "Sucursales donde SÍ se vendió → destino recomendado del traspaso", "FFFFFF", "000000", False),
        ]
        for i, (tit, desc, bg, fg, bold) in enumerate(leyenda, 1):
            for col, val in [(1, tit), (2, desc)]:
                c = ws_l.cell(row=i, column=col, value=val)
                c.fill = fill(bg)
                c.font = Font(bold=bold, color="FF"+fg.upper(), name="Arial", size=10)
                c.alignment = Alignment(horizontal="left", vertical="center")
            ws_l.row_dimensions[i].height = 22

        # ── Guardar ───────────────────────────────────────────────
        if ruta_salida is None:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_salida = str(Path.home() / f"ROTACION_{ts}.xlsx")

        wb.save(ruta_salida)

        resumen = {
            'total':    len(df_ex),
            'con_mov':  contadores['con_mov'],
            'sin_mov':  contadores['sin_mov'],
            'nulo':     contadores['nulo'],
            'sucursales': sucursales_presentes,
            'meses':    etiquetas_usadas,
            'ultimos_n': meses_sin_movimiento,
        }
        return True, ruta_salida, resumen

    except Exception as e:
        import traceback
        return False, None, f"Error generando rotación:\n{str(e)}\n\n{traceback.format_exc()}"


# ──────────────────────────────────────────────────────────────
# SEPARADOR DE SUCURSALES
# ──────────────────────────────────────────────────────────────

def separar_por_sucursales(ruta_origen: str, ruta_destino: str):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    try:
        df, msg = cargar_excel_inteligente(ruta_origen)
        if df is None:
            return False, f"No se pudo leer: {msg}"

        suc_presentes = [s for s in SUCURSALES if s in df.columns]
        if not suc_presentes:
            suc_presentes = [
                c for c in df.columns
                if c not in COLS_TEXTO and 'unnamed' not in c.lower()
                   and not any(m.lower() in c.lower() for m in MESES)
                   and not c.lower().startswith('ventas_')
            ][:14]

        if not suc_presentes:
            return False, "No se detectaron columnas de sucursales."

        col_nombre  = next((c for c in ['Artículo','Articulos','Descripción'] if c in df.columns), None)
        cols_base   = ['Clave'] + ([col_nombre] if col_nombre else [])
        cols_ventas = [c for c in df.columns
                       if c.lower().startswith('ventas_') or
                       any(m.lower() in c.lower() for m in MESES)]

        thin  = Side(style='thin', color='FFCCCCCC')
        borde = Border(left=thin, right=thin, top=thin, bottom=thin)

        def fill(h): return PatternFill("solid", fgColor="FF"+h.upper())
        def font(h="000000", bold=False):
            return Font(bold=bold, color="FF"+h.upper(), name="Arial", size=10)

        wb = Workbook()
        wb.remove(wb.active)
        resumen_rows = []

        for suc in suc_presentes:
            ws      = wb.create_sheet(title=str(suc)[:31])
            cols_h  = [c for c in cols_base + [suc] + cols_ventas if c in df.columns]
            df_suc  = df[cols_h].copy()

            try:
                nums = pd.to_numeric(df_suc[suc], errors='coerce').fillna(0)
                resumen_rows.append({
                    'Sucursal': suc, 'Total Productos': len(df_suc),
                    'Total Unidades': int(nums.sum()),
                    'Sin Stock (0)': int((nums <= 0).sum()),
                    'Stock Bajo (1-2)': int(((nums > 0) & (nums <= STOCK_BAJO)).sum()),
                })
            except Exception:
                pass

            headers = list(df_suc.columns)
            for ci, h in enumerate(headers, 1):
                c = ws.cell(row=1, column=ci, value=h)
                c.fill = fill("1F538D"); c.font = font("FFFFFF", bold=True)
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = borde
            ws.row_dimensions[1].height = 22

            for ri, fila in enumerate(df_suc.itertuples(index=False), 2):
                bg = "F5F5F5" if ri % 2 == 0 else "FFFFFF"
                for ci, (h, v) in enumerate(zip(headers, fila), 1):
                    cell = ws.cell(row=ri, column=ci, value=v)
                    cell.border = borde
                    cell.alignment = Alignment(vertical="center")
                    if h == suc:
                        try:
                            n = float(v or 0)
                            fondo = ("FFC7CE" if n <= 0 else "FFEB9C" if n <= STOCK_BAJO
                            else "C6EFCE" if n >= STOCK_SOBRA else bg)
                        except: fondo = bg
                        cell.fill = fill(fondo)
                    else:
                        cell.fill = fill(bg)

            for ci, h in enumerate(headers, 1):
                from openpyxl.utils import get_column_letter as gcl
                letra = gcl(ci)
                ws.column_dimensions[letra].width = (
                    14 if h == 'Clave' else 38 if h == col_nombre else
                    16 if h == suc else 11
                )
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

        if resumen_rows:
            ws_r = wb.create_sheet(title="RESUMEN", index=0)
            keys = list(resumen_rows[0].keys())
            for ci, k in enumerate(keys, 1):
                c = ws_r.cell(row=1, column=ci, value=k)
                c.fill = fill("1F538D"); c.font = font("FFFFFF", bold=True)
                c.alignment = Alignment(horizontal="center")
                c.border = borde
            ws_r.row_dimensions[1].height = 22
            for ri, f in enumerate(resumen_rows, 2):
                bg = "F5F5F5" if ri % 2 == 0 else "FFFFFF"
                for ci, k in enumerate(keys, 1):
                    c = ws_r.cell(row=ri, column=ci, value=f[k])
                    c.border = borde
                    c.fill   = fill(bg)
                    c.alignment = Alignment(
                        horizontal="left" if ci == 1 else "center", vertical="center")
            for ci, k in enumerate(keys, 1):
                ws_r.column_dimensions[get_column_letter(ci)].width = max(len(k)+4, 18)
            ws_r.freeze_panes = "A2"

        wb.save(ruta_destino)
        return True, (f"✅ {len(suc_presentes)} pestañas generadas + hoja Resumen\n📄 {ruta_destino}")
    except Exception as e:
        return False, f"Error: {str(e)}"


# ──────────────────────────────────────────────────────────────
# GUARDADO Y RESPALDO
# ──────────────────────────────────────────────────────────────

def guardar_excel(df: pd.DataFrame, ruta: str):
    try:
        df.to_excel(ruta, index=False, engine='openpyxl')
        return True, "Guardado correctamente."
    except Exception as e:
        return False, str(e)


def crear_respaldo_automatico(df: pd.DataFrame) -> bool:
    try:
        carpeta = Path("Respaldos_Farmacia")
        carpeta.mkdir(exist_ok=True)
        ts = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        df.to_excel(carpeta / f"Backup_{ts}.xlsx", index=False, engine='openpyxl')
        return True
    except Exception:
        return False


def exportar_ordenes_traspaso(alertas: list, carpeta: str):
    traspasos = [a for a in alertas if a['tipo'] == 'TRASPASO']
    if not traspasos:
        return False, "No hay traspasos pendientes."
    try:
        df_t = pd.DataFrame(traspasos)[
            ['origen', 'destino', 'cantidad', 'clave', 'producto']].copy()
        df_t.columns = ['Sucursal Origen','Sucursal Destino','Cantidad','Clave','Producto']
        df_t = df_t.sort_values(['Sucursal Origen','Sucursal Destino'])
        ts   = datetime.now().strftime('%Y-%m-%d_%H%M')
        ruta = Path(carpeta) / f"Orden_Traspasos_{ts}.xlsx"
        df_t.to_excel(ruta, index=False, engine='openpyxl')
        return True, f"✅ Guardado en:\n{ruta}"
    except Exception as e:
        return False, str(e)
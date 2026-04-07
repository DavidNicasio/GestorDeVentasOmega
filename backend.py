import pandas as pd
import numpy as np
import os
from datetime import datetime

def limpiar_df(df):
    """Limpia columnas, asegura 'Clave' y elimina basura"""
    df.columns = [str(c).strip().replace('\n', '') for c in df.columns]

    mapa = {
        'Código': 'Clave', 'Codigo': 'Clave', 'SKU': 'Clave',
        'ARTICULO': 'Artículo', 'ARTÍCULO': 'Artículo', 'Articulo': 'Artículo', 'Articulos': 'Artículo'
    }
    df.rename(columns=mapa, inplace=True)

    if 'Clave' not in df.columns and len(df.columns) > 0:
        df.rename(columns={df.columns[0]: 'Clave'}, inplace=True)

    if 'Clave' in df.columns:
        df['Clave'] = df['Clave'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
        basura = ['nan', 'none', '', '0', '000xxx', 'unnamed: 0', 'null']
        df = df[~df['Clave'].str.lower().isin(basura)]
        df = df[df['Clave'] != '']
        df = df.drop_duplicates(subset=['Clave'], keep='first')

    return df

def preparar_numeros(df):
    """Convierte texto a números de forma VECTORIZADA"""
    cols_texto = ['Clave', 'Artículo', 'Descripción', 'U. med.', 'SUCURSAL']
    for col in df.columns:
        if col not in cols_texto and 'unnamed' not in str(col).lower():
            if df[col].dtype == object:
                df[col] = df[col].astype(str).str.replace(',', '').str.replace(' ', '')
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    return df

def encontrar_header_y_cargar(xls, nombre_hoja):
    """Buscador infalible que encuentra la tabla original en cualquier pestaña"""
    try:
        preview = pd.read_excel(xls, sheet_name=nombre_hoja, nrows=20, header=None)
        fila_h = 0
        for i, row in preview.iterrows():
            texto_fila = " ".join([str(val).lower() for val in row.tolist()])
            if any(k in texto_fila for k in ['clave', 'articulo', 'artículo', 'codigo', 'sku']):
                fila_h = i
                break
        df = pd.read_excel(xls, sheet_name=nombre_hoja, header=fila_h)
        return limpiar_df(df)
    except:
        return None

def extraer_hoja_por_palabras(xls, palabras_clave, ignorar=['report']):
    """Sabueso de Rayos X con Lista Negra para ignorar pestañas fantasma"""
    for hoja in xls.sheet_names:
        if any(ig in str(hoja).lower() for ig in ignorar):
            continue # Ignorar la plantilla rota

        try:
            preview = pd.read_excel(xls, sheet_name=hoja, nrows=20, header=None)
            filas_str = preview.astype(str).apply(lambda x: ' '.join(x)).str.cat(sep=' ').lower()

            if any(p in filas_str for p in palabras_clave):
                df = encontrar_header_y_cargar(xls, hoja)
                if df is not None and not df.empty:
                    return df, hoja
        except: continue
    return None, None

def fusion_segura(df_master, df_nuevo):
    """Escudo Anti-Clones que protege los meses"""
    if df_nuevo is None or df_nuevo.empty: return df_master

    df_master.columns = [str(c).strip() for c in df_master.columns]
    df_nuevo.columns = [str(c).strip() for c in df_nuevo.columns]

    basura = ['articulo', 'artículo', 'articulos', 'descripción', 'u. med.', 'sucursal']
    cols_utiles = [c for c in df_nuevo.columns if str(c).lower() not in basura and 'unnamed' not in str(c).lower()]
    df_nuevo = df_nuevo[cols_utiles]

    cols_solapadas = [c for c in cols_utiles if c != 'Clave' and c in df_master.columns]
    df_master = df_master.drop(columns=cols_solapadas, errors='ignore')

    unnamed = [c for c in df_master.columns if 'unnamed' in str(c).lower()]
    df_master = df_master.drop(columns=unnamed, errors='ignore')

    return pd.merge(df_master, df_nuevo, on='Clave', how='left')

def cargar_excel_inteligente(ruta_archivo):
    """Cerebro Principal"""
    try:
        try: xls = pd.ExcelFile(ruta_archivo, engine='calamine')
        except: xls = pd.ExcelFile(ruta_archivo)

        hojas = [str(h) for h in xls.sheet_names]
        hojas_lower = [h.lower() for h in hojas]

        necesita_fusion = any('vtas' in h or 'actual' in h or 'venta' in h for h in hojas_lower)

        if not necesita_fusion:
            # ⚡ MODO TURBO (Es un archivo limpio que ya guardamos antes)
            hoja_objetivo = hojas[0]
            for h in hojas:
                if 'report' not in h.lower():
                    hoja_objetivo = h; break

            df_master = encontrar_header_y_cargar(xls, hoja_objetivo)
            if df_master is None or df_master.empty: return None, "Error leyendo el archivo maestro limpio."
            df_master = preparar_numeros(df_master)
            return df_master, f"⚡ MODO TURBO: Archivo procesado al instante ({len(df_master)} prods)."

        else:
            # 🤖 MODO MEGAZORD (Viene separado)
            df_ext, hoja_ext = extraer_hoja_por_palabras(xls, ['moll', 'reforma', 'general', 'abastos'])
            df_viejas, hoja_viejas = extraer_hoja_por_palabras(xls, ['jun', 'jul', 'ago', 'sep'])
            df_nuevas, hoja_nuevas = extraer_hoja_por_palabras(xls, ['ene', 'feb', 'ene./2026', 'mar'])

            # Si no halló por palabras, forzamos a buscar una que NO sea Report
            if df_ext is None:
                for h in hojas:
                    if 'report' not in h.lower():
                        df_ext = encontrar_header_y_cargar(xls, h)
                        hoja_ext = h; break

            if df_ext is None or df_ext.empty:
                return None, "Error Crítico: No se encontró la tabla de inventario válida."

            df_master = df_ext.copy()

            if df_viejas is not None and hoja_viejas != hoja_ext:
                df_master = fusion_segura(df_master, df_viejas)
            if df_nuevas is not None and hoja_nuevas != hoja_ext and hoja_nuevas != hoja_viejas:
                df_master = fusion_segura(df_master, df_nuevas)

            df_master = preparar_numeros(df_master)

            cols_limpias = [c for c in df_master.columns if not str(c).endswith('_x') and not str(c).endswith('_y')]
            df_master = df_master[cols_limpias]

            return df_master, f"🤖 : Inventario y Ventas unidos con éxito ({len(df_master)} prods)."

    except Exception as e:
        return None, f"Error al procesar: {str(e)}"

def calcular_analisis_completo(df):
    """Matemáticas blindadas para que las alertas nunca crasheen"""
    alertas = []
    sucursales_posibles = ['General', 'Moll', 'Reforma', 'Santarosa', 'Viguera', 'Etla', 'Atzompa', 'Tlacolula', 'Matriz', 'Xoxo', 'Rosario', 'Centro', 'Abastos', 'Torre medica']
    meses_posibles = ['JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC', 'ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'VENTAS']

    validas = [s for s in df.columns if any(x.lower() == str(s).lower() for x in sucursales_posibles)]
    meses_validos = [m for m in df.columns if any(x.lower() in str(m).lower() for x in meses_posibles)]

    registros_visuales = df.to_dict('records')
    MINIMO = 2; SOBRA = 5

    for row in registros_visuales:
        nombre = str(row.get('Artículo', row.get('Articulos', 'Producto')))
        if nombre.lower() == "nan": continue

        necesitados = []
        donadores = []
        total_stock = 0

        for tienda in validas:
            val = row.get(tienda, 0)
            try: cant = int(float(val)) if pd.notna(val) else 0
            except: cant = 0

            total_stock += cant

            if cant <= 0:
                row[tienda] = f"❌ {cant}"
                necesitados.append(tienda)
            elif cant <= MINIMO:
                row[tienda] = f"⚠️ {cant}"
                necesitados.append(tienda)
            elif cant >= SOBRA:
                row[tienda] = f"✅ {cant}"
                donadores.append((tienda, cant))
            else:
                row[tienda] = f"➖ {cant}"

        # Suma de ventas protegida contra crasheos por texto
        ventas_totales = 0
        for m in meses_validos:
            try: ventas_totales += float(row.get(m, 0))
            except: pass

        if necesitados and donadores:
            donadores.sort(key=lambda x: x[1], reverse=True)
            don, cant_don = donadores[0]
            rec = necesitados[0]
            alertas.append({
                'tipo': 'TRASPASO', 'producto': nombre, 'origen': don, 'destino': rec,
                'cantidad': 2, 'clave': str(row.get('Clave', ''))
            })
        elif necesitados and not donadores and total_stock < 5:
            if ventas_totales > 0 or total_stock == 0:
                alertas.append({
                    'tipo': 'COMPRA', 'producto': nombre, 'origen': 'PROVEEDOR',
                    'destino': necesitados[0] if len(necesitados)==1 else "VARIAS",
                    'cantidad': 'REVISAR', 'clave': str(row.get('Clave', ''))
                })

    df_visual = pd.DataFrame(registros_visuales)
    return df_visual, alertas

def leer_excel_seguro(ruta):
    try: return pd.read_excel(ruta, header=None)
    except Exception as e:
        if "windowwidth" in str(e).lower() or "expected str" in str(e).lower():
            try: return pd.read_excel(ruta, header=None, engine='calamine')
            except: pass
        raise e

def extraer_columna_clave_cantidad(ruta_archivo):
    df_raw = leer_excel_seguro(ruta_archivo)
    fila_header = 0
    for i, row in df_raw.head(20).iterrows():
        texto_fila = " ".join([str(val).lower() for val in row.tolist()])
        if any(x in texto_fila for x in ['clave', 'articulo', 'artículo', 'codigo', 'sku']):
            fila_header = i; break

    try: df = pd.read_excel(ruta_archivo, header=fila_header)
    except: df = pd.read_excel(ruta_archivo, header=fila_header, engine='calamine')

    df.columns = [str(c).strip().replace('\n', '') for c in df.columns]

    col_cantidad = None
    candidatos = [c for c in df.columns if 'art' not in str(c).lower() and 'clav' not in str(c).lower() and 'unnamed' not in str(c).lower()]
    for c in candidatos:
        if any(x in str(c).lower() for x in ['exist', 'total', 'final', 'cant', 'sald', 'venta', 'monto']):
            col_cantidad = c; break

    if not col_cantidad and candidatos: col_cantidad = candidatos[-1]
    if not col_cantidad: return None, "No hallé columna de cantidad/ventas."

    mapa = {'Código': 'Clave', 'Codigo': 'Clave', 'SKU': 'Clave'}
    df.rename(columns=mapa, inplace=True)
    if 'Clave' not in df.columns: df.rename(columns={df.columns[0]: 'Clave'}, inplace=True)

    df['Clave'] = df['Clave'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    return dict(zip(df['Clave'], df[col_cantidad])), None

def actualizar_sucursal(df_maestro, ruta_sucursal, nombre_sucursal_destino):
    try:
        mapa_nuevos, error = extraer_columna_clave_cantidad(ruta_sucursal)
        if error: return None, error

        if nombre_sucursal_destino not in df_maestro.columns:
            df_maestro[nombre_sucursal_destino] = 0

        claves_maestro = df_maestro['Clave'].astype(str).str.strip().str.replace('.0', '', regex=False)
        valores_nuevos = claves_maestro.map(mapa_nuevos)

        hay_cambios = valores_nuevos.notna()
        diferencias = hay_cambios & (pd.to_numeric(valores_nuevos, errors='coerce') != pd.to_numeric(df_maestro[nombre_sucursal_destino], errors='coerce'))
        conteo = diferencias.sum()

        df_maestro.loc[hay_cambios, nombre_sucursal_destino] = pd.to_numeric(valores_nuevos[hay_cambios], errors='coerce').fillna(0)

        return df_maestro, f"✅ Físicos Actualizados: {conteo} productos modificados en {nombre_sucursal_destino}."
    except Exception as e:
        return None, f"Error fusión: {str(e)}"

def actualizar_ventas_mes(df_maestro, ruta_ventas, nombre_columna):
    try:
        mapa_nuevos, error = extraer_columna_clave_cantidad(ruta_ventas)
        if error: return None, error

        claves_maestro = df_maestro['Clave'].astype(str).str.strip().str.replace('.0', '', regex=False)
        valores_nuevos = claves_maestro.map(mapa_nuevos)

        df_maestro[nombre_columna] = pd.to_numeric(valores_nuevos, errors='coerce').fillna(0)

        return df_maestro, f"✅ Ventas procesadas e insertadas en: '{nombre_columna}'."
    except Exception as e:
        return None, f"Error inyectando ventas: {str(e)}"

def crear_respaldo_automatico(df):
    try:
        if not os.path.exists("Respaldos_Farmacia"):
            os.makedirs("Respaldos_Farmacia")
        fecha_hora = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        ruta_respaldo = os.path.join("Respaldos_Farmacia", f"Backup_Auto_{fecha_hora}.xlsx")
        df.to_excel(ruta_respaldo, index=False)
        return True
    except: return False

def exportar_ordenes_traspaso(alertas, ruta_carpeta):
    try:
        traspasos = [a for a in alertas if a['tipo'] == 'TRASPASO']
        if not traspasos: return False, "No hay traspasos pendientes para exportar."

        df_t = pd.DataFrame(traspasos)
        resumen = df_t[['origen', 'destino', 'cantidad', 'clave', 'producto']].copy()
        resumen.columns = ['SUCURSAL ORIGEN (Saca mercancía)', 'SUCURSAL DESTINO (Recibe)', 'CANTIDAD (Cajas)', 'CLAVE', 'PRODUCTO']
        resumen = resumen.sort_values(by=['SUCURSAL ORIGEN (Saca mercancía)', 'SUCURSAL DESTINO (Recibe)'])

        fecha = datetime.now().strftime('%Y-%m-%d_%H%M')
        ruta_final = os.path.join(ruta_carpeta, f"Orden_Chofer_Traspasos_{fecha}.xlsx")
        resumen.to_excel(ruta_final, index=False)

        return True, f"✅ Archivo generado exitosamente:\n{ruta_final}"
    except Exception as e:
        return False, str(e)

def guardar_excel(df, ruta_guardado):
    try:
        df.to_excel(ruta_guardado, index=False)
        return True, "Guardado."
    except Exception as e:
        return False, str(e)
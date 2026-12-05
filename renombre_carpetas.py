import sys
import subprocess
import os
import glob
import shutil
import zipfile
import pandas as pd
import win32com.client as win32
import tempfile

# CONFIGURACIÓN DE RUTAS
USER_PROFILE = os.environ.get('USERPROFILE', '')  # Detecta "C:\Users\NombreUsuario" automáticamente
ESCRITORIO_PATH = os.path.join(USER_PROFILE, "OneDrive - emprestur.com", "Escritorio")
EXCEL_MAESTRO_PATH = os.path.join(ESCRITORIO_PATH, "Registro de Facturacion.xlsm")
PLANTILLA_PATH = os.path.join(ESCRITORIO_PATH, "PLANTILLA-FORMATO DETALLE DE FACTURACION.xlsx")
MES_ACTUAL = "OCTUBRE"  # Carpeta en Escritorio
NOMBRE_HOJA = "facturacion_2026"  # Hoja del Excel

def generar_e_integrar_carpeta(excel_app, ruta_carpeta_fact, nombre_carpeta, fila_maestro, ruta_pendientes):
    id_paciente = str(fila_maestro['ID PACIENTE']).strip()
    nombre_paciente = str(fila_maestro['NOMBRE']).strip()
    numero_orden = str(fila_maestro['ORDEN']).strip()
    numero_factura = str(fila_maestro['FACTURA']).strip()

    nuevo_nombre_factura = str(fila_maestro["NOMBRE FACTURA"]).strip() + ".pdf"
    nuevo_nombre_detalle = str(fila_maestro["NOMBRE DETALLE"]).strip() + ".pdf"
    nuevo_nombre_soportes = str(fila_maestro["NOMBRE IMÁGENES"]).strip() + ".pdf"
    nombre_zip_final = str(fila_maestro["TEXTO ZIP"]).strip() + ".zip"

    print(f"  -> Datos maestro : Factura={numero_factura} | Orden={numero_orden} | Paciente={nombre_paciente} (ID: {id_paciente})")
    print(f"  -> Nombres meta  : Factura='{nuevo_nombre_factura}' | Detalle='{nuevo_nombre_detalle}' | Soportes='{nuevo_nombre_soportes}'")

    # 1. ENCONTRAR Y CONVERTIR EL EXCEL DEL SISTEMA USANDO EXCEL NATIVO
    archivos_excel = glob.glob(os.path.join(ruta_carpeta_fact, "*.xlsx")) + glob.glob(os.path.join(ruta_carpeta_fact, "*.xls"))
    archivos_excel = [f for f in archivos_excel if "PLANTILLA" not in f.upper() and "TEMP" not in f.upper()]
    
    if not archivos_excel:
        print(f"  ❌ No se encontró ningún archivo Excel del sistema (TM) en: {nombre_carpeta}")
        return False

    excel_sistema_path = archivos_excel[0]
    if len(archivos_excel) > 1:
        print(f"  ⚠️ Se encontraron {len(archivos_excel)} archivos Excel en la carpeta. Se usará el primero: {os.path.basename(excel_sistema_path)}")
    else:
        print(f"  ✓ Excel del sistema detectado: {os.path.basename(excel_sistema_path)}")
    
    # --- CORRECCIÓN 1: Enviar temporal del sistema a carpeta Temp de Windows ---
    temp_dir = tempfile.gettempdir()
    archivo_reparado_path = os.path.join(temp_dir, f"temp_sistema_convertido_{nombre_carpeta}.xlsx")
    
    # Forzar a Excel a abrir el archivo (repara formatos HTML/viejos sin depender de xlrd)
    try:
        wb_sis = excel_app.Workbooks.Open(excel_sistema_path)
        if os.path.exists(archivo_reparado_path):
            os.remove(archivo_reparado_path)
        wb_sis.SaveAs(archivo_reparado_path, FileFormat=51)  # 51 = Formato XLSX Estándar
        wb_sis.Close(False)
        df_sistema = pd.read_excel(archivo_reparado_path)
        if os.path.exists(archivo_reparado_path):
            os.remove(archivo_reparado_path)
        print(f"  ✓ Excel del sistema convertido y leído correctamente ({len(df_sistema)} filas iniciales).")
    except Exception as e:
        print(f"  ❌ Falló la conversión del archivo Excel del sistema en {nombre_carpeta}: {e}")
        return False

    # 2. LIMPIEZA DE FILAS EN EL DATA FRAME
    if 'Nro Remesa' not in df_sistema.columns:
        print(f"  ℹ️ 'Nro Remesa' no está en la fila 1. Buscando encabezado en las primeras 15 filas...")
        encontro_encabezado = False
        for i in range(min(15, len(df_sistema))):
            valores_fila = df_sistema.iloc[i].astype(str).str.strip().tolist()
            if 'Nro Remesa' in valores_fila:
                df_sistema.columns = valores_fila
                df_sistema = df_sistema.iloc[i+1:]
                encontro_encabezado = True
                print(f"  ✓ Encabezado 'Nro Remesa' localizado en la fila {i+1}.")
                break
        if not encontro_encabezado:
            print(f"  ❌ No se encontró la columna 'Nro Remesa' en el Excel de {nombre_carpeta}.")
            return False

    df_sistema.columns = df_sistema.columns.str.strip()

    if 'Nro Remesa' in df_sistema.columns:
        df_sistema = df_sistema[df_sistema['Nro Remesa'].notna()]
        df_sistema['Nro Remesa'] = df_sistema['Nro Remesa'].astype(str).str.strip()
        df_sistema = df_sistema[df_sistema['Nro Remesa'].str.startswith('OS', na=False)]
        df_sistema = df_sistema.reset_index(drop=True)

    if df_sistema.empty:
        print(f"  ⚠️ Reporte vacío tras filtrado en {nombre_carpeta} (no se encontraron remesas válidas con 'OS').")
        return False
    
    print(f"  ✓ Filas válidas con remesas 'OS' encontradas: {len(df_sistema)}")

    # 3. EDICIÓN DE LA PLANTILLA ORIGINAL
    if not os.path.exists(PLANTILLA_PATH):
        print(f"  ❌ Error: No se encontró la plantilla en la ruta: {PLANTILLA_PATH}")
        return False

    try:
        wb = excel_app.Workbooks.Open(PLANTILLA_PATH)
        ws = wb.ActiveSheet
    except Exception as e:
        print(f"  ❌ Error abriendo la plantilla de detalle base: {e}")
        return False

    # Escribir número de factura
    ws.Cells(1, 10).Value = numero_factura

    # Inyección de las remesas en la plantilla
    fila_inicio_plantilla = 3
    matriz_inyeccion = []
    
    for idx, fila_sis in df_sistema.iterrows():
        fila_datos = [
            fila_sis.get('Nro Remesa', ''),          # A (1)
            "",                                      # B (2)
            fila_sis.get('Origen', ''),              # C (3)
            fila_sis.get('Destino', ''),             # D (4)
            id_paciente,                             # E (5)
            nombre_paciente,                         # F (6)
            numero_orden,                            # G (7)
            fila_sis.get('Recepcion Mercancia', ''), # H (8)
            "",                                      # I (9)
            fila_sis.get('Total (1+2+3)', 0),        # J (10)
            0,                                       # K (11)
            0,                                       # L (12)
            0,                                       # M (13)
            0,                                       # N (14)
            0,                                       # O (15)
            0,                                       # P (16)
            fila_sis.get('Total (1+2+3)', 0)         # Q (17)
        ]
        matriz_inyeccion.append(fila_datos)

    # Inyectar toda la matriz de un solo golpe (1 sola llamada a Excel)
    cantidad_filas = len(matriz_inyeccion)
    if cantidad_filas > 0:
        # PASO A: Limpieza total preventiva de datos anteriores en la zona de remesas (A3:Q200)
        ws.Range("A3:Q200").ClearContents()

        # PASO B: Inyectar las remesas que corresponden únicamente a esta factura
        rango_inicio = ws.Cells(fila_inicio_plantilla, 1)
        rango_fin = ws.Cells(fila_inicio_plantilla + cantidad_filas - 1, 17)
        ws.Range(rango_inicio, rango_fin).Value = matriz_inyeccion
        print(f"  ✓ Inyectadas {cantidad_filas} fila(s) de remesas en la plantilla.")

        # PASO C: Eliminar físicamente las filas sobrantes para que no queden datos viejos ni bordes vacíos
        ultima_fila_escrita = fila_inicio_plantilla + cantidad_filas - 1
        ultima_fila_plantilla = max(ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1, 30)
        if ultima_fila_plantilla > ultima_fila_escrita:
            try:
                ws.Range(f"{ultima_fila_escrita + 1}:{ultima_fila_plantilla}").EntireRow.Delete()
                print(f"  ✓ Filas sobrantes eliminadas (desde fila {ultima_fila_escrita + 1} hasta {ultima_fila_plantilla}).")
            except Exception as e:
                print(f"  ⚠️ No se pudieron eliminar las filas sobrantes: {e}")

    # Guardar cambios y exportar a PDF de forma nativa
    temp_dir = tempfile.gettempdir()
    excel_temporal = os.path.join(temp_dir, f"temp_formato_{nombre_carpeta}.xlsx")
    pdf_detalle_path = os.path.join(ruta_carpeta_fact, nuevo_nombre_detalle)
    
    try:
        if os.path.exists(excel_temporal):
            os.remove(excel_temporal)
        wb.SaveAs(excel_temporal)
        wb.ExportAsFixedFormat(0, pdf_detalle_path)
        wb.Close(False)
        if os.path.exists(excel_temporal):
            os.remove(excel_temporal)
        print(f"  ✓ PDF de Detalle generado exitosamente: '{nuevo_nombre_detalle}'")
    except Exception as e:
        print(f"  ❌ Error al guardar PDF de Detalle en {nombre_carpeta}: {e}")
        try:
            wb.Close(False)
        except Exception:
            pass
        return False

    # 4. RENOMBRAR LOS ARCHIVOS RESTANTES EN LA CARPETA (CON IDEMPOTENCIA)
    archivos_en_carpeta = os.listdir(ruta_carpeta_fact)
    pdfs_listos_para_zip = [pdf_detalle_path]

    encontro_factura = False
    encontro_soportes = False

    for archivo in archivos_en_carpeta:
        if not archivo.lower().endswith(".pdf") or archivo == nuevo_nombre_detalle:
            continue
            
        ruta_archivo_original = os.path.join(ruta_carpeta_fact, archivo)
        archivo_lower = archivo.lower()
        nombre_final_archivo = None
        
        if "facturas" in archivo_lower:
            nombre_final_archivo = nuevo_nombre_factura
            encontro_factura = True
        elif archivo_lower.startswith("932"):
            nombre_final_archivo = nuevo_nombre_soportes
            encontro_soportes = True
        elif archivo == nuevo_nombre_factura:
            nombre_final_archivo = nuevo_nombre_factura
            encontro_factura = True
        elif archivo == nuevo_nombre_soportes:
            nombre_final_archivo = nuevo_nombre_soportes
            encontro_soportes = True
        else:
            print(f"  ℹ️ PDF sin clasificar (no contiene 'facturas' ni inicia con '932'): '{archivo}'")
            
        if nombre_final_archivo:
            ruta_archivo_final = os.path.join(ruta_carpeta_fact, nombre_final_archivo)
            if archivo != nombre_final_archivo:
                try:
                    if os.path.exists(ruta_archivo_final):
                        print(f"  ⚠️ Ya existía '{nombre_final_archivo}', será reemplazado.")
                        os.remove(ruta_archivo_final)
                    os.rename(ruta_archivo_original, ruta_archivo_final)
                    print(f"  ✓ PDF renombrado: '{archivo}' -> '{nombre_final_archivo}'")
                except Exception as e:
                    print(f"  ❌ No se pudo renombrar '{archivo}' a '{nombre_final_archivo}': {e}")
                    continue
            else:
                print(f"  ✓ PDF ya tenía el nombre correcto: '{nombre_final_archivo}'")
            
            if ruta_archivo_final not in pdfs_listos_para_zip:
                pdfs_listos_para_zip.append(ruta_archivo_final)

    # Avisos de verificación si faltó algún PDF por renombrar
    if not encontro_factura:
        print(f"  ⚠️ ALERTA: No se encontró PDF de Factura (que contenga 'facturas') para renombrar a: '{nuevo_nombre_factura}'")
    
    if not encontro_soportes:
        print(f"  ⚠️ ALERTA: No se encontró PDF de Soportes/Imágenes (que inicie con '932') para renombrar a: '{nuevo_nombre_soportes}'")

    # 5. ENVASE EN ZIP Y ENVÍO A PENDIENTES
    if pdfs_listos_para_zip:
        print(f"  -> Creando ZIP '{nombre_zip_final}' con {len(pdfs_listos_para_zip)} archivo(s) (de 3 esperados)...")
        ruta_zip_temporal = os.path.join(ruta_carpeta_fact, nombre_zip_final)
        try:
            if os.path.exists(ruta_zip_temporal):
                os.remove(ruta_zip_temporal)
            with zipfile.ZipFile(ruta_zip_temporal, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for pdf_completo in pdfs_listos_para_zip:
                    if os.path.exists(pdf_completo):
                        zipf.write(pdf_completo, os.path.basename(pdf_completo))
                        print(f"     + Comprimido: {os.path.basename(pdf_completo)}")
                    else:
                        print(f"     ⚠️ Archivo no encontrado para comprimir: {pdf_completo}")
            
            ruta_zip_destino_final = os.path.join(ruta_pendientes, nombre_zip_final)
            if os.path.exists(ruta_zip_destino_final):
                print(f"  ⚠️ El archivo ZIP '{nombre_zip_final}' ya existía en 'pendientes por radicar' y será sobrescrito.")
                os.remove(ruta_zip_destino_final)
            shutil.move(ruta_zip_temporal, ruta_zip_destino_final)
            print(f"  ✓ ZIP creado y movido con éxito a: '{ruta_zip_destino_final}'")
        except Exception as e:
            print(f"  ❌ Error procesando el ZIP de {nombre_carpeta}: {e}")
            return False
    else:
        print(f"  ⚠️ No hay PDFs listos para generar el archivo ZIP en {nombre_carpeta}.")
        return False

    # 6. ELIMINACIÓN DEL EXCEL ORIGINAL DEL SISTEMA
    try:
        if os.path.exists(excel_sistema_path):
            os.remove(excel_sistema_path)
            print(f"  ✓ Archivo Excel original del sistema eliminado: {os.path.basename(excel_sistema_path)}")
        else:
            print(f"  ℹ️ El archivo Excel original ya no existía al intentar eliminarlo.")
    except Exception as e:
        print(f"  ⚠️ No se pudo eliminar el archivo original Excel sobrante en {nombre_carpeta}: {e}")

    return True

def procesar_facturacion_completa():
    print("=" * 70)
    print(" INICIO DEL PROCESO RENOMBRADO")
    print("=" * 70)
    print(f"Mes a procesar  : {MES_ACTUAL}")
    print(f"Hoja de trabajo : {NOMBRE_HOJA}")
    print(f"Excel maestro   : {EXCEL_MAESTRO_PATH}")
    print(f"Plantilla base  : {PLANTILLA_PATH}")
    print("-" * 70)
    
    # PREVENCIÓN: Matar procesos huérfanos de Excel antes de empezar (Kill switch)
    print("Cerrando posibles instancias previas de Excel...")
    os.system("taskkill /f /im excel.exe >nul 2>&1")
    
    if not os.path.exists(EXCEL_MAESTRO_PATH):
        print(f"❌ ERROR CRÍTICO: No se encontró el archivo maestro en: {EXCEL_MAESTRO_PATH}")
        return
    
    if not os.path.exists(PLANTILLA_PATH):
        print(f"❌ ERROR CRÍTICO: No se encontró la plantilla en: {PLANTILLA_PATH}")
        return

    try:
        # Leemos sin asumir encabezado fijo (header=None) para localizarlo automáticamente en cualquier fila
        df_raw = pd.read_excel(EXCEL_MAESTRO_PATH, sheet_name=NOMBRE_HOJA, header=None)
        print(f"✓ Excel maestro leído ({len(df_raw)} filas en la hoja). Buscando encabezados dinámicamente...")
    except Exception as e:
        print(f"❌ ERROR CRÍTICO: No existe la hoja '{NOMBRE_HOJA}' o no se pudo leer el Excel maestro: {e}")
        return

    # Buscar automáticamente la fila que contiene la columna 'N CARPETA'
    fila_encabezado = None
    for i in range(min(30, len(df_raw))):
        valores_fila = [str(val).strip().upper() for val in df_raw.iloc[i].dropna().tolist()]
        for val in valores_fila:
            val_limpio = val.replace('°', '').replace('.', '').replace('#', '').strip()
            if val_limpio == 'N CARPETA' or val == 'N CARPETA' or ('CARPETA' in val_limpio and 'N' in val_limpio):
                fila_encabezado = i
                break
        if fila_encabezado is not None:
            break

    if fila_encabezado is None:
        print(f"❌ ERROR CRÍTICO: No se encontró la columna 'N CARPETA' en las primeras 30 filas del archivo maestro.")
        print(f"  Muestra de las primeras filas encontradas:")
        for idx_f in range(min(5, len(df_raw))):
            muestra = [str(x).strip() for x in df_raw.iloc[idx_f].dropna().tolist()[:6]]
            print(f"    Fila {idx_f + 1}: {muestra}")
        return

    # Extraer los nombres de las columnas desde la fila encontrada
    nombres_columnas = df_raw.iloc[fila_encabezado].astype(str).str.strip().tolist()
    df_maestro = df_raw.iloc[fila_encabezado + 1:].copy()
    df_maestro.columns = nombres_columnas
    df_maestro.columns = df_maestro.columns.str.strip()

    # Normalizar si la columna viene como 'N° CARPETA' o 'N. CARPETA'
    for col in df_maestro.columns:
        col_limpia = col.replace('°', '').replace('.', '').replace('#', '').strip().upper()
        if col_limpia == 'N CARPETA' and col != 'N CARPETA':
            df_maestro.rename(columns={col: 'N CARPETA'}, inplace=True)
            print(f"  ℹ️ Columna '{col}' normalizada como 'N CARPETA'.")

    # Normalizar 'NOMBRE IMAGENES' sin tilde si aplica
    if 'NOMBRE IMÁGENES' not in df_maestro.columns and 'NOMBRE IMAGENES' in df_maestro.columns:
        df_maestro.rename(columns={'NOMBRE IMAGENES': 'NOMBRE IMÁGENES'}, inplace=True)

    df_maestro = df_maestro[df_maestro['N CARPETA'].notna()].copy()
    df_maestro['N CARPETA'] = df_maestro['N CARPETA'].astype(str).str.strip()
    df_maestro = df_maestro[~df_maestro['N CARPETA'].str.upper().isin(['NAN', 'NONE', '', 'NAT'])].copy()

    print(f"✓ Encabezados detectados automáticamente en la fila {fila_encabezado + 1} de Excel.")
    print(f"✓ Total registros válidos en 'N CARPETA': {len(df_maestro)}")

    ruta_mes = os.path.join(ESCRITORIO_PATH, MES_ACTUAL)
    if not os.path.exists(ruta_mes):
        print(f"❌ ERROR CRÍTICO: La carpeta del mes '{MES_ACTUAL}' no está en el Escritorio: {ruta_mes}")
        return

    ruta_pendientes = os.path.join(ruta_mes, "pendientes por radicar")
    os.makedirs(ruta_pendientes, exist_ok=True)

    carpetas_fisicas = [d for d in os.listdir(ruta_mes) if os.path.isdir(os.path.join(ruta_mes, d)) and d.upper().startswith("FACT")]

    if not carpetas_fisicas:
        print(f"⚠️ AVISO: No se encontraron carpetas que comiencen con 'FACT' en: {ruta_mes}")
        return

    total_carpetas = len(carpetas_fisicas)
    print(f"✓ Total carpetas 'FACT*' encontradas para procesar: {total_carpetas}")
    print("-" * 70)

    # Instanciar Excel una sola vez para optimizar velocidad
    print("Iniciando aplicación Excel en segundo plano...")
    excel_app = win32.Dispatch("Excel.Application")
    excel_app.Visible = False
    excel_app.DisplayAlerts = False

    exitosas = 0
    fallidas = 0
    omitidas = 0

    try:
        for idx, carpeta in enumerate(carpetas_fisicas, 1):
            print(f"\n[{idx}/{total_carpetas}] PROCESANDO: {carpeta}")
            ruta_carpeta_fact = os.path.join(ruta_mes, carpeta)
            
            fila_maestro = df_maestro[df_maestro['N CARPETA'] == carpeta]
            if fila_maestro.empty:
                print(f"  ⚠️ Carpeta '{carpeta}' no fue encontrada en la columna 'N CARPETA' del maestro. Se omite.")
                omitidas += 1
                continue
                
            resultado = generar_e_integrar_carpeta(excel_app, ruta_carpeta_fact, carpeta, fila_maestro.iloc[0], ruta_pendientes)
            if resultado:
                exitosas += 1
                print(f"  ✓ Carpeta '{carpeta}' terminada con ÉXITO.")
            else:
                fallidas += 1
                print(f"  ❌ Carpeta '{carpeta}' terminó con ERRORES.")
    finally:
        excel_app.Quit()
        print("\nAplicación Excel cerrada.")

    print("\n" + "=" * 70)
    print(" RESUMEN FINAL DEL PROCESAMIENTO")
    print("=" * 70)
    print(f"Total carpetas detectadas : {total_carpetas}")
    print(f"Completadas con éxito     : {exitosas}")
    print(f"Con fallas o incompletas  : {fallidas}")
    print(f"Omitidas (no en maestro)  : {omitidas}")
    print("=" * 70)
    print("PROCESO TERMINADO.")

if __name__ == "__main__":
    procesar_facturacion_completa()


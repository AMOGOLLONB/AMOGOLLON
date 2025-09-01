import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
from openpyxl.utils import get_column_letter
import os
from datetime import datetime
import shutil
from decimal import Decimal
import win32com.client
import pythoncom
from Diagnostico import execute_all_queries

def preserve_cell_style(cell):
    """
    Preserva las propiedades de estilo de una celda antes de modificarla.
    
    Args:
        cell: Celda de openpyxl
        
    Returns:
        dict: Diccionario con las propiedades de estilo (borde, fuente, alineación, etc.)
    """
    return {
        'border': Border(
            left=cell.border.left,
            right=cell.border.right,
            top=cell.border.top,
            bottom=cell.border.bottom
        ),
        'font': Font(
            name=cell.font.name,
            size=cell.font.size,
            bold=cell.font.bold,
            italic=cell.font.italic,
            vertAlign=cell.font.vertAlign,
            underline=cell.font.underline,
            strike=cell.font.strike,
            color=cell.font.color
        ),
        'alignment': Alignment(
            horizontal=cell.alignment.horizontal,
            vertical=cell.alignment.vertical,
            text_rotation=cell.alignment.text_rotation,
            wrap_text=cell.alignment.wrap_text,
            shrink_to_fit=cell.alignment.shrink_to_fit,
            indent=cell.alignment.indent
        ),
        'fill': PatternFill(
            fill_type=cell.fill.fill_type,
            start_color=cell.fill.start_color,
            end_color=cell.fill.end_color
        ) if cell.fill.fill_type else None
    }

def apply_preserved_style(cell, style):
    """
    Aplica las propiedades de estilo preservadas a una celda.
    
    Args:
        cell: Celda de openpyxl
        style: Diccionario con las propiedades de estilo
    """
    cell.border = style['border']
    cell.font = style['font']
    cell.alignment = style['alignment']
    if style['fill']:
        cell.fill = style['fill']

def print_connection_status(results):
    """
    Muestra el estado de las conexiones SAC, HANA y GTECH.
    
    Args:
        results (dict): Diccionario con los resultados de las consultas y estados de conexión
    """
    print("\nEstado de las conexiones:")
    connection_results = results.get('connection_results', {})
    for db_name in ['SAC', 'HANA', 'GTECH']:
        status = connection_results.get(db_name, {'status': False, 'symbol': '❌'})
        print(f"{db_name}   -> Conexión {'Exitosa ✅' if status['status'] else 'Fallida ❌'}")

def print_query_summary(results):
    """
    Muestra un resumen general de los registros obtenidos por todas las consultas.
    
    Args:
        results (dict): Diccionario con todos los DataFrames
    """
    print("\nResultado general de las consultas:")
    total_registros = 0
    for consulta_nombre, df in results.items():
        if consulta_nombre != 'connection_results' and isinstance(df, pd.DataFrame):
            registros = len(df) if df is not None and not df.empty else 0
            total_registros += registros
            print(f"{consulta_nombre.upper()}: {registros} registros")
    print(f"Total de registros procesados: {total_registros}")

def print_trafo_status(trafos_status, revision_counts):
    """
    Muestra el listado de trafos con su estado de procesamiento y número de revisiones.
    
    Args:
        trafos_status (dict): Diccionario con trafo como clave y estado (True/False) como valor
        revision_counts (dict): Diccionario con trafo como clave y número de revisiones como valor
    """
    print("\nEstado de procesamiento de trafos y revisiones seleccionadas:")
    for trafo in trafos_status:
        status = '✅' if trafos_status[trafo]['excel'] and trafos_status[trafo]['pdf'] else '❌'
        revisions = revision_counts.get(trafo, 0)
        print(f"{trafo}: {status} | Revisiones seleccionadas: {revisions}")

def print_trafo_summary_table(trafos_status):
    """
    Muestra una tabla con el resumen de los trafos y el estado de creación de archivos Excel y PDF.
    
    Args:
        trafos_status (dict): Diccionario con trafo como clave y estados de Excel/PDF como valores
    """
    print("\nResumen de generación de archivos por trafo:")
    print("-" * 50)
    print(f"{'Trafo':<20} | {'Excel':<10} | {'PDF':<10}")
    print("-" * 50)
    for trafo, status in trafos_status.items():
        excel_status = '✅' if status['excel'] else '❌'
        pdf_status = '✅' if status['pdf'] else '❌'
        print(f"{trafo:<20} | {excel_status:<10} | {pdf_status:<10}")
    print("-" * 50)

def excel_to_pdf(excel_path, pdf_path):
    """
    Convierte las hojas 'Ficha' y 'plantilla' del archivo Excel a PDF utilizando win32com.
    
    Args:
        excel_path (str): Ruta del archivo Excel
        pdf_path (str): Ruta donde se guardará el archivo PDF
    
    Returns:
        bool: True si la conversión fue exitosa, False si falló
    """
    try:
        pythoncom.CoInitialize()  # Initialize COM for the thread
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False  # Suppress alerts to avoid interruptions
        wb = excel.Workbooks.Open(os.path.abspath(excel_path))
        
        # Check if both 'Ficha' and 'plantilla' sheets exist
        ficha_sheet = None
        plantilla_sheet = None
        for sheet in wb.Worksheets:
            if sheet.Name == 'Ficha':
                ficha_sheet = sheet
            elif sheet.Name == 'plantilla':
                plantilla_sheet = sheet
        
        if not ficha_sheet:
            raise Exception("La hoja 'Ficha' no se encontró en el archivo Excel")
        if not plantilla_sheet:
            raise Exception("La hoja 'plantilla' no se encontró en el archivo Excel")
        
        # Select both sheets for PDF export
        wb.Worksheets(['Ficha', 'plantilla']).Select()
        ficha_sheet.Activate()  # Activate 'Ficha' as the first sheet
        wb.ActiveSheet.ExportAsFixedFormat(0, os.path.abspath(pdf_path))
        
        wb.Close()
        excel.Quit()
        print(f"PDF generado (hojas 'Ficha' y 'plantilla'): {pdf_path}")
        return True
    except Exception as e:
        print(f"❌ Error al convertir las hojas 'Ficha' y 'plantilla' de {excel_path} a PDF: {str(e)}")
        print("Sugerencias para resolver el error:")
        print("- Asegúrese de que Microsoft Excel esté instalado y registrado correctamente.")
        print("- Cierre todas las instancias abiertas de Excel antes de ejecutar el script.")
        print("- Verifique que el archivo Excel no esté abierto o bloqueado por otro proceso.")
        print("- Asegúrese de que las hojas 'Ficha' y 'plantilla' existen en el archivo Excel.")
        print("- Asegúrese de tener permisos suficientes para acceder a los archivos y carpetas.")
        print("- Considere reiniciar el sistema o verificar si un antivirus está bloqueando la automatización COM.")
        return False
    finally:
        pythoncom.CoUninitialize()  # Clean up COM resources

def crear_reporte_excel(trafos_file='Trafos.txt', plantilla_path='Plantilla', reportes_path='Reportes_Excel', pdf_path='Reportes_PDF'):
    """
    Genera reportes Excel individuales para cada trafo usando la plantilla y convierte las hojas 'Ficha' y 'plantilla' a PDF.
    
    Args:
        trafos_file (str): Archivo con lista de trafos
        plantilla_path (str): Carpeta donde está la plantilla Excel
        reportes_path (str): Carpeta donde se guardarán los reportes Excel
        pdf_path (str): Carpeta donde se guardarán los reportes PDF
    """
    if not os.path.exists(reportes_path):
        os.makedirs(reportes_path)
    if not os.path.exists(pdf_path):
        os.makedirs(pdf_path)
    
    print("🔄 Ejecutando consultas...")
    results = execute_all_queries(trafos_file)
    
    if not results:
        print("❌ Error al ejecutar las consultas")
        results = {
            'connection_results': {},
            'ficha': pd.DataFrame(),
            'luminarias': pd.DataFrame(),
            'redes_media': pd.DataFrame(),
            'balance': pd.DataFrame(),
            'rev_hana': pd.DataFrame(),
            'rcp_diag': pd.DataFrame()
        }
    
    print_connection_status(results)
    print_query_summary(results)
    
    trafos_unicos = set()
    if os.path.exists(trafos_file):
        try:
            with open(trafos_file, 'r', encoding='utf-8') as file:
                trafos_unicos.update([line.strip() for line in file if line.strip()])
        except Exception as e:
            print(f"❌ Error al cargar trafos: {str(e)}")
            return
    
    for key in ['ficha', 'balance', 'rev_hana', 'redes_media', 'luminarias', 'rcp_diag']:
        if key in results and not results[key].empty and 'TRAFO' in results[key].columns:
            trafos_unicos.update(results[key]['TRAFO'].unique())
    
    plantilla_file = None
    for file in os.listdir(plantilla_path):
        if file.endswith(('.xlsx', '.xls')):
            plantilla_file = os.path.join(plantilla_path, file)
            break
    
    if not plantilla_file:
        print(f"❌ No se encontró archivo de plantilla en {plantilla_path}")
        return
    
    wb = load_workbook(plantilla_file)
    if 'plantilla' not in wb.sheetnames or 'Ficha' not in wb.sheetnames:
        print(f"❌ La plantilla {plantilla_file} no contiene las hojas 'plantilla' o 'Ficha'")
        wb.close()
        return
    wb.close()
    
    fecha_actual = datetime.now().strftime("%d-%m-%Y")
    trafos_status = {trafo: {'excel': False, 'pdf': False} for trafo in trafos_unicos}
    revision_counts = {trafo: 0 for trafo in trafos_unicos}
    error_count = 0
    
    for trafo in trafos_unicos:
        try:
            nombre_reporte = f"{trafo} {fecha_actual}.xlsx"
            ruta_reporte = os.path.join(reportes_path, nombre_reporte)
            ruta_pdf = os.path.join(pdf_path, f"{trafo} {fecha_actual}.pdf")
            shutil.copy2(plantilla_file, ruta_reporte)
            
            wb = load_workbook(ruta_reporte)
            ws_plantilla = wb['plantilla']
            ws_ficha = wb['Ficha']
            
            datos_trafo = filtrar_datos_por_trafo(results, trafo)
            llenar_excel_trafo(ws_plantilla, datos_trafo, trafo, results, fecha_actual, revision_counts)
            llenar_hoja_ficha(ws_ficha, datos_trafo, trafo, fecha_actual)
            
            wb.save(ruta_reporte)
            wb.close()
            trafos_status[trafo]['excel'] = True
            print(f"Excel generado: {ruta_reporte}")
            
            trafos_status[trafo]['pdf'] = excel_to_pdf(ruta_reporte, ruta_pdf)
        except Exception as e:
            print(f"❌ Error procesando trafo {trafo}: {str(e)}")
            trafos_status[trafo]['excel'] = False
            trafos_status[trafo]['pdf'] = False
            error_count += 1
    
    print(f"Total errors encountered: {error_count}")
    print_trafo_status(trafos_status, revision_counts)
    print_trafo_summary_table(trafos_status)
    print(f"\n🎉 Proceso completado. Reportes Excel guardados en: {reportes_path}")
    print(f"Reportes PDF guardados en: {pdf_path}")

def filtrar_datos_por_trafo(results, trafo):
    """
    Filtra todos los resultados para un trafo específico.
    
    Args:
        results (dict): Diccionario con todos los DataFrames
        trafo (str): ID del trafo a filtrar
        
    Returns:
        dict: Datos filtrados por trafo
    """
    datos_filtrados = {}
    for key in ['balance', 'ficha', 'rev_hana', 'redes_media', 'luminarias', 'rcp_diag']:
        if key in results and not results[key].empty:
            if 'TRAFO' in results[key].columns:
                datos_filtrados[key] = results[key][results[key]['TRAFO'] == trafo]
            else:
                datos_filtrados[key] = results[key]
        else:
            datos_filtrados[key] = pd.DataFrame()
    return datos_filtrados

def get_main_cell(ws, cell_ref):
    """
    Obtiene la celda principal de un rango combinado.
    
    Args:
        ws: Worksheet de openpyxl
        cell_ref (str): Referencia de celda (ej. 'A7')
    
    Returns:
        str: Referencia de la celda principal
    """
    for merged_range in ws.merged_cells.ranges:
        if cell_ref in merged_range:
            min_col, min_row = merged_range.min_col, merged_range.min_row
            return f"{get_column_letter(min_col)}{min_row}"
    return cell_ref

def llenar_excel_trafo(ws, datos_trafo, trafo, results, fecha_actual, revision_counts):
    """
    Llena la hoja 'plantilla' con los datos del trafo, preservando el formato original y evitando tocar E8.
    
    Args:
        ws: Worksheet de openpyxl (hoja 'plantilla')
        datos_trafo (dict): Datos filtrados por trafo
        trafo (str): ID del trafo
        results (dict): Diccionario con todos los DataFrames
        fecha_actual (str): Fecha de ejecución en formato DD-MM-YYYY
        revision_counts (dict): Diccionario para contar revisiones por trafo
    """
    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
    gray_fill = PatternFill(start_color="BFBFBF", end_color="BFBFBF", fill_type="solid")
    gray_green_fill = PatternFill(start_color="99CC99", end_color="99CC99", fill_type="solid")
    connection_results = results.get('connection_results', {})
    
    sac_connection_error = connection_results.get('SAC', {'status': False})['status'] == False
    gtech_connection_error = connection_results.get('GTECH', {'status': False})['status'] == False
    hana_connection_error = connection_results.get('HANA', {'status': False})['status'] == False
    
    if gtech_connection_error:
        for cell_ref in ['V3', 'W3']:
            cell = ws[get_main_cell(ws, cell_ref)]
            style = preserve_cell_style(cell)
            cell.fill = red_fill
            style['fill'] = red_fill
            apply_preserved_style(cell, style)
    
        for col in range(1, 37):
            for row in [18, 19]:
                cell = ws.cell(row=row, column=col)
                style = preserve_cell_style(cell)
                cell.fill = red_fill
                style['fill'] = red_fill
                apply_preserved_style(cell, style)
    
    def write_cell(cell_ref, value, align='right'):
        if cell_ref == 'E8':
            return
        cell = ws[get_main_cell(ws, cell_ref)]
        style = preserve_cell_style(cell)
        if cell_ref.startswith('I') and 'FECHA_ULTIMO_CORTE_SUSPENSION' in str(value):
            cell.value = value
        else:
            try:
                cell.value = float(value) if isinstance(value, (int, float, str)) and value != '' else value
            except (ValueError, TypeError):
                cell.value = value
        style['alignment'] = Alignment(
            horizontal=align,
            vertical=style['alignment'].vertical,
            text_rotation=style['alignment'].text_rotation,
            wrap_text=style['alignment'].wrap_text,
            shrink_to_fit=cell.alignment.shrink_to_fit,
            indent=style['alignment'].indent
        )
        apply_preserved_style(cell, style)
   
    if 'luminarias' in datos_trafo and not datos_trafo['luminarias'].empty:
        row = 3
        for index, luminaria in datos_trafo['luminarias'].iterrows():
            write_cell(f'V{row}', luminaria['T_P'], align='center')
            write_cell(f'W{row}', luminaria['CANTIDAD'], align='center')
            row += 1
    
    if 'rcp_diag' in datos_trafo and not datos_trafo['rcp_diag'].empty:
        rcp_diag_data = datos_trafo['rcp_diag']
        if 'FECHA_ULT_LECTURA' in rcp_diag_data.columns:
            write_cell('J15', rcp_diag_data['FECHA_ULT_LECTURA'].max(), align='left')
        
        constante_count = 0
        if 'CONSTANTE' in rcp_diag_data.columns and 'CLASE_SERVICIO' in rcp_diag_data.columns:
            try:
                filtered_data = rcp_diag_data[rcp_diag_data['CLASE_SERVICIO'].astype(str) != 'Macr']
                constante_count = len(filtered_data[filtered_data['CONSTANTE'].astype(float) > 1])
            except (ValueError, TypeError):
                pass
        write_cell('C12', constante_count, align='center')
        
        sector_count = 0
        if 'SECTOR' in rcp_diag_data.columns:
            try:
                sector_count = len(rcp_diag_data[rcp_diag_data['SECTOR'].astype(str) == '53'])
            except (ValueError, TypeError):
                pass
        write_cell('C13', sector_count, align='center')
        
        fila_actual = 18
        contador_secuencial = 1
        max_r_length = 0
        for _, row in rcp_diag_data.iterrows():
            if 'USUARIO' in row and pd.notna(row['USUARIO']):
                cell = ws[f'A{fila_actual}']
                style = preserve_cell_style(cell)
                write_cell(f'A{fila_actual}', contador_secuencial, align='left')
                contador_secuencial += 1
            if 'POSTE' in row and pd.notna(row['POSTE']):
                write_cell(f'B{fila_actual}', row['POSTE'], align='left')
            if 'CLASE_SERVICIO' in row and pd.notna(row['CLASE_SERVICIO']):
                write_cell(f'C{fila_actual}', row['CLASE_SERVICIO'], align='left')
            if 'USUARIO' in row and pd.notna(row['USUARIO']):
                write_cell(f'D{fila_actual}', row['USUARIO'], align='left')
            if 'NOMBRE_DE_USUARIO' in row and pd.notna(row['NOMBRE_DE_USUARIO']):
                write_cell(f'E{fila_actual}', row['NOMBRE_DE_USUARIO'], align='left')
            if 'DIRECCION' in row and pd.notna(row['DIRECCION']):
                write_cell(f'G{fila_actual}', row['DIRECCION'], align='left')
            if 'ANTIGUEDAD_SALDO' in row and pd.notna(row['ANTIGUEDAD_SALDO']):
                write_cell(f'H{fila_actual}', row['ANTIGUEDAD_SALDO'], align='center')
            if 'FECHA_ULTIMO_CORTE_SUSPENSION' in row and pd.notna(row['FECHA_ULTIMO_CORTE_SUSPENSION']):
                write_cell(f'I{fila_actual}', row['FECHA_ULTIMO_CORTE_SUSPENSION'], align='left')
            if 'ULT_LECTURA' in row and pd.notna(row['ULT_LECTURA']):
                write_cell(f'J{fila_actual}', row['ULT_LECTURA'], align='center')
            if 'CONSUMO_MES_1' in row and pd.notna(row['CONSUMO_MES_1']):
                write_cell(f'K{fila_actual}', row['CONSUMO_MES_1'], align='center')
            if 'CONSUMO_PROMEDIO_6M' in row and pd.notna(row['CONSUMO_PROMEDIO_6M']):
                write_cell(f'L{fila_actual}', row['CONSUMO_PROMEDIO_6M'], align='center')
            if 'CONSUMO_MES_2' in row and pd.notna(row['CONSUMO_MES_2']):
                write_cell(f'M{fila_actual}', row['CONSUMO_MES_2'], align='center')
            if 'CONSUMO_MES_3' in row and pd.notna(row['CONSUMO_MES_3']):
                write_cell(f'N{fila_actual}', row['CONSUMO_MES_3'], align='center')
            if 'CONSUMO_MES_4' in row and pd.notna(row['CONSUMO_MES_4']):
                write_cell(f'O{fila_actual}', row['CONSUMO_MES_4'], align='center')
            if 'CONSUMO_MES_5' in row and pd.notna(row['CONSUMO_MES_5']):
                write_cell(f'P{fila_actual}', row['CONSUMO_MES_5'], align='center')
            if 'KWH_AFORO' in row and pd.notna(row['KWH_AFORO']):
                write_cell(f'Q{fila_actual}', row['KWH_AFORO'], align='center')
            if 'NUMERO_MEDIDOR' in row and pd.notna(row['NUMERO_MEDIDOR']):
                write_cell(f'R{fila_actual}', row['NUMERO_MEDIDOR'], align='right')
                max_r_length = max(max_r_length, len(str(row['NUMERO_MEDIDOR'])))
            if 'TIPO' in row and pd.notna(row['TIPO']):
                write_cell(f'S{fila_actual}', row['TIPO'], align='left')
            if 'MARCA' in row and pd.notna(row['MARCA']):
                write_cell(f'T{fila_actual}', row['MARCA'], align='left')
            if 'MODALIDAD' in row and pd.notna(row['MODALIDAD']):
                write_cell(f'U{fila_actual}', row['MODALIDAD'], align='left')
            if 'SELLO_TP_1' in row and pd.notna(row['SELLO_TP_1']):
                write_cell(f'V{fila_actual}', row['SELLO_TP_1'], align='right')
            if 'SELLO_TP_2' in row and pd.notna(row['SELLO_TP_2']):
                write_cell(f'W{fila_actual}', row['SELLO_TP_2'], align='right')
            if 'DESCRIPCION' in row and pd.notna(row['DESCRIPCION']):
                write_cell(f'X{fila_actual}', row['DESCRIPCION'], align='left')
            if 'CANT_FRAUDES' in row and pd.notna(row['CANT_FRAUDES']):
                write_cell(f'Y{fila_actual}', row['CANT_FRAUDES'], align='center')
            
            write_cell(f'Z{fila_actual}', ws[f'A{fila_actual}'].value, align='center')
            
            if 'USUARIO' in row and pd.notna(row['USUARIO']):
                write_cell(f'AA{fila_actual}', row['USUARIO'], align='center')
                
                if 'rev_hana' in datos_trafo and not datos_trafo['rev_hana'].empty:
                    if 'COD_SAC' in datos_trafo['rev_hana'].columns and 'TRAFO' in datos_trafo['rev_hana'].columns:
                        try:
                            rev_hana_usuarios = datos_trafo['rev_hana'][datos_trafo['rev_hana']['TRAFO'] == trafo]['COD_SAC'].astype(str).str.strip().values
                            usuario = str(row['USUARIO']).strip()
                            if usuario in rev_hana_usuarios:
                                write_cell(f'F{fila_actual}', 'X', align='center')
                                revision_counts[trafo] += 1
                            else:
                                write_cell(f'F{fila_actual}', ' ', align='center')
                        except Exception:
                            write_cell(f'F{fila_actual}', ' ', align='center')
            
            if ('SOLUCION_CONSUMO' in row and pd.notna(row['SOLUCION_CONSUMO']) and row['SOLUCION_CONSUMO'] in ['CMI', 'CPI']) or \
               ('VECES_SC' in row and pd.notna(row['VECES_SC']) and str(row['VECES_SC']).strip() == '3'):
                cell = ws[f'K{fila_actual}']
                style = preserve_cell_style(cell)
                cell.fill = gray_fill
                style['fill'] = gray_fill
                apply_preserved_style(cell, style)
            
            if 'CONSTANTE' in row and pd.notna(row['CONSTANTE']):
                try:
                    constante = float(row['CONSTANTE'])
                    if constante > 1:
                        cell = ws[f'C{fila_actual}']
                        style = preserve_cell_style(cell)
                        cell.fill = gray_green_fill
                        style['fill'] = gray_green_fill
                        apply_preserved_style(cell, style)
                except (ValueError, TypeError):
                    pass
            
            if 'BICUERPO' in row and pd.notna(row['BICUERPO']):
                try:
                    bicuerpo = float(row['BICUERPO'])
                    if bicuerpo > 1:
                        cell = ws[f'R{fila_actual}']
                        style = preserve_cell_style(cell)
                        cell.fill = gray_fill
                        style['fill'] = gray_fill
                        apply_preserved_style(cell, style)
                except (ValueError, TypeError):
                    pass
            
            if 'SECTOR' in row and pd.notna(row['SECTOR']):
                try:
                    sector = str(row['SECTOR']).strip()
                    if sector == '53':
                        cell = ws[f'D{fila_actual}']
                        style = preserve_cell_style(cell)
                        cell.fill = gray_fill
                        style['fill'] = gray_fill
                        apply_preserved_style(cell, style)
                except (ValueError, TypeError):
                    pass
            
            fila_actual += 1
        
        if max_r_length > 0:
            ws.column_dimensions['R'].width = max_r_length + 2
        
        ultima_fila_con_datos = max(18, fila_actual - 1)
        ws.print_area = f"A1:AJ{ultima_fila_con_datos}"

def llenar_hoja_ficha(ws, datos_trafo, trafo, fecha_actual):
    """
    Llena la hoja 'Ficha' con los datos específicos del trafo, preservando el formato original.
    
    Args:
        ws: Worksheet de openpyxl (hoja 'Ficha')
        datos_trafo (dict): Datos filtrados por trafo
        trafo (str): ID del trafo
        fecha_actual (str): Fecha de ejecución en formato DD-MM-YYYY
    """
    def write_cell(cell_ref, value, two_decimals=False):
        cell = ws[get_main_cell(ws, cell_ref)]
        style = preserve_cell_style(cell)
        try:
            if two_decimals:
                cell.value = f"{float(value):.2f}" if isinstance(value, (int, float, str)) and value != '' else value
            else:
                cell.value = float(value) if isinstance(value, (int, float, str)) and value != '' else value
        except (ValueError, TypeError):
            cell.value = value
        apply_preserved_style(cell, style)
    
    write_cell('G4', fecha_actual)
    
    if 'ficha' in datos_trafo and not datos_trafo['ficha'].empty:
        ficha_data = datos_trafo['ficha'].iloc[0]
        if 'DIRECCION_TRAFO' in ficha_data and pd.notna(ficha_data['DIRECCION_TRAFO']):
            write_cell('A7', ficha_data['DIRECCION_TRAFO'])
        if 'BARRIO' in ficha_data and pd.notna(ficha_data['BARRIO']):
            write_cell('K7', ficha_data['BARRIO'].upper())
        if 'MUNICIPIO' in ficha_data and pd.notna(ficha_data['MUNICIPIO']):
            write_cell('Q7', ficha_data['MUNICIPIO'].upper())
        if 'RUTA_LECTURA' in ficha_data and pd.notna(ficha_data['RUTA_LECTURA']):
            write_cell('W7', ficha_data['RUTA_LECTURA'])
        if 'CIRCUITO' in ficha_data and pd.notna(ficha_data['CIRCUITO']):
            write_cell('A9', ficha_data['CIRCUITO'])
        write_cell('G9', trafo)
        if 'KVA' in ficha_data and pd.notna(ficha_data['KVA']):
            write_cell('M9', ficha_data['KVA'])
        if 'FACTOR' in ficha_data and pd.notna(ficha_data['FACTOR']):
            write_cell('P18', ficha_data['FACTOR'])
        if 'PATRONAL' in ficha_data and pd.notna(ficha_data['PATRONAL']):
            write_cell('Q9', ficha_data['PATRONAL'])
        if 'MEDIDOR' in ficha_data and pd.notna(ficha_data['MEDIDOR']):
            write_cell('A18', ficha_data['MEDIDOR'])

        if 'SENTIDO_MEDICION' in ficha_data and pd.notna(ficha_data['SENTIDO_MEDICION']):
            write_cell('E19', ficha_data['SENTIDO_MEDICION'])

        if 'ULTIMA_LECTURA' in ficha_data and pd.notna(ficha_data['ULTIMA_LECTURA']):
            write_cell('F18', ficha_data['ULTIMA_LECTURA'])
        if 'FECHA_LECTURA' in ficha_data and pd.notna(ficha_data['FECHA_LECTURA']):
            write_cell('K18', ficha_data['FECHA_LECTURA'])
        if 'CONSUMO_1' in ficha_data and pd.notna(ficha_data['CONSUMO_1']):
            write_cell('R18', ficha_data['CONSUMO_1'])
        if 'CONSUMO_2' in ficha_data and pd.notna(ficha_data['CONSUMO_2']):
            write_cell('V18', ficha_data['CONSUMO_2'])
        if 'CONSUMO_3' in ficha_data and pd.notna(ficha_data['CONSUMO_3']):
            write_cell('Y18', ficha_data['CONSUMO_3'])
        if 'USUARIOS_FAC' in ficha_data and pd.notna(ficha_data['USUARIOS_FAC']):
            write_cell('A25', ficha_data['USUARIOS_FAC'])
        if 'USUARIOS_NUEVOS' in ficha_data and pd.notna(ficha_data['USUARIOS_NUEVOS']):
            write_cell('D25', ficha_data['USUARIOS_NUEVOS'])
        if 'TENDENCIA_CLASE' in ficha_data and pd.notna(ficha_data['TENDENCIA_CLASE']):
            write_cell('F25', ficha_data['TENDENCIA_CLASE'])
        if 'TENDENCIA_ESTRATO' in ficha_data and pd.notna(ficha_data['TENDENCIA_ESTRATO']):
            write_cell('L25', ficha_data['TENDENCIA_ESTRATO'])
        if 'REVISIONES' in ficha_data and pd.notna(ficha_data['REVISIONES']):
            try:
                revisiones = float(ficha_data['REVISIONES'])
                write_cell('Q25', revisiones)
                usuarios_fac = float(ficha_data.get('USUARIOS_FAC', 0))
                write_cell('T25', revisiones / usuarios_fac if usuarios_fac != 0 else 0)
            except (ValueError, TypeError):
                write_cell('Q25', ficha_data['REVISIONES'])
                write_cell('T25', 0)
        if 'SANCIONES' in ficha_data and pd.notna(ficha_data['SANCIONES']):
            write_cell('X25', ficha_data['SANCIONES'])
        if 'MED_MONO' in ficha_data and pd.notna(ficha_data['MED_MONO']):
            write_cell('A27', ficha_data['MED_MONO'])
        if 'MED_BI' in ficha_data and pd.notna(ficha_data['MED_BI']):
            write_cell('E27', ficha_data['MED_BI'])
        if 'MED_TRI' in ficha_data and pd.notna(ficha_data['MED_TRI']):
            write_cell('I27', ficha_data['MED_TRI'])
        if 'MENOR_100' in ficha_data and pd.notna(ficha_data['MENOR_100']):
            write_cell('P27', ficha_data['MENOR_100'])
        if 'ENTRE_100_Y_200' in ficha_data and pd.notna(ficha_data['ENTRE_100_Y_200']):
            write_cell('T27', ficha_data['ENTRE_100_Y_200'])
        if 'MAYOR_200' in ficha_data and pd.notna(ficha_data['MAYOR_200']):
            write_cell('X27', ficha_data['MAYOR_200'])
        if 'DEUDA_TOTAL' in ficha_data and pd.notna(ficha_data['DEUDA_TOTAL']):
            write_cell('A30', ficha_data['DEUDA_TOTAL'])
        if 'USUARIO_MOROSOS' in ficha_data and pd.notna(ficha_data['USUARIO_MOROSOS']):
            write_cell('H30', ficha_data['USUARIO_MOROSOS'])
        if 'DEUDA_MOROSA' in ficha_data and pd.notna(ficha_data['DEUDA_MOROSA']):
            write_cell('O30', ficha_data['DEUDA_MOROSA'])
        if 'DEUDA_USU_NUEVOS' in ficha_data and pd.notna(ficha_data['DEUDA_USU_NUEVOS']):
            write_cell('V30', ficha_data['DEUDA_USU_NUEVOS'])
        if 'CLIENTES_CONVENIO' in ficha_data and pd.notna(ficha_data['CLIENTES_CONVENIO']):
            write_cell('H32', ficha_data['CLIENTES_CONVENIO'])
        if 'USU_SUSPENDIDOS' in ficha_data and pd.notna(ficha_data['USU_SUSPENDIDOS']):
            write_cell('O32', ficha_data['USU_SUSPENDIDOS'])
        if 'DEUDA_MOROSA_COMERCIAL' in ficha_data and pd.notna(ficha_data['DEUDA_MOROSA_COMERCIAL']):
            write_cell('V32', ficha_data['DEUDA_MOROSA_COMERCIAL'])
        if 'ULTIMA_REVISION_MACRO' in ficha_data and pd.notna(ficha_data['ULTIMA_REVISION_MACRO']):
            write_cell('J35', f"MACRO CON ULTIMA FECHA DE REVISIÓN EL DIA {ficha_data['ULTIMA_REVISION_MACRO']}")
    
    if 'balance' in datos_trafo and not datos_trafo['balance'].empty:
        balance_data = datos_trafo['balance'].iloc[0]
        if 'PERDIDA_TOTAL' in balance_data and pd.notna(balance_data['PERDIDA_TOTAL']):
            try:
                perdida_total = float(balance_data['PERDIDA_TOTAL'])
                write_cell('A12', perdida_total)
                if perdida_total > 2000:
                    write_cell('A35', "CIRCUITO EN LA FRANJA PRIORIZADOS")
            except (ValueError, TypeError):
                write_cell('A12', balance_data['PERDIDA_TOTAL'])
        if 'INDICE_PERDIDA_TOTAL' in balance_data and pd.notna(balance_data['INDICE_PERDIDA_TOTAL']):
            write_cell('J12', balance_data['INDICE_PERDIDA_TOTAL'], two_decimals=True)
        if 'CONSUMO_MACRO' in balance_data and pd.notna(balance_data['CONSUMO_MACRO']):
            try:
                consumo_macro = float(balance_data['CONSUMO_MACRO'])
                write_cell('A15', consumo_macro)
                write_cell('L12', consumo_macro * 0.0347)
                if 'PERDIDA_TOTAL' in balance_data and pd.notna(balance_data['PERDIDA_TOTAL']):
                    try:
                        perdida_total = float(balance_data['PERDIDA_TOTAL'])
                        perdida_no_tecnica = perdida_total - (consumo_macro * 0.0347)
                        write_cell('T12', perdida_no_tecnica)
                        if consumo_macro != 0:
                            write_cell('Z12', (perdida_no_tecnica / consumo_macro) * 100)
                        else:
                            write_cell('Z12', 0)
                    except (ValueError, TypeError):
                        write_cell('T12', balance_data['PERDIDA_TOTAL'])
                        write_cell('Z12', 0)
            except (ValueError, TypeError):
                write_cell('A15', balance_data['CONSUMO_MACRO'])
                write_cell('L12', 0)
                write_cell('T12', balance_data['PERDIDA_TOTAL'] if pd.notna(balance_data.get('PERDIDA_TOTAL')) else 0)
                write_cell('Z12', 0)
        if 'CONSUMO_CLIENTES' in balance_data and pd.notna(balance_data['CONSUMO_CLIENTES']):
            write_cell('H15', balance_data['CONSUMO_CLIENTES'])
        if 'CONSUMO_LUMINARIAS' in balance_data and pd.notna(balance_data['CONSUMO_LUMINARIAS']):
            write_cell('O15', balance_data['CONSUMO_LUMINARIAS'])
        if 'MARCA_CONFIABLE' in balance_data and pd.notna(balance_data['MARCA_CONFIABLE']):
            write_cell('X10', balance_data['MARCA_CONFIABLE'])
        if 'ETIQUETA' in balance_data and pd.notna(balance_data['ETIQUETA']):
            write_cell('E39', balance_data['ETIQUETA'])
        if 'CONSUMO_EQUIPOS' in balance_data and pd.notna(balance_data['CONSUMO_EQUIPOS']):
            write_cell('V15', balance_data['CONSUMO_EQUIPOS'])
        if 'CONSUMO_MACRO' in balance_data and pd.notna(balance_data['CONSUMO_MACRO']) and 'KVA' in ficha_data and pd.notna(ficha_data['KVA']):
            try:
                consumo_macro = float(balance_data['CONSUMO_MACRO'])
                kva = float(ficha_data['KVA'])
                fp = float(ficha_data.get('FP', 0.9))
                try:
                    write_cell('W9', (consumo_macro / (30 * 24 * kva * fp)) * 100)
                except ZeroDivisionError:
                    write_cell('W9', 0)
            except (ValueError, TypeError):
                write_cell('W9', 0)
    
    if 'redes_media' in datos_trafo and not datos_trafo['redes_media'].empty:
        redes_media_data = datos_trafo['redes_media']
        if 'LONGITUD' in redes_media_data.columns and pd.notna(redes_media_data['LONGITUD']).any():
            write_cell('A22', redes_media_data['LONGITUD'].sum())
        if 'LONGITUD' in redes_media_data.columns and 'CLASE' in redes_media_data.columns and 'MATERIAL' in redes_media_data.columns:
            try:
                write_cell('D22', float(redes_media_data[(redes_media_data['CLASE'] == 'A') & (redes_media_data['MATERIAL'] == 'ALUMINIO')]['LONGITUD'].sum()))
            except (ValueError, TypeError):
                write_cell('D22', redes_media_data[(redes_media_data['CLASE'] == 'A') & (redes_media_data['MATERIAL'] == 'ALUMINIO')]['LONGITUD'].sum())
            try:
                write_cell('G22', float(redes_media_data[(redes_media_data['CLASE'] == 'A') & (redes_media_data['MATERIAL'] == 'COBRE')]['LONGITUD'].sum()))
            except (ValueError, TypeError):
                write_cell('G22', redes_media_data[(redes_media_data['CLASE'] == 'A') & (redes_media_data['MATERIAL'] == 'COBRE')]['LONGITUD'].sum())
        if 'LONGITUD' in redes_media_data.columns and 'AISLAMIENTO' in redes_media_data.columns:
            try:
                write_cell('J22', float(redes_media_data[redes_media_data['AISLAMIENTO'] == 'TRENZADO']['LONGITUD'].sum()))
            except (ValueError, TypeError):
                write_cell('J22', redes_media_data[redes_media_data['AISLAMIENTO'] == 'TRENZADO']['LONGITUD'].sum())
        if 'LONGITUD' in redes_media_data.columns and 'CLASE' in redes_media_data.columns:
            try:
                write_cell('S22', float(redes_media_data[redes_media_data['CLASE'] == 'S']['LONGITUD'].sum()))
            except (ValueError, TypeError):
                write_cell('S22', redes_media_data[redes_media_data['CLASE'] == 'S']['LONGITUD'].sum())
    
    write_cell('R12', 3.47)
    write_cell('S35', f"SE SELECCIONA PARA DIAGNOSTICO EL DIA {fecha_actual}")

if __name__ == "__main__":
    crear_reporte_excel()
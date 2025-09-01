import oracledb
import pandas as pd
from hdbcli import dbapi
from config.database import DB_CONFIG_SAC, DB_CONFIG_GTECH, DB_CONFIG_HANA

class DatabaseConnections:
    """
    Clase para manejar conexiones a múltiples bases de datos.
    """
    
    @staticmethod
    def get_oracle_connection(db_config, silent=False):
        """
        Establece una conexión a Oracle usando oracledb.
        Soporta tanto SID como Service Name.
        
        Args:
            db_config (dict): Configuración de la base de datos Oracle
            silent (bool): Si True, no muestra mensajes de conexión
            
        Returns:
            connection: Objeto de conexión a Oracle
        """
        if not silent:
            print(f"📍 Conectando a Oracle en {db_config['host']}...")
        
        if 'sid' in db_config:
            dsn = oracledb.makedsn(
                db_config['host'],
                db_config['port'],
                sid=db_config['sid']
            )
        elif 'servicio' in db_config or 'service_name' in db_config:
            service_name = db_config.get('servicio') or db_config.get('service_name')
            dsn = oracledb.makedsn(
                db_config['host'],
                db_config['port'],
                service_name=service_name
            )
        else:
            raise ValueError("La configuración debe contener 'sid', 'servicio' o 'service_name'")
        
        connection = oracledb.connect(
            user=db_config['user'],
            password=db_config['password'],
            dsn=dsn
        )
        if not silent:
            print("✅ Conexión Oracle exitosa.")
        return connection
    
    @staticmethod
    def get_hana_connection(db_config, silent=False):
        """
        Establece una conexión a SAP HANA.
        
        Args:
            db_config (dict): Configuración de la base de datos HANA
            silent (bool): Si True, no muestra mensajes de conexión
            
        Returns:
            connection: Objeto de conexión a HANA
        """
        if not silent:
            print(f"📍 Conectando a SAP HANA en {db_config['host']}...")
        connection = dbapi.connect(
            address=db_config['host'],
            port=db_config['port'],
            user=db_config['user'],
            password=db_config['password']
        )
        if not silent:
            print("✅ Conexión HANA exitosa.")
        return connection

def get_sac_connection(silent=False):
    """Conexión específica para la base de datos SAC (Oracle)"""
    if not silent:
        print("📍 Probando conexión SAC...")
    connection = DatabaseConnections.get_oracle_connection(DB_CONFIG_SAC, silent)
    return connection

def get_gtech_connection(silent=False):
    """Conexión específica para la base de datos GTECH (Oracle)"""
    if not silent:
        print("📍 Probando conexión GTECH...")
    connection = DatabaseConnections.get_oracle_connection(DB_CONFIG_GTECH, silent)
    return connection

def get_hana_connection(silent=False):
    """Conexión específica para la base de datos HANA"""
    if not silent:
        print("📍 Probando conexión HANA...")
    connection = DatabaseConnections.get_hana_connection(DB_CONFIG_HANA, silent)
    return connection

def load_trafos_from_file(filepath='Trafos.txt'):
    """
    Carga la lista de trafos desde un archivo de texto.
    
    Args:
        filepath (str): Ruta al archivo de trafos
        
    Returns:
        tuple: (Lista de trafos, cadena formateada para SQL)
    """
    try:
        with open(filepath, 'r', encoding='utf-8') as file:
            trafos = [line.strip() for line in file if line.strip()]
        
        trafos_formatted = "'" + "','".join(trafos) + "'"
        print(f"📋 Cargados {len(trafos)} trafos desde {filepath}: {trafos}")
        return trafos, trafos_formatted
    
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo {filepath}")
        raise
    except Exception as e:
        print(f"❌ Error al leer archivo de trafos: {str(e)}")
        raise

def load_query_from_file(filepath, trafos_list):
    """
    Carga la consulta SQL desde un archivo y reemplaza los placeholders de trafos.
    
    Args:
        filepath (str): Ruta al archivo SQL
        trafos_list (str): Lista de trafos formateada para SQL
        
    Returns:
        str: Contenido del archivo SQL con los trafos incluidos
    """
    try:
        with open(filepath, 'r', encoding='utf-8') as file:
            query = file.read()
        
        # Contar los placeholders en la consulta
        import re
        placeholders = re.findall(r'\{(\d*)\}', query)
        num_placeholders = len(placeholders) if placeholders else query.count('{}')
        
        if num_placeholders > 1:
            query = query.format(*[trafos_list] * num_placeholders)
        else:
            query = query.format(trafos_list)
        
        return query
    except Exception as e:
        print(f"❌ Error al cargar consulta desde {filepath}: {str(e)}")
        raise

def fetch_data_with_progress(connection, query, batch_size=1000, db_type='oracle'):
    """
    Ejecuta la consulta SQL y devuelve un DataFrame con los resultados.
    
    Args:
        connection: Objeto de conexión a la base de datos
        query (str): Consulta SQL a ejecutar
        batch_size (int): Tamaño del lote para mostrar progreso
        db_type (str): Tipo de base de datos ('oracle' o 'hana')
        
    Returns:
        pd.DataFrame: DataFrame con los resultados
    """
    cursor = connection.cursor()
    try:
        cursor.execute(query)
    except Exception as e:
        print(f"❌ Error al ejecutar consulta: {str(e)}")
        cursor.close()
        return pd.DataFrame()
    
    if db_type.lower() == 'hana':
        columns = [col[0] for col in cursor.description] if cursor.description else []
    else:
        columns = [col[0] for col in cursor.description] if cursor.description else []
    
    data = []
    total_rows = 0

    print("📈 Procesando datos...")
    for row in cursor:
        data.append(row)
        total_rows += 1

        if total_rows % batch_size == 0:
            print(f"Procesados {total_rows} registros...")

    df = pd.DataFrame(data, columns=columns) if data else pd.DataFrame(columns=columns)
    print(f"✅ Total de registros procesados: {total_rows}")
    cursor.close()
    return df

def execute_ficha_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta Ficha en la base de datos SAC.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_sac_connection()
        _, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        return fetch_data_with_progress(connection, query, db_type='oracle')
    except Exception as e:
        print(f"❌ Error en consulta Ficha: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión SAC cerrada.")

def execute_luminarias_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta Luminarias en la base de datos GTECH.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_gtech_connection()
        _, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        return fetch_data_with_progress(connection, query, db_type='oracle')
    except Exception as e:
        print(f"❌ Error en consulta Luminarias: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión GTECH cerrada.")

def execute_redes_media_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta Redes Media en la base de datos GTECH.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_gtech_connection()
        _, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        return fetch_data_with_progress(connection, query, db_type='oracle')
    except Exception as e:
        print(f"❌ Error en consulta Redes Media: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión GTECH cerrada.")

def execute_balance_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta Balance en la base de datos HANA.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_hana_connection()
        _, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        return fetch_data_with_progress(connection, query, db_type='hana')
    except Exception as e:
        print(f"❌ Error en consulta Balance: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión HANA cerrada.")

def execute_rev_hana_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta Rev HANA en la base de datos HANA.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_hana_connection()
        _, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        return fetch_data_with_progress(connection, query, db_type='hana')
    except Exception as e:
        print(f"❌ Error en consulta Rev HANA: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión HANA cerrada.")

def execute_rcp_diag_query(query_file_path, trafos_file='Trafos.txt'):
    """
    Ejecuta consulta RCP_DIAG en la base de datos SAC.
    
    Args:
        query_file_path (str): Ruta al archivo de consulta
        trafos_file (str): Ruta al archivo de trafos
        
    Returns:
        pd.DataFrame: Resultados de la consulta
    """
    connection = None
    try:
        connection = get_sac_connection()
        trafos, trafos_list = load_trafos_from_file(trafos_file)
        query = load_query_from_file(query_file_path, trafos_list)
        df = fetch_data_with_progress(connection, query, db_type='oracle')
        if df.empty:
            print(f"⚠️ No se encontraron datos para RCP_DIAG con trafos: {trafos}")
        else:
            print(f"✅ RCP_DIAG devolvió {len(df)} registros")
        return df
    except Exception as e:
        print(f"❌ Error en consulta RCP_DIAG: {str(e)}")
        return pd.DataFrame()
    finally:
        if connection:
            connection.close()
            print("🔒 Conexión SAC cerrada.")

def test_database_connections():
    """
    Prueba todas las conexiones a las bases de datos.
    
    Returns:
        dict: Diccionario con el estado de cada conexión
    """
    connection_results = {
        'SAC': {'status': False, 'message': 'Error', 'symbol': '❌'},
        'HANA': {'status': False, 'message': 'Error', 'symbol': '❌'},
        'GTECH': {'status': False, 'message': 'Error', 'symbol': '❌'}
    }
    
    print("🔍 Probando conexiones a las bases de datos...\n")
    
    try:
        connection = get_sac_connection(silent=True)
        connection.close()
        connection_results['SAC'] = {
            'status': True, 
            'message': 'Conexión exitosa', 
            'symbol': '✅'
        }
        print("✅ SAC: Conexión exitosa")
    except Exception:
        print("❌ SAC: Error")
    
    try:
        connection = get_hana_connection(silent=True)
        connection.close()
        connection_results['HANA'] = {
            'status': True, 
            'message': 'Conexión exitosa', 
            'symbol': '✅'
        }
        print("✅ HANA: Conexión exitosa")
    except Exception:
        print("❌ HANA: Error")
    
    try:
        connection = get_gtech_connection(silent=True)
        connection.close()
        connection_results['GTECH'] = {
            'status': True, 
            'message': 'Conexión exitosa', 
            'symbol': '✅'
        }
        print("✅ GTECH: Conexión exitosa")
    except Exception:
        print("❌ GTECH: Error")
    
    return connection_results

def print_connection_summary(connection_results):
    """
    Muestra un resumen de las conexiones probadas.
    
    Args:
        connection_results (dict): Resultados de las pruebas de conexión
    """
    print("\n" + "="*50)
    print("📊 RESUMEN DE CONEXIONES")
    print("="*50)
    
    all_success = True
    for db_name, result in connection_results.items():
        print(f"{result['symbol']} {db_name}: {result['message']}")
        if not result['status']:
            all_success = False
    
    print("="*50)
    
    if all_success:
        print("🎉 ¡Todas las conexiones son exitosas!")
    else:
        print("⚠️ Hay problemas con algunas conexiones.")
    print("✅ Continuando con las consultas de las bases de datos disponibles...\n")
    
    return all_success

def execute_all_queries(trafos_file='Trafos.txt'):
    """
    Ejecuta todas las consultas después de verificar las conexiones.
    
    Args:
        trafos_file (str): Ruta al archivo de trafos
    
    Returns:
        dict: Diccionario con los DataFrames resultantes y estados de conexión
    """
    connection_results = test_database_connections()
    print_connection_summary(connection_results)
    
    results = {'connection_results': connection_results}
    
    try:
        print("\n🚀 Iniciando ejecución de consultas...\n")
        
        print("📋 Ejecutando consulta Ficha...")
        results['ficha'] = execute_ficha_query('queries/ficha.sql', trafos_file)
        print(f"✅ Ficha completada: {len(results['ficha'])} registros\n")
        
        print("💡 Ejecutando consulta Luminarias...")
        results['luminarias'] = execute_luminarias_query('queries/luminarias.sql', trafos_file)
        print(f"✅ Luminarias completada: {len(results['luminarias'])} registros\n")
        
        print("🌐 Ejecutando consulta Redes Media...")
        results['redes_media'] = execute_redes_media_query('queries/redes_media.sql', trafos_file)
        print(f"✅ Redes Media completada: {len(results['redes_media'])} registros\n")
        
        print("⚖️ Ejecutando consulta Balance...")
        results['balance'] = execute_balance_query('queries/balance.sql', trafos_file)
        print(f"✅ Balance completada: {len(results['balance'])} registros\n")
        
        print("🔄 Ejecutando consulta Rev HANA...")
        results['rev_hana'] = execute_rev_hana_query('queries/rev_hana.sql', trafos_file)
        print(f"✅ Rev HANA completada: {len(results['rev_hana'])} registros\n")
        
        print("📊 Ejecutando consulta RCP_DIAG...")
        results['rcp_diag'] = execute_rcp_diag_query('queries/RCP_DIAG.sql', trafos_file)
        print(f"✅ RCP_DIAG completada: {len(results['rcp_diag'])} registros\n")
        
        print("🎊 ¡Todas las consultas ejecutadas exitosamente!")
        
    except Exception as e:
        print(f"❌ Error durante la ejecución de consultas: {str(e)}")
        for key in ['ficha', 'luminarias', 'redes_media', 'balance', 'rev_hana', 'rcp_diag']:
            if key not in results:
                results[key] = pd.DataFrame()
    
    return results

def test_connections_only():
    """
    Función para probar solo las conexiones sin ejecutar consultas.
    """
    connection_results = test_database_connections()
    print_connection_summary(connection_results)
    return connection_results

if __name__ == "__main__":
    results = execute_all_queries()
    if results:
        print("\n📈 Resultados finales:")
        for query_name, df in results.items():
            if query_name != 'connection_results':
                print(f"  • {query_name.title()}: {len(df)} registros")
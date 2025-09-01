# config.py

DB_CONFIG_SAC = {
    'host': '10.1.4.39',
    'port': '1521',
    'sid': 'CENS01',
    'user': 'SQL_POWER_BI',
    'password': 'Sql_P0w3r_B1_Abr23'
}

DB_CONFIG_GTECH = {
    'host': 'CENS-TO11',
    'port': '1522',    
    'servicio': 'BRAE',
    'user': 'CIM',
    'password': 'AQX8Ezg*aS19N7Ix'
}

DB_CONFIG_HANA = {
    'host': 'EPM-PH05',
    'port': '30144',
    'user': 'JMOGOB',
    'password': 'cmnigHNDACP78?2'
}

# Mapeo de tipos de consulta a configuraciones
DB_MAPPING = {
    'ficha': DB_CONFIG_SAC,
    'luminarias': DB_CONFIG_GTECH,
    'redes_media': DB_CONFIG_GTECH,
    'balance': DB_CONFIG_HANA
}

# Configuración de Twilio (agregada)
TWILIO_ACCOUNT_SID = 'AC2707e8a2856894bbd079157dc4ddfe21'
TWILIO_AUTH_TOKEN = 'd09aa5ab3a9a517c2a7fe3cd4efef9c2'
TWILIO_PHONE_NUMBER = '+14155238886'  # Nota: El número proporcionado es +1 (415) 523-8886, que es +14155238886
import os
import tempfile
import sys
from flask import Flask, request
from twilio.rest import Client
from twilio.twiml.messaging_response import MessagingResponse
from config.database import TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN, TWILIO_PHONE_NUMBER
from Generador_Ficha import crear_reporte_excel
from Diagnostico import execute_all_queries

# Depuración: Imprimir información del entorno
print("Directorio de trabajo actual:", os.getcwd())
print("Ruta de Python:", sys.path)
print("Buscando Generador_Ficha.py en:", os.path.join(os.getcwd(), 'Generador_Ficha.py'))
if not os.path.exists(os.path.join(os.getcwd(), 'Generador_Ficha.py')):
    print("ERROR: ¡Generador_Ficha.py no encontrado en el directorio principal!")
    sys.exit(1)
else:
    print("Generador_Ficha.py encontrado.")
if not os.path.exists(os.path.join(os.getcwd(), 'Diagnostico.py')):
    print("ERROR: ¡Diagnostico.py no encontrado en el directorio principal!")
    sys.exit(1)
else:
    print("Diagnostico.py encontrado.")

app = Flask(__name__)

# Cliente de Twilio
client = Client(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN)

# Estado de conversación simple
conversation_state = {}
DEFAULT_TRAFOS_FILE = 'Trafos.txt'

def parse_trafos(message):
    """
    Parsea los trafos del mensaje: separados por comas, espacios o saltos de línea.
    """
    print(f"Procesando mensaje: {message}")
    trafos = []
    parts = message.replace(',', ' ').split()
    for part in parts:
        part = part.strip()
        if part:
            trafos.append(part)
    trafos = list(set(trafos))
    print(f"Trafos parseados: {trafos}")
    return trafos

def send_whatsapp_message(to, body):
    """
    Envía un mensaje de WhatsApp vía Twilio.
    """
    print(f"Enviando mensaje a {to}: {body}")
    client.messages.create(
        from_='whatsapp:' + TWILIO_PHONE_NUMBER,
        body=body,
        to=to
    )

@app.route('/whatsapp', methods=['POST'])
def whatsapp_webhook():
    print("Webhook recibido")
    from_number = request.values.get('From')
    body = request.values.get('Body', '').strip().lower()
    num_media = int(request.values.get('NumMedia', 0))
    print(f"Mensaje recibido de {from_number}: {body}, Media: {num_media}")

    resp = MessagingResponse()

    if num_media > 0:
        media_url = request.values.get('MediaUrl0')
        media_content_type = request.values.get('MediaContentType0')
        print(f"Media recibida: URL={media_url}, Tipo={media_content_type}")
        if 'audio' in media_content_type:
            transcribed_text = "Transcripción placeholder: supongamos que dijo 'trafo1 trafo2'"
            body = transcribed_text.lower()
            send_whatsapp_message(from_number, "Transcribí tu voz como: " + body + ". Procesando...")
        else:
            resp.message("Solo soporto mensajes de texto o voz por ahora.")
            print("Respuesta enviada: Solo soporto mensajes de texto o voz")
            return str(resp)

    if from_number not in conversation_state:
        conversation_state[from_number] = {'step': 'initial'}
        print(f"Nuevo estado para {from_number}: {conversation_state[from_number]}")

    state = conversation_state[from_number]

    if state['step'] == 'initial':
        resp.message("¡Hola! ¿Quieres usar el archivo Trafos.txt en el PC o proporcionar trafos por mensaje? Responde 'archivo' o 'mensaje'.")
        state['step'] = 'choose_method'
        print(f"Estado actualizado para {from_number}: {state}")
    elif state['step'] == 'choose_method':
        if 'archivo' in body:
            print(f"Opción seleccionada: archivo, verificando {DEFAULT_TRAFOS_FILE}")
            if os.path.exists(DEFAULT_TRAFOS_FILE):
                print("Ejecutando crear_reporte_excel con Trafos.txt")
                crear_reporte_excel(trafos_file=DEFAULT_TRAFOS_FILE)
                resp.message("Procesando con el archivo Trafos.txt. Reportes generados.")
                print("Respuesta enviada: Reportes generados con Trafos.txt")
            else:
                resp.message("El archivo Trafos.txt no existe. Envía trafos por mensaje.")
                state['step'] = 'provide_trafos'
                print("Respuesta enviada: Trafos.txt no existe")
        elif 'mensaje' in body or 'voz' in body:
            resp.message("Envía los trafos separados por comas o espacios (o por voz). Ej: trafo1, trafo2 trafo3")
            state['step'] = 'provide_trafos'
            print("Respuesta enviada: Pide trafos por mensaje")
        else:
            resp.message("No entendí. Responde 'archivo' o 'mensaje'.")
            print("Respuesta enviada: No entendí, responde 'archivo' o 'mensaje'")
    elif state['step'] == 'provide_trafos':
        trafos = parse_trafos(body)
        if trafos:
            print(f"Creando archivo temporal para trafos: {trafos}")
            with tempfile.NamedTemporaryFile(mode='w', delete=False, suffix='.txt') as temp_file:
                for trafo in trafos:
                    temp_file.write(trafo + '\n')
                temp_trafos_file = temp_file.name
            
            print(f"Ejecutando consultas para {temp_trafos_file}")
            results = execute_all_queries(temp_trafos_file)
            print(f"Generando reportes para {temp_trafos_file}")
            crear_reporte_excel(trafos_file=temp_trafos_file)
            
            os.unlink(temp_trafos_file)
            resp.message(f"Procesados {len(trafos)} trafos: {', '.join(trafos)}. Reportes generados en carpetas locales.")
            state['step'] = 'initial'
            print(f"Respuesta enviada: Procesados {len(trafos)} trafos")
        else:
            resp.message("No detecté trafos válidos. Intenta de nuevo.")
            print("Respuesta enviada: No detecté trafos válidos")

    return str(resp)

@app.route('/test', methods=['GET'])
def test_route():
    return "Ruta de prueba funcionando. Verifica la configuración del webhook."

if __name__ == '__main__':
    app.run(debug=True, port=5000)
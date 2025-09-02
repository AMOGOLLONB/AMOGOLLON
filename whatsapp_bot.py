from flask import Flask, request
import os
from config.database import TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN, TWILIO_PHONE_NUMBER

app = Flask(__name__)

@app.route('/whatsapp', methods=['POST'])
def whatsapp():
    from_number = request.values.get('From')
    body = request.values.get('Body', '').lower()
    print(f"Webhook recibido - De: {from_number}, Mensaje: {body}")
    if 'mensaje' in body:
        trafos = body.replace('mensaje', '').strip().split()
        return f"Procesados {len(trafos)} trafos: {', '.join(trafos)}. Reportes generados en carpetas locales."
    return "Mensaje no reconocido", 200

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
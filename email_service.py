"""
Servicio de envío real de alertas por correo electrónico (SMTP con TLS/SSL)
para el Sistema de Movilidad Académica UPIICSA - IPN.
Lee la configuración desde storage/smtp_config.json y realiza el envío de forma
asíncrona (en hilo en segundo plano) para no bloquear las respuestas HTTP.
"""

import json
import os
import smtplib
import threading
from datetime import datetime
from email.message import EmailMessage

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "storage")
SMTP_CONFIG_PATH = os.path.join(DATA_DIR, "smtp_config.json")
CORREOS_LOG_PATH = os.path.join(DATA_DIR, "alertas_correo.log")
_SMTP_LOCK = threading.Lock()


def cargar_config_smtp() -> dict:
    if not os.path.isfile(SMTP_CONFIG_PATH):
        return {}
    try:
        with open(SMTP_CONFIG_PATH, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def _log_correo(linea: str):
    os.makedirs(DATA_DIR, exist_ok=True)
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(CORREOS_LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"[{ahora}] {linea}\n")
    except Exception:
        pass


def enviar_correo_smtp_sync(correo_destino: str, asunto: str, cuerpo: str) -> tuple[bool, str]:
    """Envía un correo real vía SMTP (Gmail STARTTLS puerto 587 o SSL puerto 465)."""
    cfg = cargar_config_smtp()
    if not cfg.get("enabled"):
        return False, "SMTP deshabilitado en smtp_config.json"

    host = (cfg.get("smtp_host") or "smtp.gmail.com").strip()
    port = int(cfg.get("smtp_port") or 587)
    sender = (cfg.get("sender_email") or "").strip()
    sender_name = (cfg.get("sender_name") or "Coordinación de Movilidad Académica UPIICSA").strip()
    password = (cfg.get("app_password") or "").replace(" ", "").strip()

    if not sender or not password or not correo_destino or "@" not in correo_destino:
        return False, "Faltan datos de configuración SMTP (correo remitente o contraseña de aplicación)."

    # Omitir correos ficticios o de prueba sin dominio real si se configuró filtro opcional
    msg = EmailMessage()
    msg["Subject"] = f"[Movilidad UPIICSA] {asunto}"
    msg["From"] = f"{sender_name} <{sender}>"
    msg["To"] = correo_destino

    texto_plano = (
        f"Instituto Politécnico Nacional — UPIICSA\n"
        f"Coordinación de Movilidad Académica\n"
        f"--------------------------------------------------\n\n"
        f"{asunto}\n\n"
        f"{cuerpo}\n\n"
        f"--------------------------------------------------\n"
        f"Este es un mensaje automático generado por el Sistema de Movilidad Académica de la UPIICSA.\n"
    )
    msg.set_content(texto_plano)

    cuerpo_html = (cuerpo or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>")
    asunto_html = (asunto or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    html = f"""<!DOCTYPE html>
<html lang="es">
<body style="margin:0;padding:24px;background:#f4f7f5;font-family:Segoe UI,Arial,sans-serif;color:#14241b;">
  <div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #d7e3dc;">
    <div style="background:#006837;color:#ffffff;padding:20px 24px;border-bottom:4px solid #f2c200;">
      <div style="font-size:12px;text-transform:uppercase;letter-spacing:1px;color:#f2c200;font-weight:700;">
        Instituto Politécnico Nacional · UPIICSA
      </div>
      <div style="font-size:19px;font-weight:800;margin-top:4px;">
        Coordinación de Movilidad Académica
      </div>
    </div>
    <div style="padding:24px;">
      <h2 style="margin:0 0 12px 0;font-size:17px;color:#004222;">{asunto_html}</h2>
      <p style="margin:0 0 18px 0;font-size:14px;line-height:1.6;color:#2c3e35;">{cuerpo_html}</p>
      <div style="background:#fff9db;border:1px solid #f0d767;border-radius:6px;padding:10px 14px;font-size:12px;color:#5c4800;">
        Puedes consultar los detalles actualizados iniciando sesión en la aplicación web de Movilidad Académica UPIICSA.
      </div>
    </div>
    <div style="background:#002b16;color:#d7e3dc;padding:12px 24px;font-size:11px;text-align:center;">
      Coordinación de Movilidad Académica UPIICSA · PROMAI · PROMAN · PFL
    </div>
  </div>
</body>
</html>"""
    msg.add_alternative(html, subtype="html")

    try:
        with _SMTP_LOCK:
            if port == 465:
                with smtplib.SMTP_SSL(host, port, timeout=15) as server:
                    server.login(sender, password)
                    server.send_message(msg)
            else:
                with smtplib.SMTP(host, port, timeout=15) as server:
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                    server.login(sender, password)
                    server.send_message(msg)
        _log_correo(f"ENVIADO_SMTP_OK | PARA: {correo_destino} | ASUNTO: {asunto}")
        return True, "Correo enviado exitosamente."
    except Exception as exc:
        _log_correo(f"ERROR_SMTP | PARA: {correo_destino} | ASUNTO: {asunto} | ERROR: {exc}")
        return False, str(exc)


def enviar_correo_asincrono(correo_destino: str, asunto: str, cuerpo: str):
    """Lanza el envío real en un hilo aparte para no retrasar la respuesta al navegador."""
    t = threading.Thread(
        target=enviar_correo_smtp_sync,
        args=(correo_destino, asunto, cuerpo),
        daemon=True,
    )
    t.start()

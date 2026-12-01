"""
Controlador Principal MVC y Servidor HTTP Local — Sistema de Movilidad Académica UPIICSA.
Implementa los módulos del sistema:
  - Registro de cuenta (con distinción de promedio mínimo por carrera: Licenciatura 8.5, Ingeniería 8.0)
  - Consejos y Mapas Curriculares (con descarga del formato oficial FormatoTablaEquivalencias.xlsx)
  - Nominación (con los 4 documentos de nominación: Certificado de inglés, Certificado adicional de idioma opcional, Captura de formulario UPIICSA, Captura de formulario IPN, y tabla de equivalencias alineada con FormatoTablaEquivalencias.xlsx)
  - Inicio de sesión y cierre de sesión
  - Coordinación de Movilidad Académica (gestión de convocatorias con enlace oficial, revisión documental, estados con alerta al correo, avisos y respaldos)
  - Administración y Respaldos (gestión de cuentas, bitácora de trazabilidad con filtros y respaldos)
"""

import base64
import io
import json
import mimetypes
import os
import re
import secrets
import sys
import urllib.parse
import zipfile
from datetime import datetime, timedelta
from http import cookies
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from catalogos_curriculares import MAPAS_CURRICULARES
from database import (
    BACKUPS_DIR,
    BASE_DIR,
    DB_PATH,
    REPO_DOCS_DIR,
    crear_notificacion,
    ensure_directories,
    enviar_alerta_correo,
    get_connection,
    hash_password,
    init_db,
    obtener_promedio_minimo_carrera,
    registrar_trazabilidad,
    validar_complejidad_password,
    verify_password,
)
from excel_exporter import generar_xlsx_equivalencias, obtener_plantilla_oficial_bytes

PUBLIC_DIR = os.path.join(BASE_DIR, "public")
MAPAS_PDF_DIR = os.path.join(BASE_DIR, "mapascurriculares")
LOGO_DIR = os.path.join(BASE_DIR, "logoupiicsa")

MAX_UPLOAD_BYTES = 10 * 1024 * 1024  # 10 MB límite por archivo
ALLOWED_EXTENSIONS = {".pdf", ".xlsx", ".jpg", ".jpeg", ".png"}

# Almacén de sesiones en memoria del servidor
SESSIONS: dict[str, dict] = {}
SESSION_TTL_MINUTES = 120


def create_session(user_row: dict) -> str:
    token = secrets.token_urlsafe(32)
    SESSIONS[token] = {
        "id_usuario": user_row["id_usuario"],
        "username": user_row["username"],
        "rol": user_row["rol"],
        "nombre": user_row["nombre"],
        "apellidos": user_row["apellidos"],
        "expires_at": datetime.now() + timedelta(minutes=SESSION_TTL_MINUTES),
    }
    return token


def get_session(handler: BaseHTTPRequestHandler) -> dict | None:
    cookie_header = handler.headers.get("Cookie", "")
    token = None
    if cookie_header:
        c = cookies.SimpleCookie()
        try:
            c.load(cookie_header)
            if "upiicsa_session" in c:
                token = c["upiicsa_session"].value
        except Exception:
            pass
    if not token:
        auth_header = handler.headers.get("Authorization", "")
        if auth_header.startswith("Bearer "):
            token = auth_header[7:].strip()

    if not token or token not in SESSIONS:
        return None

    sess = SESSIONS[token]
    if datetime.now() > sess["expires_at"]:
        del SESSIONS[token]
        return None

    conn = get_connection()
    row = conn.execute("SELECT activo, rol, nombre, apellidos FROM USUARIO WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
    conn.close()
    if not row or not row["activo"]:
        SESSIONS.pop(token, None)
        return None

    sess["nombre"] = row["nombre"]
    sess["apellidos"] = row["apellidos"]
    sess["expires_at"] = datetime.now() + timedelta(minutes=SESSION_TTL_MINUTES)
    sess["token"] = token
    return sess


def destroy_session(handler: BaseHTTPRequestHandler):
    cookie_header = handler.headers.get("Cookie", "")
    if cookie_header:
        c = cookies.SimpleCookie()
        try:
            c.load(cookie_header)
            if "upiicsa_session" in c:
                SESSIONS.pop(c["upiicsa_session"].value, None)
        except Exception:
            pass


def generar_respaldo_zip(autor_username: str = "sistema") -> dict:
    ensure_directories()
    ahora_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"respaldo_movilidad_upiicsa_{ahora_str}.zip"
    filepath = os.path.join(BACKUPS_DIR, filename)

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(DB_PATH):
            zf.write(DB_PATH, arcname="base_de_datos/movilidad_upiicsa.db")
        if os.path.exists(REPO_DOCS_DIR):
            for fname in os.listdir(REPO_DOCS_DIR):
                full_p = os.path.join(REPO_DOCS_DIR, fname)
                if os.path.isfile(full_p):
                    zf.write(full_p, arcname=f"repositorio_expedientes/{fname}")
        meta = {
            "sistema": "Prototipo Web de Movilidad Académica UPIICSA - IPN",
            "fecha_generacion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "generado_por": autor_username,
        }
        zf.writestr("metadatos_respaldo.json", json.dumps(meta, indent=2, ensure_ascii=False))

    st = os.stat(filepath)
    return {
        "nombre": filename,
        "tamano_bytes": st.st_size,
        "fecha": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
    }


def ensure_initial_backup():
    ensure_directories()
    existing = [f for f in os.listdir(BACKUPS_DIR) if f.endswith(".zip")]
    if not existing:
        generar_respaldo_zip("admin")


class MovilidadRequestHandler(BaseHTTPRequestHandler):
    server_version = "MovilidadUPIICSA/1.0"

    def log_message(self, fmt, *args):
        sys.stdout.write(f"[{self.log_date_time_string()}] {fmt % args}\n")

    def _send_json(self, data: dict | list, status: int = 200, extra_headers: dict = None):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        self.send_header("X-Content-Type-Options", "nosniff")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, content: bytes, content_type: str, filename: str = None, inline: bool = False):
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("X-Content-Type-Options", "nosniff")
        if filename:
            disp = "inline" if inline else "attachment"
            self.send_header("Content-Disposition", f'{disp}; filename="{filename}"')
        self.end_headers()
        self.wfile.write(content)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    # ------------------------------------------------------------------
    # Enrutador HTTP GET
    # ------------------------------------------------------------------
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        try:
            if path == "/api/session":
                return self._handle_get_session()
            if path == "/api/public/initial":
                return self._handle_public_initial()
            if path == "/api/public/curriculares":
                return self._handle_get_curriculares(query)
            if path in ("/api/consejos/plantilla-equivalencias.xlsx", "/formatoExcel/FormatoTablaEquivalencias.xlsx"):
                return self._handle_download_blank_template()
            if path.startswith("/mapascurriculares/"):
                return self._serve_curriculum_pdf(path.replace("/mapascurriculares/", "", 1))
            if path == "/logoupiicsa/logoUPIICSA.jpeg":
                return self._serve_file(os.path.join(LOGO_DIR, "logoUPIICSA.jpeg"), "image/jpeg")

            if path == "/api/alumno/dashboard":
                return self._handle_alumno_dashboard()
            if path == "/api/notificaciones":
                return self._handle_get_notificaciones()
            if path == "/api/equivalencias/exportar.xlsx":
                return self._handle_export_equivalencias_xlsx(query)
            if path == "/api/documentos/ver":
                return self._handle_download_documento(query, inline=True)
            if path == "/api/documentos/descargar":
                return self._handle_download_documento(query, inline=False)

            if path == "/api/coordinacion/dashboard":
                return self._handle_coordinacion_dashboard()
            if path == "/api/coordinacion/expediente":
                return self._handle_coordinacion_expediente(query)
            if path == "/api/coordinacion/respaldo-postulacion.zip":
                return self._handle_coordinacion_zip_postulacion(query)

            if path == "/api/admin/dashboard":
                return self._handle_admin_dashboard()
            if path == "/api/admin/respaldos/descargar":
                return self._handle_admin_download_backup(query)

            return self._serve_public_static(path)
        except Exception as exc:
            sys.stderr.write(f"Error en GET {path}: {exc}\n")
            return self._send_json({"ok": False, "error": "Error interno del servidor al procesar la solicitud."}, 500)

    # ------------------------------------------------------------------
    # Enrutador HTTP POST
    # ------------------------------------------------------------------
    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/auth/validar-requisitos":
                return self._handle_validar_requisitos()
            if path == "/api/auth/registro":
                return self._handle_registro_alumno()

            if path == "/api/auth/login":
                return self._handle_login()
            if path == "/api/auth/logout":
                return self._handle_logout()

            if path == "/api/alumno/postular":
                return self._handle_iniciar_postulacion()
            if path == "/api/alumno/documento/cargar":
                return self._handle_cargar_documento()
            if path == "/api/alumno/enviar-nominacion":
                return self._handle_enviar_nominacion()
            if path == "/api/alumno/equivalencias/guardar":
                return self._handle_guardar_equivalencias()
            if path == "/api/notificaciones/marcar-leida":
                return self._handle_marcar_notificacion_leida()

            if path == "/api/coordinacion/revisar-documento":
                return self._handle_revisar_documento()
            if path == "/api/coordinacion/dictaminar-postulacion":
                return self._handle_dictaminar_postulacion()
            if path == "/api/coordinacion/convocatoria/guardar":
                return self._handle_guardar_convocatoria()
            if path == "/api/coordinacion/aviso/publicar":
                return self._handle_publicar_aviso()
            if path == "/api/coordinacion/aviso/estado":
                return self._handle_cambiar_estado_aviso()
            if path == "/api/coordinacion/recurso/guardar":
                return self._handle_guardar_recurso()
            if path == "/api/coordinacion/recurso/eliminar":
                return self._handle_eliminar_recurso()

            if path == "/api/admin/cuentas/crear-coordinador":
                return self._handle_admin_crear_coordinador()
            if path == "/api/admin/cuentas/cambiar-contrasena":
                return self._handle_admin_cambiar_contrasena()
            if path == "/api/admin/cuentas/cambiar-estado":
                return self._handle_admin_cambiar_estado_cuenta()
            if path == "/api/admin/respaldos/generar":
                return self._handle_admin_generar_respaldo()

            return self._send_json({"ok": False, "error": "Ruta no encontrada."}, 404)
        except Exception as exc:
            sys.stderr.write(f"Error en POST {path}: {exc}\n")
            return self._send_json({"ok": False, "error": f"Error al procesar la petición: {exc}"}, 500)

    # ==================================================================
    # Implementación de Controladores
    # ==================================================================

    def _handle_get_session(self):
        sess = get_session(self)
        if not sess:
            return self._send_json({"ok": True, "autenticado": False, "usuario": None})

        conn = get_connection()
        extra = {}
        if sess["rol"] == "alumno":
            al = conn.execute(
                "SELECT id_alumno, boleta, carrera, porcentaje_creditos, promedio, es_regular FROM ALUMNO WHERE id_usuario = ?",
                (sess["id_usuario"],),
            ).fetchone()
            if al:
                extra = dict(al)
                extra["promedio_minimo_carrera"] = obtener_promedio_minimo_carrera(al["carrera"])
        elif sess["rol"] == "coordinador":
            co = conn.execute(
                "SELECT id_coordinador, cargo FROM COORDINADOR WHERE id_usuario = ?",
                (sess["id_usuario"],),
            ).fetchone()
            if co:
                extra = dict(co)

        unread = conn.execute(
            "SELECT COUNT(*) FROM NOTIFICACION WHERE id_usuario = ? AND leida = 0",
            (sess["id_usuario"],),
        ).fetchone()[0]
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "autenticado": True,
                "usuario": {
                    "id_usuario": sess["id_usuario"],
                    "username": sess["username"],
                    "nombre": "" if sess["rol"] == "administrador" else sess["nombre"],
                    "apellidos": "" if sess["rol"] == "administrador" else sess["apellidos"],
                    "rol": sess["rol"],
                    "notificaciones_no_leidas": unread,
                    **extra,
                },
            }
        )

    def _handle_public_initial(self):
        conn = get_connection()
        modalidades = [dict(r) for r in conn.execute("SELECT * FROM MODALIDAD ORDER BY id_modalidad").fetchall()]
        convocatorias_rows = conn.execute(
            """
            SELECT c.*, m.clave AS modalidad_clave, m.nombre AS modalidad_nombre
            FROM CONVOCATORIA c
            JOIN MODALIDAD m ON m.id_modalidad = c.id_modalidad
            WHERE c.estado != 'borrador'
            ORDER BY c.id_convocatoria ASC
            """
        ).fetchall()

        convocatorias = []
        for c in convocatorias_rows:
            cd = dict(c)
            reqs = conn.execute(
                """
                SELECT cr.id_conv_req, cr.obligatorio, r.id_requisito, r.nombre, r.descripcion, r.formato_permitido
                FROM CONVOCATORIA_REQUISITO cr
                JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
                WHERE cr.id_convocatoria = ?
                ORDER BY cr.id_conv_req ASC
                """,
                (cd["id_convocatoria"],),
            ).fetchall()
            cd["requisitos"] = [dict(r) for r in reqs]
            convocatorias.append(cd)

        avisos = [
            dict(r)
            for r in conn.execute(
                """
                SELECT a.*, u.nombre || ' ' || u.apellidos AS autor
                FROM AVISO a
                JOIN COORDINADOR co ON co.id_coordinador = a.id_coordinador
                JOIN USUARIO u ON u.id_usuario = co.id_usuario
                WHERE a.vigente = 1
                ORDER BY a.id_aviso DESC
                """
            ).fetchall()
        ]

        recursos = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM RECURSO_APOYO ORDER BY id_recurso ASC"
            ).fetchall()
        ]
        conn.close()

        carreras_info = [
            {
                "carrera": k,
                "plan": v["plan"],
                "archivo_pdf": v["archivo_pdf"],
                "creditos_totales": v["creditos_totales"],
                "promedio_minimo": obtener_promedio_minimo_carrera(k),
                "total_materias_4_8": len(v["materias"]),
            }
            for k, v in MAPAS_CURRICULARES.items()
        ]

        return self._send_json(
            {
                "ok": True,
                "modalidades": modalidades,
                "convocatorias": convocatorias,
                "avisos": avisos,
                "recursos": recursos,
                "carreras": carreras_info,
            }
        )

    def _handle_get_curriculares(self, query: dict):
        carrera = (query.get("carrera") or [""])[0].strip()
        if carrera and carrera in MAPAS_CURRICULARES:
            return self._send_json({"ok": True, "carrera": carrera, "mapa": MAPAS_CURRICULARES[carrera]})
        return self._send_json({"ok": True, "mapas": MAPAS_CURRICULARES})

    def _handle_download_blank_template(self):
        """Devuelve el archivo oficial FormatoTablaEquivalencias.xlsx de la carpeta formatoExcel."""
        xlsx_bytes = obtener_plantilla_oficial_bytes()
        return self._send_bytes(
            xlsx_bytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename="FormatoTablaEquivalencias.xlsx",
        )

    # ------------------------------------------------------------------
    # Registro de Cuenta con Distinción de Promedio por Carrera y Validación de Convocatoria Activa
    # ------------------------------------------------------------------
    def _handle_validar_requisitos(self):
        """
        Evalúa convocatoria activa seleccionada, porcentaje de créditos (> 50%), situación académica (regular)
        y promedio mínimo por carrera:
          - Licenciatura: 8.5
          - Ingeniería: 8.0
        """
        data = self._read_json()
        try:
            creditos = float(data.get("porcentaje_creditos", 0))
        except Exception:
            creditos = 0.0
        es_regular = bool(data.get("es_regular", False))
        carrera = (data.get("carrera") or "").strip()
        try:
            promedio = float(data.get("promedio", 0))
        except Exception:
            promedio = 0.0
        id_convocatoria = int(data.get("id_convocatoria") or 0)

        promedio_min = obtener_promedio_minimo_carrera(carrera)
        tipo_carrera = "Licenciatura" if promedio_min == 8.5 else "Ingeniería"

        motivos_rechazo = []

        # Validar que la convocatoria elegida exista y se encuentre activa (abierta)
        conv_titulo = ""
        if id_convocatoria > 0:
            conn = get_connection()
            conv = conn.execute(
                "SELECT id_convocatoria, titulo, estado FROM CONVOCATORIA WHERE id_convocatoria = ?",
                (id_convocatoria,),
            ).fetchone()
            conn.close()
            if not conv or conv["estado"] != "abierta":
                motivos_rechazo.append("La convocatoria seleccionada no está disponible o no se encuentra activa en este momento.")
            else:
                conv_titulo = conv["titulo"]
        elif "id_convocatoria" in data:
            motivos_rechazo.append("La convocatoria seleccionada no está disponible. Debes elegir una convocatoria activa.")

        if not carrera or carrera not in MAPAS_CURRICULARES:
            motivos_rechazo.append("Debes seleccionar una carrera válida ofertada en la UPIICSA.")
        if creditos <= 50.0:
            motivos_rechazo.append(f"El porcentaje de créditos ({creditos:.1f}%) debe ser mayor al 50% de tu plan de estudios.")
        if not es_regular:
            motivos_rechazo.append("Es indispensable contar con situación académica REGULAR (sin adeudos de unidades de aprendizaje).")
        if promedio < promedio_min:
            motivos_rechazo.append(
                f"El promedio general ingresado ({promedio:.2f}) es inferior al mínimo requerido para {tipo_carrera} ({promedio_min:.1f} para {carrera})."
            )

        if motivos_rechazo:
            return self._send_json(
                {
                    "ok": True,
                    "autorizado": False,
                    "promedio_minimo": promedio_min,
                    "motivos": motivos_rechazo,
                    "mensaje": "No es posible continuar con el registro de cuenta debido a que no se cumplen los requisitos de elegibilidad o la convocatoria no está disponible.",
                }
            )

        msg = (
            f"Requisitos académicos validados correctamente para {carrera} "
            f"(promedio mínimo para {tipo_carrera}: {promedio_min:.1f}). Puedes continuar con el registro de tus datos personales."
        )
        return self._send_json(
            {
                "ok": True,
                "autorizado": True,
                "promedio_minimo": promedio_min,
                "mensaje": msg,
            }
        )

    def _handle_registro_alumno(self):
        data = self._read_json()
        try:
            creditos = float(data.get("porcentaje_creditos", 0))
            promedio = float(data.get("promedio", 0))
        except Exception:
            return self._send_json({"ok": False, "error": "Datos académicos numéricos inválidos."}, 400)

        es_regular = bool(data.get("es_regular", False))
        carrera = (data.get("carrera") or "").strip()
        id_convocatoria = int(data.get("id_convocatoria") or 0)
        promedio_min = obtener_promedio_minimo_carrera(carrera)

        if carrera not in MAPAS_CURRICULARES or creditos <= 50.0 or not es_regular or promedio < promedio_min:
            return self._send_json(
                {
                    "ok": False,
                    "error": f"No se cumplen los requisitos académicos mínimos (>50% créditos, alumno regular, promedio >= {promedio_min:.1f} para {carrera}).",
                },
                400,
            )

        nombre = (data.get("nombre") or "").strip()
        apellidos = (data.get("apellidos") or "").strip()
        boleta = (data.get("boleta") or "").strip()
        correo = (data.get("correo") or f"{boleta}@alumno.ipn.mx").strip().lower()
        password = data.get("contrasena") or ""

        errores = []
        if not nombre or len(nombre) < 2:
            errores.append("Ingresa tu(s) nombre(s).")
        if not apellidos or len(apellidos) < 2:
            errores.append("Ingresa tus apellidos.")
        if not re.match(r"^\d{8,12}$", boleta):
            errores.append("La boleta debe contener entre 8 y 12 dígitos numéricos (ej. 2022601234).")
        ok_pwd, msg_pwd = validar_complejidad_password(password)
        if not ok_pwd:
            errores.append(msg_pwd)

        if errores:
            return self._send_json({"ok": False, "error": " ".join(errores), "errores": errores}, 400)

        conn = get_connection()
        try:
            conv_row = None
            if id_convocatoria > 0:
                conv_row = conn.execute(
                    "SELECT * FROM CONVOCATORIA WHERE id_convocatoria = ?",
                    (id_convocatoria,),
                ).fetchone()
                if not conv_row or conv_row["estado"] != "abierta":
                    conn.close()
                    return self._send_json(
                        {"ok": False, "error": "La convocatoria seleccionada no está disponible o no se encuentra activa."},
                        400,
                    )
            elif "id_convocatoria" in data:
                conn.close()
                return self._send_json(
                    {"ok": False, "error": "La convocatoria seleccionada no está disponible. Debes elegir una convocatoria activa."},
                    400,
                )

            dup = conn.execute(
                "SELECT id_usuario FROM USUARIO WHERE username = ? OR correo = ?",
                (boleta, correo),
            ).fetchone()
            dup_bol = conn.execute("SELECT id_alumno FROM ALUMNO WHERE boleta = ?", (boleta,)).fetchone()
            if dup or dup_bol:
                conn.close()
                return self._send_json(
                    {"ok": False, "error": f"La boleta '{boleta}' o el correo ya se encuentran registrados en el sistema."},
                    409,
                )

            ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
                VALUES (?, ?, ?, ?, ?, 'alumno', 1, ?)
                """,
                (boleta, nombre, apellidos, correo, hash_password(password), ahora),
            )
            id_usuario = cur.lastrowid
            cur.execute(
                """
                INSERT INTO ALUMNO (id_usuario, boleta, carrera, porcentaje_creditos, promedio, es_regular)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (id_usuario, boleta, carrera, creditos, promedio, 1 if es_regular else 0),
            )
            id_alumno = cur.lastrowid

            # Si seleccionó convocatoria activa durante su registro, crear su postulación activa automáticamente
            if conv_row:
                cur.execute(
                    """
                    INSERT INTO POSTULACION (id_alumno, id_convocatoria, fecha_registro, estado_general, observacion_general, activa, enviada_revision)
                    VALUES (?, ?, ?, 'pendiente', 'Postulación iniciada al crear la cuenta. Carga tus documentos de nominación.', 1, 0)
                    """,
                    (id_alumno, conv_row["id_convocatoria"], ahora),
                )
                id_nom = cur.lastrowid
                cur.execute(
                    """
                    INSERT INTO PROPUESTA_EQUIVALENCIA (id_nominacion, institucion_destino, programa_destino, fecha_actualizacion)
                    VALUES (?, 'Por definir', 'Por definir', ?)
                    """,
                    (id_nom, ahora),
                )

            crear_notificacion(
                conn,
                id_usuario,
                "bienvenida",
                f"Bienvenido(a) {nombre} {apellidos} (Boleta {boleta}). Tu cuenta ha sido registrada exitosamente."
                + (f" Se inició tu nominación en '{conv_row['titulo']}'." if conv_row else ""),
            )
            registrar_trazabilidad(
                conn,
                id_usuario,
                "REGISTRO_CUENTA_ALUMNO",
                "ALUMNO",
                id_alumno,
                f"Registro de cuenta de alumno boleta {boleta} ({carrera}, créditos {creditos}%, promedio {promedio}).",
            )
            conn.commit()

            user_row = {
                "id_usuario": id_usuario,
                "username": boleta,
                "rol": "alumno",
                "nombre": nombre,
                "apellidos": apellidos,
            }
            token = create_session(user_row)
            conn.close()

            cookie_val = f"upiicsa_session={token}; Path=/; HttpOnly; SameSite=Lax"
            return self._send_json(
                {
                    "ok": True,
                    "mensaje": "Cuenta creada y confirmada exitosamente.",
                    "usuario": user_row,
                },
                201,
                extra_headers={"Set-Cookie": cookie_val},
            )
        except Exception as exc:
            conn.close()
            raise exc

    # ------------------------------------------------------------------
    # Inicio y Cierre de Sesión
    # ------------------------------------------------------------------
    def _handle_login(self):
        data = self._read_json()
        identificador = (data.get("usuario") or "").strip()
        password = data.get("contrasena") or ""

        if not identificador or not password:
            return self._send_json({"ok": False, "error": "Ingresa tu usuario (o número de boleta) y contraseña."}, 400)

        conn = get_connection()
        user = conn.execute(
            """
            SELECT * FROM USUARIO
            WHERE LOWER(username) = LOWER(?) OR LOWER(correo) = LOWER(?)
            """,
            (identificador, identificador),
        ).fetchone()

        generic_err = "Credenciales incorrectas o cuenta inactiva. Verifica tu usuario/boleta y contraseña."

        if not user:
            registrar_trazabilidad(conn, None, "LOGIN_FALLIDO", "USUARIO", None, f"Intento de inicio de sesión fallido para '{identificador}'.")
            conn.commit()
            conn.close()
            return self._send_json({"ok": False, "error": generic_err}, 401)

        if not user["activo"]:
            registrar_trazabilidad(conn, user["id_usuario"], "LOGIN_CUENTA_INACTIVA", "USUARIO", user["id_usuario"], f"Intento de acceso en cuenta desactivada '{user['username']}'.")
            conn.commit()
            conn.close()
            return self._send_json({"ok": False, "error": "Esta cuenta ha sido desactivada por el administrador del sistema."}, 403)

        if not verify_password(password, user["contrasena_hash"]):
            registrar_trazabilidad(conn, user["id_usuario"], "LOGIN_FALLIDO", "USUARIO", user["id_usuario"], f"Contraseña incorrecta para usuario '{user['username']}'.")
            conn.commit()
            conn.close()
            return self._send_json({"ok": False, "error": generic_err}, 401)

        registrar_trazabilidad(conn, user["id_usuario"], "INICIO_SESION", "USUARIO", user["id_usuario"], f"Inicio de sesión exitoso ({user['rol']}).")
        conn.commit()
        conn.close()

        token = create_session(dict(user))
        cookie_val = f"upiicsa_session={token}; Path=/; HttpOnly; SameSite=Lax"
        return self._send_json(
            {
                "ok": True,
                "mensaje": "Inicio de sesión exitoso.",
                "usuario": {
                    "id_usuario": user["id_usuario"],
                    "username": user["username"],
                    "nombre": "" if user["rol"] == "administrador" else user["nombre"],
                    "apellidos": "" if user["rol"] == "administrador" else user["apellidos"],
                    "rol": user["rol"],
                },
            },
            200,
            extra_headers={"Set-Cookie": cookie_val},
        )

    def _handle_logout(self):
        sess = get_session(self)
        if sess:
            conn = get_connection()
            registrar_trazabilidad(conn, sess["id_usuario"], "CIERRE_SESION", "USUARIO", sess["id_usuario"], "Cierre de sesión manual.")
            conn.commit()
            conn.close()
        destroy_session(self)
        cookie_val = "upiicsa_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax"
        return self._send_json({"ok": True, "mensaje": "Sesión cerrada correctamente."}, 200, extra_headers={"Set-Cookie": cookie_val})

    # ------------------------------------------------------------------
    # Nominación - Perfil Alumno
    # ------------------------------------------------------------------
    def _handle_alumno_dashboard(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "alumno":
            return self._send_json({"ok": False, "error": "Acceso restringido exclusivamente al perfil de Alumnado."}, 403)

        conn = get_connection()
        alumno = conn.execute(
            """
            SELECT a.*, u.nombre, u.apellidos, u.correo
            FROM ALUMNO a
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            WHERE a.id_usuario = ?
            """,
            (sess["id_usuario"],),
        ).fetchone()
        if not alumno:
            conn.close()
            return self._send_json({"ok": False, "error": "Registro de alumno no encontrado."}, 404)

        alumno_dict = dict(alumno)
        alumno_dict["promedio_minimo_carrera"] = obtener_promedio_minimo_carrera(alumno_dict["carrera"])

        postulaciones_rows = conn.execute(
            """
            SELECT p.*, c.titulo AS convocatoria_titulo, c.periodo, c.fecha_apertura, c.fecha_cierre,
                   c.promedio_minimo, c.creditos_minimos, c.enlace_convocatoria,
                   m.clave AS modalidad_clave, m.nombre AS modalidad_nombre
            FROM POSTULACION p
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            JOIN MODALIDAD m ON m.id_modalidad = c.id_modalidad
            WHERE p.id_alumno = ?
            ORDER BY p.activa DESC, p.id_nominacion DESC
            """,
            (alumno["id_alumno"],),
        ).fetchall()

        postulaciones = []
        for p in postulaciones_rows:
            pd = dict(p)
            reqs = conn.execute(
                """
                SELECT cr.id_conv_req, cr.obligatorio, r.id_requisito, r.nombre, r.descripcion, r.formato_permitido,
                       d.id_documento, d.nombre_original, d.estado_revision, d.observacion_rechazo, d.fecha_carga
                FROM CONVOCATORIA_REQUISITO cr
                JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
                LEFT JOIN DOCUMENTO_NOMINACION d ON d.id_conv_req = cr.id_conv_req AND d.id_nominacion = ?
                WHERE cr.id_convocatoria = ?
                ORDER BY cr.id_conv_req ASC
                """,
                (pd["id_nominacion"], pd["id_convocatoria"]),
            ).fetchall()
            checklist = []
            aceptados = 0
            cargados = 0
            rechazados = 0
            obligatorios_total = 0
            obligatorios_aceptados = 0
            for r in reqs:
                rd = dict(r)
                if rd["obligatorio"]:
                    obligatorios_total += 1
                if rd["id_documento"]:
                    cargados += 1
                    if rd["estado_revision"] == "aceptado":
                        aceptados += 1
                        if rd["obligatorio"]:
                            obligatorios_aceptados += 1
                    elif rd["estado_revision"] == "rechazado":
                        rechazados += 1
                else:
                    rd["estado_revision"] = "pendiente"
                checklist.append(rd)

            total_req = len(checklist)
            pd["checklist"] = checklist
            pd["resumen_checklist"] = {
                "total": total_req,
                "obligatorios_total": obligatorios_total,
                "cargados": cargados,
                "aceptados": aceptados,
                "rechazados": rechazados,
                "pendientes_carga": max(0, obligatorios_total - cargados),
                "todos_aceptados": obligatorios_total > 0 and obligatorios_aceptados >= obligatorios_total,
                "porcentaje_avance": round((min(aceptados, obligatorios_total) / obligatorios_total) * 100, 1) if obligatorios_total else 0.0,
            }

            prop = conn.execute(
                "SELECT * FROM PROPUESTA_EQUIVALENCIA WHERE id_nominacion = ?",
                (pd["id_nominacion"],),
            ).fetchone()
            if prop:
                prop_d = dict(prop)
                dets = conn.execute(
                    "SELECT * FROM DETALLE_EQUIVALENCIA WHERE id_propuesta = ? ORDER BY semestre_upiicsa ASC, id_detalle ASC",
                    (prop_d["id_propuesta"],),
                ).fetchall()
                prop_d["detalles"] = [dict(x) for x in dets]
                pd["propuesta_equivalencia"] = prop_d
            else:
                pd["propuesta_equivalencia"] = None

            postulaciones.append(pd)

        expediente_historico = [
            dict(d)
            for d in conn.execute(
                """
                SELECT d.id_documento, d.nombre_original, d.estado_revision, d.fecha_carga,
                       r.nombre AS requisito_nombre, c.titulo AS convocatoria_titulo
                FROM DOCUMENTO_NOMINACION d
                JOIN POSTULACION p ON p.id_nominacion = d.id_nominacion
                JOIN CONVOCATORIA_REQUISITO cr ON cr.id_conv_req = d.id_conv_req
                JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
                JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
                WHERE p.id_alumno = ?
                ORDER BY d.id_documento DESC
                """,
                (alumno["id_alumno"],),
            ).fetchall()
        ]

        notificaciones = [
            dict(n)
            for n in conn.execute(
                "SELECT * FROM NOTIFICACION WHERE id_usuario = ? ORDER BY id_notificacion DESC LIMIT 50",
                (sess["id_usuario"],),
            ).fetchall()
        ]
        conn.close()

        mapa_carrera = MAPAS_CURRICULARES.get(alumno_dict["carrera"], {"plan": "", "archivo_pdf": "", "materias": []})

        return self._send_json(
            {
                "ok": True,
                "alumno": alumno_dict,
                "postulaciones": postulaciones,
                "expediente_historico": expediente_historico,
                "notificaciones": notificaciones,
                "mapa_curricular": mapa_carrera,
            }
        )

    def _handle_iniciar_postulacion(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "alumno":
            return self._send_json({"ok": False, "error": "Debes iniciar sesión con una cuenta de alumno para postularte."}, 403)

        data = self._read_json()
        id_convocatoria = int(data.get("id_convocatoria") or 0)
        if not id_convocatoria:
            return self._send_json({"ok": False, "error": "Selecciona una convocatoria válida."}, 400)

        conn = get_connection()
        alumno = conn.execute("SELECT * FROM ALUMNO WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
        if not alumno:
            conn.close()
            return self._send_json({"ok": False, "error": "Perfil de alumno no localizado."}, 404)

        activa_row = conn.execute(
            """
            SELECT p.id_nominacion, c.titulo
            FROM POSTULACION p
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            WHERE p.id_alumno = ? AND p.activa = 1
            """,
            (alumno["id_alumno"],),
        ).fetchone()
        if activa_row:
            conn.close()
            return self._send_json(
                {
                    "ok": False,
                    "error": f"Ya cuentas con una postulación activa en '{activa_row['titulo']}' (Folio #{activa_row['id_nominacion']}). No es posible mantener más de una postulación activa simultáneamente.",
                },
                409,
            )

        conv = conn.execute("SELECT * FROM CONVOCATORIA WHERE id_convocatoria = ?", (id_convocatoria,)).fetchone()
        if not conv or conv["estado"] != "abierta":
            conn.close()
            return self._send_json(
                {"ok": False, "error": "La convocatoria seleccionada no está disponible porque no se encuentra activa en este momento."},
                400,
            )

        prom_min_carrera = obtener_promedio_minimo_carrera(alumno["carrera"])
        prom_req = max(float(conv["promedio_minimo"]), prom_min_carrera)
        if float(alumno["promedio"]) < prom_req:
            conn.close()
            return self._send_json(
                {
                    "ok": False,
                    "error": f"Tu promedio registrado ({alumno['promedio']}) es menor al promedio mínimo de {prom_req:.1f} requerido para {alumno['carrera']}.",
                },
                400,
            )

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO POSTULACION (id_alumno, id_convocatoria, fecha_registro, estado_general, observacion_general, activa, enviada_revision)
            VALUES (?, ?, ?, 'pendiente', 'Postulación iniciada. Carga los documentos de nominación requeridos en tu lista de verificación.', 1, 0)
            """,
            (alumno["id_alumno"], id_convocatoria, ahora),
        )
        id_nominacion = cur.lastrowid

        cur.execute(
            """
            INSERT INTO PROPUESTA_EQUIVALENCIA (id_nominacion, institucion_destino, programa_destino, fecha_actualizacion)
            VALUES (?, 'Por definir', 'Por definir', ?)
            """,
            (id_nominacion, ahora),
        )

        crear_notificacion(
            conn,
            sess["id_usuario"],
            "postulacion",
            f"Has iniciado tu postulación en '{conv['titulo']}' (Folio #{id_nominacion}). Revisa tu lista de documentos de nominación.",
        )
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "INICIO_POSTULACION",
            "POSTULACION",
            id_nominacion,
            f"Alumno boleta {alumno['boleta']} inició postulación en convocatoria ID {id_convocatoria}.",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "id_nominacion": id_nominacion,
                "mensaje": f"Postulación iniciada exitosamente en '{conv['titulo']}'. Ya puedes cargar tus documentos y estructurar tu tabla de equivalencias.",
            },
            201,
        )

    def _handle_cargar_documento(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "alumno":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_nominacion = int(data.get("id_nominacion") or 0)
        id_conv_req = int(data.get("id_conv_req") or 0)
        id_doc_reutilizar = int(data.get("id_documento_reutilizar") or 0)

        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.id_usuario, a.boleta
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post or post["id_usuario"] != sess["id_usuario"]:
            conn.close()
            return self._send_json({"ok": False, "error": "Acceso denegado al expediente solicitado."}, 403)

        req_info = conn.execute(
            """
            SELECT cr.id_conv_req, r.nombre AS requisito_nombre, r.formato_permitido
            FROM CONVOCATORIA_REQUISITO cr
            JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
            WHERE cr.id_conv_req = ? AND cr.id_convocatoria = ?
            """,
            (id_conv_req, post["id_convocatoria"]),
        ).fetchone()
        if not req_info:
            conn.close()
            return self._send_json({"ok": False, "error": "El requisito especificado no corresponde a la convocatoria."}, 400)

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if id_doc_reutilizar > 0:
            prev_doc = conn.execute(
                """
                SELECT d.*
                FROM DOCUMENTO_NOMINACION d
                JOIN POSTULACION p ON p.id_nominacion = d.id_nominacion
                WHERE d.id_documento = ? AND p.id_alumno = ?
                """,
                (id_doc_reutilizar, post["id_alumno"]),
            ).fetchone()
            if not prev_doc or not os.path.exists(prev_doc["ruta_segura"]):
                conn.close()
                return self._send_json({"ok": False, "error": "Documento previo no encontrado para reutilización."}, 404)

            ext = os.path.splitext(prev_doc["nombre_original"])[1].lower() or ".pdf"
            nuevo_uuid = f"{secrets.token_hex(16)}{ext}"
            nueva_ruta = os.path.join(REPO_DOCS_DIR, nuevo_uuid)
            with open(prev_doc["ruta_segura"], "rb") as src_f, open(nueva_ruta, "wb") as dst_f:
                dst_f.write(src_f.read())
            nombre_original = prev_doc["nombre_original"]
        else:
            nombre_original = os.path.basename((data.get("nombre_archivo") or "").strip())
            contenido_b64 = data.get("contenido_base64") or ""
            if not nombre_original or not contenido_b64:
                conn.close()
                return self._send_json({"ok": False, "error": "Debes seleccionar un archivo válido para cargar."}, 400)

            nombre_original = re.sub(r"[^\w.\- ()áéíóúÁÉÍÓÚñÑ]", "_", nombre_original)
            ext = os.path.splitext(nombre_original)[1].lower()
            fmt_upper = (req_info["formato_permitido"] or "PDF").upper()
            es_captura_form = "JPEG" in fmt_upper or "PNG" in fmt_upper or "CAPTURA" in req_info["requisito_nombre"].upper()

            if es_captura_form:
                allowed_req_exts = {".pdf", ".jpg", ".jpeg", ".png"}
                msg_ext = "Para las capturas de formulario solo se aceptan archivos en formato PDF, JPEG (.jpg/.jpeg) o PNG (.png)."
            else:
                allowed_req_exts = {".pdf", ".xlsx"}
                msg_ext = "Para este documento solo se aceptan archivos en formato PDF."

            if ext not in allowed_req_exts or ext not in ALLOWED_EXTENSIONS:
                conn.close()
                return self._send_json({"ok": False, "error": f"Extensión '{ext}' no permitida. {msg_ext}"}, 400)

            if "," in contenido_b64:
                contenido_b64 = contenido_b64.split(",", 1)[1]
            try:
                file_bytes = base64.b64decode(contenido_b64)
            except Exception:
                conn.close()
                return self._send_json({"ok": False, "error": "El contenido del archivo está corrupto."}, 400)

            if len(file_bytes) == 0:
                conn.close()
                return self._send_json({"ok": False, "error": "El archivo seleccionado está vacío."}, 400)
            if len(file_bytes) > MAX_UPLOAD_BYTES:
                conn.close()
                return self._send_json({"ok": False, "error": "El archivo excede el tamaño máximo permitido de 10 MB."}, 400)

            ensure_directories()
            nuevo_uuid = f"{secrets.token_hex(16)}{ext}"
            nueva_ruta = os.path.join(REPO_DOCS_DIR, nuevo_uuid)
            with open(nueva_ruta, "wb") as fh:
                fh.write(file_bytes)

        existente = conn.execute(
            "SELECT * FROM DOCUMENTO_NOMINACION WHERE id_nominacion = ? AND id_conv_req = ?",
            (id_nominacion, id_conv_req),
        ).fetchone()

        if existente:
            conn.execute(
                """
                UPDATE DOCUMENTO_NOMINACION
                SET nombre_original = ?, nombre_uuid = ?, ruta_segura = ?,
                    estado_revision = 'pendiente', observacion_rechazo = '', fecha_carga = ?
                WHERE id_documento = ?
                """,
                (nombre_original, nuevo_uuid, nueva_ruta, ahora, existente["id_documento"]),
            )
            id_doc = existente["id_documento"]
            accion = "CORRECCION_DOCUMENTO"
        else:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO DOCUMENTO_NOMINACION (id_nominacion, id_conv_req, nombre_original, nombre_uuid, ruta_segura, estado_revision, observacion_rechazo, fecha_carga)
                VALUES (?, ?, ?, ?, ?, 'pendiente', '', ?)
                """,
                (id_nominacion, id_conv_req, nombre_original, nuevo_uuid, nueva_ruta, ahora),
            )
            id_doc = cur.lastrowid
            accion = "CARGA_DOCUMENTO"

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            accion,
            "DOCUMENTO_NOMINACION",
            id_doc,
            f"Boleta {post['boleta']} cargó '{nombre_original}' para '{req_info['requisito_nombre']}'.",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "id_documento": id_doc,
                "mensaje": f"Archivo '{nombre_original}' cargado correctamente en estado 'Pendiente de revisión'.",
            }
        )

    def _handle_enviar_nominacion(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "alumno":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_nominacion = int(data.get("id_nominacion") or 0)

        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.id_usuario, a.boleta, c.titulo AS convocatoria_titulo
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post or post["id_usuario"] != sess["id_usuario"]:
            conn.close()
            return self._send_json({"ok": False, "error": "Acceso denegado."}, 403)

        oblig_reqs = conn.execute(
            "SELECT id_conv_req FROM CONVOCATORIA_REQUISITO WHERE id_convocatoria = ? AND obligatorio = 1",
            (post["id_convocatoria"],),
        ).fetchall()
        oblig_ids = {r["id_conv_req"] for r in oblig_reqs}

        docs = conn.execute(
            "SELECT id_conv_req, estado_revision FROM DOCUMENTO_NOMINACION WHERE id_nominacion = ?",
            (id_nominacion,),
        ).fetchall()
        cargados_oblig = {d["id_conv_req"] for d in docs if d["id_conv_req"] in oblig_ids}

        if len(cargados_oblig) < len(oblig_ids):
            conn.close()
            return self._send_json(
                {
                    "ok": False,
                    "error": f"Aún tienes documentos obligatorios pendientes por cargar ({len(cargados_oblig)} de {len(oblig_ids)} documentos obligatorios cargados). Sube todos los documentos obligatorios antes de enviar.",
                },
                400,
            )

        rechazados = sum(1 for d in docs if d["estado_revision"] == "rechazado")
        if rechazados > 0:
            conn.close()
            return self._send_json(
                {
                    "ok": False,
                    "error": f"Tienes {rechazados} documento(s) con estado 'Rechazado'. Corrige y vuelve a subir los archivos observados antes de enviar el registro.",
                },
                400,
            )

        conn.execute(
            "UPDATE POSTULACION SET enviada_revision = 1 WHERE id_nominacion = ?",
            (id_nominacion,),
        )
        crear_notificacion(
            conn,
            sess["id_usuario"],
            "envio_nominacion",
            f"Tu registro de nominación para '{post['convocatoria_titulo']}' (Folio #{id_nominacion}) fue enviado formalmente a la Coordinación de Movilidad Académica.",
        )
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "ENVIO_REGISTRO_NOMINACION",
            "POSTULACION",
            id_nominacion,
            f"Alumno boleta {post['boleta']} envió registro completo de nominación Folio #{id_nominacion}.",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "mensaje": "Registro de nominación enviado exitosamente a la Coordinación de Movilidad Académica.",
            }
        )

    def _handle_guardar_equivalencias(self):
        """
        Guarda la tabla de equivalencias conforme a la estructura de FormatoTablaEquivalencias.xlsx:
          - semestre_upiicsa (4° a 8°)
          - materia_upiicsa (ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA))
          - clave_destino (código en universidad destino)
          - materia_destino (Materias en Universidad Destino)
          - sugerencia_equivalencia (Sugerencia de Equivalencia)
        """
        sess = get_session(self)
        if not sess or sess["rol"] != "alumno":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_nominacion = int(data.get("id_nominacion") or 0)
        institucion_destino = (data.get("institucion_destino") or "").strip() or "Por definir"
        programa_destino = (data.get("programa_destino") or "").strip() or "Por definir"
        detalles = data.get("detalles") or []

        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.id_usuario, a.boleta, a.carrera
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post or post["id_usuario"] != sess["id_usuario"]:
            conn.close()
            return self._send_json({"ok": False, "error": "Acceso denegado al expediente."}, 403)

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        prop = conn.execute("SELECT id_propuesta FROM PROPUESTA_EQUIVALENCIA WHERE id_nominacion = ?", (id_nominacion,)).fetchone()
        cur = conn.cursor()
        if prop:
            id_propuesta = prop["id_propuesta"]
            cur.execute(
                """
                UPDATE PROPUESTA_EQUIVALENCIA
                SET institucion_destino = ?, programa_destino = ?, fecha_actualizacion = ?
                WHERE id_propuesta = ?
                """,
                (institucion_destino, programa_destino, ahora, id_propuesta),
            )
            cur.execute("DELETE FROM DETALLE_EQUIVALENCIA WHERE id_propuesta = ?", (id_propuesta,))
        else:
            cur.execute(
                """
                INSERT INTO PROPUESTA_EQUIVALENCIA (id_nominacion, institucion_destino, programa_destino, fecha_actualizacion)
                VALUES (?, ?, ?, ?)
                """,
                (id_nominacion, institucion_destino, programa_destino, ahora),
            )
            id_propuesta = cur.lastrowid

        mapa = MAPAS_CURRICULARES.get(post["carrera"], {"materias": []})
        materias_by_clave = {m["clave"]: m for m in mapa["materias"]}

        inserted = 0
        for item in detalles:
            clave_up = (item.get("clave_upiicsa") or "").strip()
            mat_up = (item.get("materia_upiicsa") or "").strip()
            cred_up = int(item.get("creditos_upiicsa") or 0)
            sem_up = int(item.get("semestre_upiicsa") or 7)
            if clave_up in materias_by_clave:
                mat_up = materias_by_clave[clave_up]["nombre"]
                cred_up = int(materias_by_clave[clave_up]["creditos"])
                sem_up = int(materias_by_clave[clave_up]["semestre"])

            clave_dest = (item.get("clave_destino") or "").strip() or "S/C"
            mat_dest = (item.get("materia_destino") or "").strip()
            sug_eq = (item.get("sugerencia_equivalencia") or item.get("observaciones") or mat_up).strip()
            enlace = (item.get("enlace_temario") or "").strip()

            if not mat_up and not mat_dest:
                continue

            cur.execute(
                """
                INSERT INTO DETALLE_EQUIVALENCIA (
                    id_propuesta, semestre_upiicsa, clave_upiicsa, materia_upiicsa, creditos_upiicsa,
                    clave_destino, materia_destino, sugerencia_equivalencia, enlace_temario, observaciones
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (id_propuesta, sem_up, clave_up or "UPIICSA", mat_up, cred_up, clave_dest, mat_dest, sug_eq, enlace, sug_eq),
            )
            inserted += 1

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "GUARDADO_PROPUESTA_EQUIVALENCIA",
            "PROPUESTA_EQUIVALENCIA",
            id_propuesta,
            f"Boleta {post['boleta']} actualizó tabla de equivalencias ({inserted} filas) para '{institucion_destino}'.",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "id_propuesta": id_propuesta,
                "materias_guardadas": inserted,
                "mensaje": f"Tabla de equivalencias guardada correctamente ({inserted} fila(s) registrada(s)).",
            }
        )

    def _handle_export_equivalencias_xlsx(self, query: dict):
        sess = get_session(self)
        if not sess:
            return self._send_json({"ok": False, "error": "Sesión requerida."}, 401)

        id_nominacion = int((query.get("id_nominacion") or ["0"])[0])
        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.id_usuario, a.boleta, a.carrera, u.nombre, u.apellidos
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post:
            conn.close()
            return self._send_json({"ok": False, "error": "Postulación no encontrada."}, 404)

        if sess["rol"] == "alumno" and post["id_usuario"] != sess["id_usuario"]:
            conn.close()
            return self._send_json({"ok": False, "error": "No tienes permiso para descargar la propuesta de otro alumno."}, 403)

        prop = conn.execute("SELECT * FROM PROPUESTA_EQUIVALENCIA WHERE id_nominacion = ?", (id_nominacion,)).fetchone()
        if prop:
            prop_d = dict(prop)
            detalles = [
                dict(x)
                for x in conn.execute(
                    "SELECT * FROM DETALLE_EQUIVALENCIA WHERE id_propuesta = ? ORDER BY semestre_upiicsa ASC, id_detalle ASC",
                    (prop["id_propuesta"],),
                ).fetchall()
            ]
        else:
            prop_d = {"institucion_destino": "Por definir", "programa_destino": "Por definir", "fecha_actualizacion": ""}
            detalles = []

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "EXPORTACION_EQUIVALENCIAS_EXCEL",
            "POSTULACION",
            id_nominacion,
            f"Descarga de archivo Excel de equivalencias de boleta {post['boleta']}.",
        )
        conn.commit()
        conn.close()

        xlsx_bytes = generar_xlsx_equivalencias(prop_d, detalles, dict(post))
        fname = f"FormatoTablaEquivalencias_{post['boleta']}.xlsx"
        return self._send_bytes(
            xlsx_bytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=fname,
        )

    def _handle_download_documento(self, query: dict, inline: bool = False):
        sess = get_session(self)
        if not sess:
            return self._send_json({"ok": False, "error": "Autenticación requerida."}, 401)

        id_documento = int((query.get("id_documento") or ["0"])[0])
        conn = get_connection()
        doc = conn.execute(
            """
            SELECT d.*, p.id_alumno, a.id_usuario, a.boleta
            FROM DOCUMENTO_NOMINACION d
            JOIN POSTULACION p ON p.id_nominacion = d.id_nominacion
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            WHERE d.id_documento = ?
            """,
            (id_documento,),
        ).fetchone()
        conn.close()

        if not doc:
            return self._send_json({"ok": False, "error": "Documento no encontrado."}, 404)

        if sess["rol"] == "alumno" and doc["id_usuario"] != sess["id_usuario"]:
            return self._send_json({"ok": False, "error": "Acceso denegado a documento ajeno."}, 403)

        ruta = doc["ruta_segura"]
        if not os.path.exists(ruta):
            return self._send_json({"ok": False, "error": "El archivo físico no se encontró en el repositorio local."}, 404)

        with open(ruta, "rb") as fh:
            content = fh.read()

        ctype, _ = mimetypes.guess_type(doc["nombre_original"])
        return self._send_bytes(content, ctype or "application/pdf", filename=doc["nombre_original"], inline=inline)

    def _handle_get_notificaciones(self):
        sess = get_session(self)
        if not sess:
            return self._send_json({"ok": False, "error": "No autenticado."}, 401)
        conn = get_connection()
        rows = [
            dict(r)
            for r in conn.execute(
                "SELECT * FROM NOTIFICACION WHERE id_usuario = ? ORDER BY id_notificacion DESC LIMIT 50",
                (sess["id_usuario"],),
            ).fetchall()
        ]
        conn.close()
        return self._send_json({"ok": True, "notificaciones": rows})

    def _handle_marcar_notificacion_leida(self):
        sess = get_session(self)
        if not sess:
            return self._send_json({"ok": False, "error": "No autenticado."}, 401)
        data = self._read_json()
        id_notificacion = data.get("id_notificacion")
        conn = get_connection()
        if id_notificacion == "todas":
            conn.execute("UPDATE NOTIFICACION SET leida = 1 WHERE id_usuario = ?", (sess["id_usuario"],))
        else:
            conn.execute(
                "UPDATE NOTIFICACION SET leida = 1 WHERE id_notificacion = ? AND id_usuario = ?",
                (int(id_notificacion or 0), sess["id_usuario"]),
            )
        conn.commit()
        conn.close()
        return self._send_json({"ok": True})

    # ------------------------------------------------------------------
    # Perfil Coordinación de Movilidad Académica
    # ------------------------------------------------------------------
    def _handle_coordinacion_dashboard(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "Acceso exclusivo para la Coordinación de Movilidad Académica."}, 403)

        conn = get_connection()
        postulaciones_rows = conn.execute(
            """
            SELECT p.*, a.boleta, a.carrera, a.porcentaje_creditos, a.promedio, a.es_regular,
                   u.nombre AS alumno_nombre, u.apellidos AS alumno_apellidos, u.correo AS alumno_correo,
                   c.titulo AS convocatoria_titulo, c.periodo, c.fecha_cierre,
                   m.clave AS modalidad_clave
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            JOIN MODALIDAD m ON m.id_modalidad = c.id_modalidad
            ORDER BY p.id_nominacion DESC
            """
        ).fetchall()

        postulaciones = []
        for p in postulaciones_rows:
            pd = dict(p)
            total_req = conn.execute(
                "SELECT COUNT(*) FROM CONVOCATORIA_REQUISITO WHERE id_convocatoria = ?",
                (pd["id_convocatoria"],),
            ).fetchone()[0]
            docs = conn.execute(
                "SELECT estado_revision FROM DOCUMENTO_NOMINACION WHERE id_nominacion = ?",
                (pd["id_nominacion"],),
            ).fetchall()
            pd["total_requisitos"] = total_req
            pd["docs_cargados"] = len(docs)
            pd["docs_aceptados"] = sum(1 for d in docs if d["estado_revision"] == "aceptado")
            pd["docs_rechazados"] = sum(1 for d in docs if d["estado_revision"] == "rechazado")
            pd["docs_pendientes_revision"] = sum(1 for d in docs if d["estado_revision"] == "pendiente")
            postulaciones.append(pd)

        convocatorias = []
        for c in conn.execute(
            """
            SELECT c.*, m.clave AS modalidad_clave, m.nombre AS modalidad_nombre
            FROM CONVOCATORIA c
            JOIN MODALIDAD m ON m.id_modalidad = c.id_modalidad
            ORDER BY c.id_convocatoria DESC
            """
        ).fetchall():
            cd = dict(c)
            cd["requisitos_ids"] = [
                r["id_requisito"]
                for r in conn.execute(
                    "SELECT id_requisito FROM CONVOCATORIA_REQUISITO WHERE id_convocatoria = ?",
                    (cd["id_convocatoria"],),
                ).fetchall()
            ]
            convocatorias.append(cd)

        catalogo_requisitos = [dict(r) for r in conn.execute("SELECT * FROM REQUISITO ORDER BY id_requisito ASC").fetchall()]
        avisos = [dict(a) for a in conn.execute("SELECT * FROM AVISO ORDER BY id_aviso DESC").fetchall()]
        recursos = [dict(r) for r in conn.execute("SELECT * FROM RECURSO_APOYO ORDER BY id_recurso ASC").fetchall()]
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "postulaciones": postulaciones,
                "convocatorias": convocatorias,
                "catalogo_requisitos": catalogo_requisitos,
                "avisos": avisos,
                "recursos": recursos,
            }
        )

    def _handle_coordinacion_expediente(self, query: dict):
        sess = get_session(self)
        if not sess or sess["rol"] not in ("coordinador", "administrador"):
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        id_nominacion = int((query.get("id_nominacion") or ["0"])[0])
        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.boleta, a.carrera, a.porcentaje_creditos, a.promedio, a.es_regular,
                   u.nombre AS alumno_nombre, u.apellidos AS alumno_apellidos, u.correo AS alumno_correo,
                   c.titulo AS convocatoria_titulo, c.periodo, c.fecha_apertura, c.fecha_cierre,
                   m.clave AS modalidad_clave, m.nombre AS modalidad_nombre
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            JOIN MODALIDAD m ON m.id_modalidad = c.id_modalidad
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post:
            conn.close()
            return self._send_json({"ok": False, "error": "Expediente no encontrado."}, 404)

        pd = dict(post)
        reqs = conn.execute(
            """
            SELECT cr.id_conv_req, cr.obligatorio, r.id_requisito, r.nombre, r.descripcion, r.formato_permitido,
                   d.id_documento, d.nombre_original, d.estado_revision, d.observacion_rechazo, d.fecha_carga
            FROM CONVOCATORIA_REQUISITO cr
            JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
            LEFT JOIN DOCUMENTO_NOMINACION d ON d.id_conv_req = cr.id_conv_req AND d.id_nominacion = ?
            WHERE cr.id_convocatoria = ?
            ORDER BY cr.id_conv_req ASC
            """,
            (id_nominacion, pd["id_convocatoria"]),
        ).fetchall()
        pd["checklist"] = [dict(r) for r in reqs]

        prop = conn.execute("SELECT * FROM PROPUESTA_EQUIVALENCIA WHERE id_nominacion = ?", (id_nominacion,)).fetchone()
        if prop:
            prop_d = dict(prop)
            prop_d["detalles"] = [
                dict(x)
                for x in conn.execute(
                    "SELECT * FROM DETALLE_EQUIVALENCIA WHERE id_propuesta = ? ORDER BY semestre_upiicsa ASC, id_detalle ASC",
                    (prop["id_propuesta"],),
                ).fetchall()
            ]
            pd["propuesta_equivalencia"] = prop_d
        else:
            pd["propuesta_equivalencia"] = None

        conn.close()
        return self._send_json({"ok": True, "expediente": pd})

    def _handle_revisar_documento(self):
        """
        Revisión documental y actualización de estados a pendiente, aceptado o rechazado,
        enviando alerta al correo del alumno y notificación interna.
        """
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "Solo la Coordinación de Movilidad puede dictaminar documentos."}, 403)

        data = self._read_json()
        id_documento = int(data.get("id_documento") or 0)
        nuevo_estado = (data.get("estado_revision") or "").strip().lower()
        observacion = (data.get("observacion_rechazo") or "").strip()

        if nuevo_estado not in ("pendiente", "aceptado", "rechazado"):
            return self._send_json({"ok": False, "error": "Estado inválido. Debe ser pendiente, aceptado o rechazado."}, 400)

        if nuevo_estado == "rechazado" and not observacion:
            return self._send_json({"ok": False, "error": "Al rechazar un documento es obligatorio indicar el motivo u observación para el alumno."}, 400)

        conn = get_connection()
        doc = conn.execute(
            """
            SELECT d.*, p.id_nominacion, a.id_usuario AS alumno_id_usuario, a.boleta,
                   u.correo AS alumno_correo, r.nombre AS requisito_nombre
            FROM DOCUMENTO_NOMINACION d
            JOIN POSTULACION p ON p.id_nominacion = d.id_nominacion
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            JOIN CONVOCATORIA_REQUISITO cr ON cr.id_conv_req = d.id_conv_req
            JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
            WHERE d.id_documento = ?
            """,
            (id_documento,),
        ).fetchone()
        if not doc:
            conn.close()
            return self._send_json({"ok": False, "error": "Documento no encontrado."}, 404)

        coord = conn.execute("SELECT id_coordinador FROM COORDINADOR WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
        id_coord = coord["id_coordinador"] if coord else None

        conn.execute(
            """
            UPDATE DOCUMENTO_NOMINACION
            SET estado_revision = ?, observacion_rechazo = ?
            WHERE id_documento = ?
            """,
            (nuevo_estado, observacion if nuevo_estado == "rechazado" else "", id_documento),
        )
        conn.execute(
            "UPDATE POSTULACION SET id_coordinador_revisor = ? WHERE id_nominacion = ?",
            (id_coord, doc["id_nominacion"]),
        )

        if nuevo_estado == "aceptado":
            msg_notif = f"Tu documento '{doc['requisito_nombre']}' ha sido ACEPTADO por la Coordinación de Movilidad Académica."
        elif nuevo_estado == "rechazado":
            msg_notif = f"Tu documento '{doc['requisito_nombre']}' fue RECHAZADO. Motivo: {observacion}"
        else:
            msg_notif = f"El estado de tu documento '{doc['requisito_nombre']}' fue actualizado a PENDIENTE."

        enviar_alerta_correo(
            conn,
            doc["alumno_id_usuario"],
            doc["alumno_correo"],
            f"Actualización de estado documental ({nuevo_estado.upper()})",
            msg_notif,
        )
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            f"REVISION_DOCUMENTO_{nuevo_estado.upper()}",
            "DOCUMENTO_NOMINACION",
            id_documento,
            f"Boleta {doc['boleta']} - '{doc['requisito_nombre']}' -> {nuevo_estado}. Alerta enviada a {doc['alumno_correo']}. {observacion}",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "mensaje": f"Estado del documento actualizado a '{nuevo_estado}' y alerta enviada al correo {doc['alumno_correo']}.",
            }
        )

    def _handle_dictaminar_postulacion(self):
        """
        Actualiza el estado general de la postulación (pendiente, aceptado, rechazado),
        y envía alerta al correo del alumno además de la notificación interna.
        """
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_nominacion = int(data.get("id_nominacion") or 0)
        estado_general = (data.get("estado_general") or "").strip().lower()
        observacion_general = (data.get("observacion_general") or "").strip()
        activa = 1 if data.get("activa", True) else 0

        if estado_general not in ("pendiente", "aceptado", "rechazado"):
            return self._send_json({"ok": False, "error": "El estado general debe ser pendiente, aceptado o rechazado."}, 400)

        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.id_usuario AS alumno_id_usuario, a.boleta, u.correo AS alumno_correo,
                   c.titulo AS convocatoria_titulo
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post:
            conn.close()
            return self._send_json({"ok": False, "error": "Postulación no encontrada."}, 404)

        coord = conn.execute("SELECT id_coordinador FROM COORDINADOR WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
        id_coord = coord["id_coordinador"] if coord else None

        conn.execute(
            """
            UPDATE POSTULACION
            SET estado_general = ?, observacion_general = ?, activa = ?, id_coordinador_revisor = ?
            WHERE id_nominacion = ?
            """,
            (estado_general, observacion_general, activa, id_coord, id_nominacion),
        )

        msg = f"El estado general de tu postulación a '{post['convocatoria_titulo']}' (Folio #{id_nominacion}) cambió a: {estado_general.upper()}."
        if observacion_general:
            msg += f" Observaciones: {observacion_general}"

        enviar_alerta_correo(
            conn,
            post["alumno_id_usuario"],
            post["alumno_correo"],
            f"Actualización de estado de nominación #{id_nominacion} ({estado_general.upper()})",
            msg,
        )
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            f"CAMBIO_ESTADO_POSTULACION_{estado_general.upper()}",
            "POSTULACION",
            id_nominacion,
            f"Boleta {post['boleta']} Folio #{id_nominacion} -> estado='{estado_general}', activa={activa}. Alerta enviada al correo {post['alumno_correo']}. Obs: {observacion_general}",
        )
        conn.commit()
        conn.close()

        return self._send_json(
            {
                "ok": True,
                "mensaje": f"Postulación #{id_nominacion} actualizada a '{estado_general}' y alerta enviada al correo {post['alumno_correo']}.",
            }
        )

    def _handle_guardar_convocatoria(self):
        """
        Registrar o actualizar convocatorias, modalidades, requisitos, fechas importantes y enlace a la convocatoria.
        Al cambiar o actualizar una convocatoria envía una alerta al correo de los alumnos activos.
        """
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_convocatoria = int(data.get("id_convocatoria") or 0)
        id_modalidad = int(data.get("id_modalidad") or 1)
        titulo = (data.get("titulo") or "").strip()
        periodo = (data.get("periodo") or "").strip()
        fecha_apertura = (data.get("fecha_apertura") or "").strip()
        fecha_cierre = (data.get("fecha_cierre") or "").strip()
        estado = (data.get("estado") or "abierta").strip().lower()
        descripcion = (data.get("descripcion") or "").strip()
        promedio_minimo = float(data.get("promedio_minimo") or 8.0)
        creditos_minimos = float(data.get("creditos_minimos") or 50.0)
        enlace_convocatoria = (data.get("enlace_convocatoria") or "").strip()
        requisitos_ids = data.get("requisitos_ids") or []

        if not titulo or not periodo or not fecha_apertura or not fecha_cierre:
            return self._send_json({"ok": False, "error": "Completa título, periodo y fechas de apertura y cierre."}, 400)
        if estado not in ("abierta", "cerrada", "borrador"):
            estado = "abierta"

        conn = get_connection()
        cur = conn.cursor()
        if id_convocatoria > 0:
            cur.execute(
                """
                UPDATE CONVOCATORIA
                SET id_modalidad = ?, titulo = ?, periodo = ?, fecha_apertura = ?, fecha_cierre = ?,
                    estado = ?, descripcion = ?, promedio_minimo = ?, creditos_minimos = ?, enlace_convocatoria = ?
                WHERE id_convocatoria = ?
                """,
                (
                    id_modalidad,
                    titulo,
                    periodo,
                    fecha_apertura,
                    fecha_cierre,
                    estado,
                    descripcion,
                    promedio_minimo,
                    creditos_minimos,
                    enlace_convocatoria,
                    id_convocatoria,
                ),
            )
            if requisitos_ids:
                existentes = {
                    r["id_requisito"]
                    for r in conn.execute("SELECT id_requisito FROM CONVOCATORIA_REQUISITO WHERE id_convocatoria = ?", (id_convocatoria,)).fetchall()
                }
                for rid in requisitos_ids:
                    if int(rid) not in existentes:
                        cur.execute(
                            "INSERT INTO CONVOCATORIA_REQUISITO (id_convocatoria, id_requisito, obligatorio) VALUES (?, ?, 1)",
                            (id_convocatoria, int(rid)),
                        )
            accion = "ACTUALIZACION_CONVOCATORIA"
            asunto_correo = f"Actualización de Convocatoria: {titulo}"
        else:
            cur.execute(
                """
                INSERT INTO CONVOCATORIA (id_modalidad, titulo, periodo, fecha_apertura, fecha_cierre, estado, descripcion, promedio_minimo, creditos_minimos, enlace_convocatoria)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    id_modalidad,
                    titulo,
                    periodo,
                    fecha_apertura,
                    fecha_cierre,
                    estado,
                    descripcion,
                    promedio_minimo,
                    creditos_minimos,
                    enlace_convocatoria,
                ),
            )
            id_convocatoria = cur.lastrowid
            if not requisitos_ids:
                requisitos_ids = [r["id_requisito"] for r in conn.execute("SELECT id_requisito, nombre FROM REQUISITO").fetchall()]
            for rid in requisitos_ids:
                r_row = conn.execute("SELECT nombre FROM REQUISITO WHERE id_requisito = ?", (int(rid),)).fetchone()
                oblig = 0 if (r_row and "opcional" in r_row["nombre"].lower()) else 1
                cur.execute(
                    "INSERT INTO CONVOCATORIA_REQUISITO (id_convocatoria, id_requisito, obligatorio) VALUES (?, ?, ?)",
                    (id_convocatoria, int(rid), oblig),
                )
            accion = "PUBLICACION_CONVOCATORIA"
            asunto_correo = f"Nueva Convocatoria Publicada: {titulo}"

        # Enviar alerta al correo a los alumnos activos cuando se cambia o actualiza una convocatoria
        alumnos_users = conn.execute("SELECT id_usuario, correo FROM USUARIO WHERE rol = 'alumno' AND activo = 1").fetchall()
        cuerpo_correo = (
            f"La Coordinación de Movilidad Académica ha actualizado la convocatoria '{titulo}' "
            f"(Periodo: {periodo}, Estado: {estado.upper()}, Cierre: {fecha_cierre})."
        )
        if enlace_convocatoria:
            cuerpo_correo += f" Enlace oficial: {enlace_convocatoria}"

        for au in alumnos_users:
            enviar_alerta_correo(conn, au["id_usuario"], au["correo"], asunto_correo, cuerpo_correo)

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            accion,
            "CONVOCATORIA",
            id_convocatoria,
            f"{titulo} ({periodo}) - Estado: {estado} - Alerta enviada al correo de {len(alumnos_users)} alumno(s).",
        )
        conn.commit()
        conn.close()
        return self._send_json(
            {
                "ok": True,
                "id_convocatoria": id_convocatoria,
                "mensaje": f"Convocatoria guardada correctamente y alerta enviada al correo de {len(alumnos_users)} alumno(s).",
            }
        )

    def _handle_publicar_aviso(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        titulo = (data.get("titulo") or "").strip()
        contenido = (data.get("contenido") or "").strip()
        if not titulo or not contenido:
            return self._send_json({"ok": False, "error": "Ingresa el título y el contenido del aviso."}, 400)

        conn = get_connection()
        coord = conn.execute("SELECT id_coordinador FROM COORDINADOR WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO AVISO (id_coordinador, titulo, contenido, fecha_publicacion, vigente) VALUES (?, ?, ?, ?, 1)",
            (coord["id_coordinador"], titulo, contenido, ahora),
        )
        id_aviso = cur.lastrowid

        alumnos_users = conn.execute("SELECT id_usuario, correo FROM USUARIO WHERE rol = 'alumno' AND activo = 1").fetchall()
        asunto_correo = f"Nuevo aviso de Coordinación: {titulo}"
        for au in alumnos_users:
            enviar_alerta_correo(conn, au["id_usuario"], au["correo"], asunto_correo, contenido)

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "PUBLICACION_AVISO",
            "AVISO",
            id_aviso,
            f"Aviso publicado: '{titulo}' - Alerta enviada al correo de {len(alumnos_users)} alumno(s).",
        )
        conn.commit()
        conn.close()
        return self._send_json(
            {
                "ok": True,
                "id_aviso": id_aviso,
                "mensaje": f"Aviso publicado y enviado al correo de {len(alumnos_users)} alumno(s) activo(s).",
            }
        )

    def _handle_cambiar_estado_aviso(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_aviso = int(data.get("id_aviso") or 0)
        vigente = 1 if data.get("vigente") else 0

        conn = get_connection()
        conn.execute("UPDATE AVISO SET vigente = ? WHERE id_aviso = ?", (vigente, id_aviso))
        registrar_trazabilidad(conn, sess["id_usuario"], "ACTUALIZACION_AVISO", "AVISO", id_aviso, f"Vigente={vigente}")
        conn.commit()
        conn.close()
        return self._send_json({"ok": True})

    def _handle_guardar_recurso(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_recurso = int(data.get("id_recurso") or 0)
        categoria = (data.get("categoria") or "faq").strip()
        titulo = (data.get("titulo") or "").strip()
        contenido = (data.get("contenido") or "").strip()
        url_oficial = (data.get("url_oficial") or "").strip()

        if categoria not in ("faq", "guia", "plan_estudio", "certificado_idioma") or not titulo:
            return self._send_json({"ok": False, "error": "Completa el título y el contenido."}, 400)

        conn = get_connection()
        coord = conn.execute("SELECT id_coordinador FROM COORDINADOR WHERE id_usuario = ?", (sess["id_usuario"],)).fetchone()
        cur = conn.cursor()
        if id_recurso > 0:
            cur.execute(
                """
                UPDATE RECURSO_APOYO
                SET categoria = ?, titulo = ?, contenido = ?, url_oficial = ?
                WHERE id_recurso = ?
                """,
                (categoria, titulo, contenido, url_oficial, id_recurso),
            )
            id_rec = id_recurso
            accion = "ACTUALIZACION_RECURSO_APOYO"
            msg = "Contenido actualizado correctamente."
        else:
            cur.execute(
                "INSERT INTO RECURSO_APOYO (id_coordinador, categoria, titulo, contenido, url_oficial) VALUES (?, ?, ?, ?, ?)",
                (coord["id_coordinador"], categoria, titulo, contenido, url_oficial),
            )
            id_rec = cur.lastrowid
            accion = "PUBLICACION_RECURSO_APOYO"
            msg = "Nuevo elemento agregado correctamente."

        registrar_trazabilidad(conn, sess["id_usuario"], accion, "RECURSO_APOYO", id_rec, f"[{categoria}] {titulo}")
        conn.commit()
        conn.close()
        return self._send_json({"ok": True, "id_recurso": id_rec, "mensaje": msg})

    def _handle_eliminar_recurso(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "coordinador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_recurso = int(data.get("id_recurso") or 0)
        if not id_recurso:
            return self._send_json({"ok": False, "error": "Identificador de recurso inválido."}, 400)

        conn = get_connection()
        rec = conn.execute("SELECT * FROM RECURSO_APOYO WHERE id_recurso = ?", (id_recurso,)).fetchone()
        if not rec:
            conn.close()
            return self._send_json({"ok": False, "error": "El elemento seleccionado no existe."}, 404)

        conn.execute("DELETE FROM RECURSO_APOYO WHERE id_recurso = ?", (id_recurso,))
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "ELIMINACION_RECURSO_APOYO",
            "RECURSO_APOYO",
            id_recurso,
            f"Eliminado [{rec['categoria']}]: {rec['titulo']}",
        )
        conn.commit()
        conn.close()
        tipo_label = "Paso de la guía" if rec["categoria"] == "guia" else "Pregunta frecuente (FAQ)"
        return self._send_json({"ok": True, "mensaje": f"{tipo_label} eliminado correctamente."})

    def _handle_coordinacion_zip_postulacion(self, query: dict):
        sess = get_session(self)
        if not sess or sess["rol"] not in ("coordinador", "administrador"):
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        id_nominacion = int((query.get("id_nominacion") or ["0"])[0])
        conn = get_connection()
        post = conn.execute(
            """
            SELECT p.*, a.boleta, a.carrera, u.nombre, u.apellidos, c.titulo AS convocatoria_titulo
            FROM POSTULACION p
            JOIN ALUMNO a ON a.id_alumno = p.id_alumno
            JOIN USUARIO u ON u.id_usuario = a.id_usuario
            JOIN CONVOCATORIA c ON c.id_convocatoria = p.id_convocatoria
            WHERE p.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchone()
        if not post:
            conn.close()
            return self._send_json({"ok": False, "error": "Postulación no encontrada."}, 404)

        docs = conn.execute(
            """
            SELECT d.*, r.nombre AS requisito_nombre
            FROM DOCUMENTO_NOMINACION d
            JOIN CONVOCATORIA_REQUISITO cr ON cr.id_conv_req = d.id_conv_req
            JOIN REQUISITO r ON r.id_requisito = cr.id_requisito
            WHERE d.id_nominacion = ?
            """,
            (id_nominacion,),
        ).fetchall()

        prop = conn.execute("SELECT * FROM PROPUESTA_EQUIVALENCIA WHERE id_nominacion = ?", (id_nominacion,)).fetchone()
        detalles = []
        if prop:
            detalles = [
                dict(x)
                for x in conn.execute("SELECT * FROM DETALLE_EQUIVALENCIA WHERE id_propuesta = ?", (prop["id_propuesta"],)).fetchall()
            ]

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "DESCARGA_RESPALDO_EXPEDIENTE",
            "POSTULACION",
            id_nominacion,
            f"Descarga de expediente completo ZIP de boleta {post['boleta']} (Folio #{id_nominacion}).",
        )
        conn.commit()
        conn.close()

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for d in docs:
                if os.path.exists(d["ruta_segura"]):
                    arc = f"documentos/{d['estado_revision'].upper()}_{d['nombre_original']}"
                    zf.write(d["ruta_segura"], arcname=arc)
            xlsx_bytes = generar_xlsx_equivalencias(dict(prop) if prop else {}, detalles, dict(post))
            zf.writestr(f"FormatoTablaEquivalencias_{post['boleta']}.xlsx", xlsx_bytes)

        zip_name = f"Expediente_Nominacion_{post['boleta']}_Folio{id_nominacion}.zip"
        return self._send_bytes(buf.getvalue(), "application/zip", filename=zip_name)

    # ------------------------------------------------------------------
    # Perfil Administrador
    # ------------------------------------------------------------------
    def _handle_admin_dashboard(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "Acceso exclusivo para el perfil de Administrador del Sistema."}, 403)

        ensure_initial_backup()
        conn = get_connection()
        usuarios = [
            dict(u)
            for u in conn.execute(
                """
                SELECT u.id_usuario, u.username, u.nombre, u.apellidos, u.correo, u.rol, u.activo, u.fecha_creacion,
                       a.boleta, a.carrera, co.cargo
                FROM USUARIO u
                LEFT JOIN ALUMNO a ON a.id_usuario = u.id_usuario
                LEFT JOIN COORDINADOR co ON co.id_usuario = u.id_usuario
                ORDER BY u.id_usuario ASC
                """
            ).fetchall()
        ]
        # Ocultar cualquier nombre en cuentas con rol administrador
        for u in usuarios:
            if u["rol"] == "administrador":
                u["nombre"] = ""
                u["apellidos"] = ""

        bitacora = [
            dict(b)
            for b in conn.execute(
                """
                SELECT t.*, u.username, u.rol
                FROM REGISTRO_TRAZABILIDAD t
                LEFT JOIN USUARIO u ON u.id_usuario = t.id_usuario
                ORDER BY t.id_registro DESC
                LIMIT 500
                """
            ).fetchall()
        ]
        conn.close()

        respaldos = []
        if os.path.exists(BACKUPS_DIR):
            for fname in sorted(os.listdir(BACKUPS_DIR), reverse=True):
                if fname.endswith(".zip"):
                    fpath = os.path.join(BACKUPS_DIR, fname)
                    st = os.stat(fpath)
                    respaldos.append(
                        {
                            "nombre": fname,
                            "tamano_bytes": st.st_size,
                            "fecha": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                            "ubicacion": "storage/respaldos/" + fname,
                        }
                    )

        return self._send_json(
            {
                "ok": True,
                "usuarios": usuarios,
                "bitacora": bitacora,
                "respaldos": respaldos,
            }
        )

    def _handle_admin_crear_coordinador(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        username = (data.get("usuario") or "").strip()
        password = data.get("contrasena") or ""
        nombre = (data.get("nombre") or "María Cristina").strip()
        apellidos = (data.get("apellidos") or "Ramos Altamirano").strip()
        cargo = (data.get("cargo") or "Coordinación de Movilidad Académica UPIICSA").strip()
        correo = (data.get("correo") or f"{username}@upiicsa.ipn.mx").strip().lower()

        if not username or len(username) < 3:
            return self._send_json({"ok": False, "error": "Ingresa un nombre de usuario válido (mínimo 3 caracteres)."}, 400)

        ok_pwd, msg_pwd = validar_complejidad_password(password)
        if not ok_pwd:
            return self._send_json({"ok": False, "error": f"Contraseña inválida: {msg_pwd}"}, 400)

        conn = get_connection()
        dup = conn.execute(
            "SELECT id_usuario FROM USUARIO WHERE LOWER(username) = LOWER(?) OR LOWER(correo) = LOWER(?)",
            (username, correo),
        ).fetchone()
        if dup:
            conn.close()
            return self._send_json({"ok": False, "error": "Usuario existente: el nombre de usuario o correo ya está registrado."}, 409)

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
            VALUES (?, ?, ?, ?, ?, 'coordinador', 1, ?)
            """,
            (username, nombre, apellidos, correo, hash_password(password), ahora),
        )
        id_new_user = cur.lastrowid
        cur.execute("INSERT INTO COORDINADOR (id_usuario, cargo) VALUES (?, ?)", (id_new_user, cargo))

        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "CREACION_CUENTA_COORDINADOR",
            "USUARIO",
            id_new_user,
            f"Administrador creó cuenta de coordinador '{username}' ({nombre} {apellidos}).",
        )
        conn.commit()
        conn.close()
        return self._send_json({"ok": True, "id_usuario": id_new_user, "mensaje": f"Cuenta de coordinador '{username}' creada exitosamente."}, 201)

    def _handle_admin_cambiar_contrasena(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        username = (data.get("usuario") or "").strip()
        nueva_password = data.get("nueva_contrasena") or ""

        if not username:
            return self._send_json({"ok": False, "error": "Ingresa o selecciona el usuario."}, 400)

        ok_pwd, msg_pwd = validar_complejidad_password(nueva_password)
        if not ok_pwd:
            return self._send_json({"ok": False, "error": f"Contraseña inválida: {msg_pwd}"}, 400)

        conn = get_connection()
        user = conn.execute("SELECT id_usuario, username FROM USUARIO WHERE LOWER(username) = LOWER(?)", (username,)).fetchone()
        if not user:
            conn.close()
            return self._send_json({"ok": False, "error": f"El usuario '{username}' no existe."}, 404)

        conn.execute(
            "UPDATE USUARIO SET contrasena_hash = ? WHERE id_usuario = ?",
            (hash_password(nueva_password), user["id_usuario"]),
        )
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "CAMBIO_CONTRASENA_ADMIN",
            "USUARIO",
            user["id_usuario"],
            f"Administrador actualizó la contraseña de la cuenta '{user['username']}'.",
        )
        conn.commit()
        conn.close()
        return self._send_json({"ok": True, "mensaje": f"Contraseña del usuario '{user['username']}' actualizada correctamente."})

    def _handle_admin_cambiar_estado_cuenta(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        data = self._read_json()
        id_usuario = int(data.get("id_usuario") or 0)
        activo = 1 if data.get("activo") else 0

        if id_usuario == sess["id_usuario"] and activo == 0:
            return self._send_json({"ok": False, "error": "No puedes desactivar tu propia cuenta de administrador en sesión."}, 400)

        conn = get_connection()
        user = conn.execute("SELECT id_usuario, username, rol FROM USUARIO WHERE id_usuario = ?", (id_usuario,)).fetchone()
        if not user:
            conn.close()
            return self._send_json({"ok": False, "error": "Usuario no encontrado."}, 404)

        conn.execute("UPDATE USUARIO SET activo = ? WHERE id_usuario = ?", (activo, id_usuario))
        accion = "ACTIVACION_CUENTA" if activo else "DESACTIVACION_CUENTA"
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            accion,
            "USUARIO",
            id_usuario,
            f"Cuenta '{user['username']}' ({user['rol']}) -> estado={'Activa' if activo else 'Inactiva'}.",
        )
        conn.commit()
        conn.close()
        return self._send_json(
            {
                "ok": True,
                "mensaje": f"La cuenta '{user['username']}' ha sido {'reactivada' if activo else 'desactivada'} correctamente.",
            }
        )

    def _handle_admin_generar_respaldo(self):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        info = generar_respaldo_zip(sess["username"])
        conn = get_connection()
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "GENERACION_RESPALDO_SISTEMA",
            "RESPALDO",
            None,
            f"Respaldo generado: {info['nombre']} ({info['tamano_bytes']} bytes).",
        )
        conn.commit()
        conn.close()
        return self._send_json({"ok": True, "respaldo": info, "mensaje": f"Respaldo '{info['nombre']}' generado correctamente."})

    def _handle_admin_download_backup(self, query: dict):
        sess = get_session(self)
        if not sess or sess["rol"] != "administrador":
            return self._send_json({"ok": False, "error": "No autorizado."}, 403)

        nombre = os.path.basename((query.get("archivo") or [""])[0])
        if not nombre or not nombre.endswith(".zip"):
            return self._send_json({"ok": False, "error": "Falla en la descarga: nombre de respaldo inválido."}, 400)

        filepath = os.path.join(BACKUPS_DIR, nombre)
        if not os.path.exists(filepath):
            return self._send_json({"ok": False, "error": "Falla en la descarga: el archivo de respaldo seleccionado no se encuentra disponible."}, 404)

        conn = get_connection()
        registrar_trazabilidad(
            conn,
            sess["id_usuario"],
            "DESCARGA_RESPALDO_SISTEMA",
            "RESPALDO",
            None,
            f"Administrador descargó respaldo '{nombre}'.",
        )
        conn.commit()
        conn.close()

        with open(filepath, "rb") as fh:
            data = fh.read()
        return self._send_bytes(data, "application/zip", filename=nombre)

    def _serve_curriculum_pdf(self, filename: str):
        safe_name = os.path.basename(urllib.parse.unquote(filename))
        full_path = os.path.join(MAPAS_PDF_DIR, safe_name)
        if not os.path.isfile(full_path):
            return self._send_json({"ok": False, "error": "Mapa curricular PDF no encontrado."}, 404)
        return self._serve_file(full_path, "application/pdf")

    def _serve_public_static(self, path: str):
        if path in ("/", "/index.html"):
            target = os.path.join(PUBLIC_DIR, "index.html")
        else:
            rel = path.lstrip("/")
            target = os.path.abspath(os.path.join(PUBLIC_DIR, rel))
            if not target.startswith(os.path.abspath(PUBLIC_DIR)):
                return self._send_json({"ok": False, "error": "Ruta inválida."}, 403)

        if not os.path.isfile(target):
            target = os.path.join(PUBLIC_DIR, "index.html")

        ctype, _ = mimetypes.guess_type(target)
        return self._serve_file(target, ctype or "text/html; charset=utf-8")

    def _serve_file(self, full_path: str, content_type: str):
        with open(full_path, "rb") as fh:
            content = fh.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(content)


def run_server(port: int = 8080):
    init_db()
    ensure_initial_backup()
    server = ThreadingHTTPServer(("127.0.0.1", port), MovilidadRequestHandler)
    print(f"Servidor MVC Movilidad Académica UPIICSA ejecutándose en http://127.0.0.1:{port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    p = int(sys.argv[1]) if len(sys.argv) > 1 else 8080
    run_server(p)

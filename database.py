"""
Capa de persistencia relacional y seguridad criptográfica (SQLite3 + consultas parametrizadas).
Implementa las entidades del Diagrama Entidad-Relación y de Base de Datos (Figuras 4.23 y 4.24).
Incluye:
  - Distinción de promedio mínimo por carrera: Licenciatura 8.5, Ingeniería 8.0
  - Documentos de nominación solicitados al alumno:
      1. Certificado de inglés
      2. Certificado adicional de idioma (opcional)
      3. Captura de formulario UPIICSA
      4. Captura de formulario IPN
  - Enlaces a las convocatorias configurables desde el perfil de Coordinación
  - Coordinadora titular: María Cristina Ramos Altamirano
  - Administrador sin nombre personal expuesto
"""

import hashlib
import hmac
import os
import secrets
import sqlite3
from datetime import datetime

from email_service import enviar_correo_asincrono

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "storage")
DB_PATH = os.path.join(DATA_DIR, "movilidad_upiicsa.db")
REPO_DOCS_DIR = os.path.join(DATA_DIR, "repositorio_expedientes")
BACKUPS_DIR = os.path.join(DATA_DIR, "respaldos")
CORREOS_LOG_PATH = os.path.join(DATA_DIR, "alertas_correo.log")


def ensure_directories():
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(REPO_DOCS_DIR, exist_ok=True)
    os.makedirs(BACKUPS_DIR, exist_ok=True)


def obtener_promedio_minimo_carrera(carrera: str) -> float:
    """
    Distinción de promedio mínimo por tipo de programa académico en UPIICSA:
      - Licenciatura (Licenciatura en Ciencias de la Informática, Licenciatura en Administración Industrial): 8.5
      - Ingeniería (Ingeniería en Informática, Ingeniería Industrial, Ingeniería en Transporte, Ingeniería Ferroviaria): 8.0
    """
    c = (carrera or "").strip().lower()
    if "licenciatura" in c:
        return 8.5
    return 8.0


def hash_password(password: str, salt: str = None) -> str:
    """Hash criptográfico lento con salt integrado (PBKDF2-HMAC-SHA256, 120,000 iteraciones)."""
    if not salt:
        salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000)
    return f"pbkdf2_sha256$120000${salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algo, iters, salt, h = stored_hash.split("$")
        dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), int(iters))
        return hmac.compare_digest(dk.hex(), h)
    except Exception:
        return False


def validar_complejidad_password(password: str) -> tuple[bool, str]:
    """Política mínima de complejidad: mínimo 8 caracteres combinando letras y números."""
    if not password or len(password) < 8:
        return False, "La contraseña debe tener una longitud mínima de 8 caracteres."
    has_alpha = any(c.isalpha() for c in password)
    has_digit = any(c.isdigit() for c in password)
    if not (has_alpha and has_digit):
        return False, "La contraseña debe combinar letras y números."
    return True, "OK"


def get_connection() -> sqlite3.Connection:
    ensure_directories()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def registrar_trazabilidad(conn: sqlite3.Connection, id_usuario: int, accion: str, entidad_afectada: str, id_entidad: int = None, detalle: str = ""):
    """Conserva un registro inmutable de eventos relevantes (solo lectura desde la aplicación)."""
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute(
        """
        INSERT INTO REGISTRO_TRAZABILIDAD (id_usuario, accion, entidad_afectada, id_entidad, detalle, fecha_hora)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (id_usuario, accion, entidad_afectada, id_entidad, detalle, ahora),
    )


def crear_notificacion(conn: sqlite3.Connection, id_usuario: int, tipo: str, mensaje: str):
    """Notificación interna dentro de la aplicación."""
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute(
        """
        INSERT INTO NOTIFICACION (id_usuario, tipo, mensaje, leida, fecha_envio)
        VALUES (?, ?, ?, 0, ?)
        """,
        (id_usuario, tipo, mensaje, ahora),
    )


def enviar_alerta_correo(conn: sqlite3.Connection, id_usuario: int, correo_destino: str, asunto: str, cuerpo: str):
    """
    Envía alerta real al correo del alumno vía SMTP (en segundo plano) y genera
    la notificación interna cuando se cambia o actualiza una convocatoria o el estado del trámite.
    """
    ensure_directories()
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    mensaje_completo = f"[Alerta enviada al correo {correo_destino}] {asunto}: {cuerpo}"
    crear_notificacion(conn, id_usuario, "alerta_correo", mensaje_completo)
    try:
        with open(CORREOS_LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"[{ahora}] PARA: {correo_destino} | ASUNTO: {asunto} | MENSAJE: {cuerpo}\n")
    except Exception:
        pass
    enviar_correo_asincrono(correo_destino, asunto, cuerpo)


DOCUMENTOS_NOMINACION_OFICIALES = [
    (
        "Certificado de inglés",
        "Comprobante o constancia vigente que acredite el nivel de idioma inglés requerido por la convocatoria (CENLEX, DFLE, TOEFL, IELTS o equivalente).",
        "PDF",
        1,
    ),
    (
        "Certificado adicional de idioma (opcional)",
        "Comprobante o certificado de un tercer idioma en caso de que la institución de destino lo solicite (opcional).",
        "PDF",
        0,
    ),
    (
        "Captura de formulario UPIICSA",
        "Comprobante o captura en formato PDF, JPEG o PNG del registro completado en el formulario interno de movilidad de la UPIICSA.",
        "PDF, JPEG, PNG",
        1,
    ),
    (
        "Captura de formulario IPN",
        "Comprobante o captura en formato PDF, JPEG o PNG del registro completado en el formulario institucional del IPN (DRI / COFAA).",
        "PDF, JPEG, PNG",
        1,
    ),
]


def init_db():
    conn = get_connection()
    cur = conn.cursor()

    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS USUARIO (
            id_usuario INTEGER PRIMARY KEY AUTOINCREMENT,
            username VARCHAR(60) UNIQUE NOT NULL,
            nombre VARCHAR(80) NOT NULL,
            apellidos VARCHAR(100) NOT NULL,
            correo VARCHAR(150) UNIQUE NOT NULL,
            contrasena_hash VARCHAR(255) NOT NULL,
            rol VARCHAR(20) NOT NULL CHECK (rol IN ('alumno', 'coordinador', 'administrador')),
            activo BOOLEAN NOT NULL DEFAULT 1,
            fecha_creacion TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS ALUMNO (
            id_alumno INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER UNIQUE NOT NULL,
            boleta VARCHAR(15) UNIQUE NOT NULL,
            carrera VARCHAR(100) NOT NULL,
            porcentaje_creditos NUMERIC(5,2) NOT NULL,
            promedio NUMERIC(4,2) NOT NULL,
            es_regular BOOLEAN NOT NULL,
            FOREIGN KEY (id_usuario) REFERENCES USUARIO(id_usuario)
        );

        CREATE TABLE IF NOT EXISTS COORDINADOR (
            id_coordinador INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER UNIQUE NOT NULL,
            cargo VARCHAR(100) NOT NULL,
            FOREIGN KEY (id_usuario) REFERENCES USUARIO(id_usuario)
        );

        CREATE TABLE IF NOT EXISTS ADMINISTRADOR (
            id_administrador INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER UNIQUE NOT NULL,
            FOREIGN KEY (id_usuario) REFERENCES USUARIO(id_usuario)
        );

        CREATE TABLE IF NOT EXISTS MODALIDAD (
            id_modalidad INTEGER PRIMARY KEY AUTOINCREMENT,
            clave VARCHAR(20) UNIQUE NOT NULL CHECK (clave IN ('PROMAI', 'PROMAN', 'PFL')),
            nombre VARCHAR(100) NOT NULL,
            descripcion TEXT
        );

        CREATE TABLE IF NOT EXISTS CONVOCATORIA (
            id_convocatoria INTEGER PRIMARY KEY AUTOINCREMENT,
            id_modalidad INTEGER NOT NULL,
            titulo VARCHAR(150) NOT NULL,
            periodo VARCHAR(30) NOT NULL,
            fecha_apertura DATE NOT NULL,
            fecha_cierre DATE NOT NULL,
            estado VARCHAR(20) NOT NULL CHECK (estado IN ('abierta', 'cerrada', 'borrador')),
            descripcion TEXT,
            promedio_minimo NUMERIC(4,2) NOT NULL DEFAULT 8.0,
            creditos_minimos NUMERIC(5,2) NOT NULL DEFAULT 50.0,
            enlace_convocatoria VARCHAR(500) DEFAULT '',
            FOREIGN KEY (id_modalidad) REFERENCES MODALIDAD(id_modalidad)
        );

        CREATE TABLE IF NOT EXISTS REQUISITO (
            id_requisito INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre VARCHAR(120) NOT NULL,
            descripcion TEXT,
            formato_permitido VARCHAR(50) NOT NULL DEFAULT 'PDF'
        );

        CREATE TABLE IF NOT EXISTS CONVOCATORIA_REQUISITO (
            id_conv_req INTEGER PRIMARY KEY AUTOINCREMENT,
            id_convocatoria INTEGER NOT NULL,
            id_requisito INTEGER NOT NULL,
            obligatorio BOOLEAN NOT NULL DEFAULT 1,
            FOREIGN KEY (id_convocatoria) REFERENCES CONVOCATORIA(id_convocatoria) ON DELETE CASCADE,
            FOREIGN KEY (id_requisito) REFERENCES REQUISITO(id_requisito)
        );

        CREATE TABLE IF NOT EXISTS POSTULACION (
            id_nominacion INTEGER PRIMARY KEY AUTOINCREMENT,
            id_alumno INTEGER NOT NULL,
            id_convocatoria INTEGER NOT NULL,
            id_coordinador_revisor INTEGER,
            fecha_registro TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            estado_general VARCHAR(20) NOT NULL DEFAULT 'pendiente' CHECK (estado_general IN ('pendiente', 'aceptado', 'rechazado')),
            observacion_general TEXT,
            activa BOOLEAN NOT NULL DEFAULT 1,
            enviada_revision BOOLEAN NOT NULL DEFAULT 0,
            FOREIGN KEY (id_alumno) REFERENCES ALUMNO(id_alumno),
            FOREIGN KEY (id_convocatoria) REFERENCES CONVOCATORIA(id_convocatoria),
            FOREIGN KEY (id_coordinador_revisor) REFERENCES COORDINADOR(id_coordinador)
        );

        CREATE TABLE IF NOT EXISTS DOCUMENTO_NOMINACION (
            id_documento INTEGER PRIMARY KEY AUTOINCREMENT,
            id_nominacion INTEGER NOT NULL,
            id_conv_req INTEGER NOT NULL,
            nombre_original VARCHAR(255) NOT NULL,
            nombre_uuid VARCHAR(100) UNIQUE NOT NULL,
            ruta_segura VARCHAR(500) NOT NULL,
            estado_revision VARCHAR(20) NOT NULL DEFAULT 'pendiente' CHECK (estado_revision IN ('pendiente', 'aceptado', 'rechazado')),
            observacion_rechazo TEXT,
            fecha_carga TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (id_nominacion) REFERENCES POSTULACION(id_nominacion) ON DELETE CASCADE,
            FOREIGN KEY (id_conv_req) REFERENCES CONVOCATORIA_REQUISITO(id_conv_req)
        );

        CREATE TABLE IF NOT EXISTS PROPUESTA_EQUIVALENCIA (
            id_propuesta INTEGER PRIMARY KEY AUTOINCREMENT,
            id_nominacion INTEGER UNIQUE NOT NULL,
            institucion_destino VARCHAR(150) NOT NULL,
            programa_destino VARCHAR(150) NOT NULL,
            fecha_actualizacion TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (id_nominacion) REFERENCES POSTULACION(id_nominacion) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS DETALLE_EQUIVALENCIA (
            id_detalle INTEGER PRIMARY KEY AUTOINCREMENT,
            id_propuesta INTEGER NOT NULL,
            semestre_upiicsa INTEGER NOT NULL DEFAULT 7,
            clave_upiicsa VARCHAR(20) NOT NULL,
            materia_upiicsa VARCHAR(150) NOT NULL,
            creditos_upiicsa INTEGER NOT NULL,
            clave_destino VARCHAR(30) NOT NULL,
            materia_destino VARCHAR(150) NOT NULL,
            sugerencia_equivalencia VARCHAR(250),
            enlace_temario VARCHAR(500),
            observaciones TEXT,
            FOREIGN KEY (id_propuesta) REFERENCES PROPUESTA_EQUIVALENCIA(id_propuesta) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS NOTIFICACION (
            id_notificacion INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER NOT NULL,
            tipo VARCHAR(40) NOT NULL,
            mensaje TEXT NOT NULL,
            leida BOOLEAN NOT NULL DEFAULT 0,
            fecha_envio TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (id_usuario) REFERENCES USUARIO(id_usuario)
        );

        CREATE TABLE IF NOT EXISTS AVISO (
            id_aviso INTEGER PRIMARY KEY AUTOINCREMENT,
            id_coordinador INTEGER NOT NULL,
            titulo VARCHAR(150) NOT NULL,
            contenido TEXT NOT NULL,
            fecha_publicacion TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            vigente BOOLEAN NOT NULL DEFAULT 1,
            FOREIGN KEY (id_coordinador) REFERENCES COORDINADOR(id_coordinador)
        );

        CREATE TABLE IF NOT EXISTS RECURSO_APOYO (
            id_recurso INTEGER PRIMARY KEY AUTOINCREMENT,
            id_coordinador INTEGER NOT NULL,
            categoria VARCHAR(40) NOT NULL CHECK (categoria IN ('faq', 'guia', 'plan_estudio', 'certificado_idioma')),
            titulo VARCHAR(150) NOT NULL,
            contenido TEXT,
            url_oficial VARCHAR(500),
            FOREIGN KEY (id_coordinador) REFERENCES COORDINADOR(id_coordinador)
        );

        CREATE TABLE IF NOT EXISTS REGISTRO_TRAZABILIDAD (
            id_registro INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER,
            accion VARCHAR(80) NOT NULL,
            entidad_afectada VARCHAR(60) NOT NULL,
            id_entidad INTEGER,
            detalle TEXT,
            fecha_hora TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (id_usuario) REFERENCES USUARIO(id_usuario)
        );
        """
    )

    count_users = cur.execute("SELECT COUNT(*) FROM USUARIO").fetchone()[0]
    if count_users == 0:
        _seed_initial_data(conn)
    else:
        _apply_migrations(conn)

    conn.commit()
    conn.close()


def _apply_migrations(conn: sqlite3.Connection):
    """
    Aplica las actualizaciones solicitadas sobre una base de datos existente:
      - Columna enlace_convocatoria en CONVOCATORIA
      - Columnas semestre_upiicsa y sugerencia_equivalencia en DETALLE_EQUIVALENCIA
      - Nombre de la coordinadora: María Cristina Ramos Altamirano
      - Eliminar el nombre personal del administrador
      - Eliminar el aviso de prueba que menciona al Korby
      - Actualizar requisitos de convocatorias y los 4 documentos de nominación del alumno
    """
    cur = conn.cursor()

    # 1. Agregar columna enlace_convocatoria si no existe
    cols_conv = [r["name"] for r in cur.execute("PRAGMA table_info(CONVOCATORIA)").fetchall()]
    if "enlace_convocatoria" not in cols_conv:
        cur.execute("ALTER TABLE CONVOCATORIA ADD COLUMN enlace_convocatoria VARCHAR(500) DEFAULT ''")

    # 2. Agregar columnas semestre_upiicsa y sugerencia_equivalencia a DETALLE_EQUIVALENCIA si no existen
    cols_det = [r["name"] for r in cur.execute("PRAGMA table_info(DETALLE_EQUIVALENCIA)").fetchall()]
    if "semestre_upiicsa" not in cols_det:
        cur.execute("ALTER TABLE DETALLE_EQUIVALENCIA ADD COLUMN semestre_upiicsa INTEGER NOT NULL DEFAULT 7")
    if "sugerencia_equivalencia" not in cols_det:
        cur.execute("ALTER TABLE DETALLE_EQUIVALENCIA ADD COLUMN sugerencia_equivalencia VARCHAR(250) DEFAULT ''")

    # 3. Eliminar el nombre del administrador (dejar solo identificador de rol sin nombre personal)
    cur.execute(
        "UPDATE USUARIO SET nombre = '', apellidos = '' WHERE rol = 'administrador'"
    )

    # 4. Actualizar el nombre de la coordinadora a María Cristina Ramos Altamirano
    cur.execute(
        """
        UPDATE USUARIO
        SET nombre = 'María Cristina', apellidos = 'Ramos Altamirano'
        WHERE username = 'coordinacion' OR id_usuario = (SELECT id_usuario FROM COORDINADOR ORDER BY id_coordinador ASC LIMIT 1)
        """
    )

    # 5. Eliminar cualquier aviso o notificación de prueba que mencione "Korby"
    cur.execute("DELETE FROM AVISO WHERE LOWER(titulo) LIKE '%korby%' OR LOWER(contenido) LIKE '%korby%'")
    cur.execute("DELETE FROM NOTIFICACION WHERE LOWER(mensaje) LIKE '%korby%'")
    cur.execute("DELETE FROM REGISTRO_TRAZABILIDAD WHERE LOWER(detalle) LIKE '%korby%'")

    # 6. Actualizar la definición de convocatorias y enlaces
    cur.execute(
        """
        UPDATE CONVOCATORIA
        SET descripcion = 'Movilidad internacional semestral para cursar unidades de aprendizaje en universidades extranjeras con convenio IPN-DRI. Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados del plan de estudios, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Dominio del idioma requerido y propuesta de equivalencias a partir de 4.º semestre.',
            promedio_minimo = 8.0,
            enlace_convocatoria = CASE WHEN enlace_convocatoria IS NULL OR enlace_convocatoria = '' THEN 'https://www.ipn.mx/dri/movilidad.html' ELSE enlace_convocatoria END
        WHERE id_modalidad = (SELECT id_modalidad FROM MODALIDAD WHERE clave = 'PROMAI')
        """
    )
    cur.execute(
        """
        UPDATE CONVOCATORIA
        SET descripcion = 'Movilidad nacional semestral en Instituciones de Educación Superior de la República Mexicana con convenio IPN / ANUIES. Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados del plan de estudios, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Propuesta de equivalencias académicas a partir de 4.º semestre.',
            promedio_minimo = 8.0,
            enlace_convocatoria = CASE WHEN enlace_convocatoria IS NULL OR enlace_convocatoria = '' THEN 'https://www.ipn.mx/dri/movilidad.html' ELSE enlace_convocatoria END
        WHERE id_modalidad = (SELECT id_modalidad FROM MODALIDAD WHERE clave = 'PROMAN')
        """
    )
    cur.execute(
        """
        UPDATE CONVOCATORIA
        SET descripcion = 'Estancia internacional intensiva de formación de líderes, emprendimiento e investigación (COFAA-IPN). Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Certificación de idioma inglés vigente.',
            promedio_minimo = 8.0,
            enlace_convocatoria = CASE WHEN enlace_convocatoria IS NULL OR enlace_convocatoria = '' THEN 'https://www.cofaa.ipn.mx/' ELSE enlace_convocatoria END
        WHERE id_modalidad = (SELECT id_modalidad FROM MODALIDAD WHERE clave = 'PFL')
        """
    )

    # 7. Asegurar que los documentos de nominación sean exactamente los 4 definidos y con sus formatos actualizados
    nombres_actuales = [r["nombre"] for r in cur.execute("SELECT nombre FROM REQUISITO ORDER BY id_requisito").fetchall()]
    nombres_oficiales = [d[0] for d in DOCUMENTOS_NOMINACION_OFICIALES]
    if nombres_actuales != nombres_oficiales:
        cur.execute("DELETE FROM DOCUMENTO_NOMINACION")
        cur.execute("DELETE FROM CONVOCATORIA_REQUISITO")
        cur.execute("DELETE FROM REQUISITO")

        req_ids = {}
        for nombre, desc, fmt, oblig in DOCUMENTOS_NOMINACION_OFICIALES:
            cur.execute("INSERT INTO REQUISITO (nombre, descripcion, formato_permitido) VALUES (?, ?, ?)", (nombre, desc, fmt))
            req_ids[nombre] = (cur.lastrowid, oblig)

        conv_rows = cur.execute("SELECT id_convocatoria FROM CONVOCATORIA").fetchall()
        conv_req_map = {}
        for c in conv_rows:
            cid = c["id_convocatoria"]
            conv_req_map[cid] = {}
            for nombre, (rid, oblig) in req_ids.items():
                cur.execute(
                    "INSERT INTO CONVOCATORIA_REQUISITO (id_convocatoria, id_requisito, obligatorio) VALUES (?, ?, ?)",
                    (cid, rid, oblig),
                )
                conv_req_map[cid][nombre] = cur.lastrowid

        # Re-vincular documentos de ejemplo para la postulación #1 si existe
        post1 = cur.execute("SELECT id_nominacion, id_convocatoria FROM POSTULACION WHERE id_nominacion = 1").fetchone()
        if post1 and post1["id_convocatoria"] in conv_req_map:
            ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cid = post1["id_convocatoria"]
            sample_docs = [
                ("Certificado de inglés", "Certificado_Ingles_CENLEX_2022601458.pdf", "aceptado", ""),
                ("Captura de formulario UPIICSA", "Captura_Formulario_UPIICSA_2022601458.pdf", "aceptado", ""),
                (
                    "Captura de formulario IPN",
                    "Captura_Formulario_IPN_2022601458.pdf",
                    "rechazado",
                    "La captura adjunta no muestra el folio de confirmación final del portal IPN; favor de subir la captura completa.",
                ),
            ]
            for r_name, orig_name, est_rev, obs in sample_docs:
                id_cr = conv_req_map[cid][r_name]
                doc_uuid = f"{secrets.token_hex(12)}.pdf"
                ruta_segura = os.path.join(REPO_DOCS_DIR, doc_uuid)
                pdf_bytes = (
                    b"%PDF-1.4\n1 0 obj<< /Type /Catalog /Pages 2 0 R >>endobj\n"
                    b"2 0 obj<< /Type /Pages /Kids [3 0 R] /Count 1 >>endobj\n"
                    b"3 0 obj<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>endobj\n"
                    + f"4 0 obj<< /Length 140 >>stream\nBT /F1 14 Tf 50 720 Td (UPIICSA - IPN | Expediente de Movilidad Academica) Tj 0 -28 Td (Documento: {orig_name}) Tj 0 -24 Td (Boleta: 2022601458) Tj ET\nendstream\nendobj\n".encode("latin-1", "ignore")
                    + b"5 0 obj<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>endobj\n"
                    b"xref\n0 6\n0000000000 65535 f \ntrailer<< /Root 1 0 R /Size 6 >>\n%%EOF"
                )
                with open(ruta_segura, "wb") as fh:
                    fh.write(pdf_bytes)
                cur.execute(
                    """
                    INSERT INTO DOCUMENTO_NOMINACION (id_nominacion, id_conv_req, nombre_original, nombre_uuid, ruta_segura, estado_revision, observacion_rechazo, fecha_carga)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (1, id_cr, orig_name, doc_uuid, ruta_segura, est_rev, obs, ahora),
                )
    else:
        for nombre, desc, fmt, _ in DOCUMENTOS_NOMINACION_OFICIALES:
            cur.execute(
                "UPDATE REQUISITO SET descripcion = ?, formato_permitido = ? WHERE nombre = ?",
                (desc, fmt, nombre),
            )


def _seed_initial_data(conn: sqlite3.Connection):
    cur = conn.cursor()
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # 1. Usuarios iniciales
    # Administrador (sin nombre personal)
    cur.execute(
        """
        INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
        VALUES (?, '', '', ?, ?, 'administrador', 1, ?)
        """,
        ("admin", "admin.movilidad@upiicsa.ipn.mx", hash_password("Admin2026"), ahora),
    )
    id_user_admin = cur.lastrowid
    cur.execute("INSERT INTO ADMINISTRADOR (id_usuario) VALUES (?)", (id_user_admin,))

    # Coordinadora de Movilidad: María Cristina Ramos Altamirano
    cur.execute(
        """
        INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
        VALUES (?, ?, ?, ?, ?, 'coordinador', 1, ?)
        """,
        ("coordinacion", "María Cristina", "Ramos Altamirano", "movilidad.upiicsa@ipn.mx", hash_password("Coord2026"), ahora),
    )
    id_user_coord = cur.lastrowid
    cur.execute(
        "INSERT INTO COORDINADOR (id_usuario, cargo) VALUES (?, ?)",
        (id_user_coord, "Titular de la Coordinación de Movilidad Académica UPIICSA"),
    )
    id_coord = cur.lastrowid

    # Alumno de prueba 1: boleta '2022601458', pass 'Alumno2026'
    cur.execute(
        """
        INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
        VALUES (?, ?, ?, ?, ?, 'alumno', 1, ?)
        """,
        ("2022601458", "Valeria", "Gómez Hernández", "vgomezh2200@alumno.ipn.mx", hash_password("Alumno2026"), ahora),
    )
    id_user_alumno1 = cur.lastrowid
    cur.execute(
        """
        INSERT INTO ALUMNO (id_usuario, boleta, carrera, porcentaje_creditos, promedio, es_regular)
        VALUES (?, ?, ?, ?, ?, 1)
        """,
        (id_user_alumno1, "2022601458", "Ingeniería en Informática", 64.50, 8.95),
    )
    id_alumno1 = cur.lastrowid

    # Alumno de prueba 2: boleta '2023600812', pass 'Alumno2026'
    cur.execute(
        """
        INSERT INTO USUARIO (username, nombre, apellidos, correo, contrasena_hash, rol, activo, fecha_creacion)
        VALUES (?, ?, ?, ?, ?, 'alumno', 1, ?)
        """,
        ("2023600812", "Alejandro", "Ramírez Soto", "aramirezs2300@alumno.ipn.mx", hash_password("Alumno2026"), ahora),
    )
    id_user_alumno2 = cur.lastrowid
    cur.execute(
        """
        INSERT INTO ALUMNO (id_usuario, boleta, carrera, porcentaje_creditos, promedio, es_regular)
        VALUES (?, ?, ?, ?, ?, 1)
        """,
        (id_user_alumno2, "2023600812", "Licenciatura en Administración Industrial", 58.20, 9.10),
    )

    # 2. Modalidades (PROMAI, PROMAN y PFL)
    modalidades = [
        (
            "PROMAI",
            "Programa de Movilidad Académica de Nivel Superior Internacional (PROMAI)",
            "Permite cursar unidades de aprendizaje en universidades extranjeras con convenio durante un semestre académico.",
        ),
        (
            "PROMAN",
            "Programa de Movilidad Académica de Nivel Superior Nacional (PROMAN)",
            "Facilita el intercambio académico en instituciones de educación superior nacionales dentro de la República Mexicana por un semestre.",
        ),
        (
            "PFL",
            "Programa de Formación de Líderes (PFL)",
            "Estancias internacionales intensivas de 3 a 4 semanas orientadas al desarrollo de competencias transversales, emprendimiento y liderazgo.",
        ),
    ]
    mod_ids = {}
    for clave, nombre, desc in modalidades:
        cur.execute("INSERT INTO MODALIDAD (clave, nombre, descripcion) VALUES (?, ?, ?)", (clave, nombre, desc))
        mod_ids[clave] = cur.lastrowid

    # 3. Los 4 Documentos de Nominación solicitados al alumno
    req_ids = {}
    for nombre, desc, fmt, oblig in DOCUMENTOS_NOMINACION_OFICIALES:
        cur.execute("INSERT INTO REQUISITO (nombre, descripcion, formato_permitido) VALUES (?, ?, ?)", (nombre, desc, fmt))
        req_ids[nombre] = (cur.lastrowid, oblig)

    # 4. Convocatorias Vigentes 2026 con requisitos bien definidos y enlace_convocatoria
    convocatorias_seed = [
        (
            mod_ids["PROMAI"],
            "Convocatoria PROMAI 2026-2 (Movilidad Internacional Semestral)",
            "2026-2 (Ago-Dic)",
            "2026-11-01",
            "2026-12-18",
            "abierta",
            "Movilidad internacional semestral para cursar unidades de aprendizaje en universidades extranjeras con convenio IPN-DRI. Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados del plan de estudios, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Dominio del idioma requerido y propuesta de equivalencias a partir de 4.º semestre.",
            8.0,
            50.0,
            "https://www.ipn.mx/dri/movilidad.html",
        ),
        (
            mod_ids["PROMAN"],
            "Convocatoria PROMAN 2026-2 (Movilidad Nacional Semestral)",
            "2026-2 (Ago-Dic)",
            "2026-11-05",
            "2026-12-20",
            "abierta",
            "Movilidad nacional semestral en Instituciones de Educación Superior de la República Mexicana con convenio IPN / ANUIES. Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados del plan de estudios, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Propuesta de equivalencias académicas a partir de 4.º semestre.",
            8.0,
            50.0,
            "https://www.ipn.mx/dri/movilidad.html",
        ),
        (
            mod_ids["PFL"],
            "Convocatoria PFL Verano 2026 (Programa de Formación de Líderes)",
            "Verano 2026",
            "2026-11-10",
            "2026-12-15",
            "abierta",
            "Estancia internacional intensiva de formación de líderes, emprendimiento e investigación (COFAA-IPN). Requisitos de la convocatoria: 1) Situación académica regular (sin adeudos), 2) Más del 50% de créditos aprobados, 3) Promedio general mínimo de 8.0 para Ingeniería u 8.5 para Licenciatura, 4) Certificación de idioma inglés vigente.",
            8.0,
            50.0,
            "https://www.cofaa.ipn.mx/",
        ),
    ]

    conv_req_map = {}
    conv_ids = []
    for id_mod, titulo, periodo, f_ap, f_ci, est, desc, prom, cred, url_conv in convocatorias_seed:
        cur.execute(
            """
            INSERT INTO CONVOCATORIA (id_modalidad, titulo, periodo, fecha_apertura, fecha_cierre, estado, descripcion, promedio_minimo, creditos_minimos, enlace_convocatoria)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (id_mod, titulo, periodo, f_ap, f_ci, est, desc, prom, cred, url_conv),
        )
        id_conv = cur.lastrowid
        conv_ids.append(id_conv)
        conv_req_map[id_conv] = {}
        for r_name, (rid, oblig) in req_ids.items():
            cur.execute(
                "INSERT INTO CONVOCATORIA_REQUISITO (id_convocatoria, id_requisito, obligatorio) VALUES (?, ?, ?)",
                (id_conv, rid, oblig),
            )
            conv_req_map[id_conv][r_name] = cur.lastrowid

    # 5. Avisos publicados por la Coordinación de Movilidad
    avisos_seed = [
        (
            id_coord,
            "Recepción digital de expedientes de nominación 2026-2",
            "Se informa a la comunidad estudiantil de la UPIICSA que la integración y revisión de expedientes para las convocatorias PROMAI, PROMAN y PFL se realiza de forma centralizada en esta plataforma. Recuerden verificar que todos sus archivos PDF sean legibles antes de enviarlos a revisión.",
            ahora,
            1,
        ),
        (
            id_coord,
            "Sesión informativa sobre Propuestas de Equivalencias Académicas",
            "Antes de estructurar su propuesta de equivalencias a partir del 4.º semestre, consulten los mapas curriculares vigentes de su programa académico en la sección de Consejos y descarguen el formato de tabla de equivalencias. Recuerden que la propuesta generada en Excel es un insumo de apoyo sujeto a dictamen académico.",
            ahora,
            1,
        ),
        (
            id_coord,
            "Entrega de capturas de formularios UPIICSA e IPN y certificado de idioma",
            "Los aspirantes deberán adjuntar en su expediente su certificado de inglés, certificado adicional de idioma (en caso de aplicar, opcional), la captura de registro del formulario UPIICSA y la captura de registro del formulario IPN antes de la fecha límite.",
            ahora,
            1,
        ),
    ]
    for id_c, tit, cont, f_pub, vig in avisos_seed:
        cur.execute(
            "INSERT INTO AVISO (id_coordinador, titulo, contenido, fecha_publicacion, vigente) VALUES (?, ?, ?, ?, ?)",
            (id_c, tit, cont, f_pub, vig),
        )

    # 6. Recursos de Apoyo / Módulo Consejos
    recursos_seed = [
        (
            id_coord,
            "guia",
            "Paso 1: Cómo investigar instituciones destino y compatibilidad curricular",
            "Revisa las universidades participantes en la convocatoria oficial. Ingresa al portal académico de la institución destino y localiza el plan de estudios y los temarios de la carrera afín a tu programa en UPIICSA. Compara que el contenido temático sea compatible con las unidades de aprendizaje de UPIICSA que te falten cursar (a partir de 4.º semestre).",
            "https://www.ipn.mx/dri/",
        ),
        (
            id_coord,
            "guia",
            "Paso 2: Cómo llenar el Formato de Tabla de Equivalencias (UPIICSA vs. Universidad Destino)",
            "En la primera columna indica el semestre (4.º a 8.º) y el listado de materias de la UPIICSA que te falten cursar. En la sección central anota el código (si existe) y el nombre de las materias en la Universidad Destino. En la columna final registra tu sugerencia de equivalencia indicando las materias de la UPIICSA que consideres equivalentes en tu universidad destino.",
            "https://www.upiicsa.ipn.mx/oferta-educativa/",
        ),
        (
            id_coord,
            "guia",
            "Paso 3: Integración de los 4 documentos de nominación y seguimiento",
            "Sube tus documentos de nominación en formato PDF: 1) Certificado de inglés, 2) Certificado adicional de idioma (opcional), 3) Captura de formulario UPIICSA y 4) Captura de formulario IPN. La Coordinación de Movilidad Académica revisará cada archivo y recibirás notificaciones y alertas a tu correo ante cualquier cambio de estado.",
            "https://www.upiicsa.ipn.mx/estudiantes/movilidad-academica.html",
        ),
        # Preguntas Frecuentes (FAQ)
        (
            id_coord,
            "faq",
            "¿Cuáles son los requisitos académicos mínimos y el promedio requerido por carrera?",
            "Debes ser alumno en situación académica regular (sin adeudos de unidades de aprendizaje), contar con más del 50% de los créditos aprobados de tu plan de estudios y cumplir el promedio mínimo según tu programa académico: 8.0 para carreras de Ingeniería (Ingeniería en Informática, Ingeniería Industrial, Ingeniería en Transporte e Ingeniería Ferroviaria) y 8.5 para Licenciaturas (Licenciatura en Ciencias de la Informática y Licenciatura en Administración Industrial).",
            "",
        ),
        (
            id_coord,
            "faq",
            "¿Cuáles son los documentos de nominación que debo cargar en la plataforma?",
            "Los documentos de nominación solicitados son: 1) Certificado de inglés (obligatorio), 2) Certificado adicional de idioma (opcional, según país o institución destino), 3) Captura de formulario UPIICSA (obligatorio) y 4) Captura de formulario IPN (obligatorio), además de elaborar tu tabla de equivalencias académicas.",
            "",
        ),
        (
            id_coord,
            "faq",
            "¿Puedo postularme a dos convocatorias de movilidad al mismo tiempo?",
            "No. El sistema permite mantener únicamente una postulación activa a la vez por estudiante. Únicamente cuando tu postulación actual haya concluido conforme a los estados del proceso podrás iniciar una nueva solicitud.",
            "",
        ),
        (
            id_coord,
            "faq",
            "¿La tabla de equivalencias de la aplicación aprueba automáticamente mis materias?",
            "No. La herramienta facilita la consulta del mapa curricular de tu carrera en UPIICSA (a partir de 4.º semestre) y genera el archivo en formato Excel (.xlsx) para organizar tu propuesta, pero la aprobación definitiva corresponde exclusivamente a las autoridades académicas autorizadas.",
            "",
        ),
        (
            id_coord,
            "faq",
            "¿Qué ocurre si la Coordinación rechaza uno de los documentos que subí?",
            "Recibirás una alerta enviada a tu correo registrado y una notificación interna indicando qué documento fue observado y el motivo específico registrado por la Coordinación de Movilidad. El estado de ese requisito cambiará a 'Rechazado' y podrás reemplazar el archivo por la versión corregida.",
            "",
        ),
    ]
    for id_c, cat, tit, cont, url in recursos_seed:
        cur.execute(
            "INSERT INTO RECURSO_APOYO (id_coordinador, categoria, titulo, contenido, url_oficial) VALUES (?, ?, ?, ?, ?)",
            (id_c, cat, tit, cont, url),
        )

    # 7. Postulación de demostración para la alumna Valeria Gómez (2022601458) en PROMAI 2026-2
    id_conv_promai = conv_ids[0]
    cur.execute(
        """
        INSERT INTO POSTULACION (id_alumno, id_convocatoria, id_coordinador_revisor, fecha_registro, estado_general, observacion_general, activa, enviada_revision)
        VALUES (?, ?, ?, ?, 'pendiente', 'Expediente en revisión por la Coordinación de Movilidad Académica. Favor de atender la observación en la captura de formulario IPN.', 1, 0)
        """,
        (id_alumno1, id_conv_promai, id_coord, ahora),
    )
    id_post1 = cur.lastrowid

    sample_docs = [
        ("Certificado de inglés", "Certificado_Ingles_CENLEX_2022601458.pdf", "aceptado", ""),
        ("Captura de formulario UPIICSA", "Captura_Formulario_UPIICSA_2022601458.pdf", "aceptado", ""),
        (
            "Captura de formulario IPN",
            "Captura_Formulario_IPN_2022601458.pdf",
            "rechazado",
            "La captura adjunta no muestra el folio de confirmación final del portal IPN; favor de subir la captura completa.",
        ),
    ]

    for req_name, orig_name, est_rev, obs_rechazo in sample_docs:
        id_cr = conv_req_map[id_conv_promai][req_name]
        doc_uuid = f"{secrets.token_hex(12)}.pdf"
        ruta_segura = os.path.join(REPO_DOCS_DIR, doc_uuid)
        pdf_bytes = (
            b"%PDF-1.4\n1 0 obj<< /Type /Catalog /Pages 2 0 R >>endobj\n"
            b"2 0 obj<< /Type /Pages /Kids [3 0 R] /Count 1 >>endobj\n"
            b"3 0 obj<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>endobj\n"
            + f"4 0 obj<< /Length 140 >>stream\nBT /F1 14 Tf 50 720 Td (UPIICSA - IPN | Expediente de Movilidad Academica) Tj 0 -28 Td (Documento: {orig_name}) Tj 0 -24 Td (Boleta: 2022601458 - Valeria Gomez) Tj ET\nendstream\nendobj\n".encode("latin-1", "ignore")
            + b"5 0 obj<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>endobj\n"
            b"xref\n0 6\n0000000000 65535 f \ntrailer<< /Root 1 0 R /Size 6 >>\n%%EOF"
        )
        with open(ruta_segura, "wb") as fh:
            fh.write(pdf_bytes)

        cur.execute(
            """
            INSERT INTO DOCUMENTO_NOMINACION (id_nominacion, id_conv_req, nombre_original, nombre_uuid, ruta_segura, estado_revision, observacion_rechazo, fecha_carga)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (id_post1, id_cr, orig_name, doc_uuid, ruta_segura, est_rev, obs_rechazo, ahora),
        )

    # Propuesta de equivalencias siguiendo el formato de FormatoTablaEquivalencias.xlsx
    cur.execute(
        """
        INSERT INTO PROPUESTA_EQUIVALENCIA (id_nominacion, institucion_destino, programa_destino, fecha_actualizacion)
        VALUES (?, ?, ?, ?)
        """,
        (id_post1, "Universidad Politécnica de Madrid (UPM)", "Grado en Ingeniería Informática", ahora),
    )
    id_prop1 = cur.lastrowid

    detalles_seed = [
        (
            id_prop1,
            7,
            "II-701",
            "Redes y modelos de simulación",
            7,
            "UPM-10701",
            "Modelado y Simulación de Redes",
            "Redes y modelos de simulación",
            "https://www.fi.upm.es/?pagina=1445",
            "Redes y modelos de simulación",
        ),
        (
            id_prop1,
            7,
            "II-702",
            "Administración estratégica",
            6,
            "UPM-10708",
            "Dirección y Gestión Estratégica de TI",
            "Administración estratégica",
            "https://www.fi.upm.es/?pagina=1445",
            "Administración estratégica",
        ),
        (
            id_prop1,
            8,
            "II-808",
            "Computación en la nube",
            6,
            "UPM-10812",
            "Arquitecturas Cloud y Sistemas Distribuidos",
            "Computación en la nube",
            "https://www.fi.upm.es/?pagina=1445",
            "Computación en la nube",
        ),
    ]
    for det in detalles_seed:
        cur.execute(
            """
            INSERT INTO DETALLE_EQUIVALENCIA (id_propuesta, semestre_upiicsa, clave_upiicsa, materia_upiicsa, creditos_upiicsa, clave_destino, materia_destino, sugerencia_equivalencia, enlace_temario, observaciones)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            det,
        )

    # Notificaciones internas iniciales
    crear_notificacion(
        conn,
        id_user_alumno1,
        "convocatoria",
        "Se han publicado las convocatorias PROMAI 2026-2, PROMAN 2026-2 y PFL Verano 2026.",
    )
    crear_notificacion(
        conn,
        id_user_alumno1,
        "documento_aceptado",
        "Tu documento 'Certificado de inglés' ha sido ACEPTADO por la Coordinación de Movilidad.",
    )
    crear_notificacion(
        conn,
        id_user_alumno1,
        "documento_rechazado",
        "Tu documento 'Captura de formulario IPN' fue RECHAZADO con observaciones: La captura adjunta no muestra el folio de confirmación final del portal IPN.",
    )

    # Trazabilidad inicial
    registrar_trazabilidad(conn, id_user_admin, "INICIALIZACION_SISTEMA", "SISTEMA", 1, "Inicialización de base de datos local y catálogo curricular UPIICSA.")
    registrar_trazabilidad(conn, id_user_coord, "PUBLICACION_CONVOCATORIA", "CONVOCATORIA", id_conv_promai, "Publicación de Convocatoria PROMAI 2026-2.")
    registrar_trazabilidad(conn, id_user_alumno1, "REGISTRO_POSTULACION", "POSTULACION", id_post1, "Inicio de postulación en Convocatoria PROMAI 2026-2 (Boleta 2022601458).")
    registrar_trazabilidad(conn, id_user_coord, "RECHAZO_DOCUMENTO", "DOCUMENTO_NOMINACION", 3, "Observación registrada en Captura de formulario IPN (Boleta 2022601458).")

# Conexiones y helpers de base de datos (MySQL).

import pymysql

from services.config import (
    MYSQL_HOST, MYSQL_USER, MYSQL_PASSWORD, MYSQL_DB, MYSQL_DB_GM, MYSQL_PORT,
)
from services.utils import ahora


class _CursorWrapper:
    def __init__(self, cur):
        self._cur = cur

    def execute(self, sql, params=None):
        sql = sql.replace("?", "%s")
        self._cur.execute(sql, params or ())
        return self

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    @property
    def lastrowid(self):
        return self._cur.lastrowid


class DBConn:
    """Wrapper simple para compatibilidad (soporta '?' y '%s')."""

    def __init__(self, conn):
        self._conn = conn

    def execute(self, sql, params=None):
        sql = sql.replace("?", "%s")
        cur = self._conn.cursor()
        cur.execute(sql, params or ())
        return cur

    def cursor(self):
        return _CursorWrapper(self._conn.cursor())

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()


def _connect(database):
    return pymysql.connect(
        host=MYSQL_HOST,
        user=MYSQL_USER,
        password=MYSQL_PASSWORD,
        database=database,
        port=MYSQL_PORT,
        ssl={"ssl": {}},
        cursorclass=pymysql.cursors.DictCursor,
    )


def db_mysql():
    """Conexión MySQL principal (SistemaGenerador)."""
    return _connect(MYSQL_DB)


def db_mysql_gmingenieros():
    """Conexión MySQL secundaria (gmingenieros)."""
    return _connect(MYSQL_DB_GM)


def db():
    """Conexión principal usada por la app (MySQL)."""
    return DBConn(_connect(MYSQL_DB))


def ensure_solicitudes_schema(conn):
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS solicitudes (
            id INT AUTO_INCREMENT PRIMARY KEY,
            sheet_uid VARCHAR(255),
            marca_temporal VARCHAR(100),
            marca_dt VARCHAR(100),
            correo_solicitante VARCHAR(255),
            correo VARCHAR(255),
            tipo_documento VARCHAR(50),
            nombres VARCHAR(255),
            apellidos VARCHAR(255),
            documento VARCHAR(50),
            fecha_inicio VARCHAR(50),
            fecha_fin VARCHAR(50),
            universidad VARCHAR(255),
            codigo_alumno VARCHAR(100),
            facultad VARCHAR(255),
            carrera VARCHAR(255),
            ciclo VARCHAR(50),
            cargo VARCHAR(255),
            actividades TEXT,
            horas_totales INT,
            estado VARCHAR(50),
            observaciones TEXT,
            fecha_revision VARCHAR(50),
            revisado_por VARCHAR(100),
            fecha_emision VARCHAR(50),
            emitido_por VARCHAR(100),
            codigo_documento VARCHAR(100),
            ruta_pdf VARCHAR(500),
            creado_en VARCHAR(50),
            actualizado_en VARCHAR(50),
            UNIQUE KEY uq_solicitudes_sheet_uid (sheet_uid)
        )
        """
    )

    # Asegurar columnas (por si la tabla ya existía con estructura vieja)
    cur.execute(
        """
        SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = 'solicitudes'
        """,
        (MYSQL_DB,),
    )
    existentes = {r["COLUMN_NAME"] for r in cur.fetchall()}
    columnas = {
        "sheet_uid": "VARCHAR(255)",
        "marca_temporal": "VARCHAR(100)",
        "marca_dt": "VARCHAR(100)",
        "correo_solicitante": "VARCHAR(255)",
        "correo": "VARCHAR(255)",
        "tipo_documento": "VARCHAR(50)",
        "nombres": "VARCHAR(255)",
        "apellidos": "VARCHAR(255)",
        "documento": "VARCHAR(50)",
        "fecha_inicio": "VARCHAR(50)",
        "fecha_fin": "VARCHAR(50)",
        "universidad": "VARCHAR(255)",
        "codigo_alumno": "VARCHAR(100)",
        "facultad": "VARCHAR(255)",
        "carrera": "VARCHAR(255)",
        "ciclo": "VARCHAR(50)",
        "cargo": "VARCHAR(255)",
        "actividades": "TEXT",
        "horas_totales": "INT",
        "estado": "VARCHAR(50)",
        "observaciones": "TEXT",
        "fecha_revision": "VARCHAR(50)",
        "revisado_por": "VARCHAR(100)",
        "fecha_emision": "VARCHAR(50)",
        "emitido_por": "VARCHAR(100)",
        "codigo_documento": "VARCHAR(100)",
        "ruta_pdf": "VARCHAR(500)",
        "creado_en": "VARCHAR(50)",
        "actualizado_en": "VARCHAR(50)",
    }
    for col, tipo in columnas.items():
        if col not in existentes:
            cur.execute(f"ALTER TABLE solicitudes ADD COLUMN {col} {tipo}")

    # Índices (seguros si ya existen)
    for idx_name, idx_sql in [
        ("idx_solicitudes_estado", "CREATE INDEX idx_solicitudes_estado ON solicitudes(estado)"),
        ("idx_solicitudes_documento", "CREATE INDEX idx_solicitudes_documento ON solicitudes(documento)"),
        ("idx_solicitudes_marca_dt", "CREATE INDEX idx_solicitudes_marca_dt ON solicitudes(marca_dt)"),
    ]:
        try:
            cur.execute(
                """
                SELECT COUNT(1) AS n FROM INFORMATION_SCHEMA.STATISTICS
                WHERE TABLE_SCHEMA = %s AND TABLE_NAME = 'solicitudes' AND INDEX_NAME = %s
                """,
                (MYSQL_DB, idx_name),
            )
            if (cur.fetchone() or {}).get("n", 0) == 0:
                cur.execute(idx_sql)
        except Exception:
            pass

    # Normalizaciones de datos
    cur.execute(
        """
        UPDATE solicitudes
        SET correo = correo_solicitante
        WHERE (correo IS NULL OR TRIM(correo) = '')
          AND (correo_solicitante IS NOT NULL AND TRIM(correo_solicitante) <> '')
        """
    )
    cur.execute(
        """
        UPDATE solicitudes
        SET actualizado_en = creado_en
        WHERE (actualizado_en IS NULL OR TRIM(actualizado_en) = '')
          AND (creado_en IS NOT NULL AND TRIM(creado_en) <> '')
        """
    )
    conn.commit()


def ensure_config_schema(conn):
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS configuracion (
            id INT PRIMARY KEY,
            ruta_salida VARCHAR(255) NOT NULL DEFAULT 'archivos/emitidos/',
            correo_emisor VARCHAR(255) NOT NULL DEFAULT '',
            envio_correo TINYINT NOT NULL DEFAULT 0,
            actualizado_en VARCHAR(50) NOT NULL
        )
        """
    )
    cur.execute("SELECT id FROM configuracion WHERE id = 1")
    row = cur.fetchone()
    if not row:
        cur.execute(
            """
            INSERT INTO configuracion (id, ruta_salida, correo_emisor, envio_correo, actualizado_en)
            VALUES (1, 'archivos/emitidos/', '', 0, %s)
            """,
            (ahora(),),
        )
    conn.commit()


def ensure_reportes_schema():
    try:
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS reportes (
                    id INT AUTO_INCREMENT,
                    solicitud_id INT PRIMARY KEY,
                    codigo_documento VARCHAR(100),
                    nombre_completo VARCHAR(255),
                    documento VARCHAR(50),
                    tipo_documento VARCHAR(50),
                    estado VARCHAR(50),
                    fecha_emision DATETIME,
                    emitido_por VARCHAR(100),
                    ruta_pdf VARCHAR(500)
                )
                """
            )
        conn.commit()
        conn.close()
    except Exception as e:
        print(f"Error ensure_reportes_schema: {repr(e)}")


def get_config(conn):
    ensure_config_schema(conn)
    cur = conn.execute("SELECT * FROM configuracion WHERE id = 1")
    return cur.fetchone()


def get_solicitud_por_id(conn, sid):
    cur = conn.execute("SELECT * FROM solicitudes WHERE id = %s", (sid,))
    return cur.fetchone()


def get_historial(sid):
    conn_my = db_mysql()
    try:
        with conn_my.cursor() as cur:
            cur.execute(
                """
                SELECT * FROM historial_solicitud
                WHERE solicitud_id = %s
                ORDER BY id DESC
                """,
                (sid,),
            )
            return cur.fetchall()
    except Exception as e:
        print(f"Error leyendo historial en MySQL: {e}")
        return []
    finally:
        conn_my.close()

# Rutas del dashboard (resumen general).

from flask import render_template, session

from services.auth import login_required
from services.db import db, db_mysql


def register_routes(app):
    @app.get("/dashboard")
    @login_required
    def dashboard():
        nombre_usuario_actual = session.get("nombre", "")
        conn_lite = db()

        def count_estado_usuario(estado):
            if session.get("rol") == "COORDINADOR":
                r = conn_lite.execute("SELECT COUNT(*) AS n FROM solicitudes WHERE estado = ?", (estado,)).fetchone()
            else:
                if estado == "EMITIDO":
                    r = conn_lite.execute("SELECT COUNT(*) AS n FROM solicitudes WHERE estado = ? AND emitido_por = ?", (estado, nombre_usuario_actual)).fetchone()
                elif estado == "REVISADO":
                    r = conn_lite.execute("SELECT COUNT(*) AS n FROM solicitudes WHERE estado = ? AND revisado_por = ?", (estado, nombre_usuario_actual)).fetchone()
                else:
                    r = conn_lite.execute("SELECT COUNT(*) AS n FROM solicitudes WHERE estado = ?", (estado,)).fetchone()
            return int(r["n"]) if r else 0

        kpi_recibido = count_estado_usuario("RECIBIDO")
        kpi_pendiente = count_estado_usuario("PENDIENTE")
        kpi_observado = count_estado_usuario("OBSERVADO")
        kpi_revisado = count_estado_usuario("REVISADO")
        kpi_emitido = count_estado_usuario("EMITIDO")
        kpi_anulado = count_estado_usuario("ANULADO")
        conn_lite.close()

        conn_my = db_mysql()
        ultimas10 = []
        try:
            with conn_my.cursor() as cur:
                if session.get("rol") == "COORDINADOR":
                    cur.execute("""
                        SELECT id, ficha AS dni, usuario, accion AS estado, creado_en AS fecha, nombre_completo, tipo_documento
                        FROM historial_solicitud ORDER BY id DESC LIMIT 10
                    """)
                else:
                    cur.execute("""
                        SELECT id, ficha AS dni, usuario, accion AS estado, creado_en AS fecha, nombre_completo, tipo_documento
                        FROM historial_solicitud WHERE usuario = %s ORDER BY id DESC LIMIT 10
                    """, (nombre_usuario_actual,))
                ultimas10 = cur.fetchall()
        finally:
            conn_my.close()

        return render_template(
            "dashboard.html", active="dashboard",
            kpi_recibido=kpi_recibido, kpi_pendiente=kpi_pendiente, kpi_observado=kpi_observado,
            kpi_revisado=kpi_revisado, kpi_emitido=kpi_emitido, kpi_anulado=kpi_anulado,
            ultimas10=ultimas10, alert_observadas=kpi_observado, alert_plantillas=0, alert_correos_fallidos=0
        )


    def add_historial(solicitud_id, ficha, usuario, accion, detalle=None, nombre_comp="N/A", tipo_doc="DOC"):
        try:
            conn = db_mysql()
            with conn.cursor() as cur:
                cur.execute("""
                    INSERT INTO historial_solicitud (solicitud_id, ficha, usuario, accion, detalle, creado_en, nombre_completo, tipo_documento)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """, (solicitud_id, ficha, usuario, accion, detalle, ahora(), nombre_comp, tipo_doc))
            conn.commit()
            conn.close()
        except Exception as e:
            print(f"Error guardando historial en MySQL: {e}")


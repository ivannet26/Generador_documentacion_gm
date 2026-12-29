# Rutas de reportes (listado de documentos emitidos).

from flask import render_template, request

from services.auth import login_required
from services.db import db_mysql


def register_routes(app):
    @app.get("/reportes")
    @login_required
    def reportes():
        tipo = (request.args.get("tipo") or "").strip().upper()
        estado = (request.args.get("estado") or "").strip().upper()
        query = (request.args.get("query") or "").strip()
        desde = (request.args.get("desde") or "").strip()
        hasta = (request.args.get("hasta") or "").strip()

        where = ["estado IN ('EMITIDO', 'ANULADO')"]
        params = []

        if query:
            like = f"%{query.lower()}%"
            where.append("""
                (
                    LOWER(nombre_completo) LIKE %s
                    OR documento LIKE %s
                )
            """)
            params.extend([like, like])
        if tipo:
            where.append("tipo_documento = %s")
            params.append(tipo)
        if estado:
            where.append("estado = %s")
            params.append(estado)
        if desde:
            where.append("fecha_emision >= %s")
            params.append(desde + " 00:00:00")
        if hasta:
            where.append("fecha_emision <= %s")
            params.append(hasta + " 23:59:59")

        sql = """
            SELECT
                solicitud_id AS id,
                nombre_completo,
                documento,
                tipo_documento AS tipo,
                estado,
                fecha_emision,
                emitido_por
            FROM reportes
            WHERE """ + " AND ".join(where) + " ORDER BY fecha_emision DESC LIMIT 500"

        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
        conn.close()
        return render_template(
            "reportes.html",
            active="reportes",
            reportes=rows,
            filtros={"tipo": tipo, "estado": estado, "query": query, "desde": desde, "hasta": hasta},
        )


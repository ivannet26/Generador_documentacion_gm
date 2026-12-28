# Rutas de reportes (listado de documentos emitidos).

from flask import render_template, request, redirect, url_for, flash

from services.auth import login_required
from services.db import db_mysql, db, ensure_reportes_schema


def register_routes(app):
    @app.get("/reportes")
    @login_required
    def reportes():
        tipo = (request.args.get("tipo") or "").strip().upper()
        estado = (request.args.get("estado") or "").strip().upper()
        desde = (request.args.get("desde") or "").strip()
        hasta = (request.args.get("hasta") or "").strip()

        where = ["estado IN ('EMITIDO', 'ANULADO')"]
        params = []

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
                codigo_documento AS codigo,
                nombre_completo,
                documento,
                tipo_documento AS tipo,
                estado,
                fecha_emision,
                emitido_por,
                ruta_pdf
            FROM reportes
            WHERE """ + " AND ".join(where) + " ORDER BY fecha_emision DESC LIMIT 500"

        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
        conn.close()
        total = len(rows)
        return render_template(
            "reportes.html",
            active="reportes",
            reportes=rows,
            total=total,
            filtros={"tipo": tipo, "estado": estado, "desde": desde, "hasta": hasta},
        )


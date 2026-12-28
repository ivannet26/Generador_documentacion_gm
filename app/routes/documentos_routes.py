# Rutas de documentos emitidos (ver/descargar).

from pathlib import Path

from flask import redirect, url_for, flash, send_file, abort

from services.auth import login_required
from services.config import BASE_DIR
from services.db import db, get_solicitud_por_id


def register_routes(app):
    @app.get("/documento/<int:doc_id>/ver")
    @login_required
    def ver_pdf(doc_id):
        conn = db()
        sol = get_solicitud_por_id(conn, doc_id)
        conn.close()
        if not sol or not sol["ruta_pdf"]:
            flash("Documento no encontrado", "error")
            return redirect(url_for("reportes"))
        ruta_abs = (BASE_DIR / sol["ruta_pdf"]).resolve()
        return send_file(ruta_abs, mimetype='application/pdf', as_attachment=False)


    @app.get("/documento/<int:doc_id>/descargar")
    @login_required
    def descargar_doc(doc_id):
        conn = db()
        sol = get_solicitud_por_id(conn, doc_id)
        conn.close()
        if not sol or not sol["ruta_pdf"]:
            flash("Documento no encontrado", "error")
            return redirect(url_for("reportes"))
        ruta_abs = (BASE_DIR / sol["ruta_pdf"]).resolve()
        nombre_descarga = Path(sol["ruta_pdf"]).name
        return send_file(ruta_abs, as_attachment=True, download_name=nombre_descarga)


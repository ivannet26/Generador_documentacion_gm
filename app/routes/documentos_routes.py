# Rutas de documentos emitidos (ver/descargar).

from flask import redirect, url_for, flash, send_file

from services.auth import login_required
from services.config import BASE_DIR
from services.db import db_mysql


def _obtener_ruta_documento(doc_id):
    conn = db_mysql()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT ruta_pdf FROM reportes WHERE solicitud_id = %s", (doc_id,))
            row = cur.fetchone()
    finally:
        conn.close()
    if not row or not row["ruta_pdf"]:
        return None
    ruta_abs = (BASE_DIR / row["ruta_pdf"]).resolve()
    return ruta_abs if ruta_abs.is_file() else None


def register_routes(app):
    @app.get("/documento/<int:doc_id>/ver")
    @login_required
    def ver_pdf(doc_id):
        ruta_abs = _obtener_ruta_documento(doc_id)
        if not ruta_abs:
            flash("El documento no está disponible en el servidor", "error")
            return redirect(url_for("reportes"))
        return send_file(ruta_abs, as_attachment=False)


    @app.get("/documento/<int:doc_id>/descargar")
    @login_required
    def descargar_doc(doc_id):
        ruta_abs = _obtener_ruta_documento(doc_id)
        if not ruta_abs:
            flash("El documento no está disponible en el servidor", "error")
            return redirect(url_for("reportes"))
        return send_file(ruta_abs, as_attachment=True, download_name=ruta_abs.name)

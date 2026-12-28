# Rutas de plantillas (subir, listar, activar/eliminar).

from pathlib import Path

from flask import render_template, request, redirect, url_for, flash
from werkzeug.utils import secure_filename

from services.auth import login_required
from services.config import BASE_DIR, PLANT_CERT_DIR, PLANT_CONST_DIR, ALLOWED_TEMPLATE_EXT
from services.db import db_mysql
from services.utils import ahora


def register_routes(app):
    @app.get("/plantillas")
    @login_required
    def plantillas():
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM plantillas ORDER BY actualizado_en DESC, id DESC")
            rows = cur.fetchall()
            cur.execute("SELECT COUNT(*) AS n FROM plantillas")
            total_row = cur.fetchone()
            total = total_row["n"] if total_row else 0
        conn.close()
        return render_template("plantillas.html", active="plantillas", plantillas=rows, total_plantillas=total)


    @app.post("/plantillas/subir")
    @login_required
    def plantillas_subir():
        tipo_input = (request.form.get("tipo_documento") or "").strip().upper()
        f = request.files.get("archivo")
        tipos_validos = {"CERT_TRAB", "CERT_PRAC_PROF", "CERT_PRAC_PRE", "CART_ACEPT", "CART_RECOM", "CERT_RECON", "CERT", "CONST"}
        if tipo_input not in tipos_validos:
            flash(f"Tipo inválido: {tipo_input}", "error")
            return redirect(url_for("plantillas"))
        tipo_db = tipo_input
        if not f or not f.filename:
            flash("Debes seleccionar un archivo docx", "error")
            return redirect(url_for("plantillas"))
        filename = secure_filename(f.filename)
        ext = Path(filename).suffix.lower()
        if ext not in ALLOWED_TEMPLATE_EXT:
            flash("Solo se permite .docx", "error")
            return redirect(url_for("plantillas"))
        dest_dir = PLANT_CERT_DIR if tipo_db == "CERT" else PLANT_CONST_DIR
        dest_dir.mkdir(parents=True, exist_ok=True)
        final_name = f"{tipo_input}_GENERAL.docx"
        dest_path = dest_dir / final_name
        try:
            f.save(dest_path)
        except Exception as e:
            flash(f"No se pudo guardar el archivo: {e}", "error")
            return redirect(url_for("plantillas"))
        ahora_txt = ahora()
        ruta_rel = str(dest_path.relative_to(BASE_DIR)).replace("\\", "/")
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO plantillas (tipo_documento, carrera, archivo_nombre, ruta_docx, activo, creado_en, actualizado_en)
                VALUES (%s, 'GENERAL', %s, %s, 1, %s, %s)
                ON DUPLICATE KEY UPDATE
                    archivo_nombre = VALUES(archivo_nombre),
                    ruta_docx = VALUES(ruta_docx),
                    activo = 1,
                    actualizado_en = VALUES(actualizado_en)
            """, (tipo_db, final_name, ruta_rel, ahora_txt, ahora_txt))
        conn.commit()
        conn.close()
        flash("Plantilla procesada y guardada correctamente", "success")
        return redirect(url_for("plantillas"))


    @app.post("/plantillas/<int:pid>/toggle")
    @login_required
    def plantillas_toggle(pid):
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT id, activo FROM plantillas WHERE id = %s", (pid,))
            row = cur.fetchone()
            if not row:
                conn.close()
                flash("Plantilla no encontrada", "error")
                return redirect(url_for("plantillas"))
            nuevo = 0 if int(row["activo"]) == 1 else 1
            cur.execute("UPDATE plantillas SET activo = %s, actualizado_en = %s WHERE id = %s", (nuevo, ahora(), pid))
        conn.commit()
        conn.close()
        flash("Estado actualizado", "success")
        return redirect(url_for("plantillas"))


    @app.post("/plantillas/<int:pid>/eliminar")
    @login_required
    def plantillas_eliminar(pid):
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT ruta_docx FROM plantillas WHERE id = %s", (pid,))
            p = cur.fetchone()
            if not p:
                conn.close()
                flash("Plantilla no encontrada", "error")
                return redirect(url_for("plantillas"))
            try:
                ruta_abs = (BASE_DIR / p["ruta_docx"]).resolve()
                if ruta_abs.exists():
                    os.remove(ruta_abs)
            except Exception as e:
                print(f"No se pudo borrar el archivo físico: {e}")
            cur.execute("DELETE FROM plantillas WHERE id = %s", (pid,))
        conn.commit()
        conn.close()
        flash("Plantilla borrada correctamente", "success")
        return redirect(url_for("plantillas"))


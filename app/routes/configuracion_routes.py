# Rutas de configuración (ajustes y cambio de contraseña).

from flask import render_template, request, redirect, url_for, flash, session
from werkzeug.security import check_password_hash, generate_password_hash

from services.auth import login_required
from services.db import db, db_mysql, get_config
from services.utils import ahora


def register_routes(app):
    @app.get("/configuracion")
    @login_required
    def configuracion():
        conn_my = db_mysql()
        with conn_my.cursor() as cur:
            cur.execute("SELECT * FROM usuarios WHERE id = %s", (session["user_id"],))
            u = cur.fetchone()
        conn_my.close()
        conn_lite = db()
        config = get_config(conn_lite)
        conn_lite.close()
        return render_template("configuracion.html", active="configuracion", usuario=u, config=config)


    @app.post("/configuracion/guardar")
    @login_required
    def configuracion_guardar():
        ruta_salida = (request.form.get("ruta_salida") or "").strip()
        correo_emisor = (request.form.get("correo_emisor") or "").strip()
        envio_correo = 1 if request.form.get("envio_correo") == "1" else 0
        if not ruta_salida:
            flash("La ruta de salida no puede estar vacía", "error")
            return redirect(url_for("configuracion"))
        ruta_salida = ruta_salida.replace("\\", "/")
        if not ruta_salida.endswith("/"):
            ruta_salida += "/"
        conn = db()
        ensure_config_schema(conn)
        conn.execute("""
            UPDATE configuracion
            SET ruta_salida = ?, correo_emisor = ?, envio_correo = ?, actualizado_en = ?
            WHERE id = 1
        """, (ruta_salida, correo_emisor, envio_correo, ahora()))
        conn.commit()
        conn.close()
        flash("Configuración guardada", "success")
        return redirect(url_for("configuracion"))


    @app.post("/configuracion/cambiar-password")
    @login_required
    def configuracion_cambiar_password():
        actual = (request.form.get("password_actual") or "").strip()
        nueva = (request.form.get("password_nueva") or "").strip()
        confirmar = (request.form.get("password_confirmar") or "").strip()
        if not actual or not nueva or not confirmar:
            flash("Completa todos los campos de contraseña", "error")
            return redirect(url_for("configuracion"))
        if nueva != confirmar:
            flash("La nueva contraseña y su confirmación no coinciden", "error")
            return redirect(url_for("configuracion"))
        if len(nueva) < 6:
            flash("La nueva contraseña debe tener al menos 6 caracteres", "error")
            return redirect(url_for("configuracion"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM usuarios WHERE id = %s", (session["user_id"],))
            u = cur.fetchone()
        conn.close()
        if not u or not check_password_hash(u["password_hash"], actual):
            flash("La contraseña actual es incorrecta", "error")
            return redirect(url_for("configuracion"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("UPDATE usuarios SET password_hash = %s WHERE id = %s", (generate_password_hash(nueva), session["user_id"]))
            conn.commit()
        conn.close()
        flash("Contraseña actualizada", "success")
        return redirect(url_for("configuracion"))


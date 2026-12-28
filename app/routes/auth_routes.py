# Rutas de autenticación (login, logout).

from flask import render_template, request, redirect, url_for, flash, session
from werkzeug.security import check_password_hash

from services.db import db_mysql
from services.utils import ahora


def register_routes(app):
    @app.get("/")
    def root():
        if session.get("user_id"):
            return redirect(url_for("dashboard"))
        return redirect(url_for("login"))


    @app.get("/login")
    def login():
        return render_template("login.html")


    @app.post("/iniciar-sesion")
    def iniciar_sesion():
        correo = (request.form.get("correo") or "").strip().lower()
        contrasena = (request.form.get("contrasena") or "").strip()
        if not correo or not contrasena:
            flash("Completa correo y contraseña", "error")
            return redirect(url_for("login"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM usuarios WHERE correo = %s", (correo,))
            u = cur.fetchone()
            if not u:
                conn.close()
                flash("Credenciales incorrectas", "error")
                return redirect(url_for("login"))
            if int(u["activo"]) != 1:
                conn.close()
                flash("Esperar confirmacion del coordinador", "error")
                return redirect(url_for("login"))
            if not check_password_hash(u["password_hash"], contrasena):
                conn.close()
                flash("Credenciales incorrectas", "error")
                return redirect(url_for("login"))
            cur.execute("UPDATE usuarios SET ultimo_acceso = %s WHERE id = %s", (ahora(), u["id"]))
            conn.commit()
        conn.close()
        session["user_id"] = u["id"]
        session["rol"] = u["rol"]
        session["nombre"] = u["nombre_completo"]
        return redirect(url_for("dashboard"))


    @app.get("/logout")
    def logout():
        session.clear()
        return redirect(url_for("login"))


# Rutas de autenticación (login, registro, logout).

from flask import render_template, request, redirect, url_for, flash, session
from werkzeug.security import generate_password_hash, check_password_hash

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
        flash("Sesión iniciada", "success")
        return redirect(url_for("dashboard"))


    @app.get("/registro")
    def registro():
        return render_template("registro.html")


    @app.post("/registrarse")
    def registrarse():
        nombre = (request.form.get("nombre") or "").strip()
        correo = (request.form.get("correo") or "").strip().lower()
        contrasena = (request.form.get("contrasena") or "").strip()
        confirmar = (request.form.get("confirmar") or "").strip()
        if not nombre or not correo or not contrasena or not confirmar:
            flash("Completa todos los campos", "error")
            return redirect(url_for("registro"))
        if contrasena != confirmar:
            flash("Las contraseñas no coinciden", "error")
            return redirect(url_for("registro"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM usuarios WHERE correo = %s", (correo,))
            existe = cur.fetchone()
            if existe:
                conn.close()
                flash("Ese correo ya está registrado", "error")
                return redirect(url_for("registro"))
            cur.execute("SELECT COUNT(*) AS n FROM usuarios")
            total = cur.fetchone()["n"]
            if total == 0:
                rol = "COORDINADOR"
                activo = 1
            else:
                rol = "ASISTENTE"
                activo = 0
            password_hash = generate_password_hash(contrasena)
            cur.execute("""
                INSERT INTO usuarios (nombre_completo, correo, password_hash, rol, activo, fecha_creacion)
                VALUES (%s, %s, %s, %s, %s, %s)
            """, (nombre, correo, password_hash, rol, activo, ahora()))
            conn.commit()
        conn.close()
        if activo == 1:
            flash("Registro exitoso. Eres el primer usuario, ingresas como COORDINADOR.", "success")
        else:
            flash("Registro exitoso. Tu cuenta está inactiva, esperar confirmación del coordinador.", "info")
        return redirect(url_for("login"))


    @app.get("/logout")
    def logout():
        session.clear()
        flash("Sesión cerrada", "info")
        return redirect(url_for("login"))


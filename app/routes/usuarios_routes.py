# Rutas de usuarios (listar, crear, activar/desactivar, rol, eliminar).

from flask import render_template, request, redirect, url_for, flash, session
from werkzeug.security import generate_password_hash

from services.auth import login_required
from services.db import db_mysql
from services.utils import ahora


def register_routes(app):
    @app.get("/usuarios")
    @login_required
    def usuarios():
        q = (request.args.get("q") or "").strip().lower()
        rol = (request.args.get("rol") or "").strip().upper()
        activo = (request.args.get("activo") or "").strip()
        conn = db_mysql()
        with conn.cursor() as cur:
            where = []
            params = []
            if q:
                where.append("(LOWER(nombre_completo) LIKE %s OR LOWER(correo) LIKE %s)")
                params.extend([f"%{q}%", f"%{q}%"])
            if rol:
                where.append("rol = %s")
                params.append(rol)
            if activo in ("0", "1"):
                where.append("activo = %s")
                params.append(int(activo))
            sql = "SELECT id, nombre_completo, correo, rol, activo, ultimo_acceso, fecha_creacion FROM usuarios"
            if where:
                sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY id DESC LIMIT 500"
            cur.execute(sql, params)
            rows = cur.fetchall()
        conn.close()
        return render_template(
            "usuarios.html", active="usuarios", usuarios=rows,
            filtros={"q": q, "rol": rol, "activo": activo},
            roles=["COORDINADOR", "ASISTENTE"]
        )


    @app.post("/usuarios/crear")
    @login_required
    def usuarios_crear():
        if (session.get("rol") or "").upper() != "COORDINADOR":
            flash("No tienes permiso para crear usuarios", "error")
            return redirect(url_for("usuarios"))
        nombre = (request.form.get("nombre") or "").strip()
        correo = (request.form.get("correo") or "").strip().lower()
        rol = (request.form.get("rol") or "").strip().upper()
        contrasena = (request.form.get("contrasena") or "").strip()
        if not nombre or not correo or not rol or not contrasena:
            flash("Completa todos los campos", "error")
            return redirect(url_for("usuarios"))
        if rol not in ("COORDINADOR", "ASISTENTE"):
            flash("Rol inválido", "error")
            return redirect(url_for("usuarios"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM usuarios WHERE correo = %s", (correo,))
            if cur.fetchone():
                conn.close()
                flash("Ese correo ya está registrado", "error")
                return redirect(url_for("usuarios"))
            password_hash = generate_password_hash(contrasena)
            cur.execute("""
                INSERT INTO usuarios (nombre_completo, correo, password_hash, rol, activo, fecha_creacion, ultimo_acceso)
                VALUES (%s, %s, %s, %s, 1, %s, NULL)
            """, (nombre, correo, password_hash, rol, ahora()))
            conn.commit()
        conn.close()
        flash("Usuario creado", "success")
        return redirect(url_for("usuarios"))


    @app.post("/usuarios/<int:uid>/toggle")
    @login_required
    def usuarios_toggle(uid):
        if (session.get("rol") or "").upper() != "COORDINADOR":
            flash("No tienes permiso", "error")
            return redirect(url_for("usuarios"))
        if session.get("user_id") == uid:
            flash("No puedes modificar tu propio usuario", "error")
            return redirect(url_for("usuarios"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT id, activo FROM usuarios WHERE id = %s", (uid,))
            u = cur.fetchone()
            if not u:
                conn.close()
                flash("Usuario no encontrado", "error")
                return redirect(url_for("usuarios"))
            nuevo = 0 if int(u["activo"]) == 1 else 1
            cur.execute("UPDATE usuarios SET activo = %s WHERE id = %s", (nuevo, uid))
            conn.commit()
        conn.close()
        flash("Estado actualizado", "success")
        return redirect(url_for("usuarios"))


    @app.post("/usuarios/<int:user_id>/cambiar-rol")
    @login_required
    def usuarios_cambiar_rol(user_id):
        if (session.get("rol") or "").upper() != "COORDINADOR":
            flash("No tienes permiso", "error")
            return redirect(url_for("usuarios"))
        nuevo_rol = (request.form.get("rol") or "").strip().upper()
        if nuevo_rol not in ("COORDINADOR", "ASISTENTE"):
            flash("Rol inválido", "error")
            return redirect(url_for("usuarios"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("SELECT id FROM usuarios WHERE id = %s", (user_id,))
            if not cur.fetchone():
                conn.close()
                flash("Usuario no encontrado", "error")
                return redirect(url_for("usuarios"))
            cur.execute("UPDATE usuarios SET rol = %s WHERE id = %s", (nuevo_rol, user_id))
            conn.commit()
        conn.close()
        flash("Rol actualizado", "success")
        return redirect(url_for("usuarios"))


    @app.post("/usuarios/<int:user_id>/eliminar")
    @login_required
    def usuarios_eliminar(user_id):
        if (session.get("rol") or "").upper() != "COORDINADOR":
            flash("No tienes permiso", "error")
            return redirect(url_for("usuarios"))
        if session.get("user_id") == user_id:
            flash("No puedes eliminarte a ti mismo", "error")
            return redirect(url_for("usuarios"))
        conn = db_mysql()
        with conn.cursor() as cur:
            cur.execute("DELETE FROM usuarios WHERE id = %s", (user_id,))
            conn.commit()
        conn.close()
        flash("Usuario eliminado", "success")
        return redirect(url_for("usuarios"))


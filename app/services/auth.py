# Autenticación: decorador de sesión y usuario actual.

from functools import wraps

from flask import session, flash, redirect, url_for


def login_required(view_func):
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if not session.get("user_id"):
            flash("Inicia sesión para continuar", "info")
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)

    return wrapper

def usuario_actual():
    if not session.get("user_id"):
        return None
    from services.db import db_mysql
    conn = db_mysql()
    with conn.cursor() as cur:
        cur.execute("SELECT * FROM usuarios WHERE id = %s", (session["user_id"],))
        u = cur.fetchone()
    conn.close()
    return u

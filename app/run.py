# Punto de entrada de la app Flask.
import os
import sys
import time
import webbrowser
from threading import Timer
from pathlib import Path

from flask import Flask

from services.config import BASE_DIR, SECRET_KEY
from services.db import db, ensure_solicitudes_schema, ensure_config_schema, ensure_reportes_schema
from routes.auth_routes import register_routes as register_auth_routes
from routes.dashboard_routes import register_routes as register_dashboard_routes
from routes.solicitudes_routes import register_routes as register_solicitudes_routes
from routes.plantillas_routes import register_routes as register_plantillas_routes
from routes.usuarios_routes import register_routes as register_usuarios_routes
from routes.reportes_routes import register_routes as register_reportes_routes
from routes.configuracion_routes import register_routes as register_configuracion_routes
from routes.documentos_routes import register_routes as register_documentos_routes

if getattr(sys, "frozen", False):
    BASE_DIR_FROZEN = Path(sys._MEIPASS)
    USER_DIR = Path(os.path.dirname(sys.executable))
else:
    BASE_DIR_FROZEN = BASE_DIR
    USER_DIR = BASE_DIR

app = Flask(__name__)
app.secret_key = SECRET_KEY
app.template_folder = str(BASE_DIR_FROZEN / "templates")
app.static_folder = str(BASE_DIR_FROZEN / "static")

# Registro de rutas
register_auth_routes(app)
register_dashboard_routes(app)
register_solicitudes_routes(app)
register_plantillas_routes(app)
register_usuarios_routes(app)
register_reportes_routes(app)
register_configuracion_routes(app)
register_documentos_routes(app)


def open_browser():
    webbrowser.open_new("http://127.0.0.1:5000/")


with app.app_context():
    connection = db()
    ensure_solicitudes_schema(connection)
    ensure_config_schema(connection)
    connection.close()
    ensure_reportes_schema()

if __name__ == "__main__":
    if os.environ.get("WERKZEUG_RUN_MAIN") != "true":
        Timer(1.5, open_browser).start()
    app.run(host="127.0.0.1", port=5000, debug=True)

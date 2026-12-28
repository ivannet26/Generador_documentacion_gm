# Servicio de sincronización de solicitudes desde Google Sheets.

import time

import pandas as pd

from services.config import (
    SHEETS_CSV_URL,
    ACTIVIDADES_POR_CARRERA,
    MAP_INSTITUCIONES,
    MAP_FACULTADES,
    MAP_CARRERAS,
)
from services.db import db, ensure_solicitudes_schema, db_mysql_gmingenieros
from services.utils import s, upper, formatear_fecha_latam, buscar_id, ahora


def _detectar_tipo(tipo_raw: str) -> str:
    if "CONSTANCIA" in tipo_raw:
        return "CONST"
    if "PRE-PROFESIONALES" in tipo_raw or "PRE PROFESIONALES" in tipo_raw:
        return "CERT_PRAC_PRE"
    if "PROFESIONALES" in tipo_raw:
        return "CERT_PRAC_PROF"
    if "TRABAJO" in tipo_raw:
        return "CERT_TRAB"
    if "ACEPTACION" in tipo_raw:
        return "CART_ACEPT"
    if "RECOMENDACION" in tipo_raw:
        return "CART_RECOM"
    if "RECONOCIMIENTO" in tipo_raw:
        return "CERT_RECON"
    return "CERT"


def _resolver_actividades(carrera_excel: str, row) -> str:
    encontrado = ""
    for carrera_mapeada, texto_actividades in ACTIVIDADES_POR_CARRERA.items():
        if carrera_mapeada in carrera_excel or carrera_excel in carrera_mapeada:
            encontrado = texto_actividades
            break

    actividades_otro = s(row.get("ACTIVIDADES(SI ELEGISTE OTROS)"))
    if actividades_otro:
        return actividades_otro
    if encontrado:
        return encontrado
    return s(row.get("ACTIVIDADES"))


def sincronizar_solicitudes():
    """Lee Google Sheets y sincroniza solicitudes.
    Retorna (categoria_flash, mensaje).
    """
    try:
        url_con_cache_breaker = f"{SHEETS_CSV_URL}&cache_buster={int(time.time())}"
        df = pd.read_csv(url_con_cache_breaker)
        df.columns = df.columns.str.strip()
    except Exception as e:
        return ("error", f"Error al conectar con Google Sheets: {e}")

    conn = db()
    ensure_solicitudes_schema(conn)
    cur = conn.cursor()

    try:
        conn_gm = db_mysql_gmingenieros()
        cur_gm = conn_gm.cursor()
    except Exception as e:
        conn.close()
        return ("error", f"Error al conectar con BD gmingenieros: {e}")

    nuevos = duplicados = errores = omitidos = 0

    for _, row in df.iterrows():
        marca = s(row.get("Marca temporal"))
        documento = s(row.get("N° DOCUMENTO"))
        if not documento or not marca:
            continue

        tipo_raw = upper(row.get("Seleccione lo que desea solicitar"))
        tipo = _detectar_tipo(tipo_raw)

        # Dedupe por solicitud real (no por persona): misma marca+documento+tipo
        existe = cur.execute(
            "SELECT 1 FROM solicitudes WHERE marca_temporal = ? AND documento = ? AND tipo_documento = ?",
            (marca, documento, tipo),
        ).fetchone()
        if existe:
            duplicados += 1
            continue

        estado_inicial = "RECIBIDO"
        try:
            cur_gm.execute("SELECT 1 FROM empleados WHERE dni = %s", (documento,))
            if cur_gm.fetchone():
                estado_inicial = "IGNORADO"
                omitidos += 1
        except Exception as e:
            print(e)

        nombres = upper(row.get("NOMBRES"))
        apellidos = upper(row.get("APELLIDOS"))
        f_inicio = formatear_fecha_latam(row.get("Fecha de inicio (dd/mm/yyyy)"))
        f_fin = formatear_fecha_latam(row.get("Fecha de fin (dd/mm/yyyy)"))
        uni = upper(row.get("NOMBRE DE LA UNIVERSIDAD O INSTITUTO"))
        cod_alumno = s(row.get("CODIGO DE ALUMNO"))
        facultad = upper(row.get("FACULTAD"))
        carrera_excel = upper(row.get("CARRERA"))
        carrera_especificar = upper(row.get("ESPECIFICAR CARRERA(OTROS)"))
        if carrera_especificar:
            carrera_excel = carrera_especificar
        ciclo = s(row.get("CICLO"))
        cargo = upper(row.get("CARGO"))
        actividades_final = _resolver_actividades(carrera_excel, row)
        correo = s(
            row.get("CORREO ELECTRONICO")
            or row.get("CORREO ELECTRÓNICO")
            or row.get("Dirección de correo electrónico")
            or ""
        )
        sheet_uid = f"{marca}|{documento}|{tipo}"

        try:
            cur.execute(
                """
                INSERT INTO solicitudes (
                    sheet_uid, marca_temporal, correo, correo_solicitante, tipo_documento,
                    nombres, apellidos, documento,
                    fecha_inicio, fecha_fin,
                    universidad, codigo_alumno, facultad, carrera, ciclo, cargo,
                    actividades, estado, creado_en, actualizado_en
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    sheet_uid, marca, correo, correo, tipo,
                    nombres, apellidos, documento,
                    f_inicio, f_fin,
                    uni, cod_alumno, facultad, carrera_excel, ciclo, cargo,
                    actividades_final, estado_inicial, ahora(), ahora(),
                ),
            )

            if estado_inicial == "RECIBIDO":
                nuevos += 1
                try:
                    dni = (documento or "").strip()[:20]
                    nombres_db = (nombres or "").strip()[:120]
                    apellidos_db = (apellidos or "").strip()[:120]
                    correo_db = (correo or "").strip()[:120]
                    cod_alumno_db = (cod_alumno or "").strip()[:50]
                    ciclo_db = (ciclo or "").strip()[:20]

                    id_uni = buscar_id(uni, MAP_INSTITUCIONES)
                    id_facultad = buscar_id(facultad, MAP_FACULTADES)
                    id_carrera = buscar_id(carrera_excel, MAP_CARRERAS)
                    if not id_carrera:
                        id_carrera = 27

                    cur_gm.execute("SELECT IFNULL(MAX(IdEmpleado), 0) + 1 AS next_id FROM empleados")
                    next_id = cur_gm.fetchone()["next_id"]
                    cur_gm.execute(
                        """
                        INSERT INTO empleados (
                            IdEmpleado, Dni, Nombres, Apellidos, Correo,
                            CodigoEstudiante, Ciclo, estado,
                            IdInstitucionEducativa, IdFacultad, IdCarrera
                        )
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        """,
                        (
                            next_id, dni, nombres_db, apellidos_db, correo_db,
                            cod_alumno_db, ciclo_db, "1",
                            id_uni, id_facultad, id_carrera,
                        ),
                    )
                except Exception as error_mysql:
                    print(f"[sync] No se pudo guardar empleado (DNI={documento!r}): {error_mysql}")
        except Exception as e:
            print(f"Error general de inserción: {e}")
            errores += 1

    conn_gm.commit()
    conn_gm.close()
    conn.commit()
    conn.close()

    registrados_bd = nuevos + omitidos
    if errores > 0:
        return (
            "warning",
            f"Sincronización: {nuevos} nuevos, {omitidos} ignorados, {registrados_bd} registrados en la bd. {errores} errores.",
        )
    return (
        "success",
        f"Sincronización exitosa: {nuevos} nuevos, {omitidos} ignorados, {duplicados} duplicados, {registrados_bd} registrados en la bd.",
    )

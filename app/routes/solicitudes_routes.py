# Rutas de solicitudes (listado, detalle, estados, emisión y sincronización).

import os
import uuid
from datetime import datetime
from pathlib import Path

from flask import render_template, request, redirect, url_for, flash, session, send_file
from docx import Document

from services.config import BASE_DIR, PLANT_CERT_DIR, PLANT_CONST_DIR
from services.auth import login_required, usuario_actual
from services.db import (
    db, db_mysql, ensure_solicitudes_schema, ensure_reportes_schema,
    get_solicitud_por_id, get_historial, get_config,
)
from services.utils import ahora, s, normalizar_texto, parse_form_datetime_to_iso
from services.sync_service import sincronizar_solicitudes


def register_routes(app):
    @app.get("/solicitudes")
    @login_required
    def solicitudes():
        estado = (request.args.get("estado") or "").strip().upper()
        tipo = (request.args.get("tipo") or "").strip().upper()
        dni = (request.args.get("dni") or "").strip()
        desde = (request.args.get("desde") or "").strip()
        hasta = (request.args.get("hasta") or "").strip()
        conn = db()
        where = []
        params = []
        if estado:
            where.append("estado = ?")
            params.append(estado)
        if tipo:
            where.append("tipo_documento = ?")
            params.append(tipo)
        if dni:
            where.append("documento LIKE ?")
            params.append(f"%{dni}%")
        if desde:
            where.append("(marca_dt >= ? OR (marca_dt IS NULL AND creado_en >= ?))")
            params.append(desde + " 00:00:00")
            params.append(desde + " 00:00:00")
        if hasta:
            where.append("(marca_dt <= ? OR (marca_dt IS NULL AND creado_en <= ?))")
            params.append(hasta + " 23:59:59")
            params.append(hasta + " 23:59:59")
        sql = "SELECT * FROM solicitudes"
        if where:
            sql += " WHERE " + " AND ".join(where)
        sql += " ORDER BY id DESC LIMIT 500"
        rows = conn.execute(sql, params).fetchall()
        total = conn.execute("SELECT COUNT(*) AS n FROM solicitudes").fetchone()["n"]
        conn.close()
        return render_template(
            "solicitudes.html",
            active="solicitudes",
            solicitudes=rows,
            total=total,
            estados=["RECIBIDO", "PENDIENTE", "OBSERVADO", "REVISADO", "EMITIDO", "ANULADO"],
            filtros={"estado": estado, "tipo": tipo, "dni": dni, "desde": desde, "hasta": hasta}
        )


    @app.get("/solicitudes/<int:sid>")
    @login_required
    def solicitudes_detalle(sid):
        conn = db()
        sol = get_solicitud_por_id(conn, sid)
        conn.close()
        if not sol:
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        historial = get_historial(sid)
        return render_template("detalle.html", active="solicitudes", s=sol, historial=historial)


    def get_solicitud_por_id(conn, sid):
        return conn.execute("SELECT * FROM solicitudes WHERE id = ?", (sid,)).fetchone()


    def get_historial(sid):
        conn_my = db_mysql()
        try:
            with conn_my.cursor() as cur:
                cur.execute("""
                    SELECT * FROM historial_solicitud
                    WHERE solicitud_id = %s
                    ORDER BY id DESC
                """, (sid,))
                return cur.fetchall()
        except Exception as e:
            print(f"Error leyendo historial en MySQL: {e}")
            return []
        finally:
            conn_my.close()


    @app.post("/solicitudes/<int:sid>/guardar")
    @login_required
    def solicitudes_guardar(sid):
        horas = (request.form.get("horas_totales") or "").strip()
        observ = (request.form.get("observaciones") or "").strip()
        conn = db()
        sol = get_solicitud_por_id(conn, sid)
        if not sol:
            conn.close()
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        cambios = []
        if (sol["horas_totales"] or "") != horas:
            cambios.append(f"Horas {sol['horas_totales'] or ''} -> {horas}")
        if (sol["observaciones"] or "") != observ:
            cambios.append("Observaciones actualizadas")
        conn.execute("UPDATE solicitudes SET horas_totales = ?, observaciones = ?, actualizado_en = ? WHERE id = ?", (horas, observ, ahora(), sid))
        conn.commit()
        conn.close()
        if cambios:
            add_historial(sid, sol["documento"] or "", session.get("nombre", "USUARIO"), "GUARDAR", " | ".join(cambios), f"{sol['nombres']} {sol['apellidos']}", sol["tipo_documento"])
        flash("Cambios guardados", "success")
        return redirect(url_for("solicitudes_detalle", sid=sid))


    @app.post("/solicitudes/<int:sid>/estado/observado")
    @login_required
    def solicitudes_marcar_observado(sid):
        conn = db()
        sol = get_solicitud_por_id(conn, sid)
        if not sol:
            conn.close()
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        conn.execute("UPDATE solicitudes SET estado = 'OBSERVADO', actualizado_en = ? WHERE id = ?", (ahora(), sid))
        conn.commit()
        conn.close()
        add_historial(sid, sol["documento"] or "", session.get("nombre", "USUARIO"), "OBSERVADO", "Marcado como OBSERVADO", f"{sol['nombres']} {sol['apellidos']}", sol["tipo_documento"])
        flash("Estado actualizado a OBSERVADO", "success")
        return redirect(url_for("solicitudes_detalle", sid=sid))


    @app.post("/solicitudes/<int:sid>/estado/revisado")
    @login_required
    def solicitudes_marcar_revisado(sid):
        conn = db()
        sol = get_solicitud_por_id(conn, sid)
        if not sol:
            conn.close()
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        conn.execute("UPDATE solicitudes SET estado = 'REVISADO', revisado_por = ?, fecha_revision = ?, actualizado_en = ? WHERE id = ?", (session.get("nombre", "USUARIO"), ahora(), ahora(), sid))
        conn.commit()
        conn.close()
        add_historial(sid, sol["documento"] or "", session.get("nombre", "USUARIO"), "REVISADO", "Marcado como REVISADO", f"{sol['nombres']} {sol['apellidos']}", sol["tipo_documento"])
        flash("Estado actualizado a REVISADO", "success")
        return redirect(url_for("solicitudes_detalle", sid=sid))


    @app.route("/solicitudes/<int:sid>/emitir", methods=['GET', 'POST'])
    @login_required
    def solicitudes_emitir(sid):
        conn = db()
        config = get_config(conn)
        sol = get_solicitud_por_id(conn, sid)
        if not sol:
            conn.close()
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        horas = str(sol["horas_totales"] or "").strip()
        if not horas:
            conn.close()
            flash("Antes de emitir, registra las horas totales", "error")
            return redirect(url_for("solicitudes_detalle", sid=sid))
        tipo_doc = sol["tipo_documento"]
        plantilla = None
        try:
            conn_my = db_mysql()
            with conn_my.cursor() as cur_my:
                cur_my.execute("""
                    SELECT ruta_docx FROM plantillas
                    WHERE tipo_documento = %s AND activo = 1
                    ORDER BY actualizado_en DESC LIMIT 1
                """, (tipo_doc,))
                plantilla = cur_my.fetchone()
            conn_my.close()
        except Exception as err_tpl:
            print(f"Error buscando plantilla en MySQL: {err_tpl}")
        if not plantilla:
            conn.close()
            flash(f"No hay plantilla activa para el tipo de documento {tipo_doc}", "error")
            return redirect(url_for("solicitudes_detalle", sid=sid))
        ruta_plantilla_abs = (BASE_DIR / plantilla["ruta_docx"]).resolve()
        try:
            doc = Document(ruta_plantilla_abs)
            reemplazos = {
                "{{NOMBRE_COMPLETO}}": f"{sol['nombres']} {sol['apellidos']}",
                "{{DNI}}": str(sol["documento"] or ""),
                "{{UNIVERSIDAD}}": str(sol["universidad"] or ""),
                "{{FACULTAD}}": str(sol["facultad"] or ""),
                "{{CARRERA}}": str(sol["carrera"] or ""),
                "{{CODIGO}}": str(sol["codigo_alumno"] or ""),
                "{{FECHA_INICIO}}": formatear_fecha_latam(sol["fecha_inicio"]),
                "{{FECHA_FIN}}": formatear_fecha_latam(sol["fecha_fin"]),
                "{{CARGO}}": str(sol["cargo"] or "ASISTENTE").upper(),
                "{{HORAS_TOTALES}}": str(horas),
                "{{ACTIVIDADES}}": str(sol["actividades"] or ""),
                "{{FECHA_EMISION}}": datetime.now().strftime("%d/%m/%Y")
            }

            def reemplazar_texto_en_parrafo(parrafo, reemplazos):
                texto_parrafo = parrafo.text
                for llave, valor in reemplazos.items():
                    if llave in texto_parrafo:
                        texto_parrafo = texto_parrafo.replace(llave, valor)
                if parrafo.text != texto_parrafo:
                    parrafo.clear()
                    parrafo.add_run(texto_parrafo)

            for parrafo in doc.paragraphs:
                reemplazar_texto_en_parrafo(parrafo, reemplazos)
            for tabla in doc.tables:
                for fila in tabla.rows:
                    for celda in fila.cells:
                        for parrafo in celda.paragraphs:
                            reemplazar_texto_en_parrafo(parrafo, reemplazos)

            nombre_archivo = f"{tipo_doc}_{sol['documento']}_{uuid.uuid4().hex[:6]}.docx"
            ruta_salida_dir = BASE_DIR / config["ruta_salida"]
            ruta_salida_dir.mkdir(parents=True, exist_ok=True)
            ruta_archivo_final = ruta_salida_dir / nombre_archivo
            doc.save(ruta_archivo_final)
            ruta_bd = str(ruta_archivo_final.relative_to(BASE_DIR)).replace("\\", "/")
        except Exception as e:
            conn.close()
            flash(f"Error al generar el documento: {e}", "error")
            return redirect(url_for("solicitudes_detalle", sid=sid))

        codigo_doc = f"{tipo_doc}-{sol['documento']}-{datetime.now().strftime('%y%m%d')}"
        conn.execute("""
            UPDATE solicitudes
            SET estado = 'EMITIDO', emitido_por = ?, fecha_emision = ?, actualizado_en = ?, codigo_documento = ?, ruta_pdf = ?
            WHERE id = ?
        """, (session.get("nombre", "USUARIO"), ahora(), ahora(), codigo_doc, ruta_bd, sid))
        conn.commit()
        conn.close()

        add_historial(sid, sol["documento"] or "", session.get("nombre", "USUARIO"), "EMISION", "Documento generado y EMITIDO", f"{sol['nombres']} {sol['apellidos']}", sol["tipo_documento"])

        try:
            conn_my = db_mysql()
            with conn_my.cursor() as cur:
                nombre_completo = f"{sol['nombres']} {sol['apellidos']}"
                cur.execute("SELECT id FROM reportes WHERE solicitud_id = %s", (sid,))
                existe = cur.fetchone()
                if existe:
                    cur.execute("""
                        UPDATE reportes
                        SET estado = 'EMITIDO',
                            codigo_documento = %s,
                            nombre_completo = %s,
                            documento = %s,
                            tipo_documento = %s,
                            fecha_emision = %s,
                            emitido_por = %s,
                            ruta_pdf = %s
                        WHERE solicitud_id = %s
                    """, (
                        codigo_doc, nombre_completo, sol['documento'], tipo_doc,
                        ahora(), session.get("nombre", "USUARIO"), ruta_bd, sid
                    ))
                else:
                    cur.execute("""
                        INSERT INTO reportes
                            (solicitud_id, codigo_documento, nombre_completo, documento,
                             tipo_documento, estado, fecha_emision, emitido_por, ruta_pdf)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        sid, codigo_doc, nombre_completo, sol['documento'], tipo_doc,
                        'EMITIDO', ahora(), session.get("nombre", "USUARIO"), ruta_bd
                    ))
            conn_my.commit()
            conn_my.close()
        except Exception as e:
            flash(f"Advertencia: Documento generado, pero hubo un error en MySQL: {e}", "warning")
            print(f"ERROR DETALLADO REPORTES: {repr(e)}")

        flash("Solicitud marcada como EMITIDO y documento generado", "success")
        return redirect(url_for("solicitudes_detalle", sid=sid))

    @app.post("/solicitudes/<int:sid>/anular")
    @login_required
    def solicitudes_anular(sid):
        conn = db()
        sol = get_solicitud_por_id(conn, sid)
        if not sol:
            conn.close()
            flash("Solicitud no encontrada", "error")
            return redirect(url_for("solicitudes"))
        conn.execute("UPDATE solicitudes SET estado = 'ANULADO', actualizado_en = ? WHERE id = ?", (ahora(), sid))
        conn.commit()
        conn.close()
        add_historial(sid, sol["documento"] or "", session.get("nombre", "USUARIO"), "ANULADO", "Solicitud ANULADA", f"{sol['nombres']} {sol['apellidos']}", sol["tipo_documento"])
        try:
            conn_my = db_mysql()
            with conn_my.cursor() as cur:
                cur.execute("UPDATE reportes SET estado = 'ANULADO' WHERE solicitud_id = %s", (sid,))
            conn_my.commit()
            conn_my.close()
        except Exception as e:
            print(f"Error al anular reporte en MySQL: {e}")
        flash("Solicitud anulada", "success")
        return redirect(url_for("solicitudes_detalle", sid=sid))


    @app.post("/solicitudes/sincronizar")
    @login_required
    def solicitudes_sincronizar():
        from services.sync_service import sincronizar_solicitudes
        categoria, mensaje = sincronizar_solicitudes()
        flash(mensaje, categoria)
        return redirect(url_for("solicitudes"))
        conn = db()
        ensure_solicitudes_schema(conn)
        cur = conn.cursor()
        try:
            conn_gm = db_mysql_gmingenieros()
            cur_gm = conn_gm.cursor()
        except Exception as e:
            conn.close()
            flash(f"Error al conectar con BD gmingenieros: {e}", "error")
            return redirect(url_for("solicitudes"))
        nuevos = duplicados = errores = omitidos = 0
        for _, row in df.iterrows():
            marca = s(row.get("Marca temporal"))
            documento = s(row.get("N° DOCUMENTO"))
            if not documento or not marca:
                continue
            existe = cur.execute("SELECT 1 FROM solicitudes WHERE documento = ?", (documento,)).fetchone()
            if existe:
                duplicados += 1
                continue
            estado_inicial = 'RECIBIDO'
            try:
                cur_gm.execute("SELECT 1 FROM empleados WHERE dni = %s", (documento,))
                if cur_gm.fetchone():
                    estado_inicial = 'IGNORADO'
                    omitidos += 1
            except Exception as e:
                print(e)
            tipo_raw = upper(row.get("Seleccione lo que desea solicitar"))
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
            actividades_final = ""
            encontrado = False
            for carrera_mapeada, texto_actividades in ACTIVIDADES_POR_CARRERA.items():
                if carrera_mapeada in carrera_excel or carrera_excel in carrera_mapeada:
                    actividades_final = texto_actividades
                    encontrado = True
                    break
            actividades_otro = s(row.get("ACTIVIDADES(SI ELEGISTE OTROS)"))
            if actividades_otro:
                actividades_final = actividades_otro
            elif not encontrado:
                actividades_final = s(row.get("ACTIVIDADES"))
            correo = s(row.get("CORREO ELECTRONICO") or row.get("CORREO ELECTRÓNICO") or row.get("Dirección de correo electrónico") or "")
            if "CONSTANCIA" in tipo_raw:
                tipo = "CONST"
            elif "PRE-PROFESIONALES" in tipo_raw or "PRE PROFESIONALES" in tipo_raw:
                tipo = "CERT_PRAC_PRE"
            elif "PROFESIONALES" in tipo_raw:
                tipo = "CERT_PRAC_PROF"
            elif "TRABAJO" in tipo_raw:
                tipo = "CERT_TRAB"
            elif "ACEPTACION" in tipo_raw:
                tipo = "CART_ACEPT"
            elif "RECOMENDACION" in tipo_raw:
                tipo = "CART_RECOM"
            elif "RECONOCIMIENTO" in tipo_raw:
                tipo = "CERT_RECON"
            else:
                tipo = "CERT"
            sheet_uid = f"{marca}|{documento}|{tipo}|{int(time.time())}"
            try:
                cur.execute("""
                    INSERT INTO solicitudes (
                        sheet_uid, marca_temporal, correo, correo_solicitante, tipo_documento,
                        nombres, apellidos, documento,
                        fecha_inicio, fecha_fin,
                        universidad, codigo_alumno, facultad, carrera, ciclo, cargo,
                        actividades, estado, creado_en, actualizado_en
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    sheet_uid, marca, correo, correo, tipo,
                    nombres, apellidos, documento,
                    f_inicio, f_fin,
                    uni, cod_alumno, facultad, carrera_excel, ciclo, cargo,
                    actividades_final, estado_inicial, ahora(), ahora()
                ))
                if estado_inicial == 'RECIBIDO':
                    nuevos += 1
                    try:
                        id_uni = buscar_id(uni, MAP_INSTITUCIONES)
                        id_facultad = buscar_id(facultad, MAP_FACULTADES)
                        id_carrera = buscar_id(carrera_excel, MAP_CARRERAS)
                        cur_gm.execute("SELECT IFNULL(MAX(IdEmpleado), 0) + 1 AS next_id FROM empleados")
                        next_id = cur_gm.fetchone()["next_id"]
                        if not id_carrera:
                            id_carrera = 27
                        cur_gm.execute("""
                            INSERT INTO empleados (
                                IdEmpleado, Dni, Nombres, Apellidos, Correo,
                                CodigoEstudiante, Ciclo, estado,
                                IdInstitucionEducativa, IdFacultad, IdCarrera
                            )
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        """, (
                            next_id, documento, nombres, apellidos, correo,
                            cod_alumno, ciclo, '1',
                            id_uni, id_facultad, id_carrera
                        ))
                    except Exception as error_mysql:
                        print(f"Error al guardar en la tabla empleados (MySQL): {error_mysql}")
            except Exception as e:
                print(f"Error general de inserción: {e}")
                errores += 1
        conn_gm.commit()
        conn_gm.close()
        conn.commit()
        conn.close()
        registrados_bd = nuevos + omitidos
        if errores > 0:
            flash(f"Sincronización: {nuevos} nuevos, {omitidos} ignorados, {registrados_bd} registrados en la bd. {errores} errores.", "warning")
        else:
            flash(f"Sincronización exitosa: {nuevos} nuevos, {omitidos} ignorados, {duplicados} duplicados, {registrados_bd} registrados en la bd.", "success")
        return redirect(url_for("solicitudes"))


import io
import json
import os
from datetime import datetime
from functools import wraps
from flask import Flask, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from werkzeug.utils import secure_filename
from base_datos import (
    ADMIN_CONFIG,
    actualizar_matricula,
    agregar_estudiante_manual,
    cargar_datos_excel,
    cedula_pertenece_a_otro_acudiente,
    crear_tablas,
    obtener_matricula_por_tarjeta,
    obtener_todas_matriculas,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "static", "uploads")
RUTA_EXCEL = os.path.join(BASE_DIR, "proyectomatr.xlsx")
EXTENSIONES_PERMITIDAS = {"png", "jpg", "jpeg", "webp", "pdf"}

MENSAJE_EXITO_MATRICULA = (
    "Matrícula enviada a secretaría de la institución Betsabé Espinal, "
    "pronto a revisar por secretaría."
)


def normalizar_fecha(fecha_texto):
    valor = str(fecha_texto or "").strip()
    if not valor or valor.lower() in {"nan", "nat", "none"}:
        return ""
    for formato in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(valor[:10], formato).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return valor


def _credenciales_admin_validas(usuario, clave):
    return (
        str(usuario or "").strip() == ADMIN_CONFIG["usuario"]
        and str(clave or "") == ADMIN_CONFIG["clave"]
    )


def _archivo_permitido(nombre_archivo):
    return "." in nombre_archivo and nombre_archivo.rsplit(".", 1)[1].lower() in EXTENSIONES_PERMITIDAS


def _guardar_archivo_campo(campo_nombre, tarjeta, actual_valor):
    archivo = request.files.get(campo_nombre)
    if archivo and archivo.filename and _archivo_permitido(archivo.filename):
        nombre_seguro = secure_filename(f"{tarjeta}_{campo_nombre}_{archivo.filename}")
        ruta_destino = os.path.join(app.config["UPLOAD_FOLDER"], nombre_seguro)
        archivo.save(ruta_destino)
        return nombre_seguro
    return actual_valor or ""


app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "clave-secreta-matriculas-2027")
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

crear_tablas()


def _parsear_formatos(raw_json):
    if not raw_json:
        return {}
    try:
        data = json.loads(raw_json)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _enriquecer_registro(reg):
    if not reg:
        return None
    copia = dict(reg)
    copia["formatos"] = _parsear_formatos(copia.get("datos_formatos"))
    return copia


def admin_requerido(vista):
    @wraps(vista)
    def envoltura(*args, **kwargs):
        if not session.get("es_admin"):
            return redirect(url_for("admin"))
        return vista(*args, **kwargs)

    return envoltura


def _resumen_admin(registros):
    total = len(registros)
    enviadas = sum(1 for r in registros if (r.get("estado") or "").lower() == "enviada")
    pendientes = total - enviadas
    return {
        "total": total,
        "enviadas": enviadas,
        "pendientes": pendientes,
    }


@app.route("/", methods=["GET", "POST"])
def index():
    error = None
    if request.method == "POST":
        tarjeta = request.form.get("tarjeta", "").strip()
        fecha_nac_acudiente = request.form.get("fecha_nac_acudiente", "").strip()

        if not tarjeta or not fecha_nac_acudiente:
            error = "Escribe la tarjeta de identidad del estudiante y la fecha de nacimiento del acudiente."
            return render_template(
                "inicio.html",
                error=error,
                registro=None,
                guardada=False,
                mensaje_guardado=None,
            )

        if tarjeta == ADMIN_CONFIG["identificacion"]:
            error = "Este número corresponde al acceso de administrador, no a un registro de matrícula."
            return render_template(
                "inicio.html",
                error=error,
                registro=None,
                guardada=False,
                mensaje_guardado=None,
            )

        registro_raw = obtener_matricula_por_tarjeta(tarjeta)
        if not registro_raw:
            error = f"No se encontró ninguna matrícula con la tarjeta {tarjeta}."
            return render_template(
                "inicio.html",
                error=error,
                registro=None,
                guardada=False,
                mensaje_guardado=None,
            )

        fecha_ingresada_norm = normalizar_fecha(fecha_nac_acudiente)
        fecha_registrada_norm = normalizar_fecha(registro_raw.get("fecha_nac_acudiente"))

        if fecha_registrada_norm and fecha_ingresada_norm != fecha_registrada_norm:
            error = "La fecha de nacimiento del acudiente no coincide con el registro."
            return render_template(
                "inicio.html",
                error=error,
                registro=None,
                guardada=False,
                mensaje_guardado=None,
            )

        registro = _enriquecer_registro(registro_raw)
        if not fecha_registrada_norm:
            registro["fecha_nac_acudiente"] = fecha_ingresada_norm

        return render_template(
            "inicio.html",
            error=None,
            registro=registro,
            guardada=False,
            mensaje_guardado=None,
        )

    return render_template(
        "inicio.html",
        error=None,
        registro=None,
        guardada=False,
        mensaje_guardado=None,
    )


@app.route("/guardar", methods=["POST"])
def guardar():
    tarjeta = request.form.get("tarjeta", "").strip()
    nombre_estudiante = request.form.get("nombre_estudiante", "").strip()
    acudiente = request.form.get("acudiente", "").strip()
    cedula_acudiente = request.form.get("cedula_acudiente", "").strip()
    fecha_nac_acudiente = normalizar_fecha(request.form.get("fecha_nac_acudiente", ""))
    compromiso = request.form.get("compromiso", "").strip()
    pae = request.form.get("pae", "").strip()
    autorizacion_imagen = request.form.get("autorizacion_imagen", "").strip()
    firma_canvas = request.form.get("firma_canvas", "").strip()

    campos_formato = [
        "grado_2027",
        "grupo_2027",
        "fecha_diligenciamiento",
        "fecha_firma_compromiso",
        "ie_pae",
        "sede_pae",
        "edad_fecha_pae",
        "jornada_pae",
        "parentesco_acudiente",
        "telefono_acudiente",
        "motivo_no_pae",
        "fecha_recepcion_pae",
        "obs_pae",
        "lugar_imagen",
        "contacto_imagen",
        "eps_nombre",
        "datos_basicos_1",
        "tipo_sangre",
        "direccion_residencia",
        "estrato",
        "simpade_vive_solo",
        "simpade_embarazo",
        "simpade_trabajo",
        "simpade_maternidad_paternidad",
        "victima_discriminacion",
        "desea_estudiar",
        "tipo_vivienda",
        "servicios_basicos",
        "trayectoria_escolar",
        "nee_discapacidad",
        "asignaturas_pendientes",
        "estrategias_apoyo",
        "plantel_anterior",
        "correo_acudiente",
    ]
    datos_formatos_dict = {
        k: request.form.get(k, "").strip() for k in campos_formato if request.form.get(k, "").strip()
    }

    actual = obtener_matricula_por_tarjeta(tarjeta) if tarjeta else None
    cedula_registrada = (actual.get("cedula_acudiente") or "").strip() if actual else ""

    if not cedula_acudiente:
        registro_error = _enriquecer_registro(actual) or {"tarjeta": tarjeta}
        registro_error["formatos"] = datos_formatos_dict
        return render_template(
            "inicio.html",
            error="Debes ingresar la cédula de ciudadanía del acudiente del estudiante.",
            registro=registro_error,
            guardada=False,
            mensaje_guardado=None,
        )

    if (cedula_registrada and cedula_acudiente != cedula_registrada) or (
        tarjeta and cedula_pertenece_a_otro_acudiente(tarjeta, cedula_acudiente)
    ):
        registro_error = _enriquecer_registro(actual) or {"tarjeta": tarjeta}
        registro_error.update(
            {
                "cedula_acudiente": cedula_acudiente,
                "compromiso": compromiso or registro_error.get("compromiso", ""),
                "pae": pae or registro_error.get("pae", ""),
                "autorizacion_imagen": autorizacion_imagen or registro_error.get("autorizacion_imagen", ""),
                "formatos": datos_formatos_dict,
            }
        )
        return render_template(
            "inicio.html",
            error="Esa no es la cédula de identidad del acudiente del estudiante.",
            registro=registro_error,
            guardada=False,
            mensaje_guardado=None,
        )

    nombre_archivo_general = _guardar_archivo_campo(
        "documento_firma", tarjeta, actual.get("documento_firma", "") if actual else ""
    )
    arch_compromiso = _guardar_archivo_campo(
        "archivo_compromiso", tarjeta, actual.get("archivo_compromiso", "") if actual else ""
    )
    arch_pae = _guardar_archivo_campo(
        "archivo_pae", tarjeta, actual.get("archivo_pae", "") if actual else ""
    )
    arch_imagen = _guardar_archivo_campo(
        "archivo_imagen", tarjeta, actual.get("archivo_imagen", "") if actual else ""
    )
    arch_eps = _guardar_archivo_campo(
        "archivo_eps", tarjeta, actual.get("archivo_eps", "") if actual else ""
    )
    arch_simpade = _guardar_archivo_campo(
        "archivo_simpade", tarjeta, actual.get("archivo_simpade", "") if actual else ""
    )

    firma_canvas_final = firma_canvas or (actual.get("firma_canvas", "") if actual else "")
    datos_formatos_json = (
        json.dumps(datos_formatos_dict, ensure_ascii=False)
        if datos_formatos_dict
        else (actual.get("datos_formatos", "") if actual else "")
    )

    compromiso_final = compromiso or (actual.get("compromiso") if actual else "si")
    pae_final = pae or (actual.get("pae") if actual else "no")
    autorizacion_final = autorizacion_imagen or (actual.get("autorizacion_imagen") if actual else "si")

    if tarjeta:
        actualizar_matricula(
            tarjeta=tarjeta,
            nombre_estudiante=nombre_estudiante or (actual.get("nombre_estudiante") if actual else ""),
            acudiente=acudiente or (actual.get("acudiente") if actual else ""),
            cedula_acudiente=cedula_acudiente or cedula_registrada,
            fecha_nac_acudiente=fecha_nac_acudiente or (actual.get("fecha_nac_acudiente") if actual else ""),
            compromiso=compromiso_final,
            pae=pae_final,
            autorizacion_imagen=autorizacion_final,
            documento_firma=nombre_archivo_general,
            archivo_compromiso=arch_compromiso,
            archivo_pae=arch_pae,
            archivo_imagen=arch_imagen,
            archivo_eps=arch_eps,
            archivo_simpade=arch_simpade,
            firma_canvas=firma_canvas_final,
            datos_formatos=datos_formatos_json,
            estado="Enviada",
        )

    registro_raw = obtener_matricula_por_tarjeta(tarjeta) or {
        "tarjeta": tarjeta,
        "nombre_estudiante": nombre_estudiante,
        "acudiente": acudiente,
        "cedula_acudiente": cedula_acudiente,
        "fecha_nac_acudiente": fecha_nac_acudiente,
        "compromiso": compromiso_final,
        "pae": pae_final,
        "autorizacion_imagen": autorizacion_final,
        "documento_firma": nombre_archivo_general,
        "archivo_compromiso": arch_compromiso,
        "archivo_pae": arch_pae,
        "archivo_imagen": arch_imagen,
        "archivo_eps": arch_eps,
        "archivo_simpade": arch_simpade,
        "firma_canvas": firma_canvas_final,
        "datos_formatos": datos_formatos_json,
        "estado": "Enviada",
    }

    return render_template(
        "inicio.html",
        error=None,
        registro=_enriquecer_registro(registro_raw),
        guardada=True,
        mensaje_guardado=MENSAJE_EXITO_MATRICULA,
    )


@app.route("/admin", methods=["GET", "POST"])
def admin():
    error = None
    if request.method == "POST":
        usuario = request.form.get("usuario", "").strip()
        clave = request.form.get("clave", "")

        if _credenciales_admin_validas(usuario, clave):
            session["es_admin"] = True
            session["admin_nombre"] = ADMIN_CONFIG["nombre"]
            return redirect(url_for("panel_admin"))

        error = "El usuario o la clave de administrador no son correctos."

    registros = [_enriquecer_registro(r) for r in obtener_todas_matriculas()] if session.get("es_admin") else []
    resumen = _resumen_admin(registros) if session.get("es_admin") else None
    mensaje_sync = session.pop("mensaje_sync", None) if session.get("es_admin") else None

    return render_template(
        "admin.html",
        es_admin=bool(session.get("es_admin")),
        admin_nombre=session.get("admin_nombre") or ADMIN_CONFIG["nombre"],
        error=error,
        registros=registros,
        resumen=resumen,
        mensaje_sync=mensaje_sync,
    )


@app.route("/panel-admin")
@admin_requerido
def panel_admin():
    registros = [_enriquecer_registro(r) for r in obtener_todas_matriculas()]
    resumen = _resumen_admin(registros)
    mensaje_sync = session.pop("mensaje_sync", None)
    return render_template(
        "admin.html",
        es_admin=True,
        admin_nombre=session.get("admin_nombre") or ADMIN_CONFIG["nombre"],
        error=None,
        registros=registros,
        resumen=resumen,
        mensaje_sync=mensaje_sync,
    )


@app.route("/agregar-estudiante", methods=["POST"])
@admin_requerido
def agregar_estudiante():
    usuario_confirm = request.form.get("usuario_confirm", "").strip()
    clave_confirm = request.form.get("clave_confirm", "")

    if not _credenciales_admin_validas(usuario_confirm, clave_confirm):
        session["mensaje_sync"] = (
            "No se pudo agregar el estudiante: debes ingresar nuevamente tu usuario y clave correctos."
        )
        return redirect(url_for("panel_admin"))

    tarjeta = request.form.get("tarjeta", "").strip()
    nombre_estudiante = request.form.get("nombre_estudiante", "").strip()
    acudiente = request.form.get("acudiente", "").strip()
    cedula_acudiente = request.form.get("cedula_acudiente", "").strip()
    fecha_nac_acudiente = normalizar_fecha(request.form.get("fecha_nac_acudiente", ""))

    ok, mensaje = agregar_estudiante_manual(
        tarjeta=tarjeta,
        nombre_estudiante=nombre_estudiante,
        acudiente=acudiente,
        cedula_acudiente=cedula_acudiente,
        fecha_nac_acudiente=fecha_nac_acudiente,
    )
    session["mensaje_sync"] = mensaje if ok else f"No se pudo agregar: {mensaje}"
    return redirect(url_for("panel_admin"))


@app.route("/recargar-excel", methods=["POST"])
@admin_requerido
def recargar_excel():
    nuevos = cargar_datos_excel(RUTA_EXCEL)
    session["mensaje_sync"] = (
        f"Sincronización con Excel completada: se agregaron {nuevos} estudiante(s) nuevo(s)."
    )
    return redirect(url_for("panel_admin"))


@app.route("/exportar-excel")
@admin_requerido
def exportar_excel():
    registros = [_enriquecer_registro(r) for r in obtener_todas_matriculas()]

    wb = Workbook()
    ws = wb.active
    ws.title = "Matriculas 2027"

    encabezados = [
        "Tarjeta Estudiante",
        "Nombre Estudiante",
        "Acudiente",
        "Cedula Acudiente",
        "Fecha Nac. Acudiente",
        "Compromiso",
        "PAE",
        "Autorizacion Imagen",
        "Estado",
        "Firma en Pantalla",
        "Archivo Compromiso",
        "Archivo PAE",
        "Archivo Imagen",
        "Certificado EPS",
        "Archivo SIMPADE/Inscripcion",
        "Archivo General",
        "Datos Formatos (Detalle)",
    ]

    ws.append(encabezados)

    fill_encabezado = PatternFill(start_color="1B2340", end_color="1B2340", fill_type="solid")
    fuente_encabezado = Font(color="FFFFFF", bold=True)

    for col_idx in range(1, len(encabezados) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = fill_encabezado
        celda.font = fuente_encabezado
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r in registros:
        fmt_dict = r.get("formatos") or {}
        detalle_fmt = " | ".join(f"{k}: {v}" for k, v in fmt_dict.items() if v)
        tiene_firma = "Sí" if r.get("firma_canvas") else "No"

        fila = [
            r.get("tarjeta", ""),
            r.get("nombre_estudiante", ""),
            r.get("acudiente", ""),
            r.get("cedula_acudiente", ""),
            r.get("fecha_nac_acudiente", ""),
            r.get("compromiso", ""),
            r.get("pae", ""),
            r.get("autorizacion_imagen", ""),
            r.get("estado", ""),
            tiene_firma,
            r.get("archivo_compromiso", ""),
            r.get("archivo_pae", ""),
            r.get("archivo_imagen", ""),
            r.get("archivo_eps", ""),
            r.get("archivo_simpade", ""),
            r.get("documento_firma", ""),
            detalle_fmt,
        ]
        ws.append(fila)

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val_str = str(cell.value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)

    buffer_excel = io.BytesIO()
    wb.save(buffer_excel)
    buffer_excel.seek(0)

    return send_file(
        buffer_excel,
        as_attachment=True,
        download_name="matriculas_betsabe_espinal_2027.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/logout-admin")
def logout_admin():
    session.pop("es_admin", None)
    session.pop("admin_nombre", None)
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True)
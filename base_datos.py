import os
import sqlite3
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "matriculas.db")

ADMIN_CONFIG = {
    "nombre": "Juan Pablo Mejia Rios",
    "identificacion": "1038480070",
    "fecha_nacimiento": "2010-12-18",
    "usuario": "juanbetsabe121810",
    "clave": "pablito121810",
}

ESTUDIANTES_INICIALES = [
    (
        "1063788183",
        "Brayan Diaz Arrieta",
        "Maria Camila Perez Villarreal",
        "",
        "1997-05-02",
        "No",
        "Aceptado",
        "Sí",
        "",
        "Pendiente",
    ),
    (
        "1038437582",
        "Oriana Cristina Rios Hernandez",
        "Eloina Hernandez",
        "21646794",
        "1954-06-10",
        "No",
        "Aceptado",
        "Sí",
        "",
        "Pendiente",
    ),
    (
        "1033500180",
        "Sofia Mendez Rios",
        "Oriana Cristina Rios Hernandez",
        "1038437582",
        "1988-05-03",
        "No",
        "Aceptado",
        "Sí",
        "",
        "Pendiente",
    ),
]


def conectar():
    conexion = sqlite3.connect(DB_PATH)
    conexion.row_factory = sqlite3.Row
    return conexion


def _asegurar_columnas(cursor):
    cursor.execute("PRAGMA table_info(matriculas)")
    columnas = {fila["name"] for fila in cursor.fetchall()}
    nuevas_columnas = {
        "cedula_acudiente": "TEXT DEFAULT ''",
        "documento_firma": "TEXT DEFAULT ''",
        "archivo_compromiso": "TEXT DEFAULT ''",
        "archivo_pae": "TEXT DEFAULT ''",
        "archivo_imagen": "TEXT DEFAULT ''",
        "archivo_eps": "TEXT DEFAULT ''",
        "archivo_simpade": "TEXT DEFAULT ''",
        "firma_canvas": "TEXT DEFAULT ''",
        "datos_formatos": "TEXT DEFAULT ''",
    }
    for col, definicion in nuevas_columnas.items():
        if col not in columnas:
            cursor.execute(f"ALTER TABLE matriculas ADD COLUMN {col} {definicion}")


def crear_tablas():
    conexion = conectar()
    cursor = conexion.cursor()

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS matriculas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tarjeta TEXT UNIQUE NOT NULL,
            nombre_estudiante TEXT NOT NULL,
            acudiente TEXT NOT NULL,
            cedula_acudiente TEXT DEFAULT '',
            fecha_nac_acudiente TEXT,
            pae TEXT DEFAULT 'No',
            compromiso TEXT DEFAULT 'Aceptado',
            autorizacion_imagen TEXT DEFAULT 'Sí',
            documento_firma TEXT DEFAULT '',
            archivo_compromiso TEXT DEFAULT '',
            archivo_pae TEXT DEFAULT '',
            archivo_imagen TEXT DEFAULT '',
            archivo_eps TEXT DEFAULT '',
            archivo_simpade TEXT DEFAULT '',
            firma_canvas TEXT DEFAULT '',
            datos_formatos TEXT DEFAULT '',
            estado TEXT DEFAULT 'Pendiente'
        )
        """
    )
    _asegurar_columnas(cursor)
    cursor.execute("DELETE FROM matriculas WHERE tarjeta = ?", (ADMIN_CONFIG["identificacion"],))

    for est in ESTUDIANTES_INICIALES:
        cursor.execute(
            """
            INSERT OR IGNORE INTO matriculas
            (tarjeta, nombre_estudiante, acudiente, cedula_acudiente, fecha_nac_acudiente,
             pae, compromiso, autorizacion_imagen, documento_firma, estado)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            est,
        )
        if est[3]:
            cursor.execute(
                """
                UPDATE matriculas
                SET cedula_acudiente = ?
                WHERE tarjeta = ? AND (cedula_acudiente IS NULL OR TRIM(cedula_acudiente) = '')
                """,
                (est[3], est[0]),
            )

    conexion.commit()
    conexion.close()
    cargar_datos_excel(os.path.join(BASE_DIR, "proyectomatr.xlsx"))


def cargar_datos_excel(ruta_excel=None):
    if ruta_excel is None:
        ruta_excel = os.path.join(BASE_DIR, "proyectomatr.xlsx")

    conexion = conectar()
    cursor = conexion.cursor()

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS matriculas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tarjeta TEXT UNIQUE NOT NULL,
            nombre_estudiante TEXT NOT NULL,
            acudiente TEXT NOT NULL,
            cedula_acudiente TEXT DEFAULT '',
            fecha_nac_acudiente TEXT,
            pae TEXT DEFAULT 'No',
            compromiso TEXT DEFAULT 'Aceptado',
            autorizacion_imagen TEXT DEFAULT 'Sí',
            documento_firma TEXT DEFAULT '',
            archivo_compromiso TEXT DEFAULT '',
            archivo_pae TEXT DEFAULT '',
            archivo_imagen TEXT DEFAULT '',
            archivo_eps TEXT DEFAULT '',
            archivo_simpade TEXT DEFAULT '',
            firma_canvas TEXT DEFAULT '',
            datos_formatos TEXT DEFAULT '',
            estado TEXT DEFAULT 'Pendiente'
        )
        """
    )
    _asegurar_columnas(cursor)
    cursor.execute("DELETE FROM matriculas WHERE tarjeta = ?", (ADMIN_CONFIG["identificacion"],))

    nuevos = 0
    if os.path.exists(ruta_excel):
        try:
            df = pd.read_excel(ruta_excel)
            for _, fila in df.iterrows():
                tarjeta_raw = fila.get("TI Estudiante", "")
                tarjeta = "" if pd.isna(tarjeta_raw) else str(tarjeta_raw).strip()
                if not tarjeta or tarjeta == ADMIN_CONFIG["identificacion"]:
                    continue

                nombre_raw = fila.get("Nombre Estudiante", "")
                nombre = "" if pd.isna(nombre_raw) else str(nombre_raw).strip()

                acudiente_raw = fila.get("Acudiente", "")
                acudiente = "" if pd.isna(acudiente_raw) else str(acudiente_raw).strip()

                cedula_raw = fila.get("Cedula Acudiente", fila.get("Cédula Acudiente", ""))
                cedula_acudiente = "" if pd.isna(cedula_raw) else str(cedula_raw).strip()

                fecha_raw = fila.get("Fecha Nacimiento Acudiente", "")
                fecha_acudiente = "" if pd.isna(fecha_raw) else str(fecha_raw).strip()

                if tarjeta and nombre:
                    cursor.execute(
                        """
                        INSERT OR IGNORE INTO matriculas
                        (tarjeta, nombre_estudiante, acudiente, cedula_acudiente, fecha_nac_acudiente,
                         pae, compromiso, autorizacion_imagen, documento_firma, estado)
                        VALUES (?, ?, ?, ?, ?, 'No', 'Aceptado', 'Sí', '', 'Pendiente')
                        """,
                        (tarjeta, nombre, acudiente, cedula_acudiente, fecha_acudiente),
                    )
                    nuevos += cursor.rowcount
                    if cedula_acudiente:
                        cursor.execute(
                            """
                            UPDATE matriculas
                            SET cedula_acudiente = ?
                            WHERE tarjeta = ? AND (cedula_acudiente IS NULL OR TRIM(cedula_acudiente) = '')
                            """,
                            (cedula_acudiente, tarjeta),
                        )
        except Exception as e:
            print(f"Nota: No se pudo cargar el Excel ({e})")

    conexion.commit()
    conexion.close()
    return nuevos


def obtener_matricula(tarjeta):
    conexion = conectar()
    cursor = conexion.cursor()
    _asegurar_columnas(cursor)
    cursor.execute("SELECT * FROM matriculas WHERE tarjeta = ?", (str(tarjeta).strip(),))
    fila = cursor.fetchone()
    conexion.close()
    return dict(fila) if fila else None


def obtener_matricula_por_tarjeta(tarjeta):
    return obtener_matricula(tarjeta)


def cedula_pertenece_a_otro_acudiente(tarjeta_actual, cedula_ingresada):
    ced = str(cedula_ingresada or "").strip()
    if not ced:
        return False
    conexion = conectar()
    cursor = conexion.cursor()
    _asegurar_columnas(cursor)
    cursor.execute(
        """
        SELECT tarjeta, acudiente FROM matriculas
        WHERE TRIM(cedula_acudiente) = ? AND tarjeta != ?
        """,
        (ced, str(tarjeta_actual).strip()),
    )
    fila = cursor.fetchone()
    conexion.close()
    return bool(fila)


def agregar_estudiante_manual(
    tarjeta,
    nombre_estudiante,
    acudiente,
    cedula_acudiente="",
    fecha_nac_acudiente="",
):
    tarjeta_limpia = str(tarjeta or "").strip()
    nombre_limpio = str(nombre_estudiante or "").strip()
    acudiente_limpio = str(acudiente or "").strip()
    cedula_limpia = str(cedula_acudiente or "").strip()
    fecha_limpia = str(fecha_nac_acudiente or "").strip()

    if not tarjeta_limpia or not nombre_limpio or not acudiente_limpio:
        return False, "Debes completar la tarjeta de identidad, el nombre del estudiante y el acudiente."

    if tarjeta_limpia == ADMIN_CONFIG["identificacion"]:
        return False, "Ese número corresponde al acceso de administrador."

    if obtener_matricula(tarjeta_limpia):
        return False, f"Ya existe un estudiante registrado con la tarjeta {tarjeta_limpia}."

    conexion = conectar()
    cursor = conexion.cursor()
    _asegurar_columnas(cursor)
    cursor.execute(
        """
        INSERT INTO matriculas
        (tarjeta, nombre_estudiante, acudiente, cedula_acudiente, fecha_nac_acudiente,
         pae, compromiso, autorizacion_imagen, documento_firma, estado)
        VALUES (?, ?, ?, ?, ?, 'No', 'Aceptado', 'Sí', '', 'Pendiente')
        """,
        (tarjeta_limpia, nombre_limpio, acudiente_limpio, cedula_limpia, fecha_limpia),
    )
    conexion.commit()
    conexion.close()
    return True, f"Estudiante {nombre_limpio} (TI {tarjeta_limpia}) agregado a la base de datos."


def actualizar_matricula(
    tarjeta,
    fecha_nac_acudiente="",
    compromiso="",
    pae="",
    autorizacion_imagen="",
    estado="Enviada",
    nombre_estudiante=None,
    acudiente=None,
    cedula_acudiente=None,
    documento_firma=None,
    archivo_compromiso=None,
    archivo_pae=None,
    archivo_imagen=None,
    archivo_eps=None,
    archivo_simpade=None,
    firma_canvas=None,
    datos_formatos=None,
):
    conexion = conectar()
    cursor = conexion.cursor()
    _asegurar_columnas(cursor)

    actual = obtener_matricula(tarjeta) or {}
    nombre_final = nombre_estudiante if nombre_estudiante is not None else actual.get("nombre_estudiante", "")
    acudiente_final = acudiente if acudiente is not None else actual.get("acudiente", "")
    cedula_final = cedula_acudiente if cedula_acudiente is not None else actual.get("cedula_acudiente", "")
    firma_final = documento_firma if documento_firma is not None else actual.get("documento_firma", "")
    arch_comp = archivo_compromiso if archivo_compromiso is not None else actual.get("archivo_compromiso", "")
    arch_pae = archivo_pae if archivo_pae is not None else actual.get("archivo_pae", "")
    arch_img = archivo_imagen if archivo_imagen is not None else actual.get("archivo_imagen", "")
    arch_eps = archivo_eps if archivo_eps is not None else actual.get("archivo_eps", "")
    arch_simpade = archivo_simpade if archivo_simpade is not None else actual.get("archivo_simpade", "")
    canvas_final = firma_canvas if firma_canvas is not None else actual.get("firma_canvas", "")
    formatos_final = datos_formatos if datos_formatos is not None else actual.get("datos_formatos", "")

    cursor.execute(
        """
        UPDATE matriculas
        SET nombre_estudiante = ?,
            acudiente = ?,
            cedula_acudiente = ?,
            fecha_nac_acudiente = ?,
            compromiso = ?,
            pae = ?,
            autorizacion_imagen = ?,
            documento_firma = ?,
            archivo_compromiso = ?,
            archivo_pae = ?,
            archivo_imagen = ?,
            archivo_eps = ?,
            archivo_simpade = ?,
            firma_canvas = ?,
            datos_formatos = ?,
            estado = ?
        WHERE tarjeta = ?
        """,
        (
            nombre_final,
            acudiente_final,
            cedula_final,
            fecha_nac_acudiente,
            compromiso,
            pae,
            autorizacion_imagen,
            firma_final,
            arch_comp,
            arch_pae,
            arch_img,
            arch_eps,
            arch_simpade,
            canvas_final,
            formatos_final,
            estado,
            str(tarjeta).strip(),
        ),
    )
    conexion.commit()
    conexion.close()


def obtener_todas_matriculas():
    conexion = conectar()
    cursor = conexion.cursor()
    _asegurar_columnas(cursor)
    cursor.execute("SELECT * FROM matriculas WHERE tarjeta != ?", (ADMIN_CONFIG["identificacion"],))
    filas = cursor.fetchall()
    conexion.close()
    return [dict(fila) for fila in filas]


if __name__ == "__main__":
    crear_tablas()
# app.py — LA COCINA: servidor web con Flask para la emision de certificados
# de Academia Horizonte. Reutiliza la logica validada en _validar_datos.py.
# El SALON (templates/ y static/) solo muestra informacion: no calcula ni decide.

# -*- coding: utf-8 -*-
import os
import sqlite3
from functools import wraps
from pathlib import Path

import pandas as pd
from flask import Flask, abort, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from _validar_datos import calcular_promedio, decidir_certificado, normalizar_id

# LADRILLO: VARIABLE -> ruta base del proyecto (donde está este archivo)
BASE_DIR = Path(__file__).resolve().parent

# LADRILLO: VARIABLE -> creamos la aplicacion Flask
app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "cambiar-esta-clave-en-produccion")

# LADRILLO: VARIABLES -> rutas de la Bodega (los Excel, solo lectura)
RUTA_MAESTRO = BASE_DIR / "Insumos" / "Maestro_Estudiantes.xlsx"
RUTA_EVALUACIONES = BASE_DIR / "Insumos" / "Registro_Evaluaciones.xlsx"

# En Vercel el sistema de archivos del proyecto es solo lectura.
# Por eso, para sqlite usamos /tmp en produccion serverless
# y mantenemos usuarios.db local cuando trabajamos en desarrollo.
if os.getenv("VERCEL"):
    RUTA_USUARIOS_DB = Path("/tmp/usuarios.db")
else:
    RUTA_USUARIOS_DB = BASE_DIR / "usuarios.db"


# ---------- LADRILLO: FUNCIONES (base local de usuarios) ----------
def abrir_db_usuarios():
    """Abre la base de usuarios y devuelve filas accesibles por nombre de columna."""
    conexion = sqlite3.connect(RUTA_USUARIOS_DB)
    conexion.row_factory = sqlite3.Row
    return conexion


def inicializar_usuarios():
    """Crea la tabla de usuarios y registra al admin inicial desde variables de entorno."""
    with abrir_db_usuarios() as conexion:
        conexion.execute(
            """
            CREATE TABLE IF NOT EXISTS usuarios (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                correo TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                rol TEXT NOT NULL,
                activo INTEGER NOT NULL DEFAULT 1,
                creado_en TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        admin_email = os.getenv("ADMIN_EMAIL", "").strip().lower()
        admin_hash = os.getenv("ADMIN_PASSWORD_HASH", "").strip()
        admin_password = os.getenv("ADMIN_PASSWORD", "").strip()

        if admin_email and (admin_hash or admin_password):
            existente = conexion.execute(
                "SELECT id, password_hash, rol, activo FROM usuarios WHERE correo = ?",
                (admin_email,),
            ).fetchone()

            hash_objetivo = admin_hash
            if not hash_objetivo:
                hash_objetivo = generate_password_hash(admin_password)

            if not existente:
                conexion.execute(
                    "INSERT INTO usuarios (correo, password_hash, rol) VALUES (?, ?, ?)",
                    (admin_email, hash_objetivo, "admin"),
                )
            else:
                debe_actualizar = existente["rol"] != "admin" or int(existente["activo"]) != 1

                if admin_hash and existente["password_hash"] != admin_hash:
                    debe_actualizar = True

                if admin_password and not check_password_hash(existente["password_hash"], admin_password):
                    debe_actualizar = True

                if debe_actualizar:
                    conexion.execute(
                        "UPDATE usuarios SET password_hash = ?, rol = 'admin', activo = 1 WHERE correo = ?",
                        (hash_objetivo, admin_email),
                    )


def buscar_usuario(correo):
    """Busca un usuario activo por correo."""
    correo_norm = correo.strip().lower()
    with abrir_db_usuarios() as conexion:
        return conexion.execute(
            "SELECT correo, password_hash, rol FROM usuarios WHERE correo = ? AND activo = 1",
            (correo_norm,),
        ).fetchone()


def contar_usuarios_activos():
    """Cuenta usuarios activos para saber si el acceso ya esta configurado."""
    with abrir_db_usuarios() as conexion:
        fila = conexion.execute("SELECT COUNT(*) AS total FROM usuarios WHERE activo = 1").fetchone()
    return int(fila["total"])


def crear_usuario_normal(correo, contrasena_plana):
    """Registra un usuario normal con hash de contrasena."""
    correo_norm = correo.strip().lower()
    hash_contrasena = generate_password_hash(contrasena_plana)
    with abrir_db_usuarios() as conexion:
        conexion.execute(
            "INSERT INTO usuarios (correo, password_hash, rol) VALUES (?, ?, ?)",
            (correo_norm, hash_contrasena, "normal"),
        )


# ---------- LADRILLO: FUNCIÓN (decorador para proteger rutas) ----------
def login_requerido(funcion):
    """Redirige al login cuando no hay sesion activa."""

    @wraps(funcion)
    def envoltura(*args, **kwargs):
        if not session.get("usuario_correo"):
            return redirect(url_for("login", next=request.path))
        return funcion(*args, **kwargs)

    return envoltura


def admin_requerido(funcion):
    """Permite acceso solo a usuarios con rol admin."""

    @wraps(funcion)
    def envoltura(*args, **kwargs):
        if session.get("usuario_rol") != "admin":
            abort(403)
        return funcion(*args, **kwargs)

    return envoltura


@app.context_processor
def inyectar_usuario_activo():
    """Hace disponible el usuario activo en todas las plantillas."""
    correo = session.get("usuario_correo")
    rol = session.get("usuario_rol")
    if not correo:
        return {"usuario_activo": None}
    return {
        "usuario_activo": {
            "correo": correo,
            "rol": rol,
        }
    }


# ---------- LADRILLO: FUNCIÓN (lee los dos Excel) ----------
def leer_datos():
    """Lee la Bodega y devuelve dos DataFrames con la identificacion normalizada."""
    df_maestro = pd.read_excel(RUTA_MAESTRO, sheet_name="Estudiantes")
    df_eval = pd.read_excel(RUTA_EVALUACIONES, sheet_name="Evaluaciones")
    # Normalizamos los ids (pueden llegar como texto o numero, con o sin espacios)
    df_maestro["id_norm"] = df_maestro["Identificacion"].map(normalizar_id)
    df_eval["id_norm"] = df_eval["Identificacion"].map(normalizar_id)
    return df_maestro, df_eval


# ---------- LADRILLO: FUNCIÓN (cruza los datos y calcula todo) ----------
def calcular_resultados(df_maestro, df_eval):
    """Cruza por Identificacion + Programa y devuelve:
    - certificados: un dict por estudiante (los emitibles y los que no),
    - inconsistencias: las 3 detectadas en la Fase 1,
    - conteos: totales por tipo de certificado (solo emitibles)."""

    # Diccionarios del maestro para completar datos del estudiante
    nombres = dict(zip(df_maestro["id_norm"], df_maestro["Nombre_Completo"]))
    correos = dict(zip(df_maestro["id_norm"], df_maestro["Correo"]))
    cohortes = dict(zip(df_maestro["id_norm"], df_maestro["Cohorte"]))

    certificados = []  # LADRILLO: VARIABLE de TIPO lista (un dict por grupo)
    # LADRILLO: BUCLE for -> un grupo de evaluaciones por (identificacion, programa)
    for (identificacion, programa), grupo in df_eval.groupby(["id_norm", "Programa"]):
        modulos = len(grupo)  # Modulos cursados = filas del grupo
        promedio = calcular_promedio(grupo["Nota"].tolist())  # LADRILLO: FUNCION reutilizada
        asistencia = calcular_promedio(grupo["Asistencia_Pct"].tolist())
        tipo = decidir_certificado(promedio, asistencia)  # LADRILLO: FUNCION reutilizada

        en_maestro = identificacion in nombres
        certificados.append({  # LADRILLO: VARIABLE de TIPO diccionario
            "identificacion": identificacion,
            "nombre": nombres.get(identificacion, "SIN REGISTRO EN MAESTRO"),
            "correo": correos.get(identificacion, ""),
            "programa": programa,
            "cohorte": cohortes.get(identificacion, ""),
            "modulos": modulos,
            "promedio": round(promedio, 2),  # Redondeo solo para mostrar
            "asistencia": round(asistencia, 2),
            "tipo": tipo,
            "emitible": en_maestro,  # LADRILLO: CONDICIONAL -> booleano
        })

    # ---------- INCONSISTENCIAS (las 3 detectadas en la Fase 1) ----------
    inconsistencias = []  # LADRILLO: VARIABLE de TIPO lista
    ids_maestro = set(df_maestro["id_norm"])
    ids_eval = set(df_eval["id_norm"])

    # 1) Estudiante del maestro SIN ninguna evaluacion
    sin_eval = df_maestro[~df_maestro["id_norm"].isin(ids_eval)]
    for _, fila in sin_eval.iterrows():  # LADRILLO: BUCLE for
        inconsistencias.append({
            "tipo": "Sin evaluaciones",
            "detalle": "Aparece en el maestro pero no tiene notas registradas; no genera certificado.",
            "identificacion": fila["id_norm"],
            "nombre": fila["Nombre_Completo"],
            "programa": fila["Programa"],
        })

    # 2) Con evaluaciones completas pero SIN registro en el maestro
    for c in certificados:  # LADRILLO: BUCLE for
        if not c["emitible"]:  # LADRILLO: CONDICIONAL
            inconsistencias.append({
                "tipo": "Sin registro en maestro",
                "detalle": "Tiene notas completas pero no existe en el maestro; sin nombre ni correo, el certificado no se emite.",
                "identificacion": c["identificacion"],
                "nombre": c["nombre"],
                "programa": c["programa"],
                "promedio": c["promedio"],
                "asistencia": c["asistencia"],
            })

    # 3) Certificado no emitido por asistencia insuficiente
    for c in certificados:  # LADRILLO: BUCLE for
        if c["emitible"] and c["tipo"] == "Sin certificado":  # LADRILLO: CONDICIONAL
            inconsistencias.append({
                "tipo": "Asistencia insuficiente",
                "detalle": "Asistencia promedio menor a 80; no recibe certificado.",
                "identificacion": c["identificacion"],
                "nombre": c["nombre"],
                "programa": c["programa"],
                "promedio": c["promedio"],
                "asistencia": c["asistencia"],
            })

    # ---------- CONTADORES de la pagina (solo certificados emitibles) ----------
    conteos = {  # LADRILLO: VARIABLE de TIPO diccionario
        "aprobacion": sum(1 for c in certificados if c["emitible"] and c["tipo"] == "Aprobacion"),
        "participacion": sum(1 for c in certificados if c["emitible"] and c["tipo"] == "Participacion"),
        "sin_certificado": sum(1 for c in certificados if c["emitible"] and c["tipo"] == "Sin certificado"),
    }

    return certificados, inconsistencias, conteos


# ---------- LADRILLO: rutas del servidor (la Cocina) ----------
@app.route("/login", methods=["GET", "POST"])
def login():
    """Pantalla de acceso por correo + contrasena."""
    if session.get("usuario_correo"):
        return redirect(url_for("index"))

    inicializar_usuarios()
    mensaje_error = ""

    if request.method == "POST":
        correo = request.form.get("correo", "").strip().lower()
        contrasena = request.form.get("contrasena", "")
        usuario = buscar_usuario(correo)

        if usuario and check_password_hash(usuario["password_hash"], contrasena):
            session.clear()
            session["usuario_correo"] = usuario["correo"]
            session["usuario_rol"] = usuario["rol"]

            destino = request.args.get("next")
            if destino:
                return redirect(destino)
            return redirect(url_for("index"))

        mensaje_error = "Correo o contraseña incorrectos."

    return render_template(
        "login.html",
        mensaje_error=mensaje_error,
        acceso_configurado=contar_usuarios_activos() > 0,
    )


@app.route("/logout", methods=["POST"])
def logout():
    """Cierra la sesion actual y vuelve al login."""
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_requerido
def index():
    """Pagina principal: contadores, filtro por programa y tabla de certificados."""
    df_maestro, df_eval = leer_datos()
    certificados, inconsistencias, conteos = calcular_resultados(df_maestro, df_eval)

    # Programas disponibles (los dos del maestro) para el filtro
    programas = sorted(df_maestro["Programa"].unique())

    # Filtro por programa elegido en la pagina (GET /?programa=...)
    filtro = request.args.get("programa", "Todos")
    if filtro == "Todos":  # LADRILLO: CONDICIONAL
        visibles = [c for c in certificados if c["emitible"]]
    else:
        visibles = [c for c in certificados if c["emitible"] and c["programa"] == filtro]

    es_admin = session.get("usuario_rol") == "admin"
    inconsistencias_visibles = inconsistencias if es_admin else []

    mensaje_ok = session.pop("mensaje_ok", "")
    mensaje_error = session.pop("mensaje_error", "")

    return render_template(
        "index.html",
        certificados=visibles,
        totales=conteos,
        inconsistencias=inconsistencias_visibles,
        puede_ver_inconsistencias=es_admin,
        es_admin=es_admin,
        programas=programas,
        filtro=filtro,
        mensaje_ok=mensaje_ok,
        mensaje_error=mensaje_error,
    )


@app.route("/admin/usuarios", methods=["POST"])
@login_requerido
@admin_requerido
def crear_usuario():
    """Alta de usuario normal realizada por un admin."""
    inicializar_usuarios()

    correo_nuevo = request.form.get("correo_nuevo", "").strip().lower()
    contrasena_nueva = request.form.get("contrasena_nueva", "")
    confirmar_contrasena = request.form.get("confirmar_contrasena", "")

    if not correo_nuevo or "@" not in correo_nuevo:
        session["mensaje_error"] = "Debes ingresar un correo valido."
        return redirect(url_for("index"))

    if len(contrasena_nueva) < 8:
        session["mensaje_error"] = "La contrasena debe tener al menos 8 caracteres."
        return redirect(url_for("index"))

    if contrasena_nueva != confirmar_contrasena:
        session["mensaje_error"] = "La confirmacion de contrasena no coincide."
        return redirect(url_for("index"))

    if buscar_usuario(correo_nuevo):
        session["mensaje_error"] = "Ese correo ya existe en el sistema."
        return redirect(url_for("index"))

    crear_usuario_normal(correo_nuevo, contrasena_nueva)
    session["mensaje_ok"] = "Usuario normal creado correctamente."
    return redirect(url_for("index"))


@app.route("/certificado/<identificacion>")
@login_requerido
def certificado(identificacion):
    """Ficha de un estudiante; devuelve 404 si la identificacion no existe."""
    df_maestro, df_eval = leer_datos()
    certificados, _, _ = calcular_resultados(df_maestro, df_eval)
    buscado = normalizar_id(identificacion)
    for c in certificados:  # LADRILLO: BUCLE for + CONDICIONAL
        if c["identificacion"] == buscado:
            return render_template("certificado.html", c=c)
    abort(404)


if __name__ == "__main__":
    # Arranca el servidor en http://localhost:5000
    # (activa debug=True mientras desarrollas; el .bat lo deja en False)
    app.run(host="127.0.0.1", port=5000, debug=False)

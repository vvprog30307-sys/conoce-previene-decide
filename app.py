from flask import Flask, render_template, jsonify, request, Response, url_for
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os



app = Flask(__name__)

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
ARCHIVO_EXCEL = os.path.join(BASE_DIR, "visitas.xlsx")


def registrar_visita():
    # Se crea el archivo.
    if not os.path.exists(ARCHIVO_EXCEL):
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Visitas"

        # Crea los encabezados del archivo de Excel.
        hoja.append([
            "Número de visita",
            "Fecha",
            "Hora"
        ])

        libro.save(ARCHIVO_EXCEL)

    # Abre el archivo de Excel.
    libro = load_workbook(ARCHIVO_EXCEL)
    hoja = libro["Visitas"]

    # Registra el número de visita.
    numero_visita = hoja.max_row

    # Obtiene la fecha y hora actuales.
    ahora = datetime.now()
    fecha = ahora.strftime("%d/%m/%Y")
    hora = ahora.strftime("%H:%M:%S")

    # Registra la visita.
    hoja.append([
        numero_visita,
        fecha,
        hora
    ])

    libro.save(ARCHIVO_EXCEL)

    return numero_visita


@app.route("/")
def index():
    # Registra una visita cada vez que se abre la página principal.
    total_visitas = registrar_visita()

    return render_template(
        "index.html",
        total_visitas=total_visitas
    )
@app.route("/tipos.html")
def inicio1():
    return render_template("tipos.html")
@app.route("/prevencion.html")
def inicio2():
    return render_template("prevencion.html")
@app.route("/mitos.html")
def inicio3():
    return render_template("mitos.html")
@app.route("/efectos.html")
def inicio4():
    return render_template("efectos.html")
@app.route("/ayuda.html")
def inicio5():
    return render_template("ayuda.html")
@app.route("/registro.html")
def inicio6():
    return render_template("registro.html")


@app.route("/registrar", methods=["POST"])
def registrar_alumno():
    numero_control = request.form.get("Id", "").strip()
    nombre = request.form.get("nombre", "").strip()
    edad = request.form.get("edad", "").strip()
    correo = request.form.get("correo", "").strip()
    grupo = request.form.get("grupo", "").strip()

    try:
        edad_numero = int(edad)
        if edad_numero < 1 or edad_numero > 120:
            raise ValueError
    except ValueError:
        return render_template(
            "registro.html",
            mensaje="Ingresa una edad válida.",
            tipo_mensaje="error"
        ), 400

    if not all([numero_control, nombre, correo, grupo]):
        return render_template(
            "registro.html",
            mensaje="Completa todos los campos.",
            tipo_mensaje="error"
        ), 400

    if os.path.exists(ARCHIVO_EXCEL):
        libro = load_workbook(ARCHIVO_EXCEL)
    else:
        libro = Workbook()
        libro.active.title = "Visitas"

    if "Alumnos" in libro.sheetnames:
        hoja = libro["Alumnos"]
    else:
        hoja = libro.create_sheet("Alumnos")
        hoja.append([
            "Número de control",
            "Nombre",
            "Edad",
            "Correo",
            "Grupo",
            "Fecha"
        ])

    hoja.append([
        numero_control,
        nombre,
        edad_numero,
        correo,
        grupo,
        datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ])
    libro.save(ARCHIVO_EXCEL)

    return render_template(
        "registro.html",
        mensaje="Alumno registrado correctamente.",
        tipo_mensaje="exito"
    )
@app.route("/contador")
def contador():
    # Obtiene el total.
    if not os.path.exists(ARCHIVO_EXCEL):
        total = 0
    else:
        libro = load_workbook(ARCHIVO_EXCEL)
        hoja = libro["Visitas"]

        # Resta la fila de encabezados del total de filas de Excel.
        total = hoja.max_row - 1

    return jsonify({
        "visitas": total
    })


@app.route("/robots.txt")
def robots():
    contenido = "User-agent: *\nAllow: /\n\nSitemap: " + request.url_root + "sitemap.xml\n"
    return Response(contenido, mimetype="text/plain")


@app.route("/sitemap.xml")
def sitemap():
    rutas = [
        url_for("index", _external=True),
        url_for("inicio1", _external=True),
        url_for("inicio2", _external=True),
        url_for("inicio3", _external=True),
        url_for("inicio4", _external=True),
        url_for("inicio5", _external=True),
        url_for("inicio6", _external=True),
    ]
    urls = "".join(
        "<url><loc>{}</loc><changefreq>monthly</changefreq></url>".format(ruta)
        for ruta in rutas
    )
    contenido = '<?xml version="1.0" encoding="UTF-8"?>'
    contenido += '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
    contenido += urls
    contenido += "</urlset>"
    return Response(contenido, mimetype="application/xml")


if __name__== "__main__":
    app.run(debug = True )
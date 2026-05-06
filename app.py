import matplotlib.pyplot as plt
import os
from collections import Counter
from reportlab.platypus import SimpleDocTemplate, Image, Paragraph
from reportlab.lib.styles import getSampleStyleSheet
from flask import Flask, render_template, request, redirect, session, send_file
import psycopg2
import pandas as pd
DATABASE_URL = os.environ.get("DATABASE_URL")
app = Flask(__name__)
app.secret_key = "upb_2026_sistema_super_seguro"

USER = "admin"
PASS = "upb1992"

def crear_db():
    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    # TABLA ESTUDIANTES
    c.execute("""
    CREATE TABLE IF NOT EXISTS estudiantes (
        id SERIAL PRIMARY KEY,
        colegio TEXT,
        apellido_paterno TEXT,
        apellido_materno TEXT,
        nombres TEXT,
        celular TEXT,
        hermano TEXT,
        nombre_padre TEXT,
        apellido_padre TEXT,
        relacion TEXT,
        celular_padre TEXT,
        carreras TEXT
    )
    """)

    # TABLA COLEGIOS
    c.execute("""
    CREATE TABLE IF NOT EXISTS colegios (
        nombre TEXT PRIMARY KEY,
        link TEXT
    )
    """)
    c.execute("""
    CREATE TABLE IF NOT EXISTS config (
    id INTEGER PRIMARY KEY,
    link_general TEXT
    )
    """)

    c.execute("SELECT COUNT(*) FROM config")
    if c.fetchone()[0] == 0:
        c.execute("INSERT INTO config (id, link_general) VALUES (1, '')")

    # INSERTAR COLEGIOS SOLO UNA VEZ
    c.execute("SELECT COUNT(*) FROM colegios")
    total = c.fetchone()[0]

    if total == 0:
        colegios = [
            ("AISB", ""),
            ("La Salle", ""),
            ("Don Bosco", ""),
            ("San Agustín", ""),
            ("Calvert", ""),
            ("Instituto Americano", ""),
            ("German School Federico Froebel", ""),
            ("Tiquipaya", ""),
            ("Loyola", ""),
            ("Santa Ana", ""),
            ("Santo Domingo Savio A (SADOSA)", ""),
            ("Santo Domingo Savio B (SADOSA)", ""),
            ("Pedro Poveda", ""),
            ("Cala-Cala", ""),
            ("Maryknoll", ""),
            ("Italo Boliviano", ""),
            ("Isaac Attie", ""),
            ("Hughes Schools", ""),
            ("Urkupiña", ""),
            ("Otro", "")
        ]
        c.executemany("INSERT INTO colegios VALUES (%s, %s)", colegios)

    conn.commit()
    conn.close()

crear_db()

# HOME
@app.route("/")
def home():
    if not session.get("alumno"):
        return redirect("/acceso")

    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    c.execute("SELECT nombre FROM colegios ORDER BY nombre ASC")
    colegios = c.fetchall()

    conn.close()

    return render_template("index.html", colegios=colegios)
# REGISTRO
@app.route("/registro", methods=["POST"])
def registro():

    colegio = request.form["colegio"]
    carreras = request.form.getlist("carrera")

    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    # GUARDAR ESTUDIANTE
    c.execute("""
    INSERT INTO estudiantes (
        colegio, apellido_paterno, apellido_materno, nombres, celular,
        hermano, nombre_padre, apellido_padre, relacion, celular_padre, carreras
    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """, (
        colegio,
        request.form["apellido_paterno"],
        request.form["apellido_materno"],
        request.form["nombres"],
        request.form["celular"],
        request.form["hermano"],
        request.form["nombre_padre"],
        request.form["apellido_padre"],
        request.form["relacion"],
        request.form["celular_padre"],
        ", ".join(carreras)
    ))

    # LINK POR COLEGIO
    c.execute("SELECT link FROM colegios WHERE nombre=%s", (colegio,))
    colegio_link = c.fetchone()

    # LINK GENERAL
    c.execute("SELECT link_general FROM config WHERE id=1")
    general_row = c.fetchone()
    general_link = general_row[0] if general_row else None

    conn.commit()
    conn.close()

    # REGLA FINAL
    if colegio == "Otro":
        link = general_link
    else:
        link = colegio_link[0] if colegio_link and colegio_link[0] else general_link

    return render_template(
        "exito.html",
        nombre=request.form["nombres"],
        link=link
    )
    
# LOGIN
@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        if request.form["user"] == USER and request.form["pass"] == PASS:
            session["admin"] = True
            return redirect("/admin")
    return render_template("acceso.html", tipo="Administrador")

# ADMIN
@app.route("/admin")
def admin():
    if not session.get("admin"):
        return redirect("/login")

    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    c.execute("SELECT * FROM estudiantes")
    estudiantes = c.fetchall()

    conn.close()

    return render_template("admin.html", estudiantes=estudiantes)

@app.route("/admin_links", methods=["GET", "POST"])
def admin_links():
    if not session.get("admin"):
        return redirect("/login")

    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    if request.method == "POST":

        # LINK GENERAL
        general = request.form["general"]
        c.execute("UPDATE config SET link_general=%s WHERE id=1", (general,))

        # LINKS POR COLEGIO
        for key in request.form:
            if key.startswith("col_"):
                nombre = key.replace("col_", "")
                c.execute("UPDATE colegios SET link=%s WHERE nombre=%s", 
                          (request.form[key], nombre))

        conn.commit()

    c.execute("SELECT nombre, link FROM colegios")
    colegios = c.fetchall()

    c.execute("SELECT link_general FROM config WHERE id=1")
    general = c.fetchone()[0]

    conn.close()

    return render_template("admin_links.html", colegios=colegios, general=general)

# EXPORTAR
@app.route("/exportar")
def exportar():
    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    df = pd.read_sql_query("SELECT * FROM estudiantes", conn)
    conn.close()

    import io
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Estudiantes")

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="estudiantes.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

def generar_estadisticas():
    conn = psycopg2.connect(DATABASE_URL, sslmode='require')
    c = conn.cursor()

    c.execute("SELECT carreras FROM estudiantes")
    datos = c.fetchall()

    conn.close()

    lista = []

    for d in datos:
        if d[0]:
            carreras = d[0].split(", ")
            lista.extend(carreras)

    conteo = Counter(lista)

    nombres = list(conteo.keys())
    valores = list(conteo.values())

    total = sum(valores)

    porcentajes = {}

    for carrera, cantidad in conteo.items():
        porcentajes[carrera] = round((cantidad / total) * 100, 2)

    # GRAFICO BARRAS
    plt.figure(figsize=(12,6))

    colores = [
        '#002147', '#0055aa', '#00a8e8', '#0077b6',
        '#0096c7', '#48cae4', '#90e0ef',
        '#1d3557', '#457b9d', '#2a9d8f'
    ]

    plt.bar(nombres, valores, color=colores)

    plt.xticks(rotation=45, ha='right')

    plt.title("Carreras Más Elegidas", fontsize=18)
    plt.ylabel("Cantidad de estudiantes")

    for i, v in enumerate(valores):
        porcentaje = round((v / total) * 100, 1)
        plt.text(i, v + 0.1, f"{porcentaje}%", ha='center')

    plt.tight_layout()
    plt.savefig("static/grafico_barras.png")
    plt.close()

    # GRAFICO TORTA
    plt.figure(figsize=(10,10))

    plt.pie(
        valores,
        labels=nombres,
        autopct='%1.1f%%',
        startangle=90
    )

    plt.title("Distribución de Carreras")

    plt.savefig("static/grafico_torta.png")

    plt.close()

    return conteo, porcentajes

@app.route("/estadisticas")
def estadisticas():

    if not session.get("admin"):
        return redirect("/login")

    conteo, porcentajes = generar_estadisticas()

    return render_template(
        "estadisticas.html",
        conteo=conteo,
        porcentajes=porcentajes
    )
    
@app.route("/pdf")
def pdf():

    if not session.get("admin"):
        return redirect("/login")

    conteo, porcentajes = generar_estadisticas()

    doc = SimpleDocTemplate("estadisticas.pdf")

    styles = getSampleStyleSheet()

    elementos = []

    elementos.append(
        Paragraph("Estadísticas de Carreras", styles["Title"])
    )

    elementos.append(
        Paragraph("Gráfico de Barras", styles["Heading2"])
    )

    elementos.append(
        Image("static/grafico_barras.png", width=450, height=250)
    )

    elementos.append(
        Paragraph("Gráfico de Torta", styles["Heading2"])
    )

    elementos.append(
        Image("static/grafico_torta.png", width=400, height=400)
    )

    for carrera, porcentaje in porcentajes.items():

        texto = f"{carrera}: {porcentaje}%"

        elementos.append(
            Paragraph(texto, styles["BodyText"])
        )

    doc.build(elementos)

    return send_file("estadisticas.pdf", as_attachment=True)

@app.route("/acceso", methods=["GET","POST"])
def acceso():
    if request.method == "POST":
        if request.form["pass"] == "upb0109":
            session["alumno"] = True
            return redirect("/")
    return render_template("acceso.html", tipo="Estudiantes")



if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
    
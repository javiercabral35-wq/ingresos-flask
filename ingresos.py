from flask import Flask, render_template, request, redirect, url_for, session, send_file
import gspread
from oauth2client.service_account import ServiceAccountCredentials
from datetime import datetime
import pytz
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import os, json

app = Flask(__name__)
app.secret_key = "clave_secreta_segura"  # Necesario para manejar sesiones

# Configuración de Google Sheets
scope = ["https://spreadsheets.google.com/feeds",
         "https://www.googleapis.com/auth/drive"]

# 👉 Leer credenciales desde variable de entorno en Render
credenciales_json = os.environ.get("GOOGLE_CREDENTIALS")
credenciales_dict = json.loads(credenciales_json)

creds = ServiceAccountCredentials.from_json_keyfile_dict(credenciales_dict, scope)
client = gspread.authorize(creds)

# Abrir las hojas por ID
sheet_ingresos = client.open_by_key("1Og5OeONhLNwZbVSwwDCbo2t1bfAuJl14h8FSPdPR1kA").worksheet("Ingresos")
sheet_personal = client.open_by_key("1VxfHq2qxgjNLibF6DWEoJWrX3Rjt2skf1jv-EwySyGI").worksheet("Hoja1")
sheet_usuarios = client.open_by_key("1sc8JOn4nzesneuVH_N9_wInb7PSQ9poDB8U8Q_5EMFU").worksheet("Usuarios")

# 👉 Función para validar usuario
def validar_usuario(usuario, password):
    registros = sheet_usuarios.get_all_records()
    for fila in registros:
        if fila["Usuario"] == usuario and fila["Contraseña"] == password:
            return fila["Tipo"]  # devuelve 1, 2 o 3
    return None

# 👉 Pantalla principal
@app.route("/", methods=["GET"])
def home():
    return render_template("principal.html")

@app.route("/formulario", methods=["GET"])
def formulario():
    return render_template("formulario.html")

# 👉 Registrar desde formulario o QR
@app.route("/registrar", methods=["POST"])
def registrar():
    apellido = request.form.get("apellido", "").strip()
    nombre = request.form.get("nombre", "").strip()
    dni = request.form.get("dni", "").strip()
    confirmar = request.form.get("confirmar")
    origen = request.form.get("origen")

    # Validar formato de DNI
    if not dni or not dni.isdigit() or len(dni) != 8:
        if origen == "qr":
            return "❌ DNI inválido"
        return render_template("formulario.html", mensaje="❌ DNI inválido", tipo="dni_invalido", dni=dni)

    # Buscar el DNI en la hoja "Personal"
    registros = sheet_personal.get_all_values()
    encontrado = None
    for fila in registros:
        if len(fila) > 1 and fila[1] == dni:  # columna 2 = DNI
            encontrado = fila
            break

    if not encontrado:
        if origen == "qr":
            return "❌ DNI no autorizado, verifique o regístrese"
        return render_template("formulario.html", mensaje="❌ DNI no autorizado, verifique o regístrese", tipo="dni_no_autorizado", dni=dni)

    # Si no vienen apellido/nombre desde QR, los tomamos de la hoja Personal
    if not apellido:
        apellido = encontrado[2] if len(encontrado) > 2 else ""
    if not nombre:
        nombre = encontrado[3] if len(encontrado) > 3 else ""

    # Si todavía no se confirmó (caso formulario manual)
    if not confirmar and origen != "qr":
        return render_template("formulario.html", dni=dni, apellido=apellido, nombre=nombre, tipo="valido", mensaje="✅ DNI válido, confirme el registro")

    # 👉 Guardar en la hoja de ingresos con fecha y hora ajustada a Argentina
    argentina_tz = pytz.timezone("America/Argentina/Buenos_Aires")
    ahora = datetime.now(argentina_tz)
    fecha = ahora.strftime("%Y-%m-%d")
    hora = ahora.strftime("%H:%M:%S")

    sheet_ingresos.append_row([dni, apellido, nombre, fecha, hora])

    # Respuesta según origen
    if origen == "qr":
        return "✅ Registro exitoso"
    return render_template("formulario.html", mensaje="✅ Registro exitoso", tipo="success", mostrar_volver=True)

# 👉 Panel de administración
@app.route("/admin", methods=["GET"])
def admin():
    if not session.get("admin_logged_in"):
        return render_template("admin.html")
    return render_template("admin.html")

@app.route("/admin_login", methods=["POST"])
def admin_login():
    usuario = request.form.get("usuario")
    password = request.form.get("password")

    tipo = validar_usuario(usuario, password)

    if tipo:
        session["usuario"] = usuario
        session["tipo"] = tipo

        if tipo == 2:  # Usuario Admin
            session["admin_logged_in"] = True
            return redirect(url_for("admin"))
        elif tipo == 1:  # Usuario Cliente
            return "✅ Login correcto como Cliente"
        elif tipo == 3:  # Usuario Sistema
            return render_template("sistemas.html")
        else:
            return "⚠️ Tipo de usuario desconocido"
    else:
        return render_template("admin.html", mensaje="❌ Usuario o contraseña incorrectos")

@app.route("/logout", methods=["GET"])
def logout():
    session.pop("admin_logged_in", None)
    return redirect(url_for("admin"))

# 👉 Ruta para QR
@app.route("/qr", methods=["GET"])
def qr():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))
    return render_template("qr.html")

# 👉 Descargar registros filtrados por fecha y/o DNI en Excel
@app.route("/descargar", methods=["POST"])
def descargar():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    fecha_desde = request.form.get("fecha_desde")
    fecha_hasta = request.form.get("fecha_hasta")
    dni_filtro = request.form.get("dni", "").strip()

    registros = sheet_ingresos.get_all_values()
    encabezado = registros[0]
    filas = registros[1:]

    filtrados = []
    for fila in filas:
        if len(fila) >= 5:
            dni = fila[0]
            fecha = fila[3]

            cond_fecha = True
            cond_dni = True

            # Filtro por fechas
            if fecha_desde and fecha_hasta:
                cond_fecha = fecha_desde <= fecha <= fecha_hasta
            elif fecha_desde:
                cond_fecha = fecha >= fecha_desde
            elif fecha_hasta:
                cond_fecha = fecha <= fecha_hasta

            # Filtro por DNI
            if dni_filtro:
                cond_dni = (dni == dni_filtro)

            if cond_fecha and cond_dni:
                filtrados.append(fila)

    # Si no hay registros filtrados, mostrar mensaje en admin.html
    if not filtrados:
        return render_template("admin.html", mensaje="⚠️ No se encontraron registros con los filtros seleccionados")

    # Crear archivo Excel en memoria
    wb = Workbook()
    ws = wb.active
    ws.title = "Ingresos Filtrados"

    ws.append(encabezado)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

    for fila in filtrados:
        ws.append(fila)

    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max_length + 2

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(output,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,
                     download_name="ingresos_filtrados.xlsx")

if __name__ == "__main__":
    app.run(debug=True)

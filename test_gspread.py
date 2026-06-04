import gspread
from oauth2client.service_account import ServiceAccountCredentials

scope = ["https://spreadsheets.google.com/feeds",
         "https://www.googleapis.com/auth/drive"]

creds = ServiceAccountCredentials.from_json_keyfile_name("credenciales.json", scope)
client = gspread.authorize(creds)

# Abrir tu hoja de ingresos
sheet = client.open_by_key("1Og5OeONhLNwZbVSwwDCbo2t1bfAuJl14h8FSPdPR1kA").worksheet("Ingresos")

# Agregar una fila de prueba
sheet.append_row(["12345678", "Prueba", "Test", "2026-05-29", "15:10:00"])

print("✅ Fila agregada correctamente")

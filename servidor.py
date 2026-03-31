"""
servidor.py — Backend para "Mis Finanzas"
=========================================
Requisitos:
    pip install flask flask-cors gspread google-auth schedule python-dotenv

Configuración:
    1. Crea un archivo .env con las variables del ejemplo en este archivo.
    2. Descarga el JSON de la cuenta de servicio de Google y pon la ruta en .env
    3. Comparte tu Google Sheet con el email de la cuenta de servicio.
    4. Ejecuta: python servidor.py

Envío automático:
    - Cada día 5 del mes a las 8:00 AM se envía el reporte mensual al correo configurado.
    - También se puede solicitar manualmente desde la página web (POST /enviar-reporte).
"""

import os, json, threading, smtplib, schedule, time
from datetime import datetime, date
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from collections import defaultdict

from flask import Flask, request, jsonify
from flask_cors import CORS
import gspread
from google.oauth2.service_account import Credentials
from dotenv import load_dotenv

load_dotenv()

# ─── CONFIG ──────────────────────────────────────────────────────────────────
GOOGLE_CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "credenciales_google.json")
SPREADSHEET_NAME        = os.getenv("SPREADSHEET_NAME", "Finanzas Mamá")
EMAIL_REMITENTE         = os.getenv("EMAIL_REMITENTE")        # tu Gmail
EMAIL_PASSWORD          = os.getenv("EMAIL_PASSWORD")         # contraseña de aplicación Gmail
EMAIL_DESTINATARIO      = os.getenv("EMAIL_DESTINATARIO")     # correo de mamá
PORT                    = int(os.getenv("PORT", 5000))

# ─── FLASK ───────────────────────────────────────────────────────────────────
app = Flask(__name__)
CORS(app)

# ─── GOOGLE SHEETS ───────────────────────────────────────────────────────────
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

def get_sheets_client():
    creds = Credentials.from_service_account_file(GOOGLE_CREDENTIALS_FILE, scopes=SCOPES)
    return gspread.authorize(creds)

def get_or_create_spreadsheet():
    """Abre el spreadsheet existente en tu Google Drive personal."""
    gc = get_sheets_client()
    try:
        sh = gc.open(SPREADSHEET_NAME)
    except gspread.SpreadsheetNotFound:
        raise Exception(
            f"\n\n  ❌ No se encontró '{SPREADSHEET_NAME}' en Google Drive.\n"
            "  Crea la hoja manualmente en sheets.google.com con ese nombre exacto\n"
            "  y compártela con el email de la cuenta de servicio (Editor).\n"
        )

    hoja_nombres = [ws.title for ws in sh.worksheets()]

    # ── Hoja Transacciones ──
    if "Transacciones" not in hoja_nombres:
        ws = sh.add_worksheet(title="Transacciones", rows=2000, cols=8)
        ws.append_row(["ID", "Fecha", "Tipo", "Categoría", "Descripción", "Monto", "Timestamp"])
        _formato_cabecera(ws, 1)
    
    # ── Hoja Resumen Mensual ──
    if "Resumen Mensual" not in hoja_nombres:
        ws = sh.add_worksheet(title="Resumen Mensual", rows=100, cols=10)
        ws.append_row(["Mes", "Ingresos", "Gastos", "Balance", "% Gastado", "Nº Transacciones"])
        _formato_cabecera(ws, 1)

    # ── Hoja Balance General ──
    if "Balance General" not in hoja_nombres:
        ws = sh.add_worksheet(title="Balance General", rows=50, cols=5)
        ws.update("A1", [["Última actualización", "Total Ingresos", "Total Gastos", "Balance Global"]])
        _formato_cabecera(ws, 1)

    # Eliminar hoja por defecto vacía si existe
    try:
        sh.del_worksheet(sh.worksheet("Sheet1"))
    except Exception:
        pass

    return sh

def _formato_cabecera(ws, row):
    """Pone la fila de cabeceras en negrita."""
    try:
        ws.format(f"A{row}:Z{row}", {"textFormat": {"bold": True}})
    except Exception:
        pass

# ─── ENDPOINTS ───────────────────────────────────────────────────────────────

@app.route("/ping", methods=["GET"])
def ping():
    return jsonify({"status": "ok", "message": "Servidor Finanzas activo ✅"})


@app.route("/transaccion", methods=["POST"])
def agregar_transaccion():
    """Recibe una transacción desde la página web y la guarda en Google Sheets."""
    datos = request.get_json()
    if not datos:
        return jsonify({"error": "Sin datos"}), 400

    campos_req = ["fecha", "tipo", "monto", "categoria"]
    for c in campos_req:
        if c not in datos:
            return jsonify({"error": f"Campo faltante: {c}"}), 400

    try:
        sh = get_or_create_spreadsheet()
        ws = sh.worksheet("Transacciones")

        fila = [
            datos.get("id", int(time.time())),
            datos["fecha"],
            datos["tipo"].capitalize(),
            datos["categoria"],
            datos.get("descripcion", datos["categoria"]),
            float(datos["monto"]),
            datos.get("timestamp", datetime.now().isoformat()),
        ]
        ws.append_row(fila)
        _actualizar_resumen_mensual(sh, datos)
        _actualizar_balance_general(sh)

        print(f"[+] Transacción guardada: {datos['tipo']} ${datos['monto']} - {datos['categoria']}")
        return jsonify({"status": "ok", "mensaje": "Guardado en Google Sheets"}), 200

    except Exception as e:
        print(f"[ERROR] {e}")
        return jsonify({"error": str(e)}), 500


def _actualizar_resumen_mensual(sh, transaccion):
    """Actualiza o crea la fila del mes en 'Resumen Mensual'."""
    ws = sh.worksheet("Resumen Mensual")
    mes = transaccion["fecha"][:7]  # YYYY-MM
    monto = float(transaccion["monto"])
    tipo = transaccion["tipo"].lower()

    datos = ws.get_all_records()
    fila_idx = None
    for i, row in enumerate(datos):
        if row.get("Mes") == mes:
            fila_idx = i + 2  # +2 porque los registros empiezan en fila 2
            break

    if fila_idx is None:
        # Crear nueva fila para este mes
        nueva = [
            mes,
            monto if tipo == "ingreso" else 0,
            monto if tipo == "gasto" else 0,
            monto if tipo == "ingreso" else -monto,
            0,
            1
        ]
        ws.append_row(nueva)
        # Actualizar % gastado con fórmula
        ultimo = len(datos) + 2
        ws.update_cell(ultimo, 5, f"=IF(B{ultimo}>0,ROUND(C{ultimo}/B{ultimo}*100,1),0)")
    else:
        row = datos[fila_idx - 2]
        ingresos = float(row["Ingresos"] or 0) + (monto if tipo == "ingreso" else 0)
        gastos   = float(row["Gastos"]   or 0) + (monto if tipo == "gasto"   else 0)
        balance  = ingresos - gastos
        n_tx     = int(row.get("Nº Transacciones", 0) or 0) + 1
        pct      = round(gastos / ingresos * 100, 1) if ingresos > 0 else 0

        ws.update(f"B{fila_idx}:F{fila_idx}", [[ingresos, gastos, balance, pct, n_tx]])


def _actualizar_balance_general(sh):
    """Recalcula el balance global en la hoja Balance General."""
    try:
        ws_tx  = sh.worksheet("Transacciones")
        ws_bg  = sh.worksheet("Balance General")
        filas  = ws_tx.get_all_records()

        total_ing = sum(float(f["Monto"]) for f in filas if str(f.get("Tipo","")).lower() == "ingreso")
        total_gas = sum(float(f["Monto"]) for f in filas if str(f.get("Tipo","")).lower() == "gasto")
        balance   = total_ing - total_gas

        ws_bg.update("A2:D2", [[
            datetime.now().strftime("%d/%m/%Y %H:%M"),
            total_ing,
            total_gas,
            balance
        ]])
    except Exception as e:
        print(f"[WARN] Balance general: {e}")


# ─── REPORTE POR EMAIL ────────────────────────────────────────────────────────

def construir_reporte_html(sh, mes: str = None) -> dict:
    """
    Genera los datos del reporte mensual.
    mes: 'YYYY-MM'. Si es None, usa el mes anterior (lógica del día 5).
    """
    if mes is None:
        hoy = date.today()
        # Mes anterior
        if hoy.month == 1:
            mes = f"{hoy.year - 1}-12"
        else:
            mes = f"{hoy.year}-{str(hoy.month - 1).zfill(2)}"

    ws     = sh.worksheet("Transacciones")
    filas  = ws.get_all_records()
    del_mes = [f for f in filas if str(f.get("Fecha", "")).startswith(mes)]

    ingresos   = sum(float(f["Monto"]) for f in del_mes if str(f.get("Tipo","")).lower() == "ingreso")
    gastos_lst = [f for f in del_mes if str(f.get("Tipo","")).lower() == "gasto"]
    gastos     = sum(float(f["Monto"]) for f in gastos_lst)
    balance    = ingresos - gastos
    pct        = round(gastos / ingresos * 100, 1) if ingresos > 0 else 0

    # Gastos por categoría
    cat_map = defaultdict(float)
    for f in gastos_lst:
        cat_map[f.get("Categoría", "Otro")] += float(f["Monto"])
    cat_sorted = sorted(cat_map.items(), key=lambda x: x[1], reverse=True)

    # Días con más gastos
    dia_map = defaultdict(float)
    for f in gastos_lst:
        dia_map[f.get("Fecha", "")] += float(f["Monto"])
    dias_sorted = sorted(dia_map.items(), key=lambda x: x[1], reverse=True)[:5]

    return {
        "mes": mes,
        "ingresos": ingresos,
        "gastos": gastos,
        "balance": balance,
        "pct": pct,
        "cat_sorted": cat_sorted,
        "dias_sorted": dias_sorted,
        "n_tx": len(del_mes),
    }


def generar_html_email(data: dict) -> str:
    """Genera el HTML del correo de reporte."""
    fmt = lambda n: f"${n:,.0f}".replace(",", ".")
    mes_label = data["mes"]
    try:
        y, m = data["mes"].split("-")
        import calendar
        mes_label = f"{calendar.month_name[int(m)].capitalize()} {y}"
    except Exception:
        pass

    color_balance = "#2D4A3E" if data["balance"] >= 0 else "#D4756B"

    cats_html = ""
    for cat, val in data["cat_sorted"]:
        pct_bar = min(int(val / data["gastos"] * 100), 100) if data["gastos"] > 0 else 0
        cats_html += f"""
        <tr>
          <td style="padding:6px 0;font-size:13px;color:#4A4A6A">{cat}</td>
          <td style="padding:6px 0;font-size:13px;font-weight:600;text-align:right">{fmt(val)}</td>
          <td style="padding:6px 12px;width:120px">
            <div style="background:#F0EDE6;height:8px;border-radius:4px;overflow:hidden">
              <div style="background:#2D4A3E;height:100%;width:{pct_bar}%;border-radius:4px"></div>
            </div>
          </td>
        </tr>"""

    dias_html = ""
    for dia, val in data["dias_sorted"]:
        try:
            d = datetime.strptime(dia, "%Y-%m-%d").strftime("%d de %B")
        except Exception:
            d = dia
        dias_html += f"""
        <tr>
          <td style="padding:6px 0;font-size:13px;color:#4A4A6A">{d}</td>
          <td style="padding:6px 0;font-size:13px;font-weight:600;text-align:right;color:#D4756B">{fmt(val)}</td>
        </tr>"""

    return f"""
<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0"></head>
<body style="margin:0;padding:0;background:#FAF7F2;font-family:'Georgia',serif">
<div style="max-width:560px;margin:32px auto;background:white;border-radius:16px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.08)">

  <!-- Header -->
  <div style="background:#2D4A3E;padding:32px;text-align:center">
    <div style="font-size:28px;margin-bottom:8px">💛</div>
    <h1 style="color:white;margin:0;font-size:1.3rem;font-weight:600">Reporte Mensual de Finanzas</h1>
    <p style="color:#6B9E8E;margin:6px 0 0;font-size:0.9rem">{mes_label}</p>
  </div>

  <!-- Balance principal -->
  <div style="padding:32px;text-align:center;border-bottom:1px solid #F0EDE6">
    <div style="display:flex;justify-content:space-around;gap:16px;flex-wrap:wrap">
      <div>
        <div style="font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:#6B9E8E;font-family:sans-serif">Ingresos</div>
        <div style="font-size:1.5rem;font-weight:700;color:#2D4A3E;margin-top:4px">{fmt(data['ingresos'])}</div>
      </div>
      <div>
        <div style="font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:#D4756B;font-family:sans-serif">Gastos</div>
        <div style="font-size:1.5rem;font-weight:700;color:#D4756B;margin-top:4px">{fmt(data['gastos'])}</div>
      </div>
      <div>
        <div style="font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:#C9A84C;font-family:sans-serif">Balance</div>
        <div style="font-size:1.5rem;font-weight:700;color:{color_balance};margin-top:4px">{fmt(data['balance'])}</div>
      </div>
    </div>
    <div style="margin-top:16px;font-family:sans-serif;font-size:0.82rem;color:#4A4A6A">
      Se gastó el <strong>{data['pct']}%</strong> del ingreso del mes &nbsp;·&nbsp; {data['n_tx']} transacciones
    </div>
  </div>

  <!-- Gastos por categoría -->
  <div style="padding:28px 32px">
    <h2 style="font-size:1rem;color:#2D4A3E;margin:0 0 16px">📊 Gastos por categoría</h2>
    <table style="width:100%;border-collapse:collapse">
      {cats_html if cats_html else '<tr><td style="color:#4A4A6A;font-size:13px">Sin gastos este mes.</td></tr>'}
    </table>
  </div>

  <!-- Días con más gastos -->
  <div style="padding:0 32px 28px;border-top:1px solid #F0EDE6">
    <h2 style="font-size:1rem;color:#2D4A3E;margin:20px 0 16px">📅 Días con más gastos</h2>
    <table style="width:100%;border-collapse:collapse">
      {dias_html if dias_html else '<tr><td style="color:#4A4A6A;font-size:13px">Sin gastos este mes.</td></tr>'}
    </table>
  </div>

  <!-- Footer -->
  <div style="background:#F5F2EC;padding:20px 32px;text-align:center;font-family:sans-serif;font-size:0.75rem;color:#9B9BAA">
    Generado automáticamente · Mis Finanzas 💛<br>
    Este reporte llega cada día 5 del mes.
  </div>
</div>
</body>
</html>"""


def enviar_reporte_email(mes: str = None):
    """Envía el reporte mensual al correo configurado."""
    if not all([EMAIL_REMITENTE, EMAIL_PASSWORD, EMAIL_DESTINATARIO]):
        print("[WARN] Credenciales de email no configuradas.")
        return False

    try:
        sh   = get_or_create_spreadsheet()
        data = construir_reporte_html(sh, mes)
        html = generar_html_email(data)

        msg = MIMEMultipart("alternative")
        mes_label = data["mes"]
        try:
            y, m = data["mes"].split("-")
            import calendar
            mes_label = f"{calendar.month_name[int(m)].capitalize()} {y}"
        except Exception:
            pass

        msg["Subject"] = f"💛 Tu reporte de finanzas — {mes_label}"
        msg["From"]    = EMAIL_REMITENTE
        msg["To"]      = EMAIL_DESTINATARIO
        msg.attach(MIMEText(html, "html"))

        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(EMAIL_REMITENTE, EMAIL_PASSWORD)
            server.sendmail(EMAIL_REMITENTE, EMAIL_DESTINATARIO, msg.as_string())

        print(f"[+] Reporte enviado a {EMAIL_DESTINATARIO}")
        return True

    except Exception as e:
        print(f"[ERROR] Envío de email: {e}")
        return False


@app.route("/enviar-reporte", methods=["POST"])
def endpoint_enviar_reporte():
    """Permite solicitar el reporte desde la página web."""
    datos  = request.get_json(silent=True) or {}
    mes    = datos.get("mes")  # opcional, 'YYYY-MM'
    exito  = enviar_reporte_email(mes)
    if exito:
        return jsonify({"status": "ok", "mensaje": f"Reporte enviado a {EMAIL_DESTINATARIO}"}), 200
    else:
        return jsonify({"error": "No se pudo enviar el reporte"}), 500


# ─── SCHEDULER — DÍA 5 DE CADA MES ───────────────────────────────────────────

def verificar_y_enviar():
    """Corre cada día. Si es día 5, envía el reporte."""
    if date.today().day == 5:
        print("[SCHEDULER] Es día 5 — enviando reporte mensual...")
        enviar_reporte_email()

def iniciar_scheduler():
    schedule.every().day.at("08:00").do(verificar_y_enviar)
    print("[SCHEDULER] Programado: reporte automático cada día 5 del mes a las 8:00 AM")
    def run():
        while True:
            schedule.run_pending()
            time.sleep(60)
    t = threading.Thread(target=run, daemon=True)
    t.start()


# ─── ARRANQUE ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 55)
    print("  💛 Servidor Finanzas Mamá")
    print("=" * 55)

    # Verificar credenciales
    if not os.path.exists(GOOGLE_CREDENTIALS_FILE):
        print(f"[WARN] No se encontró '{GOOGLE_CREDENTIALS_FILE}'.")
        print("       Lee las instrucciones en README_SETUP.txt")
    else:
        print(f"[OK]  Credenciales Google: {GOOGLE_CREDENTIALS_FILE}")
        try:
            get_or_create_spreadsheet()
            print(f"[OK]  Google Sheets: '{SPREADSHEET_NAME}'")
        except Exception as e:
            print(f"[ERROR] Conectando a Sheets: {e}")

    if EMAIL_REMITENTE:
        print(f"[OK]  Email configurado: {EMAIL_REMITENTE} → {EMAIL_DESTINATARIO}")
    else:
        print("[WARN] Email no configurado. Revisa el .env")
    
    # Si existe la variable de entorno GOOGLE_CREDENTIALS_JSON, la usamos
    if "GOOGLE_CREDENTIALS_JSON" in os.environ:
        creds_json = json.loads(os.environ["GOOGLE_CREDENTIALS_JSON"])
    # Guardar temporalmente en un archivo (gspread espera un archivo)
        with open("/tmp/creds.json", "w") as f:
            json.dump(creds_json, f)
        GOOGLE_CREDENTIALS_FILE = "/tmp/creds.json"
    else:
        GOOGLE_CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "credenciales_google.json")

    iniciar_scheduler()
    print(f"\n[OK]  Servidor corriendo en http://localhost:{PORT}")
    print("      Presiona Ctrl+C para detener.\n")
    app.run(host="0.0.0.0", port=PORT, debug=False)

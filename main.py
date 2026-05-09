from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse
from pydantic import BaseModel
from openpyxl import Workbook, load_workbook
from datetime import datetime, timedelta
import os
import re

app = FastAPI()

# -----------------------
# CORS
# -----------------------

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# -----------------------
# MODELOS
# -----------------------

class Message(BaseModel):
    message: str

class Reply(BaseModel):
    reply: str

# -----------------------
# VARIABLES
# -----------------------

ARCHIVO = "citas.xlsx"
user_state = {}

# -----------------------
# UTILIDADES
# -----------------------

def saludo():
    return "💖 ¡Hola! ¿Cómo vas? ¿En qué podemos ayudarte?"

def despedida():
    return "💖 ¡Con gusto! Que tengas un excelente día ✨"

def es_saludo(t):
    return any(x in t for x in [
        "hola", "buenas", "holi", "hello"
    ])

def es_despedida(t):
    return any(x in t for x in [
        "gracias", "ok", "listo", "bye"
    ])

def es_confirmacion(t):
    return any(x in t for x in [
        "si", "sí", "claro", "dale", "de una"
    ])

def formatear_hora(hora_24):

    h = datetime.strptime(hora_24, "%H:%M")

    return h.strftime("%I:%M %p").lstrip("0").lower()

# -----------------------
# FECHAS
# -----------------------

def interpretar_fecha(t):

    hoy = datetime.now()

    if "mañana" in t:
        return (hoy + timedelta(days=1)).strftime("%Y-%m-%d")

    meses = {
        "enero":1,
        "febrero":2,
        "marzo":3,
        "abril":4,
        "mayo":5,
        "junio":6,
        "julio":7,
        "agosto":8,
        "septiembre":9,
        "octubre":10,
        "noviembre":11,
        "diciembre":12
    }

    if m := re.search(r"(\d{1,2}) de (\w+)", t):

        dia = int(m.group(1))
        mes = meses.get(m.group(2))

        if mes:
            return f"{hoy.year}-{mes:02d}-{dia:02d}"

    return None

# -----------------------
# HORAS
# -----------------------

def interpretar_hora(t):

    # 3:15pm
    if m := re.search(r"(\d{1,2}):(\d{2})\s?(am|pm)", t):

        h = int(m.group(1))
        mnt = m.group(2)
        periodo = m.group(3)

        if periodo == "pm" and h != 12:
            h += 12

        if periodo == "am" and h == 12:
            h = 0

        return f"{h:02d}:{mnt}"

    # 3pm
    if m := re.search(r"(\d{1,2})\s?(am|pm)", t):

        h = int(m.group(1))
        periodo = m.group(2)

        if periodo == "pm" and h != 12:
            h += 12

        if periodo == "am" and h == 12:
            h = 0

        return f"{h:02d}:00"

    # solo 3
    if t.isdigit():

        return "PREGUNTAR_AM_PM"

    return None

def hora_valida(h):

    hora = int(h.split(":")[0])

    return 8 <= hora < 20

# -----------------------
# EXCEL
# -----------------------

def crear_excel():

    wb = Workbook()
    ws = wb.active

    ws.title = "Citas"

    ws.append([
        "ID",
        "Nombre",
        "Teléfono",
        "Procedimiento",
        "Fecha",
        "Hora",
        "Estado"
    ])

    wb.save(ARCHIVO)

def guardar_cita(data):

    if not os.path.exists(ARCHIVO):
        crear_excel()

    wb = load_workbook(ARCHIVO)
    ws = wb.active

    nuevo_id = ws.max_row

    ws.append([
        nuevo_id,
        data["nombre"],
        data["telefono"],
        data["procedimiento"],
        data["fecha"],
        data["hora"],
        "Pendiente"
    ])

    wb.save(ARCHIVO)

def cancelar_cita(id_cita):

    if not os.path.exists(ARCHIVO):
        return

    wb = load_workbook(ARCHIVO)
    ws = wb.active

    for row in ws.iter_rows(min_row=2):

        if row[0].value == id_cita:
            row[6].value = "Cancelada"

    wb.save(ARCHIVO)

def confirmar_cita(id_cita):

    if not os.path.exists(ARCHIVO):
        return

    wb = load_workbook(ARCHIVO)
    ws = wb.active

    for row in ws.iter_rows(min_row=2):

        if row[0].value == id_cita:
            row[6].value = "Confirmada"

    wb.save(ARCHIVO)

# -----------------------
# INDEX
# -----------------------

@app.get("/", response_class=HTMLResponse)
def index():

    return """
    <html>

    <head>

        <title>Bot Estética</title>

    </head>

    <body style="
        font-family:Arial;
        background:#f5f6fa;
        display:flex;
        justify-content:center;
        align-items:center;
        height:100vh;
    ">

        <div style="
            width:390px;
            background:white;
            border-radius:18px;
            padding:20px;
            box-shadow:0 4px 15px rgba(0,0,0,0.1);
        ">

            <h2 style="
                text-align:center;
                color:#e84393;
            ">
                💖 Chat Estética
            </h2>

            <div id="chat" style="
                height:420px;
                overflow-y:auto;
                border:1px solid #eee;
                border-radius:12px;
                padding:10px;
                background:#fafafa;
                margin-bottom:10px;
            "></div>

            <div style="
                display:flex;
                gap:10px;
            ">

                <input
                    id="msg"
                    placeholder="Escribe aquí..."
                    style="
                        flex:1;
                        padding:12px;
                        border-radius:10px;
                        border:1px solid #ccc;
                    "
                >

                <button onclick="send()" style="
                    background:#e84393;
                    color:white;
                    border:none;
                    border-radius:10px;
                    padding:12px 16px;
                    cursor:pointer;
                ">
                    Enviar
                </button>

            </div>

            <br>

            <a href="/citas">
                📋 Ver citas
            </a>

        </div>

        <script>

        async function send(){

            let input = document.getElementById("msg");
            let chat = document.getElementById("chat");

            if(input.value.trim() === "") return;

            chat.innerHTML += `
                <div style="text-align:right;margin:10px 0;">
                    <span style="
                        background:#e84393;
                        color:white;
                        padding:10px 14px;
                        border-radius:14px;
                        display:inline-block;
                    ">
                        ${input.value}
                    </span>
                </div>
            `;

            let res = await fetch("/chat",{
                method:"POST",
                headers:{
                    "Content-Type":"application/json"
                },
                body:JSON.stringify({
                    message:input.value
                })
            });

            let data = await res.json();

            chat.innerHTML += `
                <div style="text-align:left;margin:10px 0;">
                    <span style="
                        background:#f1f1f1;
                        padding:10px 14px;
                        border-radius:14px;
                        display:inline-block;
                    ">
                        ${data.reply}
                    </span>
                </div>
            `;

            input.value = "";

            chat.scrollTop = chat.scrollHeight;
        }

        </script>

    </body>

    </html>
    """

# -----------------------
# CHAT
# -----------------------

@app.post("/chat", response_model=Reply)
def chat(msg: Message):

    uid = "demo"

    t = msg.message.lower().strip()

    state = user_state.get(uid, {})

    # saludo
    if es_saludo(t):
        return Reply(reply=saludo())

    # despedida
    if es_despedida(t):
        user_state.pop(uid, None)
        return Reply(reply=despedida())

    # dirección
    if "direccion" in t or "dónde" in t or "donde" in t:
        return Reply(
            reply="📍 Estamos ubicados en Bogotá\n🏥 Calle 85 #15-20"
        )

    # precios
    if "precio" in t or "cuanto" in t or "vale" in t:
        return Reply(
            reply="💰 Todos nuestros procedimientos requieren valoración previa ($40.000) ✨"
        )

    # cirugías
    if any(x in t for x in [
        "lipo",
        "liposuccion",
        "rinoplastia",
        "nariz",
        "cirugia"
    ]) and not state:

        state = {
            "step":"fecha",
            "procedimiento":t
        }

        user_state[uid] = state

        return Reply(
            reply="💖 Perfecto, la valoración tiene un costo de $40.000 ✨\n📅 ¿Para qué día deseas agendar?"
        )

    # iniciar
    if (es_confirmacion(t) or "agendar" in t or "cita" in t) and not state:

        state = {
            "step":"procedimiento"
        }

        user_state[uid] = state

        return Reply(
            reply="💖 Claro hermosa, ¿qué procedimiento te interesa? ✨"
        )

    # procedimiento
    if state.get("step") == "procedimiento":

        state["procedimiento"] = t
        state["step"] = "fecha"

        user_state[uid] = state

        return Reply(
            reply="📅 ¿Para qué día deseas la valoración?"
        )

    # fecha
    if state.get("step") == "fecha":

        fecha = interpretar_fecha(t)

        if not fecha:
            return Reply(
                reply="📅 Ejemplo: mañana o 16 de mayo"
            )

        state["fecha"] = fecha
        state["step"] = "hora"

        user_state[uid] = state

        return Reply(
            reply="⏰ ¿A qué hora? Ejemplo: 3pm o 4:30pm"
        )

    # hora
    if state.get("step") == "hora":

        hora = interpretar_hora(t)

        if hora == "PREGUNTAR_AM_PM":

            state["hora_temp"] = t
            state["step"] = "am_pm"

            user_state[uid] = state

            return Reply(
                reply=f"💖 ¿Te refieres a las {t}am o {t}pm?"
            )

        if not hora:
            return Reply(
                reply="⏰ Escribe la hora así: 3pm o 4:30pm 💖"
            )

        if not hora_valida(hora):
            return Reply(
                reply="⛔ Nuestro horario es de 8am a 8pm"
            )

        state["hora"] = hora
        state["step"] = "nombre"

        user_state[uid] = state

        return Reply(
            reply="👤 ¿A nombre de quién quedaría la cita?"
        )

    # am o pm
    if state.get("step") == "am_pm":

        if t not in ["am", "pm"]:
            return Reply(
                reply="💖 Responde únicamente: am o pm"
            )

        hora = interpretar_hora(f"{state['hora_temp']}{t}")

        if not hora_valida(hora):
            return Reply(
                reply="⛔ Nuestro horario es de 8am a 8pm"
            )

        state["hora"] = hora
        state["step"] = "nombre"

        user_state[uid] = state

        return Reply(
            reply="👤 ¿A nombre de quién quedaría la cita?"
        )

    # nombre
    if state.get("step") == "nombre":

        state["nombre"] = t.title()
        state["step"] = "telefono"

        user_state[uid] = state

        return Reply(
            reply="📱 Número de contacto:"
        )

    # teléfono
    if state.get("step") == "telefono":

        if not t.isdigit() or len(t) < 7:
            return Reply(
                reply="📱 Ingresa un número válido"
            )

        state["telefono"] = t
        state["step"] = "confirmar"

        user_state[uid] = state

        return Reply(
            reply=
            f"📋 Confirma tu cita:\n\n"
            f"💉 {state['procedimiento'].title()}\n"
            f"📅 {state['fecha']}\n"
            f"⏰ {formatear_hora(state['hora'])}\n"
            f"👤 {state['nombre']}\n"
            f"📱 {state['telefono']}\n\n"
            f"Responde: si o no"
        )

    # confirmar
    if state.get("step") == "confirmar":

        if "si" in t or "sí" in t:

            guardar_cita(state)

            user_state.pop(uid, None)

            return Reply(
                reply=
                f"✅ Solicitud de valoración enviada 💖\n\n"
                f"📅 {state['fecha']}\n"
                f"⏰ {formatear_hora(state['hora'])}\n\n"
                f"📍 Bogotá - Calle 85 #15-20\n\n"
                f"Un asesor confirmará tu cita pronto ✨"
            )

        else:

            user_state.pop(uid, None)

            return Reply(
                reply="❌ La solicitud fue cancelada"
            )

    return Reply(
        reply="💖 Puedo ayudarte a agendar tu valoración ($40.000) o darte información sobre nuestros procedimientos ✨"
    )

# -----------------------
# CONFIRMAR
# -----------------------

@app.get("/confirmar/{id_cita}")
def confirmar(id_cita: int):

    confirmar_cita(id_cita)

    return HTMLResponse("""
    <html>
    <head>
        <meta http-equiv="refresh" content="1;url=/citas">
    </head>

    <body style="
        font-family:Arial;
        text-align:center;
        padding-top:80px;
    ">
        <h2>✅ Cita confirmada</h2>
    </body>
    </html>
    """)

# -----------------------
# CANCELAR
# -----------------------

@app.get("/cancelar/{id_cita}")
def cancelar(id_cita: int):

    cancelar_cita(id_cita)

    return HTMLResponse("""
    <html>
    <head>
        <meta http-equiv="refresh" content="1;url=/citas">
    </head>

    <body style="
        font-family:Arial;
        text-align:center;
        padding-top:80px;
    ">
        <h2>❌ Cita cancelada</h2>
    </body>
    </html>
    """)

# -----------------------
# PANEL CITAS PRO
# -----------------------

@app.get("/citas", response_class=HTMLResponse)
def ver_citas():

    if not os.path.exists(ARCHIVO):

        return """
        <html>
        <body style="
            font-family:Arial;
            background:#f5f6fa;
            padding:40px;
        ">
            <h2>📋 No hay citas registradas</h2>
        </body>
        </html>
        """

    wb = load_workbook(ARCHIVO)
    ws = wb.active

    total = 0
    pendientes = 0
    confirmadas = 0
    canceladas = 0

    cards_html = ""

    for row in ws.iter_rows(min_row=2, values_only=True):

        total += 1

        id_cita, nombre, telefono, procedimiento, fecha, hora, estado = row

        if estado == "Pendiente":
            pendientes += 1

        elif estado == "Confirmada":
            confirmadas += 1

        else:
            canceladas += 1

        # ESTADOS

        if estado == "Pendiente":

            estado_html = """
            <span style="
                background:#fff3cd;
                color:#856404;
                padding:6px 12px;
                border-radius:20px;
                font-size:14px;
                font-weight:bold;
            ">
                🟡 Pendiente
            </span>
            """

        elif estado == "Confirmada":

            estado_html = """
            <span style="
                background:#d4edda;
                color:#155724;
                padding:6px 12px;
                border-radius:20px;
                font-size:14px;
                font-weight:bold;
            ">
                🟢 Confirmada
            </span>
            """

        else:

            estado_html = """
            <span style="
                background:#f8d7da;
                color:#721c24;
                padding:6px 12px;
                border-radius:20px;
                font-size:14px;
                font-weight:bold;
            ">
                ❌ Cancelada
            </span>
            """

        cards_html += f"""
        <div class="card">

            <div style="
                display:flex;
                justify-content:space-between;
                align-items:center;
                margin-bottom:15px;
            ">
                <h2 style="
                    margin:0;
                    color:#e84393;
                ">
                    💖 {nombre}
                </h2>

                {estado_html}
            </div>

            <div class="info">
                <p><b>📞 Teléfono:</b><br>{telefono}</p>
                <p><b>💉 Procedimiento:</b><br>{procedimiento.title()}</p>
                <p><b>📅 Fecha:</b><br>{str(fecha).split(' ')[0]}</p>
                <p><b>⏰ Hora:</b><br>{formatear_hora(str(hora)[:5])}</p>
            </div>

            <div style="
                display:flex;
                gap:10px;
                margin-top:15px;
                flex-wrap:wrap;
            ">

                <a href="/confirmar/{id_cita}" style="
                    background:#28a745;
                    color:white;
                    text-decoration:none;
                    padding:10px 16px;
                    border-radius:12px;
                    font-weight:bold;
                ">
                    ✅ Confirmar
                </a>

                <a href="/cancelar/{id_cita}" style="
                    background:#ff4d4d;
                    color:white;
                    text-decoration:none;
                    padding:10px 16px;
                    border-radius:12px;
                    font-weight:bold;
                ">
                    ❌ Cancelar
                </a>

            </div>

        </div>
        """

    return f"""
    <html>

    <head>

        <title>Dashboard Estética</title>

        <style>

            body{{
                font-family:Arial;
                background:#f5f6fa;
                margin:0;
                padding:30px;
            }}

            .titulo{{
                color:#e84393;
                font-size:34px;
                font-weight:bold;
                margin-bottom:25px;
            }}

            .stats{{
                display:grid;
                grid-template-columns:repeat(auto-fit,minmax(220px,1fr));
                gap:20px;
                margin-bottom:35px;
            }}

            .stat-card{{
                background:white;
                border-radius:18px;
                padding:25px;
                box-shadow:0 4px 15px rgba(0,0,0,0.08);
            }}

            .stat-num{{
                font-size:38px;
                font-weight:bold;
                margin-top:10px;
            }}

            .cards{{
                display:grid;
                grid-template-columns:repeat(auto-fit,minmax(340px,1fr));
                gap:25px;
            }}

            .card{{
                background:white;
                border-radius:22px;
                padding:22px;
                box-shadow:0 4px 15px rgba(0,0,0,0.08);
            }}

            .info p{{
                margin:10px 0;
                line-height:1.5;
                color:#444;
            }}

        </style>

    </head>

    <body>

        <div class="titulo">
            💖 Dashboard Estética
        </div>

        <div class="stats">

            <div class="stat-card">
                <div>📋 Total citas</div>
                <div class="stat-num">{total}</div>
            </div>

            <div class="stat-card">
                <div>🟡 Pendientes</div>
                <div class="stat-num">{pendientes}</div>
            </div>

            <div class="stat-card">
                <div>🟢 Confirmadas</div>
                <div class="stat-num">{confirmadas}</div>
            </div>

            <div class="stat-card">
                <div>❌ Canceladas</div>
                <div class="stat-num">{canceladas}</div>
            </div>

        </div>

        <div class="cards">
            {cards_html}
        </div>

    </body>

    </html>
    """

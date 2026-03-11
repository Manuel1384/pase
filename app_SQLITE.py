from flask import Flask, jsonify, request, send_from_directory, send_file
from flask_cors import CORS
import threading
import sqlite3
import os
import datetime
import io
import csv
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import timedelta
import serial
import time

# ================== CONFIGURACION ==================

SERIAL_PORT = "COM5"
SERIAL_BAUD = 9600
USE_SERIAL = True

# ================== WHATSAPP (ULTRAMSG) ==================

ULTRAMSG_INSTANCE_ID = "instance150853"
ULTRAMSG_TOKEN = "1b2klsp1ywzboq5i"
ULTRAMSG_URL = f"https://api.ultramsg.com/{ULTRAMSG_INSTANCE_ID}/messages/chat"

# ================== BASE DE DATOS SQLite ==================

DB_FILE = "idelum.db"

def init_database():
    """Inicializa la base de datos SQLite con todas las tablas necesarias"""
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Tabla: estructura (años y divisiones)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS estructura (
            anio TEXT NOT NULL,
            division INTEGER NOT NULL,
            PRIMARY KEY (anio, division)
        )
    ''')
    
    # Tabla: personas (alumnos, docentes, directivos, personal)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS personas (
            uid TEXT PRIMARY KEY,
            nombre TEXT,
            dni TEXT,
            telefono TEXT,
            rol TEXT NOT NULL,
            anio TEXT,
            division TEXT,
            activo INTEGER NOT NULL DEFAULT 1
        )
    ''')
    
    # Tabla: movimientos (registro append-only de entradas/salidas)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS movimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            uid TEXT NOT NULL,
            fecha TEXT NOT NULL,
            hora TEXT NOT NULL,
            turno TEXT NOT NULL,
            tipo TEXT NOT NULL,
            rol TEXT,
            anio TEXT,
            division TEXT,
            nombre TEXT,
            dni TEXT
        )
    ''')
    
    # Tabla: asistencia_snapshot (estado actual para la pantalla)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS asistencia_snapshot (
            uid TEXT PRIMARY KEY,
            scope TEXT NOT NULL,
            rol TEXT,
            anio TEXT,
            division TEXT,
            estado TEXT,
            hora TEXT,
            fecha TEXT,
            turno TEXT,
            ultimo TEXT,
            nombre TEXT,
            dni TEXT,
            telefono TEXT
        )
    ''')
    
    conn.commit()
    conn.close()
    print("✅ Base de datos SQLite inicializada")

# ================== BOT ==================
bot_estado = {"activo": True}

# ================== UTIL ==================

def normalizar_uid(uid: str) -> str:
    return (uid or "").replace(" ", "").replace(":", "").lower().strip()

def now_local():
    return datetime.datetime.now()

def fecha_hoy():
    return now_local().strftime("%Y-%m-%d")

def hora_ahora():
    return now_local().strftime("%H:%M:%S")

def detectar_turno(dt: datetime.datetime) -> str:
    h = dt.hour
    if 5 <= h <= 12:
        return "mañana"
    if 13 <= h <= 21:
        return "tarde"
    return "fuera"

# ================== WHATSAPP ==================

def enviar_whatsapp(numero, mensaje):
    if not bot_estado.get("activo", True):
        print("Bot apagado, no se envia mensaje")
        return
    if not numero:
        print("Numero vacio (sin tutor/telefono)")
        return

    payload = {
        "token": ULTRAMSG_TOKEN,
        "to": numero,
        "body": mensaje
    }

    try:
        r = requests.post(ULTRAMSG_URL, data=payload, timeout=10)
        print("WhatsApp enviado:", r.text)
    except Exception as e:
        print("Error WhatsApp:", e)

# ================== PERSONAS (lookup) ==================

def find_person_by_uid(uid: str):
    uid = normalizar_uid(uid)
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM personas WHERE uid = ? AND activo = 1", (uid,))
    row = cursor.fetchone()
    conn.close()
    
    if row:
        return {
            "uid": row[0],
            "nombre": row[1],
            "dni": row[2],
            "telefono": row[3],
            "rol": row[4],
            "anio": row[5],
            "division": row[6],
            "activo": row[7]
        }
    return None

# ================== MOVIMIENTOS ==================

def get_last_movement(uid: str, fecha: str, turno: str):
    uid = normalizar_uid(uid)
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("""
        SELECT * FROM movimientos 
        WHERE uid = ? AND fecha = ? AND turno = ?
        ORDER BY id DESC LIMIT 1
    """, (uid, fecha, turno))
    row = cursor.fetchone()
    conn.close()
    
    if row:
        return {
            "id": row[0],
            "uid": row[1],
            "fecha": row[2],
            "hora": row[3],
            "turno": row[4],
            "tipo": row[5],
            "rol": row[6],
            "anio": row[7],
            "division": row[8],
            "nombre": row[9],
            "dni": row[10]
        }
    return None

def definir_entrada_o_salida(uid: str, fecha: str, turno: str) -> str:
    last = get_last_movement(uid, fecha, turno)
    if last and last.get("tipo") == "ENTRADA":
        return "SALIDA"
    return "ENTRADA"

def registrar_movimiento(persona: dict, tipo: str, fecha: str, hora: str, turno: str):
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO movimientos (uid, fecha, hora, turno, tipo, rol, anio, division, nombre, dni)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        persona.get("uid"),
        fecha,
        hora,
        turno,
        tipo,
        persona.get("rol"),
        persona.get("anio") if persona.get("rol") == "alumno" else "",
        persona.get("division") if persona.get("rol") == "alumno" else "",
        persona.get("nombre", ""),
        persona.get("dni", "")
    ))
    conn.commit()
    conn.close()
    
    return {
        "uid": persona.get("uid"),
        "fecha": fecha,
        "hora": hora,
        "turno": turno,
        "tipo": tipo,
        "rol": persona.get("rol"),
        "anio": persona.get("anio") if persona.get("rol") == "alumno" else "",
        "division": persona.get("division") if persona.get("rol") == "alumno" else "",
        "nombre": persona.get("nombre", ""),
        "dni": persona.get("dni", "")
    }

def actualizar_asistencia_snapshot(persona: dict, tipo: str, hora: str, fecha: str, turno: str):
    uid = persona.get("uid")
    estado = "Dentro" if tipo == "ENTRADA" else "Fuera"
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    if persona.get("rol") == "alumno":
        scope = "alumno"
    else:
        scope = "personal"
    
    cursor.execute("""
        INSERT OR REPLACE INTO asistencia_snapshot 
        (uid, scope, rol, anio, division, estado, hora, fecha, turno, ultimo, nombre, dni, telefono)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        uid,
        scope,
        persona.get("rol"),
        persona.get("anio", ""),
        persona.get("division", ""),
        estado,
        hora,
        fecha,
        turno,
        tipo,
        persona.get("nombre", ""),
        persona.get("dni", ""),
        persona.get("telefono", "")
    ))
    
    conn.commit()
    conn.close()

# ================== SERIAL / RFID ==================

def serial_thread():
    if not USE_SERIAL:
        print("Serial deshabilitado")
        return
    
    try:
        ser = serial.Serial(SERIAL_PORT, SERIAL_BAUD, timeout=1)
        print(f"Serial OK: {SERIAL_PORT}")
    except Exception as e:
        print(f"Error serial: {e}")
        return
    
    while True:
        try:
            if ser.in_waiting > 0:
                linea = ser.readline().decode('utf-8', errors='ignore').strip()
                if not linea:
                    continue
                
                uid = normalizar_uid(linea)
                print(f"RFID leído: {uid}")
                
                persona = find_person_by_uid(uid)
                if not persona:
                    print(f"UID desconocido: {uid}")
                    continue
                
                ahora = now_local()
                fecha = ahora.strftime("%Y-%m-%d")
                hora = ahora.strftime("%H:%M:%S")
                turno = detectar_turno(ahora)
                
                tipo = definir_entrada_o_salida(uid, fecha, turno)
                
                registrar_movimiento(persona, tipo, fecha, hora, turno)
                actualizar_asistencia_snapshot(persona, tipo, hora, fecha, turno)
                
                print(f"{persona.get('nombre')} - {tipo} - {turno} - {hora}")
                
                if tipo == "ENTRADA" and persona.get("telefono"):
                    msg = f"Hola! {persona.get('nombre')} ingresó a la escuela a las {hora} (turno {turno})"
                    enviar_whatsapp(persona.get("telefono"), msg)
        
        except Exception as e:
            print(f"Error en serial: {e}")
            time.sleep(1)

# ================== FLASK APP ==================

app = Flask(__name__, static_folder='.')
CORS(app)

@app.route('/')
def index():
    return send_from_directory('.', 'index.html')

@app.route('/<path:path>')
def static_files(path):
    return send_from_directory('.', path)

# ================== API: ESTRUCTURA ==================

@app.route('/get_data')
def get_data():
    """Devuelve todos los datos en formato compatible con el frontend"""
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Estructura
    cursor.execute("SELECT anio, division FROM estructura ORDER BY anio, division")
    rows = cursor.fetchall()
    estructura = {}
    for anio, div in rows:
        if anio not in estructura:
            estructura[anio] = []
        if div not in estructura[anio]:
            estructura[anio].append(div)
    
    # Alumnos (agrupados por año y división)
    cursor.execute("SELECT * FROM personas WHERE rol = 'alumno' AND activo = 1 ORDER BY anio, division, nombre")
    rows = cursor.fetchall()
    alumnos = {}
    for row in rows:
        anio = row[5]
        div = row[6]
        if anio and div:
            if anio not in alumnos:
                alumnos[anio] = {}
            if div not in alumnos[anio]:
                alumnos[anio][div] = []
            alumnos[anio][div].append({
                "nombre": row[1],
                "dni": row[2],
                "tutor": row[3],
                "rfid": row[0],
                "activo": row[7]
            })
    
    # Personas (todos)
    cursor.execute("SELECT * FROM personas WHERE activo = 1")
    rows = cursor.fetchall()
    personas = {}
    for row in rows:
        personas[row[0]] = {
            "uid": row[0],
            "nombre": row[1],
            "dni": row[2],
            "telefono": row[3],
            "rol": row[4],
            "anio": row[5],
            "division": row[6],
            "activo": row[7]
        }
    
    # Asistencia snapshot
    cursor.execute("SELECT * FROM asistencia_snapshot")
    rows = cursor.fetchall()
    asistencia = {}
    for row in rows:
        scope = row[1]
        uid = row[0]
        
        if scope == "alumno":
            anio = row[3]
            div = row[4]
            if anio and div:
                if anio not in asistencia:
                    asistencia[anio] = {}
                if div not in asistencia[anio]:
                    asistencia[anio][div] = {}
                asistencia[anio][div][uid] = {
                    "nombre": row[10],
                    "dni": row[11],
                    "tutor": row[12],
                    "rfid": uid,
                    "estado": row[5],
                    "hora": row[6],
                    "ultimo": row[9]
                }
        else:
            # Personal
            if "_personal" not in asistencia:
                asistencia["_personal"] = {}
            rol = row[2]
            if rol not in asistencia["_personal"]:
                asistencia["_personal"][rol] = {}
            asistencia["_personal"][rol][uid] = {
                "nombre": row[10],
                "dni": row[11],
                "telefono": row[12],
                "rol": rol,
                "estado": row[5],
                "hora": row[6],
                "ultimo": row[9]
            }
    
    conn.close()
    
    return jsonify({
        "estructura": estructura,
        "alumnos": alumnos,
        "personas": personas,
        "asistencia": asistencia
    })

@app.route('/save_data', methods=['POST'])
def save_data():
    """Guarda datos desde el frontend a SQLite"""
    data = request.get_json()
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    try:
        # Guardar estructura
        if "estructura" in data:
            cursor.execute("DELETE FROM estructura")
            for anio, divisiones in data["estructura"].items():
                for div in divisiones:
                    cursor.execute("INSERT INTO estructura (anio, division) VALUES (?, ?)", (anio, div))
        
        # Guardar alumnos
        if "alumnos" in data:
            # Primero borrar alumnos actuales
            cursor.execute("DELETE FROM personas WHERE rol = 'alumno'")
            
            for anio, divisiones in data["alumnos"].items():
                for div, lista in divisiones.items():
                    for alumno in lista:
                        uid = normalizar_uid(alumno.get("rfid", ""))
                        if uid:
                            cursor.execute("""
                                INSERT OR REPLACE INTO personas 
                                (uid, nombre, dni, telefono, rol, anio, division, activo)
                                VALUES (?, ?, ?, ?, 'alumno', ?, ?, 1)
                            """, (
                                uid,
                                alumno.get("nombre", ""),
                                alumno.get("dni", ""),
                                alumno.get("tutor", ""),
                                anio,
                                div
                            ))
        
        # Guardar personas (personal/docentes/directivos)
        if "personas" in data:
            # Primero borrar personal actual (no alumnos)
            cursor.execute("DELETE FROM personas WHERE rol != 'alumno'")
            
            # Luego insertar todo el personal que existe en el objeto
            for uid, persona in data["personas"].items():
                if persona.get("rol") != "alumno":  # Los alumnos ya se guardaron arriba
                    cursor.execute("""
                        INSERT INTO personas 
                        (uid, nombre, dni, telefono, rol, anio, division, activo)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        uid,
                        persona.get("nombre", ""),
                        persona.get("dni", ""),
                        persona.get("telefono", ""),
                        persona.get("rol", ""),
                        persona.get("anio", ""),
                        persona.get("division", ""),
                        1 if persona.get("activo", True) else 0
                    ))
        
        # Guardar asistencia snapshot
        if "asistencia" in data:
            cursor.execute("DELETE FROM asistencia_snapshot")
            
            for anio, divisiones in data["asistencia"].items():
                if anio == "_personal":
                    # Personal/docentes/directivos
                    for rol, personas in divisiones.items():
                        for uid, snap in personas.items():
                            cursor.execute("""
                                INSERT INTO asistencia_snapshot 
                                (uid, scope, rol, anio, division, estado, hora, fecha, turno, ultimo, nombre, dni, telefono)
                                VALUES (?, 'personal', ?, '', '', ?, ?, '', '', ?, ?, ?, ?)
                            """, (
                                uid,
                                rol,
                                snap.get("estado", ""),
                                snap.get("hora", ""),
                                snap.get("ultimo", ""),
                                snap.get("nombre", ""),
                                snap.get("dni", ""),
                                snap.get("telefono", "")
                            ))
                else:
                    # Alumnos
                    for div, alumnos in divisiones.items():
                        for uid, snap in alumnos.items():
                            cursor.execute("""
                                INSERT INTO asistencia_snapshot 
                                (uid, scope, rol, anio, division, estado, hora, fecha, turno, ultimo, nombre, dni, telefono)
                                VALUES (?, 'alumno', 'alumno', ?, ?, ?, ?, '', '', ?, ?, ?, ?)
                            """, (
                                uid,
                                anio,
                                div,
                                snap.get("estado", ""),
                                snap.get("hora", ""),
                                snap.get("ultimo", ""),
                                snap.get("nombre", ""),
                                snap.get("dni", ""),
                                snap.get("tutor", "")
                            ))
        
        conn.commit()
        conn.close()
        return jsonify({"ok": True})
    
    except Exception as e:
        conn.close()
        print(f"Error guardando: {e}")
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route('/api/bot/toggle', methods=['POST'])
def toggle_bot():
    bot_estado["activo"] = not bot_estado["activo"]
    return jsonify({"activo": bot_estado["activo"]})

@app.route('/api/bot/status')
def bot_status():
    return jsonify({"activo": bot_estado.get("activo", True)})

# ================== REPORTES (diario/semanal/mensual) ==================

def armar_registro_diario(anio, division, fecha):
    """Genera reporte diario desde SQLite"""
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Obtener alumnos del curso
    cursor.execute("""
        SELECT uid, nombre, dni FROM personas 
        WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        ORDER BY nombre
    """, (str(anio), str(division)))
    alumnos = cursor.fetchall()
    
    # Obtener movimientos del día
    cursor.execute("""
        SELECT uid, turno, tipo, hora FROM movimientos
        WHERE fecha = ? AND anio = ? AND division = ?
        ORDER BY uid, hora
    """, (fecha, str(anio), str(division)))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Agrupar movimientos por alumno
    movs_por_alumno = {}
    for uid, turno, tipo, hora in movimientos:
        if uid not in movs_por_alumno:
            movs_por_alumno[uid] = {"mañana": {}, "tarde": {}}
        
        if tipo == "ENTRADA":
            if "entrada" not in movs_por_alumno[uid][turno]:
                movs_por_alumno[uid][turno]["entrada"] = hora
        elif tipo == "SALIDA":
            movs_por_alumno[uid][turno]["salida"] = hora
    
    # Armar resultado
    items = []
    for uid, nombre, dni in alumnos:
        turnos = movs_por_alumno.get(uid, {"mañana": {}, "tarde": {}})
        items.append({
            "uid": uid,
            "nombre": nombre,
            "dni": dni,
            "turnos": turnos
        })
    
    return items

def armar_registro_semanal(anio, division, fecha_ref):
    """Genera reporte semanal (lunes a viernes) desde SQLite"""
    fecha_dt = datetime.datetime.strptime(fecha_ref, "%Y-%m-%d")
    inicio = fecha_dt - timedelta(days=fecha_dt.weekday())
    fin = inicio + timedelta(days=4)
    
    fecha_inicio = inicio.strftime("%Y-%m-%d")
    fecha_fin = fin.strftime("%Y-%m-%d")
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Alumnos
    cursor.execute("""
        SELECT uid, nombre, dni FROM personas 
        WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        ORDER BY nombre
    """, (str(anio), str(division)))
    alumnos = cursor.fetchall()
    
    # Movimientos de la semana
    cursor.execute("""
        SELECT uid, fecha, turno, tipo, hora FROM movimientos
        WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ?
        ORDER BY uid, fecha, hora
    """, (fecha_inicio, fecha_fin, str(anio), str(division)))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Agrupar
    movs_por_alumno = {}
    for uid, fecha, turno, tipo, hora in movimientos:
        if uid not in movs_por_alumno:
            movs_por_alumno[uid] = {}
        if fecha not in movs_por_alumno[uid]:
            movs_por_alumno[uid][fecha] = {"mañana": {}, "tarde": {}}
        
        if tipo == "ENTRADA" and "entrada" not in movs_por_alumno[uid][fecha][turno]:
            movs_por_alumno[uid][fecha][turno]["entrada"] = hora
        elif tipo == "SALIDA":
            movs_por_alumno[uid][fecha][turno]["salida"] = hora
    
    # Generar días de la semana
    dias = []
    for i in range(5):
        dia = inicio + timedelta(days=i)
        dias.append(dia.strftime("%Y-%m-%d"))
    
    # Armar resultado
    items = []
    for uid, nombre, dni in alumnos:
        dias_data = []
        for fecha in dias:
            turnos = movs_por_alumno.get(uid, {}).get(fecha, {"mañana": {}, "tarde": {}})
            dias_data.append({
                "fecha": fecha,
                "mañana": turnos.get("mañana", {}),
                "tarde": turnos.get("tarde", {})
            })
        
        items.append({
            "uid": uid,
            "nombre": nombre,
            "dni": dni,
            "dias": dias_data
        })
    
    return {
        "inicio": fecha_inicio,
        "fin": fecha_fin,
        "items": items
    }

def armar_registro_mensual(anio, division, mes):
    """Genera reporte mensual (asistencias y faltas) desde SQLite"""
    # mes viene como "YYYY-MM"
    año_mes = mes.split("-")
    primer_dia = f"{mes}-01"
    
    # Calcular último día del mes
    if len(año_mes) == 2:
        año_num = int(año_mes[0])
        mes_num = int(año_mes[1])
        if mes_num == 12:
            ultimo_dia = f"{año_num}-12-31"
        else:
            ultimo_dia = f"{año_num}-{mes_num+1:02d}-01"
            ultimo_dia_dt = datetime.datetime.strptime(ultimo_dia, "%Y-%m-%d") - timedelta(days=1)
            ultimo_dia = ultimo_dia_dt.strftime("%Y-%m-%d")
    else:
        ultimo_dia = primer_dia
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Alumnos
    cursor.execute("""
        SELECT uid, nombre, dni FROM personas 
        WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        ORDER BY nombre
    """, (str(anio), str(division)))
    alumnos = cursor.fetchall()
    
    # Movimientos del mes
    cursor.execute("""
        SELECT uid, fecha, turno, tipo FROM movimientos
        WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ? AND tipo = 'ENTRADA'
        ORDER BY uid, fecha
    """, (primer_dia, ultimo_dia, str(anio), str(division)))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Contar días laborables (lunes a viernes)
    fecha_inicio_dt = datetime.datetime.strptime(primer_dia, "%Y-%m-%d")
    fecha_fin_dt = datetime.datetime.strptime(ultimo_dia, "%Y-%m-%d")
    dias_laborables = 0
    dia_actual = fecha_inicio_dt
    while dia_actual <= fecha_fin_dt:
        if dia_actual.weekday() < 5:  # Lunes=0, Viernes=4
            dias_laborables += 1
        dia_actual += timedelta(days=1)
    
    # Agrupar entradas por alumno
    entradas = {}
    for uid, fecha, turno, tipo in movimientos:
        if uid not in entradas:
            entradas[uid] = set()
        entradas[uid].add((fecha, turno))
    
    # Armar resultado
    items = []
    for uid, nombre, dni in alumnos:
        asist_mañana = sum(1 for (f, t) in entradas.get(uid, set()) if t == "mañana")
        asist_tarde = sum(1 for (f, t) in entradas.get(uid, set()) if t == "tarde")
        
        items.append({
            "uid": uid,
            "nombre": nombre,
            "dni": dni,
            "asistencias": {"mañana": asist_mañana, "tarde": asist_tarde},
            "faltas": {"mañana": dias_laborables - asist_mañana, "tarde": dias_laborables - asist_tarde},
            "dias_laborables": dias_laborables
        })
    
    return {"mes": mes, "items": items}

@app.route("/api/reporte/diario")
def api_reporte_diario():
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    fecha = request.args.get("fecha", fecha_hoy())
    if not anio or not division:
        return jsonify({"ok": False, "error": "Falta anio/division"}), 400
    return jsonify({
        "ok": True,
        "anio": anio,
        "division": division,
        "fecha": fecha,
        "items": armar_registro_diario(anio, division, fecha)
    })

@app.route("/api/reporte/semanal")
def api_reporte_semanal():
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    fecha = request.args.get("fecha", fecha_hoy())
    if not anio or not division:
        return jsonify({"ok": False, "error": "Falta anio/division"}), 400
    rep = armar_registro_semanal(anio, division, fecha)
    return jsonify({"ok": True, "anio": anio, "division": division, **rep})

@app.route("/api/reporte/mensual")
def api_reporte_mensual():
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    mes = request.args.get("mes", "")
    if not anio or not division or not mes:
        return jsonify({"ok": False, "error": "Falta anio/division/mes"}), 400
    rep = armar_registro_mensual(anio, division, mes)
    return jsonify({"ok": True, "anio": anio, "division": division, **rep})

# ================== EXPORTAR CSV ==================

def _csv_response(filename: str, header: list, rows: list):
    from flask import Response
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(header)
    for r in rows:
        writer.writerow(r)
    resp = Response(output.getvalue(), mimetype="text/csv; charset=utf-8")
    resp.headers["Content-Disposition"] = f"attachment; filename={filename}"
    return resp

@app.route("/api/export/diario.csv")
def api_export_diario_csv():
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    fecha = request.args.get("fecha", fecha_hoy())
    if not anio or not division:
        return jsonify({"ok": False, "error": "Falta anio/division"}), 400
    items = armar_registro_diario(anio, division, fecha)
    header = ["nombre", "dni", "mañana_entrada", "mañana_salida", "tarde_entrada", "tarde_salida"]
    rows = []
    for it in items:
        t = it.get("turnos", {})
        rows.append([
            it.get("nombre", ""),
            it.get("dni", ""),
            t.get("mañana", {}).get("entrada", ""),
            t.get("mañana", {}).get("salida", ""),
            t.get("tarde", {}).get("entrada", ""),
            t.get("tarde", {}).get("salida", ""),
        ])
    return _csv_response(f"asistencia_diaria_{anio}_{division}_{fecha}.csv", header, rows)

@app.route("/api/export/semanal.csv")
def api_export_semanal_csv():
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    fecha = request.args.get("fecha", fecha_hoy())
    if not anio or not division:
        return jsonify({"ok": False, "error": "Falta anio/division"}), 400
    rep = armar_registro_semanal(anio, division, fecha)
    dias = [d["fecha"] for d in rep["items"][0]["dias"]] if rep["items"] else []
    header = ["nombre", "dni"]
    for d in dias:
        header += [f"{d}_M_in", f"{d}_M_out", f"{d}_T_in", f"{d}_T_out"]
    rows = []
    for it in rep["items"]:
        row = [it.get("nombre", ""), it.get("dni", "")]
        for d in it.get("dias", []):
            row += [
                d["mañana"].get("entrada", ""), d["mañana"].get("salida", ""),
                d["tarde"].get("entrada", ""), d["tarde"].get("salida", ""),
            ]
        rows.append(row)
    return _csv_response(f"asistencia_semanal_{anio}_{division}_{rep['inicio']}_a_{rep['fin']}.csv", header, rows)

# ================== REPORTES AVANZADOS PARA ALUMNOS ==================

def generar_reporte_anual_alumno(anio, division, año_lectivo):
    """
    Genera reporte anual completo por alumno
    - Total de días lectivos
    - Asistencias y faltas por turno
    - Porcentaje de asistencia
    - Llegadas tarde
    - Observaciones
    """
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Alumnos del curso
    cursor.execute("""
        SELECT uid, nombre, dni FROM personas 
        WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        ORDER BY nombre
    """, (str(anio), str(division)))
    alumnos = cursor.fetchall()
    
    # Movimientos del año lectivo (ej: 2026-03-01 a 2026-12-31)
    fecha_inicio = f"{año_lectivo}-03-01"
    fecha_fin = f"{año_lectivo}-12-31"
    
    cursor.execute("""
        SELECT uid, fecha, turno, tipo, hora FROM movimientos
        WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ?
        ORDER BY uid, fecha, hora
    """, (fecha_inicio, fecha_fin, str(anio), str(division)))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Calcular días lectivos (lunes a viernes)
    fecha_inicio_dt = datetime.datetime.strptime(fecha_inicio, "%Y-%m-%d")
    fecha_fin_dt = datetime.datetime.strptime(fecha_fin, "%Y-%m-%d")
    dias_lectivos = 0
    dia = fecha_inicio_dt
    while dia <= fecha_fin_dt:
        if dia.weekday() < 5:  # Lunes a viernes
            dias_lectivos += 1
        dia += timedelta(days=1)
    
    # Procesar movimientos
    datos_alumnos = {}
    for uid, fecha, turno, tipo, hora in movimientos:
        if uid not in datos_alumnos:
            datos_alumnos[uid] = {
                'asistencias_mañana': set(),
                'asistencias_tarde': set(),
                'tardanzas': 0
            }
        
        if tipo == 'ENTRADA':
            if turno == 'mañana':
                datos_alumnos[uid]['asistencias_mañana'].add(fecha)
                if hora > "08:10:00":
                    datos_alumnos[uid]['tardanzas'] += 1
            elif turno == 'tarde':
                datos_alumnos[uid]['asistencias_tarde'].add(fecha)
                if hora > "14:10:00":
                    datos_alumnos[uid]['tardanzas'] += 1
    
    # Crear Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte Anual"
    
    # Encabezados
    headers = [
        "Nombre", "DNI", 
        "Días Lectivos",
        "Asist. Mañana", "Faltas Mañana", "% Mañana",
        "Asist. Tarde", "Faltas Tarde", "% Tarde",
        "Tardanzas", "% Asistencia Total", "Observaciones"
    ]
    ws.append(headers)
    
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Datos por alumno
    for uid, nombre, dni in alumnos:
        datos = datos_alumnos.get(uid, {
            'asistencias_mañana': set(),
            'asistencias_tarde': set(),
            'tardanzas': 0
        })
        
        asist_m = len(datos['asistencias_mañana'])
        asist_t = len(datos['asistencias_tarde'])
        faltas_m = dias_lectivos - asist_m
        faltas_t = dias_lectivos - asist_t
        
        porc_m = round((asist_m / dias_lectivos * 100), 1) if dias_lectivos > 0 else 0
        porc_t = round((asist_t / dias_lectivos * 100), 1) if dias_lectivos > 0 else 0
        porc_total = round(((asist_m + asist_t) / (dias_lectivos * 2) * 100), 1) if dias_lectivos > 0 else 0
        
        # Observaciones
        obs = []
        if porc_total < 75:
            obs.append("ASISTENCIA CRÍTICA")
        elif porc_total < 85:
            obs.append("Asistencia baja")
        
        if datos['tardanzas'] > 10:
            obs.append(f"{datos['tardanzas']} tardanzas")
        
        observaciones = " | ".join(obs) if obs else "OK"
        
        ws.append([
            nombre, dni, dias_lectivos,
            asist_m, faltas_m, f"{porc_m}%",
            asist_t, faltas_t, f"{porc_t}%",
            datos['tardanzas'], f"{porc_total}%", observaciones
        ])
        
        fila = ws.max_row
        
        # Colorear según asistencia
        if porc_total < 75:
            ws.cell(row=fila, column=11).fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            ws.cell(row=fila, column=11).font = Font(bold=True, color="FFFFFF")
        elif porc_total < 85:
            ws.cell(row=fila, column=11).fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
            ws.cell(row=fila, column=11).font = Font(bold=True)
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 12
    for col in ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
        ws.column_dimensions[col].width = 13
    ws.column_dimensions['L'].width = 25
    
    # Guardar
    carpeta = "historial"
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
    
    archivo = f"{carpeta}/Reporte_Anual_{año_lectivo}_{anio}°{division}°.xlsx"
    wb.save(archivo)
    return archivo


def generar_reporte_detallado_alumno(uid_alumno, fecha_inicio, fecha_fin):
    """
    Genera reporte individual de un alumno con todos sus movimientos
    """
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Datos del alumno
    cursor.execute("SELECT nombre, dni, anio, division, telefono FROM personas WHERE uid = ?", (uid_alumno,))
    alumno = cursor.fetchone()
    
    if not alumno:
        conn.close()
        return None
    
    nombre, dni, anio, division, telefono = alumno
    
    # Movimientos del período
    cursor.execute("""
        SELECT fecha, hora, turno, tipo FROM movimientos
        WHERE uid = ? AND fecha BETWEEN ? AND ?
        ORDER BY fecha, hora
    """, (uid_alumno, fecha_inicio, fecha_fin))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Crear Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle Movimientos"
    
    # Info del alumno
    ws['A1'] = "REPORTE INDIVIDUAL DE ASISTENCIA"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A3'] = f"Alumno: {nombre}"
    ws['A4'] = f"DNI: {dni}"
    ws['A5'] = f"Curso: {anio}° {division}°"
    ws['A6'] = f"Período: {fecha_inicio} al {fecha_fin}"
    
    # Tabla de movimientos
    ws['A8'] = "Fecha"
    ws['B8'] = "Hora"
    ws['C8'] = "Turno"
    ws['D8'] = "Tipo"
    ws['E8'] = "Observación"
    
    for col in ['A', 'B', 'C', 'D', 'E']:
        ws[f'{col}8'].font = Font(bold=True)
        ws[f'{col}8'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    
    fila = 9
    for fecha, hora, turno, tipo in movimientos:
        obs = ""
        if tipo == "ENTRADA":
            if (turno == "mañana" and hora > "08:10:00") or (turno == "tarde" and hora > "14:10:00"):
                obs = "TARDE"
        
        ws[f'A{fila}'] = fecha
        ws[f'B{fila}'] = hora
        ws[f'C{fila}'] = turno.upper()
        ws[f'D{fila}'] = tipo
        ws[f'E{fila}'] = obs
        
        if obs == "TARDE":
            ws[f'E{fila}'].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        
        fila += 1
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 15
    
    # Guardar
    carpeta = "historial"
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
    
    archivo = f"{carpeta}/Detalle_{nombre.replace(' ', '_')}_{fecha_inicio}_al_{fecha_fin}.xlsx"
    wb.save(archivo)
    return archivo


# ================== REPORTES PARA DOCENTES/PERSONAL ==================

def generar_reporte_personal(fecha_inicio, fecha_fin, rol=None):
    """
    Genera reporte de asistencia de docentes/personal
    - Horas trabajadas
    - Tardanzas
    - Ausencias
    """
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Personal
    query = "SELECT uid, nombre, dni, rol FROM personas WHERE rol != 'alumno' AND activo = 1"
    params = []
    
    if rol:
        query += " AND rol = ?"
        params.append(rol)
    
    query += " ORDER BY rol, nombre"
    cursor.execute(query, params)
    personal = cursor.fetchall()
    
    # Movimientos
    cursor.execute("""
        SELECT uid, fecha, hora, tipo, turno FROM movimientos
        WHERE fecha BETWEEN ? AND ? AND rol != 'alumno'
        ORDER BY uid, fecha, hora
    """, (fecha_inicio, fecha_fin))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Calcular días laborables
    fecha_inicio_dt = datetime.datetime.strptime(fecha_inicio, "%Y-%m-%d")
    fecha_fin_dt = datetime.datetime.strptime(fecha_fin, "%Y-%m-%d")
    dias_laborables = 0
    dia = fecha_inicio_dt
    while dia <= fecha_fin_dt:
        if dia.weekday() < 5:
            dias_laborables += 1
        dia += timedelta(days=1)
    
    # Procesar movimientos
    datos_personal = {}
    for uid, fecha, hora, tipo, turno in movimientos:
        if uid not in datos_personal:
            datos_personal[uid] = {
                'dias_trabajados': set(),
                'horas_totales': 0,
                'tardanzas': 0,
                'entradas': []
            }
        
        if tipo == 'ENTRADA':
            datos_personal[uid]['dias_trabajados'].add(fecha)
            datos_personal[uid]['entradas'].append((fecha, hora, turno))
            
            # Detectar tardanzas (después de 7:30 para mañana, 13:30 para tarde)
            if (turno == 'mañana' and hora > "07:30:00") or (turno == 'tarde' and hora > "13:30:00"):
                datos_personal[uid]['tardanzas'] += 1
    
    # Crear Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Personal"
    
    # Encabezados
    headers = ["Nombre", "DNI", "Rol", "Días Trabajados", "Días Ausentes", "% Asistencia", "Tardanzas", "Estado"]
    ws.append(headers)
    
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Datos
    for uid, nombre, dni, rol in personal:
        datos = datos_personal.get(uid, {
            'dias_trabajados': set(),
            'tardanzas': 0
        })
        
        dias_trab = len(datos['dias_trabajados'])
        dias_aus = dias_laborables - dias_trab
        porc = round((dias_trab / dias_laborables * 100), 1) if dias_laborables > 0 else 0
        
        estado = "OK"
        if porc < 80:
            estado = "CRÍTICO"
        elif porc < 90:
            estado = "Revisar"
        
        ws.append([nombre, dni, rol.upper(), dias_trab, dias_aus, f"{porc}%", datos['tardanzas'], estado])
        
        fila = ws.max_row
        if estado == "CRÍTICO":
            ws.cell(row=fila, column=8).fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            ws.cell(row=fila, column=8).font = Font(bold=True, color="FFFFFF")
        elif estado == "Revisar":
            ws.cell(row=fila, column=8).fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    
    # Ajustar anchos
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15
    for col in ['D', 'E', 'F', 'G', 'H']:
        ws.column_dimensions[col].width = 15
    
    # Guardar
    carpeta = "historial"
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
    
    rol_str = f"_{rol}" if rol else "_Todo"
    archivo = f"{carpeta}/Personal{rol_str}_{fecha_inicio}_al_{fecha_fin}.xlsx"
    wb.save(archivo)
    return archivo


# ================== REPORTES PARA DIRECCIÓN ==================

def generar_dashboard_general(fecha_inicio, fecha_fin):
    """
    Dashboard general para dirección con todas las estadísticas
    """
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Estadísticas por curso
    cursor.execute("SELECT DISTINCT anio, division FROM estructura ORDER BY anio, division")
    cursos = cursor.fetchall()
    
    wb = Workbook()
    
    # ===== HOJA 1: RESUMEN GENERAL =====
    ws_resumen = wb.active
    ws_resumen.title = "📊 Dashboard"
    
    ws_resumen['A1'] = "DASHBOARD GENERAL DE ASISTENCIA"
    ws_resumen['A1'].font = Font(bold=True, size=16)
    ws_resumen['A3'] = f"Período: {fecha_inicio} al {fecha_fin}"
    
    # Encabezados
    headers = ["Curso", "Total Alumnos", "Promedio Asistencia", "Faltas Críticas", "Estado"]
    ws_resumen.append([""] * 5)
    ws_resumen.append(headers)
    
    fila_header = ws_resumen.max_row
    for col in range(1, len(headers) + 1):
        cell = ws_resumen.cell(row=fila_header, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    
    # Calcular días laborables
    fecha_inicio_dt = datetime.datetime.strptime(fecha_inicio, "%Y-%m-%d")
    fecha_fin_dt = datetime.datetime.strptime(fecha_fin, "%Y-%m-%d")
    dias_lab = 0
    dia = fecha_inicio_dt
    while dia <= fecha_fin_dt:
        if dia.weekday() < 5:
            dias_lab += 1
        dia += timedelta(days=1)
    
    for anio, division in cursos:
        # Alumnos del curso
        cursor.execute("""
            SELECT uid FROM personas 
            WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        """, (anio, division))
        alumnos_uids = [row[0] for row in cursor.fetchall()]
        total_alumnos = len(alumnos_uids)
        
        if total_alumnos == 0:
            continue
        
        # Movimientos de entrada del curso
        cursor.execute("""
            SELECT uid, fecha FROM movimientos
            WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ? AND tipo = 'ENTRADA'
        """, (fecha_inicio, fecha_fin, anio, division))
        entradas = cursor.fetchall()
        
        # Calcular asistencias por alumno
        asistencias_por_alumno = {}
        for uid, fecha in entradas:
            asistencias_por_alumno.setdefault(uid, set()).add(fecha)
        
        # Promedio de asistencia
        total_asistencias = sum(len(fechas) for fechas in asistencias_por_alumno.values())
        promedio = round((total_asistencias / (total_alumnos * dias_lab) * 100), 1) if dias_lab > 0 else 0
        
        # Contar alumnos con menos del 75% de asistencia
        criticos = sum(1 for uid in alumnos_uids 
                      if len(asistencias_por_alumno.get(uid, set())) / dias_lab < 0.75 if dias_lab > 0)
        
        estado = "EXCELENTE" if promedio >= 90 else "BUENO" if promedio >= 80 else "REGULAR" if promedio >= 70 else "CRÍTICO"
        
        ws_resumen.append([f"{anio}° {division}°", total_alumnos, f"{promedio}%", criticos, estado])
        
        fila = ws_resumen.max_row
        if estado == "CRÍTICO":
            ws_resumen.cell(row=fila, column=5).fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            ws_resumen.cell(row=fila, column=5).font = Font(bold=True, color="FFFFFF")
        elif estado == "REGULAR":
            ws_resumen.cell(row=fila, column=5).fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
        elif estado == "EXCELENTE":
            ws_resumen.cell(row=fila, column=5).fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
            ws_resumen.cell(row=fila, column=5).font = Font(bold=True, color="FFFFFF")
    
    # Ajustar anchos
    for col in ['A', 'B', 'C', 'D', 'E']:
        ws_resumen.column_dimensions[col].width = 20
    
    # ===== HOJA 2: COMPARATIVA POR TURNOS =====
    ws_turnos = wb.create_sheet(title="🕐 Turnos")
    
    ws_turnos['A1'] = "COMPARATIVA POR TURNOS"
    ws_turnos['A1'].font = Font(bold=True, size=14)
    
    headers_turnos = ["Curso", "Asistencia Mañana", "Asistencia Tarde", "Diferencia"]
    ws_turnos.append([""] * 4)
    ws_turnos.append(headers_turnos)
    
    fila_header = ws_turnos.max_row
    for col in range(1, len(headers_turnos) + 1):
        cell = ws_turnos.cell(row=fila_header, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    
    for anio, division in cursos:
        cursor.execute("""
            SELECT COUNT(*) FROM movimientos
            WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ? 
            AND tipo = 'ENTRADA' AND turno = 'mañana'
        """, (fecha_inicio, fecha_fin, anio, division))
        asist_mañana = cursor.fetchone()[0]
        
        cursor.execute("""
            SELECT COUNT(*) FROM movimientos
            WHERE fecha BETWEEN ? AND ? AND anio = ? AND division = ? 
            AND tipo = 'ENTRADA' AND turno = 'tarde'
        """, (fecha_inicio, fecha_fin, anio, division))
        asist_tarde = cursor.fetchone()[0]
        
        diferencia = asist_mañana - asist_tarde
        ws_turnos.append([f"{anio}° {division}°", asist_mañana, asist_tarde, diferencia])
    
    for col in ['A', 'B', 'C', 'D']:
        ws_turnos.column_dimensions[col].width = 20
    
    conn.close()
    
    # Guardar
    carpeta = "historial"
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
    
    archivo = f"{carpeta}/Dashboard_General_{fecha_inicio}_al_{fecha_fin}.xlsx"
    wb.save(archivo)
    return archivo


# ================== REPORTES EXCEL SEMANAL ==================

def obtener_semana_actual():
    """Obtiene el lunes y viernes de la semana actual"""
    hoy = datetime.datetime.now()
    inicio = hoy - timedelta(days=hoy.weekday())
    fin = inicio + timedelta(days=4)
    return inicio.strftime("%Y-%m-%d"), fin.strftime("%Y-%m-%d")

def obtener_semana_desde_fecha(fecha_str):
    """Obtiene el lunes y viernes de la semana que contiene la fecha dada"""
    fecha = datetime.datetime.strptime(fecha_str, "%Y-%m-%d")
    inicio = fecha - timedelta(days=fecha.weekday())
    fin = inicio + timedelta(days=4)
    return inicio.strftime("%Y-%m-%d"), fin.strftime("%Y-%m-%d")

def generar_reporte_semanal_excel(fecha_inicio, fecha_fin, anio, division):
    """
    Genera un archivo Excel con reporte semanal desde SQLite.
    - Una hoja por día (Lunes a Viernes)
    - Marca en ROJO las faltas
    - Marca en AMARILLO las llegadas tarde
    - Hoja de resumen con horas totales
    """
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Obtener alumnos del curso
    cursor.execute("""
        SELECT uid, nombre, dni FROM personas 
        WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
        ORDER BY nombre
    """, (str(anio), str(division)))
    alumnos_curso = cursor.fetchall()
    
    # Obtener movimientos de la semana (solo turno mañana)
    cursor.execute("""
        SELECT uid, nombre, dni, fecha, hora, tipo
        FROM movimientos
        WHERE fecha BETWEEN ? AND ?
        AND anio = ?
        AND division = ?
        AND turno = 'mañana'
        ORDER BY nombre, fecha, hora
    """, (fecha_inicio, fecha_fin, str(anio), str(division)))
    movimientos = cursor.fetchall()
    
    conn.close()
    
    # Agrupar movimientos por (nombre, dni, fecha)
    agrupado = {}
    for uid, nombre, dni, fecha, hora, tipo in movimientos:
        clave = (nombre, dni, fecha)
        if clave not in agrupado:
            agrupado[clave] = {"entrada": None, "salida": None}
        
        if tipo == "ENTRADA":
            if not agrupado[clave]["entrada"]:
                agrupado[clave]["entrada"] = hora
        
        if tipo == "SALIDA":
            agrupado[clave]["salida"] = hora
    
    # Crear workbook
    wb = Workbook()
    wb.remove(wb.active)
    
    # Generar fechas de la semana (lunes a viernes)
    fecha_inicio_dt = datetime.datetime.strptime(fecha_inicio, "%Y-%m-%d")
    dias_semana = []
    nombres_dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"]
    
    for i in range(5):
        dia = fecha_inicio_dt + timedelta(days=i)
        dias_semana.append({
            "fecha": dia.strftime("%Y-%m-%d"),
            "nombre": nombres_dias[i]
        })
    
    resumen_horas = {}
    
    # Crear una hoja por cada día
    for dia_info in dias_semana:
        fecha = dia_info["fecha"]
        nombre_dia = dia_info["nombre"]
        
        # Crear hoja
        ws = wb.create_sheet(title=f"{nombre_dia} {fecha[-5:]}")
        
        # Encabezados
        headers = ["Nombre", "DNI", "Entrada", "Salida", "Horas", "Estado"]
        ws.append(headers)
        
        # Formatear encabezados
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col)
            cell.font = Font(bold=True, size=12, color="FFFFFF")
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Agregar datos de cada alumno
        for uid, nombre, dni in alumnos_curso:
            clave = (nombre, dni, fecha)
            tiempos = agrupado.get(clave, {"entrada": None, "salida": None})
            
            entrada = tiempos["entrada"]
            salida = tiempos["salida"]
            
            estado = "OK"
            horas = 0
            
            # Determinar estado
            if not entrada or not salida:
                estado = "FALTA"
            else:
                try:
                    e = datetime.datetime.strptime(entrada, "%H:%M:%S")
                    s = datetime.datetime.strptime(salida, "%H:%M:%S")
                    horas = round((s - e).total_seconds() / 3600, 2)
                    
                    # Verificar si llegó tarde (después de 8:10 AM)
                    if entrada > "08:10:00":
                        estado = "TARDE"
                except:
                    estado = "ERROR"
            
            # Agregar fila
            ws.append([
                nombre,
                dni,
                entrada if entrada else "",
                salida if salida else "",
                horas if horas > 0 else "",
                estado
            ])
            
            fila_actual = ws.max_row
            
            # Colorear según estado
            if estado == "FALTA":
                ws.cell(row=fila_actual, column=6).fill = PatternFill(
                    start_color="FF0000", end_color="FF0000", fill_type="solid"
                )
                ws.cell(row=fila_actual, column=6).font = Font(bold=True, color="FFFFFF")
            
            elif estado == "TARDE":
                ws.cell(row=fila_actual, column=6).fill = PatternFill(
                    start_color="FFFF00", end_color="FFFF00", fill_type="solid"
                )
                ws.cell(row=fila_actual, column=6).font = Font(bold=True)
            
            # Acumular horas para resumen
            if nombre not in resumen_horas:
                resumen_horas[nombre] = 0
            resumen_horas[nombre] += horas
        
        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 10
        ws.column_dimensions['F'].width = 12
    
    # Crear hoja de resumen
    ws_resumen = wb.create_sheet(title="📊 Resumen", index=0)
    ws_resumen.append(["Alumno", "Horas Totales"])
    
    # Formatear encabezados del resumen
    ws_resumen.cell(row=1, column=1).font = Font(bold=True, size=12, color="FFFFFF")
    ws_resumen.cell(row=1, column=2).font = Font(bold=True, size=12, color="FFFFFF")
    ws_resumen.cell(row=1, column=1).fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    ws_resumen.cell(row=1, column=2).fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    
    # Agregar datos al resumen
    for nombre in sorted(resumen_horas.keys()):
        total = resumen_horas[nombre]
        ws_resumen.append([nombre, total])
    
    # Ajustar ancho de columnas del resumen
    ws_resumen.column_dimensions['A'].width = 30
    ws_resumen.column_dimensions['B'].width = 15
    
    # Guardar archivo
    carpeta = "historial"
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
    
    nombre_archivo = f"{carpeta}/Semana_{fecha_inicio}_al_{fecha_fin}_{anio}°{division}°.xlsx"
    wb.save(nombre_archivo)
    
    return nombre_archivo

@app.route("/api/reporte/excel/semanal", methods=["POST"])
def api_reporte_excel_semanal():
    data = request.get_json() if request.is_json else request.form
    
    anio = data.get("anio", "")
    division = data.get("division", "")
    fecha_inicio = data.get("fecha_inicio", "")
    fecha_fin = data.get("fecha_fin", "")
    
    if not anio or not division:
        return jsonify({"ok": False, "error": "Faltan parámetros: año y división"}), 400
    
    if not fecha_inicio or not fecha_fin:
        return jsonify({"ok": False, "error": "Faltan parámetros: fecha_inicio y fecha_fin"}), 400
    
    try:
        archivo = generar_reporte_semanal_excel(fecha_inicio, fecha_fin, anio, division)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/reporte/excel/semana-actual", methods=["POST"])
def api_reporte_excel_semana_actual():
    data = request.get_json() if request.is_json else request.form
    
    anio = data.get("anio", "")
    division = data.get("division", "")
    
    if not anio or not division:
        return jsonify({"ok": False, "error": "Faltan parámetros: año y división"}), 400
    
    try:
        inicio, fin = obtener_semana_actual()
        archivo = generar_reporte_semanal_excel(inicio, fin, anio, division)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/reporte/excel/semana-desde-fecha", methods=["POST"])
def api_reporte_excel_semana_desde_fecha():
    data = request.get_json() if request.is_json else request.form
    
    anio = data.get("anio", "")
    division = data.get("division", "")
    fecha = data.get("fecha", "")
    
    if not anio or not division or not fecha:
        return jsonify({"ok": False, "error": "Faltan parámetros: año, división y fecha"}), 400
    
    try:
        inicio, fin = obtener_semana_desde_fecha(fecha)
        archivo = generar_reporte_semanal_excel(inicio, fin, anio, division)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


# ================== ENDPOINTS NUEVOS: REPORTES AVANZADOS ==================

@app.route("/api/reporte/excel/anual-alumnos", methods=["POST"])
def api_reporte_anual_alumnos():
    """Reporte anual completo de un curso"""
    data = request.get_json() if request.is_json else request.form
    
    anio = data.get("anio", "")
    division = data.get("division", "")
    año_lectivo = data.get("año_lectivo", str(datetime.datetime.now().year))
    
    if not anio or not division:
        return jsonify({"ok": False, "error": "Faltan parámetros"}), 400
    
    try:
        archivo = generar_reporte_anual_alumno(anio, division, año_lectivo)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/reporte/excel/detalle-alumno", methods=["POST"])
def api_reporte_detalle_alumno():
    """Reporte individual de un alumno"""
    data = request.get_json() if request.is_json else request.form
    
    uid = data.get("uid", "")
    fecha_inicio = data.get("fecha_inicio", "")
    fecha_fin = data.get("fecha_fin", "")
    
    if not uid or not fecha_inicio or not fecha_fin:
        return jsonify({"ok": False, "error": "Faltan parámetros"}), 400
    
    try:
        archivo = generar_reporte_detallado_alumno(uid, fecha_inicio, fecha_fin)
        if archivo:
            return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
        else:
            return jsonify({"ok": False, "error": "Alumno no encontrado"}), 404
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/reporte/excel/personal", methods=["POST"])
def api_reporte_personal():
    """Reporte de docentes/personal"""
    data = request.get_json() if request.is_json else request.form
    
    fecha_inicio = data.get("fecha_inicio", "")
    fecha_fin = data.get("fecha_fin", "")
    rol = data.get("rol", None)  # docente, directivo, personal o None (todos)
    
    if not fecha_inicio or not fecha_fin:
        return jsonify({"ok": False, "error": "Faltan fechas"}), 400
    
    try:
        archivo = generar_reporte_personal(fecha_inicio, fecha_fin, rol)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/reporte/excel/dashboard", methods=["POST"])
def api_reporte_dashboard():
    """Dashboard general para dirección"""
    data = request.get_json() if request.is_json else request.form
    
    fecha_inicio = data.get("fecha_inicio", "")
    fecha_fin = data.get("fecha_fin", "")
    
    if not fecha_inicio or not fecha_fin:
        return jsonify({"ok": False, "error": "Faltan fechas"}), 400
    
    try:
        archivo = generar_dashboard_general(fecha_inicio, fecha_fin)
        return send_file(archivo, as_attachment=True, download_name=os.path.basename(archivo))
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/alumnos/lista", methods=["GET"])
def api_lista_alumnos():
    """Obtiene lista de alumnos para selector"""
    anio = request.args.get("anio", "")
    division = request.args.get("division", "")
    
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    if anio and division:
        cursor.execute("""
            SELECT uid, nombre, dni FROM personas 
            WHERE rol = 'alumno' AND anio = ? AND division = ? AND activo = 1
            ORDER BY nombre
        """, (anio, division))
    else:
        cursor.execute("""
            SELECT uid, nombre, dni, anio, division FROM personas 
            WHERE rol = 'alumno' AND activo = 1
            ORDER BY anio, division, nombre
        """)
    
    rows = cursor.fetchall()
    conn.close()
    
    if anio and division:
        alumnos = [{"uid": r[0], "nombre": r[1], "dni": r[2]} for r in rows]
    else:
        alumnos = [{"uid": r[0], "nombre": r[1], "dni": r[2], "anio": r[3], "division": r[4]} for r in rows]
    
    return jsonify({"ok": True, "alumnos": alumnos})


# ================== INICIO ==================

if __name__ == "__main__":
    init_database()
    threading.Thread(target=serial_thread, daemon=True).start()
    print("🚀 Servidor en http://127.0.0.1:5000")
    app.run(port=5000, debug=False)

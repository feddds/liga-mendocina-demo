import io, csv, smtplib, datetime, threading, os, sqlite3
from email.mime.multipart import MIMEMultipart
from email.utils import formataddr
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from pagos_mp import pagos_bp
from dotenv import load_dotenv
load_dotenv()
from flask import Flask, request, redirect, session, render_template_string, Response, send_file, g
from fpdf import FPDF

def s(x):
    return '' if x is None else str(x)

app = Flask(__name__)

ESTILO = """
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
body{font-family:Arial,sans-serif;background:#eef2f0;padding:76px 16px 16px;margin:0}
.card{background:white;max-width:780px;margin:12px auto;padding:24px;border-radius:16px;box-shadow:0 4px 20px rgba(0,0,0,.08)}
.logo{width:auto;max-width:260px;height:auto;display:block;margin:0 auto 8px;border-radius:12px}
.logo-mini{width:auto;max-width:180px;height:auto;display:block;margin:0 auto 6px;border-radius:10px}
h1{color:#0a4a2b;text-align:center;font-size:26px} h2{color:#0a4a2b;font-size:22px}
input{width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px}
button{background:#00a650;color:white;border:none;padding:15px;width:100%;border-radius:10px;font-size:16px;cursor:pointer;font-weight:700;margin-top:6px}
.btn-mp{background:#009ee3} .btn-admin{background:#222} .btn-excel{background:#1d6f42} .btn-sec{background:#eee;color:#222} .btn-danger{background:#dc3545}
.cargo{display:flex;justify-content:space-between;padding:14px 4px;border-bottom:1px solid #eee}
.pagado{color:#0a7a2b;font-weight:700}
.badge{padding:8px 14px;border-radius:20px;font-weight:700;display:inline-block;font-size:14px}
.habilitado{background:#d4edda;color:#155724} .pendiente-bg{background:#f8d7da;color:#721c24}
a{color:#009ee3;text-decoration:none} .center{text-align:center} .small{font-size:13px;color:#666}
table{width:100%;border-collapse:collapse;margin-top:15px}
th,td{padding:10px;border-bottom:1px solid #eee;text-align:left;font-size:14px}
th{background:#0a4a2b;color:white}
.kpi{display:flex;gap:10px;margin:15px 0} .kpi div{flex:1;background:#f8f9fa;padding:15px;border-radius:12px;text-align:center} .kpi b{font-size:22px;display:block}
.topbar{display:flex;justify-content:space-between;align-items:center}

/* --- NAVBAR LIGA --- */
.navbar{position:fixed;top:0;left:0;right:0;z-index:1000;background:#0a4a2b;box-shadow:0 2px 12px rgba(0,0,0,.25);padding:0 16px}
.navbar-inner{max-width:900px;margin:0 auto;display:flex;align-items:center;gap:14px;height:60px}
.navbar-brand{display:flex;align-items:center;gap:10px;color:white;text-decoration:none}
.navbar-brand img{width:auto;height:36px;object-fit:contain;border-radius:6px;background:white;padding:3px 8px;max-width:150px}
.navbar-brand b{font-size:15px;line-height:1.1;display:block}
.navbar-brand span{font-size:11px;opacity:.85;font-weight:400;display:block}
.navbar-links{display:flex;gap:4px;margin-left:auto;flex-wrap:wrap}
.navbar-links a{color:white;padding:8px 12px;border-radius:8px;font-size:14px;font-weight:700;white-space:nowrap}
.navbar-links a:hover{background:rgba(255,255,255,.15)}
.navbar-links a.btn-nav-salir{background:#dc3545}
.navbar-links a.btn-nav-ingresar{background:#00a650}
@media(max-width:640px){.navbar-brand span{display:none}.navbar-brand b{font-size:13px}.navbar-links a{padding:7px 8px;font-size:12px}body{padding:68px 10px 10px}}

/* PARCHE CAT - alinear botones */
.nav-links, .top-nav { display: flex !important; align-items: center !important; gap: 8px !important; }
.nav-links a, .top-nav a { display: inline-flex !important; align-items: center !important; justify-content: center !important; line-height: 1 !important; padding: 8px 14px !important; margin: 0 !important; box-sizing: border-box; }
.export-row, .botones-exportar { display: flex !important; gap: 10px !important; width: 100% !important; }
.export-row a, .botones-exportar a { flex: 0 0 auto !important; display: flex !important; align-items: center !important; justify-content: center !important; text-align: center !important; padding: 12px 8px !important; margin: 0 !important; box-sizing: border-box; white-space: nowrap; }

/* PARCHE CAT CENTRAR - 3 botones EXPORTAR al centro */
.export-row, .botones-exportar { display: flex !important; justify-content: center !important; align-items: center !important; gap: 10px !important; width: 100% !important; flex-wrap: wrap !important; }
.export-row a, .botones-exportar a { flex: 0 0 auto !important; display: inline-flex !important; align-items: center !important; justify-content: center !important; }

</style>
<nav class="navbar"><div class="navbar-inner">
<a class="navbar-brand" href="/"><img src="/logo.png"><span><b>LiMen</b><span>Autogestión de Jugadores - LiMen</span></span></a>
<div class="navbar-links">
<a href="/">Inicio</a>
<a href="/registro">Crear Cuenta</a>
<a href="/login" class="btn-nav-ingresar">Ingresar</a>
<a href="/admin">Admin</a>
<a href="/logout" class="btn-nav-salir">Salir</a>
</div></div></nav>

"""
app.secret_key = "liga-mendocina-demo-123"
import os
DATA_DIR = os.environ.get("DATA_DIR") or ("/data" if os.path.exists("/data") else "/var/data" if os.path.exists("/var/data") else ".")
os.makedirs(DATA_DIR, exist_ok=True)
DB = os.path.join(DATA_DIR, "liga.db")
# Migrar base vieja al disco la primera vez
if DATA_DIR in ("/data","/var/data") and not os.path.exists(DB) and os.path.exists("liga.db"):
    import shutil
    shutil.copy("liga.db", DB)
    print("MIGRADO liga.db a /data")

EMAIL_REMITENTE = os.getenv("EMAIL_REMITENTE", "tesorerialimefu@gmail.com")
EMAIL_CLAVE_APP = os.getenv("EMAIL_CLAVE_APP", "")



# --- MIGRACION BAJA V2: asegurar columna estado ---
try:
    import sqlite3 as _sq
    _mdb = _sq.connect(DB)
    _cols = [r[1] for r in _mdb.execute("PRAGMA table_info(jugadores)").fetchall()]
    if "estado" not in _cols:
        _mdb.execute("ALTER TABLE jugadores ADD COLUMN estado TEXT DEFAULT 'ACTIVO'")
        _mdb.execute("UPDATE jugadores SET estado='ACTIVO' WHERE estado IS NULL OR estado=''")
        _mdb.commit()
    _mdb.close()
except Exception as e:
    print("Migracion estado V2:", e)

@app.route("/logo.png")
def logo():
    if os.path.exists("logo.png"):
        return send_file("logo.png", mimetype="image/png")
    return "", 404

ADMIN_USER = os.getenv("ADMIN_USER", "admin@liga.com")
ADMIN_PASS = os.getenv("ADMIN_PASS", "admin123")

JUGADORES = {
    "50812892": {"nombre": "BENJAMIN CASTRO CAMPOS", "club": "LUJAN SPORT CLUB", "categoria": "U-15", "torneo": "COPA PLATA 8VA"},
    "51469824": {"nombre": "MATIAS SEBASTIAN GONZALEZ", "club": "LUJAN SPORT CLUB", "categoria": "U-15", "torneo": "COPA PLATA 8VA"},
    "50953809": {"nombre": "LAUTARO SALCEDO", "club": "LUJAN SPORT CLUB", "categoria": "U-15", "torneo": "COPA PLATA 8VA"},
    "51090610": {"nombre": "MARIANO ANDRES MARTINEZ", "club": "LUJAN SPORT CLUB", "categoria": "U-15", "torneo": "COPA PLATA 8VA"},
    "52516346": {"nombre": "VALENTINO SALCEDO", "club": "LUJAN SPORT CLUB", "categoria": "U-13", "torneo": "COPA PLATA 10MA"},
    "53158209": {"nombre": "AGOSTINO VIEL EDCORIAZA", "club": "LUJAN SPORT CLUB", "categoria": "U-13", "torneo": "COPA PLATA 10MA"},
    "52939620": {"nombre": "JOAQUIN ARIEL PALEO DAVILA", "club": "LUJAN SPORT CLUB", "categoria": "U-13", "torneo": "COPA PLATA 10MA"},
    "51016535": {"nombre": "JUAN CRUZ OCTAVIO GIUNTA VEGA", "club": "DEPORTIVO MAIPU", "categoria": "U-15", "torneo": "COPA ORO 8VA"},
}
CARGOS = [
    {"id": 1, "nombre": "Inscripcion Anual Liga 2026/2027", "monto": 40000},
    {"id": 2, "nombre": "Seguro Deportivo Obligatorio", "monto": 8000},
    {"id": 3, "nombre": "Carnet / Ficha del Jugador", "monto": 5000},
]

def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB, timeout=30)
        g.db.row_factory = sqlite3.Row
        try:
            g.db.execute("PRAGMA journal_mode=WAL")
            g.db.execute("PRAGMA busy_timeout=30000")
            g.db.execute("PRAGMA synchronous=NORMAL")
        except Exception as e:
            print("WAL:", e)
    return g.db

@app.teardown_appcontext
def close_db(e=None):
    db = g.pop("db", None)
    if db: db.close()

def init_db():
    db = sqlite3.connect(DB, timeout=30)
    try:
        db.execute("PRAGMA journal_mode=WAL")
        db.execute("PRAGMA busy_timeout=30000")
    except Exception: pass
    db.execute("CREATE TABLE IF NOT EXISTS usuarios (email TEXT PRIMARY KEY, dni_jugador TEXT, password TEXT, nombre TEXT)")
    # MIGRACION AUTO: si la tabla es vieja, agregar columna nombre
    try:
        cols = [c[1] for c in db.execute("PRAGMA table_info(usuarios)").fetchall()]
        if "nombre" not in cols:
            db.execute("ALTER TABLE usuarios ADD COLUMN nombre TEXT")
            db.commit()
            print("MIGRACION: agregada columna nombre a usuarios")
    except Exception as e:
        print("Migracion usuarios:", e)

    db.execute("CREATE TABLE IF NOT EXISTS pagos (email TEXT, cargo_id INTEGER, PRIMARY KEY(email, cargo_id))")
    db.execute("CREATE TABLE IF NOT EXISTS jugadores (dni TEXT PRIMARY KEY, nombre TEXT, club TEXT, categoria TEXT, torneo TEXT)")
    db.execute("CREATE TABLE IF NOT EXISTS jugadores_pendientes (id INTEGER PRIMARY KEY AUTOINCREMENT, dni TEXT UNIQUE, nombre TEXT, club TEXT, categoria TEXT, torneo TEXT, estado TEXT DEFAULT 'PENDIENTE', motivo_rechazo TEXT, fecha TEXT DEFAULT CURRENT_TIMESTAMP, anio_nacimiento TEXT)")
    try:
        _cols_p = [x[1] for x in db.execute("PRAGMA table_info(jugadores_pendientes)").fetchall()]
        if "anio_nacimiento" not in _cols_p:
            db.execute("ALTER TABLE jugadores_pendientes ADD COLUMN anio_nacimiento TEXT")
            db.commit()
    except Exception: pass
    db.execute("CREATE TABLE IF NOT EXISTS clubes (nombre TEXT PRIMARY KEY, email TEXT)")
    try:
        _cols_cl = [x[1] for x in db.execute("PRAGMA table_info(clubes)").fetchall()]
        if "email" not in _cols_cl:
            db.execute("ALTER TABLE clubes ADD COLUMN email TEXT")
            db.commit()
    except Exception: pass
    db.execute("CREATE TABLE IF NOT EXISTS clubes_usuarios (club TEXT PRIMARY KEY, usuario TEXT UNIQUE, password TEXT, debe_cambiar_clave INTEGER DEFAULT 0)")
    try:
        db.execute("UPDATE clubes_usuarios SET debe_cambiar_clave=1")
        db.commit()
        print("FORZAR CAMBIO CLAVE A TODOS ✅")
    except Exception as e:
        print("Forzar clave error:", e)
    try:
        _cols_cu = [x[1] for x in db.execute("PRAGMA table_info(clubes_usuarios)").fetchall()]
        if "debe_cambiar_clave" not in _cols_cu:
            db.execute("ALTER TABLE clubes_usuarios ADD COLUMN debe_cambiar_clave INTEGER DEFAULT 0")
            db.commit()
    except Exception: pass
    db.execute("CREATE TABLE IF NOT EXISTS categorias (nombre TEXT PRIMARY KEY)")
    db.execute("CREATE TABLE IF NOT EXISTS cargos (nombre TEXT PRIMARY KEY, monto INTEGER)")
    db.execute("CREATE TABLE IF NOT EXISTS temporadas (nombre TEXT PRIMARY KEY, activa INTEGER DEFAULT 1)")
    db.execute("CREATE TABLE IF NOT EXISTS tipos_competicion (nombre TEXT PRIMARY KEY)")
    db.execute("CREATE TABLE IF NOT EXISTS niveles (nombre TEXT PRIMARY KEY)")
    db.execute("CREATE TABLE IF NOT EXISTS torneos (nombre TEXT PRIMARY KEY, temporada TEXT, tipo TEXT)")
    # Datos iniciales desde tu Excel real
    db.execute("INSERT OR IGNORE INTO temporadas VALUES ('2026/2027', 1)")
    db.execute("INSERT OR IGNORE INTO temporadas VALUES ('2025/2026', 0)")
    db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES ('TORNEO DIVISIONES INFERIORES COPA PLATA 7MA')")
    db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES ('TORNEO DIVISIONES INFERIORES COPA PLATA 8VA')")
    db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES ('TORNEO DIVISIONES INFERIORES COPA PLATA 10MA')")
    db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES ('TORNEO DIVISIONES INFERIORES COPA ORO 8VA')")
    db.execute("INSERT OR IGNORE INTO niveles VALUES ('Aficionado')")
    db.execute("INSERT OR IGNORE INTO niveles VALUES ('Federado')")
    db.execute("INSERT OR IGNORE INTO niveles VALUES ('Profesional')")
    db.execute("INSERT OR IGNORE INTO torneos VALUES ('TORNEO CLAUSURA DIVISIONES INFERIORES COPA PLATA 7MA 26/27','2026/2027','TORNEO DIVISIONES INFERIORES COPA PLATA 7MA')")
    db.execute("INSERT OR IGNORE INTO torneos VALUES ('TORNEO CLAUSURA DIVISIONES INFERIORES COPA PLATA 8VA 26/27','2026/2027','TORNEO DIVISIONES INFERIORES COPA PLATA 8VA')")
    db.execute("INSERT OR IGNORE INTO torneos VALUES ('TORNEO CLAUSURA DIVISIONES INFERIORES COPA PLATA 10MA 26/27','2026/2027','TORNEO DIVISIONES INFERIORES COPA PLATA 10MA')")
    db.execute("INSERT OR IGNORE INTO torneos VALUES ('TORNEO CLAUSURA DIVISIONES INFERIORES COPA ORO 8VA 26/27','2026/2027','TORNEO DIVISIONES INFERIORES COPA ORO 8VA')")
    # Ampliar jugadores con los campos nuevos (si no existen)
    try: db.execute("ALTER TABLE jugadores ADD COLUMN temporada TEXT")
    except: pass
    try: db.execute("ALTER TABLE jugadores ADD COLUMN tipo TEXT")
    except: pass
    try: db.execute("ALTER TABLE jugadores ADD COLUMN nivel TEXT DEFAULT 'Aficionado'")
    except: pass
    try: db.execute("ALTER TABLE jugadores ADD COLUMN fecha_nac TEXT")
    except: pass
    cur4 = db.execute("SELECT COUNT(*) FROM categorias").fetchone()[0]
    if cur4 == 0:
        cats = set()
        for j0 in JUGADORES.values():
            cats.add(j0["categoria"])
        for c0 in cats:
            db.execute("INSERT OR IGNORE INTO categorias VALUES (?)", (c0,))
    cur5 = db.execute("SELECT COUNT(*) FROM cargos").fetchone()[0]
    if cur5 == 0:
        for n0, m0 in [("Inscripción", 90000), ("Pase", 45000)]:
            db.execute("INSERT OR IGNORE INTO cargos (nombre, concepto, monto) VALUES (?, ?, ?)", (n0, n0, m0))
    cur3 = db.execute("SELECT COUNT(*) FROM clubes").fetchone()[0]
    if cur3 == 0:
        clubs_existentes = set()
        for j0 in JUGADORES.values():
            clubs_existentes.add(j0["club"])
        for c0 in clubs_existentes:
            db.execute("INSERT OR IGNORE INTO clubes VALUES (?)", (c0,))
    # Si la tabla esta vacia, cargar los jugadores que ya teniamos en el codigo
    cur2 = db.execute("SELECT COUNT(*) FROM jugadores").fetchone()[0]
    if cur2 == 0:
        for dni0, j0 in JUGADORES.items():
            db.execute("INSERT OR IGNORE INTO jugadores VALUES (?,?,?,?,?)", (dni0, j0["nombre"], j0["club"], j0["categoria"], j0["torneo"]))
    # Cargar jugadores de la DB al diccionario en memoria
    for r in db.execute("SELECT * FROM jugadores").fetchall():
        JUGADORES[r[0]] = {"nombre": r[1], "club": r[2], "categoria": r[3], "torneo": r[4]}
    pass # no crear demo automatica
    db.commit(); db.close()

def get_usuario(email):
    if not email: return None
    db = get_db()
    row = db.execute("SELECT * FROM usuarios WHERE email=?", (email,)).fetchone()
    if not row: return None
    pagos = [r[0] for r in db.execute("SELECT cargo_id FROM pagos WHERE email=?", (email,)).fetchall()]
    return {"dni_jugador": row["dni_jugador"], "password": row["password"], "pagos": pagos}

def crear_usuario(email, dni):
    db = get_db()
    # CONTROL DNI UNICO: un DNI no puede estar en 2 usuarios
    # nombre del jugador si existe, si no el email
    nombre_jug = JUGADORES.get(dni, {}).get("nombre", "") if 'JUGADORES' in globals() else ""
    db.execute("INSERT OR IGNORE INTO usuarios (email, dni_jugador, password, nombre) VALUES (?,?,?,?)", (email, dni, dni, nombre_jug))
    db.commit()

def agregar_pago(email, cid):
    db = get_db()
    db.execute("INSERT OR IGNORE INTO pagos (email, cargo_id) VALUES (?,?)", (email, cid))
    db.commit()

def pagar_todo_db(email):
    db = get_db()
    for c in [x for x in get_cargos_pago() if x['id'] in u['pagos']]: # SOLO PAGADOS
        db.execute("INSERT OR IGNORE INTO pagos (email, cargo_id) VALUES (?,?)", (email, c["id"]))
    db.commit()

def todos_usuarios():
    db = get_db()
    rows = db.execute("SELECT * FROM usuarios").fetchall()
    out = {}
    for r in rows:
        pagos = [x[0] for x in db.execute("SELECT cargo_id FROM pagos WHERE email=?", (r["email"],)).fetchall()]
        out[r["email"]] = {"dni_jugador": r["dni_jugador"], "password": r["password"], "pagos": pagos}
    return out

def agregar_jugador_db(dni, nombre, club, categoria, torneo):
    db = get_db()
    db.execute("INSERT INTO jugadores (dni, nombre, club, categoria, torneo, estado) VALUES (?,?,?,?,?, 'ACTIVO') ON CONFLICT(dni) DO UPDATE SET nombre=excluded.nombre, club=excluded.club, categoria=excluded.categoria, torneo=excluded.torneo, estado='ACTIVO'", (dni, nombre, club, categoria, torneo))
    db.commit()
    JUGADORES[dni] = {"nombre": nombre, "club": club, "categoria": categoria, "torneo": torneo, "estado": "ACTIVO"}

def borrar_jugador_db(dni):
    db = get_db()
    db.execute("UPDATE jugadores SET estado='BAJA' WHERE dni=?", (dni,))
    db.commit()
    if dni in JUGADORES:
        JUGADORES[dni]['estado'] = 'BAJA'

def reactivar_jugador_db(dni):
    db = get_db()
    db.execute("UPDATE jugadores SET estado='ACTIVO' WHERE dni=?", (dni,))
    db.commit()
    if dni in JUGADORES:
        JUGADORES[dni]['estado'] = 'ACTIVO'

def get_clubes():
    db = get_db()
    return [r[0] for r in db.execute("SELECT nombre FROM clubes ORDER BY nombre").fetchall()]

def get_email_club(club):
    try:
        db = get_db()
        r = db.execute("SELECT email FROM clubes WHERE nombre=?", (club,)).fetchone()
        return (r[0] or "").strip() if r else ""
    except Exception:
        return ""

def notificar_club(club, asunto, texto):
    email = get_email_club(club)
    if email:
        print(f"NOTIFICAR CLUB {club} <{email}>: {asunto}")
        try:
            enviar_email(email, asunto, texto)
        except Exception as e:
            print("Error notificar club:", e)
        return email
    print(f"NOTIFICAR CLUB {club}: sin email, no se envia - {asunto}")
    return ""

# --- PARCHE CAT: USUARIOS CLUBES ---
def slug_club(nombre):
    n = str(nombre).lower().strip()
    for a,b in [("á","a"),("é","e"),("í","i"),("ó","o"),("ú","u"),("ñ","n"),("ü","u")]:
        n = n.replace(a,b)
    out = ""
    for ch in n:
        if ch.isalnum():
            out += ch
        elif ch in [" ","-","_","(",")",".","/"]:
            if not out.endswith("_"):
                out += "_"
    return out.strip("_") or "club"

def get_usuario_club(club):
    db = get_db()
    try:
        return db.execute("SELECT * FROM clubes_usuarios WHERE club=?", (club,)).fetchone()
    except Exception:
        return None

def crear_usuario_club(club):
    db = get_db()
    db.execute("CREATE TABLE IF NOT EXISTS clubes_usuarios (club TEXT PRIMARY KEY, usuario TEXT UNIQUE, password TEXT, debe_cambiar_clave INTEGER DEFAULT 0)")
    try:
        db.execute("UPDATE clubes_usuarios SET debe_cambiar_clave=1")
        db.commit()
        print("FORZAR CAMBIO CLAVE A TODOS ✅")
    except Exception as e:
        print("Forzar clave error:", e)
    try:
        _cols_cu = [x[1] for x in db.execute("PRAGMA table_info(clubes_usuarios)").fetchall()]
        if "debe_cambiar_clave" not in _cols_cu:
            db.execute("ALTER TABLE clubes_usuarios ADD COLUMN debe_cambiar_clave INTEGER DEFAULT 0")
            db.commit()
    except Exception: pass
    # FIX CAT: Si el club YA tiene usuario, NO crear uno con _2. Reutilizar el original y resetear clave.
    existente = db.execute("SELECT * FROM clubes_usuarios WHERE club=?", (club,)).fetchone()
    if existente:
        db.execute("UPDATE clubes_usuarios SET password='1234', debe_cambiar_clave=1 WHERE club=?", (club,))
        db.commit()
        print(f"Club ya tenia usuario, reutilizo: {existente['usuario']} ✅")
        return existente['usuario']
    # Si el usuario slug ya existe pero es de OTRO club (nombre parecido), buscar por usuario
    base = slug_club(club)
    usuario = base
    i = 2
    while db.execute("SELECT 1 FROM clubes_usuarios WHERE usuario=?", (usuario,)).fetchone():
        # Si el usuario que existe es de este mismo club (por nombre parecido), reutilizarlo
        _otro = db.execute("SELECT * FROM clubes_usuarios WHERE usuario=?", (usuario,)).fetchone()
        if _otro and _otro['club'] == club:
            break
        usuario = f"{base}_{i}"
        i += 1
    db.execute("INSERT OR IGNORE INTO clubes_usuarios (club, usuario, password, debe_cambiar_clave) VALUES (?,?,?,1)", (club, usuario, "1234"))
    db.execute("UPDATE clubes_usuarios SET debe_cambiar_clave=1 WHERE club=?", (club,))
    db.commit()
    return usuario

def agregar_club_db(nombre, email=""):
    db = get_db()
    db.execute("INSERT OR IGNORE INTO clubes (nombre, email) VALUES (?,?)", (nombre, email or ""))
    if email:
        db.execute("UPDATE clubes SET email=? WHERE nombre=?", (email, nombre))
    db.commit()

def borrar_club_db(nombre):
    db = get_db()
    db.execute("DELETE FROM clubes WHERE nombre=?", (nombre,))
    db.commit()

def get_categorias():
    db = get_db()
    return [r[0] for r in db.execute("SELECT nombre FROM categorias ORDER BY nombre").fetchall()]

def agregar_categoria_db(nombre):
    db = get_db()
    db.execute("INSERT OR IGNORE INTO categorias VALUES (?)", (nombre,))
    db.commit()

def borrar_categoria_db(nombre):
    db = get_db()
    db.execute("DELETE FROM categorias WHERE nombre=?", (nombre,))
    db.commit()

def migrar_cargos_viejos():
    try:
        db = get_db()
        rows = [r[0] for r in db.execute("SELECT nombre FROM cargos").fetchall()]
        if "INSCRIPCION" in rows or "SEGURO" in rows or "CARNET" in rows:
            db.execute("DELETE FROM cargos")
            for n0, m0 in [("Inscripción", 90000), ("Pase", 45000)]:
                db.execute("INSERT OR IGNORE INTO cargos (nombre, concepto, monto) VALUES (?, ?, ?)", (n0, n0, m0))
            db.commit()
    except Exception as e:
        print("migrar cargos:", e)


# --- Esquema esperado (el bueno, el de tu PC) ---
ESQUEMA_ESPERADO = {
    "pagos": [("id","INTEGER PRIMARY KEY AUTOINCREMENT"),("dni","TEXT"),("club","TEXT"),("monto","REAL"),("fecha","TEXT"),("concepto","TEXT"),("pagado_por","TEXT"),("cargo_id","INTEGER"),("email","TEXT"),("nombre","TEXT")],
    "jugadores": [("dni","TEXT"),("nombre","TEXT"),("club","TEXT"),("categoria","TEXT"),("torneo","TEXT"),("temporada","TEXT"),("tipo","TEXT"),("nivel","TEXT DEFAULT 'Aficionado'"),("fecha_nac","TEXT"),("estado","TEXT DEFAULT 'ACTIVO'"),("email","TEXT"),("telefono","TEXT"),("celular","TEXT"),("direccion","TEXT"),("nacimiento","TEXT"),("sexo","TEXT"),("padre","TEXT"),("madre","TEXT"),("tutor","TEXT"),("contacto","TEXT"),("observaciones","TEXT"),("habilitado","TEXT"),("pago","TEXT"),("pagado","TEXT"),("debe","TEXT"),("saldo","TEXT"),("apellido","TEXT")],
    "cargos": [("nombre","TEXT"),("monto","REAL DEFAULT 0"),("concepto","TEXT"),("categoria","TEXT DEFAULT 'Liga'")],
}
def ensure_all_schema(db):
    try:
        for tabla, cols in ESQUEMA_ESPERADO.items():
            existe = db.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (tabla,)).fetchone()
            if not existe:
                defs = ", ".join(f"{n} {ty}" for n, ty in cols)
                db.execute(f"CREATE TABLE IF NOT EXISTS {tabla} ({defs})")
                continue
            actuales = [r[1] for r in db.execute(f"PRAGMA table_info({tabla})").fetchall()]
            for nombre_col, tipo_col in cols:
                if nombre_col not in actuales:
                    # id no se puede agregar si es PK, lo saltamos
                    if nombre_col == "id":
                        continue
                    try:
                        tipo_limpio = tipo_col.replace("DEFAULT CURRENT_TIMESTAMP", "").replace("DEFAULT CURRENT_DATE", "").strip()
                        db.execute(f"ALTER TABLE {tabla} ADD COLUMN {nombre_col} {tipo_limpio}")
                        print(f"ensure_all: agregada {tabla}.{nombre_col}")
                    except Exception as e:
                        print(f"ensure_all {tabla}.{nombre_col}:", e)
        db.commit()
    except Exception as e:
        print("ensure_all_schema:", e)

def ensure_cargos_schema(db):
    ensure_all_schema(db)
    try:
        cols = [r[1] for r in db.execute("PRAGMA table_info(cargos)").fetchall()]
        if "nombre" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN nombre TEXT")
        if "monto" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN monto REAL DEFAULT 0")
        if "concepto" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN concepto TEXT")
        if "categoria" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN categoria TEXT DEFAULT 'Liga'")
        if "estado" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN estado TEXT DEFAULT 'VIGENTE'")
        if "tipo" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN tipo TEXT DEFAULT 'OBLIGATORIO'")
        if "fecha_creacion" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN fecha_creacion TEXT")
        if "fecha_baja" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN fecha_baja TEXT")
        if "motivo_baja" not in cols:
            db.execute("ALTER TABLE cargos ADD COLUMN motivo_baja TEXT")
        db.execute("UPDATE cargos SET estado='VIGENTE' WHERE estado IS NULL OR estado=''")
        db.execute("UPDATE cargos SET tipo=CASE WHEN UPPER(nombre) LIKE '%PASE%' THEN 'OPCIONAL' ELSE 'OBLIGATORIO' END WHERE tipo IS NULL OR tipo=''")
        # Si concepto esta vacio, copiar nombre
        db.execute("UPDATE cargos SET concepto = nombre WHERE concepto IS NULL OR concepto = ''")
        db.execute("UPDATE cargos SET categoria = 'Liga' WHERE categoria IS NULL OR categoria = ''")
        db.commit()
    except Exception as e:
        print("ensure_cargos_schema:", e)

def get_cargos_pago():
    migrar_cargos_viejos()
    db = get_db()
    ensure_cargos_schema(db)
    rows = db.execute("SELECT rowid as id, nombre, monto, COALESCE(tipo,'OBLIGATORIO') FROM cargos WHERE COALESCE(estado,'VIGENTE')='VIGENTE' ORDER BY rowid").fetchall()
    return [{"id": r[0], "nombre": r[1], "monto": r[2], "tipo": r[3]} for r in rows]

def get_cargos():
    db = get_db()
    ensure_cargos_schema(db)
    return db.execute("SELECT nombre, monto, COALESCE(estado,'VIGENTE'), COALESCE(tipo,'OBLIGATORIO'), COALESCE(fecha_creacion,''), COALESCE(fecha_baja,''), COALESCE(motivo_baja,'') FROM cargos ORDER BY rowid").fetchall()

def agregar_cargo_db(nombre, monto):
    db = get_db()
    ensure_cargos_schema(db)
    from datetime import datetime
    hoy = datetime.now().strftime("%d/%m/%Y %H:%M")
    tipo = 'OPCIONAL' if 'PASE' in nombre.upper() else 'OBLIGATORIO'
    # Si ya existe VIGENTE con ese nombre, no pisar, avisar
    ex = db.execute("SELECT rowid FROM cargos WHERE nombre=? AND COALESCE(estado,'VIGENTE')='VIGENTE'", (nombre,)).fetchone()
    if ex:
        raise ValueError("Ya existe un cargo VIGENTE con ese nombre. Dal de baja primero y crea uno nuevo.")
    db.execute("INSERT INTO cargos (nombre, concepto, monto, categoria, estado, tipo, fecha_creacion) VALUES (?, ?, ?, 'Liga', 'VIGENTE', ?, ?)", (nombre, nombre, monto, tipo, hoy))
    db.commit()

def borrar_cargo_db(nombre, motivo=""):
    db = get_db()
    ensure_cargos_schema(db)
    from datetime import datetime
    hoy = datetime.now().strftime("%d/%m/%Y %H:%M")
    db.execute("UPDATE cargos SET estado='DADO DE BAJA', fecha_baja=?, motivo_baja=? WHERE nombre=? AND COALESCE(estado,'VIGENTE')='VIGENTE'", (hoy, motivo, nombre))
    db.commit()

def limpiar_datos_prueba():
    db = get_db()
    db.execute("DELETE FROM pagos")
    db.execute("DELETE FROM usuarios")
    db.commit()

init_db()

def _enviar_email_real(destinatario, asunto, texto, pdf_bytes=None, pdf_nombre="recibo.pdf"):
    try:
        msg = MIMEMultipart()
        msg["From"] = formataddr(("LiMen - Liga Mendocina", EMAIL_REMITENTE))
        msg["Reply-To"] = EMAIL_REMITENTE
        msg["To"] = destinatario
        msg["Subject"] = asunto
        msg.attach(MIMEText(texto, "plain"))
        if pdf_bytes:
            adj = MIMEApplication(pdf_bytes, _subtype="pdf")
            adj.add_header("Content-Disposition", "attachment", filename=pdf_nombre)
            msg.attach(adj)
        server = smtplib.SMTP("smtp.gmail.com", 587, timeout=20)
        server.starttls()
        server.login(EMAIL_REMITENTE, EMAIL_CLAVE_APP)
        server.send_message(msg)
        server.quit()
        print("Email enviado a " + destinatario)
        return True
    except Exception as e:
        print("Error enviando email: " + str(e))
        return False

def enviar_email(destinatario, asunto, texto, pdf_bytes=None, pdf_nombre="recibo.pdf"):
    threading.Thread(target=_enviar_email_real, args=(destinatario, asunto, texto, pdf_bytes, pdf_nombre), daemon=True).start()
    return True

def formatear_pesos(v):
    try:
        n = float(v or 0)
        # 90000 -> $90.000  |  90500.5 -> $90.501
        s = f"{n:,.0f}" if n == int(n) else f"{n:,.2f}"
        return "$" + s.replace(",", ".")
    except:
        return f"${v}"

def reservar_numero_recibo(nombre_jugador, dni, club, total, detalle=None):
    # Busca tu base .db
    import glob, sqlite3, json
    from datetime import datetime
    dbs = glob.glob("*.db") + glob.glob("*.sqlite") + glob.glob("*.sqlite3")
    db_file = dbs[0] if dbs else "liga.db"
    con = sqlite3.connect(db_file)
    con.execute('''CREATE TABLE IF NOT EXISTS recibos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        numero TEXT, fecha TEXT, jugador TEXT, dni TEXT, club TEXT, total REAL, detalle TEXT,
        tipo_comprobante TEXT, punto_venta INTEGER, cae TEXT, cae_vencimiento TEXT, qr_url TEXT, estado TEXT DEFAULT 'INTERNO'
    )''')
    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")
    det_txt = json.dumps(detalle, default=str, ensure_ascii=False) if detalle else ""
    cur = con.execute("INSERT INTO recibos (fecha, jugador, dni, club, total, detalle, estado) VALUES (?,?,?,?,?,?, 'INTERNO')",
                      (fecha, nombre_jugador, dni, club, total, det_txt))
    nid = cur.lastrowid
    numero = f"{nid:06d}"
    con.execute("UPDATE recibos SET numero=? WHERE id=?", (numero, nid))
    con.commit()
    con.close()
    return numero, fecha

def buscar_recibo_existente(nombre_jugador, total, detalle=None):
    import glob, sqlite3, json
    dbs = glob.glob("*.db") + glob.glob("*.sqlite") + glob.glob("*.sqlite3")
    if not dbs: return None, None
    try:
        con = sqlite3.connect(dbs[0])
        # Busca por jugador + total, el ultimo. El detalle tiene el nombre del cargo.
        nombre_cargo = ""
        if detalle and len(detalle) > 0 and isinstance(detalle[0], dict):
            nombre_cargo = detalle[0].get("nombre","")
        row = None
        if nombre_cargo:
            row = con.execute("SELECT numero, fecha FROM recibos WHERE jugador=? AND total=? AND detalle LIKE ? ORDER BY id DESC LIMIT 1",
                              (nombre_jugador, total, f"%{nombre_cargo}%")).fetchone()
        if not row:
            row = con.execute("SELECT numero, fecha FROM recibos WHERE jugador=? AND total=? ORDER BY id DESC LIMIT 1",
                              (nombre_jugador, total)).fetchone()
        con.close()
        return (row[0], row[1]) if row else (None, None)
    except Exception as e:
        print("buscar_recibo error", e)
        return None, None

def generar_pdf_recibo(nombre_jugador, dni, club, total, detalle=None, numero=None, fecha=None):
    from datetime import datetime
    if numero is None or fecha is None:
        num_res, fecha_res = reservar_numero_recibo(nombre_jugador, dni, club, total, detalle)
        if numero is None:
            numero = num_res
        if fecha is None:
            fecha = fecha_res
    from fpdf import FPDF
    pdf = FPDF()
    pdf.add_page()
    # --- LOGO LiMen ---
    import os
    if os.path.exists("logo.png"):
        try:
            pdf.image("logo.png", x=91, y=8, w=28)
            pdf.ln(35)
        except Exception as e:
            print("logo fallo:", e)
    pdf.set_font("Arial", "B", 16)
    pdf.cell(0, 10, "RECIBO DE PAGO - LiMen", ln=True, align="C")
    pdf.set_font("Arial", "", 11)
    pdf.cell(0, 8, f"N° Recibo: {numero}", ln=True, align="C")
    pdf.cell(0, 8, f"Fecha: {fecha}", ln=True, align="C")
    pdf.ln(2)
    pdf.set_font("Arial", "", 12)
    pdf.cell(0, 10, f"Jugador: {nombre_jugador}", ln=True)
    pdf.cell(0, 10, f"DNI: {dni}", ln=True)
    pdf.cell(0, 10, f"Club: {club}", ln=True)
    pdf.cell(0, 10, "Detalle:", ln=True)
    if detalle is None:
        detalle = []
    for c in detalle:
        # c puede ser dict {"nombre","monto"} o tupla
        if isinstance(c, dict):
            nom, mon = c["nombre"], c["monto"]
        else:
            nom, mon = c[0], c[1]
        pdf.cell(0, 10, f"- {nom}: {formatear_pesos(mon)}", ln=True)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 10, f"Total abonado: {formatear_pesos(total)}", ln=True)
    out = pdf.output(dest="S")
    if isinstance(out, bytearray):
        return bytes(out)
    if isinstance(out, str):
        return out.encode("latin-1", "ignore")
    return bytes(out)

@app.route("/")
def index():
    return render_template_string(ESTILO + """
    <div class="card center">
        <img src="/logo.png" class="logo">
        <h1>LiMen - Liga Mendoza</h1>
        <p><b>Autogestión de Jugadores - LiMen</b></p>
        <a href="/registro"><button>SOY PADRE / MADRE - CREAR MI CUENTA</button></a><br><br>
        <a href="/login"><button style="background:#222">YA TENGO CUENTA - INGRESAR</button></a><br><br>
        <a href="/admin">Acceso Liga / Admin</a>
        <p class="small" style="margin-top:16px">¿Problemas de Ingreso? Contactarse a: <a href="mailto:tesorerialimefu@gmail.com">LiMen - Liga Mendocina &lt;tesorerialimefu@gmail.com&gt;</a></p>
    </div>
    """)

@app.route("/registro", methods=["GET","POST"])
def registro():
    if request.method == "POST":
        email = request.form["email"].lower().strip()
        dni = request.form["dni"].strip()
        if dni not in JUGADORES:
            return render_template_string(ESTILO + "<div class='card center'><h2>DNI no encontrado</h2><p>El DNI " + dni + " no esta en la base.<br><br><b>Verificar con su club.</b></p><a href='/registro'><button class='btn-sec'>Volver</button></a></div>")
        # CONTROL DNI UNICO: un DNI = un solo usuario
        db_tmp = get_db()
        existe = db_tmp.execute("SELECT email FROM usuarios WHERE dni_jugador=?", (dni,)).fetchone()
        if existe:
            return render_template_string(ESTILO + "<div class='card center'><h2>⚠️ Ese jugador ya está asociado</h2><p>El DNI <b>" + dni + "</b> ya está asociado al usuario <b>" + existe[0] + "</b>.<br>Si sos el papá/mamá, pedile al Admin que libere ese jugador.<br>Si te equivocaste de DNI, volvé e intentá con otro.</p><a href='/registro'><button class='btn-sec'>Volver a Registro</button></a></div>")
        if get_usuario(email):
            return redirect("/login")
        crear_usuario(email, dni)
        jug = JUGADORES[dni]
        enviar_email(email, "Tu cuenta LiMen esta lista", "Hola!\n\nTu cuenta en LiMen - Liga Mendocina de Futbol ya esta creada.\n\nPodes ingresar en: https://liga-mendocina-demo.onrender.com/login\n\nTu usuario es tu email: " + email + "\nTu acceso es el DNI del jugador: " + dni + "\nJugador: " + jug["nombre"] + "\n\nSi no pediste esta cuenta, ignora este correo.\n\nGracias!\nTesoreria LiMen - Liga Mendocina")
        return render_template_string(ESTILO + "<div class='card center'><h2>Cuenta creada!</h2><p>Te enviamos un correo a <b>" + email + "</b></p><p><b>Clave:</b> " + dni + "<br><b>Jugador:</b> " + jug["nombre"] + "</p><a href='/login'><button>INGRESAR AHORA</button></a></div>")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini"><h2 class="center">Crear cuenta</h2>
    <form method="post"><label>Tu Email</label><input name="email" type="email" required placeholder="papa@gmail.com">
    <label>DNI del Jugador</label><input name="dni" required placeholder="Ej: 50035043" inputmode="numeric">
    <button>VALIDAR Y CREAR CUENTA</button></form><a href="/">Volver</a></div>
    """)

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        email = request.form["email"].lower().strip()
        clave = request.form["password"].strip()
        # PARCHE CAT: LOGIN CLUB
        try:
            row_club = get_db().execute("SELECT * FROM clubes_usuarios WHERE usuario=?", (email,)).fetchone()
        except Exception:
            row_club = None
        if row_club and row_club["password"] == clave:
            session["club_usuario"] = email
            session["club"] = row_club["club"]
            try:
                _dc = int(row_club["debe_cambiar_clave"] or 0)
            except Exception:
                _dc = 0
            if _dc == 1:
                return redirect("/club/cambiar_clave")
            return redirect("/club/panel")
        u = get_usuario(email)
        if u and isinstance(u, dict) and u.get("password") == clave:
            session["email"] = email
            return redirect("/panel")
        return render_template_string(ESTILO + "<div class='card center'><h2>Datos incorrectos</h2><a href='/login'><button class='btn-sec'>Reintentar</button></a></div>")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini"><h2 class="center">Ingresar</h2>
    <form method="post"><label>Usuario (tu email o usuario de club)</label><input name="email" type="text" required>
    <label>Clave</label><input name="password" type="password" required placeholder="Tu DNI">
    <button>INGRESAR</button></form><p style='text-align:center;margin-top:12px'><a href="/olvidado" style='color:#e91e63;font-weight:bold'>¿Olvidaste tu DNI / Clave? Recuperar acá</a></p><p class="small" style="text-align:center">¿Problemas de Ingreso? Contactarse a: <a href="mailto:tesorerialimefu@gmail.com">LiMen - Liga Mendocina &lt;tesorerialimefu@gmail.com&gt;</a></p><a href="/">Volver</a></div>
    """)

@app.route("/panel")
def panel():
    email = session.get("email")
    if not email: return redirect("/login")
    u = get_usuario(email)
    if not u: return redirect("/login")
    jug = JUGADORES[u["dni_jugador"]]
    CARGOS_DYN = get_cargos_pago()
    total = sum(c["monto"] for c in CARGOS_DYN)
    pagado_total = sum(c["monto"] for c in CARGOS_DYN if c["id"] in u["pagos"])
    pendiente = total - pagado_total
    # HISTORIAL DE PAGOS
    historial_html = "<h3>Historial de pagos</h3>"
    if not u['pagos']:
        historial_html += "<p class='small'>Todavia no hay pagos registrados.</p>"
    else:
        historial_html += "<div style='background:#f8f9fa;border-radius:10px;padding:10px;'>"
        for c in [x for x in get_cargos_pago() if x['id'] in u['pagos']]: # SOLO PAGADOS
            if c['id'] in u['pagos']:
                historial_html += "<div class='cargo'><span>✅ " + c['nombre'] + " - PAGADO</span><span><b>$" + str(c['monto']) + "</b> <a href='/descargar_recibo/" + str(c['id']) + "'><button style='width:auto;padding:6px 12px;font-size:13px;background:#1d6f42;'>DESCARGAR PDF</button></a></span></div>"
        historial_html += "<p style='text-align:right;'><b>Total pagado: $" + str(pagado_total) + "</b></p>"
        if pendiente == 0:
            historial_html += "<a href='/descargar_recibo_total'><button class='btn-sec'>DESCARGAR COMPROBANTE TOTAL EN PDF</button></a>"
        historial_html += "</div>"
    # NUEVA REGLA: Habilita solo INSCRIPCION (OBLIGATORIO). PASE es OPCIONAL y no bloquea.
    _oblig = [c for c in get_cargos_pago() if c.get("tipo","OBLIGATORIO")=="OBLIGATORIO" and "PASE" not in str(c.get("nombre","")).upper()]
    _pend_oblig = sum(c["monto"] for c in _oblig if c["id"] not in u["pagos"])
    habilitado = _pend_oblig == 0
    cargos_html = ""
    for c in get_cargos_pago(): # TODOS: pagados y pendientes
        if c["id"] in u["pagos"]:
            estado = '<span class="pagado">PAGADO</span>'
        else:
            estado = '<a href="/pagar/' + str(c["id"]) + '"><button style="width:auto;padding:9px 18px">PAGAR CON MP</button></a>'
        cargos_html += '<div class="cargo"><span>' + c["nombre"] + '</span><span><b>$' + str(c["monto"]) + '</b> ' + estado + '</span></div>'
    if habilitado:
        badge = '<span class="badge habilitado">HABILITADO PARA JUGAR</span>'
        btn_todo = ""
    else:
        badge = '<span class="badge pendiente-bg">PENDIENTE DE PAGO</span>'
        btn_todo = '' # Sin PAGAR TODO: cada cargo se paga por separado
    return render_template_string(ESTILO + "<div class='card'><div class='topbar'><b>Hola, " + email + "</b> <a href='/logout'>Salir</a></div><div class='center'><img src='/logo.png' class='logo-mini'></div><h2 class='center'>" + jug["nombre"] + "</h2><div style='background:#f0f7f2;border:2px solid #0a4a2b;border-radius:14px;padding:16px;margin:14px 0;'><div style='text-align:center;font-size:13px;color:#666;font-weight:700;'>FICHA DEL JUGADOR</div><div style='margin-top:10px;font-size:15px;'><b>JUGADOR:</b> " + jug["nombre"] + "<br><b>DNI:</b> " + u["dni_jugador"] + "<br><b>CLUB:</b> " + jug["club"] + "<br><b>CATEGORIA:</b> " + jug["categoria"] + "<br><b>TORNEO:</b> " + jug["torneo"] + "</div></div><p class='center'>Estado: " + badge + "</p><h3>Cargos a pagar</h3>" + cargos_html + historial_html + "<p style='text-align:right'><b>Total pendiente: $" + str(pendiente) + "</b></p>" + btn_todo + "</div>")

@app.route("/pagar/<int:cid>")
def pagar(cid):
    email = session.get("email")
    if not email: return redirect("/login")
    u = get_usuario(email)
    if not u: return redirect("/login")
    if cid in u["pagos"]:
        return redirect("/panel")
    cargos = [c for c in get_cargos_pago() if c["id"] == cid]
    if not cargos:
        return redirect("/panel")
    c = cargos[0]
    jug = JUGADORES[u["dni_jugador"]]
    try:
        from mercadopago_service import crear_preferencia
        base = os.getenv("BASE_URL", "http://localhost:5000")
        pref = crear_preferencia(
            cuota_id=f"{email}|{cid}",
            titulo=f"{c['nombre']} - {jug['nombre']}",
            monto=float(c["monto"]),
            email_pagador=email,
            back_urls={"success": f"{base}/pago-exitoso", "failure": f"{base}/pago-fallido", "pending": f"{base}/pago-pendiente"},
        )
        print("MP pref:", pref)
        if pref.get("error"):
            return f"<h2>Error Mercado Pago</h2><p>{pref.get('message')} - {pref.get('error')}</p><a href='/panel'>Volver</a>"
        init_point = pref.get("init_point") or pref.get("sandbox_init_point")
        if init_point:
            return redirect(init_point)
    except Exception as e:
        print("Error MP pagar:", e)
    return redirect("/panel")

@app.route("/pago-exitoso")
def pago_exitoso():
    return render_template_string(ESTILO + "<div class='card center'><h2>✅ Pago recibido</h2><p>Estamos confirmando tu pago con Mercado Pago.</p><p>En unos segundos vas a ver el cargo como PAGADO y te llega el recibo por email.</p><a href='/panel'><button>VOLVER AL PANEL</button></a></div>")

@app.route("/pago-fallido")
def pago_fallido():
    return render_template_string(ESTILO + "<div class='card center'><h2>❌ Pago no completado</h2><p>No se pudo completar el pago. Podes intentarlo de nuevo.</p><a href='/panel'><button>VOLVER AL PANEL</button></a></div>")

@app.route("/pago-pendiente")
def pago_pendiente():
    return render_template_string(ESTILO + "<div class='card center'><h2>⏳ Pago pendiente</h2><p>Tu pago quedo pendiente de confirmacion. Cuando se acredite te avisamos.</p><a href='/panel'><button>VOLVER AL PANEL</button></a></div>")

@app.route("/pagar_todo")
def pagar_todo():
    email = session.get("email")
    if not email: return redirect("/login")
    pagar_todo_db(email)
    u = get_usuario(email)
    jug = JUGADORES[u["dni_jugador"]]
    monto_pago = sum(c["monto"] for c in get_cargos_pago() if c["id"] in u["pagos"])
    pdf_bytes = generar_pdf_recibo(jug["nombre"], u["dni_jugador"], jug["club"], monto_pago, detalle=get_cargos_pago())
    enviar_email(email, "Recibo de Pago - LiMen", "Gracias! Pagaste $" + str(monto_pago) + " por " + jug["nombre"] + ". Adjunto tu recibo. Ya estas HABILITADO.", pdf_bytes=pdf_bytes)
    return redirect("/panel")



@app.route("/descargar_recibo/<int:cid>")
def descargar_recibo(cid):

    email = session.get("email")
    if not email: return redirect("/login")
    u = get_usuario(email)
    if not u or cid not in u["pagos"]: return redirect("/panel")
    jug = JUGADORES[u["dni_jugador"]]
    cargo = [c for c in get_cargos_pago() if c["id"] == cid][0]
    num_ex, fecha_ex = buscar_recibo_existente(jug["nombre"], cargo["monto"], detalle=[cargo])
    pdf_bytes = generar_pdf_recibo(jug["nombre"], u["dni_jugador"], jug["club"], cargo["monto"], detalle=[cargo], numero=num_ex, fecha=fecha_ex)
    return (pdf_bytes, 200, {"Content-Type": "application/pdf", "Content-Disposition": "attachment; filename=recibo_" + str(cid) + ".pdf"})

@app.route("/descargar_recibo_total")
def descargar_recibo_total():

    email = session.get("email")
    if not email: return redirect("/login")
    u = get_usuario(email)
    jug = JUGADORES[u["dni_jugador"]]
    total_pagado = sum(c["monto"] for c in get_cargos_pago() if c["id"] in u["pagos"])
    _det_total = [c for c in get_cargos_pago() if c["id"] in u["pagos"]]
    num_ex2, fecha_ex2 = buscar_recibo_existente(jug["nombre"], total_pagado, detalle=_det_total)
    pdf_bytes = generar_pdf_recibo(jug["nombre"], u["dni_jugador"], jug["club"], total_pagado, detalle=_det_total, numero=num_ex2, fecha=fecha_ex2)
    return (pdf_bytes, 200, {"Content-Type": "application/pdf", "Content-Disposition": "attachment; filename=recibo_total.pdf"})

@app.route("/admin/backup")
def admin_backup():
    if not session.get("admin"): return redirect("/admin")
    if session.get("admin_rol") != "SUPER ADMIN": return redirect("/admin/panel")
    import os
    from flask import send_file
    from datetime import datetime
    db_path = globals().get("DB", "liga.db")
    if not os.path.exists(db_path):
        return "No hay base de datos", 404
    nombre = f"backup_liga_{datetime.now().strftime('%Y%m%d_%H%M')}.db"
    return send_file(db_path, as_attachment=True, download_name=nombre)

@app.route("/admin/restore", methods=["GET","POST"])
def admin_restore():
    if not session.get("admin"): return redirect("/admin")
    if session.get("admin_rol") != "SUPER ADMIN": return redirect("/admin/panel")
    import os, sqlite3
    if request.method == "POST":
        f = request.files.get("archivo")
        if not f or not f.filename:
            return ESTILO + "<div class='card'><h2>No elegiste archivo</h2><a href='/admin/panel'>Volver</a></div>"
        db_path = globals().get("DB", "liga.db")
        try:
            import shutil
            shutil.copy(db_path, db_path + ".antes_de_restore")
        except: pass
        f.save(db_path)
        try:
            con = sqlite3.connect(db_path)
            con.execute("SELECT name FROM sqlite_master LIMIT 1").fetchone()
            con.close()
        except Exception as e:
            return ESTILO + f"<div class='card'><h2>Archivo no valido</h2><p>{e}</p><a href='/admin/panel'>Volver</a></div>"
        return ESTILO + "<div class='card'><h2>Backup restaurado!</h2><p>Se guardo copia anterior como liga.db.antes_de_restore</p><a href='/admin/panel'>Volver a Admin</a></div>"
    return ESTILO + """<div class='card' style='max-width:600px'><h2>Restaurar Backup</h2>
    <p style='color:#d32f2f'><b>CUIDADO:</b> Esto pisa TODA la base actual. Primero hace Descargar Backup.</p>
    <form method='post' enctype='multipart/form-data' style='display:flex;flex-direction:column;gap:12px'>
    <input type='file' name='archivo' accept='.db,.sqlite,.sqlite3' required style='padding:12px;border:1px dashed #ccc;border-radius:8px'>
    <button style='background:#d32f2f'>RESTAURAR BACKUP</button>
    </form><p><a href='/admin/panel'>Cancelar</a></p></div>"""

@app.route("/admin/recibos")
def admin_recibos():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    from flask import request
    q = (request.args.get("q","") or "").strip().lower()

    # CARGOS: merge fijo (121) + DB. El fijo tiene los montos reales.
    CARGOS_MAP = {}
    try:
        # 1. Fijos del codigo
        if 'CARGOS' in globals():
            for c in CARGOS:
                CARGOS_MAP[c["id"]] = c
                CARGOS_MAP[str(c["id"])] = c
                CARGOS_MAP[str(c["nombre"]).upper()] = c
        # 2. DB HISTORICA: TODOS los cargos, incluso DADOS DE BAJA (para que los recibos viejos sigan apareciendo)
        try:
            _db_all = db.execute("SELECT rowid, nombre, monto FROM cargos ORDER BY rowid").fetchall()
            for _r in _db_all:
                _cc = {"id": _r[0], "nombre": _r[1], "monto": _r[2]}
                CARGOS_MAP[_r[0]] = _cc
                CARGOS_MAP[str(_r[0])] = _cc
                CARGOS_MAP[str(_r[1]).upper()] = _cc
        except Exception as _e:
            print("Error cargos historicos:", _e)
        # 3. DB vigente (pisa si tiene monto > 0)
        for c in get_cargos_pago():
            if float(c.get("monto", 0) or 0) > 0:
                CARGOS_MAP[c["id"]] = c
                CARGOS_MAP[str(c["id"])] = c
                CARGOS_MAP[str(c["nombre"]).upper()] = c
            else:
                # Si DB tiene monto 0, no pisar el fijo
                if c["id"] not in CARGOS_MAP:
                    CARGOS_MAP[c["id"]] = c
                    CARGOS_MAP[str(c["id"])] = c
    except Exception as e:
        print("Error cargos admin_recibos:", e)

    # Usuarios: SIN columna nombre, porque init_db no la crea
    try:
        usuarios_map = {r[0]: r for r in db.execute("SELECT email, dni_jugador FROM usuarios").fetchall()}
    except Exception as e:
        print("Error usuarios:", e)
        usuarios_map = {}

    try:
        pagos_rows = db.execute("SELECT email, cargo_id FROM pagos ORDER BY email").fetchall()
    except Exception as e:
        return ESTILO + f"<div class='card'><h2>Recibos</h2><p>Error pagos: {e}</p><a href='/admin/panel'>Volver</a></div>"

    filas = []
    for pr in pagos_rows:
        email = pr[0]
        cargo_id = pr[1]
        cargo = CARGOS_MAP.get(cargo_id) or CARGOS_MAP.get(str(cargo_id)) or CARGOS_MAP.get(str(cargo_id).upper())
        # FIX: si no encuentra el cargo, NO saltear el recibo. Mostrarlo igual con el ID como detalle
        if not cargo:
            # Intentamos buscarlo en la lista real de cargos por nombre
            _todos = get_cargos_pago()
            _encontrado = None
            for _cc in _todos:
                if str(_cc.get("id")) == str(cargo_id) or str(_cc.get("nombre")) == str(cargo_id):
                    _encontrado = _cc
                    break
            if _encontrado:
                cargo = _encontrado
            else:
                cargo = {"id": cargo_id, "nombre": f"Cargo {cargo_id} (sin definir)", "monto": 0}
        u = usuarios_map.get(email)
        dni = str(u[1] or "") if u else ""
        jug = JUGADORES.get(dni, {}) if 'JUGADORES' in globals() and dni else {}
        jugador = jug.get("nombre") or email
        club = jug.get("club", "") or ""
        filas.append((f"{len(filas)+1:06d}", "29/11/2026", jugador, dni, club, cargo["nombre"], cargo.get("monto", 0), "PAGADO", email))

    if q:
        filas = [r for r in filas if q in str(r[0]).lower() or q in str(r[2]).lower() or q in str(r[3]).lower() or q in str(r[4]).lower()]

    total = sum(float(r[6] or 0) for r in filas)
    html = ESTILO + "<div class='card' style='max-width:1100px'><h2>🧾 Recibos emitidos</h2>"
    html += f"<p>Total recibos: <b>{len(filas)}</b> | Total recaudado: <b>${total:,.0f}</b></p>"
    html += "<form method='get' style='display:flex;gap:8px;margin:12px 0'><input name='q' value='"+q+"' placeholder='Buscar por N° recibo, jugador, DNI o club...' style='flex:1;padding:10px;border:1px solid #ddd;border-radius:8px'><button style='width:auto;padding:10px 18px'>BUSCAR</button></form>"
    html += "<p><a href='/admin/panel'>Volver a Admin</a></p><div style='overflow-x:auto'>"
    html += "<table style='width:100%;border-collapse:collapse;font-size:14px'><tr style='background:#0a4a2b;color:white'><th style='padding:10px;text-align:left'>N°</th><th style='padding:10px;text-align:left'>Fecha</th><th style='padding:10px;text-align:left'>Jugador</th><th style='padding:10px;text-align:left'>DNI</th><th style='padding:10px;text-align:left'>Club</th><th style='padding:10px;text-align:left'>Detalle</th><th style='padding:10px'>Total</th><th style='padding:10px'>Estado</th></tr>"
    for r in filas:
        numero, fecha, jugador, dni, club, detalle, monto, estado, email = r
        html += f"<tr style='border-bottom:1px solid #eee'><td style='padding:10px'><b>{numero}</b></td><td style='padding:10px'>{fecha}</td><td style='padding:10px'>{jugador}</td><td style='padding:10px'>{dni}</td><td style='padding:10px'>{club}</td><td style='padding:10px;font-size:12px'>{detalle}</td><td style='padding:10px;text-align:right'><b>${float(monto or 0):,.0f}</b></td><td style='padding:10px'>{estado}</td></tr>"
    if not filas:
        html += "<tr><td colspan='8' style='padding:20px;text-align:center'>Sin recibos.</td></tr>"
    html += "</table></div></div>"
    return html

@app.route("/admin/usuarios")
def admin_usuarios():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    rows = db.execute("SELECT email, dni_jugador, password FROM usuarios ORDER BY email").fetchall()
    html = ESTILO + "<div class=\"card\" style=\"max-width:1050px\"><h2>ABM Usuarios - Papas</h2><p>Total: <b>" + str(len(rows)) + "</b> usuarios</p><input id=\"buscador\" onkeyup=\"filtrar()\" placeholder=\"Buscar por email, DNI o jugador...\" style=\"width:100%;padding:10px;border:1px solid #ddd;border-radius:8px;margin-bottom:12px;font-size:15px\"><p><a href='/admin'>Volver a Admin</a></p><div style=\"overflow-x:auto\">"
    html += "<table id=\"tabla\" style=\"width:100%;border-collapse:collapse;font-size:14px\"><tr style=\"background:#0a4a2b;color:white\"><th style=\"padding:10px;text-align:left\">Email</th><th style=\"padding:10px;text-align:left\">DNI Jugador</th><th style=\"padding:10px;text-align:left\">Jugador</th><th style=\"padding:10px;text-align:left\">Club</th><th style=\"padding:10px\">Pagos</th><th style=\"padding:10px;text-align:left\">Acciones</th></tr>"
    for r in rows:
        em, dni_j, pw = r[0], r[1], r[2]
        jug = JUGADORES.get(dni_j, {})
        nombre = jug.get("nombre","- SIN JUGADOR -")
        club = jug.get("club","-")
        n_pagos = db.execute("SELECT COUNT(*) FROM pagos WHERE email=?", (em,)).fetchone()[0]
        html += f"<tr><td>{em}</td><td>{dni_j}</td><td>{nombre}</td><td>{club}</td><td>{n_pagos}</td>"
        html += f"<td><a href='/admin/usuarios/cambiar/{em}'><button style='background:#2196f3;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>Cambiar Jugador</button></a> "
        html += f"<a href='/admin/usuarios/reset/{em}'><button style='background:#ff9800;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>Cambiar clave</button></a> "
        html += f"<a href='/admin/usuarios/borrar/{em}' onclick=\"return confirm('Dar de Baja {em}? Se borra usuario y sus pagos. Podra registrarse de nuevo.')\"><button style='background:#dc3545;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>DAR DE BAJA</button></a></div></td></tr>"
    html += "</table></div><p style=\"font-size:13px;color:#666;margin-top:12px\">Cambiar clave: te pide la clave nueva y la cambia<br>Dar de Baja: borra usuario + pagos, se puede registrar de nuevo.</p></div><script>function filtrar(){var q=document.getElementById('buscador').value.toLowerCase();var filas=document.querySelectorAll('#tabla tr');for(var i=1;i<filas.length;i++){filas[i].style.display=filas[i].innerText.toLowerCase().includes(q)?'':'none';}}</script>"
    return html

@app.route("/admin/usuarios/borrar/<em>")
def borrar_usuario(em):
    if not session.get("email"): return redirect("/login")
    db = get_db()
    db.execute("DELETE FROM pagos WHERE email=?", (em,))
    db.execute("DELETE FROM usuarios WHERE email=?", (em,))
    db.commit()
    return redirect("/admin/usuarios")

@app.route("/admin/usuarios/reset/<em>")
def reset_usuario(em):
    if not session.get("email"): return redirect("/login")
    db = get_db()
    db.execute("UPDATE usuarios SET password='1234' WHERE email=?", (em,))
    db.commit()
    return redirect("/admin/usuarios")

@app.route("/admin/usuarios/cambiar/<em>", methods=["GET","POST"])
def cambiar_jugador(em):
    if not session.get("email"): return redirect("/login")
    db = get_db()
    if request.method == "POST":
        nuevo_dni = request.form.get("dni_jugador")
        # CONTROL DNI UNICO en Cambiar Jugador
        otro = db.execute("SELECT email FROM usuarios WHERE dni_jugador=? AND email!=?", (nuevo_dni, em)).fetchone()
        if otro:
            return ESTILO + f"<div class='card'><h2>⚠️ DNI ya ocupado</h2><p>El DNI <b>{nuevo_dni}</b> ya está asociado a <b>{otro[0]}</b>.<br>Elegí otro jugador o liberá primero ese usuario.</p><p><a href='/admin/recibos'>Ver recibos emitidos</a> | <a href='/admin/usuarios'>← Volver</a></p></div>"
        db.execute("UPDATE usuarios SET dni_jugador=? WHERE email=?", (nuevo_dni, em))
        db.execute("DELETE FROM pagos WHERE email=?", (em,))
        db.commit()
        return redirect("/admin/usuarios")
    opts = ""
    for dni_j, j in JUGADORES.items():
        opts += f"<option value='{dni_j}'>{j['nombre']} - DNI {dni_j} - {j['club']}</option>"
    return f"<h1>Cambiar Jugador de {em}</h1><p>Ojo: al cambiar de jugador se borran sus pagos, porque son de otro chico.</p><form method='POST'><select name='dni_jugador'>{opts}</select><br><br><button>Guardar</button></form><br><a href='/admin/usuarios'>Volver</a>"

@app.route("/olvidado", methods=["GET","POST"])
def olvidado():
    if request.method == "POST":
        em = request.form.get("email","").strip().lower()
        db = get_db()
        row = db.execute("SELECT dni_jugador FROM usuarios WHERE email=?", (em,)).fetchone()
        if not row:
            return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">📧</div><h2>Ese email no esta registrado</h2>
    <p class="small">Revisa que lo escribiste bien o registrate con ese email.</p>
    <p><a href='/olvidado'><button>Volver a intentar</button></a></p>
    <p><a href='/'>Volver al inicio</a></p>
    </div>""")
        db.execute("UPDATE usuarios SET password='1234' WHERE email=?", (em,))
        db.commit()
        jug = JUGADORES.get(row[0], {})
        enviar_email(em, "Recuperaste tu clave LiMen", "Hola!\n\nRecuperaste tu acceso a LiMen - Liga Mendocina de Futbol.\n\nPodes ingresar en: https://liga-mendocina-demo.onrender.com/login\n\nTu usuario es tu email: " + em + "\nTu clave nueva es: 1234\nDNI asociado: " + str(row[0]) + "\nJugador: " + jug.get('nombre','-') + "\n\nTe recomendamos cambiar tu clave cuando ingreses.\n\nSi no pediste este cambio, avisa a Tesoreria.\n\nGracias!\nTesoreria LiMen - Liga Mendocina")
        return ESTILO + f"<div class=\"card\"><h2>✅ Recuperado!</h2><p>Email: {em}<br>DNI asociado: <b>{row[0]}</b><br>Jugador: <b>{jug.get('nombre','-')}</b><br>Tu clave nueva es: <b>1234</b></p><p>Te enviamos el detalle a tu correo.</p><p><a href='/login'>← Ir a Login</a></p></div>"
    msg = ""
    if request.method == "POST":
        email = request.form.get("email","").strip().lower()
        conn = sqlite3.connect(DB)
        cur = conn.cursor()
        cur.execute("SELECT dni_jugador, nombre FROM usuarios WHERE email=?", (email,))
        r = cur.fetchone()
        conn.close()
        if r:
            msg = f"Tu DNI es: <b>{r[0]}</b> - Jugador: {r[1]}. Pedile al admin que te resetee la clave."
        else:
            msg = "No encontramos ese email. Verificá que sea el mismo con el que te registraste."
    return f"""{ESTILO}
    <div class="card">
    <h2>🔑 Olvidé mi DNI / Clave</h2>
    <p style="color:#666;font-size:14px">Ingresá el email con el que te registraste y te mostramos tu DNI.</p>
    <form method="post">
    <label>Email:</label><br>
    <input name="email" type="email" required placeholder="ejemplo@gmail.com"><br><br>
    <button class="btn" type="submit">Recuperar</button>
    </form>
    <div style="margin-top:14px">{msg}</div>
    <p style="margin-top:16px"><a href="/login">← Volver a Login</a></p>
    </div>
    """

@app.route("/admin", methods=["GET","POST"])
def admin_login():
    if request.method == "POST":
        if request.form["email"] == ADMIN_USER and request.form["password"] == ADMIN_PASS:
            session["admin"] = True
            session["admin_email"] = ADMIN_USER
            session["admin_rol"] = "SUPER ADMIN"
            return redirect("/admin/panel")
        # Personal de la Liga - tabla admins
        try:
            import sqlite3 as _sq
            _con = _sq.connect(DB)
            _con.row_factory = _sq.Row
            _row = _con.execute("SELECT * FROM admins WHERE lower(email)=lower(?)", (request.form["email"],)).fetchone()
            _con.close()
            if _row and int(_row["activo"] or 0) == 1 and str(_row["password"]) == request.form["password"]:
                session["admin"] = True
                session["admin_email"] = _row["email"]
                session["admin_rol"] = _row["rol"]
                return redirect("/admin/panel")
        except Exception as e:
            print("LOGIN PERSONAL ERROR:", e)
        return render_template_string(ESTILO + "<div class='card center'><h2>Datos incorrectos</h2><a href='/admin'><button class='btn-sec'>Reintentar</button></a></div>")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini"><h2 class="center">Panel LiMen - Admin</h2>
    <form method="post"><label>Usuario Admin</label><input name="email" required placeholder="admin@liga.com">
    <label>Clave</label><input name="password" type="password" required><button class="btn-admin">ENTRAR AL PANEL</button></form>
</p><a href="/">Volver</a></div>
    """)

@app.route("/admin/jugadores/exportar")
def exportar_jugadores():
    if not session.get("admin"): return redirect("/admin")
    output = io.StringIO()
    w = csv.writer(output)
    w.writerow(["DNI", "NOMBRE", "CLUB", "CATEGORIA", "TORNEO", "ESTADO_PAGO", "PENDIENTE", "TOTAL_PAGADO"])
    q2 = request.args.get("q", "").strip().upper()
    filtro2 = request.args.get("filtro", "todos")
    _hm = _map_dni_a_habilitado()
    for dni, j in JUGADORES.items():
        if q2 and not (q2 in str(dni) or q2 in j["nombre"].upper() or q2 in j["club"].upper()):
            continue
        _h, _pe, _pa = _hm.get(str(dni),(False,0,0))
        if filtro2 == "habilitados" and not _h: continue
        if filtro2 == "pendientes" and _h: continue
        w.writerow([dni, j["nombre"], j["club"], j["categoria"], j["torneo"], "HABILITADO" if _h else "PENDIENTE", _pe, _pa])
    return Response(output.getvalue(), mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=jugadores_liga.csv"})

@app.route("/admin/panel")
def admin_panel():
    if not session.get("admin"): return redirect("/admin")
    USUARIOS = todos_usuarios()
    total_recaudado = 0
    cant_pagados = 0
    cant_pendientes = 0
    filas = ""
    # --- DASHBOARD ---
    CARGOS_LIST = get_cargos_pago()
    total_por_jugador = sum(cc["monto"] for cc in CARGOS_LIST)
    total_posible = total_por_jugador * len(USUARIOS)
    # por cargo: {id: [cobrado, cantidad]}
    por_cargo_stats = {cc["id"]: {"nombre": cc["nombre"], "monto": cc["monto"], "cobrado": 0, "cant": 0} for cc in CARGOS_LIST}
    for email, u in USUARIOS.items():
        jug = JUGADORES.get(u["dni_jugador"], {"nombre":"?","club":"?","categoria":"?"})
        pagado = sum(c["monto"] for c in get_cargos_pago() if c["id"] in u["pagos"])
        for cc in CARGOS_LIST:
            if cc["id"] in u["pagos"]:
                por_cargo_stats[cc["id"]]["cobrado"] += cc["monto"]
                por_cargo_stats[cc["id"]]["cant"] += 1
        total_recaudado += pagado
        _oblig2 = [c for c in CARGOS_LIST if c.get("tipo","OBLIGATORIO")=="OBLIGATORIO" and "PASE" not in str(c.get("nombre","")).upper()]
        habilitado = all(c["id"] in u["pagos"] for c in _oblig2)
        if habilitado: cant_pagados += 1
        else: cant_pendientes += 1
        if habilitado:
            badge = '<span class="badge habilitado">HABILITADO</span>'
        elif pagado and pagado > 0:
            badge = '<span class="badge" style="background:#f59e0b;color:white">PARCIAL $' + str(int(pagado)) + '</span>'
        else:
            badge = '<span class="badge pendiente-bg">PENDIENTE</span>'
        filas += "<tr><td><b>" + str(jug["nombre"] or "") + "</b><br><span class='small'>" + str(email or "") + "</span></td><td>" + str(jug["club"] or "") + "<br>" + str(jug["categoria"] or "") + "</td><td>$" + str(pagado or 0) + "</td><td>" + str(badge or "") + "</td></tr>"
    html = "<div class='card' style='max-width:900px'><div class='center'><img src='/logo.png' class='logo-mini'></div>"
    html += "<div class='topbar'><h2>Panel LiMen</h2><a href='/admin/salir'>Salir</a></div>"
    total_pendiente = total_posible - total_recaudado
    pct = round(total_recaudado * 100 / total_posible) if total_posible > 0 else 0
    html += "<div class='kpi'><div><span>RECAUDADO</span><b>$" + str(total_recaudado) + "</b></div><div><span>TOTAL PENDIENTE</span><b style='color:#c0392b'>$" + str(total_pendiente) + "</b></div><div><span>HABILITADOS</span><b>" + str(cant_pagados) + "</b></div><div><span>PENDIENTES</span><b>" + str(cant_pendientes) + "</b></div></div>"
    html += "<div style='background:#eee;border-radius:10px;height:22px;margin:10px 0;overflow:hidden'><div style='background:#2e7d32;height:22px;border-radius:8px;width:" + str(pct) + "%'></div></div><p class='center' style='margin:2px 0;font-weight:bold'>" + str(pct) + "% cobrado</p><p class='small center'>Total posible: $" + str(total_posible) + " | $" + str(total_por_jugador) + " por jugador x " + str(len(USUARIOS)) + " usuarios</p>"
    # Tabla por cargo
    filas_cargo = ""
    for cid, d in por_cargo_stats.items():
        pendiente_cargo = d["monto"] * len(USUARIOS) - d["cobrado"]
        filas_cargo += "<tr><td>" + s(d["nombre"]) + "</td><td>$" + str(d["monto"] or 0) + "</td><td style='color:green'><b>$" + str(d["cobrado"] or 0) + "</b></td><td style='color:#c0392b'><b>$" + str(pendiente_cargo or 0) + "</b></td><td>" + str(d["cant"] or 0) + " / " + str(len(USUARIOS)) + "</td></tr>"
    # --- GRAFICO TORTA ---
    colores = ["#2e7d32", "#ff7f00", "#007bff", "#6a1b9a", "#e91e63", "#00bcd4"]
    total_para_torta = total_recaudado if total_recaudado > 0 else total_pendiente
    titulo_torta = "Recaudado por Cargo" if total_recaudado > 0 else "Pendiente por Cargo (todavia no hay cobros)"
    # Construir conic-gradient
    grad_parts = []
    leyenda = ""
    acumulado = 0
    idx_color = 0
    for cid, d in por_cargo_stats.items():
        valor = d["cobrado"] if total_recaudado > 0 else (d["monto"] * len(USUARIOS) - d["cobrado"])
        if total_para_torta == 0:
            pct_cargo = 0
        else:
            pct_cargo = round(valor * 100 / total_para_torta)
        color = colores[idx_color % len(colores)]
        idx_color += 1
        inicio = acumulado
        acumulado += pct_cargo
        # Evitar que el ultimo no cierre a 100 por redondeo
        if list(por_cargo_stats.keys())[-1] == cid:
            acumulado = 100
        grad_parts.append(f"{color} {inicio}% {acumulado}%")
        leyenda += f"<div style='display:flex;align-items:center;gap:8px;margin:4px 0'><span style='width:14px;height:14px;background:{color};border-radius:3px;display:inline-block'></span><b>{d['nombre']}</b>: ${valor} ({pct_cargo}%)</div>"
    grad_str = ", ".join(grad_parts) if grad_parts else "#eee 0% 100%"
    html += f"<h3 style='margin-top:20px'>🍩 {titulo_torta}</h3><div style='display:flex;gap:20px;align-items:center;flex-wrap:wrap;justify-content:center;background:#fafafa;border-radius:12px;padding:15px'><div style='position:relative;width:170px;height:170px;flex-shrink:0'><div style='width:170px;height:170px;border-radius:50%;background:conic-gradient({grad_str});box-shadow:0 2px 10px rgba(0,0,0,0.15)'></div><div style='position:absolute;top:50%;left:50%;transform:translate(-50%,-50%);width:95px;height:95px;background:white;border-radius:50%;display:flex;flex-direction:column;align-items:center;justify-content:center;box-shadow:inset 0 0 8px rgba(0,0,0,0.08)'><span style='font-size:11px;color:#888'>TOTAL</span><b style='font-size:17px'>${total_para_torta}</b><span style='font-size:10px;color:#888'>{len(USUARIOS)} jugador(s)</span></div></div><div>{leyenda}</div></div>"
    html += "<h3 style='margin-top:15px'>Por Cargo</h3><table><tr><th>Cargo</th><th>Monto</th><th>Cobrado</th><th>Pendiente</th><th>Pagaron</th></tr>" + filas_cargo + "</table><br>" 
    html += "<div style='display:flex;gap:8px;flex-wrap:wrap;justify-content:center;align-items:center;width:100%'><a href='/admin/exportar?filtro=todos'><button class='btn-excel'>EXPORTAR TODOS A EXCEL</button></a><a href='/admin/exportar?filtro=habilitados'><button style='background:#16a34a'>EXPORTAR SOLO HABILITADOS</button></a><a href='/admin/exportar?filtro=pendientes'><button style='background:#dc2626'>EXPORTAR SOLO CON DEUDA</button></a></div>"
    html += "<a href='/admin/personal'><button style='background:#7c3aed;color:white;border:none;padding:10px 16px;border-radius:8px;cursor:pointer;font-weight:700'>👥 Personal</button></a> <a href='/admin/jugadores'><button style='background:#0a4a2b'>+ CARGAR NUEVO JUGADOR</button></a> <a href='/admin/jugadores_pendientes'><button style='background:#f59e0b'>⏳ JUGADORES PENDIENTES DE VERIFICACION</button></a>"
    html += "<a href='/admin/clubes'><button style='background:#6a1b9a'>CLUBES - ALTA / BAJA / MODIFICAR</button></a>"
    html += "<a href='/admin/categorias'><button style='background:#007bff'>CATEGORIAS - ALTA / BAJA / MODIFICAR</button></a>"
    html += "<a href='/admin/cargos'><button style='background:#ff7f00'>CARGOS - INSCRIPCION / SEGURO / CARNET</button></a>"
    html += "<a href='/admin/torneos'><button style='background:#0a2452'>TORNEOS</button></a>"
    html += "<a href='/admin/temporadas'><button style='background:#009688'>TEMPORADAS</button></a>"
    html += "<a href='/admin/tipos'><button style='background:#795548'>TIPO COMPETICION</button></a>"
    html += "<a href='/admin/niveles'><button style='background:#607d8b'>NIVEL</button></a>"
    html += "<a href='/admin/importar'><button style='background:#ff5722'>IMPORTAR EXCEL 9000</button></a>"
    html += "<a href='/admin/tutores'><button style='background:#e91e63'>TUTORES - PAPAS / VER JUGADORES</button></a>"
    html += "<div style='display:flex;gap:8px;justify-content:center;flex-wrap:wrap;margin:10px 0'>"
    html += "<a href='/admin/backup' style='background:#1976d2;color:white;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold'>⬇️ DESCARGAR BACKUP</a>"
    html += "<a href='/admin/restore' style='background:#d32f2f;color:white;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold'>📤 SUBIR BACKUP</a>"
    html += "</div>"
    html += "<a href='/admin/recibos'><button style='background:#0a4a2b'>🧾 VER RECIBOS EMITIDOS</button></a>"
    html += "<a href='/admin/limpiar'><button class='btn-danger'>LIMPIAR DATOS DE PRUEBA</button></a>"
    html += "<p class='small center'></p>"
    html += "<table><tr><th>Jugador / Padre</th><th>Club</th><th>Pagado</th><th>Estado</th></tr>" + filas + "</table></div>"

    # --- PERMISOS FINO: badge + ocultar solo los botones, sin borrar el panel ---
    try:
        import re as _re2
        _email_log = session.get("admin_email", "admin@liga.com")
        _rol_log = session.get("admin_rol", "SUPER ADMIN")
        _badge = f"<div style='background:#eef2ff;border:1px solid #c7d2fe;padding:8px 12px;border-radius:8px;font-size:13px;margin:10px 0;text-align:center'>👤 Logueado como: <b>{_email_log}</b> | Rol: <b>{_rol_log}</b></div>"
        if "<div class='topbar'>" in html:
            html = html.replace("<div class='topbar'>", _badge + "<div class='topbar'>", 1)
        else:
            html = _badge + html
        if _rol_log != "SUPER ADMIN":
            # Sacamos SOLO el link <a ...>...</a> que contenga esas palabras, no la linea entera
            for _pal in ["Personal", "DESCARGAR BACKUP", "SUBIR BACKUP", "LIMPIAR DATOS", "Limpiar borra", "IMPORTAR EXCEL", "EXCEL 9000", "Importar Excel"]:
                html = _re2.sub(r'<a[^>]*>[^<]*' + _pal + r'[^<]*</a>', '', html)
                html = _re2.sub(r'<button[^>]*>[^<]*' + _pal + r'[^<]*</button>', '', html)
            # Por si quedaron links sueltos a esas rutas, los anulamos
            html = html.replace("/admin/personal", "#sin-permiso")
            html = html.replace("/admin/backup", "#sin-permiso")
            html = html.replace("/admin/restore", "#sin-permiso")
            html = html.replace("/admin/limpiar", "#sin-permiso")
            html = html.replace("/admin/importar", "#sin-permiso")
            html = html.replace("/admin/excel", "#sin-permiso")
            html = html.replace("/admin/import", "#sin-permiso")
    except Exception as e:
        print("FILTRO FINO ERROR:", e)

    return render_template_string(ESTILO + html)

@app.route("/admin/limpiar", methods=["GET","POST"])
def admin_limpiar():
    if not session.get("admin"): return redirect("/admin")
    if session.get("admin_rol") != "SUPER ADMIN": return redirect("/admin/panel")
    if request.method == "POST":
        limpiar_datos_prueba()
        return redirect("/admin/panel")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">ADVERTENCIA</div>
    <h2>Limpiar datos de prueba?</h2>
    <p>Se van a borrar <b>TODAS</b> las cuentas creadas y todos los pagos.<br>El panel queda totalmente vacio, en cero.</p>
    <form method="post"><button class="btn-danger">SI, LIMPIAR TODO</button></form>
    <a href="/admin/panel"><button class="btn-sec">Cancelar - Volver al panel</button></a></div>
    """)

@app.route("/admin/exportar")
def admin_exportar():
    import csv, io
    from flask import Response
    filtro2 = request.args.get("filtro", "todos")
    q2 = request.args.get("q", "").strip().upper()
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Jugador","DNI","Club","Categoria","Email Padre","Monto Pagado","Estado"])
    hab_map = _map_dni_a_habilitado()
    # email por dni_jugador
    email_por_dni = {}
    try:
        for email, u in todos_usuarios().items():
            email_por_dni[str(u.get("dni_jugador",""))] = email
    except: pass
    for dni, jug in JUGADORES.items():
        hab, pagado, total = hab_map.get(str(dni), (False, 0, 0))
        estado = "HABILITADO" if hab else "PENDIENTE"
        if filtro2 == "habilitados" and estado != "HABILITADO": continue
        if filtro2 == "pendientes" and estado != "PENDIENTE": continue
        if q2 and not (q2 in str(dni) or q2 in str(jug.get("nombre","")).upper() or q2 in str(jug.get("club","")).upper()): continue
        writer.writerow([jug.get("nombre",""), dni, jug.get("club",""), jug.get("categoria",""), email_por_dni.get(str(dni),""), pagado, estado])
    return Response(output.getvalue(), mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=pagos.csv"})

def _map_dni_a_habilitado():
    try:
        cargos = get_cargos_pago()
    except:
        cargos = []
    total = sum(c["monto"] for c in cargos)
    # REGLA NUEVA: Solo INSCRIPCION (OBLIGATORIO) habilita. PASE es OPCIONAL, no bloquea.
    oblig = [cc for cc in cargos if cc.get("tipo","OBLIGATORIO")=="OBLIGATORIO" and "PASE" not in str(cc.get("nombre","")).upper()]
    total_oblig = sum(cc["monto"] for cc in oblig)
    mapa = {}
    # primero todos los JUGADORES en 0
    for dni in JUGADORES.keys():
        mapa[str(dni)] = (False, 0, total)
    # despues pisar con lo que realmente pago cada USUARIO
    try:
        for u in todos_usuarios().values():
            dni_j = str(u.get("dni_jugador",""))
            if not dni_j: continue
            ids_pagos = u.get("pagos", []) or []
            pagado = sum(c["monto"] for c in cargos if c["id"] in ids_pagos)
            pagado_oblig = sum(cc["monto"] for cc in oblig if cc["id"] in ids_pagos)
            # HABILITADO si pago TODA la INSCRIPCION, aunque deba el PASE
            hab = (pagado_oblig >= total_oblig and total_oblig > 0) if oblig else (pagado >= total and total > 0)
            mapa[dni_j] = (hab, pagado, total)
    except Exception as e:
        print("map habilitado error", e)
    return mapa

@app.route("/admin/jugadores", methods=["GET","POST"])
def admin_jugadores():

    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        dni = request.form["dni"].strip()
        nombre = request.form["nombre"].strip().upper()
        club = request.form["club"].strip().upper()
        categoria = request.form["categoria"].strip().upper()
        torneo = request.form["torneo"].strip().upper()
        if dni and nombre:
            agregar_jugador_db(dni, nombre, club, categoria, torneo)
            return redirect("/admin/jugadores")

    # --- BUSCADOR + PAGINADOR ---
    q = request.args.get("q", "").strip().upper()
    filtro = request.args.get("filtro", "todos")
    page = request.args.get("page", 1, type=int)
    per_page = 10

    # Filtrar por DNI, Nombre o Club
    todos = list(JUGADORES.items())
    # ORDEN BAJA: ACTIVOS primero por nombre, DE BAJA al final
    todos.sort(key=lambda x: (1 if x[1].get("estado") == "BAJA" else 0, x[1].get("nombre", "")))
    if q:
        todos = [(dni, j) for dni, j in todos if q in dni or q in j["nombre"].upper() or q in j["club"].upper()]
    _hab_map = _map_dni_a_habilitado()
    if filtro == "habilitados":
        todos = [(dni, j) for dni, j in todos if _hab_map.get(str(dni),(False,0,0))[0]]
    elif filtro == "pendientes":
        todos = [(dni, j) for dni, j in todos if not _hab_map.get(str(dni),(False,0,0))[0]]

    total = len(todos)
    total_pages = (total + per_page - 1) // per_page
    if page < 1: page = 1
    if page > total_pages and total_pages > 0: page = total_pages
    inicio = (page - 1) * per_page
    pagina_actual = todos[inicio:inicio + per_page]

    clubes = get_clubes()
    cats_list = get_categorias()
    opciones_categorias = ""
    for cc in cats_list:
        opciones_categorias += "<option value=\"" + cc + "\">" + cc + "</option>"

    opciones_clubes = ""
    for c in clubes:
        opciones_clubes += "<option value=\"" + c + "\">" + c + "</option>"

    # Torneos para desplegable
    try:
        _db = sqlite3.connect(DB)
        _lista = [r[0] for r in _db.execute("SELECT nombre FROM torneos ORDER BY nombre")]
        _db.close()
    except Exception:
        _lista = []
    for _tt in sorted(set([j.get("torneo","") for j in JUGADORES.values() if j.get("torneo")])):
        _lista.append(_tt) if _tt not in _lista else None
    opciones_torneos = ""
    for _tt in _lista:
        opciones_torneos += "<option value=\"" + _tt + "\">" + _tt + "</option>"
    filas_j = ""
    for dni, j in pagina_actual:
        _es_baja = (j.get("estado") == "BAJA")
        _badge = " <span style='background:#dc3545;color:white;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:900;white-space:nowrap;display:inline-block'>DE BAJA</span>" if _es_baja else " <span style='background:#28a745;color:white;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:900;white-space:nowrap;display:inline-block'>ACTIVO</span>"
        _estilo = " style='background:#ffe0e0'" if _es_baja else ""
        _boton_estado = "<a href='/admin/jugadores/reactivar/" + dni + "'><button style='width:auto;padding:7px 12px;background:#28a745'>✅ REACTIVAR</button></a>" if _es_baja else "<a href='/admin/jugadores/borrar/" + dni + "'><button style='width:auto;padding:7px 12px;background:#dc3545'>DAR DE BAJA</button></a>"
        _hab, _pen, _pag = _hab_map.get(str(dni),(False,0,0))
        _badge_pago = "✅ HABILITADO" if _hab else "❌ PENDIENTE $" + str(_pen)
        filas_j += "<tr" + _estilo + "><td><b>" + j["nombre"] + "</b>" + _badge + "<br><span class='small'>DNI: " + dni + "</span></td><td>" + j["club"] + "</td><td>" + j["categoria"] + "</td><td>" + j["torneo"] + "</td><td>" + _badge_pago + "</td><td><a href='/admin/jugadores/editar/" + dni + "'><button style='width:auto;padding:7px 12px;background:#f0ad4e'>EDITAR</button></a> " + _boton_estado + "</td></tr>"

    # Links paginador
    paginador = ""
    if total_pages > 1:
        paginador += "<div style='display:flex;gap:8px;justify-content:center;margin:20px 0;align-items:center;flex-wrap:wrap;'>"
        if page > 1:
            paginador += "<a href='/admin/jugadores?q=" + q + "&filtro=" + filtro + "&page=" + str(page-1) + "'><button style='width:auto;padding:8px 14px;background:#eee;color:#333'>⬅ Anterior</button></a>"
        paginador += "<span><b>Página " + str(page) + " de " + str(total_pages) + "</b> - " + str(total) + " encontrados</span>"
        if page < total_pages:
            paginador += "<a href='/admin/jugadores?q=" + q + "&filtro=" + filtro + "&page=" + str(page+1) + "'><button style='width:auto;padding:8px 14px;background:#eee;color:#333'>Siguiente ➡</button></a>"
        paginador += "</div>"

    return render_template_string(ESTILO + """
    <div class="card" style="max-width:900px"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2><div style="display:flex;justify-content:space-between;align-items:center;">
  <h3 style="margin:0;">Cargar Nuevo Jugador</h3>
  <button type="button" id="btn_toggle_form" onclick="toggleForm()" style="background:#0f5132;color:white;border:none;padding:8px 14px;border-radius:8px;cursor:pointer;font-weight:bold;">+ Cargar Nuevo</button>
</div>
</h2><a href="/admin/panel">Volver al panel</a></div>
    <div id="form_carga" style="display:none;"><p class="small">El admin carga el jugador, despues el padre se registra con ese DNI.</p>
    <form method="post">
      <label>DNI del Jugador</label><input name="dni" required placeholder="Ej: 51234567" inputmode="numeric">
      <label>Nombre y Apellido</label><input name="nombre" required placeholder="Ej: JUAN PEREZ">
      <label>Club</label><select name="club" required style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px">""" + opciones_clubes + """</select><p class="small">Si el club no esta en la lista, cargalo primero en <a href="/admin/clubes"><b>CLUBES</b></a>.</p>
      <label>Categoria</label><select name="categoria" required style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px">""" + opciones_categorias + """</select>
      <label>Torneo</label><input list="lista_torneos" name="torneo" required placeholder="Escribi o elegi torneo..." value="COPA PLATA 8VA" style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px"><datalist id="lista_torneos">""" + opciones_torneos + """</datalist><p class="small">Si el torneo no esta, cargalo en <a href="/admin/torneos"><b>TORNEOS</b></a>.</p>
      <button>GUARDAR JUGADOR</button>
    </form>
    </div>
    <script>
    function toggleForm(){
      var f = document.getElementById("form_carga");
      var b = document.getElementById("btn_toggle_form");
      if(f.style.display === "none"){
        f.style.display = "block";
        b.textContent = "- Ocultar Formulario";
      } else {
        f.style.display = "none";
        b.textContent = "+ Cargar Nuevo";
      }
    }
    </script>
    <h3>Jugadores cargados (""" + str(total) + """)</h3>
    <div style="text-align:center; margin:15px 0;">
      <a href="/admin/jugadores/exportar?q=""" + q + """&filtro=""" + filtro + """" style="display:block; background:#28a745; color:white; padding:18px; border-radius:12px; font-weight:900; text-decoration:none; font-size:18px;">⬇ EXPORTAR A EXCEL - BAJAR JUGADORES FILTRADOS</a>
    </div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;margin:10px 0;"><a href="/admin/jugadores?filtro=todos"><button style="width:auto;padding:10px 14px;background:#0a4a2b">Todos</button></a><a href="/admin/jugadores?filtro=habilitados"><button style="width:auto;padding:10px 14px;background:#16a34a">✅ Solo Habilitados</button></a><a href="/admin/jugadores?filtro=pendientes"><button style="width:auto;padding:10px 14px;background:#dc2626">❌ Con Deuda</button></a></div><form method="get" style="display:flex;gap:10px;margin:15px 0;"><input type="hidden" name="filtro" value="" + filtro + "">
      <input name="q" value=\"""" + q + """\" placeholder="Buscar por DNI, Nombre o Club..." style="flex:1;">
      <button style="width:auto;padding:12px 20px;">🔍 BUSCAR</button>
    </form>
    """ + paginador + """
<script>
document.querySelectorAll("table tr").forEach(function(tr){
  if(tr.textContent.includes("DE BAJA")){
    tr.style.background = "#ffe0e0";
    tr.style.opacity = "0.85";
  }
});
</script>

    <table><tr><th>Jugador / DNI</th><th>Club</th><th>Categoria</th><th>Torneo</th><th>Estado Pago</th><th>Acciones</th></tr>""" + filas_j + """</table>
    """ + paginador + """
    </div>
    """)

@app.route("/admin/jugadores/editar/<dni>", methods=["GET","POST"])
def admin_editar_jugador(dni):
    if not session.get("admin"): return redirect("/admin")
    j = JUGADORES.get(dni)
    if not j: return redirect("/admin/jugadores")
    # leer fecha_nac directo de DB
    try:
        _dbfn = get_db()
        _rowfn = _dbfn.execute("SELECT fecha_nac FROM jugadores WHERE dni=?", (dni,)).fetchone()
        _fecha_nac_val = _rowfn[0] if _rowfn and _rowfn[0] else (j.get("fecha_nac") or "")
    except Exception:
        _fecha_nac_val = j.get("fecha_nac") or "" 
    clubes_e = get_clubes()
    cats_e = get_categorias()
    opciones_categorias = ""
    for cc in cats_e:
        selc = " selected" if cc == j["categoria"] else ""
        opciones_categorias += "<option value=\"" + cc + "\"" + selc + ">" + cc + "</option>"
    opciones_e = ""
    for c in clubes_e:
        sel = " selected" if c == j["club"] else ""
        opciones_e += "<option value=\"" + c + "\"" + sel + ">" + c + "</option>"
    # Torneos editar
    try:
        _db2 = sqlite3.connect(DB)
        _lista_e = [r[0] for r in _db2.execute("SELECT nombre FROM torneos ORDER BY nombre")]
        _db2.close()
    except Exception:
        _lista_e = []
    for _tt in sorted(set([jj.get("torneo","") for jj in JUGADORES.values() if jj.get("torneo")])):
        _lista_e.append(_tt) if _tt not in _lista_e else None
    if j.get("torneo") and j["torneo"] not in _lista_e:
        _lista_e.append(j["torneo"])
    opciones_torneos_e = ""
    for _tt in _lista_e:
        _selt = " selected" if _tt == j["torneo"] else ""
        opciones_torneos_e += "<option value=\"" + _tt + "\"" + _selt + ">" + _tt + "</option>"
    if request.method == "POST":
        nombre = request.form["nombre"].strip().upper()
        club = request.form["club"].strip().upper()
        categoria = request.form["categoria"].strip().upper()
        torneo = request.form["torneo"].strip().upper()
        agregar_jugador_db(dni, nombre, club, categoria, torneo)
        # --- guardar fecha_nac ---
        try:
            fnac = request.form.get("fecha_nac","").strip()
            if fnac:
                db2 = get_db()
                db2.execute("UPDATE jugadores SET fecha_nac=? WHERE dni=?", (fnac, dni))
                db2.commit()
                if dni in JUGADORES:
                    JUGADORES[dni]["fecha_nac"] = fnac
        except Exception as e:
            print("fecha_nac error:", e)
        return redirect("/admin/jugadores")
    # --- PAGOS DE ESTE JUGADOR (directo a DB) ---
    pagos_html = ""
    try:
        _dbp = sqlite3.connect(DB)
        _dbp.row_factory = sqlite3.Row
        # 1. Tutores de este DNI
        try:
            _tutores = [r["email"] for r in _dbp.execute("SELECT email FROM usuarios WHERE dni_jugador=?", (str(dni),)).fetchall()]
        except Exception:
            _tutores = [r[0] for r in _dbp.execute("SELECT email FROM usuarios WHERE dni_jugador=?", (str(dni),)).fetchall()]
        # 2. Cargos / conceptos de pago - MISMO que usa el panel del tutor
        # OJO: id = posicion+1, no existe en la tabla. Por eso hay que usar get_cargos_pago()
        _cargos = get_cargos_pago()
        if not _tutores:
            pagos_html = "<div style='background:#fff7ed;border:1px solid #fed7aa;border-radius:10px;padding:14px;margin-top:16px'><h3 style='margin:0 0 8px'>Pagos de este jugador</h3><p class='small' style='margin:0'>Este jugador todavia no tiene tutor asignado, por eso no hay pagos.</p></div>"
        else:
            for em_tutor in _tutores:
                _ids = set([r[0] for r in _dbp.execute("SELECT cargo_id FROM pagos WHERE email=?", (em_tutor,)).fetchall()])
                _filas = ""
                _tot_pag = 0
                _tot_pen = 0
                for c in _cargos:
                    _cid = c.get("id")
                    _monto = c.get("monto", 0) or 0
                    _nombre = c.get("nombre") or c.get("descripcion") or c.get("concepto") or f"Cargo {_cid}"
                    _pagado = _cid in _ids
                    if _pagado: _tot_pag += _monto
                    else: _tot_pen += _monto
                    _badge = "<span style='background:#dcfce7;color:#166534;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>PAGADO</span>" if _pagado else "<span style='background:#fee2e2;color:#991b1b;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>PENDIENTE</span>"
                    _filas += f"<tr><td style='padding:8px'>{_nombre}</td><td style='padding:8px'>${_monto}</td><td style='padding:8px'>{_badge}</td></tr>"
                if not _filas:
                    _filas = "<tr><td colspan='3' style='padding:8px'>No hay cargos definidos.</td></tr>"
                pagos_html += f"<div style='background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px;margin-top:16px'><h3 style='margin:0 0 8px'>Pagos de este jugador</h3><p class='small' style='margin:0 0 8px'>Tutor: <b>{em_tutor}</b><br>Total pagado: <b style='color:#16a34a'>${_tot_pag}</b> &nbsp;|&nbsp; Pendiente: <b style='color:#dc2626'>${_tot_pen}</b></p><table style='width:100%;border-collapse:collapse'><tr style='background:#eef2f7'><th style='text-align:left;padding:8px'>Concepto</th><th style='text-align:left;padding:8px'>Monto</th><th style='text-align:left;padding:8px'>Estado</th></tr>{_filas}</table></div>"
        _dbp.close()
    except Exception as e:
        pagos_html = f"<div style='background:#fef2f2;border:1px solid #fecaca;border-radius:10px;padding:12px;margin-top:16px'><p class='small'>No se pudieron cargar los pagos: {e}</p></div>"

    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>Editar Jugador</h2><a href="/admin/jugadores">Volver</a></div>
    <p>DNI: <b>""" + dni + """</b> (no se puede cambiar)</p>
    <form method="post">
      <label>Nombre y Apellido</label><input name="nombre" required value='""" + j["nombre"] + """'>
      <label>Club</label><select name="club" required style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px">""" + opciones_e + """</select>
      <label>Categoria</label><select name="categoria" required style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px">""" + opciones_categorias + """</select>
      <label>Torneo</label><input list="lista_torneos_e" name="torneo" required value='""" + j["torneo"] + """' style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px"><datalist id="lista_torneos_e">""" + opciones_torneos_e + """</datalist>
      <label>Fecha de Nacimiento</label><input type="date" name="fecha_nac" value='""" + _fecha_nac_val + """'>
      <button>GUARDAR CAMBIOS</button></form></div>
    </form>""" + pagos_html + """
    </div>
    """)

@app.route("/admin/jugadores/borrar/<dni>", methods=["GET","POST"])
def admin_borrar_jugador(dni):
    if not session.get("admin"): return redirect("/admin")
    j = JUGADORES.get(dni)
    if not j: return redirect("/admin/jugadores")
    if request.method == "POST":
        borrar_jugador_db(dni)
        return redirect("/admin/jugadores")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">ADVERTENCIA</div>
    <h2>Dar de Baja jugador?</h2>
    <p><b>""" + j["nombre"] + """</b><br>DNI: """ + dni + """<br>""" + j["club"] + """ - """ + j["categoria"] + """</p>
    <p class="small" style="color:#c00"><b>NO se borra nada.</b><br>El jugador pasa a estado DE BAJA, se va al final de la lista en rojo.<br>Sus pagos y su historial quedan guardados. Se puede reactivar cuando quieras.</p>
    <form method="post"><button class="btn-danger">SI, DAR DE BAJA</button></form>
    <a href="/admin/jugadores"><button class="btn-sec">Cancelar</button></a></div>
    """)

@app.route("/admin/jugadores/reactivar/<dni>", methods=["GET","POST"])
def admin_reactivar_jugador(dni):
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        reactivar_jugador_db(dni)
        return redirect("/admin/jugadores")
    j = JUGADORES.get(dni)
    if not j: return redirect("/admin/jugadores")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">✅</div>
    <h2>¿Reactivar jugador?</h2>
    <p><b>""" + j["nombre"] + """</b><br>DNI: """ + dni + """<br>""" + j["club"] + """ - """ + j["categoria"] + """</p>
    <p class="small">Vuelve a aparecer como ACTIVO en la lista. Su historial y pagos NO se tocan.</p>
    <form method="post"><button style="background:#28a745;color:white;border:none;padding:12px 22px;border-radius:8px;cursor:pointer;font-weight:900">SI, REACTIVAR</button></form>
    <a href="/admin/jugadores"><button class="btn-sec">Cancelar</button></a></div>
    """)

@app.route("/admin/clubes", methods=["GET","POST"])
def admin_clubes():
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        nombre = request.form["nombre"].strip().upper()
        email_club = request.form.get("email","").strip().lower()
        if nombre:
            agregar_club_db(nombre, email_club)
            return redirect("/admin/clubes")
    clubes = get_clubes()
    cats_list = get_categorias()
    opciones_categorias = ""
    for cc in cats_list:
        opciones_categorias += "<option value=\"" + cc + "\">" + cc + "</option>"
    # alias para editar, mismo nombre

    filas_c = ""
    for c in clubes:
        cant = len([j for j in JUGADORES.values() if j["club"] == c])
        uc = get_usuario_club(c)
        if uc:
            btn_club = "<a href='/admin/clubes/usuario/" + c + "'><button style='width:auto;padding:7px 12px;background:#6a1b9a'>USUARIO: " + uc["usuario"] + "</button></a>"
        else:
            btn_club = "<a href='/admin/clubes/usuario/" + c + "'><button style='width:auto;padding:7px 12px;background:#6a1b9a'>GENERAR USUARIO</button></a>"
        filas_c += "<tr><td><b>" + c + "</b></td><td>" + str(cant) + " jugadores</td><td><a href='/admin/clubes/editar/" + c + "'><button style='width:auto;padding:7px 12px;background:#f0ad4e'>EDITAR</button></a> <a href='/admin/clubes/borrar/" + c + "'><button style='width:auto;padding:7px 12px;background:#dc3545'>DAR DE BAJA</button></a> " + btn_club + "</td></tr>"
    return render_template_string(ESTILO + """
    <div class="card" style="max-width:800px"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>ABM Clubes</h2><a href="/admin/panel">Volver al panel</a></div>
    <p class="small">El club se carga una sola vez aca. Despues al cargar jugadores solo se elige de la lista.</p>
    <form method="post"><label>Nombre del Club</label><input name="nombre" required placeholder="Ej: GODOY CRUZ ANTONIO TOMBA"><label>Email del Club (para avisos automaticos)</label><input name="email" type="email" placeholder="Ej: club@gmail.com">
    <button style="background:#6a1b9a">+ AGREGAR CLUB</button></form>
    <h3><input id="filtro_clubes" placeholder="🔍 Buscar club... Ej: GODOY, LUJAN, CHACRAS" style="width:100%;padding:12px;border-radius:10px;border:2px solid #1a5c34;font-size:16px;margin:10px 0" onkeyup="filtrarClubes()">
<script>
function filtrarClubes(){
  var q = document.getElementById('filtro_clubes').value.toLowerCase();
  var filas = document.querySelectorAll('table tr');
  var count = 0;
  filas.forEach(function(tr, i){
    if(i==0) return;
    var texto = tr.innerText.toLowerCase();
    var mostrar = texto.includes(q);
    tr.style.display = mostrar ? '' : 'none';
    if(mostrar) count++;
  });
  var titulo = document.getElementById('titulo_clubes');
  if(titulo && q) titulo.innerText = 'Clubes encontrados (' + count + ')';
  if(titulo && !q) titulo.innerText = titulo.dataset.orig || titulo.innerText;
}
</script>
Clubes cargados (""" + str(len(clubes)) + """)</h3>
    <table><tr><th>Club</th><th>Jugadores</th><th>Acciones</th></tr>""" + filas_c + """</table>
    <a href="/admin/jugadores"><button>CARGAR JUGADORES CON ESTOS CLUBES</button></a></div>
    """)

@app.route("/admin/clubes/editar/<path:nombre>", methods=["GET","POST"])
def admin_editar_club(nombre):
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        nuevo = request.form["nombre"].strip().upper()
        email_nuevo = request.form.get("email","").strip().lower()
        if nuevo and nuevo == nombre:
            db = get_db()
            db.execute("UPDATE clubes SET email=? WHERE nombre=?", (email_nuevo, nombre))
            db.commit()
            return redirect("/admin/clubes")
        if nuevo and nuevo != nombre:
            db = get_db()
            db.execute("INSERT OR IGNORE INTO clubes VALUES (?)", (nuevo,))
            db.execute("UPDATE jugadores SET club=? WHERE club=?", (nuevo, nombre))
            db.execute("DELETE FROM clubes WHERE nombre=?", (nombre,))
            db.execute("UPDATE clubes SET email=? WHERE nombre=?", (email_nuevo, nuevo))
            db.commit()
            for dni0, j0 in JUGADORES.items():
                if j0["club"] == nombre:
                    j0["club"] = nuevo
        return redirect("/admin/clubes")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>Editar Club</h2><a href="/admin/clubes">Volver</a></div>
    <p class="small">Si cambias el nombre, se actualiza en todos los jugadores de ese club.</p>
    <form method="post"><label>Nombre del Club</label><input name="nombre" required value='""" + nombre + """'><label>Email del Club (para avisos automaticos)</label><input name="email" type="email" placeholder="Ej: club@gmail.com" value='""" + get_email_club(nombre) + """'>
    <button style="background:#6a1b9a">GUARDAR CAMBIOS</button></form></div>
    """)

@app.route("/admin/clubes/borrar/<nombre>", methods=["GET","POST"])
def admin_borrar_club(nombre):
    if not session.get("admin"): return redirect("/admin")
    cant = len([j for j in JUGADORES.values() if j["club"] == nombre])
    if request.method == "POST":
        borrar_club_db(nombre)
        return redirect("/admin/clubes")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">ADVERTENCIA</div>
    <h2>Dar de Baja club?</h2><p><b>""" + nombre + """</b><br>""" + str(cant) + """ jugadores usan este club.</p>
    <p class="small">El club se borra de la lista, los jugadores quedan con el nombre viejo pero no podran elegirlo de nuevo.</p>
    <form method="post"><button class="btn-danger">SI, DAR DE BAJA</button></form>
    <a href="/admin/clubes"><button class="btn-sec">Cancelar</button></a></div>
    """)

@app.route("/admin/categorias", methods=["GET","POST"])
def admin_categorias():
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        nombre = request.form["nombre"].strip().upper()
        if nombre:
            agregar_categoria_db(nombre)
            return redirect("/admin/categorias")
    cats = get_categorias()
    filas = ""
    for c in cats:
        cant = len([j for j in JUGADORES.values() if j["categoria"] == c])
        filas += "<tr><td><b>" + c + "</b></td><td>" + str(cant) + " jugadores</td><td><a href='/admin/categorias/editar/" + c + "'><button style='width:auto;padding:7px 12px;background:#f0ad4e'>EDITAR</button></a> <a href='/admin/categorias/borrar/" + c + "'><button style='width:auto;padding:7px 12px;background:#dc3545'>DAR DE BAJA</button></a></div></td></tr>"
    return render_template_string(ESTILO + """
    <div class="card" style="max-width:800px"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>ABM Categorias</h2><a href="/admin/panel">Volver al panel</a></div>
    <p class="small">Ej: U-11, U-13, U-15. Se carga una vez aca, despues se elige de la lista.</p>
    <form method="post"><label>Nombre de Categoria</label><input name="nombre" required placeholder="Ej: U-17">
    <button style="background:#007bff">+ AGREGAR CATEGORIA</button></form>
    <h3>Categorias (""" + str(len(cats)) + """)</h3>
    <table><tr><th>Categoria</th><th>Jugadores</th><th>Acciones</th></tr>""" + filas + """</table></div>
    """)

@app.route("/admin/categorias/editar/<path:nombre>", methods=["GET","POST"])
def admin_editar_categoria(nombre):
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        nuevo = request.form["nombre"].strip().upper()
        email_nuevo = request.form.get("email","").strip().lower()
        if nuevo and nuevo == nombre:
            db = get_db()
            db.execute("UPDATE clubes SET email=? WHERE nombre=?", (email_nuevo, nombre))
            db.commit()
            return redirect("/admin/clubes")
        if nuevo and nuevo != nombre:
            db = get_db()
            db.execute("INSERT OR IGNORE INTO categorias VALUES (?)", (nuevo,))
            db.execute("UPDATE jugadores SET categoria=? WHERE categoria=?", (nuevo, nombre))
            db.execute("DELETE FROM categorias WHERE nombre=?", (nombre,))
            db.commit()
            for dni0, j0 in JUGADORES.items():
                if j0["categoria"] == nombre:
                    j0["categoria"] = nuevo
        return redirect("/admin/categorias")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>Editar Categoria</h2><a href="/admin/categorias">Volver</a></div>
    <form method="post"><label>Nombre</label><input name="nombre" required value='""" + nombre + """'>
    <button style="background:#007bff">GUARDAR</button></form></div>
    """)

@app.route("/admin/categorias/borrar/<nombre>", methods=["GET","POST"])
def admin_borrar_categoria(nombre):
    if not session.get("admin"): return redirect("/admin")
    cant = len([j for j in JUGADORES.values() if j["categoria"] == nombre])
    if request.method == "POST":
        borrar_categoria_db(nombre)
        return redirect("/admin/categorias")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">ADVERTENCIA</div><h2>Dar de Baja categoria?</h2><p><b>""" + nombre + """</b><br>""" + str(cant) + """ jugadores.</p>
    <form method="post"><button class="btn-danger">SI, DAR DE BAJA</button></form>
    <a href="/admin/categorias"><button class="btn-sec">Cancelar</button></a></div>
    """)

@app.route("/admin/cargos", methods=["GET","POST"])
def admin_cargos():
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        nombre = request.form["nombre"].strip().upper()
        try: monto = int(request.form["monto"])
        except: monto = 0
        if nombre:
            agregar_cargo_db(nombre, monto)
            return redirect("/admin/cargos")
    cargos = get_cargos()
    filas = ""
    for c in cargos:
        n, m = c[0], c[1]
        # n,m,estado,tipo,fecha_cre,fecha_baja,motivo
        _estado = c[2] if len(c)>2 else 'VIGENTE'
        _tipo = c[3] if len(c)>3 else 'OBLIGATORIO'
        _fb = c[5] if len(c)>5 else ''
        _mot = c[6] if len(c)>6 else ''
        _estilo = "color:#999;text-decoration:line-through;" if _estado!='VIGENTE' else ""
        _badge = "<span style='background:#28a745;color:#fff;padding:3px 8px;border-radius:10px;font-size:11px'>VIGENTE</span>" if _estado=='VIGENTE' else "<span style='background:#6c757d;color:#fff;padding:3px 8px;border-radius:10px;font-size:11px'>DADO DE BAJA "+_fb+"</span>"
        _btn = "<a href='/admin/cargos/borrar/" + n + "'><button style='width:auto;padding:7px 12px;background:#dc3545'>DAR DE BAJA</button></a>" if _estado=='VIGENTE' else "<small>"+(_mot or "")+"</small>"
        filas += "<tr style='"+_estilo+"'><td><b>" + n + "</b><br><small>"+_tipo+"</small></td><td>$" + f"{m:,}".replace(",", ".") + "</td><td>"+_badge+"</td><td>"+_btn+"</td></tr>"
    return render_template_string(ESTILO + """
    <div class="card" style="max-width:800px"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>ABM Cargos</h2><a href="/admin/panel">Volver al panel</a></div>
    <p class="small">Aca definis que se cobra: Inscripción y Pase, y cuanto sale cada uno.<br><b>Sin EDITAR:</b> si cambia el precio, da de baja el viejo y crea uno nuevo. El viejo queda en historial.</p>
    <form method="post"><label>Nombre del Cargo</label><input name="nombre" required placeholder="Ej: Seguro Deportivo Obligatorio">
    <label>Monto $</label><input name="monto" type="number" required placeholder="Ej: 30000">
    <button style="background:#ff7f00">+ AGREGAR CARGO NUEVO</button></form>
    <h3>Cargos (""" + str(len(cargos)) + """)</h3>
    <table><tr><th>Cargo</th><th>Monto</th><th>Estado</th><th>Acciones</th></tr>""" + filas + """</table></div>
    """)

@app.route("/admin/cargos/editar/<path:nombre>", methods=["GET","POST"])
def admin_editar_cargo(nombre):
    return redirect("/admin/cargos")
    return render_template_string(ESTILO + """
    <div class="card"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>Editar Cargo</h2><a href="/admin/cargos">Volver</a></div>
    <form method="post"><label>Nombre</label><input name="nombre" required value='""" + nombre + """'>
    <label>Monto $</label><input name="monto" type="number" required value='""" + str(monto_actual) + """'>
    <button style="background:#ff7f00">GUARDAR</button></form></div>
    """)

@app.route("/admin/cargos/borrar/<path:nombre>", methods=["GET","POST"])
def admin_borrar_cargo(nombre):
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        borrar_cargo_db(nombre, request.form.get("motivo",""))
        return redirect("/admin/cargos")
    return render_template_string(ESTILO + """
    <div class="card center"><img src="/logo.png" class="logo-mini">
    <div style="font-size:48px">ADVERTENCIA</div><h2>Dar de Baja cargo?</h2><p class="small">Queda en historial, no se borra. No se cobrara mas.</p><form method="post"><label>Motivo (ej: cambio de precio)</label><input name="motivo" placeholder="Ej: Cambio de precio 2026" required><button class="btn-danger">SI, DAR DE BAJA</button></form><p><a href='/admin/cargos'><button style='background:#eee;color:#333'>Cancelar</button></a></p><p><b></button></a></div>
    """)

# ===== PERSONAL DE LA LIGA =====
@app.route("/admin/personal", methods=["GET","POST"])
def admin_personal():
    if not session.get("admin"): return redirect("/admin")
    if session.get("admin_rol") != "SUPER ADMIN": return redirect("/admin/panel")
    import sqlite3 as _sq
    con = _sq.connect(DB); con.row_factory = _sq.Row
    con.execute("""CREATE TABLE IF NOT EXISTS admins (email TEXT PRIMARY KEY, nombre TEXT, password TEXT, rol TEXT DEFAULT 'ADMIN', activo INTEGER DEFAULT 1, es_prueba INTEGER DEFAULT 0, creado TEXT DEFAULT CURRENT_TIMESTAMP)""")
    if request.method == "POST":
        email = request.form.get("email","").strip().lower()
        nombre = request.form.get("nombre","").strip()
        pw = request.form.get("password","").strip()
        rol = request.form.get("rol","ADMIN")
        es_prueba = 1 if request.form.get("es_prueba") else 0
        if email and nombre and pw:
            try:
                con.execute("INSERT INTO admins (email,nombre,password,rol,activo,es_prueba) VALUES (?,?,?,?,1,?)", (email,nombre,pw,rol,es_prueba))
                con.commit()
            except Exception as e:
                print("ALTA PERSONAL ERROR:", e)
        return redirect("/admin/personal")
    rows = con.execute("SELECT * FROM admins ORDER BY rol, nombre").fetchall()
    con.close()
    filas = ""
    for r in rows:
        badge_rol = "<span style='background:#1d4ed8;color:white;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>ADMIN</span>" if r["rol"]=="ADMIN" else "<span style='background:#7c3aed;color:white;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>"+str(r["rol"])+"</span>"
        badge_prueba = " <span style='background:#fef08a;padding:4px 8px;border-radius:20px;font-size:12px'>🧪 PRUEBA</span>" if int(r["es_prueba"] or 0)==1 else ""
        badge_activo = "<span style='background:#dcfce7;color:#166534;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>Activo</span>" if int(r["activo"] or 0)==1 else "<span style='background:#fee2e2;color:#991b1b;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>Inactivo</span>"
        btn = f"<a href='/admin/personal/desactivar/{r['email']}'><button style='background:#dc3545;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>Desactivar</button></a>" if int(r["activo"] or 0)==1 else f"<a href='/admin/personal/reactivar/{r['email']}'><button style='background:#16a34a;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>Reactivar</button></a>"
        filas += f"<tr><td><b>{r['nombre']}</b>{badge_prueba}<br><span style='font-size:12px;color:#666'>{r['email']}</span></td><td>{badge_rol}</td><td>{badge_activo}</td><td>{btn} <a href='/admin/personal/reset/{r['email']}' onclick=\"return confirm('Resetear contraseña de {r['email']} a 1234?')\"><button style='background:#6b7280;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer'>Cambiar clave</button></a></td></tr>"
    html = ESTILO + f"""<div class="card" style="max-width:1050px"><h2>👥 Personal de la Liga</h2><p>Quienes trabajan en la Liga. Sin borrar, solo desactivar. Los datos de prueba se conservan.</p>
    <div style="background:#f8fafc;padding:16px;border-radius:12px;margin-bottom:16px"><h3 style="margin-top:0">+ Nuevo integrante de Personal</h3>
    <form method="post" style="display:grid;grid-template-columns:1fr 1fr;gap:10px">
    <input name="nombre" required placeholder="Nombre completo - ej: Jorge Bustos" style="padding:10px;border:1px solid #ddd;border-radius:8px">
    <input name="email" required placeholder="Email - ej: jorge.bustos@..." style="padding:10px;border:1px solid #ddd;border-radius:8px">
    <input name="password" required placeholder="Contraseña inicial" style="padding:10px;border:1px solid #ddd;border-radius:8px">
    <select name="rol" style="padding:10px;border:1px solid #ddd;border-radius:8px"><option>ADMIN</option><option>CLUB</option></select>
    <label style="grid-column:1/3;display:flex;align-items:center;gap:8px;background:#fefce8;padding:10px 12px;border-radius:8px;border:1px dashed #eab308;font-size:14px"><input type="checkbox" name="es_prueba" style="width:18px;height:18px"> 🧪 Es cuenta de prueba <span style="color:#666;font-size:12px">- no se borra, solo para testear</span></label>
    <button style="grid-column:1/3;background:#2563eb;color:white;border:none;padding:12px;border-radius:8px;font-weight:700;cursor:pointer">Crear Personal</button>
    </form></div>
    <p><a href='/admin'>Volver a Admin</a> | Total Personal: <b>{len(rows)}</b> + Vos (SUPER ADMIN)</p>
    <div style="overflow-x:auto"><table style="width:100%;border-collapse:collapse"><tr><th style="text-align:left">Nombre</th><th style="text-align:left">Rol</th><th style="text-align:left">Estado</th><th style="text-align:left">Acciones</th></tr>{filas}</table></div></div>"""
    return html

@app.route("/admin/personal/desactivar/<path:em>")
def admin_personal_desactivar(em):
    if not session.get("admin"): return redirect("/admin")
    import sqlite3 as _sq; con=_sq.connect(DB); con.execute("UPDATE admins SET activo=0 WHERE email=?", (em,)); con.commit(); con.close(); return redirect("/admin/personal")

@app.route("/admin/personal/reactivar/<path:em>")
def admin_personal_reactivar(em):
    if not session.get("admin"): return redirect("/admin")
    import sqlite3 as _sq; con=_sq.connect(DB); con.execute("UPDATE admins SET activo=1 WHERE email=?", (em,)); con.commit(); con.close(); return redirect("/admin/personal")

@app.route("/admin/personal/reset/<path:em>", methods=['GET','POST'])
def admin_personal_reset(em):
    if not session.get("admin"): return redirect("/admin")
    from flask import request as _rq
    _nueva = _rq.form.get("nueva_clave") if _rq.method == "POST" else None
    if not _nueva:
        return ESTILO + f"<div class='card center'><h2>Cambiar clave</h2><p>Personal: <b>{em}</b></p><form method='post'><label>Nueva clave</label><input name='nueva_clave' required minlength='4' placeholder='Ej: nueva clave'><br><br><button>Cambiar clave</button></form><br><a href='/admin/personal'>Cancelar</a></div>"
    import sqlite3 as _sq; con=_sq.connect(DB); con.execute("UPDATE admins SET password=? WHERE email=?", (_nueva, em,)); con.commit(); con.close(); return redirect("/admin/personal")

@app.route("/admin/salir")



def admin_salir():
    session.pop("admin", None); return redirect("/")

# --- PARCHE CAT: RUTAS CLUB ---
@app.route("/admin/clubes/usuario/<path:club>", methods=["GET","POST"])
def admin_generar_usuario_club(club):
    if not session.get("admin"): return redirect("/admin")
    if request.method == "POST":
        usuario = crear_usuario_club(club)
        return render_template_string(ESTILO + f"<div class='card center'><h2>Usuario creado</h2><p>Club: <b>{club}</b><br>Usuario: <b>{usuario}</b><br>Clave: <b>1234</b></p><p class='small'>Pasale esto al club. La primera vez entra en /login con 1234 y el sistema le va a pedir cambiar la clave si o si.</p><a href='/admin/clubes'><button>Volver a Clubes</button></a></div>")
    uc = get_usuario_club(club)
    if uc:
        return render_template_string(ESTILO + f"<div class='card center'><h2>Usuario del Club</h2><p>Club: <b>{club}</b><br>Usuario: <b>{uc['usuario']}</b><br>Clave actual: <b>{uc['password']}</b></p><form method='post'><button>RESETEAR A 1234</button></form><br><a href='/admin/clubes'>Volver</a></div>")
    return render_template_string(ESTILO + f"<div class='card center'><h2>Generar Usuario</h2><p>Club: <b>{club}</b><br>Usuario sugerido: <b>{slug_club(club)}</b><br>Clave: <b>1234</b></p><form method='post'><button>GENERAR USUARIO</button></form><br><a href='/admin/clubes'>Cancelar</a></div>")

@app.route("/club/panel")
def club_panel():
    usuario = session.get("club_usuario")
    club = session.get("club")
    if not usuario: return redirect("/login")
    hab_map = _map_dni_a_habilitado()
    filas = ""
    total_hab = 0
    for dni, jug in JUGADORES.items():
        if jug.get("club") != club: continue
        hab, pagado, total = hab_map.get(str(dni), (False, 0, 0))
        if not hab: continue
        total_hab += 1
        filas += f"<tr><td><b>{jug.get('nombre','')}</b></td><td>{dni}</td><td>{jug.get('categoria','')}</td><td>HABILITADO</td></tr>"
    return render_template_string(ESTILO + f"<div class='card' style='max-width:900px'><h2>{club}</h2><p>Usuario: <b>{usuario}</b> | Jugadores HABILITADOS: <b>{total_hab}</b></p><div style='text-align:center;margin:15px 0'><a href='/club/exportar' style='display:block;background:#28a745;color:white;padding:18px;border-radius:12px;font-weight:900;text-decoration:none;font-size:18px'>DESCARGAR PLANILLA HABILITADOS</a></div><table><tr><th>Jugador</th><th>DNI</th><th>Categoria</th><th>Estado</th></tr>{filas}</table><br><a href='/club/jugadores_pendientes'><button class='btn-sec' style='background:#f59e0b;color:white;width:100%;padding:12px;border-radius:10px;font-weight:bold;margin-bottom:8px'>⏳ CARGAR JUGADOR / VER MIS PENDIENTES</button></a><a href='/club/pagos'><button class='btn-sec' style='background:#2e7d32;color:white;width:100%;padding:12px;border-radius:10px;font-weight:bold;margin-bottom:8px'>💰 VER PAGOS</button></a><a href='/logout'><button class='btn-sec' style='width:100%;padding:12px;border-radius:10px;font-weight:bold'>Salir</button></a></div>")

@app.route("/club/exportar")
def club_exportar():
    from fpdf import FPDF
    from datetime import datetime
    import sqlite3
    usuario = session.get("club_usuario")
    club = session.get("club")
    if not usuario: return redirect("/login")
    hab_map = _map_dni_a_habilitado()
    try:
        _db = sqlite3.connect(DB)
        _db.row_factory = sqlite3.Row
        _fmap = {str(r["dni"]): (r["fecha_nac"] or "") for r in _db.execute("SELECT dni, fecha_nac FROM jugadores")}
        _db.close()
    except:
        _fmap = {}
    jugadores_hab = []
    for dni, jug in JUGADORES.items():
        if jug.get("club") != club: continue
        hab, pagado, total = hab_map.get(str(dni), (False, 0, 0))
        if not hab: continue
        nom_completo = (jug.get("nombre","") or "").strip()
        fnac_raw = _fmap.get(str(dni), "") or jug.get("fecha_nac","") or ""
        fnac = fnac_raw
        try:
            if len(fnac_raw) >= 10 and fnac_raw[4] == "-":
                fnac = fnac_raw[8:10] + "/" + fnac_raw[5:7] + "/" + fnac_raw[0:4]
        except: pass
        partes = nom_completo.split()
        if len(partes) >= 2:
            nombre_pila = partes[0]
            apellido = " ".join(partes[1:])
        else:
            nombre_pila = nom_completo
            apellido = ""
        jugadores_hab.append((apellido, nombre_pila, str(dni), jug.get("categoria",""), fnac))
    jugadores_hab.sort(key=lambda x: (x[0], x[1]))
    torneo = ""
    for dni, jug in JUGADORES.items():
        if jug.get("club") == club:
            torneo = jug.get("torneo","") or ""
            break
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    try: pdf.image("logo.png", x=10, y=8, w=22)
    except: pass
    pdf.set_font("Helvetica", "B", 14)
    pdf.set_xy(35, 8)
    pdf.cell(0, 7, "LiMen - Liga Mendocina", ln=True)
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_x(35)
    pdf.cell(0, 6, "PLANILLA DE PARTIDO - ESTILO COMET", ln=True)
    pdf.set_font("Helvetica", "", 8)
    pdf.set_x(35)
    pdf.cell(0, 5, "Generada: " + datetime.now().strftime("%d/%m/%Y %H:%M") + "  |  Usuario: " + str(usuario), ln=True)
    pdf.ln(4)
    pdf.set_fill_color(20, 90, 50)
    pdf.set_text_color(255,255,255)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 8, "  " + str(club), fill=True, ln=True)
    pdf.set_text_color(0,0,0)
    pdf.set_font("Helvetica", "", 9)
    cat0 = jugadores_hab[0][3] if jugadores_hab else ""
    pdf.cell(0, 6, "Torneo: " + str(torneo) + "    Categoria: " + str(cat0) + "    Habilitados: " + str(len(jugadores_hab)), ln=True)
    pdf.cell(95, 6, "Fecha: ____/____/________    Hora: ______", border=0)
    pdf.cell(95, 6, "Estadio: ________________________", border=0, ln=True)
    pdf.cell(95, 6, "Rival: _________________________", border=0)
    pdf.cell(95, 6, "Arbitro: _______________________", border=0, ln=True)
    pdf.cell(95, 6, "1er Asistente: __________________", border=0)
    pdf.cell(95, 6, "2do Asistente: __________________", border=0, ln=True)
    pdf.ln(3)
    pdf.set_fill_color(20, 90, 50)
    pdf.set_text_color(255,255,255)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(10, 8, " N", border=1, fill=True, align="C")
    pdf.cell(28, 8, " DNI", border=1, fill=True, align="C")
    pdf.cell(42, 8, " APELLIDO", border=1, fill=True)
    pdf.cell(38, 8, " NOMBRE", border=1, fill=True)
    pdf.cell(26, 8, " FEC. NAC.", border=1, fill=True, align="C")
    pdf.cell(12, 8, " T", border=1, fill=True, align="C")
    pdf.cell(12, 8, " S", border=1, fill=True, align="C")
    pdf.cell(12, 8, " A", border=1, fill=True, align="C")
    pdf.cell(10, 8, "", border=1, fill=True, ln=True)
    pdf.set_text_color(0,0,0)
    pdf.set_font("Helvetica", "", 9)
    for idx, (ape, nom_p, dni, cat, fnac) in enumerate(jugadores_hab):
        if idx % 2 == 0: pdf.set_fill_color(240,245,240)
        else: pdf.set_fill_color(255,255,255)
        pdf.cell(10, 7, str(idx+1), border=1, fill=True, align="C")
        pdf.cell(28, 7, dni, border=1, fill=True, align="C")
        pdf.cell(42, 7, " " + ape, border=1, fill=True)
        pdf.cell(38, 7, " " + nom_p, border=1, fill=True)
        pdf.cell(26, 7, fnac, border=1, fill=True, align="C")
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(10, 7, "", border=1, fill=True, ln=True)
    for idx in range(len(jugadores_hab), 18):
        if idx % 2 == 0: pdf.set_fill_color(240,245,240)
        else: pdf.set_fill_color(255,255,255)
        pdf.cell(10, 7, str(idx+1), border=1, fill=True, align="C")
        pdf.cell(28, 7, "", border=1, fill=True)
        pdf.cell(42, 7, "", border=1, fill=True)
        pdf.cell(38, 7, "", border=1, fill=True)
        pdf.cell(26, 7, "", border=1, fill=True)
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(12, 7, "", border=1, fill=True)
        pdf.cell(10, 7, "", border=1, fill=True, ln=True)
    pdf.ln(4)
    pdf.set_fill_color(20, 90, 50)
    pdf.set_text_color(255,255,255)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(0, 8, "  CUERPO TECNICO", fill=True, ln=True)
    pdf.set_text_color(0,0,0)
    pdf.set_font("Helvetica", "", 9)
    for cargo in ["1. Director Tecnico:", "2. Entrenador Asistente:", "3. Medico:", "4. Delegado:", "5. Oficial de Seguridad:"]:
        pdf.cell(60, 6, cargo, border=0)
        pdf.cell(90, 6, "Nombre: _________________________   DNI: _______________", border=0, ln=True)
    pdf.ln(6)
    pdf.cell(95, 6, "Firma Director Tecnico: ___________________", border=0)
    pdf.cell(95, 6, "Firma Capitan N: ______ ___________________", border=0, ln=True)
    pdf.ln(3)
    pdf.set_font("Helvetica", "I", 7)
    pdf.cell(0, 5, "Documento generado desde el sistema LiMen - Valido como planilla de habilitados.", align="C")
    out = bytes(pdf.output())
    return Response(out, mimetype="application/pdf", headers={"Content-Disposition": "attachment; filename=habilitados_" + slug_club(club) + ".pdf"})

# --- PARCHE CAT MAGICO: JUGADORES PENDIENTES DE VERIFICACION ---
@app.route("/club/jugadores_pendientes", methods=["GET","POST"])
def club_jugadores_pendientes():
    usuario = session.get("club_usuario")
    club = session.get("club")
    if not usuario: return redirect("/login")
    msg = ""
    if request.method == "POST":
        dni = request.form.get("dni","").strip()
        nombre = request.form.get("nombre","").strip().upper()
        anio_nacimiento = request.form.get("anio_nacimiento","").strip()
        categoria = ("AÑO " + anio_nacimiento) if anio_nacimiento else request.form.get("categoria","").strip().upper()
        torneo = "COPA PLATA 8VA"
        if dni and nombre:
            db = get_db()
            # 1. Ya existe en Jugadores? No se deja cargar
            existe = db.execute("SELECT dni FROM jugadores WHERE dni=?", (dni,)).fetchone()
            if existe:
                msg = "<div style='background:#f8d7da;padding:12px;border-radius:8px'><b>Ese DNI ya esta cargado, verifica los datos.</b><br>Ya forma parte de la base de Jugadores.</div>"
            else:
                existe_p = db.execute("SELECT dni, estado FROM jugadores_pendientes WHERE dni=?", (dni,)).fetchone()
                if existe_p:
                    msg = "<div style='background:#fff3cd;padding:12px;border-radius:8px'><b>Ese DNI ya esta cargado como Pendiente de Verificacion.</b><br>La Liga todavia no lo autoriza.</div>"
                else:
                    db.execute("INSERT INTO jugadores_pendientes (dni,nombre,club,categoria,torneo,estado,anio_nacimiento) VALUES (?,?,?,?,?,'PENDIENTE',?)", (dni,nombre,club,categoria,torneo,anio_nacimiento))
                    db.commit()
                    msg = "<div style='background:#d4edda;padding:12px;border-radius:8px'><b>✅ Jugador cargado como Pendiente de Verificacion.</b><br>La Liga lo tiene que autorizar para que figure como habilitado.</div>"
    db = get_db()
    try:
        rows = db.execute("SELECT id,dni,nombre,anio_nacimiento,torneo,estado,motivo_rechazo,fecha FROM jugadores_pendientes WHERE club=? ORDER BY fecha DESC", (club,)).fetchall()
    except Exception:
        rows = []
    try:
        cats = [r[0] for r in db.execute("SELECT nombre FROM categorias ORDER BY nombre").fetchall()]
    except Exception:
        cats = []
    opt_cats = "".join([f"<option value='{c}'>{c}</option>" for c in cats])
    filas = ""
    for _id,_dni,_nom,_cat,_tor,_est,_mot,_fec in rows:
        if _est == "PENDIENTE":
            badge = "<span style='background:#f59e0b;color:white;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:900'>PENDIENTE DE VERIFICACION</span>"
            mot_txt = ""
        elif _est == "RECHAZADO":
            badge = "<span style='background:#dc3545;color:white;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:900'>RECHAZADO</span>"
            mot_txt = f"<br><small><b>Motivo:</b> {_mot or ''}</small>"
        else:
            badge = _est
            mot_txt = ""
        filas += f"<tr><td><b>{_nom}</b><br><span class='small'>DNI: {_dni}</span>{mot_txt}</td><td>{_cat}</td><td>{badge}</td></tr>"
    if not filas:
        filas = "<tr><td colspan='4' style='text-align:center'>Todavia no cargaste jugadores pendientes.</td></tr>"
    return render_template_string(ESTILO + f"""
    <div class='card' style='max-width:900px'><img src='/logo.png' class='logo-mini'>
    <div class='topbar'><h2>Mis Jugadores Pendientes - {club}</h2><a href='/club/panel'>Volver al panel</a></div>
    {msg}
    <h3>Cargar Nuevo Jugador (Pendiente de Verificacion)</h3>
    <p class='small'>El jugador NO entra a la base de Jugadores hasta que la Liga lo autorice. No hace falta poner Club, ya es tu club.</p>
    <form method='post'>
      <label>DNI del Jugador</label><input name='dni' required placeholder='Ej: 51234567' inputmode='numeric'>
      <label>Nombre y Apellido</label><input name='nombre' required placeholder='Ej: JUAN PEREZ'>
      <label>Año Nacimiento</label><input name='anio_nacimiento' required placeholder='Ej: 2014' inputmode='numeric' style='width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px;font-size:16px'>
      <input type='hidden' name='torneo' value='COPA PLATA 8VA'>
      <button>CARGAR COMO PENDIENTE</button>
    </form>
    <h3>Mis Jugadores Pendientes ({len(rows)})</h3>
    <p class='small'>Si un padre te dice "A mi hijo no lo dejan jugar", mostras esto: vos lo cargaste, la Liga todavia no autoriza.</p>
    <table><tr><th>Jugador / DNI</th><th>Año Nac.</th><th>Estado</th></tr>{filas}</table>
    </div>""")

@app.route("/admin/jugadores_pendientes")
def admin_jugadores_pendientes():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    try:
        rows = db.execute("SELECT id,dni,nombre,club,categoria,torneo,fecha FROM jugadores_pendientes WHERE estado='PENDIENTE' ORDER BY fecha ASC").fetchall()
    except Exception:
        rows = []
    filas = ""
    for _id,_dni,_nom,_club,_cat,_tor,_fec in rows:
        filas += f"<tr><td><b>{_nom}</b><br><span class='small'>DNI: {_dni} | Fecha: {_fec or ''}</span></td><td>{_club}</td><td>{_cat}</td><td>{_tor}</td><td><a href='/admin/jugadores_pendientes/autorizar/{_id}'><button style='width:auto;padding:7px 12px;background:#28a745'>✅ AUTORIZADO</button></a> <a href='/admin/jugadores_pendientes/rechazar/{_id}'><button style='width:auto;padding:7px 12px;background:#dc3545'>❌ RECHAZAR</button></a></td></tr>"
    if not filas:
        filas = "<tr><td colspan='5' style='text-align:center'>No hay jugadores pendientes de verificacion. ✅</td></tr>"
    return render_template_string(ESTILO + f"""
    <div class='card' style='max-width:900px'><img src='/logo.png' class='logo-mini'>
    <div class='topbar'><h2>Jugadores Pendientes de Verificacion</h2><a href='/admin/panel'>Volver al panel</a></div>
    <p class='small'>Estos jugadores los cargaron los clubes. No forman parte de la base Jugadores hasta que los autorices con un clic.</p>
    <h3>Pendientes ({len(rows)})</h3>
    <table><tr><th>Jugador / DNI</th><th>Club</th><th>Categoria</th><th>Torneo</th><th>Acciones</th></tr>{filas}</table>
    </div>""")

@app.route("/admin/jugadores_pendientes/autorizar/<int:pid>")
def admin_autorizar_pendiente(pid):
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    row = db.execute("SELECT dni,nombre,club,categoria,torneo FROM jugadores_pendientes WHERE id=? AND estado='PENDIENTE'", (pid,)).fetchone()
    if row:
        dni,nombre,club,categoria,torneo = row
        agregar_jugador_db(dni, nombre, club, categoria, torneo)
        notificar_club(club, f"Jugador AUTORIZADO - {nombre}", f"Hola {club},\n\nEl jugador {nombre} (DNI {dni}) fue AUTORIZADO por la Liga y ya forma parte de la base de jugadores.\n\nGracias!\nLiga Mendocina")
        db.execute("DELETE FROM jugadores_pendientes WHERE id=?", (pid,))
        db.commit()
    return redirect("/admin/jugadores_pendientes")

@app.route("/admin/jugadores_pendientes/rechazar/<int:pid>", methods=["GET","POST"])
def admin_rechazar_pendiente(pid):
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    row = db.execute("SELECT dni,nombre,club FROM jugadores_pendientes WHERE id=? AND estado='PENDIENTE'", (pid,)).fetchone()
    if not row: return redirect("/admin/jugadores_pendientes")
    if request.method == "POST":
        motivo = request.form.get("motivo","").strip()
        if not motivo: motivo = "Datos a verificar"
        db.execute("UPDATE jugadores_pendientes SET estado='RECHAZADO', motivo_rechazo=? WHERE id=?", (motivo, pid))
        notificar_club(club, f"Jugador RECHAZADO - {nombre}", f"Hola {club},\n\nEl jugador {nombre} (DNI {dni}) fue RECHAZADO. Motivo: {motivo}\nCorregilo y volvelo a cargar.\n\nGracias!\nLiga Mendocina")
        db.commit()
        return redirect("/admin/jugadores_pendientes")
    dni,nombre,club = row
    return render_template_string(ESTILO + f"""
    <div class='card center'><img src='/logo.png' class='logo-mini'>
    <h2>Rechazar Jugador Pendiente</h2>
    <p><b>{nombre}</b><br>DNI: {dni}<br>Club: {club}</p>
    <form method='post'><label>Causa del rechazo</label><input name='motivo' required placeholder='Ej: DNI incorrecto, falta categoria...'><br><button style='background:#dc3545'>RECHAZAR</button></form>
    <br><a href='/admin/jugadores_pendientes'>Cancelar</a></div>""")


# --- PARCHE CAT: CAMBIAR CLAVE CLUB ---
@app.route("/club/cambiar_clave", methods=["GET","POST"])
def club_cambiar_clave():
    usuario = session.get("club_usuario")
    club = session.get("club")
    if not usuario: return redirect("/login")
    if request.method == "POST":
        nueva = request.form.get("nueva","").strip()
        repetir = request.form.get("repetir","").strip()
        if len(nueva) < 4:
            return render_template_string(ESTILO + "<div class='card center'><h2>Clave muy corta</h2><p>Minimo 4 caracteres.</p><a href='/club/cambiar_clave'><button>Intentar de nuevo</button></a></div>")
        if nueva != repetir:
            return render_template_string(ESTILO + "<div class='card center'><h2>No coinciden</h2><p>Las dos claves no son iguales.</p><a href='/club/cambiar_clave'><button>Intentar de nuevo</button></a></div>")
        db = get_db()
        db.execute("UPDATE clubes_usuarios SET password=?, debe_cambiar_clave=0 WHERE usuario=?", (nueva, usuario))
        db.commit()
        return render_template_string(ESTILO + f"<div class='card center'><h2>✅ Clave cambiada</h2><p>Club: <b>{club}</b><br>Usuario: <b>{usuario}</b><br>Nueva clave guardada.</p><a href='/club/panel'><button>Volver al Panel</button></a></div>")
    return render_template_string(ESTILO + f"<div class='card center'><h2>Cambiar Clave</h2><p>Club: <b>{club}</b><br>Usuario: <b>{usuario}</b></p><form method='post'><label>Nueva clave</label><input name='nueva' type='text' required minlength='4'><label>Repetir nueva clave</label><input name='repetir' type='text' required minlength='4'><br><button>GUARDAR NUEVA CLAVE</button></form><br><a href='/club/panel'>Cancelar</a></div>")

@app.route("/club/pagos")
def club_pagos():
    db = get_db()
    ensure_cargos_schema(db)
    ver = request.args.get("ver", "pagaron")  # pagaron | todos
    club = session.get("club")
    if not club:
        return redirect("/login")
    db = get_db()
    db.execute("CREATE TABLE IF NOT EXISTS pagos (id INTEGER PRIMARY KEY AUTOINCREMENT, dni TEXT, club TEXT, monto REAL, fecha TEXT DEFAULT CURRENT_TIMESTAMP, concepto TEXT, pagado_por TEXT)")
    db.execute("CREATE TABLE IF NOT EXISTS cargos (id INTEGER PRIMARY KEY AUTOINCREMENT, concepto TEXT, monto REAL, categoria TEXT)")
    db.commit()
    cargos = db.execute("SELECT rowid as id, * FROM cargos ORDER BY rowid").fetchall()
    cargos_html = ""
    for c in cargos:
        cargos_html += "<tr><td>" + s(c["concepto"]) + "</td><td>" + s(c["categoria"]) + "</td><td style='text-align:right'>$ " + format(c["monto"] or 0, ",.0f") + "</td></tr>"
    if not cargos_html:
        cargos_html = "<tr><td colspan=3 style='text-align:center'>Admin aun no definio cargos</td></tr>"
    try:
        jugadores = db.execute("SELECT * FROM jugadores WHERE club=? ORDER BY apellido, nombre", (club,)).fetchall()
    except Exception:
        jugadores = db.execute("SELECT * FROM jugadores WHERE club=? ORDER BY nombre", (club,)).fetchall()
    filas = ""
    total_pagado = 0
    for j in jugadores:
        try:
            dni = str(j["dni"])
            nom = s(j["apellido"]) + " " + s(j["nombre"]) if "apellido" in j.keys() else s(j["nombre"])
        except Exception:
            dni = str(j[1])
            nom = str(j[0])
        # Buscar email del jugador por su DNI, los pagos se guardan por EMAIL
        row_u = db.execute("SELECT email FROM usuarios WHERE dni_jugador=?", (dni,)).fetchone()
        email_jug = row_u["email"] if row_u else None
        pagos = []
        if email_jug:
            pagos = db.execute("SELECT * FROM pagos WHERE email=? ORDER BY fecha DESC", (email_jug,)).fetchall()
        if not pagos:
            pagos = db.execute("SELECT * FROM pagos WHERE dni=? ORDER BY fecha DESC", (dni,)).fetchall()
        # Mapa cargo_id -> (concepto, monto) para calcular total
        cargos_map = {c["id"]: c for c in db.execute("SELECT rowid as id, * FROM cargos").fetchall()}
        def monto_pago(x):
            if x["monto"]:
                return x["monto"]
            c = cargos_map.get(x["cargo_id"])
            return (c["monto"] if c else 0) or 0
        def concepto_pago(x):
            if x["concepto"]:
                return x["concepto"]
            c = cargos_map.get(x["cargo_id"])
            return (c["concepto"] or c["nombre"]) if c else ("Cargo #" + str(x["cargo_id"] or ""))
        total = sum([monto_pago(x) for x in pagos]) if pagos else 0
        total_pagado += total
        pagos_reales = [x for x in pagos if (monto_pago(x) or 0) > 0]
        if ver != "todos" and not pagos_reales:
            continue
        if pagos:
            detalle = ""
            for x in pagos:
                if (monto_pago(x) or 0) == 0:
                    continue
                detalle += s(x["fecha"])[:10] + " - " + s(concepto_pago(x)) + " - $ " + format(monto_pago(x), ",.0f") + " (" + s(x["pagado_por"] or "papa/mama") + ")<br>"
        else:
            detalle = "<i>Sin pagos registrados</i>"
        filas += "<tr><td>" + nom + "<br><small>DNI " + dni + "</small></td><td>" + detalle + "</td><td style='text-align:right;font-weight:bold'>$ " + format(total, ",.0f") + "</td></tr>"
    if not filas:
        if ver != "todos":
            filas = "<tr><td colspan=3 style='text-align:center'>Aún no hay pagos registrados en este club.<br><small>Cuando un papá/mamá pague, va a aparecer acá.</small></td></tr>"
        else:
            filas = "<tr><td colspan=3 style='text-align:center'>Sin jugadores</td></tr>"
    html = ESTILO + "<div class='card'><h2 style='text-align:center'>Pagos - " + s(club) + "</h2>"
    html += "<h3>Cargos definidos por Admin</h3><table><tr><th>Concepto</th><th>Categoria</th><th>Monto</th></tr>" + cargos_html + "</table>"
    btn_pagaron = "<a href='/club/pagos?ver=pagaron'><button style='background:#1a7a3a' >Solo los que pagaron</button></a> " if ver != "pagaron" else "<button style='background:#1a7a3a;opacity:0.6' disabled>Solo los que pagaron ✓</button> "
    btn_todos = "<a href='/club/pagos?ver=todos'><button>Ver todos (incluye $0)</button></a>" if ver != "todos" else "<button disabled>Ver todos ✓</button>"
    html += "<div style='text-align:center;margin:10px 0'>" + btn_pagaron + btn_todos + "</div>"
    html += "<h3>Pagos realizados por papa/mama</h3><table><tr><th>Jugador</th><th>Detalle pagos</th><th>Total Pagado</th></tr>" + filas + "</table>"
    html += "<p style='text-align:center'>Total pagado del club: <b>$ " + format(total_pagado, ",.0f") + "</b></p>"
    html += "<br><div style='text-align:center'><a href='/club/panel'><button>Volver al Panel</button></a></div></div>"
    return render_template_string(html)

@app.route("/logout")
def logout():
    session.clear(); return redirect("/")


# --- V2.9 - ABM Torneos, Temporadas, Tipos, Niveles + Importar Excel ---
def _lista(tabla):
    db = get_db()
    return [r[0] for r in db.execute(f"SELECT nombre FROM {tabla} ORDER BY nombre")]

@app.route("/admin/torneos", methods=["GET","POST"])
def admin_torneos():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    if request.method == "POST":
        nombre = request.form["nombre"].strip().upper()
        temporada = request.form.get("temporada","2026/2027")
        tipo = request.form.get("tipo","")
        if nombre: db.execute("INSERT OR IGNORE INTO torneos VALUES (?,?,?)", (nombre, temporada, tipo)); db.commit()
        return redirect("/admin/torneos")
    filas = ""
    for r in db.execute("SELECT * FROM torneos ORDER BY nombre"):
        filas += f"<tr><td><b>{r['nombre']}</b></td><td>{r['temporada']}</td><td>{r['tipo']}</td><td><a href='/admin/torneos/borrar/{r['nombre']}'><button class='btn-danger'>Dar de Baja</button></a></td></tr>"
    temps = "".join([f"<option>{t}</option>" for t in _lista("temporadas")])
    tipos = "".join([f"<option>{t}</option>" for t in _lista("tipos_competicion")])
    return render_template_string(ESTILO + f"""
    <div class="card"><img src="/logo.png" class="logo-mini">
    <div class="topbar"><h2>🏆 Torneos</h2><a href="/admin/panel">Volver</a></div>
    <form method="post"><label>Nombre del torneo</label><input name="nombre" required placeholder="TORNEO CLAUSURA...">
    <label>Temporada</label><select name="temporada" style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px">{temps}</select>
    <label>Tipo de competición</label><select name="tipo" style="width:100%;padding:14px;margin:8px 0 14px;border:1.5px solid #ddd;border-radius:10px">{tipos}</select>
    <button>+ CREAR TORNEO</button></form>
    <table><tr><th>Torneo</th><th>Temporada</th><th>Tipo</th><th></th></tr>{filas}</table></div>""")

@app.route("/admin/torneos/borrar/<path:nombre>", methods=["GET","POST"])
def admin_borrar_torneo(nombre):
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    if request.method == "POST":
        # No deja borrar si tiene jugadores
        cnt = db.execute("SELECT COUNT(*) FROM jugadores WHERE torneo=?", (nombre,)).fetchone()[0]
        if cnt > 0:
            return f"<p>⛔ No podés borrar {nombre}, tiene {cnt} jugadores. <a href='/admin/torneos'>Volver</a></p>"
        db.execute("DELETE FROM torneos WHERE nombre=?", (nombre,)); db.commit()
        return redirect("/admin/torneos")
    return render_template_string(ESTILO + f"""<div class="card center"><h2>¿Dar de Baja torneo?</h2><p><b>{nombre}</b></p><form method="post"><button class="btn-danger">SI, DAR DE BAJA</button></form><a href="/admin/torneos"><button class="btn-sec">Cancelar</button></a></div>""")

@app.route("/admin/temporadas", methods=["GET","POST"])
def admin_temporadas():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    if request.method == "POST":
        n = request.form["nombre"].strip()
        if n: db.execute("INSERT OR IGNORE INTO temporadas VALUES (?,1)", (n,)); db.commit()
        return redirect("/admin/temporadas")
    filas = "".join([f"<tr><td><b>{r[0]}</b></td><td>{'✅ Activa' if r[1] else '⏸️ Cerrada'}</td></tr>" for r in db.execute("SELECT * FROM temporadas")])
    return render_template_string(ESTILO + f"""<div class="card"><div class="topbar"><h2>📅 Temporadas</h2><a href="/admin/panel">Volver</a></div><form method="post"><input name="nombre" required placeholder="2026/2027"><button>+ CREAR</button></form><table><tr><th>Temporada</th><th>Estado</th></tr>{filas}</table></div>""")

@app.route("/admin/tipos", methods=["GET","POST"])
def admin_tipos():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    if request.method == "POST":
        n = request.form["nombre"].strip().upper()
        if n: db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES (?)", (n,)); db.commit()
        return redirect("/admin/tipos")
    filas = "".join([f"<tr><td><b>{r[0]}</b></td></tr>" for r in db.execute("SELECT * FROM tipos_competicion")])
    return render_template_string(ESTILO + f"""<div class="card"><div class="topbar"><h2>⚽ Tipo de Competición</h2><a href="/admin/panel">Volver</a></div><form method="post"><input name="nombre" required placeholder="TORNEO DIVISIONES..."><button>+ CREAR</button></form><table><tr><th>Tipo</th></tr>{filas}</table></div>""")

@app.route("/admin/niveles", methods=["GET","POST"])
def admin_niveles():
    if not session.get("admin"): return redirect("/admin")
    db = get_db()
    if request.method == "POST":
        n = request.form["nombre"].strip()
        if n: db.execute("INSERT OR IGNORE INTO niveles VALUES (?)", (n,)); db.commit()
        return redirect("/admin/niveles")
    filas = "".join([f"<tr><td><b>{r[0]}</b></td></tr>" for r in db.execute("SELECT * FROM niveles")])
    return render_template_string(ESTILO + f"""<div class="card"><div class="topbar"><h2>📊 Nivel</h2><a href="/admin/panel">Volver</a></div><form method="post"><input name="nombre" required placeholder="Aficionado"><button>+ CREAR</button></form><table><tr><th>Nivel</th></tr>{filas}</table></div>""")

@app.route("/admin/importar", methods=["GET","POST"])
def admin_importar():
    if not session.get("admin"): return redirect("/admin")
    if session.get("admin_rol") != "SUPER ADMIN": return redirect("/admin/panel")
    if request.method == "POST":
        import pandas as pd
        f = request.files.get("file")
        if not f: return "Subí el Excel"
        f.save("/tmp/import.xlsx")
        df = pd.read_excel("/tmp/import.xlsx", sheet_name="Data", header=0)
        db = get_db(); nuevos=0; dup=0
        for _, row in df.iterrows():
            try:
                dni = str(int(float(row.get("DNI Nº")))) if pd.notna(row.get("DNI Nº")) else ""
                if not dni: continue
                if db.execute("SELECT 1 FROM jugadores WHERE dni=?", (dni,)).fetchone(): dup+=1; continue
                nombre = str(row.get("Nombre de persona")) if pd.notna(row.get("Nombre de persona")) else ""
                club = str(row.get("Club")) if pd.notna(row.get("Club")) else ""
                torneo = str(row.get("Nombre")) if pd.notna(row.get("Nombre")) else ""
                temporada = str(row.get("Temporada")) if pd.notna(row.get("Temporada")) else "2026/2027"
                tipo = str(row.get("Tipo de competición")) if pd.notna(row.get("Tipo de competición")) else ""
                cat = str(row.get("Categoría de edad")) if pd.notna(row.get("Categoría de edad")) else ""
                nivel = str(row.get("Nivel")) if pd.notna(row.get("Nivel")) else "Aficionado"
                fnac = str(row.get("Fecha de nacimiento"))[:10] if pd.notna(row.get("Fecha de nacimiento")) else ""
                db.execute("INSERT OR IGNORE INTO clubes VALUES (?)", (club,))
                db.execute("INSERT OR IGNORE INTO categorias VALUES (?)", (cat,))
                db.execute("INSERT OR IGNORE INTO temporadas VALUES (?,1)", (temporada,))
                db.execute("INSERT OR IGNORE INTO tipos_competicion VALUES (?)", (tipo,))
                db.execute("INSERT OR IGNORE INTO niveles VALUES (?)", (nivel,))
                db.execute("INSERT OR IGNORE INTO torneos VALUES (?,?,?)", (torneo, temporada, tipo))
                db.execute("INSERT INTO jugadores(dni,nombre,club,categoria,torneo,temporada,tipo,nivel,fecha_nac) VALUES (?,?,?,?,?,?,?,?,?)", (dni, nombre, club, cat, torneo, temporada, tipo, nivel, fnac))
                nuevos+=1
            except Exception as e: print("Error fila", e); continue
        db.commit()
        return f"<div class='card'><h2>✅ Importación lista</h2><p>Nuevos: <b>{nuevos}</b><br>Duplicados (ya existían): <b>{dup}</b></p><a href='/admin/panel'><button>Volver al panel</button></a></div>"
    return render_template_string(ESTILO + """<div class="card"><div class="topbar"><h2>📥 Importar Excel de 9000</h2><a href="/admin/panel">Volver</a></div><p>Subí el Excel que te dio la Liga (hoja Data). Usa el DNI para no duplicar.</p><form method="post" enctype="multipart/form-data"><input type="file" name="file" accept=".xlsx" required><button>IMPORTAR</button></form></div>""")


# --- ADMIN TUTORES ---
@app.route("/admin/tutores")

def admin_tutores():
    if not session.get("admin"): return redirect("/admin")
    q = request.args.get("q", "").strip().upper()
    filtro = request.args.get("filtro", "todos")

    # Tutores = usuarios (email + dni_jugador) + datos del jugador en JUGADORES
    db = get_db()
    try:
        usuarios = db.execute("SELECT email, dni_jugador FROM usuarios ORDER BY email").fetchall()
    except Exception:
        usuarios = []
    try:
        db.close()
    except: pass

    tutores = []
    for u in usuarios:
        email = u[0] if isinstance(u, tuple) else u["email"]
        dni_j = u[1] if isinstance(u, tuple) else u["dni_jugador"]
        jug = JUGADORES.get(str(dni_j), {})
        nombre_jug = jug.get("nombre","") if jug else "(jugador no encontrado)"
        tutores.append({
            "email": email,
            "dni": str(dni_j),
            "jugador": nombre_jug,
            "club": jug.get("club","") if jug else "",
            "categoria": jug.get("categoria","") if jug else "",
            "estado": jug.get("estado","ACTIVO") if jug else "SIN DATOS",
        })

    if q:
        tutores = [x for x in tutores if q in x["email"].upper() or q in x["jugador"].upper() or q in x["dni"]]

    tutores.sort(key=lambda x: x["email"].lower())

    filas = ""
    for tu in tutores:
        color = "#16a34a" if tu["estado"] == "ACTIVO" else "#dc2626"
        filas += f"<tr><td style='word-break:break-all'>{tu['email']}</td><td><b>{tu['jugador']}</b><br><span style='font-size:12px;color:#666'>DNI {tu['dni']} - {tu['club']} - {tu['categoria']}</span></td><td><span style='background:#dcfce7;color:#166534;padding:4px 10px;border-radius:20px;font-size:12px;font-weight:700'>{tu['estado']}</span></td><td><div class='acciones'><a href='/admin/jugadores?q={tu['dni']}'><button style='background:#2563eb;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer;margin:2px'>Ver jugador</button></a> <a href='/admin/usuarios/cambiar/{tu['email']}'><button style='background:#f59e0b;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer;margin:2px'>Cambiar Jugador</button></a> <a href='/admin/usuarios/reset/{tu['email']}'><button style='background:#6b7280;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer;margin:2px'>Cambiar clave</button></a> <a href='/admin/usuarios/borrar/{tu['email']}' onclick=\"return confirm('Dar de Baja {tu['email']}? Se borra usuario y sus pagos.')\"><button style='background:#dc3545;color:white;border:none;padding:6px 10px;border-radius:6px;cursor:pointer;margin:2px'>DAR DE BAJA</button></a></div></td></tr>"
    if not filas:
        filas = "<tr><td colspan='4' style='text-align:center;padding:20px'>No hay tutores para mostrar.</td></tr>"

    _style = """
    <style>
      .card input[name="q"]{flex:1 !important;width:auto !important;min-width:0 !important}
      .card form{flex-wrap:wrap !important}
      .card form button{width:auto !important;flex:none !important;white-space:nowrap}
      .card table button{width:auto !important;display:inline-block !important;padding:6px 10px !important;font-size:12px !important;white-space:nowrap}
      .card table td:last-child{white-space:normal !important;min-width:280px}
      .acciones{display:flex;flex-wrap:wrap;gap:4px}
      .acciones a{flex:1 1 110px}
      .acciones button{width:100% !important}
    </style>
    """
    return ESTILO + _style + f"""
    <div class='card' style='max-width:1100px;margin:20px auto'>
      <a href="/admin">← Volver al Panel</a>
      <h2>👨‍👩‍👧 Tutores</h2>
      <p style="color:#555">Listado de tutores y jugador a su cargo. El tutor restablece su clave solo desde "Olvidé mi clave" en el ingreso.</p>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin:10px 0;"><a href="/admin/jugadores?filtro=todos"><button style="width:auto;padding:10px 14px;background:#0a4a2b">Todos</button></a><a href="/admin/jugadores?filtro=habilitados"><button style="width:auto;padding:10px 14px;background:#16a34a">✅ Solo Habilitados</button></a><a href="/admin/jugadores?filtro=pendientes"><button style="width:auto;padding:10px 14px;background:#dc2626">❌ Con Deuda</button></a></div><form method="get" style="margin:12px 0;display:flex;gap:8px">
        <input name="q" value="{q}" placeholder="Buscar por email, jugador o DNI..." style="flex:1;padding:10px;border:1px solid #ccc;border-radius:8px">
        <button style="padding:10px 18px;background:#111827;color:#fff;border:0;border-radius:8px;cursor:pointer">Buscar</button>
      </form>
      <div style="overflow-x:auto">
      <table style="width:100%;border-collapse:collapse">
        <tr style="background:#f3f4f6"><th style="text-align:left;padding:12px">Tutor (email)</th><th style="text-align:left;padding:12px">Jugador asignado</th><th style="text-align:left;padding:12px">Estado</th><th style="text-align:left;padding:12px">Acciones</th></tr>
        {filas}
      </table>
      </div>
      <p style="font-size:12px;color:#888;margin-top:10px">Total tutores: {len(tutores)}</p>
    </div>
    """

app.register_blueprint(pagos_bp)

if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)


import sqlite3, os
DB = os.environ.get("DB", "liga.db")
con = sqlite3.connect(DB)
cur = con.cursor()
def columnas(tabla):
    return [r[1] for r in cur.execute(f"PRAGMA table_info({tabla})")]
def asegurar_columna(tabla, col, definicion):
    if col not in columnas(tabla):
        print(f"  + Agregando columna {tabla}.{col}")
        cur.execute(f"ALTER TABLE {tabla} ADD COLUMN {col} {definicion}")
print(f"Migrando {DB}...")
cur.execute("CREATE TABLE IF NOT EXISTS admins (email TEXT PRIMARY KEY, nombre TEXT, password TEXT, rol TEXT DEFAULT 'ADMIN', activo INTEGER DEFAULT 1, es_prueba INTEGER DEFAULT 0, creado TEXT DEFAULT CURRENT_TIMESTAMP)")
cur.execute("CREATE TABLE IF NOT EXISTS cargos (nombre TEXT PRIMARY KEY, monto INTEGER, concepto TEXT, categoria TEXT DEFAULT 'Liga', estado TEXT DEFAULT 'VIGENTE', tipo TEXT DEFAULT 'OBLIGATORIO', fecha_creacion TEXT, fecha_baja TEXT, motivo_baja TEXT)")
cur.execute("CREATE TABLE IF NOT EXISTS categorias (nombre TEXT PRIMARY KEY)")
cur.execute("CREATE TABLE IF NOT EXISTS clubes (nombre TEXT PRIMARY KEY)")
cur.execute("CREATE TABLE IF NOT EXISTS clubes_usuarios (club TEXT PRIMARY KEY, usuario TEXT UNIQUE, password TEXT)")
cur.execute("CREATE TABLE IF NOT EXISTS jugadores (dni TEXT PRIMARY KEY, nombre TEXT, club TEXT, categoria TEXT, torneo TEXT, temporada TEXT, tipo TEXT, nivel TEXT DEFAULT 'Aficionado', fecha_nac TEXT, estado TEXT DEFAULT 'ACTIVO', email TEXT, telefono TEXT, celular TEXT, direccion TEXT, nacimiento TEXT, sexo TEXT, padre TEXT, madre TEXT, tutor TEXT, contacto TEXT, observaciones TEXT, habilitado TEXT, pago TEXT, pagado TEXT, debe TEXT, saldo TEXT, apellido TEXT)")
cur.execute("CREATE TABLE IF NOT EXISTS niveles (nombre TEXT PRIMARY KEY)")
cur.execute("CREATE TABLE IF NOT EXISTS pagos (email TEXT, cargo_id INTEGER, dni TEXT, club TEXT, monto REAL, concepto TEXT, pagado_por TEXT, nombre TEXT, fecha TEXT, PRIMARY KEY(email, cargo_id))")
cur.execute("CREATE TABLE IF NOT EXISTS recibos (id INTEGER PRIMARY KEY AUTOINCREMENT, numero TEXT, fecha TEXT, jugador TEXT, dni TEXT, club TEXT, total REAL, detalle TEXT, tipo_comprobante TEXT, punto_venta INTEGER, cae TEXT, cae_vencimiento TEXT, qr_url TEXT, estado TEXT DEFAULT 'INTERNO')")
cur.execute("CREATE TABLE IF NOT EXISTS temporadas (nombre TEXT PRIMARY KEY, activa INTEGER DEFAULT 1)")
cur.execute("CREATE TABLE IF NOT EXISTS tipos_competicion (nombre TEXT PRIMARY KEY)")
cur.execute("CREATE TABLE IF NOT EXISTS torneos (nombre TEXT PRIMARY KEY, temporada TEXT, tipo TEXT)")
cur.execute("CREATE TABLE IF NOT EXISTS usuarios (email TEXT PRIMARY KEY, dni_jugador TEXT, password TEXT, nombre TEXT)")
for col, defn in [("estado","TEXT DEFAULT 'VIGENTE'"),("tipo","TEXT DEFAULT 'OBLIGATORIO'"),("fecha_creacion","TEXT"),("fecha_baja","TEXT"),("motivo_baja","TEXT"),("concepto","TEXT"),("categoria","TEXT DEFAULT 'Liga'")]:
    asegurar_columna("cargos", col, defn)
asegurar_columna("admins", "es_prueba", "INTEGER DEFAULT 0")
asegurar_columna("admins", "activo", "INTEGER DEFAULT 1")
asegurar_columna("jugadores", "apellido", "TEXT")
con.commit()
print("✅ Migración OK - no se borró nada")

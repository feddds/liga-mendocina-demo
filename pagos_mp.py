from flask import Blueprint, request, jsonify, redirect
import os, datetime
from mercadopago_service import crear_preferencia, obtener_pago

pagos_bp = Blueprint("pagos_mp", __name__)

@pagos_bp.route("/api/pagos/crear", methods=["POST"])
def crear_pago():
    data = request.json or {}
    cuota_id = data.get("cuota_id", "demo-1")
    titulo = data.get("titulo", f"Cuota LiMen - {cuota_id}")
    monto = float(data.get("monto", 1000))
    email = data.get("email", "test@test.com")
    base = os.getenv("BASE_URL", "http://localhost:5000")
    pref = crear_preferencia(cuota_id=cuota_id, titulo=titulo, monto=monto, email_pagador=email, back_urls={"success": f"{base}/pago-exitoso", "failure": f"{base}/pago-fallido", "pending": f"{base}/pago-pendiente"})
    return jsonify({"init_point": pref.get("init_point"), "preference_id": pref.get("id")})

@pagos_bp.route("/api/pagos/webhook", methods=["POST"])
def webhook_mp():
    data = request.json or {}
    print("WEBHOOK MP:", data)
    try:
        if data.get("type") == "payment" and data.get("data", {}).get("id"):
            pago = obtener_pago(data["data"]["id"])
            print("PAGO MP:", pago.get("status"), pago.get("external_reference"))
            if pago.get("status") == "approved":
                ext = str(pago.get("external_reference") or "")
                # formato: email|cid
                if "|" in ext:
                    email, cid_str = ext.split("|", 1)
                    cid = int(cid_str)
                    import app as app_mod
                    u = app_mod.get_usuario(email)
                    if u and cid not in u["pagos"]:
                        app_mod.agregar_pago(email, cid)
                        jug = app_mod.JUGADORES[u["dni_jugador"]]
                        cargos = [c for c in app_mod.get_cargos_pago() if c["id"] == cid]
                        monto = sum(c["monto"] for c in cargos)
                        pdf = app_mod.generar_pdf_recibo(jug["nombre"], u["dni_jugador"], jug["club"], monto, detalle=cargos)
                        app_mod.enviar_email(email, "Recibo de Pago - LiMen", f"Gracias! Pagaste ${monto} por {jug['nombre']}. Adjunto tu recibo.", pdf_bytes=pdf)
                        print(f"OK PAGO MARCADO {email} cargo {cid}")
                else:
                    with open("pagos_aprobados.log", "a", encoding="utf-8") as f:
                        f.write(f"{datetime.datetime.now()} APROBADO {pago.get('id')} {ext}\n")
    except Exception as e:
        print("Error webhook:", e)
    return jsonify({"ok": True}), 200

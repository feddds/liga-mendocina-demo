import os
import mercadopago

def get_sdk():
    token = os.getenv("MP_ACCESS_TOKEN", "")
    return mercadopago.SDK(token)

def crear_preferencia(cuota_id, titulo, monto, email_pagador, back_urls):
    sdk = get_sdk()
    preference_data = {
        "items": [{
            "title": titulo,
            "quantity": 1,
            "unit_price": float(monto),
            "currency_id": "ARS",
        }],
        "payer": {"email": email_pagador or "test@test.com"},
        "back_urls": back_urls,
        # auto_return solo si success es https (MP no lo acepta con localhost/http)
        "auto_return": "approved" if str(back_urls.get("success","")).startswith("https://") else None,
        "external_reference": str(cuota_id),
        "notification_url": os.getenv("MP_WEBHOOK_URL"),
    }
    preference_data = {k:v for k,v in preference_data.items() if v is not None}
    print("MP preference_data:", preference_data)
    result = sdk.preference().create(preference_data)
    print("MP response:", result.get("response"))
    return result["response"]

def obtener_pago(payment_id):
    sdk = get_sdk()
    result = sdk.payment().get(payment_id)
    return result["response"]

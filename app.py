#!/usr/bin/env python3
"""
Prototipo navegable · Grupo 4 · Servicio municipal de turnos
Computación y Sociedad · UEES

Replica en Python las 15 pantallas del prototipo de PowerPoint.
Solo usa la biblioteca estándar: no hay que instalar nada.

Uso:
    python app.py
    Abrir http://localhost:8000 en el navegador.

Para que otra persona lo pruebe desde su celular (misma red wifi):
    python app.py --host 0.0.0.0
    y abrir http://IP-DE-TU-COMPUTADORA:8000

Modo observador (muestra el número de pantalla y el recorrido):
    http://localhost:8000/?dev=1

Cada pulsación se guarda en recorrido.csv (sin nombres), útil para el
paso 6 de la guía: dónde se detuvo cada persona y qué botón pulsó.
Todos los datos son ficticios.
"""
import argparse
import csv
import html
import os
import uuid
from datetime import datetime
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qs, urlparse

LOG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "recorrido.csv")

# Datos ficticios para la pantalla de consulta (pantalla 13)
SOLICITUD_VALIDA = "SOL-0065"

# ---------------------------------------------------------------------------
# Pantallas. Cada botón: (texto, pantalla destino, estilo)
# Los textos y los enlaces siguen el PowerPoint original.
# ---------------------------------------------------------------------------
SCREENS = {
    1: dict(tag="INICIO", title="Actualizar domicilio", icon="",
            text="Reserva tu turno para el trámite presencial. ¿Cómo está tu conexión en este momento?",
            buttons=[("Tengo buena conexión", 2, "primary"),
                     ("Tengo conexión intermitente<br><small>Señal inestable</small>", 5, "secondary")]),
    2: dict(tag="HORARIO", title="Elige tu horario", icon="",
            text="Selecciona un horario disponible para la agencia Guayaquil centro.",
            buttons=[("Martes 9:00", 3, "primary"),
                     ("Qué datos guardamos", 15, "link")]),
    3: dict(tag="CONFIRMACIÓN", title="Revisa y confirma", icon="",
            text="Agencia del centro, martes 9:00. Al confirmar recibirás un código para presentar el día del trámite.",
            buttons=[("Confirmar", 4, "primary"), ("Cambiar horario", 2, "secondary")]),
    4: dict(tag="TURNO RESERVADO", title="Tu código de turno", icon="✓", kind="ok",
            text="<b>TURNO-0014</b>. Presenta este código el día del trámite.",
            buttons=[("Volver al inicio", 1, "primary")]),
    5: dict(tag="HORARIO", title="Elige tu horario", icon="",
            text="Selecciona un horario disponible para la agencia del centro.",
            buttons=[("Martes 9:00", 6, "primary"),
                     ("Qué datos guardamos", 15, "link")]),
    6: dict(tag="CONFIRMACIÓN", title="Revisa y confirma", icon="",
            text="Agencia Guayaquil-centro, martes 9:00. Al confirmar recibirás un código para presentar el día del trámite.",
            buttons=[("Confirmar", 7, "primary"), ("Cambiar horario", 5, "secondary")]),
    7: dict(tag="SIN CONEXIÓN", title="Se perdió la conexión", icon="!", kind="warn",
            text="No sabemos si tu solicitud llegó. Cuando recuperes la señal podrás revisar su estado.",
            buttons=[("Volver a conectar", 8, "primary"), ("Cerrar la aplicación", 1, "secondary")]),
    8: dict(tag="CONEXIÓN RECUPERADA", title="Tu solicitud sigue guardada", icon="↻", kind="info",
            text="Guardamos tu horario y tus datos. Tu confirmación está pendiente: estamos verificando. "
                 "No pidas otro turno todavía.",
            buttons=[("Continuar mi solicitud", 9, "primary"), ("Verificar estado del turno", 13, "secondary")]),
    9: dict(tag="HORARIO RESERVADO", title="Tu horario sigue reservado", icon="",
            text="Tu horario está reservado hasta las 10:30. Confirma antes de esa hora para conservarlo.",
            buttons=[("Confirmar", 11, "primary"), ("Elegir otro horario", 10, "secondary")]),
    10: dict(tag="HORARIOS CERCANOS", title="Elige otro horario", icon="",
             text="Conservamos tus datos. Estos horarios están disponibles ahora.",
             buttons=[("Martes 9:30", 9, "primary"), ("Martes 10:00", 9, "primary")]),
    11: dict(tag="ENVIANDO", title="Procesando tu solicitud…", icon="⏳", kind="info",
             text="Espera unos segundos. El botón de confirmar está bloqueado para evitar un turno duplicado.",
             buttons=[("Esperar", 4, "primary"), ("Pulsar Confirmar otra vez", 12, "secondary")]),
    12: dict(tag="SOLICITUD REPETIDA", title="Ya tienes un turno activo", icon="i", kind="info",
             text="Esta solicitud ya tiene un turno. No creamos otro.",
             buttons=[("Ver mi turno", 4, "primary")]),
    13: dict(tag="CONSULTA", title="Consulta tu turno", icon="", form=True,
             text="Ingresa tu cédula y tu número de solicitud para ver el código de tu turno.",
             buttons=[("Usar otro número de solicitud", 14, "secondary")]),
    14: dict(tag="SIN RESULTADOS", title="No encontramos tu turno", icon="?", kind="warn",
             text="Revisa tu cédula y tu número de solicitud. Si el problema continúa, acude a la agencia.",
             buttons=[("Intentar de nuevo", 13, "primary"), ("Volver al inicio", 1, "secondary")]),
    15: dict(tag="TUS DATOS", title="Qué datos guardamos y por qué", icon="",
             text="Guardamos tu horario, tu número de solicitud y el estado de tu turno para que puedas "
                  "retomar o recuperar tu código. Solo tú y el personal autorizado del municipio pueden "
                  "consultarlos. Se piden cédula y número de solicitud, y los datos se conservan por tiempo limitado.",
             buttons=[("Entendido", 1, "primary")]),
}

CSS = """
*{box-sizing:border-box}
body{margin:0;background:#e9ebef;font-family:system-ui,-apple-system,'Segoe UI',Arial,sans-serif;
     display:flex;flex-direction:column;align-items:center;padding:16px}
.meta{font-size:12px;color:#5a6270;margin-bottom:10px;text-align:center}
.phone{width:100%;max-width:380px;min-height:640px;background:#fff;border-radius:34px;
       border:10px solid #1f2937;box-shadow:0 10px 30px rgba(0,0,0,.25);overflow:hidden;
       display:flex;flex-direction:column}
.status{display:flex;justify-content:space-between;padding:10px 22px 4px;font-size:12px;font-weight:600;color:#1f2937}
.bar{background:#7b2d3b;color:#fff;padding:12px 20px;font-weight:700;font-size:15px}
.body{padding:26px 22px;flex:1;display:flex;flex-direction:column}
.tag{font-size:11px;letter-spacing:.08em;font-weight:700;color:#7b2d3b;margin-bottom:6px}
h1{font-size:22px;margin:0 0 10px;color:#1f2937}
p{font-size:15px;line-height:1.45;color:#374151;margin:0 0 22px}
.icon{width:58px;height:58px;border-radius:50%;display:flex;align-items:center;justify-content:center;
      font-size:28px;font-weight:700;margin-bottom:14px;color:#fff}
.ok{background:#2e7d4f}.warn{background:#c77700}.info{background:#2f5d8a}
.btns{margin-top:auto;display:flex;flex-direction:column;gap:10px}
a.btn,button.btn{display:block;text-align:center;text-decoration:none;font-size:16px;font-weight:600;
      padding:14px;border-radius:12px;border:2px solid #7b2d3b;cursor:pointer;font-family:inherit}
a.btn small{font-weight:400;opacity:.85}
.primary{background:#7b2d3b;color:#fff}
.secondary{background:#fff;color:#7b2d3b}
.link{border:none!important;background:none;color:#2f5d8a;text-decoration:underline!important;font-size:14px!important;padding:6px!important}
input{width:100%;padding:13px;border:2px solid #cbd1da;border-radius:10px;font-size:16px;margin-bottom:12px;font-family:inherit}
label{font-size:13px;font-weight:600;color:#374151;display:block;margin-bottom:4px}
.hint{font-size:12px;color:#6b7280;margin:-4px 0 14px}
.dev{margin-top:14px;font-size:12px;color:#374151;max-width:380px;word-break:break-word}
.dev b{color:#7b2d3b}
"""


def render(n, dev=False, trail=None):
    s = SCREENS[n]
    icon = f'<div class="icon {s.get("kind","info")}">{s["icon"]}</div>' if s["icon"] else ""
    btns = []
    for label, dest, style in s["buttons"]:
        btns.append(f'<a class="btn {style}" href="/go?from={n}&to={dest}&b={html.escape(label.split("<")[0])}'
                    f'{"&dev=1" if dev else ""}">{label}</a>')
    form = ""
    if s.get("form"):
        form = f"""<form method="get" action="/consultar">
          <label>Cédula</label><input name="cedula" inputmode="numeric" autocomplete="off">
          <label>Número de solicitud</label><input name="solicitud" autocomplete="off">
          <p class="hint">Datos ficticios de prueba: cédula 0998877665 y solicitud {SOLICITUD_VALIDA}</p>
          {'<input type="hidden" name="dev" value="1">' if dev else ''}
          <button class="btn primary" type="submit">Consultar</button></form>"""
    devbox = ""
    if dev:
        devbox = (f'<div class="dev">Pantalla <b>{n}</b> de 15 · recorrido: '
                  f'{" → ".join(str(x) for x in (trail or []))}</div>')
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Turnos municipales · Prototipo Grupo 4</title><style>{CSS}</style></head><body>
<div class="meta">Prototipo navegable · Grupo 4 · Servicio municipal de turnos</div>
<div class="phone"><div class="status"><span>6:00 AM</span><span>●●●</span></div>
<div class="bar">Turnos municipales</div>
<div class="body"><div class="tag">{s["tag"]}</div>{icon}<h1>{s["title"]}</h1>
<p>{s["text"]}</p>{form}<div class="btns">{"".join(btns)}</div></div></div>{devbox}</body></html>"""


def log(sid, origen, destino, accion):
    nuevo = not os.path.exists(LOG)
    with open(LOG, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if nuevo:
            w.writerow(["fecha_hora", "sesion", "pantalla_origen", "accion", "pantalla_destino"])
        w.writerow([datetime.now().isoformat(timespec="seconds"), sid, origen, accion, destino])


def read_trail(sid):
    if not os.path.exists(LOG):
        return []
    with open(LOG, encoding="utf-8") as f:
        rows = [r for r in csv.DictReader(f) if r["sesion"] == sid]
    if not rows:
        return [1]
    return [int(rows[0]["pantalla_origen"])] + [int(r["pantalla_destino"]) for r in rows]


class Handler(BaseHTTPRequestHandler):
    def _sid(self):
        c = SimpleCookie(self.headers.get("Cookie", ""))
        if "sid" in c:
            return c["sid"].value, False
        return uuid.uuid4().hex[:8], True

    def _send(self, body, sid, set_cookie, code=200):
        data = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        if set_cookie:
            self.send_header("Set-Cookie", f"sid={sid}; Path=/")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _redirect(self, url, sid, set_cookie):
        self.send_response(302)
        self.send_header("Location", url)
        if set_cookie:
            self.send_header("Set-Cookie", f"sid={sid}; Path=/")
        self.end_headers()

    def do_GET(self):
        u = urlparse(self.path)
        q = {k: v[0] for k, v in parse_qs(u.query).items()}
        dev = q.get("dev") == "1"
        sid, nuevo = self._sid()

        if u.path == "/go":
            o, d = int(q.get("from", 1)), int(q.get("to", 1))
            if d not in SCREENS:
                d = 1
            log(sid, o, d, q.get("b", ""))
            return self._redirect(f"/?s={d}" + ("&dev=1" if dev else ""), sid, nuevo)

        if u.path == "/consultar":
            ced, sol = q.get("cedula", "").strip(), q.get("solicitud", "").strip().upper()
            ok = ced.isdigit() and len(ced) == 10 and sol == SOLICITUD_VALIDA
            d = 4 if ok else 14
            log(sid, 13, d, "Consultar (válido)" if ok else "Consultar (sin resultados)")
            return self._redirect(f"/?s={d}" + ("&dev=1" if dev else ""), sid, nuevo)

        if u.path == "/":
            n = int(q.get("s", 1)) if q.get("s", "1").isdigit() else 1
            if n not in SCREENS:
                n = 1
            return self._send(render(n, dev, read_trail(sid) if dev else None), sid, nuevo)

        self._send("No encontrado", sid, nuevo, 404)

    def log_message(self, *a):
        pass


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    # En Render (u otro hosting) la variable PORT indica el puerto y hay que escuchar en 0.0.0.0
    en_nube = "PORT" in os.environ
    ap.add_argument("--host", default="0.0.0.0" if en_nube else "127.0.0.1")
    ap.add_argument("--port", type=int, default=int(os.environ.get("PORT", 8000)))
    a = ap.parse_args()
    print(f"Prototipo en http://{a.host if a.host != '0.0.0.0' else 'localhost'}:{a.port}  (Ctrl+C para salir)")
    HTTPServer((a.host, a.port), Handler).serve_forever()

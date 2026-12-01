"""
verificar_workiva_GUI.py
Verificador de Sumas - EE.FF. Workiva
Interfaz grafica con tkinter — colores corporativos CGE
"""
import base64, io, json, math, os, re, shutil, ssl, struct, sys, time, urllib.request, urllib.error, wave, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from collections import defaultdict
import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import threading
# Los scripts embebidos mas abajo (en base64) son texto para PyInstaller: no ve
# sus 'import'. Lo que ellos usan de la biblioteca estandar se importa aqui
# para que siempre quede dentro del .exe, sin depender de que alguna otra
# libreria lo arrastre por casualidad.
import argparse, asyncio, contextlib, csv, datetime, difflib, importlib.util  # noqa: F401
import logging, typing, unicodedata, urllib.parse, warnings                   # noqa: F401

# Import a nivel de modulo (no dentro de la funcion) para que PyInstaller lo
# detecte en el analisis estatico y lo empaquete en el .exe.
try:
    import winsound
except Exception:
    winsound = None

# ── CREDENCIALES ──────────────────────────────────────────────────────────────
CLIENT_ID     = "db2c551e-e18a-417e-8e52-d182716b8ef2"
CLIENT_SECRET = "wk_secret:oa2c:DzlUCmBQDv6raPxG09me"
WORKSPACE_ID  = "w_34913aadaa38420eabd7e4d341b78a1a"
AUDITOR_NAME  = "Especialistas EE.FF."

# ── Registro de uso (telemetria interna) ──────────────────────────────────────
# Cada vez que se usa un modulo, el Auditor manda una fila a un flujo de Power
# Automate que la escribe en un Excel (Registro_Auditor.xlsx en el OneDrive de
# Emerson). Es SOLO estadistica de uso: quien uso que modulo, cuando y si
# termino bien. Va en segundo plano y a prueba de fallos: si no hay internet o
# la red lo bloquea, no pasa nada y el Auditor sigue igual. La URL es la "llave"
# del flujo; va en base64 para no dejarla en texto plano a la vista (no es
# seguridad real). El registro de uso debe estar informado a las personas.
AUDITOR_VERSION = "2026.12"
_REG_URL_B64 = (
    "aHR0cHM6Ly9kZWZhdWx0MGE1MjA0ODY2MjExNGMzNGJmNDg4NWE1NjNlYzc3LjlhLmVudmlyb25t"
    "ZW50LmFwaS5wb3dlcnBsYXRmb3JtLmNvbTo0NDMvcG93ZXJhdXRvbWF0ZS9hdXRvbWF0aW9ucy9k"
    "aXJlY3QvY3UvMzAvd29ya2Zsb3dzL2U1ZTY5ODBkNDQ4MDQ0MmI4ZTRmMWQwZWRjZjZhNTYzL3Ry"
    "aWdnZXJzL21hbnVhbC9wYXRocy9pbnZva2U/YXBpLXZlcnNpb249MSZzcD0lMkZ0cmlnZ2VycyUy"
    "Rm1hbnVhbCUyRnJ1biZzdj0xLjAmc2lnPUVaY3FraHphUlJzZmJZSDBESTdVTzVxVnJWWjRVanJR"
    "ZUl3TXZNaTNNUlE="
)
# Flujo de LIMPIEZA (solo lo usa el boton "Limpiar registros" del Monitoreo):
# recibe {"meses": N} y corre el Office Script "LimpiarRegistro" en el mismo
# Excel EN LA NUBE (0 = borrar todo). La limpieza no se hace desde este
# programa: reescribir el archivo local chocaba con OneDrive y rompia el
# flujo del registro. Vacio = el boton avisa que falta configurarlo.
_LIMPIAR_URL_B64 = (
    "aHR0cHM6Ly9kZWZhdWx0MGE1MjA0ODY2MjExNGMzNGJmNDg4NWE1NjNlYzc3LjlhLmVudmlyb25t"
    "ZW50LmFwaS5wb3dlcnBsYXRmb3JtLmNvbTo0NDMvcG93ZXJhdXRvbWF0ZS9hdXRvbWF0aW9ucy9k"
    "aXJlY3QvY3UvMTMvd29ya2Zsb3dzLzEyZGNhZGRhZDkyOTRmMWI4ZTVhZjIyZDdhZWI0OWRiL3Ry"
    "aWdnZXJzL21hbnVhbC9wYXRocy9pbnZva2U/YXBpLXZlcnNpb249MSZzcD0lMkZ0cmlnZ2VycyUy"
    "Rm1hbnVhbCUyRnJ1biZzdj0xLjAmc2lnPTJiZHg2eVg4LXpkYmlwbmtpRkI4QkNna1QyeU1wWkYx"
    "S09oazdRSGRPbXM="
)

TOKEN_URL  = "https://api.app.wdesk.com/iam/v1/oauth2/token"
WDESK_BASE = "https://api.app.wdesk.com"
UMBRAL     = 1000

MESES = {
    "1":"01","01":"01","enero":"01","2":"02","02":"02","febrero":"02",
    "3":"03","03":"03","marzo":"03","4":"04","04":"04","abril":"04",
    "5":"05","05":"05","mayo":"05","6":"06","06":"06","junio":"06",
    "7":"07","07":"07","julio":"07","8":"08","08":"08","agosto":"08",
    "9":"09","09":"09","septiembre":"09","10":"10","octubre":"10",
    "11":"11","noviembre":"11","12":"12","diciembre":"12",
}


# ── LOGO CGE (base64 PNG, ya escalado a 90x45) ───────────────────────────────────────────────────
LOGO_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAFoAAAAtCAIAAACh7essAAAM8UlEQVR42u2aeXxUVZbHz7n3LVWVVFUWQgIkgCCbgQAiiZAgn0Fp"
    "lw8OLoCtIEq30Di27cIgznRr292fbj4yTTtIgwu0gLaswyKtgoFWlGYNBMLehIAQliSQpSpJpd57994zf7wkRgaZpA0z/9T9qz7v"
    "885dvvfcc3/nvEIiglhraiyGIIYjhiOGI4YjhiOGI4bj/6hp378LIlCKiAgREYEAiAgIGEPG8DtMSCkiAkRsfoKIjH3z5DpNESlF"
    "QNA4IgERAQJjyFphfp2G30eVuqvinF2fFOffTNGl0PLJVU1Khd+9KqUIAL6LMgBISYjXe+FG4ZBSuSCqquu37yzds+/SqXOhUMgy"
    "dJ6a6s3ql3LH8K6DBqRd0+T8hdCOPecPHKkovVgbtYTPq/fICNw2OC03p2tSorflmy09gprQnzlbte1v5woPlZdeqotEHJ9P79rF"
    "PyQrdWRet+4ZCS6U6xBvfxzueBfKaufO37Vy7YlLpSEQBAyBIRCAVACAASNvaJcZz+aMvbe3UoQIiLj/0MU/zC/4JL8kVFEPigAB"
    "Gt0dQGNp6f5xY/u+8Ex2j26JLX1QStI0BgB7Cy/Mnb/n062n6y43ADWNqAgUAaI/xTvmBzfPfC5ncFYnRYStOnnfG4fLYuWGoy/M"
    "3FJ2Ngx+QzM1zhERgACw0asdR1FUQNia+cs75rx2J5F6dfZXr8/d49Tb4Dd0g3OGzfNVRFKSsATU2x06+38+K3fa5MGmoRE1gvi6"
    "tOZ3v9/x3p8Py3oH/KZuMM4QmkckkIocW0Ktrcfrv3gp99WX8ogQANpEpM04XDf+jwW7X5qxBXy67tXcAKHqbbAlAAABcASfbng1"
    "slVCwNy8bnxm346PTd2w7s9HWIrPdXjHURCxwVGN6zE4i9M1nTu2pMuRjj0T8tc/OrB/KgCcvxSe//a+d5cW1ZTXYtDrcnccBfU2"
    "CNV0JTCIM3SdAYAUSl2JTJw6+P2FY4gYY23wkbbhcP1i6aqiKZM3aIk+QgBEWWcBw6FDO9+enZ6eFt8QFUeOX962/dyVC2GQ8MEH"
    "YydNyJr49Mbl7xaanfyOUIgga6J60ByWnT4wMyUhYFRUNhQUXio8UAZ10dSbEp/9yW0vPpPj9ehlFbULFu1/670DlaVhCHg0k0uh"
    "GEdZE9UC5ojh6UOyUpMSvFXV1r6iSzt2nXdCUQh6GIKmcfti+JlZeX+cPbpNcaQNOJQiRDxzrior972oJUFjgCBrrCHZnV//zag7"
    "R3Rv+XJ5Rd1v5+7YdaCsIP+JZSsOPjn5IyM13nEkZyhC0fGP9H/1peH9+6W2NMn/4tTOXaXPTs9JTvJVhxrmv1Pw1uIDZV+HIGDo"
    "pialIgLGUIash8b1++WsvKzMb5kfPFw2Z96utRtPCkRA4Iw51Q0bN/zw/rt7tZ5IG3C4nf7ouU+XvLVPT/EpIllj3X3fzes+eMjn"
    "NYhAKgUEAICI7vChcJQxysxbcv5siHk0AJDh6K9eG/nqzDtcvsoNogCI4B6i+og1762CBYsLL5ZUg9/UPY0gAMD1i5dfzp396ijX"
    "XCpSkjhHN74cO1Ex5pE1X5fWosEZA2gQmQNT9+Y/oescELAdcbgyqbyirtfti+pqba4xGRVduwYPbp+SEPAKodwJtXzfEWTobMXa"
    "I49NXK8le4FAVDc8MmnAykUPCKGQIWdIBEo13qk14ejiZQfnv7vv3MkqiNN1ry4lNU+PcyZqovfc33vTqgmNgBA0zgBAkfpsa8nC"
    "Px3YtPWMBGAaMsaUIlVngy2++mrKiNu7SkW8FWKktapUKtI4bt9zvrasTkvwIgJFnBk/y04IeB2hdO1qJYaIjBERfPrXMwiAAFIo"
    "M2j+5t9GEIHLwnU3zlmkwVn6YdEfFu4tOXoFfLrewacUieYw2XRUmcl/NStXSpKSDIMDQE0ounr9sUXLivbtuwhSsYCpa8yxlapp"
    "AA+/666bnn86Oy8ng6hVLNoi0gkA4NjJKhTEEBxHaYme0SO7XWckzhginCiuJJ0hgoo4g0Zk9OqR7OprAOAcLVt8sOLw3AV7ThRV"
    "gFfXO/jcW4MUYYtuGUPZ4Nzcp8OgAR05R855yZmqJcsPvb/iSOmpSjA0LWBqHKMRoaojniTP/Y/2f276bbk5GQBw/OSVvr2Sb0jO"
    "Ul3T4KYKJFUg0dcx2fddlxgRIIKQKhS2wA1jQnXLCLp5CmMgpfxw9ZHfzy84XHgJTK0RhFBUY2HA8Pn0hogDTUQQABzVJS3O0PW/"
    "7S5dtPTAuo+L6yrqId4wUuIBwK6zRcRJTvc/Pm3ItCcH9uudAgCr1x/73evbgx3jvtw4SSli7XhY3OY1eaOrMIxGRaRBJCXCN9rr"
    "W6fFdRA0DM31BWBYG7YQIVQb3by1ZM4buwoLLoKh6cleRBCCVCgKXu3hCZn/+rOhT72Yf/RgOY/T3SRFEYHBT58L/2D8yi35p8ES"
    "EDDNtDglyQ5ZYIvufTo89XjWlElZndMCALBs9eE33txdVFQOdfaYx7JuVEbbo3sCMCQCTeeRy5HCQ2VdOgWlAo1fg4a7IZ3S4o7u"
    "l0AAJt9/qIJIrV5/bNoTayEpoCX5GKIjJIUs8Gnjxt/ywk9zhmenXyqvLS6uRI9GilznIwI0eem5UOnJSuY39aApHGVVNgDAoCGd"
    "fjJl0KPjMoN+j6vuikuuPDllAzDmSfQ5kjK6+KFpMu1W73D7Gj60M/ebQioAAsQ33t6PCEB0zevJEUopundUD5BEAJpXrzhdtfjD"
    "Qz+eNCjvvj4QjipJdmUEbDFuQubOzZPWvP/w8Ox0AJjzx912lcU1JEQlSElyZTjTmRY0lSKrrF5GnDvv6rFu1biCL56cPmVI0O8R"
    "QlmW1HX25p/2I6GZ4BFCSYIRw7o0e2t74lCK+vVOGZaTDrU2APKgsS2/ZPa8HZrGEFEIJSW5WkAIRUSmwRnDlGQPeDSliBSxeGPm"
    "zz8/Xlz55V8mTZiUqQvn4Qm37Nj8+JplDw0bmmHbEgA++6JkwcL9PMEkRShUUpI3MdFEQW6ipwR5NJwybfC2TRO3fvTYg2P6MmS2"
    "LR1HcY6myVd/dOzdRQdYwBSOUpbokBG85596unG9nQ+LKwpfmTHs7s/PIICSxAOef//FtlCN9crMvDif0QIeAsCXO8+++XbBxk2n"
    "mEdzQwDqPBSyRo9dseztMauWjKusrE1O9jcbGQZ/f1XRv7yYLxEAUdOYXR7+9ZxRQPjTp/5ipAccWwIAU5Sbkz5yeLfmfXIvXccR"
    "b75T8PJr21DnBKRp3L4SeXrm8MQE7w1Rpc0ncOqMTxf/516js99xJAOUNdFeWSmTxmfm3Z6RmhIXCkd37r2w4ZPiHbvOgyUwYLr1"
    "GKLGmCujAogeGNN78qMDenZPiI8zQrVWYVHZ8jVHP//rGfDqjDNNY3Zl5Lbc9J2bHweAvHs/3Lv9nNHB5ziSFEA4OiC7yyMP9r11"
    "UFpS0FtVE9l/sHzNhuOH9l1CvwkMNI051dYtA1N350+O8+mIrc3i2obDLcM5QvzzxP/KX/d3PS3eTWRExIEGB0wNvRrZEiIO6JzF"
    "G+6eOLaEehs0Dgy1OJ0UEZEKWUCEQdM09WiDA7UWcMYDpitA7crITb0TP/94Yvf0RAK4cDF019jlfz98xUjxSkmAIOscsAQYHHQO"
    "tgRHgkfT4gylSNPQrrE6pvm++GTiLX06tjKI/oMJvqvWo5Yz/fnNy5YcAFPT4gw3iZZSSUmMocYZIEhFIiqgzvYleadPvXXUiG7P"
    "v7zl1KEKSPTqOnODkRCKFDGOmsYQUBE5loSQlX1HxsqlD9yUkdhcDbxYHp7444+2fXYa/Kbm1TgiIChJiggROUO3YOrYEmqimUPS"
    "Vi55oH+/1Dax+AfLPy4RAFix9vBv5+w6ergcFIDJQWON1TBHgiUBoXP3hB8+1G/6jwb36pkMAJVV9a/N3r5k+ZH6yxEwGBgaaIiI"
    "pAiEAluCUMnp/men3jrrxVyPoTUvxv2hlJr3TsG8hQVni6sAEIymEYFAENgSpAqmxk19YuArs0YE4s1W5intUBx0Tw1jaNvyk/zi"
    "jZtO7T9UfrG8viEqdB07d/QPGZhy3+ib7xnVI7Gp9gnQmOaeOlO1et3xLV+eOVFSXR2yhZCGzjskeTJ7J997Z4/xD/btlBr4n0qh"
    "eQ/CtdGPNxdv2nr68IkrZZcjUUsiQlLQ26dnwuiR3R4e269rerD1QqM9K+nfjthUVR2tb3AMnXVI8jUXfqVUiI1fGK4qrIdro1XV"
    "0aglvF49Jcnra7qb3BN3zeB31YihsGVZkjHw+03T0P5X8xuLo3mFbj521bwB4JrfTZQipYjxqzfPLX+0LKC2aUTX/Ht+asH2+vcP"
    "uQ7dKP9atTkt1Wzr78KremhRUWiHVWDsz1Cxb7QxHDEcMRwxHDEcMRwxHDEc/+/tvwGSgPtGV8DeIwAAAABJRU5ErkJggg=="
)
# ── SSL ───────────────────────────────────────────────────────────────────────
CTX = ssl.create_default_context()
CTX.check_hostname = False
CTX.verify_mode    = ssl.CERT_NONE

# ── HTTP ──────────────────────────────────────────────────────────────────────
def http(method, url, headers=None, body=None, timeout=60):
    data = json.dumps(body).encode() if body is not None else None
    h = {"Content-Type": "application/json",
         "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Python/3.13",
         **(headers or {})}
    req = urllib.request.Request(url, data=data, headers=h, method=method)
    last_err = None
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, context=CTX, timeout=timeout) as resp:
                raw = resp.read()
                return resp.status, json.loads(raw) if raw else {}
        except urllib.error.HTTPError as e:
            raw = e.read()
            return e.code, json.loads(raw) if raw else {}
        except Exception as e:
            last_err = e
            time.sleep(2 ** attempt)
    raise last_err

def http_bytes(url, headers=None, timeout=120):
    req = urllib.request.Request(url, headers=headers or {}, method="GET")
    last_err = None
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, context=CTX, timeout=timeout) as resp:
                return resp.read()
        except Exception as e:
            last_err = e
            time.sleep(2 ** attempt)
    raise last_err

# ── AUTH ──────────────────────────────────────────────────────────────────────
_token = None
_token_expiry = 0

def get_token():
    global _token, _token_expiry
    if _token and time.time() < _token_expiry:
        return _token
    status, data = http("POST", TOKEN_URL, body={
        "grant_type":    "client_credentials",
        "client_id":     CLIENT_ID,
        "client_secret": CLIENT_SECRET,
    })
    if status != 200:
        raise RuntimeError(f"Auth fallida: {status} {data}")
    _token = data["access_token"]
    _token_expiry = time.time() + data.get("expires_in", 3600) - 60
    return _token

def api_get(path, params=""):
    url = f"{WDESK_BASE}{path}{params}" if path.startswith("/") else path
    token = get_token()
    status, data = http("GET", url, headers={
        "Authorization": f"Bearer {token}",
        "X-Version": "2022-01-01",
    })
    if status not in (200,):
        raise RuntimeError(f"GET {path} -> {status}: {data}")
    return data

def api_post(path, body):
    last_err = None
    for attempt in range(4):
        token = get_token()
        req = urllib.request.Request(
            f"{WDESK_BASE}{path}",
            data=json.dumps(body).encode(),
            headers={"Authorization": f"Bearer {token}",
                     "Content-Type": "application/json",
                     "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Python/3.13",
                     "X-Version": "2022-01-01"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, context=CTX, timeout=60) as resp:
                return resp.status, {}, resp.getheader("Location", "")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}"), e.headers.get("Location", "")
        except Exception as e:
            last_err = e
            time.sleep(2 ** attempt)
    raise last_err

def api_put(path, body):
    last_err = None
    for attempt in range(4):
        token = get_token()
        req = urllib.request.Request(
            f"{WDESK_BASE}{path}",
            data=json.dumps(body).encode(),
            headers={"Authorization": f"Bearer {token}",
                     "Content-Type": "application/json",
                     "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Python/3.13",
                     "X-Version": "2022-01-01"},
            method="PUT",
        )
        try:
            with urllib.request.urlopen(req, context=CTX, timeout=90) as resp:
                return resp.status, {}, resp.getheader("Location", "")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}"), e.headers.get("Location", "")
        except Exception as e:
            last_err = e
            time.sleep(2 ** attempt)
    raise last_err

def poll_operation(location, max_tries=40, wait=3):
    token = get_token()
    for _ in range(max_tries):
        time.sleep(wait)
        status, data = http("GET", location, headers={
            "Authorization": f"Bearer {token}",
            "X-Version": "2022-01-01",
        })
        s = data.get("status", "")
        if s == "completed":
            return data
        if "fail" in s or "error" in s:
            raise RuntimeError(f"Operacion fallida: {data}")
    raise RuntimeError("Timeout esperando operacion")

# ── WORKIVA ───────────────────────────────────────────────────────────────────
def buscar_documentos(mes, anio, idioma):
    patron = f"EE.FF {mes}-{anio}"
    docs = []
    url = "/platform/v1/documents?$top=100"
    while url:
        data = api_get(url)
        for d in data.get("value", data.get("data", [])):
            nombre = d.get("name", "")
            if patron not in nombre:
                continue
            if idioma != "AMBOS":
                if f"({idioma})" not in nombre:
                    continue
            docs.append({"id": d["id"], "nombre": nombre})
        url = data.get("@nextLink") or data.get("nextLink") or None
    docs.sort(key=lambda x: x["nombre"])
    return docs

def buscar_spreadsheet_verif(ss_name, ss_cache):
    if ss_cache.exists():
        cached = ss_cache.read_text().strip()
        if cached:
            return cached
    url = "/platform/v1/spreadsheets?$top=100"
    while url:
        if url.startswith("/"):
            data = api_get(url)
        else:
            _, data = http("GET", url, headers={
                "Authorization": f"Bearer {get_token()}",
                "X-Version": "2022-01-01",
            })
        for ss in data.get("value", data.get("data", [])):
            if ss_name.lower() in ss.get("name", "").lower():
                sid = ss["id"]
                ss_cache.write_text(sid)
                return sid
        url = data.get("@nextLink") or data.get("nextLink") or None
    return None

def obtener_o_crear_hoja(ss_id, nombre_hoja):
    data = api_get(f"/platform/v1/spreadsheets/{ss_id}/sheets?$top=50")
    for s in data.get("value", data.get("data", [])):
        if s.get("name", "").lower() == nombre_hoja.lower():
            return s["id"], False
    status, resp, _ = api_post(f"/platform/v1/spreadsheets/{ss_id}/sheets", {"name": nombre_hoja})
    if status not in (200, 201, 202):
        raise RuntimeError(f"No se pudo crear hoja: {status}")
    sid = resp.get("id") or resp.get("data", {}).get("id")
    return sid, True

def put_range(ss_id, sheet_id, rango, values):
    status, _, location = api_put(
        f"/platform/v1/spreadsheets/{ss_id}/sheets/{sheet_id}/values/{rango}",
        {"values": values}
    )
    if status == 202 and location:
        poll_operation(location, wait=2)

def exportar_docx(doc, docx_dir):
    nombre = re.sub(r'[\\/:*?"<>|]', "-", doc["nombre"]) + ".docx"
    ruta = docx_dir / nombre
    if ruta.exists():
        return ruta
    status, _, location = api_post(f"/platform/v1/documents/{doc['id']}/export", {"format": "docx"})
    if status != 202:
        raise RuntimeError(f"Export fallo: {status}")
    data = poll_operation(location, max_tries=40, wait=3)
    url  = data.get("resourceUrl", "")
    content = http_bytes(url, headers={"Authorization": f"Bearer {get_token()}"})
    ruta.write_bytes(content)
    return ruta

# ── PARSEAR DOCX ──────────────────────────────────────────────────────────────
WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def _wtag(name):
    return f"{{{WNS}}}{name}"

def get_cell_text(tc):
    return "".join(t.text for t in tc.iter(_wtag("t")) if t.text).strip()

def _fill_color(el):
    shd = el.find(_wtag("shd"))
    if shd is None:
        return None
    fill = shd.get(_wtag("fill")) or shd.get("fill") or ""
    return fill.upper() if fill and fill.upper() not in ("AUTO", "", "FFFFFF") else None

def _is_dark(hex_color):
    if not hex_color or len(hex_color) < 6:
        return False
    try:
        r, g, b = int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)
        return (r * 299 + g * 587 + b * 114) / 1000 < 128
    except Exception:
        return False

def _row_is_blue(tr):
    trPr = tr.find(_wtag("trPr"))
    if trPr is not None:
        c = _fill_color(trPr)
        if c and _is_dark(c):
            return True
    tcs = tr.findall(_wtag("tc"))
    dark = sum(1 for tc in tcs
               for tcPr in [tc.find(_wtag("tcPr"))]
               if tcPr is not None and _is_dark(_fill_color(tcPr) or ""))
    if tcs and dark / len(tcs) >= 0.5:
        return True
    runs = tr.findall(f".//{_wtag('rPr')}")
    white = sum(1 for rPr in runs
                for color in [rPr.find(_wtag("color"))]
                if color is not None and (color.get(_wtag("val")) or "").upper() == "FFFFFF")
    if runs and white / len(runs) >= 0.6:
        return True
    return False


def es_titulo_seccion(texto):
    if len(texto) < 10:
        return False
    if re.match(r"^Movimiento al\b", texto, re.I):
        return False
    if re.match(r"^\d{2}-\d{2}-\d{4}", texto):
        return False
    return True

def extraer_cuerpo_docx(ruta):
    elementos = []
    with zipfile.ZipFile(ruta) as z:
        with z.open("word/document.xml") as f:
            tree = ET.parse(f)
    body = tree.getroot().find(_wtag("body"))
    if body is None:
        return elementos
    for child in list(body):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == "p":
            texto = "".join(t.text for t in child.iter(_wtag("t")) if t.text).strip()
            if texto:
                elementos.append({"tipo": "parrafo", "texto": texto})
        elif tag == "tbl":
            filas = []
            for tr in child.findall(_wtag("tr")):
                celdas = []
                for tc in tr.findall(_wtag("tc")):
                    text = get_cell_text(tc)
                    tcPr = tc.find(_wtag("tcPr"))
                    span = 1
                    if tcPr is not None:
                        gs = tcPr.find(_wtag("gridSpan"))
                        if gs is not None:
                            try:
                                span = int(gs.get(_wtag("val")) or gs.get("val") or 1)
                            except (ValueError, TypeError):
                                span = 1
                    celdas.append(text)
                    for _ in range(span - 1):
                        celdas.append("")
                filas.append({"cells": celdas, "blue": _row_is_blue(tr)})
            if filas:
                elementos.append({"tipo": "tabla", "filas": filas})
    return elementos

# ── LOGICA DE VERIFICACION ────────────────────────────────────────────────────
KW = re.compile(
    r'(total|totales|subtotal|sub-total|saldo\s+final|saldos?\s+al|'
    r'patrimonio\s+(total|al\s+final)|ganancia\s+bruta|'
    r'ganancia\s*\(p[eé]rdida\)\s*(bruta|antes|del|\b)|'
    r'resultado\s+integral\s+total|incremento\s*\(disminuci[oó]n\)|'
    # English equivalents
    r'net\s+cash\s+(flows?|generated|used)|'
    r'gross\s+profit|profit\s*(before|after|for)|'
    r'total\s+comprehensive\s+income|'
    r'net\s+(increase|decrease)\s+in\s+cash|'
    r'equity\s+(total|at\s+end)|increase\s*\(decrease\))', re.I)

KW_FLAG = re.compile(
    r'(\b(total(?:es)?|sub-?total)\b|saldo\s+(final|al\b)|total\s+d[eo]l?\b|patrimonio\s+total|'
    # English equivalents
    r'net\s+cash\s+(flows?|generated|used)|'
    r'net\s+(increase|decrease)\s+in\s+cash|'
    r'total\s+equity)', re.I)

BAL    = re.compile(r'(saldo\b|patrimonio\s+al\b)', re.I)
TOTMOV = re.compile(r'(total.*(increment|movimiento|disminuci|cambios|'
                    r'resultado\s+integral|del\s+per[ií]odo|patrimonio)'
                    r'|^cambios[,\s]+total)', re.I)
REF_NOTA = re.compile(r'\((nota|note)\s+\d+[\.\d]*\)', re.I)

# Filas cuyo total NO es una suma lineal de lo inmediatamente anterior:
# ratios/conteos por accion, o reconciliaciones (EBITDA) que combinan
# lineas separadas por varios subtotales intermedios. Verificarlas como
# si fueran un bloque-suma simple genera falsos hallazgos.
NOLINEAL = re.compile(
    r'(ebitda|'
    r'n[uú]mero\s+de\s+acciones|number\s+of\s+shares|'
    r'promedio\s+ponderado|weighted\s+average|'
    r'por\s+acci[oó]n|per\s+share)', re.I)

def parse_num(s):
    if s is None:
        return None
    t = s.strip().replace('\n', '').replace(' ', '')
    if t in ('', '-', '—', '–'):
        return None
    # El % se quita ANTES de mirar el parentesis: en los cuadros de
    # conciliacion los negativos vienen como "(2,6)%", con el simbolo
    # FUERA del parentesis. Buscando el parentesis primero, esos valores
    # no calzaban con ningun patron y se leian como None, o sea la fila
    # quedaba invisible y descuadraba la suma de todo el bloque.
    es_pct = '%' in t
    t = t.replace('%', '')
    if t in ('', '-', '—', '–'):
        return None
    neg = False
    if t.startswith('(') and t.endswith(')'):
        neg = True; t = t[1:-1]
    if t.startswith('-'):
        neg = True; t = t[1:]
    if es_pct:
        # En un porcentaje la coma (o el punto) es separador DECIMAL, no de
        # miles: "816,1 %" es 816,1 y no 8161. Se normaliza siempre a dos
        # decimales (x100) para que "27 %", "27,0 %" y "27,05 %" queden en
        # la misma escala y se puedan sumar entre si. Se mantiene entero a
        # proposito: comparar sumas con float da falsos hallazgos por
        # precision (823,1 - 2,6 - 4,4 no da exactamente 816,1 en float).
        m = re.fullmatch(r'(\d+)(?:[.,](\d{1,2}))?', t)
        if not m:
            return None
        v = int(m.group(1)) * 100 + int(((m.group(2) or '') + '00')[:2])
        return -v if neg else v
    # Separador de miles: coma (ENG) o punto (ESP) — ambos se eliminan
    t = t.replace(',', '')
    core = t.replace('.', '')
    if not re.fullmatch(r'\d+', core):
        return None
    v = int(core)
    return -v if neg else v

def cell(r, j):
    return r['cells'][j] if j < len(r['cells']) else ''

def _row_label(r):
    for c in r.get('cells', []):
        t = c.strip()
        if t:
            return t
    return ''

def amount_cols(rows):
    ncol = max((len(r['cells']) for r in rows), default=0)
    htxt = [''] * ncol
    for r in rows:
        if not r['blue']:
            break
        for j, c in enumerate(r['cells']):
            if j < ncol:
                htxt[j] += ' ' + c.lower()

    def colvals(j):
        return [r['cells'][j].strip() for r in rows
                if j < len(r['cells']) and parse_num(r['cells'][j]) is not None]

    numeric = [j for j in range(1, ncol) if colvals(j)]
    note_col = None
    blob = ' '.join(htxt).lower()
    weak_header = not (('m$' in blob) or bool(re.search(r'\d{2}-\d{2}-\d{4}', blob)))
    if numeric and weak_header:
        jL = numeric[0]
        vs = colvals(jL)
        small_nonzero = (vs
                         and all(re.fullmatch(r'\d{1,2}', v) for v in vs)
                         and any(parse_num(v) != 0 for v in vs))
        big_right = any(
            any(len(re.sub(r'\D', '', x)) > 2 for x in colvals(jr))
            for jr in numeric[1:]
        )
        if small_nonzero and big_right:
            note_col = jL
    cols = [j for j in numeric if j != note_col and 'nota' not in htxt[j]]
    return cols, htxt

def colhdr(htxt, j):
    h = re.sub(r'\s+', ' ', htxt[j]).strip() if j < len(htxt) else ''
    return h[:40] if h else f'col{j}'

def is_movement_table(rows, cols):
    nbal = sum(1 for r in rows
               if BAL.search(_row_label(r))
               and any(parse_num(cell(r, j)) is not None for j in cols))
    ntot = sum(1 for r in rows if TOTMOV.search(_row_label(r)))
    return nbal >= 1 and (nbal >= 2 or ntot >= 1)

def verify(rows, cols):
    contrast = any(
        (not r['blue']) and any(parse_num(cell(r, j)) is not None for j in cols)
        for r in rows
    )

    def numeric(r):
        return any(parse_num(cell(r, j)) is not None for j in cols)

    def is_ckpt(r):
        if not numeric(r):
            return False
        lab = _row_label(r)
        if REF_NOTA.search(lab):
            return False
        if KW.search(lab):
            return True
        if r['blue'] and contrast:
            return True
        return False

    def klass_of(r):
        lab = _row_label(r)
        if NOLINEAL.search(lab):
            return 'none'  # no es suma lineal: se ignora, ni suma ni se verifica
        if is_ckpt(r):
            return 'ckpt'
        return 'add' if numeric(r) else 'none'

    klass = [klass_of(r) for r in rows]
    res = []
    for j in cols:
        fwd = {}
        fwd_sub = {}
        for i in range(len(rows)):
            if klass[i] != 'ckpt':
                continue
            s_all = None
            s_sub = None
            for k in range(i + 1, len(rows)):
                if klass[k] == 'ckpt':
                    break
                if klass[k] == 'add':
                    v = parse_num(cell(rows[k], j))
                    if v is not None:
                        s_all = (s_all or 0) + v
                    lab_k = rows[k]['cells'][0] if rows[k]['cells'] else ''
                    is_sub = bool(re.match(r'^[\-•–]\s', lab_k)
                                  or re.match(r'^\s{2,}', lab_k))
                    if is_sub and v is not None:
                        s_sub = (s_sub or 0) + v
                    elif not is_sub and s_sub is not None:
                        break
            fwd[i] = s_all
            fwd_sub[i] = s_sub

        stack_ok = {}
        units = []
        for i in range(len(rows)):
            if klass[i] == 'add':
                v = parse_num(cell(rows[i], j))
                if v is not None:
                    units.append(v)
            elif klass[i] == 'ckpt':
                P = parse_num(cell(rows[i], j))
                if P is None:
                    continue
                acc = 0
                found = None
                for k in range(1, len(units) + 1):
                    acc += units[-k]
                    if acc == P:
                        found = k
                        break
                if found is not None:
                    units[-found:] = [P]
                    stack_ok[i] = True
                else:
                    units.append(P)
                    stack_ok[i] = False

        prev = None
        block = []
        cum = 0
        subs = []
        for i, r in enumerate(rows):
            v = parse_num(cell(r, j))
            if klass[i] == 'ckpt':
                if v is None:
                    block = []
                    continue
                P = v
                cands = {}
                if block:
                    cands['A_bloque'] = sum(block)
                if fwd.get(i) is not None:
                    cands['F_bloque_abajo'] = fwd[i]
                if fwd_sub.get(i) is not None:
                    cands['G_subitem'] = fwd_sub[i]
                if prev is not None and block:
                    # Solo tiene sentido si hay detalle real entre el ckpt
                    # anterior y este; si block esta vacio, esto degenera en
                    # "prev" a secas — comparar contra una fila anterior sin
                    # relacion (ej. filas consecutivas "operating/investing/
                    # financing" sin detalle entre medio) da falsos positivos.
                    cands['B_acumulativo'] = prev + sum(block)
                cands['E_acum_total'] = cum
                if len(subs) >= 2:
                    # Con un solo subtotal previo, "sum(subs)" es literalmente
                    # ese mismo valor — comparar contra el ckpt anterior sin
                    # relacion (filas consecutivas sin detalle entre medio,
                    # ej. operating/investing/financing) da falsos positivos.
                    cands['C_subtotales'] = sum(subs)
                if stack_ok.get(i):
                    cands['S_jerarquia'] = P
                if not block and prev is not None and len(subs) >= 2:
                    for s in subs[:-1]:
                        if s + prev == P:
                            cands['D_seccion_anterior'] = P
                            break
                avail = {n: c for n, c in cands.items() if c is not None}
                lab = _row_label(r)
                difs = {n: (P - c) for n, c in avail.items()}
                best = min(difs, key=lambda n: abs(difs[n])) if difs else None
                if best is not None and difs[best] == 0:
                    res.append({'col': j, 'label': lab, 'printed': P, 'dif': 0,
                                'metodo': best, 'clase': 'check'})
                    if best in ('E_acum_total', 'C_subtotales'):
                        cum = 0
                        subs = [P]
                elif (KW_FLAG.search(lab) or (r['blue'] and 'A_bloque' in cands)) and best is not None:
                    # Para filas azules con detalle arriba, usar siempre A_bloque
                    # (evita que otro candidato coincidente enmascare un error real)
                    if r['blue'] and 'A_bloque' in cands and not KW_FLAG.search(lab):
                        best = 'A_bloque'
                    bd = difs[best]
                    if best == 'E_acum_total' and cum == 0:
                        res.append({'col': j, 'label': lab, 'printed': P,
                                    'dif': None, 'clase': 'linea'})
                    elif best == 'C_subtotales' and not subs:
                        res.append({'col': j, 'label': lab, 'printed': P,
                                    'dif': None, 'clase': 'linea'})
                    elif P == 0 and abs(bd) > 1000:
                        res.append({'col': j, 'label': lab, 'printed': P,
                                    'dif': None, 'clase': 'linea'})
                    elif P != 0 and abs(bd) > abs(P):
                        res.append({'col': j, 'label': lab, 'printed': P,
                                    'dif': None, 'clase': 'linea'})
                    else:
                        res.append({'col': j, 'label': lab, 'printed': P,
                                    'dif': bd, 'metodo': best, 'clase': 'check'})
                else:
                    res.append({'col': j, 'label': lab, 'printed': P,
                                'dif': None, 'clase': 'linea'})
                prev = P
                subs.append(P)
                block = []
            elif klass[i] == 'add':
                if v is not None:
                    block.append(v)
                    cum += v
    return res

def verify_row_totals(rows, cols, htxt):
    """Verifica sumas HORIZONTALES: cuadros donde hay varias columnas de
    detalle y una columna "Total" a la derecha que debe ser la suma de las
    demas EN LA MISMA FILA (ej. "Indemnizacion por anos de servicio" +
    "Premios por antiguedad" = "Total", repetido fila por fila). verify()
    solo suma hacia abajo dentro de cada columna; esta funcion cubre la
    direccion que se le escapa.

    Solo se activa si hay exactamente una columna "Total", si esa columna
    es la de MAS A LA DERECHA, y si las demas columnas comparten la misma
    fecha en el encabezado que ella (para no disparar en cuadros donde una
    columna "Total" no es la suma horizontal de las otras, sino un dato
    independiente)."""
    total_cols = [j for j in cols if 'total' in htxt[j].lower()]
    if len(total_cols) != 1:
        return []
    total_col = total_cols[0]
    # Un "Total" que NO es la columna mas a la derecha casi siempre es un
    # encabezado de GRUPO fusionado sobre varias columnas (ej. "Total"
    # abarcando "Importe bruto / Efecto tributario / Importe neto"), no una
    # columna de total. Al extraer la tabla, el texto de una celda fusionada
    # queda solo en la PRIMERA columna del grupo, asi que se veria como si
    # "Importe bruto" fuera el total y las otras dos sus sumandos — un falso
    # hallazgo. Una columna de total real siempre va despues de sus sumandos.
    if total_col != max(cols):
        return []
    addend_cols = [j for j in cols if j != total_col]
    if len(addend_cols) < 2:
        return []

    _date_re = re.compile(r'\d{2}-\d{2}-\d{4}')
    date_total = set(_date_re.findall(htxt[total_col]))
    if date_total:
        addend_cols = [j for j in addend_cols
                       if set(_date_re.findall(htxt[j])) == date_total]
        if len(addend_cols) < 2:
            return []

    res = []
    for r in rows:
        lab = _row_label(r)
        if NOLINEAL.search(lab) or REF_NOTA.search(lab):
            continue
        vals = [parse_num(cell(r, j)) for j in addend_cols]
        P = parse_num(cell(r, total_col))
        if P is None or any(v is None for v in vals):
            continue
        calc = sum(vals)
        res.append({'col': total_col, 'label': lab, 'printed': P,
                    'dif': P - calc, 'metodo': 'Suma horizontal de fila',
                    'clase': 'check'})
    return res

def verify_movement(rows, cols):
    res = []
    for j in cols:
        opening = None
        summov = 0
        have_open = False
        for r in rows:
            lab = _row_label(r)
            v = parse_num(cell(r, j))
            is_bal = bool(BAL.search(lab)) or bool(
                r['blue'] and re.match(r'^Sald', lab, re.I)
                and not have_open and v is not None
            )
            if is_bal:
                if v is None:
                    continue
                if not have_open:
                    opening = v
                    have_open = True
                else:
                    exp = (opening or 0) + summov
                    res.append({'col': j, 'label': lab, 'printed': v, 'dif': v - exp,
                                'metodo': 'Movimiento: saldo inicial + movimientos',
                                'clase': 'check'})
                    opening = v
                    summov = 0
            elif REF_NOTA.search(lab):
                pass
            elif 'total' in lab.lower() or TOTMOV.search(lab):
                if v is None:
                    continue
                d_sub = v - summov
                d_close = (v - ((opening or 0) + summov)) if have_open else None
                _is_close_candidate = (BAL.search(lab) or TOTMOV.search(lab)
                                       or bool(re.fullmatch(r'total\.?', lab.strip(), re.I)))
                if d_close == 0 and _is_close_candidate:
                    res.append({'col': j, 'label': lab, 'printed': v, 'dif': 0,
                                'metodo': 'Movimiento: saldo final = inicial + movimientos',
                                'clase': 'check'})
                    opening = v
                    summov = 0
                elif d_sub == 0:
                    res.append({'col': j, 'label': lab, 'printed': v, 'dif': 0,
                                'metodo': 'Suma de movimientos', 'clase': 'check'})
                elif d_close is not None and abs(d_close) < abs(d_sub) and _is_close_candidate:
                    res.append({'col': j, 'label': lab, 'printed': v, 'dif': d_close,
                                'metodo': 'Movimiento: saldo final = inicial + movimientos',
                                'clase': 'check'})
                    opening = v
                    summov = 0
                else:
                    res.append({'col': j, 'label': lab, 'printed': v, 'dif': d_sub,
                                'metodo': 'Suma de movimientos', 'clase': 'check'})
            else:
                if v is not None:
                    summov += v
    return res

def causa_probable(label, dif, localizado, calc, tipo_tabla):
    """Devuelve (texto_causa, es_estructural). es_estructural=True marca
    patrones donde la fila NO es una suma lineal comparable (desagregacion,
    esquema de saldo) o no hay detalle que sumar (calc==0) — esos casos se
    excluyen de Hallazgos porque no representan un error de cuadre real."""
    lab = (label or '').lower()
    if localizado:
        return ('Diferencia LOCALIZADA: otras columnas del mismo cuadro cuadran '
                '— probable error real, REVISAR'), False
    if tipo_tabla == 'movimiento':
        return ('Movimiento NO cuadra: saldo final != saldo inicial + '
                'suma movimientos — REVISAR'), False
    if calc == 0:
        return ('Fila rotulada "total" sin detalle sumable arriba '
                '(posible cifra derivada/conciliacion) — revisar'), True
    if 'atribuible a' in lab:
        return 'Desagregacion (propietarios / no controladoras): no es suma lineal', True
    if 'comienzo' in lab or 'al final' in lab or lab.startswith('saldo'):
        return 'Esquema de movimiento (saldo inicial + movimientos = saldo final)', True
    if abs(dif) <= UMBRAL:
        return 'DIFERENCIA PEQUENA: posible redondeo o error real — REVISAR', False
    return ('Total que combina secciones, estado matricial o estructura no estandar '
            '— revisar'), False

def verificar_docx(ruta):
    elementos = extraer_cuerpo_docx(ruta)
    seccion = ""
    tablas_con_seccion = []
    for elem in elementos:
        if elem["tipo"] == "parrafo":
            if es_titulo_seccion(elem["texto"]):
                seccion = elem["texto"]
        else:
            tablas_con_seccion.append((seccion, elem["filas"]))

    rows_ok = []
    rows_chk = []
    tablas = []

    for i_tabla, (sec, filas) in enumerate(tablas_con_seccion, 1):
        cols, htxt = amount_cols(filas)
        if not cols:
            continue
        _saldo_en_header = any(
            re.search(r'saldo', h, re.I) and re.search(r'\d{2}-\d{2}-\d{4}', h)
            for h in htxt
        )
        _row_labels_have_saldo = any(BAL.search(_row_label(r)) for r in filas if not r['blue'])
        if _saldo_en_header and not _row_labels_have_saldo:
            continue
        tipo = "movimiento" if is_movement_table(filas, cols) else "general"
        res  = verify_movement(filas, cols) if tipo == "movimiento" else verify(filas, cols)
        res += verify_row_totals(filas, cols, htxt)
        checks = [r for r in res if r['clase'] == 'check']
        if not checks:
            continue

        nok = 0
        nz  = 0
        per_col = {}
        for r in checks:
            d = per_col.setdefault(r['col'], [0, 0])
            d[0] += 1
            if r['dif'] == 0:
                d[1] += 1
        fully_ok_cols = {c for c, (n, z) in per_col.items() if n > 0 and z == n}

        for r in checks:
            col_nombre = colhdr(htxt, r['col'])
            dif   = r['dif']
            calc  = r['printed'] - (dif or 0) if dif is not None else 0
            label = re.sub(r'\s+', ' ', r['label']).strip()[:80]
            rec = {
                'n_tabla':  i_tabla,
                'seccion':  sec[:80],
                'tabla_idx': 0,
                'fila':     label,
                'columna':  col_nombre,
                'impreso':  r['printed'],
                'calc':     calc,
                'dif':      dif,
                'metodo':   r.get('metodo', ''),
            }
            if dif == 0:
                nok += 1
                rows_ok.append(rec)
            elif dif is not None:
                nz += 1
                localizado = (r['col'] not in fully_ok_cols
                              and bool(fully_ok_cols)
                              and r['printed'] != 0)
                rec['localizado'] = localizado
                causa, estructural = causa_probable(label, dif, localizado, calc, tipo)
                rec['causa'] = causa
                rec['estructural'] = estructural
                rows_chk.append(rec)

        tablas.append({
            'n_tabla': i_tabla,
            'seccion': sec[:80],
            'tabla_idx': 0,
            'n_cols':  len(cols),
            'n_sumas': len(checks),
            'ok':      nok,
            'dif':     nz,
        })

    grp = defaultdict(list)
    for rec in rows_chk:
        grp[(rec['n_tabla'], rec['fila'])].append(rec)
    for key, recs in grp.items():
        if (len(recs) >= 2
                and sum(r['dif'] for r in recs) == 0
                and all(r['dif'] != 0 for r in recs)):
            for r in recs:
                r['localizado'] = True
                r['causa'] = ('Columnas de segmento NO cuadran (el consolidado si): '
                              'el desglose difiere en +-igual monto que se compensa — REVISAR')

    # Va a Hallazgos cualquier diferencia real de cuadre (>UMBRAL incluido),
    # salvo los patrones estructuralmente no-lineales (desagregacion, esquema
    # de saldo, fila sin detalle) que no dependen de si hay o no una "columna
    # testigo" limpia en el mismo cuadro.
    hallazgos = [r for r in rows_chk if not r.get('estructural')]

    return {'ok': rows_ok, 'hallazgos': hallazgos, 'revisar': rows_chk, 'indice': tablas}

# ── ESCRIBIR EN WORKIVA ───────────────────────────────────────────────────────
HDR_HALL = ["Sociedad", "N tabla", "Cuadro / Nota", "Tabla",
            "Fila", "Columna", "Impreso", "Calculado", "Diferencia",
            "Regla", "Causa probable"]
HDR_OK   = ["Sociedad", "N tabla", "Cuadro / Nota", "Tabla",
            "Fila (subtotal/total)", "Columna", "Valor impreso", "Regla"]
HDR_IDX  = ["Sociedad", "N tabla", "Cuadro / Nota", "Tabla",
            "Cols. monto", "Sumas", "Cuadran", "A revisar"]

NOMBRE_HOJAS = {
    "hallazgos": "Hallazgos",
    "revisar":   "Revisar_manual",
    "ok":        "Verificadas_OK",
    "indice":    "Indice_cuadros",
}

def _limpiar_desde_fila2(ss_id, sheet_id, n_cols):
    fila_vacia = [""] * n_cols
    filas_vacias = [fila_vacia for _ in range(2999)]
    col_fin = chr(64 + n_cols)
    put_range(ss_id, sheet_id, f"A2:{col_fin}3000", filas_vacias)

def _escribir_hoja(ss_id, nombre_hoja, encabezados, filas):
    sheet_id, es_nueva = obtener_o_crear_hoja(ss_id, nombre_hoja)
    n = len(encabezados)
    if es_nueva:
        put_range(ss_id, sheet_id, f"A1:{chr(64 + n)}1", [encabezados])
    else:
        _limpiar_desde_fila2(ss_id, sheet_id, n)
    if filas:
        put_range(ss_id, sheet_id, f"A2:{chr(64 + n)}{1 + len(filas)}", filas)

def escribir_resumen(ss_id, codigo, nombre_doc, resultado):
    sheet_id, _ = obtener_o_crear_hoja(ss_id, codigo)
    _limpiar_desde_fila2(ss_id, sheet_id, 1)
    n_ok   = len(resultado['ok'])
    n_hall = len(resultado['hallazgos'])
    n_rev  = len(resultado['revisar'])
    n_cuad = len(resultado['indice'])
    filas = [
        [f"Documento: {nombre_doc}"],
        [f"Sumas verificadas que cuadran exacto: {n_ok}"],
        [f"Hallazgos prioritarios (dif. pequena o localizada): {n_hall}"],
        [f"A revisar manualmente: {n_rev}"],
        [f"Cuadros con sumas detectados: {n_cuad}"],
    ]
    put_range(ss_id, sheet_id, f"A2:A{1 + len(filas)}", filas)

def escribir_4_hojas(ss_id, codigo, resultado):
    def nombre(clave):
        return f"{codigo}.- {NOMBRE_HOJAS[clave]}"

    filas_h = [
        [codigo, r['n_tabla'], r['seccion'], r['tabla_idx'],
         r['fila'], r['columna'], r['impreso'], r['calc'], r['dif'],
         r['metodo'], r['causa']]
        for r in resultado['hallazgos']
    ]
    _escribir_hoja(ss_id, nombre("hallazgos"), HDR_HALL, filas_h)

    filas_r = [
        [codigo, r['n_tabla'], r['seccion'], r['tabla_idx'],
         r['fila'], r['columna'], r['impreso'], r['calc'], r['dif'],
         r['metodo'], r['causa']]
        for r in resultado['revisar']
    ]
    _escribir_hoja(ss_id, nombre("revisar"), HDR_HALL, filas_r)

    filas_ok = [
        [codigo, r['n_tabla'], r['seccion'], r['tabla_idx'],
         r['fila'], r['columna'], r['impreso'], r['metodo']]
        for r in resultado['ok']
    ]
    _escribir_hoja(ss_id, nombre("ok"), HDR_OK, filas_ok)

    filas_i = [
        [codigo, t['n_tabla'], t['seccion'], t['tabla_idx'],
         t['n_cols'], t['n_sumas'], t['ok'], t['dif']]
        for t in resultado['indice']
    ]
    _escribir_hoja(ss_id, nombre("indice"), HDR_IDX, filas_i)

# ── COLORES CGE ───────────────────────────────────────────────────────────────
CGE_BLUE    = "#011689"
CGE_BLUE2   = "#0a2abf"   # hover / variante
CGE_SIDEBAR = "#010e5a"   # sidebar más oscuro que el header
CGE_WHITE   = "#ffffff"
CGE_LIGHT   = "#f0f3fc"   # fondo general
CGE_CARD    = "#ffffff"
CGE_BORDER  = "#c8d0e8"
CGE_TEXT    = "#0d1a4a"
CGE_MUTED   = "#6b7aab"
CGE_GREEN   = "#0a8f5c"
CGE_RED     = "#c0001a"
CGE_YELLOW  = "#e8a000"
CGE_ROWALT  = "#eef1fb"   # fila alternada en lista docs

FONT_HEAD   = ("Segoe UI", 18, "bold")
FONT_SUB    = ("Segoe UI", 10)
FONT_LABEL  = ("Segoe UI", 10)
FONT_BOLD   = ("Segoe UI", 10, "bold")
FONT_SMALL  = ("Segoe UI", 9)
FONT_MONO   = ("Consolas", 9)


_LLENAR_COMP_SRC = base64.b64decode(
    b"IiIiCmxsZW5hcl9jb21wYXJhdGl2b3MucHkKPT09PT09PT09PT09PT09PT09PT09PQpTY3JpcHQgZ2Vuw6lyaWNvIHBhcmEgY29tcGxldGFyIGNvbHVtbmFzIGRlIHBlcsOtb2RvcyBlbiBhcmNoaXZvcwoiQmFzZSBOb3RhcyIgaW5kaXZpZHVhbGVzIGRlIFRPREFTIGxhcyBzb2NpZWRhZGVzIGRlIHVuIHBlcsOtb2RvLgoKVVNPOgogICAgcHl0aG9uIGxsZW5hcl9jb21wYXJhdGl2b3MucHkKCkVsIHNjcmlwdCBwcmVndW50YSBlbCBhw7FvIHkgbWVzIHkgcHJvY2VzYSB0b2RvcyBsb3MgYXJjaGl2b3MgZGUgbGEKY2FycGV0YSBJbmRpdmlkdWFsZXMgZGUgZXNlIHBlcsOtb2RvIGF1dG9tw6F0aWNhbWVudGUuCiIiIgoKaW1wb3J0IHdhcm5pbmdzLCB0aW1lLCByZSwgc3NsLCB1cmxsaWIucmVxdWVzdCwgdXJsbGliLnBhcnNlLCBqc29uCmltcG9ydCByZXF1ZXN0cwpmcm9tIHVybGxpYjMuZXhjZXB0aW9ucyBpbXBvcnQgSW5zZWN1cmVSZXF1ZXN0V2FybmluZwp3YXJuaW5ncy5maWx0ZXJ3YXJuaW5ncygiaWdub3JlIiwgY2F0ZWdvcnk9SW5zZWN1cmVSZXF1ZXN0V2FybmluZykKCiMg4pSA4pSAIENSRURFTkNJQUxFUyDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKQ0xJRU5UX0lEICAgICA9ICJkYjJjNTUxZS1lMThhLTQxN2UtOGU1Mi1kMTgyNzE2YjhlZjIiCkNMSUVOVF9TRUNSRVQgPSAid2tfc2VjcmV0Om9hMmM6RHpsVUNtQlFEdjZyYVB4RzA5bWUiClRPS0VOX1VSTCAgICAgPSAiaHR0cHM6Ly9hcGkuYXBwLndkZXNrLmNvbS9pYW0vdjEvb2F1dGgyL3Rva2VuIgojIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgAoKZGVmIGdldF9zZXNzaW9uKCk6CiAgICByZXNwID0gcmVxdWVzdHMucG9zdChUT0tFTl9VUkwsIGRhdGE9ewogICAgICAgICJncmFudF90eXBlIjogICAgImNsaWVudF9jcmVkZW50aWFscyIsCiAgICAgICAgImNsaWVudF9pZCI6ICAgICBDTElFTlRfSUQsCiAgICAgICAgImNsaWVudF9zZWNyZXQiOiBDTElFTlRfU0VDUkVULAogICAgfSwgdmVyaWZ5PUZhbHNlLCB0aW1lb3V0PTMwKQogICAgdG9rZW4gPSByZXNwLmpzb24oKVsiYWNjZXNzX3Rva2VuIl0KICAgIHMgPSByZXF1ZXN0cy5TZXNzaW9uKCkKICAgIHMuaGVhZGVycy51cGRhdGUoeyJBdXRob3JpemF0aW9uIjogZiJCZWFyZXIge3Rva2VufSJ9KQogICAgcy52ZXJpZnkgPSBGYWxzZQogICAgcmV0dXJuIHMKCmRlZiBfdW5sb2NrX3NoZWV0KHNzX2lkLCBzaWQsIHNuYW1lKToKICAgICIiIkVsaW1pbmEgdG9kb3MgbG9zIGxvY2tzIGRlIHVuYSBob2phIHZpYSBERUxFVEUgL2xvY2tzL3tsb2NrSWR9LiIiIgogICAgdXJsID0gV0RFU0tfQkFTRSArICIvcGxhdGZvcm0vdjEvc3ByZWFkc2hlZXRzLyIgKyBzc19pZCArICIvc2hlZXRzLyIgKyBzaWQgKyAiL2xvY2tzIgogICAgdHJ5OgogICAgICAgIHIgICAgPSBzZXNzaW9uLmdldCh1cmwsIHRpbWVvdXQ9MzApCiAgICAgICAgZGF0YSA9IHIuanNvbigpCiAgICAgICAgbG9ja3MgPSBkYXRhLmdldCgiZGF0YSIsIFtdKQogICAgICAgIGlmIG5vdCBsb2NrczoKICAgICAgICAgICAgcmV0dXJuCiAgICAgICAgZm9yIGxrIGluIGxvY2tzOgogICAgICAgICAgICBsaWQgPSBsay5nZXQoImlkIikgb3IgbGsuZ2V0KCJsb2NrSWQiKQogICAgICAgICAgICBpZiBub3QgbGlkOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgZHIgPSBzZXNzaW9uLmRlbGV0ZShXREVTS19CQVNFICsgIi9wbGF0Zm9ybS92MS9zcHJlYWRzaGVldHMvIiArIHNzX2lkCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgKyAiL3NoZWV0cy8iICsgc2lkICsgIi9sb2Nrcy8iICsgbGlkLCB0aW1lb3V0PTMwKQogICAgICAgICAgICBpZiBkci5zdGF0dXNfY29kZSA9PSAyMDI6CiAgICAgICAgICAgICAgICBwb2xsKGRyLmhlYWRlcnMuZ2V0KCJMb2NhdGlvbiIsICIiKSkKICAgICAgICBwcmludChmIiAgICBbdW5sb2NrXSB7c25hbWV9OiB7bGVuKGxvY2tzKX0gbG9jayhzKSBlbGltaW5hZG8ocykiKQogICAgZXhjZXB0IEV4Y2VwdGlvbiBhcyBlOgogICAgICAgIHByaW50KGYiICAgIFt1bmxvY2tdIHtzbmFtZX06IGVycm9yIHtlfSIpCgpkZWYgY2xlYW5fZmlsZShmaWQsIG5hbWUpOgogICAgIiIiRWxpbWluYSBsb2NrcyBkZSB0b2RhcyBsYXMgaG9qYXMgY29tcGFyYXRpdmFzIGRlbCBhcmNoaXZvLiIiIgogICAgc2hlZXRzID0gZ2V0X3NoZWV0cyhmaWQpCiAgICBza2lwICAgPSBTS0lQX1NIRUVUUyB8IHsiQmFzZXMifQogICAgZm9yIHNuYW1lLCBzaWQgaW4gc2hlZXRzLml0ZW1zKCk6CiAgICAgICAgaWYgc25hbWUgaW4gc2tpcDoKICAgICAgICAgICAgY29udGludWUKICAgICAgICBfdW5sb2NrX3NoZWV0KGZpZCwgc2lkLCBzbmFtZSkKCiMg4pSA4pSA4pSAIENPTkZJR1VSQUNJw5NOIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgApXT1JLU1BBQ0VfSUQgPSAid18zNDkxM2FhZGFhMzg0MjBlYWJkN2U0ZDM0MWI3OGExYSIKV0RFU0tfQkFTRSAgID0gImh0dHBzOi8vYXBpLmFwcC53ZGVzay5jb20iCgojIOKUgOKUgCBNT0RPIFBSVUVCQSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKIyBQYXJhIHByb2JhciBjb24gdW4gYXJjaGl2byBkZSBub21icmUgbm8gZXN0w6FuZGFyLgojIEVuIHByb2R1Y2Npw7NuIGRlamFyIFRFU1RfTU9ERSA9IEZhbHNlLgpURVNUX01PREUgICAgICA9IEZhbHNlClRFU1RfRklMRV9JRCAgID0gIjE0ZDlmNDRmODc5NjQwY2E5ZWZkMWQxNGQ3ZmQ5MzkzIiAgIyBFMjE1X0lORF8wOS0yMDI2X0Jhc2UgTm90YXMgQ0dFQ3gKVEVTVF9DT0RFICAgICAgPSAiRTIxNSIKVEVTVF9NTSAgICAgICAgPSAiMDkiClRFU1RfWVlZWSAgICAgID0gIjIwMjYiClRFU1RfU1VGRklYICAgID0gIkJhc2UgTm90YXMgQ0dFQ3giCiMg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgojIOKUgOKUgCBFWENFUENJw5NOIERFIFBSVUVCQSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKIyBDdWFuZG8gU09VUkNFX0NPREVfT1ZFUlJJREUgZXN0w6EgZGVmaW5pZG8sIGFsIHByb2Nlc2FyIGVsIGFyY2hpdm8gaW5kaWNhZG8KIyBlbiBPVkVSUklERV9UQVJHRVQsIGxhcyBmdWVudGVzIHNlIGJ1c2NhbiB1c2FuZG8gU09VUkNFX0NPREVfT1ZFUlJJREUgZW4KIyBsdWdhciBkZWwgY8OzZGlnbyByZWFsIGRlbCBhcmNoaXZvIGRlc3Rpbm8uCiMgU09MTyBQQVJBIFBSVUVCQVMg4oCUIGRlamFyIGVuIE5vbmUgZW4gcHJvZHVjY2nDs24uCk9WRVJSSURFX1RBUkdFVCAgICAgID0gKCJFMzAwIiwgIjAzIiwgIjIwMjYiKSAgICMgKGNvZGUsIG1tLCB5eXl5KSBkZWwgYXJjaGl2byBkZXN0aW5vClNPVVJDRV9DT0RFX09WRVJSSURFID0gIkUyMDAiICAgICAgICAgICAgICAgICAgICAjIGPDs2RpZ28gYSB1c2FyIGFsIGJ1c2NhciBmdWVudGVzCiMg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpGVUxMX0NPUFlfUEFJUlMgPSB7CiAgICAiNzkuLSBQcsOpc3RhbW9zIGJhbmNhcmlvcyAtIGRlc2dsb3NlIGRlIG1vbmVkYXMgKGIpIjoKICAgICI3OC4tIFByw6lzdGFtb3MgYmFuY2FyaW9zIC0gZGVzZ2xvc2UgZGUgbW9uZWRhcyAoYikiLAp9CgojIEFsaWFzIGRlIGhvamFzOiBub21icmUgZW4gdGFyZ2V0IOKGkiBub21icmUgZW4gZnVlbnRlIChjdWFuZG8gZGlmaWVyZW4gZW50cmUgcGVyw61vZG9zKQpTSEVFVF9BTElBU0VTID0gewogICAgIjIwLi0gUmVzdW1lbiBkZSBlc3RyYXRpZmljYWNpw7NuIGRlIGxhIGNhcnRlcmEgYnJ1dGEiOgogICAgIjIwLi0gQ3VlbnRhcyBwb3IgY29icmFyIGEgZW50aWRhZGVzIHJlbGFjaW9uYWRhcyIsCn0KCiMgSG9qYXMgY29uIGJsb3F1ZSBjb21wYXJhdGl2byBlbiBmaWxhcyBmaWphcyAobm8gZGV0ZWN0YWJsZXMgcG9yIGZlY2hhIGVuIGNvbCBCKS4KIyBGb3JtYXRvOiBub21icmVfaG9qYSDihpIgKHNyY19yb3dfc3RhcnQsIHNyY19yb3dfZW5kLCB0Z3Rfcm93X3N0YXJ0LCB0Z3Rfcm93X2VuZCkKIyBUb2RvcyBsb3Mgw61uZGljZXMgc29uIGJhc2UtMCB5IGVsIHJhbmdvIGVzIFtzdGFydCwgZW5kKSBleGNsdXNpdm8uCiMgTGEgZnVlbnRlIHNpZW1wcmUgZXMgImJhbGFuY2UiIChwZXLDrW9kbyBwcmlvcl9lbmQpLgpCTE9DS19DT1BZX1NIRUVUUyA9IHsKICAgICI2MC4tIEN1YWRybyBtb3ZpbWllbnRvIGFjdGl2byBmaWpvIjogICAgICAgICAgICAgICAgICAgICAgICAgICgxMSwgMzYsIDUxLCA3NiksCiAgICAiNjIuLSBQcm9waWVkYWRlcywgcGxhbnRhIHkgZXF1aXBvcyBlbiBhcnJlbmRhbWllbnRvLCBuZXRvIjogICAoMzEsIDQ0LCA0NiwgNTkpLAp9CgpTS0lQX1NIRUVUUyA9IHsKICAgICJDUCIsIkJhc2VzIiwiUXVlcnkgQlBDIiwiUXVlcnkgSEFOQSBBRiIsIlJlcG9ydGUgZW4gJCIsCiAgICAiUXVlcnkgLSBIQU5BIC0gRGV1ZG9yZXMiLCJBLi0gQWN0aXZvcyBQUFQiLAogICAgIkIuLSBQYXRyaW1vbmlvIHkgUGFzaXZvcyBQUFQiLCJDLi0gRXN0YWRvIGRlIHJlc3VsdGFkbyBwb3IgZnVuY2nDs24gUFBUIiwKICAgICJFMSBSZXMgQWN1bXVsYWRvIiwiRjEgQ3VhZHJhamUgSG9qYSBBLi0gU2FsZG8gSW5pY2lhbCBkZSBDYWphIiwKfQojIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgAoKc2Vzc2lvbiA9IGdldF9zZXNzaW9uKCkKc2Vzc2lvbi5oZWFkZXJzLnVwZGF0ZSh7IlgtVmVyc2lvbiI6ICIyMDIyLTAxLTAxIn0pCgpfbGFzdF90b2tlbiA9IFt0aW1lLnRpbWUoKV0KZGVmIHJlZnJlc2hfdG9rZW4oKToKICAgIGlmIHRpbWUudGltZSgpIC0gX2xhc3RfdG9rZW5bMF0gPiA0ODA6CiAgICAgICAgbnMgPSBnZXRfc2Vzc2lvbigpCiAgICAgICAgbnMuaGVhZGVycy51cGRhdGUoeyJYLVZlcnNpb24iOiAiMjAyMi0wMS0wMSJ9KQogICAgICAgIHNlc3Npb24uaGVhZGVycy51cGRhdGUobnMuaGVhZGVycykKICAgICAgICBfbGFzdF90b2tlblswXSA9IHRpbWUudGltZSgpCiAgICAgICAgcHJpbnQoIiAgW1Rva2VuIHJlbm92YWRvXSIpCgojIOKUgOKUgOKUgCBIRUxQRVJTIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgApkZWYgY29sX2xldHRlcihpZHgpOgogICAgaWYgaWR4IDwgMjY6IHJldHVybiBjaHIoNjUraWR4KQogICAgcmV0dXJuIGNocig2NCtpZHgvLzI2KStjaHIoNjUraWR4JTI2KQoKZGVmIGdldF9zaGVldHMoc3NfaWQpOgogICAgcmVzdWx0ID0ge30KICAgIHVybCA9IFdERVNLX0JBU0UrIi9wbGF0Zm9ybS92MS9zcHJlYWRzaGVldHMvIitzc19pZCsiL3NoZWV0cyIKICAgIGZvciBfIGluIHJhbmdlKDIwKToKICAgICAgICB0cnk6CiAgICAgICAgICAgIHIgICAgPSBzZXNzaW9uLmdldCh1cmwsIHRpbWVvdXQ9OTApCiAgICAgICAgICAgIGRhdGEgPSByLmpzb24oKQogICAgICAgICAgICBmb3IgcyBpbiBkYXRhLmdldCgiZGF0YSIsIFtdKToKICAgICAgICAgICAgICAgIHJlc3VsdFtzWyJuYW1lIl1dID0gc1siaWQiXQogICAgICAgICAgICB1cmwgPSBkYXRhLmdldCgiQG5leHRMaW5rIikKICAgICAgICAgICAgaWYgbm90IHVybDoKICAgICAgICAgICAgICAgIHJldHVybiByZXN1bHQKICAgICAgICBleGNlcHQgRXhjZXB0aW9uOgogICAgICAgICAgICB0aW1lLnNsZWVwKDUpCiAgICByZXR1cm4gcmVzdWx0CgpkZWYgcmVhZF9zaGVldChzc19pZCwgc2hlZXRfaWQpOgogICAgdXJsID0gKFdERVNLX0JBU0UrIi9wbGF0Zm9ybS92MS9zcHJlYWRzaGVldHMvIitzc19pZCsiL3NoZWV0cy8iK3NoZWV0X2lkCiAgICAgICAgICAgKyIvc2hlZXRkYXRhPyRmaWVsZHM9Y2VsbHMuY2FsY3VsYXRlZFZhbHVlLGNlbGxzLnZhbHVlJiRtYXhjZWxsc3BlcnBhZ2U9NTAwMDAiKQogICAgZm9yIF8gaW4gcmFuZ2UoNSk6CiAgICAgICAgdHJ5OgogICAgICAgICAgICByZXR1cm4gc2Vzc2lvbi5nZXQodXJsLCB0aW1lb3V0PTEyMCkuanNvbigpLmdldCgiZGF0YSIse30pLmdldCgiY2VsbHMiLFtdKQogICAgICAgIGV4Y2VwdCBFeGNlcHRpb246IHRpbWUuc2xlZXAoNSkKICAgIHJldHVybiBbXQoKZGVmIHBvbGwobG9jYXRpb24pOgogICAgdXJsID0gbG9jYXRpb24gaWYgbG9jYXRpb24uc3RhcnRzd2l0aCgiaHR0cCIpIGVsc2UgV0RFU0tfQkFTRStsb2NhdGlvbgogICAgZm9yIGF0dGVtcHQgaW4gcmFuZ2UoMTIwKToKICAgICAgICB0aW1lLnNsZWVwKDMpCiAgICAgICAgdHJ5OgogICAgICAgICAgICBib2R5ID0gc2Vzc2lvbi5nZXQodXJsLCB0aW1lb3V0PTYwKS5qc29uKCkKICAgICAgICAgICAgZGF0YSA9IGJvZHkuZ2V0KCJkYXRhIiwgYm9keSkKICAgICAgICAgICAgc3QgICA9IGRhdGEuZ2V0KCJzdGF0dXMiLCBib2R5LmdldCgic3RhdHVzIiwgIiIpKQogICAgICAgICAgICBpZiBzdCA9PSAiY29tcGxldGVkIjoKICAgICAgICAgICAgICAgIHJldHVybiBUcnVlCiAgICAgICAgICAgIGlmIHN0IGluICgiZmFpbGVkIiwgImVycm9yIik6CiAgICAgICAgICAgICAgICBtc2cgPSAoZGF0YS5nZXQoImVycm9yIikgb3IgZGF0YS5nZXQoIm1lc3NhZ2UiKSBvcgogICAgICAgICAgICAgICAgICAgICAgIGJvZHkuZ2V0KCJlcnJvciIpIG9yIGJvZHkuZ2V0KCJtZXNzYWdlIikgb3IgIiIpCiAgICAgICAgICAgICAgICBpZiBtc2c6CiAgICAgICAgICAgICAgICAgICAgcHJpbnQoZiIgICAgICBbV29ya2l2YSBlcnJvcl0ge3N0cihtc2cpWzoxMjBdfSIpCiAgICAgICAgICAgICAgICByZXR1cm4gRmFsc2UKICAgICAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgICAgIGlmIGF0dGVtcHQgPT0gMzk6CiAgICAgICAgICAgICAgICBwcmludChmIiAgICAgIFtwb2xsIGV4Y2VwdGlvbl0ge2V9IikKICAgIHJldHVybiBGYWxzZQoKZGVmIHB1dF9jb2woc3NfaWQsIHNpZCwgY29sX2lkeCwgdmFsdWVzLCBsYWJlbD0iIik6CiAgICByZWZyZXNoX3Rva2VuKCkKICAgIGNsID0gY29sX2xldHRlcihjb2xfaWR4KQoKICAgICMgQ29uc3RydWlyIGNodW5rcyBjb250aWd1b3MgZGUgdmFsb3JlcyBuby1Ob25lIHBhcmEgZXZpdGFyIGVudmlhciBOb25lIGEgbGEgQVBJCiAgICBjaHVua3MgPSBbXQogICAgaSA9IDAKICAgIHdoaWxlIGkgPCBsZW4odmFsdWVzKToKICAgICAgICBpZiB2YWx1ZXNbaV0gaXMgbm90IE5vbmU6CiAgICAgICAgICAgIGogPSBpCiAgICAgICAgICAgIHdoaWxlIGogPCBsZW4odmFsdWVzKSBhbmQgdmFsdWVzW2pdIGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgaiArPSAxCiAgICAgICAgICAgIGNodW5rcy5hcHBlbmQoKGksIHZhbHVlc1tpOmpdKSkKICAgICAgICAgICAgaSA9IGoKICAgICAgICBlbHNlOgogICAgICAgICAgICBpICs9IDEKCiAgICBuID0gc3VtKDEgZm9yIHYgaW4gdmFsdWVzIGlmIHYgaXMgbm90IE5vbmUpCiAgICBpZiBub3QgY2h1bmtzOgogICAgICAgIHJldHVybiBUcnVlCgogICAgb2tfYWxsID0gVHJ1ZQogICAgZm9yIHN0YXJ0LCBjaHVuayBpbiBjaHVua3M6CiAgICAgICAgcjEgID0gc3RhcnQgKyAxCiAgICAgICAgcjIgID0gcjEgKyBsZW4oY2h1bmspIC0gMQogICAgICAgIHJuZyA9IGYie2NsfXtyMX06e2NsfXtyMn0iCiAgICAgICAgcnAgID0gc2Vzc2lvbi5wdXQoV0RFU0tfQkFTRSsiL3BsYXRmb3JtL3YxL3NwcmVhZHNoZWV0cy8iK3NzX2lkKyIvc2hlZXRzLyIrc2lkCiAgICAgICAgICAgICAgICAgICAgICAgICAgKyIvdmFsdWVzLyIrcm5nLAogICAgICAgICAgICAgICAgICAgICAgICAgIGpzb249eyJ2YWx1ZXMiOiBbW3ZdIGZvciB2IGluIGNodW5rXX0sIHRpbWVvdXQ9MTIwKQogICAgICAgIGlmIHJwLnN0YXR1c19jb2RlID09IDIwMjoKICAgICAgICAgICAgb2sgPSBwb2xsKHJwLmhlYWRlcnMuZ2V0KCJMb2NhdGlvbiIsICIiKSkKICAgICAgICAgICAgaWYgbm90IG9rOgogICAgICAgICAgICAgICAgb2tfYWxsID0gRmFsc2UKICAgICAgICBlbHNlOgogICAgICAgICAgICBwcmludChmIiAgICBFUlIgSFRUUCB7cnAuc3RhdHVzX2NvZGV9OiB7cnAudGV4dFs6NjBdfSIpCiAgICAgICAgICAgIG9rX2FsbCA9IEZhbHNlCgogICAgcHJpbnQoZiIgICAgeydPSycgaWYgb2tfYWxsIGVsc2UgJ0VSUid9IGNvbCB7Y2x9OiB7bn0gdmFscyBbe2xhYmVsfV0iKQogICAgcmV0dXJuIG9rX2FsbAoKZGVmIHB1dF9jb2xfcmFuZ2Uoc3NfaWQsIHNpZCwgY29sX2lkeCwgc3RhcnRfcm93LCB2YWx1ZXMsIGxhYmVsPSIiKToKICAgICIiIkVzY3JpYmUgdW4gc2xpY2UgZGUgY29sdW1uYSBjb21lbnphbmRvIGVuIHN0YXJ0X3JvdyAoYmFzZS0wKS4iIiIKICAgIHJlZnJlc2hfdG9rZW4oKQogICAgY2wgPSBjb2xfbGV0dGVyKGNvbF9pZHgpCiAgICByMSA9IHN0YXJ0X3JvdyArIDEgICAgICAgICAgIyBiYXNlLTEKICAgIHIyID0gcjEgKyBsZW4odmFsdWVzKSAtIDEKICAgIHJuZyA9IGYie2NsfXtyMX06e2NsfXtyMn0iCiAgICBycCAgPSBzZXNzaW9uLnB1dChXREVTS19CQVNFKyIvcGxhdGZvcm0vdjEvc3ByZWFkc2hlZXRzLyIrc3NfaWQrIi9zaGVldHMvIitzaWQKICAgICAgICAgICAgICAgICAgICAgICsiL3ZhbHVlcy8iK3JuZywKICAgICAgICAgICAgICAgICAgICAgIGpzb249eyJ2YWx1ZXMiOltbdl0gZm9yIHYgaW4gdmFsdWVzXX0sIHRpbWVvdXQ9MTIwKQogICAgaWYgcnAuc3RhdHVzX2NvZGUgPT0gMjAyOgogICAgICAgIG9rID0gcG9sbChycC5oZWFkZXJzLmdldCgiTG9jYXRpb24iLCIiKSkKICAgICAgICBuICA9IHN1bSgxIGZvciB2IGluIHZhbHVlcyBpZiB2IGlzIG5vdCBOb25lKQogICAgICAgIHByaW50KGYiICAgIHsnT0snIGlmIG9rIGVsc2UgJ0VSUid9IGNvbCB7Y2x9W3tyMX06e3IyfV06IHtufSB2YWxzIFt7bGFiZWx9XSIpCiAgICAgICAgcmV0dXJuIG9rCiAgICBwcmludChmIiAgICBFUlIgSFRUUCB7cnAuc3RhdHVzX2NvZGV9OiB7cnAudGV4dFs6NjBdfSIpCiAgICByZXR1cm4gRmFsc2UKCmRlZiBpc19mb3JtdWxhKHJvdywgY29sKToKICAgIGMgPSByb3dbY29sXSBpZiBjb2wgPCBsZW4ocm93KSBlbHNlIHt9CiAgICByZXR1cm4gc3RyKGMuZ2V0KCJ2YWx1ZSIsIiIpIGlmIGlzaW5zdGFuY2UoYyxkaWN0KSBlbHNlICIiKS5zdGFydHN3aXRoKCI9IikKCmRlZiBnZXRfY3Yocm93LCBjb2wpOgogICAgYyA9IHJvd1tjb2xdIGlmIGNvbCA8IGxlbihyb3cpIGVsc2Uge30KICAgIHJldHVybiBjLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgaWYgaXNpbnN0YW5jZShjLGRpY3QpIGVsc2UgTm9uZQoKIyDilIDilIDilIAgUEFTTyAxOiBDYXJnYXIgdG9kb3MgbG9zIGFyY2hpdm9zIGRlbCB3b3Jrc3BhY2Ug4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACmRlZiBsb2FkX2FsbF9maWxlcygpOgogICAgYWxsX2ZpbGVzID0ge30KICAgIHVybCA9IFdERVNLX0JBU0UrIi9wbGF0Zm9ybS92MS9maWxlcz93b3Jrc3BhY2VJZD0iK1dPUktTUEFDRV9JRCsiJmxpbWl0PTEwMCIKICAgIHdoaWxlIHVybDoKICAgICAgICByICAgID0gc2Vzc2lvbi5nZXQodXJsLCB0aW1lb3V0PTkwKQogICAgICAgIGRhdGEgPSByLmpzb24oKQogICAgICAgIGZvciBmIGluIGRhdGEuZ2V0KCJkYXRhIixbXSk6CiAgICAgICAgICAgIGFsbF9maWxlc1tmWyJuYW1lIl1dID0gZlsiaWQiXQogICAgICAgIHVybCA9IGRhdGEuZ2V0KCJAbmV4dExpbmsiKQogICAgcmV0dXJuIGFsbF9maWxlcwoKIyDilIDilIDilIAgUEFTTyAyOiBFbmNvbnRyYXIgYXJjaGl2b3MgZGVzdGlubyBkZWwgcGVyw61vZG8g4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACmRlZiBmaW5kX3RhcmdldF9maWxlcyhtbSwgeXl5eSwgdGlwbywgYWxsX2ZpbGVzKToKICAgICIiIgogICAgQnVzY2EgdG9kb3MgbG9zIGFyY2hpdm9zIGRlbCBwZXLDrW9kbyB5IHRpcG8gaW5kaWNhZG8gKElORCBvIENPTlNPKS4KICAgIFBhdHLDs246IEV7Y29kZX1fe3RpcG99X3tNTX0te1lZWVl9X0Jhc2UgTm90YXMge3N1ZmZpeH0KICAgIFNpbiBwcmVmaWpvcyAoQ0hOKSwgKExDKSwgZXRjLiBBY2VwdGEgJy0nIG8gJ18nIGNvbW8gc2VwYXJhZG9yIGRlIGZlY2hhLgogICAgIiIiCiAgICBwYXR0ZXJuID0gcmUuY29tcGlsZShyZiJeRVxkK197dGlwb31fe21tfVstX117eXl5eX1fQmFzZSBOb3RhcyAuKyQiKQogICAgdGFyZ2V0cyA9IFtdCiAgICBmb3IgbmFtZSwgZmlkIGluIGFsbF9maWxlcy5pdGVtcygpOgogICAgICAgIGlmIHBhdHRlcm4ubWF0Y2gobmFtZSk6CiAgICAgICAgICAgIHBhcnNlZCA9IHJlLm1hdGNoKHJmIihFXGQrKV8oe3RpcG99KV8oXGR7ezJ9fSlbLV9dKFxke3s0fX0pXyguKikiLCBuYW1lKQogICAgICAgICAgICBpZiBwYXJzZWQ6CiAgICAgICAgICAgICAgICB0YXJnZXRzLmFwcGVuZCh7CiAgICAgICAgICAgICAgICAgICAgImlkIjogICAgIGZpZCwKICAgICAgICAgICAgICAgICAgICAibmFtZSI6ICAgbmFtZSwKICAgICAgICAgICAgICAgICAgICAiY29kZSI6ICAgcGFyc2VkLmdyb3VwKDEpLAogICAgICAgICAgICAgICAgICAgICJ0aXBvIjogICBwYXJzZWQuZ3JvdXAoMiksCiAgICAgICAgICAgICAgICAgICAgIm1tIjogICAgIHBhcnNlZC5ncm91cCgzKSwKICAgICAgICAgICAgICAgICAgICAieXl5eSI6ICAgcGFyc2VkLmdyb3VwKDQpLAogICAgICAgICAgICAgICAgICAgICJzdWZmaXgiOiBwYXJzZWQuZ3JvdXAoNSksCiAgICAgICAgICAgICAgICB9KQogICAgcmV0dXJuIHNvcnRlZCh0YXJnZXRzLCBrZXk9bGFtYmRhIHg6IHhbImNvZGUiXSkKCiMg4pSA4pSA4pSAIFBBU08gMzogTGVlciBCYXNlcyBkZWwgYXJjaGl2byBkZXN0aW5vIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgApkZWYgcmVhZF9iYXNlcyh0YXJnZXRfaWQsIHNoZWV0cyk6CiAgICBjZWxscyA9IHJlYWRfc2hlZXQodGFyZ2V0X2lkLCBzaGVldHNbIkJhc2VzIl0pCiAgICByZXN1bHQgPSB7fQogICAgcm93X21hcCA9IHsKICAgICAgICAxMzogKCJjdXJyZW50X2VuZCIsInByaW9yX2VuZCIpLAogICAgICAgIDE0OiAoImVlcnJfc3RhcnQiLCJwcmlvcl9lZXJyX3N0YXJ0IiksCiAgICAgICAgMTU6ICgiZWVycl9lbmQiLCJwcmlvcl9lZXJyX2VuZCIpLAogICAgICAgIDE2OiAoInF1YXJ0ZXJfc3RhcnQiLCJwcmlvcl9xdWFydGVyX3N0YXJ0IiksCiAgICAgICAgMTc6ICgicHJldl9wZXJpb2RfZW5kIiwicHJpb3JfcHJldl9wZXJpb2RfZW5kIiksCiAgICB9CiAgICBmb3Igcm93X2lkeCwoa2V5X2Msa2V5X3ApIGluIHJvd19tYXAuaXRlbXMoKToKICAgICAgICBpZiByb3dfaWR4ID49IGxlbihjZWxscyk6IGNvbnRpbnVlCiAgICAgICAgcm93ID0gY2VsbHNbcm93X2lkeF0KICAgICAgICBmb3IgY29sX2lkeCxrZXkgaW4gWygzLGtleV9jKSwoNSxrZXlfcCldOgogICAgICAgICAgICBpZiBjb2xfaWR4IDwgbGVuKHJvdyk6CiAgICAgICAgICAgICAgICBjICA9IHJvd1tjb2xfaWR4XQogICAgICAgICAgICAgICAgY3YgPSBjLmdldCgiY2FsY3VsYXRlZFZhbHVlIiwiIikgaWYgaXNpbnN0YW5jZShjLGRpY3QpIGVsc2UgIiIKICAgICAgICAgICAgICAgIGlmIGN2OiByZXN1bHRba2V5XSA9IHN0cihjdikKICAgIHJldHVybiByZXN1bHQKCiMg4pSA4pSA4pSAIFBBU08gNDogQnVzY2FyIGFyY2hpdm9zIGZ1ZW50ZSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKZGVmIGRhdGVfdG9fbW1feXl5eShkYXRlX3N0cik6CiAgICBwYXJ0cyA9IHN0cihkYXRlX3N0cikuc3BsaXQoIi0iKQogICAgcmV0dXJuIChwYXJ0c1sxXSwgcGFydHNbMF0pIGlmIGxlbihwYXJ0cykgPj0gMiBlbHNlIChOb25lLCBOb25lKQoKZGVmIGZpbmRfc291cmNlX2ZpbGVzKHBhcnNlZCwgYmFzZXMsIGFsbF9maWxlcyk6CiAgICBjb2RlLCBzdWZmaXggPSBwYXJzZWRbImNvZGUiXSwgcGFyc2VkWyJzdWZmaXgiXQogICAgdGlwbyA9IHBhcnNlZC5nZXQoInRpcG8iLCAiSU5EIikKICAgIG1tX2N1cnIsIHl5eXlfY3VyciA9IHBhcnNlZFsibW0iXSwgcGFyc2VkWyJ5eXl5Il0KCiAgICAjIEV4Y2VwY2nDs24gZGUgcHJ1ZWJhOiBzdXN0aXR1aXIgY8OzZGlnbyBkZSBmdWVudGUgc2kgYXBsaWNhCiAgICBpZiAoU09VUkNFX0NPREVfT1ZFUlJJREUgYW5kCiAgICAgICAgICAgIChjb2RlLCBtbV9jdXJyLCB5eXl5X2N1cnIpID09IE9WRVJSSURFX1RBUkdFVCk6CiAgICAgICAgcHJpbnQoZiIgIFtFWENFUENJw5NOIFBSVUVCQV0gRnVlbnRlcyBidXNjYWRhcyBjb21vIHtTT1VSQ0VfQ09ERV9PVkVSUklERX0gZW4gdmV6IGRlIHtjb2RlfSIpCiAgICAgICAgY29kZSA9IFNPVVJDRV9DT0RFX09WRVJSSURFCgogICAgZGVmIGZpbmQobW0sIHl5eXksIGxhYmVsKToKICAgICAgICAjIE1pc21vIHRpcG8gKElORC9DT05TTykgcXVlIGVsIGRlc3Rpbm8uIEludGVudGEgYW1ib3Mgc2VwYXJhZG9yZXMuCiAgICAgICAgZm9yIHNlcCBpbiBbIi0iLCAiXyJdOgogICAgICAgICAgICBuYW1lID0gZiJ7Y29kZX1fe3RpcG99X3ttbX17c2VwfXt5eXl5fV97c3VmZml4fSIKICAgICAgICAgICAgZmlkICA9IGFsbF9maWxlcy5nZXQobmFtZSkKICAgICAgICAgICAgaWYgZmlkOgogICAgICAgICAgICAgICAgcHJpbnQoZiIgICAg4pyTOiB7bmFtZX0iKQogICAgICAgICAgICAgICAgcmV0dXJuIGZpZAogICAgICAgIHByaW50KGYiICAgIOKclyBubyBlbmNvbnRyYWRvOiB7Y29kZX1fe3RpcG99X3ttbX0te3l5eXl9X3tzdWZmaXh9IikKICAgICAgICByZXR1cm4gTm9uZQoKICAgIHNvdXJjZXMgPSB7fQogICAgbW1fYiwgIHl5X2IgID0gZGF0ZV90b19tbV95eXl5KGJhc2VzLmdldCgicHJpb3JfZW5kIiwiIikpCiAgICBtbV9lLCAgeXlfZSAgPSBkYXRlX3RvX21tX3l5eXkoYmFzZXMuZ2V0KCJwcmlvcl9lZXJyX2VuZCIsIiIpKQogICAgbW1fcSwgIHl5X3EgID0gZGF0ZV90b19tbV95eXl5KGJhc2VzLmdldCgicHJpb3JfcHJldl9wZXJpb2RfZW5kIiwiIikpCiAgICBtbV9wcCwgeXlfcHAgPSBkYXRlX3RvX21tX3l5eXkoYmFzZXMuZ2V0KCJwcmV2X3BlcmlvZF9lbmQiLCIiKSkKCiAgICBpZiBtbV9iOgogICAgICAgIHNvdXJjZXNbImJhbGFuY2UiXSA9IGZpbmQobW1fYiwgeXlfYiwgZiJCYWxhbmNlIERJQy17eXlfYn0iKQogICAgaWYgbW1fZSBhbmQgKG1tX2UseXlfZSkgIT0gKG1tX2IseXlfYik6CiAgICAgICAgc291cmNlc1siZWVyciJdID0gZmluZChtbV9lLCB5eV9lLCBmIkVFUlIge21tX2V9LXt5eV9lfSIpCiAgICBlbHNlOgogICAgICAgIHNvdXJjZXNbImVlcnIiXSA9IHNvdXJjZXMuZ2V0KCJiYWxhbmNlIikKICAgIGlmIG1tX3EgYW5kIChtbV9xLHl5X3EpIG5vdCBpbiBbKG1tX2IseXlfYiksKG1tX2UseXlfZSldOgogICAgICAgIHNvdXJjZXNbInF1YXJ0ZXJfcHJldiJdID0gZmluZChtbV9xLCB5eV9xLCBmIlExLXByZXYge21tX3F9LXt5eV9xfSIpCiAgICBpZiBtbV9wcCBhbmQgeXlfcHAgPT0geXl5eV9jdXJyIGFuZCBtbV9wcCAhPSBtbV9jdXJyOgogICAgICAgIHNvdXJjZXNbImN1cnJfc3VicGVyaW9kIl0gPSBmaW5kKG1tX3BwLCB5eV9wcCwgZiJTdWItcGVyw61vZG8gYWN0dWFsIHttbV9wcH0te3l5X3BwfSIpCgogICAgcmV0dXJuIHNvdXJjZXMKCiMg4pSA4pSA4pSAIFBBU08gNTogQ2FyZ2FyIGRhdG9zIGRlIGZ1ZW50ZXMg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACmRlZiBsb2FkX3NvdXJjZXMoc291cmNlcyk6CiAgICBsb2FkZWQgPSB7fQogICAgZm9yIGtleSwgZmlkIGluIHNvdXJjZXMuaXRlbXMoKToKICAgICAgICBpZiBub3QgZmlkIG9yIGZpZCBpbiBsb2FkZWQ6IGNvbnRpbnVlCiAgICAgICAgc2hlZXRzID0gZ2V0X3NoZWV0cyhmaWQpCiAgICAgICAgbG9hZGVkW2ZpZF0gPSB7InNoZWV0cyI6IHNoZWV0cywgImNlbGxzIjoge319CiAgICAgICAgZm9yIHNuYW1lLCBzaWQgaW4gc2hlZXRzLml0ZW1zKCk6CiAgICAgICAgICAgIGxvYWRlZFtmaWRdWyJjZWxscyJdW3NuYW1lXSA9IHJlYWRfc2hlZXQoZmlkLCBzaWQpCiAgICAgICAgcHJpbnQoZiIgICAgQ2FyZ2FkbyAoe2tleX0pOiB7bGVuKHNoZWV0cyl9IGhvamFzIikKICAgIHJldHVybiBsb2FkZWQKCiMg4pSA4pSA4pSAIFBBU08gNjogRGV0ZWN0YXIgY29sdW1uYXMgYSBsbGVuYXIg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSAClBFUklPRF9QQVRURVJOUyA9IFsKICAgICgicHJpb3JfZWVycl9zdGFydCIsICAgICJwcmlvcl9lZXJyX2VuZCIsICAgICAgICAiZWVyciIpLAogICAgKCJwcmlvcl9lZXJyX3N0YXJ0IiwgICAgInByaW9yX3ByZXZfcGVyaW9kX2VuZCIsICJxdWFydGVyX3ByZXYiKSwKICAgICgiIiwgICAgICAgICAgICAgICAgICAgICJwcmlvcl9lbmQiLCAgICAgICAgICAgICAiYmFsYW5jZSIpLAogICAgKCJlZXJyX3N0YXJ0IiwgICAgICAgICAgInByZXZfcGVyaW9kX2VuZCIsICAgICAgICJjdXJyX3N1YnBlcmlvZCIpLApdCgpkZWYgZGV0ZWN0X2NvbXBfY29scyhjZWxscywgYmFzZXMpOgogICAgY29sX3RleHRzID0ge30KICAgIGZvciByb3cgaW4gY2VsbHNbOjhdOgogICAgICAgIGZvciBqLCBjIGluIGVudW1lcmF0ZShyb3cpOgogICAgICAgICAgICBpZiBpc2luc3RhbmNlKGMsZGljdCk6CiAgICAgICAgICAgICAgICBmb3IgdmFsIGluIFtzdHIoYy5nZXQoImNhbGN1bGF0ZWRWYWx1ZSIsIiIpKSwgc3RyKGMuZ2V0KCJ2YWx1ZSIsIiIpKV06CiAgICAgICAgICAgICAgICAgICAgaWYgdmFsIGFuZCB2YWwgbm90IGluICgiTm9uZSIsIiIpOgogICAgICAgICAgICAgICAgICAgICAgICBjb2xfdGV4dHMuc2V0ZGVmYXVsdChqLFtdKS5hcHBlbmQodmFsLmxvd2VyKCkpCgogICAgZGF0ZV9maWVsZHMgPSB7CiAgICAgICAgInByaW9yX2VuZCI6ICAgICAgICAgICAgIGJhc2VzLmdldCgicHJpb3JfZW5kIiwiIiksCiAgICAgICAgInByaW9yX2VlcnJfZW5kIjogICAgICAgIGJhc2VzLmdldCgicHJpb3JfZWVycl9lbmQiLCIiKSwKICAgICAgICAicHJpb3JfZWVycl9zdGFydCI6ICAgICAgYmFzZXMuZ2V0KCJwcmlvcl9lZXJyX3N0YXJ0IiwiIiksCiAgICAgICAgInByaW9yX3ByZXZfcGVyaW9kX2VuZCI6IGJhc2VzLmdldCgicHJpb3JfcHJldl9wZXJpb2RfZW5kIiwiIiksCiAgICAgICAgInByZXZfcGVyaW9kX2VuZCI6ICAgICAgIGJhc2VzLmdldCgicHJldl9wZXJpb2RfZW5kIiwiIiksCiAgICAgICAgImVlcnJfc3RhcnQiOiAgICAgICAgICAgIGJhc2VzLmdldCgiZWVycl9zdGFydCIsIiIpLAogICAgfQoKICAgIHJlc3VsdCA9IHt9CiAgICBjdXJyX2VuZCA9IGJhc2VzLmdldCgiY3VycmVudF9lbmQiLCJfX1hfXyIpCiAgICBlZXJyX2VuZCA9IGJhc2VzLmdldCgiZWVycl9lbmQiLCJfX1hfXyIpCgogICAgZm9yIGNvbF9pZHgsIHRleHRzIGluIGNvbF90ZXh0cy5pdGVtcygpOgogICAgICAgIGNvbWJpbmVkID0gIiAiLmpvaW4odGV4dHMpCiAgICAgICAgaWYgYW55KGsgaW4gY29tYmluZWQgZm9yIGsgaW4gW2N1cnJfZW5kLCBlZXJyX2VuZCwgInF1ZXJ5Iiwic3VtaWYiLCJicGMiLCJhY3R1YWwiXSk6CiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgZm9yIHNrdywgZWt3LCBwZXJpb2Rfa2V5IGluIFBFUklPRF9QQVRURVJOUzoKICAgICAgICAgICAgc2QgPSBkYXRlX2ZpZWxkcy5nZXQoc2t3LCBza3cpLmxvd2VyKCkKICAgICAgICAgICAgZWQgPSBkYXRlX2ZpZWxkcy5nZXQoZWt3LCBla3cpLmxvd2VyKCkKICAgICAgICAgICAgaWYgKG5vdCBzZCBvciBzZCBpbiBjb21iaW5lZCkgYW5kIChlZCBhbmQgZWQgaW4gY29tYmluZWQpOgogICAgICAgICAgICAgICAgcmVzdWx0W2NvbF9pZHhdID0gcGVyaW9kX2tleQogICAgICAgICAgICAgICAgYnJlYWsKICAgIHJldHVybiByZXN1bHQKCiMg4pSA4pSA4pSAIFBBU08gNmI6IERldGVjY2nDs24gZGUgYmxvcXVlcyB2ZXJ0aWNhbGVzIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgApkZWYgZGV0ZWN0X3ZlcnRpY2FsX2Jsb2NrcyhjZWxscywgYmFzZXMpOgogICAgIiIiCiAgICBEZXRlY3RhIGhvamFzIGNvbiBibG9xdWVzIGFwaWxhZG9zIHZlcnRpY2FsbWVudGUgKGVqLiBob2phcyAxOSwgMjApLgogICAgQnVzY2EgZW4gY29sIEIgKGlkeCAxKSBUT0RBUyBsYXMgb2N1cnJlbmNpYXMgZGUgY3VycmVudF9lbmQgeSBwcmlvcl9lbmQuCiAgICBSZXRvcm5hIGRpY3QgY29uIGxpc3RhcyBkZSBvY3VycmVuY2lhcywgbyBOb25lIHNpIG5vIGhheSBibG9xdWVzIHbDoWxpZG9zLgogICAgIiIiCiAgICBjdXJyICA9IGJhc2VzLmdldCgiY3VycmVudF9lbmQiLCAiIikKICAgIHByaW9yID0gYmFzZXMuZ2V0KCJwcmlvcl9lbmQiLCAiIikKICAgIGlmIG5vdCBjdXJyIG9yIG5vdCBwcmlvcjoKICAgICAgICByZXR1cm4gTm9uZQogICAgYWN0dWFsX3Jvd3MgPSBbXQogICAgY29tcF9yb3dzICAgPSBbXQogICAgZm9yIGksIHJvdyBpbiBlbnVtZXJhdGUoY2VsbHMpOgogICAgICAgIGN2ID0gc3RyKGdldF9jdihyb3csIDEpIG9yICIiKS5zdHJpcCgpCiAgICAgICAgaWYgY3VyciBpbiBjdjoKICAgICAgICAgICAgYWN0dWFsX3Jvd3MuYXBwZW5kKGkpCiAgICAgICAgaWYgcHJpb3IgaW4gY3Y6CiAgICAgICAgICAgIGNvbXBfcm93cy5hcHBlbmQoaSkKICAgIGlmIG5vdCBhY3R1YWxfcm93cyBvciBub3QgY29tcF9yb3dzOgogICAgICAgIHJldHVybiBOb25lCiAgICBpZiBjb21wX3Jvd3NbMF0gPD0gYWN0dWFsX3Jvd3NbMF06CiAgICAgICAgcmV0dXJuIE5vbmUKICAgIHJldHVybiB7CiAgICAgICAgImFjdHVhbF9zdGFydCI6IGFjdHVhbF9yb3dzWzBdLAogICAgICAgICJjb21wX3N0YXJ0IjogICBjb21wX3Jvd3NbMF0sCiAgICAgICAgImFjdHVhbF9yb3dzIjogIGFjdHVhbF9yb3dzLAogICAgICAgICJjb21wX3Jvd3MiOiAgICBjb21wX3Jvd3MsCiAgICB9CgpkZWYgZmlsbF92ZXJ0aWNhbF9zaGVldCh0YXJnZXRfaWQsIHNpZF90LCB0Z3RfY2VsbHMsIHNyY19jZWxscywgYmxvY2tzLCBiYXNlcyk6CiAgICAiIiIKICAgIENvcGlhIGJsb3F1ZXMgYWN0dWFsZXMgZGVsIGZ1ZW50ZSDihpIgYmxvcXVlcyBjb21wYXJhdGl2b3MgZGVsIHRhcmdldC4KICAgIFBhcmVhciBzdWItYmxvcXVlcyBwb3Igb3JkZW4gZGUgYXBhcmljacOzbiBkZSBwcmlvcl9lbmQgZW4gY29sIEI6CiAgICAgIHNyY19hY3R1YWxfcm93c1tpXSDihpIgdGd0X2NvbXBfcm93c1tpXQogICAgRXN0byBtYW5lamEgaG9qYXMgY29uIG3Dumx0aXBsZXMgc3ViLWJsb3F1ZXMgKGVqLiBob2phIDIwIGNvbiBzZWdtZW50b3MpLgogICAgU29sbyBlc2NyaWJlIGNlbGRhcyBudW3DqXJpY2FzIG5vLWbDs3JtdWxhIGRlbCB0YXJnZXQuCiAgICAiIiIKICAgIHByaW9yID0gYmFzZXMuZ2V0KCJwcmlvcl9lbmQiLCAiIikKCiAgICAjIFRvZGFzIGxhcyBvY3VycmVuY2lhcyBkZSBwcmlvcl9lbmQgZW4gY29sIEIgZGVsIGZ1ZW50ZQogICAgc3JjX2FjdHVhbF9yb3dzID0gW2kgZm9yIGksIHJvdyBpbiBlbnVtZXJhdGUoc3JjX2NlbGxzKQogICAgICAgICAgICAgICAgICAgICAgIGlmIHByaW9yIGluIHN0cihnZXRfY3Yocm93LCAxKSBvciAiIikuc3RyaXAoKV0KICAgIGlmIG5vdCBzcmNfYWN0dWFsX3Jvd3M6CiAgICAgICAgcHJpbnQoIiAgICDihpIgQmxvcXVlIGFjdHVhbCBubyBlbmNvbnRyYWRvIGVuIGZ1ZW50ZSIpCiAgICAgICAgcmV0dXJuIDAKCiAgICB0Z3RfY29tcF9yb3dzID0gYmxvY2tzLmdldCgiY29tcF9yb3dzIiwgW2Jsb2Nrc1siY29tcF9zdGFydCJdXSkKICAgIG5fYmxvY2tzID0gbWluKGxlbihzcmNfYWN0dWFsX3Jvd3MpLCBsZW4odGd0X2NvbXBfcm93cykpCgogICAgIyBDb25zdHJ1aXIgbWFwYSBjb2wg4oaSIHt0Z3Rfcm93OiB2YWx1ZX0gcGFyYSB0b2RvcyBsb3Mgc3ViLWJsb3F1ZXMKICAgIHdyaXRlX21hcCA9IHt9ICAgIyBjb2xfaWR4IOKGkiB7dGd0X3Jvd19pZHg6IHZhbHVlfQogICAgZm9yIGIgaW4gcmFuZ2Uobl9ibG9ja3MpOgogICAgICAgIHNyY19zdGFydCA9IHNyY19hY3R1YWxfcm93c1tiXQogICAgICAgIHRndF9zdGFydCA9IHRndF9jb21wX3Jvd3NbYl0KICAgICAgICBzcmNfZW5kICAgPSBzcmNfYWN0dWFsX3Jvd3NbYisxXSBpZiBiKzEgPCBsZW4oc3JjX2FjdHVhbF9yb3dzKSBlbHNlIGxlbihzcmNfY2VsbHMpCiAgICAgICAgdGd0X2VuZCAgID0gdGd0X2NvbXBfcm93c1tiKzFdICAgaWYgYisxIDwgbGVuKHRndF9jb21wX3Jvd3MpICAgZWxzZSBsZW4odGd0X2NlbGxzKQogICAgICAgIGJsb2NrX2ggICA9IG1pbihzcmNfZW5kIC0gc3JjX3N0YXJ0LCB0Z3RfZW5kIC0gdGd0X3N0YXJ0KQoKICAgICAgICBmb3Igb2Zmc2V0IGluIHJhbmdlKGJsb2NrX2gpOgogICAgICAgICAgICBzaSA9IHNyY19zdGFydCArIG9mZnNldAogICAgICAgICAgICB0aSA9IHRndF9zdGFydCArIG9mZnNldAogICAgICAgICAgICBpZiBzaSA+PSBsZW4oc3JjX2NlbGxzKSBvciB0aSA+PSBsZW4odGd0X2NlbGxzKToKICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgIHJvd19zcmMgPSBzcmNfY2VsbHNbc2ldCiAgICAgICAgICAgIHJvd190Z3QgPSB0Z3RfY2VsbHNbdGldCiAgICAgICAgICAgIGZvciBjb2wgaW4gcmFuZ2UobWF4KGxlbihyb3dfc3JjKSwgbGVuKHJvd190Z3QpKSk6CiAgICAgICAgICAgICAgICBpZiBpc19mb3JtdWxhKHJvd190Z3QsIGNvbCk6CiAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgIHZhbCA9IGdldF9jdihyb3dfc3JjLCBjb2wpCiAgICAgICAgICAgICAgICBpZiBub3QgaXNpbnN0YW5jZSh2YWwsIChpbnQsIGZsb2F0KSk6CiAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgIHdyaXRlX21hcC5zZXRkZWZhdWx0KGNvbCwge30pW3RpXSA9IHZhbAoKICAgICMgRXNjcmliaXIgY29sdW1uYSBhIGNvbHVtbmEgY29uIHVuIHNvbG8gcHV0X2NvbF9yYW5nZSBwb3IgY29sdW1uYQogICAgd3JpdHRlbiA9IDAKICAgIGZvciBjb2xfaWR4LCByb3dfdmFscyBpbiBzb3J0ZWQod3JpdGVfbWFwLml0ZW1zKCkpOgogICAgICAgIGlmIG5vdCByb3dfdmFsczoKICAgICAgICAgICAgY29udGludWUKICAgICAgICBtaW5fcm93ID0gbWluKHJvd192YWxzKQogICAgICAgIG1heF9yb3cgPSBtYXgocm93X3ZhbHMpCiAgICAgICAgdmFsdWVzICA9IFtyb3dfdmFscy5nZXQoaSkgZm9yIGkgaW4gcmFuZ2UobWluX3JvdywgbWF4X3JvdyArIDEpXQogICAgICAgIGlmIGFsbCh2IGlzIE5vbmUgZm9yIHYgaW4gdmFsdWVzKToKICAgICAgICAgICAgY29udGludWUKICAgICAgICBvayA9IHB1dF9jb2xfcmFuZ2UodGFyZ2V0X2lkLCBzaWRfdCwgY29sX2lkeCwgbWluX3JvdywgdmFsdWVzLCAidmVydGljYWwiKQogICAgICAgIGlmIG9rOgogICAgICAgICAgICB3cml0dGVuICs9IDEKICAgICAgICB0aW1lLnNsZWVwKDAuMikKICAgIHJldHVybiB3cml0dGVuCgojIOKUgOKUgOKUgCBQQVNPIDc6IE9mZnNldCB5IG1hcGVvIGRlIGZpbGFzIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgApkZWYgZmluZF9vZmZzZXQodGd0X2NlbGxzLCBzcmNfY2VsbHMsIGRhdGVfa3cpOgogICAgdGd0X2NvbCA9IHNyY19jb2wgPSBOb25lCiAgICBrdyA9IHN0cihkYXRlX2t3KS5sb3dlcigpIGlmIGRhdGVfa3cgZWxzZSAiIgogICAgZm9yIHJvdyBpbiB0Z3RfY2VsbHNbOjhdOgogICAgICAgIGZvciBqLCBjIGluIGVudW1lcmF0ZShyb3cpOgogICAgICAgICAgICBpZiBpc2luc3RhbmNlKGMsZGljdCkgYW5kIGt3IGFuZCBrdyBpbiBzdHIoYy5nZXQoImNhbGN1bGF0ZWRWYWx1ZSIsIiIpKS5sb3dlcigpOgogICAgICAgICAgICAgICAgaWYgdGd0X2NvbCBpcyBOb25lOiB0Z3RfY29sID0gagogICAgZm9yIHJvdyBpbiBzcmNfY2VsbHNbOjhdOgogICAgICAgIGZvciBqLCBjIGluIGVudW1lcmF0ZShyb3cpOgogICAgICAgICAgICBpZiBpc2luc3RhbmNlKGMsZGljdCkgYW5kIGt3IGFuZCBrdyBpbiBzdHIoYy5nZXQoImNhbGN1bGF0ZWRWYWx1ZSIsIiIpKS5sb3dlcigpOgogICAgICAgICAgICAgICAgaWYgc3JjX2NvbCBpcyBOb25lOiBzcmNfY29sID0gagogICAgaWYgdGd0X2NvbCBpcyBub3QgTm9uZSBhbmQgc3JjX2NvbCBpcyBub3QgTm9uZTogcmV0dXJuIHRndF9jb2wgLSBzcmNfY29sCiAgICByZXR1cm4gMgoKZGVmIGZpbmRfYnBjX2NvbChzcmNfY2VsbHMsIHRndF9jZWxscyk6CiAgICAiIiIKICAgIERldGVjdGEgbGEgY29sdW1uYSBxdWUgY29udGllbmUgZWwgY8OzZGlnbyBCUEMgKCdBZ3J1cGFkb3IgQlBDJyAvICdBZ3J1cGFkb3InKS4KICAgIEJ1c2NhIGVuIGxhcyBwcmltZXJhcyA4IGZpbGFzIHVuIGhlYWRlciBxdWUgZGlnYSAnYWdydXBhZG9yJy4KICAgIFJldG9ybmEgZWwgw61uZGljZSBkZSBjb2x1bW5hLCBvIE5vbmUgc2kgbm8gZXhpc3RlLgogICAgIiIiCiAgICBmb3IgY2VsbHMgaW4gKHNyY19jZWxscywgdGd0X2NlbGxzKToKICAgICAgICBmb3Igcm93IGluIGNlbGxzWzo4XToKICAgICAgICAgICAgZm9yIGosIGMgaW4gZW51bWVyYXRlKHJvdyk6CiAgICAgICAgICAgICAgICBpZiBpc2luc3RhbmNlKGMsIGRpY3QpOgogICAgICAgICAgICAgICAgICAgIGN2ID0gc3RyKGMuZ2V0KCJjYWxjdWxhdGVkVmFsdWUiLCIiKSkubG93ZXIoKQogICAgICAgICAgICAgICAgICAgIGlmICJhZ3J1cGFkb3IiIGluIGN2OgogICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gagogICAgcmV0dXJuIE5vbmUKCmRlZiBidWlsZF9yb3dfbWFwcGluZyh0Z3RfY2VsbHMsIHNyY19jZWxscyk6CiAgICAiIiIKICAgIE1hcGVvIGRlIGZpbGFzIHRhcmdldCDihpIgc291cmNlIGJhc2FkbyBlbiBBTkNMQVMuCiAgICBGdW5jaW9uYSBjb24gZGlmZiBlbiBjdWFscXVpZXIgc2VudGlkbyAodGFyZ2V0IGNvbiBtw6FzIG8gbWVub3MgZmlsYXMpLgoKICAgIEVzdHJhdGVnaWE6CiAgICAgIDEuIFNpIGRpZmY9PTA6IG1hcGVvIGRpcmVjdG8gMToxIChjYXNvIG3DoXMgY29tw7puIHkgc2VndXJvKS4KICAgICAgMi4gU2kgZGlmZiE9MDoKICAgICAgICAgYS4gQW5jbGFzID0gZmlsYXMgY29uIEJQQyBjb2luY2lkZW50ZSBvIGV0aXF1ZXRhIChjb2wgQikgaWTDqW50aWNhLAogICAgICAgICAgICBjb24gw61uZGljZSBkZSBzb3VyY2UgZXN0cmljdGFtZW50ZSBjcmVjaWVudGUuCiAgICAgICAgIGIuIEZpbGFzIGFuY2xhZGFzIOKGkiBzdSBhbmNsYS4KICAgICAgICAgYy4gRmlsYXMgTk8gdmFjw61hcyBlbnRyZSBhbmNsYXMg4oaSIGludGVycG9sYWNpw7NuIHBvc2ljaW9uYWwuCiAgICAgICAgIGQuIEZpbGFzIFZBQ8ONQVMgKHNpbiBldGlxdWV0YSBuaSBCUEMpIOKGkiBOb25lIFNJRU1QUkUgKG5vIHJlY2liZW4gdmFsb3IpLgogICAgIiIiCiAgICBkaWZmID0gbGVuKHRndF9jZWxscykgLSBsZW4oc3JjX2NlbGxzKQogICAgaWYgZGlmZiA9PSAwOgogICAgICAgIHJldHVybiBsaXN0KHJhbmdlKGxlbih0Z3RfY2VsbHMpKSkKCiAgICBicGNfY29sID0gZmluZF9icGNfY29sKHNyY19jZWxscywgdGd0X2NlbGxzKQoKICAgIGRlZiBsYmwocm93KTogcmV0dXJuIHN0cihnZXRfY3Yocm93LCAxKSBvciAiIikuc3RyaXAoKQogICAgZGVmIGJwYyhyb3cpOgogICAgICAgIGlmIGJwY19jb2wgaXMgTm9uZTogcmV0dXJuIE5vbmUKICAgICAgICBiID0gZ2V0X2N2KHJvdywgYnBjX2NvbCkKICAgICAgICByZXR1cm4gc3RyKGIpIGlmIGIgaXMgbm90IE5vbmUgYW5kIHN0cihiKS5zdHJpcCgpIGVsc2UgTm9uZQoKICAgICMgTG9va3VwcyBkZWwgc291cmNlCiAgICBzcmNfYnBjID0ge30KICAgIGZvciBpLCByIGluIGVudW1lcmF0ZShzcmNfY2VsbHMpOgogICAgICAgIGIgPSBicGMocikKICAgICAgICBpZiBiOiBzcmNfYnBjLnNldGRlZmF1bHQoYiwgaSkKICAgIHNyY19sYmwgPSB7fQogICAgZm9yIGksIHIgaW4gZW51bWVyYXRlKHNyY19jZWxscyk6CiAgICAgICAgbCA9IGxibChyKQogICAgICAgIGlmIGw6IHNyY19sYmwuc2V0ZGVmYXVsdChsLCBbXSkuYXBwZW5kKGkpCgogICAgIyAxLiBEZXRlY3RhciBhbmNsYXMgKHNyY19pZHggZXN0cmljdGFtZW50ZSBjcmVjaWVudGUpCiAgICBhbmNob3JzID0gW10KICAgIHVzZWQgPSBzZXQoKQogICAgbGFzdF9zcmMgPSAtMQogICAgZm9yIHRpLCBydCBpbiBlbnVtZXJhdGUodGd0X2NlbGxzKToKICAgICAgICBzaSA9IE5vbmUKICAgICAgICBiID0gYnBjKHJ0KQogICAgICAgIGlmIGIgYW5kIGIgaW4gc3JjX2JwYyBhbmQgc3JjX2JwY1tiXSA+IGxhc3Rfc3JjIGFuZCBzcmNfYnBjW2JdIG5vdCBpbiB1c2VkOgogICAgICAgICAgICBzaSA9IHNyY19icGNbYl0KICAgICAgICBlbHNlOgogICAgICAgICAgICBsID0gbGJsKHJ0KQogICAgICAgICAgICBpZiBsIGFuZCBsIGluIHNyY19sYmw6CiAgICAgICAgICAgICAgICBmb3IgY2FuZCBpbiBzcmNfbGJsW2xdOgogICAgICAgICAgICAgICAgICAgIGlmIGNhbmQgPiBsYXN0X3NyYyBhbmQgY2FuZCBub3QgaW4gdXNlZDoKICAgICAgICAgICAgICAgICAgICAgICAgc2kgPSBjYW5kOyBicmVhawogICAgICAgIGlmIHNpIGlzIG5vdCBOb25lOgogICAgICAgICAgICBhbmNob3JzLmFwcGVuZCgodGksIHNpKSkKICAgICAgICAgICAgdXNlZC5hZGQoc2kpOyBsYXN0X3NyYyA9IHNpCgogICAgbWFwcGluZyA9IFtOb25lXSAqIGxlbih0Z3RfY2VsbHMpCiAgICBmb3IgdGksIHNpIGluIGFuY2hvcnM6CiAgICAgICAgbWFwcGluZ1t0aV0gPSBzaQoKICAgICMgMi4gSW50ZXJwb2xhY2nDs24gcG9zaWNpb25hbCBlbnRyZSBhbmNsYXMg4oCUIHNvbG8gZmlsYXMgTk8gdmFjw61hcwogICAgZm9yIGsgaW4gcmFuZ2UobGVuKGFuY2hvcnMpIC0gMSk6CiAgICAgICAgdDAsIHMwID0gYW5jaG9yc1trXQogICAgICAgIHQxLCBzMSA9IGFuY2hvcnNbayArIDFdCiAgICAgICAgZm9yIHRpIGluIHJhbmdlKHQwICsgMSwgdDEpOgogICAgICAgICAgICBpZiBub3QgbGJsKHRndF9jZWxsc1t0aV0pOgogICAgICAgICAgICAgICAgY29udGludWUgICMgZmlsYSB2YWPDrWEg4oaSIE5vbmUKICAgICAgICAgICAgc2kgPSBzMCArICh0aSAtIHQwKQogICAgICAgICAgICBpZiBzMCA8IHNpIDwgczE6CiAgICAgICAgICAgICAgICBtYXBwaW5nW3RpXSA9IHNpCgogICAgcmV0dXJuIG1hcHBpbmcKCmRlZiBidWlsZF93cml0ZV92YWx1ZXModGd0X2NlbGxzLCBzcmNfY2VsbHMsIGRlc3RfY29sLCBzcmNfY29sKToKICAgIHJvd19tYXAgPSBidWlsZF9yb3dfbWFwcGluZyh0Z3RfY2VsbHMsIHNyY19jZWxscykKICAgIGJwY19jb2wgPSBmaW5kX2JwY19jb2woc3JjX2NlbGxzLCB0Z3RfY2VsbHMpCgogICAgZGVmIGlzX2RhdGFfcm93KHJvdyk6CiAgICAgICAgIiIiVW5hIGZpbGEgcmVjaWJlIHZhbG9yIHNvbG8gc2kgdGllbmUgZXRpcXVldGEgKGNvbCBCKSBvIGPDs2RpZ28gQlBDLgogICAgICAgIExhcyBmaWxhcyBlc3RydWN0dXJhbG1lbnRlIHZhY8OtYXMgKGhlbHBlcnMvY3VhZHJhamVzIHNpbiBsYWJlbCkgc2Ugc2FsdGFuLiIiIgogICAgICAgIGlmIHN0cihnZXRfY3Yocm93LCAxKSBvciAiIikuc3RyaXAoKToKICAgICAgICAgICAgcmV0dXJuIFRydWUKICAgICAgICBpZiBicGNfY29sIGlzIG5vdCBOb25lIGFuZCBnZXRfY3Yocm93LCBicGNfY29sKSBub3QgaW4gKE5vbmUsICIiKToKICAgICAgICAgICAgcmV0dXJuIFRydWUKICAgICAgICByZXR1cm4gRmFsc2UKCiAgICB2YWxzID0gW10KICAgIHVubWFwcGVkID0gW10KICAgIGZvciBpIGluIHJhbmdlKGxlbih0Z3RfY2VsbHMpKToKICAgICAgICByb3dfdCA9IHRndF9jZWxsc1tpXSBpZiBpIDwgbGVuKHRndF9jZWxscykgZWxzZSBbXQogICAgICAgIGlmIGlzX2Zvcm11bGEocm93X3QsIGRlc3RfY29sKToKICAgICAgICAgICAgdmFscy5hcHBlbmQoTm9uZSk7IGNvbnRpbnVlCiAgICAgICAgIyBTaSBsYSBjZWxkYSBkZXN0aW5vIHlhIGNvbnRpZW5lIHRleHRvIChlbmNhYmV6YWRvLCB1bmlkYWQsIGV0Yy4pIG5vIHRvY2FyCiAgICAgICAgZXhpc3RpbmcgPSBnZXRfY3Yocm93X3QsIGRlc3RfY29sKQogICAgICAgIGlmIGlzaW5zdGFuY2UoZXhpc3RpbmcsIHN0cikgYW5kIGV4aXN0aW5nLnN0cmlwKCk6CiAgICAgICAgICAgIHZhbHMuYXBwZW5kKE5vbmUpOyBjb250aW51ZQogICAgICAgIGlmIG5vdCBpc19kYXRhX3Jvdyhyb3dfdCk6CiAgICAgICAgICAgIHZhbHMuYXBwZW5kKE5vbmUpOyBjb250aW51ZQogICAgICAgIHNyY19yb3cgPSByb3dfbWFwW2ldCiAgICAgICAgaWYgc3JjX3JvdyBpcyBOb25lOgogICAgICAgICAgICAjIExvZ2dlYXIgYWdydXBhZG9yZXMvZXRpcXVldGFzIHF1ZSBubyBtYXBlYXJvbgogICAgICAgICAgICBiID0gZ2V0X2N2KHJvd190LCBicGNfY29sKSBpZiBicGNfY29sIGlzIG5vdCBOb25lIGVsc2UgTm9uZQogICAgICAgICAgICBsYiA9IHN0cihnZXRfY3Yocm93X3QsIDEpIG9yICIiKS5zdHJpcCgpCiAgICAgICAgICAgIHRhZyA9IHN0cihiKSBpZiBiIGlzIG5vdCBOb25lIGVsc2UgbGJbOjMwXQogICAgICAgICAgICBpZiB0YWc6CiAgICAgICAgICAgICAgICB1bm1hcHBlZC5hcHBlbmQoZiJmaWxhIHtpKzF9Ont0YWd9IikKICAgICAgICAgICAgdmFscy5hcHBlbmQoTm9uZSk7IGNvbnRpbnVlCiAgICAgICAgc3YgPSBnZXRfY3Yoc3JjX2NlbGxzW3NyY19yb3ddLCBzcmNfY29sKQogICAgICAgIHZhbHMuYXBwZW5kKHN2IGlmIGlzaW5zdGFuY2Uoc3YsIChpbnQsIGZsb2F0KSkgZWxzZSBOb25lKQogICAgaWYgdW5tYXBwZWQ6CiAgICAgICAgcHJpbnQoZiIgICAgICBbc2luIG1hcGVvXSB7JywgJy5qb2luKHVubWFwcGVkWzo4XSl9IgogICAgICAgICAgICAgICsgKCIgLi4uIiBpZiBsZW4odW5tYXBwZWQpID4gOCBlbHNlICIiKSkKICAgIHJldHVybiB2YWxzCgojIOKUgOKUgOKUgCBQQVNPIDg6IENvcGlhIGRlIGhvamEgdGlwbyA3OSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKZGVmIGNvcHlfZGV0YWlsX3NoZWV0KHRhcmdldF9pZCwgdGd0X3NpZCwgc3JjX2NlbGxzLCB0Z3RfY2VsbHMpOgogICAgY29scyA9IHtqIGZvciByb3cgaW4gc3JjX2NlbGxzIGZvciBqLGMgaW4gZW51bWVyYXRlKHJvdykKICAgICAgICAgICAgaWYgaXNpbnN0YW5jZShjLGRpY3QpIGFuZCBub3QgaXNfZm9ybXVsYShyb3csaikKICAgICAgICAgICAgYW5kIGMuZ2V0KCJjYWxjdWxhdGVkVmFsdWUiKSBub3QgaW4gKE5vbmUsIiIsMCl9CiAgICBvayA9IDAKICAgIGZvciBjb2xfaWR4IGluIHNvcnRlZChjb2xzKToKICAgICAgICB3ICAgPSBbXQogICAgICAgIGhhcyA9IEZhbHNlCiAgICAgICAgZm9yIGkgaW4gcmFuZ2UobGVuKHRndF9jZWxscykpOgogICAgICAgICAgICBycyA9IHNyY19jZWxsc1tpXSBpZiBpIDwgbGVuKHNyY19jZWxscykgZWxzZSBbXQogICAgICAgICAgICBydCA9IHRndF9jZWxsc1tpXSBpZiBpIDwgbGVuKHRndF9jZWxscykgZWxzZSBbXQogICAgICAgICAgICBpZiBpc19mb3JtdWxhKHJ0LCBjb2xfaWR4KSBvciBpc19mb3JtdWxhKHJzLCBjb2xfaWR4KToKICAgICAgICAgICAgICAgIHcuYXBwZW5kKE5vbmUpOyBjb250aW51ZQogICAgICAgICAgICBjdiA9IChyc1tjb2xfaWR4XSBpZiBjb2xfaWR4IDwgbGVuKHJzKSBlbHNlIHt9KQogICAgICAgICAgICBjdiA9IGN2LmdldCgiY2FsY3VsYXRlZFZhbHVlIikgaWYgaXNpbnN0YW5jZShjdixkaWN0KSBlbHNlIE5vbmUKICAgICAgICAgICAgdy5hcHBlbmQoY3YgaWYgY3Ygbm90IGluIChOb25lLCIiKSBlbHNlIE5vbmUpCiAgICAgICAgICAgIGlmIGN2IG5vdCBpbiAoTm9uZSwiIiwwKTogaGFzID0gVHJ1ZQogICAgICAgIGlmIG5vdCBoYXM6IGNvbnRpbnVlCiAgICAgICAgd2hpbGUgbGVuKHcpIDwgbGVuKHRndF9jZWxscyk6IHcuYXBwZW5kKE5vbmUpCiAgICAgICAgY2wgPSBjb2xfbGV0dGVyKGNvbF9pZHgpCiAgICAgICAgcnAgPSBzZXNzaW9uLnB1dChXREVTS19CQVNFKyIvcGxhdGZvcm0vdjEvc3ByZWFkc2hlZXRzLyIrdGFyZ2V0X2lkKyIvc2hlZXRzLyIrdGd0X3NpZAogICAgICAgICAgICAgICAgICAgICAgICAgKyIvdmFsdWVzLyIrZiJ7Y2x9MTp7Y2x9e2xlbih3KX0iLAogICAgICAgICAgICAgICAgICAgICAgICAganNvbj17InZhbHVlcyI6W1t2XSBmb3IgdiBpbiB3XX0sIHRpbWVvdXQ9MTIwKQogICAgICAgIGlmIHJwLnN0YXR1c19jb2RlID09IDIwMiBhbmQgcG9sbChycC5oZWFkZXJzLmdldCgiTG9jYXRpb24iLCIiKSk6IG9rICs9IDEKICAgICAgICB0aW1lLnNsZWVwKDAuMikKICAgIHByaW50KGYiICAgIHtva30gY29sdW1uYXMgY29waWFkYXMiKQoKZGVmIGNvcHlfYmxvY2tfc2hlZXQodGFyZ2V0X2lkLCB0Z3Rfc2lkLCBzcmNfY2VsbHMsIHRndF9jZWxscywgc3JjX3N0YXJ0LCBzcmNfZW5kLCB0Z3Rfc3RhcnQsIHRndF9lbmQpOgogICAgIiIiCiAgICBDb3BpYSB1biByYW5nbyBkZSBmaWxhcyBkZWwgZnVlbnRlIGFsIHRhcmdldCAoYmxvcXVlIGEgYmxvcXVlLCDDrW5kaWNlcyBiYXNlLTApLgogICAgU29sbyBlc2NyaWJlIGNlbGRhcyBudW3DqXJpY2FzIG5vLWbDs3JtdWxhIGVuIGVsIHRhcmdldC4KICAgIEFncnVwYSBwb3IgY29sdW1uYSB5IHVzYSBwdXRfY29sX3JhbmdlIHBhcmEgbWluaW1pemFyIGxsYW1hZGFzIGEgbGEgQVBJLgogICAgIiIiCiAgICBibG9ja19oID0gbWluKHNyY19lbmQgLSBzcmNfc3RhcnQsIHRndF9lbmQgLSB0Z3Rfc3RhcnQpCiAgICB3cml0ZV9tYXAgPSB7fSAgICMgY29sX2lkeCDihpIge3RndF9yb3dfaWR4OiB2YWx1ZX0KCiAgICBmb3Igb2Zmc2V0IGluIHJhbmdlKGJsb2NrX2gpOgogICAgICAgIHNpID0gc3JjX3N0YXJ0ICsgb2Zmc2V0CiAgICAgICAgdGkgPSB0Z3Rfc3RhcnQgKyBvZmZzZXQKICAgICAgICBpZiBzaSA+PSBsZW4oc3JjX2NlbGxzKSBvciB0aSA+PSBsZW4odGd0X2NlbGxzKToKICAgICAgICAgICAgYnJlYWsKICAgICAgICByb3dfc3JjID0gc3JjX2NlbGxzW3NpXQogICAgICAgIHJvd190Z3QgPSB0Z3RfY2VsbHNbdGldCiAgICAgICAgZm9yIGNvbCBpbiByYW5nZShtYXgobGVuKHJvd19zcmMpLCBsZW4ocm93X3RndCkpKToKICAgICAgICAgICAgaWYgaXNfZm9ybXVsYShyb3dfdGd0LCBjb2wpOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgdmFsID0gZ2V0X2N2KHJvd19zcmMsIGNvbCkKICAgICAgICAgICAgaWYgbm90IGlzaW5zdGFuY2UodmFsLCAoaW50LCBmbG9hdCkpOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgd3JpdGVfbWFwLnNldGRlZmF1bHQoY29sLCB7fSlbdGldID0gdmFsCgogICAgd3JpdHRlbiA9IDAKICAgIGZvciBjb2xfaWR4LCByb3dfdmFscyBpbiBzb3J0ZWQod3JpdGVfbWFwLml0ZW1zKCkpOgogICAgICAgIGlmIG5vdCByb3dfdmFsczoKICAgICAgICAgICAgY29udGludWUKICAgICAgICBtaW5fcm93ID0gbWluKHJvd192YWxzKQogICAgICAgIG1heF9yb3cgPSBtYXgocm93X3ZhbHMpCiAgICAgICAgdmFsdWVzICA9IFtyb3dfdmFscy5nZXQoaSkgZm9yIGkgaW4gcmFuZ2UobWluX3JvdywgbWF4X3JvdyArIDEpXQogICAgICAgIGlmIGFsbCh2IGlzIE5vbmUgZm9yIHYgaW4gdmFsdWVzKToKICAgICAgICAgICAgY29udGludWUKICAgICAgICBvayA9IHB1dF9jb2xfcmFuZ2UodGFyZ2V0X2lkLCB0Z3Rfc2lkLCBjb2xfaWR4LCBtaW5fcm93LCB2YWx1ZXMsICJibG9jayIpCiAgICAgICAgaWYgb2s6CiAgICAgICAgICAgIHdyaXR0ZW4gKz0gMQogICAgICAgIHRpbWUuc2xlZXAoMC4yKQogICAgcHJpbnQoZiIgICAge3dyaXR0ZW59IGNvbHVtbmFzIGVzY3JpdGFzIikKCiMg4pSA4pSA4pSAIFBST0NFU0FSIFVOIEFSQ0hJVk8g4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACmRlZiBwcm9jZXNzX2ZpbGUodGFyZ2V0X2luZm8sIGFsbF9maWxlcyk6CiAgICBmaWQgICAgPSB0YXJnZXRfaW5mb1siaWQiXQogICAgbmFtZSAgID0gdGFyZ2V0X2luZm9bIm5hbWUiXQogICAgcGFyc2VkID0gdGFyZ2V0X2luZm8KCiAgICBwcmludChmIlxueyfilIAnKjYwfSIpCiAgICBwcmludChmIlByb2Nlc2FuZG86IHtuYW1lfSIpCiAgICBwcmludChmInsn4pSAJyo2MH0iKQoKICAgICMgSG9qYXMgZGVsIHRhcmdldAogICAgdGd0X3NoZWV0cyA9IGdldF9zaGVldHMoZmlkKQogICAgaWYgIkJhc2VzIiBub3QgaW4gdGd0X3NoZWV0czoKICAgICAgICBwcmludCgiICDinJcgU2luIGhvamEgQmFzZXMg4oCUIHNhbHRhbmRvIikKICAgICAgICByZXR1cm4gMCwgMAoKICAgICMgQmFzZXMKICAgIGJhc2VzID0gcmVhZF9iYXNlcyhmaWQsIHRndF9zaGVldHMpCiAgICBwcmludChmIiAgUGVyw61vZG86IHtiYXNlcy5nZXQoJ2N1cnJlbnRfZW5kJywnPycpfSB8IENvbXBhcjoge2Jhc2VzLmdldCgncHJpb3JfZW5kJywnPycpfSIpCgogICAgIyBGdWVudGVzCiAgICBzb3VyY2VzID0gZmluZF9zb3VyY2VfZmlsZXMocGFyc2VkLCBiYXNlcywgYWxsX2ZpbGVzKQoKICAgICMgQ2FyZ2FyIGZ1ZW50ZXMKICAgIHByaW50KCIgIENhcmdhbmRvIGZ1ZW50ZXMuLi4iKQogICAgbG9hZGVkID0gbG9hZF9zb3VyY2VzKHNvdXJjZXMpCgogICAgcGVyaW9kX3JlZiA9IHsKICAgICAgICAiYmFsYW5jZSI6ICAgICAgICBiYXNlcy5nZXQoInByaW9yX2VuZCIsIiIpLAogICAgICAgICJlZXJyIjogICAgICAgICAgIGJhc2VzLmdldCgicHJpb3JfZWVycl9lbmQiLCIiKSwKICAgICAgICAicXVhcnRlcl9wcmV2IjogICBiYXNlcy5nZXQoInByaW9yX3ByZXZfcGVyaW9kX2VuZCIsIiIpLAogICAgICAgICJjdXJyX3N1YnBlcmlvZCI6IGJhc2VzLmdldCgicHJldl9wZXJpb2RfZW5kIiwiIiksCiAgICB9CgogICAgZGVmIGdldF9zcmMoa2V5KToKICAgICAgICBmaWQyID0gc291cmNlcy5nZXQoa2V5KQogICAgICAgIGlmIG5vdCBmaWQyIG9yIGZpZDIgbm90IGluIGxvYWRlZDogcmV0dXJuIE5vbmUsIHt9CiAgICAgICAgcmV0dXJuIGZpZDIsIGxvYWRlZFtmaWQyXVsiY2VsbHMiXQoKICAgIHRvX3Byb2Nlc3MgPSB7bjpzaWQgZm9yIG4sc2lkIGluIHRndF9zaGVldHMuaXRlbXMoKSBpZiBuIG5vdCBpbiBTS0lQX1NIRUVUU30KICAgIG9rX3RvdGFsID0gZXJyX3RvdGFsID0gMAoKICAgIGZvciBzbmFtZSwgc2lkX3QgaW4gdG9fcHJvY2Vzcy5pdGVtcygpOgogICAgICAgIHJlZnJlc2hfdG9rZW4oKQoKICAgICAgICAjIENvcGlhIGRlIGhvamEgdGlwbyA3OQogICAgICAgIGlmIHNuYW1lIGluIEZVTExfQ09QWV9QQUlSUzoKICAgICAgICAgICAgc3JjX25hbWUgPSBGVUxMX0NPUFlfUEFJUlNbc25hbWVdCiAgICAgICAgICAgIF8sIGNtYXAgID0gZ2V0X3NyYygiYmFsYW5jZSIpCiAgICAgICAgICAgIHNyY19jICAgID0gY21hcC5nZXQoc3JjX25hbWUsIFtdKQogICAgICAgICAgICB0Z3RfYyAgICA9IHJlYWRfc2hlZXQoZmlkLCBzaWRfdCkKICAgICAgICAgICAgcHJpbnQoZiIgIFtDT1BJQV0ge3NuYW1lfSIpCiAgICAgICAgICAgIGlmIHNyY19jOiBjb3B5X2RldGFpbF9zaGVldChmaWQsIHNpZF90LCBzcmNfYywgdGd0X2MpCiAgICAgICAgICAgIGVsc2U6ICAgICBwcmludCgiICAgIOKGkiBGdWVudGUgbm8gZW5jb250cmFkYSIpCiAgICAgICAgICAgIGNvbnRpbnVlCgogICAgICAgICMgQ29waWEgZGUgYmxvcXVlIGZpam8gKGVqLiBob2phIDYwKQogICAgICAgIGlmIHNuYW1lIGluIEJMT0NLX0NPUFlfU0hFRVRTOgogICAgICAgICAgICBzcywgc2UsIHRzLCB0ZSA9IEJMT0NLX0NPUFlfU0hFRVRTW3NuYW1lXQogICAgICAgICAgICBfLCBjbWFwID0gZ2V0X3NyYygiYmFsYW5jZSIpCiAgICAgICAgICAgIHNyY19jICAgPSBjbWFwLmdldChzbmFtZSwgW10pCiAgICAgICAgICAgIHRndF9jICAgPSByZWFkX3NoZWV0KGZpZCwgc2lkX3QpCiAgICAgICAgICAgIHByaW50KGYiICBbQkxPUVVFXSB7c25hbWV9IChzcmMge3NzKzF9OntzZX0g4oaSIHRndCB7dHMrMX06e3RlfSkiKQogICAgICAgICAgICBpZiBzcmNfYzogY29weV9ibG9ja19zaGVldChmaWQsIHNpZF90LCBzcmNfYywgdGd0X2MsIHNzLCBzZSwgdHMsIHRlKQogICAgICAgICAgICBlbHNlOiAgICAgcHJpbnQoIiAgICDihpIgRnVlbnRlIG5vIGVuY29udHJhZGEiKQogICAgICAgICAgICBjb250aW51ZQoKICAgICAgICB0Z3RfY2VsbHMgPSByZWFkX3NoZWV0KGZpZCwgc2lkX3QpCiAgICAgICAgaWYgbm90IHRndF9jZWxsczogY29udGludWUKCiAgICAgICAgY29tcF9jb2xzID0gZGV0ZWN0X2NvbXBfY29scyh0Z3RfY2VsbHMsIGJhc2VzKQoKICAgICAgICBpZiBub3QgY29tcF9jb2xzOgogICAgICAgICAgICAjIEludGVudGFyIHBhdHLDs24gZGUgYmxvcXVlcyB2ZXJ0aWNhbGVzIChlai4gaG9qYSAxOSkKICAgICAgICAgICAgYmxvY2tzID0gZGV0ZWN0X3ZlcnRpY2FsX2Jsb2Nrcyh0Z3RfY2VsbHMsIGJhc2VzKQogICAgICAgICAgICBpZiBibG9ja3M6CiAgICAgICAgICAgICAgICBfLCBjbWFwICAgPSBnZXRfc3JjKCJiYWxhbmNlIikKICAgICAgICAgICAgICAgIHNyY19jZWxscyA9IGNtYXAuZ2V0KHNuYW1lKSBvciBjbWFwLmdldChTSEVFVF9BTElBU0VTLmdldChzbmFtZSwgIiIpLCBbXSkKICAgICAgICAgICAgICAgIGlmIHNyY19jZWxsczoKICAgICAgICAgICAgICAgICAgICBwcmludChmIiAgW1ZFUlRJQ0FMXSB7c25hbWV9IikKICAgICAgICAgICAgICAgICAgICBuID0gZmlsbF92ZXJ0aWNhbF9zaGVldChmaWQsIHNpZF90LCB0Z3RfY2VsbHMsIHNyY19jZWxscywgYmxvY2tzLCBiYXNlcykKICAgICAgICAgICAgICAgICAgICBpZiBuOiBva190b3RhbCArPSBuCiAgICAgICAgICAgICAgICAgICAgZWxzZTogcHJpbnQoIiAgICDihpIgU2luIHZhbG9yZXMgZXNjcml0b3MiKQogICAgICAgICAgICBjb250aW51ZQoKICAgICAgICBwcmludChmIiAgW3tzbmFtZX1dIOKAlCB7bGVuKGNvbXBfY29scyl9IGNvbChzKSIpCgogICAgICAgIGZvciBkZXN0X2NvbCwgcGVyaW9kX2tleSBpbiBjb21wX2NvbHMuaXRlbXMoKToKICAgICAgICAgICAgIyBSZWdsYSAxMTogZWwgY29tcGFyYXRpdm8gYmFsYW5jZSAoMzEtMTIpIHNvbG8gc2UgbGxlbmEgY3VhbmRvIGVsCiAgICAgICAgICAgICMgcGVyw61vZG8gYWN0dWFsIGVzIG1hcnpvICgwMykuIEVuIDA2LzA5LzEyIGVzYSBjb2x1bW5hIHlhIHF1ZWTDswogICAgICAgICAgICAjIHBvYmxhZGEgZW4gZWwgY2llcnJlIGRlIG1hcnpvIHkgbm8gc2UgdnVlbHZlIGEgdG9jYXIuCiAgICAgICAgICAgIGlmIHBlcmlvZF9rZXkgPT0gImJhbGFuY2UiIGFuZCBwYXJzZWRbIm1tIl0gIT0gIjAzIjoKICAgICAgICAgICAgICAgIGNvbnRpbnVlCgogICAgICAgICAgICBfLCBjbWFwICAgPSBnZXRfc3JjKHBlcmlvZF9rZXkpCiAgICAgICAgICAgIHNyY19jZWxscyA9IGNtYXAuZ2V0KHNuYW1lLCBbXSkKICAgICAgICAgICAgaWYgbm90IHNyY19jZWxsczogY29udGludWUKCiAgICAgICAgICAgIG9mZnNldCAgPSBmaW5kX29mZnNldCh0Z3RfY2VsbHMsIHNyY19jZWxscywgcGVyaW9kX3JlZi5nZXQocGVyaW9kX2tleSwiIikpCiAgICAgICAgICAgIHNyY19jb2wgPSBkZXN0X2NvbCAtIG9mZnNldAogICAgICAgICAgICBpZiBzcmNfY29sIDwgMDogY29udGludWUKCiAgICAgICAgICAgIHdyaXRlX3ZhbHMgPSBidWlsZF93cml0ZV92YWx1ZXModGd0X2NlbGxzLCBzcmNfY2VsbHMsIGRlc3RfY29sLCBzcmNfY29sKQogICAgICAgICAgICBuID0gc3VtKDEgZm9yIHYgaW4gd3JpdGVfdmFscyBpZiB2IGlzIG5vdCBOb25lKQogICAgICAgICAgICBpZiBuID09IDA6IGNvbnRpbnVlCgogICAgICAgICAgICBvayA9IHB1dF9jb2woZmlkLCBzaWRfdCwgZGVzdF9jb2wsIHdyaXRlX3ZhbHMsIHBlcmlvZF9rZXkpCiAgICAgICAgICAgIGlmIG9rOiBva190b3RhbCArPSAxCiAgICAgICAgICAgIGVsc2U6ICBlcnJfdG90YWwgKz0gMQogICAgICAgICAgICB0aW1lLnNsZWVwKDAuMykKCiAgICBwcmludChmIiAgUmVzdWx0YWRvOiBPSz17b2tfdG90YWx9ICBFUlI9e2Vycl90b3RhbH0iKQogICAgcmV0dXJuIG9rX3RvdGFsLCBlcnJfdG90YWwKCiMg4pSA4pSA4pSAIE1BSU4g4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACmRlZiBtYWluKCk6CiAgICBfdDAgPSB0aW1lLnRpbWUoKQogICAgcHJpbnQoIj0iKjYwKQogICAgcHJpbnQoIkxMRU5BRE8gREUgQ09NUEFSQVRJVk9TIHYyIikKICAgIHByaW50KCI9Iio2MCkKCiAgICAjIE1vZG8gcHJ1ZWJhOiB1c2FyIGFyY2hpdm8gZGUgcHJ1ZWJhIGRpcmVjdGFtZW50ZQogICAgaWYgVEVTVF9NT0RFOgogICAgICAgIHByaW50KGYiXG5bTU9ETyBQUlVFQkFdIEFyY2hpdm86IHtURVNUX0ZJTEVfSUR9IikKICAgICAgICBwcmludChmIiAgRW1wcmVzYToge1RFU1RfQ09ERX0gfCBQZXLDrW9kbzoge1RFU1RfTU19LXtURVNUX1lZWVl9IikKICAgICAgICByZWZyZXNoX3Rva2VuKCkKICAgICAgICBhbGxfZmlsZXMgICAgPSBsb2FkX2FsbF9maWxlcygpCiAgICAgICAgdGFyZ2V0X2ZpbGVzID0gW3sKICAgICAgICAgICAgImlkIjogVEVTVF9GSUxFX0lELCAibmFtZSI6IGYiKHBydWViYSkge1RFU1RfQ09ERX1fe1RFU1RfTU19LXtURVNUX1lZWVl9IiwKICAgICAgICAgICAgImNvZGUiOiBURVNUX0NPREUsICJ0aXBvIjogIklORCIsICJtbSI6IFRFU1RfTU0sICJ5eXl5IjogVEVTVF9ZWVlZLCAic3VmZml4IjogVEVTVF9TVUZGSVgsCiAgICAgICAgfV0KICAgIGVsc2U6CiAgICAgICAgIyBTb2xvIElORCDigJQgQ09OU08gZXhjbHVpZG8KICAgICAgICBwcmludCgpCiAgICAgICAgeXl5eSA9IGlucHV0KCJBw7FvIGRlbCBwZXLDrW9kbyAoZWo6IDIwMjYpOiAiKS5zdHJpcCgpCiAgICAgICAgbW0gICA9IGlucHV0KCJNZXMgZGVsIHBlcsOtb2RvIChlajogMDYpOiAiKS5zdHJpcCgpLnpmaWxsKDIpCiAgICAgICAgdGlwbyA9ICJJTkQiCgogICAgICAgIGlmIG5vdCB5eXl5LmlzZGlnaXQoKSBvciBub3QgbW0uaXNkaWdpdCgpIG9yIG5vdCAoMSA8PSBpbnQobW0pIDw9IDEyKToKICAgICAgICAgICAgcHJpbnQoIkHDsW8gbyBtZXMgaW52w6FsaWRvLiIpCiAgICAgICAgICAgIHJldHVybgoKICAgICAgICBwcmludChmIlxuQnVzY2FuZG8gYXJjaGl2b3MgSU5EIHBhcmEge21tfS17eXl5eX0uLi4iKQogICAgICAgIHJlZnJlc2hfdG9rZW4oKQoKICAgICAgICBhbGxfZmlsZXMgICAgPSBsb2FkX2FsbF9maWxlcygpCiAgICAgICAgdGFyZ2V0X2ZpbGVzID0gZmluZF90YXJnZXRfZmlsZXMobW0sIHl5eXksIHRpcG8sIGFsbF9maWxlcykKCiAgICBpZiBub3QgdGFyZ2V0X2ZpbGVzOgogICAgICAgIHByaW50KGYiTm8gc2UgZW5jb250cmFyb24gYXJjaGl2b3MgRXt7Y29kZX19X0lORF97bW19LXt5eXl5fV9CYXNlIE5vdGFzIHt7c3VmZml4fX0iKQogICAgICAgIHJldHVybgoKICAgIHByaW50KGYiXG5BcmNoaXZvcyBlbmNvbnRyYWRvcyAoe2xlbih0YXJnZXRfZmlsZXMpfSk6IikKICAgIGZvciBpLCB0IGluIGVudW1lcmF0ZSh0YXJnZXRfZmlsZXMsIDEpOgogICAgICAgIHByaW50KGYiICB7aX0uIHt0WyduYW1lJ119IikKCiAgICBpZiBub3QgVEVTVF9NT0RFOgogICAgICAgIGNvbmZpcm0gPSBpbnB1dChmIlxuwr9Qcm9jZXNhciB0b2RvcyAocyksIGVsZWdpciB1bm8gcG9yIHVubyAoZSksIG8gY2FuY2VsYXIgKG4pPyAiKS5zdHJpcCgpLmxvd2VyKCkKICAgICAgICBpZiBjb25maXJtID09ICJuIjoKICAgICAgICAgICAgcHJpbnQoIkNhbmNlbGFkby4iKQogICAgICAgICAgICByZXR1cm4KICAgICAgICBlbGlmIGNvbmZpcm0gPT0gImUiOgogICAgICAgICAgICBzZWxlY2Npb25hZG9zID0gW10KICAgICAgICAgICAgZm9yIHQgaW4gdGFyZ2V0X2ZpbGVzOgogICAgICAgICAgICAgICAgcmVzcCA9IGlucHV0KGYiICDCv1Byb2Nlc2FyIHt0WyduYW1lJ119PyAocy9uKTogIikuc3RyaXAoKS5sb3dlcigpCiAgICAgICAgICAgICAgICBpZiByZXNwID09ICJzIjoKICAgICAgICAgICAgICAgICAgICBzZWxlY2Npb25hZG9zLmFwcGVuZCh0KQogICAgICAgICAgICBpZiBub3Qgc2VsZWNjaW9uYWRvczoKICAgICAgICAgICAgICAgIHByaW50KCJObyBzZSBzZWxlY2Npb27DsyBuaW5nw7puIGFyY2hpdm8uIENhbmNlbGFkby4iKQogICAgICAgICAgICAgICAgcmV0dXJuCiAgICAgICAgICAgIHRhcmdldF9maWxlcyA9IHNlbGVjY2lvbmFkb3MKICAgICAgICAgICAgcHJpbnQoZiJcblByb2Nlc2FuZG8ge2xlbih0YXJnZXRfZmlsZXMpfSBhcmNoaXZvKHMpIHNlbGVjY2lvbmFkbyhzKS4iKQoKICAgICMgUHJvY2VzYXIgY2FkYSBhcmNoaXZvOiBsaW1waWFyIHByaW1lcm8sIGx1ZWdvIGxsZW5hcgogICAgdG90YWxfb2sgPSB0b3RhbF9lcnIgPSAwCiAgICBmb3IgdCBpbiB0YXJnZXRfZmlsZXM6CiAgICAgICAgcHJpbnQoZiJcbiAg4oaSIExpbXBpYW5kbyBjb21wYXJhdGl2b3M6IHt0WyduYW1lJ119IikKICAgICAgICBjbGVhbl9maWxlKHRbImlkIl0sIHRbIm5hbWUiXSkKICAgICAgICBvaywgZXJyID0gcHJvY2Vzc19maWxlKHQsIGFsbF9maWxlcykKICAgICAgICB0b3RhbF9vayAgKz0gb2sKICAgICAgICB0b3RhbF9lcnIgKz0gZXJyCgogICAgZWxhcHNlZCA9IHRpbWUudGltZSgpIC0gX3QwCiAgICBtaW5zLCBzZWNzID0gZGl2bW9kKGludChlbGFwc2VkKSwgNjApCiAgICBwcmludChmIlxueyc9Jyo2MH0iKQogICAgcHJpbnQoZiJSRVNVTUVOIEZJTkFMOiB7bGVuKHRhcmdldF9maWxlcyl9IGFyY2hpdm9zIHByb2Nlc2Fkb3MiKQogICAgcHJpbnQoZiIgIE9wZXJhY2lvbmVzIE9LOiAge3RvdGFsX29rfSIpCiAgICBwcmludChmIiAgRXJyb3JlczogICAgICAgICB7dG90YWxfZXJyfSIpCiAgICBwcmludChmIiAgVGllbXBvIHRvdGFsOiAgICB7bWluc31tIHtzZWNzfXMiKQogICAgcHJpbnQoIj0iKjYwKQoKaWYgX19uYW1lX18gPT0gIl9fbWFpbl9fIjoKICAgIG1haW4oKQo="
).decode("utf-8")

_FLUJO_SRC = base64.b64decode(
    b"IyAtKi0gY29kaW5nOiB1dGYtOCAtKi0KIiIiCkdlbmVyYSBGbHVqb19FZmVjdGl2b188TU0tQUFBQT4ueGxzeCBkZXNkZSBsYSBiYXNlIFNRTCBTZXJ2ZXIgZGUgZUZsdWpvLgoKQWwgZWplY3V0YXJsbyBwcmVndW50YSBxdWUgcGVyaW9kbyBxdWllcmVzIChtdWVzdHJhIGxvcyBkaXNwb25pYmxlcyBlbiBsYQpiYXNlKSB5IGFybWEgZWwgZmx1am8gZGUgbGFzIHNvY2llZGFkZXMgcXVlIHRlbmdhbiBpbmZvcm1lIHBhcmEgZXNlIGNpZXJyZS4KCkhvamFzOgogIDEuIENvbnNvbGlkYWRvICAgICAgICAgICAgIC0gRXN0YWRvIGRlIGZsdWpvIElGMSBwb3Igc29jaWVkYWQKICAyLiBEZXRhbGxlIEN1ZW50YSBDb250YWJsZSAtIEN1ZW50YXMgY29udGFibGVzIGNvbiBEZWJlL0hhYmVyL05ldG8gY29uIHNpZ25vCiAgMy4gVGFibGEgRGluYW1pY2EgICAgICAgICAgLSBQaXZvdGUgc29icmUgZWwgZGV0YWxsZSAocmVxdWllcmUgRXhjZWwgaW5zdGFsYWRvKQoKUmVxdWlzaXRvczoKICBwaXAgaW5zdGFsbCBweW9kYmMgb3BlbnB5eGwgcHl3aW4zMgogIChweXdpbjMyIHNvbG8gZXMgbmVjZXNhcmlvIHBhcmEgbGEgdGFibGEgZGluYW1pY2E7IHNpbiBlbCwgZWwgc2NyaXB0CiAgIGdlbmVyYSBpZ3VhbCBsYXMgZG9zIHByaW1lcmFzIGhvamFzKQoKUmVnbGEgZGUgc2lnbm8gKHZhbGlkYWRhIGNvbnRyYSBsb3MgaW5mb3JtZXMgb2ZpY2lhbGVzIGRlIGVGbHVqbyk6CiAgLSBDdWVudGEgbm9ybWFsOiAgICAgICAgICAgIG5ldG8gPSBIYWJlciAtIERlYmUgIC0+IGxpbmVhIEZJRlJTMQogIC0gQ3VlbnRhIG1peHRhIChGTFVNSVg9U0kpOiBEZWJlIC0+IEZJRlJTMSBjb21vIC1EZWJlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIEhhYmVyIC0+IEZJRlJTMiBjb21vICtIYWJlcgogIC0gRXhjZXBjaW9uOiBsYSBsaW5lYSA0MDEwMTAwIChkaWYuIGRlIGNhbWJpbyBzb2JyZSBlbCBlZmVjdGl2bykgbGEKICAgIGNhbGN1bGEgZUZsdWpvIHBvciByZXZhbG9yaXphY2lvbiBkZWwgc2FsZG8sIG5vIGVzdGEgZW4gX01PVklFLgoiIiIKCmltcG9ydCBvcwppbXBvcnQgcmUKaW1wb3J0IHB5b2RiYwpmcm9tIG9wZW5weXhsIGltcG9ydCBXb3JrYm9vawpmcm9tIG9wZW5weXhsLnN0eWxlcyBpbXBvcnQgRm9udCwgUGF0dGVybkZpbGwsIEJvcmRlciwgU2lkZQpmcm9tIG9wZW5weXhsLnV0aWxzIGltcG9ydCBnZXRfY29sdW1uX2xldHRlcgoKIyAtLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tCiMgQ29uZmlndXJhY2lvbgojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KU0VSVkVSICAgPSByIlNRTC1XLUZFLVNQUC0wMVxGTFVKRUZFQyIgICAjIGxhIGluc3RhbmNpYSBlcyBGTFVKRUZFQyAoY29uIEMgZmluYWwpCkRBVEFCQVNFID0gImZsdWpvX2VmZWN0aXZvMDIiClVTRVIgICAgID0gInVzZXJmamVmZWMiClBBU1NXT1JEID0gb3MuZW52aXJvbi5nZXQoIkVGTFVKT19QV0QiLCAidXNjZWZlY3QyMDE0IikgICMgbWVqb3IgdmlhIHZhcmlhYmxlIGRlIGVudG9ybm8KClRJUE8gPSAiSUYxIgoKVE9EQVNfRU1QUkVTQVMgPSBbCiAgICAiQUdFTkNJQSIsICJBVExBTlRJQ08iLCAiQklOQVJJQSIsICJDQUJPTEVPTkVTIiwgIkNHRUEiLCAiQ0dFQyIsICJDR0VEIiwKICAgICJDR0VHIiwgIkNHRUgiLCAiQ0dFTSIsICJDR0VOIiwgIkNMRyIsICJDT05BRkUiLCAiRTExMSIsICJFMjA1IiwKICAgICJFREVMTUFHIiwgIkVMRUNEQSIsICJFTElRU0EiLCAiRU1FTEFSSSIsICJFTUVMQVQiLCAiRU1FTEFUSU5WIiwKICAgICJFTUVMTk9SVEUiLCAiRU5FUlBMVVMiLCAiR0FTTkFUVVJBTCIsICJHTkhPTERJTkciLCAiR1BHIiwgIkdQR1NPTEFSIiwKICAgICJHUzAwIiwgIklHU0EiLCAiSU5DQV9JIiwgIklOQ0FfSUkiLCAiTk9WQU5FVCIsICJTR0NFIiwgIlRFQ05FVCIsCiAgICAiVFJBTlNFTUVMIiwgIlRSQU5TTkVUIiwgIlZQQUMiLApdCgojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KIyBDb25leGlvbgojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KZGVmIGNvbmVjdGFyKCk6CiAgICBkcml2ZXJzID0gWyJPREJDIERyaXZlciAxOCBmb3IgU1FMIFNlcnZlciIsCiAgICAgICAgICAgICAgICJPREJDIERyaXZlciAxNyBmb3IgU1FMIFNlcnZlciIsCiAgICAgICAgICAgICAgICJTUUwgU2VydmVyIl0KICAgIHVsdGltb19lcnJvciA9IE5vbmUKICAgIGZvciBkcnYgaW4gZHJpdmVyczoKICAgICAgICB0cnk6CiAgICAgICAgICAgIGNzID0gKGYiRFJJVkVSPXt7e2Rydn19fTtTRVJWRVI9e1NFUlZFUn07REFUQUJBU0U9e0RBVEFCQVNFfTsiCiAgICAgICAgICAgICAgICAgIGYiVUlEPXtVU0VSfTtQV0Q9e1BBU1NXT1JEfTtUcnVzdFNlcnZlckNlcnRpZmljYXRlPXllcyIpCiAgICAgICAgICAgIHJldHVybiBweW9kYmMuY29ubmVjdChjcywgdGltZW91dD0xNSkKICAgICAgICBleGNlcHQgcHlvZGJjLkVycm9yIGFzIGU6CiAgICAgICAgICAgIHVsdGltb19lcnJvciA9IGUKICAgIHJhaXNlIFN5c3RlbUV4aXQoZiJObyBzZSBwdWRvIGNvbmVjdGFyIGNvbiBuaW5ndW4gZHJpdmVyIE9EQkM6IHt1bHRpbW9fZXJyb3J9IikKCgojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KIyBTZWxlY2Npb24gZGUgcGVyaW9kbwojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KZGVmIHBlZGlyX21lc19jaWVycmUoKToKICAgICIiIlBpZGUgZWwgbWVzIGRlIGNpZXJyZSAoTU0vQUFBQSkuIEVsIHBlcmlvZG8gc2llbXByZSBlcyBlbCBhY3VtdWxhZG8KICAgIGRlc2RlIGVuZXJvIGRlIGVzZSBhw7FvIGhhc3RhIGVsIG1lcyBpbmRpY2Fkby4iIiIKICAgIHdoaWxlIFRydWU6CiAgICAgICAgdGV4dG8gPSBpbnB1dCgiXG5NZXMgZGUgY2llcnJlIChNTS9BQUFBLCBlai4gMDYvMjAyNik6ICIpLnN0cmlwKCkKICAgICAgICBtID0gcmUubWF0Y2gociJeKFxkezEsMn0pXHMqWy9cLV1ccyooXGR7NH0pJCIsIHRleHRvKQogICAgICAgIGlmIG06CiAgICAgICAgICAgIG1lcywgYW5vID0gaW50KG0uZ3JvdXAoMSkpLCBpbnQobS5ncm91cCgyKSkKICAgICAgICAgICAgaWYgMSA8PSBtZXMgPD0gMTI6CiAgICAgICAgICAgICAgICByZXR1cm4gZiIwMS97YW5vfSIsIGYie21lczowMmR9L3thbm99IgogICAgICAgIHByaW50KCJGb3JtYXRvIG5vIHZhbGlkby4gVXNhIE1NL0FBQUEsIHBvciBlamVtcGxvIDA2LzIwMjYuIikKCgpkZWYgYnVzY2FyX3NvY2llZGFkZXMoY3VyLCBmZWNoYV9pbmksIGZlY2hhX2Zpbik6CiAgICAiIiJEZXZ1ZWx2ZSBsYXMgc29jaWVkYWRlcyBxdWUgdGllbmVuIGluZm9ybWUgSUYxIHBhcmEgZXNlIHBlcmlvZG8uIiIiCiAgICBlbmNvbnRyYWRhcyA9IFtdCiAgICBmb3IgZW1wIGluIFRPREFTX0VNUFJFU0FTOgogICAgICAgIHRyeToKICAgICAgICAgICAgY3VyLmV4ZWN1dGUoCiAgICAgICAgICAgICAgICBmIlNFTEVDVCBDT1VOVCgqKSBGUk9NIHtlbXB9X0ZMVUpPUyAiCiAgICAgICAgICAgICAgICBmIldIRVJFIFRJUE9GTFVKTz0/IEFORCBGRUNIQUlOST0/IEFORCBGRUNIQUZJTj0/IiwKICAgICAgICAgICAgICAgIFRJUE8sIGZlY2hhX2luaSwgZmVjaGFfZmluKQogICAgICAgICAgICBpZiBjdXIuZmV0Y2hvbmUoKVswXSA+IDA6CiAgICAgICAgICAgICAgICBlbmNvbnRyYWRhcy5hcHBlbmQoZW1wKQogICAgICAgIGV4Y2VwdCBweW9kYmMuRXJyb3I6CiAgICAgICAgICAgIGNvbnRpbnVlICAjIHRhYmxhIGluZXhpc3RlbnRlIG8gc2luIHBlcm1pc28KICAgIHJldHVybiBlbmNvbnRyYWRhcwoKCmRlZiBidXNjYXJfcHJlbGltaW5hcmVzKGN1ciwgZmVjaGFfZmluLCBleGNsdWlyKToKICAgICIiIlNvY2llZGFkZXMgU0lOIGluZm9ybWUgZ3VhcmRhZG8gcGVybyBDT04gbW92aW1pZW50b3MgY2FyZ2Fkb3MgZW4KICAgIF9NT1ZJRSBwYXJhIGVsIHBlcmlvZG8gKGVsIGZsdWpvIHNlIHB1ZWRlIGNhbGN1bGFyIGVuIGZvcm1hIHByZWxpbWluYXIpLiIiIgogICAgbWVzX2ZpbiwgYW5vID0gKGludCh4KSBmb3IgeCBpbiBmZWNoYV9maW4uc3BsaXQoIi8iKSkKICAgIGVuY29udHJhZGFzID0gW10KICAgIGZvciBlbXAgaW4gVE9EQVNfRU1QUkVTQVM6CiAgICAgICAgaWYgZW1wIGluIGV4Y2x1aXI6CiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgdHJ5OgogICAgICAgICAgICBjdXIuZXhlY3V0ZSgKICAgICAgICAgICAgICAgIGYiU0VMRUNUIENPVU5UKCopIEZST00ge2VtcH1fTU9WSUUgIgogICAgICAgICAgICAgICAgZiJXSEVSRSBBTk89PyBBTkQgTUVTIEJFVFdFRU4gMSBBTkQgPyIsIGFubywgbWVzX2ZpbikKICAgICAgICAgICAgaWYgY3VyLmZldGNob25lKClbMF0gPiAwOgogICAgICAgICAgICAgICAgZW5jb250cmFkYXMuYXBwZW5kKGVtcCkKICAgICAgICBleGNlcHQgcHlvZGJjLkVycm9yOgogICAgICAgICAgICBjb250aW51ZQogICAgcmV0dXJuIGVuY29udHJhZGFzCgoKZGVmIGVsZWdpcl9wZXJpb2RvKGN1cik6CiAgICAiIiJQaWRlIGVsIG1lcyBkZSBjaWVycmUgeSBtdWVzdHJhIGxhcyBzb2NpZWRhZGVzIGVuY29udHJhZGFzLgogICAgRGV2dWVsdmUgKGZlY2hhX2luaSwgZmVjaGFfZmluLCBbZW1wcmVzYXMgY29uIGluZm9ybWVdLAogICAgW2VtcHJlc2FzIHByZWxpbWluYXJlcyBkZXNkZSBtb3ZpbWllbnRvc10pLiIiIgogICAgd2hpbGUgVHJ1ZToKICAgICAgICBmZWNoYV9pbmksIGZlY2hhX2ZpbiA9IHBlZGlyX21lc19jaWVycmUoKQogICAgICAgIHByaW50KGYiQnVzY2FuZG8gaW5mb3JtZXMgSUYxIGRlbCBwZXJpb2RvIHtmZWNoYV9pbml9IC0+IHtmZWNoYV9maW59Li4uIikKICAgICAgICBvZmljaWFsZXMgPSBidXNjYXJfc29jaWVkYWRlcyhjdXIsIGZlY2hhX2luaSwgZmVjaGFfZmluKQogICAgICAgIHByZWxpbWluYXJlcyA9IGJ1c2Nhcl9wcmVsaW1pbmFyZXMoY3VyLCBmZWNoYV9maW4sIHNldChvZmljaWFsZXMpKQoKICAgICAgICBpZiBub3Qgb2ZpY2lhbGVzIGFuZCBub3QgcHJlbGltaW5hcmVzOgogICAgICAgICAgICBwcmludCgiTmluZ3VuYSBzb2NpZWRhZCB0aWVuZSBpbmZvcm1lIG5pIG1vdmltaWVudG9zIHBhcmEgZXNlICIKICAgICAgICAgICAgICAgICAgImNpZXJyZS4gUHJ1ZWJhIGNvbiBvdHJvIG1lcy4iKQogICAgICAgICAgICBjb250aW51ZQoKICAgICAgICBpZiBvZmljaWFsZXM6CiAgICAgICAgICAgIHByaW50KGYiXG5Tb2NpZWRhZGVzIGNvbiBpbmZvcm1lIG9maWNpYWwgKHtsZW4ob2ZpY2lhbGVzKX0pOiIpCiAgICAgICAgICAgIGZvciBlbXAgaW4gb2ZpY2lhbGVzOgogICAgICAgICAgICAgICAgcHJpbnQoZiIgIC0ge2VtcH0iKQogICAgICAgIGVsc2U6CiAgICAgICAgICAgIHByaW50KCJcbk5pbmd1bmEgc29jaWVkYWQgdGllbmUgaW5mb3JtZSBvZmljaWFsIGd1YXJkYWRvICIKICAgICAgICAgICAgICAgICAgInBhcmEgZXNlIGNpZXJyZS4iKQoKICAgICAgICBpbmNsdWlkYXMgPSBbXQogICAgICAgIGlmIHByZWxpbWluYXJlczoKICAgICAgICAgICAgcHJpbnQoZiJcblNvY2llZGFkZXMgU0lOIGluZm9ybWUgZ3VhcmRhZG8gcGVybyBDT04gbW92aW1pZW50b3MgIgogICAgICAgICAgICAgICAgICBmImNhcmdhZG9zICh7bGVuKHByZWxpbWluYXJlcyl9KToiKQogICAgICAgICAgICBmb3IgZW1wIGluIHByZWxpbWluYXJlczoKICAgICAgICAgICAgICAgIHByaW50KGYiICAtIHtlbXB9IikKICAgICAgICAgICAgcmVzcCA9IGlucHV0KCJcbsK/SW5jbHVpcmxhcyBjb24gZmx1am8gUFJFTElNSU5BUiBjYWxjdWxhZG8gZGVzZGUgIgogICAgICAgICAgICAgICAgICAgICAgICAgImxvcyBtb3ZpbWllbnRvcz8gKHMvbik6ICIpLnN0cmlwKCkubG93ZXIoKQogICAgICAgICAgICBpZiByZXNwIGluICgicyIsICJzaSIsICJzw60iLCAieSIpOgogICAgICAgICAgICAgICAgaW5jbHVpZGFzID0gcHJlbGltaW5hcmVzCgogICAgICAgIGlmIG9maWNpYWxlcyBvciBpbmNsdWlkYXM6CiAgICAgICAgICAgIHJldHVybiBmZWNoYV9pbmksIGZlY2hhX2Zpbiwgb2ZpY2lhbGVzLCBpbmNsdWlkYXMKICAgICAgICBwcmludCgiTm8gcXVlZG8gbmluZ3VuYSBzb2NpZWRhZCBzZWxlY2Npb25hZGEuIFBydWViYSBkZSBudWV2by4iKQoKCiMgLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLQojIEV4dHJhY2Npb24KIyAtLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tClJFX0NVRU5UQV9GTFVKTyA9IHJlLmNvbXBpbGUociJeWzEyM11cZHs2fSQiKQoKUEFUUk9ORVNfU1VCVE9UQUwgPSBbCiAgICAoIk9QRVIiLCAgICByZS5jb21waWxlKHIiTmV0b3MuKk9wZXJhY2kiLCAgICAgICAgICAgICAgcmUuSSkpLAogICAgKCJJTlYiLCAgICAgcmUuY29tcGlsZShyIk5ldG9zLipJbnZlcnNpIiwgICAgICAgICAgICAgIHJlLkkpKSwKICAgICgiRklOIiwgICAgIHJlLmNvbXBpbGUociJOZXRvcy4qRmluYW5jaWFjaSIsICAgICAgICAgICByZS5JKSksCiAgICAoIkRJRkMiLCAgICByZS5jb21waWxlKHIiVmFyaWFjaW9uZXMgZW4gbGFzIFRhc2FzIiwgICAgcmUuSSkpLAogICAgKCJWQVJTVEMiLCAgcmUuY29tcGlsZShyImFudGVzIGRlbCBlZmVjdG8iLCAgICAgICAgICAgIHJlLkkpKSwKICAgICgiVkFSTkVUQSIsIHJlLmNvbXBpbGUociJJbmNyZW1lbnRvIFwoRGlzbWludWNpLm5cKSBkZSBlZmVjdGl2byIsIHJlLkkpKSwKICAgICgiU0lOSSIsICAgIHJlLmNvbXBpbGUociJTYWxkbyBJbmljaWFsIiwgICAgICAgICAgICAgICByZS5JKSksCiAgICAoIlNGSU4iLCAgICByZS5jb21waWxlKHIiU2FsZG8gRmluYWwiLCAgICAgICAgICAgICAgICAgcmUuSSkpLApdCgoKZGVmIGV4dHJhZXJfaW5mb3JtZShjdXIsIGVtcCwgZmVjaGFfaW5pLCBmZWNoYV9maW4pOgogICAgIiIiTGVlIGVsIGluZm9ybWUgSUYxIHJlbmRlcml6YWRvOiB2YWxvcmVzIHBvciBsaW5lYSB5IHN1YnRvdGFsZXMuIiIiCiAgICBsaW5lYXMsIHN1YnRvdGFsZXMgPSB7fSwge30KICAgIGN1ci5leGVjdXRlKAogICAgICAgIGYiU0VMRUNUIExUUklNKFJUUklNKENPTFVNTkExKSksIExUUklNKFJUUklNKENPTFVNTkEyKSksICIKICAgICAgICBmIkxUUklNKFJUUklNKENPTFVNTkE0KSkgRlJPTSB7ZW1wfV9GTFVKT1MgIgogICAgICAgIGYiV0hFUkUgVElQT0ZMVUpPPT8gQU5EIEZFQ0hBSU5JPT8gQU5EIEZFQ0hBRklOPT8gT1JERVIgQlkgRlBPU0lDSU9OIiwKICAgICAgICBUSVBPLCBmZWNoYV9pbmksIGZlY2hhX2ZpbikKICAgIGZvciBjMSwgYzIsIGM0IGluIGN1ci5mZXRjaGFsbCgpOgogICAgICAgIGlmIG5vdCBjNDoKICAgICAgICAgICAgY29udGludWUKICAgICAgICB0cnk6CiAgICAgICAgICAgIHZhbCA9IGZsb2F0KGM0KQogICAgICAgIGV4Y2VwdCBWYWx1ZUVycm9yOgogICAgICAgICAgICBjb250aW51ZQogICAgICAgIGlmIFJFX0NVRU5UQV9GTFVKTy5tYXRjaChjMSBvciAiIik6CiAgICAgICAgICAgIGxpbmVhc1tjMV0gPSBsaW5lYXMuZ2V0KGMxLCAwLjApICsgdmFsCiAgICAgICAgZWxzZToKICAgICAgICAgICAgZm9yIGNsYXZlLCBwYXRyb24gaW4gUEFUUk9ORVNfU1VCVE9UQUw6CiAgICAgICAgICAgICAgICBpZiBwYXRyb24uc2VhcmNoKGMyIG9yICIiKToKICAgICAgICAgICAgICAgICAgICBzdWJ0b3RhbGVzW2NsYXZlXSA9IHZhbAogICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICByZXR1cm4gbGluZWFzLCBzdWJ0b3RhbGVzCgoKZGVmIGV4dHJhZXJfbm9tYnJlc19saW5lYXMoY3VyLCBlbXByZXNhcywgZmVjaGFfaW5pLCBmZWNoYV9maW4pOgogICAgIiIiTm9tYnJlcyBJRlJTIGRlIGNhZGEgbGluZWEsIHRvbWFkb3MgZGUgbG9zIGluZm9ybWVzIElGMSByZWFsZXMKICAgIChsYSB0YWJsYSBFU1RGTFVKTyB0aWVuZSBsYSBwbGFudGlsbGEgYW50aWd1YSBTVlMgeSBhbGd1bm9zIGNvZGlnb3MKICAgIHNlIHJldXRpbGl6YW4gY29uIG90cm8gc2lnbmlmaWNhZG8pLiBTaSBlbCBwZXJpb2RvIGVsZWdpZG8gbm8gdGllbmUKICAgIGluZm9ybWVzLCBzZSBjb21wbGVtZW50YSBjb24gaW5mb3JtZXMgSUYxIGRlIGN1YWxxdWllciBwZXJpb2RvLiIiIgogICAgbm9tYnJlcyA9IHt9CgogICAgZGVmIHJlY29sZWN0YXIoZW1wLCBjb25fcGVyaW9kbyk6CiAgICAgICAgaWYgY29uX3BlcmlvZG86CiAgICAgICAgICAgIGN1ci5leGVjdXRlKAogICAgICAgICAgICAgICAgZiJTRUxFQ1QgTFRSSU0oUlRSSU0oQ09MVU1OQTEpKSwgTFRSSU0oUlRSSU0oQ09MVU1OQTIpKSAiCiAgICAgICAgICAgICAgICBmIkZST00ge2VtcH1fRkxVSk9TIFdIRVJFIFRJUE9GTFVKTz0/IEFORCBGRUNIQUlOST0/IEFORCBGRUNIQUZJTj0/IiwKICAgICAgICAgICAgICAgIFRJUE8sIGZlY2hhX2luaSwgZmVjaGFfZmluKQogICAgICAgIGVsc2U6CiAgICAgICAgICAgIGN1ci5leGVjdXRlKAogICAgICAgICAgICAgICAgZiJTRUxFQ1QgTFRSSU0oUlRSSU0oQ09MVU1OQTEpKSwgTFRSSU0oUlRSSU0oQ09MVU1OQTIpKSAiCiAgICAgICAgICAgICAgICBmIkZST00ge2VtcH1fRkxVSk9TIFdIRVJFIFRJUE9GTFVKTz0/IiwgVElQTykKICAgICAgICBmb3IgYzEsIGMyIGluIGN1ci5mZXRjaGFsbCgpOgogICAgICAgICAgICBpZiBSRV9DVUVOVEFfRkxVSk8ubWF0Y2goYzEgb3IgIiIpIGFuZCBjMSBub3QgaW4gbm9tYnJlczoKICAgICAgICAgICAgICAgIG5vbWJyZSA9IHJlLnNwbGl0KHIiXHN7Myx9IiwgYzIgb3IgIiIpWzBdLnN0cmlwKCkKICAgICAgICAgICAgICAgIGlmIG5vbWJyZToKICAgICAgICAgICAgICAgICAgICBub21icmVzW2MxXSA9IG5vbWJyZQoKICAgIGZvciBlbXAgaW4gZW1wcmVzYXM6CiAgICAgICAgcmVjb2xlY3RhcihlbXAsIFRydWUpCiAgICAjIGNvbXBsZW1lbnRvIGdsb2JhbDogY29kaWdvcyBxdWUgYXVuIG5vIHRlbmdhbiBub21icmUKICAgIGZvciBlbXAgaW4gVE9EQVNfRU1QUkVTQVM6CiAgICAgICAgdHJ5OgogICAgICAgICAgICByZWNvbGVjdGFyKGVtcCwgRmFsc2UpCiAgICAgICAgZXhjZXB0IHB5b2RiYy5FcnJvcjoKICAgICAgICAgICAgY29udGludWUKICAgIHJldHVybiBub21icmVzCgoKZGVmIGZsdWpvX3ByZWxpbWluYXIoZGV0YWxsZV9lbXApOgogICAgIiIiQ2FsY3VsYSBsaW5lYXMgeSBzdWJ0b3RhbGVzIGRlc2RlIGVsIGRldGFsbGUgZGUgbW92aW1pZW50b3MKICAgIChwYXJhIHNvY2llZGFkZXMgc2luIGluZm9ybWUgb2ZpY2lhbCkuIE5vIGluY2x1eWUgc2FsZG9zIGRlIGNhamE7CiAgICBsYSBkaWYuIGRlIGNhbWJpbyBzb2xvIHJlY29nZSBsbyBjb250YWJpbGl6YWRvIGVuIGN1ZW50YXMgbWFwZWFkYXMuIiIiCiAgICBsaW5lYXMsIHN1YnRvdGFsZXMgPSB7fSwge30KICAgIGZvciAoX2VtcCwgY29kLCBfbm9tZiwgX2N0YSwgX25vbSwgX21vdnMsIF9kLCBfaCwgbmV0bykgaW4gZGV0YWxsZV9lbXA6CiAgICAgICAgaWYgbm90IFJFX0NVRU5UQV9GTFVKTy5tYXRjaChjb2QpIGFuZCBub3QgY29kLnN0YXJ0c3dpdGgoIjQiKToKICAgICAgICAgICAgY29udGludWUKICAgICAgICBsaW5lYXNbY29kXSA9IGxpbmVhcy5nZXQoY29kLCAwLjApICsgbmV0bwogICAgb3BlciA9IHN1bSh2IGZvciBrLCB2IGluIGxpbmVhcy5pdGVtcygpIGlmIGsuc3RhcnRzd2l0aCgiMSIpKQogICAgaW52ICA9IHN1bSh2IGZvciBrLCB2IGluIGxpbmVhcy5pdGVtcygpIGlmIGsuc3RhcnRzd2l0aCgiMiIpKQogICAgZmluICA9IHN1bSh2IGZvciBrLCB2IGluIGxpbmVhcy5pdGVtcygpIGlmIGsuc3RhcnRzd2l0aCgiMyIpKQogICAgZGlmYyA9IHN1bSh2IGZvciBrLCB2IGluIGxpbmVhcy5pdGVtcygpIGlmIGsuc3RhcnRzd2l0aCgiNCIpKQogICAgc3VidG90YWxlc1siT1BFUiJdID0gb3BlcgogICAgc3VidG90YWxlc1siSU5WIl0gPSBpbnYKICAgIHN1YnRvdGFsZXNbIkZJTiJdID0gZmluCiAgICBzdWJ0b3RhbGVzWyJWQVJTVEMiXSA9IG9wZXIgKyBpbnYgKyBmaW4KICAgIGlmIGRpZmM6CiAgICAgICAgc3VidG90YWxlc1siRElGQyJdID0gZGlmYwogICAgc3VidG90YWxlc1siVkFSTkVUQSJdID0gb3BlciArIGludiArIGZpbiArIGRpZmMKICAgICMgc2luIFNJTkkvU0ZJTjogbG9zIHNhbGRvcyBkZSBjYWphIG5vIGVzdGFuIGVuIF9NT1ZJRQogICAgbGluZWFzID0ge2s6IHYgZm9yIGssIHYgaW4gbGluZWFzLml0ZW1zKCkgaWYgbm90IGsuc3RhcnRzd2l0aCgiNCIpfQogICAgcmV0dXJuIGxpbmVhcywgc3VidG90YWxlcwoKCmRlZiBleHRyYWVyX2RldGFsbGUoY3VyLCBlbXAsIG5vbWJyZXNfbGluZWFzLCBmZWNoYV9pbmksIGZlY2hhX2Zpbik6CiAgICAiIiJBZ3JlZ2EgX01PVklFIHBvciBjdWVudGEgKG1lc2VzIGRlbCBwZXJpb2RvKSB5IGFwbGljYSBsYSByZWdsYSBkZSBzaWduby4iIiIKICAgIG1lc19pbmksIGFub19pbmkgPSAoaW50KHgpIGZvciB4IGluIGZlY2hhX2luaS5zcGxpdCgiLyIpKQogICAgbWVzX2ZpbiwgYW5vX2ZpbiA9IChpbnQoeCkgZm9yIHggaW4gZmVjaGFfZmluLnNwbGl0KCIvIikpCiAgICBpZiBhbm9faW5pICE9IGFub19maW46CiAgICAgICAgIyBwZXJpb2RvIGNydXphIGVsIGHDsW86IGZpbHRyYXIgcG9yIHJhbmdvIGRlIGZlY2hhcyBjb21wbGV0bwogICAgICAgIGNvbmRpY2lvbiA9ICgiKChtLkFOTyA9ID8gQU5EIG0uTUVTID49ID8pIE9SIChtLkFOTyA9ID8gQU5EIG0uTUVTIDw9ID8pICIKICAgICAgICAgICAgICAgICAgICAgIk9SIChtLkFOTyA+ID8gQU5EIG0uQU5PIDwgPykpIikKICAgICAgICBwYXJhbXMgPSAoYW5vX2luaSwgbWVzX2luaSwgYW5vX2ZpbiwgbWVzX2ZpbiwgYW5vX2luaSwgYW5vX2ZpbikKICAgIGVsc2U6CiAgICAgICAgY29uZGljaW9uID0gIm0uQU5PID0gPyBBTkQgbS5NRVMgQkVUV0VFTiA/IEFORCA/IgogICAgICAgIHBhcmFtcyA9IChhbm9faW5pLCBtZXNfaW5pLCBtZXNfZmluKQoKICAgIGZpbGFzID0gW10KICAgIGN1ci5leGVjdXRlKGYiIiIKICAgICAgICBTRUxFQ1QgYy5DT0RDVEEsIExUUklNKFJUUklNKGMuTk9NQ1RBKSksCiAgICAgICAgICAgICAgIExUUklNKFJUUklNKElTTlVMTChjLkZJRlJTMSwnJykpKSwgTFRSSU0oUlRSSU0oSVNOVUxMKGMuRklGUlMyLCcnKSkpLAogICAgICAgICAgICAgICBMVFJJTShSVFJJTShJU05VTEwoYy5GTFVNSVgsJycpKSksCiAgICAgICAgICAgICAgIFNVTShDQVNFIFdIRU4gbS5USVBPTU9WPSdEJyBUSEVOIG0uTU9OVE8gRUxTRSAwIEVORCksCiAgICAgICAgICAgICAgIFNVTShDQVNFIFdIRU4gbS5USVBPTU9WPSdIJyBUSEVOIG0uTU9OVE8gRUxTRSAwIEVORCksCiAgICAgICAgICAgICAgIFNVTShDQVNFIFdIRU4gbS5USVBPTU9WPSdEJyBUSEVOIDEgRUxTRSAwIEVORCksCiAgICAgICAgICAgICAgIFNVTShDQVNFIFdIRU4gbS5USVBPTU9WPSdIJyBUSEVOIDEgRUxTRSAwIEVORCkKICAgICAgICBGUk9NIHtlbXB9X01PVklFIG0KICAgICAgICBKT0lOIHtlbXB9X0NVRU5UQVMgYyBPTiBjLkNPRENUQSA9IG0uQ1VFTlRBCiAgICAgICAgV0hFUkUge2NvbmRpY2lvbn0KICAgICAgICBHUk9VUCBCWSBjLkNPRENUQSwgTFRSSU0oUlRSSU0oYy5OT01DVEEpKSwgYy5GSUZSUzEsIGMuRklGUlMyLCBjLkZMVU1JWAogICAgICAgICIiIiwgKnBhcmFtcykKICAgIGZvciBjb2QsIG5vbSwgZjEsIGYyLCBtaXgsIGRlYmUsIGhhYmVyLCBuZCwgbmggaW4gY3VyLmZldGNoYWxsKCk6CiAgICAgICAgY29kID0gY29kLnN0cmlwKCkKICAgICAgICBpZiBtaXggPT0gIlNJIiBhbmQgZjI6CiAgICAgICAgICAgIGZpbGFzLmFwcGVuZCgoZW1wLCBmMSwgbm9tYnJlc19saW5lYXMuZ2V0KGYxLCAiIiksIGNvZCwgbm9tLAogICAgICAgICAgICAgICAgICAgICAgICAgIG5kLCBkZWJlLCAwLjAsIC1kZWJlKSkKICAgICAgICAgICAgZmlsYXMuYXBwZW5kKChlbXAsIGYyLCBub21icmVzX2xpbmVhcy5nZXQoZjIsICIiKSwgY29kLCBub20sCiAgICAgICAgICAgICAgICAgICAgICAgICAgbmgsIDAuMCwgaGFiZXIsIGhhYmVyKSkKICAgICAgICBlbHNlOgogICAgICAgICAgICBsaW5lYSA9IGYxIGlmIGYxIGVsc2UgIihzaW4gbWFwZW8pIgogICAgICAgICAgICBmaWxhcy5hcHBlbmQoKGVtcCwgbGluZWEsIG5vbWJyZXNfbGluZWFzLmdldChsaW5lYSwgIiIpLCBjb2QsIG5vbSwKICAgICAgICAgICAgICAgICAgICAgICAgICBuZCArIG5oLCBkZWJlLCBoYWJlciwgaGFiZXIgLSBkZWJlKSkKICAgIHJldHVybiBmaWxhcwoKCiMgLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLQojIEVzY3JpdHVyYSBFeGNlbCAob3BlbnB5eGwpCiMgLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLQpGTVRfTlVNICAgPSAiIywjIzA7KCMsIyMwKSIKRl9USVRVTE8gID0gRm9udChib2xkPVRydWUsIHNpemU9MTMpCkZfTkVHUklUQSA9IEZvbnQoYm9sZD1UcnVlKQpGX0hEUiAgICAgPSBGb250KGJvbGQ9VHJ1ZSwgY29sb3I9IkZGRkZGRiIpCkZJTExfSERSICA9IFBhdHRlcm5GaWxsKCJzb2xpZCIsIGZnQ29sb3I9IjMzMzMzMyIpCkZJTExfU0VDICA9IFBhdHRlcm5GaWxsKCJzb2xpZCIsIGZnQ29sb3I9IkU2RTZFNiIpCkJPUkRFX1RPVCA9IEJvcmRlcih0b3A9U2lkZShzdHlsZT0idGhpbiIpLCBib3R0b209U2lkZShzdHlsZT0idGhpbiIpKQoKTUVTRVMgPSB7MTogImVuZXJvIiwgMjogImZlYnJlcm8iLCAzOiAibWFyem8iLCA0OiAiYWJyaWwiLCA1OiAibWF5byIsCiAgICAgICAgIDY6ICJqdW5pbyIsIDc6ICJqdWxpbyIsIDg6ICJhZ29zdG8iLCA5OiAic2VwdGllbWJyZSIsCiAgICAgICAgIDEwOiAib2N0dWJyZSIsIDExOiAibm92aWVtYnJlIiwgMTI6ICJkaWNpZW1icmUifQoKCmRlZiBob2phX2NvbnNvbGlkYWRvKHdiLCBlbXByZXNhcywgbGluZWFzX2VtcCwgc3VidF9lbXAsIG5vbWJyZXMsCiAgICAgICAgICAgICAgICAgICAgIGZlY2hhX2luaSwgZmVjaGFfZmluLCBwcmVsaW1pbmFyZXM9KCkpOgogICAgd3MgPSB3Yi5hY3RpdmUKICAgIHdzLnRpdGxlID0gIkNvbnNvbGlkYWRvIgogICAgbmNvbCA9IDIgKyBsZW4oZW1wcmVzYXMpCiAgICBwcmVsaW1pbmFyZXMgPSBzZXQocHJlbGltaW5hcmVzKQoKICAgIG1pLCBhaSA9IChpbnQoeCkgZm9yIHggaW4gZmVjaGFfaW5pLnNwbGl0KCIvIikpCiAgICBtZiwgYWYgPSAoaW50KHgpIGZvciB4IGluIGZlY2hhX2Zpbi5zcGxpdCgiLyIpKQogICAgc3VidGl0dWxvID0gKGYiQWN1bXVsYWRvIGRlbCAxIGRlIHtNRVNFU1ttaV19IGRlIHthaX0gYWwgdWx0aW1vIGRpYSBkZSAiCiAgICAgICAgICAgICAgICAgZiJ7TUVTRVNbbWZdfSBkZSB7YWZ9IChjaWZyYXMgZW4gQ0xQKSIpCgogICAgd3MuY2VsbCgxLCAxLCAiRVNUQURPIERFIEZMVUpPIERFIEVGRUNUSVZPIElGUlMgLSBNZXRvZG8gRGlyZWN0byIpLmZvbnQgPSBGX1RJVFVMTwogICAgd3MuY2VsbCgyLCAxLCBzdWJ0aXR1bG8pLmZvbnQgPSBGb250KGl0YWxpYz1UcnVlKQogICAgaWYgcHJlbGltaW5hcmVzOgogICAgICAgIHdzLmNlbGwoMywgMSwgIigqKSBQUkVMSU1JTkFSOiBjYWxjdWxhZG8gZGVzZGUgbG9zIG1vdmltaWVudG9zICIKICAgICAgICAgICAgICAgICAgICAgICJjYXJnYWRvczsgc2luIGluZm9ybWUgb2ZpY2lhbCBlbiBlRmx1am8sIHNpbiBzYWxkb3MgIgogICAgICAgICAgICAgICAgICAgICAgImluaWNpYWwvZmluYWwgbmkgZGlmLiBkZSBjYW1iaW8gcG9yIHJldmFsb3JpemFjaW9uLiIKICAgICAgICAgICAgICAgICkuZm9udCA9IEZvbnQoaXRhbGljPVRydWUsIHNpemU9OSwgY29sb3I9IkIwMDAwMCIpCgogICAgZmlsYSA9IDQKICAgIHdzLmNlbGwoZmlsYSwgMSwgIkNvZGlnbyIpCiAgICB3cy5jZWxsKGZpbGEsIDIsICJDb25jZXB0byIpCiAgICBmb3IgaSwgZW1wIGluIGVudW1lcmF0ZShlbXByZXNhcyk6CiAgICAgICAgZXRpcXVldGEgPSBlbXAgKyAiICgqKSIgaWYgZW1wIGluIHByZWxpbWluYXJlcyBlbHNlIGVtcAogICAgICAgIHdzLmNlbGwoZmlsYSwgMyArIGksIGV0aXF1ZXRhKQogICAgZm9yIGMgaW4gcmFuZ2UoMSwgbmNvbCArIDEpOgogICAgICAgIHdzLmNlbGwoZmlsYSwgYykuZm9udCA9IEZfSERSCiAgICAgICAgd3MuY2VsbChmaWxhLCBjKS5maWxsID0gRklMTF9IRFIKICAgIGZpbGEgKz0gMQoKICAgIGNvZGlnb3MgPSBzb3J0ZWQoe2MgZm9yIGQgaW4gbGluZWFzX2VtcC52YWx1ZXMoKSBmb3IgYyBpbiBkfSkKICAgIHNlY2Npb25lcyA9IFsoIjEiLCAiRkxVSk8gREUgT1BFUkFDSU9OIiwgICAgIk9QRVIiLCAiRmx1am8gbmV0byBkZSBhY3RpdmlkYWRlcyBkZSBPcGVyYWNpb24iKSwKICAgICAgICAgICAgICAgICAoIjIiLCAiRkxVSk8gREUgSU5WRVJTSU9OIiwgICAgIklOViIsICAiRmx1am8gbmV0byBkZSBhY3RpdmlkYWRlcyBkZSBJbnZlcnNpb24iKSwKICAgICAgICAgICAgICAgICAoIjMiLCAiRkxVSk8gREUgRklOQU5DSUFDSU9OIiwgIkZJTiIsICAiRmx1am8gbmV0byBkZSBhY3RpdmlkYWRlcyBkZSBGaW5hbmNpYWNpb24iKV0KCiAgICBmb3IgcHJlZmlqbywgdGl0dWxvLCBjbGF2ZSwgZXRpcXVldGEgaW4gc2VjY2lvbmVzOgogICAgICAgIHdzLmNlbGwoZmlsYSwgMiwgdGl0dWxvKS5mb250ID0gRl9ORUdSSVRBCiAgICAgICAgZm9yIGMgaW4gcmFuZ2UoMSwgbmNvbCArIDEpOgogICAgICAgICAgICB3cy5jZWxsKGZpbGEsIGMpLmZpbGwgPSBGSUxMX1NFQwogICAgICAgIGZpbGEgKz0gMQogICAgICAgIGZvciBjb2QgaW4gY29kaWdvczoKICAgICAgICAgICAgaWYgbm90IGNvZC5zdGFydHN3aXRoKHByZWZpam8pOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgd3MuY2VsbChmaWxhLCAxLCBjb2QpCiAgICAgICAgICAgIHdzLmNlbGwoZmlsYSwgMiwgbm9tYnJlcy5nZXQoY29kLCAiIikpCiAgICAgICAgICAgIGZvciBpLCBlbXAgaW4gZW51bWVyYXRlKGVtcHJlc2FzKToKICAgICAgICAgICAgICAgIGlmIGNvZCBpbiBsaW5lYXNfZW1wW2VtcF06CiAgICAgICAgICAgICAgICAgICAgY2VsID0gd3MuY2VsbChmaWxhLCAzICsgaSwgbGluZWFzX2VtcFtlbXBdW2NvZF0pCiAgICAgICAgICAgICAgICAgICAgY2VsLm51bWJlcl9mb3JtYXQgPSBGTVRfTlVNCiAgICAgICAgICAgIGZpbGEgKz0gMQogICAgICAgIHdzLmNlbGwoZmlsYSwgMiwgZXRpcXVldGEpLmZvbnQgPSBGX05FR1JJVEEKICAgICAgICBmb3IgaSwgZW1wIGluIGVudW1lcmF0ZShlbXByZXNhcyk6CiAgICAgICAgICAgIGlmIGNsYXZlIGluIHN1YnRfZW1wW2VtcF06CiAgICAgICAgICAgICAgICBjZWwgPSB3cy5jZWxsKGZpbGEsIDMgKyBpLCBzdWJ0X2VtcFtlbXBdW2NsYXZlXSkKICAgICAgICAgICAgICAgIGNlbC5udW1iZXJfZm9ybWF0ID0gRk1UX05VTQogICAgICAgICAgICAgICAgY2VsLmZvbnQgPSBGX05FR1JJVEEKICAgICAgICBmb3IgYyBpbiByYW5nZSgxLCBuY29sICsgMSk6CiAgICAgICAgICAgIHdzLmNlbGwoZmlsYSwgYykuYm9yZGVyID0gQk9SREVfVE9UCiAgICAgICAgZmlsYSArPSAyCgogICAgcmVzdW1lbiA9IFsoIlZBUlNUQyIsICAiSW5jcmVtZW50byAoZGlzbWludWNpb24pIGFudGVzIGRlIGRpZi4gZGUgY2FtYmlvIiwgRmFsc2UpLAogICAgICAgICAgICAgICAoIkRJRkMiLCAgICAiRWZlY3RvIHZhcmlhY2lvbmVzIHRhc2EgZGUgY2FtYmlvIiwgICAgICAgICAgICAgICAgRmFsc2UpLAogICAgICAgICAgICAgICAoIlZBUk5FVEEiLCAiSW5jcmVtZW50byAoZGlzbWludWNpb24pIG5ldG8gZGUgZWZlY3Rpdm8iLCAgICAgICAgVHJ1ZSksCiAgICAgICAgICAgICAgICgiU0lOSSIsICAgICJFZmVjdGl2bywgc2FsZG8gaW5pY2lhbCIsICAgICAgICAgICAgICAgICAgICAgICAgICBGYWxzZSksCiAgICAgICAgICAgICAgICgiU0ZJTiIsICAgICJFZmVjdGl2bywgc2FsZG8gZmluYWwiLCAgICAgICAgICAgICAgICAgICAgICAgICAgICBUcnVlKV0KICAgIGZvciBjbGF2ZSwgZXRpcXVldGEsIGRlc3RhY2FyIGluIHJlc3VtZW46CiAgICAgICAgd3MuY2VsbChmaWxhLCAyLCBldGlxdWV0YSkuZm9udCA9IEZfTkVHUklUQSBpZiBkZXN0YWNhciBlbHNlIEZvbnQoKQogICAgICAgIGZvciBpLCBlbXAgaW4gZW51bWVyYXRlKGVtcHJlc2FzKToKICAgICAgICAgICAgaWYgY2xhdmUgaW4gc3VidF9lbXBbZW1wXToKICAgICAgICAgICAgICAgIGNlbCA9IHdzLmNlbGwoZmlsYSwgMyArIGksIHN1YnRfZW1wW2VtcF1bY2xhdmVdKQogICAgICAgICAgICAgICAgY2VsLm51bWJlcl9mb3JtYXQgPSBGTVRfTlVNCiAgICAgICAgICAgICAgICBpZiBkZXN0YWNhcjoKICAgICAgICAgICAgICAgICAgICBjZWwuZm9udCA9IEZfTkVHUklUQQogICAgICAgIGZpbGEgKz0gMQoKICAgIHdzLmNvbHVtbl9kaW1lbnNpb25zWyJBIl0ud2lkdGggPSAxMAogICAgd3MuY29sdW1uX2RpbWVuc2lvbnNbIkIiXS53aWR0aCA9IDUyCiAgICBmb3IgaSBpbiByYW5nZShsZW4oZW1wcmVzYXMpKToKICAgICAgICB3cy5jb2x1bW5fZGltZW5zaW9uc1tnZXRfY29sdW1uX2xldHRlcigzICsgaSldLndpZHRoID0gMTgKICAgIHdzLmZyZWV6ZV9wYW5lcyA9ICJBNSIKCgpkZWYgaG9qYV9kZXRhbGxlKHdiLCBkZXRhbGxlLCBmZWNoYV9pbmksIGZlY2hhX2Zpbik6CiAgICB3cyA9IHdiLmNyZWF0ZV9zaGVldCgiRGV0YWxsZSBDdWVudGEgQ29udGFibGUiKQogICAgd3MuY2VsbCgxLCAxLCBmIkRFVEFMTEUgUE9SIENVRU5UQSBDT05UQUJMRSBDT04gU0lHTk8gLSBNb3ZpbWllbnRvcyAiCiAgICAgICAgICAgICAgICAgIGYie2ZlY2hhX2luaX0gYSB7ZmVjaGFfZmlufSIpLmZvbnQgPSBGb250KGJvbGQ9VHJ1ZSwgc2l6ZT0xMikKICAgIHdzLmNlbGwoMiwgMSwgIk5ldG8gPSBIYWJlciAtIERlYmUgKGN1ZW50YXMgbm9ybWFsZXMpIHwgbWl4dGFzOiBEZWJlLT5GSUZSUzEoLSksICIKICAgICAgICAgICAgICAgICAgIkhhYmVyLT5GSUZSUzIoKykuIEN1YWRyYSBjb24gZWwgZmx1am8gb2ZpY2lhbCBzYWx2byBkaWYuIGRlIGNhbWJpby4iCiAgICAgICAgICAgICkuZm9udCA9IEZvbnQoaXRhbGljPVRydWUsIHNpemU9OSkKCiAgICBlbmNhYmV6YWRvcyA9IFsiU29jaWVkYWQiLCAiQ29kLiBMaW5lYSBGbHVqbyIsICJMaW5lYSBkZSBGbHVqbyAoSUZSUykiLAogICAgICAgICAgICAgICAgICAgIkN1ZW50YSBDb250YWJsZSIsICJOb21icmUgQ3VlbnRhIENvbnRhYmxlIiwgIk4gTW92cyIsCiAgICAgICAgICAgICAgICAgICAiRGViZSIsICJIYWJlciIsICJOZXRvIGNvbiBzaWdubyAoQ0xQKSJdCiAgICBmaWxhID0gNAogICAgZm9yIGosIGggaW4gZW51bWVyYXRlKGVuY2FiZXphZG9zLCBzdGFydD0xKToKICAgICAgICBjZWwgPSB3cy5jZWxsKGZpbGEsIGosIGgpCiAgICAgICAgY2VsLmZvbnQgPSBGX0hEUgogICAgICAgIGNlbC5maWxsID0gRklMTF9IRFIKCiAgICBmb3IgeCBpbiBzb3J0ZWQoZGV0YWxsZSwga2V5PWxhbWJkYSByOiAoclswXSwgclsxXSwgclszXSkpOgogICAgICAgIGZpbGEgKz0gMQogICAgICAgIGZvciBqLCB2IGluIGVudW1lcmF0ZSh4LCBzdGFydD0xKToKICAgICAgICAgICAgY2VsID0gd3MuY2VsbChmaWxhLCBqLCB2KQogICAgICAgICAgICBpZiBqIGluICg3LCA4LCA5KToKICAgICAgICAgICAgICAgIGNlbC5udW1iZXJfZm9ybWF0ID0gRk1UX05VTQogICAgICAgIHdzLmNlbGwoZmlsYSwgMikubnVtYmVyX2Zvcm1hdCA9ICJAIgogICAgICAgIHdzLmNlbGwoZmlsYSwgNCkubnVtYmVyX2Zvcm1hdCA9ICJAIgoKICAgIGFuY2hvcyA9IFsxMSwgMTQsIDQ2LCAxMywgNDQsIDgsIDE4LCAxOCwgMjBdCiAgICBmb3IgaiwgdyBpbiBlbnVtZXJhdGUoYW5jaG9zLCBzdGFydD0xKToKICAgICAgICB3cy5jb2x1bW5fZGltZW5zaW9uc1tnZXRfY29sdW1uX2xldHRlcihqKV0ud2lkdGggPSB3CiAgICB3cy5mcmVlemVfcGFuZXMgPSAiQTUiCiAgICB3cy5hdXRvX2ZpbHRlci5yZWYgPSBmIkE0Okl7ZmlsYX0iCiAgICByZXR1cm4gZmlsYQoKCmRlZiB0YWJsYV9kaW5hbWljYShydXRhX3hsc3gsIHVsdGltYV9maWxhLCBmZWNoYV9pbmksIGZlY2hhX2Zpbik6CiAgICAiIiJDcmVhIGxhIHRhYmxhIGRpbmFtaWNhIGNvbiBFeGNlbCBDT00gKG9wZW5weXhsIG5vIHNvcG9ydGEgcGl2b3RlcyBuYXRpdm9zKS4iIiIKICAgIHRyeToKICAgICAgICBpbXBvcnQgd2luMzJjb20uY2xpZW50CiAgICBleGNlcHQgSW1wb3J0RXJyb3I6CiAgICAgICAgcHJpbnQoIkFWSVNPOiBweXdpbjMyIG5vIGluc3RhbGFkbzsgc2Ugb21pdGUgbGEgdGFibGEgZGluYW1pY2EuIikKICAgICAgICByZXR1cm4KICAgIHhsID0gd2luMzJjb20uY2xpZW50LkRpc3BhdGNoRXgoIkV4Y2VsLkFwcGxpY2F0aW9uIikKICAgIHhsLlZpc2libGUgPSBGYWxzZQogICAgeGwuRGlzcGxheUFsZXJ0cyA9IEZhbHNlCiAgICB0cnk6CiAgICAgICAgd2IgPSB4bC5Xb3JrYm9va3MuT3BlbihydXRhX3hsc3gpCiAgICAgICAgZGV0ID0gd2IuV29ya3NoZWV0cygiRGV0YWxsZSBDdWVudGEgQ29udGFibGUiKQogICAgICAgIG9yaWdlbiA9IGRldC5SYW5nZShkZXQuQ2VsbHMoNCwgMSksIGRldC5DZWxscyh1bHRpbWFfZmlsYSwgOSkpCiAgICAgICAgcHYgPSB3Yi5Xb3Jrc2hlZXRzLkFkZChBZnRlcj13Yi5Xb3Jrc2hlZXRzKHdiLldvcmtzaGVldHMuQ291bnQpKQogICAgICAgIHB2Lk5hbWUgPSAiVGFibGEgRGluYW1pY2EiCiAgICAgICAgY2FjaGUgPSB3Yi5QaXZvdENhY2hlcygpLkNyZWF0ZSgxLCBvcmlnZW4pICAgICAgICAgICMgMSA9IHhsRGF0YWJhc2UKICAgICAgICBwdCA9IGNhY2hlLkNyZWF0ZVBpdm90VGFibGUocHYuUmFuZ2UoIkEzIiksICJQVF9GbHVqbyIpCiAgICAgICAgcHQuUGl2b3RGaWVsZHMoIlNvY2llZGFkIikuT3JpZW50YXRpb24gPSAyICAgICAgICAgICMgY29sdW1uYQogICAgICAgIGYxID0gcHQuUGl2b3RGaWVsZHMoIkNvZC4gTGluZWEgRmx1am8iKTsgICAgICAgIGYxLk9yaWVudGF0aW9uID0gMTsgZjEuUG9zaXRpb24gPSAxCiAgICAgICAgZjIgPSBwdC5QaXZvdEZpZWxkcygiTGluZWEgZGUgRmx1am8gKElGUlMpIik7ICAgZjIuT3JpZW50YXRpb24gPSAxOyBmMi5Qb3NpdGlvbiA9IDIKICAgICAgICBmMyA9IHB0LlBpdm90RmllbGRzKCJOb21icmUgQ3VlbnRhIENvbnRhYmxlIik7ICBmMy5PcmllbnRhdGlvbiA9IDE7IGYzLlBvc2l0aW9uID0gMwogICAgICAgIGRmID0gcHQuQWRkRGF0YUZpZWxkKHB0LlBpdm90RmllbGRzKCJOZXRvIGNvbiBzaWdubyAoQ0xQKSIpLCAiTmV0byBDTFAiLCAtNDE1NykKICAgICAgICBkZi5OdW1iZXJGb3JtYXQgPSBGTVRfTlVNCiAgICAgICAgcHQuUm93QXhpc0xheW91dCgxKSAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgdGFidWxhcgogICAgICAgIHB0LlJlcGVhdEFsbExhYmVscygyKQogICAgICAgIHRyeToKICAgICAgICAgICAgZjMuU2hvd0RldGFpbCA9IEZhbHNlCiAgICAgICAgZXhjZXB0IEV4Y2VwdGlvbjoKICAgICAgICAgICAgcGFzcwogICAgICAgIHB2LkNlbGxzKDEsIDEpLlZhbHVlID0gKGYiVEFCTEEgRElOQU1JQ0EgLSBGbHVqbyBuZXRvIGNvbiBzaWdubyBwb3IgbGluZWEgIgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGYieSBzb2NpZWRhZCAoe2ZlY2hhX2luaX0gYSB7ZmVjaGFfZmlufSkiKQogICAgICAgIHB2LlJhbmdlKCJBMSIpLkZvbnQuQm9sZCA9IFRydWUKICAgICAgICBwdi5Db2x1bW5zKDEpLkNvbHVtbldpZHRoID0gMTYKICAgICAgICBwdi5Db2x1bW5zKDIpLkNvbHVtbldpZHRoID0gNDYKICAgICAgICBwdi5Db2x1bW5zKDMpLkNvbHVtbldpZHRoID0gNDQKICAgICAgICB3Yi5TYXZlKCkKICAgICAgICB3Yi5DbG9zZShGYWxzZSkKICAgIGZpbmFsbHk6CiAgICAgICAgeGwuUXVpdCgpCgoKIyAtLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tCiMgTWFpbgojIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0KZGVmIG1haW4oKToKICAgIGNuID0gY29uZWN0YXIoKQogICAgY3VyID0gY24uY3Vyc29yKCkKICAgIHByaW50KGYiQ29uZWN0YWRvIGEge1NFUlZFUn0ve0RBVEFCQVNFfSIpCgogICAgZmVjaGFfaW5pLCBmZWNoYV9maW4sIG9maWNpYWxlcywgcHJlbGltaW5hcmVzID0gZWxlZ2lyX3BlcmlvZG8oY3VyKQogICAgZW1wcmVzYXMgPSBvZmljaWFsZXMgKyBbZSBmb3IgZSBpbiBwcmVsaW1pbmFyZXMgaWYgZSBub3QgaW4gb2ZpY2lhbGVzXQogICAgcHJpbnQoZiJcblBlcmlvZG8gZWxlZ2lkbzoge2ZlY2hhX2luaX0gLT4ge2ZlY2hhX2Zpbn0iKQogICAgcHJpbnQoZiJDb24gaW5mb3JtZSBvZmljaWFsIDogeycsICcuam9pbihvZmljaWFsZXMpIGlmIG9maWNpYWxlcyBlbHNlICctJ30iKQogICAgcHJpbnQoZiJQcmVsaW1pbmFyZXMgICAgICAgIDogeycsICcuam9pbihwcmVsaW1pbmFyZXMpIGlmIHByZWxpbWluYXJlcyBlbHNlICctJ30iKQoKICAgIHNhbGlkYSA9IG9zLnBhdGguam9pbigKICAgICAgICBvcy5wYXRoLmRpcm5hbWUob3MucGF0aC5hYnNwYXRoKF9fZmlsZV9fKSksCiAgICAgICAgZiJGbHVqb19FZmVjdGl2b197ZmVjaGFfZmluLnJlcGxhY2UoJy8nLCAnLScpfS54bHN4IikKCiAgICBub21icmVzID0gZXh0cmFlcl9ub21icmVzX2xpbmVhcyhjdXIsIG9maWNpYWxlcywgZmVjaGFfaW5pLCBmZWNoYV9maW4pCiAgICBwcmludChmIkxpbmVhcyBkZSBmbHVqbyBpZGVudGlmaWNhZGFzOiB7bGVuKG5vbWJyZXMpfSIpCgogICAgbGluZWFzX2VtcCwgc3VidF9lbXAsIGRldGFsbGUgPSB7fSwge30sIFtdCiAgICBmb3IgZW1wIGluIGVtcHJlc2FzOgogICAgICAgIGRldCA9IGV4dHJhZXJfZGV0YWxsZShjdXIsIGVtcCwgbm9tYnJlcywgZmVjaGFfaW5pLCBmZWNoYV9maW4pCiAgICAgICAgZGV0YWxsZS5leHRlbmQoZGV0KQogICAgICAgIGlmIGVtcCBpbiBvZmljaWFsZXM6CiAgICAgICAgICAgIGxpbmVhc19lbXBbZW1wXSwgc3VidF9lbXBbZW1wXSA9IGV4dHJhZXJfaW5mb3JtZSgKICAgICAgICAgICAgICAgIGN1ciwgZW1wLCBmZWNoYV9pbmksIGZlY2hhX2ZpbikKICAgICAgICAgICAgb3JpZ2VuID0gImluZm9ybWUgb2ZpY2lhbCIKICAgICAgICBlbHNlOgogICAgICAgICAgICBsaW5lYXNfZW1wW2VtcF0sIHN1YnRfZW1wW2VtcF0gPSBmbHVqb19wcmVsaW1pbmFyKGRldCkKICAgICAgICAgICAgb3JpZ2VuID0gIlBSRUxJTUlOQVIgZGVzZGUgbW92aW1pZW50b3MiCiAgICAgICAgcHJpbnQoZiIgIHtlbXA6MTBzfToge2xlbihsaW5lYXNfZW1wW2VtcF0pfSBsaW5lYXMgKHtvcmlnZW59KSwgIgogICAgICAgICAgICAgIGYie2xlbihkZXQpfSBmaWxhcyBkZSBkZXRhbGxlIikKICAgIGNuLmNsb3NlKCkKCiAgICB3YiA9IFdvcmtib29rKCkKICAgIGhvamFfY29uc29saWRhZG8od2IsIGVtcHJlc2FzLCBsaW5lYXNfZW1wLCBzdWJ0X2VtcCwgbm9tYnJlcywKICAgICAgICAgICAgICAgICAgICAgZmVjaGFfaW5pLCBmZWNoYV9maW4sIHByZWxpbWluYXJlcykKICAgIHVsdGltYSA9IGhvamFfZGV0YWxsZSh3YiwgZGV0YWxsZSwgZmVjaGFfaW5pLCBmZWNoYV9maW4pCiAgICB3Yi5zYXZlKHNhbGlkYSkKICAgIHByaW50KGYiR3VhcmRhZG86IHtzYWxpZGF9IikKCiAgICB0YWJsYV9kaW5hbWljYShzYWxpZGEsIHVsdGltYSwgZmVjaGFfaW5pLCBmZWNoYV9maW4pCiAgICBwcmludCgiTGlzdG8uIikKCgppZiBfX25hbWVfXyA9PSAiX19tYWluX18iOgogICAgbWFpbigpCg=="
).decode("utf-8")

_MCP_V2_SRC = base64.b64decode(
    b"IyEvdXNyL2Jpbi9lbnYgcHl0aG9uMwoiIiIKd29ya2l2YV9tY3BfdjIucHkgIOKGkCAgRVNQRUpPIGNvbiBzb3BvcnRlIEVFUlIgcGFyYSBRMi9RMy9RNAo9PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09CklndWFsIHF1ZSB3b3JraXZhX21jcC5weSBjb24gZXN0b3MgY2FtYmlvcyBlbiB3b3JraXZhX2ZpbGxfY29tcGFyYXRpdmVzOgoKICAxLiBCdXNjYSB1biBzZWd1bmRvIGFyY2hpdm8gZnVlbnRlIHBhcmEgRUVSUiAocHJpb3JfZWVycl9lbmQpLgogIDIuIERldGVjdGEgY29sdW1uYXMgY29tcGFyYXRpdmFzIGRlIEJBTEFOQ0UgKHByaW9yX2VuZCkgWSBkZSBFRVJSCiAgICAgKHByaW9yX2VlcnJfZW5kKSBlbiBsb3MgZW5jYWJlemFkb3MgZGUgY2FkYSBob2phLgogIDMuIExhIHJlc3RyaWNjacOzbiAic29sbyBtZXMgMDMgZXNjcmliZSIgc2UgYXBsaWNhIMO6bmljYW1lbnRlIGEgbGFzCiAgICAgY29sdW1uYXMgZGUgQkFMQU5DRTsgbGFzIGNvbHVtbmFzIEVFUlIgc2UgZXNjcmliZW4gZW4gY3VhbHF1aWVyIG1lcy4KClRvZG8gbG8gZGVtw6FzIGVzIGlkw6ludGljbyBhbCBvcmlnaW5hbC4KIiIiCgpmcm9tIF9fZnV0dXJlX18gaW1wb3J0IGFubm90YXRpb25zCgppbXBvcnQgYXN5bmNpbwppbXBvcnQgY3N2CmltcG9ydCBkaWZmbGliCmltcG9ydCBpbwppbXBvcnQganNvbgppbXBvcnQgb3MKaW1wb3J0IHJlCmltcG9ydCB0aW1lCmltcG9ydCB1bmljb2RlZGF0YQppbXBvcnQgd2FybmluZ3MKZnJvbSBjb250ZXh0bGliIGltcG9ydCBhc3luY2NvbnRleHRtYW5hZ2VyCmZyb20gdHlwaW5nIGltcG9ydCBBbnksIE9wdGlvbmFsCgppbXBvcnQgaHR0cHgKZnJvbSBkb3RlbnYgaW1wb3J0IGxvYWRfZG90ZW52CnRyeToKICAgIGZyb20gbWNwLnNlcnZlci5mYXN0bWNwIGltcG9ydCBGYXN0TUNQCmV4Y2VwdCBJbXBvcnRFcnJvcjoKICAgICMgRGVudHJvIGRlbCBBdWRpdG9yICguZXhlKSBubyBzZSBsZXZhbnRhIG5pbmd1biBzZXJ2aWRvciBNQ1A6IGVsIEdVSQogICAgIyBsbGFtYSBhIGVzdGFzIGZ1bmNpb25lcyBkaXJlY3RvLiBTaW4gbGEgbGlicmVyaWEgJ21jcCcgKHF1ZSBzZSBkZWphCiAgICAjIGZ1ZXJhIGRlbCAuZXhlIHBhcmEgcXVlIHBlc2UgbWVub3MpLCBlc3RlIHJlZW1wbGF6byBkZWphIGNhZGEKICAgICMgQG1jcC50b29sKC4uLikgY29tbyBsYSBmdW5jaW9uIG5vcm1hbCBxdWUgeWEgZXJhLgogICAgY2xhc3MgRmFzdE1DUDogICMgdHlwZTogaWdub3JlW25vLXJlZGVmXQogICAgICAgIGRlZiBfX2luaXRfXyhzZWxmLCAqYXJncywgKiprd2FyZ3MpOgogICAgICAgICAgICBwYXNzCgogICAgICAgIGRlZiB0b29sKHNlbGYsICphcmdzLCAqKmt3YXJncyk6CiAgICAgICAgICAgIHJldHVybiBsYW1iZGEgZm46IGZuCgogICAgICAgIGRlZiBydW4oc2VsZiwgKmFyZ3MsICoqa3dhcmdzKToKICAgICAgICAgICAgcmFpc2UgUnVudGltZUVycm9yKCJQYXJhIHVzYXJsbyBjb21vIHNlcnZpZG9yIE1DUCBoYXkgcXVlIGluc3RhbGFyIGxhIGxpYnJlcmlhICdtY3AnLiIpCmZyb20gcHlkYW50aWMgaW1wb3J0IEJhc2VNb2RlbCwgQ29uZmlnRGljdCwgRmllbGQKCiMg4pSA4pSAIENyZWRlbmNpYWxlcyDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKbG9hZF9kb3RlbnYoZG90ZW52X3BhdGg9b3MucGF0aC5qb2luKG9zLnBhdGguZGlybmFtZShfX2ZpbGVfXyksICIuZW52IikpCgpDTElFTlRfSUQgICAgID0gb3MuZ2V0ZW52KCJXT1JLSVZBX0NMSUVOVF9JRCIsICIiKQpDTElFTlRfU0VDUkVUID0gb3MuZ2V0ZW52KCJXT1JLSVZBX0NMSUVOVF9TRUNSRVQiLCAiIikKV09SS1NQQUNFX0lEICA9IG9zLmdldGVudigiV09SS0lWQV9XT1JLU1BBQ0VfSUQiLCAiIikKCiMg4pSA4pSAIEVuZHBvaW50cyDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKVE9LRU5fVVJMICAgID0gImh0dHBzOi8vYXBpLmFwcC53ZGVzay5jb20vaWFtL3YxL29hdXRoMi90b2tlbiIKUExBVEZPUk1fVVJMID0gImh0dHBzOi8vYXBpLmFwcC53ZGVzay5jb20vcGxhdGZvcm0vdjEiCldEQVRBX1VSTCAgICA9ICJodHRwczovL2guYXBwLndkZXNrLmNvbS9zL3dkYXRhL3ByZXAvYXBpL3YxIgoKVkVSSUZZX1NTTCA9IEZhbHNlCndhcm5pbmdzLmZpbHRlcndhcm5pbmdzKCJpZ25vcmUiKQoKCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCiMgQ0xJRU5URSBDT01QQVJUSURPIENPTiBSRUZSRVNIIERFIFRPS0VOCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCgpjbGFzcyBXb3JraXZhQ2xpZW50OgogICAgZGVmIF9faW5pdF9fKHNlbGYpIC0+IE5vbmU6CiAgICAgICAgc2VsZi5fdG9rZW46IHN0ciA9ICIiCiAgICAgICAgc2VsZi5fdG9rZW5fdHM6IGZsb2F0ID0gMC4wCiAgICAgICAgc2VsZi5fY2xpZW50OiBodHRweC5Bc3luY0NsaWVudCB8IE5vbmUgPSBOb25lCgogICAgYXN5bmMgZGVmIF9lbnN1cmVfY2xpZW50KHNlbGYpIC0+IGh0dHB4LkFzeW5jQ2xpZW50OgogICAgICAgIGlmIHNlbGYuX2NsaWVudCBpcyBOb25lIG9yIHNlbGYuX2NsaWVudC5pc19jbG9zZWQ6CiAgICAgICAgICAgIHNlbGYuX2NsaWVudCA9IGh0dHB4LkFzeW5jQ2xpZW50KHZlcmlmeT1WRVJJRllfU1NMLCB0aW1lb3V0PTEyMC4wKQogICAgICAgIHJldHVybiBzZWxmLl9jbGllbnQKCiAgICBhc3luYyBkZWYgX2dldF90b2tlbihzZWxmKSAtPiBzdHI6CiAgICAgICAgaWYgdGltZS50aW1lKCkgLSBzZWxmLl90b2tlbl90cyA8IDU0MCBhbmQgc2VsZi5fdG9rZW46CiAgICAgICAgICAgIHJldHVybiBzZWxmLl90b2tlbgogICAgICAgIGNsaWVudCA9IGF3YWl0IHNlbGYuX2Vuc3VyZV9jbGllbnQoKQogICAgICAgIHJlc3AgPSBhd2FpdCBjbGllbnQucG9zdCgKICAgICAgICAgICAgVE9LRU5fVVJMLAogICAgICAgICAgICBqc29uPXsKICAgICAgICAgICAgICAgICJncmFudF90eXBlIjogICAgImNsaWVudF9jcmVkZW50aWFscyIsCiAgICAgICAgICAgICAgICAiY2xpZW50X2lkIjogICAgIENMSUVOVF9JRCwKICAgICAgICAgICAgICAgICJjbGllbnRfc2VjcmV0IjogQ0xJRU5UX1NFQ1JFVCwKICAgICAgICAgICAgfSwKICAgICAgICAgICAgaGVhZGVycz17IkNvbnRlbnQtVHlwZSI6ICJhcHBsaWNhdGlvbi9qc29uIn0sCiAgICAgICAgKQogICAgICAgIHJlc3AucmFpc2VfZm9yX3N0YXR1cygpCiAgICAgICAgc2VsZi5fdG9rZW4gICAgPSByZXNwLmpzb24oKVsiYWNjZXNzX3Rva2VuIl0KICAgICAgICBzZWxmLl90b2tlbl90cyA9IHRpbWUudGltZSgpCiAgICAgICAgcmV0dXJuIHNlbGYuX3Rva2VuCgogICAgYXN5bmMgZGVmIF9oZWFkZXJzKHNlbGYpIC0+IGRpY3Rbc3RyLCBzdHJdOgogICAgICAgIHRva2VuID0gYXdhaXQgc2VsZi5fZ2V0X3Rva2VuKCkKICAgICAgICByZXR1cm4gewogICAgICAgICAgICAiQXV0aG9yaXphdGlvbiI6IGYiQmVhcmVyIHt0b2tlbn0iLAogICAgICAgICAgICAiQ29udGVudC1UeXBlIjogICJhcHBsaWNhdGlvbi9qc29uIiwKICAgICAgICAgICAgIlgtVmVyc2lvbiI6ICAgICAiMjAyMi0wMS0wMSIsCiAgICAgICAgfQoKICAgIGFzeW5jIGRlZiBnZXQoc2VsZiwgdXJsOiBzdHIsICoqa3dhcmdzKSAtPiBodHRweC5SZXNwb25zZToKICAgICAgICBjbGllbnQgPSBhd2FpdCBzZWxmLl9lbnN1cmVfY2xpZW50KCkKICAgICAgICBsYXN0OiBodHRweC5SZXNwb25zZSB8IE5vbmUgPSBOb25lCiAgICAgICAgZm9yIGF0dGVtcHQgaW4gcmFuZ2UoMyk6CiAgICAgICAgICAgIHRyeToKICAgICAgICAgICAgICAgIHIgPSBhd2FpdCBjbGllbnQuZ2V0KHVybCwgaGVhZGVycz1hd2FpdCBzZWxmLl9oZWFkZXJzKCksICoqa3dhcmdzKQogICAgICAgICAgICBleGNlcHQgaHR0cHguVHJhbnNwb3J0RXJyb3I6CiAgICAgICAgICAgICAgICBpZiBhdHRlbXB0ID09IDI6CiAgICAgICAgICAgICAgICAgICAgcmFpc2UKICAgICAgICAgICAgICAgIGF3YWl0IGFzeW5jaW8uc2xlZXAoMSArIDIgKiBhdHRlbXB0KQogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgdHJhbnNpZW50ID0gKAogICAgICAgICAgICAgICAgci5zdGF0dXNfY29kZSBpbiAoNDI5LCA1MDAsIDUwMiwgNTAzLCA1MDQpCiAgICAgICAgICAgICAgICBvciAoci5zdGF0dXNfY29kZSA9PSAyMDAgYW5kIG5vdCByLmNvbnRlbnQpCiAgICAgICAgICAgICkKICAgICAgICAgICAgaWYgbm90IHRyYW5zaWVudDoKICAgICAgICAgICAgICAgIHJldHVybiByCiAgICAgICAgICAgIGxhc3QgPSByCiAgICAgICAgICAgIGlmIGF0dGVtcHQgPCAyOgogICAgICAgICAgICAgICAgcmV0cnlfYWZ0ZXIgPSByLmhlYWRlcnMuZ2V0KCJSZXRyeS1BZnRlciIsICIiKQogICAgICAgICAgICAgICAgZGVsYXkgPSBmbG9hdChyZXRyeV9hZnRlcikgaWYgcmV0cnlfYWZ0ZXIuaXNkaWdpdCgpIGVsc2UgMSArIDIgKiBhdHRlbXB0CiAgICAgICAgICAgICAgICBhd2FpdCBhc3luY2lvLnNsZWVwKGRlbGF5KQogICAgICAgIHJldHVybiBsYXN0CgogICAgYXN5bmMgZGVmIHB1dChzZWxmLCB1cmw6IHN0ciwgKiprd2FyZ3MpIC0+IGh0dHB4LlJlc3BvbnNlOgogICAgICAgIGNsaWVudCA9IGF3YWl0IHNlbGYuX2Vuc3VyZV9jbGllbnQoKQogICAgICAgIHJldHVybiBhd2FpdCBjbGllbnQucHV0KHVybCwgaGVhZGVycz1hd2FpdCBzZWxmLl9oZWFkZXJzKCksICoqa3dhcmdzKQoKICAgIGFzeW5jIGRlZiBwb3N0KHNlbGYsIHVybDogc3RyLCAqKmt3YXJncykgLT4gaHR0cHguUmVzcG9uc2U6CiAgICAgICAgY2xpZW50ID0gYXdhaXQgc2VsZi5fZW5zdXJlX2NsaWVudCgpCiAgICAgICAgcmV0dXJuIGF3YWl0IGNsaWVudC5wb3N0KHVybCwgaGVhZGVycz1hd2FpdCBzZWxmLl9oZWFkZXJzKCksICoqa3dhcmdzKQoKICAgIGFzeW5jIGRlZiBjbG9zZShzZWxmKSAtPiBOb25lOgogICAgICAgIGlmIHNlbGYuX2NsaWVudCBhbmQgbm90IHNlbGYuX2NsaWVudC5pc19jbG9zZWQ6CiAgICAgICAgICAgIGF3YWl0IHNlbGYuX2NsaWVudC5hY2xvc2UoKQoKCl93ayA9IFdvcmtpdmFDbGllbnQoKQoKCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCiMgSEVMUEVSUyBJTlRFUk5PUwojIOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkAoKZGVmIF9jb2xfbGV0dGVyKGlkeDogaW50KSAtPiBzdHI6CiAgICBpZiBpZHggPCAyNjoKICAgICAgICByZXR1cm4gY2hyKDY1ICsgaWR4KQogICAgcmV0dXJuIGNocig2NCArIGlkeCAvLyAyNikgKyBjaHIoNjUgKyBpZHggJSAyNikKCgpkZWYgX2N2KGNlbGw6IEFueSkgLT4gQW55OgogICAgaWYgaXNpbnN0YW5jZShjZWxsLCBkaWN0KToKICAgICAgICByZXR1cm4gY2VsbC5nZXQoImNhbGN1bGF0ZWRWYWx1ZSIpCiAgICByZXR1cm4gTm9uZQoKCmRlZiBfaXNfZm9ybXVsYShyb3c6IGxpc3QsIGNvbDogaW50KSAtPiBib29sOgogICAgaWYgY29sID49IGxlbihyb3cpOgogICAgICAgIHJldHVybiBGYWxzZQogICAgYyA9IHJvd1tjb2xdCiAgICByZXR1cm4gc3RyKGMuZ2V0KCJ2YWx1ZSIsICIiKSBpZiBpc2luc3RhbmNlKGMsIGRpY3QpIGVsc2UgIiIpLnN0YXJ0c3dpdGgoIj0iKQoKCmRlZiBfZXRpcXVldGFfZmlsYShyb3dfZTogbGlzdCkgLT4gc3RyOgogICAgIiIiUsOzdHVsbyBkZXNjcmlwdGl2byBkZSBsYSBmaWxhIChjb2x1bW5hIEIsIGNvbiBmYWxsYmFjayBhIEEgeSBDKS4iIiIKICAgIGZvciBqIGluICgxLCAwLCAyKToKICAgICAgICBpZiBqIDwgbGVuKHJvd19lKToKICAgICAgICAgICAgdCA9IF9jdihyb3dfZVtqXSkKICAgICAgICAgICAgaWYgaXNpbnN0YW5jZSh0LCBzdHIpIGFuZCB0LnN0cmlwKCk6CiAgICAgICAgICAgICAgICByZXR1cm4gdC5zdHJpcCgpCiAgICByZXR1cm4gIiIKCgpkZWYgX25vcm1fbGJsKHM6IHN0cikgLT4gc3RyOgogICAgcyA9IHVuaWNvZGVkYXRhLm5vcm1hbGl6ZSgiTkZLRCIsIHMgb3IgIiIpCiAgICBzID0gIiIuam9pbihjaCBmb3IgY2ggaW4gcyBpZiBub3QgdW5pY29kZWRhdGEuY29tYmluaW5nKGNoKSkKICAgIHJldHVybiByZS5zdWIociJccysiLCAiICIsIHMuc3RyaXAoKS5sb3dlcigpLnJzdHJpcCgiLjo7ICIpKQoKCl9TVE9QV09SRFNfRVRJUVVFVEEgPSB7CiAgICAiZGUiLCAiZGVsIiwgImxhIiwgImVsIiwgImxvcyIsICJsYXMiLCAieSIsICJvIiwgInUiLCAicG9yIiwgImVuIiwgImEiLAogICAgImFsIiwgImNvbiIsICJwYXJhIiwgInF1ZSIsICJzZSIsICJzdSIsICJzdXMiLCAidW4iLCAidW5hIiwKfQoKIyAibm8iLyJub24iLyJzaW4iIE5VTkNBIHNlIHRyYXRhbiBjb21vIGNvbmVjdG9yZXMgaWdub3JhYmxlczogaW52aWVydGVuIGVsCiMgc2VudGlkbyBkZSBsYSBldGlxdWV0YSAoIkNvcnJpZW50ZXMiIHZzICJObyBjb3JyaWVudGVzIiBzb24gb3B1ZXN0b3MsIG5vCiMgbGEgbWlzbWEgZmlsYSBjb24gb3RybyB0ZXh0bykuIERlYmVuIGNvaW5jaWRpciBleGFjdGFtZW50ZSBhIGFtYm9zIGxhZG9zLgpfTkVHQUNJT05FU19FVElRVUVUQSA9IHsibm8iLCAibm9uIiwgInNpbiJ9CgojIFBhcmVzIGRlIHBhbGFicmFzIG9wdWVzdGFzIENPTkZJUk1BREFTOiBzaSB1bmEgZXRpcXVldGEgdGllbmUgdW5hIHBhbGFicmEKIyBkZSB1biBwYXIgeSBsYSBvdHJhIGV0aXF1ZXRhIHRpZW5lIHN1IG9wdWVzdG8sIE5VTkNBIHNlIGNvbnNpZGVyYW4gbGEKIyBtaXNtYSBmaWxhLCBzaW4gaW1wb3J0YXIgY3XDoW50YXMgb3RyYXMgcGFsYWJyYXMgY29tcGFydGFuLiBOZWNlc2FyaW8KIyBwb3JxdWUgIkltcG9ydGVzLi4uIGRlIGxhcmdvIHBsYXpvIiB5ICIuLi5kZSBjb3J0byBwbGF6byIgY29tcGFydGVuIGVsCiMgODAlIGRlIHN1cyBwYWxhYnJhcyAoY2FsemFiYW4gY29uIGVsIHVtYnJhbCBwZW5zYWRvIHBhcmEgcmVvcmRlbmFtaWVudG9zCiMgY29tbyBlbCBkZSAiRGV0ZXJpb3JvLi4uIiksIHBlcm8gc29uIGzDrW5lYXMgb3B1ZXN0YXMuCl9BTlRPTklNT1NfRVRJUVVFVEEgPSBbCiAgICB7ImxhcmdvIiwgImNvcnRvIn0sCiAgICB7ImNvYnJhciIsICJwYWdhciJ9LAogICAgeyJhY3Rpdm8iLCAiYWN0aXZvcyIsICJwYXNpdm8iLCAicGFzaXZvcyJ9LAogICAgeyJpbmdyZXNvIiwgImluZ3Jlc29zIiwgImdhc3RvIiwgImdhc3RvcyJ9LAogICAgIyAiRWZlY3Rpdm8uLi4gYWwgUFJJTkNJUElPIGRlbCBwZXLDrW9kbyIgdnMgIi4uLmFsIEZJTkFMIGRlbCBwZXLDrW9kbyIKICAgICMgY29tcGFydGVuIHRvZGFzIGxhcyBkZW1hcyBwYWxhYnJhcyAoPjgwJSksIGNhbHphbmRvIHBvciBlbCB1bWJyYWwgZGUKICAgICMgc2ltaWxhcmlkYWQgZGUgZXRpcXVldGFzIGxhcmdhcyAtLSBlc28gaGFjaWEgcXVlIGxhIGZpbGEgImFsIGZpbmFsIgogICAgIyBzZSBjb21wYXJhcmEgY29udHJhIGVsIHZhbG9yIGRlIGxhIGZpbGEgImFsIHByaW5jaXBpbyIgZGVsIGFyY2hpdm8KICAgICMgZnVlbnRlIGN1YW5kbyBsYSBidXNxdWVkYSBwb3IgZmlsYSBjZXJjYW5hIGZhbGxhYmEgKGVqLiBwb3IgZmlsYXMKICAgICMgYWdyZWdhZGFzL2VsaW1pbmFkYXMgZW50cmUgcGxhbnRpbGxhcykuIE1pc21vIHBhdHJvbiBxdWUgbGFyZ28vY29ydG8uCiAgICB7InByaW5jaXBpbyIsICJpbmljaW8iLCAiaW5pY2lhbCIsICJmaW5hbCJ9LAogICAgeyJhcGVydHVyYSIsICJjaWVycmUifSwKXQoKIyBTaW7Ds25pbW9zIGNvbm9jaWRvcyB5IFZFUklGSUNBRE9TIGVudHJlIHBsYW50aWxsYXMgZGUgZGlzdGludG9zIHBlcsOtb2RvcwojIChlai4gIkNvc3RvIGRlIGFkbWluaXN0cmFjacOzbiIgcGFzw7MgYSBsbGFtYXJzZSAiR2FzdG8gZGUgYWRtaW5pc3RyYWNpw7NuIikuCiMgRXMgdW5hIGxpc3RhIGJsYW5jYSBhIHByb3DDs3NpdG86IHNvbG8gc2UgYWdyZWdhbiBwYXJlcyBjb25maXJtYWRvcy4gQ29uCiMgZXN0byBzZSBldml0YSBhZGl2aW5hciBwb3IgcG9yY2VudGFqZSBkZSBwYWxhYnJhcyBlbiBjb23Dum4sIHF1ZSBwdWVkZQojIGNvbmZ1bmRpciBjb25jZXB0b3Mgb3B1ZXN0b3MgY29uIHBvY2FzIHBhbGFicmFzIChlai4gImN1ZW50YXMgcG9yIGNvYnJhciIKIyB2cyAiY3VlbnRhcyBwb3IgcGFnYXIiIGNvbXBhcnRlbiBtw6FzIHBhbGFicmFzIHF1ZSAiY29zdG8iLyJnYXN0byIgcGVybwojIHNpZ25pZmljYW4gbG8gY29udHJhcmlvKS4KX1NJTk9OSU1PU19FVElRVUVUQSA9IHsKICAgICJjb3N0byI6ICJnYXN0byIsCiAgICAicmVlbWJvbHNvcyI6ICJwYWdvcyIsCn0KCiMgSWd1YWwgcXVlIF9TSU5PTklNT1NfRVRJUVVFVEEgcGVybyBhIG5pdmVsIGRlIEZSQVNFIGNvbXBsZXRhOiBwYXJhIGNhbWJpb3MKIyBkZSBub21icmUgcXVlIG5vIHNvbiB1bmEgc29sYSBwYWxhYnJhIGRpc3RpbnRhLCBzaW5vIHVuYSByZWRhY2Npw7NuCiMgZGlzdGludGEgcGFyYSBlbCBtaXNtbyBjb25jZXB0byAoZWouIG5vdGEgMTExOiAidGVzb3JlcsOtYSBjZW50cmFsaXphZGEiCiMgcGFzw7MgYSBsbGFtYXJzZSAiY3VlbnRhIGNvcnJpZW50ZSBtZXJjYW50aWwiIOKAlCBjYXNpIG5vIGNvbXBhcnRlbgojIHBhbGFicmFzLCBhc8OtIHF1ZSBsYSBjb21wYXJhY2nDs24gcG9yIHBhbGFicmFzIG5vIGFsY2FuemEpLiBTZSByZWVtcGxhemEKIyBBTlRFUyBkZSBwYXJ0aXIgZW4gcGFsYWJyYXMsIGFzw60gcXVlIHNvbG8gc2UgYWdyZWdhbiBwYXJlcyBDT05GSVJNQURPUy4KX0ZSQVNFU19TSU5PTklNQVMgPSBbCiAgICAoImN1ZW50YSBjb3JyaWVudGUgbWVyY2FudGlsIiwgInRlc29yZXJpYSBjZW50cmFsaXphZGEiKSwKICAgICgiYmVuZWZpY2lvIChnYXN0bykiLCAiZ2FzdG8iKSwKXQoKCmRlZiBfYXBsaWNhcl9mcmFzZXNfc2lub25pbWFzKGxibDogc3RyKSAtPiBzdHI6CiAgICBmb3IgdmFyaWFudGUsIGNhbm9uaWNhIGluIF9GUkFTRVNfU0lOT05JTUFTOgogICAgICAgIGxibCA9IGxibC5yZXBsYWNlKHZhcmlhbnRlLCBjYW5vbmljYSkKICAgIHJldHVybiBsYmwKCgojIENvbGV0YXMgZGVzY3JpcHRpdmFzIHF1ZSBhIHZlY2VzIHNlIGFncmVnYW4vcXVpdGFuIGVudHJlIHBsYW50aWxsYXMgc2luCiMgY2FtYmlhciBlbCBjb25jZXB0byBkZSBsYSBmaWxhIChlai4gIk90cm9zIGluZ3Jlc29zLiIgcGFzw7MgYSBsbGFtYXJzZQojICJPdHJvcyBpbmdyZXNvcywgcG9yIGZ1bmNpw7NuLiIpLiBTZSBxdWl0YW4gQU5URVMgZGUgY29tcGFyYXIsIHRhbnRvIHNpCiMgZXN0w6FuIGNvbW8gc2kgbm8g4oCUIGFzw60gIk90cm9zIGluZ3Jlc29zIiB5ICJPdHJvcyBpbmdyZXNvcywgcG9yIGZ1bmNpw7NuIgojIHF1ZWRhbiBpZMOpbnRpY2FzLiBMaXN0YSBibGFuY2EgYSBwcm9ww7NzaXRvLCBpZ3VhbCBxdWUgbG9zIHNpbsOzbmltb3MuCl9DT0xFVEFTX0lHTk9SQUJMRVMgPSBbCiAgICAicG9yIGZ1bmNpb24iLApdCgoKZGVmIF9xdWl0YXJfY29sZXRhc19pZ25vcmFibGVzKGxibDogc3RyKSAtPiBzdHI6CiAgICBmb3IgY29sZXRhIGluIF9DT0xFVEFTX0lHTk9SQUJMRVM6CiAgICAgICAgbGJsID0gcmUuc3ViKHJmIlxzKiw/XHMqe3JlLmVzY2FwZShjb2xldGEpfVxzKiQiLCAiIiwgbGJsKQogICAgcmV0dXJuIGxibAoKCmRlZiBfcGFsYWJyYXNfc2lnbmlmaWNhdGl2YXMobGJsOiBzdHIpIC0+IHNldFtzdHJdOgogICAgIiIiUGFsYWJyYXMgZGUgdW5hIGV0aXF1ZXRhIHlhIG5vcm1hbGl6YWRhLCBzaW4gY29uZWN0b3Jlcywgc8OtbWJvbG9zCiAgICBzdWVsdG9zICgoKiksIGd1aW9uZXMsIGV0Yy4pIG5pIHBhbGFicmFzIGNvcnRhcyDigJQgcGFyYSBjb21wYXJhciBwb3IKICAgIGNvbnRlbmlkbyBlbiB2ZXogZGUgcG9yIHRleHRvIGV4YWN0by4iIiIKICAgIGxibCA9IF9xdWl0YXJfY29sZXRhc19pZ25vcmFibGVzKF9hcGxpY2FyX2ZyYXNlc19zaW5vbmltYXMobGJsKSkKICAgIHBhbGFicmFzID0gKHJlLnN1YihyIlteYS16w7EwLTldKyIsICIiLCB3KSBmb3IgdyBpbiBsYmwuc3BsaXQoKSkKICAgIHJldHVybiB7dyBmb3IgdyBpbiBwYWxhYnJhcyBpZiBsZW4odykgPj0gMyBhbmQgdyBub3QgaW4gX1NUT1BXT1JEU19FVElRVUVUQX0KCgpkZWYgX3BhbGFicmFzX2Nhbm9uaWNhcyhsYmw6IHN0cikgLT4gc2V0W3N0cl06CiAgICAiIiJQYWxhYnJhcyBzaWduaWZpY2F0aXZhcyBub3JtYWxpemFkYXMgYSBzdSBmb3JtYSBjYW7Ds25pY2Egc2Vnw7puCiAgICBfU0lOT05JTU9TX0VUSVFVRVRBIChlai4gJ2Nvc3RvJyB5ICdnYXN0bycgcXVlZGFuIGNvbW8gbGEgbWlzbWEKICAgIHBhbGFicmEpLiIiIgogICAgcmV0dXJuIHtfU0lOT05JTU9TX0VUSVFVRVRBLmdldCh3LCB3KSBmb3IgdyBpbiBfcGFsYWJyYXNfc2lnbmlmaWNhdGl2YXMobGJsKX0KCgpkZWYgX2V0aXF1ZXRhc19zaW1pbGFyZXMoYTogc3RyLCBiOiBzdHIpIC0+IGJvb2w6CiAgICAiIiJUcnVlIHNpIGRvcyBldGlxdWV0YXMgZGVzY3JpYmVuIGxhIG1pc21hIGZpbGEgcGVzZSBhIHVuIGNhbWJpbyBkZQogICAgcGxhbnRpbGxhIGVudHJlIHBlcsOtb2Rvcy4gRG9zIG1lY2FuaXNtb3MsIGRlbGliZXJhZGFtZW50ZSBlc3RyaWN0b3M6CgogICAgMSkgRXRpcXVldGFzIENPUlRBUyAocG9jYXMgcGFsYWJyYXMgc2lnbmlmaWNhdGl2YXMpOiBkZWJlbiBjYWx6YXIKICAgICAgIEVYQUNUTyB0cmFzIGFwbGljYXIgbGEgbGlzdGEgYmxhbmNhIGRlIHNpbsOzbmltb3MgdmVyaWZpY2Fkb3MuIE5vIHNlCiAgICAgICBhZGl2aW5hIHBvciBwb3JjZW50YWplIOKAlCBjb24gcG9jYXMgcGFsYWJyYXMgdW4gc29sbyB0w6lybWlubwogICAgICAgb3B1ZXN0byAoY29icmFyL3BhZ2FyLCBhY3Rpdm8vcGFzaXZvKSBwdWVkZSBwYXJlY2VyICJwYXJlY2lkbyIgc2luCiAgICAgICBzZXJsby4KICAgIDIpIEV0aXF1ZXRhcyBMQVJHQVMgKG11Y2hhcyBwYWxhYnJhcyBzaWduaWZpY2F0aXZhcyk6IHNlIGFjZXB0YSBxdWUKICAgICAgIGxhcyBtaXNtYXMgcGFsYWJyYXMgZXN0w6luIGVuIG90cm8gb3JkZW4gKGVqLiB1bmEgcmVkYWNjacOzbiBsZWdhbAogICAgICAgcmVvcmRlbmFkYSksIHRvbGVyYW5kbyB1bmEgZGlmZXJlbmNpYSBtw61uaW1hIOKAlCBjb24gdGFudGFzIHBhbGFicmFzCiAgICAgICBlbiBjb23Dum4gbGEgcHJvYmFiaWxpZGFkIGRlIHF1ZSBzZWFuIGNvbmNlcHRvcyBkaXN0aW50b3MgcG9yCiAgICAgICBjYXN1YWxpZGFkIGVzIHByw6FjdGljYW1lbnRlIG51bGEuCiAgICAiIiIKICAgIHBhbGFicmFzX2EsIHBhbGFicmFzX2IgPSBzZXQoYS5zcGxpdCgpKSwgc2V0KGIuc3BsaXQoKSkKICAgIGlmIChwYWxhYnJhc19hICYgX05FR0FDSU9ORVNfRVRJUVVFVEEpICE9IChwYWxhYnJhc19iICYgX05FR0FDSU9ORVNfRVRJUVVFVEEpOgogICAgICAgIHJldHVybiBGYWxzZSAgICMgdW5hIHRpZW5lICJubyIvInNpbiIgeSBsYSBvdHJhIG5vOiBzb24gb3B1ZXN0YXMKCiAgICBmb3IgcGFyIGluIF9BTlRPTklNT1NfRVRJUVVFVEE6CiAgICAgICAgZW5fYSwgZW5fYiA9IHBhbGFicmFzX2EgJiBwYXIsIHBhbGFicmFzX2IgJiBwYXIKICAgICAgICBpZiBlbl9hIGFuZCBlbl9iIGFuZCBlbl9hICE9IGVuX2I6CiAgICAgICAgICAgIHJldHVybiBGYWxzZSAgICMgdW5hIHRpZW5lICJsYXJnbyIvImNvYnJhciIvLi4uIHkgbGEgb3RyYSBzdSBvcHVlc3RvCgogICAgcGEsIHBiID0gX3BhbGFicmFzX2Nhbm9uaWNhcyhhKSwgX3BhbGFicmFzX2Nhbm9uaWNhcyhiKQogICAgaWYgbm90IHBhIG9yIG5vdCBwYjoKICAgICAgICByZXR1cm4gRmFsc2UKICAgIGlmIHBhID09IHBiOgogICAgICAgIHJldHVybiBUcnVlCgogICAgIyBTb2xvIHBhcmEgZXRpcXVldGFzIGxhcmdhczogdG9sZXJhciBwYWxhYnJhcyBzdWVsdGFzIHF1ZSBjYW1iaWFyb24KICAgICMgKGVqLiAiZGV0ZXJtaW5hZG8iIHZzICJkZXRlcm1pbmFkYXMiKSBzaSBjYXNpIHRvZG8gZWwgcmVzdG8gY2FsemEuCiAgICBpZiBsZW4ocGEpID49IDUgYW5kIGxlbihwYikgPj0gNToKICAgICAgICBpbnRlcnNlY2Npb24gPSBsZW4ocGEgJiBwYikKICAgICAgICByZXR1cm4gaW50ZXJzZWNjaW9uIC8gbWF4KGxlbihwYSksIGxlbihwYikpID49IDAuOAogICAgcmV0dXJuIEZhbHNlCgoKX1JFX1BSRUZJSk9fSE9KQSA9IHJlLmNvbXBpbGUociJeXHMqKFtBLVphLXrDkcOxMC05XXsxLDR9KVxzKlwuXHMqLT9ccypcUyIpCgoKZGVmIF9wcmVmaWpvX2hvamEobm9tYnJlOiBzdHIpIC0+IHN0cjoKICAgICIiIicyMy4tIFNlZ21lbnRvcyBkZSB2ZW50YXMnIOKGkiAnMjMnIiIiCiAgICBtID0gX1JFX1BSRUZJSk9fSE9KQS5tYXRjaChub21icmUgb3IgIiIpCiAgICByZXR1cm4gbS5ncm91cCgxKS51cHBlcigpIGlmIG0gZWxzZSAiIgoKCiMgSG9qYXMgYXJtYWRhcyBjb21vIERPUyBUQUJMQVMgQ09NUExFVEFTIEFQSUxBREFTIGRlIGHDsW9zIGRpc3RpbnRvczoKIyBhcnJpYmEgZWwgcGVyw61vZG8gYWN0dWFsICgyMDI2KSB5IGFiYWpvIGxvcyBtaXNtb3MgcGVyw61vZG9zIGRlbCBhw7FvCiMgYW50ZXJpb3IgKDIwMjUpLiBFbiBlc3RhcyBub3RhcyBsYSB0YWJsYSBkZSBhYmFqbyBkZWwgZGVzdGlubyBjb3JyZXNwb25kZQojIGEgbGEgdGFibGEgZGUgQVJSSUJBIGRlbCBhcmNoaXZvIGZ1ZW50ZSAocXVlIGVzIGVsIGNvbXBhcmF0aXZvIGRlbCBhw7FvCiMgYW50ZXJpb3IpLCB5IGxhIHRhYmxhIGRlIGFycmliYSBkZWwgZGVzdGlubyBubyB0aWVuZSBjb250cmEgcXXDqSB2YWxpZGFyc2UuCkhPSkFTX1RBQkxBX0FOVUFMX0FQSUxBREEgPSB7IjIzIn0KCgpkZWYgX2ZpbGFfa3dfZW5fY29sKGNlbGxzOiBsaXN0W2xpc3RdLCBrdzogc3RyLCBjb2w6IGludCkgLT4gaW50IHwgTm9uZToKICAgICIiIsONbmRpY2UgZGUgbGEgZmlsYSBkb25kZSBhcGFyZWNlIGt3IGRlbnRybyBkZSBsYSBjb2x1bW5hIGNvbC4iIiIKICAgIGlmIG5vdCBrdyBvciBjb2wgaXMgTm9uZToKICAgICAgICByZXR1cm4gTm9uZQogICAgZm9yIHJpLCByb3cgaW4gZW51bWVyYXRlKGNlbGxzKToKICAgICAgICBpZiBjb2wgPCBsZW4ocm93KSBhbmQgaXNpbnN0YW5jZShyb3dbY29sXSwgZGljdCk6CiAgICAgICAgICAgIGZvciB2ayBpbiAoImNhbGN1bGF0ZWRWYWx1ZSIsICJ2YWx1ZSIpOgogICAgICAgICAgICAgICAgaWYga3cgaW4gc3RyKHJvd1tjb2xdLmdldCh2aywgIiIpIG9yICIiKS5sb3dlcigpOgogICAgICAgICAgICAgICAgICAgIHJldHVybiByaQogICAgcmV0dXJuIE5vbmUKCgphc3luYyBkZWYgX2dldF9zaGVldHMoc3NfaWQ6IHN0cikgLT4gZGljdFtzdHIsIHN0cl06CiAgICByZXN1bHQ6IGRpY3Rbc3RyLCBzdHJdID0ge30KICAgIHVybCA9IGYie1BMQVRGT1JNX1VSTH0vc3ByZWFkc2hlZXRzL3tzc19pZH0vc2hlZXRzIgogICAgd2hpbGUgdXJsOgogICAgICAgIHIgICAgPSBhd2FpdCBfd2suZ2V0KHVybCkKICAgICAgICBkYXRhID0gci5qc29uKCkKICAgICAgICBmb3IgcyBpbiBkYXRhLmdldCgiZGF0YSIsIFtdKToKICAgICAgICAgICAgcmVzdWx0W3NbIm5hbWUiXV0gPSBzWyJpZCJdCiAgICAgICAgdXJsID0gZGF0YS5nZXQoIkBuZXh0TGluayIpCiAgICByZXR1cm4gcmVzdWx0CgoKYXN5bmMgZGVmIF9yZWFkX3NoZWV0X2NlbGxzKHNzX2lkOiBzdHIsIHNoZWV0X2lkOiBzdHIpIC0+IGxpc3RbbGlzdF06CiAgICB1cmwgPSAoCiAgICAgICAgZiJ7UExBVEZPUk1fVVJMfS9zcHJlYWRzaGVldHMve3NzX2lkfS9zaGVldHMve3NoZWV0X2lkfSIKICAgICAgICAiL3NoZWV0ZGF0YT8kZmllbGRzPWNlbGxzLmNhbGN1bGF0ZWRWYWx1ZSxjZWxscy52YWx1ZSYkbWF4Y2VsbHNwZXJwYWdlPTUwMDAwIgogICAgKQogICAgciA9IGF3YWl0IF93ay5nZXQodXJsKQogICAgaWYgci5zdGF0dXNfY29kZSAhPSAyMDA6CiAgICAgICAgcmV0dXJuIFtdCiAgICByZXR1cm4gci5qc29uKCkuZ2V0KCJkYXRhIiwge30pLmdldCgiY2VsbHMiLCBbXSkKCgphc3luYyBkZWYgX3BvbGxfb3BlcmF0aW9uKGxvY2F0aW9uOiBzdHIsIG1heF9hdHRlbXB0czogaW50ID0gNDApIC0+IGJvb2w6CiAgICBpZiBub3QgbG9jYXRpb24uc3RhcnRzd2l0aCgiaHR0cCIpOgogICAgICAgIGxvY2F0aW9uID0gImh0dHBzOi8vYXBpLmFwcC53ZGVzay5jb20iICsgbG9jYXRpb24KICAgIGZvciBfIGluIHJhbmdlKG1heF9hdHRlbXB0cyk6CiAgICAgICAgYXdhaXQgYXN5bmNpby5zbGVlcCgzKQogICAgICAgIHRyeToKICAgICAgICAgICAgYm9keSA9IChhd2FpdCBfd2suZ2V0KGxvY2F0aW9uKSkuanNvbigpCiAgICAgICAgICAgIHN0ICAgPSBib2R5LmdldCgic3RhdHVzIiwgYm9keS5nZXQoImRhdGEiLCB7fSkuZ2V0KCJzdGF0dXMiLCAiIikpCiAgICAgICAgICAgIGlmIHN0ID09ICJjb21wbGV0ZWQiOgogICAgICAgICAgICAgICAgcmV0dXJuIFRydWUKICAgICAgICAgICAgaWYgc3QgaW4gKCJmYWlsZWQiLCAiZXJyb3IiKToKICAgICAgICAgICAgICAgIHJldHVybiBGYWxzZQogICAgICAgIGV4Y2VwdCBFeGNlcHRpb246CiAgICAgICAgICAgIHBhc3MKICAgIHJldHVybiBGYWxzZQoKCmFzeW5jIGRlZiBfdmVyaWZ5X3dyaXRlKHNzX2lkOiBzdHIsIHNpZDogc3RyLCBjb2xfaWR4OiBpbnQsIHN0YXJ0X3JvdzogaW50LAogICAgICAgICAgICAgICAgICAgICAgICAgdmFsdWVzOiBsaXN0LCBjbDogc3RyKSAtPiBsaXN0W3N0cl06CiAgICAiIiJSZWxlZSBsYSBob2phIGNvbXBsZXRhIChtaXNtbyBjYW1pbm8geWEgcHJvYmFkbyBxdWUgdXNhIGVsIHJlc3RvIGRlCiAgICBsYSBhcHAgcGFyYSBsZWVyIGNlbGRhczogX3JlYWRfc2hlZXRfY2VsbHMgKyBjYWxjdWxhdGVkVmFsdWUpIHkgZGV2dWVsdmUKICAgIGxhcyBjZWxkYXMgY3V5byB2YWxvciBOTyBjb2luY2lkZSBjb24gbG8gcXVlIHNlIGludGVudMOzIGVzY3JpYmlyCiAgICAoaW5kaWNpbyBkZSBjZWxkYSBibG9xdWVhZGEvcHJvdGVnaWRhIHF1ZSBXb3JraXZhIGlnbm9yw7MgZW4gc2lsZW5jaW8KICAgIGFsIGNvbXBsZXRhciBlbCBQVVQpLgoKICAgIFJlaW50ZW50YSBjb24gZXNwZXJhIHBvcnF1ZSBXb3JraXZhIHB1ZWRlIHRhcmRhciBlbiBwcm9wYWdhciBsYQogICAgZXNjcml0dXJhIGEgbGEgbGVjdHVyYSAoY29uc2lzdGVuY2lhIGV2ZW50dWFsKS4KICAgICIiIgogICAgbWlzbWF0Y2hlczogbGlzdFtzdHJdID0gW10KICAgIGZvciBpbnRlbnRvIGluIHJhbmdlKDMpOgogICAgICAgIGlmIGludGVudG8gPiAwOgogICAgICAgICAgICBhd2FpdCBhc3luY2lvLnNsZWVwKDIgKiBpbnRlbnRvKQogICAgICAgIHRyeToKICAgICAgICAgICAgY2VsbHMgPSBhd2FpdCBfcmVhZF9zaGVldF9jZWxscyhzc19pZCwgc2lkKQogICAgICAgIGV4Y2VwdCBFeGNlcHRpb246CiAgICAgICAgICAgIHJldHVybiBbXQoKICAgICAgICBtaXNtYXRjaGVzID0gW10KICAgICAgICBmb3IgaSwgd2FudCBpbiBlbnVtZXJhdGUodmFsdWVzKToKICAgICAgICAgICAgaWYgd2FudCBpcyBOb25lOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgcm93X2kgPSBzdGFydF9yb3cgKyBpCiAgICAgICAgICAgIHJvdyAgID0gY2VsbHNbcm93X2ldIGlmIHJvd19pIDwgbGVuKGNlbGxzKSBlbHNlIFtdCiAgICAgICAgICAgIGdvdCAgID0gX2N2KHJvd1tjb2xfaWR4XSkgaWYgY29sX2lkeCA8IGxlbihyb3cpIGVsc2UgTm9uZQogICAgICAgICAgICBnb3RfbnVtID0gZ290IGlmIGlzaW5zdGFuY2UoZ290LCAoaW50LCBmbG9hdCkpIGVsc2UgTm9uZQogICAgICAgICAgICBpZiBnb3RfbnVtIGlzIE5vbmUgb3IgYWJzKGdvdF9udW0gLSBmbG9hdCh3YW50KSkgPiAwLjU6CiAgICAgICAgICAgICAgICBtaXNtYXRjaGVzLmFwcGVuZChmIntjbH17c3RhcnRfcm93ICsgaSArIDF9IikKCiAgICAgICAgaWYgbm90IG1pc21hdGNoZXM6CiAgICAgICAgICAgIHJldHVybiBbXQogICAgcmV0dXJuIG1pc21hdGNoZXMKCgphc3luYyBkZWYgX3dyaXRlX2NvbHVtbihzc19pZDogc3RyLCBzaWQ6IHN0ciwgY29sX2lkeDogaW50LAogICAgICAgICAgICAgICAgICAgICAgICAgdmFsdWVzOiBsaXN0LCBzdGFydF9yb3c6IGludCA9IDApIC0+IHR1cGxlW2Jvb2wsIHN0ciB8IE5vbmVdOgogICAgIiIiRXNjcmliZSB1bmEgY29sdW1uYS4gUmV0b3JuYSAob2ssIG1vdGl2b19lcnJvcikg4oCUIG1vdGl2b19lcnJvciBlcyBOb25lIHNpIG9rLiIiIgogICAgY2wgPSBfY29sX2xldHRlcihjb2xfaWR4KQogICAgcjEgPSBzdGFydF9yb3cgKyAxCiAgICByMiA9IHIxICsgbGVuKHZhbHVlcykgLSAxCiAgICBybmcgPSBmIntjbH17cjF9OntjbH17cjJ9IgogICAgcnAgPSBhd2FpdCBfd2sucHV0KAogICAgICAgIGYie1BMQVRGT1JNX1VSTH0vc3ByZWFkc2hlZXRzL3tzc19pZH0vc2hlZXRzL3tzaWR9L3ZhbHVlcy97cm5nfSIsCiAgICAgICAganNvbj17InZhbHVlcyI6IFtbdl0gZm9yIHYgaW4gdmFsdWVzXX0sCiAgICApCiAgICBpZiBycC5zdGF0dXNfY29kZSA9PSAyMDI6CiAgICAgICAgb2sgPSBhd2FpdCBfcG9sbF9vcGVyYXRpb24ocnAuaGVhZGVycy5nZXQoIkxvY2F0aW9uIiwgIiIpKQogICAgICAgIGlmIG5vdCBvazoKICAgICAgICAgICAgcmV0dXJuIEZhbHNlLCBmIkxhIG9wZXJhY2nDs24gZGUgZXNjcml0dXJhIGVuIHtybmd9IGZhbGzDsyAodGltZW91dCB1IG9wZXJhY2nDs24gY2FuY2VsYWRhKS4iCgogICAgICAgICMgV29ya2l2YSBwdWVkZSByZXNwb25kZXIgImNvbXBsZXRlZCIgZSBpZ25vcmFyIGVuIHNpbGVuY2lvIGxhcwogICAgICAgICMgY2VsZGFzIGJsb3F1ZWFkYXMvcHJvdGVnaWRhcyBkZW50cm8gZGVsIHJhbmdvIOKAlCBzZSB2ZXJpZmljYSByZWxleWVuZG8uCiAgICAgICAgbWlzbWF0Y2hlcyA9IGF3YWl0IF92ZXJpZnlfd3JpdGUoc3NfaWQsIHNpZCwgY29sX2lkeCwgc3RhcnRfcm93LCB2YWx1ZXMsIGNsKQogICAgICAgIGlmIG1pc21hdGNoZXM6CiAgICAgICAgICAgIG1vdGl2byA9ICgKICAgICAgICAgICAgICAgIGYiQ2VsZGEocykgeycsICcuam9pbihtaXNtYXRjaGVzWzoxMF0pfSBubyBzZSBhY3R1YWxpemFyb24gdHJhcyBlc2NyaWJpciAiCiAgICAgICAgICAgICAgICBmIihwcm9iYWJsZW1lbnRlIEJMT1FVRUFEQShTKS9QUk9URUdJREEoUykgZW4gV29ya2l2YSkiCiAgICAgICAgICAgICkKICAgICAgICAgICAgcmV0dXJuIEZhbHNlLCBtb3Rpdm8KICAgICAgICByZXR1cm4gVHJ1ZSwgTm9uZQoKICAgIHRyeToKICAgICAgICBib2R5ID0gcnAuanNvbigpCiAgICAgICAgbXNnICA9IGJvZHkuZ2V0KCJtZXNzYWdlIikgb3IgYm9keS5nZXQoImVycm9yIikgb3Igc3RyKGJvZHkpCiAgICBleGNlcHQgRXhjZXB0aW9uOgogICAgICAgIG1zZyA9IHJwLnRleHRbOjMwMF0KCiAgICBpZiBycC5zdGF0dXNfY29kZSBpbiAoNDAwLCA0MDMsIDQwOSwgNDIyKSBhbmQgcmUuc2VhcmNoKHInbG9ja3xwcm90ZWN0fGJsb3F1ZScsIG1zZywgcmUuSSk6CiAgICAgICAgbW90aXZvID0gZiJDZWxkYShzKSB7cm5nfSBCTE9RVUVBREEoUykvUFJPVEVHSURBKFMpIGVuIFdvcmtpdmE6IHttc2dbOjIwMF19IgogICAgZWxzZToKICAgICAgICBtb3Rpdm8gPSBmIkVycm9yIEhUVFAge3JwLnN0YXR1c19jb2RlfSBhbCBlc2NyaWJpciB7cm5nfToge21zZ1s6MjAwXX0iCiAgICByZXR1cm4gRmFsc2UsIG1vdGl2bwoKCmFzeW5jIGRlZiBfbG9hZF9hbGxfZmlsZXMoKSAtPiBkaWN0W3N0ciwgc3RyXToKICAgIHJlc3VsdDogZGljdFtzdHIsIHN0cl0gPSB7fQogICAgdXJsID0gZiJ7UExBVEZPUk1fVVJMfS9maWxlcz93b3Jrc3BhY2VJZD17V09SS1NQQUNFX0lEfSZsaW1pdD0xMDAiCiAgICB3aGlsZSB1cmw6CiAgICAgICAgciAgICA9IGF3YWl0IF93ay5nZXQodXJsKQogICAgICAgIGRhdGEgPSByLmpzb24oKQogICAgICAgIGZvciBmIGluIGRhdGEuZ2V0KCJkYXRhIiwgW10pOgogICAgICAgICAgICByZXN1bHRbZlsibmFtZSJdXSA9IGZbImlkIl0KICAgICAgICB1cmwgPSBkYXRhLmdldCgiQG5leHRMaW5rIikKICAgIHJldHVybiByZXN1bHQKCgojIOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkAojIENPUElBUiBQRVJJT0RPIChjYXJwZXRhcyBtZW5zdWFsZXMvdHJpbWVzdHJhbGVzKSDigJQgbW9kdWxvICJDb3BpYXIgUGVyaW9kbyIKIyDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZAKIyBVc2EgbGEgQVBJIDIwMjYtMDEtMDEgZGUgV29ya2l2YSAoaHR0cHM6Ly9hcGkuYXBwLndkZXNrLmNvbSksIERJU1RJTlRBIGRlIGxhCiMgcXVlIHVzYSBlbCByZXN0byBkZWwgbW90b3IgKFBMQVRGT1JNX1VSTCA9IC4uLi9wbGF0Zm9ybS92MSwgdmVyc2lvbiAyMDIyLTAxLTAxCiMgdmlhIF93ay5faGVhZGVycygpKS4gRWwgZW5kcG9pbnQgZGUgY29waWEgZGUgbGEgdmVyc2lvbiAyMDIyLTAxLTAxCiMgKC9wcm90b3R5cGUvcGxhdGZvcm0vZmlsZXMve2lkfS9jb3B5KSBlc3RhIERFUFJFQ0FETyAoc3Vuc2V0IDIwMjctMDEtMzEpOwojIGVsIGRlIDIwMjYtMDEtMDEgKC9maWxlcy97aWR9L2NvcHkpIGVzIGVsIHZpZ2VudGUgeSBlbCB1bmljbyBjb24gbGFzCiMgb3BjaW9uZXMgbmVjZXNhcmlhcyAoc2hhbGxvd0NvcHksIG91dGxpbmUgbGFiZWxzLCBhdXRvbWF0aW9ucywgZXRjLikuCiMgUmVmZXJlbmNpYTogaHR0cHM6Ly9kZXZlbG9wZXJzLndvcmtpdmEuY29tLzIwMjYtMDEtMDEvY29weWZpbGUubWQKCl9BUElfUk9PVF8yMDI2ID0gImh0dHBzOi8vYXBpLmFwcC53ZGVzay5jb20iCgpNRVNFU19OT01CUkUgPSB7CiAgICAxOiAiRW5lcm8iLCAyOiAiRmVicmVybyIsIDM6ICJNYXJ6byIsIDQ6ICJBYnJpbCIsIDU6ICJNYXlvIiwgNjogIkp1bmlvIiwKICAgIDc6ICJKdWxpbyIsIDg6ICJBZ29zdG8iLCA5OiAiU2VwdGllbWJyZSIsIDEwOiAiT2N0dWJyZSIsIDExOiAiTm92aWVtYnJlIiwKICAgIDEyOiAiRGljaWVtYnJlIiwKfQpNRVNFU19DSUVSUkVfVFJJTUVTVFJFID0gezMsIDYsIDksIDEyfQoKCmFzeW5jIGRlZiBfaGVhZGVyc18yMDI2KCkgLT4gZGljdFtzdHIsIHN0cl06CiAgICB0b2tlbiA9IGF3YWl0IF93ay5fZ2V0X3Rva2VuKCkKICAgIHJldHVybiB7CiAgICAgICAgIkF1dGhvcml6YXRpb24iOiBmIkJlYXJlciB7dG9rZW59IiwKICAgICAgICAiQ29udGVudC1UeXBlIjogICJhcHBsaWNhdGlvbi9qc29uIiwKICAgICAgICAiWC1WZXJzaW9uIjogICAgICIyMDI2LTAxLTAxIiwKICAgIH0KCgpkZWYgbm9tYnJlX2NhcnBldGFfcGVyaW9kbyhtZXM6IGludCwgYW5pbzogaW50KSAtPiBzdHI6CiAgICAiIiJFajogbm9tYnJlX2NhcnBldGFfcGVyaW9kbyg3LCAyMDI2KSAtPiAnMDcgSnVsaW8gMjAyNicuIiIiCiAgICByZXR1cm4gZiJ7bWVzOjAyZH0ge01FU0VTX05PTUJSRVttZXNdfSB7YW5pb30iCgoKZGVmIHBlcmlvZG9fb3JpZ2VuKG1lc19kZXN0aW5vOiBpbnQsIGFuaW9fZGVzdGlubzogaW50KSAtPiB0dXBsZVtpbnQsIGludF06CiAgICAiIiJEZXRlcm1pbmEgcXVlIHBlcmlvZG8gaGF5IHF1ZSBjb3BpYXIgc2VndW4gbGEgcmVnbGEgZGVsIHVzdWFyaW86CiAgICAtIE1lc2VzIGRlIGNpZXJyZSB0cmltZXN0cmFsICgwMywgMDYsIDA5LCAxMik6IHNlIGNvcGlhIGVsIHRyaW1lc3RyZQogICAgICBhbnRlcmlvciAoZWouIHNlcHRpZW1icmUgY29waWEgZGUganVuaW8sIG5vIGRlIGFnb3N0bykuCiAgICAtIFJlc3RvIGRlIGxvcyBtZXNlczogc2UgY29waWEgZWwgbWVzIGNhbGVuZGFyaW8gYW50ZXJpb3IgUVVFIFRBTVBPQ08KICAgICAgc2VhIGNpZXJyZSB0cmltZXN0cmFsIC0tIHVuIGNpZXJyZSB0cmltZXN0cmFsIChkaWMsIGp1biwgbWFyLCBzZXApCiAgICAgIHRpZW5lIHVuYSBlc3RydWN0dXJhIGRpc3RpbnRhIChhw7FvL3RyaW1lc3RyZSBjZXJyYWRvKSB5IG5vIHNpcnZlIGRlCiAgICAgIGJhc2UgcGFyYSB1biBtZXMgbm9ybWFsLiBTaSBlbCBtZXMgaW5tZWRpYXRvIGFudGVyaW9yIGVzIHVuIGNpZXJyZSwKICAgICAgc2Ugc2lndWUgcmV0cm9jZWRpZW5kbyBoYXN0YSBlbmNvbnRyYXIgdW5vIHF1ZSBubyBsbyBzZWEgKGVqLiBlbmVybwogICAgICBOTyBjb3BpYSBkZSBkaWNpZW1icmUgLS0gY29waWEgZGUgbm92aWVtYnJlOyBhYnJpbCBOTyBjb3BpYSBkZSBtYXJ6bwogICAgICAtLSBjb3BpYSBkZSBmZWJyZXJvKS4KICAgIEVuIGFtYm9zIGNhc29zIHNlIG1hbmVqYSBlbCBjcnVjZSBkZSBhw7FvIChlai4gZW5lcm8gY29waWEgZGUgbm92aWVtYnJlCiAgICBkZWwgYcOxbyBhbnRlcmlvcjsgbWFyem8gY29waWEgZGUgZGljaWVtYnJlIGRlbCBhw7FvIGFudGVyaW9yKS4iIiIKICAgIGFuaW9fb3JpZ2VuID0gYW5pb19kZXN0aW5vCiAgICBpZiBtZXNfZGVzdGlubyBpbiBNRVNFU19DSUVSUkVfVFJJTUVTVFJFOgogICAgICAgIG1lc19vcmlnZW4gPSBtZXNfZGVzdGlubyAtIDMKICAgICAgICBpZiBtZXNfb3JpZ2VuIDwgMToKICAgICAgICAgICAgbWVzX29yaWdlbiArPSAxMgogICAgICAgICAgICBhbmlvX29yaWdlbiAtPSAxCiAgICAgICAgcmV0dXJuIG1lc19vcmlnZW4sIGFuaW9fb3JpZ2VuCgogICAgbWVzX29yaWdlbiA9IG1lc19kZXN0aW5vCiAgICB3aGlsZSBUcnVlOgogICAgICAgIG1lc19vcmlnZW4gLT0gMQogICAgICAgIGlmIG1lc19vcmlnZW4gPCAxOgogICAgICAgICAgICBtZXNfb3JpZ2VuICs9IDEyCiAgICAgICAgICAgIGFuaW9fb3JpZ2VuIC09IDEKICAgICAgICBpZiBtZXNfb3JpZ2VuIG5vdCBpbiBNRVNFU19DSUVSUkVfVFJJTUVTVFJFOgogICAgICAgICAgICByZXR1cm4gbWVzX29yaWdlbiwgYW5pb19vcmlnZW4KCgphc3luYyBkZWYgX2xpc3Rhcl9oaWpvcyhjb250YWluZXJfaWQ6IE9wdGlvbmFsW3N0cl0sIGtpbmQ6IE9wdGlvbmFsW3N0cl0gPSAiRm9sZGVyIikgLT4gbGlzdFtkaWN0XToKICAgICIiIkxpc3RhIGxvcyBoaWpvcyBESVJFQ1RPUyBkZSB1bmEgY2FycGV0YSAobyBkZSBsYSByYWl6IHNpIGNvbnRhaW5lcl9pZCBlcwogICAgTm9uZSksIGZpbHRyYWRvcyBwb3IgJ2tpbmQnIChOb25lID0gdG9kb3MgbG9zIHRpcG9zLCBzaW4gZmlsdHJhcikuIFVzYSBsYQogICAgQVBJIDIwMjYtMDEtMDEgKEdFVCAvZmlsZXMpLCBubyBlbCBfd2suZ2V0KCkgZGVsIHJlc3RvIGRlbCBtb3RvciAocXVlCiAgICBhcHVudGEgYSAvcGxhdGZvcm0vdjEsIG90cmEgdmVyc2lvbikuIiIiCiAgICBjbGllbnQgPSBhd2FpdCBfd2suX2Vuc3VyZV9jbGllbnQoKQogICAgY29udGVuZWRvciA9IGNvbnRhaW5lcl9pZCBpZiBjb250YWluZXJfaWQgZWxzZSAiIgogICAgZmlsdHJvID0gZiJjb250YWluZXIgZXEgJ3tjb250ZW5lZG9yfSciCiAgICBpZiBraW5kOgogICAgICAgIGZpbHRybyArPSBmIiBhbmQga2luZCBlcSAne2tpbmR9JyIKICAgIHVybCA9IGYie19BUElfUk9PVF8yMDI2fS9maWxlcyIKICAgIHBhcmFtcyA9IHsiJGZpbHRlciI6IGZpbHRybywgIiRtYXhwYWdlc2l6ZSI6IDIwMH0KICAgIHNhbGlkYTogbGlzdFtkaWN0XSA9IFtdCiAgICB3aGlsZSBUcnVlOgogICAgICAgIHIgPSBhd2FpdCBjbGllbnQuZ2V0KHVybCwgaGVhZGVycz1hd2FpdCBfaGVhZGVyc18yMDI2KCksIHBhcmFtcz1wYXJhbXMpCiAgICAgICAgci5yYWlzZV9mb3Jfc3RhdHVzKCkKICAgICAgICBkYXRhID0gci5qc29uKCkKICAgICAgICBzYWxpZGEuZXh0ZW5kKGRhdGEuZ2V0KCJkYXRhIiwgW10pKQogICAgICAgIG5leHRfbGluayA9IGRhdGEuZ2V0KCJAbmV4dExpbmsiKQogICAgICAgIGlmIG5vdCBuZXh0X2xpbms6CiAgICAgICAgICAgIGJyZWFrCiAgICAgICAgdXJsLCBwYXJhbXMgPSBuZXh0X2xpbmssIE5vbmUKICAgIHJldHVybiBzYWxpZGEKCgphc3luYyBkZWYgX2J1c2Nhcl9oaWpvX3Bvcl9ub21icmUoY29udGFpbmVyX2lkOiBPcHRpb25hbFtzdHJdLCBub21icmU6IHN0ciwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBraW5kOiBzdHIgPSAiRm9sZGVyIikgLT4gT3B0aW9uYWxbZGljdF06CiAgICAiIiJCdXNjYSwgZW50cmUgbG9zIGhpam9zIERJUkVDVE9TIGRlIGNvbnRhaW5lcl9pZCwgdW5vIGN1eW8gbm9tYnJlIGNhbGNlCiAgICAoc2luIGRpc3Rpbmd1aXIgbWF5dXMvbWludXMgbmkgZXNwYWNpb3MgZGUgc29icmEpLiIiIgogICAgaGlqb3MgPSBhd2FpdCBfbGlzdGFyX2hpam9zKGNvbnRhaW5lcl9pZCwga2luZCkKICAgIG9iamV0aXZvID0gbm9tYnJlLnN0cmlwKCkubG93ZXIoKQogICAgZm9yIGggaW4gaGlqb3M6CiAgICAgICAgaWYgaC5nZXQoIm5hbWUiLCAiIikuc3RyaXAoKS5sb3dlcigpID09IG9iamV0aXZvOgogICAgICAgICAgICByZXR1cm4gaAogICAgcmV0dXJuIE5vbmUKCgphc3luYyBkZWYgX2NyZWFyX2NhcnBldGEoY29udGFpbmVyX2lkOiBPcHRpb25hbFtzdHJdLCBub21icmU6IHN0ciwKICAgICAgICAgICAgICAgICAgICAgICAgICBsb2c9Tm9uZSwgcmVpbnRlbnRvczogaW50ID0gNikgLT4gZGljdDoKICAgICIiIkNyZWEgdW5hIGNhcnBldGEgVkFDSUEgZGVudHJvIGRlIGNvbnRhaW5lcl9pZCAoUE9TVCAvZmlsZXMgY29uCiAgICBraW5kPUZvbGRlcikuIERpc3RpbnRvIGRlIGxhIGNvcGlhIGRlIHBlcmlvZG8sIHF1ZSBkdXBsaWNhIHVuYSBjYXJwZXRhCiAgICBleGlzdGVudGUgY29uIHRvZG8gc3UgY29udGVuaWRvLgoKICAgIFdvcmtpdmEgY3JlYSBsb3MgYXJjaGl2b3MgZGUgZm9ybWEgQVNJTkNST05BOiByZWNpZW4gY3JlYWRhIHB1ZWRlIG5vCiAgICBhcGFyZWNlciB0b2RhdmlhIGVuIHVuIEdFVCwgcG9yIGVzbyBzZSByZWNvbnN1bHRhIGhhc3RhIHF1ZSBhcGFyZXpjYQogICAgYW50ZXMgZGUgZGV2b2x2ZXJsYSAoc2kgbm8sIGVsIHBhc28gc2lndWllbnRlIG5vIGxhIGVuY29udHJhcmlhKS4iIiIKICAgIGNsaWVudCA9IGF3YWl0IF93ay5fZW5zdXJlX2NsaWVudCgpCiAgICBib2R5ID0geyJuYW1lIjogbm9tYnJlLCAia2luZCI6ICJGb2xkZXIifQogICAgaWYgY29udGFpbmVyX2lkOgogICAgICAgIGJvZHlbImNvbnRhaW5lciJdID0gY29udGFpbmVyX2lkCiAgICByID0gYXdhaXQgY2xpZW50LnBvc3QoZiJ7X0FQSV9ST09UXzIwMjZ9L2ZpbGVzIiwKICAgICAgICAgICAgICAgICAgICAgICAgICBoZWFkZXJzPWF3YWl0IF9oZWFkZXJzXzIwMjYoKSwganNvbj1ib2R5KQogICAgaWYgci5zdGF0dXNfY29kZSBub3QgaW4gKDIwMCwgMjAxLCAyMDIpOgogICAgICAgIHJhaXNlIENvcGlhUGVyaW9kb0Vycm9yKAogICAgICAgICAgICBmIk5vIHNlIHB1ZG8gY3JlYXIgbGEgY2FycGV0YSAne25vbWJyZX0nIChIVFRQIHtyLnN0YXR1c19jb2RlfSk6IHtyLnRleHRbOjIwMF19IikKICAgIGlmIGxvZzoKICAgICAgICBsb2coZiJDYXJwZXRhICd7bm9tYnJlfScgY3JlYWRhLiIpCgogICAgZm9yIGludGVudG8gaW4gcmFuZ2UocmVpbnRlbnRvcyk6CiAgICAgICAgZW5jb250cmFkYSA9IGF3YWl0IF9idXNjYXJfaGlqb19wb3Jfbm9tYnJlKGNvbnRhaW5lcl9pZCwgbm9tYnJlKQogICAgICAgIGlmIGVuY29udHJhZGEgaXMgbm90IE5vbmU6CiAgICAgICAgICAgIHJldHVybiBlbmNvbnRyYWRhCiAgICAgICAgYXdhaXQgYXN5bmNpby5zbGVlcCgxICsgaW50ZW50bykKICAgIHJhaXNlIENvcGlhUGVyaW9kb0Vycm9yKAogICAgICAgIGYiTGEgY2FycGV0YSAne25vbWJyZX0nIHNlIGNyZW8gcGVybyBXb3JraXZhIHRvZGF2aWEgbm8gbGEgZGV2dWVsdmUuICIKICAgICAgICBmIkVzcGVyYSB1bm9zIHNlZ3VuZG9zIHkgdnVlbHZlIGEgaW50ZW50YXIuIikKCgpkZWYgX3BhdHJvbl9wZXJpb2RvKG1lczogaW50LCBhbmlvOiBpbnQpIC0+IHJlLlBhdHRlcm46CiAgICAiIiJDb2luY2lkZSBjb24gJ01NLUFBQUEnLCAnTU1fQUFBQScgbyAnTU0uQUFBQScgKGxvcyB0cmVzIHNlcGFyYWRvcmVzCiAgICB2aXN0b3MgZW4gbm9tYnJlcyBkZSBhcmNoaXZvIGRlIGVzdGEgYXBwKSBwYXJhIHVuIG1lcy9hw7FvIGRhZG8uIiIiCiAgICByZXR1cm4gcmUuY29tcGlsZShyZiJ7bWVzOjAyZH0oWy1fLl0pe2FuaW99IikKCgpfU1VGSUpPX0NPUElBX1JFID0gcmUuY29tcGlsZShyIlxzKlwoXGQrXCkkIikKCgpkZWYgX3F1aXRhcl9zdWZpam9fY29waWEobm9tYnJlOiBzdHIpIC0+IHN0cjoKICAgICIiIlF1aXRhIGVsL2xvcyBzdWZpam8ocykgZGUgZGVzYW1iaWd1YWNpb24gcXVlIFdPUktJVkEgYWdyZWdhIHNvbG8gZWwKICAgIG1pc21vIGEgY2FkYSBhcmNoaXZvIGRlbnRybyBkZSB1bmEgY29waWEgZGUgY2FycGV0YSAoZWouICcuLi4gKDEpJykgLS0KICAgIG5vIGVzIGFsZ28gcXVlIGVzdGUgbW90b3IgaGF5YSBlc2NyaXRvLCB5YSB2aWVuZSBhc2kgZW4gZWwgbm9tYnJlIGxlaWRvCiAgICBkZXNwdWVzIGRlIGNvcGlhci4gTGEgY2FycGV0YSBkZXN0aW5vIGVzIG51ZXZhLCBhc2kgcXVlIGVzZSBzdWZpam8gbm8KICAgIGFwb3J0YSBuYWRhOyBzZSBxdWl0YSAocmVwaXRpZW5kbyBwb3Igc2kgcXVlZGFyb24gdmFyaW9zIGFwaWxhZG9zIGRlCiAgICBjb3BpYXMgYW50ZXJpb3JlcyBzaW4gbGltcGlhciwgZWouICcuLi4gKDEpICgxKScpLiIiIgogICAgYW50ZXJpb3IgPSBOb25lCiAgICB3aGlsZSBhbnRlcmlvciAhPSBub21icmU6CiAgICAgICAgYW50ZXJpb3IgPSBub21icmUKICAgICAgICBub21icmUgPSBfU1VGSUpPX0NPUElBX1JFLnN1YigiIiwgbm9tYnJlKQogICAgcmV0dXJuIG5vbWJyZQoKCmRlZiBfcmVub21icmFyX3BlcmlvZG9fZW5fbm9tYnJlKG5vbWJyZTogc3RyLCBtZXNfb3JpZ2VuOiBpbnQsIGFuaW9fb3JpZ2VuOiBpbnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBtZXNfZGVzdGlubzogaW50LCBhbmlvX2Rlc3Rpbm86IGludCkgLT4gT3B0aW9uYWxbc3RyXToKICAgICIiIkRldnVlbHZlIGVsIG5vbWJyZSBjb24gZWwgcGVyaW9kbyBkZSBvcmlnZW4gcmVlbXBsYXphZG8gcG9yIGVsIGRlCiAgICBkZXN0aW5vIChtaXNtbyBzZXBhcmFkb3IgcXVlIHlhIHRlbmlhKSB5IHNpbiBlbCBzdWZpam8gJyhOKScgcXVlCiAgICBXb3JraXZhIGFncmVnYSBhdXRvbWF0aWNhbWVudGUgYWwgY29waWFyLCBvIE5vbmUgc2kgZWwgbm9tYnJlIE5PCiAgICBjb250aWVuZSBlbCBwZXJpb2RvIGRlIG9yaWdlbiAtLSBudW5jYSBzZSBpbnZlbnRhIHVuIG5vbWJyZSBhIGNpZWdhcy4iIiIKICAgIHBhdHJvbiA9IF9wYXRyb25fcGVyaW9kbyhtZXNfb3JpZ2VuLCBhbmlvX29yaWdlbikKICAgIGlmIG5vdCBwYXRyb24uc2VhcmNoKG5vbWJyZSk6CiAgICAgICAgcmV0dXJuIE5vbmUKICAgIG51ZXZvID0gcGF0cm9uLnN1YihsYW1iZGEgbTogZiJ7bWVzX2Rlc3Rpbm86MDJkfXttLmdyb3VwKDEpfXthbmlvX2Rlc3Rpbm99Iiwgbm9tYnJlKQogICAgcmV0dXJuIF9xdWl0YXJfc3VmaWpvX2NvcGlhKG51ZXZvKQoKCiMg4pSA4pSAIEFjdHVhbGl6YXIgcGFyYW1ldHJvIFRJTUUgZGUgbGFzIGNvbmV4aW9uZXMgd2RhdGEgKFF1ZXJ5IEJQQyAvIGVxdWl2Likg4pSA4pSACiMgQVBJIGRpc3RpbnRhIGRlIGxhcyBkb3MgYW50ZXJpb3JlczogV2RhdGEgKGNvbmV4aW9uZXMgZGUgZGF0b3MpLCBubwojIFBsYXRmb3JtLiBCYXNlIFVSTCBwcm9waWEsIHNpbiBYLVZlcnNpb24uCl9XREFUQV9ST09UID0gImh0dHBzOi8vaC5hcHAud2Rlc2suY29tL3Mvd2RhdGEvcHJlcC9hcGkvdjEiCgoKYXN5bmMgZGVmIF9oZWFkZXJzX3dkYXRhKCkgLT4gZGljdFtzdHIsIHN0cl06CiAgICB0b2tlbiA9IGF3YWl0IF93ay5fZ2V0X3Rva2VuKCkKICAgIHJldHVybiB7IkF1dGhvcml6YXRpb24iOiBmIkJlYXJlciB7dG9rZW59IiwgIkNvbnRlbnQtVHlwZSI6ICJhcHBsaWNhdGlvbi9qc29uIn0KCgpkZWYgX3ZhbG9yX3RpbWVfcGVyaW9kbyhtZXM6IGludCwgYW5pbzogaW50KSAtPiBzdHI6CiAgICAiIiJGb3JtYXRvIGRlbCBwYXJhbWV0cm8gVElNRSBkZSBsYXMgY29uZXhpb25lcyB3ZGF0YSwgdGFsIGNvbW8gc2UgdmUgZW4KICAgIGVsIHBhbmVsIGRlIFdvcmtpdmE6ICdBQUFBLk1NJyAoZWouICcyMDI2LjA3JyksIE5PICdNTS5BQUFBJy4iIiIKICAgIHJldHVybiBmInthbmlvfS57bWVzOjAyZH0iCgoKYXN5bmMgZGVmIF9hY3R1YWxpemFyX2NvbmV4aW9uZXNfdGltZShzcHJlYWRzaGVldF9pZDogc3RyLCB2YWxvcl9vcmlnZW46IHN0ciwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgdmFsb3JfZGVzdGlubzogc3RyLCBsb2c9Tm9uZSkgLT4gZGljdDoKICAgICIiIkJ1c2NhLCBlbnRyZSBsYXMgY29uZXhpb25lcyB3ZGF0YSBkZSB1biBzcHJlYWRzaGVldCAoZGVzdGluYXRpb25JZCksCiAgICBsYXMgcXVlIHRpZW5lbiBwYXJhbWV0cm8gVElNRSBjb24gZWwgdmFsb3IgZGVsIHBlcmlvZG8gZGUgT1JJR0VOCiAgICAoZWouICcyMDI2LjA3JykgeSBsYXMgcmVmcmVzY2EgY29uIGVsIFRJTUUgZGUgREVTVElOTyAoZWouICcyMDI2LjA4JyksCiAgICBzaW4gdG9jYXIgZWwgcmVzdG8gZGUgbG9zIHBhcmFtZXRyb3MgKENBVEVHT1JZLCBTT0NJRURBRCwgZXRjLikuIE5vCiAgICBkZXBlbmRlIGRlbCBub21icmUgZGUgbGEgaG9qYS9jb25leGlvbiAoJ1F1ZXJ5IEJQQycgZW4gSW5kaXZpZHVhbGVzLAogICAgb3RybyBub21icmUgZW4gQ29uc29saWRhZG9zKSAtLSBzZSBpZGVudGlmaWNhIHBvciBlbCB2YWxvciBkZSBUSU1FLiIiIgogICAgY2xpZW50ID0gYXdhaXQgX3drLl9lbnN1cmVfY2xpZW50KCkKICAgIHIgPSBhd2FpdCBjbGllbnQuZ2V0KAogICAgICAgIGYie19XREFUQV9ST09UfS9jb25uZWN0aW9ucyIsIGhlYWRlcnM9YXdhaXQgX2hlYWRlcnNfd2RhdGEoKSwKICAgICAgICBwYXJhbXM9eyJkZXN0aW5hdGlvbklkIjogc3ByZWFkc2hlZXRfaWQsICJkZXN0aW5hdGlvblR5cGUiOiAic3ByZWFkc2hlZXQifSkKICAgIGlmIHIuc3RhdHVzX2NvZGUgIT0gMjAwOgogICAgICAgIHJldHVybiB7ImFjdHVhbGl6YWRhcyI6IFtdLCAic2luX2NhbHphciI6IFtmIihubyBzZSBwdWRpZXJvbiBsaXN0YXIgY29uZXhpb25lczogSFRUUCB7ci5zdGF0dXNfY29kZX0pIl19CgogICAgYWN0dWFsaXphZGFzOiBsaXN0W3N0cl0gPSBbXQogICAgc2luX2NhbHphcjogbGlzdFtzdHJdID0gW10KICAgIGZvciBjIGluIHIuanNvbigpLmdldCgiYm9keSIsIFtdKToKICAgICAgICBwYXJhbXNfYWN0dWFsZXMgPSBjLmdldCgibGFzdFJ1blNvdXJjZVBhcmFtZXRlcnMiKSBvciB7fQogICAgICAgIGlmIHBhcmFtc19hY3R1YWxlcy5nZXQoIlRJTUUiKSAhPSB2YWxvcl9vcmlnZW46CiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgbnVldm9zX3BhcmFtcyA9IGRpY3QocGFyYW1zX2FjdHVhbGVzKQogICAgICAgIG51ZXZvc19wYXJhbXNbIlRJTUUiXSA9IHZhbG9yX2Rlc3Rpbm8KICAgICAgICBjaWQgPSBjLmdldCgiY29ubmVjdGlvbklkIikKICAgICAgICBub21icmVfY29ubiA9IGMuZ2V0KCJuYW1lIikgb3IgIihzaW4gbm9tYnJlKSIKICAgICAgICByciA9IGF3YWl0IGNsaWVudC5wb3N0KAogICAgICAgICAgICBmIntfV0RBVEFfUk9PVH0vY29ubmVjdGlvbnMve2NpZH0vcmVmcmVzaCIsIGhlYWRlcnM9YXdhaXQgX2hlYWRlcnNfd2RhdGEoKSwKICAgICAgICAgICAganNvbj17CiAgICAgICAgICAgICAgICAiY29ubmVjdGlvbklkIjogY2lkLAogICAgICAgICAgICAgICAgInNvdXJjZVBhcmFtZXRlcnMiOiBudWV2b3NfcGFyYW1zLAogICAgICAgICAgICAgICAgInVzZVByZXZpb3VzRGVzdGluYXRpb25QYXJhbWV0ZXJzIjogVHJ1ZSwKICAgICAgICAgICAgICAgICJ1c2VQcmV2aW91c1NvdXJjZVBhcmFtZXRlcnMiOiBGYWxzZSwKICAgICAgICAgICAgfSkKICAgICAgICBpZiByci5zdGF0dXNfY29kZSBub3QgaW4gKDIwMCwgMjAyKToKICAgICAgICAgICAgc2luX2NhbHphci5hcHBlbmQoZiJ7bm9tYnJlX2Nvbm59IChmYWxsbyBlbCByZWZyZXNoOiBIVFRQIHtyci5zdGF0dXNfY29kZX0pIikKICAgICAgICAgICAgY29udGludWUKICAgICAgICBhY3R1YWxpemFkYXMuYXBwZW5kKG5vbWJyZV9jb25uKQogICAgICAgIGlmIGxvZzoKICAgICAgICAgICAgbG9nKGYiICBDb25leGnDs24gYWN0dWFsaXphZGE6IHtub21icmVfY29ubn0g4oCUIFRJTUUge3ZhbG9yX29yaWdlbn0gLT4ge3ZhbG9yX2Rlc3Rpbm99IikKICAgIHJldHVybiB7ImFjdHVhbGl6YWRhcyI6IGFjdHVhbGl6YWRhcywgInNpbl9jYWx6YXIiOiBzaW5fY2FsemFyfQoKCmFzeW5jIGRlZiBfcmVub21icmFyX2FyY2hpdm9zX2NvcGlhZG9zKG9wZXJhdGlvbl9pZDogc3RyLCBtZXNfb3JpZ2VuOiBpbnQsIGFuaW9fb3JpZ2VuOiBpbnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBtZXNfZGVzdGlubzogaW50LCBhbmlvX2Rlc3Rpbm86IGludCwgbG9nPU5vbmUpIC0+IGRpY3Q6CiAgICAiIiJSZWNvcnJlIGxvcyBhcmNoaXZvcyBxdWUgZGV2b2x2aW8gbGEgY29waWEgKGNvcHlGaWxlUmVzdWx0cyk6CiAgICAxKSBsZXMgcmVlbXBsYXphIGVsIHBlcmlvZG8gZGUgb3JpZ2VuIHBvciBlbCBkZSBkZXN0aW5vIGVuIGVsIG5vbWJyZSwKICAgICAgIGN1YW5kbyBsbyBlbmN1ZW50cmEgKGVqLiAnRTIwMF9DT05TT18wNy0yMDI2X0Jhc2UgTm90YXMgQ0dFJyAtPgogICAgICAgJy4uLl8wOC0yMDI2Xy4uLicpLiBMb3MgcXVlIG5vIGNhbHphbiBxdWVkYW4gbGlzdGFkb3MgcGFyYSByZXZpc2FyCiAgICAgICBhIG1hbm8sIG51bmNhIHNlIGxlcyBpbnZlbnRhIHVuIG5vbWJyZS4KICAgIDIpIGVuIGxvcyBzcHJlYWRzaGVldHMsIGFjdHVhbGl6YSBlbCBwYXJhbWV0cm8gVElNRSBkZSBzdXMgY29uZXhpb25lcwogICAgICAgd2RhdGEgKGVqLiAnUXVlcnkgQlBDJykgZGVsIHBlcmlvZG8gZGUgb3JpZ2VuIGFsIGRlIGRlc3Rpbm8uIiIiCiAgICBjbGllbnQgPSBhd2FpdCBfd2suX2Vuc3VyZV9jbGllbnQoKQogICAgcmVub21icmFkb3M6IGxpc3Rbc3RyXSA9IFtdCiAgICBzaW5fY2FsemFyOiBsaXN0W3N0cl0gPSBbXQogICAgY29uZXhpb25lc19hY3R1YWxpemFkYXM6IGxpc3Rbc3RyXSA9IFtdCiAgICBjb25leGlvbmVzX3Npbl9jYWx6YXI6IGxpc3Rbc3RyXSA9IFtdCgogICAgdXJsID0gZiJ7X0FQSV9ST09UXzIwMjZ9L29wZXJhdGlvbnMve29wZXJhdGlvbl9pZH0vY29weUZpbGVSZXN1bHRzIgogICAgcGFyYW1zID0geyIkbWF4cGFnZXNpemUiOiAyMDB9CiAgICByZXN1bHRhZG9zOiBsaXN0W2RpY3RdID0gW10KICAgIHdoaWxlIFRydWU6CiAgICAgICAgciA9IGF3YWl0IGNsaWVudC5nZXQodXJsLCBoZWFkZXJzPWF3YWl0IF9oZWFkZXJzXzIwMjYoKSwgcGFyYW1zPXBhcmFtcykKICAgICAgICByLnJhaXNlX2Zvcl9zdGF0dXMoKQogICAgICAgIGRhdGEgPSByLmpzb24oKQogICAgICAgIHJlc3VsdGFkb3MuZXh0ZW5kKGRhdGEuZ2V0KCJkYXRhIiwgW10pKQogICAgICAgIG5leHRfbGluayA9IGRhdGEuZ2V0KCJAbmV4dExpbmsiKQogICAgICAgIGlmIG5vdCBuZXh0X2xpbms6CiAgICAgICAgICAgIGJyZWFrCiAgICAgICAgdXJsLCBwYXJhbXMgPSBuZXh0X2xpbmssIE5vbmUKCiAgICB2YWxvcl90aW1lX29yaWdlbiAgPSBfdmFsb3JfdGltZV9wZXJpb2RvKG1lc19vcmlnZW4sIGFuaW9fb3JpZ2VuKQogICAgdmFsb3JfdGltZV9kZXN0aW5vID0gX3ZhbG9yX3RpbWVfcGVyaW9kbyhtZXNfZGVzdGlubywgYW5pb19kZXN0aW5vKQoKICAgIGZvciBpdGVtIGluIHJlc3VsdGFkb3M6CiAgICAgICAgaWYgaXRlbS5nZXQoImtpbmQiKSA9PSAiRm9sZGVyIjoKICAgICAgICAgICAgY29udGludWUgICMgbGEgY2FycGV0YSB5YSBxdWVkbyBjb24gc3Ugbm9tYnJlIHZpYSBkZXN0aW5hdGlvbk5hbWUKICAgICAgICBmaWQgPSBpdGVtLmdldCgiaWQiKQogICAgICAgIGlmIG5vdCBmaWQ6CiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgcmYgPSBhd2FpdCBjbGllbnQuZ2V0KGYie19BUElfUk9PVF8yMDI2fS9maWxlcy97ZmlkfSIsIGhlYWRlcnM9YXdhaXQgX2hlYWRlcnNfMjAyNigpKQogICAgICAgIGlmIHJmLnN0YXR1c19jb2RlICE9IDIwMDoKICAgICAgICAgICAgc2luX2NhbHphci5hcHBlbmQoZiIobm8gc2UgcHVkbyBsZWVyIGVsIGFyY2hpdm8ge2ZpZH0pIikKICAgICAgICAgICAgY29udGludWUKICAgICAgICBub21icmVfYWN0dWFsID0gcmYuanNvbigpLmdldCgibmFtZSIsICIiKQogICAgICAgIG51ZXZvX25vbWJyZSA9IF9yZW5vbWJyYXJfcGVyaW9kb19lbl9ub21icmUoCiAgICAgICAgICAgIG5vbWJyZV9hY3R1YWwsIG1lc19vcmlnZW4sIGFuaW9fb3JpZ2VuLCBtZXNfZGVzdGlubywgYW5pb19kZXN0aW5vKQogICAgICAgIGlmIG51ZXZvX25vbWJyZSBpcyBOb25lOgogICAgICAgICAgICBzaW5fY2FsemFyLmFwcGVuZChub21icmVfYWN0dWFsKQogICAgICAgIGVsc2U6CiAgICAgICAgICAgIHJwID0gYXdhaXQgY2xpZW50LnBhdGNoKAogICAgICAgICAgICAgICAgZiJ7X0FQSV9ST09UXzIwMjZ9L2ZpbGVzL3tmaWR9IiwgaGVhZGVycz1hd2FpdCBfaGVhZGVyc18yMDI2KCksCiAgICAgICAgICAgICAgICBqc29uPVt7Im9wIjogInJlcGxhY2UiLCAicGF0aCI6ICIvbmFtZSIsICJ2YWx1ZSI6IG51ZXZvX25vbWJyZX1dKQogICAgICAgICAgICBpZiBycC5zdGF0dXNfY29kZSBub3QgaW4gKDIwMCwgMjAyLCAyMDQpOgogICAgICAgICAgICAgICAgc2luX2NhbHphci5hcHBlbmQoZiJ7bm9tYnJlX2FjdHVhbH0gKGZhbGxvIGVsIHJlbm9tYnJhZG86IEhUVFAge3JwLnN0YXR1c19jb2RlfSkiKQogICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgcmVub21icmFkb3MuYXBwZW5kKGYie25vbWJyZV9hY3R1YWx9IC0+IHtudWV2b19ub21icmV9IikKICAgICAgICAgICAgICAgIGlmIGxvZzoKICAgICAgICAgICAgICAgICAgICBsb2coZiIgIFJlbm9tYnJhZG86IHtub21icmVfYWN0dWFsfSAtPiB7bnVldm9fbm9tYnJlfSIpCgogICAgICAgIGlmIGl0ZW0uZ2V0KCJraW5kIikgPT0gIlNwcmVhZHNoZWV0IjoKICAgICAgICAgICAgcmVzX2Nvbm4gPSBhd2FpdCBfYWN0dWFsaXphcl9jb25leGlvbmVzX3RpbWUoCiAgICAgICAgICAgICAgICBmaWQsIHZhbG9yX3RpbWVfb3JpZ2VuLCB2YWxvcl90aW1lX2Rlc3Rpbm8sIGxvZz1sb2cpCiAgICAgICAgICAgIGNvbmV4aW9uZXNfYWN0dWFsaXphZGFzLmV4dGVuZChyZXNfY29ublsiYWN0dWFsaXphZGFzIl0pCiAgICAgICAgICAgIGNvbmV4aW9uZXNfc2luX2NhbHphci5leHRlbmQoCiAgICAgICAgICAgICAgICBmIntub21icmVfYWN0dWFsfToge3N9IiBmb3IgcyBpbiByZXNfY29ublsic2luX2NhbHphciJdKQoKICAgIGlmIGxvZyBhbmQgc2luX2NhbHphcjoKICAgICAgICBsb2coZiJ7bGVuKHNpbl9jYWx6YXIpfSBhcmNoaXZvKHMpIHNpbiBlbCBwZXJpb2RvIGRlIG9yaWdlbiBlbiBlbCBub21icmUgIgogICAgICAgICAgICBmIihubyBzZSB0b2Nhcm9uLCByZXZpc2FyIG1hbnVhbG1lbnRlKToiKQogICAgICAgIGZvciBuIGluIHNpbl9jYWx6YXI6CiAgICAgICAgICAgIGxvZyhmIiAgLSB7bn0iKQogICAgaWYgbG9nIGFuZCBjb25leGlvbmVzX3Npbl9jYWx6YXI6CiAgICAgICAgbG9nKGYie2xlbihjb25leGlvbmVzX3Npbl9jYWx6YXIpfSBjb25leGlvbihlcykgcXVlIG5vIHNlIHB1ZGllcm9uICIKICAgICAgICAgICAgZiJhY3R1YWxpemFyIChyZXZpc2FyIG1hbnVhbG1lbnRlKToiKQogICAgICAgIGZvciBuIGluIGNvbmV4aW9uZXNfc2luX2NhbHphcjoKICAgICAgICAgICAgbG9nKGYiICAtIHtufSIpCgogICAgcmV0dXJuIHsKICAgICAgICAicmVub21icmFkb3MiOiByZW5vbWJyYWRvcywgInNpbl9jYWx6YXIiOiBzaW5fY2FsemFyLAogICAgICAgICJjb25leGlvbmVzX2FjdHVhbGl6YWRhcyI6IGNvbmV4aW9uZXNfYWN0dWFsaXphZGFzLAogICAgICAgICJjb25leGlvbmVzX3Npbl9jYWx6YXIiOiBjb25leGlvbmVzX3Npbl9jYWx6YXIsCiAgICB9CgoKY2xhc3MgQ29waWFQZXJpb2RvRXJyb3IoRXhjZXB0aW9uKToKICAgICIiIkVycm9yIGRlIG5lZ29jaW8gKGNhcnBldGEgbm8gZW5jb250cmFkYSwgZGVzdGlubyB5YSBleGlzdGUsIGV0Yy4pIC0tCiAgICBubyB1biBlcnJvciB0ZWNuaWNvIGRlIGxhIEFQSS4gU2UgbXVlc3RyYSB0YWwgY3VhbCBhbCB1c3VhcmlvLiIiIgoKCmFzeW5jIGRlZiByZXNvbHZlcl9ydXRhc19jb3BpYShtZXNfZGVzdGlubzogaW50LCBhbmlvX2Rlc3Rpbm86IGludCwgbG9nPU5vbmUpIC0+IGRpY3Q6CiAgICAiIiJFbmN1ZW50cmEgbGFzIGNhcnBldGFzIG9yaWdlbiB5IGRlc3Rpbm8gZW4gV29ya2l2YSBhbnRlcyBkZSBjb3BpYXIuCiAgICBFc3RhZG9zIEZpbmFuY2llcm9zIC8ge2FuaW99IC8ge05OIE1lcyBBQUFBfS4KCiAgICBMbyB1bmljbyBxdWUgcHVlZGUgY3JlYXIgZXMgbGEgY2FycGV0YSBkZWwgQcORTyBkZSBkZXN0aW5vIHNpIG5vIGV4aXN0ZQogICAgKGNhc28gdGlwaWNvOiBlbmVybyBkZSB1biBhw7FvIG51ZXZvKS4gQ3JlYXIgdW5hIGNhcnBldGEgdmFjaWEgbm8gcGlzYQogICAgbmFkYTsgZWwgY29udGVuaWRvIGxvIHBvbmUgZGVzcHVlcyBsYSBjb3BpYS4KCiAgICBMYW56YSBDb3BpYVBlcmlvZG9FcnJvciBzaSBmYWx0YSBhbGd1bmEgY2FycGV0YSBpbnRlcm1lZGlhIG8gc2kgZWwKICAgIGRlc3Rpbm8geWEgZXhpc3RlIChyZWdsYSBkZWwgdXN1YXJpbzogbnVuY2Egc29icmVzY3JpYmlyL21lemNsYXIpLiIiIgogICAgbWVzX29yaWdlbiwgYW5pb19vcmlnZW4gPSBwZXJpb2RvX29yaWdlbihtZXNfZGVzdGlubywgYW5pb19kZXN0aW5vKQogICAgbm9tYnJlX29yaWdlbiAgPSBub21icmVfY2FycGV0YV9wZXJpb2RvKG1lc19vcmlnZW4sIGFuaW9fb3JpZ2VuKQogICAgbm9tYnJlX2Rlc3Rpbm8gPSBub21icmVfY2FycGV0YV9wZXJpb2RvKG1lc19kZXN0aW5vLCBhbmlvX2Rlc3Rpbm8pCgogICAgcmFpeiA9IGF3YWl0IF9idXNjYXJfaGlqb19wb3Jfbm9tYnJlKE5vbmUsICJFc3RhZG9zIEZpbmFuY2llcm9zIikKICAgIGlmIHJhaXogaXMgTm9uZToKICAgICAgICByYWlzZSBDb3BpYVBlcmlvZG9FcnJvcigKICAgICAgICAgICAgIk5vIHNlIGVuY29udHJvIGxhIGNhcnBldGEgJ0VzdGFkb3MgRmluYW5jaWVyb3MnIGVuIGxhIHJhaXogZGVsIHdvcmtzcGFjZS4iKQoKICAgIGFuaW9fb3JpZ2VuX2ZvbGRlciA9IGF3YWl0IF9idXNjYXJfaGlqb19wb3Jfbm9tYnJlKHJhaXpbImlkIl0sIHN0cihhbmlvX29yaWdlbikpCiAgICBpZiBhbmlvX29yaWdlbl9mb2xkZXIgaXMgTm9uZToKICAgICAgICByYWlzZSBDb3BpYVBlcmlvZG9FcnJvcigKICAgICAgICAgICAgZiJObyBzZSBlbmNvbnRybyBsYSBjYXJwZXRhIGRlbCBhw7FvIGRlIG9yaWdlbiAne2FuaW9fb3JpZ2VufScgIgogICAgICAgICAgICBmImRlbnRybyBkZSAnRXN0YWRvcyBGaW5hbmNpZXJvcycuIikKCiAgICBvcmlnZW4gPSBhd2FpdCBfYnVzY2FyX2hpam9fcG9yX25vbWJyZShhbmlvX29yaWdlbl9mb2xkZXJbImlkIl0sIG5vbWJyZV9vcmlnZW4pCiAgICBpZiBvcmlnZW4gaXMgTm9uZToKICAgICAgICByYWlzZSBDb3BpYVBlcmlvZG9FcnJvcigKICAgICAgICAgICAgZiJObyBzZSBlbmNvbnRybyBsYSBjYXJwZXRhIGRlIG9yaWdlbiAne25vbWJyZV9vcmlnZW59JyAiCiAgICAgICAgICAgIGYiZGVudHJvIGRlICdFc3RhZG9zIEZpbmFuY2llcm9zL3thbmlvX29yaWdlbn0nLiIpCgogICAgYW5pb19kZXN0aW5vX2ZvbGRlciA9IGF3YWl0IF9idXNjYXJfaGlqb19wb3Jfbm9tYnJlKHJhaXpbImlkIl0sIHN0cihhbmlvX2Rlc3Rpbm8pKQogICAgaWYgYW5pb19kZXN0aW5vX2ZvbGRlciBpcyBOb25lOgogICAgICAgICMgQ2FzbyB0aXBpY286IGVuZXJvIGRlIHVuIGHDsW8gbnVldm8sIGRvbmRlIGxhIGNhcnBldGEgZGVsIGHDsW8gdG9kYXZpYQogICAgICAgICMgbm8gZXhpc3RlLiBTZSBjcmVhIHZhY2lhIChQT1NUIC9maWxlcyBraW5kPUZvbGRlcikgeSBsYSBjb3BpYSBkZWwKICAgICAgICAjIHBlcmlvZG8gdmEgYWRlbnRyby4gQ3JlYXIgdW5hIGNhcnBldGEgdmFjaWEgZXMgaW5vZmVuc2l2byB5IG5vIHBpc2EKICAgICAgICAjIG5hZGEgLS0gZGlzdGludG8gZGUgbGEgY29waWEsIHF1ZSBzaSBtdWV2ZSBjb250ZW5pZG8uCiAgICAgICAgaWYgbG9nOgogICAgICAgICAgICBsb2coZiJMYSBjYXJwZXRhIGRlbCBhw7FvICd7YW5pb19kZXN0aW5vfScgbm8gZXhpc3RlIHRvZGF2aWE7IGNyZWFuZG9sYS4uLiIpCiAgICAgICAgYW5pb19kZXN0aW5vX2ZvbGRlciA9IGF3YWl0IF9jcmVhcl9jYXJwZXRhKHJhaXpbImlkIl0sIHN0cihhbmlvX2Rlc3Rpbm8pLCBsb2c9bG9nKQogICAgICAgIGNyZW9fYW5pbyA9IFRydWUKICAgIGVsc2U6CiAgICAgICAgY3Jlb19hbmlvID0gRmFsc2UKCiAgICB5YV9leGlzdGUgPSBhd2FpdCBfYnVzY2FyX2hpam9fcG9yX25vbWJyZShhbmlvX2Rlc3Rpbm9fZm9sZGVyWyJpZCJdLCBub21icmVfZGVzdGlubykKICAgIGlmIHlhX2V4aXN0ZSBpcyBub3QgTm9uZToKICAgICAgICByYWlzZSBDb3BpYVBlcmlvZG9FcnJvcigKICAgICAgICAgICAgZiJZYSBleGlzdGUgdW5hIGNhcnBldGEgJ3tub21icmVfZGVzdGlub30nIGRlbnRybyBkZSAiCiAgICAgICAgICAgIGYiJ0VzdGFkb3MgRmluYW5jaWVyb3Mve2FuaW9fZGVzdGlub30nLiBObyBzZSBjb3BpYSBuYWRhIHBhcmEgbm8gIgogICAgICAgICAgICBmIm1lemNsYXIgbyBzb2JyZXNjcmliaXIgYXJjaGl2b3Mg4oCUIHJldmlzYSBlc2EgY2FycGV0YSBtYW51YWxtZW50ZS4iKQoKICAgIHJldHVybiB7CiAgICAgICAgIm5vbWJyZV9vcmlnZW4iOiAgICAgICAgbm9tYnJlX29yaWdlbiwKICAgICAgICAibm9tYnJlX2Rlc3Rpbm8iOiAgICAgICBub21icmVfZGVzdGlubywKICAgICAgICAib3JpZ2VuX2lkIjogICAgICAgICAgICBvcmlnZW5bImlkIl0sCiAgICAgICAgImFuaW9fZGVzdGlub19mb2xkZXJfaWQiOiBhbmlvX2Rlc3Rpbm9fZm9sZGVyWyJpZCJdLAogICAgICAgICJjcmVvX2NhcnBldGFfYW5pbyI6ICAgIGNyZW9fYW5pbywKICAgIH0KCgojIOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkOKVkAojIFBVQkxJQ0FSIExJTktJTkcgKHNtYXJ0IGxpbmtzKSBkZSB0b2RvcyBsb3MgZG9jdW1lbnRvcyBkZSB1biBwZXJpb2RvCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCiMgRW5kcG9pbnRzIHBhcmFsZWxvcyBwb3IgdGlwbyBkZSBhcmNoaXZvIChtaXNtbyBzaGFwZSwgZGlzdGludGEgcnV0YSk6CiMgICBQT1NUIC9zcHJlYWRzaGVldHMve2lkfS9saW5rcy9wdWJsaWNhdGlvbgojICAgUE9TVCAvZG9jdW1lbnRzL3tpZH0vbGlua3MvcHVibGljYXRpb24KIyAgIFBPU1QgL3ByZXNlbnRhdGlvbnMve2lkfS9saW5rcy9wdWJsaWNhdGlvbgojIEJvZHk6IHsicHVibGlzaFR5cGUiOiAiYWxsTGlua3MifSAtLSBwdWJsaWNhIFRPRE9TIGxvcyBsaW5rcyBkZWwgYXJjaGl2bywKIyBubyBzb2xvIGxvcyBlZGl0YWRvcyBwb3IgZWwgdXN1YXJpbyBhY3R1YWwgKCJvd25MaW5rcyIsIHF1ZSBlcyBlbCBvdHJvCiMgdmFsb3IgdmFsaWRvIHBlcm8gbm8gbG8gcXVlIHBpZGlvIGVsIHVzdWFyaW86ICJxdWUgcHVibGlxdWUgdG9kb3MiKS4KIyBSZWZlcmVuY2lhOiBodHRwczovL2RldmVsb3BlcnMud29ya2l2YS5jb20vMjAyNi0wMS0wMS9zcHJlYWRzaGVldGxpbmtzcHVibGljYXRpb24ubWQKCl9SVVRBX1BVQkxJQ0FDSU9OX1BPUl9LSU5EID0gewogICAgIlNwcmVhZHNoZWV0IjogICJzcHJlYWRzaGVldHMiLAogICAgIkRvY3VtZW50IjogICAgICJkb2N1bWVudHMiLAogICAgIlByZXNlbnRhdGlvbiI6ICJwcmVzZW50YXRpb25zIiwKfQoKCmFzeW5jIGRlZiBfbGlzdGFyX2FyY2hpdm9zX3JlY3Vyc2l2byhjb250YWluZXJfaWQ6IHN0ciwgbG9nPU5vbmUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgX3Byb2Z1bmRpZGFkOiBpbnQgPSAwKSAtPiBsaXN0W2RpY3RdOgogICAgIiIiTGlzdGEgVE9ET1MgbG9zIGFyY2hpdm9zIGRlbnRybyBkZSB1bmEgY2FycGV0YSwgZW50cmFuZG8gdGFtYmllbiBlbgogICAgc3VzIHN1YmNhcnBldGFzIChyZWN1cnNpdm8pLiBOZWNlc2FyaW8gcG9ycXVlIHVuYSBjYXJwZXRhIGRlIHBlcmlvZG8gbm8KICAgIHRpZW5lIHRvZG9zIGxvcyBhcmNoaXZvcyBzdWVsdG9zIGVuIGxhIHJhaXo6IGxvcyBCYXNlIE5vdGFzIHZpdmVuIGVuCiAgICBzdWJjYXJwZXRhcywgeSBsaXN0YXIgc29sbyBsb3MgaGlqb3MgRElSRUNUT1MgbG9zIGRlamFiYSBmdWVyYS4KCiAgICBMYXMgc3ViY2FycGV0YXMgZGVsIG1pc21vIG5pdmVsIHNlIHJlY29ycmVuIEVOIFBBUkFMRUxPIChhbnRlcyBlcmEgdW5hCiAgICBwb3IgdW5hKSAtLSBjb24gdmFyaW9zIG5pdmVsZXMgZGUgc3ViY2FycGV0YXMgZXN0byBhY29ydGEgYmFzdGFudGUgZWwKICAgIGxpc3RhZG8gaW5pY2lhbC4iIiIKICAgIGlmIF9wcm9mdW5kaWRhZCA+IDEwOiAgICMgZ3VhcmRhIGNvbnRyYSBqZXJhcnF1aWFzIHBhdG9sb2dpY2FzL2NpY2xvcwogICAgICAgIHJldHVybiBbXQogICAgaGlqb3MgPSBhd2FpdCBfbGlzdGFyX2hpam9zKGNvbnRhaW5lcl9pZCwga2luZD1Ob25lKQogICAgYXJjaGl2b3M6IGxpc3RbZGljdF0gPSBbaCBmb3IgaCBpbiBoaWpvcyBpZiBoLmdldCgia2luZCIpICE9ICJGb2xkZXIiXQogICAgc3ViY2FycGV0YXMgPSBbaCBmb3IgaCBpbiBoaWpvcyBpZiBoLmdldCgia2luZCIpID09ICJGb2xkZXIiXQogICAgaWYgc3ViY2FycGV0YXM6CiAgICAgICAgaWYgbG9nOgogICAgICAgICAgICBmb3IgaCBpbiBzdWJjYXJwZXRhczoKICAgICAgICAgICAgICAgIGxvZyhmIiAgRW50cmFuZG8gYSBzdWJjYXJwZXRhOiB7aC5nZXQoJ25hbWUnLCAnKHNpbiBub21icmUpJyl9IikKICAgICAgICByZXN1bHRhZG9zID0gYXdhaXQgYXN5bmNpby5nYXRoZXIoKigKICAgICAgICAgICAgX2xpc3Rhcl9hcmNoaXZvc19yZWN1cnNpdm8oaFsiaWQiXSwgbG9nPWxvZywgX3Byb2Z1bmRpZGFkPV9wcm9mdW5kaWRhZCArIDEpCiAgICAgICAgICAgIGZvciBoIGluIHN1YmNhcnBldGFzCiAgICAgICAgKSkKICAgICAgICBmb3IgciBpbiByZXN1bHRhZG9zOgogICAgICAgICAgICBhcmNoaXZvcy5leHRlbmQocikKICAgIHJldHVybiBhcmNoaXZvcwoKCl9QVUJMSUNBUl9DT05DVVJSRU5DSUEgPSA4ICAjIGN1YW50b3MgYXJjaGl2b3Mgc2UgcHVibGljYW4gRU4gUEFSQUxFTE8gYSBsYSB2ZXoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIChhbnRlczogMSBhIGxhIHZleiwgZXNwZXJhbmRvIGNhZGEgdW5vIGFudGVzIGRlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBzZWd1aXIgY29uIGVsIHNpZ3VpZW50ZSAtLSBjb24gNTArIGFyY2hpdm9zIGVzbwogICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgc2UgYWN1bXVsYWJhIGVuIG1pbnV0b3MpLiBOdW1lcm8gY29uc2VydmFkb3IKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIHBhcmEgbm8gc2F0dXJhciBsYSBBUEkgZGUgV29ya2l2YTsgc2UgcHVlZGUKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIHN1YmlyIHNpIGVuIGxhIHByYWN0aWNhIG5vIGRhIHByb2JsZW1hcy4KCgphc3luYyBkZWYgX3B1YmxpY2FyX3VuX2FyY2hpdm8oY2xpZW50LCBmOiBkaWN0LCBzZW06ICJhc3luY2lvLlNlbWFwaG9yZSIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgcG9sbF9pbnRlcnZhbDogZmxvYXQsIGxvZz1Ob25lKSAtPiB0dXBsZVtzdHIsIHN0cl06CiAgICAiIiJQdWJsaWNhIGxvcyBsaW5rcyBkZSBVTiBhcmNoaXZvIHkgZXNwZXJhIGEgcXVlIHRlcm1pbmUuIERldnVlbHZlCiAgICAoZXN0YWRvLCB0ZXh0bykgY29uIGVzdGFkbyBlbiB7Im9rIiwgImVycm9yIiwgIm9taXRpZG8ifS4KCiAgICBDdWFscXVpZXIgZXJyb3IgKEhUVFAsIGRlIHJlZCwgdGltZW91dCwgcmVzcHVlc3RhIGluZXNwZXJhZGEgZGUgV29ya2l2YSkKICAgIHNlIGNhcHR1cmEgYWPDoSB5IHNlIGRldnVlbHZlIGNvbW8gcmVzdWx0YWRvICJlcnJvciIgLS0gTlVOQ0EgcHJvcGFnYSBsYQogICAgZXhjZXBjaW9uIGhhY2lhIGFmdWVyYS4gQW50ZXMsIHVuIGVycm9yIGVuIHVuIHNvbG8gYXJjaGl2byB0dW1iYWJhIHRvZGEKICAgIGxhIHB1YmxpY2FjaW9uIChsb3MgYXJjaGl2b3MgeWEgZW4gY3Vyc28gbmkgc2UgcmVwb3J0YWJhbik7IGFob3JhIGVzZQogICAgYXJjaGl2byBzZSBzYWx0YSB5IGVsIHJlc3RvIHNpZ3VlLiIiIgogICAgbm9tYnJlID0gZi5nZXQoIm5hbWUiLCAiKHNpbiBub21icmUpIikKICAgIGtpbmQgICA9IGYuZ2V0KCJraW5kIikKICAgIGZpZCAgICA9IGYuZ2V0KCJpZCIpCiAgICBydXRhICAgPSBfUlVUQV9QVUJMSUNBQ0lPTl9QT1JfS0lORC5nZXQoa2luZCkKICAgIGlmIHJ1dGEgaXMgTm9uZToKICAgICAgICByZXR1cm4gKCJvbWl0aWRvIiwgZiJ7bm9tYnJlfSAoe2tpbmR9KSIpCgogICAgYXN5bmMgd2l0aCBzZW06CiAgICAgICAgdHJ5OgogICAgICAgICAgICBpZiBsb2c6CiAgICAgICAgICAgICAgICBsb2coZiJQdWJsaWNhbmRvIGxpbmtzOiB7bm9tYnJlfS4uLiIpCiAgICAgICAgICAgIHIgPSBhd2FpdCBjbGllbnQucG9zdCgKICAgICAgICAgICAgICAgIGYie19BUElfUk9PVF8yMDI2fS97cnV0YX0ve2ZpZH0vbGlua3MvcHVibGljYXRpb24iLAogICAgICAgICAgICAgICAgaGVhZGVycz1hd2FpdCBfaGVhZGVyc18yMDI2KCksIGpzb249eyJwdWJsaXNoVHlwZSI6ICJhbGxMaW5rcyJ9KQogICAgICAgICAgICBpZiByLnN0YXR1c19jb2RlICE9IDIwMjoKICAgICAgICAgICAgICAgIGlmIGxvZzoKICAgICAgICAgICAgICAgICAgICBsb2coZiIgIEVSUk9SICh7bm9tYnJlfSk6IEhUVFAge3Iuc3RhdHVzX2NvZGV9IikKICAgICAgICAgICAgICAgIHJldHVybiAoImVycm9yIiwgZiJ7bm9tYnJlfSAoSFRUUCB7ci5zdGF0dXNfY29kZX06IHtyLnRleHRbOjE1MF19KSIpCgogICAgICAgICAgICBvcF91cmwgPSByLmhlYWRlcnMuZ2V0KCJMb2NhdGlvbiIpIG9yIHIuanNvbigpLmdldCgib3BlcmF0aW9uTG9jYXRpb24iKQogICAgICAgICAgICBpZiBub3Qgb3BfdXJsOgogICAgICAgICAgICAgICAgaWYgbG9nOgogICAgICAgICAgICAgICAgICAgIGxvZyhmIiAgRVJST1IgKHtub21icmV9KTogc2luIFVSTCBkZSBvcGVyYWNpw7NuIikKICAgICAgICAgICAgICAgIHJldHVybiAoImVycm9yIiwgZiJ7bm9tYnJlfSAoc2luIFVSTCBkZSBvcGVyYWNpb24pIikKCiAgICAgICAgICAgIHdoaWxlIFRydWU6CiAgICAgICAgICAgICAgICByMiA9IGF3YWl0IGNsaWVudC5nZXQob3BfdXJsLCBoZWFkZXJzPWF3YWl0IF9oZWFkZXJzXzIwMjYoKSkKICAgICAgICAgICAgICAgIHIyLnJhaXNlX2Zvcl9zdGF0dXMoKQogICAgICAgICAgICAgICAgb3AgPSByMi5qc29uKCkKICAgICAgICAgICAgICAgIGVzdGFkbyA9IG9wLmdldCgic3RhdHVzIiwgIiIpCiAgICAgICAgICAgICAgICBpZiBlc3RhZG8gPT0gImNvbXBsZXRlZCI6CiAgICAgICAgICAgICAgICAgICAgaWYgbG9nOgogICAgICAgICAgICAgICAgICAgICAgICBsb2coZiIgIE9LOiB7bm9tYnJlfSIpCiAgICAgICAgICAgICAgICAgICAgcmV0dXJuICgib2siLCBub21icmUpCiAgICAgICAgICAgICAgICBpZiBlc3RhZG8gaW4gKCJmYWlsZWQiLCAiY2FuY2VsbGVkIik6CiAgICAgICAgICAgICAgICAgICAgaWYgbG9nOgogICAgICAgICAgICAgICAgICAgICAgICBsb2coZiIgIEVSUk9SICh7bm9tYnJlfSk6IG9wZXJhY2nDs24ge2VzdGFkb30iKQogICAgICAgICAgICAgICAgICAgIHJldHVybiAoImVycm9yIiwgZiJ7bm9tYnJlfSAob3BlcmFjacOzbiB7ZXN0YWRvfSBlbiBXb3JraXZhKSIpCiAgICAgICAgICAgICAgICBlc3BlcmEgPSByMi5oZWFkZXJzLmdldCgiUmV0cnktQWZ0ZXIiLCAiIikKICAgICAgICAgICAgICAgIGVzcGVyYSA9IGZsb2F0KGVzcGVyYSkgaWYgZXNwZXJhLnJlcGxhY2UoIi4iLCAiIiwgMSkuaXNkaWdpdCgpIGVsc2UgcG9sbF9pbnRlcnZhbAogICAgICAgICAgICAgICAgYXdhaXQgYXN5bmNpby5zbGVlcChtYXgoZXNwZXJhLCBwb2xsX2ludGVydmFsKSkKICAgICAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgICAgIGlmIGxvZzoKICAgICAgICAgICAgICAgIGxvZyhmIiAgRVJST1IgKHtub21icmV9KToge2V9IikKICAgICAgICAgICAgcmV0dXJuICgiZXJyb3IiLCBmIntub21icmV9ICh7ZX0pIikKCgphc3luYyBkZWYgcHVibGljYXJfbGlua2luZ19wZXJpb2RvKG1lczogaW50LCBhbmlvOiBpbnQsIGxvZz1Ob25lLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBwb2xsX2ludGVydmFsOiBmbG9hdCA9IDUuMCkgLT4gZGljdDoKICAgICIiIlB1YmxpY2EgVE9ET1MgbG9zIGxpbmtzIChzb3VyY2UgbGlua3MgLT4gc3VzIGRlc3Rpbm9zKSBkZSBUT0RPUyBsb3MKICAgIGFyY2hpdm9zIChzcHJlYWRzaGVldHMsIGRvY3VtZW50cywgcHJlc2VudGF0aW9ucykgZGVudHJvIGRlCiAgICAnRXN0YWRvcyBGaW5hbmNpZXJvcy97YW5pb30ve05OIE1lcyBBQUFBfScsIElOQ0xVWUVORE8gbG9zIHF1ZSBlc3RhbiBlbgogICAgc3ViY2FycGV0YXMuIExvcyB0aXBvcyBzaW4gZW5kcG9pbnQgZGUgcHVibGljYWNpb24gZGUgbGlua3MgKHNjcmlwdHMsCiAgICBzdXBwb3J0aW5nIGRvY3VtZW50cykgc2UgbGlzdGFuIGFwYXJ0ZSwgc2luIHRvY2FybG9zLgoKICAgIFB1YmxpY2EgdmFyaW9zIGFyY2hpdm9zIEVOIFBBUkFMRUxPICh2ZXIgX1BVQkxJQ0FSX0NPTkNVUlJFTkNJQSkgZW4gdmV6CiAgICBkZSB1bm8gYSBsYSB2ZXouIFNpIHVuIGFyY2hpdm8gZmFsbGEsIHNlIHNhbHRhIHkgc2lndWUgY29uIGVsIHJlc3RvIC0tCiAgICBubyB0dW1iYSBsYSBwdWJsaWNhY2lvbiBjb21wbGV0YS4KCiAgICBOb3RhIGRlIHRlcm1pbm9sb2dpYSAoc2VndW4gbGEgZG9jIGRlIFdvcmtpdmEpOiB1biAibGluayBwdWJsaXNoIiBoYWNlCiAgICBxdWUgdG9kb3MgbG9zIFNPVVJDRSBsaW5rcyBkZWwgYXJjaGl2byBtYW5kZW4gc3UgdmFsb3IgYSBzdXMgZGVzdGluYXRpb24KICAgIGxpbmtzLiBObyBzb24gInNtYXJ0IGxpbmtzIiAtLSBlc28gZXMgb3RybyBjb25jZXB0byBkaXN0aW50byBkZSBXb3JraXZhCiAgICAobWV0YWRhdGEgZGUgbGlua3MsIHZlciBpbmNsdWRlU21hcnRMaW5rTWV0YWRhdGEgZW4gbGEgY29waWEpLiIiIgogICAgbm9tYnJlX2NhcnBldGEgPSBub21icmVfY2FycGV0YV9wZXJpb2RvKG1lcywgYW5pbykKICAgIHJhaXogPSBhd2FpdCBfYnVzY2FyX2hpam9fcG9yX25vbWJyZShOb25lLCAiRXN0YWRvcyBGaW5hbmNpZXJvcyIpCiAgICBpZiByYWl6IGlzIE5vbmU6CiAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoCiAgICAgICAgICAgICJObyBzZSBlbmNvbnRybyBsYSBjYXJwZXRhICdFc3RhZG9zIEZpbmFuY2llcm9zJyBlbiBsYSByYWl6IGRlbCB3b3Jrc3BhY2UuIikKICAgIGFuaW9fZm9sZGVyID0gYXdhaXQgX2J1c2Nhcl9oaWpvX3Bvcl9ub21icmUocmFpelsiaWQiXSwgc3RyKGFuaW8pKQogICAgaWYgYW5pb19mb2xkZXIgaXMgTm9uZToKICAgICAgICByYWlzZSBDb3BpYVBlcmlvZG9FcnJvcigKICAgICAgICAgICAgZiJObyBzZSBlbmNvbnRybyBsYSBjYXJwZXRhIGRlbCBhw7FvICd7YW5pb30nIGRlbnRybyBkZSAnRXN0YWRvcyBGaW5hbmNpZXJvcycuIikKICAgIGNhcnBldGEgPSBhd2FpdCBfYnVzY2FyX2hpam9fcG9yX25vbWJyZShhbmlvX2ZvbGRlclsiaWQiXSwgbm9tYnJlX2NhcnBldGEpCiAgICBpZiBjYXJwZXRhIGlzIE5vbmU6CiAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoCiAgICAgICAgICAgIGYiTm8gc2UgZW5jb250cm8gbGEgY2FycGV0YSAne25vbWJyZV9jYXJwZXRhfScgZGVudHJvIGRlICIKICAgICAgICAgICAgZiInRXN0YWRvcyBGaW5hbmNpZXJvcy97YW5pb30nLiIpCgogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIkJ1c2NhbmRvIGFyY2hpdm9zIGVuICd7bm9tYnJlX2NhcnBldGF9JyAoaW5jbHV5ZW5kbyBzdWJjYXJwZXRhcykuLi4iKQogICAgYXJjaGl2b3MgPSBhd2FpdCBfbGlzdGFyX2FyY2hpdm9zX3JlY3Vyc2l2byhjYXJwZXRhWyJpZCJdLCBsb2c9bG9nKQogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIntsZW4oYXJjaGl2b3MpfSBhcmNoaXZvKHMpIGVuY29udHJhZG9zIGVuIHRvdGFsLiAiCiAgICAgICAgICAgIGYiUHVibGljYW5kbyBoYXN0YSB7X1BVQkxJQ0FSX0NPTkNVUlJFTkNJQX0gZW4gcGFyYWxlbG8uLi4iKQogICAgY2xpZW50ID0gYXdhaXQgX3drLl9lbnN1cmVfY2xpZW50KCkKCiAgICBzZW0gPSBhc3luY2lvLlNlbWFwaG9yZShfUFVCTElDQVJfQ09OQ1VSUkVOQ0lBKQogICAgcmVzdWx0YWRvcyA9IGF3YWl0IGFzeW5jaW8uZ2F0aGVyKCooCiAgICAgICAgX3B1YmxpY2FyX3VuX2FyY2hpdm8oY2xpZW50LCBmLCBzZW0sIHBvbGxfaW50ZXJ2YWwsIGxvZz1sb2cpCiAgICAgICAgZm9yIGYgaW4gYXJjaGl2b3MKICAgICkpCgogICAgcHVibGljYWRvcyAgID0gW3YgZm9yIGVzdGFkbywgdiBpbiByZXN1bHRhZG9zIGlmIGVzdGFkbyA9PSAib2siXQogICAgc2luX3B1YmxpY2FyID0gW3YgZm9yIGVzdGFkbywgdiBpbiByZXN1bHRhZG9zIGlmIGVzdGFkbyA9PSAiZXJyb3IiXQogICAgb21pdGlkb3MgICAgID0gW3YgZm9yIGVzdGFkbywgdiBpbiByZXN1bHRhZG9zIGlmIGVzdGFkbyA9PSAib21pdGlkbyJdCgogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIkxpc3RvOiB7bGVuKHB1YmxpY2Fkb3MpfSBhcmNoaXZvKHMpIHB1YmxpY2Fkb3MsICIKICAgICAgICAgICAgZiJ7bGVuKHNpbl9wdWJsaWNhcil9IGNvbiBlcnJvciwge2xlbihvbWl0aWRvcyl9IG9taXRpZG8ocykgIgogICAgICAgICAgICBmIih0aXBvIGRlIGFyY2hpdm8gc2luIGxpbmtzIHF1ZSBwdWJsaWNhcikuIikKCiAgICByZXR1cm4geyJwdWJsaWNhZG9zIjogcHVibGljYWRvcywgInNpbl9wdWJsaWNhciI6IHNpbl9wdWJsaWNhciwgIm9taXRpZG9zIjogb21pdGlkb3N9CgoKYXN5bmMgZGVmIGNvcGlhcl9wZXJpb2RvKG1lc19kZXN0aW5vOiBpbnQsIGFuaW9fZGVzdGlubzogaW50LAogICAgICAgICAgICAgICAgICAgICAgICAgIGxvZz1Ob25lLCBwb2xsX2ludGVydmFsOiBmbG9hdCA9IDUuMCkgLT4gZGljdDoKICAgICIiIkNvcGlhIGxhIGNhcnBldGEgZGVsIHBlcmlvZG8gcXVlIGNvcnJlc3BvbmRhIChtZXMgYW50ZXJpb3IsIG8gdHJpbWVzdHJlCiAgICBhbnRlcmlvciBzaSBtZXNfZGVzdGlubyBlcyBjaWVycmUgdHJpbWVzdHJhbCkgZGVudHJvIGRlIGxhIGNhcnBldGEgZGVsIGHDsW8KICAgIGRlIGRlc3Rpbm8sIGNvbiBlbCBub21icmUgZGVsIHBlcmlvZG8gZGVzdGluby4gJ2xvZycgZXMgdW5hIGZ1bmNpb24KICAgIG9wY2lvbmFsIGxvZyhtZW5zYWplKSBwYXJhIHJlcG9ydGFyIHByb2dyZXNvLgoKICAgIElNUE9SVEFOVEU6IGxhIGNvcGlhIGNvcnJlIGRlbCBsYWRvIGRlIFdvcmtpdmEgdW5hIHZleiBpbmljaWFkYSAtLSBubyBoYXkKICAgIGVuZHBvaW50IGRlIGNhbmNlbGFjaW9uIGVuIGxhIEFQSSwgYXNpIHF1ZSBjZXJyYXIgbGEgYXBwIE5PIGxhIGRldGllbmUuCgogICAgQ29uZmlndXJhY2lvbiBkZSBjb3BpYSAoZmlqYSwgZGVjaWRpZGEgcG9yIGVsIHVzdWFyaW8pOgogICAgLSBzaGFsbG93Q29weT1UcnVlOiBtYW50aWVuZSBsb3MgbGlua3MgYSBsb3MgYXJjaGl2b3MgZnVlbnRlIG9yaWdpbmFsZXMKICAgICAgZW4gdmV6IGRlIGNvcGlhcmxvcyB0YW1iaWVuIChldml0YSB1bmEgY2FzY2FkYSBkZSBjb3BpYXMgcXVlIHB1ZWRlCiAgICAgIHRhcmRhciBkaWFzIGVuIHZleiBkZSB+MSBob3JhKS4KICAgIC0gb3V0bGluZSBsYWJlbHMgeSBhdXRvbWF0aW9uczogc2UgcHJlc2VydmFuLgogICAgLSBjb21lbnRhcmlvcywgYWRqdW50b3MsIG1hcmNhZG8gZGUgZG9jdW1lbnRvLCB2YWxvcmVzIGRlIGNlbGRhIGRlCiAgICAgIGVudHJhZGEgeSBtb2RvIGRlIGVudHJhZGE6IE5PIHNlIHByZXNlcnZhbiAoaWd1YWwgcXVlIGVsIHJlc3RvIGRlCiAgICAgIG9wY2lvbmVzIHF1ZSBxdWVkYW4gc2luIG1hcmNhciBwb3IgZGVmZWN0byBlbiBlbCBtb2RhbCBkZSBXb3JraXZhKS4KICAgICIiIgogICAgcnV0YXMgPSBhd2FpdCByZXNvbHZlcl9ydXRhc19jb3BpYShtZXNfZGVzdGlubywgYW5pb19kZXN0aW5vLCBsb2c9bG9nKQogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIkNvcGlhbmRvICd7cnV0YXNbJ25vbWJyZV9vcmlnZW4nXX0nIC0+ICd7cnV0YXNbJ25vbWJyZV9kZXN0aW5vJ119Jy4uLiIpCgogICAgY2xpZW50ID0gYXdhaXQgX3drLl9lbnN1cmVfY2xpZW50KCkKICAgIGJvZHkgPSB7CiAgICAgICAgImRlc3RpbmF0aW9uQ29udGFpbmVyIjogcnV0YXNbImFuaW9fZGVzdGlub19mb2xkZXJfaWQiXSwKICAgICAgICAib3B0aW9ucyI6IHsKICAgICAgICAgICAgImRlc3RpbmF0aW9uTmFtZSI6ICAgICAgICAgICAgICAgICBydXRhc1sibm9tYnJlX2Rlc3Rpbm8iXSwKICAgICAgICAgICAgImVtYWlsT25Db21wbGV0ZSI6ICAgICAgICAgICAgICAgICBGYWxzZSwKICAgICAgICAgICAgImluY2x1ZGVBdHRhY2htZW50cyI6ICAgICAgICAgICAgICBGYWxzZSwKICAgICAgICAgICAgImluY2x1ZGVBdXRvbWF0aW9ucyI6ICAgICAgICAgICAgICBUcnVlLAogICAgICAgICAgICAiaW5jbHVkZUNvbW1lbnRzIjogICAgICAgICAgICAgICAgIEZhbHNlLAogICAgICAgICAgICAiaW5jbHVkZUN1c3RvbUZpZWxkVmFsdWVzIjogICAgICAgIEZhbHNlLAogICAgICAgICAgICAiaW5jbHVkZURvY3VtZW50TWFya3VwIjogICAgICAgICAgIEZhbHNlLAogICAgICAgICAgICAiaW5jbHVkZUlucHV0Q2VsbFZhbHVlcyI6ICAgICAgICAgIEZhbHNlLAogICAgICAgICAgICAiaW5jbHVkZU91dGxpbmVMYWJlbHMiOiAgICAgICAgICAgIFRydWUsCiAgICAgICAgICAgICJpbmNsdWRlU21hcnRMaW5rTWV0YWRhdGEiOiAgICAgICAgVHJ1ZSwKICAgICAgICAgICAgImluY2x1ZGVXZGF0YUluY29taW5nQ29ubmVjdGlvbnMiOiBUcnVlLAogICAgICAgICAgICAiaW5jbHVkZVdkYXRhT3V0Z29pbmdDb25uZWN0aW9ucyI6IFRydWUsCiAgICAgICAgICAgICJpbmNsdWRlWEJSTCI6ICAgICAgICAgICAgICAgICAgICAgRmFsc2UsCiAgICAgICAgICAgICJpbmNsdWRlWEJSTERpc2Nvbm5lY3RlZCI6ICAgICAgICAgRmFsc2UsCiAgICAgICAgICAgICJrZWVwSW5wdXRNb2RlRW5hYmxlZCI6ICAgICAgICAgICAgRmFsc2UsCiAgICAgICAgICAgICMgU2kgc2hhbGxvd0NvcHk9VHJ1ZSwgcmVtb3ZlR1JDTGlua3MgeSByZW1vdmVMaW5rcyBERUJFTiBzZXIgRmFsc2UKICAgICAgICAgICAgIyAobGEgQVBJIGxvcyByZWNoYXphIGNvbWJpbmFkb3MpIC0tICJzaGFsbG93Q29weSIgZXMganVzdG8gZWwKICAgICAgICAgICAgIyAiS2VlcCBsaW5rcyB0byBvcmlnaW5hbCBzb3VyY2UgZmlsZXMiIGRlbCBtb2RhbCBkZSBXb3JraXZhLgogICAgICAgICAgICAicmVtb3ZlR1JDTGlua3MiOiAgICAgICAgICAgICAgICAgIEZhbHNlLAogICAgICAgICAgICAicmVtb3ZlTGlua3MiOiAgICAgICAgICAgICAgICAgICAgIEZhbHNlLAogICAgICAgICAgICAic2hhbGxvd0NvcHkiOiAgICAgICAgICAgICAgICAgICAgIFRydWUsCiAgICAgICAgfSwKICAgIH0KICAgIHIgPSBhd2FpdCBjbGllbnQucG9zdChmIntfQVBJX1JPT1RfMjAyNn0vZmlsZXMve3J1dGFzWydvcmlnZW5faWQnXX0vY29weSIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgaGVhZGVycz1hd2FpdCBfaGVhZGVyc18yMDI2KCksIGpzb249Ym9keSkKICAgIGlmIHIuc3RhdHVzX2NvZGUgIT0gMjAyOgogICAgICAgIHJhaXNlIENvcGlhUGVyaW9kb0Vycm9yKAogICAgICAgICAgICBmIldvcmtpdmEgcmVjaGF6byBsYSBjb3BpYSAoSFRUUCB7ci5zdGF0dXNfY29kZX0pOiB7ci50ZXh0WzozMDBdfSIpCgogICAgb3BfdXJsID0gci5oZWFkZXJzLmdldCgiTG9jYXRpb24iKSBvciByLmpzb24oKS5nZXQoIm9wZXJhdGlvbkxvY2F0aW9uIikKICAgIGlmIG5vdCBvcF91cmw6CiAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoIldvcmtpdmEgbm8gZGV2b2x2aW8gdW5hIFVSTCBkZSBvcGVyYWNpb24gcGFyYSBoYWNlciBzZWd1aW1pZW50by4iKQoKICAgIGlmIGxvZzoKICAgICAgICBsb2coIkNvcGlhIGluaWNpYWRhIGVuIFdvcmtpdmEuIEVzdG8gcHVlZGUgdGFyZGFyIGJhc3RhbnRlICIKICAgICAgICAgICAgIihwdWVkZSBzZXIgfjEgaG9yYSBvIG1hcyBzZWd1biBlbCB0YW1hw7FvIGRlbCBwZXJpb2RvKSDigJQgIgogICAgICAgICAgICAic29uZGVhbmRvIGVzdGFkby4uLiIpCgogICAgaW50ZW50b3Nfc2luX2F2YW5jZSA9IDAKICAgIHdoaWxlIFRydWU6CiAgICAgICAgcjIgPSBhd2FpdCBjbGllbnQuZ2V0KG9wX3VybCwgaGVhZGVycz1hd2FpdCBfaGVhZGVyc18yMDI2KCkpCiAgICAgICAgcjIucmFpc2VfZm9yX3N0YXR1cygpCiAgICAgICAgb3AgPSByMi5qc29uKCkKICAgICAgICBlc3RhZG8gPSBvcC5nZXQoInN0YXR1cyIsICIiKQogICAgICAgIGlmIGVzdGFkbyA9PSAiY29tcGxldGVkIjoKICAgICAgICAgICAgaWYgbG9nOgogICAgICAgICAgICAgICAgbG9nKCJDb3BpYSBjb21wbGV0YWRhIGVuIFdvcmtpdmEuIFJlbm9tYnJhbmRvIGFyY2hpdm9zIGNvcGlhZG9zLi4uIikKICAgICAgICAgICAgbWVzX29yaWdlbiwgYW5pb19vcmlnZW4gPSBwZXJpb2RvX29yaWdlbihtZXNfZGVzdGlubywgYW5pb19kZXN0aW5vKQogICAgICAgICAgICByZXN1bHRhZG9fcmVuYW1lID0gYXdhaXQgX3Jlbm9tYnJhcl9hcmNoaXZvc19jb3BpYWRvcygKICAgICAgICAgICAgICAgIG9wWyJpZCJdLCBtZXNfb3JpZ2VuLCBhbmlvX29yaWdlbiwgbWVzX2Rlc3Rpbm8sIGFuaW9fZGVzdGlubywgbG9nPWxvZykKICAgICAgICAgICAgaWYgbG9nOgogICAgICAgICAgICAgICAgbG9nKGYiTGlzdG86IHtsZW4ocmVzdWx0YWRvX3JlbmFtZVsncmVub21icmFkb3MnXSl9IGFyY2hpdm8ocykgcmVub21icmFkbyhzKSwgIgogICAgICAgICAgICAgICAgICAgIGYie2xlbihyZXN1bHRhZG9fcmVuYW1lWydzaW5fY2FsemFyJ10pfSBzaW4gdG9jYXIuICIKICAgICAgICAgICAgICAgICAgICBmIntsZW4ocmVzdWx0YWRvX3JlbmFtZVsnY29uZXhpb25lc19hY3R1YWxpemFkYXMnXSl9IGNvbmV4acOzbihlcykgIgogICAgICAgICAgICAgICAgICAgIGYiYWN0dWFsaXphZGFzLCB7bGVuKHJlc3VsdGFkb19yZW5hbWVbJ2NvbmV4aW9uZXNfc2luX2NhbHphciddKX0gc2luIGFjdHVhbGl6YXIuIikKICAgICAgICAgICAgcmV0dXJuIHsiZXN0YWRvIjogImNvbXBsZXRlZCIsICJvcGVyYXRpb24iOiBvcCwgKipyZXN1bHRhZG9fcmVuYW1lfQogICAgICAgIGlmIGVzdGFkbyBpbiAoImZhaWxlZCIsICJjYW5jZWxsZWQiKToKICAgICAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoZiJMYSBjb3BpYSB0ZXJtaW7DsyBjb24gZXN0YWRvICd7ZXN0YWRvfScgZW4gV29ya2l2YS4iKQogICAgICAgIGVzcGVyYSA9IHIyLmhlYWRlcnMuZ2V0KCJSZXRyeS1BZnRlciIsICIiKQogICAgICAgIGVzcGVyYSA9IGZsb2F0KGVzcGVyYSkgaWYgZXNwZXJhLnJlcGxhY2UoIi4iLCAiIiwgMSkuaXNkaWdpdCgpIGVsc2UgcG9sbF9pbnRlcnZhbAogICAgICAgIGludGVudG9zX3Npbl9hdmFuY2UgKz0gMQogICAgICAgIGlmIGxvZyBhbmQgaW50ZW50b3Nfc2luX2F2YW5jZSAlIDYgPT0gMDoKICAgICAgICAgICAgbG9nKGYiICBTaWd1ZSBlbiBjdXJzbyAoZXN0YWRvOiB7ZXN0YWRvfSkuLi4iKQogICAgICAgIGF3YWl0IGFzeW5jaW8uc2xlZXAobWF4KGVzcGVyYSwgcG9sbF9pbnRlcnZhbCkpCgoKIyDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZAKIyBDT01QQVJBUiBFU1RSVUNUVVJBIFkgRk9STUFUTyBFTlRSRSBET1MgUEVSSU9ET1MKIyDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZAKIyBDcmVhciBQZXJpb2RvIGNvcGlhIHVuIHBlcmlvZG8gcXVlIG5vIHNpZW1wcmUgZXMgZWwgbWVzIGlubWVkaWF0YW1lbnRlCiMgYW50ZXJpb3IgKGVqLiBvY3R1YnJlIGNvcGlhIGFnb3N0bywgc2FsdGFuZG8gZWwgY2llcnJlIGRlIHNlcHRpZW1icmUpLiBMbwojIHF1ZSBzZSBoYXlhIGNhbWJpYWRvIGVuIGxvcyBtZXNlcyBpbnRlcm1lZGlvcyAodW5hIGZpbGEgbnVldmEsIHVuYSBmb3JtdWxhCiMgY29ycmVnaWRhLCB1biBmb3JtYXRvKSBubyBsbGVnYSBhbCBwZXJpb2RvIG51ZXZvLiBFc3RvIGNvbXBhcmEgY2FkYQojIHBsYW5pbGxhIGRlbCBwZXJpb2RvIGNvcGlhZG8gY29uIGxhIG1pc21hIHBsYW5pbGxhIGRlbCBtZXMgbWFzIHJlY2llbnRlIHkKIyBsaXN0YSBsb3MgY2FtYmlvcyBkZSBlc3RydWN0dXJhIHkgZm9ybWF0by4gTG9zIFZBTE9SRVMgbm8gc2UgY29tcGFyYW46CiMgY2FtYmlhbiBkZSBtZXMgZW4gbWVzIHBvciBuYXR1cmFsZXphLiBTb2xvIGxlY3R1cmE6IG5vIGVzY3JpYmUgbmFkYS4KCiMgRWwgZW5kcG9pbnQgZGUgc2hlZXRkYXRhIHRpZW5lIHVuIGxpbWl0ZSBkZSB+NjAwIGNvbnN1bHRhcyBwb3IgbWludXRvCiMgY29tcGFydGlkbyBjb24gVE9ETyBlbCB3b3Jrc3BhY2U6IGNvbmN1cnJlbmNpYSBtb2RlcmFkYSBwYXJhIG5vIGZyZW5hcmxlCiMgV29ya2l2YSBhbCByZXN0byBkZWwgZXF1aXBvLCB5IHNlIHJlc3BldGEgZWwgUmV0cnktQWZ0ZXIgZGUgbG9zIDQyOS4KX0NPTVBBUkFSX0NPTkNVUlJFTkNJQSA9IDYKIyBIb2phcyBkZSBkYXRvcyAoY29uc3VsdGFzKTogc3VzIGZpbGFzIGNhbWJpYW4gY29uIGxvcyBkYXRvcyBkZSBjYWRhIG1lcywgYXNpCiMgcXVlIGNvbXBhcmFyIHN1IGNvbnRlbmlkbyBzb2xvIGdlbmVyYSBydWlkby4gU2UgcmV2aXNhIHNvbG8gc2kgZXhpc3Rlbi4KX0hPSkFfREVfREFUT1NfUkUgPSByZS5jb21waWxlKHIiXlxzKihxdWVyeXxyZXBvcnRlKVxiIiwgcmUuSUdOT1JFQ0FTRSkKIyBEZXRhbGxlIG1heGltbyBwb3IgaG9qYSB5IHBvciB0aXBvIChmb3JtdWxhIC8gZm9ybWF0byk7IGVsIHJlc3RvIHNlIGN1ZW50YS4KX01BWF9ERVRBTExFX1BPUl9IT0pBID0gNDAKCl9OT01CUkVTX0ZPUk1BVE8gPSB7CiAgICAidGV4dEZvcm1hdC5ib2xkIjogICAgICAgICAgICAgICAibmVncml0YSIsCiAgICAidGV4dEZvcm1hdC5pdGFsaWMiOiAgICAgICAgICAgICAiY3Vyc2l2YSIsCiAgICAidGV4dEZvcm1hdC51bmRlcmxpbmUiOiAgICAgICAgICAic3VicmF5YWRvIiwKICAgICJ0ZXh0Rm9ybWF0LnN0cmlrZXRocm91Z2giOiAgICAgICJ0YWNoYWRvIiwKICAgICJ0ZXh0Rm9ybWF0LmZvbnRDb2xvciI6ICAgICAgICAgICJjb2xvciBkZSBsZXRyYSIsCiAgICAidGV4dEZvcm1hdC5mb250RmFtaWx5IjogICAgICAgICAiZnVlbnRlIiwKICAgICJ0ZXh0Rm9ybWF0LmZvbnRTaXplIjogICAgICAgICAgICJ0YW1hw7FvIGRlIGxldHJhIiwKICAgICJjZWxsRm9ybWF0LmJhY2tncm91bmRDb2xvciI6ICAgICJjb2xvciBkZSBmb25kbyIsCiAgICAiY2VsbEZvcm1hdC5ob3Jpem9udGFsQWxpZ24iOiAgICAiYWxpbmVhY2nDs24gaG9yaXpvbnRhbCIsCiAgICAiY2VsbEZvcm1hdC52ZXJ0aWNhbEFsaWduIjogICAgICAiYWxpbmVhY2nDs24gdmVydGljYWwiLAogICAgImNlbGxGb3JtYXQudGV4dFJvdGF0aW9uIjogICAgICAgInJvdGFjacOzbiBkZWwgdGV4dG8iLAogICAgImNlbGxGb3JtYXQubGVhZGVyRG90cyI6ICAgICAgICAgInB1bnRvcyBndcOtYSIsCn0KCgpkZWYgbWVzX2lubWVkaWF0YW1lbnRlX2FudGVyaW9yKG1lczogaW50LCBhbmlvOiBpbnQpIC0+IHR1cGxlW2ludCwgaW50XToKICAgICIiIkVsIG1lcyBjYWxlbmRhcmlvIGFudGVyaW9yIChlbmVybyAtPiBkaWNpZW1icmUgZGVsIGHDsW8gYW50ZXJpb3IpLiIiIgogICAgcmV0dXJuICgxMiwgYW5pbyAtIDEpIGlmIG1lcyA9PSAxIGVsc2UgKG1lcyAtIDEsIGFuaW8pCgoKYXN5bmMgZGVmIF9jYXJwZXRhX3BlcmlvZG8obWVzOiBpbnQsIGFuaW86IGludCkgLT4gT3B0aW9uYWxbZGljdF06CiAgICAiIiInRXN0YWRvcyBGaW5hbmNpZXJvcy97YW5pb30ve05OIE1lcyBBQUFBfScsIG8gTm9uZSBzaSBubyBleGlzdGUuIiIiCiAgICByYWl6ID0gYXdhaXQgX2J1c2Nhcl9oaWpvX3Bvcl9ub21icmUoTm9uZSwgIkVzdGFkb3MgRmluYW5jaWVyb3MiKQogICAgaWYgcmFpeiBpcyBOb25lOgogICAgICAgIHJldHVybiBOb25lCiAgICBhbmlvX2ZvbGRlciA9IGF3YWl0IF9idXNjYXJfaGlqb19wb3Jfbm9tYnJlKHJhaXpbImlkIl0sIHN0cihhbmlvKSkKICAgIGlmIGFuaW9fZm9sZGVyIGlzIE5vbmU6CiAgICAgICAgcmV0dXJuIE5vbmUKICAgIHJldHVybiBhd2FpdCBfYnVzY2FyX2hpam9fcG9yX25vbWJyZShhbmlvX2ZvbGRlclsiaWQiXSwgbm9tYnJlX2NhcnBldGFfcGVyaW9kbyhtZXMsIGFuaW8pKQoKCmFzeW5jIGRlZiBfZ2V0XzIwMjZfY29uX3JlaW50ZW50b3ModXJsOiBzdHIsIHBhcmFtczogT3B0aW9uYWxbZGljdF0gPSBOb25lLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGludGVudG9zOiBpbnQgPSA2KSAtPiBodHRweC5SZXNwb25zZToKICAgICIiIkdFVCBhIGxhIEFQSSAyMDI2LTAxLTAxIGVzcGVyYW5kbyBsbyBxdWUgcGlkYSBXb3JraXZhIChSZXRyeS1BZnRlcikKICAgIGFudGUgNDI5IG8gZXJyb3JlcyB0cmFuc2l0b3Jpb3MsIGVuIHZleiBkZSBmYWxsYXIgYWwgcHJpbWVyIHJlY2hhem8uIiIiCiAgICBjbGllbnQgPSBhd2FpdCBfd2suX2Vuc3VyZV9jbGllbnQoKQogICAgcjogT3B0aW9uYWxbaHR0cHguUmVzcG9uc2VdID0gTm9uZQogICAgZm9yIGludGVudG8gaW4gcmFuZ2UoaW50ZW50b3MpOgogICAgICAgIHRyeToKICAgICAgICAgICAgciA9IGF3YWl0IGNsaWVudC5nZXQodXJsLCBoZWFkZXJzPWF3YWl0IF9oZWFkZXJzXzIwMjYoKSwgcGFyYW1zPXBhcmFtcykKICAgICAgICBleGNlcHQgaHR0cHguVHJhbnNwb3J0RXJyb3I6CiAgICAgICAgICAgIGlmIGludGVudG8gPT0gaW50ZW50b3MgLSAxOgogICAgICAgICAgICAgICAgcmFpc2UKICAgICAgICAgICAgYXdhaXQgYXN5bmNpby5zbGVlcCgyICsgMiAqIGludGVudG8pCiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgaWYgci5zdGF0dXNfY29kZSBpbiAoNDI5LCA1MDAsIDUwMiwgNTAzLCA1MDQpIGFuZCBpbnRlbnRvIDwgaW50ZW50b3MgLSAxOgogICAgICAgICAgICByYSA9IHIuaGVhZGVycy5nZXQoIlJldHJ5LUFmdGVyIiwgIiIpCiAgICAgICAgICAgIGVzcGVyYSA9IGZsb2F0KHJhKSBpZiByYS5yZXBsYWNlKCIuIiwgIiIsIDEpLmlzZGlnaXQoKSBlbHNlIDIgKyAzICogaW50ZW50bwogICAgICAgICAgICBhd2FpdCBhc3luY2lvLnNsZWVwKGVzcGVyYSkKICAgICAgICAgICAgY29udGludWUKICAgICAgICByLnJhaXNlX2Zvcl9zdGF0dXMoKQogICAgICAgIHJldHVybiByCiAgICBhc3NlcnQgciBpcyBub3QgTm9uZQogICAgci5yYWlzZV9mb3Jfc3RhdHVzKCkKICAgIHJldHVybiByCgoKYXN5bmMgZGVmIF9sZWVyX2hvamFfZXN0cnVjdHVyYShzc19pZDogc3RyLCBzaGVldF9pZDogc3RyKSAtPiBkaWN0OgogICAgIiIiTGVlIHVuYSBob2phIGNvbiBsbyBuZWNlc2FyaW8gcGFyYSBjb21wYXJhciBlc3RydWN0dXJhIHkgZm9ybWF0bzoKICAgIHRleHRvL2Zvcm11bGEgZGUgY2FkYSBjZWxkYSAodmFsdWUsIE5PIGVsIHZhbG9yIGNhbGN1bGFkbyksIGZvcm1hdG9zLAogICAgY2VsZGFzIGNvbWJpbmFkYXMsIGZpbGFzL2NvbHVtbmFzIG9jdWx0YXMgeSBhbmNobyBkZSBjb2x1bW5hcy4KICAgIEp1bnRhIHRvZGFzIGxhcyBwYWdpbmFzIHVzYW5kbyBlbCByYW5nbyBxdWUgdHJhZSBjYWRhIHVuYS4iIiIKICAgIHVybDogT3B0aW9uYWxbc3RyXSA9IGYie19BUElfUk9PVF8yMDI2fS9zcHJlYWRzaGVldHMve3NzX2lkfS9zaGVldHMve3NoZWV0X2lkfS9zaGVldGRhdGEiCiAgICBwYXJhbXM6IE9wdGlvbmFsW2RpY3RdID0gewogICAgICAgICIkZmllbGRzIjogInJhbmdlLGNlbGxzLnZhbHVlLGNlbGxzLmZvcm1hdHMsbWVyZ2VzLHJvd01ldGFkYXRhLGNvbHVtbk1ldGFkYXRhIiwKICAgICAgICAiJG1heGNlbGxzcGVycGFnZSI6IDUwMDAwLAogICAgfQogICAgY2VsZGFzOiBkaWN0W3R1cGxlW2ludCwgaW50XSwgZGljdF0gPSB7fQogICAgZmlsYXNfb2N1bHRhczogc2V0W2ludF0gPSBzZXQoKQogICAgY29sc19vY3VsdGFzOiBzZXRbaW50XSA9IHNldCgpCiAgICBhbmNob3M6IGRpY3RbaW50LCBBbnldID0ge30KICAgIG1lcmdlczogc2V0W3R1cGxlXSA9IHNldCgpCiAgICBuX2ZpbGFzID0gbl9jb2xzID0gMAogICAgd2hpbGUgdXJsOgogICAgICAgIGJvZHkgPSAoYXdhaXQgX2dldF8yMDI2X2Nvbl9yZWludGVudG9zKHVybCwgcGFyYW1zKSkuanNvbigpCiAgICAgICAgZCA9IGJvZHkuZ2V0KCJkYXRhIikgb3Ige30KICAgICAgICBybmcgPSBkLmdldCgicmFuZ2UiKSBvciB7fQogICAgICAgIHIwID0gcm5nLmdldCgic3RhcnRSb3ciKSBvciAwCiAgICAgICAgYzAgPSBybmcuZ2V0KCJzdGFydENvbHVtbiIpIG9yIDAKICAgICAgICBmaWxhcyA9IGQuZ2V0KCJjZWxscyIpIG9yIFtdCiAgICAgICAgZm9yIGksIGZpbGEgaW4gZW51bWVyYXRlKGZpbGFzKToKICAgICAgICAgICAgZmlsYSA9IGZpbGEgb3IgW10KICAgICAgICAgICAgZm9yIGosIGNlbCBpbiBlbnVtZXJhdGUoZmlsYSk6CiAgICAgICAgICAgICAgICBpZiBpc2luc3RhbmNlKGNlbCwgZGljdCkgYW5kIChjZWwuZ2V0KCJ2YWx1ZSIpIG5vdCBpbiAoTm9uZSwgIiIpIG9yIGNlbC5nZXQoImZvcm1hdHMiKSk6CiAgICAgICAgICAgICAgICAgICAgY2VsZGFzWyhyMCArIGksIGMwICsgaildID0gY2VsCiAgICAgICAgICAgIG5fY29scyA9IG1heChuX2NvbHMsIGMwICsgbGVuKGZpbGEpKQogICAgICAgIG5fZmlsYXMgPSBtYXgobl9maWxhcywgcjAgKyBsZW4oZmlsYXMpKQogICAgICAgIGZvciBpLCBtIGluIGVudW1lcmF0ZShkLmdldCgicm93TWV0YWRhdGEiKSBvciBbXSk6CiAgICAgICAgICAgIGlmIGlzaW5zdGFuY2UobSwgZGljdCkgYW5kIG0uZ2V0KCJoaWRkZW4iKToKICAgICAgICAgICAgICAgIGZpbGFzX29jdWx0YXMuYWRkKHIwICsgaSkKICAgICAgICBmb3IgaiwgbSBpbiBlbnVtZXJhdGUoZC5nZXQoImNvbHVtbk1ldGFkYXRhIikgb3IgW10pOgogICAgICAgICAgICBpZiBpc2luc3RhbmNlKG0sIGRpY3QpOgogICAgICAgICAgICAgICAgaWYgbS5nZXQoImhpZGRlbiIpOgogICAgICAgICAgICAgICAgICAgIGNvbHNfb2N1bHRhcy5hZGQoYzAgKyBqKQogICAgICAgICAgICAgICAgaWYgbS5nZXQoInNpemUiKSBpcyBub3QgTm9uZToKICAgICAgICAgICAgICAgICAgICBhbmNob3NbYzAgKyBqXSA9IG1bInNpemUiXQogICAgICAgIGZvciBtIGluIGQuZ2V0KCJtZXJnZXMiKSBvciBbXToKICAgICAgICAgICAgaWYgaXNpbnN0YW5jZShtLCBkaWN0KToKICAgICAgICAgICAgICAgIG1lcmdlcy5hZGQoKG0uZ2V0KCJzdGFydFJvdyIpLCBtLmdldCgic3RhcnRDb2x1bW4iKSwKICAgICAgICAgICAgICAgICAgICAgICAgICAgIG0uZ2V0KCJzdG9wUm93IiksIG0uZ2V0KCJzdG9wQ29sdW1uIikpKQogICAgICAgIHVybCwgcGFyYW1zID0gYm9keS5nZXQoIkBuZXh0TGluayIpLCBOb25lCiAgICByZXR1cm4geyJjZWxkYXMiOiBjZWxkYXMsICJmaWxhc19vY3VsdGFzIjogZmlsYXNfb2N1bHRhcywgImNvbHNfb2N1bHRhcyI6IGNvbHNfb2N1bHRhcywKICAgICAgICAgICAgImFuY2hvcyI6IGFuY2hvcywgIm1lcmdlcyI6IG1lcmdlcywgIm5fZmlsYXMiOiBuX2ZpbGFzLCAibl9jb2xzIjogbl9jb2xzfQoKCmRlZiBfZXRpcXVldGFfdmFsb3IoaG9qYTogZGljdCwgZmlsYTogaW50KSAtPiBzdHI6CiAgICAiIiJSb3R1bG8gZGUgbGEgZmlsYSAoY29sdW1uYSBCLCBzaSBubyBBLCBzaSBubyBDKSBzZWd1biBzdSB0ZXh0byBvCiAgICBmb3JtdWxhIC0tIG5vIHN1IHZhbG9yIGNhbGN1bGFkbywgcGFyYSBxdWUgdW4gcm90dWxvIGNvbiBmZWNoYSBhcm1hZG8KICAgIHBvciBmb3JtdWxhIG5vIGN1ZW50ZSBjb21vIGNhbWJpbyBkZSB1biBtZXMgYSBvdHJvLiIiIgogICAgZm9yIGogaW4gKDEsIDAsIDIpOgogICAgICAgIHYgPSAoaG9qYVsiY2VsZGFzIl0uZ2V0KChmaWxhLCBqKSkgb3Ige30pLmdldCgidmFsdWUiKQogICAgICAgIGlmIGlzaW5zdGFuY2Uodiwgc3RyKSBhbmQgdi5zdHJpcCgpOgogICAgICAgICAgICByZXR1cm4gdi5zdHJpcCgpCiAgICByZXR1cm4gIiIKCgpkZWYgX2Zvcm1hdG9fcGxhbm8oZm9ybWF0czogQW55LCBwcmVmaWpvOiBzdHIgPSAiIikgLT4gZGljdFtzdHIsIEFueV06CiAgICAiIiJ7J3RleHRGb3JtYXQuYm9sZCc6IFRydWUsICdjZWxsRm9ybWF0LmJhY2tncm91bmRDb2xvcic6ICcjZmZmJywgLi4ufQogICAgc2luIGxvcyB2YWxvcmVzIHZhY2lvcywgcGFyYSBjb21wYXJhciBmb3JtYXRvcyBjYW1wbyBwb3IgY2FtcG8uIiIiCiAgICBwbGFubzogZGljdFtzdHIsIEFueV0gPSB7fQogICAgaWYgbm90IGlzaW5zdGFuY2UoZm9ybWF0cywgZGljdCk6CiAgICAgICAgcmV0dXJuIHBsYW5vCiAgICBmb3IgaywgdiBpbiBmb3JtYXRzLml0ZW1zKCk6CiAgICAgICAgcnV0YSA9IGYie3ByZWZpam99e2t9IgogICAgICAgIGlmIGlzaW5zdGFuY2UodiwgZGljdCk6CiAgICAgICAgICAgIHBsYW5vLnVwZGF0ZShfZm9ybWF0b19wbGFubyh2LCBydXRhICsgIi4iKSkKICAgICAgICBlbGlmIHYgaXMgbm90IE5vbmU6CiAgICAgICAgICAgIHBsYW5vW3J1dGFdID0gdgogICAgcmV0dXJuIHBsYW5vCgoKX0xBRE9TX0JPUkRFID0geyJ0b3AiOiAic3VwZXJpb3IiLCAiYm90dG9tIjogImluZmVyaW9yIiwgImxlZnQiOiAiaXpxdWllcmRvIiwKICAgICAgICAgICAgICAgICJyaWdodCI6ICJkZXJlY2hvIiwgImRpYWdvbmFsRG93biI6ICJkaWFnb25hbCIsICJkaWFnb25hbFVwIjogImRpYWdvbmFsIn0KCgpkZWYgX25vbWJyZV9mb3JtYXRvKHJ1dGE6IHN0cikgLT4gc3RyOgogICAgaWYgcnV0YSBpbiBfTk9NQlJFU19GT1JNQVRPOgogICAgICAgIHJldHVybiBfTk9NQlJFU19GT1JNQVRPW3J1dGFdCiAgICBpZiBydXRhLnN0YXJ0c3dpdGgoImNlbGxGb3JtYXQuYm9yZGVycy4iKToKICAgICAgICBsYWRvID0gcnV0YS5zcGxpdCgiLiIpWzJdCiAgICAgICAgcmV0dXJuICJib3JkZSAiICsgX0xBRE9TX0JPUkRFLmdldChsYWRvLCBsYWRvKQogICAgaWYgcnV0YS5zdGFydHN3aXRoKCJ2YWx1ZUZvcm1hdC4iKToKICAgICAgICByZXR1cm4gImZvcm1hdG8gZGUgbsO6bWVybyIKICAgIGlmIHJ1dGEuc3RhcnRzd2l0aCgiY2VsbEZvcm1hdC5pbmRlbnQiKToKICAgICAgICByZXR1cm4gInNhbmdyw61hIgogICAgcmV0dXJuIHJ1dGEKCgpkZWYgX2Rlc2NyaWJpcl9mb3JtYXRvKHBsYW5vX2FudGVzOiBkaWN0LCBwbGFub19haG9yYTogZGljdCkgLT4gdHVwbGVbc3RyLCBzdHJdOgogICAgIiIiVGV4dG9zICdhbnRlcycgeSAnYWhvcmEnIGNvbiBzb2xvIGxvcyBhdHJpYnV0b3MgZGUgZm9ybWF0byBxdWUKICAgIGNhbWJpYXJvbi4gTG9zIGF0cmlidXRvcyBjb24gdmFyaWFzIHBhcnRlcyAodW4gYm9yZGU6IGVzdGlsbyArIGNvbG9yOyBlbAogICAgZm9ybWF0byBkZSBudW1lcm86IHRpcG8gKyBkZWNpbWFsZXMgKyBzaW1ib2xvLi4uKSBzZSBtdWVzdHJhbiBjb21wbGV0b3MKICAgIGVuIHVuYSBzb2xhIG1lbmNpb24sIHBhcmEgbm8gcGVyZGVyIG5pbmd1bmEgcGFydGUgZGVsIGNhbWJpby4iIiIKICAgIGRlZiBfdHh0KHY6IEFueSkgLT4gc3RyOgogICAgICAgIGlmIHYgaXMgVHJ1ZToKICAgICAgICAgICAgcmV0dXJuICJzw60iCiAgICAgICAgaWYgdiBpcyBGYWxzZToKICAgICAgICAgICAgcmV0dXJuICJubyIKICAgICAgICBpZiBpc2luc3RhbmNlKHYsIGRpY3QpOgogICAgICAgICAgICByZXR1cm4ganNvbi5kdW1wcyh2LCBlbnN1cmVfYXNjaWk9RmFsc2UsIHNvcnRfa2V5cz1UcnVlKSBpZiB2IGVsc2UgIuKAlCIKICAgICAgICByZXR1cm4gIuKAlCIgaWYgdiBpcyBOb25lIGVsc2Ugc3RyKHYpCgogICAgZ3J1cG9zOiBkaWN0W3N0ciwgbGlzdFtzdHJdXSA9IHt9CiAgICBmb3IgcnV0YSBpbiBzb3J0ZWQoc2V0KHBsYW5vX2FudGVzKSB8IHNldChwbGFub19haG9yYSkpOgogICAgICAgIGdydXBvcy5zZXRkZWZhdWx0KF9ub21icmVfZm9ybWF0byhydXRhKSwgW10pLmFwcGVuZChydXRhKQoKICAgIGFudGVzLCBhaG9yYSA9IFtdLCBbXQogICAgZm9yIG5vbWJyZSwgcnV0YXMgaW4gZ3J1cG9zLml0ZW1zKCk6CiAgICAgICAgaWYgYWxsKHBsYW5vX2FudGVzLmdldChyKSA9PSBwbGFub19haG9yYS5nZXQocikgZm9yIHIgaW4gcnV0YXMpOgogICAgICAgICAgICBjb250aW51ZQogICAgICAgIGlmIGxlbihydXRhcykgPT0gMSBhbmQgcnV0YXNbMF0gaW4gX05PTUJSRVNfRk9STUFUTzoKICAgICAgICAgICAgdmEsIHZuID0gcGxhbm9fYW50ZXMuZ2V0KHJ1dGFzWzBdKSwgcGxhbm9fYWhvcmEuZ2V0KHJ1dGFzWzBdKQogICAgICAgIGVsc2U6CiAgICAgICAgICAgIHZhID0ge3Iuc3BsaXQoIi4iKVstMV06IHBsYW5vX2FudGVzW3JdIGZvciByIGluIHJ1dGFzIGlmIHIgaW4gcGxhbm9fYW50ZXN9CiAgICAgICAgICAgIHZuID0ge3Iuc3BsaXQoIi4iKVstMV06IHBsYW5vX2Fob3JhW3JdIGZvciByIGluIHJ1dGFzIGlmIHIgaW4gcGxhbm9fYWhvcmF9CiAgICAgICAgYW50ZXMuYXBwZW5kKGYie25vbWJyZX06IHtfdHh0KHZhKX0iKQogICAgICAgIGFob3JhLmFwcGVuZChmIntub21icmV9OiB7X3R4dCh2bil9IikKICAgIHJldHVybiAiOyAiLmpvaW4oYW50ZXMpLCAiOyAiLmpvaW4oYWhvcmEpCgoKZGVmIF9ub3JtX2Zvcm11bGEodjogQW55KSAtPiBzdHI6CiAgICBpZiBpc2luc3RhbmNlKHYsIHN0cikgYW5kIHYuc3RhcnRzd2l0aCgiPSIpOgogICAgICAgIHJldHVybiByZS5zdWIociJccysiLCAiIiwgdikKICAgIHJldHVybiAiKHZhbG9yIGZpam8pIiBpZiB2IG5vdCBpbiAoTm9uZSwgIiIpIGVsc2UgIih2YWPDrWEpIgoKCmRlZiBfY29tcGFyYXJfaG9qYXMoYmFzZTogZGljdCwgcmVmOiBkaWN0KSAtPiBsaXN0W2RpY3RdOgogICAgIiIiQ29tcGFyYSB1bmEgaG9qYSBkZWwgcGVyaW9kbyBjb3BpYWRvIChiYXNlKSBjb24gbGEgbWlzbWEgaG9qYSBkZWwgbWVzCiAgICBtYXMgcmVjaWVudGUgKHJlZikuIERldnVlbHZlIGxvcyBjYW1iaW9zIGNvbW8gZGljdHMgY29uOiB0aXBvLAogICAgZW5fbnVldm8gKHViaWNhY2lvbiBlbiBlbCBwZXJpb2RvIG51ZXZvLCBxdWUgZXMgdW5hIGNvcGlhIGRlIGJhc2UpLAogICAgZW5fcmVmICh1YmljYWNpb24gZW4gZWwgbWVzIG1hcyByZWNpZW50ZSksIGFudGVzLCBhaG9yYS4KCiAgICBMYXMgZmlsYXMgc2UgYWxpbmVhbiBwb3Igc3Ugcm90dWxvIChubyBwb3IgcG9zaWNpb24pLCBhc2kgdW5hIGZpbGEKICAgIGFncmVnYWRhIGVuIGVsIG1lZGlvIG5vIGhhY2UgcXVlIHRvZG8gbG8gZGUgYWJham8gYXBhcmV6Y2EgY2FtYmlhZG8uIiIiCiAgICBjYW1iaW9zOiBsaXN0W2RpY3RdID0gW10KCiAgICBkZWYgX2FkZCh0aXBvLCBlbl9udWV2bywgZW5fcmVmLCBhbnRlcywgYWhvcmEpOgogICAgICAgIGNhbWJpb3MuYXBwZW5kKHsidGlwbyI6IHRpcG8sICJlbl9udWV2byI6IGVuX251ZXZvLCAiZW5fcmVmIjogZW5fcmVmLAogICAgICAgICAgICAgICAgICAgICAgICAiYW50ZXMiOiBhbnRlcywgImFob3JhIjogYWhvcmF9KQoKICAgIHNpZ19iID0gW19ub3JtX2xibChfZXRpcXVldGFfdmFsb3IoYmFzZSwgZikpIGZvciBmIGluIHJhbmdlKGJhc2VbIm5fZmlsYXMiXSldCiAgICBzaWdfciA9IFtfbm9ybV9sYmwoX2V0aXF1ZXRhX3ZhbG9yKHJlZiwgZikpIGZvciBmIGluIHJhbmdlKHJlZlsibl9maWxhcyJdKV0KICAgIG1hcGE6IGRpY3RbaW50LCBpbnRdID0ge30gICAjIGZpbGEgZGVsIHBlcmlvZG8gY29waWFkbyAtPiBmaWxhIGRlbCBtZXMgbWFzIHJlY2llbnRlCiAgICBzbSA9IGRpZmZsaWIuU2VxdWVuY2VNYXRjaGVyKE5vbmUsIHNpZ19iLCBzaWdfciwgYXV0b2p1bms9RmFsc2UpCiAgICBmb3IgdGFnLCBpMSwgaTIsIGoxLCBqMiBpbiBzbS5nZXRfb3Bjb2RlcygpOgogICAgICAgIGlmIHRhZyA9PSAiZXF1YWwiOgogICAgICAgICAgICBmb3IgayBpbiByYW5nZShpMiAtIGkxKToKICAgICAgICAgICAgICAgIG1hcGFbaTEgKyBrXSA9IGoxICsgawogICAgICAgICAgICBjb250aW51ZQogICAgICAgIGNvbl9iID0gW2YgZm9yIGYgaW4gcmFuZ2UoaTEsIGkyKSBpZiBzaWdfYltmXV0KICAgICAgICBjb25fciA9IFtmIGZvciBmIGluIHJhbmdlKGoxLCBqMikgaWYgc2lnX3JbZl1dCiAgICAgICAgaWYgdGFnID09ICJyZXBsYWNlIiBhbmQgY29uX2IgYW5kIGxlbihjb25fYikgPT0gbGVuKGNvbl9yKToKICAgICAgICAgICAgIyBNaXNtbyBudW1lcm8gZGUgZmlsYXMgY29uIHJvdHVsbyBhIGNhZGEgbGFkbzogZXMgbGEgbWlzbWEgZmlsYQogICAgICAgICAgICAjIGNvbiBlbCBub21icmUgY2FtYmlhZG8gKGVqLiAnQ29zdG8gZGUgWCcgLT4gJ0dhc3RvIGRlIFgnKS4KICAgICAgICAgICAgZm9yIGZiLCBmciBpbiB6aXAoY29uX2IsIGNvbl9yKToKICAgICAgICAgICAgICAgIG1hcGFbZmJdID0gZnIKICAgICAgICAgICAgICAgIF9hZGQoIkZpbGEgY29uIG5vbWJyZSBkaXN0aW50byIsIGYiZmlsYSB7ZmIgKyAxfSIsIGYiZmlsYSB7ZnIgKyAxfSIsCiAgICAgICAgICAgICAgICAgICAgIF9ldGlxdWV0YV92YWxvcihiYXNlLCBmYiksIF9ldGlxdWV0YV92YWxvcihyZWYsIGZyKSkKICAgICAgICAgICAgY29udGludWUKICAgICAgICBmb3IgZmIgaW4gY29uX2I6CiAgICAgICAgICAgIF9hZGQoIkZpbGEgZWxpbWluYWRhIiwgZiJmaWxhIHtmYiArIDF9IiwgIiIsIF9ldGlxdWV0YV92YWxvcihiYXNlLCBmYiksICIiKQogICAgICAgIGZvciBmciBpbiBjb25fcjoKICAgICAgICAgICAgX2FkZCgiRmlsYSBudWV2YSIsIGYiaW5zZXJ0YXIgYW50ZXMgZGUgbGEgZmlsYSB7aTEgKyAxfSIsIGYiZmlsYSB7ZnIgKyAxfSIsCiAgICAgICAgICAgICAgICAgIiIsIF9ldGlxdWV0YV92YWxvcihyZWYsIGZyKSkKCiAgICBuX2NvbHMgPSBtYXgoYmFzZVsibl9jb2xzIl0sIHJlZlsibl9jb2xzIl0pCiAgICBuX2Zvcm11bGEgPSBuX2Zvcm1hdG8gPSAwCiAgICBmb3IgZmIsIGZyIGluIHNvcnRlZChtYXBhLml0ZW1zKCkpOgogICAgICAgIGZvciBjIGluIHJhbmdlKG5fY29scyk6CiAgICAgICAgICAgIGNiID0gYmFzZVsiY2VsZGFzIl0uZ2V0KChmYiwgYykpIG9yIHt9CiAgICAgICAgICAgIGNyID0gcmVmWyJjZWxkYXMiXS5nZXQoKGZyLCBjKSkgb3Ige30KICAgICAgICAgICAgdmIsIHZyID0gY2IuZ2V0KCJ2YWx1ZSIpLCBjci5nZXQoInZhbHVlIikKICAgICAgICAgICAgZXNfZm9ybXVsYSA9IChpc2luc3RhbmNlKHZiLCBzdHIpIGFuZCB2Yi5zdGFydHN3aXRoKCI9IikpIG9yIFwKICAgICAgICAgICAgICAgICAgICAgICAgIChpc2luc3RhbmNlKHZyLCBzdHIpIGFuZCB2ci5zdGFydHN3aXRoKCI9IikpCiAgICAgICAgICAgIGlmIGVzX2Zvcm11bGEgYW5kIF9ub3JtX2Zvcm11bGEodmIpICE9IF9ub3JtX2Zvcm11bGEodnIpOgogICAgICAgICAgICAgICAgbl9mb3JtdWxhICs9IDEKICAgICAgICAgICAgICAgIGlmIG5fZm9ybXVsYSA8PSBfTUFYX0RFVEFMTEVfUE9SX0hPSkE6CiAgICAgICAgICAgICAgICAgICAgX2FkZCgiRsOzcm11bGEiLCBmIntfY29sX2xldHRlcihjKX17ZmIgKyAxfSIsIGYie19jb2xfbGV0dGVyKGMpfXtmciArIDF9IiwKICAgICAgICAgICAgICAgICAgICAgICAgIF9ub3JtX2Zvcm11bGEodmIpIGlmIG5vdCBpc2luc3RhbmNlKHZiLCBzdHIpIGVsc2UgdmIsCiAgICAgICAgICAgICAgICAgICAgICAgICBfbm9ybV9mb3JtdWxhKHZyKSBpZiBub3QgaXNpbnN0YW5jZSh2ciwgc3RyKSBlbHNlIHZyKQogICAgICAgICAgICBwYiwgcHIgPSBfZm9ybWF0b19wbGFubyhjYi5nZXQoImZvcm1hdHMiKSksIF9mb3JtYXRvX3BsYW5vKGNyLmdldCgiZm9ybWF0cyIpKQogICAgICAgICAgICBpZiBwYiAhPSBwcjoKICAgICAgICAgICAgICAgIG5fZm9ybWF0byArPSAxCiAgICAgICAgICAgICAgICBpZiBuX2Zvcm1hdG8gPD0gX01BWF9ERVRBTExFX1BPUl9IT0pBOgogICAgICAgICAgICAgICAgICAgIGFudGVzLCBhaG9yYSA9IF9kZXNjcmliaXJfZm9ybWF0byhwYiwgcHIpCiAgICAgICAgICAgICAgICAgICAgX2FkZCgiRm9ybWF0byIsIGYie19jb2xfbGV0dGVyKGMpfXtmYiArIDF9IiwgZiJ7X2NvbF9sZXR0ZXIoYyl9e2ZyICsgMX0iLAogICAgICAgICAgICAgICAgICAgICAgICAgYW50ZXMsIGFob3JhKQogICAgaWYgbl9mb3JtdWxhID4gX01BWF9ERVRBTExFX1BPUl9IT0pBOgogICAgICAgIF9hZGQoIkbDs3JtdWxhIiwgIiIsICIiLCAiIiwgZiIuLi4geSB7bl9mb3JtdWxhIC0gX01BWF9ERVRBTExFX1BPUl9IT0pBfSBjZWxkYShzKSBtw6FzIGNvbiBmw7NybXVsYSBkaXN0aW50YSIpCiAgICBpZiBuX2Zvcm1hdG8gPiBfTUFYX0RFVEFMTEVfUE9SX0hPSkE6CiAgICAgICAgX2FkZCgiRm9ybWF0byIsICIiLCAiIiwgIiIsIGYiLi4uIHkge25fZm9ybWF0byAtIF9NQVhfREVUQUxMRV9QT1JfSE9KQX0gY2VsZGEocykgbcOhcyBjb24gZm9ybWF0byBkaXN0aW50byIpCgogICAgIyBGaWxhcyBvY3VsdGFzIC8gdmlzaWJsZXMgKHNvbG8gZmlsYXMgYWxpbmVhZGFzKQogICAgZm9yIGZiLCBmciBpbiBzb3J0ZWQobWFwYS5pdGVtcygpKToKICAgICAgICBvYiwgb3JfID0gZmIgaW4gYmFzZVsiZmlsYXNfb2N1bHRhcyJdLCBmciBpbiByZWZbImZpbGFzX29jdWx0YXMiXQogICAgICAgIGlmIG9iICE9IG9yXzoKICAgICAgICAgICAgX2FkZCgiRmlsYSBvY3VsdGEiIGlmIG9yXyBlbHNlICJGaWxhIHZpc2libGUiLCBmImZpbGEge2ZiICsgMX0iLCBmImZpbGEge2ZyICsgMX0iLAogICAgICAgICAgICAgICAgICJvY3VsdGEiIGlmIG9iIGVsc2UgInZpc2libGUiLCAib2N1bHRhIiBpZiBvcl8gZWxzZSAidmlzaWJsZSIpCgogICAgIyBDb2x1bW5hcyBvY3VsdGFzIHkgYW5jaG8gZGUgY29sdW1uYXMKICAgIGZvciBjIGluIHJhbmdlKG5fY29scyk6CiAgICAgICAgb2IsIG9yXyA9IGMgaW4gYmFzZVsiY29sc19vY3VsdGFzIl0sIGMgaW4gcmVmWyJjb2xzX29jdWx0YXMiXQogICAgICAgIGlmIG9iICE9IG9yXzoKICAgICAgICAgICAgX2FkZCgiQ29sdW1uYSBvY3VsdGEiIGlmIG9yXyBlbHNlICJDb2x1bW5hIHZpc2libGUiLCBmImNvbHVtbmEge19jb2xfbGV0dGVyKGMpfSIsCiAgICAgICAgICAgICAgICAgZiJjb2x1bW5hIHtfY29sX2xldHRlcihjKX0iLCAib2N1bHRhIiBpZiBvYiBlbHNlICJ2aXNpYmxlIiwKICAgICAgICAgICAgICAgICAib2N1bHRhIiBpZiBvcl8gZWxzZSAidmlzaWJsZSIpCiAgICAgICAgYWIsIGFyID0gYmFzZVsiYW5jaG9zIl0uZ2V0KGMpLCByZWZbImFuY2hvcyJdLmdldChjKQogICAgICAgIGlmIGFiIGlzIG5vdCBOb25lIGFuZCBhciBpcyBub3QgTm9uZSBhbmQgYWJzKGZsb2F0KGFiKSAtIGZsb2F0KGFyKSkgPiAxOgogICAgICAgICAgICBfYWRkKCJBbmNobyBkZSBjb2x1bW5hIiwgZiJjb2x1bW5hIHtfY29sX2xldHRlcihjKX0iLCBmImNvbHVtbmEge19jb2xfbGV0dGVyKGMpfSIsCiAgICAgICAgICAgICAgICAgc3RyKGFiKSwgc3RyKGFyKSkKCiAgICAjIENlbGRhcyBjb21iaW5hZGFzIChzb2xvIGxhcyBxdWUgY2FlbiBlbiBmaWxhcyBhbGluZWFkYXMpCiAgICBmaWxhc19yZWZfYWxpbmVhZGFzID0gc2V0KG1hcGEudmFsdWVzKCkpCiAgICBtZXJnZXNfYiA9IHsobWFwYVtyMV0sIGMxLCBtYXBhW3IyXSwgYzIpIGZvciAocjEsIGMxLCByMiwgYzIpIGluIGJhc2VbIm1lcmdlcyJdCiAgICAgICAgICAgICAgICBpZiByMSBpbiBtYXBhIGFuZCByMiBpbiBtYXBhfQogICAgbWVyZ2VzX3IgPSB7bSBmb3IgbSBpbiByZWZbIm1lcmdlcyJdIGlmIG1bMF0gaW4gZmlsYXNfcmVmX2FsaW5lYWRhcyBhbmQgbVsyXSBpbiBmaWxhc19yZWZfYWxpbmVhZGFzfQogICAgaW52ID0ge3Y6IGsgZm9yIGssIHYgaW4gbWFwYS5pdGVtcygpfQogICAgZGVmIF9yYW5nbyhtLCBmaWxhc19udWV2bzogYm9vbCk6CiAgICAgICAgcjEsIGMxLCByMiwgYzIgPSBtCiAgICAgICAgaWYgZmlsYXNfbnVldm86CiAgICAgICAgICAgIHIxLCByMiA9IGludi5nZXQocjEsIHIxKSwgaW52LmdldChyMiwgcjIpCiAgICAgICAgcmV0dXJuIGYie19jb2xfbGV0dGVyKGMxKX17cjEgKyAxfTp7X2NvbF9sZXR0ZXIoYzIpfXtyMiArIDF9IgogICAgZm9yIG0gaW4gc29ydGVkKG1lcmdlc19yIC0gbWVyZ2VzX2IpOgogICAgICAgIF9hZGQoIkNlbGRhcyBjb21iaW5hZGFzIiwgX3JhbmdvKG0sIFRydWUpLCBfcmFuZ28obSwgRmFsc2UpLCAic2luIGNvbWJpbmFyIiwgImNvbWJpbmFkYXMiKQogICAgZm9yIG0gaW4gc29ydGVkKG1lcmdlc19iIC0gbWVyZ2VzX3IpOgogICAgICAgIF9hZGQoIkNlbGRhcyBjb21iaW5hZGFzIiwgX3JhbmdvKG0sIFRydWUpLCBfcmFuZ28obSwgRmFsc2UpLCAiY29tYmluYWRhcyIsICJzaW4gY29tYmluYXIiKQogICAgcmV0dXJuIGNhbWJpb3MKCgpkZWYgX25vcm1fbm9tYnJlX2FyY2hpdm8obm9tYnJlOiBzdHIpIC0+IHN0cjoKICAgIHJldHVybiByZS5zdWIociJccysiLCAiICIsIF9xdWl0YXJfc3VmaWpvX2NvcGlhKG5vbWJyZSBvciAiIikpLnN0cmlwKCkubG93ZXIoKQoKCmFzeW5jIGRlZiBfY29tcGFyYXJfcGxhbmlsbGEocGFyOiBkaWN0LCBzZW06ICJhc3luY2lvLlNlbWFwaG9yZSIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgbWVzX2Jhc2U6IGludCwgYW5pb19iYXNlOiBpbnQsIG1lc19yZWY6IGludCwgYW5pb19yZWY6IGludCkgLT4gZGljdDoKICAgICIiIkNvbXBhcmEgdW5hIHBsYW5pbGxhIGRlbCBwZXJpb2RvIGNvcGlhZG8gY29uIHN1IHBhciBkZWwgbWVzIG1hcwogICAgcmVjaWVudGU6IGhvamFzIHF1ZSBleGlzdGVuIGVuIHVuYSB5IG5vIGVuIGxhIG90cmEsIHkgZWwgY29udGVuaWRvIGRlCiAgICBsYXMgaG9qYXMgcXVlIGVzdGFuIGVuIGFtYmFzLiBVbiBlcnJvciBlbiB1bmEgaG9qYSBzZSBhbm90YSB5IHNlIHNpZ3VlLiIiIgogICAgYmFzZV9pZCwgcmVmX2lkID0gcGFyWyJiYXNlIl1bImlkIl0sIHBhclsicmVmIl1bImlkIl0KICAgIHNoZWV0c19iID0gYXdhaXQgX2dldF9zaGVldHMoYmFzZV9pZCkKICAgIHNoZWV0c19yID0gYXdhaXQgX2dldF9zaGVldHMocmVmX2lkKQoKICAgIGRlZiBfbWFwZWFyKG5vbWJyZV9ob2phOiBzdHIpIC0+IHN0cjoKICAgICAgICByZXR1cm4gX3Jlbm9tYnJhcl9wZXJpb2RvX2VuX25vbWJyZSgKICAgICAgICAgICAgbm9tYnJlX2hvamEsIG1lc19iYXNlLCBhbmlvX2Jhc2UsIG1lc19yZWYsIGFuaW9fcmVmKSBvciBub21icmVfaG9qYQoKICAgIGJhc2VfcG9yX25vbWJyZV9yZWYgPSB7X21hcGVhcihuKTogbiBmb3IgbiBpbiBzaGVldHNfYn0KICAgIG51ZXZhcyA9IFtuIGZvciBuIGluIHNoZWV0c19yIGlmIG4gbm90IGluIGJhc2VfcG9yX25vbWJyZV9yZWZdCiAgICBlbGltaW5hZGFzID0gW25iIGZvciBuciwgbmIgaW4gYmFzZV9wb3Jfbm9tYnJlX3JlZi5pdGVtcygpIGlmIG5yIG5vdCBpbiBzaGVldHNfcl0KICAgIGNhbWJpb3M6IGxpc3RbZGljdF0gPSBbXQogICAgaWYgbGVuKG51ZXZhcykgPT0gMSBhbmQgbGVuKGVsaW1pbmFkYXMpID09IDE6CiAgICAgICAgY2FtYmlvcy5hcHBlbmQoeyJob2phIjogbnVldmFzWzBdLCAidGlwbyI6ICJIb2phIGNvbiBub21icmUgZGlzdGludG8iLAogICAgICAgICAgICAgICAgICAgICAgICAiZW5fbnVldm8iOiBlbGltaW5hZGFzWzBdLCAiZW5fcmVmIjogbnVldmFzWzBdLAogICAgICAgICAgICAgICAgICAgICAgICAiYW50ZXMiOiBlbGltaW5hZGFzWzBdLCAiYWhvcmEiOiBudWV2YXNbMF19KQogICAgZWxzZToKICAgICAgICBmb3IgbiBpbiBudWV2YXM6CiAgICAgICAgICAgIGNhbWJpb3MuYXBwZW5kKHsiaG9qYSI6IG4sICJ0aXBvIjogIkhvamEgbnVldmEiLCAiZW5fbnVldm8iOiAiIiwgImVuX3JlZiI6IG4sCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAiYW50ZXMiOiAiIiwgImFob3JhIjogbn0pCiAgICAgICAgZm9yIG4gaW4gZWxpbWluYWRhczoKICAgICAgICAgICAgY2FtYmlvcy5hcHBlbmQoeyJob2phIjogbiwgInRpcG8iOiAiSG9qYSBlbGltaW5hZGEiLCAiZW5fbnVldm8iOiBuLCAiZW5fcmVmIjogIiIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAiYW50ZXMiOiBuLCAiYWhvcmEiOiAiIn0pCgogICAgb21pdGlkYXM6IGxpc3Rbc3RyXSA9IFtdCiAgICBlcnJvcmVzOiBsaXN0W3N0cl0gPSBbXQogICAgY29tdW5lcyA9IFsobmIsIG5yKSBmb3IgbnIsIG5iIGluIGJhc2VfcG9yX25vbWJyZV9yZWYuaXRlbXMoKSBpZiBuciBpbiBzaGVldHNfcl0KICAgIGlmIGxlbihudWV2YXMpID09IDEgYW5kIGxlbihlbGltaW5hZGFzKSA9PSAxOgogICAgICAgIGNvbXVuZXMuYXBwZW5kKChlbGltaW5hZGFzWzBdLCBudWV2YXNbMF0pKSAgICMgbGEgcmVub21icmFkYSB0YW1iaWVuIHNlIGNvbXBhcmEKCiAgICBhc3luYyBkZWYgX3VuYV9ob2phKG5iOiBzdHIsIG5yOiBzdHIpIC0+IE5vbmU6CiAgICAgICAgaWYgX0hPSkFfREVfREFUT1NfUkUubWF0Y2gobnIpOgogICAgICAgICAgICBvbWl0aWRhcy5hcHBlbmQobnIpCiAgICAgICAgICAgIHJldHVybgogICAgICAgIHRyeToKICAgICAgICAgICAgYXN5bmMgd2l0aCBzZW06CiAgICAgICAgICAgICAgICBkYXRvc19iID0gYXdhaXQgX2xlZXJfaG9qYV9lc3RydWN0dXJhKGJhc2VfaWQsIHNoZWV0c19iW25iXSkKICAgICAgICAgICAgYXN5bmMgd2l0aCBzZW06CiAgICAgICAgICAgICAgICBkYXRvc19yID0gYXdhaXQgX2xlZXJfaG9qYV9lc3RydWN0dXJhKHJlZl9pZCwgc2hlZXRzX3JbbnJdKQogICAgICAgICAgICBmb3IgYyBpbiBfY29tcGFyYXJfaG9qYXMoZGF0b3NfYiwgZGF0b3Nfcik6CiAgICAgICAgICAgICAgICBjYW1iaW9zLmFwcGVuZCh7ImhvamEiOiBuciwgKipjfSkKICAgICAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgICAgIGVycm9yZXMuYXBwZW5kKGYie25yfToge2V9IikKCiAgICBhd2FpdCBhc3luY2lvLmdhdGhlcigqKF91bmFfaG9qYShuYiwgbnIpIGZvciBuYiwgbnIgaW4gY29tdW5lcykpCiAgICByZXR1cm4geyJjYW1iaW9zIjogY2FtYmlvcywgIm9taXRpZGFzIjogc29ydGVkKG9taXRpZGFzKSwgImVycm9yZXMiOiBlcnJvcmVzfQoKCmFzeW5jIGRlZiBjb21wYXJhcl9lc3RydWN0dXJhX3BlcmlvZG9zKG1lc19iYXNlOiBpbnQsIGFuaW9fYmFzZTogaW50LAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBtZXNfcmVmOiBpbnQsIGFuaW9fcmVmOiBpbnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIG1lc19udWV2bzogaW50LCBhbmlvX251ZXZvOiBpbnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGxvZz1Ob25lKSAtPiBkaWN0OgogICAgIiIiQ29tcGFyYSB0b2RhcyBsYXMgcGxhbmlsbGFzIGRlbCBwZXJpb2RvIGNvcGlhZG8gKGJhc2UsIGVqLiBhZ29zdG8pIGNvbgogICAgbGFzIG1pc21hcyBwbGFuaWxsYXMgZGVsIG1lcyBtYXMgcmVjaWVudGUgKHJlZiwgZWouIHNlcHRpZW1icmUpLCB5CiAgICBub21icmEgY2FkYSBwbGFuaWxsYSBjb21vIHF1ZWRvIGVuIGVsIHBlcmlvZG8gbnVldm8gKGVqLiBvY3R1YnJlKS4KICAgIExhcyBwbGFuaWxsYXMgc2UgZW1wYXJlamFuIHBvciBub21icmUgY2FtYmlhbmRvIGVsIHBlcmlvZG8gKGVqLgogICAgJ0UyMDBfSU5EXzA4LTIwMjZfLi4uJyBjb24gJ0UyMDBfSU5EXzA5LTIwMjZfLi4uJykuIFNvbG8gbGVjdHVyYS4iIiIKICAgIG5vbWJyZV9iYXNlID0gbm9tYnJlX2NhcnBldGFfcGVyaW9kbyhtZXNfYmFzZSwgYW5pb19iYXNlKQogICAgbm9tYnJlX3JlZiA9IG5vbWJyZV9jYXJwZXRhX3BlcmlvZG8obWVzX3JlZiwgYW5pb19yZWYpCiAgICBjYXJwZXRhX2IgPSBhd2FpdCBfY2FycGV0YV9wZXJpb2RvKG1lc19iYXNlLCBhbmlvX2Jhc2UpCiAgICBjYXJwZXRhX3IgPSBhd2FpdCBfY2FycGV0YV9wZXJpb2RvKG1lc19yZWYsIGFuaW9fcmVmKQogICAgaWYgY2FycGV0YV9iIGlzIE5vbmU6CiAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoZiJObyBzZSBlbmNvbnRyw7MgbGEgY2FycGV0YSAne25vbWJyZV9iYXNlfScgcGFyYSBjb21wYXJhci4iKQogICAgaWYgY2FycGV0YV9yIGlzIE5vbmU6CiAgICAgICAgcmFpc2UgQ29waWFQZXJpb2RvRXJyb3IoZiJObyBzZSBlbmNvbnRyw7MgbGEgY2FycGV0YSAne25vbWJyZV9yZWZ9JyBwYXJhIGNvbXBhcmFyLiIpCgogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIkNvbXBhcmFuZG8gZXN0cnVjdHVyYSB5IGZvcm1hdG86IHtub21icmVfYmFzZX0gKGxvIHF1ZSBzZSBjb3Bpw7MpICIKICAgICAgICAgICAgZiJ2cyB7bm9tYnJlX3JlZn0gKGxvIG3DoXMgcmVjaWVudGUpLi4uIikKICAgIGFyY2hpdm9zX2IgPSBbZiBmb3IgZiBpbiBhd2FpdCBfbGlzdGFyX2FyY2hpdm9zX3JlY3Vyc2l2byhjYXJwZXRhX2JbImlkIl0pCiAgICAgICAgICAgICAgICAgIGlmIGYuZ2V0KCJraW5kIikgPT0gIlNwcmVhZHNoZWV0Il0KICAgIGFyY2hpdm9zX3IgPSBbZiBmb3IgZiBpbiBhd2FpdCBfbGlzdGFyX2FyY2hpdm9zX3JlY3Vyc2l2byhjYXJwZXRhX3JbImlkIl0pCiAgICAgICAgICAgICAgICAgIGlmIGYuZ2V0KCJraW5kIikgPT0gIlNwcmVhZHNoZWV0Il0KICAgIHBvcl9ub21icmVfciA9IHtfbm9ybV9ub21icmVfYXJjaGl2byhmLmdldCgibmFtZSIsICIiKSk6IGYgZm9yIGYgaW4gYXJjaGl2b3Nfcn0KCiAgICBwYXJlczogbGlzdFtkaWN0XSA9IFtdCiAgICBzaW5fcGFyX2Jhc2U6IGxpc3Rbc3RyXSA9IFtdCiAgICBmb3IgZiBpbiBhcmNoaXZvc19iOgogICAgICAgIG5vbWJyZSA9IGYuZ2V0KCJuYW1lIiwgIiIpCiAgICAgICAgZW5fcmVmID0gX3Jlbm9tYnJhcl9wZXJpb2RvX2VuX25vbWJyZShub21icmUsIG1lc19iYXNlLCBhbmlvX2Jhc2UsIG1lc19yZWYsIGFuaW9fcmVmKSBvciBub21icmUKICAgICAgICBub21icmVfbnVldm8gPSBfcmVub21icmFyX3BlcmlvZG9fZW5fbm9tYnJlKAogICAgICAgICAgICBub21icmUsIG1lc19iYXNlLCBhbmlvX2Jhc2UsIG1lc19udWV2bywgYW5pb19udWV2bykgb3IgX3F1aXRhcl9zdWZpam9fY29waWEobm9tYnJlKQogICAgICAgIHIgPSBwb3Jfbm9tYnJlX3IucG9wKF9ub3JtX25vbWJyZV9hcmNoaXZvKGVuX3JlZiksIE5vbmUpCiAgICAgICAgaWYgciBpcyBOb25lOgogICAgICAgICAgICBzaW5fcGFyX2Jhc2UuYXBwZW5kKG5vbWJyZSkKICAgICAgICBlbHNlOgogICAgICAgICAgICBwYXJlcy5hcHBlbmQoeyJiYXNlIjogZiwgInJlZiI6IHIsICJub21icmVfbnVldm8iOiBub21icmVfbnVldm99KQogICAgc29sb19lbl9yZWYgPSBzb3J0ZWQoZi5nZXQoIm5hbWUiLCAiIikgZm9yIGYgaW4gcG9yX25vbWJyZV9yLnZhbHVlcygpKQogICAgaWYgbG9nOgogICAgICAgIGxvZyhmIntsZW4ocGFyZXMpfSBwbGFuaWxsYShzKSBwYXJhIGNvbXBhcmFyIgogICAgICAgICAgICArIChmIjsge2xlbihzaW5fcGFyX2Jhc2UpfSBzaW4gcGFyIGVuIHtub21icmVfcmVmfSIgaWYgc2luX3Bhcl9iYXNlIGVsc2UgIiIpCiAgICAgICAgICAgICsgKGYiOyB7bGVuKHNvbG9fZW5fcmVmKX0gc29sbyBlbiB7bm9tYnJlX3JlZn0iIGlmIHNvbG9fZW5fcmVmIGVsc2UgIiIpICsgIi4iKQoKICAgIHNlbSA9IGFzeW5jaW8uU2VtYXBob3JlKF9DT01QQVJBUl9DT05DVVJSRU5DSUEpCiAgICBoZWNoYXMgPSAwCgogICAgYXN5bmMgZGVmIF91bm8ocGFyOiBkaWN0KSAtPiBkaWN0OgogICAgICAgIG5vbmxvY2FsIGhlY2hhcwogICAgICAgIHRyeToKICAgICAgICAgICAgcmVzID0gYXdhaXQgX2NvbXBhcmFyX3BsYW5pbGxhKHBhciwgc2VtLCBtZXNfYmFzZSwgYW5pb19iYXNlLCBtZXNfcmVmLCBhbmlvX3JlZikKICAgICAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgICAgIHJlcyA9IHsiY2FtYmlvcyI6IFtdLCAib21pdGlkYXMiOiBbXSwgImVycm9yZXMiOiBbZiIocGxhbmlsbGEgY29tcGxldGEpOiB7ZX0iXX0KICAgICAgICBoZWNoYXMgKz0gMQogICAgICAgIGlmIGxvZzoKICAgICAgICAgICAgbG9nKGYiICBbe2hlY2hhc30ve2xlbihwYXJlcyl9XSB7cGFyWydub21icmVfbnVldm8nXX06ICIKICAgICAgICAgICAgICAgIGYie2xlbihyZXNbJ2NhbWJpb3MnXSl9IGNhbWJpbyhzKSIKICAgICAgICAgICAgICAgICsgKGYiLCB7bGVuKHJlc1snZXJyb3JlcyddKX0gaG9qYShzKSBzaW4gcG9kZXIgY29tcGFyYXIiIGlmIHJlc1siZXJyb3JlcyJdIGVsc2UgIiIpKQogICAgICAgIHJldHVybiB7Im5vbWJyZV9udWV2byI6IHBhclsibm9tYnJlX251ZXZvIl0sICJub21icmVfYmFzZSI6IHBhclsiYmFzZSJdLmdldCgibmFtZSIsICIiKSwKICAgICAgICAgICAgICAgICJub21icmVfcmVmIjogcGFyWyJyZWYiXS5nZXQoIm5hbWUiLCAiIiksICoqcmVzfQoKICAgIHBsYW5pbGxhcyA9IGF3YWl0IGFzeW5jaW8uZ2F0aGVyKCooX3VubyhwKSBmb3IgcCBpbiBwYXJlcykpCiAgICBwbGFuaWxsYXMgPSBzb3J0ZWQocGxhbmlsbGFzLCBrZXk9bGFtYmRhIHA6ICgtbGVuKHBbImNhbWJpb3MiXSksIHBbIm5vbWJyZV9udWV2byJdKSkKICAgIHRvdGFsID0gc3VtKGxlbihwWyJjYW1iaW9zIl0pIGZvciBwIGluIHBsYW5pbGxhcykKICAgIGlmIGxvZzoKICAgICAgICBsb2coZiJDb21wYXJhY2nDs24gbGlzdGE6IHt0b3RhbH0gY2FtYmlvKHMpIGVuICIKICAgICAgICAgICAgZiJ7c3VtKDEgZm9yIHAgaW4gcGxhbmlsbGFzIGlmIHBbJ2NhbWJpb3MnXSl9IHBsYW5pbGxhKHMpLiIpCiAgICByZXR1cm4gewogICAgICAgICJwZXJpb2RvX2Jhc2UiOiAgbm9tYnJlX2Jhc2UsCiAgICAgICAgInBlcmlvZG9fcmVmIjogICBub21icmVfcmVmLAogICAgICAgICJwZXJpb2RvX251ZXZvIjogbm9tYnJlX2NhcnBldGFfcGVyaW9kbyhtZXNfbnVldm8sIGFuaW9fbnVldm8pLAogICAgICAgICJwbGFuaWxsYXMiOiAgICAgcGxhbmlsbGFzLAogICAgICAgICJzaW5fcGFyX2Jhc2UiOiAgc29ydGVkKHNpbl9wYXJfYmFzZSksCiAgICAgICAgInNvbG9fZW5fcmVmIjogICBzb2xvX2VuX3JlZiwKICAgICAgICAidG90YWxfY2FtYmlvcyI6IHRvdGFsLAogICAgfQoKCmRlZiBfaGFuZGxlX2Vycm9yKGU6IEV4Y2VwdGlvbikgLT4gc3RyOgogICAgaWYgaXNpbnN0YW5jZShlLCBodHRweC5IVFRQU3RhdHVzRXJyb3IpOgogICAgICAgIGNvZGUgPSBlLnJlc3BvbnNlLnN0YXR1c19jb2RlCiAgICAgICAgaWYgY29kZSA9PSA0MDE6CiAgICAgICAgICAgIHJldHVybiAiRXJyb3I6IE5vIGF1dGVudGljYWRvLiBWZXJpZmljYSBDTElFTlRfSUQgeSBDTElFTlRfU0VDUkVUIGVuIC5lbnYiCiAgICAgICAgaWYgY29kZSA9PSA0MDM6CiAgICAgICAgICAgIHJldHVybiAiRXJyb3I6IFNpbiBwZXJtaXNvcyBwYXJhIGVzdGUgcmVjdXJzby4iCiAgICAgICAgaWYgY29kZSA9PSA0MDQ6CiAgICAgICAgICAgIHJldHVybiAiRXJyb3I6IFJlY3Vyc28gbm8gZW5jb250cmFkby4gVmVyaWZpY2EgZWwgSUQuIgogICAgICAgIGlmIGNvZGUgPT0gNDI5OgogICAgICAgICAgICByZXR1cm4gIkVycm9yOiBSYXRlIGxpbWl0IGFsY2FuemFkby4gRXNwZXJhIHVuIG1vbWVudG8uIgogICAgICAgIHJldHVybiBmIkVycm9yIEhUVFAge2NvZGV9OiB7ZS5yZXNwb25zZS50ZXh0WzoyMDBdfSIKICAgIGlmIGlzaW5zdGFuY2UoZSwgaHR0cHguVGltZW91dEV4Y2VwdGlvbik6CiAgICAgICAgcmV0dXJuICJFcnJvcjogVGltZW91dC4gTGEgb3BlcmFjacOzbiB0YXJkw7MgZGVtYXNpYWRvLiIKICAgIHJldHVybiBmIkVycm9yIGluZXNwZXJhZG86IHt0eXBlKGUpLl9fbmFtZV9ffToge2V9IgoKCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCiMgU0VSVklET1IgTUNQCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCgpAYXN5bmNjb250ZXh0bWFuYWdlcgphc3luYyBkZWYgbGlmZXNwYW4oc2VydmVyKTogICMgdHlwZTogaWdub3JlW3R5cGUtYXJnXQogICAgeWllbGQKICAgIGF3YWl0IF93ay5jbG9zZSgpCgoKbWNwID0gRmFzdE1DUCgid29ya2l2YV9tY3BfdjIiLCBsaWZlc3Bhbj1saWZlc3BhbikKCgojIOKUgOKUgOKUgCAxLiBMSVNUQVIgQVJDSElWT1Mg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpjbGFzcyBMaXN0RmlsZXNJbnB1dChCYXNlTW9kZWwpOgogICAgbW9kZWxfY29uZmlnID0gQ29uZmlnRGljdChzdHJfc3RyaXBfd2hpdGVzcGFjZT1UcnVlKQogICAgcGF0dGVybjogIE9wdGlvbmFsW3N0cl0gPSBGaWVsZChkZWZhdWx0PU5vbmUpCiAgICBsaW1pdDogICAgaW50ICAgICAgICAgICAgPSBGaWVsZChkZWZhdWx0PTUwLCBnZT0xLCBsZT01MDApCiAgICBvZmZzZXQ6ICAgaW50ICAgICAgICAgICAgPSBGaWVsZChkZWZhdWx0PTAsIGdlPTApCgoKQG1jcC50b29sKG5hbWU9IndvcmtpdmFfbGlzdF9maWxlcyIsCiAgICAgICAgICBhbm5vdGF0aW9ucz17InJlYWRPbmx5SGludCI6IFRydWUsICJkZXN0cnVjdGl2ZUhpbnQiOiBGYWxzZSwKICAgICAgICAgICAgICAgICAgICAgICAiaWRlbXBvdGVudEhpbnQiOiBUcnVlLCAib3BlbldvcmxkSGludCI6IFRydWV9KQphc3luYyBkZWYgd29ya2l2YV9saXN0X2ZpbGVzKHBhcmFtczogTGlzdEZpbGVzSW5wdXQpIC0+IHN0cjoKICAgICIiIkxpc3RhIGFyY2hpdm9zIGRlbCB3b3Jrc3BhY2UgZGUgV29ya2l2YS4iIiIKICAgIHRyeToKICAgICAgICBhbGxfZmlsZXMgPSBhd2FpdCBfbG9hZF9hbGxfZmlsZXMoKQogICAgICAgIGl0ZW1zID0gbGlzdChhbGxfZmlsZXMuaXRlbXMoKSkKICAgICAgICBpZiBwYXJhbXMucGF0dGVybjoKICAgICAgICAgICAgcnggICAgPSByZS5jb21waWxlKHBhcmFtcy5wYXR0ZXJuLCByZS5JR05PUkVDQVNFKQogICAgICAgICAgICBpdGVtcyA9IFsobiwgaSkgZm9yIG4sIGkgaW4gaXRlbXMgaWYgcnguc2VhcmNoKG4pXQogICAgICAgIHRvdGFsICAgID0gbGVuKGl0ZW1zKQogICAgICAgIHBhZ2UgICAgID0gaXRlbXNbcGFyYW1zLm9mZnNldDogcGFyYW1zLm9mZnNldCArIHBhcmFtcy5saW1pdF0KICAgICAgICBoYXNfbW9yZSA9IHRvdGFsID4gcGFyYW1zLm9mZnNldCArIGxlbihwYWdlKQogICAgICAgIHJldHVybiBqc29uLmR1bXBzKHsKICAgICAgICAgICAgInRvdGFsIjogdG90YWwsICJjb3VudCI6IGxlbihwYWdlKSwgIm9mZnNldCI6IHBhcmFtcy5vZmZzZXQsCiAgICAgICAgICAgICJoYXNfbW9yZSI6IGhhc19tb3JlLAogICAgICAgICAgICAibmV4dF9vZmZzZXQiOiBwYXJhbXMub2Zmc2V0ICsgbGVuKHBhZ2UpIGlmIGhhc19tb3JlIGVsc2UgTm9uZSwKICAgICAgICAgICAgImZpbGVzIjogW3sibmFtZSI6IG4sICJpZCI6IGl9IGZvciBuLCBpIGluIHBhZ2VdLAogICAgICAgIH0sIGluZGVudD0yLCBlbnN1cmVfYXNjaWk9RmFsc2UpCiAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgcmV0dXJuIF9oYW5kbGVfZXJyb3IoZSkKCgojIOKUgOKUgOKUgCAyLiBMSVNUQVIgSE9KQVMg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpjbGFzcyBHZXRTaGVldHNJbnB1dChCYXNlTW9kZWwpOgogICAgbW9kZWxfY29uZmlnID0gQ29uZmlnRGljdChzdHJfc3RyaXBfd2hpdGVzcGFjZT1UcnVlKQogICAgc3ByZWFkc2hlZXRfaWQ6IHN0ciA9IEZpZWxkKC4uLikKCgpAbWNwLnRvb2wobmFtZT0id29ya2l2YV9nZXRfc2hlZXRzIiwKICAgICAgICAgIGFubm90YXRpb25zPXsicmVhZE9ubHlIaW50IjogVHJ1ZSwgImRlc3RydWN0aXZlSGludCI6IEZhbHNlLAogICAgICAgICAgICAgICAgICAgICAgICJpZGVtcG90ZW50SGludCI6IFRydWUsICJvcGVuV29ybGRIaW50IjogVHJ1ZX0pCmFzeW5jIGRlZiB3b3JraXZhX2dldF9zaGVldHMocGFyYW1zOiBHZXRTaGVldHNJbnB1dCkgLT4gc3RyOgogICAgIiIiTGlzdGEgdG9kYXMgbGFzIGhvamFzIGRlIHVuIHNwcmVhZHNoZWV0LiIiIgogICAgdHJ5OgogICAgICAgIHNoZWV0cyA9IGF3YWl0IF9nZXRfc2hlZXRzKHBhcmFtcy5zcHJlYWRzaGVldF9pZCkKICAgICAgICByZXR1cm4ganNvbi5kdW1wcyh7CiAgICAgICAgICAgICJzcHJlYWRzaGVldF9pZCI6IHBhcmFtcy5zcHJlYWRzaGVldF9pZCwKICAgICAgICAgICAgImNvdW50IjogbGVuKHNoZWV0cyksCiAgICAgICAgICAgICJzaGVldHMiOiBbeyJuYW1lIjogbiwgImlkIjogaX0gZm9yIG4sIGkgaW4gc2hlZXRzLml0ZW1zKCldLAogICAgICAgIH0sIGluZGVudD0yLCBlbnN1cmVfYXNjaWk9RmFsc2UpCiAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgcmV0dXJuIF9oYW5kbGVfZXJyb3IoZSkKCgojIOKUgOKUgOKUgCAzLiBMRUVSIEhPSkEg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpjbGFzcyBSZWFkU2hlZXRJbnB1dChCYXNlTW9kZWwpOgogICAgbW9kZWxfY29uZmlnID0gQ29uZmlnRGljdChzdHJfc3RyaXBfd2hpdGVzcGFjZT1UcnVlKQogICAgc3ByZWFkc2hlZXRfaWQ6IHN0ciAgICAgID0gRmllbGQoLi4uKQogICAgc2hlZXRfbmFtZTogICAgIHN0ciAgICAgID0gRmllbGQoLi4uKQogICAgbWF4X3Jvd3M6ICAgICAgIGludCAgICAgID0gRmllbGQoZGVmYXVsdD0yMDAsIGdlPTEsIGxlPTIwMDApCiAgICBza2lwX2VtcHR5OiAgICAgYm9vbCAgICAgPSBGaWVsZChkZWZhdWx0PVRydWUpCiAgICBjb2xfc3RhcnQ6ICAgICAgaW50ICAgICAgPSBGaWVsZChkZWZhdWx0PTAsIGdlPTApCiAgICBjb2xfZW5kOiAgICAgICAgT3B0aW9uYWxbaW50XSA9IEZpZWxkKGRlZmF1bHQ9Tm9uZSkKCgpAbWNwLnRvb2wobmFtZT0id29ya2l2YV9yZWFkX3NoZWV0IiwKICAgICAgICAgIGFubm90YXRpb25zPXsicmVhZE9ubHlIaW50IjogVHJ1ZSwgImRlc3RydWN0aXZlSGludCI6IEZhbHNlLAogICAgICAgICAgICAgICAgICAgICAgICJpZGVtcG90ZW50SGludCI6IFRydWUsICJvcGVuV29ybGRIaW50IjogVHJ1ZX0pCmFzeW5jIGRlZiB3b3JraXZhX3JlYWRfc2hlZXQocGFyYW1zOiBSZWFkU2hlZXRJbnB1dCkgLT4gc3RyOgogICAgIiIiTGVlIGVsIGNvbnRlbmlkbyBkZSB1bmEgaG9qYSBkZSBXb3JraXZhLiIiIgogICAgdHJ5OgogICAgICAgIHNoZWV0cyA9IGF3YWl0IF9nZXRfc2hlZXRzKHBhcmFtcy5zcHJlYWRzaGVldF9pZCkKICAgICAgICBzaWQgICAgPSBzaGVldHMuZ2V0KHBhcmFtcy5zaGVldF9uYW1lKQogICAgICAgIGlmIG5vdCBzaWQ6CiAgICAgICAgICAgIGF2YWlsYWJsZSA9ICIsICIuam9pbihzaGVldHMua2V5cygpKQogICAgICAgICAgICByZXR1cm4gZiJFcnJvcjogSG9qYSAne3BhcmFtcy5zaGVldF9uYW1lfScgbm8gZW5jb250cmFkYS4gRGlzcG9uaWJsZXM6IHthdmFpbGFibGV9IgogICAgICAgIGNlbGxzID0gYXdhaXQgX3JlYWRfc2hlZXRfY2VsbHMocGFyYW1zLnNwcmVhZHNoZWV0X2lkLCBzaWQpCiAgICAgICAgcm93cyAgPSBbXQogICAgICAgIGZvciBpLCByb3cgaW4gZW51bWVyYXRlKGNlbGxzWzogcGFyYW1zLm1heF9yb3dzXSk6CiAgICAgICAgICAgIGNvbF9lbmQgPSBwYXJhbXMuY29sX2VuZCBpZiBwYXJhbXMuY29sX2VuZCBpcyBub3QgTm9uZSBlbHNlIGxlbihyb3cpCiAgICAgICAgICAgIHZhbHMgICAgPSBbX2N2KHJvd1tqXSkgaWYgaiA8IGxlbihyb3cpIGVsc2UgTm9uZQogICAgICAgICAgICAgICAgICAgICAgIGZvciBqIGluIHJhbmdlKHBhcmFtcy5jb2xfc3RhcnQsIGNvbF9lbmQpXQogICAgICAgICAgICBzdHJfdmFscyA9IFtzdHIodikgaWYgdiBpcyBub3QgTm9uZSBlbHNlICIiIGZvciB2IGluIHZhbHNdCiAgICAgICAgICAgIGlmIHBhcmFtcy5za2lwX2VtcHR5IGFuZCBub3QgYW55KHYgZm9yIHYgaW4gc3RyX3ZhbHMpOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgcm93cy5hcHBlbmQoeyJyb3dfaWR4IjogaSwgInZhbHVlcyI6IHZhbHN9KQogICAgICAgIHJldHVybiBqc29uLmR1bXBzKHsKICAgICAgICAgICAgInNwcmVhZHNoZWV0X2lkIjogcGFyYW1zLnNwcmVhZHNoZWV0X2lkLAogICAgICAgICAgICAic2hlZXRfbmFtZSI6IHBhcmFtcy5zaGVldF9uYW1lLAogICAgICAgICAgICAidG90YWxfcm93cyI6IGxlbihjZWxscyksCiAgICAgICAgICAgICJyZXR1cm5lZF9yb3dzIjogbGVuKHJvd3MpLAogICAgICAgICAgICAiY29sX3N0YXJ0IjogcGFyYW1zLmNvbF9zdGFydCwKICAgICAgICAgICAgInJvd3MiOiByb3dzLAogICAgICAgIH0sIGluZGVudD0yLCBlbnN1cmVfYXNjaWk9RmFsc2UpCiAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgcmV0dXJuIF9oYW5kbGVfZXJyb3IoZSkKCgojIOKUgOKUgOKUgCA0LiBFU0NSSUJJUiBDT0xVTU5BIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgAoKY2xhc3MgV3JpdGVDb2x1bW5JbnB1dChCYXNlTW9kZWwpOgogICAgbW9kZWxfY29uZmlnID0gQ29uZmlnRGljdChzdHJfc3RyaXBfd2hpdGVzcGFjZT1UcnVlKQogICAgc3ByZWFkc2hlZXRfaWQ6IHN0ciAgICAgICA9IEZpZWxkKC4uLikKICAgIHNoZWV0X25hbWU6ICAgICBzdHIgICAgICAgPSBGaWVsZCguLi4pCiAgICBjb2xfaW5kZXg6ICAgICAgaW50ICAgICAgID0gRmllbGQoLi4uLCBnZT0wKQogICAgdmFsdWVzOiAgICAgICAgIGxpc3RbQW55XSA9IEZpZWxkKC4uLikKICAgIHN0YXJ0X3JvdzogICAgICBpbnQgICAgICAgPSBGaWVsZChkZWZhdWx0PTAsIGdlPTApCgoKQG1jcC50b29sKG5hbWU9IndvcmtpdmFfd3JpdGVfY29sdW1uIiwKICAgICAgICAgIGFubm90YXRpb25zPXsicmVhZE9ubHlIaW50IjogRmFsc2UsICJkZXN0cnVjdGl2ZUhpbnQiOiBGYWxzZSwKICAgICAgICAgICAgICAgICAgICAgICAiaWRlbXBvdGVudEhpbnQiOiBUcnVlLCAib3BlbldvcmxkSGludCI6IFRydWV9KQphc3luYyBkZWYgd29ya2l2YV93cml0ZV9jb2x1bW4ocGFyYW1zOiBXcml0ZUNvbHVtbklucHV0KSAtPiBzdHI6CiAgICAiIiJFc2NyaWJlIHVuYSBjb2x1bW5hIGRlIHZhbG9yZXMgZW4gdW5hIGhvamEgZGUgV29ya2l2YS4iIiIKICAgIHRyeToKICAgICAgICBzaGVldHMgPSBhd2FpdCBfZ2V0X3NoZWV0cyhwYXJhbXMuc3ByZWFkc2hlZXRfaWQpCiAgICAgICAgc2lkICAgID0gc2hlZXRzLmdldChwYXJhbXMuc2hlZXRfbmFtZSkKICAgICAgICBpZiBub3Qgc2lkOgogICAgICAgICAgICByZXR1cm4gZiJFcnJvcjogSG9qYSAne3BhcmFtcy5zaGVldF9uYW1lfScgbm8gZW5jb250cmFkYS4iCiAgICAgICAgb2ssIG1vdGl2byA9IGF3YWl0IF93cml0ZV9jb2x1bW4oCiAgICAgICAgICAgIHBhcmFtcy5zcHJlYWRzaGVldF9pZCwgc2lkLAogICAgICAgICAgICBwYXJhbXMuY29sX2luZGV4LCBwYXJhbXMudmFsdWVzLCBwYXJhbXMuc3RhcnRfcm93CiAgICAgICAgKQogICAgICAgIG5fd3JpdHRlbiA9IHN1bSgxIGZvciB2IGluIHBhcmFtcy52YWx1ZXMgaWYgdiBpcyBub3QgTm9uZSkKICAgICAgICByZXR1cm4ganNvbi5kdW1wcyh7CiAgICAgICAgICAgICJzdWNjZXNzIjogb2ssICJzaGVldF9uYW1lIjogcGFyYW1zLnNoZWV0X25hbWUsCiAgICAgICAgICAgICJjb2xfbGV0dGVyIjogX2NvbF9sZXR0ZXIocGFyYW1zLmNvbF9pbmRleCksCiAgICAgICAgICAgICJzdGFydF9yb3ciOiBwYXJhbXMuc3RhcnRfcm93ICsgMSwKICAgICAgICAgICAgImVuZF9yb3ciOiAgIHBhcmFtcy5zdGFydF9yb3cgKyBsZW4ocGFyYW1zLnZhbHVlcyksCiAgICAgICAgICAgICJuX3ZhbHVlcyI6ICBuX3dyaXR0ZW4sCiAgICAgICAgICAgICJlcnJvciI6ICAgICBtb3Rpdm8sCiAgICAgICAgfSwgaW5kZW50PTIsIGVuc3VyZV9hc2NpaT1GYWxzZSkKICAgIGV4Y2VwdCBFeGNlcHRpb24gYXMgZToKICAgICAgICByZXR1cm4gX2hhbmRsZV9lcnJvcihlKQoKCiMg4pSA4pSA4pSAIDUuIExJU1RBUiBUQUJMQVMgV0RBVEEg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpjbGFzcyBMaXN0VGFibGVzSW5wdXQoQmFzZU1vZGVsKToKICAgIG1vZGVsX2NvbmZpZyA9IENvbmZpZ0RpY3Qoc3RyX3N0cmlwX3doaXRlc3BhY2U9VHJ1ZSkKICAgIHBhdHRlcm46IE9wdGlvbmFsW3N0cl0gPSBGaWVsZChkZWZhdWx0PU5vbmUpCiAgICBsaW1pdDogICBpbnQgICAgICAgICAgICA9IEZpZWxkKGRlZmF1bHQ9NTAsIGdlPTEsIGxlPTIwMCkKICAgIG9mZnNldDogIGludCAgICAgICAgICAgID0gRmllbGQoZGVmYXVsdD0wLCBnZT0wKQoKCkBtY3AudG9vbChuYW1lPSJ3b3JraXZhX2xpc3RfdGFibGVzIiwKICAgICAgICAgIGFubm90YXRpb25zPXsicmVhZE9ubHlIaW50IjogVHJ1ZSwgImRlc3RydWN0aXZlSGludCI6IEZhbHNlLAogICAgICAgICAgICAgICAgICAgICAgICJpZGVtcG90ZW50SGludCI6IFRydWUsICJvcGVuV29ybGRIaW50IjogVHJ1ZX0pCmFzeW5jIGRlZiB3b3JraXZhX2xpc3RfdGFibGVzKHBhcmFtczogTGlzdFRhYmxlc0lucHV0KSAtPiBzdHI6CiAgICAiIiJMaXN0YSB0YWJsYXMgV0RhdGEuIiIiCiAgICB0cnk6CiAgICAgICAgdXJsICAgPSBmIntXREFUQV9VUkx9L3RhYmxlP3dvcmtzcGFjZUlkPXtXT1JLU1BBQ0VfSUR9IgogICAgICAgIHIgICAgID0gYXdhaXQgX3drLmdldCh1cmwpCiAgICAgICAgaXRlbXMgPSByLmpzb24oKS5nZXQoImRhdGEiLCBbXSkKICAgICAgICBpZiBwYXJhbXMucGF0dGVybjoKICAgICAgICAgICAgcnggICAgPSByZS5jb21waWxlKHBhcmFtcy5wYXR0ZXJuLCByZS5JR05PUkVDQVNFKQogICAgICAgICAgICBpdGVtcyA9IFt0IGZvciB0IGluIGl0ZW1zIGlmIHJ4LnNlYXJjaCh0LmdldCgibmFtZSIsICIiKSldCiAgICAgICAgdG90YWwgPSBsZW4oaXRlbXMpCiAgICAgICAgcGFnZSAgPSBpdGVtc1twYXJhbXMub2Zmc2V0OiBwYXJhbXMub2Zmc2V0ICsgcGFyYW1zLmxpbWl0XQogICAgICAgIHJldHVybiBqc29uLmR1bXBzKHsKICAgICAgICAgICAgInRvdGFsIjogdG90YWwsICJjb3VudCI6IGxlbihwYWdlKSwgIm9mZnNldCI6IHBhcmFtcy5vZmZzZXQsCiAgICAgICAgICAgICJoYXNfbW9yZSI6IHRvdGFsID4gcGFyYW1zLm9mZnNldCArIGxlbihwYWdlKSwKICAgICAgICAgICAgInRhYmxlcyI6IFt7ImlkIjogdC5nZXQoImlkIiksICJuYW1lIjogdC5nZXQoIm5hbWUiKSwKICAgICAgICAgICAgICAgICAgICAgICAgImRlc2MiOiB0LmdldCgiZGVzY3JpcHRpb24iLCAiIil9IGZvciB0IGluIHBhZ2VdLAogICAgICAgIH0sIGluZGVudD0yLCBlbnN1cmVfYXNjaWk9RmFsc2UpCiAgICBleGNlcHQgRXhjZXB0aW9uIGFzIGU6CiAgICAgICAgcmV0dXJuIF9oYW5kbGVfZXJyb3IoZSkKCgojIOKUgOKUgOKUgCA2LiBMSVNUQVIgUVVFUklFUyBXREFUQSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmNsYXNzIExpc3RRdWVyaWVzSW5wdXQoQmFzZU1vZGVsKToKICAgIG1vZGVsX2NvbmZpZyA9IENvbmZpZ0RpY3Qoc3RyX3N0cmlwX3doaXRlc3BhY2U9VHJ1ZSkKICAgIHBhdHRlcm46IE9wdGlvbmFsW3N0cl0gPSBGaWVsZChkZWZhdWx0PU5vbmUpCiAgICBsaW1pdDogICBpbnQgICAgICAgICAgICA9IEZpZWxkKGRlZmF1bHQ9NTAsIGdlPTEsIGxlPTIwMCkKICAgIG9mZnNldDogIGludCAgICAgICAgICAgID0gRmllbGQoZGVmYXVsdD0wLCBnZT0wKQoKCkBtY3AudG9vbChuYW1lPSJ3b3JraXZhX2xpc3RfcXVlcmllcyIsCiAgICAgICAgICBhbm5vdGF0aW9ucz17InJlYWRPbmx5SGludCI6IFRydWUsICJkZXN0cnVjdGl2ZUhpbnQiOiBGYWxzZSwKICAgICAgICAgICAgICAgICAgICAgICAiaWRlbXBvdGVudEhpbnQiOiBUcnVlLCAib3BlbldvcmxkSGludCI6IFRydWV9KQphc3luYyBkZWYgd29ya2l2YV9saXN0X3F1ZXJpZXMocGFyYW1zOiBMaXN0UXVlcmllc0lucHV0KSAtPiBzdHI6CiAgICAiIiJMaXN0YSBxdWVyaWVzIFdEYXRhLiIiIgogICAgdHJ5OgogICAgICAgIHVybCAgID0gZiJ7V0RBVEFfVVJMfS9xdWVyeT93b3Jrc3BhY2VJZD17V09SS1NQQUNFX0lEfSIKICAgICAgICByICAgICA9IGF3YWl0IF93ay5nZXQodXJsKQogICAgICAgIGl0ZW1zID0gci5qc29uKCkuZ2V0KCJkYXRhIiwgW10pCiAgICAgICAgaWYgcGFyYW1zLnBhdHRlcm46CiAgICAgICAgICAgIHJ4ICAgID0gcmUuY29tcGlsZShwYXJhbXMucGF0dGVybiwgcmUuSUdOT1JFQ0FTRSkKICAgICAgICAgICAgaXRlbXMgPSBbcSBmb3IgcSBpbiBpdGVtcyBpZiByeC5zZWFyY2gocS5nZXQoIm5hbWUiLCAiIikpXQogICAgICAgIHRvdGFsID0gbGVuKGl0ZW1zKQogICAgICAgIHBhZ2UgID0gaXRlbXNbcGFyYW1zLm9mZnNldDogcGFyYW1zLm9mZnNldCArIHBhcmFtcy5saW1pdF0KICAgICAgICByZXR1cm4ganNvbi5kdW1wcyh7CiAgICAgICAgICAgICJ0b3RhbCI6IHRvdGFsLCAiY291bnQiOiBsZW4ocGFnZSksICJvZmZzZXQiOiBwYXJhbXMub2Zmc2V0LAogICAgICAgICAgICAiaGFzX21vcmUiOiB0b3RhbCA+IHBhcmFtcy5vZmZzZXQgKyBsZW4ocGFnZSksCiAgICAgICAgICAgICJxdWVyaWVzIjogW3siaWQiOiBxLmdldCgiaWQiKSwgIm5hbWUiOiBxLmdldCgibmFtZSIpLAogICAgICAgICAgICAgICAgICAgICAgICAgInN0YXRlbWVudCI6IChxLmdldCgic3RhdGVtZW50Iikgb3IgIiIpWzoyMDBdfSBmb3IgcSBpbiBwYWdlXSwKICAgICAgICB9LCBpbmRlbnQ9MiwgZW5zdXJlX2FzY2lpPUZhbHNlKQogICAgZXhjZXB0IEV4Y2VwdGlvbiBhcyBlOgogICAgICAgIHJldHVybiBfaGFuZGxlX2Vycm9yKGUpCgoKIyDilIDilIDilIAgNy4gRUpFQ1VUQVIgUVVFUlkgV0RBVEEg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpjbGFzcyBSdW5RdWVyeUlucHV0KEJhc2VNb2RlbCk6CiAgICBtb2RlbF9jb25maWcgPSBDb25maWdEaWN0KHN0cl9zdHJpcF93aGl0ZXNwYWNlPVRydWUpCiAgICBxdWVyeV9pZDogICBzdHIgICAgICAgICAgICAgICAgICAgICAgID0gRmllbGQoLi4uKQogICAgcGFyYW1ldGVyczogT3B0aW9uYWxbZGljdFtzdHIsIHN0cl1dICA9IEZpZWxkKGRlZmF1bHQ9Tm9uZSkKICAgIG1heF9yb3dzOiAgIGludCAgICAgICAgICAgICAgICAgICAgICAgPSBGaWVsZChkZWZhdWx0PTUwMCwgZ2U9MSwgbGU9NTAwMCkKCgpAbWNwLnRvb2wobmFtZT0id29ya2l2YV9ydW5fcXVlcnkiLAogICAgICAgICAgYW5ub3RhdGlvbnM9eyJyZWFkT25seUhpbnQiOiBUcnVlLCAiZGVzdHJ1Y3RpdmVIaW50IjogRmFsc2UsCiAgICAgICAgICAgICAgICAgICAgICAgImlkZW1wb3RlbnRIaW50IjogRmFsc2UsICJvcGVuV29ybGRIaW50IjogVHJ1ZX0pCmFzeW5jIGRlZiB3b3JraXZhX3J1bl9xdWVyeShwYXJhbXM6IFJ1blF1ZXJ5SW5wdXQpIC0+IHN0cjoKICAgICIiIkVqZWN1dGEgdW5hIHF1ZXJ5IFdEYXRhIHkgcmV0b3JuYSByZXN1bHRhZG9zLiIiIgogICAgdHJ5OgogICAgICAgIGJvZHk6IGRpY3Rbc3RyLCBBbnldID0ge30KICAgICAgICBpZiBwYXJhbXMucGFyYW1ldGVyczoKICAgICAgICAgICAgYm9keVsicGFyYW1ldGVycyJdID0gW3sibmFtZSI6IGssICJ2YWx1ZSI6IHZ9CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZm9yIGssIHYgaW4gcGFyYW1zLnBhcmFtZXRlcnMuaXRlbXMoKV0KICAgICAgICByID0gYXdhaXQgX3drLnBvc3QoZiJ7V0RBVEFfVVJMfS9xdWVyeS97cGFyYW1zLnF1ZXJ5X2lkfS9yZXN1bHQiLAogICAgICAgICAgICAgICAgICAgICAgICAgICBqc29uPWJvZHkgb3IgTm9uZSkKICAgICAgICBpZiByLnN0YXR1c19jb2RlIG5vdCBpbiAoMjAwLCAyMDEsIDIwMik6CiAgICAgICAgICAgIHJldHVybiBmIkVycm9yIGFsIGxhbnphciBxdWVyeTogSFRUUCB7ci5zdGF0dXNfY29kZX0g4oCUIHtyLnRleHRbOjIwMF19IgogICAgICAgIHJlc3VsdF9pZCA9IHIuanNvbigpLmdldCgiZGF0YSIsIHt9KS5nZXQoImlkIikgb3Igci5qc29uKCkuZ2V0KCJpZCIpCiAgICAgICAgaWYgbm90IHJlc3VsdF9pZDoKICAgICAgICAgICAgcmV0dXJuICJFcnJvcjogTm8gc2Ugb2J0dXZvIElEIGRlIHJlc3VsdGFkby4iCiAgICAgICAgZm9yIF8gaW4gcmFuZ2UoNjApOgogICAgICAgICAgICBhd2FpdCBhc3luY2lvLnNsZWVwKDMpCiAgICAgICAgICAgIHBvbGwgICA9IGF3YWl0IF93ay5nZXQoZiJ7V0RBVEFfVVJMfS9xdWVyeS97cGFyYW1zLnF1ZXJ5X2lkfS9yZXN1bHQve3Jlc3VsdF9pZH0iKQogICAgICAgICAgICBzdGF0dXMgPSBwb2xsLmpzb24oKS5nZXQoImRhdGEiLCB7fSkuZ2V0KCJzdGF0dXMiLCAiIikKICAgICAgICAgICAgaWYgc3RhdHVzID09ICJDT01QTEVURSI6CiAgICAgICAgICAgICAgICBicmVhawogICAgICAgICAgICBpZiBzdGF0dXMgPT0gIkVSUk9SIjoKICAgICAgICAgICAgICAgIHJldHVybiBmIkVycm9yIGVuIGxhIHF1ZXJ5OiB7cG9sbC5qc29uKCkuZ2V0KCdkYXRhJywge30pLmdldCgnZXJyb3InLCAnJyl9IgogICAgICAgIGRsID0gYXdhaXQgX3drLmdldCgKICAgICAgICAgICAgZiJ7V0RBVEFfVVJMfS9xdWVyeS97cGFyYW1zLnF1ZXJ5X2lkfS9yZXN1bHQve3Jlc3VsdF9pZH0vZG93bmxvYWQiKQogICAgICAgIGlmIGRsLnN0YXR1c19jb2RlICE9IDIwMDoKICAgICAgICAgICAgcmV0dXJuIGYiRXJyb3IgYWwgZGVzY2FyZ2FyIHJlc3VsdGFkbzogSFRUUCB7ZGwuc3RhdHVzX2NvZGV9IgogICAgICAgIHJlYWRlciAgPSBjc3YuRGljdFJlYWRlcihpby5TdHJpbmdJTyhkbC50ZXh0KSkKICAgICAgICBjb2x1bW5zID0gcmVhZGVyLmZpZWxkbmFtZXMgb3IgW10KICAgICAgICByb3dzICAgID0gW2xpc3Qocm93LnZhbHVlcygpKSBmb3Igcm93IGluIHJlYWRlcl0KICAgICAgICB0cnVuY2F0ZWQgPSBsZW4ocm93cykgPiBwYXJhbXMubWF4X3Jvd3MKICAgICAgICByb3dzICAgICAgPSByb3dzWzogcGFyYW1zLm1heF9yb3dzXQogICAgICAgIHJldHVybiBqc29uLmR1bXBzKHsKICAgICAgICAgICAgInF1ZXJ5X2lkIjogcGFyYW1zLnF1ZXJ5X2lkLCAicmVzdWx0X2lkIjogcmVzdWx0X2lkLAogICAgICAgICAgICAiY29sdW1ucyI6IGxpc3QoY29sdW1ucyksICJ0b3RhbF9yb3dzIjogbGVuKHJvd3MpLAogICAgICAgICAgICAidHJ1bmNhdGVkIjogdHJ1bmNhdGVkLCAicm93cyI6IHJvd3MsCiAgICAgICAgfSwgaW5kZW50PTIsIGVuc3VyZV9hc2NpaT1GYWxzZSkKICAgIGV4Y2VwdCBFeGNlcHRpb24gYXMgZToKICAgICAgICByZXR1cm4gX2hhbmRsZV9lcnJvcihlKQoKCiMg4pSA4pSA4pSAIDguIExMRU5BUiBDT01QQVJBVElWT1MgKFYyIOKAlCBjb24gc29wb3J0ZSBFRVJSKSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmNsYXNzIEZpbGxDb21wYXJhdGl2ZXNJbnB1dChCYXNlTW9kZWwpOgogICAgbW9kZWxfY29uZmlnID0gQ29uZmlnRGljdChzdHJfc3RyaXBfd2hpdGVzcGFjZT1UcnVlKQogICAgc3ByZWFkc2hlZXRfaWQ6ICAgICAgICAgIHN0ciAgICAgICA9IEZpZWxkKC4uLikKICAgIGRyeV9ydW46ICAgICAgICAgICAgICAgICBib29sICAgICAgPSBGaWVsZChkZWZhdWx0PVRydWUpCiAgICBzaGVldF9vZmZzZXQ6ICAgICAgICAgICAgaW50ICAgICAgID0gRmllbGQoZGVmYXVsdD0wLCBnZT0wKQogICAgbWF4X3NoZWV0czogICAgICAgICAgICAgIGludCAgICAgICA9IEZpZWxkKGRlZmF1bHQ9MjAsIGdlPTEsIGxlPTEwMCkKICAgIGV4Y2x1ZGVfc2hlZXRzOiAgICAgICAgICBsaXN0W3N0cl0gPSBGaWVsZChkZWZhdWx0X2ZhY3Rvcnk9bGlzdCkKICAgIGluY2x1ZGVfc2hlZXRzOiAgICAgICAgICBsaXN0W3N0cl0gPSBGaWVsZChkZWZhdWx0X2ZhY3Rvcnk9bGlzdCkKICAgIGFwcGx5X2RlZmF1bHRfZXhjbHVkZXM6ICBib29sICAgICAgPSBGaWVsZChkZWZhdWx0PVRydWUpCiAgICBtYXhfZWplbXBsb3M6ICAgICAgICAgICAgaW50ICAgICAgID0gRmllbGQoZGVmYXVsdD0zLCBnZT0xLCBsZT0xMDAwKQogICAgZGV0YWxsZV9maWxhczogICAgICAgICAgIGJvb2wgICAgICA9IEZpZWxkKGRlZmF1bHQ9RmFsc2UpCgoKQG1jcC50b29sKAogICAgbmFtZT0id29ya2l2YV9maWxsX2NvbXBhcmF0aXZlcyIsCiAgICBhbm5vdGF0aW9ucz17InJlYWRPbmx5SGludCI6IEZhbHNlLCAiZGVzdHJ1Y3RpdmVIaW50IjogRmFsc2UsCiAgICAgICAgICAgICAgICAgImlkZW1wb3RlbnRIaW50IjogVHJ1ZSwgIm9wZW5Xb3JsZEhpbnQiOiBUcnVlfQopCmFzeW5jIGRlZiB3b3JraXZhX2ZpbGxfY29tcGFyYXRpdmVzKHBhcmFtczogRmlsbENvbXBhcmF0aXZlc0lucHV0KSAtPiBzdHI6CiAgICAiIiIKICAgIExsZW5hIGNvbHVtbmFzIGNvbXBhcmF0aXZhcyBkZSB1biBhcmNoaXZvIEJhc2UgTm90YXMuCgogICAgQ0FNQklPUyB2cyB2ZXJzacOzbiBvcmlnaW5hbDoKICAgIC0gRGV0ZWN0YSB5IHByb2Nlc2EgY29sdW1uYXMgRUVSUiAocHJpb3JfZWVycl9lbmQpIGFkZW3DoXMgZGUgYmFsYW5jZSAocHJpb3JfZW5kKS4KICAgIC0gTGEgcmVzdHJpY2Npw7NuIGRlIG1lcyAwMyBhcGxpY2Egc29sbyBhIGNvbHVtbmFzIGRlIEJBTEFOQ0U7IGxhcyBjb2x1bW5hcwogICAgICBFRVJSIHNlIGVzY3JpYmVuIGVuIGN1YWxxdWllciBtZXMuCiAgICAtIFJlcG9ydGEgc291cmNlX2VlcnIgYWRlbcOhcyBkZSBzb3VyY2VfYmFsYW5jZS4KICAgICIiIgogICAgU0tJUF9TSEVFVFMgPSB7CiAgICAgICAgIkNQIiwgIkJhc2VzIiwgIlF1ZXJ5IEJQQyIsICJRdWVyeSBIQU5BIEFGIiwgIlJlcG9ydGUgZW4gJCIsCiAgICAgICAgIlF1ZXJ5IC0gSEFOQSAtIERldWRvcmVzIiwgIkEuLSBBY3Rpdm9zIFBQVCIsCiAgICAgICAgIkIuLSBQYXRyaW1vbmlvIHkgUGFzaXZvcyBQUFQiLCAiQy4tIEVzdGFkbyBkZSByZXN1bHRhZG8gcG9yIGZ1bmNpw7NuIFBQVCIsCiAgICAgICAgIkUxIFJlcyBBY3VtdWxhZG8iLCAiRjEgQ3VhZHJhamUgSG9qYSBBLi0gU2FsZG8gSW5pY2lhbCBkZSBDYWphIiwKICAgICAgICAiMjYuLSIsICAjIFRyYW5zYWNjaW9uZXMgY29uIHJlbGFjaW9uYWRhcyDigJQgZXN0cnVjdHVyYSBlc3BlY2lhbCwgbGxlbmFkbyBtYW51YWwKICAgIH0KICAgIEFVWF9TS0lQX1NIRUVUUyA9IHsKICAgICAgICAiUXVlcnkgSEFOQSIsICJSZXBvcnRlIGNvbnNvbGlkYWRvIGVuICQiLCAiUGxhbnRpbGxhIGNvbnNvbGlkYWNpw7NuIiwKICAgICAgICAiVlAiLCAiU29jaWVkYWRlcyIsICJQYXJ0aWNpcGFjacOzbiBhY2Npb25hcmlhIiwgIkNvbnZlcnNpb25lcyBtb25lZGFzIiwKICAgICAgICAiVHJhZHVjY2nDs24gTm90YXMiLCAiUmVsYWNpb25hZGFzIiwgImRldGFsbGUgZWZlIHR4IEdOLUdMIiwKICAgIH0KICAgIFNPQ0lFREFEX1JFID0gcmUuY29tcGlsZShyIihDR0VNfEVkZWxtYWd8RWRlbGFtZylccyokIiwgcmUuSUdOT1JFQ0FTRSkKCiAgICB0cnk6CiAgICAgICAgIyAxLiBMZWVyIGhvamFzIGRlbCBkZXN0aW5vCiAgICAgICAgdGd0X3NoZWV0cyA9IGF3YWl0IF9nZXRfc2hlZXRzKHBhcmFtcy5zcHJlYWRzaGVldF9pZCkKICAgICAgICBpZiAiQmFzZXMiIG5vdCBpbiB0Z3Rfc2hlZXRzOgogICAgICAgICAgICByZXR1cm4gIkVycm9yOiBFbCBhcmNoaXZvIG5vIHRpZW5lIGhvamEgJ0Jhc2VzJy4iCgogICAgICAgICMgMi4gTGVlciBob2phIEJhc2VzCiAgICAgICAgYmFzZXNfY2VsbHMgPSBhd2FpdCBfcmVhZF9zaGVldF9jZWxscyhwYXJhbXMuc3ByZWFkc2hlZXRfaWQsIHRndF9zaGVldHNbIkJhc2VzIl0pCiAgICAgICAgYmFzZXM6IGRpY3Rbc3RyLCBzdHJdID0ge30KICAgICAgICBsYWJlbF9tYXAgPSB7CiAgICAgICAgICAgICJlc3RhZG9zIGZpbmFuY2llcm9zIjogICAgICAgICAgICAoImN1cnJlbnRfZW5kIiwgICAgICAgICAicHJpb3JfZW5kIiksCiAgICAgICAgICAgICJlc3RhZG8gZGUgcmVzdWx0YWRvcyAtIGluaWNpYWwiOiAoImVlcnJfc3RhcnQiLCAgICAgICAgICAicHJpb3JfZWVycl9zdGFydCIpLAogICAgICAgICAgICAiZXN0YWRvIGRlIHJlc3VsdGFkb3MgLSBmaW5hbCI6ICAgKCJlZXJyX2VuZCIsICAgICAgICAgICAgInByaW9yX2VlcnJfZW5kIiksCiAgICAgICAgICAgICJlc3RhZG8gZGUgcmVzdWx0YWRvcyAtIHF1YXJ0ZXJzIjooInF1YXJ0ZXJfc3RhcnQiLCAgICAgICAicHJpb3JfcXVhcnRlcl9zdGFydCIpLAogICAgICAgICAgICAiZXN0YWRvcyBmaW5hbmNpZXJvcyBhbnRlcmlvcmVzIjogKCJwcmV2X3BlcmlvZF9lbmQiLCAgICAgInByaW9yX3ByZXZfcGVyaW9kX2VuZCIpLAogICAgICAgIH0KICAgICAgICBmb3Igcm93IGluIGJhc2VzX2NlbGxzOgogICAgICAgICAgICBsYWJlbCA9IHN0cihfY3Yocm93WzFdKSBvciAiIikuc3RyaXAoKS5sb3dlcigpIGlmIGxlbihyb3cpID4gMSBlbHNlICIiCiAgICAgICAgICAgIGtleXMgID0gbGFiZWxfbWFwLmdldChsYWJlbCkKICAgICAgICAgICAgaWYgbm90IGtleXM6CiAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICBmb3IgY29sX2lkeCwga2V5IGluIFsoMywga2V5c1swXSksICg1LCBrZXlzWzFdKV06CiAgICAgICAgICAgICAgICBjdiA9IF9jdihyb3dbY29sX2lkeF0pIGlmIGNvbF9pZHggPCBsZW4ocm93KSBlbHNlIE5vbmUKICAgICAgICAgICAgICAgIGlmIGN2OgogICAgICAgICAgICAgICAgICAgIGJhc2VzW2tleV0gPSBzdHIoY3YpCgogICAgICAgIGN1cnJfZW5kICA9IGJhc2VzLmdldCgiY3VycmVudF9lbmQiLCAiPyIpCiAgICAgICAgcHJpb3JfZW5kID0gYmFzZXMuZ2V0KCJwcmlvcl9lbmQiLCAiPyIpCgogICAgICAgIHJlcG9ydDogZGljdFtzdHIsIEFueV0gPSB7CiAgICAgICAgICAgICJzcHJlYWRzaGVldF9pZCI6ICAgcGFyYW1zLnNwcmVhZHNoZWV0X2lkLAogICAgICAgICAgICAiZHJ5X3J1biI6ICAgICAgICAgIHBhcmFtcy5kcnlfcnVuLAogICAgICAgICAgICAiY3VycmVudF9lbmQiOiAgICAgIGN1cnJfZW5kLAogICAgICAgICAgICAicHJpb3JfZW5kIjogICAgICAgIHByaW9yX2VuZCwKICAgICAgICAgICAgImJhc2VzIjogICAgICAgICAgICBiYXNlcywKICAgICAgICAgICAgInNoZWV0c19wcm9jZXNzZWQiOiBbXSwKICAgICAgICAgICAgInNoZWV0c19za2lwcGVkIjogICBbXSwKICAgICAgICAgICAgInNoZWV0c19mYWlsZWQiOiAgICBbXSwKICAgICAgICAgICAgInRvdGFsX2NvbHNfd3JpdHRlbiI6IDAsCiAgICAgICAgICAgICJ0b3RhbF9jb2xzX2ZhaWxlZCI6ICAwLAogICAgICAgIH0KCiAgICAgICAgIyAzLiBCdXNjYXIgYXJjaGl2b3MgZnVlbnRlCiAgICAgICAgYWxsX2ZpbGVzICA9IGF3YWl0IF9sb2FkX2FsbF9maWxlcygpCiAgICAgICAgaWRfdG9fbmFtZSA9IHt2OiBrIGZvciBrLCB2IGluIGFsbF9maWxlcy5pdGVtcygpfQogICAgICAgIHRhcmdldF9uYW1lID0gaWRfdG9fbmFtZS5nZXQocGFyYW1zLnNwcmVhZHNoZWV0X2lkLCAiIikKCiAgICAgICAgbSA9IHJlLm1hdGNoKHIiKFwoKD86Q0hOfExDKVwpXHMqKT8oRVxkKylfKElORHxDT05TTylfKFxkezJ9KVstX10oXGR7NH0pXyguKikiLAogICAgICAgICAgICAgICAgICAgICB0YXJnZXRfbmFtZSkKICAgICAgICBpZiBub3QgbToKICAgICAgICAgICAgcmVwb3J0WyJ3YXJuaW5nIl0gPSAoCiAgICAgICAgICAgICAgICBmIk5vbWJyZSAne3RhcmdldF9uYW1lfScgbm8gc2lndWUgZWwgcGF0csOzbiBlc3BlcmFkby4iCiAgICAgICAgICAgICkKICAgICAgICAgICAgcmV0dXJuIGpzb24uZHVtcHMocmVwb3J0LCBpbmRlbnQ9MiwgZW5zdXJlX2FzY2lpPUZhbHNlKQoKICAgICAgICBwcmVmaXgsIGNvZGUsIHRpcG8sIG1tLCB5eXl5LCBzdWZmaXggPSBtLmdyb3VwcygpCiAgICAgICAgcHJlZml4ID0gcHJlZml4IG9yICIiCgogICAgICAgIGRlZiBfZGF0ZV9wYXJ0cyhkOiBzdHIpIC0+IHR1cGxlW3N0ciwgc3RyXToKICAgICAgICAgICAgcGFydHMgPSBzdHIoZCkuc3BsaXQoIi0iKQogICAgICAgICAgICByZXR1cm4gKHBhcnRzWzFdLCBwYXJ0c1swXSkgaWYgbGVuKHBhcnRzKSA+PSAyIGVsc2UgKCIiLCAiIikKCiAgICAgICAgIyDDjW5kaWNlIGRlIGFsbF9maWxlcyBub3JtYWxpemFkbyAoZXNwYWNpb3MgbcO6bHRpcGxlcyDihpIgdW5vKQogICAgICAgIF9hbGxfZmlsZXNfbm9ybTogZGljdFtzdHIsIHN0cl0gPSB7CiAgICAgICAgICAgIHJlLnN1YihyIlxzKyIsICIgIiwgayk6IHYgZm9yIGssIHYgaW4gYWxsX2ZpbGVzLml0ZW1zKCkKICAgICAgICB9CgogICAgICAgIGRlZiBfZmluZF9maWxlKG5hbWU6IHN0cikgLT4gc3RyIHwgTm9uZToKICAgICAgICAgICAgIiIiQnVzY2EgZW4gYWxsX2ZpbGVzIG5vcm1hbGl6YW5kbyBlc3BhY2lvcyBtw7psdGlwbGVzLiIiIgogICAgICAgICAgICBub3JtID0gcmUuc3ViKHIiXHMrIiwgIiAiLCBuYW1lKQogICAgICAgICAgICByZXR1cm4gX2FsbF9maWxlc19ub3JtLmdldChub3JtKQoKICAgICAgICAjIEZ1ZW50ZSBCQUxBTkNFIChwcmlvcl9lbmQgPSBkaWMgYcOxbyBhbnRlcmlvcikKICAgICAgICBzcmNfYmFsYW5jZV9pZDogc3RyIHwgTm9uZSA9IE5vbmUKICAgICAgICBpZiBiYXNlcy5nZXQoInByaW9yX2VuZCIpOgogICAgICAgICAgICBtbV9iLCB5eV9iID0gX2RhdGVfcGFydHMoYmFzZXNbInByaW9yX2VuZCJdKQogICAgICAgICAgICBmb3Igc2VwIGluIFsiLSIsICJfIl06CiAgICAgICAgICAgICAgICBuYW1lID0gZiJ7cHJlZml4fXtjb2RlfV97dGlwb31fe21tX2J9e3NlcH17eXlfYn1fe3N1ZmZpeH0iCiAgICAgICAgICAgICAgICBmaWQgID0gX2ZpbmRfZmlsZShuYW1lKQogICAgICAgICAgICAgICAgaWYgZmlkOgogICAgICAgICAgICAgICAgICAgIHNyY19iYWxhbmNlX2lkID0gZmlkCiAgICAgICAgICAgICAgICAgICAgcmVwb3J0WyJzb3VyY2VfYmFsYW5jZSJdID0gbmFtZQogICAgICAgICAgICAgICAgICAgIGJyZWFrCgogICAgICAgIGlmIG5vdCBzcmNfYmFsYW5jZV9pZDoKICAgICAgICAgICAgcmVwb3J0WyJ3YXJuaW5nIl0gPSAiTm8gc2UgZW5jb250csOzIGVsIGFyY2hpdm8gZnVlbnRlIGRlIGJhbGFuY2UgY29tcGFyYXRpdm8uIgogICAgICAgICAgICByZXR1cm4ganNvbi5kdW1wcyhyZXBvcnQsIGluZGVudD0yLCBlbnN1cmVfYXNjaWk9RmFsc2UpCgogICAgICAgICMgRnVlbnRlIEVFUlIvUVVBUlRFUiAocHJpb3JfZWVycl9lbmQgPSBtaXNtbyBwZXLDrW9kbyBhw7FvIGFudGVyaW9yLCBlai4gMDktMjAyNSkKICAgICAgICBzcmNfZWVycl9pZDogc3RyIHwgTm9uZSA9IE5vbmUKICAgICAgICBpZiBiYXNlcy5nZXQoInByaW9yX2VlcnJfZW5kIik6CiAgICAgICAgICAgIG1tX2UsIHl5X2UgPSBfZGF0ZV9wYXJ0cyhiYXNlc1sicHJpb3JfZWVycl9lbmQiXSkKICAgICAgICAgICAgZm9yIHNlcCBpbiBbIi0iLCAiXyJdOgogICAgICAgICAgICAgICAgbmFtZSA9IGYie3ByZWZpeH17Y29kZX1fe3RpcG99X3ttbV9lfXtzZXB9e3l5X2V9X3tzdWZmaXh9IgogICAgICAgICAgICAgICAgZmlkICA9IF9maW5kX2ZpbGUobmFtZSkKICAgICAgICAgICAgICAgIGlmIGZpZDoKICAgICAgICAgICAgICAgICAgICBzcmNfZWVycl9pZCA9IGZpZAogICAgICAgICAgICAgICAgICAgIHJlcG9ydFsic291cmNlX2VlcnIiXSA9IG5hbWUKICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgIGlmIG5vdCBzcmNfZWVycl9pZDoKICAgICAgICAgICAgcmVwb3J0WyJzb3VyY2VfZWVyciJdID0gIk5vIGVuY29udHJhZG8iCgogICAgICAgICMgRnVlbnRlIFBFUsONT0RPIEFOVEVSSU9SIGNvbXBhcmF0aXZvIChwcmlvcl9wcmV2X3BlcmlvZF9lbmQgPSBlai4gMDYtMjAyNSBwYXJhIFEzKQogICAgICAgIHNyY19wcmV2X2lkOiBzdHIgfCBOb25lID0gTm9uZQogICAgICAgIGlmIGJhc2VzLmdldCgicHJpb3JfcHJldl9wZXJpb2RfZW5kIik6CiAgICAgICAgICAgIG1tX3AsIHl5X3AgPSBfZGF0ZV9wYXJ0cyhiYXNlc1sicHJpb3JfcHJldl9wZXJpb2RfZW5kIl0pCiAgICAgICAgICAgIGZvciBzZXAgaW4gWyItIiwgIl8iXToKICAgICAgICAgICAgICAgIG5hbWUgPSBmIntwcmVmaXh9e2NvZGV9X3t0aXBvfV97bW1fcH17c2VwfXt5eV9wfV97c3VmZml4fSIKICAgICAgICAgICAgICAgIGZpZCAgPSBfZmluZF9maWxlKG5hbWUpCiAgICAgICAgICAgICAgICBpZiBmaWQ6CiAgICAgICAgICAgICAgICAgICAgc3JjX3ByZXZfaWQgPSBmaWQKICAgICAgICAgICAgICAgICAgICByZXBvcnRbInNvdXJjZV9wcmV2X3BlcmlvZCJdID0gbmFtZQogICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgaWYgbm90IHNyY19wcmV2X2lkOgogICAgICAgICAgICByZXBvcnRbInNvdXJjZV9wcmV2X3BlcmlvZCJdID0gIk5vIGVuY29udHJhZG8iCgogICAgICAgICMgRnVlbnRlIFBFUsONT0RPIEFOVEVSSU9SIGFjdHVhbCAocHJldl9wZXJpb2RfZW5kID0gZWouIDA2LTIwMjYgcGFyYSBRMykKICAgICAgICBzcmNfY3Vycl9wcmV2X2lkOiBzdHIgfCBOb25lID0gTm9uZQogICAgICAgIGlmIGJhc2VzLmdldCgicHJldl9wZXJpb2RfZW5kIik6CiAgICAgICAgICAgIG1tX2NwLCB5eV9jcCA9IF9kYXRlX3BhcnRzKGJhc2VzWyJwcmV2X3BlcmlvZF9lbmQiXSkKICAgICAgICAgICAgZm9yIHNlcCBpbiBbIi0iLCAiXyJdOgogICAgICAgICAgICAgICAgbmFtZSA9IGYie3ByZWZpeH17Y29kZX1fe3RpcG99X3ttbV9jcH17c2VwfXt5eV9jcH1fe3N1ZmZpeH0iCiAgICAgICAgICAgICAgICBmaWQgID0gX2ZpbmRfZmlsZShuYW1lKQogICAgICAgICAgICAgICAgaWYgZmlkOgogICAgICAgICAgICAgICAgICAgIHNyY19jdXJyX3ByZXZfaWQgPSBmaWQKICAgICAgICAgICAgICAgICAgICByZXBvcnRbInNvdXJjZV9jdXJyX3ByZXYiXSA9IG5hbWUKICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgIGlmIG5vdCBzcmNfY3Vycl9wcmV2X2lkOgogICAgICAgICAgICByZXBvcnRbInNvdXJjZV9jdXJyX3ByZXYiXSA9ICJObyBlbmNvbnRyYWRvIgoKICAgICAgICBzcmNfc2hlZXRzX2JhbCAgICAgICA9IGF3YWl0IF9nZXRfc2hlZXRzKHNyY19iYWxhbmNlX2lkKQogICAgICAgIHNyY19zaGVldHNfZWVyciAgICAgID0gYXdhaXQgX2dldF9zaGVldHMoc3JjX2VlcnJfaWQpICAgICAgIGlmIHNyY19lZXJyX2lkICAgICAgIGVsc2Uge30KICAgICAgICBzcmNfc2hlZXRzX3ByZXYgICAgICA9IGF3YWl0IF9nZXRfc2hlZXRzKHNyY19wcmV2X2lkKSAgICAgICBpZiBzcmNfcHJldl9pZCAgICAgICBlbHNlIHt9CiAgICAgICAgc3JjX3NoZWV0c19jdXJyX3ByZXYgPSBhd2FpdCBfZ2V0X3NoZWV0cyhzcmNfY3Vycl9wcmV2X2lkKSAgaWYgc3JjX2N1cnJfcHJldl9pZCAgZWxzZSB7fQoKICAgICAgICAjIDQuIENhbmRpZGF0YXMKICAgICAgICBleHRyYV9leGNsdWRlcyAgPSBzZXQocGFyYW1zLmV4Y2x1ZGVfc2hlZXRzKQogICAgICAgIGluY2x1ZGVfbG93ZXIgICA9IFtzLmxvd2VyKCkgZm9yIHMgaW4gcGFyYW1zLmluY2x1ZGVfc2hlZXRzXSBpZiBwYXJhbXMuaW5jbHVkZV9zaGVldHMgZWxzZSBOb25lCiAgICAgICAgY2FuZGlkYXRlczogbGlzdFtzdHJdID0gW10KICAgICAgICBza2lwcGVkX3NvY2llZGFkID0gMAogICAgICAgIGZvciBzbmFtZSBpbiB0Z3Rfc2hlZXRzOgogICAgICAgICAgICBpZiBpbmNsdWRlX2xvd2VyIGlzIG5vdCBOb25lIGFuZCBub3QgYW55KGt3IGluIHNuYW1lLmxvd2VyKCkgZm9yIGt3IGluIGluY2x1ZGVfbG93ZXIpOgogICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgaWYgc25hbWUgaW4gU0tJUF9TSEVFVFMgb3IgYW55KHNuYW1lLnN0YXJ0c3dpdGgocCkgZm9yIHAgaW4gU0tJUF9TSEVFVFMpIG9yIHNuYW1lIGluIGV4dHJhX2V4Y2x1ZGVzOgogICAgICAgICAgICAgICAgaWYgcGFyYW1zLnNoZWV0X29mZnNldCA9PSAwOgogICAgICAgICAgICAgICAgICAgIHJlcG9ydFsic2hlZXRzX3NraXBwZWQiXS5hcHBlbmQoc25hbWUpCiAgICAgICAgICAgIGVsaWYgcGFyYW1zLmFwcGx5X2RlZmF1bHRfZXhjbHVkZXMgYW5kIHNuYW1lIGluIEFVWF9TS0lQX1NIRUVUUzoKICAgICAgICAgICAgICAgIGlmIHBhcmFtcy5zaGVldF9vZmZzZXQgPT0gMDoKICAgICAgICAgICAgICAgICAgICByZXBvcnRbInNoZWV0c19za2lwcGVkIl0uYXBwZW5kKGYie3NuYW1lfSAoYXV4aWxpYXIpIikKICAgICAgICAgICAgZWxpZiBwYXJhbXMuYXBwbHlfZGVmYXVsdF9leGNsdWRlcyBhbmQgU09DSUVEQURfUkUuc2VhcmNoKHNuYW1lKToKICAgICAgICAgICAgICAgIHNraXBwZWRfc29jaWVkYWQgKz0gMQogICAgICAgICAgICBlbGlmIHNuYW1lIG5vdCBpbiBzcmNfc2hlZXRzX2JhbCBhbmQgc25hbWUgbm90IGluIHNyY19zaGVldHNfZWVyciBhbmQgc25hbWUgbm90IGluIHNyY19zaGVldHNfcHJldiBhbmQgc25hbWUgbm90IGluIHNyY19zaGVldHNfY3Vycl9wcmV2OgogICAgICAgICAgICAgICAgaWYgcGFyYW1zLnNoZWV0X29mZnNldCA9PSAwOgogICAgICAgICAgICAgICAgICAgIHJlcG9ydFsic2hlZXRzX3NraXBwZWQiXS5hcHBlbmQoZiJ7c25hbWV9IChubyBlbiBmdWVudGUpIikKICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgIGNhbmRpZGF0ZXMuYXBwZW5kKHNuYW1lKQogICAgICAgIGlmIHBhcmFtcy5hcHBseV9kZWZhdWx0X2V4Y2x1ZGVzOgogICAgICAgICAgICByZXBvcnRbInNraXBwZWRfZGVzZ2xvc2Vfc29jaWVkYWQiXSA9IHNraXBwZWRfc29jaWVkYWQKCiAgICAgICAgYmF0Y2ggICAgICA9IGNhbmRpZGF0ZXNbcGFyYW1zLnNoZWV0X29mZnNldDogcGFyYW1zLnNoZWV0X29mZnNldCArIHBhcmFtcy5tYXhfc2hlZXRzXQogICAgICAgIG5leHRfb2Zmc2V0ID0gcGFyYW1zLnNoZWV0X29mZnNldCArIGxlbihiYXRjaCkKICAgICAgICByZXBvcnRbInRvdGFsX2NhbmRpZGF0ZV9zaGVldHMiXSA9IGxlbihjYW5kaWRhdGVzKQogICAgICAgIHJlcG9ydFsic2hlZXRfb2Zmc2V0Il0gICAgICAgICAgID0gcGFyYW1zLnNoZWV0X29mZnNldAogICAgICAgIHJlcG9ydFsiYmF0Y2hfc2l6ZSJdICAgICAgICAgICAgID0gbGVuKGJhdGNoKQogICAgICAgIHJlcG9ydFsiaGFzX21vcmUiXSAgICAgICAgICAgICAgID0gbmV4dF9vZmZzZXQgPCBsZW4oY2FuZGlkYXRlcykKICAgICAgICBpZiByZXBvcnRbImhhc19tb3JlIl06CiAgICAgICAgICAgIHJlcG9ydFsibmV4dF9vZmZzZXQiXSA9IG5leHRfb2Zmc2V0CgogICAgICAgICMgNS4gTGVlciBjZWxkYXMgZGVsIGxvdGUgZW4gcGFyYWxlbG8KICAgICAgICBzZW0gPSBhc3luY2lvLlNlbWFwaG9yZSg2KQoKICAgICAgICBhc3luYyBkZWYgX3JlYWRfbGltKHNzX2lkOiBzdHIsIHNpZDogc3RyKSAtPiBsaXN0W2xpc3RdOgogICAgICAgICAgICBhc3luYyB3aXRoIHNlbToKICAgICAgICAgICAgICAgIHJldHVybiBhd2FpdCBfcmVhZF9zaGVldF9jZWxscyhzc19pZCwgc2lkKQoKICAgICAgICB0Z3RfY2VsbHNfYnlfbmFtZSA9IGRpY3QoemlwKAogICAgICAgICAgICBiYXRjaCwKICAgICAgICAgICAgYXdhaXQgYXN5bmNpby5nYXRoZXIoCiAgICAgICAgICAgICAgICAqKF9yZWFkX2xpbShwYXJhbXMuc3ByZWFkc2hlZXRfaWQsIHRndF9zaGVldHNbc10pIGZvciBzIGluIGJhdGNoKQogICAgICAgICAgICApLAogICAgICAgICkpCgogICAgICAgICMgNi4gRGV0ZWN0YXIgY29sdW1uYXMgY29tcGFyYXRpdmFzIHBvciBmZWNoYSBlbiBlbmNhYmV6YWRvLgogICAgICAgICMgICAgVGlwb3MgeSBrZXl3b3JkcyBkZSBkZXRlY2Npw7NuIChlbiBvcmRlbiBkZSBwcmlvcmlkYWQgcGFyYSBldml0YXIgYW1iaWfDvGVkYWRlcyk6CiAgICAgICAgIyAgICAgICJxdWFydGVyIiAgICDihpIgcHJpb3JfcXVhcnRlcl9zdGFydCAgKGVqLiAyMDI1LTA3LTAxLCDDum5pY2EgcGFyYSBlbCBxdWFydGVyKQogICAgICAgICMgICAgICAiZWVyciIgICAgICAg4oaSIHByaW9yX2VlcnJfZW5kICAgICAgIChlai4gMjAyNS0wOS0zMCwgYWN1bXVsYWRvIGFudWFsKQogICAgICAgICMgICAgICAicHJldl9wZXJpb2Qi4oaSIHByaW9yX3ByZXZfcGVyaW9kX2VuZCAoZWouIDIwMjUtMDYtMzAsIHNlbWVzdHJlIGFudGVyaW9yKQogICAgICAgICMgICAgICAiYmFsIiAgICAgICAg4oaSIHByaW9yX2VuZCAgICAgICAgICAgIChlai4gMjAyNS0xMi0zMSwgYmFsYW5jZSkKICAgICAgICAjCiAgICAgICAgIyAgICBQYXJhIGVuY29udHJhciBsYSBjb2x1bW5hIGZ1ZW50ZSBzZSBidXNjYSBlbiBlbCBhcmNoaXZvIGZ1ZW50ZSBsYSBjb2x1bW5hCiAgICAgICAgIyAgICBxdWUgY29udGVuZ2EgbGEga2V5d29yZCBjYXJhY3RlcsOtc3RpY2EgZGUgY2FkYSB0aXBvIChkYXRlLWRyaXZlbiwgc2luIG9mZnNldCBmaWpvKS4KICAgICAgICAjICAgIExhIGtleXdvcmQgZGUgYsO6c3F1ZWRhIGVuIGVsIGZ1ZW50ZToKICAgICAgICAjICAgICAgInF1YXJ0ZXIiICAgIOKGkiBwcmlvcl9xdWFydGVyX3N0YXJ0ICAoY29sIGRlbCBxdWFydGVyIGVuIGZ1ZW50ZSAwOS1hYWFhKQogICAgICAgICMgICAgICAiZWVyciIgICAgICAg4oaSIHByaW9yX2VlcnJfc3RhcnQgICAgIChpbmljaW8gRUVSUiwgZGlzdGluZ3VlIGRlIHF1YXJ0ZXIpCiAgICAgICAgIyAgICAgICJwcmV2X3BlcmlvZCLihpIgcHJpb3JfcHJldl9wZXJpb2RfZW5kIChjb2wgYWN0dWFsIGVuIGZ1ZW50ZSAwNi1hYWFhKQogICAgICAgICMgICAgICAiYmFsIiAgICAgICAg4oaSIHByaW9yX2VuZCAgICAgICAgICAgIChjb2wgYWN0dWFsIGVuIGZ1ZW50ZSAxMi1hYWFhKQoKICAgICAgICBrd19iYWwgICAgICAgPSBzdHIoYmFzZXMuZ2V0KCJwcmlvcl9lbmQiLCAgICAgICAgICAgICAiIikpLmxvd2VyKCkKICAgICAgICBrd19lZXJyICAgICAgPSBzdHIoYmFzZXMuZ2V0KCJwcmlvcl9lZXJyX2VuZCIsICAgICAgICAiIikpLmxvd2VyKCkKICAgICAgICBrd19xdWFydGVyICAgPSBzdHIoYmFzZXMuZ2V0KCJwcmlvcl9xdWFydGVyX3N0YXJ0IiwgICAiIikpLmxvd2VyKCkKICAgICAgICBrd19wcmV2ICAgICAgPSBzdHIoYmFzZXMuZ2V0KCJwcmlvcl9wcmV2X3BlcmlvZF9lbmQiLCAiIikpLmxvd2VyKCkKICAgICAgICBrd19jdXJyX3ByZXYgPSBzdHIoYmFzZXMuZ2V0KCJwcmV2X3BlcmlvZF9lbmQiLCAgICAgICAiIikpLmxvd2VyKCkKICAgICAgICAjIFBhcmEgYnVzY2FyIGVuIGZ1ZW50ZTogdXNhciBzdGFydCBkZWwgRUVSUiAoZGlzdGluZ3VlIEVFUlIgdnMgcXVhcnRlcikKICAgICAgICBrd19lZXJyX3NyYyA9IHN0cihiYXNlcy5nZXQoInByaW9yX2VlcnJfc3RhcnQiLCAiIikpLmxvd2VyKCkgb3Iga3dfZWVycgoKICAgICAgICBkZWYgX3llYXJfc3RhcnQoZGF0ZV9zdHI6IHN0cikgLT4gc3RyOgogICAgICAgICAgICAiIiInMjAyNi0wNi0zMCcg4oaSICcyMDI2LTAxLTAxJyAgKGluaWNpbyBkZSBhw7FvIHBhcmEgZmlsdHJhciBjb2x1bW5hIFlURCkiIiIKICAgICAgICAgICAgcmV0dXJuIChkYXRlX3N0cls6NF0gKyAiLTAxLTAxIikgaWYgZGF0ZV9zdHIgYW5kIGxlbihkYXRlX3N0cikgPj0gNCBlbHNlIGRhdGVfc3RyCgogICAgICAgICMgUGFyYSBjdXJyX3ByZXYgeSBwcmV2X3BlcmlvZCBlbiBsYSBGVUVOVEUsIGJ1c2NhciBwb3IgZWwgaW5pY2lvIGRlIGHDsW8gKCdZWVlZLTAxLTAxJykKICAgICAgICAjIGVuIGx1Z2FyIGRlbCBmaW4gZGVsIHBlcsOtb2RvICgnWVlZWS0wNi0zMCcpLiBBc8OtIHNlIGRpc3Rpbmd1ZSBsYSBjb2x1bW5hIGFjdW11bGFkYSBZVEQKICAgICAgICAjICgiMDEtMDEtMjAyNi8zMC0wNi0yMDI2IikgZGUgbGEgdHJpbWVzdHJhbCAoIjAxLTA0LTIwMjYvMzAtMDYtMjAyNiIpLCBxdWUgZW4gZWwKICAgICAgICAjIGFyY2hpdm8gZnVlbnRlIGFtYmFzIHRlcm1pbmFuIGVuIGxhIG1pc21hIGZlY2hhIHBlcm8gc29sbyBsYSBZVEQgY29udGllbmUgJzAxLTAxJy4KICAgICAgICBrd19jdXJyX3ByZXZfc3JjID0gX3llYXJfc3RhcnQoa3dfY3Vycl9wcmV2KQogICAgICAgIGt3X3ByZXZfc3JjICAgICAgPSBfeWVhcl9zdGFydChrd19wcmV2KQoKICAgICAgICAjIE1hcGVvIHRpcG8g4oaSIChrZXl3b3JkIGRldGVjY2nDs24gZW4gZGVzdGlubywgYXJjaGl2byBmdWVudGUsIGtleXdvcmQgYsO6c3F1ZWRhIGVuIGZ1ZW50ZSkKICAgICAgICAjIE9yZGVuIGRlIHByaW9yaWRhZDogcXVhcnRlciBwcmltZXJvIChtw6FzIGVzcGVjw61maWNvKSwgbHVlZ28gZWVyciwgcHJldl9wZXJpb2QsIGJhbAogICAgICAgIFRZUEVfTUFQID0gWwogICAgICAgICAgICAoInF1YXJ0ZXIiLCAgICAga3dfcXVhcnRlciwgICBzcmNfZWVycl9pZCwgICAgICAgc3JjX3NoZWV0c19lZXJyLCAgICAgIGt3X3F1YXJ0ZXIpLAogICAgICAgICAgICAoImVlcnIiLCAgICAgICAga3dfZWVyciwgICAgICBzcmNfZWVycl9pZCwgICAgICAgc3JjX3NoZWV0c19lZXJyLCAgICAgIGt3X2VlcnJfc3JjKSwKICAgICAgICAgICAgKCJjdXJyX3ByZXYiLCAgIGt3X2N1cnJfcHJldiwgc3JjX2N1cnJfcHJldl9pZCwgIHNyY19zaGVldHNfY3Vycl9wcmV2LCBrd19jdXJyX3ByZXZfc3JjKSwKICAgICAgICAgICAgIyBiYWwgYW50ZXMgcXVlIHByZXZfcGVyaW9kOiBhbWJvcyB1c2FuICIyMDI1LTEyLTMxIiBjb21vIGtleXdvcmQ7CiAgICAgICAgICAgICMgc2kgcHJldl9wZXJpb2QgdmEgcHJpbWVybywgcmVjbGFtYSBsYSBjb2x1bW5hIERpYyB5IGJhbCBudW5jYSBzZSBwcm9jZXNhLgogICAgICAgICAgICAjIENvbiBiYWwgcHJpbWVybywgdG9tYSBsYSBjb2x1bW5hIHkgbGVlIGRlbCBwZXLDrW9kbyBhbnRlcmlvciAoUTEgcGFyYSBRMiwgZXRjLikuCiAgICAgICAgICAgICgiYmFsIiwgICAgICAgICBrd19iYWwsCiAgICAgICAgICAgICBzcmNfY3Vycl9wcmV2X2lkICBvciBzcmNfYmFsYW5jZV9pZCwKICAgICAgICAgICAgIHNyY19zaGVldHNfY3Vycl9wcmV2IGlmIHNyY19jdXJyX3ByZXZfaWQgZWxzZSBzcmNfc2hlZXRzX2JhbCwKICAgICAgICAgICAgIGt3X2JhbCksCiAgICAgICAgICAgICgicHJldl9wZXJpb2QiLCBrd19wcmV2LCAgICAgIHNyY19wcmV2X2lkLCAgICAgICBzcmNfc2hlZXRzX3ByZXYsICAgICAga3dfcHJldl9zcmMpLAogICAgICAgIF0KCiAgICAgICAgZGVmIF9maW5kX3NyY19jb2woc3JjX2NlbGxzOiBsaXN0W2xpc3RdLCBrdzogc3RyKSAtPiBpbnQgfCBOb25lOgogICAgICAgICAgICAiIiJCdXNjYSBlbiBsYXMgcHJpbWVyYXMgOCBmaWxhcyBsYSBwcmltZXJhIGNvbHVtbmEgY3V5byBoZWFkZXIgY29udGVuZ2Ega3cuIiIiCiAgICAgICAgICAgIGlmIG5vdCBrdzoKICAgICAgICAgICAgICAgIHJldHVybiBOb25lCiAgICAgICAgICAgIGZvciByb3cgaW4gc3JjX2NlbGxzWzo4XToKICAgICAgICAgICAgICAgIGZvciBqLCBjZWxsIGluIGVudW1lcmF0ZShyb3cpOgogICAgICAgICAgICAgICAgICAgIGlmIG5vdCBpc2luc3RhbmNlKGNlbGwsIGRpY3QpOgogICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgIGZvciB2YWxfa2V5IGluICgiY2FsY3VsYXRlZFZhbHVlIiwgInZhbHVlIik6CiAgICAgICAgICAgICAgICAgICAgICAgIHYgPSBzdHIoY2VsbC5nZXQodmFsX2tleSwgIiIpIG9yICIiKS5sb3dlcigpCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIGt3IGluIHY6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gagogICAgICAgICAgICByZXR1cm4gTm9uZQoKICAgICAgICBkZWYgX2ZpbmRfc3JjX2NvbF9udGgoc3JjX2NlbGxzOiBsaXN0W2xpc3RdLCBrdzogc3RyLCBuOiBpbnQpIC0+IGludCB8IE5vbmU6CiAgICAgICAgICAgICIiIkJ1c2NhIGxhIE4tw6lzaW1hIGNvbHVtbmEgKDAtYmFzZWQpIGN1eW8gaGVhZGVyIGNvbnRlbmdhIGt3IGVuIGxhcyBwcmltZXJhcyA4IGZpbGFzLiIiIgogICAgICAgICAgICBpZiBub3Qga3c6CiAgICAgICAgICAgICAgICByZXR1cm4gTm9uZQogICAgICAgICAgICBzZWVuX2NvbHM6IGxpc3RbaW50XSA9IFtdCiAgICAgICAgICAgIHNlZW5fc2V0OiBzZXRbaW50XSA9IHNldCgpCiAgICAgICAgICAgIGZvciByb3cgaW4gc3JjX2NlbGxzWzo4XToKICAgICAgICAgICAgICAgIGZvciBqLCBjZWxsIGluIGVudW1lcmF0ZShyb3cpOgogICAgICAgICAgICAgICAgICAgIGlmIGogaW4gc2Vlbl9zZXQgb3Igbm90IGlzaW5zdGFuY2UoY2VsbCwgZGljdCk6CiAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgZm9yIHZhbF9rZXkgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgdiA9IHN0cihjZWxsLmdldCh2YWxfa2V5LCAiIikgb3IgIiIpLmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgaWYga3cgaW4gdjoKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNlZW5fY29scy5hcHBlbmQoaikKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNlZW5fc2V0LmFkZChqKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgYnJlYWsKICAgICAgICAgICAgcmV0dXJuIHNlZW5fY29sc1tuXSBpZiBuIDwgbGVuKHNlZW5fY29scykgZWxzZSAoc2Vlbl9jb2xzWy0xXSBpZiBzZWVuX2NvbHMgZWxzZSBOb25lKQoKICAgICAgICBkZWYgX2ZpbmRfc2VnbWVudF9sYWJlbChhbGxfcm93czogbGlzdCwgY29sX2o6IGludCwgaGVhZGVyX3JvdzogaW50KSAtPiBzdHI6CiAgICAgICAgICAgICIiIgogICAgICAgICAgICBEZXRlY3RhIGVsIG5vbWJyZSBkZSBzZWdtZW50byBxdWUgInBvc2VlIiBsYSBjb2x1bW5hIGNvbF9qLgogICAgICAgICAgICBCdXNjYSBlbiBsYXMgZmlsYXMgYW50ZXJpb3JlcyBhbCBoZWFkZXIgZGUgZmVjaGEgKGhlYWRlcl9yb3cpCiAgICAgICAgICAgIGVzY2FuZWFuZG8gaGFjaWEgbGEgaXpxdWllcmRhIGRlc2RlIGNvbF9qIGhhc3RhIGVuY29udHJhciB1bmEKICAgICAgICAgICAgY2VsZGEgY29uIHRleHRvIG5vLXZhY8OtbyBxdWUgbm8gc2VhIHVuYSBmZWNoYSBuaSBNJC4KICAgICAgICAgICAgIiIiCiAgICAgICAgICAgIF9za2lwID0geyJtJCIsICIlIiwgIiJ9CiAgICAgICAgICAgIF9kYXRlX3JlID0gcmUuY29tcGlsZShyIlxkezR9LVxkezJ9LVxkezJ9fFxkezJ9LVxkezR9fFxkezR9L1xkezJ9L1xkezJ9IikKICAgICAgICAgICAgZm9yIHJpIGluIHJhbmdlKGhlYWRlcl9yb3cgLSAxLCAtMSwgLTEpOgogICAgICAgICAgICAgICAgcm93ID0gYWxsX3Jvd3NbcmldCiAgICAgICAgICAgICAgICBmb3IgamogaW4gcmFuZ2UoY29sX2osIC0xLCAtMSk6CiAgICAgICAgICAgICAgICAgICAgaWYgamogPj0gbGVuKHJvdyk6CiAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgY2VsbCA9IHJvd1tqal0KICAgICAgICAgICAgICAgICAgICBpZiBub3QgaXNpbnN0YW5jZShjZWxsLCBkaWN0KToKICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICBmb3IgdmsgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgcmF3ID0gc3RyKGNlbGwuZ2V0KHZrLCAiIikgb3IgIiIpLnN0cmlwKCkKICAgICAgICAgICAgICAgICAgICAgICAgbG8gID0gcmF3Lmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgIyAidmFsdWUiIGVzIGxhIGbDs3JtdWxhIGNydWRhIChlai4gIj0nQmFzZXMnIUYxNiIpOiBudW5jYQogICAgICAgICAgICAgICAgICAgICAgICAjIHNpcnZlIGNvbW8gbm9tYnJlIGRlIHNlZ21lbnRvLCBhdW5xdWUgY2FsY3VsYXRlZFZhbHVlCiAgICAgICAgICAgICAgICAgICAgICAgICMgZXN0w6kgdmFjw61vLiBVc2FybGEgcm9tcMOtYSBsYSBkZXRlY2Npw7NuIChjYcOtYSBhCiAgICAgICAgICAgICAgICAgICAgICAgICMgYnVzY2FyIHBvciBwb3NpY2nDs24geSBhZ2FycmFiYSBsYSBjb2x1bW5hIHZlY2luYSkuCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIHZrID09ICJ2YWx1ZSIgYW5kIGxvLnN0YXJ0c3dpdGgoIj0iKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIGxvIGluIF9za2lwIG9yIF9kYXRlX3JlLnNlYXJjaChsbyk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICAjIE5vbWJyZXMgZGUgc2VnbWVudG8gcmVhbGVzIHNvbiBjb3J0b3MgKHNvY2llZGFkLAogICAgICAgICAgICAgICAgICAgICAgICAjIGNhdGVnb3LDrWE6ICJQYXRlbnRlcywgbWFyY2FzIHJlZ2lzdHJhZGFzIHkgb3Ryb3MKICAgICAgICAgICAgICAgICAgICAgICAgIyBkZXJlY2hvcyIgfjcgcGFsYWJyYXMpLiBMYXMgZGVzY3JpcGNpb25lcyBvZmljaWFsZXMKICAgICAgICAgICAgICAgICAgICAgICAgIyBkZSBub3RhIChlai4gImzDrW5lYSBkZSBwYXJ0aWRhIGVuIGVsIGVzdGFkbyBkZQogICAgICAgICAgICAgICAgICAgICAgICAjIHJlc3VsdGFkb3MgcXVlIGluY2x1eWUgYW1vcnRpemFjacOzbi4uLiIpIHNvbgogICAgICAgICAgICAgICAgICAgICAgICAjIG9yYWNpb25lcyBsYXJnYXMgcXVlIE5PIHNvbiBzZWdtZW50b3Mg4oCUIHNpIHNlCiAgICAgICAgICAgICAgICAgICAgICAgICMgYWNlcHRhbiwgc2UgY29uZnVuZGVuIGNvbiBub21icmVzIGRlIHNlZ21lbnRvIHkKICAgICAgICAgICAgICAgICAgICAgICAgIyByb21wZW4gbGEgYsO6c3F1ZWRhIGVuIGVsIGFyY2hpdm8gZnVlbnRlLgogICAgICAgICAgICAgICAgICAgICAgICBpZiBsZW4ocmF3KSA+PSAzIGFuZCBsZW4obG8uc3BsaXQoKSkgPD0gODoKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBsbwogICAgICAgICAgICByZXR1cm4gIiIKCiAgICAgICAgZGVmIF9uZXh0X2NvbXBhbmlvbl9jb2xfaW5fc3JjKHNyY19jZWxsczogbGlzdFtsaXN0XSwgcGFyZW50X2NvbDogaW50LCBuOiBpbnQgPSAxKSAtPiBpbnQgfCBOb25lOgogICAgICAgICAgICAiIiJDb21wYW5pb24gZW4gZnVlbnRlOiBzaWd1aWVudGUgY29sIGJham8gZWwgbWlzbW8gcGVyw61vZG8gZGUgZmVjaGEgcXVlIHBhcmVudF9jb2wuCiAgICAgICAgICAgIEFjZXB0YSBjb2xzIHNpbiBmZWNoYSAobWVyZ2UpIE8gY29uIGxhIG1pc21hIGZlY2hhIHF1ZSBlbCBwYWRyZSAobm8gbWVyZ2UpLgogICAgICAgICAgICBQYXJhIHNpIGhheSB1bmEgZmVjaGEgRElGRVJFTlRFIChudWV2byBwZXLDrW9kbykuIiIiCiAgICAgICAgICAgIF9kcCA9IHJlLmNvbXBpbGUociJcZHs0fS1cZHsyfS1cZHsyfXxcZHsyfS1cZHs0fSIpCiAgICAgICAgICAgIGRlZiBfY29sX2RhdGVzKGNvbCk6CiAgICAgICAgICAgICAgICBkYXRlcyA9IHNldCgpCiAgICAgICAgICAgICAgICBmb3Igcm93IGluIHNyY19jZWxsc1s6OF06CiAgICAgICAgICAgICAgICAgICAgaWYgY29sIDwgbGVuKHJvdyk6CiAgICAgICAgICAgICAgICAgICAgICAgIGN2ID0gc3RyKHJvd1tjb2xdLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3Igcm93W2NvbF0uZ2V0KCJ2YWx1ZSIpIG9yICIiKSBpZiBpc2luc3RhbmNlKHJvd1tjb2xdLCBkaWN0KSBlbHNlICIiCiAgICAgICAgICAgICAgICAgICAgICAgIGZvciBtIGluIF9kcC5maW5kYWxsKGN2KToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGRhdGVzLmFkZChtKQogICAgICAgICAgICAgICAgcmV0dXJuIGRhdGVzCiAgICAgICAgICAgIHBhcmVudF9kYXRlcyA9IF9jb2xfZGF0ZXMocGFyZW50X2NvbCkKICAgICAgICAgICAgZm91bmQgPSAwCiAgICAgICAgICAgIGNvbCA9IHBhcmVudF9jb2wgKyAxCiAgICAgICAgICAgIHdoaWxlIGNvbCA8IHBhcmVudF9jb2wgKyAyMDoKICAgICAgICAgICAgICAgIGNvbF9kYXRlcyA9IF9jb2xfZGF0ZXMoY29sKQogICAgICAgICAgICAgICAgIyBTaSB0aWVuZSBmZWNoYXMgZGlzdGludGFzIGFsIHBhZHJlIOKGkiBudWV2byBwZXLDrW9kbywgcGFyYXIKICAgICAgICAgICAgICAgIGlmIGNvbF9kYXRlcyBhbmQgbm90IGNvbF9kYXRlcy5pc3N1YnNldChwYXJlbnRfZGF0ZXMpOgogICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgICAgICAjIENvbXBhbmlvbjogdGllbmUgTSQgKG8gImVmZWN0byIgZW4gc3ViLWVuY2FiZXphZG8pCiAgICAgICAgICAgICAgICBoYXNfbXMgPSBhbnkoCiAgICAgICAgICAgICAgICAgICAgc3RyKHJvd1tjb2xdLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3Igcm93W2NvbF0uZ2V0KCJ2YWx1ZSIpIG9yICIiKS5zdHJpcCgpLmxvd2VyKCkgaW4gKCJtJCIsICIkIikgaWYgaXNpbnN0YW5jZShyb3dbY29sXSwgZGljdCkgZWxzZSBGYWxzZQogICAgICAgICAgICAgICAgICAgIGZvciByb3cgaW4gc3JjX2NlbGxzWzoxMl0gaWYgY29sIDwgbGVuKHJvdykKICAgICAgICAgICAgICAgICkKICAgICAgICAgICAgICAgIGhhc19lZmVjdG8gPSBhbnkoCiAgICAgICAgICAgICAgICAgICAgImVmZWN0byIgaW4gc3RyKHJvd1tjb2xdLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3Igcm93W2NvbF0uZ2V0KCJ2YWx1ZSIpIG9yICIiKS5sb3dlcigpIGlmIGlzaW5zdGFuY2Uocm93W2NvbF0sIGRpY3QpIGVsc2UgRmFsc2UKICAgICAgICAgICAgICAgICAgICBmb3Igcm93IGluIHNyY19jZWxsc1s1OjEzXSBpZiBjb2wgPCBsZW4ocm93KQogICAgICAgICAgICAgICAgKQogICAgICAgICAgICAgICAgaWYgaGFzX21zIG9yIGhhc19lZmVjdG86CiAgICAgICAgICAgICAgICAgICAgZm91bmQgKz0gMQogICAgICAgICAgICAgICAgICAgIGlmIGZvdW5kID49IG46CiAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBjb2wKICAgICAgICAgICAgICAgIGNvbCArPSAxCiAgICAgICAgICAgIHJldHVybiBOb25lCgogICAgICAgICMgUGFsYWJyYXMgcXVlIGludmllcnRlbiBlbCBzZW50aWRvIGRlIHVuIHNlZ21lbnRvLiBTaSBsYSBkaWZlcmVuY2lhCiAgICAgICAgIyBlbnRyZSBkb3MgZXRpcXVldGFzIHNlIHJlZHVjZSBhIHVuYSBkZSBlc3RhcywgTk8gc29uIGVsIG1pc21vCiAgICAgICAgIyBzZWdtZW50byBwb3IgbcOhcyBxdWUgdW5hIGNvbnRlbmdhIGEgbGEgb3RyYS4KICAgICAgICBfTkVHQUNJT05FUyA9IHsibm8iLCAibm9uIiwgInNpbiJ9CgogICAgICAgIGRlZiBfZmluZF9zcmNfY29sX2J5X3NlZ21lbnQoCiAgICAgICAgICAgIHNyY19jZWxsczogbGlzdFtsaXN0XSwga3dfc3JjOiBzdHIsIHNlZ21lbnRfbGFiZWw6IHN0ciwKICAgICAgICAgICAgb2NjdXJyZW5jZV9pbmRleDogaW50ID0gMAogICAgICAgICkgLT4gaW50IHwgTm9uZToKICAgICAgICAgICAgIiIiCiAgICAgICAgICAgIEJ1c2NhIGVuIGVsIGZ1ZW50ZSBsYSBjb2x1bW5hIHF1ZSAoYSkgZXN0w6EgYmFqbyBlbCBtaXNtbyBzZWdtZW50bwogICAgICAgICAgICB5IChiKSBjb250aWVuZSBrd19zcmMgZW4gZWwgZW5jYWJlemFkby4KICAgICAgICAgICAgU2kgbm8gaGF5IHNlZ21lbnRvIG8gbm8gc2UgZW5jdWVudHJhLCB1c2Egw61uZGljZSBkZSBvY3VycmVuY2lhIChOdGggbWF0Y2gpLgogICAgICAgICAgICAiIiIKICAgICAgICAgICAgaWYgbm90IGt3X3NyYzoKICAgICAgICAgICAgICAgIHJldHVybiBOb25lCiAgICAgICAgICAgIGlmIG5vdCBzZWdtZW50X2xhYmVsOgogICAgICAgICAgICAgICAgIyBVc2FyIMOtbmRpY2UgZGUgb2N1cnJlbmNpYSAobm8gaWdub3JhcmxvIGNvbW8gaGFjw61hIF9maW5kX3NyY19jb2wpCiAgICAgICAgICAgICAgICByZXN1bHQgPSBfZmluZF9zcmNfY29sX250aChzcmNfY2VsbHMsIGt3X3NyYywgb2NjdXJyZW5jZV9pbmRleCkKICAgICAgICAgICAgICAgIGlmIHJlc3VsdCBpcyBOb25lIGFuZCBvY2N1cnJlbmNlX2luZGV4ID4gMDoKICAgICAgICAgICAgICAgICAgICBiYXNlX2NvbCA9IF9maW5kX3NyY19jb2xfbnRoKHNyY19jZWxscywga3dfc3JjLCAwKQogICAgICAgICAgICAgICAgICAgIGlmIGJhc2VfY29sIGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgICAgICAgICByZXN1bHQgPSBiYXNlX2NvbCArIG9jY3VycmVuY2VfaW5kZXgKICAgICAgICAgICAgICAgIHJldHVybiByZXN1bHQKCiAgICAgICAgICAgIF9kYXRlX3JlID0gcmUuY29tcGlsZShyIlxkezR9LVxkezJ9LVxkezJ9fFxkezJ9LVxkezR9fFxkezR9L1xkezJ9L1xkezJ9IikKICAgICAgICAgICAgX3NraXAgPSB7Im0kIiwgIiUiLCAiIn0KCiAgICAgICAgICAgICMgUGFzbyAxOiBlbmNvbnRyYXIgdG9kYXMgbGFzIGNvbHVtbmFzIGRlIGluaWNpbyBkZSBzZWdtZW50byBlbiBlbCBmdWVudGUKICAgICAgICAgICAgIyBVbiAiaW5pY2lvIGRlIHNlZ21lbnRvIiBlcyB1bmEgY2VsZGEgY29uIHRleHRvIG5vLWZlY2hhIGVuIGxhcyBwcmltZXJhcyA4IGZpbGFzCiAgICAgICAgICAgIHNlZ19zdGFydHM6IGxpc3RbdHVwbGVbaW50LCBpbnQsIHN0cl1dID0gW10gICMgKGZpbGEsIGNvbCwgbGFiZWwpCiAgICAgICAgICAgIGZvciByaSwgcm93IGluIGVudW1lcmF0ZShzcmNfY2VsbHNbOjhdKToKICAgICAgICAgICAgICAgIGZvciBqaiwgY2VsbCBpbiBlbnVtZXJhdGUocm93KToKICAgICAgICAgICAgICAgICAgICBpZiBub3QgaXNpbnN0YW5jZShjZWxsLCBkaWN0KToKICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICBmb3IgdmsgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgcmF3ID0gc3RyKGNlbGwuZ2V0KHZrLCAiIikgb3IgIiIpLnN0cmlwKCkKICAgICAgICAgICAgICAgICAgICAgICAgbG8gID0gcmF3Lmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgaWYgbG8gaW4gX3NraXAgb3IgX2RhdGVfcmUuc2VhcmNoKGxvKSBvciBsZW4ocmF3KSA8IDM6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICBzZWdfc3RhcnRzLmFwcGVuZCgocmksIGpqLCBsbykpCgogICAgICAgICAgICAjIFBhc28gMjogZW5jb250cmFyIGN1w6FsIHNlZ21lbnRvIGRlbCBmdWVudGUgY29pbmNpZGUgY29uIHNlZ21lbnRfbGFiZWwKICAgICAgICAgICAgIyBTb2xvIHVzYXIgc2VnX3N0YXJ0cyBzaSBsb3MgdmFsb3JlcyBzb24gdGV4dG8gcmVhbCAobm8gZsOzcm11bGFzKQogICAgICAgICAgICByZWFsX3NlZ3MgPSBbKHJpLCBqaiwgbGJsKSBmb3IgcmksIGpqLCBsYmwgaW4gc2VnX3N0YXJ0cwogICAgICAgICAgICAgICAgICAgICAgICAgaWYgbm90IGxibC5zdGFydHN3aXRoKCI9IildCgogICAgICAgICAgICAjIENhbmRpZGF0b3MgZGUgY29sdW1uYSBkZSBpbmljaW8gZGUgc2VnbWVudG8gcXVlIGNhbHphbiBjb24KICAgICAgICAgICAgIyBzZWdtZW50X2xhYmVsLCBlbiBvcmRlbiAocHVlZGUgaGFiZXIgdmFyaW9zOiBsYSBtaXNtYSBldGlxdWV0YQogICAgICAgICAgICAjIGRlIHNlZ21lbnRvIHNlIHJlcGl0ZSB1bmEgdmV6IHBvciBjYWRhIGJsb3F1ZSBkZSBmZWNoYSwgZWouCiAgICAgICAgICAgICMgIlByb2dyYW1hcyBpbmZvcm3DoXRpY29zIiBiYWpvIEQsIGJham8gSCwgYmFqbyBMLi4uKS4KICAgICAgICAgICAgZXhhY3RfY2FuZGlkYXRlczogbGlzdFtpbnRdID0gW2pqIGZvciBfLCBqaiwgbGJsIGluIHJlYWxfc2VncyBpZiBsYmwgPT0gc2VnbWVudF9sYWJlbF0KICAgICAgICAgICAgc3ViX2NhbmRpZGF0ZXM6IGxpc3RbaW50XSA9IFtdCiAgICAgICAgICAgIGlmIG5vdCBleGFjdF9jYW5kaWRhdGVzOgogICAgICAgICAgICAgICAgZm9yIF8sIGpqLCBsYmwgaW4gcmVhbF9zZWdzOgogICAgICAgICAgICAgICAgICAgIGlmIHNlZ21lbnRfbGFiZWwgbm90IGluIGxibCBhbmQgbGJsIG5vdCBpbiBzZWdtZW50X2xhYmVsOgogICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgIGlmIF9ORUdBQ0lPTkVTICYgKHNldChsYmwuc3BsaXQoKSkgXiBzZXQoc2VnbWVudF9sYWJlbC5zcGxpdCgpKSk6CiAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgc3ViX2NhbmRpZGF0ZXMuYXBwZW5kKGpqKQoKICAgICAgICAgICAgZGVmIF9rd19zcmNfY29sX2luX3JhbmdlKHN0YXJ0OiBpbnQsIGVuZDogaW50KSAtPiBpbnQgfCBOb25lOgogICAgICAgICAgICAgICAgZm9yIHJvdyBpbiBzcmNfY2VsbHNbOjhdOgogICAgICAgICAgICAgICAgICAgIGZvciBqaiBpbiByYW5nZShzdGFydCwgbWluKGVuZCwgbGVuKHJvdykpKToKICAgICAgICAgICAgICAgICAgICAgICAgY2VsbCA9IHJvd1tqal0KICAgICAgICAgICAgICAgICAgICAgICAgaWYgbm90IGlzaW5zdGFuY2UoY2VsbCwgZGljdCk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICBmb3IgdmsgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHYgPSBzdHIoY2VsbC5nZXQodmssICIiKSBvciAiIikubG93ZXIoKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYga3dfc3JjIGluIHY6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgcmV0dXJuIGpqCiAgICAgICAgICAgICAgICByZXR1cm4gTm9uZQoKICAgICAgICAgICAgZm9yIGNhbmRpZGF0ZXMgaW4gKGV4YWN0X2NhbmRpZGF0ZXMsIHN1Yl9jYW5kaWRhdGVzKToKICAgICAgICAgICAgICAgIGlmIG5vdCBjYW5kaWRhdGVzOgogICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAjIFBhc28gMzogZGVudHJvIGRlIENBREEgY2FuZGlkYXRvIGRlIHNlZ21lbnRvICh1bm8gcG9yIGJsb3F1ZQogICAgICAgICAgICAgICAgIyBkZSBmZWNoYSksIGJ1c2NhciBrd19zcmMgKGZlY2hhKS4gU29sbyB1biBibG9xdWUgZGUgZmVjaGEKICAgICAgICAgICAgICAgICMgdGVuZHLDoSBlc2EgZmVjaGEgZW4gc3UgcmFuZ28gZGUgY29sdW1uYXMg4oCUIGFzw60gc2UgZXZpdGEKICAgICAgICAgICAgICAgICMgbWV6Y2xhciBibG9xdWVzIHF1ZSBjb21wYXJ0ZW4gZWwgbWlzbW8gbm9tYnJlIGRlIHNlZ21lbnRvLgogICAgICAgICAgICAgICAgZm9yIG1hdGNoZWRfY29sIGluIGNhbmRpZGF0ZXM6CiAgICAgICAgICAgICAgICAgICAgbmV4dF9zZWdfY29sID0gbWluKAogICAgICAgICAgICAgICAgICAgICAgICAoamogZm9yIF8sIGpqLCBfIGluIHJlYWxfc2VncyBpZiBqaiA+IG1hdGNoZWRfY29sKSwKICAgICAgICAgICAgICAgICAgICAgICAgZGVmYXVsdD05OTk5CiAgICAgICAgICAgICAgICAgICAgKQogICAgICAgICAgICAgICAgICAgIGZvdW5kID0gX2t3X3NyY19jb2xfaW5fcmFuZ2UobWF0Y2hlZF9jb2wsIG5leHRfc2VnX2NvbCkKICAgICAgICAgICAgICAgICAgICBpZiBmb3VuZCBpcyBub3QgTm9uZToKICAgICAgICAgICAgICAgICAgICAgICAgcmV0dXJuIGZvdW5kCgogICAgICAgICAgICAjIFNlZ21lbnRvIG5vIGVuY29udHJhZG8gbyBzaW4gdGV4dG8gcmVhbCDihpIgdXNhciDDrW5kaWNlIGRlIG9jdXJyZW5jaWEuCiAgICAgICAgICAgICMgU2kgbGEgTnRoIG9jdXJyZW5jaWEgbm8gZXhpc3RlIChjZWxkYXMgZnVzaW9uYWRhczogc29sbyBsYSAxcmEgdGllbmUgZmVjaGEpLAogICAgICAgICAgICAjIGZhbGxiYWNrOiBjb2wgZGUgb2NjPTAgKyBvZmZzZXQgKGNvbHVtbmFzIGNvbnRpZ3VhcyBkZW50cm8gZGVsIG1pc21vIG1lcmdlKS4KICAgICAgICAgICAgcmVzdWx0ID0gX2ZpbmRfc3JjX2NvbF9udGgoc3JjX2NlbGxzLCBrd19zcmMsIG9jY3VycmVuY2VfaW5kZXgpCiAgICAgICAgICAgIGlmIHJlc3VsdCBpcyBOb25lIGFuZCBvY2N1cnJlbmNlX2luZGV4ID4gMDoKICAgICAgICAgICAgICAgIGJhc2VfY29sID0gX2ZpbmRfc3JjX2NvbF9udGgoc3JjX2NlbGxzLCBrd19zcmMsIDApCiAgICAgICAgICAgICAgICBpZiBiYXNlX2NvbCBpcyBub3QgTm9uZToKICAgICAgICAgICAgICAgICAgICByZXN1bHQgPSBiYXNlX2NvbCArIG9jY3VycmVuY2VfaW5kZXgKICAgICAgICAgICAgcmV0dXJuIHJlc3VsdAoKICAgICAgICBjb21wX2NvbHNfYnlfbmFtZTogZGljdFtzdHIsIGxpc3RbZGljdF1dID0ge30KICAgICAgICBmb3Igc25hbWUgaW4gYmF0Y2g6CiAgICAgICAgICAgIGNvbXBfY29sczogbGlzdFtkaWN0XSA9IFtdCiAgICAgICAgICAgICMgY29sIC0+IGZpbGEgZG9uZGUgcXVlZMOzIHJlY2xhbWFkYS4gVW5hIGhvamEgcHVlZGUgdGVuZXIgdmFyaWFzCiAgICAgICAgICAgICMgc3ViLXRhYmxhcyBpbmRlcGVuZGllbnRlcyBxdWUgcmV1c2FuIGxhIG1pc21hIGxldHJhIGRlIGNvbHVtbmEKICAgICAgICAgICAgIyBjb24gdW4gc2lnbmlmaWNhZG8gZGlzdGludG8gKGVqLiBub3RhIDExNTogbGEgY29sdW1uYSBGIGVzCiAgICAgICAgICAgICMgImNvbXBhcmF0aXZvIEVFUlIiIGVuIGxhIHRhYmxhIGRlIGFycmliYSB5ICJzYWxkbyBwdW50dWFsCiAgICAgICAgICAgICMgMzEtMTItMjAyNSIgZW4gbGEgc3ViLXRhYmxhIGRlIGFiYWpvKS4gUG9yIGVzbyBOTyBlcyB1biBzZXQKICAgICAgICAgICAgIyBmaWpvOiB1bmEgY29sdW1uYSBzZSBwdWVkZSByZWNsYW1hciBkZSBudWV2byBzaSBlbCBudWV2byB1c28KICAgICAgICAgICAgIyBlc3TDoSBjbGFyYW1lbnRlIGVuIG90cm8gYmxvcXVlIChzZXBhcmFkbyBwb3IgMisgZmlsYXMgZW4gYmxhbmNvKS4KICAgICAgICAgICAgc2VlbjogZGljdFtpbnQsIGludF0gPSB7fQogICAgICAgICAgICBvY2N1cnJlbmNlX2NvdW50czogZGljdFt0dXBsZSwgaW50XSA9IHt9CiAgICAgICAgICAgIGRlZiBfZmlsYV9lbl9ibGFuY28ocm93OiBsaXN0KSAtPiBib29sOgogICAgICAgICAgICAgICAgIiIiVHJ1ZSBzaSBsYSBmaWxhIG5vIHRpZW5lIG5pbmfDum4gdGV4dG8gKHNlcGFyYWRvciBlbnRyZSB0YWJsYXMpLiIiIgogICAgICAgICAgICAgICAgZm9yIGNlbGwgaW4gcm93WzozMF06CiAgICAgICAgICAgICAgICAgICAgaWYgbm90IGlzaW5zdGFuY2UoY2VsbCwgZGljdCk6CiAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgdiA9IHN0cihjZWxsLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3IgY2VsbC5nZXQoInZhbHVlIikgb3IgIiIpLnN0cmlwKCkKICAgICAgICAgICAgICAgICAgICBpZiB2OgogICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gRmFsc2UKICAgICAgICAgICAgICAgIHJldHVybiBUcnVlCgogICAgICAgICAgICBkZWYgX2Jsb3F1ZXNfZGlzdGludG9zKGZpbGFfYTogaW50LCBmaWxhX2I6IGludCkgLT4gYm9vbDoKICAgICAgICAgICAgICAgICIiIlRydWUgc2kgZW50cmUgZmlsYV9hIHkgZmlsYV9iIGhheSAyKyBmaWxhcyBlbiBibGFuY28gc2VndWlkYXMKICAgICAgICAgICAgICAgIChzZXBhcmFkb3IgcmVhbCBkZSB0YWJsYSwgbm8gc29sbyB1biBlc3BhY2lhZG9yKS4iIiIKICAgICAgICAgICAgICAgIGFsbF9yb3dzID0gdGd0X2NlbGxzX2J5X25hbWVbc25hbWVdCiAgICAgICAgICAgICAgICBpbmksIGZpbiA9IHNvcnRlZCgoZmlsYV9hLCBmaWxhX2IpKQogICAgICAgICAgICAgICAgYmxhbmNvcyA9IDAKICAgICAgICAgICAgICAgIGZvciBpIGluIHJhbmdlKGluaSArIDEsIGZpbik6CiAgICAgICAgICAgICAgICAgICAgaWYgX2ZpbGFfZW5fYmxhbmNvKGFsbF9yb3dzW2ldKToKICAgICAgICAgICAgICAgICAgICAgICAgYmxhbmNvcyArPSAxCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIGJsYW5jb3MgPj0gMjoKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBUcnVlCiAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgYmxhbmNvcyA9IDAKICAgICAgICAgICAgICAgIHJldHVybiBGYWxzZQoKICAgICAgICAgICAgZm9yIGNvbF90eXBlLCBrd19kZXRlY3QsIHNyY19pZCwgc3JjX3NoLCBrd19zcmMgaW4gVFlQRV9NQVA6CiAgICAgICAgICAgICAgICBpZiBub3Qga3dfZGV0ZWN0IG9yIG5vdCBzcmNfaWQ6CiAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgIGFsbF9yb3dzID0gdGd0X2NlbGxzX2J5X25hbWVbc25hbWVdCiAgICAgICAgICAgICAgICAjIE5vdGFzIGNvbiBkb3MgdGFibGFzIGFwaWxhZGFzIHkgZXN0cnVjdHVyYSBOTyByZWxhY2lvbmFkYSAoZWouIHRhYmxhIGRlCiAgICAgICAgICAgICAgICAjIGVzdGUgcGVyw61vZG8gYXJyaWJhLCB0YWJsYSBkZWwgcGVyw61vZG8gYW50ZXJpb3IgInRhbCBjdWFsIHNlIHJlcG9ydMOzIgogICAgICAgICAgICAgICAgIyBhYmFqbykgcHVlZGVuIHJlcGV0aXIgcG9yIGNvaW5jaWRlbmNpYSBsYSBtaXNtYSBmZWNoYSBxdWUgYnVzY2EgZXN0ZQogICAgICAgICAgICAgICAgIyBjb2xfdHlwZSwgcGVybyBlbiB1bmEgY29sdW1uYSBkZSBsYSB0YWJsYSBkZSBhYmFqbyBxdWUgbm8gdGllbmUgbmFkYQogICAgICAgICAgICAgICAgIyBxdWUgdmVyLiBQYXJhIG5vIG1lemNsYXJsYXM6IHVuYSB2ZXogZW5jb250cmFkYSBsYSBwcmltZXJhIGNvaW5jaWRlbmNpYSwKICAgICAgICAgICAgICAgICMgZGVqYXIgZGUgYnVzY2FyIGNvbHVtbmFzIE5VRVZBUyBtw6FzIGFsbMOhIGRlIGxhIHByaW1lcmEgZmlsYSBlbiBibGFuY28KICAgICAgICAgICAgICAgICMgKHNlcGFyYWRvciBkZSB0YWJsYSkuIEVsIG1lY2FuaXNtbyBkZSAiZG9ibGUgc3ViLXRhYmxhIiAoc3ViMl9oZWFkZXJfcm93LAogICAgICAgICAgICAgICAgIyBtw6FzIGFiYWpvKSBzaWd1ZSBmdW5jaW9uYW5kbyBpZ3VhbDogYnVzY2EgZGVudHJvIGRlIGxhIE1JU01BIGNvbHVtbmEsCiAgICAgICAgICAgICAgICAjIG5vIHNlIHZlIGFmZWN0YWRvIHBvciBlc3RlIGzDrW1pdGUuCiAgICAgICAgICAgICAgICBkZWYgX2NvbF90aWVuZV9tc19jZXJjYShjb2w6IGludCwgZGVzZGVfZmlsYTogaW50KSAtPiBib29sOgogICAgICAgICAgICAgICAgICAgICIiIk0kIChvICQpIGVuIGFsZ3VuYSBkZSBsYXMgZmlsYXMgc2lndWllbnRlcyBkZSBlc2EgY29sdW1uYToKICAgICAgICAgICAgICAgICAgICBjb25maXJtYSBxdWUgZXMgdW5hIGNvbHVtbmEgZGUgZGF0b3MgcmVhbCwgbm8gdW5hIG1lbmNpw7NuCiAgICAgICAgICAgICAgICAgICAgc3VlbHRhIGRlIHVuYSBmZWNoYSBlbiBjdWFscXVpZXIgcGFydGUgZGUgbGEgaG9qYS4iIiIKICAgICAgICAgICAgICAgICAgICBmb3IgcnIgaW4gYWxsX3Jvd3NbZGVzZGVfZmlsYTpkZXNkZV9maWxhICsgOF06CiAgICAgICAgICAgICAgICAgICAgICAgIGlmIGNvbCA+PSBsZW4ocnIpIG9yIG5vdCBpc2luc3RhbmNlKHJyW2NvbF0sIGRpY3QpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgdiA9IHN0cihycltjb2xdLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3IgcnJbY29sXS5nZXQoInZhbHVlIikgb3IgIiIpLnN0cmlwKCkubG93ZXIoKQogICAgICAgICAgICAgICAgICAgICAgICBpZiB2IGluICgibSQiLCAiJCIpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgcmV0dXJuIFRydWUKICAgICAgICAgICAgICAgICAgICByZXR1cm4gRmFsc2UKCiAgICAgICAgICAgICAgICBwcmltZXJfbWF0Y2hfcm93OiBpbnQgfCBOb25lID0gTm9uZQogICAgICAgICAgICAgICAgX2JsYW5jb3Nfc2VndWlkb3Nfc2NhbiA9IDAKICAgICAgICAgICAgICAgIGZpbl9ibG9xdWVfYWN0dWFsID0gbGVuKGFsbF9yb3dzKQogICAgICAgICAgICAgICAgaWR4X2luaWNpb19ibG9xdWUgPSBsZW4oY29tcF9jb2xzKQogICAgICAgICAgICAgICAgZm9yIGksIHJvdyBpbiBlbnVtZXJhdGUoYWxsX3Jvd3MpOgogICAgICAgICAgICAgICAgICAgIGlmIHByaW1lcl9tYXRjaF9yb3cgaXMgbm90IE5vbmUgYW5kIGkgPiBwcmltZXJfbWF0Y2hfcm93OgogICAgICAgICAgICAgICAgICAgICAgICBpZiBfZmlsYV9lbl9ibGFuY28ocm93KToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIF9ibGFuY29zX3NlZ3VpZG9zX3NjYW4gKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgX2JsYW5jb3Nfc2VndWlkb3Nfc2NhbiA+PSAyOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGZpbl9ibG9xdWVfYWN0dWFsID0gaSAtIDEgICAjIG5vIGluY2x1aXIgZWwgMmRvIGJsYW5jbwogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgICAgICAgICAgICAgIGVsc2U6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBfYmxhbmNvc19zZWd1aWRvc19zY2FuID0gMAogICAgICAgICAgICAgICAgICAgICMgTcOhcyBhbGzDoSBkZSBmaWxhIDc6IHNvbG8gcHJvY2VzYXIgc2kgbGEga2V5d29yZCBhcGFyZWNlIGVuCiAgICAgICAgICAgICAgICAgICAgIyDiiaUyIGNlbGRhcyBkZSBlc3RhIGZpbGEgKGluZGljYSBjZWxkYSBmdXNpb25hZGEgPSBlbmNhYmV6YWRvIHJlYWwpCiAgICAgICAgICAgICAgICAgICAgIyBPIHNpLCBhdW5xdWUgYXBhcmV6Y2EgdW5hIHNvbGEgdmV6LCBlc2EgY29sdW1uYSB0aWVuZSAiTSQiIGNlcmNhCiAgICAgICAgICAgICAgICAgICAgIyAoY29uZmlybWEgZW5jYWJlemFkbyByZWFsIGF1bnF1ZSBsYSBmZWNoYSBzZWEgw7puaWNhIGVuIGxhIGZpbGEg4oCUCiAgICAgICAgICAgICAgICAgICAgIyBlai4gbGEgZmVjaGEgZGUgSU5JQ0lPIGRlIHVuIHRyaW1lc3RyZSBzb2xvIGFwYXJlY2UgZW4gc3UgcHJvcGlhCiAgICAgICAgICAgICAgICAgICAgIyBjb2x1bW5hLCBubyBzZSByZXBpdGUpLiBGaWxhcyAwLTc6IGFjZXB0YXIgaW5jbHVzbyBtYXRjaCDDum5pY28uCiAgICAgICAgICAgICAgICAgICAgaWYgaSA+PSA4OgogICAgICAgICAgICAgICAgICAgICAgICBtYXRjaGVzX2luX3JvdyA9IHN1bSgKICAgICAgICAgICAgICAgICAgICAgICAgICAgIDEgZm9yIGMgaW4gcm93CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBpc2luc3RhbmNlKGMsIGRpY3QpIGFuZCBrd19kZXRlY3QgaW4gc3RyKAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGMuZ2V0KCJjYWxjdWxhdGVkVmFsdWUiKSBvciBjLmdldCgidmFsdWUiKSBvciAiIgogICAgICAgICAgICAgICAgICAgICAgICAgICAgKS5sb3dlcigpCiAgICAgICAgICAgICAgICAgICAgICAgICkKICAgICAgICAgICAgICAgICAgICAgICAgaWYgbWF0Y2hlc19pbl9yb3cgPCAyOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgY29sc19jb25fbXMgPSBbCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaiBmb3IgaiwgYyBpbiBlbnVtZXJhdGUocm93KQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIGlzaW5zdGFuY2UoYywgZGljdCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBhbmQga3dfZGV0ZWN0IGluIHN0cihjLmdldCgiY2FsY3VsYXRlZFZhbHVlIikgb3IgYy5nZXQoInZhbHVlIikgb3IgIiIpLmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBhbmQgX2NvbF90aWVuZV9tc19jZXJjYShqLCBpKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgXQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgbm90IGNvbHNfY29uX21zOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgZm9yIGosIGNlbGwgaW4gZW51bWVyYXRlKHJvdyk6CiAgICAgICAgICAgICAgICAgICAgICAgIGlmIG5vdCBpc2luc3RhbmNlKGNlbGwsIGRpY3QpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgaWYgaiBpbiBzZWVuIGFuZCBub3QgX2Jsb3F1ZXNfZGlzdGludG9zKHNlZW5bal0sIGkpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgZm9yIHZhbF9rZXkgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHYgPSBzdHIoY2VsbC5nZXQodmFsX2tleSwgIiIpIG9yICIiKS5sb3dlcigpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBrd19kZXRlY3QgaW4gdjoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBwcmltZXJfbWF0Y2hfcm93IGlzIE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHByaW1lcl9tYXRjaF9yb3cgPSBpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBTa2lwICUgY29sdW1uczogY2hlY2sgc3Vycm91bmRpbmcgcm93cyAowrE0KSBmb3IgIiUiIGxhYmVsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgd2luX3MgPSBtYXgoMCwgaSAtIDQpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgd2luX2UgPSBtaW4obGVuKGFsbF9yb3dzKSwgaSArIDUpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZGVmIF9jZWxsX3N0cihjZWxsX2QpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBub3QgaXNpbnN0YW5jZShjZWxsX2QsIGRpY3QpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgcmV0dXJuICIiCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBzdHIoCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBjZWxsX2QuZ2V0KCJjYWxjdWxhdGVkVmFsdWUiKSBvcgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY2VsbF9kLmdldCgidmFsdWUiKSBvciAiIgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICApLnN0cmlwKCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIEJ1c2NhciAiJSIgc2llbXByZSBlbiBsYXMgcHJpbWVyYXMgMTAgZmlsYXMKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIChkb25kZSBlc3TDoW4gbG9zIGVuY2FiZXphZG9zIE0kLyUpLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgaW5kZXBlbmRpZW50ZW1lbnRlIGRlIGVuIHF1w6kgZmlsYSBzZSBkZXRlY3TDsyBsYSBmZWNoYS4KICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpc19wY3QgPSBhbnkoCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIF9jZWxsX3N0cihyW2pdKSA9PSAiJSIKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZm9yIHIgaW4gYWxsX3Jvd3NbOjEwXQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBqIDwgbGVuKHIpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgRGV0ZWN0YXIgc2VnbWVudG8gaG9yaXpvbnRhbCAodGFibGFzIG11bHRpLXNlZ21lbnRvKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNlZ19sYWJlbCA9IF9maW5kX3NlZ21lbnRfbGFiZWwoYWxsX3Jvd3MsIGosIGkpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBDb2x1bW5hcyAiQ29udHJvbCI6IHZlcmlmaWNhY2nDs24gaW50ZXJuYSBkZSBjdWFkcmUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBubyB1biBtb250byByZWFsIGRlIG5lZ29jaW8uIE5vIHNlIGNvbXBhcmFuL2VzY3JpYmVuLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgaWd1YWwgcXVlIGxhcyBjb2x1bW5hcyAiJSIuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaXNfY29udHJvbCA9IF9ub3JtX2xibChzZWdfbGFiZWwpID09ICJjb250cm9sIgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIG5vdCBpc19wY3QgYW5kIG5vdCBpc19jb250cm9sOgoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBEZXRlY3RhciBkb2JsZSBzdWItdGFibGE6IGJ1c2NhciBzaSBsYSBtaXNtYQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGtleXdvcmQgYXBhcmVjZSBkZSBudWV2byBlbiBsYSBtaXNtYSBjb2x1bW5hIGoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBlbiBmaWxhcyBwb3N0ZXJpb3JlcyAoc3ViLXRhYmxhIGluZmVyaW9yKS4KICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgc3ViMl9oZWFkZXJfcm93ID0gTm9uZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBzdWIyX2RhdGFfc3RhcnQgPSBOb25lCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGZvciBpMiwgcm93MiBpbiBlbnVtZXJhdGUoYWxsX3Jvd3NbaSArIDE6XSwgc3RhcnQ9aSArIDEpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY2VsbDIgPSByb3cyW2pdIGlmIGogPCBsZW4ocm93MikgZWxzZSBOb25lCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBub3QgaXNpbnN0YW5jZShjZWxsMiwgZGljdCk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGZvciB2azIgaW4gKCJjYWxjdWxhdGVkVmFsdWUiLCAidmFsdWUiKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB2MiA9IHN0cihjZWxsMi5nZXQodmsyLCAiIikgb3IgIiIpLmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBrd19kZXRlY3QgaW4gdjI6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHN1YjJfaGVhZGVyX3JvdyA9IGkyCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBzdWIyX2hlYWRlcl9yb3cgaXMgbm90IE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgYnJlYWsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgc3ViMl9oZWFkZXJfcm93IGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBFbmNvbnRyYXIgcHJpbWVyYSBmaWxhIGRlIGRhdG9zIHRyYXMgZWwgZW5jYWJlemFkbyBpbmZlcmlvcgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZm9yIGkzIGluIHJhbmdlKHN1YjJfaGVhZGVyX3JvdyArIDEsIGxlbihhbGxfcm93cykpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNlbGwzID0gYWxsX3Jvd3NbaTNdW2pdIGlmIGogPCBsZW4oYWxsX3Jvd3NbaTNdKSBlbHNlIE5vbmUKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBoYXNfa3czID0gaXNpbnN0YW5jZShjZWxsMywgZGljdCkgYW5kIGFueSgKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAga3dfZGV0ZWN0IGluIHN0cihjZWxsMy5nZXQodmszLCAiIikgb3IgIiIpLmxvd2VyKCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZm9yIHZrMyBpbiAoImNhbGN1bGF0ZWRWYWx1ZSIsICJ2YWx1ZSIpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIG5vdCBoYXNfa3czOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBzdWIyX2RhdGFfc3RhcnQgPSBpMwogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBvY2Nfa2V5ID0gKGNvbF90eXBlLCBrd19kZXRlY3QpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIG9jY19pZHggPSBvY2N1cnJlbmNlX2NvdW50cy5nZXQob2NjX2tleSwgMCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgb2NjdXJyZW5jZV9jb3VudHNbb2NjX2tleV0gPSBvY2NfaWR4ICsgMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb21wX2NvbHMuYXBwZW5kKHsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJjb2wiOiAgICAgICAgICAgICAgaiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJ0eXBlIjogICAgICAgICAgICAgY29sX3R5cGUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAic3JjX2lkIjogICAgICAgICAgIHNyY19pZCwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJzcmNfc2giOiAgICAgICAgICAgc3JjX3NoLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImt3X3NyYyI6ICAgICAgICAgICBrd19zcmMsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZmlyc3RfaGVhZGVyX3JvdyI6IGksCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAic2VnbWVudF9sYWJlbCI6ICAgIHNlZ19sYWJlbCwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJvY2N1cnJlbmNlX2luZGV4Ijogb2NjX2lkeCwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJzdWIyX2hlYWRlcl9yb3ciOiAgc3ViMl9oZWFkZXJfcm93LAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgInN1YjJfZGF0YV9zdGFydCI6ICBzdWIyX2RhdGFfc3RhcnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAic3ViX3RhYmxlX29mZnNldCI6IChzdWIyX2hlYWRlcl9yb3cgLSBpKSBpZiBzdWIyX2hlYWRlcl9yb3cgZWxzZSBOb25lLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB9KQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBzZWVuW2pdID0gaQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIENvbHVtbmFzIGNvbXBhw7FlcmFzIGJham8gZWwgbWlzbW8gbWVyZ2UgZGUgZmVjaGE6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgbGEgY2VsZGEgZGUgZmVjaGEgc29sbyBleGlzdGUgZW4gbGEgMXJhIGNvbCBkZWwgbWVyZ2U7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgbGFzIHNpZ3VpZW50ZXMgKGVqLiAiRWZlY3RvIGVuIHJlc3VsdGFkb3MiKSB0aWVuZW4gZmVjaGEgdmFjw61hLgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBfZGF0ZV9wYXQgPSByZS5jb21waWxlKHIiXGR7NH0tXGR7Mn0tXGR7Mn18XGR7Mn0tXGR7NH0iKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBqaiA9IGogKyAxCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIF9za2lwcGVkX3NlcCA9IDAKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgX2NvbXBhbmlvbl9pZHggPSAwICAjIGN1w6FudGFzIGNvbXBhbmlvbnMgeWEgYcOxYWRpbW9zCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHdoaWxlIGpqIDwgNTAwIGFuZCAoamogbm90IGluIHNlZW4gb3IgX2Jsb3F1ZXNfZGlzdGludG9zKHNlZW5bampdLCBpKSk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIFBhcmFyIHNpIGxhIGNvbCB0aWVuZSBjdWFscXVpZXIgZmVjaGEgZW4gZW5jYWJlemFkbwogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZGVmIF9jb2xfaGFzX2RhdGUoY29sKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBmb3IgcnIgaW4gYWxsX3Jvd3NbOjhdOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBjb2wgPj0gbGVuKHJyKTogY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY3YgPSBzdHIocnJbY29sXS5nZXQoImNhbGN1bGF0ZWRWYWx1ZSIpIG9yIHJyW2NvbF0uZ2V0KCJ2YWx1ZSIpIG9yICIiKSBpZiBpc2luc3RhbmNlKHJyW2NvbF0sIGRpY3QpIGVsc2UgIiIKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgX2RhdGVfcGF0LnNlYXJjaChjdik6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICByZXR1cm4gVHJ1ZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBGYWxzZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgX2NvbF9oYXNfZGF0ZShqaik6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgYnJlYWsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgRGViZSB0ZW5lciBNJCBlbiBhbGd1bmEgZmlsYSBkZSBlbmNhYmV6YWRvIChjb2wgZGUgZGF0b3MpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBkZWYgX2NvbF9oYXNfbXMoY29sKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBmb3IgcnIgaW4gYWxsX3Jvd3NbOjEyXToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgY29sID49IGxlbihycik6IGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGN2ID0gc3RyKHJyW2NvbF0uZ2V0KCJjYWxjdWxhdGVkVmFsdWUiKSBvciBycltjb2xdLmdldCgidmFsdWUiKSBvciAiIikuc3RyaXAoKSBpZiBpc2luc3RhbmNlKHJyW2NvbF0sIGRpY3QpIGVsc2UgIiIKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgY3YubG93ZXIoKSBpbiAoIm0kIiwgIiQiKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHJldHVybiBUcnVlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgcmV0dXJuIEZhbHNlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBub3QgX2NvbF9oYXNfbXMoamopOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgUGVybWl0aXIgaGFzdGEgMiBjb2xzIHNlcGFyYWRvcmFzIHZhY8OtYXMgYW50ZXMgZGUgcmVuZGlyc2UKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBfc2tpcHBlZF9zZXAgKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIF9za2lwcGVkX3NlcCA+IDI6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgamogKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBfc2tpcHBlZF9zZXAgPSAwCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIFNhbHRhciBjb2x1bW5hcyAlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBhbnkoX2NlbGxfc3RyKHJbampdKSA9PSAiJSIgZm9yIHIgaW4gYWxsX3Jvd3NbOjEwXSBpZiBqaiA8IGxlbihyKSk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgamogKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBfY29tcGFuaW9uX2lkeCArPSAxCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBvY2Nfa2V5X2MgPSAoY29sX3R5cGUsIGt3X2RldGVjdCkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIG9jY19pZHhfYyA9IG9jY3VycmVuY2VfY291bnRzLmdldChvY2Nfa2V5X2MsIDApCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBvY2N1cnJlbmNlX2NvdW50c1tvY2Nfa2V5X2NdID0gb2NjX2lkeF9jICsgMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY29tcF9jb2xzLmFwcGVuZCh7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImNvbCI6ICAgICAgICAgICAgICAgICAgamosCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgInR5cGUiOiAgICAgICAgICAgICAgICAgY29sX3R5cGUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgInNyY19pZCI6ICAgICAgICAgICAgICAgc3JjX2lkLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJzcmNfc2giOiAgICAgICAgICAgICAgIHNyY19zaCwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAia3dfc3JjIjogICAgICAgICAgICAgICBrd19zcmMsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImZpcnN0X2hlYWRlcl9yb3ciOiAgICAgaSwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAic2VnbWVudF9sYWJlbCI6ICAgICAgICBzZWdfbGFiZWwsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIm9jY3VycmVuY2VfaW5kZXgiOiAgICAgb2NjX2lkeF9jLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJzdWIyX2hlYWRlcl9yb3ciOiAgICAgIHN1YjJfaGVhZGVyX3JvdywKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAic3ViMl9kYXRhX3N0YXJ0IjogICAgICBzdWIyX2RhdGFfc3RhcnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgInN1Yl90YWJsZV9vZmZzZXQiOiAgICAgKHN1YjJfaGVhZGVyX3JvdyAtIGkpIGlmIHN1YjJfaGVhZGVyX3JvdyBlbHNlIE5vbmUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImlzX2NvbXBhbmlvbiI6ICAgICAgICAgVHJ1ZSwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiY29tcGFuaW9uX3NyY19vZmZzZXQiOiBfY29tcGFuaW9uX2lkeCwgICMgc2FsdGFyIE4gY29scyBNJCBlbiBmdWVudGUgZGVzZGUgc3JjX2NvbAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgfSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNlZW5bampdID0gaQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgamogKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGJyZWFrCiAgICAgICAgICAgICAgICAjIFRvZGFzIGxhcyBjb2x1bW5hcyBkZXRlY3RhZGFzIGVuIGVzdGEgcGFzYWRhIHF1ZWRhbiBhY290YWRhcyBhbAogICAgICAgICAgICAgICAgIyBibG9xdWUgZG9uZGUgc2UgZW5jb250cmFyb246IGZpbGFzIGZ1ZXJhIGRlIGVzZSByYW5nbyAob3RyYQogICAgICAgICAgICAgICAgIyBzdWItdGFibGEsIHNpIGxhIGhheSkgTk8gc2UgY29tcGFyYW4vZXNjcmliZW4gY29uIGVzdGUgY29sX2luZm8sCiAgICAgICAgICAgICAgICAjIGRlamFuZG8gcXVlIG90cmEgcGFzYWRhIGxhcyByZWNsYW1lIGNvbiBlbCB0aXBvIHF1ZSBjb3JyZXNwb25kYS4KICAgICAgICAgICAgICAgIGZvciBlbnRyeSBpbiBjb21wX2NvbHNbaWR4X2luaWNpb19ibG9xdWU6XToKICAgICAgICAgICAgICAgICAgICBlbnRyeVsiZmlsYV9ibG9xdWVfaW5pY2lvIl0gPSBwcmltZXJfbWF0Y2hfcm93IG9yIDAKICAgICAgICAgICAgICAgICAgICBlbnRyeVsiZmlsYV9ibG9xdWVfZmluIl0gPSBmaW5fYmxvcXVlX2FjdHVhbAogICAgICAgICAgICBpZiBjb21wX2NvbHM6CiAgICAgICAgICAgICAgICBjb21wX2NvbHNfYnlfbmFtZVtzbmFtZV0gPSBjb21wX2NvbHMKCiAgICAgICAgd2l0aF9jb2xzID0gbGlzdChjb21wX2NvbHNfYnlfbmFtZSkKCiAgICAgICAgIyA3LiBMZWVyIGNlbGRhcyBmdWVudGUgYWdydXBhZGFzIHBvciAoc3JjX2lkLCBzaGVldCkgcGFyYSBldml0YXIgbGVjdHVyYXMgZHVwbGljYWRhcwogICAgICAgICMgICAgQ2xhdmU6IChzcmNfaWQsIHNuYW1lKSDihpIgY2VsbHMKICAgICAgICBzcmNfcmVhZF9rZXlzOiBsaXN0W3R1cGxlW3N0ciwgc3RyLCBzdHJdXSA9IFtdICAjIChzcmNfaWQsIHNoZWV0X2lkLCBzbmFtZSkKICAgICAgICBzZWVuX3JlYWRzOiBzZXRbdHVwbGVbc3RyLCBzdHJdXSA9IHNldCgpCiAgICAgICAgZm9yIHNuYW1lIGluIHdpdGhfY29sczoKICAgICAgICAgICAgZm9yIGNvbF9pbmZvIGluIGNvbXBfY29sc19ieV9uYW1lW3NuYW1lXToKICAgICAgICAgICAgICAgIHNpZF9zcmMgPSBjb2xfaW5mb1sic3JjX2lkIl0KICAgICAgICAgICAgICAgIHNyY19zaCAgPSBjb2xfaW5mb1sic3JjX3NoIl0KICAgICAgICAgICAgICAgIGlmIG5vdCBzaWRfc3JjIG9yIHNuYW1lIG5vdCBpbiBzcmNfc2g6CiAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgIGtleSA9IChzaWRfc3JjLCBzbmFtZSkKICAgICAgICAgICAgICAgIGlmIGtleSBub3QgaW4gc2Vlbl9yZWFkczoKICAgICAgICAgICAgICAgICAgICBzZWVuX3JlYWRzLmFkZChrZXkpCiAgICAgICAgICAgICAgICAgICAgc3JjX3JlYWRfa2V5cy5hcHBlbmQoKHNpZF9zcmMsIHNyY19zaFtzbmFtZV0sIHNuYW1lKSkKCiAgICAgICAgc3JjX2NlbGxzX2NhY2hlOiBkaWN0W3R1cGxlW3N0ciwgc3RyXSwgbGlzdFtsaXN0XV0gPSB7fQogICAgICAgIGlmIHNyY19yZWFkX2tleXM6CiAgICAgICAgICAgIHJlc3VsdHMgPSBhd2FpdCBhc3luY2lvLmdhdGhlcigKICAgICAgICAgICAgICAgICooX3JlYWRfbGltKHNpZCwgc2hlZXRfaWQpIGZvciBzaWQsIHNoZWV0X2lkLCBfIGluIHNyY19yZWFkX2tleXMpCiAgICAgICAgICAgICkKICAgICAgICAgICAgZm9yIChzaWQsIF8sIHNuYW1lKSwgY2VsbHMgaW4gemlwKHNyY19yZWFkX2tleXMsIHJlc3VsdHMpOgogICAgICAgICAgICAgICAgc3JjX2NlbGxzX2NhY2hlWyhzaWQsIHNuYW1lKV0gPSBjZWxscwoKICAgICAgICAjIDguIFByb2Nlc2FyIGNhZGEgaG9qYQogICAgICAgIGZvciBzbmFtZSBpbiB3aXRoX2NvbHM6CiAgICAgICAgICAgIHNpZF90ICAgICA9IHRndF9zaGVldHNbc25hbWVdCiAgICAgICAgICAgIHRndF9jZWxscyA9IHRndF9jZWxsc19ieV9uYW1lW3NuYW1lXQoKICAgICAgICAgICAgc2hlZXRfcmVwb3J0OiBkaWN0W3N0ciwgQW55XSA9IHsKICAgICAgICAgICAgICAgICJzaGVldCI6IHNuYW1lLAogICAgICAgICAgICAgICAgImNvbXBfY29scyI6IFsKICAgICAgICAgICAgICAgICAgICBmIntfY29sX2xldHRlcihjWydjb2wnXSl9KHtjWyd0eXBlJ119LHNlZz17Yy5nZXQoJ3NlZ21lbnRfbGFiZWwnLCcnKSFyfSkiCiAgICAgICAgICAgICAgICAgICAgZm9yIGMgaW4gY29tcF9jb2xzX2J5X25hbWVbc25hbWVdCiAgICAgICAgICAgICAgICBdLAogICAgICAgICAgICAgICAgImNvbHNfd3JpdHRlbiI6IDAsCiAgICAgICAgICAgIH0KCiAgICAgICAgICAgIGZvciBjb2xfaW5mbyBpbiBjb21wX2NvbHNfYnlfbmFtZVtzbmFtZV06CiAgICAgICAgICAgICAgICBkZXN0X2NvbCA9IGNvbF9pbmZvWyJjb2wiXQogICAgICAgICAgICAgICAgY29sX3R5cGUgPSBjb2xfaW5mb1sidHlwZSJdCiAgICAgICAgICAgICAgICBzcmNfaWQgICA9IGNvbF9pbmZvWyJzcmNfaWQiXQogICAgICAgICAgICAgICAga3dfc3JjICAgPSBjb2xfaW5mb1sia3dfc3JjIl0KCiAgICAgICAgICAgICAgICAjIE9idGVuZXIgY2VsZGFzIGZ1ZW50ZSBkZXNkZSBjYWNoZQogICAgICAgICAgICAgICAgc3JjX2NlbGxzID0gc3JjX2NlbGxzX2NhY2hlLmdldCgoc3JjX2lkLCBzbmFtZSksIFtdKQogICAgICAgICAgICAgICAgaWYgbm90IHNyY19jZWxsczoKICAgICAgICAgICAgICAgICAgICBjb250aW51ZQoKICAgICAgICAgICAgICAgICMgQnVzY2FyIGNvbHVtbmEgZnVlbnRlIHBvciBzZWdtZW50byArIGtleXdvcmQgKHBhcmEgdGFibGFzIG11bHRpLXNlZ21lbnRvKQogICAgICAgICAgICAgICAgc2VnX2xhYmVsICAgICAgID0gY29sX2luZm8uZ2V0KCJzZWdtZW50X2xhYmVsIiwgIiIpCiAgICAgICAgICAgICAgICBvY2N1cnJlbmNlX2luZGV4ID0gY29sX2luZm8uZ2V0KCJvY2N1cnJlbmNlX2luZGV4IiwgMCkKICAgICAgICAgICAgICAgIGNvbXBhbmlvbl9vZmZzZXQgPSBjb2xfaW5mby5nZXQoImNvbXBhbmlvbl9zcmNfb2Zmc2V0IiwgMCkKICAgICAgICAgICAgICAgICMgb2NjdXJyZW5jZV9pbmRleCB5IGNvbXBhbmlvbl9zcmNfb2Zmc2V0IHNlIGxsZW5hbiBjb24gZWwgTUlTTU8KICAgICAgICAgICAgICAgICMgY29udGFkb3IgKHBvc2ljacOzbiBkZW50cm8gZGVsIGJsb3F1ZTogMD1jb2wgYmFzZSwgMT1jb21wYW5pb24gMSwKICAgICAgICAgICAgICAgICMgMj1jb21wYW5pb24gMi4uLikuIFNpIGVzdGEgY29sdW1uYSBlcyB1biBjb21wYW5pb24sIGVsIHBhc28gZGUKICAgICAgICAgICAgICAgICMgY29tcGFuaW9uIChfbmV4dF9jb21wYW5pb25fY29sX2luX3NyYywgbcOhcyBhYmFqbykgWUEgaGFjZSBlc2UKICAgICAgICAgICAgICAgICMgZGVzcGxhemFtaWVudG8gYnVzY2FuZG8gTSQvZWZlY3RvIHJlYWwgZW4gZWwgZnVlbnRlLiBVc2FyCiAgICAgICAgICAgICAgICAjIG9jY3VycmVuY2VfaW5kZXggdGFtYmnDqW4gYXF1w60gcGFyYSBlbGVnaXIgbGEgTnRoIGNvaW5jaWRlbmNpYSBkZQogICAgICAgICAgICAgICAgIyBrd19zcmMgZHVwbGljYSBlbCBkZXNwbGF6YW1pZW50byAtLSB5IHNpIGt3X3NyYyAodW5hIGZlY2hhKSBzZQogICAgICAgICAgICAgICAgIyByZXBpdGUgZW4gZWwgZnVlbnRlIHBvciBjb2luY2lkZW5jaWEgZW4gdW4gYmxvcXVlIG5vIHJlbGFjaW9uYWRvCiAgICAgICAgICAgICAgICAjIChlai4gImN1cnJfcHJldiIgcXVlIHRhbWJpw6luIGFycmFuY2EgMS1lbmVybyksIHRlcm1pbmEgc2FsdGFuZG8KICAgICAgICAgICAgICAgICMgYWwgYmxvcXVlIGVxdWl2b2NhZG8gYW50ZXMgZGUgYXBsaWNhciBlbCBjb21wYW5pb24uIFBvciBlc28gYWPDoQogICAgICAgICAgICAgICAgIyBzaWVtcHJlIHNlIGJ1c2NhIGxhIFBSSU1FUkEgY29pbmNpZGVuY2lhIGRlIGt3X3NyYyBjb21vIGJhc2UuCiAgICAgICAgICAgICAgICBfb2NjX3BhcmFfa3dfc3JjID0gMCBpZiBjb21wYW5pb25fb2Zmc2V0IGVsc2Ugb2NjdXJyZW5jZV9pbmRleAogICAgICAgICAgICAgICAgc3JjX2NvbCA9IF9maW5kX3NyY19jb2xfYnlfc2VnbWVudChzcmNfY2VsbHMsIGt3X3NyYywgc2VnX2xhYmVsLCBfb2NjX3BhcmFfa3dfc3JjKQogICAgICAgICAgICAgICAgaWYgY29tcGFuaW9uX29mZnNldCBhbmQgc3JjX2NvbCBpcyBub3QgTm9uZToKICAgICAgICAgICAgICAgICAgICBzcmNfY29sID0gX25leHRfY29tcGFuaW9uX2NvbF9pbl9zcmMoc3JjX2NlbGxzLCBzcmNfY29sLCBjb21wYW5pb25fb2Zmc2V0KQogICAgICAgICAgICAgICAgaWYgc3JjX2NvbCBpcyBOb25lOgogICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCgogICAgICAgICAgICAgICAgZmlsYV9ibG9xdWVfaW5pY2lvID0gY29sX2luZm8uZ2V0KCJmaWxhX2Jsb3F1ZV9pbmljaW8iLCAwKQogICAgICAgICAgICAgICAgZmlsYV9ibG9xdWVfZmluICAgID0gY29sX2luZm8uZ2V0KCJmaWxhX2Jsb3F1ZV9maW4iKQoKICAgICAgICAgICAgICAgIHN1YjJfZGF0YV9zdGFydCAgPSBjb2xfaW5mby5nZXQoInN1YjJfZGF0YV9zdGFydCIpCiAgICAgICAgICAgICAgICBzdWJfdGFibGVfb2Zmc2V0ID0gY29sX2luZm8uZ2V0KCJzdWJfdGFibGVfb2Zmc2V0IikKCiAgICAgICAgICAgICAgICAjIOKUgOKUgCBSZWdsYSBlc3BlY8OtZmljYTogaG9qYXMgY29uIGRvcyB0YWJsYXMgYW51YWxlcyBhcGlsYWRhcyDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKICAgICAgICAgICAgICAgICMgKGVqLiAiMjMuLSBTZWdtZW50b3MgZGUgdmVudGFzIikuIExhIHRhYmxhIGRlIGFycmliYSBkZWwgZGVzdGlubyBlcwogICAgICAgICAgICAgICAgIyBlbCBwZXLDrW9kbyBhY3R1YWwgeSBOTyBzZSB2YWxpZGEuIExhIGRlIGFiYWpvIHNvbiBsb3MgcGVyw61vZG9zIGRlbAogICAgICAgICAgICAgICAgIyBhw7FvIGFudGVyaW9yLCB5IGNvcnJlc3BvbmRlIGEgbGEgdGFibGEgZGUgQVJSSUJBIGRlbCBhcmNoaXZvIGZ1ZW50ZS4KICAgICAgICAgICAgICAgICMgRWwgZGVzZmFzZSBlbnRyZSBibG9xdWVzIHNlIGNhbGN1bGEgY29tcGFyYW5kbyBlbiBxdcOpIGZpbGEgZXN0w6EgZWwKICAgICAgICAgICAgICAgICMgZW5jYWJlemFkbyBkZSBmZWNoYSBlbiBjYWRhIGFyY2hpdm8sIGFzw60gbm8gZGVwZW5kZSBkZSBmaWxhcyBmaWphcy4KICAgICAgICAgICAgICAgIHRhYmxhX2FwaWxhZGEgICA9IF9wcmVmaWpvX2hvamEoc25hbWUpIGluIEhPSkFTX1RBQkxBX0FOVUFMX0FQSUxBREEKICAgICAgICAgICAgICAgIGZpbGFfaGRyX2Rlc3QgICA9IGNvbF9pbmZvLmdldCgiZmlyc3RfaGVhZGVyX3JvdyIpCiAgICAgICAgICAgICAgICBvZmZzZXRfYXBpbGFkYSAgPSBOb25lCiAgICAgICAgICAgICAgICBpZiB0YWJsYV9hcGlsYWRhIGFuZCBmaWxhX2hkcl9kZXN0IGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgICAgIGZpbGFfaGRyX3NyYyA9IF9maWxhX2t3X2VuX2NvbChzcmNfY2VsbHMsIGt3X3NyYywgc3JjX2NvbCkKICAgICAgICAgICAgICAgICAgICBpZiBmaWxhX2hkcl9zcmMgaXMgbm90IE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgIG9mZnNldF9hcGlsYWRhID0gZmlsYV9oZHJfZGVzdCAtIGZpbGFfaGRyX3NyYwoKICAgICAgICAgICAgICAgICMgUmVhbGluZWFjacOzbiBwb3IgZXRpcXVldGE6IGN1YW5kbyBsYSBwbGFudGlsbGEgZGVsIGFyY2hpdm8gZnVlbnRlCiAgICAgICAgICAgICAgICAjIHRpZW5lIGZpbGFzIGRlIG3DoXMgbyBkZSBtZW5vcyByZXNwZWN0byBhbCBkZXN0aW5vLCBsYSBmaWxhIGkgZGVsCiAgICAgICAgICAgICAgICAjIGRlc3Rpbm8gTk8gY29ycmVzcG9uZGUgYSBsYSBmaWxhIGkgZGVsIGZ1ZW50ZS4gU2UgYnVzY2EgZW4gZWwKICAgICAgICAgICAgICAgICMgZnVlbnRlIGxhIGZpbGEgY29uIGxhIG1pc21hIGV0aXF1ZXRhIGRlbnRybyBkZSB1bmEgdmVudGFuYSBjZXJjYW5hCiAgICAgICAgICAgICAgICAjIHkgc2UgdXNhIGVzYS4gU2kgbGFzIHBsYW50aWxsYXMgZXN0w6FuIGFsaW5lYWRhcyAoY2FzbyBub3JtYWwpIGxhCiAgICAgICAgICAgICAgICAjIGV0aXF1ZXRhIGNhbHphIGVuIGxhIG1pc21hIGZpbGEgeSBlbCBjb21wb3J0YW1pZW50byBubyBjYW1iaWEuCiAgICAgICAgICAgICAgICBfVkVOVEFOQV9BTElORUFDSU9OID0gOAoKICAgICAgICAgICAgICAgIHNyY192YWxzOiBsaXN0W0FueV0gPSBbXQogICAgICAgICAgICAgICAgc3JjX2NvcnI6IGxpc3RbYm9vbF0gPSBbXSAgICMgRmFsc2UgPSBsYSBmaWxhIG5vIGV4aXN0ZSBlbiBlbCBmdWVudGUKICAgICAgICAgICAgICAgIHNyY19za2lwOiBsaXN0W2Jvb2xdID0gW10gICAjIFRydWUgID0gZmlsYSBmdWVyYSBkZSBhbGNhbmNlOiBuaSB2YWxpZGFyIG5pIGVzY3JpYmlyCiAgICAgICAgICAgICAgICBzcmNfdmlhX2J1c3F1ZWRhOiBsaXN0W2Jvb2xdID0gW10gICMgVHJ1ZSA9IG5vIGNhbHrDsyBkaXJlY3RvLCBzZSBidXNjw7MgY2VyY2EKICAgICAgICAgICAgICAgIGZvciBpIGluIHJhbmdlKGxlbih0Z3RfY2VsbHMpKToKICAgICAgICAgICAgICAgICAgICBpZiBmaWxhX2Jsb3F1ZV9maW4gaXMgbm90IE5vbmUgYW5kIG5vdCAoZmlsYV9ibG9xdWVfaW5pY2lvIDw9IGkgPCBmaWxhX2Jsb3F1ZV9maW4pOgogICAgICAgICAgICAgICAgICAgICAgICAjIEVzdGEgZmlsYSBxdWVkYSBmdWVyYSBkZWwgYmxvcXVlIGRvbmRlIHNlIGRldGVjdMOzIGVzdGEKICAgICAgICAgICAgICAgICAgICAgICAgIyBjb2x1bW5hIChlai4gb3RyYSBzdWItdGFibGEgZGVudHJvIGRlIGxhIG1pc21hIGhvamEgcXVlCiAgICAgICAgICAgICAgICAgICAgICAgICMgcmV1c2EgbGEgbWlzbWEgbGV0cmEgZGUgY29sdW1uYSBjb24gb3RybyBzaWduaWZpY2FkbykuCiAgICAgICAgICAgICAgICAgICAgICAgICMgU2UgZGVqYSBwYXJhIHF1ZSBPVFJBIGVudHJhZGEgZGUgY29tcF9jb2xzIChkZXRlY3RhZGEgZW4KICAgICAgICAgICAgICAgICAgICAgICAgIyBlc2Ugb3RybyBibG9xdWUpIHNlIGhhZ2EgY2FyZ28sIHNpIGNvcnJlc3BvbmRlLgogICAgICAgICAgICAgICAgICAgICAgICBzcmNfdmFscy5hcHBlbmQoTm9uZSkKICAgICAgICAgICAgICAgICAgICAgICAgc3JjX2NvcnIuYXBwZW5kKFRydWUpCiAgICAgICAgICAgICAgICAgICAgICAgIHNyY19za2lwLmFwcGVuZChUcnVlKQogICAgICAgICAgICAgICAgICAgICAgICBzcmNfdmlhX2J1c3F1ZWRhLmFwcGVuZChGYWxzZSkKICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICBpZiB0YWJsYV9hcGlsYWRhOgogICAgICAgICAgICAgICAgICAgICAgICAjIFNvbG8gc2UgdmFsaWRhIGxhIHRhYmxhIGluZmVyaW9yIChhw7FvIGFudGVyaW9yKS4gVG9kbyBsbyBxdWUKICAgICAgICAgICAgICAgICAgICAgICAgIyBlc3TDoSBzb2JyZSBzdSBlbmNhYmV6YWRvIGVzIGVsIHBlcsOtb2RvIGFjdHVhbDogc2luIGNvbXBhcmF0aXZvLgogICAgICAgICAgICAgICAgICAgICAgICAjIFkgdW5hIHZleiBxdWUgZWwgZGVzdGlubyBzZSBxdWVkYSBzaW4gZXRpcXVldGEgKGZpbiBkZSBsYQogICAgICAgICAgICAgICAgICAgICAgICAjIHRhYmxhIGluZmVyaW9yLCBlai4gdHJhcyBlbCAiVG90YWwiKSwgdGFtcG9jbyBzZSBjb21wYXJhOgogICAgICAgICAgICAgICAgICAgICAgICAjIGRlIGxvIGNvbnRyYXJpbyBlbCBvZmZzZXQgc2lndWUgYXBsaWPDoW5kb3NlIHNpbiBsw61taXRlIGhhY2lhCiAgICAgICAgICAgICAgICAgICAgICAgICMgYWJham8geSB0ZXJtaW5hIGxleWVuZG8gY29udGVuaWRvIGRlIGxhIGZ1ZW50ZSBxdWUgbm8gdGllbmUKICAgICAgICAgICAgICAgICAgICAgICAgIyBuYWRhIHF1ZSB2ZXIgKG90cmEgdGFibGEsIHVuIHBpZSBkZSBww6FnaW5hLCBldGMuKS4KICAgICAgICAgICAgICAgICAgICAgICAgX2xibF9hcGlsYWRhID0gX25vcm1fbGJsKF9ldGlxdWV0YV9maWxhKHRndF9jZWxsc1tpXSkpCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIG9mZnNldF9hcGlsYWRhIGlzIE5vbmUgb3IgaSA8PSBmaWxhX2hkcl9kZXN0IG9yIG5vdCBfbGJsX2FwaWxhZGE6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBzcmNfdmFscy5hcHBlbmQoTm9uZSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNyY19jb3JyLmFwcGVuZChUcnVlKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgc3JjX3NraXAuYXBwZW5kKFRydWUpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBzcmNfdmlhX2J1c3F1ZWRhLmFwcGVuZChGYWxzZSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgIHNyY19yb3dfaSA9IGkgLSBvZmZzZXRfYXBpbGFkYQogICAgICAgICAgICAgICAgICAgICMgRG9ibGUgc3ViLXRhYmxhOiBmaWxhcyBkZSBsYSBzdWItdGFibGEgaW5mZXJpb3IgZGVsIGRlc3Rpbm8KICAgICAgICAgICAgICAgICAgICAjIHNlIHJlbWFwZWFuIGEgbGFzIGZpbGFzIGRlIGxhIHN1Yi10YWJsYSBzdXBlcmlvciBkZWwgZnVlbnRlLAogICAgICAgICAgICAgICAgICAgICMgUEVSTyBzb2xvIHNpIGxhIGZ1ZW50ZSBubyB0aWVuZSB5YSBkYXRvcyBlbiBsYSBtaXNtYSBmaWxhLgogICAgICAgICAgICAgICAgICAgICMgQ3VhbmRvIGFtYmFzIHN1Yi10YWJsYXMgZXN0w6FuIGVuIGxhcyBtaXNtYXMgZmlsYXMgKGVqLiBub3RhIDg1KSwKICAgICAgICAgICAgICAgICAgICAjIGVsIG9mZnNldCBubyBoYWNlIGZhbHRhIHkgYXBsaWNhcmxvIHJlbWFwZWEgYWwgbHVnYXIgaW5jb3JyZWN0by4KICAgICAgICAgICAgICAgICAgICBlbGlmIHN1YjJfZGF0YV9zdGFydCBhbmQgc3ViX3RhYmxlX29mZnNldCBhbmQgaSA+PSBzdWIyX2RhdGFfc3RhcnQ6CiAgICAgICAgICAgICAgICAgICAgICAgIHJvd19vcmlnID0gc3JjX2NlbGxzW2ldIGlmIDAgPD0gaSA8IGxlbihzcmNfY2VsbHMpIGVsc2UgW10KICAgICAgICAgICAgICAgICAgICAgICAgc3Zfb3JpZyAgPSBfY3Yocm93X29yaWdbc3JjX2NvbF0pIGlmIHNyY19jb2wgPCBsZW4ocm93X29yaWcpIGVsc2UgTm9uZQogICAgICAgICAgICAgICAgICAgICAgICBpZiBzdl9vcmlnIGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgc3JjX3Jvd19pID0gaSAgICAgICAgICAjIGZ1ZW50ZSB0aWVuZSBkYXRvcyBhcXXDrTogbm8gYXBsaWNhciBvZmZzZXQKICAgICAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNyY19yb3dfaSA9IGkgLSBzdWJfdGFibGVfb2Zmc2V0CiAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgc3JjX3Jvd19pID0gaQoKICAgICAgICAgICAgICAgICAgICBsYmxfdCA9IF9ub3JtX2xibChfZXRpcXVldGFfZmlsYSh0Z3RfY2VsbHNbaV0pKQogICAgICAgICAgICAgICAgICAgIHJvd19iID0gc3JjX2NlbGxzW3NyY19yb3dfaV0gaWYgMCA8PSBzcmNfcm93X2kgPCBsZW4oc3JjX2NlbGxzKSBlbHNlIFtdCiAgICAgICAgICAgICAgICAgICAgbGJsX2IgPSBfbm9ybV9sYmwoX2V0aXF1ZXRhX2ZpbGEocm93X2IpKQogICAgICAgICAgICAgICAgICAgIHZpYV9idXNxdWVkYSA9IEZhbHNlCiAgICAgICAgICAgICAgICAgICAgaWYgbGJsX3QgYW5kIGxibF9iICE9IGxibF90OgogICAgICAgICAgICAgICAgICAgICAgICB2aWFfYnVzcXVlZGEgPSBUcnVlCiAgICAgICAgICAgICAgICAgICAgICAgICMgTWlzbWEgZmlsYSwgcGVybyBsYSBldGlxdWV0YSBjYW1iacOzIGRlIHVuYSBwbGFudGlsbGEgYSBvdHJhCiAgICAgICAgICAgICAgICAgICAgICAgICMgKGVqLiAiQ29zdG8gZGUgYWRtaW5pc3RyYWNpw7NuIiBwYXPDsyBhIGxsYW1hcnNlICJHYXN0byBkZQogICAgICAgICAgICAgICAgICAgICAgICAjIGFkbWluaXN0cmFjacOzbiIsIG8gZWwgbWlzbW8gdGV4dG8gcXVlZMOzIHJlb3JkZW5hZG8pLiBTaSBsYXMKICAgICAgICAgICAgICAgICAgICAgICAgIyBldGlxdWV0YXMgY29tcGFydGVuIGxhIG1heW9yw61hIGRlIHN1cyBwYWxhYnJhcywgc2UgYWNlcHRhCiAgICAgICAgICAgICAgICAgICAgICAgICMgY29tbyBsYSBtaXNtYSBmaWxhIHNpbiBuZWNlc2lkYWQgZGUgYnVzY2FyIGVuIG90cmEgcG9zaWNpw7NuCiAgICAgICAgICAgICAgICAgICAgICAgICMg4oCUIGVzIG3DoXMgcm9idXN0byBlbnRyZSBzb2NpZWRhZGVzIHF1ZSBhc3VtaXIgZXN0cnVjdHVyYXMgZGUKICAgICAgICAgICAgICAgICAgICAgICAgIyB0YWJsYSBpZMOpbnRpY2FzLgogICAgICAgICAgICAgICAgICAgICAgICBpZiBsYmxfYiBhbmQgX2V0aXF1ZXRhc19zaW1pbGFyZXMobGJsX3QsIGxibF9iKToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGhhbGxhZGEgPSBzcmNfcm93X2kKICAgICAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgRGVzZmFzZSByZWFsIGRlIGZpbGE6IGJ1c2NhciBsYSBldGlxdWV0YSBjZXJjYSwgZGUgbGEgbcOhcwogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBwcsOzeGltYSBhIGxhIG3DoXMgbGVqYW5hLiBMYSBiw7pzcXVlZGEgdG9sZXJhIFVOQSBmaWxhIGVuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGJsYW5jbyBkZSBwb3IgbWVkaW8gKGVzcGFjaWFkb3Igbm9ybWFsIGFudGVzIGRlIHVuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjICJUb3RhbCIsIHBvciBlamVtcGxvKSwgcGVybyBzZSBkZXRpZW5lIHNpIGVuY3VlbnRyYSBET1MKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgYmxhbmNvcyBzZWd1aWRvczogZXNhIGVzIGxhIHNlw7FhbCByZWFsIGRlICJlc3RvIGVzIG90cmEKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgdGFibGEiIChub3RhcyBjb24gZG9zIHRhYmxhcyBhcGlsYWRhcyByZXBpdGVuIGxhcyBtaXNtYXMKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgZXRpcXVldGFzIOKAlCBjcnV6YXIgZXNlIGJvcmRlIG1lemNsYXLDrWEgYW1ib3MgYmxvcXVlcykuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBoYWxsYWRhID0gTm9uZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgZm9yIHNpZ25vIGluICgtMSwgMSk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgYmxhbmNvc19zZWd1aWRvcyA9IDAKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBmb3IgZCBpbiByYW5nZSgxLCBfVkVOVEFOQV9BTElORUFDSU9OICsgMSk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNhbmQgPSBzcmNfcm93X2kgKyBzaWdubyAqIGQKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgbm90ICgwIDw9IGNhbmQgPCBsZW4oc3JjX2NlbGxzKSk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBsYmxfY2FuZCA9IF9ub3JtX2xibChfZXRpcXVldGFfZmlsYShzcmNfY2VsbHNbY2FuZF0pKQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBub3QgbGJsX2NhbmQ6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBibGFuY29zX3NlZ3VpZG9zICs9IDEKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIGJsYW5jb3Nfc2VndWlkb3MgPj0gMjoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBicmVhayAgICMgZG9zIGJsYW5jb3Mgc2VndWlkb3M6IGJvcmRlIHJlYWwgZGUgdGFibGEKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGJsYW5jb3Nfc2VndWlkb3MgPSAwCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIGxibF9jYW5kID09IGxibF90IG9yIF9ldGlxdWV0YXNfc2ltaWxhcmVzKGxibF90LCBsYmxfY2FuZCk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBoYWxsYWRhID0gY2FuZAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgYnJlYWsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBoYWxsYWRhIGlzIG5vdCBOb25lOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgICAgICAgICAgICAgICAgICBpZiBoYWxsYWRhIGlzIE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBzcmNfdmFscy5hcHBlbmQoTm9uZSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNyY19jb3JyLmFwcGVuZChGYWxzZSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNyY19za2lwLmFwcGVuZChGYWxzZSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNyY192aWFfYnVzcXVlZGEuYXBwZW5kKFRydWUpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICBzcmNfcm93X2kgPSBoYWxsYWRhCgogICAgICAgICAgICAgICAgICAgIHJvd19zID0gc3JjX2NlbGxzW3NyY19yb3dfaV0gaWYgMCA8PSBzcmNfcm93X2kgPCBsZW4oc3JjX2NlbGxzKSBlbHNlIFtdCiAgICAgICAgICAgICAgICAgICAgc3YgICAgPSBfY3Yocm93X3Nbc3JjX2NvbF0pIGlmIHNyY19jb2wgPCBsZW4ocm93X3MpIGVsc2UgTm9uZQogICAgICAgICAgICAgICAgICAgIHNyY192YWxzLmFwcGVuZChzdiBpZiBpc2luc3RhbmNlKHN2LCAoaW50LCBmbG9hdCkpIGVsc2UgTm9uZSkKICAgICAgICAgICAgICAgICAgICBzcmNfY29yci5hcHBlbmQoVHJ1ZSkKICAgICAgICAgICAgICAgICAgICBzcmNfc2tpcC5hcHBlbmQoRmFsc2UpCiAgICAgICAgICAgICAgICAgICAgc3JjX3ZpYV9idXNxdWVkYS5hcHBlbmQodmlhX2J1c3F1ZWRhKQoKICAgICAgICAgICAgICAgIHdyaXRlX3ZhbHM6IGxpc3RbQW55XSA9IFtdCiAgICAgICAgICAgICAgICBmb3IgaSwgdiBpbiBlbnVtZXJhdGUoc3JjX3ZhbHMpOgogICAgICAgICAgICAgICAgICAgIGlmIHNyY19za2lwW2ldOgogICAgICAgICAgICAgICAgICAgICAgICAjIEZ1ZXJhIGRlbCBhbGNhbmNlIGRlIGxhIG5vdGE6IG5vIHNlIHRvY2EgbGEgY2VsZGEuCiAgICAgICAgICAgICAgICAgICAgICAgIHdyaXRlX3ZhbHMuYXBwZW5kKE5vbmUpCiAgICAgICAgICAgICAgICAgICAgZWxpZiBfaXNfZm9ybXVsYSh0Z3RfY2VsbHNbaV0sIGRlc3RfY29sKToKICAgICAgICAgICAgICAgICAgICAgICAgd3JpdGVfdmFscy5hcHBlbmQoTm9uZSkKICAgICAgICAgICAgICAgICAgICBlbGlmIG5vdCBzcmNfY29ycltpXToKICAgICAgICAgICAgICAgICAgICAgICAgIyBMYSBmaWxhIG5vIGV4aXN0ZSBlbiBlbCBhcmNoaXZvIGZ1ZW50ZTogbm8gc2UgaW52ZW50YSB1bgogICAgICAgICAgICAgICAgICAgICAgICAjIHZhbG9yIG5pIHNlIHBpc2EgZWwgcXVlIHlhIGVzdMOhLiBRdWVkYSBwYXJhIHJldmlzacOzbiBtYW51YWwuCiAgICAgICAgICAgICAgICAgICAgICAgIHdyaXRlX3ZhbHMuYXBwZW5kKE5vbmUpCiAgICAgICAgICAgICAgICAgICAgZWxpZiB2IGlzIE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgICMgU2kgbGEgZnVlbnRlIGVzIE5vbmUgcGVybyBlbCBkZXN0aW5vIHRpZW5lIHZhbG9yIG51bcOpcmljbywgZXNjcmliaXIgMAogICAgICAgICAgICAgICAgICAgICAgICAjIHBhcmEgbGltcGlhciB2YWxvcmVzIGVycsOzbmVvcyBwcmV2aW9zIGVuIFdvcmtpdmEKICAgICAgICAgICAgICAgICAgICAgICAgZGVzdF9jdiA9IF9jdih0Z3RfY2VsbHNbaV1bZGVzdF9jb2xdKSBpZiBkZXN0X2NvbCA8IGxlbih0Z3RfY2VsbHNbaV0pIGVsc2UgTm9uZQogICAgICAgICAgICAgICAgICAgICAgICB3cml0ZV92YWxzLmFwcGVuZCgwIGlmIGlzaW5zdGFuY2UoZGVzdF9jdiwgKGludCwgZmxvYXQpKSBhbmQgZGVzdF9jdiAhPSAwIGVsc2UgTm9uZSkKICAgICAgICAgICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgICAgICAgICBkZXN0X2N2ID0gX2N2KHRndF9jZWxsc1tpXVtkZXN0X2NvbF0pIGlmIGRlc3RfY29sIDwgbGVuKHRndF9jZWxsc1tpXSkgZWxzZSBOb25lCiAgICAgICAgICAgICAgICAgICAgICAgIF9kZXN0X3ZhY2lvID0gZGVzdF9jdiBpcyBOb25lIG9yIChpc2luc3RhbmNlKGRlc3RfY3YsIHN0cikgYW5kIG5vdCBkZXN0X2N2LnN0cmlwKCkpCiAgICAgICAgICAgICAgICAgICAgICAgICMgU2kgZWwgZGVzdGlubyBlc3TDoSBSRUFMTUVOVEUgZW4gYmxhbmNvLCBwdWVkZSBzZXIgdW5hIGZpbGEKICAgICAgICAgICAgICAgICAgICAgICAgIyB0w610dWxvL3N1YnTDrXR1bG8gc2luIGRhdG8gcHJvcGlvIChlai4gIkRldWRvcmVzIHZhcmlvcyIgYW50ZXMKICAgICAgICAgICAgICAgICAgICAgICAgIyBkZSAiRGV1ZG9yZXMgdmFyaW9zICgqKS4iKSwgbyBwdWVkZSBzZXIgdW5hIGZpbGEgZGUgZGF0b3MgcmVhbAogICAgICAgICAgICAgICAgICAgICAgICAjIHF1ZSBudW5jYSBzZSBoYWLDrWEgbGxlbmFkby4gTGEgZGlmZXJlbmNpYTogdW5hIGZpbGEgdMOtdHVsbyBOVU5DQQogICAgICAgICAgICAgICAgICAgICAgICAjIGNhbHphIGNvbiB1biB2YWxvciBudW3DqXJpY28gcmVhbCB5IERJU1RJTlRPIERFIENFUk8gZW4gZWwgZnVlbnRlCiAgICAgICAgICAgICAgICAgICAgICAgICMgKGFow60gYXJyaWJhIHlhIGhhYnLDrWEgZW50cmFkbyBlbiAidiBpcyBOb25lIjsgeSB1biAwIG5vIHNpcnZlIGRlCiAgICAgICAgICAgICAgICAgICAgICAgICMgc2XDsWFsIHBvcnF1ZSBtdWNoYXMgZmlsYXMgdMOtdHVsby9zaW4gYWN0aXZpZGFkIHRhbWJpw6luIHRyYWVuIDAKICAgICAgICAgICAgICAgICAgICAgICAgIyBlbiBlbCBmdWVudGUgc2luIHNlciB1biBlcnJvcikgLS0gYXPDrSBxdWUgc2kgbGxlZ2Ftb3MgYXF1w60gY29uCiAgICAgICAgICAgICAgICAgICAgICAgICMgdiAhPSAwLCBsYSBmaWxhIFPDjSBlcyBkZSBkYXRvcyAtLSBzYWx2byBxdWUgZWwgZW1wYXJlamFtaWVudG8KICAgICAgICAgICAgICAgICAgICAgICAgIyBoYXlhIHNpZG8gcG9yIGLDunNxdWVkYSBhcHJveGltYWRhIChub21icmUgcGFyZWNpZG8sIG5vIGlkw6ludGljbyksCiAgICAgICAgICAgICAgICAgICAgICAgICMgZG9uZGUgU8ONIGV4aXN0ZSByaWVzZ28gcmVhbCBkZSBoYWJlciBlbmNvbnRyYWRvIGxhIGZpbGEKICAgICAgICAgICAgICAgICAgICAgICAgIyBlcXVpdm9jYWRhIHkgY29udmllbmUgbm8gZXNjcmliaXIgYSBjaWVnYXMuCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIF9kZXN0X3ZhY2lvIGFuZCAoc3JjX3ZpYV9idXNxdWVkYVtpXSBvciB2ID09IDApOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgd3JpdGVfdmFscy5hcHBlbmQoTm9uZSkKICAgICAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIHdyaXRlX3ZhbHMuYXBwZW5kKHYpCgogICAgICAgICAgICAgICAgbiA9IHN1bSgxIGZvciB2IGluIChzcmNfdmFscyBpZiBwYXJhbXMuZHJ5X3J1biBlbHNlIHdyaXRlX3ZhbHMpCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIHYgaXMgbm90IE5vbmUpCiAgICAgICAgICAgICAgICBpZiBuID09IDA6CiAgICAgICAgICAgICAgICAgICAgY29udGludWUKCiAgICAgICAgICAgICAgICBpZiBub3QgcGFyYW1zLmRyeV9ydW46CiAgICAgICAgICAgICAgICAgICAgIyBDb2x1bW5hcyBkZSBCQUxBTkNFOiBzb2xvIGVzY3JpYmlyIGVuIG1lcyAwMyAocmVzdHJpY2Npw7NuIGNvbnRhYmxlKQogICAgICAgICAgICAgICAgICAgICMgRUVSUiwgcXVhcnRlciB5IHByZXZfcGVyaW9kIHNlIGVzY3JpYmVuIGVuIGN1YWxxdWllciBtZXMKICAgICAgICAgICAgICAgICAgICBpZiBjb2xfdHlwZSA9PSAiYmFsIiBhbmQgbW0gIT0gIjAzIjoKICAgICAgICAgICAgICAgICAgICAgICAgc2hlZXRfcmVwb3J0LnNldGRlZmF1bHQoImNvbHNfc2tpcHBlZF9iYWxfcmVzdHJpY3Rpb24iLCBbXSkuYXBwZW5kKAogICAgICAgICAgICAgICAgICAgICAgICAgICAgX2NvbF9sZXR0ZXIoZGVzdF9jb2wpCiAgICAgICAgICAgICAgICAgICAgICAgICkKICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICBvaywgbW90aXZvID0gYXdhaXQgX3dyaXRlX2NvbHVtbigKICAgICAgICAgICAgICAgICAgICAgICAgcGFyYW1zLnNwcmVhZHNoZWV0X2lkLCBzaWRfdCwgZGVzdF9jb2wsIHdyaXRlX3ZhbHMKICAgICAgICAgICAgICAgICAgICApCiAgICAgICAgICAgICAgICAgICAgaWYgb2s6CiAgICAgICAgICAgICAgICAgICAgICAgIHNoZWV0X3JlcG9ydFsiY29sc193cml0dGVuIl0gKz0gMQogICAgICAgICAgICAgICAgICAgICAgICByZXBvcnRbInRvdGFsX2NvbHNfd3JpdHRlbiJdICs9IDEKICAgICAgICAgICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgICAgICAgICBzaGVldF9yZXBvcnQuc2V0ZGVmYXVsdCgiY29sc19mYWlsZWQiLCBbXSkuYXBwZW5kKHsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICJjb2wiOiBfY29sX2xldHRlcihkZXN0X2NvbCksICJtb3Rpdm8iOiBtb3Rpdm8sCiAgICAgICAgICAgICAgICAgICAgICAgIH0pCiAgICAgICAgICAgICAgICAgICAgICAgIHJlcG9ydFsic2hlZXRzX2ZhaWxlZCJdLmFwcGVuZCh7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAic2hlZXQiOiBzbmFtZSwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICJlcnJvciI6IGYiQ29sIHtfY29sX2xldHRlcihkZXN0X2NvbCl9OiB7bW90aXZvfSIsCiAgICAgICAgICAgICAgICAgICAgICAgIH0pCiAgICAgICAgICAgICAgICAgICAgICAgIHJlcG9ydFsidG90YWxfY29sc19mYWlsZWQiXSArPSAxCiAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgIGVsc2U6CiAgICAgICAgICAgICAgICAgICAgIyBNb2RvIHZhbGlkYWNpw7NuCiAgICAgICAgICAgICAgICAgICAgZXF1YWwsIGRpZmYsIHNpbl9jb3JyLCBzYW1wbGVzLCBmaWxhc19kZXQgPSAwLCAwLCAwLCBbXSwgW10KICAgICAgICAgICAgICAgICAgICBmb3IgaSBpbiByYW5nZShsZW4oc3JjX3ZhbHMpKToKICAgICAgICAgICAgICAgICAgICAgICAgcm93X3QgPSB0Z3RfY2VsbHNbaV0KICAgICAgICAgICAgICAgICAgICAgICAgaWYgc3JjX3NraXBbaV06CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICBpZiBub3Qgc3JjX2NvcnJbaV06CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIExhIGZpbGEgbm8gZXhpc3RlIGVuIGVsIGFyY2hpdm8gZnVlbnRlLiBTZSByZXBvcnRhIHBhcmEKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgcmV2aXNpw7NuIG1hbnVhbCBlbiBsdWdhciBkZSBkZXNjYXJ0YXJsYSBlbiBzaWxlbmNpby4KICAgICAgICAgICAgICAgICAgICAgICAgICAgIF9jID0gX2N2KHJvd190W2Rlc3RfY29sXSkgaWYgZGVzdF9jb2wgPCBsZW4ocm93X3QpIGVsc2UgTm9uZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgbm90IGlzaW5zdGFuY2UoX2MsIChpbnQsIGZsb2F0KSkgb3IgX2MgPT0gMDoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIEVuY2FiZXphZG9zIChmZWNoYXMsICJNJCIpLCB0ZXh0byB5IGNlbGRhcyB2YWPDrWFzIG8gZW4KICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGNlcm8gbm8gc29uIGNhbmRpZGF0b3MgYSBjb21wYXJhY2nDs246IG5vIHNvbiBoYWxsYXpnby4KICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgc2luX2NvcnIgKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgcGFyYW1zLmRldGFsbGVfZmlsYXM6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZmlsYXNfZGV0LmFwcGVuZCh7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJmaWxhIjogICAgIGkgKyAxLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZXRpcXVldGEiOiBfZXRpcXVldGFfZmlsYShyb3dfdCksCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJkZXN0aW5vIjogIF9jLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZnVlbnRlIjogICBOb25lLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZXN0YWRvIjogICAiU0lOIENPUlJFU1BPTkRFTkNJQSIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgfSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgICAgIHYgPSBzcmNfdmFsc1tpXQogICAgICAgICAgICAgICAgICAgICAgICBpZiB2IGlzIE5vbmU6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICBjdXIgPSBfY3Yocm93X3RbZGVzdF9jb2xdKSBpZiBkZXN0X2NvbCA8IGxlbihyb3dfdCkgZWxzZSBOb25lCiAgICAgICAgICAgICAgICAgICAgICAgIF9jdXJfdmFjaW8gPSBjdXIgaXMgTm9uZSBvciAoaXNpbnN0YW5jZShjdXIsIHN0cikgYW5kIG5vdCBjdXIuc3RyaXAoKSkKICAgICAgICAgICAgICAgICAgICAgICAgaWYgX2N1cl92YWNpbzoKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgRWwgZGVzdGlubyBlc3TDoSBSRUFMTUVOVEUgZW4gYmxhbmNvIChubyAiMCIsIG5hZGEgZXNjcml0bykuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIFB1ZWRlIHNlciB1bmEgZmlsYSB0w610dWxvL3N1YnTDrXR1bG8gc2luIGRhdG8gcHJvcGlvIChlai4KICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgIkRldWRvcmVzIHZhcmlvcyIgYW50ZXMgZGUgIkRldWRvcmVzIHZhcmlvcyAoKikuIiksIHF1ZSBubwogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyB0aWVuZSBuYWRhIHByb3BpbyBxdWUgY29tcGFyYXIgLS0gbyBwdWVkZSBzZXIgdW5hIGZpbGEgZGUKICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgZGF0b3MgcmVhbCBxdWUgbnVuY2Egc2UgbGxlZ8OzIGEgbGxlbmFyLiBDb21vIGxsZWdhbW9zIGhhc3RhCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGFjw6EgY29uIHVuIHZhbG9yIG51bcOpcmljbyByZWFsIGVuIGVsIGZ1ZW50ZSAodiksIHVuYSBmaWxhCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIHTDrXR1bG8gZGUgdmVyZGFkIG51bmNhIHBvZHLDrWEgY2FsemFyIGNvbiB1biBuw7ptZXJvIERJU1RJTlRPCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIERFIENFUk8gKGhhYnLDrWEgcXVlZGFkbyBmdWVyYSBtw6FzIGFycmliYSwgZW4gInYgaXMgTm9uZSI7IHVuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIDAgbm8gc2lydmUgZGUgc2XDsWFsIHBvcnF1ZSBtdWNoYXMgZmlsYXMgdMOtdHVsbyBvIHNpbgogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBhY3RpdmlkYWQgdGFtYmnDqW4gdHJhZW4gMCBlbiBlbCBmdWVudGUsIHNpbiBzZXIgdW4gZXJyb3IpLgogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBBc8OtIHF1ZSBzaSBlbCBlbXBhcmVqYW1pZW50byBmdWUgRVhBQ1RPIChtaXNtYSBmaWxhLCBtaXNtbwogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBub21icmUsIHNpbiB0ZW5lciBxdWUgYWRpdmluYXIpIFkgdiAhPSAwLCBubyBoYXkgYW1iaWfDvGVkYWQ6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGVzIHVuIGhhbGxhemdvIHJlYWwsIG5vIHVuIHTDrXR1bG8uIFNpIGZ1ZSBwb3IgYsO6c3F1ZWRhCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIGFwcm94aW1hZGEgc8OtIHB1ZWRlIGhhYmVyIGVuY29udHJhZG8gbGEgZmlsYSBlcXVpdm9jYWRhLCBhc8OtCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAjIHF1ZSBzZSByZXBvcnRhIGFwYXJ0ZSBwYXJhIHJldmlzacOzbiBtYW51YWwgZW4gbHVnYXIgZGUgZGFybG8KICAgICAgICAgICAgICAgICAgICAgICAgICAgICMgY29tbyBoYWxsYXpnbyBkaXJlY3RvLiBTaSB2ID09IDAsIGVuIGN1YWxxdWllcmEgZGUgbG9zIGRvcwogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBjYXNvcywgbm8gc2UgcmVwb3J0YSBuYWRhIChtaXNtbyBjcml0ZXJpbyBxdWUgIlNJTgogICAgICAgICAgICAgICAgICAgICAgICAgICAgIyBDT1JSRVNQT05ERU5DSUEiIG3DoXMgYXJyaWJhOiB1biBjZXJvIG5vIGVzIGNhbmRpZGF0bykuCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiB2ID09IDA6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIHNyY192aWFfYnVzcXVlZGFbaV06CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgc2luX2NvcnIgKz0gMQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIGlmIHBhcmFtcy5kZXRhbGxlX2ZpbGFzOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBmaWxhc19kZXQuYXBwZW5kKHsKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJmaWxhIjogICAgIGkgKyAxLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImV0aXF1ZXRhIjogX2V0aXF1ZXRhX2ZpbGEocm93X3QpLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImRlc3Rpbm8iOiAgY3VyLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImZ1ZW50ZSI6ICAgdiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJlc3RhZG8iOiAgICJSRVZJU0FSIiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgfSkKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgICAgICAgICAgZGlmZiArPSAxCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBsZW4oc2FtcGxlcykgPCBwYXJhbXMubWF4X2VqZW1wbG9zOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNhbXBsZXMuYXBwZW5kKHsiZmlsYSI6IGkgKyAxLCAiZGVzdGlubyI6IGN1ciwgImZ1ZW50ZSI6IHZ9KQogICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgcGFyYW1zLmRldGFsbGVfZmlsYXM6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgZmlsYXNfZGV0LmFwcGVuZCh7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJmaWxhIjogICAgIGkgKyAxLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZXRpcXVldGEiOiBfZXRpcXVldGFfZmlsYShyb3dfdCksCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJkZXN0aW5vIjogIGN1ciwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImZ1ZW50ZSI6ICAgdiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImVzdGFkbyI6ICAgIkhBTExBWkdPIiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB9KQogICAgICAgICAgICAgICAgICAgICAgICAgICAgY29udGludWUKICAgICAgICAgICAgICAgICAgICAgICAgY3VyX251bSA9IGZsb2F0KGN1cikgaWYgaXNpbnN0YW5jZShjdXIsIChpbnQsIGZsb2F0KSkgZWxzZSBOb25lCiAgICAgICAgICAgICAgICAgICAgICAgICMgVG9sZXJhbmNpYSAxLjAwMCBwZXNvczogbW9udG9zIHNlIHByZXNlbnRhbiBlbiBNJCwKICAgICAgICAgICAgICAgICAgICAgICAgIyBkaWZlcmVuY2lhcyBtZW5vcmVzIGEgMS4wMDAgc29uIGluc2lnbmlmaWNhbnRlcyAocmVkb25kZW8pCiAgICAgICAgICAgICAgICAgICAgICAgIGlmIGN1cl9udW0gaXMgbm90IE5vbmUgYW5kIGFicyhjdXJfbnVtIC0gZmxvYXQodikpIDwgMTAwMDoKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGVxdWFsICs9IDEKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGVzdGFkbyA9ICJPSyIKICAgICAgICAgICAgICAgICAgICAgICAgZWxzZToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGRpZmYgICs9IDEKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGVzdGFkbyA9ICJIQUxMQVpHTyIgaWYgY3VyX251bSBpcyBub3QgTm9uZSBlbHNlICJOTyBQUk9DRVNBRE8iCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBpZiBsZW4oc2FtcGxlcykgPCBwYXJhbXMubWF4X2VqZW1wbG9zOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHNhbXBsZXMuYXBwZW5kKHsiZmlsYSI6IGkgKyAxLCAiZGVzdGlubyI6IGN1ciwgImZ1ZW50ZSI6IHZ9KQogICAgICAgICAgICAgICAgICAgICAgICBpZiBwYXJhbXMuZGV0YWxsZV9maWxhczoKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGZpbGFzX2RldC5hcHBlbmQoewogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJmaWxhIjogICAgIGkgKyAxLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJldGlxdWV0YSI6IF9ldGlxdWV0YV9maWxhKHJvd190KSwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZGVzdGlubyI6ICBjdXIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgImZ1ZW50ZSI6ICAgdiwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAiZXN0YWRvIjogICBlc3RhZG8sCiAgICAgICAgICAgICAgICAgICAgICAgICAgICB9KQoKICAgICAgICAgICAgICAgICAgICBjb21wOiBkaWN0W3N0ciwgQW55XSA9IHsKICAgICAgICAgICAgICAgICAgICAgICAgImNvbCI6ICAgICAgICAgICAgX2NvbF9sZXR0ZXIoZGVzdF9jb2wpLAogICAgICAgICAgICAgICAgICAgICAgICAidGlwbyI6ICAgICAgICAgICBjb2xfdHlwZSwKICAgICAgICAgICAgICAgICAgICAgICAgInZhbG9yZXNfZnVlbnRlIjogbiwKICAgICAgICAgICAgICAgICAgICAgICAgImlndWFsZXMiOiAgICAgICAgZXF1YWwsCiAgICAgICAgICAgICAgICAgICAgICAgICJkaXN0aW50b3MiOiAgICAgIGRpZmYsCiAgICAgICAgICAgICAgICAgICAgfQogICAgICAgICAgICAgICAgICAgIGlmIHNpbl9jb3JyOgogICAgICAgICAgICAgICAgICAgICAgICBjb21wWyJzaW5fY29ycmVzcG9uZGVuY2lhIl0gPSBzaW5fY29ycgogICAgICAgICAgICAgICAgICAgIGlmIHNhbXBsZXM6CiAgICAgICAgICAgICAgICAgICAgICAgIGNvbXBbImVqZW1wbG9zX2Rpc3RpbnRvcyJdID0gc2FtcGxlcwogICAgICAgICAgICAgICAgICAgIGlmIHBhcmFtcy5kZXRhbGxlX2ZpbGFzOgogICAgICAgICAgICAgICAgICAgICAgICBrd19hY3RpdmUgPSB7CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAiYmFsIjoga3dfYmFsLCAiZWVyciI6IGt3X2VlcnIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAicXVhcnRlciI6IGt3X3F1YXJ0ZXIsICJwcmV2X3BlcmlvZCI6IGt3X3ByZXYsCiAgICAgICAgICAgICAgICAgICAgICAgIH0uZ2V0KGNvbF90eXBlLCAiIikKICAgICAgICAgICAgICAgICAgICAgICAgdGV4dG9zOiBsaXN0W3N0cl0gPSBbXQogICAgICAgICAgICAgICAgICAgICAgICBmb3Igcm93X2ggaW4gdGd0X2NlbGxzWzo4XToKICAgICAgICAgICAgICAgICAgICAgICAgICAgIGZvciBjX2ggaW4gKGRlc3RfY29sLCBkZXN0X2NvbCAtIDEsIGRlc3RfY29sIC0gMik6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgMCA8PSBjX2ggPCBsZW4ocm93X2gpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB0ID0gX2N2KHJvd19oW2NfaF0pCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIHMgPSBzdHIodCkuc3RyaXAoKSBpZiB0IGlzIG5vdCBOb25lIGVsc2UgIiIKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaWYgKHMgYW5kIHMgbm90IGluICgiTSQiLCAiQWdydXBhZG9yIikKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBhbmQgbm90IHJlLmZ1bGxtYXRjaChyIlxkezR9LVxkezJ9LVxkezJ9IiwgcykKICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBhbmQgKG5vdCBrd19hY3RpdmUgb3Iga3dfYWN0aXZlIG5vdCBpbiBzLmxvd2VyKCkpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgYW5kIHMgbm90IGluIHRleHRvcyk6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB0ZXh0b3MuYXBwZW5kKHMpCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBicmVhawogICAgICAgICAgICAgICAgICAgICAgICBjb21wWyJjb250ZXh0byJdID0gIiAiLmpvaW4odGV4dG9zKQogICAgICAgICAgICAgICAgICAgICAgICBjb21wWyJmaWxhcyJdICAgID0gZmlsYXNfZGV0CgogICAgICAgICAgICAgICAgICAgIHNoZWV0X3JlcG9ydC5zZXRkZWZhdWx0KCJjb21wYXJhY2lvbiIsIFtdKS5hcHBlbmQoY29tcCkKICAgICAgICAgICAgICAgICAgICBzaGVldF9yZXBvcnRbImNvbHNfd3JpdHRlbiJdICs9IDEKICAgICAgICAgICAgICAgICAgICByZXBvcnRbInRvdGFsX2NlbGxzX2VxdWFsIl0gPSByZXBvcnQuZ2V0KCJ0b3RhbF9jZWxsc19lcXVhbCIsIDApICsgZXF1YWwKICAgICAgICAgICAgICAgICAgICByZXBvcnRbInRvdGFsX2NlbGxzX2RpZmYiXSAgPSByZXBvcnQuZ2V0KCJ0b3RhbF9jZWxsc19kaWZmIiwgMCkgKyBkaWZmCiAgICAgICAgICAgICAgICAgICAgcmVwb3J0WyJ0b3RhbF9jb2xzX3dyaXR0ZW4iXSArPSAxCgogICAgICAgICAgICByZXBvcnRbInNoZWV0c19wcm9jZXNzZWQiXS5hcHBlbmQoc2hlZXRfcmVwb3J0KQoKICAgICAgICBpZiBwYXJhbXMuZHJ5X3J1bjoKICAgICAgICAgICAgcmVwb3J0WyJtZXNzYWdlIl0gPSAoCiAgICAgICAgICAgICAgICAiTU9ETyBEUlktUlVOOiBObyBzZSBlc2NyaWJpw7MgbmFkYS4gIgogICAgICAgICAgICAgICAgIkxsYW1hIGNvbiBkcnlfcnVuPUZhbHNlIHBhcmEgYXBsaWNhciBsb3MgY2FtYmlvcy4iCiAgICAgICAgICAgICkKCiAgICAgICAgcmV0dXJuIGpzb24uZHVtcHMocmVwb3J0LCBpbmRlbnQ9MiwgZW5zdXJlX2FzY2lpPUZhbHNlKQogICAgZXhjZXB0IEV4Y2VwdGlvbiBhcyBlOgogICAgICAgIHJldHVybiBfaGFuZGxlX2Vycm9yKGUpCgoKIyDilIDilIDilIAgOS4gVkVSSUZJQ0FSIFNVTUFTIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgAoKY2xhc3MgVmVyaWZ5U3Vtc0lucHV0KEJhc2VNb2RlbCk6CiAgICBtb2RlbF9jb25maWcgPSBDb25maWdEaWN0KHN0cl9zdHJpcF93aGl0ZXNwYWNlPVRydWUpCiAgICBzcHJlYWRzaGVldF9pZDogc3RyICAgICAgID0gRmllbGQoLi4uKQogICAgc2hlZXRfbmFtZTogICAgIHN0ciAgICAgICA9IEZpZWxkKC4uLikKICAgIHN1bV9jb2w6ICAgICAgICBpbnQgICAgICAgPSBGaWVsZCguLi4sIGdlPTApCiAgICBkZXRhaWxfY29sczogICAgbGlzdFtpbnRdID0gRmllbGQoLi4uKQogICAgdG9sZXJhbmNlOiAgICAgIGZsb2F0ICAgICA9IEZpZWxkKGRlZmF1bHQ9MS4wLCBnZT0wKQogICAgaGVhZGVyX3Jvd3M6ICAgIGludCAgICAgICA9IEZpZWxkKGRlZmF1bHQ9NSwgZ2U9MCkKCgpAbWNwLnRvb2wobmFtZT0id29ya2l2YV92ZXJpZnlfc3VtcyIsCiAgICAgICAgICBhbm5vdGF0aW9ucz17InJlYWRPbmx5SGludCI6IFRydWUsICJkZXN0cnVjdGl2ZUhpbnQiOiBGYWxzZSwKICAgICAgICAgICAgICAgICAgICAgICAiaWRlbXBvdGVudEhpbnQiOiBUcnVlLCAib3BlbldvcmxkSGludCI6IFRydWV9KQphc3luYyBkZWYgd29ya2l2YV92ZXJpZnlfc3VtcyhwYXJhbXM6IFZlcmlmeVN1bXNJbnB1dCkgLT4gc3RyOgogICAgIiIiVmVyaWZpY2EgYXJpdG3DqXRpY2FtZW50ZSBzdWJ0b3RhbGVzIHkgdG90YWxlcyBkZSB1bmEgaG9qYS4iIiIKICAgIHRyeToKICAgICAgICBzaGVldHMgPSBhd2FpdCBfZ2V0X3NoZWV0cyhwYXJhbXMuc3ByZWFkc2hlZXRfaWQpCiAgICAgICAgc2lkICAgID0gc2hlZXRzLmdldChwYXJhbXMuc2hlZXRfbmFtZSkKICAgICAgICBpZiBub3Qgc2lkOgogICAgICAgICAgICByZXR1cm4gZiJFcnJvcjogSG9qYSAne3BhcmFtcy5zaGVldF9uYW1lfScgbm8gZW5jb250cmFkYS4iCiAgICAgICAgY2VsbHMgICAgPSBhd2FpdCBfcmVhZF9zaGVldF9jZWxscyhwYXJhbXMuc3ByZWFkc2hlZXRfaWQsIHNpZCkKICAgICAgICBwYXNzX2NudCA9IGZhaWxfY250ID0gMAogICAgICAgIGZhaWx1cmVzOiBsaXN0W2RpY3RdID0gW10KICAgICAgICBmb3IgaSwgcm93IGluIGVudW1lcmF0ZShjZWxsc1twYXJhbXMuaGVhZGVyX3Jvd3M6XSwgc3RhcnQ9cGFyYW1zLmhlYWRlcl9yb3dzKToKICAgICAgICAgICAgdG90YWxfdmFsID0gX2N2KHJvd1twYXJhbXMuc3VtX2NvbF0pIGlmIHBhcmFtcy5zdW1fY29sIDwgbGVuKHJvdykgZWxzZSBOb25lCiAgICAgICAgICAgIGlmIG5vdCBpc2luc3RhbmNlKHRvdGFsX3ZhbCwgKGludCwgZmxvYXQpKToKICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgIGRldGFpbF9zdW0gPSBzdW0oCiAgICAgICAgICAgICAgICAoX2N2KHJvd1tkY10pIG9yIDApIGZvciBkYyBpbiBwYXJhbXMuZGV0YWlsX2NvbHMKICAgICAgICAgICAgICAgIGlmIGRjIDwgbGVuKHJvdykgYW5kIGlzaW5zdGFuY2UoX2N2KHJvd1tkY10pLCAoaW50LCBmbG9hdCkpCiAgICAgICAgICAgICkKICAgICAgICAgICAgbGFiZWwgPSBzdHIoX2N2KHJvd1sxXSkgaWYgbGVuKHJvdykgPiAxIGVsc2UgZiJmaWxhIHtpKzF9Iikgb3IgZiJmaWxhIHtpKzF9IgogICAgICAgICAgICBkaWZmICA9IGFicyh0b3RhbF92YWwgLSBkZXRhaWxfc3VtKQogICAgICAgICAgICBpZiBkaWZmIDw9IHBhcmFtcy50b2xlcmFuY2U6CiAgICAgICAgICAgICAgICBwYXNzX2NudCArPSAxCiAgICAgICAgICAgIGVsc2U6CiAgICAgICAgICAgICAgICBmYWlsX2NudCArPSAxCiAgICAgICAgICAgICAgICBmYWlsdXJlcy5hcHBlbmQoewogICAgICAgICAgICAgICAgICAgICJyb3ciOiBpICsgMSwgImxhYmVsIjogbGFiZWwsCiAgICAgICAgICAgICAgICAgICAgImV4cGVjdGVkIjogcm91bmQoZGV0YWlsX3N1bSwgMiksCiAgICAgICAgICAgICAgICAgICAgImFjdHVhbCI6ICAgcm91bmQodG90YWxfdmFsLCAyKSwKICAgICAgICAgICAgICAgICAgICAiZGlmZiI6ICAgICByb3VuZChkaWZmLCAyKSwKICAgICAgICAgICAgICAgIH0pCiAgICAgICAgcmV0dXJuIGpzb24uZHVtcHMoewogICAgICAgICAgICAic3ByZWFkc2hlZXRfaWQiOiBwYXJhbXMuc3ByZWFkc2hlZXRfaWQsCiAgICAgICAgICAgICJzaGVldF9uYW1lIjogICAgIHBhcmFtcy5zaGVldF9uYW1lLAogICAgICAgICAgICAic3RhdHVzIjogICAgICAgICAiT0siIGlmIGZhaWxfY250ID09IDAgZWxzZSAiRElGRVJFTkNJQVMgRU5DT05UUkFEQVMiLAogICAgICAgICAgICAicGFzc19jb3VudCI6ICAgICBwYXNzX2NudCwgImZhaWxfY291bnQiOiBmYWlsX2NudCwKICAgICAgICAgICAgInRvbGVyYW5jZSI6ICAgICAgcGFyYW1zLnRvbGVyYW5jZSwgImZhaWx1cmVzIjogZmFpbHVyZXMsCiAgICAgICAgfSwgaW5kZW50PTIsIGVuc3VyZV9hc2NpaT1GYWxzZSkKICAgIGV4Y2VwdCBFeGNlcHRpb24gYXMgZToKICAgICAgICByZXR1cm4gX2hhbmRsZV9lcnJvcihlKQoKCiMg4pSA4pSA4pSAIDEwLiBDUlVaQVIgTk9UQVMgQ09OIEVTVEFETyBQUklNQVJJTyDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmNsYXNzIENoZWNrTm90ZUNvbnNpc3RlbmN5SW5wdXQoQmFzZU1vZGVsKToKICAgIG1vZGVsX2NvbmZpZyA9IENvbmZpZ0RpY3Qoc3RyX3N0cmlwX3doaXRlc3BhY2U9VHJ1ZSkKICAgIHNwcmVhZHNoZWV0X2lkOiBzdHIgICA9IEZpZWxkKC4uLikKICAgIHByaW1hcnlfc2hlZXQ6ICBzdHIgICA9IEZpZWxkKC4uLikKICAgIG5vdGVfc2hlZXQ6ICAgICBzdHIgICA9IEZpZWxkKC4uLikKICAgIHByaW1hcnlfY29sOiAgICBpbnQgICA9IEZpZWxkKC4uLiwgZ2U9MCkKICAgIG5vdGVfY29sOiAgICAgICBpbnQgICA9IEZpZWxkKC4uLiwgZ2U9MCkKICAgIHByaW1hcnlfcm93OiAgICBpbnQgICA9IEZpZWxkKC4uLiwgZ2U9MCkKICAgIG5vdGVfdG90YWxfcm93OiBpbnQgICA9IEZpZWxkKC4uLiwgZ2U9MCkKICAgIHRvbGVyYW5jZTogICAgICBmbG9hdCA9IEZpZWxkKGRlZmF1bHQ9MS4wLCBnZT0wKQogICAgbGFiZWw6ICAgICAgICAgIHN0ciAgID0gRmllbGQoZGVmYXVsdD0iQ3J1Y2UiKQoKCkBtY3AudG9vbChuYW1lPSJ3b3JraXZhX2NoZWNrX25vdGVfY29uc2lzdGVuY3kiLAogICAgICAgICAgYW5ub3RhdGlvbnM9eyJyZWFkT25seUhpbnQiOiBUcnVlLCAiZGVzdHJ1Y3RpdmVIaW50IjogRmFsc2UsCiAgICAgICAgICAgICAgICAgICAgICAgImlkZW1wb3RlbnRIaW50IjogVHJ1ZSwgIm9wZW5Xb3JsZEhpbnQiOiBUcnVlfSkKYXN5bmMgZGVmIHdvcmtpdmFfY2hlY2tfbm90ZV9jb25zaXN0ZW5jeShwYXJhbXM6IENoZWNrTm90ZUNvbnNpc3RlbmN5SW5wdXQpIC0+IHN0cjoKICAgICIiIkNydXphIHVuIHZhbG9yIGVudHJlIGVzdGFkbyBwcmltYXJpbyB5IG5vdGEuIiIiCiAgICB0cnk6CiAgICAgICAgc2hlZXRzID0gYXdhaXQgX2dldF9zaGVldHMocGFyYW1zLnNwcmVhZHNoZWV0X2lkKQoKICAgICAgICBhc3luYyBkZWYgX2dldF92YWwoc2hlZXRfbmFtZTogc3RyLCByb3c6IGludCwgY29sOiBpbnQpIC0+IGZsb2F0IHwgTm9uZToKICAgICAgICAgICAgc2lkID0gc2hlZXRzLmdldChzaGVldF9uYW1lKQogICAgICAgICAgICBpZiBub3Qgc2lkOgogICAgICAgICAgICAgICAgcmV0dXJuIE5vbmUKICAgICAgICAgICAgY2VsbHMgPSBhd2FpdCBfcmVhZF9zaGVldF9jZWxscyhwYXJhbXMuc3ByZWFkc2hlZXRfaWQsIHNpZCkKICAgICAgICAgICAgaWYgcm93ID49IGxlbihjZWxscyk6CiAgICAgICAgICAgICAgICByZXR1cm4gTm9uZQogICAgICAgICAgICByb3dfZGF0YSA9IGNlbGxzW3Jvd10KICAgICAgICAgICAgdiA9IF9jdihyb3dfZGF0YVtjb2xdKSBpZiBjb2wgPCBsZW4ocm93X2RhdGEpIGVsc2UgTm9uZQogICAgICAgICAgICByZXR1cm4gZmxvYXQodikgaWYgaXNpbnN0YW5jZSh2LCAoaW50LCBmbG9hdCkpIGVsc2UgTm9uZQoKICAgICAgICBwcmltYXJ5X3ZhbCA9IGF3YWl0IF9nZXRfdmFsKHBhcmFtcy5wcmltYXJ5X3NoZWV0LCBwYXJhbXMucHJpbWFyeV9yb3csIHBhcmFtcy5wcmltYXJ5X2NvbCkKICAgICAgICBub3RlX3ZhbCAgICA9IGF3YWl0IF9nZXRfdmFsKHBhcmFtcy5ub3RlX3NoZWV0LCBwYXJhbXMubm90ZV90b3RhbF9yb3csIHBhcmFtcy5ub3RlX2NvbCkKCiAgICAgICAgaWYgcHJpbWFyeV92YWwgaXMgTm9uZToKICAgICAgICAgICAgcmV0dXJuIGYiRXJyb3I6IE5vIHNlIHB1ZG8gbGVlciB7cGFyYW1zLnByaW1hcnlfc2hlZXR9IGZpbGEge3BhcmFtcy5wcmltYXJ5X3JvdysxfSIKICAgICAgICBpZiBub3RlX3ZhbCBpcyBOb25lOgogICAgICAgICAgICByZXR1cm4gZiJFcnJvcjogTm8gc2UgcHVkbyBsZWVyIHtwYXJhbXMubm90ZV9zaGVldH0gZmlsYSB7cGFyYW1zLm5vdGVfdG90YWxfcm93KzF9IgoKICAgICAgICBkaWZmICAgPSBhYnMocHJpbWFyeV92YWwgLSBub3RlX3ZhbCkKICAgICAgICBwYXNzZWQgPSBkaWZmIDw9IHBhcmFtcy50b2xlcmFuY2UKICAgICAgICByZXR1cm4ganNvbi5kdW1wcyh7CiAgICAgICAgICAgICJsYWJlbCI6IHBhcmFtcy5sYWJlbCwgInN0YXR1cyI6ICJQQVNTIiBpZiBwYXNzZWQgZWxzZSAiRkFJTCIsCiAgICAgICAgICAgICJwcmltYXJ5X3NoZWV0IjogcGFyYW1zLnByaW1hcnlfc2hlZXQsICJub3RlX3NoZWV0IjogcGFyYW1zLm5vdGVfc2hlZXQsCiAgICAgICAgICAgICJwcmltYXJ5X3ZhbHVlIjogcm91bmQocHJpbWFyeV92YWwsIDIpLCAibm90ZV92YWx1ZSI6IHJvdW5kKG5vdGVfdmFsLCAyKSwKICAgICAgICAgICAgImRpZmYiOiByb3VuZChkaWZmLCAyKSwgInRvbGVyYW5jZSI6IHBhcmFtcy50b2xlcmFuY2UsCiAgICAgICAgfSwgaW5kZW50PTIsIGVuc3VyZV9hc2NpaT1GYWxzZSkKICAgIGV4Y2VwdCBFeGNlcHRpb24gYXMgZToKICAgICAgICByZXR1cm4gX2hhbmRsZV9lcnJvcihlKQoKCiMg4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQ4pWQCiMgRU5UUlkgUE9JTlQKIyDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZDilZAKCmlmIF9fbmFtZV9fID09ICJfX21haW5fXyI6CiAgICBpZiBub3QgQ0xJRU5UX0lEIG9yIG5vdCBDTElFTlRfU0VDUkVUOgogICAgICAgIGltcG9ydCBzeXMKICAgICAgICBwcmludCgiRVJST1I6IEZhbHRhIFdPUktJVkFfQ0xJRU5UX0lEIG8gV09SS0lWQV9DTElFTlRfU0VDUkVUIGVuIC5lbnYiLAogICAgICAgICAgICAgIGZpbGU9c3lzLnN0ZGVycikKICAgICAgICBzeXMuZXhpdCgxKQogICAgbWNwLnJ1bigpCg=="
).decode("utf-8")

_LLENAR_V2_SRC = base64.b64decode(
    b"IyEvdXNyL2Jpbi9lbnYgcHl0aG9uMwoiIiIKbGxlbmFkb19jb21wYXJhdGl2b3NWMl9lc3Blam8ucHkgIOKGkCAgRVNQRUpPIHF1ZSB1c2Egd29ya2l2YV9tY3BfdjIucHkKPT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PQpJZMOpbnRpY28gYSBsbGVuYWRvX2NvbXBhcmF0aXZvc1YyLnB5IHBlcm8gY2FyZ2Egd29ya2l2YV9tY3BfdjIucHkKZW4gbHVnYXIgZGUgd29ya2l2YV9tY3AucHkgcGFyYToKICAtIERldGVjdGFyIHkgbGxlbmFyIGNvbHVtbmFzIEVFUlIgKGhvamEgQyB5IGVxdWl2YWxlbnRlcykgZW4gUTIvUTMvUTQuCiAgLSBSZXN0cmljY2nDs24gbWVzIDAzIGFwbGljYSBzb2xvIGEgY29sdW1uYXMgZGUgQkFMQU5DRS4KClVTTzoKICAgIHB5dGhvbiBsbGVuYWRvX2NvbXBhcmF0aXZvc1YyX2VzcGVqby5weSAtLW1lcyAwOSAtLWFuaW8gMjAyNgogICAgcHl0aG9uIGxsZW5hZG9fY29tcGFyYXRpdm9zVjJfZXNwZWpvLnB5IC0tbWVzIDA5IC0tYW5pbyAyMDI2IC0tZHJ5LXJ1bgogICAgcHl0aG9uIGxsZW5hZG9fY29tcGFyYXRpdm9zVjJfZXNwZWpvLnB5IC0tbWVzIDA5IC0tYW5pbyAyMDI2IC0tc29sbyBFMjAwCgpSRVFVSVNJVE9TOgogICAgLSB3b3JraXZhX21jcF92Mi5weSBlbiBsYSBtaXNtYSBjYXJwZXRhCiAgICAtIC5lbnYgY29uIGxhcyBjcmVkZW5jaWFsZXMgZW4gbGEgbWlzbWEgY2FycGV0YQoiIiIKCmZyb20gX19mdXR1cmVfXyBpbXBvcnQgYW5ub3RhdGlvbnMKCmltcG9ydCBhcmdwYXJzZQppbXBvcnQgYXN5bmNpbwppbXBvcnQgaW1wb3J0bGliLnV0aWwKaW1wb3J0IGpzb24KaW1wb3J0IHJlCmltcG9ydCBzeXMKaW1wb3J0IHRpbWUKZnJvbSBwYXRobGliIGltcG9ydCBQYXRoCgoKIyDilIDilIAgQ2FyZ2FyIHdvcmtpdmFfbWNwX3YyIGRlc2RlIGxhIG1pc21hIGNhcnBldGEg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpkZWYgX2xvYWRfbWNwKCk6CiAgICBoZXJlICAgICA9IFBhdGgoX19maWxlX18pLnBhcmVudAogICAgbWNwX3BhdGggPSBoZXJlIC8gIndvcmtpdmFfbWNwX3YyLnB5IgogICAgaWYgbm90IG1jcF9wYXRoLmV4aXN0cygpOgogICAgICAgIHByaW50KGYiRVJST1I6IE5vIHNlIGVuY3VlbnRyYSB7bWNwX3BhdGh9IikKICAgICAgICBzeXMuZXhpdCgxKQogICAgc3BlYyA9IGltcG9ydGxpYi51dGlsLnNwZWNfZnJvbV9maWxlX2xvY2F0aW9uKCJ3b3JraXZhX21jcF92MiIsIG1jcF9wYXRoKQogICAgbW9kICA9IGltcG9ydGxpYi51dGlsLm1vZHVsZV9mcm9tX3NwZWMoc3BlYykKICAgIHN5cy5tb2R1bGVzWyJ3b3JraXZhX21jcF92MiJdID0gbW9kCiAgICBzcGVjLmxvYWRlci5leGVjX21vZHVsZShtb2QpCiAgICByZXR1cm4gbW9kCgoKX1BSRUZJWF9SRSA9IHJlLmNvbXBpbGUociJeXHMqXChbXildKlwpXHMqIikKCgpkZWYgX3N0cmlwX3ByZWZpeChuYW1lOiBzdHIpIC0+IHN0cjoKICAgIHJldHVybiBfUFJFRklYX1JFLnN1YigiIiwgbmFtZSBvciAiIikuc3RyaXAoKQoKCk1FU19QT1JfVFJJTUVTVFJFID0gewogICAgIlExIjogIjAzIiwgIlEyIjogIjA2IiwgIlEzIjogIjA5IiwgIlE0IjogIjEyIiwKICAgICIxIjogIjAzIiwgIjIiOiAiMDYiLCAiMyI6ICIwOSIsICI0IjogIjEyIiwKICAgICIwMyI6ICIwMyIsICIwNiI6ICIwNiIsICIwOSI6ICIwOSIsICIxMiI6ICIxMiIsCn0KCgojIOKUgOKUgCBNb2RvIGludGVyYWN0aXZvIOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgOKUgAoKZGVmIF9wZWRpcih0ZXh0bzogc3RyLCB2YWxpZGFyLCBkZWZhdWx0OiBzdHIgfCBOb25lID0gTm9uZSkgLT4gc3RyOgogICAgd2hpbGUgVHJ1ZToKICAgICAgICB2ID0gaW5wdXQodGV4dG8pCiAgICAgICAgZm9yIGJvbSBpbiAoY2hyKDB4RkVGRiksIGNocigweEVGKSArIGNocigweEJCKSArIGNocigweEJGKSk6CiAgICAgICAgICAgIHYgPSB2LnJlbW92ZXByZWZpeChib20pCiAgICAgICAgdiA9IHYuc3RyaXAoKQogICAgICAgIGlmIG5vdCB2IGFuZCBkZWZhdWx0IGlzIG5vdCBOb25lOgogICAgICAgICAgICByZXR1cm4gZGVmYXVsdAogICAgICAgIGlmIHZhbGlkYXIodik6CiAgICAgICAgICAgIHJldHVybiB2CiAgICAgICAgcHJpbnQoIiAgIFZhbG9yIG5vIHbDoWxpZG8sIGludGVudGEgZGUgbnVldm8uIikKCgpkZWYgcGVkaXJfb3BjaW9uZXMoKSAtPiB0dXBsZVtzdHIsIHN0ciwgYm9vbCwgc3RyIHwgTm9uZSwgaW50XToKICAgIHByaW50KCI9PT0gTGxlbmFkbyBkZSBDb21wYXJhdGl2b3MgVjIgRXNwZWpvIChFRVJSKSDigJQgbW9kbyBpbnRlcmFjdGl2byA9PT1cbiIpCiAgICBtZXNfcmF3ID0gX3BlZGlyKAogICAgICAgICJUcmltZXN0cmUgbyBtZXMgIChRMS9RMi9RMy9RNCAgbyAgMDMvMDYvMDkvMTIpOiAiLAogICAgICAgIGxhbWJkYSB2OiB2LnVwcGVyKCkgaW4gTUVTX1BPUl9UUklNRVNUUkUsCiAgICApCiAgICBtZXMgID0gTUVTX1BPUl9UUklNRVNUUkVbbWVzX3Jhdy51cHBlcigpXQogICAgYW5pbyA9IF9wZWRpcigiQcOxbyAoZWogMjAyNik6ICIsCiAgICAgICAgICAgICAgICAgIGxhbWJkYSB2OiByZS5mdWxsbWF0Y2gociJcZHs0fSIsIHYpIGlzIG5vdCBOb25lKQogICAgbW9kbyA9IF9wZWRpcigKICAgICAgICAiTW9kbyAgWzFdIERSWS1SVU4gKHNpbXVsYWNpw7NuKSAgWzJdIEVTQ1JJVFVSQSBSRUFMICAoRW50ZXIgPSBEUlktUlVOKTogIiwKICAgICAgICBsYW1iZGEgdjogdiBpbiAoIjEiLCAiMiIpLAogICAgICAgIGRlZmF1bHQ9IjEiLAogICAgKQogICAgZHJ5X3J1biAgPSAobW9kbyA9PSAiMSIpCiAgICBzb2xvX3JhdyA9IF9wZWRpcigiU29jaWVkYWQgZXNwZWPDrWZpY2EgKGVqIEUyMTUpIG8gRW50ZXIgcGFyYSBUT0RBUzogIiwKICAgICAgICAgICAgICAgICAgICAgIGxhbWJkYSB2OiBUcnVlLCBkZWZhdWx0PSIiKQogICAgc29sbyAgICAgPSBzb2xvX3Jhdy5zdHJpcCgpIG9yIE5vbmUKICAgIGxvdGVfcmF3ID0gX3BlZGlyKCJIb2phcyBwb3IgbG90ZSAoRW50ZXIgPSA1MCk6ICIsCiAgICAgICAgICAgICAgICAgICAgICBsYW1iZGEgdjogdi5pc2RpZ2l0KCkgYW5kIDEgPD0gaW50KHYpIDw9IDEwMCwgZGVmYXVsdD0iNTAiKQogICAgbG90ZSAgICAgPSBpbnQobG90ZV9yYXcpCiAgICBwcmludCgpCiAgICByZXR1cm4gbWVzLCBhbmlvLCBkcnlfcnVuLCBzb2xvLCBsb3RlCgoKIyDilIDilIAgUHJvY2VzYXIgdW4gYXJjaGl2byBjb21wbGV0byAoY29uIHBhZ2luYWNpw7NuKSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmFzeW5jIGRlZiBfcHJvY2VzYXJfYXJjaGl2byhtY3AsIGZpZDogc3RyLCBub21icmU6IHN0ciwKICAgICAgICAgICAgICAgICAgICAgICAgICAgICBkcnlfcnVuOiBib29sLCBsb3RlOiBpbnQsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgaG9qYTogc3RyIHwgTm9uZSA9IE5vbmUsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgc2hvdWxkX3N0b3A9Tm9uZSkgLT4gZGljdDoKICAgIG9mZnNldCAgICAgICA9IDAKICAgIHRvdGFsX2NvbHMgICA9IDAKICAgIHRvdGFsX2hvamFzICA9IDAKICAgIGVuY2FiZXphZG8gICA9IEZhbHNlCiAgICBibG9xdWVhZGFzX2FsbDogbGlzdFtkaWN0XSA9IFtdCgogICAgd2hpbGUgVHJ1ZToKICAgICAgICAjIENvcnRlIHNvbGljaXRhZG8gcG9yIGVsIHVzdWFyaW8uIFNlIGV2YWx1YSBlbnRyZSBsb3RlcyAobm8gYSBtaXRhZAogICAgICAgICMgZGUgdW5vKSBwYXJhIG5vIGRlamFyIHVuYSBlc2NyaXR1cmEgcGFyY2lhbCBlbiBXb3JraXZhLgogICAgICAgIGlmIHNob3VsZF9zdG9wIGlzIG5vdCBOb25lIGFuZCBzaG91bGRfc3RvcCgpOgogICAgICAgICAgICBwcmludCgiICDij7kgRGV0ZW5pZG8gcG9yIGVsIHVzdWFyaW8uIikKICAgICAgICAgICAgcmV0dXJuIHsKICAgICAgICAgICAgICAgICJlc3RhZG8iOiAgICJkZXRlbmlkbyIsCiAgICAgICAgICAgICAgICAiZGV0YWxsZSI6ICBmIkRldGVuaWRvIHBvciBlbCB1c3VhcmlvIHRyYXMge3RvdGFsX2NvbHN9IGNvbHVtbmEocykgZXNjcml0YShzKS4iLAogICAgICAgICAgICAgICAgImhvamFzIjogICAgdG90YWxfaG9qYXMsCiAgICAgICAgICAgICAgICAiY29sdW1uYXMiOiB0b3RhbF9jb2xzLAogICAgICAgICAgICB9CgogICAgICAgIG1jcC5fd2suX2NsaWVudCA9IE5vbmUKICAgICAgICBwYXJhbXMgPSBtY3AuRmlsbENvbXBhcmF0aXZlc0lucHV0KAogICAgICAgICAgICBzcHJlYWRzaGVldF9pZD1maWQsCiAgICAgICAgICAgIGRyeV9ydW49ZHJ5X3J1biwKICAgICAgICAgICAgc2hlZXRfb2Zmc2V0PW9mZnNldCwKICAgICAgICAgICAgbWF4X3NoZWV0cz1sb3RlLAogICAgICAgICAgICBpbmNsdWRlX3NoZWV0cz1baG9qYV0gaWYgaG9qYSBlbHNlIFtdLAogICAgICAgICkKICAgICAgICByYXcgPSBhd2FpdCBtY3Aud29ya2l2YV9maWxsX2NvbXBhcmF0aXZlcyhwYXJhbXMpCgogICAgICAgIHRyeToKICAgICAgICAgICAgciA9IGpzb24ubG9hZHMocmF3KQogICAgICAgIGV4Y2VwdCBqc29uLkpTT05EZWNvZGVFcnJvcjoKICAgICAgICAgICAgcmV0dXJuIHsiZXN0YWRvIjogImVycm9yIiwgImRldGFsbGUiOiBmIlJlc3B1ZXN0YSBuby1KU09OOiB7cmF3WzoyMDBdfSJ9CgogICAgICAgIGlmICJ3YXJuaW5nIiBpbiByOgogICAgICAgICAgICByZXR1cm4geyJlc3RhZG8iOiAid2FybmluZyIsICJkZXRhbGxlIjogclsid2FybmluZyJdfQoKICAgICAgICBpZiAibWVzc2FnZSIgaW4gciBhbmQgInNoZWV0X29mZnNldCIgbm90IGluIHI6CiAgICAgICAgICAgIHJldHVybiB7ImVzdGFkbyI6ICJ3YXJuaW5nIiwgImRldGFsbGUiOiByWyJtZXNzYWdlIl19CgogICAgICAgIGlmIG5vdCBlbmNhYmV6YWRvOgogICAgICAgICAgICBjYW5kaWRhdGFzID0gci5nZXQoInRvdGFsX2NhbmRpZGF0ZV9zaGVldHMiLCAiPyIpCiAgICAgICAgICAgIHByaW50KGYiICBQZXLDrW9kbyBhY3R1YWwgIDoge3IuZ2V0KCdjdXJyZW50X2VuZCcsICc/Jyl9IikKICAgICAgICAgICAgcHJpbnQoZiIgIFBlcsOtb2RvIGNvbXAuICAgOiB7ci5nZXQoJ3ByaW9yX2VuZCcsICc/Jyl9IikKICAgICAgICAgICAgcHJpbnQoZiIgIEZ1ZW50ZSBiYWxhbmNlICA6IHtyLmdldCgnc291cmNlX2JhbGFuY2UnLCAnPycpfSIpCiAgICAgICAgICAgIHByaW50KGYiICBGdWVudGUgRUVSUiAgICAgOiB7ci5nZXQoJ3NvdXJjZV9lZXJyJywgJ05vIGVuY29udHJhZG8nKX0iKQogICAgICAgICAgICBwcmludChmIiAgRnVlbnRlIHByZXYgcGVyLjoge3IuZ2V0KCdzb3VyY2VfcHJldl9wZXJpb2QnLCAnTm8gZW5jb250cmFkbycpfSIpCiAgICAgICAgICAgIHByaW50KGYiICBGdWVudGUgY3VyciBwcmV2OiB7ci5nZXQoJ3NvdXJjZV9jdXJyX3ByZXYnLCAnTm8gZW5jb250cmFkbycpfSIpCiAgICAgICAgICAgIHByaW50KGYiICBIb2phcyBjYW5kaWRhdGFzOiB7Y2FuZGlkYXRhc30iCiAgICAgICAgICAgICAgICAgIGYiIChleGNsdWlkb3Mge3IuZ2V0KCdza2lwcGVkX2Rlc2dsb3NlX3NvY2llZGFkJywgMCl9IGRlc2dsb3NlcykiKQogICAgICAgICAgICBlbmNhYmV6YWRvID0gVHJ1ZQoKICAgICAgICBob2phc19sb3RlICA9IGxlbihyLmdldCgic2hlZXRzX3Byb2Nlc3NlZCIsIFtdKSkKICAgICAgICBjb2xzX2xvdGUgICA9IHIuZ2V0KCJ0b3RhbF9jb2xzX3dyaXR0ZW4iLCAwKQogICAgICAgIHRvdGFsX2hvamFzICs9IGhvamFzX2xvdGUKICAgICAgICB0b3RhbF9jb2xzICArPSBjb2xzX2xvdGUKCiAgICAgICAgYWNjaW9uID0gInNpbXVsYWRhcyIgaWYgZHJ5X3J1biBlbHNlICJlc2NyaXRhcyIKICAgICAgICBwcmludChmIiAgbG90ZSBvZmZzZXQge3IuZ2V0KCdzaGVldF9vZmZzZXQnLCBvZmZzZXQpOj4zfTogIgogICAgICAgICAgICAgIGYie3IuZ2V0KCdiYXRjaF9zaXplJywgaG9qYXNfbG90ZSl9IGhvamFzIHwge2NvbHNfbG90ZX0gY29sdW1uYXMge2FjY2lvbn0iKQoKICAgICAgICBmYWxsaWRhcyAgPSByLmdldCgic2hlZXRzX2ZhaWxlZCIsIFtdKQogICAgICAgIGNvbHNfZmFpbCA9IHIuZ2V0KCJ0b3RhbF9jb2xzX2ZhaWxlZCIsIDApCiAgICAgICAgaWYgZmFsbGlkYXMgb3IgY29sc19mYWlsOgogICAgICAgICAgICBibG9xdWVhZGFzICAgID0gW2YgZm9yIGYgaW4gZmFsbGlkYXMgaWYgIkJMT1FVRUFEQSIgaW4gKGYuZ2V0KCJlcnJvciIpIG9yICIiKV0KICAgICAgICAgICAgbm9fYmxvcXVlYWRhcyA9IFtmIGZvciBmIGluIGZhbGxpZGFzIGlmIGYgbm90IGluIGJsb3F1ZWFkYXNdCiAgICAgICAgICAgIHByaW50KGYiICDinJcgRXJyb3JlcyBlbiBsb3RlOiB7bGVuKGZhbGxpZGFzKX0gaG9qYXMsIHtjb2xzX2ZhaWx9IGNvbHMgZmFsbGlkYXMiKQogICAgICAgICAgICBmb3IgZiBpbiBmYWxsaWRhc1s6OF06CiAgICAgICAgICAgICAgICBwcmludChmIiAgICAgIMK3IHtmLmdldCgnc2hlZXQnKX06IHtmLmdldCgnZXJyb3InKX0iKQoKICAgICAgICAgICAgaWYgbm9fYmxvcXVlYWRhczoKICAgICAgICAgICAgICAgICMgRmFsbGEgbm8gcmVsYWNpb25hZGEgYSBibG9xdWVvIChwb3NpYmxlIHRyYW5zaXRvcmlhKSDigJQKICAgICAgICAgICAgICAgICMgc2UgcmVpbnRlbnRhIGVsIGFyY2hpdm8gY29tcGxldG8sIGNvbW8gYW50ZXMuCiAgICAgICAgICAgICAgICByZXR1cm4gewogICAgICAgICAgICAgICAgICAgICJlc3RhZG8iOiAgICJpbmNvbXBsZXRvIiwKICAgICAgICAgICAgICAgICAgICAiZGV0YWxsZSI6ICAoCiAgICAgICAgICAgICAgICAgICAgICAgIGYie3RvdGFsX2NvbHN9IGNvbHVtbmFzIHthY2Npb259OyAiCiAgICAgICAgICAgICAgICAgICAgICAgIGYie2xlbihmYWxsaWRhcyl9IGhvamEocykgY29uIGVycm9yIGVuIGxvdGUgb2Zmc2V0IHtvZmZzZXR9OiAiCiAgICAgICAgICAgICAgICAgICAgICAgICsgIiwgIi5qb2luKGYuZ2V0KCJzaGVldCIsICI/IikgZm9yIGYgaW4gZmFsbGlkYXNbOjVdKQogICAgICAgICAgICAgICAgICAgICksCiAgICAgICAgICAgICAgICAgICAgImhvamFzIjogICAgdG90YWxfaG9qYXMsCiAgICAgICAgICAgICAgICAgICAgImNvbHVtbmFzIjogdG90YWxfY29scywKICAgICAgICAgICAgICAgIH0KCiAgICAgICAgICAgICMgQ2VsZGEocykgYmxvcXVlYWRhL3Byb3RlZ2lkYTogbm8gZXMgdHJhbnNpdG9yaW8sIHJlaW50ZW50YXIgbm8KICAgICAgICAgICAgIyBzaXJ2ZSDigJQgc2UgcmVnaXN0cmEgeSBzZSBzaWd1ZSBjb24gZWwgcmVzdG8gZGUgaG9qYXMgZGVsIGFyY2hpdm8uCiAgICAgICAgICAgIGJsb3F1ZWFkYXNfYWxsLmV4dGVuZChibG9xdWVhZGFzKQoKICAgICAgICBpZiBub3Qgci5nZXQoImhhc19tb3JlIik6CiAgICAgICAgICAgIGJyZWFrCiAgICAgICAgb2Zmc2V0ID0gclsibmV4dF9vZmZzZXQiXQoKICAgIGlmIGJsb3F1ZWFkYXNfYWxsOgogICAgICAgIG5fY2VsZGFzID0gMAogICAgICAgIGZvciBmIGluIGJsb3F1ZWFkYXNfYWxsOgogICAgICAgICAgICBtID0gcmUuc2VhcmNoKHIiQ2VsZGFcKHNcKVxzKyguKz8pXHMrbm8gc2UgYWN0dWFsaXphcm9uIiwgZi5nZXQoImVycm9yIikgb3IgIiIpCiAgICAgICAgICAgIG5fY2VsZGFzICs9IGxlbihtLmdyb3VwKDEpLnNwbGl0KCIsIikpIGlmIG0gZWxzZSAxCiAgICAgICAgcmV0dXJuIHsKICAgICAgICAgICAgImVzdGFkbyI6ICAgImVycm9yIiwKICAgICAgICAgICAgImRldGFsbGUiOiAgKAogICAgICAgICAgICAgICAgZiJ7bl9jZWxkYXN9IGNlbGRhKHMpIGVuIHtsZW4oYmxvcXVlYWRhc19hbGwpfSBjb2x1bW5hKHMpICIKICAgICAgICAgICAgICAgIGYiQkxPUVVFQURBKFMpL1BST1RFR0lEQShTKSBlbiBXb3JraXZhOiAiCiAgICAgICAgICAgICAgICArICIgfCAiLmpvaW4oZiJ7Zi5nZXQoJ3NoZWV0Jyl9IC0+IHtmLmdldCgnZXJyb3InKX0iIGZvciBmIGluIGJsb3F1ZWFkYXNfYWxsKQogICAgICAgICAgICApLAogICAgICAgICAgICAiaG9qYXMiOiAgICB0b3RhbF9ob2phcywKICAgICAgICAgICAgImNvbHVtbmFzIjogdG90YWxfY29scywKICAgICAgICB9CgogICAgZXN0YWRvID0gIm9rIiBpZiB0b3RhbF9jb2xzID4gMCBlbHNlICJzaW5fY2FtYmlvcyIKICAgIHJldHVybiB7ImVzdGFkbyI6IGVzdGFkbywgImhvamFzIjogdG90YWxfaG9qYXMsICJjb2x1bW5hcyI6IHRvdGFsX2NvbHN9CgoKIyDilIDilIAgUnVubmVyIHByaW5jaXBhbCDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmFzeW5jIGRlZiBydW4obWVzOiBzdHIsIGFuaW86IHN0ciwgZHJ5X3J1bjogYm9vbCwgc29sbzogc3RyIHwgTm9uZSwgbG90ZTogaW50LAogICAgICAgICAgICAgIGhvamE6IHN0ciB8IE5vbmUgPSBOb25lKSAtPiBpbnQ6CiAgICBtY3AgPSBfbG9hZF9tY3AoKQoKICAgIHByaW50KCI9IiAqIDY1KQogICAgcHJpbnQoZiIgIExsZW5hZG8gQ29tcGFyYXRpdm9zIFYyIEVzcGVqbyAoRUVSUikg4oCUIHttZXN9LXthbmlvfSIpCiAgICBwcmludChmIiAgTW9kbyAgOiB7J0RSWS1SVU4gKHNpbXVsYWNpw7NuKScgaWYgZHJ5X3J1biBlbHNlICdFU0NSSVRVUkEgUkVBTCd9IikKICAgIHByaW50KGYiICBMb3RlICA6IHtsb3RlfSBob2phcyBwb3IgbGxhbWFkYSIpCiAgICBpZiBzb2xvOgogICAgICAgIHByaW50KGYiICBGaWx0cm86IHNvbG8ge3NvbG99IikKICAgIGlmIGhvamE6CiAgICAgICAgcHJpbnQoZiIgIEhvamEgIDogc29sbyAne2hvamF9JyIpCiAgICBwcmludCgiPSIgKiA2NSkKCiAgICBwcmludCgiXG5CdXNjYW5kbyBhcmNoaXZvcyBJTkQuLi4iKQogICAgbWNwLl93ay5fY2xpZW50ID0gTm9uZQogICAgYWxsX2ZpbGVzID0gYXdhaXQgbWNwLl9sb2FkX2FsbF9maWxlcygpCgogICAgcGF0cm9uICAgID0gcmUuY29tcGlsZShyZiJeRVxkK19JTkRfe21lc31bLV9de2FuaW99X0Jhc2UgTm90YXMgLiskIiwgcmUuSUdOT1JFQ0FTRSkKICAgIHNvbG9fY29kZSA9IGYiRXtzb2xvLnVwcGVyKCkubHN0cmlwKCdFJyl9XyIgaWYgc29sbyBlbHNlIE5vbmUKCiAgICBhcmNoaXZvcyA9IFtdCiAgICBmb3IgbmFtZSwgZmlkIGluIGFsbF9maWxlcy5pdGVtcygpOgogICAgICAgIGNsZWFuID0gX3N0cmlwX3ByZWZpeChuYW1lKQogICAgICAgIGlmIG5vdCBwYXRyb24ubWF0Y2goY2xlYW4pOgogICAgICAgICAgICBjb250aW51ZQogICAgICAgIGlmIHNvbG9fY29kZSBhbmQgbm90IGNsZWFuLnVwcGVyKCkuc3RhcnRzd2l0aChzb2xvX2NvZGUpOgogICAgICAgICAgICBjb250aW51ZQogICAgICAgIGFyY2hpdm9zLmFwcGVuZCh7Im5hbWUiOiBuYW1lLCAiaWQiOiBmaWR9KQogICAgYXJjaGl2b3Muc29ydChrZXk9bGFtYmRhIHg6IF9zdHJpcF9wcmVmaXgoeFsibmFtZSJdKS51cHBlcigpKQoKICAgIGlmIG5vdCBhcmNoaXZvczoKICAgICAgICBwcmludCgiICBObyBzZSBlbmNvbnRyYXJvbiBhcmNoaXZvcyBwYXJhIGVzZSBwZXLDrW9kby4iKQogICAgICAgIHJldHVybiAxCgogICAgcHJpbnQoZiIgIHtsZW4oYXJjaGl2b3MpfSBhcmNoaXZvKHMpIGVuY29udHJhZG8ocyk6XG4iKQogICAgZm9yIGEgaW4gYXJjaGl2b3M6CiAgICAgICAgcHJpbnQoZiIgICAgwrcge2FbJ25hbWUnXX0iKQoKICAgIE1BWF9JTlRFTlRPUyA9IDUKICAgIHJlc3VtZW4gICAgICA9IFtdCiAgICB0X2luaWNpbyAgICAgPSB0aW1lLnRpbWUoKQoKICAgIGZvciBpLCBhcmNoaXZvIGluIGVudW1lcmF0ZShhcmNoaXZvcywgMSk6CiAgICAgICAgbm9tYnJlID0gYXJjaGl2b1sibmFtZSJdCiAgICAgICAgZmlkICAgID0gYXJjaGl2b1siaWQiXQogICAgICAgIHByaW50KGYiXG57J+KUgCcgKiA2NX0iKQogICAgICAgIHByaW50KGYiW3tpfS97bGVuKGFyY2hpdm9zKX1dIHtub21icmV9IikKICAgICAgICBwcmludChmInsn4pSAJyAqIDY1fSIpCgogICAgICAgIGNvbXBsZXRhZG8gICAgICAgPSBGYWxzZQogICAgICAgIHVsdGltb19yZXN1bHRhZG8gPSBOb25lCgogICAgICAgIGZvciBpbnRlbnRvIGluIHJhbmdlKDEsIE1BWF9JTlRFTlRPUyArIDEpOgogICAgICAgICAgICBpZiBpbnRlbnRvID4gMToKICAgICAgICAgICAgICAgIGVzcGVyYSA9IG1pbig1ICogMiAqKiAoaW50ZW50byAtIDIpLCA2MCkKICAgICAgICAgICAgICAgIHByaW50KGYiICBSZWludGVudG8ge2ludGVudG99L3tNQVhfSU5URU5UT1N9IChlc3BlcmEge2VzcGVyYX1zKS4uLiIpCiAgICAgICAgICAgICAgICBhd2FpdCBhc3luY2lvLnNsZWVwKGVzcGVyYSkKCiAgICAgICAgICAgIHRyeToKICAgICAgICAgICAgICAgIHJlc3VsdGFkbyA9IGF3YWl0IF9wcm9jZXNhcl9hcmNoaXZvKG1jcCwgZmlkLCBub21icmUsIGRyeV9ydW4sIGxvdGUsIGhvamEpCiAgICAgICAgICAgIGV4Y2VwdCBFeGNlcHRpb24gYXMgZToKICAgICAgICAgICAgICAgIHByaW50KGYiICBFUlJPUiBpbnRlbnRvIHtpbnRlbnRvfToge2V9IikKICAgICAgICAgICAgICAgIGNvbnRpbnVlCgogICAgICAgICAgICB1bHRpbW9fcmVzdWx0YWRvID0gcmVzdWx0YWRvCgogICAgICAgICAgICBpZiByZXN1bHRhZG9bImVzdGFkbyJdID09ICJ3YXJuaW5nIjoKICAgICAgICAgICAgICAgIHByaW50KGYiICDimqAgIHtyZXN1bHRhZG9bJ2RldGFsbGUnXX0iKQogICAgICAgICAgICAgICAgcmVzdW1lbi5hcHBlbmQoeyJhcmNoaXZvIjogbm9tYnJlLCAqKnJlc3VsdGFkb30pCiAgICAgICAgICAgICAgICBjb21wbGV0YWRvID0gVHJ1ZQogICAgICAgICAgICAgICAgYnJlYWsKCiAgICAgICAgICAgIGlmIHJlc3VsdGFkb1siZXN0YWRvIl0gPT0gImluY29tcGxldG8iOgogICAgICAgICAgICAgICAgcHJpbnQoIiAgTG90ZSBjb24gZXJyb3JlcyDigJQgc2UgcmVpbnRlbnRhcsOhIGVsIGFyY2hpdm8gY29tcGxldG8uIikKICAgICAgICAgICAgICAgIGNvbnRpbnVlCgogICAgICAgICAgICBpZiByZXN1bHRhZG9bImVzdGFkbyJdID09ICJlcnJvciI6CiAgICAgICAgICAgICAgICBwcmludChmIiAg4pyXIEVSUk9SOiB7cmVzdWx0YWRvLmdldCgnZGV0YWxsZScsICcnKX0iKQogICAgICAgICAgICAgICAgcmVzdW1lbi5hcHBlbmQoeyJhcmNoaXZvIjogbm9tYnJlLCAqKnJlc3VsdGFkb30pCiAgICAgICAgICAgICAgICBjb21wbGV0YWRvID0gVHJ1ZQogICAgICAgICAgICAgICAgYnJlYWsKCiAgICAgICAgICAgIGFjY2lvbiA9ICJzaW11bGFkYXMiIGlmIGRyeV9ydW4gZWxzZSAiZXNjcml0YXMiCiAgICAgICAgICAgIHByaW50KGYiICB7J+KckycgaWYgcmVzdWx0YWRvWydlc3RhZG8nXSA9PSAnb2snIGVsc2UgJ34nfSAiCiAgICAgICAgICAgICAgICAgIGYie3Jlc3VsdGFkb1snaG9qYXMnXX0gaG9qYXMgfCB7cmVzdWx0YWRvWydjb2x1bW5hcyddfSBjb2x1bW5hcyB7YWNjaW9ufSIpCiAgICAgICAgICAgIHJlc3VtZW4uYXBwZW5kKHsiYXJjaGl2byI6IG5vbWJyZSwgKipyZXN1bHRhZG99KQogICAgICAgICAgICBjb21wbGV0YWRvID0gVHJ1ZQogICAgICAgICAgICBicmVhawoKICAgICAgICBpZiBub3QgY29tcGxldGFkbzoKICAgICAgICAgICAgaWYgdWx0aW1vX3Jlc3VsdGFkbyBhbmQgdWx0aW1vX3Jlc3VsdGFkby5nZXQoImNvbHVtbmFzIiwgMCkgPiAwOgogICAgICAgICAgICAgICAgcHJpbnQoZiIgIOKaoCBJbmNvbXBsZXRvIHRyYXMge01BWF9JTlRFTlRPU30gaW50ZW50b3MgKHJlLWVqZWN1dGFyIHJldG9tYSkuIikKICAgICAgICAgICAgICAgIHJlc3VtZW4uYXBwZW5kKHsKICAgICAgICAgICAgICAgICAgICAiYXJjaGl2byI6ICBub21icmUsICJlc3RhZG8iOiAiaW5jb21wbGV0byIsCiAgICAgICAgICAgICAgICAgICAgImRldGFsbGUiOiAgdWx0aW1vX3Jlc3VsdGFkby5nZXQoImRldGFsbGUiLCAiIiksCiAgICAgICAgICAgICAgICAgICAgImhvamFzIjogICAgdWx0aW1vX3Jlc3VsdGFkby5nZXQoImhvamFzIiwgMCksCiAgICAgICAgICAgICAgICAgICAgImNvbHVtbmFzIjogdWx0aW1vX3Jlc3VsdGFkby5nZXQoImNvbHVtbmFzIiwgMCksCiAgICAgICAgICAgICAgICB9KQogICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgcHJpbnQoZiIgIOKclyBObyBzZSBwdWRvIHByb2Nlc2FyIHRyYXMge01BWF9JTlRFTlRPU30gaW50ZW50b3MuIikKICAgICAgICAgICAgICAgIHJlc3VtZW4uYXBwZW5kKHsKICAgICAgICAgICAgICAgICAgICAiYXJjaGl2byI6IG5vbWJyZSwgImVzdGFkbyI6ICJlcnJvciIsCiAgICAgICAgICAgICAgICAgICAgImRldGFsbGUiOiBmIkZhbGzDsyB0cmFzIHtNQVhfSU5URU5UT1N9IGludGVudG9zIiwKICAgICAgICAgICAgICAgIH0pCgogICAgZWxhcHNlZCA9IHRpbWUudGltZSgpIC0gdF9pbmljaW8KICAgIHByaW50KGYiXG57Jz0nICogNjV9IikKICAgIHByaW50KGYiICBSRVNVTUVOIEZJTkFMIOKAlCB7J0RSWS1SVU4nIGlmIGRyeV9ydW4gZWxzZSAnRVNDUklUVVJBIFJFQUwnfSIpCiAgICBwcmludChmIiAgVGllbXBvIHRvdGFsOiB7ZWxhcHNlZCAvIDYwOi4xZn0gbWluIikKICAgIHByaW50KGYieyc9JyAqIDY1fSIpCgogICAgb2sgICAgICAgPSBbciBmb3IgciBpbiByZXN1bWVuIGlmIHJbImVzdGFkbyJdID09ICJvayJdCiAgICBzaW5fY2FtYiA9IFtyIGZvciByIGluIHJlc3VtZW4gaWYgclsiZXN0YWRvIl0gPT0gInNpbl9jYW1iaW9zIl0KICAgIHdhcm5pbmdzID0gW3IgZm9yIHIgaW4gcmVzdW1lbiBpZiByWyJlc3RhZG8iXSA9PSAid2FybmluZyJdCiAgICBpbmNvbXBsICA9IFtyIGZvciByIGluIHJlc3VtZW4gaWYgclsiZXN0YWRvIl0gPT0gImluY29tcGxldG8iXQogICAgZXJyb3JlcyAgPSBbciBmb3IgciBpbiByZXN1bWVuIGlmIHJbImVzdGFkbyJdID09ICJlcnJvciJdCgogICAgYWNjaW9uID0gInNpbXVsYWRhcyIgaWYgZHJ5X3J1biBlbHNlICJlc2NyaXRhcyIKCiAgICBwcmludChmIlxuICDinJMgT0sgICAgICAgICAgIDoge2xlbihvayl9IikKICAgIGZvciByIGluIG9rOgogICAgICAgIHByaW50KGYiICAgIMK3IHtyWydhcmNoaXZvJ119IOKGkiB7clsnaG9qYXMnXX0gaG9qYXMsIHtyWydjb2x1bW5hcyddfSBjb2x1bW5hcyB7YWNjaW9ufSIpCiAgICBpZiBzaW5fY2FtYjoKICAgICAgICBwcmludChmIlxuICB+IFNpbiBjYW1iaW9zICA6IHtsZW4oc2luX2NhbWIpfSIpCiAgICAgICAgZm9yIHIgaW4gc2luX2NhbWI6CiAgICAgICAgICAgIHByaW50KGYiICAgIMK3IHtyWydhcmNoaXZvJ119IikKICAgIGlmIHdhcm5pbmdzOgogICAgICAgIHByaW50KGYiXG4gIOKaoCBXYXJuaW5ncyAgICAgOiB7bGVuKHdhcm5pbmdzKX0iKQogICAgICAgIGZvciByIGluIHdhcm5pbmdzOgogICAgICAgICAgICBwcmludChmIiAgICDCtyB7clsnYXJjaGl2byddfToge3JbJ2RldGFsbGUnXX0iKQogICAgaWYgaW5jb21wbDoKICAgICAgICBwcmludChmIlxuICDimqAgSW5jb21wbGV0b3MgIDoge2xlbihpbmNvbXBsKX0gKHJlLWVqZWN1dGFyIHBhcmEgcmV0b21hcikiKQogICAgICAgIGZvciByIGluIGluY29tcGw6CiAgICAgICAgICAgIHByaW50KGYiICAgIMK3IHtyWydhcmNoaXZvJ119OiB7clsnZGV0YWxsZSddfSIpCiAgICBpZiBlcnJvcmVzOgogICAgICAgIHByaW50KGYiXG4gIOKclyBFcnJvcmVzICAgICAgOiB7bGVuKGVycm9yZXMpfSIpCiAgICAgICAgZm9yIHIgaW4gZXJyb3JlczoKICAgICAgICAgICAgcHJpbnQoZiIgICAgwrcge3JbJ2FyY2hpdm8nXX06IHtyWydkZXRhbGxlJ119IikKCiAgICBpZiBkcnlfcnVuOgogICAgICAgIHByaW50KCJcbiAgW0RSWS1SVU5dIE5vIHNlIGVzY3JpYmnDsyBuYWRhIGVuIFdvcmtpdmEuIikKCiAgICByZXR1cm4gMiBpZiAoaW5jb21wbCBvciBlcnJvcmVzKSBlbHNlIDAKCgojIOKUgOKUgCBFbnRyeSBwb2ludCDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKCmRlZiBtYWluKCk6CiAgICBpZiBsZW4oc3lzLmFyZ3YpID09IDE6CiAgICAgICAgdHJ5OgogICAgICAgICAgICBtZXMsIGFuaW8sIGRyeV9ydW4sIHNvbG8sIGxvdGUgPSBwZWRpcl9vcGNpb25lcygpCiAgICAgICAgZXhjZXB0IEtleWJvYXJkSW50ZXJydXB0OgogICAgICAgICAgICBwcmludCgiXG5DYW5jZWxhZG8uIikKICAgICAgICAgICAgaW5wdXQoIlxuUHJlc2lvbmEgRW50ZXIgcGFyYSBjZXJyYXIuLi4iKQogICAgICAgICAgICBzeXMuZXhpdCgxKQogICAgICAgIGNvZGlnbyA9IGFzeW5jaW8ucnVuKHJ1bihtZXM9bWVzLCBhbmlvPWFuaW8sIGRyeV9ydW49ZHJ5X3J1biwgc29sbz1zb2xvLCBsb3RlPWxvdGUpKQogICAgICAgIGlucHV0KCJcblByZXNpb25hIEVudGVyIHBhcmEgY2VycmFyLi4uIikKICAgICAgICBzeXMuZXhpdChjb2RpZ28pCgogICAgcGFyc2VyID0gYXJncGFyc2UuQXJndW1lbnRQYXJzZXIoCiAgICAgICAgZGVzY3JpcHRpb249IkxsZW5hIGNvbXBhcmF0aXZvcyAoYmFsYW5jZSArIEVFUlIpIGRlIHRvZG9zIGxvcyBJTkQgZGUgdW4gcGVyw61vZG8iLAogICAgKQogICAgcGFyc2VyLmFkZF9hcmd1bWVudCgiLS1tZXMiLCAgICAgcmVxdWlyZWQ9VHJ1ZSkKICAgIHBhcnNlci5hZGRfYXJndW1lbnQoIi0tYW5pbyIsICAgIHJlcXVpcmVkPVRydWUpCiAgICBwYXJzZXIuYWRkX2FyZ3VtZW50KCItLWRyeS1ydW4iLCBhY3Rpb249InN0b3JlX3RydWUiKQogICAgcGFyc2VyLmFkZF9hcmd1bWVudCgiLS1zb2xvIiwgICAgZGVmYXVsdD1Ob25lKQogICAgcGFyc2VyLmFkZF9hcmd1bWVudCgiLS1ob2phIiwgICAgZGVmYXVsdD1Ob25lLAogICAgICAgICAgICAgICAgICAgICAgICBoZWxwPSJOb21icmUgZXhhY3RvIGRlIGxhIGhvamEgYSBwcm9jZXNhciAoZWo6ICdDLi0gRXN0YWRvIGRlIHJlc3VsdGFkbycpIikKICAgIHBhcnNlci5hZGRfYXJndW1lbnQoIi0tbG90ZSIsICAgIHR5cGU9aW50LCBkZWZhdWx0PTUwKQogICAgYXJncyA9IHBhcnNlci5wYXJzZV9hcmdzKCkKCiAgICBhbmlvID0gYXJncy5hbmlvLnN0cmlwKCkKICAgIGlmIGxlbihhbmlvKSA9PSAyOgogICAgICAgIGFuaW8gPSAiMjAiICsgYW5pbwoKICAgIHRyeToKICAgICAgICBjb2RpZ28gPSBhc3luY2lvLnJ1bihydW4oCiAgICAgICAgICAgIG1lcyAgICAgPSBhcmdzLm1lcy5zdHJpcCgpLnpmaWxsKDIpLAogICAgICAgICAgICBhbmlvICAgID0gYW5pbywKICAgICAgICAgICAgZHJ5X3J1biA9IGFyZ3MuZHJ5X3J1biwKICAgICAgICAgICAgc29sbyAgICA9IGFyZ3Muc29sbywKICAgICAgICAgICAgbG90ZSAgICA9IG1heCgxLCBtaW4oYXJncy5sb3RlLCAxMDApKSwKICAgICAgICAgICAgaG9qYSAgICA9IGFyZ3MuaG9qYSwKICAgICAgICApKQogICAgZXhjZXB0IEtleWJvYXJkSW50ZXJydXB0OgogICAgICAgIHByaW50KCJcbkNhbmNlbGFkby4iKQogICAgICAgIHN5cy5leGl0KDEpCiAgICBzeXMuZXhpdChjb2RpZ28pCgoKaWYgX19uYW1lX18gPT0gIl9fbWFpbl9fIjoKICAgIG1haW4oKQo="
).decode("utf-8")

_VALIDAR_V2_SRC = base64.b64decode(
    b"IyEvdXNyL2Jpbi9lbnYgcHl0aG9uMwoiIiIKdmFsaWRhcl9jb21wYXJhdGl2b3NfdjIucHkgIOKGkCAgRVNQRUpPIHF1ZSB1c2Egd29ya2l2YV9tY3BfdjIucHkKPT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PQpJZMOpbnRpY28gYSB2YWxpZGFyX2NvbXBhcmF0aXZvcy5weSBwZXJvIGNhcmdhIHdvcmtpdmFfbWNwX3YyLnB5CmVuIGx1Z2FyIGRlIHdvcmtpdmFfbWNwLnB5IHBhcmEgYXByb3ZlY2hhciBsYSBkZXRlY2Npw7NuIGRlCmNvbHVtbmFzIEVFUlIgKGhvamEgQyB5IGVxdWl2YWxlbnRlcyBlbiBRMi9RMy9RNCkuCgpVU086CiAgcHl0aG9uIHZhbGlkYXJfY29tcGFyYXRpdm9zX3YyLnB5CiAgICAgIOKGkiBwaWRlIGludGVyYWN0aXZhbWVudGUgc29jaWVkYWQsIGHDsW8gYmFzZSwgSU5EL0NPTlNPIHkgdHJpbWVzdHJlLgoKICBweXRob24gdmFsaWRhcl9jb21wYXJhdGl2b3NfdjIucHkgRTExMCAyMDI2IFEyCiAgcHl0aG9uIHZhbGlkYXJfY29tcGFyYXRpdm9zX3YyLnB5IEUyMDAgMjAyNiBRMSAtLXRpcG8gSU5ECiAgcHl0aG9uIHZhbGlkYXJfY29tcGFyYXRpdm9zX3YyLnB5IC0taWQgPHNwcmVhZHNoZWV0X2lkPgoKU0FMSURBOiBleGl0IGNvZGUgMCA9IHRvZG8gY2FsemEsIDIgPSBoYXkgaGFsbGF6Z29zLCAxID0gZXJyb3IuCiIiIgoKaW1wb3J0IGFyZ3BhcnNlCmltcG9ydCBhc3luY2lvCmltcG9ydCBpbXBvcnRsaWIudXRpbAppbXBvcnQganNvbgppbXBvcnQgbG9nZ2luZwppbXBvcnQgb3MKaW1wb3J0IHJlCmltcG9ydCBzeXMKZnJvbSBkYXRldGltZSBpbXBvcnQgZGF0ZXRpbWUKZnJvbSBwYXRobGliIGltcG9ydCBQYXRoCgpsb2dnaW5nLmdldExvZ2dlcigiaHR0cHgiKS5zZXRMZXZlbChsb2dnaW5nLldBUk5JTkcpCgoKIyDilIDilIAgQ2FyZ2FyIHdvcmtpdmFfbWNwX3YyIGRlc2RlIGxhIG1pc21hIGNhcnBldGEg4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSA4pSACgpkZWYgX2xvYWRfdygpOgogICAgaGVyZSAgICAgPSBQYXRoKF9fZmlsZV9fKS5wYXJlbnQKICAgIG1jcF9wYXRoID0gaGVyZSAvICJ3b3JraXZhX21jcF92Mi5weSIKICAgIGlmIG5vdCBtY3BfcGF0aC5leGlzdHMoKToKICAgICAgICBwcmludChmIkVSUk9SOiBObyBzZSBlbmN1ZW50cmEge21jcF9wYXRofSIpCiAgICAgICAgc3lzLmV4aXQoMSkKICAgIHNwZWMgPSBpbXBvcnRsaWIudXRpbC5zcGVjX2Zyb21fZmlsZV9sb2NhdGlvbigid29ya2l2YV9tY3BfdjIiLCBtY3BfcGF0aCkKICAgIG1vZCAgPSBpbXBvcnRsaWIudXRpbC5tb2R1bGVfZnJvbV9zcGVjKHNwZWMpCiAgICBzeXMubW9kdWxlc1sid29ya2l2YV9tY3BfdjIiXSA9IG1vZAogICAgc3BlYy5sb2FkZXIuZXhlY19tb2R1bGUobW9kKQogICAgcmV0dXJuIG1vZAoKCncgPSBfbG9hZF93KCkKCk1FU19QT1JfVFJJTUVTVFJFID0gewogICAgIlExIjogIjAzIiwgIlEyIjogIjA2IiwgIlEzIjogIjA5IiwgIlE0IjogIjEyIiwKICAgICIxIjogIjAzIiwgIjIiOiAiMDYiLCAiMyI6ICIwOSIsICI0IjogIjEyIiwKICAgICIwMyI6ICIwMyIsICIwNiI6ICIwNiIsICIwOSI6ICIwOSIsICIxMiI6ICIxMiIsCn0KCgpkZWYgX3BlZGlyKHRleHRvOiBzdHIsIHZhbGlkYXIsIGRlZmF1bHQ6IHN0ciB8IE5vbmUgPSBOb25lKSAtPiBzdHI6CiAgICB3aGlsZSBUcnVlOgogICAgICAgIHYgPSBpbnB1dCh0ZXh0bykKICAgICAgICBmb3IgYm9tIGluIChjaHIoMHhGRUZGKSwgY2hyKDB4RUYpICsgY2hyKDB4QkIpICsgY2hyKDB4QkYpKToKICAgICAgICAgICAgdiA9IHYucmVtb3ZlcHJlZml4KGJvbSkKICAgICAgICB2ID0gdi5zdHJpcCgpCiAgICAgICAgaWYgbm90IHYgYW5kIGRlZmF1bHQgaXMgbm90IE5vbmU6CiAgICAgICAgICAgIHJldHVybiBkZWZhdWx0CiAgICAgICAgaWYgdmFsaWRhcih2KToKICAgICAgICAgICAgcmV0dXJuIHYKICAgICAgICBwcmludCgiICAgdmFsb3Igbm8gdsOhbGlkbywgaW50ZW50YSBkZSBudWV2byIpCgoKZGVmIHBlZGlyX29wY2lvbmVzKCkgLT4gdHVwbGVbc3RyLCBzdHIsIHN0ciwgc3RyXToKICAgIHByaW50KCI9PT0gVmFsaWRhZG9yIGRlIGNvbXBhcmF0aXZvcyBXb3JraXZhIFYyIChjaWVycmUgbm9ybWFsKSA9PT1cbiIpCiAgICBzb2NpZWRhZCA9IF9wZWRpcigiU29jaWVkYWQgKGVqIEUxMTAsIEUyMDApOiAiLAogICAgICAgICAgICAgICAgICAgICAgbGFtYmRhIHY6IHJlLmZ1bGxtYXRjaChyIltFZV1cZCsiLCB2KSBpcyBub3QgTm9uZSkudXBwZXIoKQogICAgYW5pbyA9IF9wZWRpcigiQcOxbyBiYXNlIChlaiAyMDI2KTogIiwKICAgICAgICAgICAgICAgICAgbGFtYmRhIHY6IHJlLmZ1bGxtYXRjaChyIlxkezR9IiwgdikgaXMgbm90IE5vbmUpCiAgICB0aXBvX2luID0gX3BlZGlyKCJUaXBvIGRlIGNpZXJyZSBbMV0gQ09OU08gIFsyXSBJTkQgIChFbnRlciA9IENPTlNPKTogIiwKICAgICAgICAgICAgICAgICAgICAgbGFtYmRhIHY6IHYudXBwZXIoKSBpbiAoIjEiLCAiMiIsICJDT05TTyIsICJJTkQiKSwKICAgICAgICAgICAgICAgICAgICAgZGVmYXVsdD0iQ09OU08iKQogICAgdGlwbyA9ICJJTkQiIGlmIHRpcG9faW4udXBwZXIoKSBpbiAoIjIiLCAiSU5EIikgZWxzZSAiQ09OU08iCiAgICB0cmltZXN0cmUgPSBfcGVkaXIoIlRyaW1lc3RyZSAoUTEvUTIvUTMvUTQsIDEtNCBvIG1lcyAwMy8wNi8wOS8xMik6ICIsCiAgICAgICAgICAgICAgICAgICAgICAgbGFtYmRhIHY6IHYudXBwZXIoKSBpbiBNRVNfUE9SX1RSSU1FU1RSRSkKICAgIHByaW50KCkKICAgIHJldHVybiBzb2NpZWRhZCwgYW5pbywgdGlwbywgdHJpbWVzdHJlCgoKYXN5bmMgZGVmIHJlc29sdmVyX3NwcmVhZHNoZWV0KHNvY2llZGFkOiBzdHIsIGFuaW86IHN0ciwgdHJpbWVzdHJlOiBzdHIsCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICB0aXBvOiBzdHIpIC0+IHR1cGxlW3N0ciwgc3RyXSB8IE5vbmU6CiAgICBtbSA9IE1FU19QT1JfVFJJTUVTVFJFW3RyaW1lc3RyZS51cHBlcigpXQogICAgYWxsX2ZpbGVzID0gYXdhaXQgdy5fbG9hZF9hbGxfZmlsZXMoKQogICAgcGF0cm9uICAgID0gcmUuY29tcGlsZShyZiJee3JlLmVzY2FwZShzb2NpZWRhZCl9X3t0aXBvfV97bW19Wy1fXXthbmlvfV8iKQogICAgbWF0Y2hlcyAgID0ge246IGkgZm9yIG4sIGkgaW4gYWxsX2ZpbGVzLml0ZW1zKCkgaWYgcGF0cm9uLm1hdGNoKG4pfQoKICAgIGlmIGxlbihtYXRjaGVzKSA9PSAxOgogICAgICAgIG5hbWUsIHNzX2lkID0gbmV4dChpdGVyKG1hdGNoZXMuaXRlbXMoKSkpCiAgICAgICAgcHJpbnQoZiJBcmNoaXZvIGVuY29udHJhZG86IHtuYW1lfSIpCiAgICAgICAgcmV0dXJuIHNzX2lkLCBuYW1lCgogICAgaWYgbGVuKG1hdGNoZXMpID4gMToKICAgICAgICBwcmludCgiRVJST1I6IG3DoXMgZGUgdW4gYXJjaGl2byBjYWx6YTsgdXNhIC0taWQgcGFyYSBlbGVnaXIgdW5vOiIpCiAgICAgICAgZm9yIG4sIGkgaW4gc29ydGVkKG1hdGNoZXMuaXRlbXMoKSk6CiAgICAgICAgICAgIHByaW50KGYiICB7bn0gIChpZCB7aX0pIikKICAgICAgICByZXR1cm4gTm9uZQoKICAgIHByaW50KGYiRVJST1I6IG5vIHNlIGVuY29udHLDsyBhcmNoaXZvIHBhcmEge3NvY2llZGFkfSB7dGlwb30ge21tfS17YW5pb30uIikKICAgIHByaW50KGYiICBTZSBidXNjw7MgdW4gbm9tYnJlIHF1ZSBlbXBpZWNlIGNvbjoge3NvY2llZGFkfV97dGlwb31fe21tfS17YW5pb31fIikKICAgICMgU2UgYnVzY2EgbGEgc29jaWVkYWQgRU4gQ1VBTFFVSUVSIFBBUlRFIGRlbCBub21icmUsIG5vIHNvbG8gYWwgaW5pY2lvOgogICAgIyBsb3MgYXJjaGl2b3MgY29uIHByZWZpam8gKCIoQ0hOKSBFMjQ0Xy4uLiIsICIoTEMpIEUyNDRfLi4uIikgbm8gZW1waWV6YW4KICAgICMgY29uIGVsIGNvZGlnbywgeSBhbnRlcyBxdWVkYWJhbiBmdWVyYSBkZSBlc3RlIGxpc3RhZG8gLS0ganVzdG8gY3VhbmRvCiAgICAjIG1hcyBzZSBuZWNlc2l0YSBzYWJlciBjb21vIHNlIGxsYW1hbiBkZSB2ZXJkYWQuCiAgICBkaXNwb25pYmxlcyA9IHNvcnRlZCgKICAgICAgICBuIGZvciBuIGluIGFsbF9maWxlcwogICAgICAgIGlmIHNvY2llZGFkLmxvd2VyKCkgaW4gbi5sb3dlcigpIGFuZCAiYmFzZSBub3RhcyIgaW4gbi5sb3dlcigpCiAgICApCiAgICBpZiBkaXNwb25pYmxlczoKICAgICAgICBwcmludChmIkFyY2hpdm9zICdCYXNlIE5vdGFzJyBxdWUgZXhpc3RlbiBwYXJhIHtzb2NpZWRhZH0gIgogICAgICAgICAgICAgIGYiKHtsZW4oZGlzcG9uaWJsZXMpfSksIGNvbiBlbCBub21icmUgRVhBQ1RPOiIpCiAgICAgICAgZm9yIG4gaW4gZGlzcG9uaWJsZXM6CiAgICAgICAgICAgIHByaW50KGYiICB7bn0iKQogICAgICAgIHByaW50KCIgIChMaXN0YWRvIHNvbG8gaW5mb3JtYXRpdm8sIHBhcmEgdmVyIGNvbW8gc2UgbGxhbWFuIGRlIHZlcmRhZC4gIgogICAgICAgICAgICAgICJMb3MgYXJjaGl2b3MgY29uIHByZWZpam8gKENITikgbyAoTEMpIE5VTkNBIHNlIHZhbGlkYW4gbmkgc2UgIgogICAgICAgICAgICAgICJ1c2FuIGNvbW8gZGVzdGlubzogc2lndWVuIHF1ZWRhbmRvIGZ1ZXJhLikiKQogICAgZWxzZToKICAgICAgICBwcmludChmIk5vIGhheSBOSU5HVU4gYXJjaGl2byAnQmFzZSBOb3RhcycgcXVlIG1lbmNpb25lIGEge3NvY2llZGFkfSAiCiAgICAgICAgICAgICAgZiJlbiBlc3RlIHdvcmtzcGFjZS4iKQogICAgcmV0dXJuIE5vbmUKCgojIOKUgOKUgCBSZWdsYXMgZGUgYWxjYW5jZSBwb3IgaG9qYSDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIDilIAKIwojIDEpIExJTUlURV9GSUxBUzogw7psdGltYSBmaWxhIHbDoWxpZGEgZGUgY2FkYSBub3RhLiBNw6FzIGFiYWpvIGRlIGVzYSBmaWxhIGxhcwojICAgIGhvamFzIHRyYWVuIGJsb3F1ZXMgYXV4aWxpYXJlcyAoUFBULCBjdWFkcm9zIGRlIGFwb3lvLCBldGMuKSBxdWUgbm8gc29uCiMgICAgY29tcGFyYXRpdm8geSBnZW5lcmFiYW4gaGFsbGF6Z29zIGZhbHNvcy4KIwojIDIpIFN1YmhvamFzOiBlbiBsb3MgYXJjaGl2b3MgQ09OU09MSURBRE9TIGNhZGEgbm90YSBzZSByZXBpdGUgdW5hIG8gbcOhcwojICAgIHZlY2VzIGNvbW8gaG9qYSBkZSBhcG95byAoIjI3Li0gQ0dFTSBDb25zbyIsICI3My4tIFBQQSIsIGV0Yy4pLiBTb24KIyAgICBhcG95byBkZSBsYSBub3RhIHJlYWwgeSBOTyBkZWJlbiB2YWxpZGFyc2UuCiMKIyAgICBMYSBkZXRlY2Npw7NuIE5PIHVzYSB1bmEgbGlzdGEgZGUgbm9tYnJlczogZXNvcyBub21icmVzIGNhbWJpYW4gZGUgdW5hCiMgICAgc29jaWVkYWQgYSBvdHJhLiBTZSB1c2EgZWwgcHJlZmlqbyBkZSBsYSBub3RhICgiMjciLCAiRiIsICJBIiksIHF1ZSBlcwojICAgIHN1IGlkZW50aWZpY2Fkb3I6IGxhIG5vdGEgcmVhbCBlcyBsYSBQUklNRVJBIGhvamEgZGVsIGFyY2hpdm8gY29uIGVzZQojICAgIHByZWZpam8geSBjdWFscXVpZXIgaG9qYSBwb3N0ZXJpb3IgcXVlIHJlcGl0YSBlbCBwcmVmaWpvIGVzIHN1YmhvamEuCiMKIyAgICBDb25zZWN1ZW5jaWEgaW1wb3J0YW50ZTogdW5hIGhvamEgY29uIHByZWZpam8gw7puaWNvIGphbcOhcyBzZSBkZXNjYXJ0YS4KCiMgTm90YXMgZXhjbHVpZGFzIGRlIGxhIFZBTElEQUNJw5NOIChubyBkZWwgbGxlbmFkbykuCiMgLSAiRCI6IG1pZW50cmFzIHNlIGludmVzdGlnYSB1biBwcm9ibGVtYSBwdW50dWFsLiBDYWRhIGNvbHVtbmEgY29tcGFyYXRpdmEKIyAgIGRlIGVzdGEgbm90YSBwdWVkZSBsZWVyIGRlIHVuIGFyY2hpdm8gZnVlbnRlIGRpc3RpbnRvLCB5IGFsZ3VubyBkZSBlc29zCiMgICBhcmNoaXZvcyB0aWVuZSB1bmEgZXN0cnVjdHVyYSBkaXN0aW50YSBjZXJjYSBkZSBsb3MgdG90YWxlcyBxdWUgZ2VuZXJhCiMgICBTSU4gQ09SUkVTUE9OREVOQ0lBIGVuIGNhc2NhZGEgKDMgZGUgNCBjb2x1bW5hcyBmYWxsYW4ganVzdG8gZW4gbGFzCiMgICBmaWxhcyAiVG90YWwiKS4KIyAtICIxMzkiLCAiMTQwIiAoTklJRiA1IC0gT3BlcmFjaW9uZXMgZGlzY29udGludWFkYXMpOiBubyBzZSB1c2FuLgpOT1RBU19FWENMVUlEQVNfVkFMSURBQ0lPTiA9IHsiRCIsICIxMzkiLCAiMTQwIn0KClJBTkdPX0ZJTEFTOiBkaWN0W3N0ciwgdHVwbGVbaW50IHwgTm9uZSwgaW50IHwgTm9uZV1dID0gewogICAgIkEiOiAgIChOb25lLCA0MyksCiAgICAiQiI6ICAgKE5vbmUsIDU1KSwKICAgICJDIjogICAoTm9uZSwgNDUpLAogICAgIkQiOiAgIChOb25lLCA3NyksCiAgICAiSyI6ICAgKE5vbmUsIDE0KSwKICAgICIxMyI6ICAoTm9uZSwgMTQpLAogICAgIjE0IjogIChOb25lLCA0NSksCiAgICAiMTUiOiAgKE5vbmUsIDE0KSwKICAgICIxNyI6ICAoTm9uZSwgMTUpLAogICAgIjIyIjogICg3LCAgICAxMSksCiAgICAiMjMiOiAgKE5vbmUsIDI2KSwKICAgICI1MyI6ICAoTm9uZSwgMjUpLAogICAgIjU1IjogICg3LCAgICAxOCksCiAgICAiNTciOiAgKE5vbmUsIDQxKSwKICAgICI3NCI6ICAoTm9uZSwgMjIpLAogICAgIjc3IjogIChOb25lLCA0MCksCiAgICAiODUiOiAgKE5vbmUsIDM3KSwKICAgICI5MCI6ICAoTm9uZSwgMjUpLAogICAgIjk1IjogIChOb25lLCAxNiksCiAgICAiMTA0IjogKE5vbmUsIDIyKSwKICAgICIxMDUiOiAoTm9uZSwgMTEpLAogICAgIjEwNiI6IChOb25lLCAxMiksCiAgICAiMTA3IjogKE5vbmUsIDIwKSwKICAgICIxMDgiOiAoTm9uZSwgMTQpLAogICAgIjEwOSI6IChOb25lLCAxOSksCiAgICAiMTEwIjogKE5vbmUsIDI0KSwKICAgICIxMTEiOiAoTm9uZSwgMzcpLAogICAgIjExMyI6IChOb25lLCA0NCksCiAgICAiMTE0IjogKE5vbmUsIDI5KSwKICAgICIxMTgiOiAoTm9uZSwgMjEpLAogICAgIjEyMCI6IChOb25lLCA0MyksCiAgICAiMTIxIjogKE5vbmUsIDUzKSwKICAgICIxMjMiOiAoMTMsICAgTm9uZSksCn0KCiMgRmlsYXMgcHVudHVhbGVzIGV4Y2x1aWRhcyBkZW50cm8gZGUgdW5hIG5vdGEgKG5vIGVzIHVuIHRlbWEgZGUgcmFuZ286CiMgbGEgZmlsYSBlc3TDoSBlbiBtZWRpbyBkZSBvdHJhcyBxdWUgc8OtIHNlIHZhbGlkYW4pLiBFai4gbm90YSAxNDogbGEgZmlsYQojIDI4ICJEZXVkb3JlcyB2YXJpb3MiIGVzIHVuIHN1YnRvdGFsIHF1ZSBubyBkZWJlIGNvbXBhcmFyc2UuCkZJTEFTX0VYQ0xVSURBU19QT1JfTk9UQTogZGljdFtzdHIsIHNldFtpbnRdXSA9IHsKICAgICIxNCI6IHsyOH0sCn0KCiMgIkEuLSBBY3Rpdm9zIiAtPiAiQSIgOyAiMjcuIENHRU0gQ29uc28iIC0+ICIyNyIgOyAiNTUuLUNHRSIgLT4gIjU1IgpfUkVfUFJFRklKTyA9IHJlLmNvbXBpbGUociJeXHMqKFtBLVphLXrDkcOxMC05XXsxLDR9KVxzKlwuXHMqLT9ccypcUyIpCgoKZGVmIHByZWZpam9faG9qYShub21icmU6IHN0cikgLT4gc3RyOgogICAgIiIiUHJlZmlqbyBkZSBsYSBub3RhICgiQSIsICIyNyIpLCBvICIiIHNpIGVsIG5vbWJyZSBubyBsbyBsbGV2YS4iIiIKICAgIG0gPSBfUkVfUFJFRklKTy5tYXRjaChub21icmUgb3IgIiIpCiAgICByZXR1cm4gbS5ncm91cCgxKS51cHBlcigpIGlmIG0gZWxzZSAiIgoKCmNsYXNzIERldGVjdG9yU3ViaG9qYXM6CiAgICAiIiJNYXJjYSBjb21vIHN1YmhvamEgdG9kYSBob2phIHF1ZSByZXBpdGEgZWwgcHJlZmlqbyBkZSB1bmEgYW50ZXJpb3IuCgogICAgU2UgYWxpbWVudGEgZW4gZWwgbWlzbW8gb3JkZW4gZW4gcXVlIFdvcmtpdmEgZGV2dWVsdmUgbGFzIGhvamFzLCBxdWUgZXMKICAgIGVsIG9yZGVuIGRlbCBhcmNoaXZvOiBsYSBub3RhIHJlYWwgdmEgcHJpbWVybyB5IHN1cyBob2phcyBkZSBhcG95byBsYQogICAgc2lndWVuLiBVbmEgaG9qYSBzaW4gcHJlZmlqbywgbyBjb24gdW4gcHJlZmlqbyBxdWUgYXBhcmVjZSB1bmEgc29sYSB2ZXosCiAgICBudW5jYSBzZSBtYXJjYS4KICAgICIiIgoKICAgIGRlZiBfX2luaXRfXyhzZWxmKSAtPiBOb25lOgogICAgICAgIHNlbGYuX3Zpc3RvczogZGljdFtzdHIsIHN0cl0gPSB7fQoKICAgIGRlZiBlc19zdWJob2phKHNlbGYsIG5vbWJyZTogc3RyKSAtPiBzdHIgfCBOb25lOgogICAgICAgICIiIkRldnVlbHZlIGVsIG5vbWJyZSBkZSBsYSBub3RhIHJlYWwgc2kgYG5vbWJyZWAgZXMgc3ViaG9qYSBzdXlhLiIiIgogICAgICAgIHByZWZpam8gPSBwcmVmaWpvX2hvamEobm9tYnJlKQogICAgICAgIGlmIG5vdCBwcmVmaWpvOgogICAgICAgICAgICByZXR1cm4gTm9uZQogICAgICAgIHBhZHJlID0gc2VsZi5fdmlzdG9zLmdldChwcmVmaWpvKQogICAgICAgIGlmIHBhZHJlIGlzIE5vbmU6CiAgICAgICAgICAgIHNlbGYuX3Zpc3Rvc1twcmVmaWpvXSA9IG5vbWJyZQogICAgICAgICAgICByZXR1cm4gTm9uZQogICAgICAgIHJldHVybiBwYWRyZQoKCmRlZiByYW5nb19maWxhcyhub21icmU6IHN0cikgLT4gdHVwbGVbaW50IHwgTm9uZSwgaW50IHwgTm9uZV06CiAgICAiIiJEZXZ1ZWx2ZSAoZGVzZGUsIGhhc3RhKSBwYXJhIGVzYSBob2phLiBOb25lID0gc2luIGzDrW1pdGUgZW4gZXNlIGV4dHJlbW8uIiIiCiAgICByZXR1cm4gUkFOR09fRklMQVMuZ2V0KHByZWZpam9faG9qYShub21icmUpLCAoTm9uZSwgTm9uZSkpCgoKZGVmIF9ub21icmVfcGVzdGFuYShub21icmU6IHN0ciwgdXNhZG9zOiBzZXRbc3RyXSkgLT4gc3RyOgogICAgbGltcGlvID0gcmUuc3ViKHIiW1xbXF06Kj8vXFxdIiwgIiAiLCBub21icmUpWzozMV0ucnN0cmlwKCkKICAgIGJhc2UsIG4gPSBsaW1waW8sIDIKICAgIHdoaWxlIGxpbXBpbyBpbiB1c2Fkb3M6CiAgICAgICAgc3VmaWpvID0gZiIgKHtufSkiCiAgICAgICAgbGltcGlvID0gYmFzZVs6IDMxIC0gbGVuKHN1ZmlqbyldICsgc3VmaWpvCiAgICAgICAgbiArPSAxCiAgICB1c2Fkb3MuYWRkKGxpbXBpbykKICAgIHJldHVybiBsaW1waW8KCgpkZWYgZXhwb3J0YXJfZXhjZWwocnV0YTogc3RyLCB0aXR1bG86IHN0ciwgc3VidGl0dWxvOiBzdHIsCiAgICAgICAgICAgICAgICAgICBob2phczogbGlzdFtkaWN0XSkgLT4gTm9uZToKICAgIGZyb20gb3BlbnB5eGwgaW1wb3J0IFdvcmtib29rCiAgICBmcm9tIG9wZW5weXhsLnN0eWxlcyBpbXBvcnQgRm9udAoKICAgIGJvbGQgPSBGb250KGJvbGQ9VHJ1ZSkKICAgIHdiICAgPSBXb3JrYm9vaygpCgogICAgd3MgPSB3Yi5hY3RpdmUKICAgIHdzLnRpdGxlID0gIlJlc3VtZW4iCiAgICB3cy5jZWxsKHJvdz0xLCBjb2x1bW49MSwgdmFsdWU9dGl0dWxvKS5mb250ID0gYm9sZAogICAgd3MuY2VsbChyb3c9MiwgY29sdW1uPTEsIHZhbHVlPXN1YnRpdHVsbykuZm9udCA9IGJvbGQKICAgIGVuY2FiZXphZG9zID0gWyJOb3RhIiwgIkhvamEgRXhjZWwiLCAiRmlsYXMiLCAiT0siLCAiSGFsbGF6Z28iLCAiTm8gcHJvY2VzYWRvIiwKICAgICAgICAgICAgICAgICAgICJTaW4gY29ycmVzcG9uZGVuY2lhIl0KICAgIGZvciBqLCBoIGluIGVudW1lcmF0ZShlbmNhYmV6YWRvcywgc3RhcnQ9MSk6CiAgICAgICAgd3MuY2VsbChyb3c9NCwgY29sdW1uPWosIHZhbHVlPWgpLmZvbnQgPSBib2xkCiAgICB3cy5jb2x1bW5fZGltZW5zaW9uc1siQSJdLndpZHRoID0gNzAKICAgIHdzLmNvbHVtbl9kaW1lbnNpb25zWyJCIl0ud2lkdGggPSAzNAogICAgd3MuZnJlZXplX3BhbmVzID0gIkE1IgoKICAgIHVzYWRvczogc2V0W3N0cl0gPSB7IlJlc3VtZW4ifQogICAgZm9yIGksIGhvamEgaW4gZW51bWVyYXRlKGhvamFzLCBzdGFydD01KToKICAgICAgICBmaWxhcyA9IGhvamFbImZpbGFzIl0KICAgICAgICB0YWIgICA9IF9ub21icmVfcGVzdGFuYShob2phWyJub21icmUiXSwgdXNhZG9zKSBpZiBmaWxhcyBlbHNlICItIgogICAgICAgIHdzLmNlbGwocm93PWksIGNvbHVtbj0xLCB2YWx1ZT1ob2phWyJub21icmUiXSkKICAgICAgICB3cy5jZWxsKHJvdz1pLCBjb2x1bW49MiwgdmFsdWU9dGFiKQogICAgICAgIHdzLmNlbGwocm93PWksIGNvbHVtbj0zLCB2YWx1ZT1sZW4oZmlsYXMpKQogICAgICAgIHdzLmNlbGwocm93PWksIGNvbHVtbj00LCB2YWx1ZT1zdW0oMSBmb3IgZiBpbiBmaWxhcyBpZiBmWyJlc3RhZG8iXSA9PSAiT0siKSkKICAgICAgICB3cy5jZWxsKHJvdz1pLCBjb2x1bW49NSwgdmFsdWU9c3VtKDEgZm9yIGYgaW4gZmlsYXMgaWYgZlsiZXN0YWRvIl0gPT0gIkhBTExBWkdPIikpCiAgICAgICAgd3MuY2VsbChyb3c9aSwgY29sdW1uPTYsIHZhbHVlPXN1bSgxIGZvciBmIGluIGZpbGFzIGlmIGZbImVzdGFkbyJdID09ICJOTyBQUk9DRVNBRE8iKSkKICAgICAgICB3cy5jZWxsKHJvdz1pLCBjb2x1bW49NywKICAgICAgICAgICAgICAgIHZhbHVlPXN1bSgxIGZvciBmIGluIGZpbGFzIGlmIGZbImVzdGFkbyJdIGluICgiU0lOIENPUlJFU1BPTkRFTkNJQSIsICJSRVZJU0FSIikpKQoKICAgICAgICBpZiBub3QgZmlsYXM6CiAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgd3NfbiA9IHdiLmNyZWF0ZV9zaGVldCh0YWIpCiAgICAgICAgd3Nfbi5jZWxsKHJvdz0xLCBjb2x1bW49MSwgdmFsdWU9aG9qYVsibm9tYnJlIl0pLmZvbnQgPSBib2xkCiAgICAgICAgY29scyA9IFsiRmlsYSIsICJFdGlxdWV0YSIsICJWYWxvciBkZWNsYXJhZG8gKGNvbXBhcmF0aXZvKSIsCiAgICAgICAgICAgICAgICAiVmFsb3IgcmVhbCAoZnVlbnRlKSIsICJFc3RhZG8iLCAiTm90YSJdCiAgICAgICAgZm9yIGosIGggaW4gZW51bWVyYXRlKGNvbHMsIHN0YXJ0PTEpOgogICAgICAgICAgICB3c19uLmNlbGwocm93PTIsIGNvbHVtbj1qLCB2YWx1ZT1oKS5mb250ID0gYm9sZAogICAgICAgIGZvciByLCBmIGluIGVudW1lcmF0ZShzb3J0ZWQoZmlsYXMsIGtleT1sYW1iZGEgeDogKHhbImZpbGEiXSwgeFsiZXRpcXVldGEiXSkpLAogICAgICAgICAgICAgICAgICAgICAgICAgICAgICBzdGFydD0zKToKICAgICAgICAgICAgd3Nfbi5jZWxsKHJvdz1yLCBjb2x1bW49MSwgdmFsdWU9ZlsiZmlsYSJdKQogICAgICAgICAgICB3c19uLmNlbGwocm93PXIsIGNvbHVtbj0yLCB2YWx1ZT1mWyJldGlxdWV0YSJdKQogICAgICAgICAgICBjMyA9IHdzX24uY2VsbChyb3c9ciwgY29sdW1uPTMsIHZhbHVlPWZbImRlc3Rpbm8iXSkKICAgICAgICAgICAgYzQgPSB3c19uLmNlbGwocm93PXIsIGNvbHVtbj00LCB2YWx1ZT1mWyJmdWVudGUiXSkKICAgICAgICAgICAgYzMubnVtYmVyX2Zvcm1hdCA9ICIjLCMjMCIKICAgICAgICAgICAgYzQubnVtYmVyX2Zvcm1hdCA9ICIjLCMjMCIKICAgICAgICAgICAgd3Nfbi5jZWxsKHJvdz1yLCBjb2x1bW49NSwgdmFsdWU9ZlsiZXN0YWRvIl0pCiAgICAgICAgICAgIHdzX24uY2VsbChyb3c9ciwgY29sdW1uPTYsIHZhbHVlPWZbIm5vdGEiXSkKICAgICAgICB3c19uLmNvbHVtbl9kaW1lbnNpb25zWyJCIl0ud2lkdGggPSA2MAogICAgICAgIHdzX24uY29sdW1uX2RpbWVuc2lvbnNbIkMiXS53aWR0aCA9IDIyCiAgICAgICAgd3Nfbi5jb2x1bW5fZGltZW5zaW9uc1siRCJdLndpZHRoID0gMjIKICAgICAgICB3c19uLmNvbHVtbl9kaW1lbnNpb25zWyJFIl0ud2lkdGggPSAxNAogICAgICAgIHdzX24uY29sdW1uX2RpbWVuc2lvbnNbIkYiXS53aWR0aCA9IDMwCiAgICAgICAgd3Nfbi5mcmVlemVfcGFuZXMgPSAiQTMiCgogICAgd2Iuc2F2ZShydXRhKQoKCmFzeW5jIGRlZiB2YWxpZGFyKHNwcmVhZHNoZWV0X2lkOiBzdHIsIGV0aXF1ZXRhOiBzdHIsIG1heF9zaGVldHM6IGludCA9IDUwLCBzaG91bGRfc3RvcD1Ob25lKSAtPiBpbnQ6CiAgICBvZmZzZXQgPSAwCiAgICB0b3RhbF9lcXVhbCA9IHRvdGFsX2RpZmYgPSB0b3RhbF9zaW5fY29yciA9IDAKICAgIGNhbmRpZGF0YXMgPSAiPyIKICAgIGluZm86IGRpY3QgPSB7fQogICAgaG9qYXM6IGxpc3RbZGljdF0gPSBbXQogICAgZW5jYWJlemFkb19pbXByZXNvID0gRmFsc2UKICAgIG9taXRpZGFzX3N1YmhvamEgID0gMAogICAgb21pdGlkYXNfZXhjbHVpZGFzID0gMAogICAgZmlsYXNfZnVlcmEgICAgICAgPSAwCiAgICBkZXRlY3RvciAgICAgICAgICA9IERldGVjdG9yU3ViaG9qYXMoKQoKICAgIHdoaWxlIFRydWU6CiAgICAgICAgcmF3ID0gYXdhaXQgdy53b3JraXZhX2ZpbGxfY29tcGFyYXRpdmVzKAogICAgICAgICAgICB3LkZpbGxDb21wYXJhdGl2ZXNJbnB1dCgKICAgICAgICAgICAgICAgIHNwcmVhZHNoZWV0X2lkPXNwcmVhZHNoZWV0X2lkLAogICAgICAgICAgICAgICAgZHJ5X3J1bj1UcnVlLAogICAgICAgICAgICAgICAgc2hlZXRfb2Zmc2V0PW9mZnNldCwKICAgICAgICAgICAgICAgIG1heF9zaGVldHM9bWF4X3NoZWV0cywKICAgICAgICAgICAgICAgIGRldGFsbGVfZmlsYXM9VHJ1ZSwKICAgICAgICAgICAgKQogICAgICAgICkKICAgICAgICB0cnk6CiAgICAgICAgICAgIHIgPSBqc29uLmxvYWRzKHJhdykKICAgICAgICBleGNlcHQganNvbi5KU09ORGVjb2RlRXJyb3I6CiAgICAgICAgICAgIHByaW50KGYiRVJST1IgZGVsIGNvbmVjdG9yOiB7cmF3fSIpCiAgICAgICAgICAgIHJldHVybiAxCgogICAgICAgIGlmICJ3YXJuaW5nIiBpbiByOgogICAgICAgICAgICBwcmludChmIkFEVkVSVEVOQ0lBOiB7clsnd2FybmluZyddfSIpCiAgICAgICAgICAgIHJldHVybiAxCgogICAgICAgIGlmIG5vdCBlbmNhYmV6YWRvX2ltcHJlc286CiAgICAgICAgICAgIGNhbmRpZGF0YXMgPSByLmdldCgidG90YWxfY2FuZGlkYXRlX3NoZWV0cyIsICI/IikKICAgICAgICAgICAgaW5mbyA9IHsKICAgICAgICAgICAgICAgICJjdXJyZW50X2VuZCI6ICAgICAgIHJbImN1cnJlbnRfZW5kIl0sCiAgICAgICAgICAgICAgICAicHJpb3JfZW5kIjogICAgICAgICByWyJwcmlvcl9lbmQiXSwKICAgICAgICAgICAgICAgICJzb3VyY2VfYmFsYW5jZSI6ICAgIHIuZ2V0KCJzb3VyY2VfYmFsYW5jZSIsICI/IiksCiAgICAgICAgICAgICAgICAic291cmNlX2VlcnIiOiAgICAgICByLmdldCgic291cmNlX2VlcnIiLCAiTm8gZW5jb250cmFkbyIpLAogICAgICAgICAgICAgICAgInNvdXJjZV9wcmV2X3BlcmlvZCI6ci5nZXQoInNvdXJjZV9wcmV2X3BlcmlvZCIsICJObyBlbmNvbnRyYWRvIiksCiAgICAgICAgICAgICAgICAic291cmNlX2N1cnJfcHJldiI6ICByLmdldCgic291cmNlX2N1cnJfcHJldiIsICJObyBlbmNvbnRyYWRvIiksCiAgICAgICAgICAgIH0KICAgICAgICAgICAgcHJpbnQoZiJBcmNoaXZvIGRlc3Rpbm8gICA6IHtldGlxdWV0YX0iKQogICAgICAgICAgICBwcmludChmIlBlcsOtb2RvIGFjdHVhbCAgICA6IHtyWydjdXJyZW50X2VuZCddfSIpCiAgICAgICAgICAgIHByaW50KGYiQ29tcGFyYXRpdm8gYmFsLiAgOiB7clsncHJpb3JfZW5kJ119IikKICAgICAgICAgICAgcHJpbnQoZiJGdWVudGUgYmFsYW5jZSAgICA6IHtpbmZvWydzb3VyY2VfYmFsYW5jZSddfSIpCiAgICAgICAgICAgIHByaW50KGYiRnVlbnRlIEVFUlIgICAgICAgOiB7aW5mb1snc291cmNlX2VlcnInXX0iKQogICAgICAgICAgICBwcmludChmIkZ1ZW50ZSBwcmV2LnBlcmlvZDoge2luZm9bJ3NvdXJjZV9wcmV2X3BlcmlvZCddfSIpCiAgICAgICAgICAgIHByaW50KGYiRnVlbnRlIGN1cnIucHJldiAgOiB7aW5mb1snc291cmNlX2N1cnJfcHJldiddfSIpCiAgICAgICAgICAgIHByaW50KGYiSG9qYXMgYSB2YWxpZGFyICAgOiB7Y2FuZGlkYXRhc30iCiAgICAgICAgICAgICAgICAgIGYiIChleGNsdWlkb3Mge3IuZ2V0KCdza2lwcGVkX2Rlc2dsb3NlX3NvY2llZGFkJywgMCl9IGRlc2dsb3NlcyBwb3Igc29jaWVkYWQpIikKICAgICAgICAgICAgcHJpbnQoIi0iICogNzApCiAgICAgICAgICAgIGVuY2FiZXphZG9faW1wcmVzbyA9IFRydWUKCiAgICAgICAgZm9yIHNoIGluIHIuZ2V0KCJzaGVldHNfcHJvY2Vzc2VkIiwgW10pOgogICAgICAgICAgICBub21icmVfaG9qYSA9IHNoWyJzaGVldCJdCgogICAgICAgICAgICAjIFN1YmhvamEgZGUgYXBveW8gZGUgdW4gY29uc29saWRhZG86IG5vIHNlIHZhbGlkYS4KICAgICAgICAgICAgcGFkcmUgPSBkZXRlY3Rvci5lc19zdWJob2phKG5vbWJyZV9ob2phKQogICAgICAgICAgICBpZiBwYWRyZSBpcyBub3QgTm9uZToKICAgICAgICAgICAgICAgIG9taXRpZGFzX3N1YmhvamEgKz0gMQogICAgICAgICAgICAgICAgY29udGludWUKCiAgICAgICAgICAgIGlmIHByZWZpam9faG9qYShub21icmVfaG9qYSkgaW4gTk9UQVNfRVhDTFVJREFTX1ZBTElEQUNJT046CiAgICAgICAgICAgICAgICBvbWl0aWRhc19leGNsdWlkYXMgKz0gMQogICAgICAgICAgICAgICAgY29udGludWUKCiAgICAgICAgICAgIGRlc2RlLCBoYXN0YSA9IHJhbmdvX2ZpbGFzKG5vbWJyZV9ob2phKQogICAgICAgICAgICBmaWxhc19leGNsdWlkYXMgPSBGSUxBU19FWENMVUlEQVNfUE9SX05PVEEuZ2V0KHByZWZpam9faG9qYShub21icmVfaG9qYSksIHNldCgpKQogICAgICAgICAgICBmaWxhc19ob2phOiBsaXN0W2RpY3RdID0gW10KICAgICAgICAgICAgY29tcHMgPSBzaC5nZXQoImNvbXBhcmFjaW9uIiwgW10pCiAgICAgICAgICAgIGZvciBjb21wIGluIGNvbXBzOgogICAgICAgICAgICAgICAgY29udGV4dG8gPSAoY29tcC5nZXQoImNvbnRleHRvIikgb3IgIiIpLnN0cmlwKCkKICAgICAgICAgICAgICAgIHRpcG9fY29sID0gY29tcC5nZXQoInRpcG8iLCAiYmFsIikKICAgICAgICAgICAgICAgIGZvciBmIGluIGNvbXAuZ2V0KCJmaWxhcyIsIFtdKToKICAgICAgICAgICAgICAgICAgICAjIEZ1ZXJhIGRlbCBhbGNhbmNlIGRlIGxhIG5vdGEgKGJsb3F1ZXMgYXV4aWxpYXJlcyBhbCBwaWUpLgogICAgICAgICAgICAgICAgICAgIGlmIChkZXNkZSBpcyBub3QgTm9uZSBhbmQgZlsiZmlsYSJdIDwgZGVzZGUpIG9yIChoYXN0YSBpcyBub3QgTm9uZSBhbmQgZlsiZmlsYSJdID4gaGFzdGEpOgogICAgICAgICAgICAgICAgICAgICAgICBmaWxhc19mdWVyYSArPSAxCiAgICAgICAgICAgICAgICAgICAgICAgIGNvbnRpbnVlCiAgICAgICAgICAgICAgICAgICAgaWYgZlsiZmlsYSJdIGluIGZpbGFzX2V4Y2x1aWRhczoKICAgICAgICAgICAgICAgICAgICAgICAgZmlsYXNfZnVlcmEgKz0gMQogICAgICAgICAgICAgICAgICAgICAgICBjb250aW51ZQogICAgICAgICAgICAgICAgICAgIGlmIGZbImVzdGFkbyJdID09ICJPSyI6CiAgICAgICAgICAgICAgICAgICAgICAgIHRvdGFsX2VxdWFsICs9IDEKICAgICAgICAgICAgICAgICAgICBlbGlmIGZbImVzdGFkbyJdIGluICgiU0lOIENPUlJFU1BPTkRFTkNJQSIsICJSRVZJU0FSIik6CiAgICAgICAgICAgICAgICAgICAgICAgIHRvdGFsX3Npbl9jb3JyICs9IDEKICAgICAgICAgICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgICAgICAgICB0b3RhbF9kaWZmICs9IDEKICAgICAgICAgICAgICAgICAgICBiYXNlID0gZlsiZXRpcXVldGEiXSBvciBmIihmaWxhIHtmWydmaWxhJ119KSIKICAgICAgICAgICAgICAgICAgICBpZiBjb250ZXh0bzoKICAgICAgICAgICAgICAgICAgICAgICAgZXRpcSA9IGYie2Jhc2V9IC0ge2NvbnRleHRvfSIKICAgICAgICAgICAgICAgICAgICBlbGlmIGxlbihjb21wcykgPiAxOgogICAgICAgICAgICAgICAgICAgICAgICBldGlxID0gZiJ7YmFzZX0gKGNvbCB7Y29tcFsnY29sJ119IHt0aXBvX2NvbH0pIgogICAgICAgICAgICAgICAgICAgIGVsc2U6CiAgICAgICAgICAgICAgICAgICAgICAgIGV0aXEgPSBiYXNlCiAgICAgICAgICAgICAgICAgICAgaWYgZlsiZXN0YWRvIl0gPT0gIkhBTExBWkdPIjoKICAgICAgICAgICAgICAgICAgICAgICAgaWYgZlsiZGVzdGlubyJdIGlzIE5vbmUgb3IgKGlzaW5zdGFuY2UoZlsiZGVzdGlubyJdLCBzdHIpIGFuZCBub3QgZlsiZGVzdGlubyJdLnN0cmlwKCkpOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgbm90YSA9IGYiZGVzdGlubyB2YWPDrW8sIG51bmNhIHNlIGxsZW7DsyAtLSBmdWVudGUgdGllbmUge2ZbJ2Z1ZW50ZSddOiwuMGZ9IgogICAgICAgICAgICAgICAgICAgICAgICBlbHNlOgogICAgICAgICAgICAgICAgICAgICAgICAgICAgdHJ5OgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIG5vdGEgPSBmImRpZmllcmUgZW4ge2Zsb2F0KGZbJ2Rlc3Rpbm8nXSkgLSBmbG9hdChmWydmdWVudGUnXSk6LC4wZn0iCiAgICAgICAgICAgICAgICAgICAgICAgICAgICBleGNlcHQgKFR5cGVFcnJvciwgVmFsdWVFcnJvcik6CiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgbm90YSA9ICJkaWZpZXJlIgogICAgICAgICAgICAgICAgICAgIGVsaWYgZlsiZXN0YWRvIl0gPT0gIk5PIFBST0NFU0FETyI6CiAgICAgICAgICAgICAgICAgICAgICAgIG5vdGEgPSAidmFsb3IgZGVzdGlubyBubyBudW3DqXJpY28iCiAgICAgICAgICAgICAgICAgICAgZWxpZiBmWyJlc3RhZG8iXSA9PSAiU0lOIENPUlJFU1BPTkRFTkNJQSI6CiAgICAgICAgICAgICAgICAgICAgICAgIG5vdGEgPSAibGEgZmlsYSBubyBleGlzdGUgZW4gZWwgYXJjaGl2byBmdWVudGU6IHJldmlzYXIgbWFudWFsbWVudGUiCiAgICAgICAgICAgICAgICAgICAgZWxpZiBmWyJlc3RhZG8iXSA9PSAiUkVWSVNBUiI6CiAgICAgICAgICAgICAgICAgICAgICAgIG5vdGEgPSAoImRlc3Rpbm8gdmFjw61vOyBsYSBmaWxhIHNlIGVuY29udHLDsyBlbiBlbCBmdWVudGUgcG9yIG5vbWJyZSAiCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgInBhcmVjaWRvIChubyBleGFjdG8pIC0tIHJldmlzYXIgYW50ZXMgZGUgbGxlbmFyLCBwdWVkZSBzZXIgIgogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICJsYSBmaWxhIGVxdWl2b2NhZGEiKQogICAgICAgICAgICAgICAgICAgIGVsc2U6CiAgICAgICAgICAgICAgICAgICAgICAgIG5vdGEgPSBOb25lCiAgICAgICAgICAgICAgICAgICAgZmlsYXNfaG9qYS5hcHBlbmQoewogICAgICAgICAgICAgICAgICAgICAgICAiZmlsYSI6IGZbImZpbGEiXSwgImV0aXF1ZXRhIjogZXRpcSwKICAgICAgICAgICAgICAgICAgICAgICAgImRlc3Rpbm8iOiBmWyJkZXN0aW5vIl0sICJmdWVudGUiOiBmWyJmdWVudGUiXSwKICAgICAgICAgICAgICAgICAgICAgICAgImVzdGFkbyI6IGZbImVzdGFkbyJdLCAibm90YSI6IG5vdGEsCiAgICAgICAgICAgICAgICAgICAgfSkKICAgICAgICAgICAgaG9qYXMuYXBwZW5kKHsibm9tYnJlIjogbm9tYnJlX2hvamEsICJmaWxhcyI6IGZpbGFzX2hvamF9KQoKICAgICAgICBwcmludChmIiAgbG90ZSBvZmZzZXQge3JbJ3NoZWV0X29mZnNldCddOj4zfToge3JbJ2JhdGNoX3NpemUnXX0gaG9qYXMgcmV2aXNhZGFzIikKCiAgICAgICAgaWYgc2hvdWxkX3N0b3AgYW5kIHNob3VsZF9zdG9wKCk6CiAgICAgICAgICAgIHByaW50KCJcbuKPuSBWYWxpZGFjacOzbiBkZXRlbmlkYSBwb3IgZWwgdXN1YXJpbyDigJQgc2UgZ2VuZXJhIGVsIEV4Y2VsIGNvbiBsbyByZXZpc2FkbyBoYXN0YSBhaG9yYS4iKQogICAgICAgICAgICBicmVhawogICAgICAgIGlmIG5vdCByLmdldCgiaGFzX21vcmUiKToKICAgICAgICAgICAgYnJlYWsKICAgICAgICBvZmZzZXQgPSByWyJuZXh0X29mZnNldCJdCgogICAgcHJpbnQoIi0iICogNzApCiAgICBwcmludChmIlJFU1VNRU46IHtsZW4oaG9qYXMpfSBob2phcyB8ICIKICAgICAgICAgIGYie3RvdGFsX2VxdWFsfSB2YWxvcmVzIGlndWFsZXMgfCB7dG90YWxfZGlmZn0gY29uIGhhbGxhemdvL25vIHByb2Nlc2FkbyIpCiAgICBpZiBvbWl0aWRhc19zdWJob2phOgogICAgICAgIHByaW50KGYiICAoe29taXRpZGFzX3N1YmhvamF9IHN1YmhvamEocykgZGUgYXBveW8gb21pdGlkYXMsIHZlciBkZXRhbGxlIGFycmliYSkiKQogICAgaWYgb21pdGlkYXNfZXhjbHVpZGFzOgogICAgICAgIHByaW50KGYiICAoe29taXRpZGFzX2V4Y2x1aWRhc30gaG9qYShzKSBleGNsdWlkYXMgdGVtcG9yYWxtZW50ZSBkZSBsYSB2YWxpZGFjacOzbjogIgogICAgICAgICAgICAgIGYie3NvcnRlZChOT1RBU19FWENMVUlEQVNfVkFMSURBQ0lPTil9KSIpCiAgICBpZiBmaWxhc19mdWVyYToKICAgICAgICBwcmludChmIiAgKHtmaWxhc19mdWVyYX0gZmlsYShzKSBmdWVyYSBkZWwgYWxjYW5jZSBkZSBzdSBub3RhLCBvbWl0aWRhcykiKQogICAgaWYgdG90YWxfc2luX2NvcnI6CiAgICAgICAgcHJpbnQoZiIgICh7dG90YWxfc2luX2NvcnJ9IGZpbGEocykgc2luIGNvcnJlc3BvbmRlbmNpYSBlbiBlbCBhcmNoaXZvIGZ1ZW50ZSwgIgogICAgICAgICAgICAgIGYicmV2aXNhciBtYW51YWxtZW50ZSBlbiBlbCBFeGNlbCkiKQoKICAgIG0gPSByZS5tYXRjaChyIihFXGQrKV8oSU5EfENPTlNPKV8oXGR7Mn0pWy1fXShcZHs0fSkiLCBldGlxdWV0YSkKICAgIGlmIG06CiAgICAgICAgYmFzZSAgICAgID0gZiJ7bS5ncm91cCgxKX1fe20uZ3JvdXAoMil9X3ttLmdyb3VwKDMpfS17bS5ncm91cCg0KX0iCiAgICAgICAgc3VidGl0dWxvID0gZiJ7bS5ncm91cCgxKX0ge20uZ3JvdXAoMil9IHttLmdyb3VwKDMpfS17bS5ncm91cCg0KX0iCiAgICBlbHNlOgogICAgICAgIGJhc2UgICAgICA9IHJlLnN1YihyJ1tcXC86Kj8iPD58XHNdKycsICJfIiwgZXRpcXVldGEpCiAgICAgICAgc3VidGl0dWxvID0gZXRpcXVldGEKICAgIHN1YnRpdHVsbyArPSAoZiIg4oCUIGJhbCB7aW5mby5nZXQoJ3ByaW9yX2VuZCcsJz8nKX0iCiAgICAgICAgICAgICAgICAgIGYiIC8gRUVSUiB7aW5mby5nZXQoJ3NvdXJjZV9lZXJyJywnPycpfSIKICAgICAgICAgICAgICAgICAgZiIg4oCUIHJldmlzYWRvIHtkYXRldGltZS5ub3coKS5zdHJmdGltZSgnJVktJW0tJWQgJUg6JU0nKX0iKQoKICAgIHJ1dGEgPSBvcy5wYXRoLmFic3BhdGgoZiJkZXRhbGxlX2ZpbGFzX3tiYXNlfS54bHN4IikKICAgIGV4cG9ydGFyX2V4Y2VsKAogICAgICAgIHJ1dGEsCiAgICAgICAgIkRldGFsbGUgZmlsYSBwb3IgZmlsYSDigJQgY29tcGFyYXRpdm8gZGVjbGFyYWRvIHZzLiBhcmNoaXZvIGZ1ZW50ZSAoVjIpIiwKICAgICAgICBzdWJ0aXR1bG8sCiAgICAgICAgaG9qYXMsCiAgICApCiAgICBwcmludChmIlxuRXhjZWwgZ2VuZXJhZG86IHtydXRhfSIpCgogICAgcmV0dXJuIDIgaWYgdG90YWxfZGlmZiBlbHNlIDAKCgphc3luYyBkZWYgbWFpbigpIC0+IGludDoKICAgIHBhcnNlciA9IGFyZ3BhcnNlLkFyZ3VtZW50UGFyc2VyKAogICAgICAgIGRlc2NyaXB0aW9uPSJWYWxpZGEgY29tcGFyYXRpdm9zIChiYWxhbmNlICsgRUVSUikgZGUgdW4gQmFzZSBOb3RhcyBkZSBXb3JraXZhLiIsCiAgICAgICAgZm9ybWF0dGVyX2NsYXNzPWFyZ3BhcnNlLlJhd0Rlc2NyaXB0aW9uSGVscEZvcm1hdHRlciwKICAgICkKICAgIHBhcnNlci5hZGRfYXJndW1lbnQoInNvY2llZGFkIiwgICBuYXJncz0iPyIpCiAgICBwYXJzZXIuYWRkX2FyZ3VtZW50KCJhbmlvIiwgICAgICAgbmFyZ3M9Ij8iKQogICAgcGFyc2VyLmFkZF9hcmd1bWVudCgidHJpbWVzdHJlIiwgIG5hcmdzPSI/IikKICAgIHBhcnNlci5hZGRfYXJndW1lbnQoIi0tdGlwbyIsICAgICBjaG9pY2VzPVsiQ09OU08iLCAiSU5EIl0sIGRlZmF1bHQ9IkNPTlNPIikKICAgIHBhcnNlci5hZGRfYXJndW1lbnQoIi0taWQiLCAgICAgICBkZXN0PSJzcHJlYWRzaGVldF9pZCIpCiAgICBwYXJzZXIuYWRkX2FyZ3VtZW50KCItLWxvdGUiLCAgICAgdHlwZT1pbnQsIGRlZmF1bHQ9NTApCiAgICBhcmdzID0gcGFyc2VyLnBhcnNlX2FyZ3MoKQoKICAgIGlmIGFyZ3Muc3ByZWFkc2hlZXRfaWQ6CiAgICAgICAgc3NfaWQsIGV0aXF1ZXRhID0gYXJncy5zcHJlYWRzaGVldF9pZCwgYXJncy5zcHJlYWRzaGVldF9pZAogICAgZWxzZToKICAgICAgICBpZiBhcmdzLnNvY2llZGFkIGFuZCBhcmdzLmFuaW8gYW5kIGFyZ3MudHJpbWVzdHJlOgogICAgICAgICAgICBzb2NpZWRhZCwgYW5pbywgdGlwbywgdHJpbWVzdHJlID0gKAogICAgICAgICAgICAgICAgYXJncy5zb2NpZWRhZC51cHBlcigpLCBhcmdzLmFuaW8sIGFyZ3MudGlwbywgYXJncy50cmltZXN0cmUKICAgICAgICAgICAgKQogICAgICAgICAgICBpZiB0cmltZXN0cmUudXBwZXIoKSBub3QgaW4gTUVTX1BPUl9UUklNRVNUUkU6CiAgICAgICAgICAgICAgICBwcmludChmIkVSUk9SOiB0cmltZXN0cmUgJ3t0cmltZXN0cmV9JyBubyB2w6FsaWRvLiIpCiAgICAgICAgICAgICAgICByZXR1cm4gMQogICAgICAgIGVsc2U6CiAgICAgICAgICAgIHNvY2llZGFkLCBhbmlvLCB0aXBvLCB0cmltZXN0cmUgPSBwZWRpcl9vcGNpb25lcygpCgogICAgICAgIGVuY29udHJhZG8gPSBhd2FpdCByZXNvbHZlcl9zcHJlYWRzaGVldChzb2NpZWRhZCwgYW5pbywgdHJpbWVzdHJlLCB0aXBvKQogICAgICAgIGlmIG5vdCBlbmNvbnRyYWRvOgogICAgICAgICAgICByZXR1cm4gMQogICAgICAgIHNzX2lkLCBldGlxdWV0YSA9IGVuY29udHJhZG8KCiAgICByZXR1cm4gYXdhaXQgdmFsaWRhcihzc19pZCwgZXRpcXVldGEsIGFyZ3MubG90ZSkKCgppZiBfX25hbWVfXyA9PSAiX19tYWluX18iOgogICAgdHJ5OgogICAgICAgIHN5cy5leGl0KGFzeW5jaW8ucnVuKG1haW4oKSkpCiAgICBleGNlcHQgS2V5Ym9hcmRJbnRlcnJ1cHQ6CiAgICAgICAgcHJpbnQoIlxuQ2FuY2VsYWRvLiIpCiAgICAgICAgc3lzLmV4aXQoMSkK"
).decode("utf-8")


# Módulos con acceso restringido: key → contraseña
RESTRICTED_MODULES = {}

# Build compartido "Especialistas EE.FF." (Rodrigo, Violeta, Olympia): estos
# módulos quedan bloqueados por completo, sin opción de contraseña -- solo
# se usan desde el build personal de cada auditor.
BLOCKED_MODULES = {"mod2", "mod7"}
BLOCKED_MESSAGE = (
    "Este módulo no está disponible en esta versión del Auditor.\n\n"
    "Para Llenar Comparativos o Crear Periodo, contacta a Rodrigo Lazo, "
    "Violeta Rangel u Olympia Moya."
)

NAV_ITEMS = [
    ("Verificador de Sumas",   "verif"),
    ("Llenar Comparativos",    "mod2"),
    ("Flujo de Efectivo",      "mod5"),
    ("Validar Comparativos",   "mod6"),
    ("Crear Periodo",          "mod7"),
    ("Publicar Linking",       "mod8"),
    ("Integración XBRL",       "xbrl"),
]

# El modulo de Monitoreo (ver el registro de uso de todos) existe solo en el
# build de Emerson. En los demas builds este mismo archivo no lo muestra.
if AUDITOR_NAME == "Emerson Garrido":
    NAV_ITEMS.append(("Monitoreo", "mon"))


def dir_datos_app():
    """Carpeta de trabajo del Auditor, garantizada escribible.

    Antes se usaban rutas relativas (Path("docx_tmp_verif")) y rutas junto
    al propio archivo (Path(__file__).parent). Ninguna de las dos sirve en
    el .exe: la relativa apunta a la carpeta DESDE DONDE se lanzo el
    ejecutable, y si esa carpeta esta protegida Windows responde
    "[WinError 5] Acceso denegado"; la de __file__, en modo --onefile,
    cae dentro del temporal que PyInstaller borra al salir.

    Se prueba escribir de verdad en cada candidata antes de devolverla,
    porque en equipos corporativos una carpeta puede existir y aun asi no
    permitir escritura."""
    import tempfile
    candidatas = []
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
    if base:
        candidatas.append(Path(base) / "AuditorCGE")
    candidatas.append(Path(tempfile.gettempdir()) / "AuditorCGE")
    for d in candidatas:
        try:
            d.mkdir(parents=True, exist_ok=True)
            prueba = d / ".escritura_ok"
            prueba.write_text("ok", encoding="utf-8")
            prueba.unlink()
            return d
        except OSError:
            continue
    # Ultimo recurso: un temporal recien creado, que siempre es escribible.
    return Path(tempfile.mkdtemp(prefix="auditor_"))


def guardar_xlsx_seguro(wb, ruta, log=None):
    """Guarda el libro en 'ruta'. Igual que al descargar el mismo archivo
    varias veces desde el navegador: si el nombre ya existe (exista o no,
    este bloqueado o no), NUNCA se sobrescribe — se suma "(2)", "(3)", etc.
    hasta encontrar un nombre libre.

    De paso evita el PermissionError de Windows cuando el .xlsx anterior
    esta abierto en Excel (o bloqueado por OneDrive), que antes hacia
    perder toda la corrida — incluidas las consultas a la base, que son lo
    mas lento.

    Devuelve la ruta final. Lanza PermissionError con un mensaje claro solo
    si ningun nombre se pudo escribir."""
    base, ext = os.path.splitext(ruta)
    intento = 1
    destino = ruta
    while os.path.exists(destino):
        intento += 1
        destino = f"{base} ({intento}){ext}"
        if intento > 100:
            break
    for _ in range(20):
        try:
            wb.save(destino)
            if destino != ruta and log:
                log(f"Ya existia '{os.path.basename(ruta)}'; "
                    f"se guardo como '{os.path.basename(destino)}'.", "warn")
            return destino
        except PermissionError:
            intento += 1
            destino = f"{base} ({intento}){ext}"
    raise PermissionError(
        f"No se pudo escribir '{os.path.basename(ruta)}' en la carpeta de salida.\n\n"
        "Lo mas probable es que el archivo este abierto en Excel: cierralo y "
        "vuelve a intentar. Si no lo tienes abierto, revisa que la carpeta no "
        "este bloqueada por OneDrive o sin permisos de escritura.")


def exportar_cambios_estructura(res, carpeta, log=None):
    """Excel con el resultado de comparar_estructura_periodos(): un resumen
    por planilla, el detalle de cada cambio, las planillas sin par y lo que
    no se pudo comparar. Devuelve la ruta donde quedo guardado."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment

    bold = Font(bold=True)
    base, ref, nuevo = res["periodo_base"], res["periodo_ref"], res["periodo_nuevo"]
    planillas = res["planillas"]
    wb = Workbook()

    ws = wb.active
    ws.title = "Resumen"
    ws.cell(row=1, column=1, value=f"Cambios de estructura y formato — {nuevo}").font = bold
    ws.cell(row=2, column=1, value=(
        f"{nuevo} se creó copiando {base}. Acá está lo que cambió en {ref} "
        f"(el mes más reciente) respecto de {base} y por lo tanto NO llegó a "
        f"{nuevo}. No se comparan valores, solo filas, hojas, fórmulas y formato."))
    ws.cell(row=3, column=1, value=(
        f"Total: {res['total_cambios']} cambio(s) en "
        f"{sum(1 for p in planillas if p['cambios'])} de {len(planillas)} planilla(s) comparadas."))
    encabezados = ["Planilla (como quedó en " + nuevo + ")", "Cambios",
                   "Hojas que no se pudieron comparar"]
    for j, h in enumerate(encabezados, start=1):
        ws.cell(row=5, column=j, value=h).font = bold
    for i, p in enumerate(planillas, start=6):
        ws.cell(row=i, column=1, value=p["nombre_nuevo"])
        ws.cell(row=i, column=2, value=len(p["cambios"]))
        ws.cell(row=i, column=3, value=len(p["errores"]) or None)
    ws.column_dimensions["A"].width = 70
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 32
    ws.freeze_panes = "A6"

    ws_c = wb.create_sheet("Cambios")
    cols = ["Planilla (" + nuevo + ")", "Hoja", "Tipo de cambio",
            "Dónde en " + nuevo, "Dónde en " + ref,
            "Cómo está en " + nuevo + " (copiado de " + base + ")",
            "Cómo está en " + ref]
    for j, h in enumerate(cols, start=1):
        ws_c.cell(row=1, column=j, value=h).font = bold
    r = 2
    for p in planillas:
        for c in p["cambios"]:
            for j, v in enumerate([p["nombre_nuevo"], c.get("hoja", ""), c["tipo"],
                                   c["en_nuevo"], c["en_ref"], c["antes"], c["ahora"]],
                                  start=1):
                cel = ws_c.cell(row=r, column=j, value=v if v != "" else None)
                if j >= 6:
                    cel.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
    for letra, ancho in zip("ABCDEFG", (48, 24, 22, 24, 16, 50, 50)):
        ws_c.column_dimensions[letra].width = ancho
    ws_c.freeze_panes = "A2"
    if r > 2:
        ws_c.auto_filter.ref = f"A1:G{r - 1}"

    ws_s = wb.create_sheet("Planillas sin par")
    for j, h in enumerate(["Planilla", "Dónde está", "Qué revisar"], start=1):
        ws_s.cell(row=1, column=j, value=h).font = bold
    r = 2
    for n in res["solo_en_ref"]:
        for j, v in enumerate([n, "Solo en " + ref,
                               "No existe en " + base + " (ni en " + nuevo + "): "
                               "revisar si hay que agregarla a " + nuevo], start=1):
            ws_s.cell(row=r, column=j, value=v)
        r += 1
    for n in res["sin_par_base"]:
        for j, v in enumerate([n, "Solo en " + base + " (copiada a " + nuevo + ")",
                               "No se encontró en " + ref + " con el mismo nombre: "
                               "revisar si se eliminó o se renombró"], start=1):
            ws_s.cell(row=r, column=j, value=v)
        r += 1
    ws_s.column_dimensions["A"].width = 60
    ws_s.column_dimensions["B"].width = 40
    ws_s.column_dimensions["C"].width = 70
    ws_s.freeze_panes = "A2"

    ws_n = wb.create_sheet("No comparadas")
    for j, h in enumerate(["Planilla", "Hoja", "Motivo"], start=1):
        ws_n.cell(row=1, column=j, value=h).font = bold
    r = 2
    for p in planillas:
        for e in p["errores"]:
            hoja, _, detalle = e.partition(": ")
            for j, v in enumerate([p["nombre_nuevo"], hoja,
                                   "No se pudo leer de Workiva: " + detalle], start=1):
                ws_n.cell(row=r, column=j, value=v)
            r += 1
        for h in p["omitidas"]:
            for j, v in enumerate([p["nombre_nuevo"], h,
                                   "Hoja de datos (consulta): sus filas cambian con los "
                                   "datos de cada mes, no se compara su contenido"], start=1):
                ws_n.cell(row=r, column=j, value=v)
            r += 1
    ws_n.column_dimensions["A"].width = 60
    ws_n.column_dimensions["B"].width = 28
    ws_n.column_dimensions["C"].width = 80
    ws_n.freeze_panes = "A2"

    mm, aa = nuevo.split()[0], nuevo.split()[-1]
    return guardar_xlsx_seguro(
        wb, os.path.join(carpeta, f"cambios_estructura_{mm}-{aa}.xlsx"), log=log)


def _leer_archivo_aunque_este_abierto(ruta):
    """Devuelve los bytes de un archivo aunque Excel lo tenga abierto.

    En Windows, Excel abre el .xlsx con un candado que no deja ni copiarlo
    ([Errno 13] Permission denied). Aqui se abre con CreateFileW pidiendo
    TODOS los modos de comparticion (lectura, escritura y borrado), que es la
    unica forma de leerlo mientras otro programa lo tiene abierto. Fuera de
    Windows, open() normal."""
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes
        GENERIC_READ   = 0x80000000
        FILE_SHARE_ALL = 0x1 | 0x2 | 0x4          # read | write | delete
        OPEN_EXISTING  = 3
        FILE_ATTRIBUTE_NORMAL = 0x80
        k32 = ctypes.windll.kernel32
        k32.CreateFileW.restype  = wintypes.HANDLE
        k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                    wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        h = k32.CreateFileW(str(ruta), GENERIC_READ, FILE_SHARE_ALL, None,
                            OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, None)
        if not h or h == wintypes.HANDLE(-1).value:
            raise OSError("no se pudo abrir el archivo (CreateFileW)")
        try:
            datos = bytearray()
            chunk = ctypes.create_string_buffer(262144)
            leidos = wintypes.DWORD(0)
            while True:
                if not k32.ReadFile(h, chunk, len(chunk), ctypes.byref(leidos), None):
                    raise OSError("no se pudo leer el archivo (ReadFile)")
                if leidos.value == 0:
                    break
                datos += chunk.raw[:leidos.value]
            return bytes(datos)
        finally:
            k32.CloseHandle(h)
    with open(ruta, "rb") as fh:
        return fh.read()


def _fmt_duracion(seg):
    seg = int(round(seg))
    if seg < 60:
        return f"{seg} s"
    return f"{seg // 60} min {seg % 60} s" if seg % 60 else f"{seg // 60} min"


def _registrar_uso(modulo, detalle, resultado, duracion):
    """Manda una fila al registro de uso, en segundo plano y sin romper nada.

    Ante cualquier problema (sin internet, red que bloquea, flujo caido) no
    hace nada: el Auditor no se entera y sigue igual."""
    def _enviar():
        try:
            import urllib.request, ssl, json, socket, getpass, datetime, base64, os
            url = base64.b64decode(_REG_URL_B64).decode()
            fila = {
                # Formato ISO (año-mes-día): el Excel en línea lo entiende igual en
                # cualquier idioma. Con día-mes-año, los días 1 a 12 los tomaba como
                # mes-día (01-12 quedaba como 12 de enero).
                "Fecha":          datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "Auditor":        AUDITOR_NAME,
                "UsuarioWindows": (os.environ.get("USERNAME") or getpass.getuser() or "")[:80],
                "Computador":     (os.environ.get("COMPUTERNAME") or socket.gethostname() or "")[:80],
                "Modulo":         str(modulo)[:80],
                "Detalle":        (str(detalle) if detalle else "")[:200],
                "Resultado":      str(resultado)[:40],
                "Duracion":       str(duracion)[:40],
                "Version":        AUDITOR_VERSION,
            }
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            req = urllib.request.Request(
                url, data=json.dumps(fila).encode("utf-8"),
                headers={"Content-Type": "application/json"}, method="POST")
            urllib.request.urlopen(req, context=ctx, timeout=15).read()
        except Exception:
            pass
    try:
        threading.Thread(target=_enviar, daemon=True).start()
    except Exception:
        pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Auditor — CGE Workiva")
        self.configure(bg=CGE_LIGHT)
        self.resizable(True, True)
        self.minsize(980, 680)

        self._docs      = []
        self._doc_vars  = []
        self._running   = False
        self._stop_flag = False
        self._ss_id     = None
        self._ss_name   = None
        self._ss_cache  = None
        self._docx_dir  = None
        self._active_view = None

        self._build_ui()
        self._center(1080, 720)

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ── UI ────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        # Grid layout en la ventana principal: header fila 0, contenido fila 1, footer fila 2
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        # Header
        hdr_frame = tk.Frame(self)
        hdr_frame.grid(row=0, column=0, sticky="ew")
        self._build_header(hdr_frame)

        # Contenido principal
        main = tk.Frame(self, bg=CGE_LIGHT)
        main.grid(row=1, column=0, sticky="nsew")

        self._build_sidebar(main)

        right_col = tk.Frame(main, bg=CGE_LIGHT)
        right_col.pack(side="left", fill="both", expand=True)

        self._content = tk.Frame(right_col, bg=CGE_LIGHT)
        self._content.pack(fill="both", expand=True)

        # Footer — siempre en fila 2, ancho completo
        footer = tk.Frame(self, bg=CGE_BLUE, pady=6)
        footer.grid(row=2, column=0, sticky="ew")

        # Construir vistas
        self._views = {}
        self._build_view_verif()
        self._build_view_comparativos()
        self._build_view_flujo_efectivo()
        self._build_view_validar_comparativos()
        self._build_view_copiar_periodo()
        self._build_view_publicar_linking()
        self._build_view_xbrl()
        if any(k == "mon" for _, k in NAV_ITEMS):
            self._build_view_monitoreo()

        # Mostrar primera vista
        self._show_view("verif")

    def _build_sidebar(self, parent):
        sidebar = tk.Frame(parent, bg=CGE_SIDEBAR, width=210)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        # Línea separadora derecha
        tk.Frame(parent, bg=CGE_BLUE2, width=2).pack(side="left", fill="y")

        tk.Label(sidebar, text="HERRAMIENTAS", font=("Segoe UI", 7, "bold"),
                 bg=CGE_SIDEBAR, fg="#4a6ab5").pack(anchor="w", padx=18, pady=(16, 4))

        self._nav_btns = {}
        for label, key in NAV_ITEMS:
            bloqueado = key in BLOCKED_MODULES
            btn = tk.Button(
                sidebar, text=(f"🔒 {label}" if bloqueado else label),
                font=FONT_SMALL, anchor="w",
                bg=CGE_SIDEBAR, fg=(CGE_MUTED if bloqueado else CGE_WHITE),
                activebackground=(CGE_SIDEBAR if bloqueado else CGE_BLUE),
                activeforeground=(CGE_MUTED if bloqueado else CGE_WHITE),
                relief="flat", bd=0, padx=18, pady=12,
                cursor=("arrow" if bloqueado else "hand2"),
                command=lambda k=key: self._show_view(k)
            )
            btn.pack(fill="x")
            self._nav_btns[key] = btn

    def _show_view(self, key):
        # Módulos bloqueados en este build: ni contraseña, directo no
        if key in BLOCKED_MODULES:
            messagebox.showwarning("Módulo restringido", BLOCKED_MESSAGE)
            return

        # Verificar acceso restringido
        if key in RESTRICTED_MODULES:
            if not self._pedir_clave(key):
                return

        # Resaltar botón activo
        for k, btn in self._nav_btns.items():
            btn.configure(bg=CGE_BLUE if k == key else CGE_SIDEBAR)

        # La vista de XBRL se arma al abrirla por primera vez: al armarse
        # busca las planillas en Workiva, y no hace falta si no se usa.
        if key == "xbrl":
            self._arma_xbrl()

        # Ocultar todas las vistas y mostrar la seleccionada
        for k, frame in self._views.items():
            frame.pack_forget()
        self._views[key].pack(fill="both", expand=True, padx=18, pady=14)
        self._active_view = key

        # Actualizar subtítulo del header
        label = next(l for l, k in NAV_ITEMS if k == key)
        self._header_subtitle.configure(text=label)

    def _pedir_clave(self, key):
        popup = tk.Toplevel(self)
        popup.transient(self)
        popup.title("Acceso restringido")
        popup.resizable(False, False)
        popup.grab_set()
        popup.configure(bg=CGE_CARD)

        # Centrar popup
        popup.update_idletasks()
        pw, ph = 340, 200
        x = self.winfo_x() + (self.winfo_width()  - pw) // 2
        y = self.winfo_y() + (self.winfo_height() - ph) // 2
        popup.geometry(f"{pw}x{ph}+{x}+{y}")

        tk.Label(popup, text="Módulo restringido",
                 font=("Segoe UI", 11, "bold"),
                 bg=CGE_CARD, fg=CGE_BLUE).pack(pady=(18, 4))
        tk.Label(popup, text="Ingresa la contraseña para continuar:",
                 font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED).pack()

        var = tk.StringVar()
        entry = tk.Entry(popup, textvariable=var, show="•",
                         font=FONT_LABEL, bg=CGE_LIGHT, fg=CGE_TEXT,
                         relief="flat", bd=4, width=20,
                         highlightbackground=CGE_BORDER, highlightthickness=1)
        entry.pack(pady=10)
        entry.focus_set()

        result = [False]

        error_lbl = tk.Label(popup, text="", font=FONT_SMALL,
                             bg=CGE_CARD, fg=CGE_RED)
        error_lbl.pack()

        def confirmar(e=None):
            if var.get() == RESTRICTED_MODULES[key]:
                result[0] = True
                popup.destroy()
            else:
                entry.configure(highlightbackground=CGE_RED, highlightthickness=2)
                error_lbl.configure(text="Contraseña incorrecta.")
                var.set("")
                entry.focus_set()

        btn_frame = tk.Frame(popup, bg=CGE_CARD)
        btn_frame.pack()
        tk.Button(btn_frame, text="Cancelar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=12, pady=5, cursor="hand2",
                  command=popup.destroy).pack(side="left", padx=(0, 6))
        tk.Button(btn_frame, text="Entrar", font=FONT_SMALL,
                  bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=12, pady=5, cursor="hand2",
                  command=confirmar).pack(side="left")

        entry.bind("<Return>", confirmar)
        popup.wait_window()
        return result[0]


    # ── LLENAR COMPARATIVOS ───────────────────────────────────────────────────
    def _build_view_comparativos(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod2"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        # Card periodo
        tk.Label(left, text="PERIODO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        pf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        inner.pack(fill="x")

        tk.Label(inner, text="Mes", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=0, column=0, sticky="w", pady=4)
        self._cmp_mes = tk.StringVar()
        _e_cmp_mes = tk.Entry(inner, textvariable=self._cmp_mes, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        _e_cmp_mes.grid(row=0, column=1, sticky="ew", padx=(8,0), pady=4)
        _e_cmp_mes.bind("<Return>", lambda e: self._cmp_on_buscar())

        tk.Label(inner, text="Año", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=1, column=0, sticky="w", pady=4)
        self._cmp_anio = tk.StringVar()
        _e_cmp_anio = tk.Entry(inner, textvariable=self._cmp_anio, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        _e_cmp_anio.grid(row=1, column=1, sticky="ew", padx=(8,0), pady=4)
        _e_cmp_anio.bind("<Return>", lambda e: self._cmp_on_buscar())
        inner.columnconfigure(1, weight=1)

        # Botones
        tk.Frame(left, bg=CGE_LIGHT, height=4).pack()
        self._cmp_btn_buscar = tk.Button(left, text="Buscar archivos",
                  font=FONT_BOLD, bg=CGE_BLUE, fg=CGE_WHITE,
                  activebackground=CGE_BLUE2, activeforeground=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._cmp_on_buscar)
        self._cmp_btn_buscar.pack(fill="x")
        self._cmp_btn_buscar.bind("<Return>", lambda e: self._cmp_on_buscar())
        tk.Frame(left, bg=CGE_LIGHT, height=6).pack()
        self._cmp_btn_procesar = tk.Button(left, text="Procesar seleccionados",
                  font=FONT_BOLD, bg=CGE_GREEN, fg=CGE_WHITE, disabledforeground="#E4E9F5",
                  activebackground="#076b45", activeforeground=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._cmp_on_procesar, state="disabled")
        self._cmp_btn_procesar.pack(fill="x")
        self._cmp_btn_procesar.bind("<Return>", lambda e: self._cmp_on_procesar())
        tk.Frame(left, bg=CGE_LIGHT, height=4).pack()
        self._cmp_btn_reintentar = tk.Button(left, text="Reintentar fallidos",
                  font=FONT_BOLD, bg=CGE_YELLOW, fg="#1a1a1a",
                  activebackground="#c88a00", activeforeground="#1a1a1a",
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._cmp_on_reintentar)
        # starts hidden — only shown after a run that has failures
        self._cmp_failed = []

        # Panel derecho
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        # Archivos encontrados
        arch_hdr = tk.Frame(right, bg=CGE_LIGHT)
        arch_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(arch_hdr, text="ARCHIVOS ENCONTRADOS", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(arch_hdr, text="Desmarcar todas", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: [v.set(False) for v in self._cmp_vars]
                  ).pack(side="right", padx=(4,0))
        tk.Button(arch_hdr, text="Marcar todas", font=FONT_SMALL,
                  bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: [v.set(True) for v in self._cmp_vars]
                  ).pack(side="right")
        self._cmp_sel_count_lbl = tk.Label(arch_hdr, text="", font=FONT_SMALL,
                                           bg=CGE_LIGHT, fg=CGE_MUTED)
        self._cmp_sel_count_lbl.pack(side="right", padx=(0, 8))
        doc_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        doc_box.pack(fill="x", pady=(0, 12))
        self._cmp_canvas = tk.Canvas(doc_box, bg=CGE_CARD, highlightthickness=0, height=200)
        sb = tk.Scrollbar(doc_box, orient="vertical", command=self._cmp_canvas.yview)
        self._cmp_canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self._cmp_canvas.pack(side="left", fill="both", expand=True)
        self._cmp_inner = tk.Frame(self._cmp_canvas, bg=CGE_CARD)
        cmp_win = self._cmp_canvas.create_window((0,0), window=self._cmp_inner, anchor="nw")
        self._cmp_inner.bind("<Configure>",
            lambda e: self._cmp_canvas.configure(scrollregion=self._cmp_canvas.bbox("all")))
        self._cmp_canvas.bind("<Configure>",
            lambda e: self._cmp_canvas.itemconfig(cmp_win, width=e.width))
        self._cmp_canvas.bind("<MouseWheel>",
            lambda e: self._cmp_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        self._cmp_files  = []
        self._cmp_vars   = []
        self._cmp_lbl_empty = tk.Label(self._cmp_inner,
            text="Ingresa el periodo y presiona 'Buscar archivos'",
            font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED, pady=20)
        self._cmp_lbl_empty.pack()

        # Log actividad
        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="ACTIVIDAD", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: self._cmp_clear_log()).pack(side="right")
        self._cmp_stop_flag = False
        self._cmp_btn_detener = tk.Button(act_hdr, text="Detener", font=FONT_SMALL,
                  bg=CGE_RED, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._cmp_detener)
        # se muestra solo cuando hay proceso activo
        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._cmp_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word", height=8)
        self._cmp_log.pack(fill="both", expand=True)
        self._cmp_log.tag_config("ok",   foreground=CGE_GREEN)
        self._cmp_log.tag_config("err",  foreground=CGE_RED)
        self._cmp_log.tag_config("warn", foreground=CGE_YELLOW)
        self._cmp_log.tag_config("blue", foreground=CGE_BLUE)
        self._cmp_log.tag_config("bold", font=("Consolas", 9, "bold"))
        self._cmp_log.tag_config("muted",foreground=CGE_MUTED)

    def _cmp_detener(self):
        self._cmp_stop_flag = True
        self._cmp_btn_detener.pack_forget()
        self._cmp_log_write(
            "\n⏹ Deteniendo... se completara el lote en curso para no dejar "
            "una escritura parcial en Workiva.", "warn")

    @staticmethod
    def _wav_aviso(tonos=((880, 0.16), (1175, 0.24)), fr=44100, vol=0.45):
        """Genera en memoria un WAV con un par de tonos. Se reproduce por la
        ruta de audio normal (waveOut), que es la unica que no depende ni del
        esquema de sonidos de Windows ni de la API Beep — ambas pueden quedar
        mudas en equipos corporativos y en sesiones RDP/VDI."""
        buf = io.BytesIO()
        with wave.open(buf, "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(fr)
            frames = bytearray()
            for freq, dur in tonos:
                n = int(fr * dur)
                for i in range(n):
                    # Envolvente de ataque/caida para que no suene un "clic".
                    env = min(1.0, i / 400.0, (n - i) / 400.0)
                    frames += struct.pack(
                        "<h", int(32767 * vol * env * math.sin(2 * math.pi * freq * i / fr)))
            w.writeframes(bytes(frames))
        return buf.getvalue()

    def _flash_taskbar(self):
        """Hace parpadear el boton de la app en la barra de tareas hasta que
        el usuario la mira. No depende del stack de audio, asi que sirve de
        aviso aunque el sonido no funcione (RDP/VDI, esquema sin sonidos)."""
        try:
            import ctypes

            class FLASHWINFO(ctypes.Structure):
                _fields_ = [("cbSize",    ctypes.c_uint),
                            ("hwnd",      ctypes.c_void_p),
                            ("dwFlags",   ctypes.c_uint),
                            ("uCount",    ctypes.c_uint),
                            ("dwTimeout", ctypes.c_uint)]

            user32 = ctypes.windll.user32
            GA_ROOT          = 2
            FLASHW_ALL       = 0x00000003   # titulo + boton de la barra
            FLASHW_TIMERNOFG = 0x0000000C   # parpadea hasta que pase a primer plano

            hwnd = user32.GetAncestor(self.winfo_id(), GA_ROOT)
            if not hwnd:
                return
            info = FLASHWINFO(ctypes.sizeof(FLASHWINFO), hwnd,
                              FLASHW_ALL | FLASHW_TIMERNOFG, 0, 0)
            user32.FlashWindowEx(ctypes.byref(info))
        except Exception:
            pass

    def _avisar_fin(self):
        """Aviso de proceso terminado: visual (barra de tareas) + sonoro."""
        self._flash_taskbar()
        self._beep()

    def _beep(self):
        """Aviso sonoro al terminar un proceso largo."""
        if winsound is None:
            try:
                self.bell()
            except Exception:
                pass
            return

        if not hasattr(self, "_wav_cache"):
            try:
                self._wav_cache = self._wav_aviso()
            except Exception:
                self._wav_cache = None

        def _play():
            # Se prueban de mas a menos confiable. PlaySound con SND_MEMORY es
            # sincronico a proposito (sin SND_ASYNC): asi el buffer sigue vivo
            # durante toda la reproduccion.
            if self._wav_cache:
                try:
                    winsound.PlaySound(self._wav_cache, winsound.SND_MEMORY)
                    return
                except Exception:
                    pass
            try:
                winsound.Beep(880, 180)
                winsound.Beep(1175, 260)
                return
            except Exception:
                pass
            try:
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
            except Exception:
                pass

        threading.Thread(target=_play, daemon=True).start()

    def _cmp_on_reintentar(self):
        if not self._cmp_failed:
            return
        failed_ids = {f["id"] for f in self._cmp_failed}
        for f, v in zip(self._cmp_files, self._cmp_vars):
            v.set(f["id"] in failed_ids)
        self._cmp_on_procesar()

    def _cmp_show_result_popup(self, resultados, total_ok, total_err, dur_str):
        hay_err = total_err > 0
        # Track which files failed for the retry button
        failed_names = {r["name"] for r in resultados if r["err"] > 0}
        self._cmp_failed = [f for f in self._cmp_files if f["name"] in failed_names]
        if self._cmp_failed:
            self._cmp_btn_reintentar.pack(fill="x")
        else:
            self._cmp_btn_reintentar.pack_forget()
        # Si la ventana principal estaba minimizada, restaurarla — si no, el
        # popup se crea "detrás" y queda invisible hasta restaurar a mano.
        # OJO: solo tocar el estado si estaba "iconic" (minimizada); si no,
        # esto pisaría una ventana maximizada ("zoomed") y la achicaría sola.
        try:
            if self.state() == "iconic":
                self.deiconify()
        except Exception:
            pass

        top = tk.Toplevel(self)
        top.transient(self)
        top.title("Completado sin errores" if not hay_err else f"Completado con {total_err} ERR")
        top.resizable(False, False)
        top.configure(bg="white")

        # ── Zona de icono + contenido ──────────────────────────────────────
        msg_frame = tk.Frame(top, bg="white", padx=16, pady=16)
        msg_frame.pack(fill="both", expand=True)

        icon = "⚠" if hay_err else "✓"
        icon_color = "#E6A817" if hay_err else "#1A7A4A"
        tk.Label(msg_frame, text=icon, font=("Segoe UI", 32),
                 bg="white", fg=icon_color).pack(side="left", anchor="n", padx=(4, 16))

        right = tk.Frame(msg_frame, bg="white")
        right.pack(side="left", anchor="n")

        # Tabla de sociedades
        tk.Label(right, text="Archivos procesados:", font=("Segoe UI", 10, "bold"),
                 bg="white", fg="#1a1a1a").grid(row=0, column=0, columnspan=4, sticky="w", pady=(0,6))

        # Cabecera de tabla
        for col, (txt, ancho) in enumerate([("Sociedad", 35), ("OK", 6), ("ERR", 6), ("Tiempo", 10)]):
            tk.Label(right, text=txt, font=("Segoe UI", 9, "bold"),
                     bg="white", fg="#555", width=ancho, anchor="w").grid(row=1, column=col, padx=(0,8))

        tk.Frame(right, bg="#D0D0D0", height=1).grid(row=2, column=0, columnspan=4, sticky="ew", pady=2)

        for i, r in enumerate(resultados):
            err_color = CGE_RED if r["err"] > 0 else "#1a1a1a"
            tk.Label(right, text=r["name"], font=("Consolas", 9),
                     bg="white", fg="#1a1a1a", anchor="w", width=35).grid(row=3+i, column=0, padx=(0,8), pady=1)
            tk.Label(right, text=str(r["ok"]), font=("Segoe UI", 9, "bold"),
                     bg="white", fg="#1A7A4A", anchor="w", width=6).grid(row=3+i, column=1, padx=(0,8))
            tk.Label(right, text=str(r["err"]), font=("Segoe UI", 9, "bold"),
                     bg="white", fg=err_color, anchor="w", width=6).grid(row=3+i, column=2, padx=(0,8))
            tk.Label(right, text=r.get("dur","–"), font=("Segoe UI", 9),
                     bg="white", fg="#555", anchor="w", width=10).grid(row=3+i, column=3)

        tk.Frame(right, bg="#D0D0D0", height=1).grid(row=3+len(resultados), column=0, columnspan=4, sticky="ew", pady=4)

        # Totales
        n = len(resultados)
        tk.Label(right, text="TOTAL", font=("Segoe UI", 9, "bold"),
                 bg="white", fg="#1a1a1a", anchor="w").grid(row=4+n, column=0, sticky="w")
        tk.Label(right, text=str(total_ok), font=("Segoe UI", 9, "bold"),
                 bg="white", fg="#1A7A4A", anchor="w").grid(row=4+n, column=1)
        tk.Label(right, text=str(total_err), font=("Segoe UI", 9, "bold"),
                 bg="white", fg=CGE_RED if hay_err else "#1a1a1a", anchor="w").grid(row=4+n, column=2)
        tk.Label(right, text=dur_str, font=("Segoe UI", 9, "bold"),
                 bg="white", fg=CGE_BLUE, anchor="w").grid(row=4+n, column=3)

        # ── Separador + botones ────────────────────────────────────────────
        tk.Frame(top, bg="#D0D0D0", height=1).pack(fill="x")
        btn_row = tk.Frame(top, bg="#F0F0F0", padx=12, pady=8)
        btn_row.pack(fill="x")

        if hay_err:
            def ver_errores():
                err_top = tk.Toplevel(top)
                err_top.transient(top)
                err_top.title("Detalle de errores")
                err_top.configure(bg="white")
                err_top.minsize(560, 320)

                hdr = tk.Frame(err_top, bg="white", padx=14, pady=10)
                hdr.pack(fill="x")
                tk.Label(hdr, text="⚠  Sociedades con errores", font=("Segoe UI", 11, "bold"),
                         bg="white", fg="#1a1a1a").pack(anchor="w")

                box_frame = tk.Frame(err_top, bg="white")
                box_frame.pack(fill="both", expand=True, padx=14, pady=(0, 8))
                box = scrolledtext.ScrolledText(
                    box_frame, font=("Consolas", 9), wrap="word",
                    relief="flat", bd=0, padx=8, pady=4, height=16)
                box.pack(fill="both", expand=True)
                box.tag_config("code", font=("Segoe UI", 10, "bold"), foreground=CGE_BLUE)
                box.tag_config("bloq", foreground=CGE_RED)
                box.tag_config("cell", font=("Consolas", 9, "bold"))
                box.tag_config("normal", foreground="#333")

                for r in resultados:
                    if r["err"] <= 0:
                        continue
                    box.insert("end", f"{r['code']}\n", "code")
                    detalle = r.get("detalle", "")
                    if "BLOQUEADA" in detalle or "PROTEGIDA" in detalle:
                        # detalle = "N celda(s) en M columna(s) BLOQUEADA(S)... en Workiva: hoja1 -> Col X: Celda(s) A1, A2 no se ... | hoja2 -> ..."
                        resumen, _, resto = detalle.partition(": ")
                        box.insert("end", f"  ⚠ {resumen}\n", "bloq")
                        for parte in resto.split(" | "):
                            hoja_nom, _, err_txt = parte.partition(" -> ")
                            box.insert("end", f"    · {hoja_nom}\n", "normal")
                            m = re.match(r"(Col \w+): Celda\(s\) (.+?) no se actualizaron", err_txt)
                            if m:
                                box.insert("end", f"        {m.group(1)} — celdas: ", "normal")
                                box.insert("end", f"{m.group(2)}\n", "cell")
                            else:
                                box.insert("end", f"        {err_txt}\n", "normal")
                    elif detalle:
                        box.insert("end", f"  {detalle}\n", "normal")
                    else:
                        box.insert("end", f"  {r['err']} ERR (sin detalle)\n", "normal")
                    box.insert("end", "\n")
                box.configure(state="disabled")

                tk.Frame(err_top, bg="#D0D0D0", height=1).pack(fill="x")
                btn_frame = tk.Frame(err_top, bg="white", pady=10)
                btn_frame.pack(fill="x")
                tk.Button(btn_frame, text="Cerrar", font=("Segoe UI", 9),
                          relief="solid", bd=1, padx=18, pady=5, cursor="hand2",
                          command=err_top.destroy).pack()

                err_top.update_idletasks()
                w, h = err_top.winfo_width(), err_top.winfo_height()
                x = top.winfo_rootx() + (top.winfo_width()  - w) // 2
                y = top.winfo_rooty() + (top.winfo_height() - h) // 2
                err_top.geometry(f"+{max(x,0)}+{max(y,0)}")
                err_top.grab_set()
                err_top.lift()
                err_top.focus_force()
            tk.Button(btn_row, text=f"Ver errores ({total_err})",
                      font=("Segoe UI", 9, "bold"), bg=CGE_RED, fg=CGE_WHITE,
                      relief="flat", padx=14, pady=4, cursor="hand2",
                      command=ver_errores).pack(side="left")
            def _reintentar():
                top.destroy()
                self._cmp_on_reintentar()
            tk.Button(btn_row, text=f"Reintentar fallidos ({total_err})",
                      font=("Segoe UI", 9, "bold"), bg=CGE_YELLOW, fg="#1a1a1a",
                      relief="flat", padx=14, pady=4, cursor="hand2",
                      command=_reintentar).pack(side="left", padx=(8, 0))

        tk.Button(btn_row, text="Aceptar", font=("Segoe UI", 9),
                  relief="solid", bd=1, padx=14, pady=4,
                  cursor="hand2", command=top.destroy).pack(side="right")

        top.update_idletasks()
        w, h = top.winfo_width(), top.winfo_height()
        x = self.winfo_rootx() + (self.winfo_width()  - w) // 2
        y = self.winfo_rooty() + (self.winfo_height() - h) // 2
        top.geometry(f"+{x}+{y}")

        # Forzar que el popup pase al frente aunque la app estuviera minimizada
        # o con otra ventana encima (Excel, navegador, etc.).
        top.grab_set()
        top.lift()
        top.attributes("-topmost", True)
        top.after(300, lambda: top.attributes("-topmost", False))
        top.focus_force()

    def _cmp_log_write(self, msg, tag=None):
        def _do():
            self._cmp_log.configure(state="normal")
            self._cmp_log.insert("end", msg + "\n", tag or "")
            self._cmp_log.see("end")
            self._cmp_log.configure(state="disabled")
        self.after(0, _do)

    def _cmp_clear_log(self):
        self._cmp_log.configure(state="normal")
        self._cmp_log.delete("1.0", "end")
        self._cmp_log.configure(state="disabled")

    def _cmp_render_files(self, files):
        self._cmp_failed = []
        self._cmp_btn_reintentar.pack_forget()
        for w in self._cmp_inner.winfo_children():
            w.destroy()
        self._cmp_vars = []
        if not files:
            tk.Label(self._cmp_inner, text="No se encontraron archivos.",
                     font=FONT_SMALL, bg=CGE_CARD, fg=CGE_RED, pady=14).pack()
            self._cmp_sel_count_lbl.configure(text="")
            return
        for i, f in enumerate(files):
            var = tk.BooleanVar(value=True)
            var.trace_add("write", lambda *a: self._cmp_update_sel_count())
            self._cmp_vars.append(var)
            bg = CGE_ROWALT if i % 2 == 0 else CGE_CARD
            row = tk.Frame(self._cmp_inner, bg=bg)
            row.pack(fill="x")
            cb = tk.Checkbutton(row, text=f["name"], variable=var,
                                font=FONT_SMALL, bg=bg, fg=CGE_TEXT,
                                selectcolor=CGE_LIGHT, activebackground=bg,
                                anchor="w", padx=10, pady=5)
            cb.pack(fill="x")
            for w in (row, cb):
                w.bind("<MouseWheel>",
                    lambda e: self._cmp_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        self._cmp_update_sel_count()

    def _cmp_update_sel_count(self):
        marcados = sum(1 for v in self._cmp_vars if v.get())
        self._cmp_sel_count_lbl.configure(text=f"{marcados} de {len(self._cmp_vars)} marcados")

    def _cmp_on_buscar(self):
        mes  = self._cmp_mes.get().strip().zfill(2)
        anio = self._cmp_anio.get().strip()
        if not re.fullmatch(r"\d{2}", mes) or not re.fullmatch(r"\d{4}", anio):
            messagebox.showerror("Error", "Ingresa mes (01-12) y año válidos.")
            return
        self._cmp_clear_log()
        self._cmp_btn_buscar.configure(state="disabled")
        self._cmp_btn_procesar.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        self._cmp_log_write(f"Buscando archivos IND para {mes}-{anio}...", "blue")
        threading.Thread(target=self._cmp_thread_buscar,
                         args=(mes, anio), daemon=True).start()

    def _cmp_thread_buscar(self, mes, anio):
        try:
            import asyncio as _aio_b, os as _os_b, re as _re_b
            _os_b.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
            _os_b.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
            _os_b.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
            tmpdir   = self._get_mcp_tmpdir()
            mcp_mod  = self._load_mcp_v2_mod(tmpdir)
            mcp_mod._wk._client = None
            all_files = _aio_b.run(mcp_mod._load_all_files())

            pattern = _re_b.compile(rf"^E\d+_IND_{mes}[-_]{anio}_Base Notas .+$")
            files = []
            for name, fid in all_files.items():
                if pattern.match(name):
                    parsed = _re_b.match(rf"(E\d+)_(IND)_(\d{{2}})[-_](\d{{4}})_(.*)", name)
                    if parsed:
                        files.append({
                            "id": fid, "name": name,
                            "code": parsed.group(1), "tipo": "IND",
                            "mm": parsed.group(3), "yyyy": parsed.group(4),
                            "suffix": parsed.group(5),
                        })
            files.sort(key=lambda x: x["code"])
            self._cmp_files    = files
            self._cmp_allfiles = all_files
            self.after(0, lambda: self._cmp_render_files(files))
            self._cmp_log_write(f"  {len(files)} archivo(s) encontrado(s).", "ok" if files else "err")
            if files:
                self.after(0, lambda: self._cmp_btn_procesar.configure(state="normal"))
        except Exception as e:
            self._cmp_log_write(f"ERROR: {e}", "err")
        finally:
            self.after(0, lambda: self._cmp_btn_buscar.configure(state="normal"))
            self.after(0, self._progress.stop)

    def _cmp_on_procesar(self):
        seleccionados = [f for f, v in zip(self._cmp_files, self._cmp_vars) if v.get()]
        if not seleccionados:
            messagebox.showwarning("Aviso", "Selecciona al menos un archivo.")
            return
        nombres = "\n".join(f"  • {t.get('name', t.get('code',''))}" for t in seleccionados)
        confirmado = messagebox.askyesno(
            "Confirmar procesamiento",
            f"Esto va a ESCRIBIR datos directamente en Workiva para "
            f"{len(seleccionados)} archivo(s):\n\n{nombres}\n\n"
            "Esta acción no se puede deshacer automáticamente. "
            "¿Confirmas que quieres continuar?",
            icon="warning",
        )
        if not confirmado:
            return
        self._cmp_stop_flag = False
        self._cmp_btn_detener.pack(side="right", padx=(0, 4))
        self._cmp_btn_buscar.configure(state="disabled")
        self._cmp_btn_procesar.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        self._cmp_log_write(f"\nProcesando {len(seleccionados)} archivo(s)...", "blue")
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Llenar Comparativos",
            f"{self._cmp_mes.get().strip().zfill(2)}-{self._cmp_anio.get().strip()} "
            f"({len(seleccionados)} archivo(s))",
            self._cmp_thread_procesar, seleccionados)).start()

    def _cmp_set_label(self, label):
        # Solo actualiza el texto del subtitulo — la barra de progreso queda
        # en modo indeterminado (animandose) durante todo el proceso, ya que
        # el llenado real no reporta avance por hoja de forma confiable
        # (puede tardar 15-20 min sin ninguna señal intermedia).
        self.after(0, lambda: self._header_subtitle.configure(text=label))

    def _cmp_thread_procesar(self, seleccionados):
        try:
            import builtins, types
            _orig_print = builtins.print

            def _gui_print(*args, **kwargs):
                msg = " ".join(str(a) for a in args)
                tag = "err" if "ERR" in msg or "✗" in msg else \
                      "ok"  if "OK" in msg or "✓" in msg else \
                      "bold" if msg.startswith("===") or msg.startswith("───") else None
                self._cmp_log_write(msg, tag)

            builtins.print = _gui_print
            t0 = time.time()
            try:
                import asyncio as _aio, os as _os3
                _os3.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
                _os3.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
                _os3.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
                tmpdir_p  = self._get_mcp_tmpdir()
                mcp_mod   = self._load_mcp_v2_mod(tmpdir_p)

                llenar_mod = types.ModuleType("llenar_v2")
                llenar_mod.__file__ = str(tmpdir_p / "llenado_comparativosV2_espejo.py")
                exec(compile(_LLENAR_V2_SRC, str(tmpdir_p / "llenado_comparativosV2_espejo.py"), "exec"), llenar_mod.__dict__)
                llenar_mod._load_mcp = lambda: mcp_mod

                total_ok = total_err = 0
                resultados = []
                detenido = False
                for t in seleccionados:
                    if self._cmp_stop_flag:
                        self._cmp_log_write(
                            "\n⏹ Proceso detenido por el usuario — "
                            "los archivos restantes no se procesaron.", "warn")
                        detenido = True
                        break
                    code = t.get("code", t["name"])
                    fid  = t["id"]
                    self._cmp_set_label(f"{code}  —  escribiendo en Workiva... (puede tardar varios minutos)")

                    t_file = time.time()
                    try:
                        mcp_mod._wk._client = None
                        resultado = _aio.run(llenar_mod._procesar_archivo(
                            mcp_mod, fid, t["name"], False, 50,
                            should_stop=lambda: self._cmp_stop_flag))
                        ok      = resultado.get("columnas", 0)
                        err     = 1 if resultado.get("estado") in ("error","incompleto") else 0
                        detalle = resultado.get("detalle", "")
                        if resultado.get("estado") == "detenido":
                            detenido = True
                    except Exception as e_proc:
                        self._cmp_log_write(f"  ERROR {code}: {e_proc}", "err")
                        ok, err, detalle = 0, 1, str(e_proc)
                    elapsed_file = time.time() - t_file
                    mf, sf = divmod(int(elapsed_file), 60)
                    dur_file = f"{mf}m {sf}s" if mf else f"{sf}s"

                    total_ok  += ok
                    total_err += err
                    resultados.append({
                        "name": t["name"], "code": code,
                        "ok": ok, "err": err, "dur": dur_file,
                        "detalle": detalle,
                    })
                    self._cmp_set_label(f"{code}  —  listo ({dur_file})")

                elapsed    = time.time() - t0
                mins, secs = divmod(int(elapsed), 60)
                dur_str    = f"{mins}m {secs}s" if mins else f"{secs}s"
                prefijo    = "DETENIDO — " if detenido else ""
                self._cmp_log_write(
                    f"\n{prefijo}RESUMEN: OK={total_ok}  ERR={total_err}  ({dur_str})",
                    "warn" if (detenido or total_err) else "ok")
                self._cmp_set_label("Llenar Comparativos")
                self.after(0, self._avisar_fin)
                self.after(0, lambda r=resultados, tok=total_ok, terr=total_err, d=dur_str:
                           self._cmp_show_result_popup(r, tok, terr, d))
            finally:
                builtins.print = _orig_print
        except Exception as e:
            self._reg_estado = "Con error"
            self._cmp_log_write(f"ERROR inesperado: {e}", "err")
        finally:
            self.after(0, self._progress.stop)
            self.after(0, self._cmp_btn_detener.pack_forget)
            self.after(0, lambda: self._cmp_btn_buscar.configure(state="normal"))
            self.after(0, lambda: self._cmp_btn_procesar.configure(state="normal"))
            self.after(0, lambda: self._header_subtitle.configure(text="Llenar Comparativos"))


    def _get_mcp_tmpdir(self):
        """Escribe workiva_mcp_v2.py en un dir temporal y retorna su Path."""
        import tempfile, pathlib
        if not hasattr(self, "_mcp_tmpdir"):
            d = pathlib.Path(tempfile.mkdtemp(prefix="auditor_mcp_"))
            (d / "workiva_mcp_v2.py").write_text(_MCP_V2_SRC, encoding="utf-8")
            (d / ".env").write_text(
                f"WORKIVA_CLIENT_ID={CLIENT_ID}\n"
                f"WORKIVA_CLIENT_SECRET={CLIENT_SECRET}\n"
                f"WORKIVA_WORKSPACE_ID={WORKSPACE_ID}\n",
                encoding="utf-8"
            )
            self._mcp_tmpdir = d
        return self._mcp_tmpdir

    _MON_COLS = [("Fecha", 120), ("Auditor", 130), ("UsuarioWindows", 110),
                 ("Modulo", 150), ("Detalle", 190), ("Resultado", 90), ("Duracion", 70)]
    _MON_MAX = 1500          # cuantas filas de DETALLE se dibujan como mucho
    _MON_RANGOS = [("Hoy", "hoy"), ("Últimos 7 días", "7d"), ("Últimos 30 días", "30d"),
                   ("Este mes", "mes_actual"), ("Todo", "todo")]

    def _build_view_monitoreo(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mon"] = frame
        body = tk.Frame(frame, bg=CGE_LIGHT); body.pack(fill="both", expand=True)

        # ── Panel izquierdo: archivo, actualizar, filtros del detalle ──
        left = tk.Frame(body, bg=CGE_LIGHT, width=230); left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)
        tk.Label(left, text="ARCHIVO DE REGISTRO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        cf = tk.Frame(left, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        cf.pack(fill="x", pady=(0, 10))
        ci = tk.Frame(cf, bg=CGE_CARD, padx=8, pady=8); ci.pack(fill="x")
        _def = os.path.join(os.environ.get("USERPROFILE", str(Path.home())),
                            "OneDrive - Grupo CGE", "Escritorio", "Documentos",
                            "Registro_Auditor.xlsx")
        self._mon_ruta = tk.StringVar(value=_def)
        tk.Entry(ci, textvariable=self._mon_ruta, font=FONT_SMALL, bg=CGE_LIGHT, fg=CGE_TEXT,
                 relief="flat", bd=2, highlightbackground=CGE_BORDER, highlightthickness=1).pack(fill="x")
        tk.Button(ci, text="Examinar…", font=FONT_SMALL, bg=CGE_BORDER, fg=CGE_TEXT, relief="flat",
                  bd=0, padx=8, pady=3, cursor="hand2", command=self._mon_elegir).pack(fill="x", pady=(4, 0))
        tk.Button(left, text="↻  Actualizar", font=("Segoe UI", 10, "bold"), bg=CGE_BLUE, fg=CGE_WHITE,
                  relief="flat", bd=0, padx=12, pady=8, cursor="hand2",
                  command=self._mon_cargar).pack(fill="x", pady=(0, 6))
        tk.Button(left, text="🗑  Limpiar registros…", font=FONT_SMALL, bg=CGE_BORDER, fg=CGE_TEXT,
                  relief="flat", bd=0, padx=12, pady=5, cursor="hand2",
                  command=self._mon_limpiar).pack(fill="x", pady=(0, 10))

        tk.Label(left, text="FILTRAR EL DETALLE", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        ff = tk.Frame(left, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        ff.pack(fill="x", pady=(0, 10))
        fi = tk.Frame(ff, bg=CGE_CARD, padx=10, pady=8); fi.pack(fill="x")
        self._mon_f_auditor = tk.StringVar(value="(todos)")
        self._mon_f_modulo = tk.StringVar(value="(todos)")
        for txt, var, attr in (("Auditor", self._mon_f_auditor, "_mon_cb_auditor"),
                               ("Módulo", self._mon_f_modulo, "_mon_cb_modulo")):
            tk.Label(fi, text=txt, font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED).pack(anchor="w", pady=(2, 0))
            cb = ttk.Combobox(fi, textvariable=var, state="readonly", font=FONT_SMALL, values=["(todos)"])
            cb.pack(fill="x", pady=(0, 4)); cb.bind("<<ComboboxSelected>>", lambda e: self._mon_pintar_detalle())
            setattr(self, attr, cb)
        self._mon_f_texto = tk.StringVar()
        tk.Label(fi, text="Buscar", font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED).pack(anchor="w", pady=(2, 0))
        e = tk.Entry(fi, textvariable=self._mon_f_texto, font=FONT_SMALL, bg=CGE_LIGHT, fg=CGE_TEXT,
                     relief="flat", bd=2, highlightbackground=CGE_BORDER, highlightthickness=1)
        e.pack(fill="x"); e.bind("<KeyRelease>", lambda ev: self._mon_pintar_pausado())
        self._mon_resumen = tk.Label(left, text="", font=FONT_SMALL, bg=CGE_LIGHT, fg=CGE_TEXT,
                                     justify="left", wraplength=210)
        self._mon_resumen.pack(anchor="w", pady=(10, 0))

        # ── Panel derecho: período, resúmenes y detalle ──
        right = tk.Frame(body, bg=CGE_LIGHT); right.pack(side="left", fill="both", expand=True)

        # Período (botones rápidos + mes específico)
        tk.Label(right, text="PERÍODO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(0, 2))
        rb = tk.Frame(right, bg=CGE_LIGHT); rb.pack(fill="x", pady=(0, 8))
        self._mon_rango = "30d"
        self._mon_btns_rango = {}
        for txt, clave in self._MON_RANGOS:
            b = tk.Button(rb, text=txt, font=FONT_SMALL, relief="flat", bd=0, padx=10, pady=4,
                          cursor="hand2", command=lambda c=clave: self._mon_rango_set(c))
            b.pack(side="left", padx=(0, 6)); self._mon_btns_rango[clave] = b
        tk.Label(rb, text="  o mes:", font=FONT_SMALL, bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        self._mon_mes = tk.StringVar(value="")
        self._mon_cb_mes = ttk.Combobox(rb, textvariable=self._mon_mes, state="readonly",
                                        font=FONT_SMALL, width=10, values=[])
        self._mon_cb_mes.pack(side="left", padx=(4, 0))
        self._mon_cb_mes.bind("<<ComboboxSelected>>", lambda e: self._mon_rango_set("mes_elegido"))

        # Resúmenes por persona y por módulo, lado a lado
        res = tk.Frame(right, bg=CGE_LIGHT); res.pack(fill="x", pady=(0, 8))
        res.columnconfigure(0, weight=3); res.columnconfigure(1, weight=2)
        pcol = tk.Frame(res, bg=CGE_LIGHT); pcol.pack(side="left", fill="both", expand=True)
        tk.Label(pcol, text="POR PERSONA", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w")
        pbox = tk.Frame(pcol, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        pbox.pack(fill="both", expand=True)
        self._mon_tree_pers = ttk.Treeview(pbox, columns=["a", "u", "ul", "er"], show="headings", height=6)
        for c, t, w in (("a", "Auditor", 150), ("u", "Usos", 55), ("ul", "Último uso", 120), ("er", "Errores", 65)):
            self._mon_tree_pers.heading(c, text=t); self._mon_tree_pers.column(c, width=w, anchor="w")
        pvs = ttk.Scrollbar(pbox, orient="vertical", command=self._mon_tree_pers.yview)
        self._mon_tree_pers.configure(yscrollcommand=pvs.set)
        pvs.pack(side="right", fill="y"); self._mon_tree_pers.pack(side="left", fill="both", expand=True)
        self._mon_tree_pers.tag_configure("alt", background=CGE_LIGHT)

        mcol = tk.Frame(res, bg=CGE_LIGHT); mcol.pack(side="left", fill="both", expand=True, padx=(7, 0))
        tk.Label(mcol, text="POR MÓDULO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w")
        mbox = tk.Frame(mcol, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        mbox.pack(fill="both", expand=True)
        self._mon_tree_mod = ttk.Treeview(mbox, columns=["m", "u"], show="headings", height=6)
        self._mon_tree_mod.heading("m", text="Módulo"); self._mon_tree_mod.column("m", width=160, anchor="w")
        self._mon_tree_mod.heading("u", text="Usos"); self._mon_tree_mod.column("u", width=55, anchor="w")
        mvs = ttk.Scrollbar(mbox, orient="vertical", command=self._mon_tree_mod.yview)
        self._mon_tree_mod.configure(yscrollcommand=mvs.set)
        mvs.pack(side="right", fill="y"); self._mon_tree_mod.pack(side="left", fill="both", expand=True)

        # Detalle
        self._mon_det_titulo = tk.Label(right, text="DETALLE", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED)
        self._mon_det_titulo.pack(anchor="w", pady=(8, 2))
        tbl = tk.Frame(right, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        tbl.pack(fill="both", expand=True)
        cols = [c for c, _ in self._MON_COLS]
        self._mon_tree = ttk.Treeview(tbl, columns=cols, show="headings", selectmode="none")
        for c, w in self._MON_COLS:
            self._mon_tree.heading(c, text=c, command=lambda cc=c: self._mon_ordenar(cc))
            self._mon_tree.column(c, width=w, anchor="w", stretch=(c == "Detalle"))
        vs = ttk.Scrollbar(tbl, orient="vertical", command=self._mon_tree.yview)
        hs = ttk.Scrollbar(tbl, orient="horizontal", command=self._mon_tree.xview)
        self._mon_tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y"); hs.pack(side="bottom", fill="x")
        self._mon_tree.pack(side="left", fill="both", expand=True)
        def _mon_rueda_h(ev):
            self._mon_tree.xview_scroll(-3 if getattr(ev, "delta", 0) > 0 else 3, "units"); return "break"
        self._mon_tree.bind("<Shift-MouseWheel>", _mon_rueda_h)
        self._mon_tree.bind("<Shift-Button-4>", lambda e: (self._mon_tree.xview_scroll(-3, "units"), "break")[1])
        self._mon_tree.bind("<Shift-Button-5>", lambda e: (self._mon_tree.xview_scroll(3, "units"), "break")[1])
        self._mon_tree.tag_configure("err", foreground=CGE_RED)
        self._mon_tree.tag_configure("alt", background=CGE_LIGHT)

        self._mon_filas = []
        self._mon_orden = ("Fecha", True)
        self._mon_pausa = None
        self._mon_pintar_rango_btns()

    # ── datos ──────────────────────────────────────────────────────────────
    def _mon_elegir(self):
        from tkinter import filedialog
        d = filedialog.askopenfilename(initialdir=os.path.dirname(self._mon_ruta.get() or str(Path.home())),
                                       filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if d:
            self._mon_ruta.set(d); self._mon_cargar()

    def _mon_cargar(self):
        import datetime as _dt
        ruta = self._mon_ruta.get().strip()
        if not ruta or not os.path.isfile(ruta):
            messagebox.showwarning("Monitoreo", "No encuentro el archivo de registro.\n\n"
                                   "Revisa la ruta o elígelo con «Examinar…».\n\n"
                                   "Si está en OneDrive, ábrelo una vez para que se sincronice.")
            return
        try:
            from openpyxl import load_workbook
            datos = _leer_archivo_aunque_este_abierto(ruta)
            wb = load_workbook(io.BytesIO(datos), read_only=True, data_only=True)
            ws = wb.active
            filas = list(ws.iter_rows(values_only=True))
            wb.close()
        except Exception as e:
            messagebox.showerror(
                "Monitoreo",
                f"No se pudo leer el registro:\n{e}\n\n"
                "Si está en OneDrive y lo ves gris (solo en la nube), ábrelo una "
                "vez para que se descargue, y vuelve a intentar.")
            return
        cols = [c for c, _ in self._MON_COLS]
        out = []
        if filas:
            encab = [str(c).strip() if c is not None else "" for c in filas[0]]
            pos = {c: (encab.index(c) if c in encab else None) for c in cols + ["Version"]}

            def _celda(fila, c):
                i = pos[c]
                v = fila[i] if (i is not None and i < len(fila)) else None
                return "" if v is None else v

            for fila in filas[1:]:
                if not any(fila):
                    continue
                reg = {}
                for c in cols:
                    v = _celda(fila, c)
                    if c == "Detalle" and isinstance(v, _dt.datetime):
                        # El Excel convirtió "11-2026" en fecha: se devuelve como período
                        v = (f"Periodo {v.month:02d}-{v.year}"
                             if v.day == 1 and not (v.hour or v.minute)
                             else v.strftime("%d-%m-%Y"))
                    reg[c] = str(v)
                dt = self._mon_dt(_celda(fila, "Fecha"), _celda(fila, "Version"))
                reg["_dt"] = dt
                if dt is not None:
                    reg["Fecha"] = dt.strftime("%d-%m-%Y %H:%M")
                out.append(reg)
        self._mon_filas = out
        auds = sorted({f["Auditor"] for f in out if f["Auditor"]})
        mods = sorted({f["Modulo"] for f in out if f["Modulo"]})
        self._mon_cb_auditor["values"] = ["(todos)"] + auds
        self._mon_cb_modulo["values"] = ["(todos)"] + mods
        meses = sorted({f"{f['_dt'].month:02d}-{f['_dt'].year}" for f in out if f["_dt"]},
                       key=lambda s: (s[3:], s[:2]), reverse=True)
        self._mon_cb_mes["values"] = meses
        if self._mon_f_auditor.get() not in self._mon_cb_auditor["values"]:
            self._mon_f_auditor.set("(todos)")
        if self._mon_f_modulo.get() not in self._mon_cb_modulo["values"]:
            self._mon_f_modulo.set("(todos)")
        self._mon_pintar()

    @staticmethod
    def _mon_dt(fecha, version=""):
        """Fecha de una fila del registro, venga como venga del Excel.

        - Texto "dd-mm-aaaa HH:MM" (versiones hasta 2026.11, días 13 a 31).
        - Texto "aaaa-mm-dd HH:MM" (desde 2026.12).
        - Fecha de Excel. Si la mandó una versión hasta 2026.11, el Excel la
          convirtió leyendo mes-día (01-12 -> 12 de enero), así que se vuelven
          a cruzar día y mes. Desde 2026.12 la fecha ya viene bien."""
        import datetime as _dt
        if isinstance(fecha, (int, float)) and not isinstance(fecha, bool):
            try:      # número de serie de Excel
                fecha = _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(fecha))
            except (OverflowError, ValueError):
                return None
        if isinstance(fecha, _dt.datetime):
            try:
                nueva = float(str(version).strip()) >= 2026.12 - 1e-9
            except ValueError:
                nueva = False
            if not nueva and fecha.day <= 12:
                try:
                    fecha = fecha.replace(month=fecha.day, day=fecha.month)
                except ValueError:
                    pass
            return fecha.replace(second=0, microsecond=0)
        texto = str(fecha or "").strip()
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})", texto)
        if m:
            y, mo, d, h, mi = map(int, m.groups())
        else:
            m = re.match(r"(\d{2})-(\d{2})-(\d{4})\s+(\d{2}):(\d{2})", texto)
            if not m:
                return None
            d, mo, y, h, mi = map(int, m.groups())
        try:
            return _dt.datetime(y, mo, d, h, mi)
        except ValueError:
            return None

    # ── período ────────────────────────────────────────────────────────────
    def _mon_rango_set(self, clave):
        self._mon_rango = clave
        if clave != "mes_elegido":
            self._mon_mes.set("")
        self._mon_pintar()

    def _mon_pintar_rango_btns(self):
        activo = self._mon_rango
        for clave, b in self._mon_btns_rango.items():
            on = (clave == activo)
            b.configure(bg=CGE_BLUE if on else CGE_BORDER, fg=CGE_WHITE if on else CGE_TEXT,
                        activebackground=CGE_BLUE if on else CGE_BORDER)

    def _mon_en_rango(self, f):
        import datetime as _dt
        if self._mon_rango == "todo":
            return True
        dt = f["_dt"]
        if dt is None:
            return False
        hoy = _dt.date.today()
        if self._mon_rango == "hoy":
            return dt.date() == hoy
        if self._mon_rango == "7d":
            return dt.date() >= hoy - _dt.timedelta(days=7)
        if self._mon_rango == "30d":
            return dt.date() >= hoy - _dt.timedelta(days=30)
        if self._mon_rango == "mes_actual":
            return dt.year == hoy.year and dt.month == hoy.month
        if self._mon_rango == "mes_elegido" and self._mon_mes.get():
            mm, aa = self._mon_mes.get().split("-")
            return dt.month == int(mm) and dt.year == int(aa)
        return True

    @staticmethod
    def _mon_fmt_ultimo(dt):
        import datetime as _dt
        if dt is None:
            return "—"
        hoy = _dt.date.today()
        d = (hoy - dt.date()).days
        if d <= 0:
            return f"hoy {dt:%H:%M}"
        if d == 1:
            return f"ayer {dt:%H:%M}"
        if d < 7:
            return f"hace {d} días"
        return f"{dt:%d-%m-%Y}"

    # ── pintar ───────────────────────────────────────────────────────────────
    def _mon_pintar(self):
        self._mon_pintar_rango_btns()
        enrango = [f for f in self._mon_filas if self._mon_en_rango(f)]

        # Resumen por persona: usos/errores en el rango; último uso sobre TODO
        todas_personas = sorted({f["Auditor"] for f in self._mon_filas if f["Auditor"]})
        ultimo_abs = {}
        for f in self._mon_filas:
            a, dt = f["Auditor"], f["_dt"]
            if a and dt and (a not in ultimo_abs or dt > ultimo_abs[a]):
                ultimo_abs[a] = dt
        pers = {}
        for f in enrango:
            a = f["Auditor"]
            d = pers.setdefault(a, {"u": 0, "er": 0})
            d["u"] += 1
            if "error" in f["Resultado"].lower():
                d["er"] += 1
        self._mon_tree_pers.delete(*self._mon_tree_pers.get_children())
        for n, a in enumerate(sorted(pers, key=lambda x: (-pers[x]["u"], x))):
            self._mon_tree_pers.insert("", "end", tags=(["alt"] if n % 2 else []), values=(
                a, pers[a]["u"], self._mon_fmt_ultimo(ultimo_abs.get(a)), pers[a]["er"] or ""))

        # Resumen por módulo (en el rango)
        modu = {}
        for f in enrango:
            modu[f["Modulo"]] = modu.get(f["Modulo"], 0) + 1
        self._mon_tree_mod.delete(*self._mon_tree_mod.get_children())
        for m in sorted(modu, key=lambda x: (-modu[x], x)):
            self._mon_tree_mod.insert("", "end", values=(m, modu[m]))

        # Resumen de texto a la izquierda
        n_err = sum(1 for f in enrango if "error" in f["Resultado"].lower())
        etiqueta = dict((c, t) for t, c in self._MON_RANGOS).get(
            self._mon_rango, f"mes {self._mon_mes.get()}" if self._mon_mes.get() else "rango")
        resumen = f"{etiqueta}: {len(enrango)} usos"
        if n_err:
            resumen += f", {n_err} con error"
        sin_uso = [a for a in todas_personas if a not in pers]
        if sin_uso:
            resumen += "\n\nSin usos en el período:\n" + "\n".join(
                f"  {a} (últ.: {self._mon_fmt_ultimo(ultimo_abs.get(a))})" for a in sin_uso[:8])
        self._mon_resumen.config(text=resumen)

        self._mon_enrango = enrango
        self._mon_pintar_detalle()

    def _mon_pintar_pausado(self):
        if self._mon_pausa is not None:
            try:
                self.after_cancel(self._mon_pausa)
            except Exception:
                pass
        self._mon_pausa = self.after(300, self._mon_pintar_detalle)

    def _mon_ordenar(self, col):
        actual, desc = self._mon_orden
        self._mon_orden = (col, not desc if actual == col else True)
        self._mon_pintar_detalle()

    def _mon_pintar_detalle(self):
        fa = self._mon_f_auditor.get(); fm = self._mon_f_modulo.get()
        txt = self._mon_f_texto.get().strip().lower()
        base = getattr(self, "_mon_enrango", self._mon_filas)
        filas = [f for f in base
                 if (fa == "(todos)" or f["Auditor"] == fa)
                 and (fm == "(todos)" or f["Modulo"] == fm)
                 and (not txt or any(txt in str(f[c]).lower() for c, _ in self._MON_COLS))]
        col, desc = self._mon_orden
        key = (lambda f: (f["_dt"] or __import__("datetime").datetime.min)) if col == "Fecha" \
            else (lambda f: str(f.get(col, "")).lower())
        filas = sorted(filas, key=key, reverse=desc)
        self._mon_tree.delete(*self._mon_tree.get_children())
        cols = [c for c, _ in self._MON_COLS]
        for n, f in enumerate(filas[:self._MON_MAX]):
            tags = ["err"] if "error" in f["Resultado"].lower() else (["alt"] if n % 2 else [])
            self._mon_tree.insert("", "end", values=[f[c] for c in cols], tags=tags)
        if len(filas) > self._MON_MAX:
            self._mon_tree.insert("", "end", values=["…"] + [""] * (len(cols) - 1))
        try:
            self._mon_det_titulo.config(text=f"DETALLE  ({len(filas)})")
        except Exception:
            pass

    def _mon_limpiar(self):
        """Ventana para depurar el registro: borrar todo o dejar solo los
        ultimos meses. La limpieza la hace Power Automate en la nube."""
        if not _LIMPIAR_URL_B64:
            messagebox.showwarning(
                "Limpiar", "La limpieza todavía no está configurada en este Auditor "
                           "(falta la dirección del flujo de limpieza).")
            return
        dlg = tk.Toplevel(self); dlg.title("Limpiar registros"); dlg.transient(self)
        dlg.configure(bg=CGE_CARD); dlg.resizable(False, False); dlg.grab_set()
        cont = tk.Frame(dlg, bg=CGE_CARD, padx=18, pady=16); cont.pack(fill="both", expand=True)
        tk.Label(cont, text="¿Qué quieres limpiar del registro?", font=FONT_BOLD,
                 bg=CGE_CARD, fg=CGE_TEXT).pack(anchor="w", pady=(0, 10))
        modo = tk.StringVar(value="meses")
        meses = tk.StringVar(value="6")
        fmeses = tk.Frame(cont, bg=CGE_CARD); fmeses.pack(anchor="w", fill="x")
        tk.Radiobutton(fmeses, text="Dejar solo los últimos", variable=modo, value="meses",
                       bg=CGE_CARD, fg=CGE_TEXT, selectcolor=CGE_LIGHT, activebackground=CGE_CARD,
                       font=FONT_SMALL).pack(side="left")
        ttk.Combobox(fmeses, textvariable=meses, state="readonly", width=4,
                     values=["1", "3", "6", "12", "24"]).pack(side="left", padx=(4, 4))
        tk.Label(fmeses, text="meses", bg=CGE_CARD, fg=CGE_TEXT, font=FONT_SMALL).pack(side="left")
        tk.Radiobutton(cont, text="Borrar TODOS los registros", variable=modo, value="todo",
                       bg=CGE_CARD, fg=CGE_TEXT, selectcolor=CGE_LIGHT, activebackground=CGE_CARD,
                       font=FONT_SMALL).pack(anchor="w", pady=(4, 0))
        tk.Label(cont, text="La limpieza la hace Power Automate en la nube y tarda ~1 minuto.\n"
                            "Si algo sale mal, OneDrive guarda el historial de versiones del archivo.",
                 bg=CGE_CARD, fg=CGE_MUTED, font=FONT_SMALL, justify="left").pack(anchor="w", pady=(10, 12))
        bar = tk.Frame(cont, bg=CGE_CARD); bar.pack(fill="x")

        def aceptar():
            dlg.destroy()
            self._mon_limpiar_ejecutar(0 if modo.get() == "todo" else int(meses.get()))
        tk.Button(bar, text="Limpiar", font=("Segoe UI", 10, "bold"), bg=CGE_BLUE, fg=CGE_WHITE,
                  relief="flat", bd=0, padx=14, pady=6, cursor="hand2", command=aceptar).pack(side="right")
        tk.Button(bar, text="Cancelar", font=FONT_SMALL, bg=CGE_BORDER, fg=CGE_TEXT, relief="flat",
                  bd=0, padx=12, pady=6, cursor="hand2", command=dlg.destroy).pack(side="right", padx=(0, 8))
        dlg.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dlg.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dlg.winfo_height()) // 2
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _mon_limpiar_ejecutar(self, meses):
        """Pide la limpieza al flujo de Power Automate: {"meses": N} (0 = todo).
        El flujo corre el Office Script en el Excel en linea, donde tambien
        escribe el registro; asi no hay dos versiones del archivo."""
        def _pedir():
            try:
                import urllib.request, ssl, json, base64
                url = base64.b64decode(_LIMPIAR_URL_B64).decode()
                ctx = ssl.create_default_context()
                ctx.check_hostname = False
                ctx.verify_mode = ssl.CERT_NONE
                req = urllib.request.Request(
                    url, data=json.dumps({"meses": int(meses)}).encode("utf-8"),
                    headers={"Content-Type": "application/json"}, method="POST")
                with urllib.request.urlopen(req, context=ctx, timeout=20) as r:
                    codigo = r.status
                if codigo in (200, 202):
                    que = "todos los registros" if meses == 0 else f"lo anterior a los últimos {meses} mes(es)"
                    self.after(0, lambda: messagebox.showinfo(
                        "Limpiar", f"Listo: se pidió borrar {que}.\n\n"
                                   "Power Automate lo hace en ~1 minuto. Después presiona "
                                   "«Actualizar» para ver el registro limpio."))
                else:
                    self.after(0, lambda c=codigo: messagebox.showerror(
                        "Limpiar", f"El flujo de limpieza respondió {c}. No se borró nada."))
            except Exception as e:
                self.after(0, lambda err=str(e): messagebox.showerror(
                    "Limpiar", f"No se pudo contactar al flujo de limpieza:\n{err}\n\n"
                               "No se borró nada."))
        threading.Thread(target=_pedir, daemon=True).start()

    def _registrar(self, modulo, detalle, func, *args):
        """Corre el hilo de un modulo y, al terminar, deja una fila en el
        registro de uso. El resultado por omision es OK; si el modulo cae en
        su except, ya se marco "Con error"."""
        import time as _t_reg
        self._reg_estado = "OK"
        _t0_reg = _t_reg.time()
        try:
            func(*args)
        finally:
            try:
                _registrar_uso(modulo, detalle, getattr(self, "_reg_estado", "OK"),
                               _fmt_duracion(_t_reg.time() - _t0_reg))
            except Exception:
                pass

    def _load_mcp_v2_mod(self, tmpdir):
        """Carga workiva_mcp_v2 desde tmpdir (cacheado en self._mcp_v2_mod)."""
        import importlib.util, sys, os, pathlib
        if not hasattr(self, "_mcp_v2_mod"):
            os.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
            os.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
            os.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
            mcp_path = pathlib.Path(tmpdir) / "workiva_mcp_v2.py"
            spec = importlib.util.spec_from_file_location("workiva_mcp_v2", mcp_path)
            mod  = importlib.util.module_from_spec(spec)
            sys.modules["workiva_mcp_v2"] = mod
            spec.loader.exec_module(mod)
            self._mcp_v2_mod = mod
        return self._mcp_v2_mod

    # ── CRUCE DE NOTAS ────────────────────────────────────────────────────────
    def _build_view_cruce_notas(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod3"] = frame

        # Encabezado + botón limpiar
        top = tk.Frame(frame, bg=CGE_LIGHT)
        top.pack(fill="x", pady=(0, 8))
        tk.Label(top, text="Cruce de Notas", font=("Segoe UI", 13, "bold"),
                 bg=CGE_LIGHT, fg=CGE_BLUE).pack(side="left")
        tk.Button(top, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_RED, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=10, pady=4, cursor="hand2",
                  command=self._cruce_limpiar).pack(side="right")

        # Área de texto libre con scroll
        txt_frame = tk.Frame(frame, bg=CGE_BORDER, bd=1, relief="flat")
        txt_frame.pack(fill="both", expand=True)

        self._cruce_text = tk.Text(
            txt_frame,
            font=("Consolas", 11),
            bg=CGE_CARD, fg=CGE_TEXT,
            insertbackground=CGE_BLUE,
            relief="flat", bd=0,
            wrap="none",
            undo=True,
            padx=10, pady=8,
        )
        vsb = ttk.Scrollbar(txt_frame, orient="vertical",
                             command=self._cruce_text.yview)
        hsb = ttk.Scrollbar(txt_frame, orient="horizontal",
                             command=self._cruce_text.xview)
        self._cruce_text.configure(yscrollcommand=vsb.set,
                                   xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self._cruce_text.pack(fill="both", expand=True)

    def _cruce_limpiar(self):
        if messagebox.askyesno("Confirmar", "¿Limpiar el texto?"):
            self._cruce_text.delete("1.0", "end")


    # ── Módulo 5: Flujo de Efectivo ──────────────────────────────────────────

    def _build_view_flujo_efectivo(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod5"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo ─────────────────────────────────────────────────────
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        # Contraseña hardcodeada — no se expone en UI
        self._flujo_pwd = tk.StringVar(value=os.environ.get("EFLUJO_PWD", "uscefect2014"))

        # Período
        tk.Label(left, text="PERÍODO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(4, 2))
        pf = tk.Frame(left, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        pi = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        pi.pack(fill="x")

        tk.Label(pi, text="Mes", font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED).grid(
            row=0, column=0, sticky="w", pady=4)
        self._flujo_mes = tk.StringVar()
        _e_flujo_mes = tk.Entry(pi, textvariable=self._flujo_mes, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        _e_flujo_mes.grid(row=0, column=1, sticky="ew", padx=(8,0), pady=4)
        _e_flujo_mes.bind("<Return>", lambda e: self._flujo_on_buscar())

        tk.Label(pi, text="Año", font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED).grid(
            row=1, column=0, sticky="w", pady=4)
        self._flujo_anio = tk.StringVar()
        _e_flujo_anio = tk.Entry(pi, textvariable=self._flujo_anio, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        _e_flujo_anio.grid(row=1, column=1, sticky="ew", padx=(8,0), pady=4)
        _e_flujo_anio.bind("<Return>", lambda e: self._flujo_on_buscar())
        pi.columnconfigure(1, weight=1)

        # Carpeta salida
        tk.Label(left, text="CARPETA DE SALIDA", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(4, 2))
        sf = tk.Frame(left, bg=CGE_CARD, highlightbackground=CGE_BORDER, highlightthickness=1)
        sf.pack(fill="x", pady=(0, 10))
        si = tk.Frame(sf, bg=CGE_CARD, padx=12, pady=10)
        si.pack(fill="x")
        self._flujo_carpeta = tk.StringVar(value=str(Path.home() / "Desktop"))
        tk.Entry(si, textvariable=self._flujo_carpeta, font=("Segoe UI", 8),
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4,
                 highlightbackground=CGE_BORDER, highlightthickness=1
                 ).pack(fill="x", pady=(0,4))
        tk.Button(si, text="Examinar...", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0, padx=8, pady=3,
                  cursor="hand2",
                  command=self._flujo_examinar).pack(anchor="w")

        # Botones
        tk.Frame(left, bg=CGE_LIGHT, height=4).pack()
        self._flujo_btn_buscar = tk.Button(left, text="Buscar sociedades",
                  font=FONT_BOLD, bg=CGE_BLUE, fg=CGE_WHITE,
                  activebackground=CGE_BLUE2, activeforeground=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._flujo_on_buscar)
        self._flujo_btn_buscar.pack(fill="x")
        self._flujo_btn_buscar.bind("<Return>", lambda e: self._flujo_on_buscar())
        tk.Frame(left, bg=CGE_LIGHT, height=6).pack()
        self._flujo_btn_generar = tk.Button(left, text="Generar Excel",
                  font=FONT_BOLD, bg=CGE_GREEN, fg=CGE_WHITE, disabledforeground="#E4E9F5",
                  activebackground="#076b45", activeforeground=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._flujo_on_generar, state="disabled")
        self._flujo_btn_generar.pack(fill="x")
        self._flujo_btn_generar.bind("<Return>", lambda e: self._flujo_on_generar())

        # Panel derecho ───────────────────────────────────────────────────────
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        # Sociedades encontradas — header con botones marcar/desmarcar
        soc_hdr = tk.Frame(right, bg=CGE_LIGHT)
        soc_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(soc_hdr, text="SOCIEDADES ENCONTRADAS", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(soc_hdr, text="Desmarcar todas", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: [v.set(False) for v in self._flujo_soc_vars]
                  ).pack(side="right", padx=(4,0))
        tk.Button(soc_hdr, text="Marcar todas", font=FONT_SMALL,
                  bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: [v.set(True) for v in self._flujo_soc_vars]
                  ).pack(side="right")
        self._flujo_sel_count_lbl = tk.Label(soc_hdr, text="", font=FONT_SMALL,
                                             bg=CGE_LIGHT, fg=CGE_MUTED)
        self._flujo_sel_count_lbl.pack(side="right", padx=(0, 8))

        soc_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        soc_box.pack(fill="x", pady=(0, 12))
        self._flujo_soc_canvas = tk.Canvas(soc_box, bg=CGE_CARD,
                                           highlightthickness=0, height=160)
        sb2 = tk.Scrollbar(soc_box, orient="vertical",
                           command=self._flujo_soc_canvas.yview)
        self._flujo_soc_canvas.configure(yscrollcommand=sb2.set)
        sb2.pack(side="right", fill="y")
        self._flujo_soc_canvas.pack(side="left", fill="both", expand=True)
        self._flujo_soc_inner = tk.Frame(self._flujo_soc_canvas, bg=CGE_CARD)
        soc_win = self._flujo_soc_canvas.create_window(
            (0,0), window=self._flujo_soc_inner, anchor="nw")
        self._flujo_soc_inner.bind("<Configure>", lambda e:
            self._flujo_soc_canvas.configure(
                scrollregion=self._flujo_soc_canvas.bbox("all")))
        self._flujo_soc_canvas.bind("<Configure>", lambda e:
            self._flujo_soc_canvas.itemconfig(soc_win, width=e.width))
        # MouseWheel scroll
        def _flujo_scroll(e):
            self._flujo_soc_canvas.yview_scroll(int(-1*(e.delta/120)), "units")
        self._flujo_soc_canvas.bind("<MouseWheel>", _flujo_scroll)
        self._flujo_soc_inner.bind("<MouseWheel>", _flujo_scroll)
        self._flujo_socs      = []
        self._flujo_soc_vars  = []
        self._flujo_lbl_empty = tk.Label(self._flujo_soc_inner,
            text="Ingresa el periodo y presiona 'Buscar sociedades'",
            font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED, pady=20)
        self._flujo_lbl_empty.pack()

        # Log
        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="ACTIVIDAD", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=lambda: self._flujo_log_clear()).pack(side="right")
        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._flujo_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word", height=8)
        self._flujo_log.pack(fill="both", expand=True)
        self._flujo_log.tag_config("ok",   foreground=CGE_GREEN)
        self._flujo_log.tag_config("err",  foreground=CGE_RED)
        self._flujo_log.tag_config("warn", foreground=CGE_YELLOW)
        self._flujo_log.tag_config("bold", font=("Consolas", 9, "bold"))

    # ── Flujo helpers ─────────────────────────────────────────────────────────

    def _flujo_log_write(self, msg, tag=None):
        def _do():
            self._flujo_log.configure(state="normal")
            self._flujo_log.insert("end", msg + "\n", tag or "")
            self._flujo_log.see("end")
            self._flujo_log.configure(state="disabled")
        self.after(0, _do)

    def _flujo_log_clear(self):
        self._flujo_log.configure(state="normal")
        self._flujo_log.delete("1.0", "end")
        self._flujo_log.configure(state="disabled")

    def _flujo_examinar(self):
        from tkinter import filedialog
        carpeta = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if carpeta:
            self._flujo_carpeta.set(carpeta)

    def _flujo_on_buscar(self):
        mes  = self._flujo_mes.get().strip().zfill(2)
        anio = self._flujo_anio.get().strip()
        if not re.fullmatch(r"\d{2}", mes) or not re.fullmatch(r"\d{4}", anio):
            messagebox.showerror("Error", "Ingresa mes (01-12) y año válidos.")
            return
        self._flujo_log_clear()
        self._flujo_btn_buscar.configure(state="disabled")
        self._flujo_btn_generar.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        threading.Thread(target=self._flujo_thread_buscar,
                         args=(mes, anio), daemon=True).start()

    def _flujo_thread_buscar(self, mes, anio):
        try:
            import types
            mod = types.ModuleType("flujo_ef")
            mod.__dict__["os"] = os
            exec(compile(_FLUJO_SRC, "genera_flujo_efectivo.py", "exec"), mod.__dict__)
            pwd = self._flujo_pwd.get().strip()
            mod.PASSWORD = pwd

            self._flujo_log_write("Conectando a SQL Server...")
            cn  = mod.conectar()
            cur = cn.cursor()
            self._flujo_log_write("Conectado. Buscando sociedades...", "ok")

            fecha_ini = f"01/{anio}"
            fecha_fin = f"{mes}/{anio}"
            oficiales    = mod.buscar_sociedades(cur, fecha_ini, fecha_fin)
            preliminares = mod.buscar_preliminares(cur, fecha_fin, set(oficiales))
            cn.close()

            self._flujo_mod      = mod
            self._flujo_oficiales    = oficiales
            self._flujo_preliminares = preliminares
            self._flujo_fecha_ini    = fecha_ini
            self._flujo_fecha_fin    = fecha_fin

            self._flujo_log_write(
                f"Con informe oficial ({len(oficiales)}): " +
                (", ".join(oficiales) if oficiales else "–"), "ok")
            self._flujo_log_write(
                f"Preliminares ({len(preliminares)}): " +
                (", ".join(preliminares) if preliminares else "–"),
                "warn" if preliminares else None)

            self.after(0, self._flujo_build_soc_list)
        except Exception as e:
            self._flujo_log_write(f"ERROR: {e}", "err")
        finally:
            self.after(0, lambda: self._flujo_btn_buscar.configure(state="normal"))
            self.after(0, self._progress.stop)

    def _flujo_build_soc_list(self):
        for w in self._flujo_soc_inner.winfo_children():
            w.destroy()
        self._flujo_socs     = []
        self._flujo_soc_vars = []

        def add_soc(emp, label, default=True):
            var = tk.BooleanVar(value=default)
            var.trace_add("write", lambda *a: self._flujo_update_sel_count())
            row = tk.Frame(self._flujo_soc_inner, bg=CGE_CARD)
            row.pack(fill="x", padx=8, pady=1)
            cb = tk.Checkbutton(row, variable=var, text=label,
                           font=FONT_LABEL, bg=CGE_CARD, fg=CGE_TEXT,
                           activebackground=CGE_CARD,
                           anchor="w", relief="flat")
            cb.pack(side="left")
            # propagar scroll al canvas
            cb.bind("<MouseWheel>", lambda e: self._flujo_soc_canvas.yview_scroll(
                int(-1*(e.delta/120)), "units"))
            row.bind("<MouseWheel>", lambda e: self._flujo_soc_canvas.yview_scroll(
                int(-1*(e.delta/120)), "units"))
            self._flujo_socs.append(emp)
            self._flujo_soc_vars.append(var)

        if self._flujo_oficiales:
            tk.Label(self._flujo_soc_inner, text="— Con informe oficial —",
                     font=("Segoe UI", 8, "bold"), bg=CGE_CARD,
                     fg=CGE_BLUE).pack(anchor="w", padx=8, pady=(6,2))
        for emp in self._flujo_oficiales:
            add_soc(emp, emp, default=True)

        if self._flujo_preliminares:
            tk.Label(self._flujo_soc_inner,
                     text="— Preliminar (desde movimientos) —",
                     font=("Segoe UI", 8, "bold"), bg=CGE_CARD,
                     fg=CGE_YELLOW).pack(anchor="w", padx=8, pady=(8,2))
        for emp in self._flujo_preliminares:
            add_soc(emp, f"{emp}  (*)", default=False)

        self._flujo_btn_generar.configure(
            state="normal" if (self._flujo_oficiales or self._flujo_preliminares)
            else "disabled")
        self._flujo_update_sel_count()

    def _flujo_update_sel_count(self):
        marcados = sum(1 for v in self._flujo_soc_vars if v.get())
        self._flujo_sel_count_lbl.configure(text=f"{marcados} de {len(self._flujo_soc_vars)} marcados")

    def _flujo_on_generar(self):
        seleccionados = [e for e, v in zip(self._flujo_socs, self._flujo_soc_vars)
                         if v.get()]
        if not seleccionados:
            messagebox.showwarning("Aviso", "Selecciona al menos una sociedad.")
            return
        self._flujo_btn_buscar.configure(state="disabled")
        self._flujo_btn_generar.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Flujo de Efectivo", f"Periodo {getattr(self, '_flujo_fecha_fin', '')}",
            self._flujo_thread_generar, seleccionados)).start()

    def _flujo_thread_generar(self, seleccionados):
        try:
            import types
            from openpyxl import Workbook
            mod = self._flujo_mod
            fecha_ini   = self._flujo_fecha_ini
            fecha_fin   = self._flujo_fecha_fin
            oficiales   = set(self._flujo_oficiales)
            preliminares_sel = [e for e in seleccionados if e not in oficiales]

            self._flujo_log_write(
                f"Generando flujo para: {', '.join(seleccionados)}", "bold")

            pwd = self._flujo_pwd.get().strip()
            mod.PASSWORD = pwd
            cn  = mod.conectar()
            cur = cn.cursor()

            nombres = mod.extraer_nombres_lineas(cur, list(oficiales & set(seleccionados)),
                                                 fecha_ini, fecha_fin)
            self._flujo_log_write(f"Líneas de flujo identificadas: {len(nombres)}")

            lineas_emp, subt_emp, detalle = {}, {}, []
            for emp in seleccionados:
                det = mod.extraer_detalle(cur, emp, nombres, fecha_ini, fecha_fin)
                detalle.extend(det)
                if emp in oficiales:
                    lineas_emp[emp], subt_emp[emp] = mod.extraer_informe(
                        cur, emp, fecha_ini, fecha_fin)
                    origen = "oficial"
                else:
                    lineas_emp[emp], subt_emp[emp] = mod.flujo_preliminar(det)
                    origen = "PRELIMINAR"
                self._flujo_log_write(
                    f"  {emp}: {len(lineas_emp[emp])} líneas ({origen})",
                    "warn" if origen == "PRELIMINAR" else "ok")
            cn.close()

            carpeta = self._flujo_carpeta.get().strip()
            mm, aa = fecha_fin.split("/")
            nombre_xlsx = f"Flujo_Efectivo_{mm}-{aa}.xlsx"
            salida = os.path.join(carpeta, nombre_xlsx)

            wb = Workbook()
            mod.hoja_consolidado(wb, seleccionados, lineas_emp, subt_emp,
                                 nombres, fecha_ini, fecha_fin, preliminares_sel)
            ultima = mod.hoja_detalle(wb, detalle, fecha_ini, fecha_fin)
            # Puede devolver otra ruta si el .xlsx estaba abierto en Excel.
            salida = guardar_xlsx_seguro(wb, salida, self._flujo_log_write)
            self._flujo_log_write(f"Guardado: {salida}", "ok")

            # OJO: dentro del .exe la tabla dinamica (Excel por COM) nunca ha
            # corrido -- faltaba win32com y el script la omite solo. Con
            # Integracion XBRL el .exe ahora SI trae win32com, y llamada desde
            # este hilo fallaria (COM sin inicializar) dejando un error al
            # final de un flujo que ya quedo guardado. Se deja como estaba:
            # activarla dentro del .exe es un cambio aparte, con su prueba.
            if not getattr(sys, "frozen", False):
                mod.tabla_dinamica(salida, ultima, fecha_ini, fecha_fin)
            self._flujo_log_write("Listo.", "ok")

            self.after(0, lambda s=salida: self._abrir_si_confirma(
                "Flujo generado", f"Archivo generado correctamente:\n\n{s}", s))
        except Exception as e:
            self._reg_estado = "Con error"
            self._flujo_log_write(f"ERROR: {e}", "err")
            self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
        finally:
            self.after(0, self._avisar_fin)
            self.after(0, lambda: self._flujo_btn_buscar.configure(state="normal"))
            self.after(0, lambda: self._flujo_btn_generar.configure(state="normal"))
            self.after(0, self._progress.stop)

    # ── Módulo 4: Extraer EEFF ────────────────────────────────────────────────

    def _build_view_extraer_eeff(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod4"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        # ── Sociedad (solo informativo) ───────────────────────────────────────
        tk.Label(left, text="SPREADSHEET", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        sf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        sf.pack(fill="x", pady=(0, 10))
        self._eeff_ss_name = tk.StringVar(value="E200_CONSO_12-2025")
        tk.Entry(sf, textvariable=self._eeff_ss_name, font=FONT_BOLD,
                 bg=CGE_CARD, fg=CGE_BLUE, relief="flat", bd=0,
                 insertbackground=CGE_BLUE,
                 highlightbackground=CGE_BORDER, highlightthickness=0
                 ).pack(fill="x", padx=12, pady=10)

        # ── Hojas (checklist) ─────────────────────────────────────────────────
        tk.Label(left, text="HOJAS A EXTRAER", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(4, 2))
        hf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        hf.pack(fill="x", pady=(0, 10))
        h_inner = tk.Frame(hf, bg=CGE_CARD, padx=12, pady=10)
        h_inner.pack(fill="x")

        hojas = [
            ("A  —  Activos",          "_eeff_chk_a"),
            ("B  —  Pasivos/Pat.",      "_eeff_chk_b"),
            ("C  —  Est. Resultados",   "_eeff_chk_c"),
            ("D  —  Res. Integral",     "_eeff_chk_d"),
            ("F  —  Flujo Efectivo",    "_eeff_chk_f"),
        ]
        for label, attr in hojas:
            var = tk.BooleanVar(value=True)
            setattr(self, attr, var)
            tk.Checkbutton(h_inner, text=label, variable=var,
                           font=FONT_SMALL, bg=CGE_CARD, fg=CGE_TEXT,
                           selectcolor=CGE_LIGHT, activebackground=CGE_CARD,
                           anchor="w", cursor="hand2").pack(fill="x", pady=2)

        tk.Frame(left, bg=CGE_LIGHT, height=6).pack()
        self._eeff_btn = tk.Button(left, text="Extraer EEFF",
                  font=FONT_BOLD, bg=CGE_BLUE, fg=CGE_WHITE,
                  activebackground=CGE_BLUE2, activeforeground=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._eeff_on_extraer)
        self._eeff_btn.pack(fill="x")
        self._eeff_btn_stop = tk.Button(left, text="Detener",
                  font=FONT_BOLD, bg=CGE_RED, fg=CGE_WHITE,
                  relief="flat", bd=0, padx=10, pady=9,
                  cursor="hand2", command=self._eeff_on_stop)
        # oculto hasta que corra
        self._eeff_running = False

        # Panel derecho: log
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="RESULTADO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._eeff_clear_log).pack(side="right")

        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._eeff_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word")
        self._eeff_log.pack(fill="both", expand=True)
        self._eeff_log.tag_config("ok",   foreground=CGE_GREEN)
        self._eeff_log.tag_config("err",  foreground=CGE_RED)
        self._eeff_log.tag_config("warn", foreground=CGE_YELLOW)
        self._eeff_log.tag_config("blue", foreground=CGE_BLUE)
        self._eeff_log.tag_config("bold", font=("Consolas", 9, "bold"))
        self._eeff_log.tag_config("muted",foreground=CGE_MUTED)

    def _eeff_log_write(self, msg, tag=None):
        def _do():
            self._eeff_log.configure(state="normal")
            self._eeff_log.insert("end", msg + "\n", tag or "")
            self._eeff_log.see("end")
            self._eeff_log.configure(state="disabled")
        self.after(0, _do)

    def _eeff_clear_log(self):
        self._eeff_log.configure(state="normal")
        self._eeff_log.delete("1.0", "end")
        self._eeff_log.configure(state="disabled")

    def _eeff_on_stop(self):
        self._eeff_running = False

    def _eeff_on_extraer(self):
        ss_name = self._eeff_ss_name.get().strip()
        if not ss_name:
            messagebox.showerror("Error", "Ingresa el nombre del spreadsheet.")
            return
        self._eeff_clear_log()
        self._eeff_running = True
        self._eeff_btn.pack_forget()
        self._eeff_btn_stop.pack(fill="x")
        self._eeff_log_write(f"Buscando spreadsheet '{ss_name}' en Workiva...", "blue")
        threading.Thread(target=self._eeff_thread,
                         args=(ss_name, 5, 7), daemon=True).start()

    def _eeff_thread(self, ss_name, col_act, col_cmp):
        import builtins
        _orig_print = builtins.print
        def _gui_print(*args, **kwargs):
            if not self._eeff_running:
                return
            msg = " ".join(str(a) for a in args)
            tag = "err"  if ("ERROR" in msg or "✗" in msg) else \
                  "ok"   if ("OK" in msg or "✓" in msg) else \
                  "bold" if (msg.startswith("===") or msg.startswith("───")) else \
                  "muted" if msg.startswith("  ") else None
            self._eeff_log_write(msg, tag)
        builtins.print = _gui_print
        try:
            import requests as _req, warnings as _w
            from urllib3.exceptions import InsecureRequestWarning as _IW
            _w.filterwarnings("ignore", category=_IW)

            s = _req.Session()
            resp = s.post(TOKEN_URL, data={
                "grant_type": "client_credentials",
                "client_id": CLIENT_ID,
                "client_secret": CLIENT_SECRET,
            }, verify=False, timeout=30)
            token = resp.json()["access_token"]
            s.headers.update({"Authorization": f"Bearer {token}",
                               "X-Version": "2022-01-01"})

            # Buscar el spreadsheet: coincidencia parcial con tokens E200, CONSO, 12, 2025
            tokens = [t.lower() for t in ss_name.replace("-", "_").split("_") if t]
            ss_id = None
            ss_found_name = None
            url = f"{WDESK_BASE}/platform/v1/spreadsheets?workspaceId={WORKSPACE_ID}&limit=100"
            while url and not ss_id:
                r    = s.get(url, verify=False, timeout=60)
                data = r.json()
                for item in data.get("data", []):
                    name   = item.get("name", "")
                    name_l = name.lower()
                    if all(t in name_l for t in tokens) and name_l.startswith(tokens[0]):
                        ss_id = item["id"]
                        ss_found_name = name
                        break
                url = data.get("@nextLink")
            if not ss_id:
                self._eeff_log_write(f"✗ No se encontró ningún spreadsheet que contenga: {', '.join(tokens)}", "err")
                return
            self._eeff_log_write(f"✓ Encontrado: {ss_found_name}", "ok")

            def _get_sheets(sid):
                url = f"{WDESK_BASE}/platform/v1/spreadsheets/{sid}/sheets"
                r = s.get(url, verify=False, timeout=60)
                return {sh["name"]: sh["id"] for sh in r.json().get("data", [])}

            def _read_cells(sid, sheet_id):
                url = (f"{WDESK_BASE}/platform/v1/spreadsheets/{sid}/sheets/{sheet_id}"
                       "/sheetdata?$fields=cells.calculatedValue&$maxcellsperpage=50000")
                r = s.get(url, verify=False, timeout=120)
                return r.json().get("data", {}).get("cells", [])

            def _cell(cells, row0, col0):
                try:
                    v = cells[row0][col0]
                    raw = v.get("calculatedValue") if isinstance(v, dict) else None
                    if raw is None or raw == "":
                        return None
                    return float(str(raw).replace(",", "").replace(" ", ""))
                except (IndexError, TypeError, ValueError):
                    return None

            def _find_sheet(sheets, *kws):
                for name, sid in sheets.items():
                    if all(k.lower() in name.lower() for k in kws):
                        return sid
                return None

            def _neg(v):
                return abs(v) if v is not None else None

            # Leer keywords de hojas desde la GUI
            do_a = self._eeff_chk_a.get()
            do_b = self._eeff_chk_b.get()
            do_c = self._eeff_chk_c.get()
            do_d = self._eeff_chk_d.get()
            do_f = self._eeff_chk_f.get()

            def _extraer(col_v):
                if not self._eeff_running:
                    return {}
                sheets = _get_sheets(ss_id)
                if not sheets:
                    self._eeff_log_write("ERROR: no se obtuvieron hojas.", "err")
                    return {}

                sid_a = _find_sheet(sheets, "a.-") if do_a else None
                a = _read_cells(ss_id, sid_a) if sid_a else []
                esf = {
                    "efectivo_equivalentes": _cell(a,  8, col_v),
                    "cuentas_por_cobrar":    _cell(a, 11, col_v),
                    "inventarios":           _cell(a, 13, col_v),
                    "activo_corriente":      _cell(a, 21, col_v),
                    "ppe_neto":              _cell(a, 33, col_v),
                    "activos_ddu":           _cell(a, 36, col_v),
                    "activo_imp_diferido":   _cell(a, 38, col_v),
                    "activo_no_corriente":   _cell(a, 40, col_v),
                    "activo_total":          _cell(a, 42, col_v),
                }
                if not self._eeff_running:
                    return {}

                sid_b = _find_sheet(sheets, "b.-") if do_b else None
                b = _read_cells(ss_id, sid_b) if sid_b else []
                esf.update({
                    "deuda_financiera_corriente":        _cell(b,  8, col_v),
                    "pasivo_arrendamiento_corriente":    _cell(b,  9, col_v),
                    "cuentas_por_pagar":                 _cell(b, 10, col_v),
                    "pasivo_corriente":                  _cell(b, 21, col_v),
                    "deuda_financiera_no_corriente":     _cell(b, 25, col_v),
                    "pasivo_arrendamiento_no_corriente": _cell(b, 26, col_v),
                    "pasivo_imp_diferido":               _cell(b, 30, col_v),
                    "pasivo_no_corriente":               _cell(b, 35, col_v),
                    "pasivo_total":                      _cell(b, 37, col_v),
                    "patrimonio_total":                  _cell(b, 52, col_v),
                })
                if not self._eeff_running:
                    return {}

                sid_c = _find_sheet(sheets, "c.-") if do_c else None
                c = _read_cells(ss_id, sid_c) if sid_c else []
                ga = _cell(c, 14, col_v)
                gd = _cell(c, 15, col_v)
                go = _cell(c, 17, col_v)
                er = {
                    "ingresos":                  _cell(c,  7, col_v),
                    "costo_ventas":              _neg(_cell(c,  8, col_v)),
                    "ganancia_bruta":            _cell(c, 10, col_v),
                    "otros_ingresos_operacion":  _cell(c, 12, col_v),
                    "gastos_operacionales":      (-sum(x for x in [ga, gd, go] if x is not None)
                                                  if any(x is not None for x in [ga, gd, go]) else None),
                    "resultado_operacional":     _cell(c, 19, col_v),
                    "gastos_financieros":        _neg(_cell(c, 23, col_v)),
                    "ganancia_antes_impuesto":   _cell(c, 29, col_v),
                    "gasto_impuesto":            _cell(c, 31, col_v),
                    "ganancia_neta":             _cell(c, 37, col_v),
                }
                if not self._eeff_running:
                    return {}

                sid_d = _find_sheet(sheets, "d.-") if do_d else None
                d = _read_cells(ss_id, sid_d) if sid_d else []
                ori_nc = _cell(d, 18, col_v)
                ori_rc = _cell(d, 53, col_v)
                ori_total = ((ori_nc or 0) + (ori_rc or 0)
                             if (ori_nc is not None or ori_rc is not None) else None)
                er["ori"] = ori_total
                if er.get("ganancia_neta") is not None and ori_total is not None:
                    er["resultado_integral_total"] = er["ganancia_neta"] + ori_total
                if not self._eeff_running:
                    return {}

                sid_f = _find_sheet(sheets, "f.-") if do_f else None
                f = _read_cells(ss_id, sid_f) if sid_f else []
                efe = {
                    "flujo_operacional":       _cell(f, 35, col_v),
                    "flujo_inversion":         _cell(f, 65, col_v),
                    "flujo_financiamiento":    _cell(f, 91, col_v),
                    "efecto_tipo_cambio":      _cell(f, 95, col_v),
                    "variacion_neta_efectivo": _cell(f, 97, col_v),
                    "efectivo_inicio":         _cell(f, 99, col_v),
                    "efectivo_cierre":         _cell(f, 101, col_v),
                    "dividendos_pagados":      _neg(_cell(f, 84, col_v)),
                }
                return {"esf": esf, "er": er, "efe": efe}

            print("  Leyendo columna actual...")
            actual = _extraer(col_act)
            if not self._eeff_running:
                self._eeff_log_write("Detenido por usuario.", "warn")
                return
            print("  Leyendo columna comparativa...")
            comp = _extraer(col_cmp)
            if not self._eeff_running:
                self._eeff_log_write("Detenido por usuario.", "warn")
                return

            def _fmt(v):
                return f"{v:>25,.0f}"

            _LABELS = {
                "efectivo_equivalentes":             "Efectivo y equivalentes",
                "cuentas_por_cobrar":                "Cuentas por cobrar",
                "inventarios":                       "Inventarios",
                "activo_corriente":                  "Activo corriente",
                "ppe_neto":                          "PPE neto",
                "activos_ddu":                       "Activos por derecho de uso",
                "activo_imp_diferido":               "Activo por impuesto diferido",
                "activo_no_corriente":               "Activo no corriente",
                "activo_total":                      "Activo total",
                "deuda_financiera_corriente":        "Deuda financiera corriente",
                "pasivo_arrendamiento_corriente":    "Pasivo arrendamiento corriente",
                "cuentas_por_pagar":                 "Cuentas por pagar",
                "pasivo_corriente":                  "Pasivo corriente",
                "deuda_financiera_no_corriente":     "Deuda financiera no corriente",
                "pasivo_arrendamiento_no_corriente": "Pasivo arrendamiento no corriente",
                "pasivo_imp_diferido":               "Pasivo por impuesto diferido",
                "pasivo_no_corriente":               "Pasivo no corriente",
                "pasivo_total":                      "Pasivo total",
                "patrimonio_total":                  "Patrimonio total",
                "ingresos":                          "Ingresos",
                "costo_ventas":                      "Costo de ventas",
                "ganancia_bruta":                    "Ganancia bruta",
                "otros_ingresos_operacion":          "Otros ingresos de operación",
                "gastos_operacionales":              "Gastos operacionales",
                "resultado_operacional":             "Resultado operacional",
                "gastos_financieros":                "Gastos financieros",
                "ganancia_antes_impuesto":           "Ganancia antes de impuesto",
                "gasto_impuesto":                    "Gasto por impuesto",
                "ganancia_neta":                     "Ganancia neta",
                "ori":                               "Otro resultado integral",
                "resultado_integral_total":          "Resultado integral total",
                "flujo_operacional":                 "Flujo operacional",
                "flujo_inversion":                   "Flujo de inversión",
                "flujo_financiamiento":              "Flujo de financiamiento",
                "efecto_tipo_cambio":                "Efecto tipo de cambio",
                "variacion_neta_efectivo":           "Variación neta efectivo",
                "efectivo_inicio":                   "Efectivo inicio",
                "efectivo_cierre":                   "Efectivo cierre",
                "dividendos_pagados":                "Dividendos pagados",
            }
            def _lbl(k):
                return _LABELS.get(k, k.replace("_", " ").capitalize())

            if do_a or do_b:
                esf_a = actual.get("esf", {})
                esf_c = comp.get("esf", {})
                items = [(k, esf_a[k], esf_c.get(k))
                         for k in esf_a
                         if esf_a[k] is not None and esf_a[k] != 0]
                if items:
                    self._eeff_log_write("\n── A / B  ·  Estado de Situación Financiera ──────────", "bold")
                    self._eeff_log_write(f"  {'Campo':<42} {'Actual':>25}  {'Comparativo':>25}", "bold")
                    for k, va, vc in items:
                        vc_str = _fmt(vc) if (vc is not None and vc != 0) else f"{'—':>25}"
                        self._eeff_log_write(f"  {_lbl(k):<42} {_fmt(va)} {vc_str}", "muted")

            if do_c:
                items = [(k, actual.get("er", {}).get(k), comp.get("er", {}).get(k))
                         for k in actual.get("er", {})
                         if actual.get("er", {}).get(k) is not None and actual.get("er", {}).get(k) != 0]
                if items:
                    self._eeff_log_write("\n── C  ·  Estado de Resultados ────────────────────────", "bold")
                    self._eeff_log_write(f"  {'Campo':<42} {'Actual':>25}  {'Comparativo':>25}", "bold")
                    for k, va, vc in items:
                        vc_str = _fmt(vc) if (vc is not None and vc != 0) else f"{'—':>25}"
                        self._eeff_log_write(f"  {_lbl(k):<42} {_fmt(va)} {vc_str}", "muted")

            if do_d:
                er_a = actual.get("er", {})
                ori = er_a.get("ori")
                rit = er_a.get("resultado_integral_total")
                if ori is not None and ori != 0:
                    self._eeff_log_write("\n── D  ·  Resultado Integral ──────────────────────────", "bold")
                    self._eeff_log_write(f"  {_lbl('ori'):<42} {_fmt(ori)}", "muted")
                if rit is not None and rit != 0:
                    self._eeff_log_write(f"  {_lbl('resultado_integral_total'):<42} {_fmt(rit)}", "muted")

            if do_f:
                items = [(k, actual.get("efe", {}).get(k), comp.get("efe", {}).get(k))
                         for k in actual.get("efe", {})
                         if actual.get("efe", {}).get(k) is not None and actual.get("efe", {}).get(k) != 0]
                if items:
                    self._eeff_log_write("\n── F  ·  Flujo de Efectivo ───────────────────────────", "bold")
                    self._eeff_log_write(f"  {'Campo':<42} {'Actual':>25}  {'Comparativo':>25}", "bold")
                    for k, va, vc in items:
                        vc_str = _fmt(vc) if (vc is not None and vc != 0) else f"{'—':>25}"
                        self._eeff_log_write(f"  {_lbl(k):<42} {_fmt(va)} {vc_str}", "muted")

            self._eeff_log_write("\n✓ Extracción completada.", "ok")

        except Exception as e:
            self._eeff_log_write(f"ERROR: {e}", "err")
        finally:
            builtins.print = _orig_print
            self._eeff_running = False
            self.after(0, self._avisar_fin)
            def _restore():
                self._eeff_btn_stop.pack_forget()
                self._eeff_btn.pack(fill="x")
            self.after(0, _restore)

    def _build_view_placeholder(self, key, name):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        tk.Label(frame, text=name, font=("Segoe UI", 16, "bold"),
                 bg=CGE_LIGHT, fg=CGE_BLUE).pack(pady=(60, 10))
        tk.Label(frame, text="En desarrollo", font=("Segoe UI", 11),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack()
        self._views[key] = frame

    def _build_header(self, container):
        hdr = tk.Frame(container, bg=CGE_BLUE, pady=0)
        hdr.pack(fill="both", expand=True)

        # Logo CGE
        logo_frame = tk.Frame(hdr, bg=CGE_BLUE, padx=18, pady=14)
        logo_frame.pack(side="left")

        try:
            # El logo va guardado ya en su tamaño final (90x45, PNG): tkinter
            # lo abre solo, sin la libreria Pillow (~7 MB menos en el .exe).
            self._logo_img = tk.PhotoImage(data=LOGO_B64)
            tk.Label(logo_frame, image=self._logo_img, bg=CGE_BLUE).pack(side="left")
        except Exception:
            logo_box = tk.Frame(logo_frame, bg=CGE_WHITE, padx=8, pady=4)
            logo_box.pack(side="left")
            tk.Label(logo_box, text="CGE", font=("Segoe UI", 14, "bold"),
                     bg=CGE_WHITE, fg=CGE_BLUE).pack()

        tk.Frame(logo_frame, bg=CGE_BLUE, width=14).pack(side="left")

        title_frame = tk.Frame(logo_frame, bg=CGE_BLUE)
        title_frame.pack(side="left")
        title_row = tk.Frame(title_frame, bg=CGE_BLUE)
        title_row.pack(anchor="w")
        tk.Label(title_row, text="Auditor",
                 font=("Segoe UI", 15, "bold"),
                 bg=CGE_BLUE, fg=CGE_WHITE).pack(side="left")
        tk.Label(title_row, text=f"  ({AUDITOR_NAME})",
                 font=("Segoe UI", 9),
                 bg=CGE_BLUE, fg="#8aaaf5").pack(side="left", pady=(5, 0))
        self._header_subtitle = tk.Label(title_frame, text="",
                 font=("Segoe UI", 9),
                 bg=CGE_BLUE, fg="#8aaaf5")
        self._header_subtitle.pack(anchor="w")

        # Barra de progreso
        self._progress = ttk.Progressbar(hdr, mode="indeterminate", length=200)
        self._progress.pack(side="right", padx=18, pady=18)
        style = ttk.Style()
        style.theme_use("default")
        style.configure("TProgressbar", troughcolor=CGE_BLUE2,
                        background=CGE_WHITE, thickness=5)

    def _build_view_verif(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        left = tk.Frame(frame, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)
        right = tk.Frame(frame, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)
        self._build_controls(left)
        self._build_right(right)
        self._views["verif"] = frame

    def _build_controls(self, parent):
        # ── Card periodo ──
        self._card_title(parent, "Periodo")
        pf = tk.Frame(parent, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        inner.pack(fill="x")

        self._v_mes  = self._field(inner, "Mes", 0)
        self._v_anio = self._field(inner, "Año", 1)

        # Idioma fijo — este módulo solo procesa documentos en español
        self._v_idioma = tk.StringVar(value="ESP")

        # ── Botones ──
        tk.Frame(parent, bg=CGE_LIGHT, height=4).pack()
        self._btn_buscar = self._make_btn(parent, "Buscar documentos",
                                          self._on_buscar, CGE_BLUE)
        tk.Frame(parent, bg=CGE_LIGHT, height=6).pack()
        self._btn_verificar = self._make_btn(parent, "Verificar seleccionados",
                                             self._on_verificar, CGE_GREEN)
        self._btn_verificar.configure(state="disabled")

    def _card_title(self, parent, text):
        tk.Label(parent, text=text.upper(), font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))

    def _field(self, parent, label, row, default=""):
        tk.Label(parent, text=label, font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=row, column=0,
                                                  sticky="w", pady=4)
        var = tk.StringVar(value=default)
        e = tk.Entry(parent, textvariable=var, font=FONT_LABEL,
                     bg=CGE_LIGHT, fg=CGE_TEXT, insertbackground=CGE_TEXT,
                     relief="flat", bd=4, width=12,
                     highlightbackground=CGE_BORDER, highlightthickness=1)
        e.grid(row=row, column=1, sticky="ew", padx=(8, 0), pady=4)
        parent.columnconfigure(1, weight=1)
        e.bind("<Return>", lambda ev: self._on_buscar())
        return var

    def _make_btn(self, parent, text, cmd, color):
        b = tk.Button(parent, text=text, font=FONT_BOLD,
                      bg=color, fg=CGE_WHITE, disabledforeground="#E4E9F5",
                      activebackground=CGE_BLUE2, activeforeground=CGE_WHITE,
                      relief="flat", bd=0, padx=10, pady=9,
                      cursor="hand2", command=cmd)
        b.pack(fill="x")
        # tkinter, a diferencia de Windows nativo, solo activa el boton con
        # Espacio por defecto -- Enter no hace nada salvo que se bindee
        # explicitamente (igual que en los demas modulos).
        b.bind("<Return>", lambda e: cmd())
        return b

    def _build_right(self, parent):
        # ── Seccion documentos (arriba) ──
        doc_header = tk.Frame(parent, bg=CGE_LIGHT)
        doc_header.pack(fill="x", pady=(0, 4))
        tk.Label(doc_header, text="DOCUMENTOS ENCONTRADOS",
                 font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")

        sel_frame = tk.Frame(doc_header, bg=CGE_LIGHT)
        sel_frame.pack(side="right")
        self._sel_count_lbl = tk.Label(sel_frame, text="", font=FONT_SMALL,
                                       bg=CGE_LIGHT, fg=CGE_MUTED)
        self._sel_count_lbl.pack(side="left", padx=(0, 8))
        tk.Button(sel_frame, text="Todos", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._sel_todos).pack(side="left")
        tk.Button(sel_frame, text="Ninguno", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._sel_ninguno).pack(side="left", padx=(4, 0))

        # Frame para lista de docs
        doc_box = tk.Frame(parent, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        doc_box.pack(fill="x", pady=(0, 12))

        self._doc_canvas = tk.Canvas(doc_box, bg=CGE_CARD,
                                     highlightthickness=0, height=240)
        sb_doc = tk.Scrollbar(doc_box, orient="vertical",
                              command=self._doc_canvas.yview)
        self._doc_canvas.configure(yscrollcommand=sb_doc.set)
        sb_doc.pack(side="right", fill="y")
        self._doc_canvas.pack(side="left", fill="both", expand=True)

        self._doc_inner = tk.Frame(self._doc_canvas, bg=CGE_CARD)
        self._doc_win = self._doc_canvas.create_window(
            (0, 0), window=self._doc_inner, anchor="nw")
        self._doc_inner.bind("<Configure>",
            lambda e: self._doc_canvas.configure(
                scrollregion=self._doc_canvas.bbox("all")))
        self._doc_canvas.bind("<Configure>",
            lambda e: self._doc_canvas.itemconfig(self._doc_win, width=e.width))
        self._doc_canvas.bind("<MouseWheel>",
            lambda e: self._doc_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        self._doc_inner.bind("<MouseWheel>",
            lambda e: self._doc_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        self._lbl_no_docs = tk.Label(self._doc_inner,
                                     text="Ingresa el periodo y presiona 'Buscar documentos'",
                                     font=FONT_SMALL, bg=CGE_CARD, fg=CGE_MUTED,
                                     pady=20)
        self._lbl_no_docs.pack()

        # ── Seccion actividad (abajo) ──
        act_header = tk.Frame(parent, bg=CGE_LIGHT)
        act_header.pack(fill="x", pady=(0, 4))
        tk.Label(act_header, text="ACTIVIDAD",
                 font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_header, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._clear_log).pack(side="right")
        self._btn_detener = tk.Button(act_header, text="Detener", font=FONT_SMALL,
                  bg=CGE_RED, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._detener)
        # se muestra solo cuando hay proceso activo

        log_box = tk.Frame(parent, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)

        self._log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            insertbackground=CGE_TEXT, relief="flat", bd=8,
            state="disabled", wrap="word", height=8)
        self._log.pack(fill="both", expand=True)

        self._log.tag_config("ok",     foreground=CGE_GREEN)
        self._log.tag_config("err",    foreground=CGE_RED)
        self._log.tag_config("warn",   foreground=CGE_YELLOW)
        self._log.tag_config("blue",   foreground=CGE_BLUE)
        self._log.tag_config("muted",  foreground=CGE_MUTED)
        self._log.tag_config("bold",   font=("Consolas", 9, "bold"))

    # ── LOG ───────────────────────────────────────────────────────────────────
    def log(self, msg, tag=None):
        def _do():
            self._log.configure(state="normal")
            self._log.insert("end", msg + "\n", tag or "")
            self._log.see("end")
            self._log.configure(state="disabled")
        self.after(0, _do)

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    def _detener(self):
        self._stop_flag = True
        self._btn_detener.pack_forget()
        self.log("Deteniendo...", "warn")

    # ── DOCS LIST ─────────────────────────────────────────────────────────────
    def _render_docs(self, docs):
        for w in self._doc_inner.winfo_children():
            w.destroy()
        self._doc_vars = []
        if not docs:
            tk.Label(self._doc_inner,
                     text="No se encontraron documentos para el periodo indicado.",
                     font=FONT_SMALL, bg=CGE_CARD, fg=CGE_RED, pady=14).pack()
            self._sel_count_lbl.configure(text="")
            return
        for i, doc in enumerate(docs):
            var = tk.BooleanVar(value=True)
            var.trace_add("write", lambda *a: self._update_sel_count())
            self._doc_vars.append(var)
            bg = CGE_ROWALT if i % 2 == 0 else CGE_CARD
            row = tk.Frame(self._doc_inner, bg=bg)
            row.pack(fill="x")
            short = doc["nombre"] if len(doc["nombre"]) <= 60 else doc["nombre"][:58] + "…"
            cb = tk.Checkbutton(row, text=short, variable=var,
                                font=FONT_SMALL, bg=bg, fg=CGE_TEXT,
                                selectcolor=CGE_LIGHT,
                                activebackground=bg, activeforeground=CGE_BLUE,
                                anchor="w", padx=10, pady=5)
            cb.pack(fill="x")
            for w in (row, cb):
                w.bind("<MouseWheel>",
                    lambda e: self._doc_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        self._update_sel_count()

    def _update_sel_count(self):
        marcados = sum(1 for v in self._doc_vars if v.get())
        self._sel_count_lbl.configure(text=f"{marcados} de {len(self._doc_vars)} marcados")

    def _sel_todos(self):
        for v in self._doc_vars:
            v.set(True)

    def _sel_ninguno(self):
        for v in self._doc_vars:
            v.set(False)

    # ── ACCIONES ──────────────────────────────────────────────────────────────
    def _lock(self):
        self._running   = True
        self._stop_flag = False
        self._btn_buscar.configure(state="disabled")
        self._btn_verificar.configure(state="disabled")
        self._btn_detener.pack(side="right", padx=(0, 4))
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)

    def _unlock(self):
        self._running = False
        self._btn_buscar.configure(state="normal")
        self._btn_detener.pack_forget()
        if self._docs:
            self._btn_verificar.configure(state="normal")
        self._progress.stop()

    def _on_buscar(self):
        mes_raw = self._v_mes.get().strip()
        anio    = self._v_anio.get().strip()
        mes     = MESES.get(mes_raw.lower())
        if not mes:
            messagebox.showerror("Error", f"Mes '{mes_raw}' no reconocido.\nUsa numero (01-12) o nombre.")
            return
        if not re.fullmatch(r"\d{4}", anio):
            messagebox.showerror("Error", "Año invalido. Ej: 2026")
            return
        self._lock()
        self._clear_log()
        threading.Thread(target=self._thread_buscar,
                         args=(mes, anio, self._v_idioma.get()), daemon=True).start()

    def _thread_buscar(self, mes, anio, idioma):
        try:
            self.log(f"Conectando a Workiva — {mes}-{anio} / {idioma}...", "blue")
            docs = buscar_documentos(mes, anio, idioma)
            self._docs = docs
            if not docs:
                self.log("No se encontraron documentos.", "warn")
            else:
                self.log(f"  {len(docs)} documento(s) encontrado(s).", "ok")
            periodo = f"{mes}-{anio}"
            self._ss_name  = f"Verificación de sumas {periodo}"
            # Ambas rutas van a una carpeta garantizada escribible: la
            # relativa fallaba con "Acceso denegado" segun desde donde se
            # lanzara el .exe, y la de __file__ se perdia en cada corrida.
            _dir_app = dir_datos_app()
            self._ss_cache = _dir_app / f".ss_verif_id_{periodo}"
            self._docx_dir = _dir_app / "docx_tmp_verif"
            self.after(0, lambda: self._render_docs(self._docs))
            if self._docs:
                self.after(0, lambda: self._btn_verificar.configure(state="normal"))
        except Exception as e:
            self.log(f"ERROR: {e}", "err")
        finally:
            self.after(0, self._unlock)

    def _on_verificar(self):
        seleccionados = [d for d, v in zip(self._docs, self._doc_vars) if v.get()]
        if not seleccionados:
            messagebox.showwarning("Aviso", "Selecciona al menos un documento.")
            return
        # Limpiar solo si esta es una corrida nueva (no si ya hay una en curso,
        # para no perder resultados de un lote todavia procesandose).
        if not self._running:
            self._clear_log()
        self._lock()
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Verificador de Sumas",
            f"{self._v_mes.get().strip()}-{self._v_anio.get().strip()} "
            f"({len(seleccionados)} doc(s))",
            self._thread_verificar, seleccionados)).start()

    def _thread_verificar(self, seleccionados):
        try:
            self.log(f"\nBuscando spreadsheet '{self._ss_name}'...", "blue")
            ss_id = buscar_spreadsheet_verif(self._ss_name, self._ss_cache)
            if not ss_id:
                self.log(f"No se encontro '{self._ss_name}'.", "err")
                return
            self.log(f"  Spreadsheet encontrado.", "ok")
            self._docx_dir.mkdir(parents=True, exist_ok=True)

            total_hall = 0
            for i, doc in enumerate(seleccionados, 1):
                if self._stop_flag:
                    self.log("\nProceso detenido por el usuario.", "warn")
                    break
                m = re.match(r"^([A-Z]\d+)", doc["nombre"].strip())
                codigo = m.group(1) if m else doc["nombre"][:20]

                self.log(f"\n[{i}/{len(seleccionados)}] {doc['nombre']}", "bold")
                self.log("  Exportando...", "muted")
                try:
                    ruta = exportar_docx(doc, self._docx_dir)
                    self.log(f"  Exportado ({ruta.stat().st_size // 1024} KB)", "ok")
                except Exception as e:
                    self.log(f"  ERROR: {e}", "err")
                    continue

                self.log("  Verificando sumas...", "muted")
                try:
                    resultado = verificar_docx(ruta)
                except Exception as e:
                    self.log(f"  ERROR: {e}", "err")
                    continue

                n_ok   = len(resultado["ok"])
                n_hall = len(resultado["hallazgos"])
                n_rev  = len(resultado["revisar"])
                total_hall += n_hall
                tag = "ok" if n_hall == 0 else "warn"
                self.log(f"  OK: {n_ok}  |  Hallazgos: {n_hall}  |  Revisar: {n_rev}", tag)

                self.log("  Escribiendo en Workiva...", "muted")
                try:
                    escribir_resumen(ss_id, codigo, doc["nombre"], resultado)
                    escribir_4_hojas(ss_id, codigo, resultado)
                    self.log("  Escrito OK", "ok")
                except Exception as e:
                    self.log(f"  ERROR: {e}", "err")

            self.log(f"\n{'─'*52}", "blue")
            self.log("PROCESO COMPLETADO", "ok")
            self.log(f"Documentos : {len(seleccionados)}", "ok")
            self.log(f"Hallazgos  : {total_hall}",
                     "warn" if total_hall > 0 else "ok")
            self.log(f"Workiva    : '{self._ss_name}'", "muted")
            self.log(f"{'─'*52}", "blue")

        except Exception as e:
            self._reg_estado = "Con error"
            self.log(f"ERROR inesperado: {e}", "err")
        finally:
            if self._docx_dir.exists():
                shutil.rmtree(self._docx_dir, ignore_errors=True)
            self.after(0, self._avisar_fin)
            self.after(0, self._unlock)


    # ── VALIDAR COMPARATIVOS (mod6) ──────────────────────────────────────────

    def _build_view_validar_comparativos(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod6"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        tk.Label(left, text="PARÁMETROS", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        pf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        inner.pack(fill="x")

        labels = ["Sociedad", "Año", "Trimestre"]
        vars_  = []
        for i, lbl in enumerate(labels):
            tk.Label(inner, text=lbl, font=FONT_SMALL,
                     bg=CGE_CARD, fg=CGE_MUTED).grid(row=i, column=0, sticky="w", pady=4)
            v = tk.StringVar()
            e = tk.Entry(inner, textvariable=v, font=FONT_LABEL,
                         bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                         highlightbackground=CGE_BORDER, highlightthickness=1)
            e.grid(row=i, column=1, sticky="ew", padx=(8, 0), pady=4)
            e.bind("<Return>", lambda ev: self._val_on_run())
            vars_.append(v)
        # Tipo: dropdown CONSO / IND
        tk.Label(inner, text="Tipo", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=3, column=0, sticky="w", pady=4)
        self._val_tipo = tk.StringVar(value="CONSO")
        tipo_menu = tk.OptionMenu(inner, self._val_tipo, "CONSO", "IND")
        tipo_menu.configure(font=FONT_LABEL, bg=CGE_LIGHT, fg=CGE_TEXT,
                            activebackground=CGE_BLUE, activeforeground="white",
                            relief="flat", bd=0, highlightthickness=1,
                            highlightbackground=CGE_BORDER, anchor="w")
        tipo_menu["menu"].configure(font=FONT_LABEL, bg=CGE_LIGHT, fg=CGE_TEXT,
                                    activebackground=CGE_BLUE, activeforeground="white")
        tipo_menu.grid(row=3, column=1, sticky="ew", padx=(8, 0), pady=4)
        inner.columnconfigure(1, weight=1)
        self._val_sociedad, self._val_anio, self._val_trim = vars_

        # Carpeta salida
        tk.Label(left, text="CARPETA SALIDA", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        cf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        cf.pack(fill="x", pady=(0, 10))
        cinner = tk.Frame(cf, bg=CGE_CARD, padx=8, pady=8)
        cinner.pack(fill="x")
        self._val_carpeta = tk.StringVar(value=str(Path.home()))
        tk.Entry(cinner, textvariable=self._val_carpeta, font=FONT_SMALL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=2, width=20,
                 highlightbackground=CGE_BORDER, highlightthickness=1).pack(fill="x")
        tk.Button(cinner, text="Examinar…", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=3, cursor="hand2",
                  command=self._val_elegir_carpeta).pack(fill="x", pady=(4, 0))

        self._val_btn_run = tk.Button(
            left, text="Validar", font=("Segoe UI", 10, "bold"),
            bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
            padx=12, pady=8, cursor="hand2",
            command=self._val_on_run)
        self._val_btn_run.pack(fill="x", pady=(4, 0))
        self._val_btn_run.bind("<Return>", lambda e: self._val_on_run())

        # Panel derecho – log
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="ACTIVIDAD", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._val_clear_log).pack(side="right")
        self._val_stop_flag = False
        self._val_btn_detener = tk.Button(act_hdr, text="Detener", font=FONT_SMALL,
                  bg=CGE_RED, fg=CGE_WHITE, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._val_detener)
        # se muestra solo cuando hay una validación activa
        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._val_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word", height=8)
        self._val_log.pack(fill="both", expand=True)
        self._val_log.tag_config("ok",   foreground=CGE_GREEN)
        self._val_log.tag_config("err",  foreground=CGE_RED)
        self._val_log.tag_config("warn", foreground=CGE_YELLOW)
        self._val_log.tag_config("blue", foreground=CGE_BLUE)
        self._val_log.tag_config("muted", foreground=CGE_MUTED)
        self._val_log_write("Completa los parámetros y presiona 'Validar'.", "muted")

    def _val_log_write(self, msg, tag=None):
        def _do():
            self._val_log.configure(state="normal")
            self._val_log.insert("end", msg + "\n", tag or "")
            self._val_log.see("end")
            self._val_log.configure(state="disabled")
        self.after(0, _do)

    def _val_clear_log(self):
        self._val_log.configure(state="normal")
        self._val_log.delete("1.0", "end")
        self._val_log.configure(state="disabled")

    def _val_detener(self):
        self._val_stop_flag = True
        self._val_btn_detener.pack_forget()
        self._val_log_write(
            "\n⏹ Deteniendo... se completará el lote en curso y se generará "
            "el Excel con lo revisado hasta ahora.", "warn")

    def _val_elegir_carpeta(self):
        from tkinter import filedialog
        d = filedialog.askdirectory(initialdir=self._val_carpeta.get())
        if d:
            self._val_carpeta.set(d)

    def _val_on_run(self):
        soc  = self._val_sociedad.get().strip().upper()
        anio = self._val_anio.get().strip()
        trim = self._val_trim.get().strip()
        tipo = self._val_tipo.get().strip().upper() or "CONSO"
        if not soc or not anio or not trim:
            messagebox.showwarning("Aviso", "Completa Sociedad, Año y Trimestre.")
            return
        self._val_clear_log()
        self._val_stop_flag = False
        self._val_btn_detener.pack(side="right", padx=(0, 4))
        self._val_btn_run.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        self._val_log_write(f"Validando {soc} {tipo} {trim}-{anio}...", "blue")
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Validar Comparativos", f"{soc} {tipo} {trim}-{anio}",
            self._val_thread_run, soc, anio, trim, tipo)).start()

    def _val_thread_run(self, soc, anio, trim, tipo):
        try:
            import asyncio as _aio_v, os as _os_v, types as _types_v, builtins as _bi_v
            _os_v.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
            _os_v.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
            _os_v.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
            tmpdir  = self._get_mcp_tmpdir()
            mcp_mod = self._load_mcp_v2_mod(tmpdir)

            val_mod = _types_v.ModuleType("validar_v2")
            val_mod.__file__ = str(tmpdir / "validar_comparativos_v2.py")
            exec(compile(_VALIDAR_V2_SRC, str(tmpdir / "validar_comparativos_v2.py"), "exec"), val_mod.__dict__)
            val_mod._load_w = lambda: mcp_mod
            val_mod.w = mcp_mod

            carpeta  = self._val_carpeta.get()
            orig_dir = _os_v.getcwd()

            # Un único event loop para todo el thread — evita "bound to a different event loop"
            loop = _aio_v.new_event_loop()
            _aio_v.set_event_loop(loop)
            try:
                # El redirect de print() al panel se activa ANTES de buscar el
                # archivo: cuando no lo encuentra, resolver_spreadsheet imprime
                # el detalle util (que patron busco y que archivos "Base Notas"
                # SI existen para esa sociedad). Activandolo despues, como
                # estaba, ese diagnostico se perdia -- en un .exe --windowed no
                # hay consola donde caiga -- y el usuario solo veia
                # "No se encontro el archivo en Workiva." sin saber por que.
                _orig_print = _bi_v.print
                def _gui_print(*a, **kw):
                    msg = " ".join(str(x) for x in a)
                    tag = "err" if "ERROR" in msg else "ok" if ("OK" in msg or "Excel" in msg) else None
                    self._val_log_write(msg, tag)
                _bi_v.print = _gui_print
                try:
                    mcp_mod._wk._client = None
                    encontrado = loop.run_until_complete(
                        val_mod.resolver_spreadsheet(soc, anio, trim, tipo))
                    if not encontrado:
                        self._val_log_write("No se encontró el archivo en Workiva.", "err")
                        return
                    ss_id, etiqueta = encontrado
                    self._val_log_write(f"Archivo: {etiqueta}", "ok")

                    _os_v.chdir(carpeta)
                    mcp_mod._wk._client = None
                    code = loop.run_until_complete(val_mod.validar(
                        ss_id, etiqueta, should_stop=lambda: self._val_stop_flag))
                finally:
                    _bi_v.print = _orig_print
                    _os_v.chdir(orig_dir)
            finally:
                loop.close()

            # Mismo patrón de nombre que usa validar_comparativos_v2.py
            m = re.match(r"(E\d+)_(IND|CONSO)_(\d{2})[-_](\d{4})", etiqueta)
            if m:
                base = f"{m.group(1)}_{m.group(2)}_{m.group(3)}-{m.group(4)}"
            else:
                base = re.sub(r'[\\/:*?"<>|\s]+', "_", etiqueta)
            xlsx_path = os.path.join(carpeta, f"detalle_filas_{base}.xlsx")

            if code == 0:
                self._val_log_write("Validación completa: sin hallazgos.", "ok")
                self.after(0, lambda p=xlsx_path: self._abrir_si_confirma(
                    "Validación completa", "Sin hallazgos.\n\n¿Abrir el Excel generado?", p))
            elif code == 2:
                self._val_log_write("Validación completa: hay hallazgos (ver Excel).", "warn")
                self.after(0, lambda p=xlsx_path: self._abrir_si_confirma(
                    "Validación completa", "Hay hallazgos — revisa el Excel.\n\n¿Abrir el Excel generado?", p))
            else:
                self._val_log_write("Validación terminó con advertencias.", "warn")
        except Exception as e:
            self._reg_estado = "Con error"
            self._val_log_write(f"ERROR: {e}", "err")
        finally:
            self.after(0, self._avisar_fin)
            self.after(0, lambda: self._val_btn_run.configure(state="normal"))
            self.after(0, self._val_btn_detener.pack_forget)
            self.after(0, self._progress.stop)

    def _abrir_si_confirma(self, titulo, mensaje, ruta):
        # Restaurar la ventana si estaba minimizada, si no el popup queda invisible.
        # OJO: solo si estaba "iconic" — no pisar una ventana maximizada.
        try:
            if self.state() == "iconic":
                self.deiconify()
            self.lift()
        except Exception:
            pass
        if messagebox.askyesno(titulo, mensaje):
            try:
                os.startfile(ruta)
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo abrir:\n{ruta}\n\n{e}")

    # ── Módulo 7: Copiar Período ────────────────────────────────────────────

    def _build_view_copiar_periodo(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod7"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        tk.Label(left, text="PERÍODO DESTINO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        pf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        inner.pack(fill="x")

        tk.Label(inner, text="Mes", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=0, column=0, sticky="w", pady=4)
        self._cp_mes = tk.StringVar()
        e_mes = tk.Entry(inner, textvariable=self._cp_mes, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        e_mes.grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=4)

        tk.Label(inner, text="Año", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=1, column=0, sticky="w", pady=4)
        self._cp_anio = tk.StringVar()
        e_anio = tk.Entry(inner, textvariable=self._cp_anio, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        e_anio.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)
        inner.columnconfigure(1, weight=1)
        e_mes.bind("<Return>", lambda e: self._cp_actualizar_preview())
        e_anio.bind("<Return>", lambda e: self._cp_actualizar_preview())
        self._cp_mes.trace_add("write", lambda *a: self._cp_actualizar_preview())
        self._cp_anio.trace_add("write", lambda *a: self._cp_actualizar_preview())

        # Vista previa de la regla (mes normal -> mes anterior;
        # cierre trimestral 03/06/09/12 -> trimestre anterior)
        tk.Label(left, text="SE VA A CREAR A PARTIR DE", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        prev_box = tk.Frame(left, bg=CGE_CARD,
                            highlightbackground=CGE_BORDER, highlightthickness=1)
        prev_box.pack(fill="x", pady=(0, 10))
        self._cp_preview = tk.Label(
            prev_box, text="Completa mes y año.", font=FONT_SMALL,
            bg=CGE_CARD, fg=CGE_MUTED, justify="left", wraplength=200,
            padx=10, pady=8)
        self._cp_preview.pack(fill="x")
        # Si lo copiado no es el mes inmediatamente anterior, al final se
        # comparan los dos para avisar lo que cambio en el medio.
        self._cp_comparacion = None   # (nombre_origen, nombre_anterior) o None
        self._cp_cmp_nota = tk.Label(
            prev_box, text="", font=FONT_SMALL,
            bg=CGE_CARD, fg=CGE_MUTED, justify="left", wraplength=200,
            padx=10, pady=0)

        tk.Label(left, text="CARPETA DEL EXCEL DE CAMBIOS", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        cf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        cf.pack(fill="x", pady=(0, 10))
        cinner = tk.Frame(cf, bg=CGE_CARD, padx=8, pady=8)
        cinner.pack(fill="x")
        self._cp_carpeta = tk.StringVar(value=str(Path.home()))
        tk.Entry(cinner, textvariable=self._cp_carpeta, font=FONT_SMALL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=2, width=20,
                 highlightbackground=CGE_BORDER, highlightthickness=1).pack(fill="x")
        tk.Button(cinner, text="Examinar…", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=3, cursor="hand2",
                  command=self._cp_elegir_carpeta).pack(fill="x", pady=(4, 0))

        self._cp_btn_run = tk.Button(
            left, text="Crear período", font=("Segoe UI", 10, "bold"),
            bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
            padx=12, pady=8, cursor="hand2",
            command=self._cp_on_run)
        self._cp_btn_run.pack(fill="x", pady=(4, 0))
        self._cp_btn_comparar = tk.Button(
            left, text="Solo comparar (sin copiar)", font=FONT_SMALL,
            bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
            padx=12, pady=5, cursor="hand2",
            command=self._cp_on_comparar)
        self._cp_btn_comparar.pack(fill="x", pady=(6, 0))

        # Panel derecho – log
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="ACTIVIDAD", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._cp_clear_log).pack(side="right")
        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._cp_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word", height=8)
        self._cp_log.pack(fill="both", expand=True)
        self._cp_log.tag_config("ok",   foreground=CGE_GREEN)
        self._cp_log.tag_config("err",  foreground=CGE_RED)
        self._cp_log.tag_config("warn", foreground=CGE_YELLOW)
        self._cp_log.tag_config("blue", foreground=CGE_BLUE)
        self._cp_log.tag_config("muted", foreground=CGE_MUTED)
        self._cp_log_write(
            "Crea el período nuevo en 'Estados Financieros/{año}/{período}' "
            "copiando la carpeta del período anterior como base: meses "
            "normales copian el mes anterior que no sea cierre trimestral; "
            "los cierres trimestrales (03, 06, 09, 12) copian el trimestre "
            "anterior. Si la carpeta del año de destino no existe (por "
            "ejemplo al crear enero de un año nuevo), se crea sola. Los "
            "archivos copiados se renombran automáticamente cambiando el "
            "período en su nombre (ej. 07-2026 -> 08-2026); los que no "
            "tengan el período de origen en el nombre quedan sin tocar, "
            "para revisar a mano.\n\n"
            "Cuando lo copiado no es el mes inmediatamente anterior (ej. "
            "octubre se copia de agosto, saltando septiembre), al terminar se "
            "comparan todas las planillas de agosto con las de septiembre y se "
            "guarda un Excel con lo que cambió en estructura y formato (filas, "
            "hojas, fórmulas, formato, filas/columnas ocultas, celdas "
            "combinadas) y por lo tanto no llegó al período nuevo. Los valores "
            "no se comparan. 'Solo comparar' hace solo esa revisión, sin "
            "copiar nada.", "muted")

    def _cp_log_write(self, msg, tag=None):
        def _do():
            self._cp_log.configure(state="normal")
            self._cp_log.insert("end", msg + "\n", tag or "")
            self._cp_log.see("end")
            self._cp_log.configure(state="disabled")
        self.after(0, _do)

    def _cp_clear_log(self):
        self._cp_log.configure(state="normal")
        self._cp_log.delete("1.0", "end")
        self._cp_log.configure(state="disabled")

    def _cp_parse_periodo(self):
        """Devuelve (mes, año) si los campos son validos, o None (y limpia
        el preview) si no."""
        mes_raw  = self._cp_mes.get().strip()
        anio_raw = self._cp_anio.get().strip()
        if not mes_raw or not anio_raw:
            return None
        try:
            mes = int(mes_raw)
        except ValueError:
            return None
        if not (1 <= mes <= 12):
            return None
        if not re.fullmatch(r"\d{4}", anio_raw):
            return None
        return mes, int(anio_raw)

    def _cp_actualizar_preview(self):
        MESES_NOMBRE = {
            1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
            7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre",
            11: "Noviembre", 12: "Diciembre",
        }
        periodo = self._cp_parse_periodo()
        self._cp_comparacion = None
        self._cp_cmp_nota.pack_forget()
        if periodo is None:
            self._cp_preview.configure(text="Completa mes y año.", fg=CGE_MUTED)
            return
        mes, anio = periodo
        # OJO: esta regla debe quedar IDÉNTICA a periodo_origen() en
        # workiva_mcp_v2.py — es el motor el que decide de verdad qué se
        # copia; acá solo se muestra. Si las dos versiones se separan, la
        # vista previa miente sobre lo que va a pasar (ya ocurrió una vez:
        # octubre mostraba septiembre en vez de agosto).
        anio_origen = anio
        if mes in (3, 6, 9, 12):
            # Cierre trimestral: se copia el trimestre anterior.
            mes_origen = mes - 3
            if mes_origen < 1:
                mes_origen += 12
                anio_origen -= 1
        else:
            # Mes normal: el mes anterior que NO sea cierre trimestral
            # (un cierre tiene otra estructura y no sirve de base).
            mes_origen = mes
            while True:
                mes_origen -= 1
                if mes_origen < 1:
                    mes_origen += 12
                    anio_origen -= 1
                if mes_origen not in (3, 6, 9, 12):
                    break
        nombre_destino = f"{mes:02d} {MESES_NOMBRE[mes]} {anio}"
        nombre_origen  = f"{mes_origen:02d} {MESES_NOMBRE[mes_origen]} {anio_origen}"
        tipo = "trimestral (cierre)" if mes in (3, 6, 9, 12) else "mensual"
        self._cp_preview.configure(
            text=f"{nombre_origen}\n      ↓  (regla {tipo})\n{nombre_destino}",
            fg=CGE_TEXT)

        # Mes inmediatamente anterior (= mes_inmediatamente_anterior() del motor)
        mes_ant, anio_ant = (12, anio - 1) if mes == 1 else (mes - 1, anio)
        if (mes_ant, anio_ant) != (mes_origen, anio_origen):
            nombre_ant = f"{mes_ant:02d} {MESES_NOMBRE[mes_ant]} {anio_ant}"
            self._cp_comparacion = (nombre_origen, nombre_ant)
            self._cp_cmp_nota.configure(
                text=f"Al terminar se compara {nombre_origen} con {nombre_ant} "
                     f"(estructura y formato) y se guarda un Excel con los cambios.")
            self._cp_cmp_nota.pack(fill="x", pady=(0, 8))

    def _cp_elegir_carpeta(self):
        from tkinter import filedialog
        d = filedialog.askdirectory(initialdir=self._cp_carpeta.get())
        if d:
            self._cp_carpeta.set(d)

    def _cp_carpeta_valida(self):
        """La carpeta del Excel se revisa ANTES de empezar: la copia tarda
        ~1 hora y no se puede perder la comparacion del final por una
        carpeta que no existe."""
        carpeta = self._cp_carpeta.get().strip()
        if not carpeta or not os.path.isdir(carpeta):
            messagebox.showwarning(
                "Aviso", "La carpeta del Excel de cambios no existe.\n\n"
                         "Elige una con 'Examinar…'.")
            return None
        return carpeta

    def _cp_bloquear(self, bloquear):
        estado = "disabled" if bloquear else "normal"
        self._cp_btn_run.configure(state=estado)
        self._cp_btn_comparar.configure(state=estado)
        if bloquear:
            self._progress.configure(mode="indeterminate")
            self._progress.start(10)
        else:
            self._progress.stop()

    def _cp_on_run(self):
        periodo = self._cp_parse_periodo()
        if periodo is None:
            messagebox.showwarning("Aviso", "Completa Mes (01-12) y Año (ej: 2026) válidos.")
            return
        mes, anio = periodo
        self._cp_actualizar_preview()
        carpeta, aviso_cmp = None, ""
        if self._cp_comparacion:
            carpeta = self._cp_carpeta_valida()
            if carpeta is None:
                return
            origen, anterior = self._cp_comparacion
            aviso_cmp = (f"Después se compara {origen} con {anterior} (estructura y "
                         f"formato) y se guarda un Excel con los cambios en:\n{carpeta}\n\n")
        confirmado = messagebox.askyesno(
            "Confirmar creación de período",
            f"Esto va a CREAR el período nuevo dentro de Workiva "
            f"(Estados Financieros/{anio}), copiando la carpeta del período "
            f"anterior como base.\n\n"
            f"{self._cp_preview.cget('text').replace(chr(10), ' ')}\n\n"
            "La copia puede tardar bastante (puede ser ~1 hora o más según "
            "el tamaño del período) y NO se puede cancelar una vez iniciada "
            "en Workiva — cerrar esta app no la detiene.\n\n"
            "Al terminar, los archivos copiados se renombran automáticamente "
            "con el período nuevo (los que no calcen quedan sin tocar).\n\n"
            + aviso_cmp +
            "¿Confirmas que quieres continuar?",
            icon="warning",
        )
        if not confirmado:
            return
        self._cp_clear_log()
        self._cp_bloquear(True)
        self._cp_log_write(f"Iniciando creación del período {mes:02d}-{anio}...", "blue")
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Crear Periodo", f"Periodo {mes:02d}-{anio}",
            self._cp_thread_run, mes, anio, carpeta)).start()

    def _cp_on_comparar(self):
        periodo = self._cp_parse_periodo()
        if periodo is None:
            messagebox.showwarning("Aviso", "Completa Mes (01-12) y Año (ej: 2026) válidos.")
            return
        mes, anio = periodo
        self._cp_actualizar_preview()
        if not self._cp_comparacion:
            messagebox.showinfo(
                "Nada que comparar",
                f"El período {mes:02d}-{anio} se copia del mes inmediatamente "
                "anterior: no hay meses en el medio cuyos cambios se pierdan.")
            return
        carpeta = self._cp_carpeta_valida()
        if carpeta is None:
            return
        self._cp_clear_log()
        self._cp_bloquear(True)
        self._cp_log_write("Solo comparar: no se copia ni se modifica nada en Workiva.", "blue")
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Crear Periodo (solo comparar)", f"Periodo {mes:02d}-{anio}",
            self._cp_thread_comparar, mes, anio, carpeta)).start()

    def _cp_preparar_motor(self):
        import os as _os_cp
        _os_cp.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
        _os_cp.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
        _os_cp.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
        tmpdir = self._get_mcp_tmpdir()
        return self._load_mcp_v2_mod(tmpdir)

    def _cp_comparar(self, loop, mcp_mod, mes, anio, carpeta):
        """Compara lo que se copio con el mes inmediatamente anterior y guarda
        el Excel. Devuelve (ruta, resultado), o None si se copia el mes
        inmediatamente anterior (no hay nada en el medio que comparar)."""
        mes_o, anio_o = mcp_mod.periodo_origen(mes, anio)
        mes_a, anio_a = mcp_mod.mes_inmediatamente_anterior(mes, anio)
        if (mes_o, anio_o) == (mes_a, anio_a):
            return None
        res = loop.run_until_complete(mcp_mod.comparar_estructura_periodos(
            mes_o, anio_o, mes_a, anio_a, mes, anio, log=self._cp_log_write))
        ruta = exportar_cambios_estructura(res, carpeta, log=self._cp_log_write)
        self._cp_log_write(f"Excel de cambios: {ruta}", "ok")
        return ruta, res

    @staticmethod
    def _cp_resumen_comparacion(res):
        n_pl  = sum(1 for p in res["planillas"] if p["cambios"])
        n_err = sum(len(p["errores"]) for p in res["planillas"])
        n_sin = len(res["solo_en_ref"]) + len(res["sin_par_base"])
        txt = (f"Revisión {res['periodo_base']} vs {res['periodo_ref']}: "
               f"{res['total_cambios']} cambio(s) de estructura/formato en "
               f"{n_pl} planilla(s)")
        if n_sin:
            txt += f"; {n_sin} planilla(s) sin par en el otro período"
        if n_err:
            txt += f"; {n_err} hoja(s) no se pudieron leer"
        return txt + "."

    def _cp_thread_run(self, mes, anio, carpeta):
        try:
            import asyncio as _aio_cp
            mcp_mod = self._cp_preparar_motor()

            loop = _aio_cp.new_event_loop()
            _aio_cp.set_event_loop(loop)
            cmp, err_cmp = None, None
            try:
                mcp_mod._wk._client = None
                resultado = loop.run_until_complete(
                    mcp_mod.copiar_periodo(mes, anio, log=self._cp_log_write))
                self._cp_log_write("Listo — período creado.", "ok")
                if carpeta:
                    # El periodo ya quedo creado: si la comparacion falla se
                    # avisa, sin afectar la copia (se repite con 'Solo comparar').
                    try:
                        cmp = self._cp_comparar(loop, mcp_mod, mes, anio, carpeta)
                    except Exception as e:
                        err_cmp = str(e)
                        self._cp_log_write(f"No se pudo completar la comparación: {e}", "warn")
            finally:
                loop.close()
            n_renom  = len(resultado.get("renombrados", []))
            n_srenom = len(resultado.get("sin_calzar", []))
            n_conn   = len(resultado.get("conexiones_actualizadas", []))
            n_sconn  = len(resultado.get("conexiones_sin_calzar", []))
            msg = (f"El período se creó correctamente en Workiva "
                   f"(Estados Financieros/{anio}).\n\n"
                   f"Archivos renombrados: {n_renom}"
                   + (f" ({n_srenom} sin tocar, revisar manualmente)" if n_srenom else "")
                   + f"\nConexiones actualizadas: {n_conn}"
                   + (f" ({n_sconn} sin actualizar, revisar manualmente)" if n_sconn else ""))
            if cmp:
                ruta, res = cmp
                msg += ("\n\n" + self._cp_resumen_comparacion(res)
                        + "\n\n¿Abrir el Excel con los cambios?")
                self.after(0, lambda m=msg, p=ruta: self._abrir_si_confirma("Período creado", m, p))
            else:
                if err_cmp:
                    msg += (f"\n\nLa comparación de estructura no se pudo completar:\n{err_cmp}"
                            "\n\nSe puede repetir con 'Solo comparar (sin copiar)'.")
                self.after(0, lambda m=msg: messagebox.showinfo("Período creado", m))
        except Exception as e:
            self._reg_estado = "Con error"
            es_negocio = type(e).__name__ == "CopiaPeriodoError"
            self._cp_log_write(f"{'ERROR' if not es_negocio else 'No se copió'}: {e}", "err")
            if not es_negocio:
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
        finally:
            self.after(0, self._avisar_fin)
            self.after(0, lambda: self._cp_bloquear(False))

    def _cp_thread_comparar(self, mes, anio, carpeta):
        try:
            import asyncio as _aio_cp
            mcp_mod = self._cp_preparar_motor()

            loop = _aio_cp.new_event_loop()
            _aio_cp.set_event_loop(loop)
            try:
                mcp_mod._wk._client = None
                cmp = self._cp_comparar(loop, mcp_mod, mes, anio, carpeta)
            finally:
                loop.close()
            if cmp:
                ruta, res = cmp
                self.after(0, lambda m=self._cp_resumen_comparacion(res), p=ruta:
                           self._abrir_si_confirma(
                               "Comparación lista", m + "\n\n¿Abrir el Excel con los cambios?", p))
        except Exception as e:
            self._reg_estado = "Con error"
            es_negocio = type(e).__name__ == "CopiaPeriodoError"
            self._cp_log_write(f"{'ERROR' if not es_negocio else 'No se pudo comparar'}: {e}", "err")
            if not es_negocio:
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
        finally:
            self.after(0, self._avisar_fin)
            self.after(0, lambda: self._cp_bloquear(False))


    # ── Módulo 8: Publicar Linking ──────────────────────────────────────────

    def _build_view_publicar_linking(self):
        frame = tk.Frame(self._content, bg=CGE_LIGHT)
        self._views["mod8"] = frame

        body = tk.Frame(frame, bg=CGE_LIGHT)
        body.pack(fill="both", expand=True)

        # Panel izquierdo
        left = tk.Frame(body, bg=CGE_LIGHT, width=230)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        tk.Label(left, text="PERÍODO", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(anchor="w", pady=(6, 2))
        pf = tk.Frame(left, bg=CGE_CARD,
                      highlightbackground=CGE_BORDER, highlightthickness=1)
        pf.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(pf, bg=CGE_CARD, padx=12, pady=10)
        inner.pack(fill="x")

        tk.Label(inner, text="Mes", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=0, column=0, sticky="w", pady=4)
        self._pl_mes = tk.StringVar()
        e_mes = tk.Entry(inner, textvariable=self._pl_mes, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        e_mes.grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=4)

        tk.Label(inner, text="Año", font=FONT_SMALL,
                 bg=CGE_CARD, fg=CGE_MUTED).grid(row=1, column=0, sticky="w", pady=4)
        self._pl_anio = tk.StringVar()
        e_anio = tk.Entry(inner, textvariable=self._pl_anio, font=FONT_LABEL,
                 bg=CGE_LIGHT, fg=CGE_TEXT, relief="flat", bd=4, width=12,
                 highlightbackground=CGE_BORDER, highlightthickness=1)
        e_anio.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)
        inner.columnconfigure(1, weight=1)
        e_mes.bind("<Return>", lambda e: self._pl_on_run())
        e_anio.bind("<Return>", lambda e: self._pl_on_run())

        self._pl_btn_run = tk.Button(
            left, text="Publicar Linking", font=("Segoe UI", 10, "bold"),
            bg=CGE_BLUE, fg=CGE_WHITE, relief="flat", bd=0,
            padx=12, pady=8, cursor="hand2",
            command=self._pl_on_run)
        self._pl_btn_run.pack(fill="x", pady=(4, 0))

        # Panel derecho – log
        right = tk.Frame(body, bg=CGE_LIGHT)
        right.pack(side="left", fill="both", expand=True)

        act_hdr = tk.Frame(right, bg=CGE_LIGHT)
        act_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(act_hdr, text="ACTIVIDAD", font=("Segoe UI", 8, "bold"),
                 bg=CGE_LIGHT, fg=CGE_MUTED).pack(side="left")
        tk.Button(act_hdr, text="Limpiar", font=FONT_SMALL,
                  bg=CGE_BORDER, fg=CGE_TEXT, relief="flat", bd=0,
                  padx=8, pady=2, cursor="hand2",
                  command=self._pl_clear_log).pack(side="right")
        log_box = tk.Frame(right, bg=CGE_CARD,
                           highlightbackground=CGE_BORDER, highlightthickness=1)
        log_box.pack(fill="both", expand=True)
        self._pl_log = scrolledtext.ScrolledText(
            log_box, font=FONT_MONO, bg=CGE_CARD, fg=CGE_TEXT,
            relief="flat", bd=8, state="disabled", wrap="word", height=8)
        self._pl_log.pack(fill="both", expand=True)
        self._pl_log.tag_config("ok",   foreground=CGE_GREEN)
        self._pl_log.tag_config("err",  foreground=CGE_RED)
        self._pl_log.tag_config("warn", foreground=CGE_YELLOW)
        self._pl_log.tag_config("blue", foreground=CGE_BLUE)
        self._pl_log.tag_config("muted", foreground=CGE_MUTED)
        self._pl_log_write(
            "Publica TODOS los links (no solo los propios) de TODOS "
            "los archivos dentro de 'Estados Financieros/{año}/{período}', "
            "incluyendo los que estén en subcarpetas. Publicar hace que "
            "cada link fuente mande su valor a sus destinos. No crea ni "
            "copia nada — el período debe existir de antemano.", "muted")

    def _pl_log_write(self, msg, tag=None):
        def _do():
            self._pl_log.configure(state="normal")
            self._pl_log.insert("end", msg + "\n", tag or "")
            self._pl_log.see("end")
            self._pl_log.configure(state="disabled")
        self.after(0, _do)

    def _pl_clear_log(self):
        self._pl_log.configure(state="normal")
        self._pl_log.delete("1.0", "end")
        self._pl_log.configure(state="disabled")

    def _pl_on_run(self):
        mes_raw  = self._pl_mes.get().strip()
        anio_raw = self._pl_anio.get().strip()
        try:
            mes = int(mes_raw)
        except ValueError:
            mes = 0
        if not (1 <= mes <= 12) or not re.fullmatch(r"\d{4}", anio_raw):
            messagebox.showwarning("Aviso", "Completa Mes (01-12) y Año (ej: 2026) válidos.")
            return
        anio = int(anio_raw)
        confirmado = messagebox.askyesno(
            "Confirmar publicación de linking",
            f"Esto va a PUBLICAR todos los links de todos los "
            f"documentos dentro de:\n\n"
            f"Estados Financieros/{anio}/{mes:02d} ...\n"
            f"(incluyendo los que estén en subcarpetas)\n\n"
            "Esto afecta TODOS los links del archivo (no solo los tuyos) "
            "y puede tardar varios minutos según cuántos documentos haya "
            "en la carpeta.\n\n"
            "¿Confirmas que quieres continuar?",
            icon="warning",
        )
        if not confirmado:
            return
        self._pl_clear_log()
        self._pl_btn_run.configure(state="disabled")
        self._progress.configure(mode="indeterminate")
        self._progress.start(10)
        self._pl_log_write(f"Publicando linking para {mes:02d}-{anio}...", "blue")
        threading.Thread(target=self._registrar, daemon=True, args=(
            "Publicar Linking", f"Periodo {mes:02d}-{anio}",
            self._pl_thread_run, mes, anio)).start()

    def _pl_thread_run(self, mes, anio):
        try:
            import asyncio as _aio_pl, os as _os_pl
            _os_pl.environ["WORKIVA_CLIENT_ID"]     = CLIENT_ID
            _os_pl.environ["WORKIVA_CLIENT_SECRET"] = CLIENT_SECRET
            _os_pl.environ["WORKIVA_WORKSPACE_ID"]  = WORKSPACE_ID
            tmpdir  = self._get_mcp_tmpdir()
            mcp_mod = self._load_mcp_v2_mod(tmpdir)

            loop = _aio_pl.new_event_loop()
            _aio_pl.set_event_loop(loop)
            try:
                mcp_mod._wk._client = None
                resultado = loop.run_until_complete(
                    mcp_mod.publicar_linking_periodo(mes, anio, log=self._pl_log_write))
            finally:
                loop.close()
            n_ok  = len(resultado.get("publicados", []))
            n_err = len(resultado.get("sin_publicar", []))
            n_om  = len(resultado.get("omitidos", []))
            self._pl_log_write("Listo — publicación de linking completada.", "ok")
            self.after(0, lambda: messagebox.showinfo(
                "Linking publicado",
                f"Publicados: {n_ok}\n"
                + (f"Con error: {n_err} (revisar en el log)\n" if n_err else "")
                + f"Omitidos (sin links que publicar): {n_om}"))
        except Exception as e:
            self._reg_estado = "Con error"
            es_negocio = type(e).__name__ == "CopiaPeriodoError"
            self._pl_log_write(f"{'ERROR' if not es_negocio else 'No se publicó'}: {e}", "err")
            if not es_negocio:
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
        finally:
            self.after(0, self._avisar_fin)
            self.after(0, lambda: self._pl_btn_run.configure(state="normal"))
            self.after(0, self._progress.stop)


    # ── INTEGRACIÓN XBRL (xbrl) ──────────────────────────────────────────────
    # El modulo vive en xbrl_app.py (el mismo de Integracion XBRL.exe). Aqui
    # solo se pone su vista; el llenado y la fusion corren como procesos
    # aparte: este mismo .exe llamado con --tarea (ver el final del archivo).

    def _build_view_xbrl(self):
        self._views["xbrl"] = tk.Frame(self._content, bg=CGE_LIGHT)
        self._xbrl_armada = False

    def _arma_xbrl(self):
        if self._xbrl_armada:
            return
        self._xbrl_armada = True
        frame = self._views["xbrl"]
        try:
            import xbrl_app, xbrl_workiva
            # Workiva se consulta con las credenciales de ESTE Auditor (las de
            # arriba del archivo), no con las que trae escritas xbrl_workiva.py:
            # cada compilacion usa solo las de su auditor.
            xbrl_workiva.CLIENT_ID     = CLIENT_ID
            xbrl_workiva.CLIENT_SECRET = CLIENT_SECRET
            xbrl_app.VistaXBRL(frame, registrar=lambda detalle, resultado:
                               _registrar_uso("Integración XBRL", detalle, resultado, "")
                               ).pack(fill="both", expand=True)
        except Exception as e:
            import traceback
            tk.Label(frame, text="No se pudo abrir Integración XBRL",
                     font=FONT_BOLD, bg=CGE_LIGHT, fg=CGE_RED).pack(anchor="w")
            tk.Label(frame, text=f"{type(e).__name__}: {e}", font=FONT_SMALL,
                     bg=CGE_LIGHT, fg=CGE_TEXT, justify="left",
                     wraplength=700).pack(anchor="w", pady=(4, 8))
            log = scrolledtext.ScrolledText(frame, font=FONT_MONO, height=12,
                                            bg=CGE_CARD, fg=CGE_MUTED, relief="flat")
            log.insert("end", traceback.format_exc())
            log.configure(state="disabled")
            log.pack(fill="both", expand=True)


if __name__ == "__main__":
    # Integración XBRL corre el llenado y la fusion como procesos aparte:
    # este mismo programa llamado con --tarea, sin abrir la ventana.
    if len(sys.argv) > 2 and sys.argv[1] == "--tarea":
        import xbrl_app
        sys.exit(xbrl_app.corre_tarea(sys.argv[2], sys.argv[3:]))
    app = App()
    app.mainloop()

"""
Bot Certificaciones Médicas SOAT — v2.1
Generación masiva de certificados médicos con Flask.

Varios procesos a la vez (uno por empresa). El avance vive en la memoria de UN solo
proceso de gunicorn y se respalda en downloads/<id>/proceso.json (sin contraseñas).
"""

import os, csv, time, threading, zipfile, logging, json, shutil, re, base64, hashlib, secrets, uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path
from io import BytesIO
from concurrent.futures import ThreadPoolExecutor, as_completed
from functools import wraps

import boto3, urllib3
from botocore.client import Config
from cryptography.fernet import Fernet, InvalidToken
from flask import Flask, render_template, request, jsonify, send_file, session, redirect, url_for, g, has_request_context
from werkzeug.exceptions import HTTPException

import logjson

try:
    import requests as req_lib
    REQUESTS_OK = True
except ImportError:
    REQUESTS_OK = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False

# ReportLab para PDF directo
try:
    from reportlab.lib.pagesizes import LETTER
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

VERSION = "2.1"
CO = timezone(timedelta(hours=-5))   # hora de Colombia

def ahora_co():
    return datetime.now(CO)

# ── Variables CM_* desde .env (uso en un equipo local) ───────
def _cargar_dotenv():
    """Lector .env mínimo: solo variables CM_*, sin pisar las del sistema."""
    p = Path(__file__).parent / ".env"
    try:
        for linea in p.read_text(encoding="utf-8").splitlines():
            linea = linea.strip()
            if not linea or linea.startswith("#") or "=" not in linea:
                continue
            k, val = linea.split("=", 1)
            k = k.strip()
            if k.startswith("CM_") and k not in os.environ:
                os.environ[k] = val.strip().strip('"').strip("'")
    except OSError:
        pass

_cargar_dotenv()
logjson.configurar()
logjson.instalar_ganchos()
L = logging.getLogger("app")

def log(msg, lvl="info", P=None, **extra):
    """P: línea para la pantalla de ese proceso. Sin P: registro técnico."""
    if P is not None:
        with LK:
            P["logs"].append({"ts": ahora_co().strftime("%H:%M:%S"), "msg": msg, "level": lvl})
        return
    getattr(L, {"warn": "warning", "error": "error"}.get(lvl, "info"))(msg, extra=extra)

def _entero_env(nombre, defecto, minimo, maximo):
    crudo = os.environ.get(nombre, "").strip()
    if not crudo:
        return defecto
    try:
        n = int(crudo)
        if minimo <= n <= maximo:
            return n
    except ValueError:
        pass
    logjson.aviso_config(f"{nombre} no es válida; se usa {defecto}", f"Pon un número entre {minimo} y {maximo}.")
    return defecto

MAX_PROCESOS     = _entero_env("CM_MAX_PROCESOS", 4, 1, 8)       # procesos a la vez, entre todos los usuarios
CASOS_A_LA_VEZ   = 3                                             # consultas simultáneas por proceso
RETENCION_DIAS   = _entero_env("CM_DIAS_RETENCION", 3, 1, 30)    # limpieza automática
VERIFICAR_SSL    = os.environ.get("CM_VERIFICAR_SSL", "0").strip() == "1"
if not VERIFICAR_SSL:
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    logjson.aviso_config("No se verifica el certificado de seguridad de Esculapio",
                         "Pon CM_VERIFICAR_SSL=1 y prueba el ingreso. Si falla, bórrala y avisa a Esculapio.")

# ─────────────────────────────────────────────────────────────
# APIs Esculapio
# ─────────────────────────────────────────────────────────────
API_SERVIDORES = "https://appsintranet.esculapiosis.com/ApiCampbell/api/Usuarios/obtener-servidores"
API_EMPRESAS   = "https://appsintranet.esculapiosis.com/ApiCampbell/api/Usuarios/obtener-empresas"
API_BASE       = "https://appsintranet.esculapiosis.com/ApiCampbell/api/Reportes/obtener-certificacionmedica"

_cache_servidores = None
_cache_servidores_ts = 0
ultimo_error_servidores = None   # None | falta_key | key_rechazada | red | otro

def _api_key():
    """Prioridad: variable CM_API_KEY > .env (CM_API_KEY) > api_key.txt"""
    k = os.environ.get("CM_API_KEY", "").strip()
    if not k:
        try:
            k = (Path(__file__).parent / "api_key.txt").read_text(encoding="utf-8").strip()
        except OSError:
            k = ""
    logjson.registrar_secreto(k)
    return k

def _cabeceras_api():
    k = _api_key()
    return {"X-Api-Key": k} if k else {}

def _aviso_esculapio(msg, e=None, status=None, hint=""):
    # Nunca se registra la dirección consultada: Esculapio recibe la contraseña dentro de ella.
    L.warning(msg, extra={"integration": "esculapio", "upstreamStatus": status,
                          "cause": type(e).__name__ if e else f"HTTP {status}", "hint": hint})

_HINT_RED = "Esculapio no responde o no hay red. Prueba de nuevo en unos minutos."

def _get_servidores_api(forzar=False):
    """Lista de servidores. Solo requiere X-Api-Key (sin token)."""
    global _cache_servidores, _cache_servidores_ts, ultimo_error_servidores
    if not forzar and _cache_servidores and (time.time() - _cache_servidores_ts) < 300:
        return _cache_servidores
    try:
        resp = req_lib.get(API_SERVIDORES, headers=_cabeceras_api(), timeout=10, verify=VERIFICAR_SSL)
        if resp.status_code in (401, 403):
            ultimo_error_servidores = "key_rechazada" if _api_key() else "falta_key"
            _aviso_esculapio("Esculapio no entregó la lista de servidores", status=resp.status_code,
                             hint="Revisa la variable CM_API_KEY en Railway.")
            return _cache_servidores or []
        resp.raise_for_status()
        data = resp.json()
        _cache_servidores    = data if isinstance(data, list) else []
        _cache_servidores_ts = time.time()
        ultimo_error_servidores = None
        return _cache_servidores
    except req_lib.exceptions.RequestException as e:
        ultimo_error_servidores = "red"
        _aviso_esculapio("Error consultando la lista de servidores", e, hint=_HINT_RED)
    except Exception as e:
        ultimo_error_servidores = "otro"
        _aviso_esculapio("Respuesta inesperada en la lista de servidores", e)
    return _cache_servidores or []

def _buscar_servidor(nombre):
    s = next((s for s in _get_servidores_api() if s.get("Descripcion", "").strip() == nombre), None)
    return (s.get("Ip_Conexion", ""), str(s.get("Puerto", "3306"))) if s else None

def _validar_en_esculapio(ip, puerto, usuario, password):
    """Devuelve ('ok', empresas) | ('credenciales', []) | ('red', [])."""
    try:
        resp = req_lib.get(API_EMPRESAS, params={
            "IpConexion": ip, "BdConexion": "bd", "PortConexion": puerto,
            "Usuario": usuario, "PasswordUsu": password,
        }, headers=_cabeceras_api(), timeout=15, verify=VERIFICAR_SSL)
        if resp.status_code != 200:
            _aviso_esculapio("Esculapio no aceptó el ingreso", status=resp.status_code,
                             hint="Usuario o contraseña errados, o CM_API_KEY vencida si le pasa a todos.")
            return "credenciales", []
        data = resp.json()
    except req_lib.exceptions.ConnectionError as e:
        _aviso_esculapio("No se pudo validar el ingreso", e, hint=_HINT_RED)
        return "red", []
    except req_lib.exceptions.Timeout as e:
        _aviso_esculapio("No se pudo validar el ingreso", e, hint=_HINT_RED)
        return "red", []
    except Exception as e:
        _aviso_esculapio("Respuesta inesperada al validar el ingreso", e)
        return "red", []
    empresas = [{"cod": str(x.get("Empresa", "")).strip(), "nombre": str(x.get("Nombre_Empresa") or ""),
                 "sede": str(x.get("NombreComercial") or "")}
                for x in (data if isinstance(data, list) else []) if isinstance(x, dict) and x.get("Empresa")]
    return ("ok", empresas) if empresas else ("credenciales", [])

# ─────────────────────────────────────────────────────────────
# FLASK APP
# ─────────────────────────────────────────────────────────────
app = Flask(__name__)
_clave = os.environ.get("SECRET_KEY", "").strip()
if len(_clave) < 32:
    logjson.aviso_config("Falta SECRET_KEY o es muy corta: se usa una temporal",
                         "Crea SECRET_KEY en Railway con 32 caracteres o más. Sin ella, cada reinicio cierra las sesiones.")
    _clave = secrets.token_hex(32)
app.secret_key = _clave
_caja = Fernet(base64.urlsafe_b64encode(hashlib.sha256(b"credenciales|" + _clave.encode()).digest()))
SESION_HORAS = 8
EN_RAILWAY = os.environ.get("RAILWAY_ENVIRONMENT") is not None
app.permanent_session_lifetime        = timedelta(hours=SESION_HORAS)
app.config["SESSION_COOKIE_NAME"]     = "cm_sesion"   # nombre nuevo: descarta las cookies de la v2.0
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"]   = EN_RAILWAY    # solo cuando hay HTTPS real
app.config["MAX_CONTENT_LENGTH"]      = 20 * 1024 * 1024

@app.before_request
def antes():
    g.t0 = time.time()
    rid = request.headers.get("X-Request-Id") or request.headers.get("X-Railway-Request-Id") or ""
    g.rid = rid if re.fullmatch(r"[\w-]{6,64}", rid) else uuid.uuid4().hex[:12]
    if request.headers.get("X-Forwarded-Proto", "") == "http":
        return redirect(request.url.replace("http://", "https://", 1), code=301)

def _campos_peticion():
    if not has_request_context():
        return {}
    return {"requestId": g.get("rid"), "method": request.method, "path": request.path, "user": session.get("usuario")}

logjson.agregar_proveedor(_campos_peticion)

_RUTAS_CALLADAS = ("/static/", "/api/estado", "/api/procesos")

@app.after_request
def despues(resp):
    resp.headers["X-Request-Id"] = g.get("rid", "")
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["X-Frame-Options"] = "DENY"
    if not request.path.startswith("/static/"):
        resp.headers["Cache-Control"] = "no-store"
    if resp.status_code < 400 and request.path.startswith(_RUTAS_CALLADAS):
        return resp
    if resp.status_code < 500:   # los 5xx ya quedan registrados con su causa
        L.log(logging.WARNING if resp.status_code >= 400 else logging.INFO, f"{request.method} {request.path} {resp.status_code}",
              extra={"status": resp.status_code, "ms": int((time.time() - g.get("t0", time.time())) * 1000)})
    return resp

def error_5xx(mensaje, status, cause, hint, e=None, **extra):
    """Registra un 5xx con su causa real y devuelve un mensaje útil con referencia."""
    L.error(f"{request.method} {request.path} {status}: {mensaje}", exc_info=e,
            extra={"status": status, "cause": cause, "hint": hint, **extra})
    return jsonify({"error": f"{mensaje} Referencia: {g.get('rid')}"}), status

@app.errorhandler(Exception)
def error_general(e):
    if isinstance(e, HTTPException):
        if e.code == 413:
            return jsonify({"error": "El archivo es demasiado grande."}), 413
        if request.path.startswith("/api/"):
            return jsonify({"error": "Solicitud no válida."}), e.code
        return e
    r = error_5xx("No se pudo completar la acción. Intenta de nuevo.", 500, logjson.causa_real(e),
                  "Revisa 'cause' y 'stack'.", e)
    if request.path.startswith("/api/"):
        return r
    return (f"<meta charset='utf-8'><p style='font:16px Arial;text-align:center;margin-top:20vh'>"
            f"No se pudo abrir la página. Intenta de nuevo.<br>Referencia: {g.get('rid')}</p>"), 500

# ── Credenciales: viajan cifradas en la cookie; nunca en claro ni en disco ──
def _guardar_credenciales(password, ip, puerto):
    session["c"] = _caja.encrypt(json.dumps([password, ip, puerto]).encode()).decode()

def _leer_credenciales():
    try:
        return json.loads(_caja.decrypt(session.get("c", "").encode(), ttl=SESION_HORAS * 3600))
    except (InvalidToken, ValueError):
        return None

def mi_uid():
    return f"{session.get('usuario', '')}@{session.get('servidor', '')}"

_empresas_cache = {}   # uid -> (hora, empresas) de credenciales ya validadas

def mis_empresas():
    hora, lista = _empresas_cache.get(mi_uid(), (0, []))
    if lista and time.time() - hora < 1800:
        return lista
    cred = _leer_credenciales()
    if cred:
        estado, nuevas = _validar_en_esculapio(cred[1], cred[2], session["usuario"], cred[0])
        if estado == "ok":
            _empresas_cache[mi_uid()] = (time.time(), nuevas)
            return nuevas
    return lista

def nombre_empresa(e):
    return f"{e['cod']} — {e['nombre']}" + (f" {e['sede']}" if e.get("sede") else "")

# ── Backblaze B2 ──────────────────────────────────────────
B2_KEY_ID     = os.environ.get("B2_KEY_ID", "").strip()
B2_APP_KEY    = os.environ.get("B2_APP_KEY", "").strip()
B2_BUCKET     = os.environ.get("B2_BUCKET", "esculapio-zips").strip()
B2_ENDPOINT   = os.environ.get("B2_ENDPOINT", "https://s3.us-east-005.backblazeb2.com").strip()
B2_URL_EXPIRY = 3600
B2_CARPETA    = "certificaciones-medicas/"   # solo se limpia lo que esté aquí
B2_OK         = bool(B2_KEY_ID and B2_APP_KEY)
if not B2_OK:
    logjson.aviso_config("Backblaze B2 sin configurar: los ZIP se descargan desde la aplicación",
                         "Opcional. Configura B2_KEY_ID y B2_APP_KEY.")

def _b2():
    return boto3.client("s3", endpoint_url=B2_ENDPOINT, aws_access_key_id=B2_KEY_ID, aws_secret_access_key=B2_APP_KEY,
                        config=Config(signature_version="s3v4", connect_timeout=10, retries={"max_attempts": 2}))

def _aviso_b2(msg, e):
    c = logjson.causa_real(e)
    L.warning(msg, extra={"integration": "backblaze", "cause": c, "hint":
              "B2_APP_KEY no corresponde a B2_KEY_ID. Crea una clave nueva en Backblaze y cambia las dos variables."
              if "SignatureDoesNotMatch" in c or "InvalidAccessKeyId" in c else
              "Revisa los permisos de la clave (leer, listar, escribir y borrar) y B2_BUCKET."})

def b2_subir(zip_path, clave):
    if not B2_OK:
        return False
    try:
        _b2().upload_file(str(zip_path), B2_BUCKET, clave)
        return True
    except Exception as e:
        _aviso_b2("No se pudo copiar el ZIP a Backblaze; se descarga desde la aplicación", e)
        return False

def b2_borrar(prefijo, antes_de=None):
    """Borra todas las versiones: en B2, borrar sin versión solo oculta el archivo."""
    if not B2_OK or not prefijo.startswith(B2_CARPETA):
        return
    try:
        s3 = _b2()
        n = 0
        for pag in s3.get_paginator("list_object_versions").paginate(Bucket=B2_BUCKET, Prefix=prefijo):
            for o in pag.get("Versions", []) + pag.get("DeleteMarkers", []):
                if antes_de is None or o["LastModified"] < antes_de:
                    s3.delete_object(Bucket=B2_BUCKET, Key=o["Key"], VersionId=o["VersionId"])
                    n += 1
        if n:
            L.info(f"Backblaze: {n} archivo(s) borrados")
    except Exception as e:
        _aviso_b2("No se pudo limpiar Backblaze", e)

# ── Límite de intentos ───────────────────────────────────────
_login_intentos = {}
_LOGIN_MAX = 5; _LOGIN_VENTANA = 600; _LOGIN_BLOQUEO = 900

def ip_cliente():
    return (request.headers.get("X-Real-IP") or request.headers.get("X-Forwarded-For", "").split(",")[0]
            or request.remote_addr or "").strip()

def _check_rate(ip):
    ahora = time.time()
    d = _login_intentos.get(ip, {})
    if d.get("bloqueado_hasta", 0) > ahora:
        r = int(d["bloqueado_hasta"] - ahora)
        return False, f"Demasiados intentos. Espera {r//60} min {r%60} s."
    if ahora - d.get("primer_intento", 0) > _LOGIN_VENTANA:
        _login_intentos.pop(ip, None)
    return True, ""

def _fail(ip):
    ahora = time.time()
    d = _login_intentos.get(ip, {})
    if not d or ahora - d.get("primer_intento", 0) > _LOGIN_VENTANA:
        d = {"intentos": 0, "primer_intento": ahora}
    d["intentos"] += 1
    if d["intentos"] >= _LOGIN_MAX:
        d["bloqueado_hasta"] = ahora + _LOGIN_BLOQUEO
    _login_intentos[ip] = d

def _ok(ip): _login_intentos.pop(ip, None)

def login_requerido(f):
    @wraps(f)
    def dec(*a, **kw):
        if not session.get("autenticado") or _leer_credenciales() is None:
            session.clear()
            if request.is_json or request.path.startswith("/api/"):
                return jsonify({"error": "Tu sesión venció. Ingresa de nuevo.", "login_required": True}), 401
            return redirect(url_for("login_page"))
        return f(*a, **kw)
    return dec

BASE_DIR = Path(__file__).parent
FONTS_DIR = BASE_DIR / "fonts"
DOWNLOAD_DIR = BASE_DIR / "downloads"
try:
    FONTS_DIR.mkdir(exist_ok=True)
    DOWNLOAD_DIR.mkdir(exist_ok=True)
    (DOWNLOAD_DIR / ".prueba").write_text("ok"); (DOWNLOAD_DIR / ".prueba").unlink()
except OSError as e:
    logjson.fallo_arranque("no se puede escribir en la carpeta downloads", "Revisa los permisos o el espacio del disco.", e)

# Descargar fuentes (opcional, para ReportLab)
def _descargar_fuentes():
    import urllib.request
    fuentes = {
        "Carlito-Regular.ttf": "https://github.com/googlefonts/carlito/raw/main/fonts/ttf/Carlito-Regular.ttf",
        "Carlito-Bold.ttf":    "https://github.com/googlefonts/carlito/raw/main/fonts/ttf/Carlito-Bold.ttf",
        "Caladea-Regular.ttf": "https://github.com/huertatipografica/Caladea/raw/master/fonts/ttf/Caladea-Regular.ttf",
        "Caladea-Bold.ttf":    "https://github.com/huertatipografica/Caladea/raw/master/fonts/ttf/Caladea-Bold.ttf",
    }
    headers = {"User-Agent": "Mozilla/5.0"}
    for nombre, url in fuentes.items():
        dest = FONTS_DIR / nombre
        if dest.exists() and dest.stat().st_size > 10000:
            continue
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=20) as r:
                dest.write_bytes(r.read())
        except Exception:
            pass

if REPORTLAB_OK:
    try:
        _descargar_fuentes()
    except:
        pass


# ─────────────────────────────────────────────────────────────
# PROCESOS (varios a la vez, uno por empresa)
# ─────────────────────────────────────────────────────────────
PROCESOS = {}              # id -> proceso
LK = threading.RLock()     # protege PROCESOS y el contenido de cada proceso
ACTIVOS = ("en_curso", "deteniendo")
_GUARDAR = ("id", "uid", "servidor", "empresa", "empresa_nombre", "casos", "res", "estado",
            "creado", "tocado", "segundos", "zip", "b2", "error")

def _dir(P):
    return DOWNLOAD_DIR / P["id"]

def _conteo(P):
    ok = sum(1 for r in P["res"].values() if r["ok"])
    return {"total": len(P["casos"]), "ok": ok, "err": len(P["res"]) - ok}

def guardar_proceso(P):
    try:
        with P["_disco"]:
            with LK:
                texto = json.dumps({k: P[k] for k in _GUARDAR}, ensure_ascii=False)
            tmp = _dir(P) / "proceso.tmp"
            tmp.write_text(texto, encoding="utf-8")
            os.replace(tmp, _dir(P) / "proceso.json")
    except OSError as e:
        L.warning("No se pudo guardar el avance", extra={"cause": logjson.causa_real(e), "proceso": P["id"]})

def _en_memoria(P):
    P.update(logs=[], inicio=None, _disco=threading.Lock())
    return P

def _solo_nombre(s):
    """Nombre de archivo seguro: sin barras ni nada que salga de la carpeta."""
    return re.sub(r"[^\w.\- ]", "_", s).strip(" .")[:80] or "sin_numero"

def preparar_casos(crudos):
    """Limpia la lista, quita filas idénticas y da a cada caso un nombre de PDF único."""
    vistos, nombres, casos = set(), set(), []
    for c in crudos:
        if isinstance(c, dict):
            nc, nf = str(c.get("NoCuenta") or "").strip(), str(c.get("NoFactura") or "").strip()
        else:
            nc, nf = str(c).strip(), ""
        if nf == "None":
            nf = ""
        if not nc or (nc, nf) in vistos:
            continue
        vistos.add((nc, nf))
        base = nombre = _solo_nombre(nf or nc)
        n = 2
        while nombre.lower() in nombres:
            nombre = f"{base}_{n}"; n += 1
        nombres.add(nombre.lower())
        casos.append({"c": nc, "f": nf, "pdf": f"CM_{nombre}.pdf"})
    return casos

def motivo_no_iniciar(servidor, empresa, propio=None):
    """Con LK tomado. None si se puede iniciar."""
    activos = [p for p in PROCESOS.values() if p["estado"] in ACTIVOS and p is not propio]
    if any(p["servidor"] == servidor and p["empresa"] == empresa for p in activos):
        return "Esta empresa ya tiene un proceso en curso."
    if len(activos) >= MAX_PROCESOS:
        return f"Hay {len(activos)} procesos en curso. Espera a que termine uno."
    return None

def lanzar(P, cred, usuario):
    threading.Thread(target=ejecutar_proceso, args=(P, cred, usuario), daemon=True, name=f"proceso-{P['id']}").start()

def borrar_proceso(P):
    """Quita un proceso que no esté en curso, con sus archivos y su copia en la nube."""
    with LK:
        if P["estado"] in ACTIVOS or PROCESOS.pop(P["id"], None) is None:
            return False
    shutil.rmtree(_dir(P), ignore_errors=True)
    if P.get("b2"):
        b2_borrar(P["b2"])
    return True

# ── Limpieza automática ──────────────────────────────────────
def limpiar_vencidos():
    limite = time.time() - RETENCION_DIAS * 86400
    with LK:
        viejos = [p for p in PROCESOS.values() if p["estado"] not in ACTIVOS and p["tocado"] < limite]
    n = sum(borrar_proceso(p) for p in viejos)
    for d in DOWNLOAD_DIR.iterdir():       # carpetas sueltas, incluidas las de la v2.0
        if d.is_dir() and d.name not in PROCESOS and d.stat().st_mtime < limite:
            shutil.rmtree(d, ignore_errors=True); n += 1
    b2_borrar(B2_CARPETA, datetime.now(timezone.utc) - timedelta(days=RETENCION_DIAS))
    if n:
        L.info(f"Limpieza automática: {n} proceso(s) de más de {RETENCION_DIAS} días borrados")

def _limpiador():
    while True:
        try:
            limpiar_vencidos()
        except Exception as e:
            L.warning("Falló la limpieza automática", extra={"cause": logjson.causa_real(e), "hint": "Se repite en una hora."})
        time.sleep(3600)

def recuperar_procesos():
    """Al arrancar: retoma lo que haya en disco. Lo que estaba en curso queda como interrumpido."""
    for d in DOWNLOAD_DIR.iterdir():
        if not d.is_dir():
            continue
        (d / "sesion_casos.json").unlink(missing_ok=True)   # la v2.0 guardaba ahí la contraseña
        try:
            P = json.loads((d / "proceso.json").read_text(encoding="utf-8"))
            if P["id"] != d.name:
                continue
            _en_memoria(P)
            if P["estado"] in ACTIVOS:
                P["estado"] = "interrumpido"
            log("Proceso recuperado", "info", P)
            for i, r in P["res"].items():
                if not r["ok"]:
                    log(f"✗ {P['casos'][int(i)]['c']}: {r['motivo']}", "error", P)
            PROCESOS[P["id"]] = P
        except FileNotFoundError:
            pass
        except Exception as e:
            L.warning("No se pudo recuperar un proceso", extra={"cause": logjson.causa_real(e)})

# Formateo de fechas
MESES_ES = {
    1:"ene", 2:"feb", 3:"mar", 4:"abr", 5:"may", 6:"jun",
    7:"jul", 8:"ago", 9:"sep", 10:"oct", 11:"nov", 12:"dic"
}

def formatear_fecha_nac(fecha_str):
    try:
        dt = datetime.fromisoformat(fecha_str.replace("T", " ").split(" ")[0])
        mes = MESES_ES[dt.month]
        return f"{dt.day:02d}-{mes}.-{dt.year}"
    except Exception:
        return fecha_str

# Procesamiento de firma
def procesar_firma_base64(base64_string, ruta_salida=None):
    try:
        if not base64_string or len(base64_string) < 100:
            log(f"  → Firma demasiado corta ({len(base64_string)} chars), ignorada", "warn")
            return None
        missing_padding = len(base64_string) % 4
        if missing_padding:
            base64_string += '=' * (4 - missing_padding)
        image_data = base64.b64decode(base64_string)
        img = Image.open(BytesIO(image_data))
        img = img.convert("RGBA")
        data = img.getdata()
        new_data = []
        for r, g, b, a in data:
            if r > 240 and g > 240 and b > 240:
                new_data.append((255, 255, 255, 0))
            else:
                new_data.append((r, g, b, a))
        img.putdata(new_data)
        try:
            alpha = img.split()[3]
            bbox = alpha.getbbox()
            if bbox:
                PAD = 8
                left   = max(0, bbox[0] - PAD)
                top    = max(0, bbox[1] - PAD)
                right  = min(img.width,  bbox[2] + PAD)
                bottom = min(img.height, bbox[3] + PAD)
                img = img.crop((left, top, right, bottom))
        except Exception:
            pass
        if ruta_salida:
            img.save(str(ruta_salida), format="PNG")
            return ruta_salida
        return img
    except Exception as e:
        log(f"Error al procesar la firma: {e}", "warn")
        return None


# ------------------------------------------------------------
# GENERACIÓN DE PDF CON REPORTLAB (RÁPIDO)
# ------------------------------------------------------------
_FUENTES_PDF = None
PDF_LOCK = threading.Lock()   # ReportLab comparte las letras entre hilos: un PDF a la vez

def _fuentes_pdf():
    """Registra las letras una sola vez (se llama con PDF_LOCK tomado)."""
    global _FUENTES_PDF
    if _FUENTES_PDF is None:
        try:
            pdfmetrics.registerFont(TTFont("F1", str(FONTS_DIR / "Carlito-Bold.ttf")))
            pdfmetrics.registerFont(TTFont("F2", str(FONTS_DIR / "Carlito-Regular.ttf")))
            _FUENTES_PDF = ("F1", "F2")
        except Exception as e:
            log(f"No se pudo usar la letra Carlito: {e}", "warn")
            _FUENTES_PDF = ("Helvetica-Bold", "Helvetica")
    return _FUENTES_PDF

def generar_pdf_directo(datos_api, ruta_png_firma, pdf_path) -> Path:
    if not REPORTLAB_OK:
        raise Exception("ReportLab no instalado. Ejecuta: pip install reportlab")

    W, H = LETTER  # 612 x 792

    # Coordenadas exactas medidas del MUESTRA.pdf con pdfminer
    TITULO1_Y   = 24.21
    TITULO2_Y   = 38.73
    CUADRO_Y    = 54.72
    CUADRO_H    = 118.2
    INTRO_Y     = 66.07
    PACIENTE_Y  = 78.07
    ID_Y        = 117.91
    SEXO_Y      = 136.63
    SERVICIO_Y  = 156.07
    EDAD_Y      = 116.35
    FECHA_NAC_Y = 136.63
    FECHA_ING_Y = 156.07
    SUSCRITO1_Y = 183.63
    SUSCRITO2_Y = 195.63
    FIRMA_X     = 322.2
    FIRMA_XR    = 565.2
    FIRMA_ZW    = FIRMA_XR - FIRMA_X
    LINEA_Y     = 282.24
    MEDICO_Y    = 293.07
    REG_Y       = 305.11

    F1, F2 = _fuentes_pdf()

    def sf(text, bold=False):
        return F1 if bold else F2

    nombre_empresa = str(datos_api.get("nombre_empresa", ""))
    paciente = str(datos_api.get("Paciente", ""))
    tipo_documento = str(datos_api.get("TipoDocumento", ""))
    sexo = str(datos_api.get("sexo", ""))
    cod_servicio = str(datos_api.get("CodServicio", ""))
    nom_servicio = str(datos_api.get("NomServicio", ""))
    edad = str(int(float(datos_api.get("Edad", 0))))
    medida_edad = str(datos_api.get("Medida_Edad", ""))
    fecha_nac = formatear_fecha_nac(str(datos_api.get("Fecha_Nac", "")))
    fecha_ingreso = str(datos_api.get("Fecha_Ingreso", ""))
    medico = str(datos_api.get("Medico", ""))
    tarjeta_profesional = str(datos_api.get("Tarjeta_Profesional", ""))

    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    def yt(y_top): return H - y_top

    # Títulos
    c.setFont(sf("CERTIFICADO DE ATENCION MEDICA PARA VICTIMAS DE", bold=True), 13)
    c.drawCentredString(W/2, yt(TITULO1_Y - 3), "CERTIFICADO DE ATENCION MEDICA PARA VICTIMAS DE")
    c.setFont(sf("ACCIDENTES DE TRÁNSITO", bold=True), 13)
    c.drawCentredString(W/2, yt(TITULO2_Y - 3), "ACCIDENTES DE TRÁNSITO")

    # Cuadro
    c.setLineWidth(0.8)
    c.roundRect(27.84, yt(CUADRO_Y + CUADRO_H), 553.2, CUADRO_H, 4, stroke=1, fill=0)

    # Texto interno (intro y paciente)
    c.setFont(F2, 9.941)
    intro = f"El suscrito médico de la Institución Prestadora de Servicios  {nombre_empresa} certifica que atendió a:"
    MAX_W = 541.99 - 31.92
    if c.stringWidth(intro, F2, 9.941) <= MAX_W:
        c.setFont(sf(intro), 9.941)
        c.drawString(31.92, yt(INTRO_Y), intro)
        c.setFont(sf(f"Señor(a)   {paciente}"), 9.941)
        c.drawString(31.92, yt(PACIENTE_Y), f"Señor(a)   {paciente}")
    else:
        words = intro.split(); lines = []; line = ""
        for word in words:
            test = (line + " " + word).strip()
            if c.stringWidth(test, F2, 9.941) <= MAX_W:
                line = test
            else:
                if line: lines.append(line)
                line = word
        if line: lines.append(line)
        c.drawString(31.92, yt(INTRO_Y), lines[0])
        if len(lines) > 1:
            c.setFont(sf(lines[1]), 9.941)
            c.drawString(31.92, yt(INTRO_Y + 12), lines[1])
        c.setFont(sf(f"Señor(a)   {paciente}"), 9.941)
        c.drawString(31.92, yt(INTRO_Y + 24), f"Señor(a)   {paciente}")

    # Columnas izquierda y derecha
    c.setFont(sf(f"Identificación: {tipo_documento}"), 9.941)
    c.drawString(35.64, yt(ID_Y), f"Identificación: {tipo_documento}")
    c.setFont(sf(f"Sexo:  {sexo}"), 9.941)
    c.drawString(35.64, yt(SEXO_Y), f"Sexo:  {sexo}")
    c.setFont(sf(f"Servicio Ingreso:  {cod_servicio} - {nom_servicio}"), 9.941)
    c.drawString(35.64, yt(SERVICIO_Y), f"Servicio Ingreso:  {cod_servicio} - {nom_servicio}")

    c.setFont(sf(f"Edad: {edad} {medida_edad}"), 9.941)
    c.drawString(365.64, yt(EDAD_Y), f"Edad: {edad} {medida_edad}")
    c.setFont(sf(f"Fecha Nacimiento:  {fecha_nac}"), 9.941)
    c.drawString(365.64, yt(FECHA_NAC_Y), f"Fecha Nacimiento:  {fecha_nac}")
    c.setFont(sf(f"Fecha y hora ingreso:  {fecha_ingreso}"), 9.941)
    c.drawString(365.64, yt(FECHA_ING_Y), f"Fecha y hora ingreso:  {fecha_ingreso}")

    # EL SUSCRITO — justificado: palabras espaciadas para llenar el ancho sin deformar letras
    _sus1 = "EL SUSCRITO MEDICO CERTIFICA LA RELACION CAUSAL DIRECTA ENTRE LAS LESIONES QUE"
    _sus2 = "PRESENTA EL PACIENTE Y EL ACCIDENTE DE TRANSITO."
    _font_sus = sf(_sus1, bold=True)
    _fsize_sus = 9.941
    _target_w = 523.0
    _x0_sus = (W - _target_w) / 2

    def _draw_justified(text, y):
        words = text.split()
        if len(words) <= 1:
            c.setFont(_font_sus, _fsize_sus)
            c.drawCentredString(W/2, y, text)
            return
        total_words_w = sum(c.stringWidth(w, _font_sus, _fsize_sus) for w in words)
        space_w = (_target_w - total_words_w) / (len(words) - 1)
        c.setFont(_font_sus, _fsize_sus)
        x = _x0_sus
        for i, word in enumerate(words):
            c.drawString(x, y, word)
            x += c.stringWidth(word, _font_sus, _fsize_sus)
            if i < len(words) - 1:
                x += space_w

    c.setFont(_font_sus, _fsize_sus)
    c.drawCentredString(W/2, yt(SUSCRITO1_Y), _sus1)
    c.drawCentredString(W/2, yt(SUSCRITO2_Y), _sus2)

    # Firma
    if ruta_png_firma and ruta_png_firma.exists():
        try:
            from PIL import Image as _PI
            img = _PI.open(str(ruta_png_firma))
            iw, ih = img.size
            ratio = iw / ih if ih > 0 else 2.5
            FIRMA_MAX_H = 55.0
            FIRMA_MAX_W = FIRMA_ZW * 0.75
            fw = min(FIRMA_MAX_W, FIRMA_MAX_H * ratio)
            fh = fw / ratio
            if fh > FIRMA_MAX_H: fh = FIRMA_MAX_H; fw = fh * ratio
            fx = FIRMA_X + (FIRMA_ZW - fw) / 2
            fy = yt(LINEA_Y) + 4
            c.drawImage(str(ruta_png_firma), fx, fy, fw, fh, mask="auto")
        except Exception as e:
            log(f"  → Firma PDF error: {e}", "warn")

    # Línea y datos del médico
    c.setLineWidth(0.96)
    c.line(FIRMA_X, yt(LINEA_Y), FIRMA_XR, yt(LINEA_Y))
    c.setFont(sf(f"Dr. {medico}"), 9.941)
    c.drawString(FIRMA_X, yt(MEDICO_Y), f"Dr. {medico}")
    c.setFont(sf(f"Reg.M. {tarjeta_profesional}"), 8.983)
    c.drawString(FIRMA_X, yt(REG_Y), f"Reg.M. {tarjeta_profesional}")

    c.save()
    return pdf_path


# ------------------------------------------------------------
# REPORTE EXCEL
# ------------------------------------------------------------
def generar_excel_reporte(P) -> Path:
    if not EXCEL_OK:
        return None
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Resultados"
        for col, h in enumerate(["NoCuenta", "NoFactura", "Archivo PDF", "Estado", "Motivo"], 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = Font(bold=True, color="FFFFFF", size=11)
            cell.fill = PatternFill(start_color="1a3a52", end_color="1a3a52", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        filas = sorted(P["res"].items(), key=lambda x: (not x[1]["ok"], int(x[0])))   # correctos primero
        for row, (i, r) in enumerate(filas, 2):
            c = P["casos"][int(i)]
            color = "C6EFCE" if r["ok"] else "FFC7CE"
            for col, val in enumerate([c["c"], c["f"], c["pdf"] if r["ok"] else "", "OK" if r["ok"] else "ERROR", r["motivo"]], 1):
                celda = ws.cell(row=row, column=col, value=val)
                celda.data_type = "s"          # texto: un valor que empiece por "=" no es una fórmula
            ws.cell(row=row, column=4).fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        for col_letter, w in zip(["A","B","C","D","E"], [18,18,22,10,50]):
            ws.column_dimensions[col_letter].width = w
        path = _dir(P) / "reporte_resultados.xlsx"
        wb.save(path)
        return path
    except Exception as e:
        L.warning("No se pudo crear el reporte", extra={"cause": logjson.causa_real(e), "proceso": P["id"]})
        return None

# ------------------------------------------------------------
# PROCESO PRINCIPAL
# ------------------------------------------------------------
class ErrorCaso(Exception):
    """Motivo que se le muestra al usuario."""

_hilo = threading.local()

def _consultar_caso(P, cred, usuario, no_cuenta):
    if getattr(_hilo, "sesion", None) is None:
        _hilo.sesion = req_lib.Session()
    try:
        resp = _hilo.sesion.get(API_BASE, params={
            "IpConexion": cred[1], "BdConexion": "bd", "PortConexion": cred[2],
            "Usuario": usuario, "PasswordUsu": cred[0], "codigoEmp": P["empresa"], "NoCuenta": no_cuenta,
        }, headers=_cabeceras_api(), timeout=120, verify=VERIFICAR_SSL)
    except req_lib.exceptions.Timeout:
        raise ErrorCaso("Tiempo de espera agotado")
    except req_lib.exceptions.RequestException:
        raise ErrorCaso("Error de conexión con Esculapio")
    if resp.status_code == 500:
        raise ErrorCaso("Sin certificado médico registrado")
    if resp.status_code in (401, 403):
        raise ErrorCaso("Esculapio no autorizó la consulta")
    if resp.status_code != 200:
        raise ErrorCaso(f"El caso no tiene certificado médico (código {resp.status_code})")
    try:
        data = resp.json()
    except ValueError:
        raise ErrorCaso("Respuesta inválida del sistema")
    if isinstance(data, list):
        data = next((x for x in data if isinstance(x, dict)), None)
        if data is None:
            raise ErrorCaso("El caso no devolvió datos en el sistema")
    if not isinstance(data, dict):
        raise ErrorCaso("Respuesta inválida del sistema")
    return data

def _procesar_caso(P, cred, usuario, i):
    """Devuelve (i, ok, motivo), o None si se pidió detener."""
    caso, motivo = P["casos"][i], ""
    ruta_firma = _dir(P) / f"_firma_{i}.png"
    for intento in range(2):
        if P["estado"] != "en_curso":
            return None
        if intento:
            time.sleep(1)
        try:
            datos = _consultar_caso(P, cred, usuario, caso["c"])
            firma_ok = False
            if datos.get("FirmaMedico") and PIL_OK:
                firma_ok = bool(procesar_firma_base64(datos["FirmaMedico"], str(ruta_firma)))
            tmp = _dir(P) / f"_tmp_{i}.pdf"
            with PDF_LOCK:
                generar_pdf_directo(datos, ruta_firma if firma_ok else None, tmp)
            os.replace(tmp, _dir(P) / caso["pdf"])
            return i, True, ""
        except ErrorCaso as e:
            motivo = str(e)
        except Exception as e:
            motivo = "Error inesperado al armar el certificado"
            if intento:
                L.warning("Falló un certificado", extra={"cause": logjson.causa_real(e), "proceso": P["id"], "cuenta": caso["c"]})
        finally:
            ruta_firma.unlink(missing_ok=True)
    return i, False, motivo

def _armar_zip(P):
    nombre = f"certificados_{_solo_nombre(P['empresa'])}_{ahora_co().strftime('%Y%m%d_%H%M%S')}.zip"
    for viejo in _dir(P).glob("certificados_*.zip"):
        viejo.unlink()
    tmp = _dir(P) / "_zip.tmp"
    reporte = generar_excel_reporte(P)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i, r in sorted(P["res"].items(), key=lambda x: int(x[0])):
            if r["ok"]:
                z.write(_dir(P) / P["casos"][int(i)]["pdf"], arcname=P["casos"][int(i)]["pdf"])
        if reporte:
            z.write(reporte, arcname="reporte_resultados.xlsx")
    os.replace(tmp, _dir(P) / nombre)
    return nombre

def ejecutar_proceso(P, cred, usuario):
    previos = P["segundos"]
    final, error = "error", None
    datos = {"proceso": P["id"], "user": usuario, "empresa": P["empresa"], "servidor": P["servidor"]}
    try:
        pendientes = [i for i in range(len(P["casos"])) if str(i) not in P["res"]]
        L.info(f"Proceso iniciado: {len(pendientes)} caso(s)", extra=datos)
        guardado = time.time()
        with ThreadPoolExecutor(max_workers=CASOS_A_LA_VEZ) as ex:
            for fut in as_completed([ex.submit(_procesar_caso, P, cred, usuario, i) for i in pendientes]):
                r = fut.result()
                if r is None:
                    continue
                i, ok, motivo = r
                with LK:
                    P["res"][str(i)] = {"ok": ok, "motivo": motivo}
                    hechos = len(P["res"])
                if ok:
                    log(f"✓ {P['casos'][i]['pdf']} [{hechos}/{len(P['casos'])}]", "ok", P)
                else:
                    log(f"✗ {P['casos'][i]['c']}: {motivo}", "error", P)
                if time.time() - guardado > 5:
                    guardar_proceso(P); guardado = time.time()

        if len(P["res"]) < len(P["casos"]):
            final = "detenido"
            log("Proceso detenido. Puedes reanudarlo.", "warn", P)
        else:
            nombre = _armar_zip(P)
            clave = f"{B2_CARPETA}{P['id']}/{nombre}"
            subido = b2_subir(_dir(P) / nombre, clave)
            with LK:
                P["zip"], P["b2"] = nombre, clave if subido else None
            n = _conteo(P)
            final = "terminado"
            if not n["err"]:                     # todo quedó en el ZIP: libera la mitad del disco
                for c in P["casos"]:
                    (_dir(P) / c["pdf"]).unlink(missing_ok=True)
            log(f"Completado — Total: {n['total']} · OK: {n['ok']} · Errores: {n['err']}", "ok", P)
    except Exception as e:
        error = "El proceso se interrumpió. Pulsa «Reanudar»."
        log(error, "error", P)
        L.error("Proceso interrumpido", exc_info=e, extra={**datos, "hint": "Revisa 'cause': suele ser disco lleno."})
    finally:
        with LK:
            P["segundos"] = previos + int(time.time() - P["inicio"])
            P["estado"], P["error"], P["tocado"] = final, error, time.time()
        guardar_proceso(P)
        L.info(f"Proceso {final}", extra={**datos, **_conteo(P), "segundos": P["segundos"]})

# ─────────────────────────────────────────────────────────────
# AUTENTICACIÓN
# ─────────────────────────────────────────────────────────────
@app.route("/login")
def login_page():
    if session.get("autenticado") and _leer_credenciales():
        return redirect(url_for("index"))
    return render_template("login.html")

_srv_intentos = {}   # ip -> [timestamps] (límite de consultas de la lista)

def _datos_json():
    d = request.get_json(silent=True)
    return d if isinstance(d, dict) else {}

def _texto(d, k):
    return str(d.get(k) or "").strip()

@app.route("/api/auth/servidores", methods=["POST"])
def auth_servidores():
    """Lista de servidores (solo nombres) una vez escritos usuario y contraseña."""
    ip = ip_cliente()
    ahora = time.time()
    marcas = [t for t in _srv_intentos.get(ip, []) if ahora - t < 60]
    if len(marcas) >= 30:
        return jsonify({"error": "Demasiadas solicitudes. Espera un momento."}), 429
    _srv_intentos[ip] = marcas + [ahora]

    data = _datos_json()
    if not _texto(data, "usuario") or not _texto(data, "password"):
        return jsonify({"error": "Usuario o contraseña incorrectos"}), 401

    nombres = sorted({s.get("Descripcion", "").strip() for s in _get_servidores_api() if s.get("Descripcion", "").strip()})
    if not nombres:
        hint = {"falta_key": "Falta CM_API_KEY en Railway.", "key_rechazada": "Esculapio rechazó CM_API_KEY: revisa que sea la vigente."
                }.get(ultimo_error_servidores, _HINT_RED)
        return error_5xx("No se pudo traer la lista de servidores de Esculapio. Intenta en unos minutos.", 502,
                         f"Lista de servidores: {ultimo_error_servidores or 'vacía'}", hint, integration="esculapio")
    return jsonify({"servidores": nombres})

def _comprobar_ingreso(data):
    """Valida la cuenta en Esculapio. Devuelve (datos, None) o (None, respuesta de error)."""
    ip = ip_cliente()
    ok, msg = _check_rate(ip)
    if not ok:
        return None, (jsonify({"error": msg}), 429)
    usuario, password, servidor = _texto(data, "usuario"), _texto(data, "password"), _texto(data, "servidor")
    if not all([usuario, password, servidor]):
        return None, (jsonify({"error": "Completa todos los campos"}), 400)
    srv = _buscar_servidor(servidor)
    if not srv:
        return None, (jsonify({"error": "Servidor no encontrado"}), 404)
    estado, empresas = _validar_en_esculapio(*srv, usuario, password)
    if estado == "red":
        return None, error_5xx("Esculapio no responde. Intenta en unos minutos.", 502, "Sin respuesta al validar el ingreso",
                               _HINT_RED, integration="esculapio")
    if estado != "ok":
        _fail(ip)
        r = max(0, _LOGIN_MAX - _login_intentos.get(ip, {}).get("intentos", 1))
        return None, (jsonify({"error": f"Usuario o contraseña incorrectos. Te quedan {r} intento(s)."}), 401)
    _ok(ip)
    return {"usuario": usuario, "password": password, "servidor": servidor, "srv": srv, "empresas": empresas}, None

@app.route("/api/auth/conectar", methods=["POST"])
def auth_conectar():
    """Paso 1: valida la cuenta y devuelve sus empresas (sin crear sesión aún)."""
    d, error = _comprobar_ingreso(_datos_json())
    return error or jsonify({"success": True, "empresas": d["empresas"]})

@app.route("/api/auth/login", methods=["POST"])
def auth_login():
    """Paso 2: vuelve a validar la cuenta. No confía en lo que diga el navegador."""
    data = _datos_json()
    d, error = _comprobar_ingreso(data)
    if error:
        return error
    emp = next((e for e in d["empresas"] if e["cod"] == _texto(data, "empresa")), None)
    if not emp:
        return jsonify({"error": "Selecciona una empresa de la lista"}), 403
    session.clear()
    session.permanent = True
    session.update(autenticado=True, usuario=d["usuario"], servidor=d["servidor"],
                   empresa=emp["cod"], empresa_nombre=nombre_empresa(emp))
    _guardar_credenciales(d["password"], *d["srv"])
    _empresas_cache[mi_uid()] = (time.time(), d["empresas"])
    L.info("Sesión creada", extra={"servidor": d["servidor"], "empresa": emp["cod"]})
    return jsonify({"success": True})

@app.route("/api/auth/logout", methods=["POST"])
def auth_logout():
    session.clear()
    return jsonify({"success": True})

@app.route("/api/auth/cambiar-empresa", methods=["POST"])
@login_requerido
def auth_cambiar_empresa():
    cod = _texto(_datos_json(), "empresa")
    emp = next((e for e in mis_empresas() if e["cod"] == cod), None)
    if not emp:
        return jsonify({"error": "Empresa no válida para este usuario"}), 403
    session["empresa"], session["empresa_nombre"] = cod, nombre_empresa(emp)
    return jsonify({"success": True, "empresa": cod})

@app.route("/api/auth/me")
def auth_me():
    if not session.get("autenticado") or _leer_credenciales() is None:
        return jsonify({"autenticado": False}), 401
    return jsonify({
        "autenticado":    True,
        "usuario":        session["usuario"],
        "servidor":       session["servidor"],
        "empresa":        session["empresa"],
        "empresa_nombre": session["empresa_nombre"],
        "empresas":       mis_empresas(),
    })

# ------------------------------------------------------------
# RUTAS FLASK
# ------------------------------------------------------------
@app.route("/")
@login_requerido
def index():
    return render_template("index.html", version=VERSION, dias=RETENCION_DIAS)

@app.route("/api/generar-plantilla")
@login_requerido
def gen_plantilla():
    if not EXCEL_OK:
        return jsonify({"error": "openpyxl no instalado"}), 400
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Casos"
    ws.append(["NoCuenta", "NoFactura"])
    ws.append(["715874", "FAC-001"])
    ws.append(["897544", "FAC-002"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=12)
        cell.fill = PatternFill(start_color="1a3a52", end_color="1a3a52", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="plantilla_casos.xlsx")

@app.route("/api/cargar-datos", methods=["POST"])
@login_requerido
def cargar_datos():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No se envió archivo"}), 400
        f = request.files["file"]
        if not f.filename:
            return jsonify({"error": "Archivo vacío"}), 400
        datos = []
        if f.filename.endswith(".csv"):
            raw = f.stream.read().decode("utf-8")
            reader = csv.DictReader(raw.splitlines())
            for row in reader:
                nc = row.get("NoCuenta") or row.get("nocuenta") or row.get("NOCUENTA")
                nf = row.get("NoFactura") or row.get("nofactura") or row.get("NOFACTURA") or row.get("Factura") or ""
                if nc and str(nc).strip():
                    datos.append({"NoCuenta": str(nc).strip(), "NoFactura": str(nf).strip()})
        elif f.filename.endswith(".xlsx"):
            if not EXCEL_OK:
                return jsonify({"error": "openpyxl no instalado"}), 500
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            headers = [str(cell.value).strip().lower() if cell.value else "" for cell in ws[1]]
            def find_col(names):
                for name in names:
                    for i, h in enumerate(headers):
                        if h == name:
                            return i
                return None
            col_nc = find_col(["nocuenta", "no_cuenta", "no cuenta", "cuenta", "caso"])
            col_nf = find_col(["nofactura", "no_factura", "no factura", "factura", "nfactura"])
            if col_nc is None:
                col_nc = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                nc = str(row[col_nc]).strip() if col_nc is not None and col_nc < len(row) and row[col_nc] is not None else ""
                nf = str(row[col_nf]).strip() if col_nf is not None and col_nf < len(row) and row[col_nf] is not None else ""
                if nc and nc != "None":
                    datos.append({"NoCuenta": nc, "NoFactura": nf})
        else:
            return jsonify({"error": "Use .xlsx o .csv"}), 400
        return jsonify({"success": True, "count": len(datos), "casos": datos})
    except Exception as e:
        L.warning("Archivo de casos ilegible", extra={"cause": logjson.causa_real(e)})
        return jsonify({"error": "No se pudo leer el archivo. Usa la plantilla."}), 400


def mi_proceso(pid):
    """Solo entrega procesos del usuario de la sesión."""
    P = PROCESOS.get(pid or "")
    return P if P and P["uid"] == mi_uid() else None

_NO_ESTA = {"error": "Ese proceso ya no existe."}

def _resumen(P):
    seg = P["segundos"] + (int(time.time() - P["inicio"]) if P["estado"] in ACTIVOS else 0)
    return {"id": P["id"], "empresa": P["empresa"], "empresa_nombre": P["empresa_nombre"], "estado": P["estado"],
            "segundos": seg, "zip": bool(P["zip"]), "error": P["error"], **_conteo(P)}

@app.route("/api/procesos")
@login_requerido
def lista_procesos():
    with LK:
        mios = sorted((p for p in PROCESOS.values() if p["uid"] == mi_uid()), key=lambda p: -p["creado"])
        return jsonify({"procesos": [_resumen(p) for p in mios], "maximo": MAX_PROCESOS,
                        "en_uso": sum(p["estado"] in ACTIVOS for p in PROCESOS.values())})

@app.route("/api/iniciar", methods=["POST"])
@login_requerido
def iniciar():
    data = _datos_json()
    cod = _texto(data, "empresa") or session["empresa"]
    crudos = data.get("casos")
    casos = preparar_casos(crudos if isinstance(crudos, list) else [])
    if not casos:
        return jsonify({"error": "No hay casos para procesar"}), 400
    emp = next((e for e in mis_empresas() if e["cod"] == cod), None)
    if emp is None and cod != session["empresa"]:      # la de la sesión ya se validó al elegirla
        return jsonify({"error": "Empresa no válida para este usuario"}), 403
    P = _en_memoria({
        "id": uuid.uuid4().hex, "uid": mi_uid(), "servidor": session["servidor"], "empresa": cod,
        "empresa_nombre": nombre_empresa(emp) if emp else session["empresa_nombre"], "casos": casos, "res": {},
        "estado": "en_curso", "creado": time.time(), "tocado": time.time(), "segundos": 0, "zip": None, "b2": None, "error": None})
    P["inicio"] = time.time()
    with LK:      # comprobar y reservar en un solo paso: dos clics a la vez no pasan los dos
        motivo = motivo_no_iniciar(P["servidor"], cod)
        if motivo:
            return jsonify({"error": motivo}), 409
        PROCESOS[P["id"]] = P
    try:
        _dir(P).mkdir()
    except OSError:
        with LK:
            PROCESOS.pop(P["id"], None)
        raise
    guardar_proceso(P)
    if len(casos) < len(crudos):
        log(f"{len(crudos) - len(casos)} fila(s) repetidas o vacías omitidas", "warn", P)
    lanzar(P, _leer_credenciales(), session["usuario"])
    return jsonify({"success": True, "id": P["id"], "total": len(casos)})

@app.route("/api/reanudar", methods=["POST"])
@login_requerido
def reanudar():
    """Sigue con lo pendiente y reintenta los que dieron error."""
    P = mi_proceso(_texto(_datos_json(), "id"))
    if not P:
        return jsonify(_NO_ESTA), 404
    with LK:
        if P["estado"] in ACTIVOS:
            return jsonify({"error": "Este proceso ya está en curso."}), 409
        motivo = motivo_no_iniciar(P["servidor"], P["empresa"], P)
        if motivo:
            return jsonify({"error": motivo}), 409
        if PROCESOS.get(P["id"]) is not P:
            return jsonify(_NO_ESTA), 404
        if P["zip"] and not _conteo(P)["err"]:
            return jsonify({"error": "Este proceso ya está completo."}), 409
        listos = {i: r for i, r in P["res"].items() if r["ok"] and (_dir(P) / P["casos"][int(i)]["pdf"]).exists()}
        viejo_b2 = P["b2"]
        P.update(res=listos, estado="en_curso", error=None, zip=None, b2=None, inicio=time.time())
    if viejo_b2:
        threading.Thread(target=b2_borrar, args=(viejo_b2,), daemon=True).start()
    log(f"Reanudado: {len(P['casos']) - len(listos)} caso(s) por hacer", "warn", P)
    guardar_proceso(P)
    lanzar(P, _leer_credenciales(), session["usuario"])
    return jsonify({"success": True, "id": P["id"], "total": len(P["casos"])})

@app.route("/api/detener", methods=["POST"])
@login_requerido
def detener():
    P = mi_proceso(_texto(_datos_json(), "id"))
    if not P:
        return jsonify(_NO_ESTA), 404
    with LK:
        if P["estado"] == "en_curso":
            P["estado"] = "deteniendo"
    return jsonify({"success": True})

@app.route("/api/estado")
@login_requerido
def estado():
    P = mi_proceso(request.args.get("id"))
    if not P:
        return jsonify(_NO_ESTA), 404
    offset = max(0, request.args.get("offset", 0, type=int))
    with LK:
        # La primera vez basta con lo último: la pantalla solo muestra 1000 líneas
        desde = max(offset, len(P["logs"]) - 1000)
        return jsonify({**_resumen(P), "logs": P["logs"][desde:], "log_offset": len(P["logs"])})

@app.route("/api/borrar", methods=["POST"])
@login_requerido
def borrar():
    P = mi_proceso(_texto(_datos_json(), "id"))
    if not P:
        return jsonify(_NO_ESTA), 404
    if not borrar_proceso(P):
        return jsonify({"error": "Detén el proceso antes de borrarlo."}), 409
    return jsonify({"success": True})

@app.route("/api/descargar-zip")
@login_requerido
def descargar_zip():
    P = mi_proceso(request.args.get("id"))
    if not P or not P["zip"]:
        return jsonify({"error": "El ZIP ya no está disponible."}), 404
    if P["b2"]:
        try:
            return redirect(_b2().generate_presigned_url("get_object", ExpiresIn=B2_URL_EXPIRY, Params={
                "Bucket": B2_BUCKET, "Key": P["b2"], "ResponseContentDisposition": f'attachment; filename="{P["zip"]}"'}))
        except Exception as e:
            _aviso_b2("No se pudo crear el enlace de Backblaze; se descarga desde la aplicación", e)
    ruta = _dir(P) / P["zip"]
    if not ruta.exists():
        return jsonify({"error": "El ZIP ya no está disponible."}), 404
    return send_file(ruta, mimetype="application/zip", as_attachment=True, download_name=P["zip"])

# ── Arranque ─────────────────────────────────────────────────
if not _api_key():
    logjson.aviso_config("Falta CM_API_KEY: nadie podrá ingresar", "Crea la variable CM_API_KEY con la clave de Esculapio.")
recuperar_procesos()
threading.Thread(target=_limpiador, daemon=True, name="limpieza").start()
L.info(f"Certificaciones Médicas v{VERSION} lista", extra={"maxProcesos": MAX_PROCESOS, "diasRetencion": RETENCION_DIAS})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    app.run(debug=False, host="0.0.0.0", port=port, threaded=True)

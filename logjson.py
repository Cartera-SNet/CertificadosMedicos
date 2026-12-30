"""Registro técnico: una línea JSON por evento, con las claves ocultas.

No depende del resto del proyecto. Railway lee `level` y `message` de cada línea.
"""
import json, logging, os, re, sys, threading, traceback
from datetime import datetime, timezone

_NIVELES = {"DEBUG": "debug", "INFO": "info", "WARNING": "warn", "ERROR": "error", "CRITICAL": "error"}
_BASE = set(vars(logging.LogRecord("", 0, "", 0, "", (), None))) | {"message", "asctime", "taskName"}
_secretos = set()
_proveedores = []

_PATRONES = [
    # clave=valor (también dentro de una dirección: PasswordUsu=...)
    (re.compile(r"(?i)\b([\w-]*(?:passw(?:or)?d|contrase[nñ]a|secret|token|api[_-]?key|app_key|signature|credential)[\w-]*)"
                r"(\"?'?\s*[=:]\s*\"?'?)([^\s&\"',;)}]+)"), r"\1\2***"),
    (re.compile(r"(://[^:/\s@]+:)[^@\s/]+@"), r"\1***@"),
    (re.compile(r"(?i)(bearer\s+)[\w.\-]+"), r"\1***"),
    (re.compile(r"\bsk-[\w-]{8,}"), "***"),
]


def registrar_secreto(valor):
    if valor and len(str(valor)) >= 6:
        _secretos.add(str(valor))


def ocultar(texto):
    texto = str(texto)
    for s in sorted(_secretos, key=len, reverse=True):
        texto = texto.replace(s, "***")
    for patron, cambio in _PATRONES:
        texto = patron.sub(cambio, texto)
    return texto


def _limpio(v):
    if v is None or isinstance(v, (bool, int, float)):
        return v
    if isinstance(v, dict):
        return {k: _limpio(x) for k, x in v.items()}
    if isinstance(v, (list, tuple, set)):
        return [_limpio(x) for x in v]
    return ocultar(v)


def agregar_proveedor(f):
    """f() devuelve campos de la petición actual (requestId, user...)."""
    _proveedores.append(f)


class FormatoJSON(logging.Formatter):
    def format(self, r):
        d = {"timestamp": datetime.fromtimestamp(r.created, timezone.utc).isoformat(timespec="milliseconds"),
             "level": _NIVELES.get(r.levelname, "info"), "message": ocultar(r.getMessage()), "logger": r.name}
        for f in _proveedores:
            try:
                d.update(_limpio(f() or {}))
            except Exception:
                pass
        d.update({k: _limpio(v) for k, v in vars(r).items() if k not in _BASE and not k.startswith("_")})
        if r.exc_info and r.exc_info[1]:
            d.setdefault("cause", causa_real(r.exc_info[1]))
            d.setdefault("stack", ocultar("".join(traceback.format_exception(*r.exc_info)))[-6000:])
        return json.dumps(d, ensure_ascii=False, default=str)


def causa_real(e):
    vistos = set()
    while id(e) not in vistos:
        vistos.add(id(e))
        sig = e.__cause__ or (None if e.__suppress_context__ else e.__context__)
        if sig is None:
            break
        e = sig
    return ocultar(f"{type(e).__name__}: {e}")


def configurar():
    for k, v in os.environ.items():
        if re.search(r"PASSWORD|SECRET|TOKEN|_KEY$|KEY_ID$|DATABASE_URL", k, re.I):
            registrar_secreto(v)
    h = logging.StreamHandler(sys.stdout)
    h.setFormatter(FormatoJSON())
    raiz = logging.getLogger()
    raiz.handlers[:] = [h]
    raiz.setLevel(getattr(logging, os.environ.get("LOG_LEVEL", "INFO").upper(), logging.INFO))
    for n in ("werkzeug", "gunicorn.error", "gunicorn.access"):
        lg = logging.getLogger(n)
        lg.handlers[:] = []
        lg.propagate = True
    logging.getLogger("werkzeug").setLevel(logging.WARNING)
    for n in ("botocore", "boto3", "urllib3", "s3transfer"):
        logging.getLogger(n).setLevel(logging.ERROR)
    logging.captureWarnings(True)


def aviso_config(mensaje, hint):
    logging.getLogger("config").warning(mensaje, extra={"hint": hint})


def fallo_arranque(mensaje, hint, error=None):
    """Registra por qué no puede arrancar y termina. 3 = gunicorn detiene también el proceso principal."""
    logging.getLogger("arranque").error(f"ARRANQUE FALLIDO: {mensaje}", extra={
        "cause": causa_real(error) if error else mensaje, "hint": hint})
    sys.stdout.flush()
    raise SystemExit(3)


def instalar_ganchos():
    def _caer(tipo, e, tb, donde):
        if issubclass(tipo, (KeyboardInterrupt, SystemExit)):
            return
        logging.getLogger("app").error(f"Error sin capturar en {donde}", exc_info=(tipo, e, tb),
                                       extra={"hint": "Revisa 'cause' y 'stack'. El servicio se reinicia solo."})
        sys.stdout.flush()
        os._exit(1)
    sys.excepthook = lambda t, e, tb: _caer(t, e, tb, "el hilo principal")
    threading.excepthook = lambda a: _caer(a.exc_type, a.exc_value, a.exc_traceback, f"el hilo {a.thread and a.thread.name}")

# gunicorn lee este archivo solo, por su nombre, al arrancar en esta carpeta.
import os, socket, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import logjson

logjson.configurar()

_p = os.environ.get("PORT", "8080")
if not _p.isdigit() or not 0 < int(_p) < 65536:
    logjson.fallo_arranque(f"PORT no es un número de puerto válido: {_p!r}", "Corrige o borra la variable PORT en Railway.")

bind = f"0.0.0.0:{_p}"
# UN solo proceso: el avance vive en su memoria. Los hilos atienden varias solicitudes a la vez.
workers = 1
worker_class = "gthread"
threads = 16
timeout = 600
keepalive = 5
accesslog = None
logconfig_dict = {
    "version": 1, "disable_existing_loggers": False,
    "formatters": {"json": {"()": "logjson.FormatoJSON"}},
    "handlers": {"salida": {"class": "logging.StreamHandler", "formatter": "json", "stream": "ext://sys.stdout"}},
    "root": {"level": "INFO", "handlers": ["salida"]},
    "loggers": {"gunicorn.error": {"level": "INFO", "handlers": [], "propagate": True},
                "gunicorn.access": {"level": "ERROR", "handlers": [], "propagate": True}},
}


def on_starting(server):
    s = socket.socket()
    s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        s.bind(("0.0.0.0", int(_p)))
    except OSError as e:
        logjson.fallo_arranque(f"el puerto {_p} está ocupado", "Cierra el otro programa que lo usa o cambia PORT.", e)
    finally:
        s.close()

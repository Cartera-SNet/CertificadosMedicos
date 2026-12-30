"""Pruebas con Esculapio simulado. Correr:  python -m unittest discover -s tests -v"""
import base64, contextlib, io, json, logging, os, shutil, socket, subprocess, sys, tempfile, threading, time, unittest, zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
TMP = Path(tempfile.mkdtemp())
for f in ("app.py", "logjson.py", "gunicorn.conf.py"):
    shutil.copy(RAIZ / f, TMP)
for d in ("templates", "static", "fonts"):
    shutil.copytree(RAIZ / d, TMP / d)
sys.path.insert(0, str(TMP))
CLAVE = "Cl4ve-Secreta#1"
os.environ.update(CM_API_KEY="llave-de-prueba-123", SECRET_KEY="x" * 40)
for k in ("B2_KEY_ID", "B2_APP_KEY", "RAILWAY_ENVIRONMENT"):
    os.environ.pop(k, None)

import requests, openpyxl
import app as A

EMPRESAS = [{"Empresa": f"{i:02d}", "Nombre_Empresa": f"EMPRESA {i}", "NombreComercial": "SEDE"} for i in range(1, 8)]
modo = {"red": False, "demora": 0.02, "simultaneas": 0, "pico": 0}
candado = threading.Lock()

def respuesta(status, data):
    r = requests.Response(); r.status_code = status; r._content = json.dumps(data).encode(); return r

def falso(url, params=None, **kw):
    p = params or {}
    if modo["red"]:
        raise requests.exceptions.ConnectionError(f"fallo en {url}?PasswordUsu={p.get('PasswordUsu')}")
    if url == A.API_SERVIDORES:
        return respuesta(200, [{"Descripcion": s, "Ip_Conexion": "0.0.0.0", "Puerto": 1} for s in ("S1", "S2")])
    if url == A.API_EMPRESAS:
        return respuesta(200, EMPRESAS) if p["PasswordUsu"] == CLAVE else respuesta(401, {})
    with candado:
        modo["simultaneas"] += 1; modo["pico"] = max(modo["pico"], modo["simultaneas"])
    time.sleep(modo["demora"])
    with candado:
        modo["simultaneas"] -= 1
    if p["NoCuenta"].endswith("4"):
        return respuesta(500, {})
    return respuesta(200, [{"nombre_empresa": "E" + p["codigoEmp"], "Paciente": "DEMO", "Edad": 30, "Fecha_Nac": "1990-01-01", "Medico": "DEMO"}])

A.req_lib.get = falso
A.req_lib.Session.get = lambda self, url, params=None, **kw: falso(url, params, **kw)

def entrar(usuario="ana", empresa="01", servidor="S1", clave=CLAVE):
    c = A.app.test_client()
    r = c.post("/api/auth/login", json={"usuario": usuario, "password": clave, "servidor": servidor, "empresa": empresa})
    return c, r

def casos(n, pref="1"):
    return [{"NoCuenta": f"{pref}{i:03d}0", "NoFactura": f"F{pref}-{i}"} for i in range(n)]

def esperar(c, pid, seg=30):
    fin = time.time() + seg
    while time.time() < fin:
        e = c.get(f"/api/estado?id={pid}").json
        if e["estado"] not in A.ACTIVOS:
            return e
        time.sleep(0.03)
    raise AssertionError("no terminó")

def ver_zip(c, pid):
    r = c.get(f"/api/descargar-zip?id={pid}"); z = zipfile.ZipFile(io.BytesIO(r.data)); r.close()
    assert z.testzip() is None
    filas = list(openpyxl.load_workbook(io.BytesIO(z.read("reporte_resultados.xlsx"))).active.iter_rows(min_row=2, values_only=True))
    return sorted(n for n in z.namelist() if n.endswith(".pdf")), filas

@contextlib.contextmanager
def registro():
    s = io.StringIO(); h = logging.StreamHandler(s); h.setFormatter(A.logjson.FormatoJSON())
    logging.getLogger().addHandler(h)
    try: yield s
    finally: logging.getLogger().removeHandler(h)

class Base(unittest.TestCase):
    def setUp(self):
        modo.update(red=False, demora=0.02, pico=0); A._login_intentos.clear(); A._empresas_cache.clear()
    def tearDown(self):
        modo["demora"] = 0
        for p in list(A.PROCESOS.values()):
            if p["estado"] == "en_curso": p["estado"] = "deteniendo"
        fin = time.time() + 10
        while any(p["estado"] in A.ACTIVOS for p in A.PROCESOS.values()) and time.time() < fin: time.sleep(0.02)
        for p in list(A.PROCESOS.values()): A.borrar_proceso(p)

class Procesos(Base):
    def test_cuatro_a_la_vez_sin_mezclarse(self):
        modo["demora"] = 0.05
        c, _ = entrar(); ids = []
        for n in range(1, 5):
            r = c.post("/api/iniciar", json={"casos": casos(12, str(n)), "empresa": f"0{n}"}); self.assertEqual(r.status_code, 200); ids.append(r.json["id"])
        self.assertEqual(c.get("/api/procesos").json["en_uso"], 4)
        r = c.post("/api/iniciar", json={"casos": casos(1), "empresa": "05"})
        self.assertEqual(r.status_code, 409); self.assertIn("4 procesos", r.json["error"])
        for n, pid in enumerate(ids, 1):
            esperar(c, pid); pdfs, filas = ver_zip(c, pid)
            self.assertEqual(len(pdfs), 12); self.assertTrue(all(p.startswith(f"CM_F{n}-") for p in pdfs))
            self.assertTrue(all(f[0].startswith(str(n)) for f in filas))
        self.assertLessEqual(modo["pico"], 12)

    def test_misma_empresa_no_se_repite(self):
        modo["demora"] = 0.1
        a, _ = entrar("ana"); b, _ = entrar("beto"); o, _ = entrar("caro", servidor="S2")
        self.assertEqual(a.post("/api/iniciar", json={"casos": casos(9)}).status_code, 200)
        self.assertEqual(b.post("/api/iniciar", json={"casos": casos(9)}).status_code, 409)
        self.assertEqual(o.post("/api/iniciar", json={"casos": casos(9)}).status_code, 200)

    def test_carrera_misma_empresa(self):
        modo["demora"] = 0.1
        cs = [entrar(f"u{i}")[0] for i in range(8)]; r = []
        hs = [threading.Thread(target=lambda c=c: r.append(c.post("/api/iniciar", json={"casos": casos(6)}).status_code)) for c in cs]
        [h.start() for h in hs]; [h.join() for h in hs]
        self.assertEqual(sorted(r), [200] + [409] * 7)

    def test_detener_reanudar_y_reintentar(self):
        modo["demora"] = 0.1
        c, _ = entrar(); lista = casos(20) + [{"NoCuenta": "9994", "NoFactura": "MALA"}]
        pid = c.post("/api/iniciar", json={"casos": lista}).json["id"]
        time.sleep(0.4); c.post("/api/detener", json={"id": pid}); e = esperar(c, pid)
        self.assertEqual(e["estado"], "detenido"); self.assertFalse(e["zip"]); self.assertLess(e["ok"], 20); self.assertGreater(e["ok"], 0)
        modo["demora"] = 0
        self.assertEqual(c.post("/api/reanudar", json={"id": pid}).status_code, 200); e = esperar(c, pid)
        self.assertEqual((e["estado"], e["ok"], e["err"]), ("terminado", 20, 1)); self.assertEqual(len(ver_zip(c, pid)[0]), 20)
        self.assertEqual(c.post("/api/reanudar", json={"id": pid}).status_code, 200); self.assertEqual(esperar(c, pid)["err"], 1)

    def test_nombres_repetidos_y_peligrosos(self):
        c, _ = entrar()
        lista = [{"NoCuenta": "10", "NoFactura": "F1"}, {"NoCuenta": "20", "NoFactura": "F1"}, {"NoCuenta": "10", "NoFactura": "F1"},
                 {"NoCuenta": "../../30", "NoFactura": "../../../etc/x"}, {"NoCuenta": "=1+1", "NoFactura": ""}]
        pid = c.post("/api/iniciar", json={"casos": lista}).json["id"]; e = esperar(c, pid)
        self.assertEqual(e["total"], 4); pdfs, filas = ver_zip(c, pid)
        self.assertIn("CM_F1.pdf", pdfs); self.assertIn("CM_F1_2.pdf", pdfs); self.assertEqual(len(pdfs), 4)
        self.assertFalse(any("/" in p for p in pdfs)); self.assertIn("=1+1", [f[0] for f in filas])

    def test_borrar_no_toca_lo_ajeno_ni_lo_activo(self):
        modo["demora"] = 0.1
        a, _ = entrar("ana"); b, _ = entrar("beto")
        pa = a.post("/api/iniciar", json={"casos": casos(9)}).json["id"]
        pb = b.post("/api/iniciar", json={"casos": casos(2), "empresa": "02"}).json["id"]; esperar(b, pb)
        self.assertEqual(a.post("/api/borrar", json={}).status_code, 404)
        self.assertEqual(a.post("/api/borrar", json={"id": pa}).status_code, 409)
        self.assertEqual(a.post("/api/borrar", json={"id": pb}).status_code, 404)
        for ruta in ("/api/estado", "/api/descargar-zip"): self.assertEqual(a.get(f"{ruta}?id={pb}").status_code, 404)
        self.assertEqual(a.post("/api/detener", json={"id": pb}).status_code, 404)
        self.assertEqual(len(b.get("/api/procesos").json["procesos"]), 1)

    def test_limpieza_a_los_tres_dias(self):
        c, _ = entrar(); ids = []
        for e in ("01", "02"):
            pid = c.post("/api/iniciar", json={"casos": casos(2), "empresa": e}).json["id"]; esperar(c, pid); ids.append(pid)
        A.PROCESOS[ids[0]]["tocado"] = time.time() - 3.01 * 86400; A.PROCESOS[ids[1]]["tocado"] = time.time() - 2.9 * 86400
        vieja = A.DOWNLOAD_DIR / "sesion_20260101_000000"; vieja.mkdir(); os.utime(vieja, (1, 1))
        A.limpiar_vencidos()
        self.assertNotIn(ids[0], A.PROCESOS); self.assertFalse((A.DOWNLOAD_DIR / ids[0]).exists())
        self.assertTrue((A.DOWNLOAD_DIR / ids[1]).exists()); self.assertFalse(vieja.exists())

    def test_reinicio_conserva_lo_hecho(self):
        c, _ = entrar(); pid = c.post("/api/iniciar", json={"casos": casos(4)}).json["id"]; esperar(c, pid)
        f = A.DOWNLOAD_DIR / pid / "proceso.json"; d = json.loads(f.read_text()); d.update(estado="en_curso", zip=None); d["res"].pop("0"); f.write_text(json.dumps(d))
        A.PROCESOS.clear(); A.recuperar_procesos()
        self.assertEqual(c.get(f"/api/estado?id={pid}").json["estado"], "interrumpido")
        c.post("/api/reanudar", json={"id": pid}); esperar(c, pid); self.assertEqual(len(ver_zip(c, pid)[0]), 4)

class Nube(Base):
    def test_b2(self):
        obj, dichos = {}, []
        from datetime import datetime, timedelta, timezone
        hoy = datetime.now(timezone.utc)
        class S3:
            def upload_file(s, f, b, k): obj[k, "v1"] = hoy
            def generate_presigned_url(s, *a, **k): return "https://nube.test/" + k["Params"]["Key"]
            def get_paginator(s, n): return s
            def paginate(s, Bucket, Prefix): return [{"Versions": [{"Key": k, "VersionId": v, "LastModified": t} for (k, v), t in list(obj.items()) if k.startswith(Prefix)]}]
            def delete_object(s, Bucket, Key, VersionId): obj.pop((Key, VersionId))
        orig = A.B2_OK, A._b2; A.B2_OK, A._b2 = True, S3
        try:
            c, _ = entrar(); pid = c.post("/api/iniciar", json={"casos": casos(1)}).json["id"]; esperar(c, pid)
            self.assertEqual(c.get(f"/api/descargar-zip?id={pid}").status_code, 302); self.assertEqual(len(obj), 1)
            c.post("/api/borrar", json={"id": pid}); self.assertEqual(len(obj), 0)
            viejo = hoy - timedelta(days=4)
            obj[A.B2_CARPETA + "x", "v"] = viejo; obj[A.B2_CARPETA + "nuevo", "v"] = hoy; obj["otro-programa.zip", "v"] = viejo
            A.limpiar_vencidos(); self.assertEqual({k for k, _ in obj}, {A.B2_CARPETA + "nuevo", "otro-programa.zip"})
            def malo(): raise RuntimeError("SignatureDoesNotMatch")
            A._b2 = malo
            with registro() as s:
                pid = c.post("/api/iniciar", json={"casos": casos(1)}).json["id"]; esperar(c, pid)
            self.assertEqual(len(ver_zip(c, pid)[0]), 1); self.assertIn("B2_APP_KEY no corresponde", s.getvalue())
        finally:
            A.B2_OK, A._b2 = orig

class Seguridad(Base):
    def test_ingreso_valida_siempre(self):
        c, r = entrar(clave="cualquiera"); self.assertEqual(r.status_code, 401); self.assertEqual(c.get("/api/procesos").status_code, 401)
        self.assertEqual(entrar(empresa="99")[1].status_code, 403)
        c, _ = entrar(); self.assertEqual(c.post("/api/iniciar", json={"casos": casos(1), "empresa": "99"}).status_code, 403)
        self.assertEqual(c.post("/api/auth/cambiar-empresa", json={"empresa": "99"}).status_code, 403)

    def test_bloqueo_y_red_caida(self):
        modo["red"] = True; A._cache_servidores_ts = time.time()
        for _ in range(7): self.assertEqual(entrar()[1].status_code, 502)      # la caída no gasta intentos
        modo["red"] = False
        self.assertEqual([entrar(clave="mala")[1].status_code for _ in range(6)], [401] * 5 + [429])

    def test_contrasena_no_queda_en_ningun_lado(self):
        with registro() as s:
            c, r = entrar(); entrar(clave=CLAVE + "x"); modo["red"] = True; entrar(); modo["red"] = False
            pid = c.post("/api/iniciar", json={"casos": casos(2)}).json["id"]; esperar(c, pid)
        galleta = c.get_cookie("cm_sesion").value
        cuerpo = galleta.lstrip(".").split(".")[0]; cuerpo = base64.urlsafe_b64decode(cuerpo + "=" * (-len(cuerpo) % 4))
        import zlib
        with contextlib.suppress(zlib.error): cuerpo = zlib.decompress(cuerpo)
        disco = b"".join(f.read_bytes() for f in (A.DOWNLOAD_DIR / pid).iterdir())
        for donde in (s.getvalue().encode(), cuerpo, disco): self.assertNotIn(CLAVE.encode(), donde)
        self.assertLess(len(galleta), 3500)
        for linea in s.getvalue().splitlines(): self.assertTrue({"level", "message"} <= set(json.loads(linea)))

    def test_5xx_con_causa(self):
        c, _ = entrar(); orig = A.preparar_casos
        def rompe(_): raise RuntimeError("disco lleno password=abc12345")
        A.preparar_casos = rompe
        try:
            with registro() as s: r = c.post("/api/iniciar", json={"casos": casos(1)})
        finally: A.preparar_casos = orig
        self.assertEqual(r.status_code, 500); d = [json.loads(x) for x in s.getvalue().splitlines() if '"error"' in x][0]
        self.assertEqual((d["status"], d["path"], d["user"], d["method"]), (500, "/api/iniciar", "ana", "POST"))
        self.assertIn("disco lleno", d["cause"]); self.assertNotIn("abc12345", s.getvalue()); self.assertIn(d["requestId"], r.json["error"])
        self.assertEqual(r.headers["X-Request-Id"], d["requestId"])

@unittest.skipIf(os.name == "nt", "gunicorn no corre en Windows")
class Arranque(unittest.TestCase):
    def correr(self, **env):
        p = subprocess.run([sys.executable, "-m", "gunicorn", "app:app", "-c", "gunicorn.conf.py"], cwd=TMP, env={**os.environ, **env},
                           capture_output=True, text=True, timeout=30)
        return p.returncode, [json.loads(x) for x in p.stdout.splitlines()]
    def test_puerto_malo_y_ocupado(self):
        cod, ls = self.correr(PORT="abc"); self.assertEqual(cod, 3); self.assertIn("ARRANQUE FALLIDO", ls[-1]["message"])
        s = socket.socket(); s.bind(("0.0.0.0", 0)); s.listen()
        cod, ls = self.correr(PORT=str(s.getsockname()[1])); s.close()
        self.assertNotEqual(cod, 0); self.assertTrue(any("ARRANQUE FALLIDO" in x["message"] and x["hint"] for x in ls))
    def test_carpeta_sin_escritura(self):
        d = Path(tempfile.mkdtemp())
        for f in ("app.py", "logjson.py", "gunicorn.conf.py"): shutil.copy(TMP / f, d)
        shutil.copytree(TMP / "fonts", d / "fonts"); (d / "downloads").write_text("no soy carpeta")
        p = subprocess.run([sys.executable, "-m", "gunicorn", "app:app"], cwd=d, env={**os.environ, "PORT": "18099"}, capture_output=True, text=True, timeout=30)
        self.assertEqual(p.returncode, 3); self.assertIn("ARRANQUE FALLIDO", p.stdout)
    def test_avisos_son_warn(self):
        p = subprocess.run([sys.executable, "-c", "import app"], cwd=TMP, env={**os.environ, "SECRET_KEY": "", "CM_API_KEY": ""}, capture_output=True, text=True, timeout=30)
        av = [json.loads(x) for x in p.stdout.splitlines()]
        av = [x for x in av if x["logger"] == "config"]
        self.assertTrue({"warn"} == {x["level"] for x in av} and all(x["hint"] for x in av)); self.assertTrue(any("SECRET_KEY" in x["message"] for x in av))

if __name__ == "__main__":
    unittest.main()

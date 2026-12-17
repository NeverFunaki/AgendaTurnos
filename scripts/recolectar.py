"""Ejecuta las actividades 3, 4 y 5 en tu equipo y guarda la evidencia REAL
en la carpeta evidencias/ (se crea al ejecutar).

Uso (desde la raíz del proyecto, con Docker Desktop iniciado):
    python scripts/recolectar.py
Con --sin-pausas no se detiene para que saques las capturas.
"""
import argparse
import datetime as dt
import json
import re
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
EVID = RAIZ / "evidencias"
CONTENEDOR = "agendaturnos-web"
URL = "http://localhost:8080"


def ejecutar(cmd, archivo=None):
    print(f"\n$ {' '.join(cmd)}")
    r = subprocess.run(cmd, cwd=RAIZ, stdout=subprocess.PIPE,
                       stderr=subprocess.STDOUT, text=True,
                       encoding="utf-8", errors="replace")
    print(r.stdout, end="")
    if archivo:
        (EVID / archivo).write_text(f"$ {' '.join(cmd)}\n{r.stdout}", encoding="utf-8")
    if r.returncode != 0:
        sys.exit(f"ERROR: el comando terminó con código {r.returncode}")
    return r.stdout


def pedir(ruta):
    try:
        with urllib.request.urlopen(URL + ruta, timeout=5) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, ""
    except (urllib.error.URLError, ConnectionError, TimeoutError) as e:
        return 0, str(e)


def medir(momento, archivo):
    salida = ejecutar(["docker", "stats", "--no-stream", CONTENEDOR], archivo)
    fila = re.split(r"\s{2,}", salida.strip().splitlines()[-1].strip())
    claves = ["id", "nombre", "cpu", "memoria", "mem_pct", "red", "bloque", "pids"]
    if len(fila) != len(claves):
        sys.exit("No se pudo interpretar la salida de docker stats")
    return {"momento": momento, "hora": dt.datetime.now().strftime("%H:%M:%S"),
            **dict(zip(claves, fila))}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sin-pausas", action="store_true")
    ap.add_argument("--solicitudes", type=int, default=30)
    ap.add_argument("--reposo", type=int, default=60, help="segundos sin solicitudes")
    a = ap.parse_args()
    if a.solicitudes < 20:
        ap.error("la pauta exige al menos 20 solicitudes")
    EVID.mkdir(exist_ok=True)
    (EVID / "capturas").mkdir(exist_ok=True)

    def pausa(texto):
        if not a.sin_pausas:
            input(f"\n>>> CAPTURA: {texto}  (Enter para continuar) ")

    ejecutar(["docker", "compose", "up", "-d", "--build", "--force-recreate", "--wait"],
             "compose_up.txt")
    pausa("06_compose_up")
    ejecutar(["docker", "compose", "ps"], "compose_ps.txt")
    pausa("07_compose_ps")

    m1 = medir("Recién iniciado", "stats_1.txt")
    pausa("11_stats_inicial")

    codigos = [pedir("/" if i % 2 == 0 else "/verificacion.html")[0]
               for i in range(a.solicitudes)]
    ok = codigos.count(200)
    print(f"\n{a.solicitudes} solicitudes enviadas, {ok} con HTTP 200")
    m2 = medir(f"Tras {a.solicitudes} solicitudes", "stats_2.txt")
    pausa("12_stats_carga")

    print(f"\nEsperando {a.reposo} s sin solicitudes...")
    time.sleep(a.reposo)
    m3 = medir(f"Tras {a.reposo} s de reposo", "stats_3.txt")
    pausa("13_stats_reposo")

    pausa("abre en el navegador http://localhost:8080 (08) y /verificacion.html (09)")
    accesos = []
    for ruta in ["/", "/verificacion.html", "/ruta-inexistente"]:
        codigo, _ = pedir(ruta)
        accesos.append({"ruta": ruta, "codigo": codigo})
        print(f"GET {ruta} -> {codigo}")
    time.sleep(1)
    logs = ejecutar(["docker", "logs", CONTENEDOR], "docker_logs.txt")
    pausa("10_docker_logs y 14_logs_rutas (busca ruta-inexistente)")

    datos = {"fecha": dt.datetime.now().strftime("%d-%m-%Y %H:%M"),
             "solicitudes": a.solicitudes, "respuestas_200": ok,
             "mediciones": [m1, m2, m3], "accesos": accesos, "logs": logs}
    (EVID / "datos.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2),
                                     encoding="utf-8")
    print(f"\nEvidencia guardada en {EVID}. El servicio sigue activo; "
          "para detenerlo: docker compose down")


if __name__ == "__main__":
    main()

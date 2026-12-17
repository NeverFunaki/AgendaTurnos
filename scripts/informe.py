"""Genera el informe Word con TUS datos (evidencias/datos.json) y capturas.

Uso:
    pip install python-docx
    python scripts/informe.py --nombre "Nombre Apellido" --repo https://github.com/usuario/AgendaTurnos
Opcional: --plantilla plantilla_IACC.docx (conserva encabezado y pie de la plantilla)
"""
import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

RAIZ = Path(__file__).resolve().parent.parent
EVID = RAIZ / "evidencias"
doc = None
pendientes = []
n_figura = n_tabla = 0


# ---------- formato: Arial 12 negrita en títulos, Arial 11 en el resto ----------
def fuente(estilo, tam, negrita=None):
    estilo.font.name = "Arial"
    estilo.font.size = Pt(tam)
    estilo.font.color.rgb = RGBColor(0, 0, 0)
    if negrita is not None:
        estilo.font.bold = negrita
        estilo.font.italic = False
    rpr = estilo.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for k in list(rfonts.attrib):
        del rfonts.attrib[k]
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(k), "Arial")


def preparar(plantilla):
    d = Document(plantilla) if plantilla else Document()
    if plantilla:
        cuerpo = d.element.body
        for el in list(cuerpo):
            if el.tag != qn("w:sectPr"):
                cuerpo.remove(el)
    nombres = [s.name for s in d.styles]
    for nombre, tipo in (("Heading 1", 1), ("Heading 2", 1), ("List Bullet", 1)):
        if nombre not in nombres:
            d.styles.add_style(nombre, tipo).base_style = d.styles["Normal"]
    fuente(d.styles["Normal"], 11)
    fuente(d.styles["List Bullet"], 11)
    for n in ("Heading 1", "Heading 2"):
        fuente(d.styles[n], 12, True)
        d.styles[n].paragraph_format.space_before = Pt(12)
        d.styles[n].paragraph_format.space_after = Pt(6)
        d.styles[n].paragraph_format.keep_with_next = True
    d.styles["Normal"].paragraph_format.space_after = Pt(6)
    d.styles["Normal"].paragraph_format.line_spacing = 1.15
    return d


def h1(t):
    doc.add_paragraph(t, style="Heading 1")


def h2(t):
    doc.add_paragraph(t, style="Heading 2")


def p(t):
    par = doc.add_paragraph(t)
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return par


def vineta(t):
    par = doc.add_paragraph(t, style="List Bullet")
    if par.style.paragraph_format.left_indent is None and not par.style.element.xpath(".//w:numPr"):
        par.text = "• " + t


def salto():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def bordes(tabla):
    pr = tabla._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{lado}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        b.append(e)
    pr.append(b)


def tabla(titulo, filas):
    global n_tabla
    n_tabla += 1
    doc.add_paragraph(f"Tabla {n_tabla}. {titulo}").paragraph_format.keep_with_next = True
    t = doc.add_table(rows=len(filas), cols=len(filas[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    bordes(t)
    for i, fila in enumerate(filas):
        for j, valor in enumerate(fila):
            c = t.cell(i, j)
            c.text = str(valor)
            c.paragraphs[0].paragraph_format.space_after = Pt(0)
            if i == 0:
                c.paragraphs[0].runs[0].bold = True
    doc.add_paragraph("Fuente: elaboración propia.")


def captura(prefijo, titulo):
    """Inserta evidencias/capturas/<prefijo>*.png|jpg; si falta, lo marca."""
    global n_figura
    carpeta = EVID / "capturas"
    archivos = sorted(f for f in carpeta.glob(f"{prefijo}*")
                      if f.suffix.lower() in (".png", ".jpg", ".jpeg"))
    n_figura += 1
    doc.add_paragraph(f"Figura {n_figura}. {titulo}").paragraph_format.keep_with_next = True
    if not archivos:
        pendientes.append(f"{prefijo}: {titulo}")
        r = doc.add_paragraph().add_run(f"[PENDIENTE: captura {prefijo}]")
        r.bold = True
        r.font.color.rgb = RGBColor(0xC0, 0, 0)
    for f in archivos:
        doc.add_picture(str(f), width=Cm(15))
    doc.add_paragraph("Fuente: captura propia.")


# ---------- lectura de la evidencia ----------
def numero(texto):
    return float(re.match(r"[\d.]+", texto.strip()).group())


def mib(texto):
    """'9.5MiB / 7.6GiB' -> 9.5"""
    uso = texto.split("/")[0].strip()
    factor = {"B": 1 / 1048576, "KiB": 1 / 1024, "MiB": 1, "GiB": 1024}
    return numero(uso) * factor[re.sub(r"[\d.\s]", "", uso)]


def analizar_logs(texto):
    accesos, avisos, errores = [], [], []
    for linea in texto.splitlines()[1:]:
        m = re.search(r'^(\S+) .*?"(\w+) (\S+) [^"]*" (\d{3}) .*"([^"]*)"\s+"[^"]*"$', linea)
        if m:
            ip, metodo, ruta, cod, agente = m.groups()
            accesos.append({"ip": ip, "ruta": ruta, "codigo": int(cod), "agente": agente,
                            "linea": linea,
                            "health": ip == "127.0.0.1" and agente.startswith("Wget")})
        elif re.search(r"\[warn\]", linea):
            avisos.append(linea)
        elif re.search(r"\[(error|crit|alert|emerg)\]", linea):
            errores.append(linea)
    return accesos, avisos, errores


def main():
    global doc
    ap = argparse.ArgumentParser()
    ap.add_argument("--nombre", required=True)
    ap.add_argument("--repo", required=True)
    ap.add_argument("--plantilla")
    a = ap.parse_args()
    ruta_datos = EVID / "datos.json"
    if not ruta_datos.exists():
        sys.exit("Falta evidencias/datos.json. Ejecuta primero scripts/recolectar.py")
    d = json.loads(ruta_datos.read_text(encoding="utf-8"))
    m1, m2, m3 = med = d["mediciones"]
    accesos, avisos, errores = analizar_logs(d["logs"])
    health = [x for x in accesos if x["health"]]
    e404 = [x for x in accesos if x["codigo"] == 404]
    e5xx = [x for x in accesos if x["codigo"] >= 500]
    otros_err = [e for e in errores if "ruta-inexistente" not in e]
    n200 = sum(x["codigo"] == 200 for x in accesos)
    cpu = [numero(m["cpu"]) for m in med]
    mem = [mib(m["memoria"]) for m in med]
    pids = [int(m["pids"]) for m in med]
    var_mem = (mem[2] - mem[0]) / mem[0] * 100
    fallos = d["solicitudes"] - d["respuestas_200"]
    doc = preparar(a.plantilla)

    # ---------- portada e índice ----------
    for _ in range(5):
        doc.add_paragraph()
    for texto, estilo in (("AgendaTurnos: portafolio técnico CI/CD", "Heading 1"),
                          ("Tarea Unidad 3 (Semana 8), DevOps DEVPS1301", None),
                          (a.nombre, None), ("Instituto IACC", None),
                          (dt.date.today().strftime("%d-%m-%Y"), None)):
        doc.add_paragraph(texto, style=estilo).alignment = WD_ALIGN_PARAGRAPH.CENTER
    salto()
    h1("Índice")
    for t in ("Introducción", "Actividad 1. Diseño del pipeline CI/CD",
              "Actividad 2. Implementación y despliegue controlado",
              "Actividad 3. Análisis de logs y métricas", "Actividad 4. Desempeño con docker stats",
              "Actividad 5. Estabilidad operativa mediante logs",
              "Actividad 6. Mejoras basadas en el monitoreo", "Conclusiones",
              "Referencias bibliográficas", "Repositorio y archivos entregados"):
        doc.add_paragraph(t)
    salto()

    h1("Introducción")
    p("AgendaTurnos es un portal web estático de información y solicitud de horas médicas. "
      "El caso describe publicaciones manuales que provocaron archivos desactualizados, respuestas "
      "404 y cortes breves. Para responder, se sirvió el portal con Nginx en Docker, se automatizó "
      "la validación y el despliegue simulado con GitHub Actions y se evaluó el contenedor con "
      "docker logs y docker stats. El formulario es demostrativo y no se usan API, base de datos "
      "ni infraestructura externa.")

    # ---------- actividad 1 ----------
    h1("Actividad 1. Diseño del pipeline CI/CD")
    p("El flujo va desde el cambio de código hasta la verificación del servicio:")
    p("Cambio y commit → push o pull request → Build → Test → Deploy (solo push en main) → "
      "verificacion.html → docker compose down")
    tabla("Jobs, validaciones y condiciones de bloqueo", [
        ["Job", "Steps principales", "Qué valida", "Impide continuar"],
        ["build", "checkout, compose config, docker build, docker save, upload-artifact",
         "Que Compose sea válido y la imagen se construya", "Error de sintaxis o de construcción"],
        ["test", "checkout, grep de contenido, download-artifact, docker run, curl",
         "Archivos y secciones, verificacion.html y respuesta 404", "Cualquier comprobación con código distinto de 0"],
        ["deploy", "compose up --wait, compose ps, curl, logs, stats, compose down",
         "Que la imagen probada quede healthy y responda", "Test fallido, evento distinto de push o rama distinta de main"],
    ])
    p("La imagen se construye una sola vez, se etiqueta con el SHA del commit y se transfiere como "
      "artefacto, de modo que se despliega exactamente la versión probada (GitHub, s. f.).")
    h2("Workflow .github/workflows/ci-cd.yml")
    wf = doc.add_paragraph((RAIZ / ".github/workflows/ci-cd.yml").read_text(encoding="utf-8"))
    wf.paragraph_format.line_spacing = 1.0
    h2("Dockerfile")
    doc.add_paragraph((RAIZ / "Dockerfile").read_text(encoding="utf-8"))
    h2("compose.yaml")
    doc.add_paragraph((RAIZ / "compose.yaml").read_text(encoding="utf-8"))

    # ---------- actividad 2 ----------
    h1("Actividad 2. Implementación y despliegue controlado")
    p("Se trabajó en una rama, se abrió un pull request hacia main (ejecuta build y test) y luego "
      "se integró, lo que generó el push a main que además ejecuta deploy.")
    captura("01", "Historial de ejecuciones del workflow")
    captura("02", "Resumen de la ejecución asociada al pull request")
    captura("15", "Resumen de la ejecución por push en main")
    captura("03", "Detalle de steps del job build")
    captura("04", "Detalle de steps del job test")
    captura("05", "Detalle de steps del job deploy")
    p("needs: build impide probar una imagen que no se construyó y needs: test impide desplegar una "
      "versión que no aprobó las pruebas. La condición if del job deploy exige además que el evento "
      "sea push y la rama main, por lo que en un pull request el job aparece omitido. Los pasos de "
      "limpieza usan if: always() para no dejar contenedores activos ante un fallo.")
    h2("Evidencia local")
    captura("06", "docker compose up -d")
    captura("07", "docker compose ps")
    captura("08", "Portal en http://localhost:8080")
    captura("09", "Respuesta de http://localhost:8080/verificacion.html")
    incid = EVID / "incidencias.txt"
    if incid.exists():
        h2("Incidencias y correcciones")
        p(incid.read_text(encoding="utf-8-sig"))
        captura("16", "Ejecución fallida analizada")

    # ---------- actividad 3 ----------
    h1("Actividad 3. Análisis de logs y métricas del contenedor")
    captura("10", "Salida de docker logs")
    captura("11", "Salida de docker stats --no-stream")
    tabla("Datos observados en el contenedor agendaturnos-web", [
        ["Dato", "Valor observado", "Fuente"],
        ["Solicitudes registradas", f"{len(accesos)} ({len(health)} del healthcheck)", "docker logs"],
        ["Respuestas 200 / 404 / 5xx", f"{n200} / {len(e404)} / {len(e5xx)}", "docker logs"],
        ["Advertencias / errores", f"{len(avisos)} / {len(errores)}", "docker logs"],
        ["CPU", m1["cpu"], "docker stats"], ["Memoria", f'{m1["memoria"]} ({m1["mem_pct"]})', "docker stats"],
        ["Red (entrada / salida)", m1["red"], "docker stats"],
        ["I/O de bloque", m1["bloque"], "docker stats"], ["PIDs", m1["pids"], "docker stats"],
    ])
    p("Las métricas de la tabla corresponden a la primera medición y el conteo de logs a todo el "
      "periodo observado. docker logs muestra qué ocurrió (solicitudes, códigos de estado y mensajes "
      "de Nginx), mientras que docker stats muestra cuánto consume el contenedor en un instante "
      "(Docker, s. f.-a; Docker, s. f.-b). Al relacionarlos se puede distinguir un fallo funcional, "
      "visible en los logs, de una presión de recursos, visible en las métricas.")

    # ---------- actividad 4 ----------
    h1("Actividad 4. Determinación del desempeño mediante docker stats")
    captura("12", "Medición después de las solicitudes")
    captura("13", "Medición después del periodo de reposo")
    tabla("Comparación de las tres mediciones", [
        ["Momento", "Hora", "CPU", "Memoria", "Red E/S", "Bloque E/S", "PIDs"]] + [
        [m["momento"], m["hora"], m["cpu"], m["memoria"].split("/")[0], m["red"], m["bloque"], m["pids"]]
        for m in med])
    p(f"Se enviaron {d['solicitudes']} solicitudes y {d['respuestas_200']} respondieron HTTP 200. "
      f"La CPU varió entre {min(cpu):.2f} % y {max(cpu):.2f} %. La memoria pasó de {mem[0]:.2f} MiB a "
      f"{mem[1]:.2f} MiB tras la carga y a {mem[2]:.2f} MiB en reposo "
      f"(variación de {var_mem:+.1f} % entre la primera y la última medición). "
      f"Los PIDs fueron {pids[0]}, {pids[1]} y {pids[2]}.")
    if fallos or e5xx or otros_err:
        juicio = "presenta señales de degradación que deben investigarse, porque hubo solicitudes fallidas o errores del servidor"
    elif var_mem > 25 or max(cpu) > 50:
        juicio = "requiere mayor observación, porque el consumo varió de forma apreciable"
    else:
        juicio = "es consistente durante el periodo observado, sin señales de degradación"
    p(f"Conclusión: el desempeño {juicio}. Tres muestras puntuales no permiten descartar fugas de "
      "memoria ni anticipar el comportamiento con mayor concurrencia.")
    alerta_mem = max(mem) * 1.5
    alerta_cpu = max(5.0, max(cpu) * 3)
    p(f"Criterio preliminar de alerta: revisar el servicio si la memoria supera {alerta_mem:.1f} MiB "
      f"(150 % del máximo observado) o la CPU supera {alerta_cpu:.1f} % (el mayor entre 5 % y tres "
      "veces el máximo observado) en tres mediciones consecutivas separadas por un minuto. Su "
      "validación requiere una línea base y un conjunto mayor de observaciones comparables.")

    # ---------- actividad 5 ----------
    h1("Actividad 5. Examen de la estabilidad operativa mediante logs")
    captura("14", "Registro de la ruta inexistente en docker logs")
    esperado = {"/": 200, "/verificacion.html": 200, "/ruta-inexistente": 404}
    tabla("Accesos controlados", [["Ruta", "Esperado", "Obtenido"]] + [
        [x["ruta"], esperado[x["ruta"]], x["codigo"]] for x in d["accesos"]])
    relacionadas = [l for l in d["logs"].splitlines() if "ruta-inexistente" in l]
    p("Registros asociados a la ruta inexistente:")
    for linea in relacionadas or ["No se encontró el registro en la salida de docker logs."]:
        doc.add_paragraph(linea)
    coincide = all(x["codigo"] == esperado[x["ruta"]] for x in d["accesos"])
    tabla("Evento, interpretación y decisión", [
        ["Evento observado", "Interpretación", "Decisión operativa"],
        [f"Accesos controlados {'con' if coincide else 'sin'} los códigos esperados",
         "El servicio responde según lo previsto" if coincide else "Comportamiento distinto al previsto",
         "Mantener la versión" if coincide else "No aprobar y revisar la causa"],
        [f"{len(e404)} respuesta(s) 404", "La ruta solicitada no existe; el 404 provocado no es caída del servicio",
         "Vigilar 404 sobre rutas que sí deberían existir"],
        [f"{len(health)} solicitud(es) del healthcheck", "Repetición periódica esperada, no tráfico de usuarios",
         "Diferenciarlas al analizar los logs"],
        [f"{len(avisos)} advertencia(s), {len(otros_err)} error(es) ajenos a la prueba y {len(e5xx)} 5xx",
         "Sin indicios de inestabilidad" if not (avisos or otros_err or e5xx) else "Hay mensajes que deben revisarse",
         "Continuar observando" if not (avisos or otros_err or e5xx) else "Analizar cada mensaje antes de aprobar"],
    ])
    if avisos or otros_err:
        p("Mensajes que requieren revisión:")
        for linea in (avisos + otros_err)[:10]:
            doc.add_paragraph(linea)
    p("Son consistentes con estabilidad las respuestas 200 repetidas en las rutas válidas, un 404 solo "
      "en la ruta inexistente y la ausencia de reinicios. Indicarían degradación o indisponibilidad "
      "las respuestas 5xx, los errores repetidos, los reinicios del contenedor, el estado unhealthy "
      "o las solicitudes sin respuesta. La conclusión se limita al periodo observado.")

    # ---------- actividad 6: solo mejoras respaldadas por la evidencia ----------
    h1("Actividad 6. Propuesta de mejoras basada en el monitoreo")
    mejoras = []  # (título, evidencia, cambio, beneficio, verificación)
    if fallos or e5xx or otros_err or avisos:
        mejoras.append(("Corregir los errores detectados",
                        f"{fallos} solicitudes fallidas, {len(e5xx)} 5xx, {len(otros_err)} errores y {len(avisos)} advertencias",
                        "Analizar cada mensaje, corregir la causa y agregar una prueba en el job test",
                        "Evitar que el fallo llegue a main", "Repetir recolectar.py y comparar los conteos"))
    mejoras.append(("Limitar memoria y CPU del contenedor",
                    f"Máximo observado de {max(mem):.1f} MiB; el límite mostrado es {m1['memoria'].split('/')[1].strip()}",
                    f"Definir mem_limit ({max(64, round(max(mem) * 4))}m) y cpus en compose.yaml",
                    "Impedir que una anomalía agote los recursos del equipo",
                    "docker stats debe mostrar el nuevo límite y el portal seguir respondiendo 200"))
    if health:
        mejoras.append(("Separar el ruido del healthcheck en los logs",
                        f"{len(health)} de {len(accesos)} accesos registrados son del healthcheck",
                        "Crear una ruta /salud en Nginx con access_log off y usarla en HEALTHCHECK",
                        "Logs más claros para detectar errores reales",
                        "docker logs no debe mostrar accesos de Wget desde 127.0.0.1"))
    if e404:
        mejoras.append(("Página 404 propia y verificación de enlaces",
                        f"{len(e404)} respuesta(s) 404 registradas; el caso reporta 404 tras los cambios",
                        "Configurar error_page 404 con enlace al inicio y revisar en test que los enlaces internos existan",
                        "Orientar al usuario y bloquear enlaces rotos antes del despliegue",
                        "curl a una ruta inexistente mantiene 404 y un enlace roto hace fallar test"))
    mejoras.append(("Rotar los logs del contenedor",
                    f"{len(d['logs'].splitlines()) - 1} líneas acumuladas en una sesión corta y compose.yaml sin límite",
                    "Configurar logging con max-size y max-file en compose.yaml",
                    "Controlar el uso de disco conservando historial reciente",
                    "docker inspect debe mostrar las opciones de rotación"))
    if max(pids) > 5:
        mejoras.append(("Ajustar los procesos de Nginx",
                        f"Hasta {max(pids)} PIDs para un sitio estático",
                        "Fijar worker_processes en 2 mediante una configuración propia",
                        "Reducir memoria y procesos innecesarios",
                        "Comparar PIDs y memoria en una nueva medición"))
    mejoras.append(("Conservar la evidencia de cada despliegue",
                    "Los logs y métricas del job deploy quedan solo en la consola de la ejecución",
                    "Guardar logs y stats en archivos y publicarlos con upload-artifact",
                    "Aprobar versiones con evidencia descargable y comparable",
                    "Cada ejecución en main debe tener el artefacto adjunto"))
    for i, (titulo, ev, cambio, beneficio, verif) in enumerate(mejoras, 1):
        prioridad = "Alta" if i <= 2 else "Media" if i <= 4 else "Baja"
        h2(f"Mejora {i} (prioridad {prioridad}): {titulo}")
        for etiqueta, texto in (("Evidencia", ev), ("Cambio", cambio), ("Beneficio", beneficio),
                                ("Verificación", verif)):
            vineta(f"{etiqueta}: {texto}.")

    h1("Conclusiones")
    p("El repositorio integra diseño, ejecución y monitoreo: cada cambio se construye y prueba antes "
      "de poder desplegarse, y solo main ejecuta el deploy simulado. En el periodo observado el "
      f"desempeño {juicio}. Las mejoras propuestas parten de esa evidencia y deben confirmarse con "
      "nuevas mediciones comparables.")

    h1("Referencias bibliográficas")
    for r in (
        "Docker. (s. f.-a). docker container logs. Docker Docs. https://docs.docker.com/reference/cli/docker/container/logs/",
        "Docker. (s. f.-b). docker container stats. Docker Docs. https://docs.docker.com/reference/cli/docker/container/stats/",
        "Docker. (s. f.-c). Compose file reference. Docker Docs. https://docs.docker.com/reference/compose-file/",
        "GitHub. (s. f.). Workflow syntax for GitHub Actions. GitHub Docs. https://docs.github.com/en/actions/reference/workflows-and-actions/workflow-syntax",
        "Nginx. (s. f.). Configuring logging. NGINX Documentation. https://docs.nginx.com/nginx/admin-guide/monitoring/logging/",
    ):
        par = doc.add_paragraph(r)
        par.paragraph_format.left_indent = Cm(1.27)
        par.paragraph_format.first_line_indent = Cm(-1.27)

    h1("Repositorio y archivos entregados")
    p(f"Repositorio público: {a.repo}")
    p("Se adjunta el proyecto comprimido, sin carpetas de caché ni credenciales.")

    salida = RAIZ / "informe"
    salida.mkdir(exist_ok=True)
    destino = salida / (a.nombre.strip().replace(" ", "_") + "_Tarea8.docx")
    doc.save(destino)
    print(f"Informe generado: {destino}")
    if pendientes:
        print(f"\nFaltan {len(pendientes)} capturas en evidencias/capturas/:")
        for x in pendientes:
            print("  -", x)


if __name__ == "__main__":
    main()

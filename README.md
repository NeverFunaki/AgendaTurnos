# AgendaTurnos

Portal web estático de información y solicitud de horas médicas, servido con Nginx en Docker.
Proyecto académico (DevOps, IACC). El formulario no envía ni guarda datos.

## Ejecución local

Requisitos: Git y Docker Desktop iniciado.

```bash
docker compose up -d --build
docker compose ps
curl http://localhost:8080/verificacion.html    # en PowerShell: curl.exe
docker logs agendaturnos-web
docker stats --no-stream agendaturnos-web
docker compose down
```

Portal: http://localhost:8080

## Estructura

| Ruta | Contenido |
|---|---|
| `src/` | index.html, styles.css, verificacion.html |
| `Dockerfile`, `compose.yaml` | Imagen y servicio (puerto 8080) |
| `.github/workflows/ci-cd.yml` | Pipeline build, test y deploy simulado |
| `scripts/` | Recolección de evidencias, informe y empaquetado |

## Pipeline

- `push` y `pull_request` hacia `main`: ejecutan **build** y **test**.
- `push` a `main`: además ejecuta **deploy** (simulado en el runner, depende de test).

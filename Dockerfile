# Imagen base: rama estable de Nginx sobre Alpine (liviana)
FROM nginx:1.30-alpine

# Contenido estático del portal
COPY src/ /usr/share/nginx/html/

EXPOSE 80

# El contenedor se declara "healthy" solo si la ruta de verificación responde
HEALTHCHECK --interval=30s --timeout=3s --start-period=5s --start-interval=1s --retries=3 \
  CMD wget -q -O /dev/null http://127.0.0.1/verificacion.html || exit 1

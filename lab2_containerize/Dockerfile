FROM nginx:alpine
COPY html/ /usr/share/nginx/html/
HEALTHCHECK --interval=10s --timeout=2s --retries=3 CMD wget -q -O- http://localhost/ || exit 1

# pyiviewcad XKT viewer: Node.js server + the pg package (PostgreSQL users and shared views)
FROM node:22-slim
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci --omit=dev
COPY server.mjs ./
COPY db ./db
COPY viewer ./viewer
ENV PORT=3002
EXPOSE 3002
VOLUME /app/models
# database (login + sharing): -e PGHOST=... -e PGPORT=5432 -e PGDATABASE=httpdjcp1_xkt -e PGUSER=httpdjcp1_xkt -e PGPASSWORD=...
# without a database the site is open, or HTTP Basic: -e WEB_USER=ali -e PYIVIEWCAD_WEB_PASSWORD=...
CMD ["sh", "-c", "node server.mjs --models /app/models --host 0.0.0.0 --port ${PORT} ${WEB_USER:+--user $WEB_USER}"]

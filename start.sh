#!/bin/sh
# pyiviewcad XKT viewer: start (Linux / macOS).  Optional environment variables:
#   PORT (3002)   MODELS (./models)   HOST (0.0.0.0)   database: PG* in .env (login + sharing); else optional
#   WEB_USER and PYIVIEWCAD_WEB_PASSWORD (HTTP Basic password)
cd "$(dirname "$0")" || exit 1
exec node server.mjs --models "${MODELS:-./models}" --port "${PORT:-3002}" --host "${HOST:-0.0.0.0}" ${WEB_USER:+--user "$WEB_USER"}

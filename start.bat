@echo off
rem pyiviewcad XKT viewer: start (Windows).  Optional environment variables:
rem   PORT (3002)   MODELS (models)   database: PG* in .env (login + sharing); else optional
rem   WEB_USER and PYIVIEWCAD_WEB_PASSWORD (HTTP Basic password)
cd /d "%~dp0"
if "%PORT%"=="" set PORT=3002
if "%MODELS%"=="" set MODELS=models
if "%WEB_USER%"=="" (
  node server.mjs --models "%MODELS%" --port %PORT% --host 0.0.0.0
) else (
  node server.mjs --models "%MODELS%" --port %PORT% --host 0.0.0.0 --user "%WEB_USER%"
)

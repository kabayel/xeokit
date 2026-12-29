# XKT Model Viewer

[Türkçe](README_TR.md) | **English** | [Русский](README_RU.md)

A **web viewer and server** that shows xeokit `.xkt` models in the browser, and an **Excel add-in** (K-Tech_addons) that opens this viewer next to Excel and links Excel rows with the 3D model in both directions.

- **Server** (`server.mjs`): a single-file HTTP server written for Node.js. It serves the `.xkt` files of a folder tree, the viewer page and the Excel add-in's files. With PostgreSQL connected it also offers user login, an administration page and view sharing.
- **Viewer** (`viewer/`): a page built on the xeokit SDK. File picking, model tree, grouping, colouring, hide / isolate, measuring, section box, attribute tables, export to Excel and shared views. The interface is available in Turkish, English and Russian.
- **Excel add-in** (`addin-xll/`, `viewer/addin/`): select rows in Excel and their components are shown in the model; select a component in the model and its Excel rows are selected. It colours the model by the fill colour of the rows' cells and writes model attribute values back into Excel.

Version: **1.2.4** (the server and the add-in share the same version number).

> The add-in's ribbon buttons and messages, `kur.bat` and the server's error messages are in Turkish only. This document quotes them as they appear on screen, with the English meaning next to them. The viewer's own labels are given as they appear in its English interface.

---

## Contents

- [Architecture](#architecture)
- [Repository layout](#repository-layout)
- [Server](#server)
  - [Requirements](#requirements)
  - [Quick start (local development)](#quick-start-local-development)
  - [Operating modes](#operating-modes)
  - [Command-line options](#command-line-options)
  - [Environment variables and `.env`](#environment-variables-and-env)
  - [Models folder and the files the server writes](#models-folder-and-the-files-the-server-writes)
  - [Database](#database)
  - [Users and administration](#users-and-administration)
  - [Sessions and security](#sessions-and-security)
  - [Deployment](#deployment)
  - [API summary](#api-summary)
  - [Server troubleshooting](#server-troubleshooting)
- [Excel add-in](#excel-add-in)
  - [What it does](#what-it-does)
  - [Distribution paths](#distribution-paths)
  - [XLL add-in: installation](#xll-add-in-installation)
  - [XLL add-in: usage](#xll-add-in-usage)
  - [The Model verisi group](#the-model-verisi-group)
  - [Matching rules and limits](#matching-rules-and-limits)
  - [Updating and removing](#updating-and-removing)
  - [Office Add-in (manifest) path](#office-add-in-manifest-path)
  - [Templates and the `Ayarlar` sheet](#templates-and-the-ayarlar-sheet)
  - [Add-in troubleshooting](#add-in-troubleshooting)
  - [Building the add-in](#building-the-add-in)
- [Tests](#tests)
- [Making a release](#making-a-release)
- [Detailed documents](#detailed-documents)
- [License](#license)

---

## Architecture

```mermaid
flowchart LR
  subgraph PC["User's computer"]
    B["Browser<br/>viewer (viewer/)"]
    subgraph X["Excel"]
      XLL["K-Tech_addons.xll<br/>Model tab"]
      WV["WebView2 pane<br/>viewer"]
      XLL <--> WV
    end
  end
  subgraph S["Server"]
    N["server.mjs<br/>Node.js"]
    M[("models/<br/>.xkt files")]
    DB[("PostgreSQL<br/>users, sessions,<br/>shared views")]
    N --> M
    N --> DB
  end
  B -- "HTTP(S)" --> N
  WV -- "HTTP(S)" --> N
```

- The viewer page requests model files from the server by opaque ids (`/api/xkt/<id>`). The server only serves files from the folder tree it scanned itself and never accepts a file path.
- The Excel add-in opens the same viewer in Excel's right-hand pane and carries selection messages between Excel and the page. Matching goes through the server's **attribute index**: it knows which key value is in which model file, so only the files needed are loaded.
- The `.xkt` files are never changed. Values added from Excel are kept as separate, temporary attributes (`Excel · Status`).

## Repository layout

| Path | Contents |
|---|---|
| `server.mjs` | The whole server: file serving, login, administration, sharing, attribute index, templates |
| `db/` | Server modules: schema (`schema.mjs`), password hashes, login throttle, e-mail, shared views, attribute index, `.env` loader, user tool (`user.mjs`) |
| `db/init/*.sql` | Database schema; the server applies it in name order at every start |
| `viewer/` | Viewer page (`index.html`), login, administration and install pages, `lib/` (xeokit SDK and page modules), `i18n.js` |
| `viewer/addin/` | Office Add-in manifest and task pane page; under `dist/` the downloadable package of the XLL add-in (`K-Tech_addons.zip`, `version.txt`) |
| `addin-xll/` | C# source of the XLL add-in (Excel-DNA, .NET Framework 4.8), `kur.bat`, `kaldir.bat`, `guncelle.ps1`, `build.bat`, tests |
| `test/` | Node tests (`node --test`) |
| `docs/` | Detailed documents (in Turkish): [`sunucu.md`](docs/sunucu.md) (server), [`excel-eklentisi.md`](docs/excel-eklentisi.md) (Excel add-in) |
| `docker-compose.yml` | PostgreSQL 17 for development |
| `Dockerfile` | Docker image of the server |
| `start.bat`, `start.sh` | Scripts that start the server from environment variables |

---

## Server

### Requirements

- **Node.js 20.12 or later.** The server uses only Node.js's own modules.
- **npm packages** (`npm install`): `pg` (PostgreSQL) and `nodemailer` (e-mail). Needed only in database mode; without a database no package is needed.
- **PostgreSQL** (optional): for login, administration and sharing. In development `docker-compose.yml` starts PostgreSQL 17.
- **SMTP server** (optional): to e-mail new users and reset passwords. Without one the administration page shows the password to the administrator instead.

### Quick start (local development)

```bash
# 1. Packages
npm install

# 2. The .env file (not in the repository; example below)
#    fill in POSTGRES_PASSWORD and the PG* values

# 3. PostgreSQL (Docker Desktop must be running). The db/init/ schema is created on the first start.
docker compose up -d

# 4. The first administrator
node db/user.mjs add admin --name "Administrator" --email admin@company.com --admin

# 5. The server (with the .xkt files in the models/ folder)
node server.mjs --models models
```

Open `http://127.0.0.1:3002` in the browser and log in.

A `.env` example for development (matches `docker-compose.yml`; choose your own password):

```ini
# docker compose sets up the database with this password
POSTGRES_PASSWORD=change-me

# the server's connection
PGHOST=127.0.0.1
PGPORT=5433
PGDATABASE=httpdjcp1_xkt
PGUSER=httpdjcp1_xkt
PGPASSWORD=change-me

# optional: e-mail
SMTP_HOST=smtp.company.com
SMTP_PORT=587
SMTP_SECURE=false
SMTP_USER=notify@company.com
SMTP_PASS=...
SMTP_FROM=XKT Viewer <notify@company.com>
```

> `docker-compose.yml` publishes the database only on `127.0.0.1:5433` (5432 is left to another container). The data stays in the `xkt-pgdata` volume: `docker compose down` keeps it, `docker compose down -v` deletes it.

### Operating modes

Depending on how it is configured at start, the server runs in one of three modes:

| Mode | When | Behaviour |
|---|---|---|
| **Database** | `.env` (or the environment) has the `PG*` values | Every visitor logs in first (`/login`). The administration page (`/admin`), shared views, per-user Excel lists and session management are available. |
| **HTTP Basic** | No database, `--user` given | The whole site is protected by one user name and password (`--password` or `PYIVIEWCAD_WEB_PASSWORD`). No login page, sharing or administration. This protection also closes the `/addin/` files, so it is not recommended with the Excel add-in. |
| **Awaiting setup** | No database, no `--user` | Every page shows the install wizard (`/install`). |

**Install wizard** (`/install`): tries the database and e-mail settings on the page, then writes them to `.env`, creates the tables and the first administrator account, and switches the running server to database mode without a restart. On hosting panels (Plesk, cPanel) this is the easiest way to set up.

### Command-line options

```
node server.mjs --models <folder> [--port 3002] [--host 127.0.0.1]
                [--user <name>] [--password <password>]
                [--settings <file.json>] [--index <file.json>] [--updates <file.json>]
                [--users <folder>] [--env <file>]
```

| Option | Default | Description |
|---|---|---|
| `--models` | `.` (working directory) | Folder of the `.xkt` files. Sub folders are scanned (e.g. `DKS/G0-A71/*.xkt`). |
| `--port` | the `PORT` environment variable, else `3002` | Port to listen on. If not a number it is taken as a named pipe / socket path (iisnode). |
| `--host` | `127.0.0.1` | Address to listen on. `0.0.0.0` for network access (`npm start` uses this). |
| `--user`, `--password` | — | HTTP Basic protection (only without a database). The password can also come from `PYIVIEWCAD_WEB_PASSWORD`. |
| `--settings` | `<models>/viewer-settings.json` | Key attributes and the add-in catalog setting |
| `--index` | `<models>/attribute-index.json` | Attribute index file |
| `--updates` | `<models>/attribute-updates.json` | Tables added from Excel, in the mode without a database |
| `--users` | `USERS_DIR`, else `public/` next to `server.mjs` | User folders in database mode (`<folder>/<user>/attribute-updates.json`) |
| `--env` | `.env` next to `server.mjs` | Another settings file (the tests start the server with their own) |

`npm start` runs: `node server.mjs --models models --host 0.0.0.0`.

### Environment variables and `.env`

At start the server reads the `.env` file next to `server.mjs` (`KEY=value`, quoted values, `#` comments). A variable already set in the environment takes precedence over the one in `.env`.

| Variable | Used by | Description |
|---|---|---|
| `PGHOST`, `PGPORT`, `PGDATABASE`, `PGUSER`, `PGPASSWORD`, `PGSSLMODE` | server, `db/user.mjs` | PostgreSQL connection. When given, database mode is on. |
| `POSTGRES_PASSWORD` | `docker-compose.yml` | Password of the development database (required) |
| `SMTP_HOST`, `SMTP_PORT`, `SMTP_SECURE`, `SMTP_USER`, `SMTP_PASS`, `SMTP_FROM` | server | E-mail. Without `SMTP_HOST` no e-mail is sent and the password is shown to the administrator. |
| `PORT` | server | The port when `--port` is not given |
| `PYIVIEWCAD_WEB_PASSWORD` | server | HTTP Basic password (instead of `--password`) |
| `USERS_DIR` | server | User folders when `--users` is not given |
| `XKT_PASSWORD` | `db/user.mjs` | Gives the password to `add` / `passwd` without asking |
| `XKT_TEST_PGHOST`, `XKT_TEST_PGPORT`, `XKT_TEST_PGUSER`, `XKT_TEST_PGPASSWORD` | tests | Connection of the database tests ([Tests](#tests)) |

`.env` is not committed (`.gitignore`). It holds passwords; on the server keep it readable by the application only.

### Models folder and the files the server writes

Next to the `.xkt` files the models folder (`--models`) holds these files:

| File | Contents |
|---|---|
| `viewer-settings.json` | `keyAttributes` (the key attribute names used for Excel matching) and `addin.store` (network path of the Office Add-in catalog). Re-read on every request. |
| `attribute-index.json` | Attribute index: which key value is in which model file. The server updates it at start and whenever the file list is fetched; only changed files are read again. |
| `attribute-updates.json` | Tables added from Excel in the viewer, in the mode without a database |

`viewer-settings.json` example:

```json
{
  "keyAttributes": ["Pipeline Reference", "Unique Spool", "UID", "Name"],
  "addin": { "store": "\\\\server\\addins" }
}
```

- Without `keyAttributes` the default list is used: `Pipeline Reference, Unique Spool, SpoolNumber, ISOKEY-Unique, ISOKEY-SPL, TestPackage, UniqueNumbers, Test Company, Montage Company, CWA` (at most 50 names, each at most 64 characters).
- The settings can also be changed with `POST api/settings`. In database mode only an administrator may change them. When the key list changes the index is rebuilt at once.
- To rebuild the index from scratch use **Attribute index → Rebuild** on the administration page, or `POST api/index/rebuild`. The rebuild runs in the background; progress is read with `GET api/index/status`.

### Database

- The schema is the SQL files under `db/init/` (`001-users`, `002-shared-views`, `003-users-email-admin`, `004-sessions`, `005-shared-view-sharing`). The server runs them in name order **at every start** (`db/schema.mjs`). The files are written to be run again safely (`IF NOT EXISTS`, `DO $$ … $$`), so an empty database and an old one both reach the current schema.
- To change the schema add a new `db/init/00N-*.sql` file. It must run a second time without errors, both on an empty database and on the database of every earlier version.
- `docker compose` also runs the same folder as `/docker-entrypoint-initdb.d` on the container's first start (empty volume).
- Tables: `users`, `sessions`, `shared_views`, `shared_view_users` (the users a view is shared with and when they read it), `shared_view_thumbs` (preview images).

### Users and administration

**In the browser** (`/admin`, administrators only): adding users, enabling / disabling them, changing name, e-mail and administrator rights, resetting passwords, viewing and closing open sessions, the attribute index status and rebuild. A new or reset password is generated at random and e-mailed to the user; when the e-mail cannot be sent (no SMTP, or an error) the password is shown to the administrator.

**On the console** (`db/user.mjs`): for the first administrator and for repairs. It takes the database connection from `.env`.

```bash
node db/user.mjs add <user> [--name "Shown name"] [--email a@b.c] [--admin]   # asks for the password
node db/user.mjs edit <user> [--name "..."] [--email ...] [--admin yes|no]
node db/user.mjs passwd <user>                 # new password
node db/user.mjs enable|disable <user>         # a disabled user cannot log in
node db/user.mjs remove <user>                 # deletes the user and the views they shared
node db/user.mjs list
```

A user name is 3–64 characters (letters, digits, `.`, `_`, `-`); a password is at least 6 characters. Passwords are stored as `scrypt` hashes.

> **Forgot the administrator password?** Run `node db/user.mjs passwd admin` in the server folder. It asks for the password without echoing it; the server does not need a restart.

### Sessions and security

- **Sessions:** valid for 12 hours and extended while in use. Sessions are kept in the `sessions` table, so a server restart logs nobody out. The cookie is `HttpOnly` and `SameSite=Lax`, and also gets `Secure` when `x-forwarded-proto: https` arrives. If the server runs as several processes, a session closed in one process becomes invalid everywhere within a minute.
- **Login throttle:** at most 5 wrong attempts in 15 minutes per user name and per address. Beyond that the answer is `429` with `Retry-After`. The counters are kept in process memory.
- **The client address** is taken from the **last** value of the `x-forwarded-for` header. The server must only be exposed behind a trusted reverse proxy; a directly reachable server cannot trust this header.
- **File access:** only scanned model files (by opaque id), the viewer page and the `viewer/lib/` files are served. A `.htaccess` (`Require all denied`) is written into the user folders (`public/`) so that Apache does not serve them.
- **Caching:** every file is sent with `ETag`, `Last-Modified` and `Cache-Control: private, no-cache`; an unchanged file gets `304`. Single-range `Range` requests (`206`) are supported; the viewer resumes an interrupted download from the byte it reached.

### Deployment

**Docker image.** The `Dockerfile` packages the server only; the database is separate.

```bash
docker build -t xkt-viewer .
docker run -d --name xkt-viewer -p 3002:3002 \
  -v /data/models:/app/models \
  -e PGHOST=db.company.local -e PGPORT=5432 -e PGDATABASE=httpdjcp1_xkt \
  -e PGUSER=httpdjcp1_xkt -e PGPASSWORD=... \
  xkt-viewer
```

Without a database the site shows the install wizard; for HTTP Basic protection instead give `-e WEB_USER=ali -e PYIVIEWCAD_WEB_PASSWORD=...`. To reach the development database on the host from inside the container, Docker Desktop offers `PGHOST=host.docker.internal`.

**Scripts.** `start.bat` (Windows) and `start.sh` (Linux / macOS) start the server on `0.0.0.0`. They read `PORT` (3002), `MODELS` (`models`), `HOST` (`start.sh` only), and `WEB_USER` and `PYIVIEWCAD_WEB_PASSWORD` (HTTP Basic).

**Hosting panels** (Plesk, cPanel, iisnode, Passenger): the panel starts the application with `npm start` and gives the port in the `PORT` variable; iisnode gives a named pipe, which the server accepts too. The first setup is done with the `/install` wizard.

**Reverse proxy and HTTPS.** The server itself listens on `http` only. Put a TLS-terminating reverse proxy (nginx, Apache, IIS) in front of it. The reverse proxy must:

- pass the `x-forwarded-host` header (or keep the original `Host` header). The addresses in the add-in manifest and the templates are built from it.
- pass the `x-forwarded-proto` header. With `https` the session cookie becomes `Secure`.
- append its own value to the **end** of `x-forwarded-for`, or write the header itself.

If the Office Add-in path is used, the viewer must be installed at the **root** of its domain (`https://model.company.com/`); a sub path (`https://company.com/model/`) is not supported.

A short nginx example:

```nginx
location / {
    proxy_pass http://127.0.0.1:3002;
    proxy_set_header Host              $host;
    proxy_set_header X-Forwarded-Host  $host;
    proxy_set_header X-Forwarded-Proto $scheme;
    proxy_set_header X-Forwarded-For   $proxy_add_x_forwarded_for;
    client_max_body_size 64m;   # tables added from Excel are at most 64 MB
}
```

### API summary

In database mode every path except `/addin/`, `/login`, `/api/login` and the install paths requires a session (`401 giriş gerekli`, "login required"). Paths marked "admin" are open only to administrator accounts in database mode.

| Method and path | Purpose |
|---|---|
| `GET /api/tree` | Tree of the models folder (files by opaque id) |
| `GET /api/xkt/<id>` | Model file (with `ETag` and `Range`) |
| `POST /api/find` | Finds in the index the model files that contain the given key values (Excel matching) |
| `GET /api/index/values` | Searches the key values in the index (Attribute list → Index tab) |
| `GET /api/index/status` | Index status: file count, progress, build time, unreadable files (admin) |
| `POST /api/index/rebuild` | Rebuilds the index, answers `202` at once (admin) |
| `GET`, `POST /api/settings` | `keyAttributes` and `addin.store` (changing them is for administrators) |
| `GET`, `POST /api/updates` | Tables added from Excel (per user in database mode) |
| `GET /api/template.xlsx?mode=catalog\|central\|sideload` | Excel template (with the `Ayarlar` sheet) |
| `POST /api/login`, `POST /api/logout`, `GET /api/me`, `POST /api/account` | Log in, log out, the logged-in user, account details |
| `POST /api/share`, `GET /api/share/<token>` | Saving and opening a view |
| `GET /api/views?scope=mine\|shared&q=&offset=&limit=` | List of saved / shared views (paged search) |
| `PATCH`, `DELETE /api/views/<token>` | Changing a view's name, note and sharing; deleting it (owner only) |
| `GET`, `PUT /api/views/<token>/thumb` | Preview image |
| `GET /api/views/unread`, `POST /api/views/read-all` | Number of unopened views; marking all as read |
| `GET /api/users/pick?q=` | User picker for sharing |
| `GET`, `POST /api/admin/users`, `POST /api/admin/users/<id>`, `POST /api/admin/users/<id>/password` | User list, add, change, reset password (admin) |
| `GET /api/admin/sessions`, `POST /api/admin/sessions/revoke` | Open sessions and closing them (admin) |
| `POST /api/install/db`, `POST /api/install/mail`, `POST /api/install` | Install wizard (only while awaiting setup) |
| `GET /addin/...` | Add-in manifest, task pane page, icons, `K-Tech_addons.zip`, `version.txt` (no session needed) |

For the rules and answer formats of shared views see [docs/sunucu.md](docs/sunucu.md#3-kayıtlı-ve-paylaşılan-görünümler) (in Turkish).

### Server troubleshooting

| Symptom | Cause and fix |
|---|---|
| `failed to connect to the docker API at npipe:////./pipe/dockerDesktopLinuxEngine` | Docker Desktop is not running. Start it, then `docker compose up -d`. |
| `docker compose up` says "set POSTGRES_PASSWORD in .env" | `.env` has no `POSTGRES_PASSWORD`. |
| Every request answers `503 Veritabanına bağlanılamıyor: …` ("cannot connect to the database") | The server cannot use the database. The real cause is printed on the console in the `cannot use the database (…)` line: the database is down, the `.env` values are wrong, or a `db/init` file fails. The server retries on every request; once the cause is fixed no restart is needed. |
| Every page shows the install wizard | `.env` has no `PG*` values and `--user` was not given ([Operating modes](#operating-modes)). |
| `the pg package is missing` | Run `npm install` next to `server.mjs`. |
| `models folder not found` | `--models` points to a wrong folder. |
| `viewer page or xeokit-sdk missing` | `viewer/index.html` or `viewer/lib/xeokit/xeokit-sdk.min.es.js` is missing. |
| `Excel templates off (api/template.xlsx answers 503)` | `viewer/lib/xlsx-write.mjs` or `viewer/addin/` is missing. |
| Login answers `429 Çok fazla deneme` ("too many attempts") | More than 5 wrong attempts in 15 minutes; wait, or restart the server. |

---

## Excel add-in

### What it does

Select rows in Excel and the 3D viewer opens in the pane on the right. The components of the selected rows are found in the model, the model files needed are loaded and the components are selected. In the other direction, selecting a component in the pane's model selects that component's rows in Excel.

Matching uses **key attributes**: the column headers of the data sheet are compared with the model's attribute names (`Pipeline Reference`, `Unique Spool`, `UID`, `Name` …), and the cell values with the values of those attributes. The key list is the server's `keyAttributes` setting.

The **Model verisi** ("model data") group also does bulk work: it colours the model by the fill colour of the rows' `Color` cells, writes model attribute values into Excel, and reports the rows that have no match in the model.

### Distribution paths

| | **XLL add-in** (recommended) | **Office Add-in** (manifest) |
|---|---|---|
| Files | `addin-xll/` → `K-Tech_addons.zip` | `viewer/addin/manifest.xml`, `taskpane.*` |
| Installation | The user unpacks the ZIP and runs `kur.bat`; no administrator rights needed | Microsoft 365 admin center, network share catalog or sideloading |
| Excel | Windows desktop Excel 2016+ / Microsoft 365, 32 and 64 bit | Excel with Office Add-in support |
| Server address | `http://` or `https://` (an internal `http` address works) | `https://` only (except `localhost`) |
| Ribbon | **Model** tab: pane, server address, Model verisi group, version | **Modelde göster** ("show in model") on the **Home** tab |
| Model data commands | Yes | No (two-way selection only) |
| Updates | The **Update** button in the viewer | The manifest is uploaded again |

### XLL add-in: installation

**Requirements**

- Desktop Excel 2016 or later or Microsoft 365 on Windows, 32 or 64 bit. Mac, web and mobile Excel and WPS Office are not supported.
- [Microsoft Edge WebView2 Runtime](https://go.microsoft.com/fwlink/p/?LinkId=2124703) (included in Windows 11).
- No administrator rights: the installation writes only to the user's folder and the `HKCU` registry branch.

**Steps**

1. **Download the package:** `https://<server>/addin/K-Tech_addons.zip`. The same file is also linked as **Download the Excel add-in (ZIP)** in the viewer's **Add attributes from Excel** dialog. The download needs no session.
2. **Close Excel.** `kur.bat` stops without changing anything while Excel is open (`HATA: Excel açık.`, "ERROR: Excel is open.").
3. **(Recommended)** Right-click the ZIP → **Properties** → **Unblock** → **OK**.
4. **Extract the whole ZIP to a folder** (**Extract All**). It contains two XLLs (`K-Tech_addons-AddIn-packed.xll`, `K-Tech_addons-AddIn64-packed.xll`), `x86\` and `x64\WebView2Loader.dll`, `kur.bat`, `kaldir.bat`, `guncelle.ps1` and `OKUBENI.txt`.
5. **Run `kur.bat`.** To give the server address too, run it from a command prompt:

   ```bat
   kur.bat https://model.company.com
   ```

6. **Open Excel.** The **Model** tab appears on the ribbon.

**What `kur.bat` does:**

- Copies the files to `%LOCALAPPDATA%\K-Tech_addons`.
- Adds the XLL that matches Office's bitness to Excel's add-in list (`HKCU\Software\Microsoft\Office\16.0\Excel\Options`, the first free `OPEN…` value). If it is already registered, no second entry is made.
- Stores the address, if given, under `HKCU\Software\K-Tech_addons\ServerUrl`.
- Moves the installation, settings and session of the old version (`XktExcelAddin`) to the new names.
- Only reports it when WebView2 is missing or the files are marked as downloaded from the internet.

**It changes no security setting:** it does not unblock files and does not touch the Trust Center or Trusted Locations.

### XLL add-in: usage

- **Opening the pane:** **Model** → **Modelde göster** ("show in model"). The same button hides and shows the pane again.
- **The server address** is looked up in this order: the `Sunucu` ("server") row of the file's `Ayarlar` ("settings") sheet, then the stored address. If neither exists the address is asked for. To change it: **Model** → **Sunucu adresi…** ("server address").
- **Opening by itself:** when a file with an `Ayarlar` sheet and a valid address is opened, the pane opens by itself once per file per Excel session.
- **Login:** with a database server the pane shows the login page. The session is kept in `%LOCALAPPDATA%\K-Tech_addons\WebView2`, so after reopening Excel no new login is needed (until the session expires).
- **Excel to model:** select cells or rows on the data sheet. Only the columns of the selected cells count as keys; a whole row selection searches all key columns of the row together. All areas selected with Ctrl count. Hidden rows (filtered or hidden by hand) are not sent. A whole column selection is not sent. The rest of the model becomes transparent and the camera goes to the selection.
- **Model to Excel:** click a component in the pane; the matching rows on the data sheet are selected. In this direction a value is searched whatever attribute of the component it is in; values shorter than three characters are not searched.
- **Large loads are confirmed first** (more than 20 files or over 50 MB), and loading can be stopped with **Cancel**.

### The Model verisi group

All commands work on the **data sheet**: the sheet named in the `Sayfa` ("sheet") row of the `Ayarlar` sheet, else the active sheet.

| Button | Purpose |
|---|---|
| **Seçilenleri renklendir** ("colour selected") | Colours the components of the selected rows with the fill colour each row's `Color` (or `Renk`) cell shows on screen. The criterion is the selected key column(s). Unmatched components become transparent; the viewer shows a **Colours** box with colour, description and counts. |
| **Tümünü renklendir** ("colour all") | The same for all visible rows of the sheet; the selected column only sets the criterion. |
| **Renkleri kaldır** ("remove colours") | Back to the model's own colours. |
| **Modelden getir** ("fetch from model") | Lists the attributes of the components that match the selected rows; writes the chosen ones as **Toplam** ("total": sums the numbers, drops units) or **Liste** ("list": joins the distinct values with `; `) into the column of the same name, adding the column if missing. Before writing it asks how many cells will be overwritten. **It cannot be undone with Ctrl+Z**; cells with formulas are never overwritten. |
| **Eşleşmeyenleri bul** ("find unmatched") | Without loading models, looks up every row in the server's attribute index; writes the rows not found to an **Eşleşmeyenler** ("unmatched") sheet with links to the rows. |
| **Seçimi temizle** ("clear selection") | Clears the selection in the viewer. |
| **Anahtar sütunlar** ("key columns") | Shows the key list and which columns of the data sheet carry a key name. The first place to look when nothing matches. |

Colouring and Modelden getir use **exact matching**: a row matches the components that carry all the key values sent. Hidden rows (filtered or hidden by hand) are not used for sending the selection, colouring or Modelden getir; Eşleşmeyenleri bul looks at every row of the sheet.

### Matching rules and limits

- **The header row** is the first row of the sheet's used range.
- **Headers and values** are compared ignoring case, spaces and punctuation: `Pipeline Reference`, `PIPELINE-REFERENCE` and `pipelinereference` are the same.
- A selection on the `Ayarlar` sheet is never sent.

| Limit | Value |
|---|---|
| Rows sent from Excel to the model in one selection | 500 (beyond that `İlk 500 satır gösteriliyor.`, "showing the first 500 rows") |
| Sheet size for selection from the model to Excel | 50,000 rows |
| Rows sent at once by colouring / Modelden getir | 50,000 (the sheet may be larger; only the selected rows and the needed columns are read) |
| Sheet size for Eşleşmeyenleri bul | 50,000 rows |
| Files loaded without confirmation | 20 files and 50 MB in total |

### Updating and removing

**Updating (1.2.0 and later):** when the package on the server is newer, the viewer shows the banner `A newer version of the add-in is available: …`.

1. Press **Update**. The package is downloaded only from the server the pane is connected to, checked, and unpacked to `%LOCALAPPDATA%\K-Tech_addons-update\<version>\`.
2. Close Excel with all its windows. `guncelle.ps1`, waiting in the background, asks `K-Tech_addons <sürüm> kurulsun mu?` ("install K-Tech_addons <version>?"); answer **Evet** ("yes") and the package's `kur.bat` runs.
3. Open Excel; **Model → Sürüm** ("version") shows the new version.

Installation happens only after Excel has closed and only with a **Yes** answer. Log: `%LOCALAPPDATA%\K-Tech_addons-update\guncelle.log`. Moving from 1.1.0 or earlier to 1.2.0 is done once by hand (`kur.bat`). On a server protected by HTTP Basic, **Update** does not work (`401`); get the package with **Download** and install it by hand.

**Removing:** close Excel and run `%LOCALAPPDATA%\K-Tech_addons\kaldir.bat`. It deletes the entry from the add-in list (shifting the later entries up) and deletes the installation folder. The server address (`HKCU\Software\K-Tech_addons`) and the update folder stay.

### Office Add-in (manifest) path

- **HTTPS is required** (the only exception is `localhost` in development). A TLS-terminating reverse proxy must stand in front of the server, and the viewer must be installed at the root of its domain ([Deployment](#deployment)).
- **Manifest address:** `https://<server>/addin/manifest.xml`. The manifest is generated on every request with the host name the request came to; no hand editing is needed.
- **Distribution:**
  - **Central** (recommended): Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps** → Office Add-in → link to the manifest. Requires Microsoft 365 Business / Enterprise and Exchange Online.
  - **Network share catalog:** copy the manifest to a share, add it in every user's Excel under **Trust Center → Trusted Add-in Catalogs**, and write the same UNC path into the server's `addin.store` setting.
  - **Sideloading:** a local folder catalog on one computer, for development.
- `--user` / `--password` (HTTP Basic) protection also closes the `/addin/` files, so it is not used on this path; use database login.

### Templates and the `Ayarlar` sheet

Three templates are downloaded from the viewer (the **Add attributes from Excel** dialog): **Template (catalog)**, **Template (central)** and **Template (sideload)**. In all of them the first row of the **Veri** ("data") sheet is the server's key list. Files exported with the **Add-in:** choice in the right-click → **Export to Excel (.xlsx)...** dialog also carry the `Ayarlar` sheet. For the XLL add-in **sideload** is enough.

| Cell | Value |
|---|---|
| A1 / B1 | `Sunucu` ("server") / the server address, e.g. `https://model.company.com` |
| A2 / B2 | `Sayfa` ("sheet") / name of the data sheet, e.g. `Veri`; when empty, the open sheet |

When `Sayfa` is filled, the pane works only with that sheet in both directions. Direct addresses: `/api/template.xlsx?mode=catalog`, `…?mode=central`, `…?mode=sideload`.

### Add-in troubleshooting

<details>
<summary>Common situations</summary>

| Symptom | Fix |
|---|---|
| `kur.bat`: `Dosyalar internetten indirilmiş olarak işaretli` ("the files are marked as downloaded from the internet") | **Properties → Unblock** for both XLLs in `%LOCALAPPDATA%\K-Tech_addons`; or unblock the ZIP and install again. |
| "No usable digital signature" notice at start | The package is unsigned. Choose **Enable this add-in for this session only**; for a lasting fix make the installation folder a Trusted Location or sign the package ([Building the add-in](#building-the-add-in)). |
| No **Model** tab | Is **XKT Model Görüntüleyici** ticked under **File → Options → Add-ins → Manage: Excel Add-ins → Go**? Is it under **Disabled Items**? Is there an `AutoOpen` line in `%LOCALAPPDATA%\K-Tech_addons\log.txt`? |
| `WebView2 başlatılamadı` ("WebView2 could not be started") | Install or repair the WebView2 Runtime. |
| `Sayfa yüklenemedi` ("the page could not be loaded") | Check the server address; open it in a browser and see that it loads without warnings. Once the server is back, **Yeniden bağlan** ("reconnect"). |
| `Başlıklar anahtar listesiyle eşleşmiyor: …` ("the headers do not match the key list") | No header carries a key name. Fix the header, or add the name to the `keyAttributes` list. |
| `No matching component.` | The value is not in the model, the attribute is not in the key list, or the index is old. An administrator should rebuild the index. |
| `Rows could not be looked up: the server is not reachable.` | The session expired or the server is down. Log in again in the pane. |
| The wrong file is registered on 64-bit Excel (MSI Office) | `kaldir.bat`, then `set XKT_PLATFORM=x64` and `kur.bat <address>`. |
| The Office Add-in does not load | Is the certificate valid? Are the manifest's addresses the `https://` address the users open (`x-forwarded-host`)? Is the `Sunucu` address on the `Ayarlar` sheet the same as the manifest's? |

</details>

### Building the add-in

- **Tools:** Visual Studio Build Tools (MSBuild) and access to nuget.org; no .NET SDK needed. The project targets .NET Framework 4.8; the Excel-DNA, WebView2 and Excel Interop packages are restored during the build.
- **Build:** `addin-xll\build.bat` (can be called from any folder). `BridgeTests` run after the build; if a test fails, no package is written.
- **Output:** `addin-xll\dist\` and its ZIP `viewer\addin\dist\K-Tech_addons.zip`, with `viewer\addin\dist\version.txt` next to it. The ZIP is committed, and the server serves it at `/addin/K-Tech_addons.zip`. **Run `build.bat` whenever the C# code, `kur.bat`, `kaldir.bat`, `guncelle.ps1` or `OKUBENI.txt` changes**; otherwise users download the old package.
- **Signing (optional):** when `KTECH_SIGN_PFX` (and `KTECH_SIGN_PFX_PASSWORD` if needed) or `KTECH_SIGN_SHA1` is set, `build.bat` signs both XLLs with `signtool`, SHA-256 and a timestamp (`KTECH_SIGN_TIMESTAMP`, default `http://timestamp.digicert.com`).
- **Script tests** (without writing to the registry or files):

  ```bat
  powershell -NoProfile -ExecutionPolicy Bypass -File addin-xll\tests\scripts.test.ps1
  ```

- **Registry:** `HKCU\Software\K-Tech_addons` → `ServerUrl`, `AutoShow` (`1` opens the pane when Excel starts). **Log:** `%LOCALAPPDATA%\K-Tech_addons\log.txt`.

---

## Tests

```bash
npm test                 # node --test: server, sharing, index, add-in logic, xlsx writing
```

- `test/server.test.mjs` starts the server as a child process in a temporary folder, with its own `.env` file and a random port; it does not touch the developer's `.env` or `models/` folder.
- The database tests are configured with `XKT_TEST_PGHOST`, `XKT_TEST_PGPORT`, `XKT_TEST_PGUSER`, `XKT_TEST_PGPASSWORD`. The defaults are `127.0.0.1`, `5433`, `httpdjcp1_xkt`; without a password, `POSTGRES_PASSWORD` is read from `.env`. If the database cannot be reached these tests are skipped, so run `docker compose up -d` first for a full run.
- The add-in's C# tests run inside `build.bat`, the script tests with `addin-xll\tests\scripts.test.ps1` ([Building the add-in](#building-the-add-in)).
- Manual checklist for real Excel (in Turkish): [`docs/superpowers/plans/2026-11-15-excel-elle-denetim.md`](docs/superpowers/plans/2026-11-15-excel-elle-denetim.md).

## Making a release

The server and the add-in carry the same version number.

1. Raise `AssemblyVersion` and `AssemblyFileVersion` in `addin-xll\Properties\AssemblyInfo.cs` (the single source of the add-in's version).
2. Set `version` in `package.json` to the same value and update `package-lock.json` with `npm install`.
3. Run `addin-xll\build.bat`. If the tests pass, `viewer\addin\dist\K-Tech_addons.zip` and `viewer\addin\dist\version.txt` are written again.
4. Run `npm test` and commit the changed files together.
5. Update the server. The update banner appears in the users' viewers.

## Detailed documents

The detailed documents are in Turkish.

- [`docs/sunucu.md`](docs/sunucu.md): caching and range requests, attribute index, saved and shared views, session management, login throttle, viewer shortcuts and the attribute panel.
- [`docs/excel-eklentisi.md`](docs/excel-eklentisi.md): every rule and message of the Excel add-in, update details and troubleshooting.
- [`addin-xll/OKUBENI.txt`](addin-xll/OKUBENI.txt): the short installation note that goes to users with the add-in package.
- `docs/superpowers/`: design documents and implementation plans of the features.

## License

This application (the server, the viewer and the Excel add-in) is licensed under the **GNU Affero General Public License v3.0** (AGPL-3.0); the text is in the [LICENSE](LICENSE) file.

- The viewer uses the AGPL-3.0 licensed [xeokit SDK](https://github.com/xeokit/xeokit-sdk) (© Creoox AG) and carries it under `viewer/lib/xeokit/`. Closed-source use requires a [commercial xeokit license](https://xeokit.io/#pricing).
- Under AGPL-3.0, anyone who modifies this application and offers it as a network service must also offer the modified source code to its users. The source code of this version: https://github.com/kabayel/xeokit-sdk/tree/k-tech-viewer
- The npm packages (`pg`, `nodemailer`), Excel-DNA and Microsoft WebView2 come under their own licenses.

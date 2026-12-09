# {{APP_NAME}} — standalone system

This is an independent copy of **{{APP_NAME}}**, exported from Sheet To WebApp.
It has its own database, user accounts, and secrets, and does **not** phone home
to the platform that created it. Excel re-import (syncing a newer spreadsheet)
still works inside this system.

## Start it (Docker, recommended)

Requires Docker. From this folder:

```
docker compose up --build
```

Then open http://localhost:8000 (or the `PORT` in `.env`) and sign in with:

- **Email:** `{{ADMIN_EMAIL}}`
- **Password:** `{{ADMIN_PASSWORD}}`

> ⚠ Change this password after your first login (ask an admin… that's you — use
> *Team & roles* to create accounts for your teammates with the **Add / update**
> form incl. a password). Treat this ZIP and the `.env` file like password
> documents: anyone holding them can sign in and read all data until you rotate.

Stop it with `docker compose down`. Data lives in the `app-data` Docker volume
and survives restarts/rebuilds. `docker compose down -v` **deletes all data**.

## Start it natively (Python 3.12 + Node 18+, no Docker)

```
powershell -ExecutionPolicy Bypass -File .\setup.ps1     # Windows
# bash setup.sh                                          # macOS/Linux
```

Then load the `.env` values into your environment (`SECRET_KEY`,
`ETS_MODE=standalone`, `ETS_SEED_FILE=./seed.json`, `INITIAL_ADMIN_*`,
`ETS_APP_NAME`) and run the backend — see `README.md` in the source you
exported from, or `setup.ps1` output. With Docker you don't need any of this:
`docker-compose.yml` wires it all up.

## What's inside

| Path | What |
|---|---|
| `backend/` | API, Excel parser, formula engine, standalone-mode logic |
| `frontend/` | React source (built during Docker/setup) |
| `seed.json` | This system's schema + records, imported on first boot only |
| `.env` | This instance's secrets (unique per export) |
| `docker-compose.yml` | One-command launch, persistent data volume |

## Backups

Back up the `app-data` volume (Docker) or `backend/data.db` (native).
That's the whole system — there is no other state.

## Notes

- Registration is disabled in standalone mode; accounts are created by an admin.
- Only this one system exists in this instance, by design.
- Exported from Sheet To WebApp by `{{OWNER_NAME}} <{{OWNER_EMAIL}}>` on {{EXPORTED_AT}}.

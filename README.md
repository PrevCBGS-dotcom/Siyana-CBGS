# PrevCBGS

Task management for maintenance teams: an **admin** creates and assigns tasks, **users** (aitmoulid, omar, abdessamad, taib, hicham) take them in charge and close them with a photo, and the admin follows performance and exports everything to **Excel**.

Node.js only, **no dependencies** (nothing to install).

## Where the data is saved

Everything is saved on the server, in the folder `DATA_DIR` (default: `./data`):

- `app-data.json` : accounts (hashed passwords), tasks, history
- `photos/` : photos taken when a task is taken in charge and when it is closed

This folder is **not** in GitHub (see `.gitignore`). On Railway, attach a **Volume** to it, otherwise the data is erased at every redeploy.

## Settings (environment variables)

| Variable | Required | Meaning |
|---|---|---|
| `ADMIN_PASSWORD` | first start | Password of the `admin` account (12 characters minimum) |
| `USER_PASSWORDS` | first start | `aitmoulid:password1,omar:password2,...` (12 characters minimum each) |
| `DATA_DIR` | yes on Railway | Folder where data is saved, e.g. `/data` (the Volume mount path) |
| `SESSION_HOURS` | no | Login duration, default 12 |

Accounts are created at start-up only if they do not exist yet. Each user can then change their own password in **Paramètres**. Never write passwords in files or on GitHub.

## Deploy on Railway

1. Put these files at the root of your GitHub repository.
2. Railway: **New Project → Deploy from GitHub repo**.
3. In the service, open **Variables** and add `ADMIN_PASSWORD`, `USER_PASSWORDS` and `DATA_DIR=/data`.
4. Add a **Volume** to the service with mount path `/data`.
5. **Settings → Networking → Generate Domain**, then open the link and log in with `admin`.

## Excel

The admin has an **Exporter vers Excel** button (Vue d'ensemble). It downloads an `.xlsx` file with two sheets, *Tâches en cours* and *Historique*, containing all users' data: line, type, equipment, tools, location, planned date, taken-in-charge date, closing date, time spent (minutes and h min) and delay in days. Open it in Excel and build pivot tables on it.

## Local test

```
ADMIN_PASSWORD=unmotdepasse12 node server.js
```
Then open http://localhost:3000

# PrevCBGS

Task management for maintenance teams.

## Data storage

The server stores data in `DATA_DIR`:

- `app-data.json` — accounts, tasks, and history
- `photos/` — task photos

On Railway, set `DATA_DIR=/data` and attach a persistent volume at `/data`.

## Railway variables

Configure accounts exclusively in Railway:

- `ADMIN_PASSWORD`: admin password, at least 12 characters
- `USER_PASSWORDS`: comma-separated `username:password` pairs, for example `aitmoulid:StrongPassword1,omar:StrongPassword2`
- `DATA_DIR=/data`
- `SESSION_HOURS`: optional session length; defaults to 12 hours

Passwords and accounts are synchronized when the server starts:

- Add a user by adding it to `USER_PASSWORDS`.
- Change a password by changing it in `USER_PASSWORDS`.
- Delete a user by removing it from `USER_PASSWORDS`.
- Redeploy after changing the variables.

Passwords are not editable inside the application.

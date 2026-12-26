# DCLM December 2026 Retreat – Information & Secretariat Portal (Upgraded)

## Railway Deployment

1. Push this folder to GitHub and deploy from Railway.
2. Attach a **Volume** and set mount path to `/data`.
3. Set the environment variables listed below.
4. Deploy. The app creates tables automatically.

### Required Railway Variables

| Variable | Description | Example |
|----------|-------------|---------|
| `FLASK_SECRET_KEY` | Session secret | long-random-string |
| `DCLM_DB_PATH` | SQLite path on volume | `/data/dclm_reports.db` |
| `PASSWORD_SECTIONAL` | Password for Sectional Reports | (see below) |
| `PASSWORD_MESSAGES` | Password for Messages Reports | (see below) |
| `PASSWORD_ATTENDANCE` | Password for Attendance | (see below) |
| `PASSWORD_MISSING` | Password for Missing Items | (see below) |
| `PASSWORD_ADMIN` | Password for Admin Dashboard | (see below) |

`PORT` is set automatically by Railway.

### Generated Passwords (change in production if desired)

- **Sectional Reports**: `Sectional#2026Retreat`
- **Messages Reports**: `Messages#2026Retreat`
- **Attendance**: `Attendance#2026Retreat`
- **Missing Items**: `Missing#2026Retreat`
- **Admin**: `Admin#2026Retreat!`

## Features

- **Sectional Report** – Daily unit reports (progress, challenges, recommendations)
- **Messages Report** – Session notes with minister, topic, Bible text, pictures
- **Attendance** – Session headcounts (brothers, sisters, youth, children, visitors)
- **Admin Dashboard** – Collated written reports, statistics tables, pie/bar/line charts, and downloads (PDF / Word / Excel)

All sections are password-protected. Admin sees everything.
# AWL SoD Analyzer – Server-Side Edition (Node.js + PostgreSQL)

Full server-side Segregation of Duties (SoD) access analyzer built for AWL (Adani Wilmar).

## Architecture & Security Highlights
- **Private server-side data:** `server/data/bundle.js` (registers & SAP T-codes) and `server/engine.js` live strictly on the backend and are never exposed in `public/`.
- **Real server-side authentication:** Passwords hashed with Node.js `crypto.scryptSync` + per-user random salt (`crypto.timingSafeEqual`). Existing 6 accounts (`admin1`–`admin2`, `viewer1`–`viewer4`) are auto-seeded into PostgreSQL and transparently upgraded to `scrypt` on first sign-in.
- **Database-backed sessions:** Random 32-byte tokens stored hashed (`SHA-256`) in PostgreSQL `auth_sessions` and issued via `HttpOnly`, `SameSite=Lax` cookies.
- **Centralized PostgreSQL persistence:** Login accounts, imported roles, added employees, custom risks/functions, counting settings, Admin Activity Log, and immutable Viewer Assignment Log (with soft-revoke history) sync across all laptops and sessions.

## Prerequisites
- **Node.js 18+** (recommended Node 20/22 LTS)
- **PostgreSQL 14+** (either local PostgreSQL, or free cloud Postgres on **Neon** / **Supabase** / **Render**)

## Option 1: Run Locally (Windows PowerShell / VS Code)
1. Extract this folder and copy your `awl-logo.png` into `public/awl-logo.png`.
2. Install dependencies:
   ```powershell
   npm install
   ```
3. Create `.env` from `.env.example`:
   ```powershell
   Copy-Item .env.example .env
   ```
4. Set `DATABASE_URL` inside `.env` (either your local PostgreSQL database `sod_analyzer` or your Neon/Supabase connection string).
   - If using local PostgreSQL, create the empty database once:
     ```sql
     CREATE DATABASE sod_analyzer;
     ```
   - All 9 tables and the 6 initial accounts (`admin1`, `admin2`, `viewer1`–`viewer4`) are created automatically on first startup.
5. Start the server:
   ```powershell
   npm start
   ```
6. Open `http://localhost:3000` (health check: `http://localhost:3000/healthz`).

## Option 2: Deploy to Vercel + Neon PostgreSQL
1. Create a free PostgreSQL database at [neon.tech](https://neon.tech) and copy its pooled `DATABASE_URL` (`postgresql://...?sslmode=require`).
2. Push this project folder to GitHub (make sure `.env` and `node_modules/` are NOT committed — `.gitignore` excludes them).
3. In Vercel → Project Settings → **Environment Variables**, add:
   - `DATABASE_URL` = your Neon connection string
   - `NODE_ENV` = `production`
4. Set Root Directory to this folder (if inside a subfolder) and deploy.
5. Verify `https://<your-app>.vercel.app/healthz` returns `{"ok":true,"db":true,...}`.

## CLI Utility: Create or Reset an Account
```powershell
npm run create-admin -- admin3 StrongPass123! admin "Admin Three"
```

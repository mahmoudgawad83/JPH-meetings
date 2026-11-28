# Setup guide

All services below have free plans. Each step says **who** does it.

## 1. Supabase: database and logins (admin, ~10 min)
1. Go to <https://supabase.com> → sign in → **New project** → name `jph-meetings`, choose a strong
   database password (keep it safe), region **Europe (Paris / Frankfurt)** → Create.
2. When it is ready: **SQL Editor → New query**, paste the whole content of
   [`supabase/schema.sql`](../supabase/schema.sql) → **Run**.
3. New query again, paste [`supabase/create-admin.sql`](../supabase/create-admin.sql),
   **change the username, name and password** in it → **Run**. This is your admin login.
4. **Project Settings → API**: note
   - the **Project URL** (public)
   - the **publishable / anon key** (public, safe to share)
   - the **secret / service_role key** (SECRET — only goes into GitHub secrets, step 3)

## 2. E-mail: Brevo (admin, ~5 min) — needed for the e-mail build
1. Sign up at <https://www.brevo.com> with a **new account** for meetings (free: 300 e-mails/day,
   not shared with Housekeeping).
2. **Senders, domains & dedicated IPs → Senders → Add a sender**: the new meetings address; confirm
   the verification e-mail.
3. **SMTP & API → API keys → Generate a new API key** (keep it secret, step 3).

## 3. GitHub settings (admin, ~5 min)
Repository → **Settings → Pages → Source: GitHub Actions**.

For the e-mail build, **Settings → Secrets and variables → Actions**:

| Secret | Value |
|---|---|
| `SUPABASE_URL` | Project URL |
| `SUPABASE_SERVICE_ROLE_KEY` | secret / service_role key |
| `EMAIL_API_KEY` | Brevo API key |

| Variable | Value |
|---|---|
| `EMAIL_FROM` | the verified sender address |

## 4. Connect the app (Claude does this)
`web/config.js` gets the Project URL and publishable key; pushing to `main` publishes the app at
`https://mahmoudgawad83.github.io/jph-meetings/`.

## 5. First use
1. Open the app link, sign in with the admin login.
2. **Admin → Projects**: create the 4 projects (code is used in action numbers, e.g. `SAP-0042`).
3. **Admin → Users**: create the logins and set each person's role per project.
4. **Admin → Settings**: sender name, reminder time, weekly summary day and time.
5. Install on a phone: Android Chrome → menu → **Install app**; iPhone Safari → Share → **Add to Home Screen**.

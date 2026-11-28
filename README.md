# JPH Meetings

Web app (installable on phones and PCs) for the maintenance team to plan meetings, run them,
record actions and decisions, follow actions up from one meeting to the next, and hand
SAP-related actions to the planner. English and French.

| Part | Where | Tech |
|---|---|---|
| App | `web/` → GitHub Pages | Vanilla JS web app (PWA), Supabase JS |
| Database, logins | `supabase/schema.sql` | Supabase (Postgres + row-level security + Auth) |
| E-mails, PDF/Word, scheduled jobs | `jobs/` → GitHub Actions *(next builds)* | Node 22, Brevo |
| Specification | `docs/SPEC.md` | |
| Design rules | `design-system/MASTER.md` | from the UI UX Pro Max skill data |

Same platform as JPH Housekeeping. Setup: see [docs/SETUP.md](docs/SETUP.md).

## Status
- ✅ Database: projects, members and roles, meeting series, meetings, agenda, attendance, decisions,
  actions (numbering, history, overdue), settings, e-mail log — with access rules per project
- ✅ App: login, English/French, dashboard KPIs, Admin › Projects / Users / Settings, My account
- ⏳ Next: meetings and meeting mode, action list and exports, e-mails

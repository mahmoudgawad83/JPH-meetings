# JPH Meetings

Web app (installable on phones and PCs) for the maintenance team to plan meetings, run them,
record actions and decisions, follow actions up from one meeting to the next, and hand
SAP-related actions to the planner. English and French.

| Part | Where | Tech |
|---|---|---|
| App | `web/` → GitHub Pages | Vanilla JS web app (PWA), Supabase JS |
| Database, logins | `supabase/schema.sql` | Supabase (Postgres + row-level security + Auth) |
| E-mails (minutes, reminders, weekly summary) | `jobs/` → GitHub Actions | Node 22, Brevo, jsPDF |
| Specification | `docs/SPEC.md` | |
| Design rules | `design-system/MASTER.md` | from the UI UX Pro Max skill data |

Same platform as JPH Housekeeping. Setup: see [docs/SETUP.md](docs/SETUP.md).

## Status
- ✅ Database: projects, members and roles, meeting series, meetings, agenda, attendance, decisions,
  actions (numbering, history, overdue), settings, e-mail log — with access rules per project
- ✅ App: login, English/French, dashboard KPIs, Admin › Projects / Users / Settings, My account
- ✅ Meetings: series with agenda template and usual attendees, meeting page (agenda, attendance),
  meeting mode for the projector (follow-up of open actions, notes, decisions, new actions, close)
- ✅ Timekeeper in meeting mode: per-item countdown, last-minute warning, overrun, expected end;
  actual time per item kept (reload / exit safe) and shown on the meeting page and in the minutes
- ✅ Actions: list with filters kept in the link, action dialog with status, comment and history
- ✅ Minutes in the JESA MOM template (objective, attendance with guests, discussion, action items, next meeting)
- ✅ Exports: action plan as Excel, CSV, PDF, Word; minutes as PDF, Word (made in the browser)
- ✅ E-mails: minutes with the MOM PDF on close, daily reminder per person, weekly summary (Admin › E-mails log)
- ✅ Daily KPIs per project (≤ 20): set up, entered in the daily meeting, trends, dashboard, minutes, weekly e-mail
- ✅ Real-time screens, dashboard charts
- ⏳ Next: SAP queue for planners

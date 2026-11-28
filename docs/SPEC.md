# Maintenance Meeting Manager — Specification (v0.2, draft)

## 1. Purpose

A web app for the maintenance team to **plan meetings, run them, record actions and
decisions, and follow up actions across meetings**. Actions that need SAP PM work are
flagged and handed to the planner through Excel exports.

The core loop:

```
Plan agenda → Run meeting → Capture actions/decisions → Follow up at next meeting → …
```

The key feature: **open actions from previous meetings automatically appear on the
next meeting's agenda** for review.

## 2. Users and scale

| Item | Value |
|---|---|
| Projects | 4 (initially; admin can add more) |
| Users | ~20 per project (~80 total) |
| Meeting frequency | Daily meetings per project, plus weekly/ad-hoc |
| Meeting format | Mostly physical (screen/projector), sometimes Teams |
| Languages | English and French (UI, e-mails and exports) |
| Login | Username + password accounts created by the admin (no SSO for now) |

### Roles — *to be reviewed later*

Working proposal until the review:

| Role | Can do |
|---|---|
| **Admin** | Manage projects, users, roles, settings, e-mail recipients |
| **Planner** | Everything a Member can, plus: review SAP candidates, export them, enter SAP numbers |
| **Chair / Organiser** | Create meetings and agendas, run meeting mode, close meetings |
| **Member** | View meetings of their projects, update status of their own actions, add comments |

A user can belong to several projects, with a role per project.

## 3. Data model

```
Project ─┬─ MeetingSeries ─── Meeting ─┬─ AgendaItem
         │                             ├─ Attendance (User, present/absent/excused)
         │                             ├─ Decision
         │                             └─ ActionItem (raised in)
         └─ ProjectMember (User, role)

ActionItem ─┬─ ActionUpdate (status change / comment history)
            └─ SAP fields (only for SAP candidates)

EmailLog (what was sent, to whom, when)
```

### Main entities

**Project** — name, code, active flag.

**MeetingSeries** — project, name (e.g. "Daily Maintenance Coordination"), default
attendees, default agenda template, recurrence (daily / weekly / ad-hoc), language,
external recipients (people who get the minutes without a login).

**Meeting** — series, date/time, location (room or "Teams"), chair, status
(`planned` → `in_progress` → `closed`), free notes.

**AgendaItem** — meeting, order, title, presenter, time box (min), notes taken live.
Automatic item "Follow-up of open actions" is always first.

**Decision** — meeting, agenda item (optional), text.

**ActionItem**
- reference (auto, e.g. `PRJ1-0042`)
- description, owner (user), due date, priority (low/medium/high/critical)
- status: `open`, `in_progress`, `done`, `cancelled` (+ computed **overdue**)
- project, meeting raised in, agenda item (optional)
- equipment / functional location — **free text** for now
- **type**: `internal` or `sap_candidate`
- closed date, closed in meeting

**SAP fields** (for `sap_candidate` actions)
- SAP object: notification or work order
- notification type, SAP priority, short text (40 chars), long text
- planner review state: `pending` → `exported` → `created_in_sap` / `rejected`
- SAP number (entered by the planner)

**ActionUpdate** — action, user, timestamp, old/new status, comment, meeting (if updated
during a meeting). Gives a full audit trail.

## 4. Workflows

### 4.1 Plan
1. Chair creates a meeting (or it is generated from the series recurrence).
2. Agenda is pre-filled from the series template.
3. "Follow-up of open actions" is auto-populated with all open actions of the project
   (or series) — overdue first.
4. Optional: **send agenda by e-mail** to attendees.

### 4.2 Run (meeting mode)
- Full-screen view designed for a projector / shared Teams screen: large text, minimal
  clicks.
- Walk through carried-over actions: one click for **Done / Still open (new due date) /
  Cancelled**, with optional comment.
- Add new actions and decisions inline under each agenda item.
- Record attendance.
- Usable on a tablet / phone for the minute-taker.

### 4.3 Close
- Chair closes the meeting → minutes are generated (agenda, decisions, actions, attendance).
- **Minutes e-mailed** to attendees and series recipients (PDF attached) and downloadable.

### 4.4 SAP hand-off (Excel)
1. During the meeting, an action is marked **SAP candidate** with equipment/FL and
   short text.
2. Planner sees a **"SAP queue"** of pending candidates; reviews, edits, or rejects.
3. Planner exports selected candidates to Excel (template layout to be agreed later).
4. After creating them in SAP, the planner enters the notification / WO number.
5. *(Later)* import SAP list exports to sync status.

## 5. E-mail service

Same set-up as JPH Housekeeping: **Brevo** transactional API (Resend as alternative),
sent from GitHub Actions jobs. Free plan: 300 e-mails/day.

| E-mail | When | To |
|---|---|---|
| Agenda | On demand, before the meeting | Attendees |
| Minutes (PDF attached) | When the chair closes the meeting | Attendees + series recipients |
| New action assigned | Sent in the batch run after the meeting closes | Action owner |
| Action reminder digest | Daily at a set time (e.g. 07:00) | Each owner with actions overdue or due in ≤ 2 days — **one e-mail per person**, not per action |
| Weekly summary | Weekly (e.g. Monday 08:00) | Project leads / admin: open, overdue, closed, SAP queue per project |

- All e-mails in the user's language (EN/FR); series language for minutes.
- Each user can turn off reminder digests (not minutes).
- Admin › Settings: sender name, reminder digest time, weekly summary day and time,
  reminder look-ahead (days), on/off per e-mail type. Defaults: 07:00 daily, Monday 08:00 weekly.
- Every send is written to `EmailLog`.
- Volume estimate: ~4 daily meetings × ~20 recipients = ~80 minutes e-mails + ≤ 80
  digests ≈ 160/day — inside the free 300/day. If more projects are added, move to the
  paid Brevo tier or combine minutes + actions into one e-mail.

## 6. Dashboard and action plan

### 6.1 Dashboard
Filters: project, series, owner, status, priority, type (internal / SAP), due-date range,
equipment (text search).

Widgets:
- KPI tiles: open actions, overdue, due this week, closed this month, SAP queue size
- Actions by status per project
- Overdue by owner
- Opened vs closed over time
- Upcoming meetings

### 6.2 Extractable action plan
The filtered action list can be exported as:

| Format | Use | How |
|---|---|---|
| **Excel (.xlsx)** | Working file, filtering, sharing | In the browser (SheetJS), as in Housekeeping |
| **CSV** | Import into other tools | In the browser (UTF-8 BOM, `;` separated), as in Housekeeping |
| **PDF** | Printing, notice board, meeting packs | Report engine (PDFKit) |
| **Word (.docx)** | Editable reports | Report engine (docx) |

Exports use the user's language for headers, labels and status names. User-entered text
is exported as typed — not translated.

## 7. Technical choices — same platform as JPH Housekeeping

Hosting follows the existing JPH Housekeeping project so there is nothing new to run or pay
for, and code can be reused.

| Part | Where | Tech | Reused from Housekeeping |
|---|---|---|---|
| App | `web/` → GitHub Pages | Vanilla JS web app (installable PWA), Supabase JS | i18n pattern, design system, login screen, admin pages, Excel/CSV export |
| Database, login | `supabase/` | Supabase (Postgres + row-level security + Auth) | `profiles`, `admin_create_user`, username login (`<username>@jph.local`), last-admin protection |
| E-mails, PDF/Word, scheduled jobs | `jobs/` → GitHub Actions (hourly) | Node 22, PDFKit, docx | `email.mjs`, `pdf.mjs`/`docx.mjs` JESA styling, `time.mjs` (Africa/Casablanca), hourly scheduler |
| E-mail | Brevo (or Resend) | | same set-up |
| Design | `design-system/MASTER.md` | UI UX Pro Max skill data; light theme only, Inter, JESA navy | same family as Housekeeping, plus meeting mode, dashboard, tables |

Instant e-mails ("send minutes now") use the same mechanism as Housekeeping's manual
reports: the app inserts a request row, a database trigger starts the GitHub workflow.

Permissions are enforced in the database with row-level security: users only see
projects they belong to.

## 8. Scope and phases

**Phase 1 — MVP**
- Accounts (admin-created), projects, project members
- Meeting series, meetings, agenda, attendance
- Meeting mode with action carry-over and follow-up
- Actions and decisions with history
- Dashboard with filters
- Action plan export: Excel, CSV, PDF, Word
- E-mail: minutes on close, daily reminder digest
- English / French

**Phase 2**
- SAP candidate flag + planner queue + Excel export + SAP number entry
- Agenda e-mail, weekly summary, new-action e-mails
- Recurring meeting generation

**Phase 3**
- SAP status import from Excel list exports
- Teams/Outlook calendar invites, SSO
- Direct SAP interface (OData/RFC)

## 9. Decisions log

| # | Decision |
|---|---|
| 1 | CMMS is SAP PM; integration by Excel for now |
| 2 | Planner owns SAP creation |
| 3 | Hosting = same as JPH Housekeeping (GitHub Pages + Supabase + GitHub Actions + Brevo) |
| 4 | 4 projects, ~20 users each |
| 5 | English + French |
| 6 | Equipment / functional location = free text first |
| 7 | Username + password accounts, no SSO for now |
| 8 | E-mail service included (Brevo, as Housekeeping) |
| 9 | Separate Supabase project for meetings (not shared with Housekeeping) |
| 10 | New repository `jph-meetings` for the app |
| 11 | New dedicated sender address for meeting e-mails |
| 12 | Reminder time, weekly summary day/time and sender name are set in Admin › Settings |

## 10. Open questions

1. **Roles** — to be reviewed later.
2. **SAP upload template** — later.
3. **Sender address** — new address to create and verify in Brevo.

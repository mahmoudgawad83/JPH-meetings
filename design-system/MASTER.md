# JPH Meetings — Design System (Master)

Derived from the **UI UX Pro Max** skill data (github.com/nextlevelbuilder/ui-ux-pro-max-skill),
aligned with the JPH Housekeeping design system so both apps look like one family.

## Sources in the skill data

| Data file | Row | Used for |
|---|---|---|
| `products.csv` | #16 *Productivity Tool* | Primary style: **Flat Design + Micro-interactions**, secondary *Minimalism & Swiss*; "ease of use, speed & efficiency"; dashboard style *Drill-Down Analytics* |
| `products.csv` | #5 *B2B Service* | *Accessible & Ethical + Minimalism & Swiss*, "professional blue + neutral grey" |
| `products.csv` | #55 *Home Services / maintenance, inspection* | Same family as Housekeeping: *Flat Design + Accessible*, trust blue + safety orange |
| `colors.csv` | #51 *Construction* (industrial grey + safety orange), #102 *Inventory* (slate + green) | Neutral and status colours, adapted to light-only |
| `typography.csv` | #5 *Minimal Swiss* | **Inter** only — "dashboards, admin panels, enterprise apps" |
| `charts.csv` | #1 Trend, #2 Compare categories, #3 Part-to-whole | Dashboard charts (see §8) |
| `ux-guidelines.csv` | Forms, Accessibility, Layout, Performance | Rules in §6 and checklist §10 |

## 1. Theme
**Light only.** No dark surfaces anywhere (user requirement). `<meta name="color-scheme" content="light">`
so devices in dark mode still render light. No dark-mode stylesheet.

## 2. Colour tokens (same as Housekeeping)

| Token | Hex | Use | Contrast |
|---|---|---|---|
| `--bg` | `#F8FAFC` | page background | — |
| `--surface` | `#FFFFFF` | cards, tables, dialogs | — |
| `--muted` | `#F1F5F9` | chips, inputs at rest, table header | — |
| `--border` | `#E2E8F0` | dividers, card and table borders | — |
| `--text` | `#1E293B` | body text | 14.6:1 on white |
| `--text-2` | `#475569` | secondary text, labels | 7.6:1 on white |
| `--primary` | `#253C8D` | primary buttons, titles, active nav (JESA navy) | 9.6:1 with white |
| `--primary-soft` | `#EAF0FB` | selected row, active nav pill, highlights | — |
| `--cyan` | `#00BBED` | icon tone fill (20%), focus accent; **never text** | — |
| `--accent` | `#C2410C` | safety orange: overdue, warnings | 5.2:1 with white |
| `--danger` | `#B91C1C` | critical, destructive actions | 6.5:1 with white |
| `--success` | `#047857` | done / closed | 5.5:1 with white |
| `--info` | `#1D4ED8` | links | 6.7:1 with white |

### Action status — never colour-only
Every status badge shows **icon + label** (ux-guidelines #37 "Color Only").

| Status | Fill | Text | Icon |
|---|---|---|---|
| Open | `#E2E8F0` | `#334155` | circle |
| In progress | `#DBEAFE` | `#1E40AF` | half circle |
| Done | `#D1FAE5` | `#065F46` | check circle |
| Cancelled | `#F1F5F9` | `#64748B` (strikethrough label) | x circle |
| **Overdue** (extra flag) | `#FFEDD5` | `#9A3412` | clock alert + "Overdue · 3 d" |

### Priority
Same scale as Housekeeping severity, with letter: L / M / H / C.

| Priority | Fill | Text |
|---|---|---|
| Low | `#E2E8F0` | `#334155` |
| Medium | `#FEF3C7` | `#92400E` |
| High | `#FFEDD5` | `#9A3412` |
| Critical | `#FEE2E2` | `#991B1B` |

### Type tag
- **Internal** — outline chip, `--text-2`
- **SAP** — `--primary-soft` fill, `--primary` text, "SAP" label + SAP number when known

## 3. Typography (Inter)
Scale: 12 / 14 / 16 (body) / 18 / 22 / 28 px. Line height 1.5 body, 1.25 headings.
Weights 400 / 500 / 600 / 700. Inputs never below 16px (no iOS zoom).
Tables use `font-variant-numeric: tabular-nums` for dates, counts and references.

**Meeting mode** (projector) scale: body 22px, item titles 28px, headings 36px.

## 4. Spacing & shape
4/8 rhythm: 4, 8, 12, 16, 24, 32, 48. Radius 10px (controls), 14px (cards), 20px (dialogs).
One shadow: `0 1px 2px rgba(15,23,42,.06), 0 4px 12px rgba(15,23,42,.06)`.

## 5. Layout

| Screen | Layout |
|---|---|
| Desktop (≥ 1024px) | Left sidebar nav (Dashboard, Meetings, Actions, SAP queue*, Admin*) + content max-width 1280px |
| Tablet (600–1023px) | Collapsible sidebar, same content |
| Phone (< 600px) | Top bar + bottom tab bar (≤ 5 items: Dashboard, Meetings, My actions, More) |
| Meeting mode | Full screen, no nav; top strip = meeting title, timer, attendance count, "Exit" |

\* by role.

- **Dashboard**: KPI tile row → filter bar → charts (2 columns desktop, 1 phone) → action table.
- **Action table**: sticky header, sortable columns, row click opens a side panel (desktop) or
  full page (phone). On phones the table becomes cards (reference, description, owner, due, status).
- **Filter bar**: chips showing active filters + "Clear all"; filters persist in the URL so a filtered
  view can be shared and the **Export** button always exports exactly what is shown.

## 6. Interaction rules
- One primary action per screen (e.g. "New meeting", "Start meeting", "Export").
- Visible labels on every input; required fields marked; errors inline under the field with
  `aria-describedby` (ux-guidelines #54, #55, #59).
- Validate on blur; submit buttons show spinner and are disabled while saving (#56, #61).
- Native input types: `date`, `time`, `email`, `search`.
- Pressed/hover feedback via background change only (no layout shift, #19).
- Toasts for success via `role="status"`; destructive actions need confirmation.
- Touch targets ≥ 48×48px on touch devices, ≥ 8px apart.
- `prefers-reduced-motion` disables transitions; transitions 150–200ms on colour/opacity/transform only (#13).
- Visible 3px focus ring (`--primary`, offset 2px); full keyboard use in meeting mode
  (↑/↓ move between actions, `D` done, `O` still open, `N` new action).

## 7. Meeting mode (projector / shared Teams screen)
- Readable from the back of a room: projector type scale (§3), high contrast, no thin greys
  below `--text-2`.
- Left: agenda list with current item highlighted (`--primary-soft`). Right: current item content.
- First item always **Follow-up of open actions**: one card per action with big
  **Done / Still open / Cancelled** buttons (icon + label) and a due-date picker for "Still open".
- "+ Action" and "+ Decision" always visible at the bottom of the current item.
- Auto-save every change; "Saved" indicator in the top strip; works if Wi-Fi drops briefly
  (queue and retry).

## 8. Dashboard charts (from `charts.csv`)

| Question | Chart | Notes |
|---|---|---|
| Open / overdue / due this week / SAP queue | **KPI tiles** | Number + label + small delta vs last week |
| Actions by status per project | **Horizontal stacked bar** (#2/#3) | ≤ 5 status segments, labels on bars |
| Overdue by owner | **Horizontal bar** sorted desc (#2) | Top 10, rest in "Others" |
| Opened vs closed over time | **Line chart**, 2 series (#1) | Weekly buckets, ≥ 4 points else show tiles |

- Chart.js; status colours from §2; every chart has a title, legend with text, and a
  "View as table" toggle (accessibility fallback).
- Clicking a bar filters the action table (drill-down, per products.csv #16).

## 9. Icons
Same as Housekeeping: custom two-tone line icons on a 24px grid, 1.8px round stroke in
`currentColor` + a `.tone` shape filled with JESA cyan at 20%. Lucide as fallback.
Icons always next to a text label; decorative icons `aria-hidden="true"`, icon-only buttons
get `aria-label`.

## 10. Exports and e-mails
- PDF / Word: JESA corporate style shared with Housekeeping reports (navy header, logo,
  light table stripes `#F8FAFC`), A4 landscape for the action plan, portrait for minutes.
- Excel: header row navy with white bold text, frozen header, auto-filter, status cells
  filled with the status fill colours, dates as real Excel dates.
- E-mails: single column, max 640px, white background, navy header bar, plain-text fallback.

## 11. Pre-delivery checklist
- [ ] No dark backgrounds anywhere; `color-scheme: light` set
- [ ] Text contrast ≥ 4.5:1 (body), ≥ 3:1 (large text, UI borders)
- [ ] Status / priority / overdue never shown by colour alone
- [ ] Every input has a visible label; errors inline next to the field
- [ ] Buttons show loading state; no double submit
- [ ] Keyboard: all actions reachable, visible focus ring
- [ ] Phone 375px: no horizontal scroll, tables become cards
- [ ] Meeting mode readable at projector scale; works with keyboard only
- [ ] All UI text available in English and French; no truncated French labels
- [ ] `prefers-reduced-motion` respected
- [ ] Export output matches the filtered view on screen

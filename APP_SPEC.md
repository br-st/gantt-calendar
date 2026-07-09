# Gantt Calendar App — Build Specification

This document is a complete functional and technical specification of a Gantt-chart project-management web app. It is written to be handed to a developer or an AI coding agent as a build prompt. The app's defining trait: **it has no database of its own for tasks/projects** — it treats a calendar platform as the task store (each "project" is a calendar, each "task" is a calendar event) — plus a small key-value database for cross-device settings, and a third-party auth provider for login. All three of those integrations are described here as **swappable adapters** with explicit contracts, so the app can be rebuilt against Outlook/CalDAV/a native Postgres schema, any document database, and any OAuth/identity provider, instead of the reference implementation's Google Calendar + Firebase Firestore + Firebase Auth.

Read this top to bottom before building: Section 1 explains the core architectural bet, Section 2 gives the adapter contracts, Section 3 the data model, Section 4 the full feature spec, Section 5 the visual/UI spec, Section 6 non-functional requirements, and Section 7 a suggested build order.

---

## 1. Core Architectural Bet

Most Gantt/PM tools own their data. This app deliberately does not — it is a **visualization and workflow layer on top of a calendar the user already has**, so that:

- Tasks show up in the user's normal calendar app too (mobile notifications, other integrations, etc. come for free).
- There's no data-migration story: connecting a project just means tagging an existing calendar.
- Sharing/permissions piggyback on the calendar platform's native sharing (owner/writer/reader roles), not a bespoke ACL system.

The cost of this bet: every "task field" that isn't natively part of a calendar event (folder, dependencies, staff assignment, completion status, color, task type) has to be smuggled onto the event as structured metadata, and read back out again. Section 2.2 specifies exactly how.

A second, smaller piece of state — staff tag definitions and a handful of app-wide settings — doesn't fit naturally into calendar events (it's not date-bound, and it needs to be visible before any project is even loaded) and lives in a tiny separate key-value store instead.

Everything else in the app (Gantt rendering, drag-to-reschedule, dependency arrows, conflict detection, etc.) is pure client-side logic over whatever the two adapters return, and is platform-agnostic already.

---

## 2. Platform Adapters

Define three adapter interfaces. The app only ever talks to these — no component should import a vendor SDK directly.

### 2.1 AuthAdapter

```ts
interface AuthAdapter {
  // Subscribes to auth state. Calls onSignedIn once a session exists AND a
  // valid access token for the CalendarAdapter's API is available; calls
  // onSignedOut otherwise (including on token loss). Returns an unsubscribe fn.
  init(onSignedIn: (user: AuthUser) => void, onSignedOut: () => void): () => void;

  // Triggers an interactive login (e.g. OAuth popup/redirect). Must request
  // whatever scope the CalendarAdapter needs (e.g. full calendar read/write).
  signIn(): Promise<{ user: AuthUser; accessToken: string }>;

  signOut(): Promise<void>;

  // Returns the current access token for calling the calendar API, or null.
  getAccessToken(): Promise<string | null>;
}

interface AuthUser {
  email: string | null;
  displayName: string | null;
}
```

**Reference implementation**: Firebase Auth with a Google OAuth provider, scoped to `https://www.googleapis.com/auth/calendar`. The OAuth access token (not the Firebase ID token) is what's cached and sent to the calendar API. Token is cached in `localStorage` under a single key; on a 401 from the calendar API, the adapter signs out and reloads the page (a full re-login is required — no silent refresh in the reference implementation, which is a known gap worth improving in a rebuild: a real implementation should refresh the OAuth token before it expires instead of waiting for a 401).

**Swap-in candidates**: Auth0, Clerk, Supabase Auth, NextAuth, a bespoke JWT server — as long as it can also broker/store an access token scoped to whatever CalendarAdapter you pair it with (this is the awkward part: most identity providers aren't also OAuth brokers for a *third-party* API's scopes, so in practice AuthAdapter and the token-acquisition half of CalendarAdapter are often the same vendor, e.g. "sign in with Google" *is* how you get a Google Calendar token).

### 2.2 CalendarAdapter

This is the core adapter. A "Project" is a calendar; a "Task" is an event on that calendar with structured metadata attached.

```ts
interface CalendarAdapter {
  // Calendars the signed-in user can see at all, regardless of whether
  // they're tagged as a Gantt project yet. Used for "connect existing
  // calendar" and "relink project" pickers.
  listAllCalendars(): Promise<{ id: string; title: string }[]>;

  // Calendars already tagged as Gantt projects (see tagging convention
  // below), with the access role the current user holds on each.
  listProjects(): Promise<Project[]>;

  // Calendars visible to the user that are NOT yet tagged as Gantt
  // projects (feeds the "connect" picker, excluded once tagged).
  listUnconnectedCalendars(): Promise<Project[]>;

  createProject(calendarName: string, displayName: string): Promise<Project>;
  // Tags an existing calendar as a Gantt project (or re-tags with a new
  // display name — this doubles as "rename").
  connectProject(calendarId: string, displayName: string): Promise<Project>;
  // Untags a calendar. MUST NOT delete the underlying calendar or its
  // events — this is a "remove from Gantt", not a destructive delete.
  disconnectProject(calendarId: string): Promise<void>;
  // Hard-deletes the calendar (only reachable via an explicit
  // "delete calendar" action if you choose to expose one; the default
  // "remove project" UI action in this spec uses disconnect, not this).
  deleteProjectPermanently(calendarId: string): Promise<void>;
  updateProjectDisplayColor(calendarId: string, color: string): Promise<void>;
  // Copies a calendar and all its events into a new one (used by "duplicate
  // project"). Best-effort per event; a failure on one event must not abort
  // the rest.
  duplicateProject(sourceCalendarId: string, newCalendarName: string, newDisplayName: string): Promise<Project>;

  // All events on a calendar, decoded into Tasks (see 2.2.1 for the
  // metadata encoding). Every task in the return value must have all-day
  // start/end dates (see 2.2.2).
  listTasks(projectId: string): Promise<Task[]>;
  createTask(projectId: string, task: Partial<Task>, projectDisplayName: string): Promise<Task>;
  updateTask(projectId: string, taskId: string, changes: Partial<Task>, projectDisplayName: string): Promise<Task>;
  deleteTask(projectId: string, taskId: string): Promise<void>;

  // Sharing, mapped onto the calendar's native ACL. Only meaningful for
  // calendar platforms with a sharing model (most do). role is coarse by
  // design — this app has exactly two: can-view, can-edit.
  listCollaborators(calendarId: string): Promise<Collaborator[]>;
  addCollaborator(calendarId: string, email: string, role: 'reader' | 'writer'): Promise<void>;
  updateCollaboratorRole(calendarId: string, collaboratorId: string, role: 'reader' | 'writer'): Promise<void>;
  removeCollaborator(calendarId: string, collaboratorId: string): Promise<void>;

  // Read-only external events used for calendar shading (see 4.7). Not
  // Gantt tasks — e.g. a company holidays calendar.
  listRawEvents(calendarId: string, timeMinIso: string): Promise<RawExternalEvent[]>;
}

interface Collaborator {
  id: string;
  email: string;
  role: 'reader' | 'writer' | 'owner' | string;
}

interface RawExternalEvent {
  startDate: Date; // all-day or timed, adapter's choice — only used for date matching
}
```

#### 2.2.1 Task metadata encoding onto a calendar event

A calendar event natively gives you: title, description/notes, start/end, attendees, and (on most platforms) a private key-value bag of custom metadata plus a per-event color. Map `Task` onto that as follows:

| Task field | Encoding |
|---|---|
| `id` | The event's native ID. |
| `title` | Event title, BUT prefixed with the project's display name for legibility in the user's native calendar app: `"[<projectDisplayName>] : <title>"`. Store the un-prefixed original title in the metadata bag (`originalTitle`) so it round-trips exactly; fall back to stripping the `[...] : ` pattern from the event title if `originalTitle` is missing (covers events created before this convention, or created directly in the calendar UI). |
| `startDate` / `endDate` | Event start/end. **Must always be all-day** — see 2.2.2. |
| `folder` | Metadata: `folder` (string, empty string if none — a task with no folder is bucketed as "Uncategorized" at read time). |
| `parentId` | Metadata: `parentId` (string, empty if top-level). Enables one level of subtask nesting; a subtask's own `parentId` must reference another task's `id` within the same project. |
| `type` | Metadata: `type`, one of `task` \| `delivery` \| `feedback`. Default `task`. `delivery` and `feedback` render as milestone markers instead of bars (see 4.4.3). |
| `status` | Metadata: `status`, one of `active` \| `complete`. Default `active`. See 4.4.6 for the side effect this has on `notes`. |
| `color` | Metadata: `color` (hex string). Falls back to the event's native color field, then a default, if unset. |
| `staffIds` | Metadata: `staffIds`, a JSON-stringified array of StaffTag IDs (see 3.3). Default `"[]"`. |
| `dependencies` | Metadata: `dependencies`, a JSON-stringified array of task IDs this task depends on (predecessors). Default `"[]"`. |
| `notes` | The event's native description/body field. |
| `invitees` | The event's native attendee list, mapped to plain email strings. |
| `projectId` | Not stored on the event — it's the calendar ID, supplied by the caller/context. |

On every read, apply this decoding uniformly (a shared `mapEventToTask`-style function used by both the "list" and "create/update response" code paths, so the two never drift).

#### 2.2.2 All-day-only constraint

**Every task must be a full-day event with no time-of-day component**, regardless of type. `createTask`/`updateTask` must always write start/end as calendar dates (not date-times), computing the platform's "end" field as exclusive (day-after-last-day) if that's the platform's convention, and converting back to an inclusive end date on read. Do not special-case any task `type` to use a timed event — deliveries, feedback, and regular tasks are all all-day.

*(The reference implementation went through an iteration where it auto-corrected legacy timed events back to all-day on every sync, including a fallback to skip single instances of recurring events which Google's API refuses to convert in place — and later ripped that auto-correction back out because it wasn't reliable enough in practice. Don't rebuild that auto-fixer; just make sure every write path only ever produces all-day events, and treat any pre-existing timed event as a data-quality issue outside the app's scope rather than something to silently mutate.)*

**Reference implementation**: Google Calendar API v3. Calendars are the "project" unit; `extendedProperties.private` is the metadata bag (a flat string→string map — hence the JSON-stringify/parse for array fields); a calendar is "tagged" as a Gantt project by prefixing its `description` field with a sentinel string (`"Gantt Project"`) plus a `DisplayName: <name>` line (since Google Calendar's own `summary` field is awkward to reuse as a distinct "internal name" vs "display name" pair — the internal calendar name and the Gantt-facing display name are intentionally allowed to differ, e.g. so multiple same-named clients don't collide in the underlying calendar list). Access roles come from the Calendar List API (`owner` / `writer` / `reader`). Sharing maps onto the Calendar ACL API — *note*: granting/revoking access on that API only succeeds for calendar owners; a writer attempting it gets a 403, which must be surfaced as a real error rather than silently swallowed (an easy trap: don't assume every 403 means "tried to re-grant the owner their own access" — check that specifically before treating it as a benign no-op).

**Swap-in candidates**: Microsoft Graph (Outlook Calendar) — has an equivalent extended-properties bag and delegated sharing model. CalDAV — has no native ACL/sharing concept and no structured custom-property bag as clean as Google's (would need to encode metadata into the event's `X-` properties or the description field as a delimited block); a CalDAV-backed build should treat `listCollaborators`/`addCollaborator`/etc. as unsupported (hide that UI) rather than faking it. A **plain relational/document database** (no real "calendar platform" at all) is also a valid target — in that case `Project` is just a row/document instead of a calendar, `listAllCalendars`/`listUnconnectedCalendars` collapse to "not applicable" (skip the connect/duplicate flows and only support create), and sharing is a real ACL table you own. This is the simplest adapter to implement and a reasonable default if the calendar-interop feature isn't actually valued by your users.

### 2.3 DatabaseAdapter

Only used for two things that don't belong on a calendar: staff tag definitions, and a couple of app-wide display settings (accent color, theme). Deliberately tiny.

```ts
interface DatabaseAdapter {
  // Fires immediately with the current value and again on every change from
  // any client. Used so staff tags stay in sync across devices/users live.
  subscribeStaffTags(onUpdate: (tags: StaffTag[]) => void): () => void;
  upsertStaffTag(tag: StaffTag): Promise<void>;
  deleteStaffTag(tagId: string): Promise<void>;

  subscribeAppSettings(onUpdate: (settings: Partial<AppSettings>) => void): () => void;
  saveAppSettings(settings: Partial<AppSettings>): Promise<void>;
}
```

**Design constraint learned the hard way**: store each staff tag as its own row/document keyed by tag ID, **not** as a single array field on one shared settings document. An array-field design means two users editing tags around the same time silently clobber each other (last full-array write wins) — the reference implementation hit this bug in production and had to migrate. Per-row storage means concurrent edits to *different* tags never conflict, and a delete/create can't accidentally erase a sibling tag someone else just added. If you migrate from an old array-shaped store, do it as a one-time best-effort copy-then-clear on first read, not a blocking migration — see the note on defensive validation below.

Also: whatever backing store you pick, **validate every written record's shape at the write layer** (e.g. database security rules, an API-layer schema check), not just in client code, and validate *every element* if the store ever does end up holding a list — a rule that only checks the first item is worse than no rule, because it looks safe.

**Reference implementation**: Firebase Firestore, with security rules requiring `request.auth != null` for reads/writes, a subcollection `app_data/global_settings/staffTags/{tagId}` (one doc per tag, id/name/color, each field-length-capped), and a sibling `accentColor` field on the parent `global_settings` doc. Real-time sync via `onSnapshot`.

**Swap-in candidates**: any document DB with live-query support (Supabase Realtime + Postgres, DynamoDB + AppSync, PocketBase) maps directly. A polling-based REST API also works — just have `subscribeX` poll on an interval instead of pushing; nothing else in the app depends on push being instantaneous.

---

## 3. Data Model

```ts
interface Project {
  id: string;              // = calendar ID in the reference implementation
  title: string;           // display name
  description?: string;
  backgroundColor?: string;
  accessRole?: string;     // 'owner' | 'writer' | 'reader' (platform-defined)
}

interface Task {
  id: string;
  title: string;
  startDate: Date;
  endDate: Date;           // inclusive
  folder?: string;
  parentId?: string;
  type?: 'task' | 'delivery' | 'feedback';
  status?: 'active' | 'complete';
  color?: string;
  projectId?: string;
  staffIds?: string[];
  dependencies?: string[]; // IDs of tasks this task depends on (predecessors)
  notes?: string;
  invitees?: string[];     // email addresses
}

interface StaffTag {
  id: string;
  name: string;
  color: string;           // hex
}

// Client-local convenience object, not synced to any backend — a saved
// combination of "which projects are active" + "which staff are filtered
// in", so a user can jump between views quickly. Persisted to
// localStorage in the reference implementation (per-browser, not shared).
interface Preset {
  id: string;
  name: string;
  projectIds: string[];
  staffIds: string[];
}

interface AppSettings {
  accentColor: string;             // hex, drives the CSS accent variable
  theme?: 'light' | 'dark';
  nationalHolidayCalendarId?: string;
  nationalHolidayColor?: string;
  officeHolidayCalendarId?: string;
  officeHolidayColor?: string;
  staffTags: StaffTag[];           // hydrated from DatabaseAdapter, not stored inline
}
```

Notes:
- `Task.dependencies` stores predecessors only (this task depends on these). "Successors" (tasks that depend on *this* one) are never stored — always derived at read time by scanning every other task's `dependencies` for this task's ID. Keep it that way; storing both directions invites the two getting out of sync.
- A task with no `folder` is bucketed into a synthetic `"Uncategorized"` folder for grouping/sorting purposes, but the field itself stays empty/undefined on the record.
- `id` generation for anything created client-side before a backend round-trip (e.g. optimistic preset IDs) should use `crypto.randomUUID()` **with a fallback**, because `crypto.randomUUID` is only defined in secure contexts (HTTPS or localhost) — a deployment served over plain HTTP will otherwise throw at the exact moment a user clicks "add". Fallback to a manual RFC4122-ish v4 generator using `Math.random()` when `crypto.randomUUID` isn't a function.

---

## 4. Feature Specification

### 4.1 Authentication & session

- Landing screen when signed out: logo, app name, one-line description, single "Sign in with Google"-style button (whatever the AuthAdapter's provider is) styled with the provider's real logo/colors. No other UI is reachable signed-out.
- On sign-in success, immediately kick off loading the user's projects.
- On access-token loss/expiry (401 from any calendar call), force a full sign-out and reload rather than leaving the UI in a half-authenticated state.

### 4.2 Projects

- **Sidebar list** of all connected projects, each row: a small color-coded toggle dot, the project title, drag-handle-free drag-and-drop reordering (native HTML5 drag events, reordering a client-side array — order is a local preference, not synced), and on hover a color picker (native color input) to recolor the project.
- **Active projects** = a subset of connected projects currently "on" (toggled via the sidebar row) — this is what actually feeds the Gantt/List view and task loading. Newly loaded projects default to all-active if none were active yet.
- **Add Project modal**, three tabs:
  1. *Create* — name (internal) + display name (shown in app) → `createProject`.
  2. *Connect* — pick from calendars not yet tagged → `connectProject`. Only calendars the platform reports as not-yet-tagged are listed.
  3. *Duplicate* — pick any existing tagged project as a source, give the copy a new internal + display name → `duplicateProject`.
- **Remove project** = `disconnectProject` (untag, keep the underlying calendar and all its events intact) behind a confirmation dialog that explicitly says the calendar itself is not being deleted. This is the only "delete" action exposed in the main UI — see 4.9.2 for where it lives.
- **Rename** = calling `connectProject` again with a new display name (re-tagging is idempotent and doubles as rename — no separate rename endpoint needed).
- **Relink** = changing which underlying calendar a project's display slot points to: disconnect the old calendar, connect the new one under the same display name, confirm first (explicitly warn that tasks on the old calendar will no longer show up here — this is a "change of what I'm looking at", not a task migration).

### 4.3 Staff tags & filtering

- Defined centrally (Settings, see 4.9), each with a name + color, backed by the DatabaseAdapter.
- Sidebar "Filter Users" section: multi-select toggle list of tags, "All"/"Clear" shortcuts. Filtering by staff affects both Gantt and List views: a task matches if it or (for a parent/child pair) its counterpart carries any selected tag.
- Assigned to a task via the Task modal as colored toggle chips.
- Rendered as small colored pill chips wherever a task is shown with its staff (Gantt row, List view, hover popup) — except on completed tasks, where staff chips are suppressed (see 4.4.6).

### 4.4 Tasks

#### 4.4.1 CRUD

- Create/edit via a single modal: title, project (if multiple active), folder (existing-folder dropdown + "custom" free-text fallback), parent task (top-level tasks in the same project only — one level of nesting), type (task/delivery/feedback radio), completion checkbox (4.4.6), color swatch picker, start/end date pickers (changing start past the current end pulls end along with it), dependency multi-select ("Depends On"), reverse dependency multi-select ("Blocks" — edits the *other* tasks' `dependencies` arrays on save, not this task's own record), staff tag chips, guest emails (comma-separated → attendee list), notes textarea.
- Read-only projects (`accessRole === 'reader'`) render the whole modal with all inputs disabled and no Save button.
- Delete requires no confirmation modal in the Gantt/List row actions (a bare trash icon) — keep it that way, don't add a confirmation the reference implementation doesn't have, unless you have a reason to diverge.

#### 4.4.2 Folders & ordering

- Tasks group into folders within a project. Three default folder names always exist as headers even if empty (a template scaffold: e.g. "Pre-Production" / "Production" / "Post-Production" — rename to whatever fits your domain, or make configurable). Any other folder name used by a task creates an ad-hoc folder.
- **Folder ordering rule**: folders sort by their *earliest task's start date* — a folder whose first task starts sooner appears above one whose first task starts later. Empty default folders (no tasks yet) and same-start-date ties fall back to a fixed default-folder order, then alphabetical.
- Within a folder: top-level tasks sorted by start date; each top-level task is immediately followed by its own children (also start-date sorted); tasks whose declared parent doesn't actually exist in this folder render at the end as orphans.
- Folders are collapsible (client-local expand/collapse state, keyed by `projectId + folderName`), with a "collapse/expand all" toggle.
- Renaming a folder = bulk-updating the `folder` field on every task currently in it.

#### 4.4.3 Milestones (delivery / feedback types)

- `delivery` and `feedback` tasks render as a small diamond/circle marker instead of a bar (diamond = delivery, circle = feedback), colored per-task, with a subtle glow.
- Otherwise participate in the same folder/dependency/staff system as regular tasks.

#### 4.4.4 Dependencies & the arrow overlay

- Directed predecessor→successor arrows drawn as an SVG overlay across the whole timeline, connecting the end of the predecessor's bar to the start of the successor's. Clicking an arrow removes that dependency (with a hover state that previews the removal in red).
- In the dense/compact rendering mode (4.5.4), suppress an arrow entirely if the two connected tasks share the same start date or the same end date — at that zoom level they're already packed visually adjacent (or overlaid, see 4.5.4's milestone rule) and the line is just noise.

#### 4.4.5 Import (CSV)

- A modal: pick a target (active) project, upload a `.csv` with at minimum Title/Start/End columns (matched by fuzzy header-name search — anything containing "title"/"name"/"task", "start", "end" — falling back to column position 0/1/2 if no header matches). Every row becomes a new task in an "Imported Tasks" folder, `startDate` parsed leniently, `endDate` defaulting to `startDate` if missing/unparseable, rows with no title or unparseable start date skipped silently. **Imported tasks must be persisted through the same `createTask` path as any other task** — don't take a shortcut that only updates local UI state, or imports will vanish on next reload.

#### 4.4.6 Completion status

- A task can be toggled complete via a small custom checkbox control (not a native `<input type="checkbox">` — see 5.4 for the exact visual spec), available both inline on the Gantt row and inside the Task modal.
- **Side effect on notes**: the moment a task's status becomes `complete`, prepend the literal string `[COMPLETE]` to its notes field — on its own line above any existing notes, or as the entire note if it was empty — unless the notes already start with that marker (idempotent: toggling complete → active → complete again must not stack a second copy). Do this at the single write chokepoint (`updateTask`), not in every UI callsite that can trigger a status change, so it can't be bypassed.
- Completed tasks visually shrink in the Gantt chart: the row halves in height, the title text shrinks a size, staff chips are hidden, and the row/cell background tints faint green. The corresponding timeline-side row must shrink by the same amount so the two panels stay vertically aligned (row-height math for hover/dependency-arrow positioning has to account for the variable height, not assume a fixed row height).
- Completed tasks are **entirely excluded** from: the Sequential List view (4.6), and conflict detection (4.8).

### 4.5 Gantt Chart View

Two-panel layout: a fixed-width left panel (project → folder → task hierarchy, names + metadata) and a horizontally+vertically scrollable right panel (day-grid timeline), with a shared sticky day/month header above the right panel and a shared vertical scroll link between the two panels.

#### 4.5.1 Timeline grid

- Days rendered as fixed-width columns; column width = (a constant viewport-width budget) ÷ (number of days the current zoom level wants visible), so more zoomed-out = narrower columns, not more columns squeezed into the same space, i.e. total visible span changes, not total scrollable range.
- Zoom presets: 1 month / 2 weeks / 1 week / 4 days (visible-day counts, not literal date ranges) — plus mouse-wheel-over-the-day-row to step zoom up/down by one day at a time (clamped to a sane min/max, e.g. 4–90).
- Weekends, a "today" column, and (optionally) two categories of imported holiday-calendar events (a "national" and an "office" calendar, each with its own configurable shading color) get subtle background tinting. A user can click any day column to toggle a stronger highlight on it (for eyeballing a specific date across many rows).
- **Today marker**: a bright accent-colored vertical line with a ball at its top, spanning from the top of the month-row header down through the entire scrollable timeline body — it must visually read as one continuous indicator even though the header and the scrollable body are two separate DOM/scroll containers; render the ball in the header's own coordinate space and the line-only continuation in the body's, kept horizontally in sync because header and body already share a synced horizontal scroll position.
- Do **not** put a special border/gridline color on today's column — a background tint is enough; a colored border reads as more noise than signal once the marker line is already there.

#### 4.5.2 Default scroll position & "Today" action

- On first load (once the date range is known), auto-scroll so **today sits 2 days in from the left edge** of the visible timeline — except at the narrowest (4-day) zoom, where there's no 2-day margin to spare, so today should be the leftmost visible day instead.
- This is a one-time initial positioning, not something that re-fires every time the task list changes underneath the user (guard with a "have I already done this" flag) — don't fight a user who's deliberately scrolled elsewhere.
- Provide an explicit "Today" button in the toolbar (placed before the zoom controls) that re-applies the exact same left-edge rule on demand, at whatever zoom level is currently active.

#### 4.5.3 Full View row rendering

- One row per task (52px tall; 26px if completed, see 4.4.6), grouped under folder header rows (34px) under project header rows (34px, sticky).
- Each project header row also carries a "span indicator" per folder underneath it (see 4.5.5) *only in Compact View* — in Full View, folders carry their own span indicator individually instead.
- Row shows: a completion checkbox, the milestone icon (if applicable) or an indent arrow (if a subtask), the title, an inline edit/delete icon pair revealed on hover, staff chips underneath, and (when a "show dates" toggle is on and Compact View is off) a right-aligned date range + day-count readout that's independently clickable to jump straight into date-editing.
- Task bars in the right panel: draggable by the body (reschedule, preserving duration), independently draggable by either edge (resize one end), both constrained to whole-day increments; small circular connector handles appear on hover at each end for drawing a new dependency by dragging from one task's edge onto another task.

#### 4.5.4 Compact View

An alternate density mode for the same data, toggled by a Full/Compact switch styled identically to the other toolbar toggle groups (view-mode switcher, zoom buttons) — no bespoke coloring for this one control.

- Instead of one row per task, tasks within a project are **bin-packed** into the minimum number of rows needed so that no two tasks in the same row overlap in date range (a greedy algorithm: sort tasks by start date, place each into the first existing row whose last-placed task ends before this one starts, else open a new row).
- Layered on top of plain date-overlap packing, two relationship-aware rules:
  1. A task can never be packed into a row *above* (an earlier row index than) a task it depends on, even if it would otherwise fit there purely by date — dependencies should never visually run backward/upward.
  2. A feedback/delivery milestone that's dependency-linked ("depends on" *or* "is depended on by") to a task already placed in some row **overlays that same row** directly (skipping the date-overlap check entirely) rather than getting its own row — milestones render as small markers, not bars, so sharing a row with their related task is intentional, not a collision.
- Compact-mode task rows render at **60% of the standard row height** (i.e. 60% of 52px). Project header rows are unaffected by this — only individual task rows shrink.
- The left panel in Compact View doesn't show individual task names per row (there isn't room) — each packed row just shows a task count ("N tasks"). Hovering (or clicking, which "pins" it open) a bar in the right panel shows the same detail popup described in 4.5.6.
- **Implement the bin-packing algorithm exactly once**, called from every place that needs it (left-panel row rendering, right-panel row rendering, the coordinate calculation used for dependency arrows) — do not let three copies of "sort + greedy pack" drift out of sync; a small divergence between them silently breaks visual alignment between the two panels or the dependency-arrow endpoints.

#### 4.5.5 Span indicators

A compact "how long does this whole group span" pill, shown:
- In Full View, on every folder's own header row.
- In Compact View, on every project's own header row (spanning across ALL of that project's currently-filtered tasks, not per-folder — Compact View doesn't render folders separately).

Visually: a translucent rounded pill spanning from the earliest task's start to the latest task's end, with a thin colored tick mark underneath for each individual task's own sub-span within that range.

#### 4.5.6 Hover detail popup

- Hovering any task bar or milestone marker (in **both** Full and Compact View) shows a floating card: title, an edit shortcut icon, dates + duration, folder, type, and staff chips — positioned just above the bar by default.
- **Flip below the bar** instead when showing it above would get clipped by the sticky date header — i.e. when the task's row is near the very top of the scrollable content (a simple row-count/pixel-offset threshold near the top ~4 rows is sufficient; don't over-engineer live viewport collision detection). Also flip when a *second* task's popup is anchored/pinned nearby and showing above would overlap it.
- In Compact View, clicking a bar "pins" its popup open (so it survives the mouse moving away) until another click elsewhere; a pinned popup shows a small "Pinned" badge. This pinning behavior is Compact-View-only — in Full View, clicking a bar opens the edit modal directly instead.

### 4.6 Sequential List View

An alternative to the Gantt chart: a flat, chronologically-sorted card list of every task across active projects (respecting the staff filter), one card per task, each showing: project name and task title at equal visual weight (project name first, in the project's color, separated from the title — not as a small badge, just plain text at the same size as the title), folder tag, date range + duration, staff chips, guest list, and a notes excerpt if present. No milestone icon needed here (the type distinction matters less in a flat list) — a feedback-type task may still show a distinguishing icon if you want, but task/delivery types should not carry a decorative icon in this view. Completed tasks are excluded entirely (see 4.4.6).

### 4.7 Holiday/reference calendars

Two optional slots (configured in Settings) for a "national holidays" and "office closures" calendar, each pointing at any calendar the user can read (not necessarily a Gantt project) purely for date-shading in the Gantt grid — never rendered as tasks, never editable from this app. Each gets its own configurable shading color.

### 4.8 Conflict detection

- A conflict = two active-project tasks (excluding completed ones) whose date ranges overlap **and** who share at least one staff tag — one conflict record per (task-pair, shared-tag) combination, so a person double-booked across three overlapping tasks with the same tag produces multiple conflict entries.
- Signaled by a persistent header icon that turns from neutral to a pulsing warning state when at least one *active* (non-dismissed) conflict exists.
- Conflicts modal: two tabs, "Active" and "Dismissed Tasks". Each conflict card shows the shared staff tag, and both tasks side by side (project name, title, dates) as independently clickable buttons.
  - **Dismiss** moves a conflict card to the Dismissed tab. Track dismissal by a stable key derived from the two task IDs (order-independent — sort them) plus the tag ID, not by array index, so it survives re-renders and re-sorted task lists. A "Restore" action in the Dismissed tab reverses it.
  - Dismissal state does not need to survive a reload (in-memory is fine) unless you have a reason to persist it — this is a "temporarily quiet this" tool, not an audit log.
  - Once every conflict is dismissed (or none exist), the header warning indicator turns off.
  - **Clicking a task** inside either tab closes the modal, switches the app into Gantt View + Full (non-Compact) density if it wasn't already, expands that task's folder if it was collapsed, and scrolls the timeline both horizontally (task's start date, same 2-day-margin rule as 4.5.2) and vertically (task's row centered in the viewport) to bring it into view.

### 4.9 Settings

A modal with two tabs.

#### 4.9.1 General tab

- Accent color picker (drives a single CSS custom property used for all "selected/active" affordances app-wide) and light/dark theme toggle.
- Two holiday-calendar pickers (4.7), each a dropdown of all calendars the user can see plus a shading-color swatch.
- Staff tag management: add/rename/recolor/remove tags, each persisted immediately (per-tag write, per the DatabaseAdapter design constraint in 2.3) rather than staged behind the modal's Save button — only the accent color / theme / holiday settings are staged-and-saved-on-submit; tag edits should never be lost by clicking Cancel.
- Workspace/collaborator management: list everyone with access to any owned active project (merged/deduplicated across all of them by email, preferring the more permissive role when someone has different roles on different projects — reading the list from only "whichever project happens to be first" is a bug, not a simplification), invite by email + role, change role, remove. Only meaningful for platforms with a real sharing/ACL concept (2.2); hide this section entirely if the CalendarAdapter doesn't implement it.
- A version string displayed next to the modal title (e.g. `vMMDD.NN`), bumped on every deploy, purely so a support conversation can confirm which build a user is actually running.

#### 4.9.2 Project Management tab

- One row per project: an editable name field (commits on blur, calls the rename path from 4.2), a "linked calendar" dropdown (defaults to the currently-linked one, lists every other available calendar — changing it triggers the relink flow from 4.2, with its confirmation), and a delete button (the disconnect flow from 4.2, with its confirmation dialog).
- This is the **only** place a project can be deleted from — the old habit of a delete icon directly in the sidebar project list should be removed once this tab exists, to avoid two divergent delete entry points.

### 4.10 Presets

Client-local (not synced) named snapshots of "which projects are active + which staff are filtered in". Save current state as a new preset, apply a preset (replaces current active-projects/staff-filter selection), rename, update-in-place to the current selection, delete. Rendered as a compact list in the sidebar.

---

## 5. Visual/UI Reference

Tech-neutral summary of the reference implementation's design system — reproduce the *relationships*, not necessarily the exact hex values, if rebuilding with different branding.

### 5.1 Theming

All colors are CSS custom properties, redefined for light vs. dark under a single root-level modifier (e.g. a `.dark` class), so every component just references the semantic token (`--bg-primary`, `--tx-primary`, `--border-main`, etc.) rather than a literal color. One additional property, `--accent`, is user-configurable (Settings) and used for every "selected/active" state across the whole app — buttons, active nav toggles, the today-marker, highlighted grid columns — so it must not be hardcoded per-component.

Token groups needed: background (primary/sidebar/header/panel/input/hover), border (subtle/main), text (primary/secondary/tertiary/muted), plus a couple of button-specific pairs (cancel-button bg/hover, icon-button bg/border/hover) and a weekend-shading pair.

### 5.2 Layout shell

- Top nav bar (logo+name left, sync-status pill / user name / conflicts icon / settings icon / logout icon right).
- Left sidebar (collapsible): active-projects list, staff filter, presets, quick actions (add project, import tasks).
- Main content: a toolbar row (view-mode switch, density switch, Today button, zoom buttons, on the far left either the List/Gantt label or an "Add New Task" button when in Gantt mode) above either the Gantt chart or the List view.

### 5.3 Toolbar toggle-button styling

Every grouped toggle control in the toolbar (Gantt/List switch, Full/Compact switch, zoom-level buttons) shares one visual language: a bordered pill container (`bg-input` background, `border-main` border, small rounded corners, thin padding) holding equal-weight buttons; the selected button gets a solid accent-color fill with white text, unselected buttons are muted text that darkens slightly on hover. Don't give any one of these groups a bespoke color scheme (e.g. a status-colored "Compact" button) — the whole point is that they read as one family of controls. The "Today" button (a momentary action, not a toggle) is styled as a single bordered button in the same family rather than as a two-state pill.

### 5.4 Custom completion checkbox

Not a native checkbox. A small square button:
- Unchecked, default: faded/translucent grey box, no visible mark.
- Unchecked, hovered: a checkmark fades in inside the box, in a muted grey — a preview of what clicking will do, not a color change yet.
- Checked (any hover state): box and checkmark both switch to green (a light green tint fill + green border, green checkmark — not a solid green fill with a same-color checkmark, which would be invisible).

Implement as one shared component used everywhere completion is toggleable (Gantt row, Task modal) rather than duplicating the markup.

### 5.5 Row/spacing constants worth naming

- Project header row: 34px. Folder header row: 34px. Standard task row: 52px (26px completed in Full View; 60% of 52px — i.e. ~31px — for any task row in Compact View, project/folder headers excluded).
- Timeline column width = a fixed pixel budget (reference implementation: ~1120px) divided by the current zoom level's day-count.
- Popup card: fixed width (reference implementation: 256px / `w-64`), positioned centered under/over the bar's midpoint, clamped so it never runs past the scrollable timeline's left/right edges.

---

## 6. Non-Functional Requirements

- **Secure-context ID generation**: any client-generated ID (`crypto.randomUUID()`) needs a manual-fallback implementation, since that API throws outside HTTPS/localhost — don't let "works in dev" hide a production-only crash.
- **Backend-side validation**: whatever the DatabaseAdapter is backed by, enforce field shape/length limits at the data layer, not just in the client form. If the store ever holds a list of records rather than one-record-per-key, validate every element on write, not just the first — a partial validator is a false sense of security.
- **Access-token refresh**: the reference implementation punts on this (full re-login on 401) — a production rebuild should proactively refresh before expiry.
- **Optimistic UI + reconciliation**: task edits, staff-tag edits, and project color changes should update local state immediately and reconcile with (or roll back on failure from) the backend call, so drag-to-reschedule and inline toggles feel instant.
- **Deploy artifact**: a static SPA build (`index.html` + a hashed `assets/` folder) is sufficient — no server-side rendering requirement. Bump the visible version string (5.9.1) on every build that ships.
- **Read-only enforcement**: every mutating affordance (add/edit/delete task, rename folder, drag-to-reschedule, add dependency) must check the current project's access role and disable itself for read-only collaborators — check this at the UI layer *and* expect the adapter's backing platform to reject the write server-side too; don't rely on the client-side check alone.

---

## 7. Suggested Build Order

1. Data model + the three adapter interfaces (Section 2–3), with a fake/in-memory implementation of each so the UI can be built before any real integration exists.
2. Auth shell (sign-in screen, session gate).
3. Project list + Add/Connect/Duplicate/Rename/Relink/Remove (4.2), against the fake adapter.
4. Task CRUD modal (4.4.1) + folder grouping/ordering (4.4.2), no Gantt rendering yet — just prove the data model round-trips.
5. Gantt Full View (4.5.1–4.5.3) — grid, today marker, drag-to-reschedule, dependency arrows.
6. List View (4.6) — much cheaper than the Gantt renderer and a good sanity check on the data model in parallel.
7. Staff tags + filtering (4.3), conflicts (4.8).
8. Compact View + bin-packing (4.5.4) + span indicators (4.5.5) + hover popup (4.5.6) — the most fiddly section, do it last among the Gantt work.
9. Settings (4.9), presets (4.10), CSV import (4.4.5), holiday shading (4.7).
10. Swap in real adapters (Google Calendar / Firebase / Firebase Auth, or your chosen platforms) behind the same three interfaces — if Sections 2–6 were followed, this should not require touching any component code.

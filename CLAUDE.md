# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**Fleet Outstanding Tracker** — a Google Apps Script (GAS) web application for MBP Terminal's Port Captain team to track fleet outstanding items (maintenance, incidents, docking, repairs, etc.) and team planning/scheduling, with real-time collaboration and audit logging.

## Deployment (No Build Step)

This is a pure Google Apps Script project — there is no build, compile, or package step.

**To deploy:**
1. Copy `Code.gs` content into the Google Apps Script editor linked to the target spreadsheet
2. Copy `Index.html` content into the GAS editor as an HTML file
3. Deploy → New Deployment → Web App → Execute as admin account → Access: Anyone
4. Share the deployment URL with users

**To test locally:** Run `testSetup()` from the GAS editor's Run menu — it validates sheet initialization.

**Auto-refresh**: The frontend polls `getAllItems()` every 30 seconds via `google.script.run`.

## Architecture

Two files; no framework dependencies.

### Backend — `Code.gs` (Google Apps Script)

Server-side JavaScript that runs on Google's infrastructure. All backend functions are called from the frontend via `google.script.run.<functionName>()` (asynchronous RPC — no HTTP endpoints to design).

Configuration lives in **Script Properties** (Apps Script editor → Project Settings → Script Properties), never in code — the GitHub repo is public:

| Property | Meaning |
|---|---|
| `SHEET_ID` | ID of the storage spreadsheet |
| `PASSWORD_SALT` | Salt appended before SHA-256 hashing; must never change once users exist |
| `ADMIN_EMAILS` | Comma-separated emails allowed to bootstrap the first admin |

Read them via `getProp_(key)` (throws if unset), `openSS_()` (opens the spreadsheet) and `getAdminEmails_()`. `SESSION_DAYS = 7` stays a constant in `Code.gs`. Never commit real values of these properties.

Backend modules:
- **Auth/Session**: `login()`, `logout()`, `verifyToken()`, `cleanupExpiredSessions()`
- **User Management**: `registerUser()`, `listUsers()`, `deleteUser()`, `changePassword()`, `adminResetPassword()`, `bootstrapFirstAdmin()`, `setUserRole()`
- **Category Config**: `getCategories()`, `saveCategories()` — reads/writes to the hidden `Config` sheet
- **Vessel list**: `getVessels()`, `saveVessels()` (admin and `operation` only) — newline-joined `Vessels` row in the `Config` sheet, returned by `getAllItems()`; the frontend feeds it into `<datalist id="vessel-list">` (vessel inputs stay free text), managed via `openManageVessels()`
- **Outstanding Items CRUD**: `createItem()`, `getAllItems()`, `updateItem()`, `deleteItem()`
- **Planning CRUD**: `getPlans()`, `createPlan()`, `updatePlan()`, `completePlan()`, `deletePlan()`
- **Shift Tasks**: `getTasks()` (also lazily generates today's routine-task instances), `createOrder()`, `updateOrder()`, `cancelTask()`, `acceptTask()`, `releaseTask()`, `completeTask()`, `reopenTask()`, `addTaskNote()`, `saveTemplate()`, `toggleTemplate()`, `createHandover()`, `acceptHandover()`, `cancelHandover()`. Unlike items/plans, these mutate **by ID** inside `withLock_()` (`LockService`), because several people act on the same task at once
- **Sheets Infrastructure**: `getSheet()`, `initSheetHeaders()`, `getLogSheet()`, `initUsersSheet()`, `initConfigSheet()`, `initPlanningSheet()`, `initTasksSheet()`, `initTemplatesSheet()`, `initHandoversSheet()`
- **Web Entry**: `doGet()` — returns the HTML template as the web app response

Every backend call that touches data first calls `verifyToken()` to validate the session.

**Password hashing**: SHA-256 with the `PASSWORD_SALT` script property via `Utilities.computeDigest()`.

### Frontend — `Index.html`

Single-file HTML/CSS/JS. Vanilla JavaScript only — no frameworks. Uses `google.script.run` for all server calls.

The app has two main views, toggled by `showView()`:
- **Outstanding** — item list with stats cards and donut charts
- **Planning** — monthly calendar with plan rows below
- **Tasks** (Tugas Shift) — 3-column board (Menunggu diambil · Dikerjakan · Selesai 24 jam), handover banner, handover history

Frontend modules:
- **Auth UI**: `doLogin()`, `doBootstrap()`, `doLogout()`, `checkExistingSession()`, `applySession()`
- **Data Management**: `loadData()`, `onDataLoaded()`, `onError()`
- **Item Operations**: `openNewModal()`, `openDetail()`, `submitForm()`, `confirmDelete()`
- **Rendering**: `render()`, `updateSidebarCounts()` — filter, sort, and display item cards
- **Dashboard agenda cards**: `renderDashboardTasks()` (open shift tasks) and `renderDashboardAgenda()` (today's and overdue plans), refreshed by `onTasksLoaded()` / `loadPlans()`; `loadPlans()` runs on every 30s poll
- **Charts**: `renderCharts()` — inline SVG donut charts for status, priority, category breakdowns
- **Planning**: `loadPlans()`, `openNewPlanModal()`, `submitPlan()`, `togglePlanDone()`, `confirmDeletePlan()`, `renderCalendar()`, `renderPlanList()`
- **Shift Tasks**: `loadTasks()`, `renderTasks()`, `buildTaskCard()`, `renderHandoverBanners()` (dashboard banner for staff), `openTaskDetail()`, `openOrderModal()`, `openTemplates()`, `openHandoverModal()`; actions go through `taskCall()`
- **Admin UI**: `openUserManagement()`, `openAddUser()`, `openResetPassword()`, `confirmDeleteUser()`, `openManageCategories()`, `openChangePassword()` (available to all users, not admin-only)

### Storage — Google Sheets (9 sheets)

| Sheet | Purpose |
|---|---|
| `DashboardTerminal` | Main outstanding items table |
| `Dashboard` | Audit activity log |
| `Users` | Email + SHA-256 hashed passwords + role |
| `Sessions` | Active session tokens with expiry |
| `Config` | App settings — stores `Categories` (comma-joined) and `Vessels` (newline-joined) (hidden sheet) |
| `Planning` | Calendar plan entries |
| `Tasks` | Shift tasks: port-captain orders and routine-task instances |
| `TaskTemplates` | Routine (recurring) task definitions |
| `Handovers` | Shift handover records |

**DashboardTerminal columns**: ID, Timestamp, CreatedBy, Title, Vessel, Category, Status, Priority, PIC, Deadline, Description, UpdateLog, LastUpdatedBy, LastUpdatedAt, ClosedAt

**Users columns**: Email, PasswordHash, CreatedAt, LastLogin, Role (`admin` | `operation`)

**Planning columns**: ID, Timestamp, CreatedBy, Title, Description, Date, Vessel, PIC, Status (`Planned`|`Done`), CompletedAt, CompletedBy

**Tasks columns**: ID, Type (`Order`|`Rutin`), TemplateID, OccurrenceKey (`yyyy-MM-dd` daily / `yyyy-MM` monthly), Title, Description, Vessel, CreatedBy, CreatedAt, DueAt, Status (`Baru`|`Dikerjakan`|`Serah Terima`|`Selesai`|`Batal`), Assignee, AcceptedAt, CompletedBy, CompletedAt, Log

**TaskTemplates columns**: ID, Title, Description, Frequency (`Harian`|`Bulanan`), DayOfMonth, DueTime (`HH:mm`, text-formatted), Active, CreatedBy, CreatedAt

**Handovers columns**: ID, FromUser, CreatedAt, Note, TaskIDs (comma-joined), Status (`Menunggu`|`Diterima`|`Batal`), ToUser, ReceivedAt

**Sessions**: Token (40 random chars + timestamp), Email, ExpiresAt (7 days from login)

## Data Flow Patterns

**google.script.run pattern** (frontend → backend):
```js
google.script.run
  .withSuccessHandler(onSuccess)
  .withFailureHandler(onError)
  .backendFunctionName(arg1, arg2);
```
All calls are async. `onSuccess` receives the return value; `onFailure` receives the error message.

**Session tokens** are stored in `localStorage` and passed as the first argument to all backend calls that require authentication.

**Item IDs** are `'O' + Date.now() + Math.floor(Math.random() * 1000)`. Plan IDs use the same pattern with prefix `'P'`.

**`getAllItems()` response shape**:
```js
{ items: [...], user: { email, name, role, isAdmin }, categories: [...] }
```

**Row-number-based mutations**: `updateItem()` and `deleteItem()` take `rowNumber` (the Google Sheets physical row), not the item ID. Items returned from `getAllItems()` carry `_rowNumber` for this purpose. The same applies to all plan mutations via `updatePlan()`, `completePlan()`, `deletePlan()`. If the sheet is modified between a fetch and a mutation, `_rowNumber` may point to the wrong row — always re-fetch before mutating if stale data is a concern.

## Key Business Logic

- **Roles**: Stored in column 5 of the `Users` sheet (`admin` | `operation` | `staff`, see `VALID_ROLES`). `operation` = port captain, `staff` = shift staff; both have the same Outstanding/Planning access. Only `admin`/`operation` can create orders and manage routine tasks (`canManageTasks_`). `isAdmin()` reads this column — `ADMIN_EMAILS` is only used during `bootstrapFirstAdmin()` to gate who can be the first admin.
- **Valid Status values**: `Open`, `In Progress`, `Pending Review`, `Closed`
- **Valid Priority values**: `Urgent`, `High`, `Normal`, `Low`
- **Overdue**: Item is overdue when `Deadline < now` AND `Status !== 'Closed'` — computed client-side in `render()`
- **Closed (30d) count**: Items closed within the last 30 days, tracked via `ClosedAt` column
- **UpdateLog**: A multiline string appended on every update — format: `[DD-MMM-YYYY HH:MM - username] note`. Timestamps use WIB (Asia/Jakarta, UTC+7) via `Utilities.formatDate()`.
- **Sort order**: Closed items last → Overdue first → Priority (Urgent→Low) → LastUpdatedAt descending
- **Item detail UX**: Clicking an item card expands it **inline** (not a modal) by toggling `.item-is-expanded`. The modal (`openDetail()`) is used only for editing. Creating a new item uses a separate modal via `openNewModal()`.
- **Plan calendar drag-and-drop**: Plans on the calendar can be dragged to a new day, which calls `updatePlan()` with the new date.
- **Default categories**: `['Plan MTC', 'Plan Docking', 'Update Perbaikan', 'Insiden', 'Isu Operasional', 'Plan Bunker', 'Lainnya']` — admins can edit via `saveCategories()`
- **Plan delete permission**: Admin or the plan's `CreatedBy` email can delete
- **Sidebar collapse**: The sidebar collapses to a 64px icon-only rail; state is persisted in `localStorage`.
- **Shift task flow**: an order goes to all staff as `Baru` → whoever is on shift takes it (`acceptTask`, rejected if someone already did) → `Dikerjakan` → `Selesai`. `createHandover` moves the sender's `Dikerjakan` tasks to `Serah Terima`; another user's `acceptHandover` makes them `Dikerjakan` under the receiver. Only the order's creator or an admin can edit/cancel it.
- **Routine tasks**: one instance per template per day (or per month on `DayOfMonth`, clamped to the month's last day), due at `DueTime` in the script timezone (`Asia/Singapore`, = WITA). A period whose due time is before the template's creation is skipped. Done/cancelled tasks drop off the board after 24h.

## Changing Admin Emails or Sheet ID

Edit the `ADMIN_EMAILS` or `SHEET_ID` script property in the GAS editor (Project Settings → Script Properties). No code change or redeploy is needed. On a fresh GAS project, set all three properties before the first `clasp push` / deployment, or every call fails with "Script Property … belum di-set".

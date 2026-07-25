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
- **Outstanding Items CRUD**: `createItem()`, `getAllItems()`, `updateItem()`, `deleteItem()`
- **Planning CRUD**: `getPlans()`, `createPlan()`, `updatePlan()`, `completePlan()`, `deletePlan()`
- **Sheets Infrastructure**: `getSheet()`, `initSheetHeaders()`, `getLogSheet()`, `initUsersSheet()`, `initConfigSheet()`, `initPlanningSheet()`
- **Web Entry**: `doGet()` — returns the HTML template as the web app response

Every backend call that touches data first calls `verifyToken()` to validate the session.

**Password hashing**: SHA-256 with the `PASSWORD_SALT` script property via `Utilities.computeDigest()`.

### Frontend — `Index.html`

Single-file HTML/CSS/JS. Vanilla JavaScript only — no frameworks. Uses `google.script.run` for all server calls.

The app has two main views, toggled by `showView()`:
- **Outstanding** — item list with stats cards and donut charts
- **Planning** — monthly calendar with plan rows below

Frontend modules:
- **Auth UI**: `doLogin()`, `doBootstrap()`, `doLogout()`, `checkExistingSession()`, `applySession()`
- **Data Management**: `loadData()`, `onDataLoaded()`, `onError()`
- **Item Operations**: `openNewModal()`, `openDetail()`, `submitForm()`, `confirmDelete()`
- **Rendering**: `render()`, `updateSidebarCounts()` — filter, sort, and display item cards
- **Charts**: `renderCharts()` — inline SVG donut charts for status, priority, category breakdowns
- **Planning**: `loadPlans()`, `openNewPlanModal()`, `submitPlan()`, `togglePlanDone()`, `confirmDeletePlan()`, `renderCalendar()`, `renderPlanList()`
- **Admin UI**: `openUserManagement()`, `openAddUser()`, `openResetPassword()`, `confirmDeleteUser()`, `openManageCategories()`, `openChangePassword()` (available to all users, not admin-only)

### Storage — Google Sheets (6 sheets)

| Sheet | Purpose |
|---|---|
| `DashboardTerminal` | Main outstanding items table |
| `Dashboard` | Audit activity log |
| `Users` | Email + SHA-256 hashed passwords + role |
| `Sessions` | Active session tokens with expiry |
| `Config` | App settings — currently stores `Categories` as a comma-joined string (hidden sheet) |
| `Planning` | Calendar plan entries |

**DashboardTerminal columns**: ID, Timestamp, CreatedBy, Title, Vessel, Category, Status, Priority, PIC, Deadline, Description, UpdateLog, LastUpdatedBy, LastUpdatedAt, ClosedAt

**Users columns**: Email, PasswordHash, CreatedAt, LastLogin, Role (`admin` | `operation`)

**Planning columns**: ID, Timestamp, CreatedBy, Title, Description, Date, Vessel, PIC, Status (`Planned`|`Done`), CompletedAt, CompletedBy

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

- **Roles**: Stored in column 5 of the `Users` sheet (`admin` | `operation`). `isAdmin()` reads this column — `ADMIN_EMAILS` is only used during `bootstrapFirstAdmin()` to gate who can be the first admin.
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

## Changing Admin Emails or Sheet ID

Edit the `ADMIN_EMAILS` or `SHEET_ID` script property in the GAS editor (Project Settings → Script Properties). No code change or redeploy is needed. On a fresh GAS project, set all three properties before the first `clasp push` / deployment, or every call fails with "Script Property … belum di-set".

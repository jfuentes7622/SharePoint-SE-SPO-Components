# Event Registration

**Event Registration** is a SharePoint Framework 1.5.1 web part for SharePoint
Subscription Edition. It provides participant registration, named multi-seat
attendees, organizer administration, deterministic recurrence, ETag-protected
capacity, waitlists, Required/Optional completion assignments, participant history,
completion percentages, an organizer dashboard, CSV export, and a Power Automate
notification contract.

## Illustrated Guides And Email

- [Scenario-based page configuration and training-with-plans walkthrough](docs/Training-Plans-Guide.md).
- [Illustrated HTML email](docs/Training-Plans-Email.html) for administrators,
  training organizers and event owners.
- [Email draft with embedded screenshots](docs/Training-Plans-Email.eml).
  Open in a compatible mail client, supply recipients and review before sending.
  If it opens read-only, forward/edit it or use the HTML version and insert the
  supplied images inline. No email has been sent.

The locally stored screenshots show the current rendered control with fictional
data, clearly marked **Illustrative Demo**. They are not SharePoint deployment
evidence. The guide covers page placement, exact property choices, shared
storage, permissions, plans, scheduling, attendance and waitlist operations.

![Reusable training plan with three classes and separate duration controls](docs/images/plan-editor.png)

![Owner dashboard with separate attendance and waitlist sections](docs/images/owner-dashboard.png)

## Versions and package

| Artifact | Version |
|---|---|
| npm package | `1.5.1` |
| SPFx solution | `1.5.1.1` |
| SPFx feature | `1.5.1.1` |
| React | `15.6.2` |
| TypeScript | `2.4.2` |
| `@microsoft/sp-*` | `1.5.1` |

The gulp pre-build task derives the solution and feature version from the npm
version and keeps both SPFx versions identical. The deployable package is
`sharepoint/solution/sps-event-registration.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the
[SPFx 1.5.1 baseline](../docs/SPFx-Version.md). Follow
[deployment validation](../docs/Deployment.md) for root checks, fresh package
inspection, central package copies and authorized SE-farm acceptance.
The 1.3.0.1 history/dashboard update does not require list recreation. When upgrading
from an older schema, rerun non-destructive provisioning to add missing fields/lists.

## Reusable Plans, Scheduling And Transcripts

Open **Plans** from the top navigation in Combined or Organizer mode.
Choose **New Plan** to start a separate plan. **Create Plan** saves its first
revision; **Save Plan Revision** appends a revision to the selected plan.
Attendance and transcripts have their own top-level entry point, not a second
link inside plan authoring.
**Global Settings** is a separate header command beside **Refresh**, available to
organizers in those modes. It opens a scrollable modal with a borderless X close
icon, Escape dismissal, keyboard focus containment and return focus.
Breaks and excluded dates use numbered editable grids. The compact Holiday Year
control accepts whole years from the current year through 9998, with its add
command beside it; previously saved historical exclusions remain editable.
Timezone is selected from a bundled worldwide IANA/ICU list, including UTC and
any saved legacy timezone alias. **Browser Timezone** retains automatic detection.
Dialog actions follow the web part's button display setting; **Icons and names**
shows both. **Cancel** and **Save Global Settings** are separated from the date
grid in the bottom-right footer. Cancel discards unsaved edits; dismissing during
an active save does not cancel or replay that save.
Plans have a stable key, append-only application-managed revisions, ordered child
subjects, compound days/hours/minutes, overall capacity/waitlist limits, exposure
and self-unregistration policies. Parent/child is supported; there is no third
hierarchy level or parallel-track/class-shopping mode.

**Global Settings** applies to plans and regular events sharing the site and list
prefix, not a farm-wide setting or web-part properties. It configures timezone,
working weekdays (including weekends),
daily start/end, net instructional hours, lunch/breaks, and annual exclusions.
The initial calendar offers observed U.S. federal holidays; initialize other years
explicitly and maintain local closures/family days. A year is initialized only once
so removing a holiday is not undone by a preset refresh. A duration day is the
configured net working hours. Breaks must fit, not overlap, and reconcile with net
hours. No setup/travel buffers are inserted.

Preview before generation. Default behavior blocks class/day/break conflicts;
explicit continuation, overtime, manual start overrides, weekend and holiday
overrides are reviewed and snapshotted. Timezone falls back to the browser only
when global timezone is blank. Invalid/unavailable timezones and ambiguous,
nonexistent or clock-changing instructional segments fail explicitly. Standalone
event creation resolves its start/end against the configured/browser timezone too.
Regular scheduled-event saves review every generated occurrence and every date
spanned against the shared working weekdays and named exclusions. End times are
exclusive, so an occurrence ending at midnight does not occupy the following day.
Conflicts open **Schedule Warnings** before any event/session writes and require
**Continue Anyway**; **Back To Editing**, Escape or X dismisses without saving.
Confirmation rechecks the current calendar and draft; changes require a fresh
review. A failed calendar read is an error, not permission to save unchecked.
Anytime events have no scheduled occurrences and are excluded from these warnings.
Warnings do not automatically move dates, rewrite existing sessions, or apply plan
lunch/break splitting to standalone events. Closing Global Settings does not cancel
an in-flight save; reopening is unavailable until that operation finishes.

**CSV Import / Export** supports column mappings, quoted fields/newlines, stable
plan/subject keys, validation and change previews. Missing rows remain; remove a
subject explicitly in the plan editor. Imports create new revisions rather than
rewriting generated events. Reimporting unchanged rows creates no revision.
The subject key `parent` is reserved for the overall cohort record.
Mappings are saved only after reviewed application. Exports guard spreadsheet
formula prefixes with an apostrophe.

Generation requires a saved revision, resolved overall/child owners and a reviewed
schedule. **Event Owner Same For All Sub Events** assigns one owner everywhere.
Choosing a saved plan supplies an editable unique **Generation Key**. Entering
generation with a saved plan already selected also initializes it. The key stays
unchanged during preview, edits and retries; selecting another plan creates a new
key. Organizer, Overall Owner and individual child owners use a debounced
SharePoint search-and-pick control, not a dropdown of every site user. Saved
selections load only their specific identity; new selections resolve via
`ensureuser` before changing the owner. Search errors remain visible.
The shared cohort fills parent seats then the parent waitlist. The manifest,
source revision/calendar, schedule and participation facts are retained separately.
Generation is not an atomic SharePoint transaction. Failed work retains a lock;
stop any other attempt, wait ten minutes, acknowledge that it stopped, then use
**Resume Interrupted Generation**, load the original snapshot/cohort and retry.
Matching events/registrations are reused; conflicting records are not overwritten.
Do not run concurrent generation attempts or clear a live generation lock.

### Native Access And Operational Reconciliation

Configure **Organizer SharePoint Group** and **Event Owner SharePoint Group** in
web-part properties. Site admins provision the additive schema. Before storing
plan/cohort data, a Site Collection Administrator must **Review Planning Access**
and **Apply Reviewed Planning Access**. This explicitly replaces inherited grants
on the five new planning lists, retains the applying administrator, and grants the
organizer group Full Control on those lists only. Private participation/seat items
are then scoped to assigned owners; people receive Read on their own participation.
Changing organizer groups after private item scopes exist requires native admin
migration; automatic access replacement is blocked.
The review shows principal names and permission-level names instead of raw ID
lists. Numeric permission fingerprints remain internal (or diagnostic-console
output when enabled). Site administrator status and a configured Organizer
SharePoint Group are separate prerequisites: with the default group value of
zero, select a real group in web-part properties and review again. The dialog
explains that prerequisite rather than incorrectly suggesting that an
administrator lacks administrator rights. Applying still rechecks the exact
reviewed native grants and group configuration.

Owners need configured group membership *and* matching ownership in the control.
Their record-level native Contribute rights also permit direct editing/deletion
outside the control. This is native SharePoint record-access enforcement, not a
server-enforced field/workflow boundary or tamper-proof archive. Existing Events,
Sessions, Registrations, Slots and Notification Events are **not** silently
repermissioned: an administrator must review their native access and privacy,
including any owner booking-management rights, on the target farm.

**Sync Overall Rosters** is an organizer operation after public registrations,
overall additions/removals, transfers or waitlist promotions. It provisions the
corresponding private child records/ACLs, preserves completed history and local
exceptions, and reports child-seat conflicts for a decision. Those changes are
not automatically synchronized by an elevated browser service. Moving a person
uses an explicit overall removal and addition; review capacity on the destination.

**Sub Owners Can Manage Event Attendees** defaults off. When enabled, explicit
child exclusion releases only that seat; attendance statuses alone do not release
it. A waitlisted person can be admitted to that child using an ETag-claimed child
seat without changing parent/sibling membership. Interrupted releases remain
visible as `releasing`; use **Finish Child Seat Release** to retry safely.
Organizers and the overall owner retain child management; standalone sessions
do not use child-seat overrides.

**My Assigned Events / Transcripts** provides authorized parent/child participation,
separate attendance/completion, actor/time correction history, filters, CSV and
browser **Print / Save Transcript As PDF**. Completion requires an owner-confirmed
Attended outcome and completion date; booking/elapsed time is not completion.
An organizer's **Sync Overall Rosters** also initializes per-session attendance
records for booked standalone events with an assigned owner. These retain their
original session snapshot and support the same owner-confirmed outcomes and
transcripts. Owner changes on existing private records require native permission
review/migration. Self-reported completion assignments remain separate.
Generated plans do not enable that legacy completion system. Overall cohort rows
are not completion assertions; subject rows carry the verified outcomes.
No medical diagnoses, refresher/expiry engine or JSON archive library is introduced.

### Event Owner View

Set **Display Mode** to **Event Owner Management** for a dedicated owner page.
Combined and Organizer modes also offer **My Owned Events**. This view does not
load plan authoring data or provide organizer setup/access-management commands.
Assigned overall and child owners can filter their authorized events and people,
see scheduled rosters, and save attendance/completion. Other records are excluded,
even when the owner is also a participant in an unrelated event. An organizer
must **Sync Overall Rosters** to initialize private attendance records after
bookings; configure the Event Owner Group and native list/item permissions first.

The owner workspace has four sections:

- **Dashboard**: event-level confirmed/waitlisted places, attendance and completion
  totals, following the event, occurrence and person filters. Attendance totals
  exclude parent cohort rows; one person in several sessions has one place per
  session. Outcomes include retained history. Events without synced records show
  **N/A** and **Roster Sync Required / No Synced Records**, not zero bookings.
- **Attendance**: one row per person/sub-event or person/session. Select
  **Attendance** (Not Recorded, Attended, No Show, Medical/Sick, Excused or Other)
  and choose **Save Attendance / Completion** on that row. To confirm completion,
  choose **Attended**, check **Completed** and enter a valid nonfuture
  **Completion Date**. Overall cohort rows are not completion records.
  Waitlisted/excluded/withdrawn people have read-only outcomes until admitted.
- **Waitlist**: separate overall, child and standalone session queues, plus
  excluded children eligible for readmission. Existing automatic overall/session
  promotion remains unchanged; there is no manual promotion or queue reordering.
  **Admit To This Child Only** requires existing child-management permission and
  an available child seat. It never grants parent or sibling membership.
- **Cohort**: overall additions/removals appear only with an authorized overall
  record. They are separate from attendance and waitlist operations.

Attendance and waitlist data are saved roster snapshots, not a live booking
dashboard. **Refresh Records** rereads them; only organizer **Sync Overall Rosters**
reconciles booking changes and initializes missing records. If no rows appear,
clear filters, sync and verify native permissions. Anytime completion review
remains separate from scheduled attendance.

**Anytime Completion Review** separately shows completion assignments for
Anytime events whose current Organizer is the signed-in owner. Authorized owners
may **Confirm Completion** or **Return To In Progress** only for submitted work.
Every write rechecks current event ownership, timing, configured group access and
the assignment ETag. Requirement changes, new assignments, waivers and withdrawals
remain organizer operations. Native permissions on the existing assignment and
event lists are not automatically expanded by this mode.

**Singular Display Term**/**Plural Display Term** are presentation-only web-part
settings. They configure planning/transcript terminology, common registration
captions, dashboard/assignment/registration CSV headings and default registration
title. Set them consistently on related page instances. Custom titles/user data,
internal column/query names and list identities remain unchanged. List prefix is
locked in the property pane after successful initialization.

**Child Singular Display Term**/**Child Plural Display Term** separately name plan
items (defaults **Subject**/**Subjects**, for example **Class**/**Classes** or
**Course**/**Courses**). The plan editor shows one item per table row, with shared
Key, Title, Days, Hours, Minutes and Location Details headings and icon-only reorder
and remove actions. Duration components are nonnegative whole numbers and must
total more than zero. Narrow views scroll horizontally. These presentation settings
do not rename stored keys, CSV field identifiers, lists or existing records.

### Durable Workflow Actions

Business changes persist their pending intent with the event/participation record.
**Publish Pending Notifications** reconciles these to existing **Notification Events**
using `ERNotificationType=workflowAction`, `ERActionKey`, payload version 1,
processing status and attempt fields. On upgrade, the first publication adds the
workflowAction choice non-destructively (requires native field-management rights).
Legacy registration notification types are retained; do not treat workflowAction
as registrationConfirmed.

Payloads contain an allowlisted action name, stable action ID, timestamp and
event/participation references; the worker reads protected business details with
its authorized identity. Owner outcome/child-seat actions remain explicitly
pending until reconciliation. An external scheduled reconciler is required if
publication must continue without an organizer returning to the page. Configure
Power Automate/worker connectivity, gateway, ownership validation, durable
action-ID deduplication, processing/errors/attempts and controlled retries
externally. The web part deploys no flow, credentials, background worker or email
service. SharePoint saves and outbox publication are not one transaction;
retrying publication can produce duplicate rows, so consumers must be idempotent.
Do not also send the same notifications through Flow Control.

## Calendar Dialog Display

With Calendar **1.1.0.46** or later, registration dialogs add `IsDlg=1` to the
iframe URL. Event Registration suppresses SharePoint suite/site headers,
navigation, page title, and page command bars only when both the flag and iframe
embedding are present. The registration interface remains visible and scrollable;
Calendar retains its Close and **Open Full Page** controls.

Normal page visits, other iframes without the flag, and **Open Full Page** retain
their normal chrome. Dialog styles are removed when the web part is disposed.
Deploy both updated packages and verify the actual farm's classic/modern page
layout; custom master-page chrome may use additional selectors. No list/schema
changes are needed for this display fix.

## Event Locations

- **Location Type** offers **Physical**, **Online**, **Hybrid**, and
  **To Be Determined**. **Location Details** is optional free-form text for room
  names, addresses, meeting information, or other instructions. There is no
  separate Meeting URL field; details are displayed as text, not an automatic link.
- Both controls remain visible for every type, and details may be blank.
  New and unclassified events use **To Be Determined**.
- Catalog, event-detail, and Combined participant views display the type and
  details. Catalog search includes both.
- After upgrading to `1.3.1.1`, run the existing non-destructive provisioning
  action to add the optional `ERLocationType` Choice column to the Events list.
  Existing `ERLocation` text and its internal name remain unchanged; the form
  labels it **Location Details**. No lists need to be recreated.

## Completion Assignments And Eligible Attendees

Normal events default to Scheduled, Open Enrollment, with completion tracking off.
Existing bookings, recurrence, capacity, waitlists and Calendar integration remain
separate from completion records. UI wording is event-neutral; existing
`Training Assignments` list names, internal fields and stored values are retained
for upgrade compatibility.

### Upgrade And Configure

1. Install the new package through your normal authorized App Catalog process.
   In an organizer management/Combined view, run **Settings / list setup** >
   **Validate / provision**. Setup adds missing event fields and three lists:
   **Attendee Policy**, **Eligible Attendees**, and **Training Assignments**.
   There are 14 lists per prefix: nine core registration/assignment lists plus
   five planning lists. Existing rows and IDs are preserved.
   Unique indexed keys protect policy, roster and event/person assignment creation.
   Incompatible fields are reported, not silently replaced.
2. Under **Eligible Attendees**, search your organization by name/email
   and select a result to add it. Activate/deactivate existing entries there.
   To remove an entry, deactivate it, select **Remove Attendee**, then
   **Confirm Removal**. **Keep Attendee** cancels without changing the roster.
   Removal requires organizer access and the displayed entry version; stale or
   failed requests remain visible and require refresh before retrying. It removes
   only that roster entry, not the SharePoint account, bookings, or completion history.
   Search uses SharePoint People Picker's configured identity providers (normally
   AD on SE, or Entra-backed SharePoint discovery on Online), not just existing
   site users. People need not have visited this site. Selecting a result uses
   `ensureuser` to resolve its Person-column identity; it does not grant access.
   For no matches, try a full email/UPN and compare with a standard SharePoint
   Person field in the same site. Restricted booking/assignment pickers instead
   search only the active eligible roster.
3. In **Settings / list setup**, choose **Open Attendees** or **Restricted
   Attendees** and select **Save Attendee Policy**. This policy is stored in
   SharePoint, shared by every page using the same web and list prefix. Configure
   the same organizer group on those pages. Restricted mode limits all new booking
   and assignment selections to active roster members; write-time checks re-read
   eligibility. Directory/network errors never silently switch to Open mode.
   Adding a roster member does not create an assignment. Deactivation retains bookings,
   assignments and the ability to report completion.

### Startup Errors

Startup data-load failures show the actual error and **Retry Loading**, not a
misleading setup-required message. **Setup required** is shown only when schema
discovery confirms missing lists or fields. Version 1.2.1 fixes roster queries
that requested the unsupported expanded person property `ERPerson/LoginName`;
the supported person ID, title and email are sufficient for roster selection.
Version 1.2.2 reads assignment deadlines and timing directly from the Events list,
not through custom event lookup projections. Each referenced event is read once
per assignment load, including closed events; metadata errors remain visible.

### Current Views, History And Progress

**My Registrations** separates **Current** from **History**, including bookings
where another person registered you as a named attendee. Cancelled bookings or
personal attendance and bookings whose relevant sessions have all ended appear
in History; a series with a remaining session stays Current. Unknown session dates
are explicitly labelled, not treated as proof that an event has ended.
Historical session metadata is loaded by ID, including closed sessions. Booking
owners can manage current bookings; historical attendance is read-only. Named attendees see only their own attendance
on someone else's booking and contact its owner or an organizer for changes.
Participant history queries use the authenticated user, not a configurable ID.

**My Assignments** also offers Current/History. Completed, Waived and Withdrawn
are historical; unfinished overdue work stays Current, including Submitted For
Review. The overview shows overall, Required and Optional completion percentages:
confirmed Completed / applicable assignments. Waived/Withdrawn are
excluded and counted separately; no applicable work is **N/A**, not 100%.
Percentages measure assignments, not progress through lesson content. Session
attendance or a participant's submission does not prove confirmed completion.
Completion dates, confirmation metadata, evidence and assignment history remain
visible on historical assignments.

### Organizer Dashboard

The organizer **Dashboard** reports assignment status counts, Required/Optional
completion rates, overdue and awaiting-review work, booking counts, distinct
named attendees, confirmed/waitlisted/cancelled seat occurrences, session capacity
and claimed-slot occupancy. It uses only this web and list prefix. Organizer-wide
history reads independently verify organizer authorization. Existing SharePoint
list permissions remain authoritative; this UI is not a security boundary.

Filter by event, inclusive local From/To dates, completion status and registration
status. Date semantics are explicit:

- Assignments use **Complete By**; undated assignments are excluded with a date range.
- Bookings use creation date; sessions use start date.
- Seat occurrences intersect the filtered bookings and sessions. A series is one
  booking, but each person/session is a separate seat occurrence.
- Distinct named attendees include cancelled records in that selection.
- Session occupancy counts all claimed slots in selected sessions regardless of
  booking creation date/status. No capacity is **N/A**.

**Report Details** and **Download Dashboard CSV** use the same filtered records
and summary values. CSV includes filters and the successful-load timestamp,
escapes formulas, and distinguishes bookings, people and seat occurrences.
All result pages are read before replacing the displayed snapshot; failed reads
remain visible and never become zero totals. A previous successful snapshot is
labelled with its timestamp after a subsequent error.

Farm acceptance should cover a person registered by someone else, closed events,
past and ongoing series, cancelled attendance, overdue unfinished assignments,
zero-denominator rates, waived/withdrawn/submitted statuses, report date boundaries,
multi-page lists, filtered exports, organizer permissions and refresh failures.

### Create Completion Assignments

1. Under **Events**, enable **Enable Completion Tracking** for a Scheduled event, or choose
   **Anytime**. Anytime requires **Complete By** and hides irrelevant
   session/recurrence/capacity inputs. It never generates sessions, slots or
   waitlists; the deadline is not a fake calendar session or completion date.
2. Choose **Open Enrollment** (people may enroll themselves as Optional) or
   **Assigned Only** (an organizer must create an assignment first). Scheduled
   Assigned Only bookings require an active assignment for every selected attendee.
3. Under **Assignments**, select a saved event with completion tracking, pick people,
   select Required or Optional, and select **Create Assignments**. Each person has
   an independent assignment. Use **Make Required**/**Make Optional** to change
   individual active requirements. An assignment never reserves a scheduled seat;
   a booking never creates an assignment or confirms completion.
4. Publish the event as Open when ready. Timing cannot change once sessions or
   assignments exist, and completion tracking cannot be disabled once assignment
   history exists. Use a new event for another assignment cycle.

### Report And Confirm Completion

- Participants use **My Assignments**, including assignments whose events/sessions
  have passed. **Start** moves Not Started to In Progress.
- Enter optional notes/evidence (HTTP/HTTPS link), optionally set **Actual
  Completion Date**, and select **Submit For Review**. A blank date uses the current
  time; future dates are rejected. Late submissions remain possible. **Complete
  By**, **Completed On** and **Confirmed On** are distinct.
- Organizers use **Assignments** > **Submitted For Review** to **Confirm
  Completion**, or **Return To In Progress** for more work. Confirmation records
  the authenticated reviewer's user ID/time without overwriting actual completion.
  Assigned owners can review their Anytime events in **My Owned Events** as above.
- Participants cannot change Required status, waive, confirm, or withdraw Required
  work. Required attendee bookings also cannot be removed/cancelled by participants
  until an organizer withdraws/waives the assignment. Organizers can manage bookings
  independently; cancelling a booking never cancels its assignment.
- **Waive Assignment** and **Withdraw Assignment** require a reason and preserve
  history. Participants may withdraw their own Optional assignments with a reason.
  Finalized assignments are retained rather than deleted/reactivated.
- Assignment cards retain transition history with actor IDs, timestamps and notes.
  Updates use exact item ETags; stale edits fail visibly. Concurrent/multi-person
  actions are not a cross-list transaction: after an error refresh and inspect
  saved records before retrying. No automatic replay or success-shaped fallback.
- Filters include Required, Optional, workflow status and Overdue. Overdue is
  computed from the current event deadline for unfinalized assignments, including
  submissions awaiting review. **Download Assignment CSV** exports the current
  filtered organizer report, including actual/confirmation dates and history.

### Permissions And Acceptance

These are application checks, **not SharePoint security boundaries or tamper-proof
compliance records**. Setup does not grant access or configure item-level permissions.
Participants need Read on events, sessions, shared policy and roster, and appropriate
read/add/update rights for their assignment workflow and existing booking lists.
Organizers need the appropriate management rights across the 14-list schema. Use real SharePoint list/item
permissions or a separately secured service if users must be unable to access or
modify other people's records outside the web part. "Read/Edit Items Created By The
User" alone does not grant access to organizer-created assignments.

Local regression/build/package checks are not a deployment. On the target farm,
verify upgrade/provisioning, unique-field creation, cross-page restricted selection,
directory resolution, organizer-created assignment access, per-person requirements,
scheduled bookings, Anytime without sessions, late completion/review, concurrent
ETag conflicts, waiver/withdrawal history and filtered CSV with appropriate accounts.

## Registration Usability

- **My Registrations** and organizer registration/waitlist cards show the event title, including closed events, through
  the registration's event lookup. The confirmation number remains secondary.
  Deleted or inaccessible events receive an explicit unavailable label.
- Organizer session/capacity rows resolve the parent event title instead of
  relying on older session titles that may contain identifiers.
- Weekly organizer recurrence uses Sunday-through-Saturday checkboxes.
  Existing numeric weekday storage remains unchanged.
- Named attendees use SharePoint's native directory-backed people search by name
  or email (2–200 characters), including resolvable people who are not yet site
  users. Results depend on the farm/tenant identity providers and caller's
  permissions. Selecting a result resolves its account with `ensureuser` before
  storing the local person ID; this does not grant site access. Search and
  resolution failures remain visible. The configured per-registration limit
  still applies.
- People search accepts both OData `value` and named
  `ClientPeoplePickerSearchUser` response envelopes (including verbose `d`).
  Trusted-issuer/custom-provider claims keys are preserved exactly. The 300 ms
  typing delay is not a request timeout; slow searches are not cancelled by it.
- The assignment form separates **Existing Attendees** from **New Named
  Attendees**. The latter count is the new selection, not occupancy. Participants
  see attendees only in registrations they created; authorized organizer
  management/Combined views can see all registrations. Participant pages request
  attendee rows by owned registration, never the organizer-wide roster.
- **My Registrations** and organizer cards show saved attendees and offer
  individual removal with inline confirmation. Removing someone from a series
  removes that person across the booking's sessions; other named attendees keep
  their places. The last removal cancels the registration. Removal recounts the
  remaining people, checks the registration ETag, releases only matching owned
  slots, and runs existing waitlist promotion. Partial/uncertain failures remain
  visible and require refresh/inspection before retrying. Partial removal
  publishes the normal completed-operation update; it does not emit a misleading
  whole-registration cancellation notification while other attendees remain.
- Confirmed-seat and waitlist availability are shown separately. A full session
  offers **Add To Waitlist** only when the selected group fits; when both are full,
  adding is disabled. A series uses the lowest availability across its sessions.
  Waitlist requests do not claim confirmed seats. A failed confirmed-seat claim
  no longer silently waitlists the person: refresh and explicitly choose the
  waitlist. Pending requests are counted conservatively when checking waitlist
  room. This is a waitlist, not a whitelist or capacity override.
- Registration, attendee and availability reads follow SharePoint pagination,
  so later pages of existing attendees are not silently omitted.

Root regression commands: `node scripts/test-event-registration.js` under
Node 10.24.1 and `node --test tests/uiImprovements.test.js` under Node 22+,
with component dependencies available. Authorized farm acceptance must check
lookup permissions, directory search for an account that has not visited the
site, account resolution without access grants, saved-attendee visibility,
individual/session/series cancellation, full-session/waitlist behavior,
concurrent requests, weekday persistence, and one-/multi-seat registration.
Local validation does not deploy the package.

## Configuration and permissions

The property pane provides:

- **List name prefix** (default `SPS Event Registration`).
- **Organizer SharePoint group**, loaded from site groups.
- **Event Owner SharePoint Group**, required alongside assigned ownership for
  owner attendance and completion workflows.
- **Preferred Calendar instance**, discovered from available Dynamic Data
  sources whose alias is `CalendarWebPart`.
- **Button display** (`text`, `iconText`, or `icon`).
- **Enable diagnostics logging**.
- **Title** and optional multiline **Description**, displayed above the registration views.
- **Display mode**: Combined (fallback for existing instances), Event catalog
  (default for newly added instances), Single event registration, Organizer
  Management, or Event Owner Management.
- **Default event ID**, used by Single event registration when no URL or
  Calendar event selection is available.
- **Registration page URL**, an optional same-origin destination for catalog
  cards. Without a destination, cards open event details inline.
- **Appearance mode**: Manual styling, Site theme only, or Site theme with overrides.
- Inline PnP color pickers matching Search Control for background, text, accent,
  button text, active button background, and borders; sliders for border width,
  corner radius, and font size; and a font-family text field.
- **Exclude this web part from SPS Tabs**.

The solution version remains at the top of the property pane. Diagnostics are
enabled unless explicitly disabled; genuine failures remain logged regardless.
Existing instances default to Manual styling, retain their button mode, and
use the original title when no title property has been saved. Site theme only
disables manual color/font-family controls without deleting their saved values.
Error, success, and destructive-action colors retain their semantic meaning.
The initial site theme is cached without rendering until SharePoint has
initialized the web part; subsequent theme changes refresh the rendered view
and property pane.

The web part reads `IsSiteAdmin` for the current user. A user is an organizer
when they are a Site Collection Administrator or a member of the configured
organizer group. Before a group is configured, only a Site Collection
Administrator may run setup. Participants can browse open events, register
named users, view their own registrations, and cancel only registrations they
created. Organizer views load and manage all registrations.

List permissions remain normal SharePoint permissions. Scope core list
read/add/update rights to the booking and assignment workflows actually used.
Planning participation grants participants Read on their own private records;
do not grant everyone write access to the five private planning lists.
Use SharePoint list/item permissions appropriate to the site; the web part's
ownership checks are not a substitute for list security.

## Pages and display modes

Use the same web part and list prefix on each page; no separate solution or
duplicate event lists are required.

| Mode | Experience |
|---|---|
| Combined | Original participant browsing/registration plus organizer tools for authorized users. Existing pages retain this mode when no mode is saved. |
| Event catalog | Search published, upcoming events by title, description, or location; see the next session and its seat/waitlist availability; open **View / Register**. |
| Single event registration | Focus on one selected event, its sessions and registration rules, attendee selection, and confirmation. **My registrations** remains available. |
| Organizer management | Authorized organizers create/edit events, manage sessions/capacity, registrations, waitlists, and exports. Opens on **Events**; technical provisioning is under **Settings / list setup**. |
| Event Owner Management | Assigned owners use **Dashboard**, **Attendance**, **Waitlist** and **Cohort**, plus separate Anytime completion review. Requires the Event Owner Group and native record access; it does not grant organizer permissions. |

Recommended page setup:

1. Create an organizer page with **Organizer management**, configure the
   organizer group, and provision the lists under **Settings / list setup**.
2. Create a registration page with **Single event registration** and the same
   list prefix. Optionally configure a default event ID.
3. Create an events landing page with **Event catalog** and the same list
   prefix. Set **Registration page URL** to the registration page, for example
   `/sites/events/SitePages/Register.aspx`. The catalog adds `eventid` and
   removes stale event/session selection parameters, preserving other page
   parameters and fragments. External destinations and non-HTTP(S) URLs are
   rejected with a visible error.
4. Leave **Registration page URL** blank if you prefer the catalog and event
   details on the same page. **Back to events** returns to the filtered catalog.
5. Add an owner page with **Event Owner Management**. Use the same SharePoint web,
   List Name Prefix, Organizer Group, Event Owner Group and presentation terms.
   After booking changes an organizer syncs rosters; owners then refresh records.

For complete settings per page and examples of Combined, split-page, planned
training, Anytime, restricted-roster and Calendar scenarios, see the
[illustrated configuration guide](docs/Training-Plans-Guide.md).

Catalog cards include published (`open`) Scheduled events with upcoming open sessions,
and Anytime events even without sessions,
even before registration opens or after the registration window closes.
Details show the registration window, but registration controls are available
only while that window is open. Draft/closed/cancelled events are not exposed
in participant details. Unavailable event selections show an explicit message.
After registration, the focused event remains visible with confirmation;
**My registrations** allows participants to review/cancel their own bookings.

Catalog and single-event modes never render organizer tools or request the
organizer-wide registration/attendee dataset, even for an organizer.
Management mode does not grant permissions: users outside the configured
organizer group who are not Site Collection Administrators see an access
message instead of management controls. Participant modes do not expose
technical provisioning controls. SharePoint list permissions must still be
configured separately.

## Setup

Until all 14 configured lists and their required fields exist, the web part shows **Setup required**
and, for authorized organizers, **Provision lists and fields**, without a raw
missing-list REST error. It checks list availability before requesting event
data. It validates field internal names, types, required flags, and lookup
indexes/Restrict relationships before
requesting event items. Permission, connection, and incompatible-schema failures
still surface as errors.

An authorized organizer opens **Organizer > Settings / list setup** and selects **Validate /
provision**. Setup:

1. Creates any missing lists in the 14-list schema, retaining existing data.
2. Creates fields with SharePoint SE-compatible
   `fields/CreateFieldAsXml` calls and `AddFieldInternalNameHint` (`Options: 8`)
   to preserve the `ER` internal names independently of their display labels.
   Each created field is reread from the fields collection and validated before
   it is counted as successfully created.
3. Resolves lookup-list GUIDs before creating lookup fields. Lookup creation
   requests `Indexed="TRUE"` without enabling a relationship in that same
   request. Setup verifies the persisted index (and creates it if needed),
   then separately enables and verifies `Restrict` delete behavior. This
   ordering avoids SharePoint's HTTP 500 for an unindexed enforced relationship.
4. Validates existing field internal names, types, and required flags.
5. Reports list and field failures. It never reports success when validation
   contains errors.
6. After the fields are ready, creates the public **Registration Sessions Calendar**
   classic calendar view on `<prefix> Sessions`, using `ERStart`, `EREnd`, and
   `Title`. It does not change the default list view. Calendar-view failures
   also fail setup visibly. Rerunning setup adds the view to existing installations
   without duplicating it or replacing existing views. A conflicting view with
   that name must be renamed before retrying setup.

Setup is non-destructive. It never deletes or replaces an incompatible field.
Correct the reported schema manually or configure a new prefix.
Existing compatible lookup columns left partially configured by an interrupted
setup are repaired in the same index-first order. Existing Cascade relationships
are reported as incompatible rather than silently changed. No list items are
deleted during setup.

Field and calendar-view discovery use filtered collection queries: an empty
collection means creation is needed. This avoids SharePoint SE returning HTTP
400 for a missing field through `getByInternalNameOrTitle`. Genuine HTTP 400,
permission, and network errors still fail setup. If earlier setup created the
lists but stopped before creating their columns, keep the same prefix and rerun
**Validate / provision** after updating the package; do not delete the lists.
Columns created earlier under display-derived internal names are left untouched;
setup adds the missing `ER` fields, but does not migrate data from other columns.
Setup reports success only after schema validation and the initial data load
both complete.
Expanded person columns use SharePoint's projected `EMail` property; user
normalization also retains compatibility with existing `Email` responses.

REST reads and writes explicitly use `OData-Version: 3.0` to match SharePoint's
JSON formats and the typed `__metadata` payloads used for list, field, and item
creation. This overrides SPHttpClient v1's OData 4.0 default, which can cause
list creation to fail with a JSON Light parsing error.

### Independent Instances In The Same Web

In the web part property pane, open **Configuration** and set **List Name Prefix**.
The default is `SPS Event Registration`. Prefixes such as `TRN` and `HR` create
separate 14-list datasets in the same web; configure the organizer and owner groups and
run setup for each. Participant and organizer pages intended to share events,
rosters, assignments and reports must use the same prefix and organizer group.
Save the page and refresh after changing the prefix. This selects different
storage; it does not rename, copy or migrate existing lists.

## List schema

All custom internal names begin with `ER`. Each list also uses SharePoint's
standard `Title`, `Id`, `Created`, and `Modified` fields.

### `<prefix> Events`

| Internal name | Type | Purpose |
|---|---|---|
| `ERDescription` | Note | Description |
| `ERLocation` | Text | Location |
| `EROrganizer` | Person | Organizer |
| `ERStatus` | Choice | `draft`, `open`, `closed`, `cancelled` |
| `ERRegistrationMode` | Choice | `perOccurrence`, `series` |
| `ERRecurrenceType` | Choice | `none`, `daily`, `weekly` |
| `ERRecurrenceInterval` | Number | Daily/weekly interval |
| `ERRecurrenceDays` | Text | Comma-separated weekday numbers, Sunday `0` |
| `ERRecurrenceUntil` | Date/time | Inclusive recurrence end |
| `ERRegistrationOpen` | Date/time | Registration window start |
| `ERRegistrationClose` | Date/time | Registration window end |
| `ERMaxSeatsPerRegistration` | Number | Named attendees allowed per request |
| `ERTiming` | Choice | `scheduled` or `anytime` |
| `EREnrollment` | Choice | `open` or `assigned` |
| `ERTrainingEnabled` | Boolean | Enables training and completion tracking |
| `ERCompleteBy` | Date/time | Training deadline; not actual completion time |

### `<prefix> Sessions`

`EREvent` (Events lookup), `ERStart`, `EREnd`, `ERCapacity`,
`ERWaitlistCapacity`, `ERStatus` (`open`, `closed`, `cancelled`), and unique
deterministic `EROccurrenceKey`.

### `<prefix> Registration Slots`

`EREvent`, `ERSession`, `ERSlotNumber`, `ERStatus` (`available`, `claimed`),
`ERClaimedBy`, `ERRegistration`, `ERAttendee`, and `ERAttendeeKey`. Numbered
items are created before registration and are the concurrency primitive.

### `<prefix> Registrations`

`EREvent`, optional `ERSession`, `ERRegistrant`, `ERScope`,
`ERSeatCount`, `ERStatus` (`pending`, `confirmed`, `waitlisted`, `cancelled`),
`ERConfirmationNumber`, and `ERCreatedAt`.

### `<prefix> Registration Attendees`

`ERRegistration`, `EREvent`, optional `ERSession`, `ERAttendee`,
`ERAttendeeKey`, `ERStatus`, and optional `ERSlot`. Series registrations have
one attendee row per named attendee per applicable session.

### `<prefix> Attendee Policy`

Unique indexed `ERPolicyKey` and `ERAttendeeMode` (`open`, `restricted`) store the
shared policy for this web/prefix, not a per-page setting.

### `<prefix> Eligible Attendees`

Unique indexed `ERPersonKey`, `ERPerson` and `ERActive` store the managed roster.
Deactivate rather than deleting historical people; eligibility is not assignment.

### `<prefix> Training Assignments`

Unique indexed `ERAssignmentKey`, `EREvent`, indexed `ERPerson`, `ERRequired`,
`ERProgress` (`notStarted`, `inProgress`, `submitted`, `completed`, `withdrawn`,
`waived`), `ERCompletedOn`, `ERConfirmedOn`, `ERConfirmedBy`, `ERNotes`,
`EREvidenceUrl` and `ERHistory` store each person's workflow independently of bookings.

### `<prefix> Notification Events`

`EREvent`, `ERSession`, `ERRegistration`, `ERNotificationType`,
`ERRecipientEmails`, `ERPayloadJson`, `ERProcessed`, and `ERErrorText`.
Notification types are `registrationConfirmed`, `registrationWaitlisted`,
`registrationCancelled`, and `waitlistPromoted`.

### Private Planning Lists

`<prefix> Planning Settings`, `<prefix> Plans`, `<prefix> Plan Runs`,
`<prefix> Plan Seats` and `<prefix> Participation` use unique `ERRecordKey`
identities and `ERJson` snapshots. Settings/mappings, plan revisions, generation
manifests, child-seat allocations and per-person outcomes are separate records.
Review native planning access before using them; participants and owners have
scoped item access, not blanket access to all planning data.

## Recurrence semantics

The organizer specifies the first session start/end and chooses no recurrence,
daily, or weekly recurrence. Intervals must be positive. Weekly recurrence
accepts selected weekday numbers (`0` Sunday through `6` Saturday), defaulting
to the first session's weekday when none is supplied. The until date is
inclusive. Generation is capped at 366 occurrences per operation.

Occurrence keys use:

```text
<event-id>-<UTC YYYYMMDD>T<UTC HHMMSS>Z
```

Session generation compares this key with existing sessions and creates only
missing occurrences, so rerunning generation is idempotent.

`perOccurrence` creates one registration for one session. `series` creates one
registration header and attendee/seat assignments for every open future
session in the event.

## Capacity, concurrency, and rollback

Each session pre-creates one numbered slot per confirmed seat. A claim:

1. Reads an available slot.
2. Reads that individual slot again and captures its current ETag.
3. Sends `MERGE` with the **exact** `IF-MATCH` ETag.
4. On HTTP 412, tries another available slot.

Each named attendee claims exactly one slot. Active attendee keys are checked
per applicable session before artifacts are created. A series claim succeeds
only after every named attendee has a slot in every applicable session. If any
claim fails, the service explicitly re-reads and releases every slot already
claimed by the registration. Incomplete rollback is reported as an error and
is never hidden.

Cancellation re-reads each slot, releases it with the exact ETag, clears lookup
assignments, and then cancels attendee and registration records. Capacity
increases create additional slots. A decrease below the number of claimed
slots is rejected; safe decreases remove only currently available slots using
exact ETags.

## Waitlist and promotion

When confirmed capacity is exhausted, the request becomes waitlisted only if
every applicable session has enough waitlist capacity. Waitlisted attendees
have no slot. Cancellation attempts promotion in FIFO registration-created
order:

- Per-occurrence candidates need capacity in the affected future session.
- Series candidates must claim every named attendee seat in every future
  applicable session.
- A conflict releases all seats claimed by that promotion attempt before the
  next FIFO candidate is considered.

Successful promotion updates registration/attendee statuses and creates a
`waitlistPromoted` Notification Event.

## Power Automate contract

The web part never sends email. A flow should trigger when an item is created
in `<prefix> Notification Events`, branch on `ERNotificationType`, parse
`ERPayloadJson`, send the desired message to `ERRecipientEmails`, and set
`ERProcessed` to true. If processing fails, the flow should retain false and
write an actionable message to `ERErrorText`.

## Calendar and URL integration

The preferred Calendar is subscribed with the SPFx 1.5.1 Dynamic Data provider
compatibility API. The web part consumes:

- `selectedSessionId` as a session selection when exposed.
- `selectedEventId` as the parent event selection. Older Calendar versions
  that do not expose this property fall back to `selectedItemId`.

In Calendar's **Manage data sources**, select `<prefix> Sessions` after setup.
The provisioned calendar view makes the list discoverable and supplies the
default `ERStart` / `EREnd` mappings. Use Sessions rather than Events: the latter
contains event definitions, not occurrence dates. Enable Calendar's event details
panel and registration action, and configure the registration page URL.
Calendar sends the session item ID as `sessionid` and its `EREventId` parent
lookup as `eventid`; the two IDs need not match. For same-page Dynamic Data,
select the Calendar instance in this web part's settings. Calendar sources must
refer to the same site's registration list set.

URL query parameters `sessionid` and `eventid` take precedence over Dynamic
Data. For event selection, the configured **Default event ID** is the final
fallback after the URL and Calendar selection. Clearing an external selection
clears stale session/attendee choices. `source`, `returnurl`, or Calendar's `return`
can request a post-registration redirect (in that precedence order). The
web part resolves and validates the URL and redirects only when its origin
matches the current page origin.

The web part publishes `selectedRegistrationId`,
`selectedRegistrationStatus`, and `selectedRegistrationConfirmation` as
Dynamic Data properties for future integrations.

## Organizer user interface

Organizer tabs provide Events, Sessions, Registrations / Attendees,
Waitlist, CSV Export, Eligible Attendees, Assignments, Dashboard, and
Settings / list setup. Event editing includes Scheduled/Anytime timing,
enrollment, completion tracking, recurrence and session generation.
Session editing enforces capacity rules. Registration views show named attendees
and allow organizer cancellation. Assignments manages requirements and
completion review; Dashboard provides filtered summaries, details and its own CSV.
The existing registration CSV contains registration and attendee rows.
Participant and organizer operations expose
loading, success, and actionable error states; controls have labels and
responsive keyboard-accessible HTML.

## Build, test, and deploy

The serve profiles match List Control: `npx gulp serve` uses the SPO workbench
(`default`), and `npx gulp serve --config=navinLab` uses the SPS lab workbench.
Both use HTTPS port 4321 and the workbench API on port 5432.

From this directory with the legacy toolchain (restore only when dependencies
are missing or manifests have changed):

```powershell
npm ci
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The helper tests run without SharePoint and cover deterministic recurrence,
daily/weekly generation, cross-session capacity decisions, waitlist capacity,
capacity-decrease validation, manual/theme appearance, theme overrides, and
restoring saved manual settings. Mocked REST client tests cover OData request
headers, typed payloads, exact ETag preservation, and error propagation.
Display-mode tests cover legacy defaults, management access, participant-only
data loading, searchable catalog filtering, registration windows, focused
event/series selection, confirmation persistence, and same-origin page links.
End-to-end REST transaction behavior requires a
SharePoint SE integration site and is not simulated by the SPFx 1.5.1 test
runner.

The legacy Karma task can exit successfully with zero tests when its SDK host
module is unavailable. To execute the regression suites with the existing
component dependencies and Node 10.24.1, run from the repository root:

```powershell
node .\scripts\test-event-registration.js
```

For the cross-component UI regressions, switch to Node 22+ and run from the root:

```powershell
node --test tests\uiImprovements.test.js
```

The regression suites include training transitions, organization/roster selection,
authenticated personal-history queries, named-attendee visibility, closed sessions,
Current/History controls, completion denominators, dashboard filters/details/CSV,
date boundaries and visible stale/error states. Mocked and rendered checks are not
authenticated SharePoint farm acceptance.

This runner executes the EventRegistration suites and Calendar registration
tests against the source, with SharePoint/PnP host controls and styles mocked.
It covers calendar-view creation/retry/errors, session/parent-event identities,
Dynamic Data, registration URLs, and return parameters. It does not replace
production builds or validation on the SharePoint SE farm.

Upload `sharepoint/solution/sps-event-registration.sppkg` to the SharePoint app
catalog, deploy it, add the app to the target site if required, place the web
part on a modern page, configure the organizer group, and run setup.

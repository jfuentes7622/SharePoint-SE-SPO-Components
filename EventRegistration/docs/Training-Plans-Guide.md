# Illustrated Configuration And Training Plans Guide

Applies to Event Registration solution **1.5.1.1** (npm **1.5.1**), on the
repository's unchanged SPFx **1.5.1** baseline. Audience: SharePoint
administrators, training organizers and event owners.

**Image provenance:** every screenshot is the actual current control rendered
locally with fictional data, not a deployed SharePoint site. The demo host supplies
the system icon font normally provided by SharePoint. Global Settings is expanded
to show the complete dialog content. Example dates, group names and people must
be replaced with your own approved configuration. Screenshots do not establish
deployment, actual permissions, saved business operations or email delivery.

## 1. Choose The Pages For Your Scenario

Add **SPS Event Registration** to each required SharePoint page: edit the page,
add the web part, open its property pane, set the properties below, then
save/publish the page. Display modes change the UI; they do not grant access.

### Shared Properties

For pages intended to share events, use the **same SharePoint web** and:

| Property | Training Example | Purpose |
|---|---|---|
| List Name Prefix | `Training` | All related pages use the same 14-list dataset. A different prefix means separate storage, not a filtered view. |
| Organizer SharePoint Group | Select your real `Training Organizers` group | Authoring and management. Site administrators can provision, but planning access still requires a real organizer group. |
| Event Owner SharePoint Group | Select your real `Training Owners` group | Owners also need matching ownership and native record permissions. Group membership alone does not make someone an event owner. |
| Singular / Plural Display Term | `Event` / `Events` | Presentation only; optional alternatives include `Course` / `Courses`. |
| Child Singular / Plural Display Term | `Class` / `Classes` | Names plan items without renaming lists or stored keys. |
| Button Display | `Names`, or `Icons and names` | Keep consistent across related pages. |
| Title | Choose for each page | For example Training Catalog, Training Administration or My Training Events. |

Select groups from the property dropdowns; do not copy the demo's internal
numeric identifiers. Configure the prefix before initialization: it is locked
after successful initialization. To create a separate program, add a new instance
with its own prefix before provisioning it. Changing a prefix never migrates data.

### Scenario Matrix

| Scenario | Page / Control Placement | Display Mode And Additional Settings |
|---|---|---|
| One-page pilot | One Event Registration web part on `Training.aspx` | **Combined (existing experience)**. Authorized organizers also see management tools. No separate registration destination is needed. |
| Separate learner and administration pages | Event Registration on `Training-Admin.aspx`, `Training.aspx` and `Register.aspx` | Admin: **Organizer Management**. Landing: **Event catalog**, with Registration Page URL `/sites/training/SitePages/Register.aspx`. Registration: **Single event registration**. Keep the shared properties above identical. |
| Dedicated training-owner workspace | Event Registration on `My-Training-Events.aspx` | **Event Owner Management**. Owners use Dashboard, Attendance, Waitlist and Cohort. They do not receive plan authoring or access-management tools. |
| One fixed event | Event Registration on an event-specific page | **Single event registration**, with **Default event ID** set to that saved event's positive ID. URL and Calendar selections override this fallback. |
| Training program built from a reusable plan | Admin, learner and owner pages as above | Use **Plans** on the admin page to create a revision and generate each occurrence. Learners register for the overall event; the shared cohort flows to its classes. There is no independent class-shopping or third hierarchy level. |
| Anytime self-paced activity | Organizer page plus learner catalog/detail page; optional owner page | Create an **Anytime** event with **Complete By** and Open Enrollment or Assigned Only. Use separate completion assignments, not seat reservations or plan class attendance. |
| Restricted learner roster | Apply to every related page sharing this prefix | On the organizer page, populate **Eligible Attendees**, then save **Restricted Attendees** under Settings / list setup. This is shared policy, not a per-page filter or security grant. |
| Calendar-driven registration | Calendar on a landing page; Event Registration on a registration page or beside Calendar | Calendar source: `<prefix> Sessions`; enable details/registration and select the registration destination. Event Registration: **Single event registration**. For same-page selection, choose **Preferred Calendar instance**. |

All page names and URLs above are examples. Substitute the current site's actual
same-origin URLs. Catalog links append `eventid`; Calendar can supply `eventid`
and `sessionid`. Do not assume those two IDs are equal.

Provide navigation links to learner, administrator and owner pages using your
site's normal navigation. Hiding an administrator link or selecting an owner mode
does not protect a page or list; configure native SharePoint permissions.

## 2. Administrator: Provision And Review Permissions

1. Have an authorized operator install/upgrade the solution through the approved
   test App Catalog process. This documentation does not deploy anything.
2. Create the Organizer and Event Owner groups, add the appropriate people, and
   select those groups on all related web parts.
3. On the organizer page, use **Settings / list setup > Validate / provision**.
   Additive setup preserves compatible existing data and creates missing fields,
   lists and the Sessions calendar view. Resolve any reported failure before
   proceeding; do not delete lists to retry.
4. Open **Plans > Planning Storage Access > Review Planning Access**.
   A Site Collection Administrator reviews the real principal and permission
   names, then chooses **Apply Reviewed Planning Access**.
5. Confirm the five planning lists have the intended private permissions.
   Existing core registration/assignment lists are not automatically secured by
   this operation; review their read/write/privacy requirements separately.

![Readable planning access review and administrator apply action](images/planning-access.png)

**Important:** applying planning access replaces inherited grants on those five
planning lists. A configured organizer group is required even for a site
administrator. Existing private item scopes block automatic group replacement;
changing ownership/groups later requires native administrator review/migration.
Owners' native Contribute rights are not a tamper-proof field-level workflow
boundary. Do not blanket-grant participants write access to private planning data.

## 3. Organizer: Set The Shared Calendar

On the organizer page, select **Global Settings** beside Refresh.

- Set **Timezone**, working days, Day Start/End and net Hours Per Day.
- Enter lunch/break rows. In this example 08:00-17:00 minus one hour of lunch
  equals eight instructional hours.
- Use a whole **Holiday Year** from the current year forward to add the U.S.
  federal preset, then maintain local excluded dates and closures. Previously
  saved historical dates remain editable.
- Select **Save Global Settings** in the footer. Cancel discards unsaved edits;
  closing a dialog during an active save does not cancel or replay that save.

![Global Settings with timezone, numbered grids, year control and separate footer](images/global-settings.png)

These settings are shared by this web and prefix, not the whole farm. Changing
them does not rewrite generated schedules. Ordinary scheduled events also warn
about non-working/excluded dates before saving; Anytime events have no sessions.

## 4. Organizer: Create A Reusable Training Plan

1. Open **Plans > New Plan**.
2. Enter Plan Key `safety-induction` and Plan Title `Safety Training`.
3. For this deliberately small example, set Overall Capacity **2** and Overall
   Waitlist Capacity **1**. Use your actual production capacities.
4. Enable **Expose For Self-Registration** if learners may find the overall
   event in the catalog. Set the attendee-unregistration policy deliberately.
5. Enter these classes in the row editor:

| Key | Title | Days | Hours | Minutes | Location |
|---|---|---:|---:|---:|---|
| orientation | Site Orientation | 0 | 2 | 0 | Room A |
| equipment | Equipment Safety | 0 | 3 | 0 | Workshop |
| assessment | Practical Assessment | 0 | 3 | 0 | Workshop |

6. Select **Create Plan** for the first revision. Later edits use **Save Plan
   Revision**. Select **New Plan** for a separate template, not another revision.
   Saving a revision does not change already generated events.

![Plan editor with three classes, capacity, typed durations and compact row commands](images/plan-editor.png)

Plan keys, revisions and class keys identify reusable records. Changing display
terms does not rename those identities. CSV import/export is available for
catalogue maintenance; review mappings and changes before applying imports.

## 5. Organizer: Generate An Occurrence

1. Open **Generate Events** and choose the saved **Plan Revision**.
2. Review the automatically supplied **Generation Key**. You may edit it before
   generation. Keep the same key for retries of that occurrence; a different
   date/cohort occurrence needs its own key.
3. Search and pick the **Overall Owner**. Either keep one owner for every class,
   or clear **Event Owner Same For All Sub Events** and pick class owners.
4. Enable **Sub Owners Can Manage Event Attendees** only if those owners should
   explicitly admit/exclude people in their own classes. Attendance marking alone
   never releases a seat.
5. Search and select the overall cohort. This demo selects three fictional
   learners: two confirmed places and one overall waitlist place.
6. Set **Overall Start / Preview Reference**. The generation screenshot uses
   **January 5, 2027 at 08:00, America/New_York**. Choose a suitable date for
   actual use. Review manual starts and the Day / Break Conflict Decision.
7. Select **Calculate Schedule Preview**. For the example, continuation across
   lunch is explicit: 08:00-10:00 orientation, 10:00-12:00 and 13:00-14:00
   equipment, then 14:00-17:00 assessment.
8. Resolve blocked warnings, acknowledge **I Reviewed The Schedule And All
   Warnings**, and choose **Generate Reviewed Events**.

![Saved plan revision, editable generation key, people pickers and reviewed schedule](images/generate-plan.png)

Generation creates the overall event, class events, initial cohort bookings,
private participation snapshots and child-seat allocations. It is not a single
SharePoint transaction. After a failure, inspect saved state and follow the
documented interrupted-generation recovery; do not retry concurrently, clear an
active lock or change keys merely to bypass an error.

## 6. Learners Register; Organizer Reconciles Rosters

Learners use the **Event catalog** page, open the overall training event, and
register or join its waitlist if availability allows. A separate registration
page receives the selected event through the configured link.

![Training catalog with an overall event and seat/waitlist availability](images/participant-catalog.png)

Generation initializes its selected cohort. **After subsequent public bookings,
overall additions/removals or waitlist promotions**, an organizer opens the
top-level **My Assigned Events / Transcripts** view and selects **Sync Overall
Rosters**. Review any reported child-seat conflicts. Owners then choose
**Refresh Records**. Refresh alone does not reconcile new bookings.

Standalone booked sessions can also receive attendance records from this sync
when their event has an assigned owner.

## 7. Owners: Dashboard, Attendance And Completion

Open the page configured as **Event Owner Management**. Overall owners can see
their authorized overall/classes; individual class owners see their assigned
records, subject to group membership and native permissions.

**Dashboard** follows Event, Overall Occurrence and Person filters. It separates
confirmed/waitlisted attendance places, Attended, No Show, Not Recorded and
confirmed completions. Parent cohort rows do not inflate attendance totals.
One person in three classes represents three attendance places, not three people.

![Owner dashboard for the earlier demonstration cohort](images/owner-dashboard.png)

In **Attendance**, choose the event/class and work one person per row:

1. Select Not Recorded, Attended, No Show, Medical/Sick, Excused or Other.
2. To confirm completion, select **Attended**, check **Completed** and set a valid
   nonfuture **Completion Date**.
3. Select **Save Attendance / Completion** on that row.
4. Inspect errors instead of replaying the save. A changed record requires
   refresh/review. Correction history and transcript CSV/print remain available.

![Editable attendance grid with a completed learner and read-only waitlisted learner](images/attendance.png)

Owner screenshots illustrate an earlier **December 8, 2026** cohort, separate
from the January 2027 generation example, so completion dates are not in the future.
Overall cohort records do not carry class outcomes. Waitlisted/excluded/withdrawn
people have read-only outcomes until admitted.

## 8. Owners: Waitlist And Cohort Management

**Waitlist** separates overall, class and standalone session queues, plus
excluded classes eligible for readmission.

- Overall/session promotion remains automatic through existing booking workflows
  when seats are released. No manual promotion or queue reordering was added.
- **Admit To This Child Only** requires available child capacity and existing
  owner-management authorization. It does not enroll the overall or siblings.
- **Exclude From This Child / Release Seat** is explicit; No Show or another
  attendance status does not release a booking.
- **Cohort** provides overall additions/removals only where an authorized overall
  record exists. It is separate from attendance and child admission.
- Have an organizer sync after overall booking changes; then refresh snapshots.

![Separate overall, class and session waitlist sections with scoped child admission](images/waitlist.png)

## 9. Alternative: Anytime Completion Assignments

For self-paced activity rather than a scheduled multi-class plan, create an
**Anytime** event with **Complete By**. Choose Open Enrollment or Assigned Only.
Organizers create Required/Optional work under **Assignments**; participants use
**My Assignments** to start and submit completion.

Authorized current owners of those Anytime events can **Confirm Completion** or
**Return To In Progress** for submitted assignments in **Anytime Completion
Review**. Requirement changes, new assignments, waivers and withdrawals remain
organizer-managed. Generated plan attendance is a separate system; generating a
plan does not automatically create these assignments.

## 10. Troubleshooting And Acceptance

| Symptom | Action |
|---|---|
| Only overall cohort rows appear; no attendance editor | Check class/session selection. An organizer syncs booked rosters, then the owner refreshes. Overall rows intentionally have no completion checkbox. |
| Dashboard shows N/A / Roster Sync Required | No synced data is available in that view; it is not proof of zero live bookings. Clear filters, sync and verify permissions. |
| Site administrator cannot apply planning access | Configure a real Organizer SharePoint Group, then review again. Administrator identity and group configuration are separate prerequisites. |
| Owner sees no rows or an access error | Verify the correct web/prefix, group membership, assigned ownership, native item access and completed organizer sync. |
| Cannot mark a waitlisted person complete | Admit them through the appropriate capacity-controlled workflow first. |
| Child admission fails | Verify child-management permission and available child seats; parent/sibling membership is unchanged. |
| Stale-save error | Refresh, review the current record and retry deliberately. Do not assume every part of a multi-item operation failed. |
| No notifications arrive | The control saves/publishes durable notification intent; an external authorized worker/flow must be configured. No email service is deployed automatically. |

Before rollout, have an authorized operator verify upgrade, provisioning, native
permissions, all related pages, registration links, restricted-roster rules,
timezone/holiday warnings, waitlist promotions, roster sync, owner scoping,
attendance/completion and CSV/print on the actual test farm.

The current application update summary is included in the
[illustrated email](Training-Plans-Email.html). For detailed constraints, schemas
and build/deployment steps, return to the [README](../README.md).

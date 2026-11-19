# Solution Manager event journal

## Scope and upgrade

Each configured Manager registry prefix has one central **`<prefix>IssueEvents`**
list across its solutions. Normal Solution Manager submissions, assignment,
reassignment, unassignment, status changes and comments produce events. A Request
is a distinct issue type, not an Enhancement. Direct SharePoint/native edits,
attachments, catalog synchronization, issue title/description-only changes and
historical issue/comment imports do **not** create events. Imported records can
produce new events when subsequently changed through normal Manager paths.

An administrator reviews **Initialize / Repair Issue Storage**, then applies it.
This adds hidden plain-text `PendingEvents` Note fields to Issues/IssueComments,
the separate journal list, and a required Text `EventId` with native
`Indexed=true` and `EnforceUniqueValues=true`. `Payload` is a required plain-text
Note; the journal view includes native **Created By (Author)** and Created.
Setup adds missing supported IssueType choices, including Request, preserving
existing choices and records, and adds a Requests view. It does not backfill
historical events or migrate delivery records.

Setup uses the existing owned-storage marker, schema checks and administrator
permission review. Unrelated same-name lists are not adopted. Newly created lists
are secured to the applying administrator; repair preserves existing grants.
After setup, separately **review and apply issue storage access** so participants
receive Read/Add on the journal, not Edit/Delete, and administrators retain the
reviewed management access. Review existing direct/group grants and unique child
permissions; a custom permission level cannot remove rights granted elsewhere.
No automatic elevation, flow deployment, email sender, or delivery list is installed.

Older trackers remain readable. Normal submissions/changes are blocked with an
actionable upgrade/access warning until the journal and pending fields can be
verified; this avoids silently saving new activity without a durable event.
Request creation additionally requires the reviewed choices upgrade. Existing
import and attachment behavior remains separate.

## Durable handoff and recovery

The source Issue POST/MERGE includes its mutation **and** pending event array in
one native item write, using its current ETag for updates. Comment creation
similarly includes its one pending event in the same Comment POST. Identities
are cryptographically generated UUIDs before submission and remain stable across
journal publication retries. Newly submitted issues/comments receive a portable
key so their identity is known before SharePoint assigns an item ID/GUID.

Publication happens separately. The client queries the unique EventId, creates
only when absent, and verifies the returned native item ID, GUID, EventId,
exact payload and native Author. An ambiguous timeout or duplicate response is
resolved by rereading, not by generating a new event ID. A collision, different
payload, unavailable list or failed confirmation retains pending source data.

A saved issue/comment with an unconfirmed event shows an explicit **saved but
journal pending** warning. **Retry Event Journal** does not resave issues or
resubmit comments. Issue pending entries are removed only after journal
confirmation, using a fresh native source ETag and preserving concurrently added
events. Acknowledgement conflicts retain the receipt for an idempotent retry.
Comment participants have no Edit permission: the bounded one-event receipt
remains on each comment, even after confirmation; recovery verifies the journal
row again without updating that comment. A retained receipt is therefore not
proof that publication remains outstanding.

Pending issue data is capped at 32 entries and 48,000 serialized characters.
When full, additional issue mutations fail before the source write; restore
journal access and retry recovery first. Each comment retains only one event.
An uncertain source creation response requires refreshing and inspecting existing
records before another submission. The UI disables ambiguous comment resubmission.

Opening/refreshing the issues component or selecting a solution attempts recovery
for that solution; the retry action is also available. Participant View attempts
recovery for the viewer's own issues. Administrators can recover all visible
issues/comments by opening the relevant solutions. There is **no background
worker, scheduled recovery guarantee or guarantee for a browser that never
returns**. Do not delete source records or pending data while recovery is needed.
List/item loss, administrator edits and source changes outside Manager can prevent
reconstruction. Use native source version history for investigation, not automatic
historical replay.

## Contract for Power Automate or another consumer

Journal items expose native `Id`, `GUID`, `Created`, `Author`, `EventId`, and a
JSON `Payload`. JSON schema version 1:

| Property | Meaning |
| --- | --- |
| `schemaVersion` | Integer `1`; reject/route unsupported future versions |
| `eventId` | Stable UUID, equal to native unique indexed `EventId` |
| `kind` | `submitted`, `assigned`, `reassigned`, `unassigned`, `statusChanged`, `commented` |
| `occurredAt` | UTC ISO occurrence time captured by the browser; not trusted server time |
| `actorId` | Site user ID of the original actor, not a copied name/email |
| `solutionId`, `solutionName` | Source solution identity and name snapshot |
| `issueKey`, `issueTitle` | Stable source issue identity and title snapshot |
| `issueType` | Type snapshot at occurrence: `Bug`, `Enhancement`, `Request`, `Risk` or `Task`; dispatch without rereading the issue |
| `issueItemId`, `issueNativeGuid`, `issueUrl` | Native issue ID/GUID and direct display-form URL in this storage web |
| `previousAssigneeId`, `newAssigneeId` | Site user IDs; `0` means unassigned |
| `previousStatus`, `newStatus` | Before/after status; previous empty for initial submission |
| `commentKey` | Stable comment key only for `commented`, otherwise empty |

No comment bodies, issue descriptions, copied actor/assignee names, emails,
claims, attachment content or delivery status are included. Names/titles may
still contain sensitive information; review journal readers, retention and any
outbound notification content. Site user IDs are local to the storage site, not
portable directory IDs. `issueItemId`/URL describe the source, not a destination
deployment identity.

Native **Created By** identifies the journal publisher and must be shown/reviewed
alongside the payload actor. A later recovery publisher may differ from the
original actor. Native Created indicates publication time, which can be much
later than occurredAt. Ordering by item ID/Created is publication order, not
guaranteed occurrence order.

Before deploying any flow, verify the **actual SharePoint Server Subscription
Edition farm/CU, connector support, authentication, gateway installation and
reachability**. Do not assume a SharePoint Online item-created trigger works
against this on-premises list. Where a supported item-created trigger is
unavailable, use a separately authorized scheduled poll through a verified
on-premises gateway/connector or approved integration service. Confirm licensing,
supported list REST operations, pagination/threshold behavior, retry policy and
service-account least privilege in that environment. No such flow is bundled.

A poller should page by increasing native ID with a durable watermark and
overlap/reconciliation strategy; never rely only on a timestamp or a single
5,000-item page. Advance the watermark only after each item is durably accepted
into the consumer's own processing queue. A trigger consumer must also validate
the schema and identity contract. Dedupe processing by registry/site/list identity
plus EventId, not issue ID or title. Store consumer delivery attempts/status,
recipients and provider message IDs **separately** from immutable event records.
Journal creation means activity was published, not email delivered. Recipient
resolution and notification policy belong to the separately reviewed consumer.
Use safe links/escaping; treat all payload text as untrusted.

## Security and guarantees

Task creation/type transitions and assignee set/change require **verified native
Manage Lists** in IssueStore, not just hidden buttons. Non-administrators may
preserve an existing Task type/assignee while updating otherwise allowed fields.
Participant View never offers Task creation/type changes or assignment controls,
even to a privileged viewer testing that view; the service still verifies real
permissions independently of that display mode. Existing author, native identity,
source-import and ETag guards remain in place.

These are **UI/service-only restrictions**, not field-level SharePoint security.
Native own-item edits can change editable columns, including Task/assignment and
pending fields; SharePoint has no per-column enforcement here. No trusted service
has been introduced. Read/Add journal submitters can forge client payloads,
actor IDs and occurrence times, or occupy another EventId; native Author reveals
the publisher, but does not attest the payload's truth. Operators/administrators
with broader permissions can alter or delete records. Unique EventId enforcement
prevents duplicate rows for the same key; it does not prevent a forged collision
or prove completeness. This is **not exactly-once delivery, tamperproof auditing,
or a transaction across source, journal and notification systems**.

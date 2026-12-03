# Solution Manager

Independent SPFx **1.5.1**, React 15.6.2, TypeScript 2.4.2 project:
[SolutionInfrastructure](../SolutionInfrastructure). Package:
`SolutionInfrastructure/sharepoint/solution/sps-solution-infrastructure.sppkg`.
It uses SharePoint REST/SPHttpClient and the current user's permissions; no
PowerShell, Graph, remote service, credential storage or permission elevation is
used by the web part. PowerShell supports developer package validation and the
separately authenticated, operator-run Power Platform companion described below;
the browser never runs it.

## Administration And Content Workspaces (.97)

New instances and missing button preferences default to **Icon And Name**.
Explicit saved Text Only or Icon Only preferences remain unchanged.

Portable-settings export inclusion checkboxes and import/export buttons occupy
separate wrapping toolbar rows, with consistent spacing between controls.

- **Global Settings > Managed Columns** shows a compact summary. **Add Managed
  Column** and **Edit Details** open dialogs. **Add Site Columns** opens a
  searchable reference-site browser; supported native underscore names are
  preserved. **Loading Site Columns** shows a progress spinner until both the
  site collection root and column results are ready, including automatic URL
  queries and refreshes. The reference URL remains editable while loading.
  Failures show an explicit error with **Refresh Site Columns** available to
  retry; Cancel/X dismiss the browser and ignore late read results.
  **Delete Unsaved Entry** removes only an unpersisted entry;
  **Retire Entry** preserves saved ownership history, native fields and data.
- **Create Site Column** is a separate, explicitly confirmed immediate native
  write at the verified site collection root. It requires Manager editing
  authorization and native Manage Lists / Manage Web permissions. Canceling
  the subsequent managed draft does not delete the created native column.
  Each browser/editor/confirmation screen opens at the top. **Back** returns
  from creation to the browser with its search/selections intact, or from
  confirmation to the entered creation details; it never creates a column.
  Infrastructure Compare also includes explicit missing-site-column creation
  operations before attachment; reviewed Apply rechecks scope, permissions,
  identities and schema. Conflicts block rather than silently replacing fields.
- **Content Transfer > Copy Selected Content** owns live site-to-site copying
  and offline content archives. **Advanced Migration** owns strict broader
  current-state capture/restore. Lists and Libraries retains per-resource
  inclusion/metadata settings and an **Open Content Transfer** shortcut.
  Files/Documents manages supporting documents; Data manages packaged rows.
- Content transfer requires an explicit registered **Select Destination** choice.
  Nothing is preselected, including the default authoring target. Destinations
  with the source's native web identity or equivalent URL cannot receive a copy.
  Selecting a destination does not change global/solution defaults. Capture and
  export read the acquired source; review/copy uses the selected destination.
- **Data > Import From Existing List** browses a same-origin site and generic
  list, pages through records and stages selected rows into the existing import
  mapping dialog. It is read-only at the source, supports at most 1,000 selected
  rows / 2 MB JSON, and lists unsupported fields explicitly. Single lookups use
  their configured display values, never native IDs. People, audit fields,
  attachments and library file contents are excluded.
- Data shows its published release identity and warns when the saved draft
  version differs. **Save Draft** retains edits; **Publish Snapshot** requires
  a clean saved draft and pins it. **Review Published Data** reads that immutable
  snapshot, not newer draft edits.
- Completed Infrastructure, Data and Pages reports open in the shared **Run
  Report** dialog. Compact **View Report** actions remain in the matching
  workflow and Run History. Download requires the visible sensitive-content
  acknowledgment. Closing the dialog preserves the recorded run and locks;
  it does not cancel, retry or replay native work.
- Operation errors retain their originating solution, destination and workflow.
  They do not appear on unrelated tabs; global storage/access failures remain
  visible. Returning to the original context retains the recorded failure.
- File/asset status distinguishes saved solution bytes from destination
  deployment. Source URLs are provenance; links inside text documents are not
  automatically packaged dependencies. **Check Definition** is read-only.
  File editing still requires saved clean state, ready storage, no competing
  editor and no retained native run; the UI explains these restrictions.
  The reported live disablement trigger remains unconfirmed; local regressions
  verify successful and failed checks do not dirty or lock a clean draft.
- **Optional Participant Document Sharing** is collapsed and separate from
  saving files, deploying assets and granting Manager access. Sharing failures
  remain local to that optional workflow and do not imply lost saved bytes.

### Portable Themes And Managed Columns

Global Settings can export/import a standalone validated settings JSON.
Solution ZIP export optionally includes `portable-settings.json`; ordinary
exports remain unchanged. Draft export uses saved theme settings; current or
historical snapshot export uses that exact snapshot's pinned appearance.

Import stages settings for explicit conflict review. Keep/import choices are
required; importing a solution ZIP alone never applies global settings.
Verified ETags, monotonic revisions and readbacks guard each saved record.
Only selected themes, managed columns and solution theme settings are portable:
environment bindings, credentials, permissions and native provisioning are not.
Importing a managed definition does not create its native site column.

Local tests, rendered mock checks and fresh packages do not establish deployment
to an on-premises App Catalog. Native creation/attachment, permissions,
concurrency, content copying and metadata preservation still require authorized
SE test-farm acceptance.

## Themes and Power Platform Sections

**Global Settings > Themes** owns the versioned visual catalog shared by all
solutions using this Manager registry. The first baseline supplies colors,
fonts, font sizes, control height, spacing and border radius. Global saves do
not change existing apps. Select an active baseline, edit the supported tokens,
review the preview and acknowledge before **Save Theme**. Settings use exact
ETags and verified readback; conflicts require reload, not last-writer-wins.

**Power Platform > Theme Manager** pins a copy of the active global revision for
the selected solution. Its JSON overrides contain visual tokens only, not
control behavior, data sources, columns or permission settings. **Reimport Global
Theme and Keep Overrides** stages a fresh global baseline while retaining local
visual differences. **Reimport Global Theme and Reset Overrides** explicitly
clears them. Both require a subsequent reviewed save. Changing the global active
theme alone does not affect a previously imported solution theme.

**Export Theme** downloads a standalone version-1 JSON definition. From the
solution editor it exports the resolved tokens, including saved overrides.
**Import Theme** in Global Settings validates a file before offering **Import as
New Theme** (new identity) or **Replace Matching Theme** (existing matching
identity only); neither persists until the catalog is explicitly saved.
Files are limited to 16,000 bytes in the UI. Unsupported tokens, versions,
fonts, executable color values and out-of-range numbers fail explicitly.
Arbitrary custom palettes still require contrast and app-accessibility review.

When a solution theme has been explicitly saved, **Publish Snapshot** pins its
resolved tokens and fingerprint in a separate immutable, release-bound private
snapshot before advancing Current Release. Older snapshots without a configured
theme remain readable. Capturing that private snapshot is **not** runtime
publication and does not grant app readers private Manager access.

Power Platform is divided into **Configurations**, **Theme Manager**,
**Environments and Pairings**, **Connected Operations**, **Packages and
Deployment**, and **Results**. Subtabs preserve mounted content, unsaved edits
and ongoing work. Arrow keys, Home and End move focus; Enter or Space activates.
The separate **Generator** roadmap still owns setting generated-app
`SolutionId` and app-wide theme variables. This Review work does not generate
an app or automatically bind existing native/PCF controls to a theme.

## Shared Maker Storage (.96; Review)

This infrastructure is shared across solutions, not configured inside one
loaded solution. Open **Maker Storage** in web part properties or **Global
Settings > Maker Storage**; both use the same private registry record.

1. Initialize/connect private Manager storage first. No solution needs to be
   loaded to configure shared Maker infrastructure.
2. Enter the same-origin **Maker Storage Web**, then **Review Storage Location**.
   Review the three readable-name lists:
   `<Prefix>MakerConfigurations`, `<Prefix>MakerMetadata`, `<Prefix>MakerThemes`.
3. **Review Storage Setup**, inspect exact native permissions/schema, acknowledge
   and **Apply Reviewed Setup**. Existing incompatible/unowned lists are not
   adopted; repair preserves existing partition permissions and native records.
4. **Register Verified Storage Location** persists the native site/web identities
   only after setup verifies successfully. Another web part using this Manager
   registry reads the same location. Changing an existing registration to another
   native web is blocked rather than silently redirecting apps.
5. Load a saved solution and select its SharePoint destination. Open **Power
   Platform > Configurations**. Find/select the complete desired **Configuration
   Makers** and **Runtime Readers**, review exact solution access, acknowledge
   and apply. These are native principals at the Maker storage web.
6. Review/publish the solution's metadata. Register each control instance against
   a resource in that published metadata, then retain the displayed binding
   values. No business records or private Manager documents are published.

### Permissions and Identity

Shared list roots are administrative, apart from native Limited Access needed
for secured folders. Each solution/native-destination pair has separate folder
partitions; its **Scope Key** is a deterministic internal hash, not the physical
list title. Configuration Makers receive native Contribute on their configuration
partition and Read on its metadata/themes. Runtime Readers receive Read on all
three partitions. Metadata/themes are written only by authorized administrators.
Do not grant all app users Read/Contribute on the list roots, and do not replace
native ACLs with client-side Solution ID filters. Native administrators, group
membership and independently granted permissions remain SharePoint concerns.

**Register New Control Configuration** allocates a canonical GUID once.
**Copy as Independent Configuration** allocates a new GUID and independent
settings; it does not create live sharing. The identities have distinct roles:

| Value | Meaning |
| --- | --- |
| `SolutionId` | Existing logical Manager solution ID; do not generate on app launch |
| `ScopeKey` | Displayed solution/native-destination partition identity |
| `ConfigurationId` | Stable GUID for one configured control instance |
| `ResourceId` | Logical business list/library identity |
| Native `ID` | Numeric SharePoint item ID; never replace it with a GUID |

Manual PCF/app bindings use those displayed values and the registered Maker
storage web/list, not private Manager storage. Load before changing an existing
configuration; saving uses its exact ETag and validated readback. Settings are
plain JSON in `PayloadJson`, with a positive `SchemaVersion`; they are not
executable code or an authorization source. Manager registers rows in the
secured folder before apps edit them: app code must not try creating replacement
rows at the administrative list root.

### Delegation and Large Lists

The Canvas nondelegation row limit is not a total datasource size limit.
Configuration lookup uses unique indexed Text `ConfigurationId` plus indexed
`ScopeKey`; a manual Canvas formula follows this shape (substitute the actual
connection name and the displayed constant binding values):

```powerfx
LookUp(
    SIMMakerConfigurations,
    ConfigurationId = varConfigurationId And ScopeKey = varMakerScopeKey
)
```

Keep constants as Text, filter on native indexed columns before parsing JSON,
and do not wrap the column in `Text`, `Lower` or JSON parsing. Do not
`ClearCollect` the entire shared datasource. The scoped metadata/theme current
record uses unique indexed `LookupKey = varMakerScopeKey & ":current"` in its
respective list. Payloads contain publication/release identity; validate them
before binding. Resource metadata is read using the manifest's native numeric
item IDs, not an unbounded client-side enumeration.

Local regression tests exercise indexed lookup shapes beyond 5,000 records,
native permission isolation, complete transport paging, CAS conflicts and
readback failure. They **do not prove Canvas delegation through an SE gateway**.
Before app acceptance, set the Canvas nondelegation limit to 1, use records
beyond 2,000 and 5,000, check delegation warnings/Monitor/server behavior, and
test as Maker, runtime reader and an unauthorized other-solution user. Verify
the actual farm threshold and that the connector can discover/query/edit
folder-secured list rows under native Limited Access. Do not raise row limits
or broaden root ACLs as a workaround for an unproven connector path.

### Runtime Themes

A saved solution theme is pinned privately by **Publish Snapshot**. Successful
verified infrastructure Apply then publishes that exact pinned theme to its
Maker Themes partition; failed/partial infrastructure does not activate it.
Combined Apply that changes the design and requires a new snapshot also
withholds activation. Legacy snapshots without a theme retain existing behavior.

Theme-only updates use **Theme Manager > Review Runtime Theme > Publish Reviewed
Theme** after the current infrastructure release has been verified applied.
Review includes destination, native reader grants, resolved tokens and current
runtime ETag. The solution lock and exact-current-manifest precondition prevent
stale overwrites. This action never invokes native infrastructure Apply.
Apps need only their read-only Maker Themes partition, not private Manager
permissions; a control does not select an independent theme.

Theme payloads are validated and reread before current-manifest advancement.
Pre-activation failure leaves the prior valid runtime publication active.
An uncertain final native write/readback must be inspected; it may already have
activated the reviewed valid theme. Infrastructure success plus theme failure
is reported explicitly as partial, with successful native operations retained.
Recover any retained lock only after inspection, then use the separate reviewed
theme action rather than replaying native work. No farm deployment or native
Power Apps/worker acceptance is implied by local validation.

### Explicit Legacy Migration

The old hashed-name list pairs remain available under **Legacy Per-Solution
Storage**. They are never automatically renamed, repointed or deleted.
Configure/review the new shared destination partition and its complete audiences
first, then open **Explicit Legacy Migration** in Configurations:

1. Pause legacy writers and **Review Legacy Migration**. Inspect the complete
   source snapshot, native ETags, target manifest/access and history-retention
   statement. Unproven or incompatible input blocks copying.
2. Acknowledge the review and **Copy and Verify Legacy Records**. The resumable
   copy records verified source/target native IDs and ETags, allocates/maps
   canonical configuration GUIDs, retains `LegacyConfigurationId` where needed,
   and remaps metadata item IDs. Old rows are not modified.
3. **Download Migration Mapping Report** and review each binding before
   acknowledging again and **Acknowledge Verified Cutover**. The target manifest
   advances with exact native CAS; source or target drift blocks stale cutover.
   The downloadable report includes the cutover receipt after acknowledgment.
4. Manually rebind only intended apps/PCFs to the registered shared lists and
   mapped IDs, then verify as the real Maker/runtime reader. An acknowledgment
   does not redirect an app or generate one.

Old lists preserve their original SharePoint version history. Copying verified
current rows does not recreate historical revisions in the new lists. Retain
the old source and exported mapping/receipt as the cutover evidence; do not
delete them as a post-copy cleanup shortcut.

## Legacy Maker Configuration and Metadata Storage (.95; Stage 1A)

This independently useful foundation precedes app generation: create storage,
build your PCF example, and test native SharePoint reads/writes first. **No AI
service, authoring agent, Power Automate worker, installed PCF or generator is
required.** It does not generate an app or establish GCC High connectivity.

### Operator Setup

1. Save and **Publish Snapshot** for the solution. Select the intended registered
   SharePoint destination. With central Manager storage, Maker lists are created
   at that **destination**, not in the private central storage site.
2. Open **Power Platform > Maker Configuration and Metadata**. The displayed
   destination and configuration/metadata list titles identify the SharePoint
   connector site and lists.
3. **Find Makers**, then select explicitly authorized native users/groups.
   **Review Maker Storage Access** shows existing grants, unique item scopes,
   the applying administrator and the published snapshot.
4. Acknowledge the review and **Initialize / Repair and Apply Maker Access**.
   This creates two versioned custom lists if missing, adds missing owned fields
   without deleting records, and replaces their ACLs. It does not adopt unrelated
   lists or silently repair incompatible field definitions. Uniquely secured
   items are reset to inherit these reviewed list permissions.
5. **Review Published Metadata**, inspect **Review Exact Metadata**, acknowledge
   the audience, then **Publish Maker Metadata**. Repeat after publishing schema
   changes or changing managed-column policy; publication is intentionally
   explicit rather than an unreviewed side effect of deploying business lists.
6. Test with **Configuration Read / Save Test**: enter a stable configuration ID,
   a resource ID from the metadata preview, a control type (for example `Grid`)
   and settings JSON. **Save and Verify Configuration** saves real shared data
   and rereads it. **Load Configuration** reads persisted JSON and its exact ETag;
   load before changing an existing record. Reload again after saving to confirm
   your test from an independent read.

These actions do not deploy/modify business resources. Metadata can be prepared
before those resources exist at the destination. Missing live list IDs remain
unspecified; resource IDs and desired URLs do not prove deployment.

### Permissions and Visibility

Selected Makers receive built-in **Contribute** on configurations (read, add,
edit **and delete** any shared configuration), and **Read** on metadata. The
applying administrator retains Full Control. Re-review with the complete desired
audience when adding/removing Makers; the picker does not infer the previous
approved audience automatically. Removing a Maker may not remove access gained
through another selected group.

All published list/library metadata is disclosed to that audience, even where
business-data access differs. Review field descriptions, choice values and
defaults for sensitive content. Business rows/files, private Manager documents,
solution notes, datasets, pages, security membership and acquired-source
provenance are **not** copied into these lists. This does not grant business-data,
private Manager storage or site-wide access. Site collection administrators
retain their native privileges; privileged out-of-band SharePoint ACL changes
can change access and must be reviewed separately.

### Connector and PCF Contract

The two list titles use a stable, solution-specific name:
`<StoragePrefix>Maker<First20OfSolutionIdSHA256>Configurations` and
`<StoragePrefix>Maker<First20OfSolutionIdSHA256>Metadata`. Same-solution deployments
in different webs have separate records and audiences. Connect to the displayed
site/list titles through the normal SharePoint connector under each Maker's
authorized identity. On-premises connector/gateway availability, tenant policy,
licensing and business-list permissions remain separate acceptance prerequisites.

Configuration list columns:

| Column | Contract |
| --- | --- |
| `ConfigurationId` | Indexed unique Text; stable configuration key |
| `ResourceId` | Indexed Text; solution logical list/library ID |
| `ControlType` | Text; control contract name such as `Grid` |
| `MetadataPublicationId` | Text; metadata publication used when saving |
| `SchemaVersion` | Number; positive settings-contract version |
| `SettingsJson` | Plain multiline Text; one JSON object |

Keys/control names accept 1–64 letters, digits, hyphens or underscores, beginning
with a letter/digit. Reserved prototype names are rejected by the Manager helper.
JSON is limited to **55,000 characters** per settings or resource payload: errors
are explicit and nothing is truncated. Do not store secrets, credentials, tokens
or business records. Direct native writes are allowed by the selected permission
level: PCFs must validate settings and cannot treat them as trusted authority or
executable code.

Metadata list columns:

| Column | Contract |
| --- | --- |
| `MetadataKey` | Indexed unique Text; `current` manifest or `<PublicationId>:<ResourceId>` |
| `PublicationId` | Indexed Text; immutable export identity |
| `ResourceId` | Indexed Text; logical resource ID (empty for manifest) |
| `ReleaseId` | Text; immutable published snapshot ID |
| `RecordType` | Indexed Text; `manifest` or `resource` |
| `PayloadJson` | Plain multiline Text; JSON manifest or resource schema |

Read `MetadataKey = "current"` first and parse its `PayloadJson`. The manifest
contains `formatVersion`, `solutionId`, `webUrl`, `policyRevision`,
`publicationId`, `releaseId`, `fingerprint`, `resourceCount` and `resourceItemIds`.
Read only resource rows for that `publicationId` and verify their native item IDs
are in `resourceItemIds` and their count matches `resourceCount`. Never select
arbitrary latest rows. Resource payloads include logical ID, name, kind, desired
URL, optional destination list ID, supported field definitions and view field
lists. Supported system fields include ID, Title, Created, Modified, Author,
Editor and library FileLeafRef. Native Title-required state is unspecified.

For an initial Canvas connector experiment, name the connected data sources
`MakerConfigurations` and `MakerMetadata`, then read:

```powerfx
Set(varConfiguration, LookUp(MakerConfigurations, 'Configuration ID' = "grid-example"));
Set(varSettings, ParseJSON(varConfiguration.'Settings JSON'));
Set(varManifest, ParseJSON(LookUp(MakerMetadata, 'Metadata Key' = "current").'Payload JSON'))
```

Tables above show fixed internal names; the example uses their spaced display
names as exposed by modern Canvas connectors. Use the names actually offered
by your connected data-source schema.

For a button's save behavior, use native `Patch` with those **actual connected
SharePoint columns**, updating the record loaded by `LookUp` (or `Defaults` for
creation). Serialize your typed settings with `JSON(..., JSONFormat.Compact)`,
set the current manifest's `publicationId`, and preserve the configuration key,
resource ID, control type and settings schema version. Handle connector errors
visibly, then refresh/reread the record. Test shared-edit conflicts separately:
the Manager helper explicitly requires exact ETags; this is **not** a guarantee
that every Canvas/PCF connector implementation provides the same protection.

### Publication, Portability and Acceptance Limits

Metadata is **published desired schema**, including the current managed-column
policy overlay, not live schema verification. It may contain unapplied fields.
Each resource is appended and reread before an exact-ETag update advances the
single current manifest. Failed publications can leave inactive rows; previous
publications remain readable. Concurrent changes require a new review; no
automatic overwrite/replay or cleanup of history occurs.

Configuration saves verify membership in the current publication, use unique
keys for creation and exact ETags for updates, and reread saved values. Metadata
and configurations are separate lists, not a cross-list transaction: an old
publication reference can remain after a later metadata publication. Load the
current manifest and reconcile explicitly; existing configurations are not
rewritten automatically.

This slice is editable shared storage, not a managed configuration release/editor,
app-blueprint designer or PCF implementation. Settings are associated with the
solution but are **not embedded in solution snapshots/ZIP exports**, automatically
copied between deployments, or cleaned up with private Manager storage. Retain
or explicitly migrate these lists until the later portability/versioning stage.
Non-AI app-generation feasibility remains a separate unresolved Stage 1 gate.

Before production acceptance, use an authorized test-site operator to verify:
both lists provision/repair correctly; a selected Maker can load/save/reread JSON;
that same Maker cannot add/edit/delete metadata natively; an unselected user is
denied both lists; business/private access remains unchanged; and your intended
SharePoint connector/gateway works in the target cloud. Local tests/package
inspection are not evidence of App Catalog deployment or live tenant acceptance.

## Managed Column Policy (.94)

Use **Global Settings > Managed Columns** to define a centrally governed baseline
for solution-owned lists and libraries using the same Manager storage. This is
not a per-web-part preference or a farm-wide list-creation hook. New and existing
solutions always include the current policy in their next reviewed Compare/Apply;
ordinary solution editors cannot opt out or edit/delete policy columns.

1. Select **Add Managed Column**, enter its immutable internal name/type, display
   name, description, optional default, choices (one per line), required/indexed
   settings, and whether it applies to lists, libraries or both.
2. Alternatively enter a same-origin **Reference Site URL**, select **Browse Site
   Columns**, check supported custom site columns, then **Use Selected Site
   Columns**. Their verified GUIDs and supported definitions are retained as
   site-column references, not converted to ordinary local columns. Selecting an
   already-configured reference refreshes its supported definition for review.
3. Review the policy, acknowledge its deployment impact and **Save Managed Columns**.
   Existing central storage permissions/preflight govern this operation. Saving
   only versions the central policy; it does not change deployed lists or records.
4. On **Lists and Libraries**, review the separate read-only **Managed Columns**
   section. Reload it after outside changes. Save/publish ordinary solution
   edits normally, then **Compare** and explicitly authorize **Apply**.

Compare composes an effective deployment schema without storing the policy fields
as editable solution columns. It records the exact policy revision/content;
Apply rechecks the policy before mutations and at verification. A change after
review requires another Compare. Parent/child infrastructure journals retain the
reviewed policy revision and fingerprint. Successful native column operations
retain ordinary ownership bindings and post-apply checks.

Manager-defined policy fields use stable logical/native identities. Newly added
policy columns are added on the next Apply, including for previously deployed
resources. Missing policy columns can be recreated after explicit review, but
deleted values are not restored. Name/type/ownership conflicts are blockers;
existing ordinary columns are not silently adopted, renamed or replaced.
Acquisition/recapture recognizes known policy identities instead of copying them
into editable columns. Views using columns excluded by capture still require
review of the existing capture warnings.

Site-column requirements are destination-local. Compare can review creation of
supported missing definitions at the verified destination site collection root;
Apply creates them before attachment after permission and identity rechecks.
Incompatible definitions, same-name/different-GUID columns and incorrect
list-column SourceID are blockers. Attachment uses the destination's exact
schema, retaining its GUID/SourceID, and verifies the resulting identity.
Manager never silently updates an existing shared definition or substitutes a
new local field. Propagate native definition updates separately, then compare
again. Real inheritance and update propagation require SE test-farm acceptance.

Internal names, types and source identities cannot be changed after policy save.
Use **Retired (Keep Existing Columns and Data)** instead of deleting a policy
entry. Retired entries remain as ownership history; their deployed fields are
preserved even with cleanup enabled. Reactivating an entry resumes management.
Removal of an entire solution resource remains the separately reviewed existing
destructive resource operation, not a way to remove just its policy columns.

Adding choices and ordinary metadata updates are reviewed normally. New required
fields, tighter constraints or removed choices on populated content block until
the affected data has been explicitly addressed. No backfill or choice-value
rewrites happen automatically. Defaults affect normal future item creation, not
existing records. Classification/Security choice columns are metadata, not
permission enforcement. Protection is enforced in Manager; privileged native
SharePoint edits outside Manager are detected on the next Compare, not prevented
by an SPFx-only security boundary.

The policy supports up to 30 entries (including retired entries) within each
resource's existing 100-field budget. Existing supported field validation applies;
global lookup columns are excluded because they need solution-specific target
dependencies. The picker excludes protected/system/read-only and unsupported
site fields. Global policy settings are local to Manager storage and are not
included in ordinary solution JSON/ZIP exports: configure the destination
Manager's policy separately before deployment. Managed columns are not ordinary
dataset/content-mapping or view-designer fields; their values are not implicitly
added to data exports or backfilled by schema Apply.

## Selected Deployment Content and Managed Grants (.93)

Acquired lists and libraries now retain their verified source web/site/list and
column identities. Acquisition/recapture remains schema-only: it does not read
business rows or file bytes. In **List / Library Settings**, opt in per resource:

- **Include Data for Deployments** (lists).
- **Include Files and Metadata for Deployments** (libraries).
- Optionally **Preserve Created / Modified Metadata**.

Existing definitions remain unchecked. Previously acquired resources need one
recapture at the source to establish provenance. Recapturing on a different
destination retains the original content source. Duplicated definitions retain
source column mappings under their new logical IDs. The source URL is provenance,
not authority to fetch another origin or reuse native identities.

### Direct Copy

1. Register the acquired source and destination as same-origin solution targets.
   All opted-in resources must use one source web; split different source webs
   into separate solutions. Include every lookup dependency explicitly.
2. Save/publish the selection. Compare/apply destination structure and desired
   solution security. Content copying is not an implicit infrastructure or
   whole-solution deployment side effect.
3. Under **Lists / Libraries > Deployment Content**, select **Capture Live Content**.
   Inspect the bounded current inventory, metadata, source identities and hashes.
   Source rows, attachments, library folders/files and supported metadata remain
   temporary browser memory, never saved as definition datasets or a live-copy ZIP.
4. Explicitly map people/group business values to verified existing destination
   principals and resolve them. Native source item/user IDs are not reused.
5. **Review Content Copy** verifies the published design, exact source/destination,
   writable schemas, owned empty containers and solution-defined security. Review
   the visible unique indexed `SIMMigrationKey` coordination column. Acknowledge
   and type `solution name @ destination URL`, then **Copy Content**.

Source/destination identity collisions, source drift, unselected lookup
dependencies, unsupported types, existing destination content and size limits
block rather than silently truncate, merge, overwrite or delete. Current bounds
remain 5,000 rows, 500 files, 20 MB/file, 100 MB combined binaries and a 108 MB ZIP.
Source files must satisfy the existing file-type allowlist. Required checkout,
moderation, custom content-type selection, unique child ACLs and unsupported
multi-value lookup/user fields retain the migration restrictions.

### Offline Content Export and Import

After capture, acknowledge content/download sensitivity and choose
**Export Deployment Content**. The unmodified STORE-format ZIP extracts into a
folder containing `solution.json`, `migration.json` (rows/metadata/manifest), and
named files below `deployment-files/<resource>/<source-item>/`. Native names are
URL-encoded per path segment for portable archive names. File sizes, CRCs and
SHA256 hashes are checked; never rezip edited extracted contents for import.

At the other tenant/host, use the normal **Import Solution Package** review,
publish its exact definition, register/select the local destination, and apply
structure/security. In **Deployment Content**, **Refresh Imported Content**,
inspect the selected archive, map business-field principals, then review and
copy. Source provenance can name a different origin; offline restoration never
fetches those source URLs. Imported exact ZIP bytes are staged separately in the
private central Definitions library for recovery, not embedded in the definition.
Ordinary definition ZIP/JSON exports do not automatically capture this live data.

### Optional Created / Modified Preservation

After all row/file/attachment writes, Manager attempts to restore `Created`,
`Modified`, `Author` and `Editor` through `ValidateUpdateListItem`. It resolves
existing matching destination logins only; it never ensures users or grants
membership/access to make preservation succeed. Missing people do not prevent
date preservation. Explicit field-level validation failures can be retried once
with only the accepted subset; transport failures/uncertain writes are not blindly
retried. Actual values are reread, and the run report/journal records requested
and actual values plus partial/unverified preservation warnings.

Preservation is explicitly best effort: rejected/unavailable values retain
destination metadata and do not fail otherwise successful content copying.
Native item IDs, full version history and the original audit trail are not
recreated. Preserving `Author` affects native own-item policies; review actual
end-user access. Permissions, date interpretation, library policies and system
field behavior require acceptance on the target SE farm. A successful local test
or HTTP response is not proof of farm preservation.

### Security and Recovery

**Compare** now includes **Security Grant Differences**. The new **Managed Grants**
profile mode applies/replaces roles only for the groups explicitly granted by
that profile, preserving unrelated principals, group memberships, unique-child
exceptions and administrator safety. Existing additive and lockdown profiles
are unchanged and are not silently converted. Security remains scoped to solution
resources and registered pages: no destination site/web grants are managed.
Reviewed **Apply** can reapply defined security even when schema is unchanged.
Content copy requires that desired security is already applied; it does not clone
source ACLs or memberships.

Native content writes use the existing durable checkpoints, exact ownership
markers and retained solution/target lock. Use **Load Live Copy Recovery** or
**Load Imported Copy Recovery** after reload. Live recovery re-reads the acquired
source and blocks if its content changed; it persists only a source descriptor,
review identities and operation journals, not a content archive. Uncertain
file/folder creates without verifiable markers still require investigation; no
blind retries, adoption or deletion are added. Inspect final counts, bytes,
metadata warnings and real destination permissions.

The existing **Content Transfer > Advanced Migration** retains its strict full
resource/page inventory, mapped ACL/membership verification and restore behavior.
Deployment-content archives use an explicit manifest scope and separate listing/
review; they cannot enter that strict restoration path.

## Power Automate Workers (.92)

The optional **Connected Discovery And Capture** path uses the same SharePoint
request/result protocol whether Manager is hosted on **SPO** or **SE**. SPO uses
a direct SharePoint connector connection; SE uses the installation's existing
gateway-backed connection. No mandatory SPO staging site, HTTP trigger secret,
custom Entra application registration, local PowerShell or SPFx upgrade is added.
Maker connector sign-in, DLP, licensing and native solution privileges still apply.
The web part cannot install cloud flows or provision a gateway.

### Standalone Configurable Import Package

The reusable `solution-manager-power-platform-worker.zip` is a **legacy
non-solution flow package**, not a native Dataverse solution. Where legacy import
is permitted, it can be imported before installation-specific values are known.
Import a new copy **per registered Power
Platform environment**; one copy supports all five operations, controlled by
protected policies. SE and SPO use the same ZIP, with different SharePoint
connection bindings.

After import, keep it off, configure the **Request Created** trigger's site/list,
and fill in the **Configure Worker** Compose action. This centralizes storage
URLs/list GUIDs/folders, tenant, Manager registration ID, native environment ID,
Dataverse URL and publisher GUID; other action expressions reference those values.
The exported flow is stopped and configuration validation blocks storage/native
actions until all required values are supplied and `Configured` is explicitly
true. The accompanying `solution-manager-power-platform-worker-setup.txt` gives
browser-only configuration and policy steps. Import/action binding still requires
live acceptance; these are not tenant-tested exports.

Maintainers can regenerate both files using the component's existing Node 10
dependencies, without rebuilding or changing the SPFx web part:

```powershell
Set-Location SolutionInfrastructure
node scripts\export-power-platform-worker.js
# Explicit legacy format; choose a NEW directory to preserve existing files:
node scripts\export-power-platform-worker.js .\worker-legacy-export --format legacy
```

By default, output goes to the sibling `SharePoint-SE-Packages` directory. An
optional output-directory argument is accepted. Existing output files are not
overwritten. End users need only the ZIP and setup guide, not this developer
command, Node, PowerShell or PAC for the permitted legacy route. For an already
configured installation, **Download Worker Flow ZIP** is the prefilled legacy
option; it has the **same format restriction**, not a solution-only workaround.
Both ZIP variants include `IMPORT-README.txt` with format diagnostics.

### Native Solution Route

Microsoft documents that **Create in Dataverse solutions** blocks imports of
non-solution flow packages. This environment's tenant setting has **not** been
inspected; the observed legacy-import redirect is consistent with that documented
restriction, not proof of its configuration. A subsequent Solutions import error
about missing `solution.xml`, `customizations.xml` or `[Content_Types].xml` is a
package-format mismatch. It is not a request to insert empty XML. Do not retry
the same legacy file through the other importer, rename/repack it as a solution,
or change organizational policy.

For solution-only destinations, an authorized maker must supply a **genuine
native Dataverse solution export**:

1. Use an approved Dataverse authoring environment with solution/publisher
   privileges, required licensing and the four permitted Microsoft connector
   connections. Create a dedicated unmanaged solution for the worker itself
   (separate from Manager's per-design capture/packaging solutions).
2. Where legacy import is already permitted in that authoring environment,
   import the worker there, keep it **Off**, and use **Add Existing > Automation >
   Cloud Flow > Outside Dataverse** in the solution. This does not authorize
   another environment or a policy change. If no approved environment permits
   this, the worker must instead be authored natively in the solution.
   Microsoft's supported SDK/Web API authoring route creates a `workflow` row
   (`category=5`, `type=1`, `primaryentity=none`, draft/off state), with
   string-encoded `clientdata` containing `properties.definition` and
   `properties.connectionReferences`; it requires authenticated Dataverse access.
   The legacy manifest/resources are not a native solution schema.
3. **Add Existing does not automatically convert embedded connections.** Use
   Flow Checker's **Use Connection References** migration, create/select native
   references in the **same solution** for SharePoint, Power Automate Management,
   Power Apps for Makers and Microsoft Dataverse, and bind the trigger and every
   connector action. Native clientdata references identify real
   `connectionReferenceLogicalName` values and their connector API; the legacy
   `source: Embedded` objects, API maps and connection maps are not substitutes.
   Save and review in the native designer. Include all four connection-reference
   components and required dependencies in the solution.
4. Preserve the complete generated worker logic: configuration guard,
   native **Created By** authorization, owner policies, environment checks,
   concurrency **1**, disabled retries, exact-revision approval and durable
   create-only claims. For a reusable native template, leave `Configured=false`
   and the flow **Off**. No AI service is needed to author or execute the worker.
5. Export through **Solutions > Export** to a **new, distinct** native solution
   ZIP, retaining the actual workflow and reference identities. An operator
   already authenticated to the intended authoring environment may alternatively
   use `pac solution export --name <actual-unique-name> --path <new-native.zip>`.
   Do not overwrite the delivered legacy archive or claim this command was run.
6. Import that native export using **Solutions > Import** in the solution-only
   destination. Bind all four references and verify the imported worker is
   **Off**. Configure its trigger and **Configure Worker**, remove authoring-site
   bindings, apply protected policies, and complete the live acceptance checklist
   below before enabling.

**Current blocker:** no authenticated native authoring environment, reviewed
native worker component/connection references or genuine native export is
available to this session, and PAC is not installed. No corrected native ZIP has
been produced or accepted. The exporter rejects `--format solution` **before
writing files**, rather than emitting a success-shaped archive. Existing
deliverables remain unchanged.

`pac solution init` scaffolds a solution project; it does not convert legacy
flow JSON. `pac solution pack`/SolutionPackager package native solution sources;
they are not legacy-flow converters. With a reviewed native export/source tree,
official `pac solution unpack`/`pack` can support repeatable structural packaging,
but tool success, required XML entries and local JSON checks alone do **not**
establish native import acceptance, correct connector binding or execution.
Do not use the Logic Apps schema as a substitute Power Automate solution schema.

### Browser Setup

1. Initialize/repair ordinary Manager storage and register the source and
   destination environments in **Global Settings**. Select the local Dev authoring
   environment and deployment pairings in the solution. Environment discovery
   itself is not automated.
2. In **Global Settings > Configure Workers**, choose the registered environment,
   **SPO** or **SE**, the actual SharePoint connector account login, the native
   SharePoint requester group ID, and an existing Dataverse publisher GUID.
   Save the worker registration. The Power Platform connector account can differ
   from the SharePoint storage account; discovery reflects the former's access.
3. **Review Worker Storage Access** resolves accounts/groups natively without
   writing. **Apply Worker Storage Access** provisions four separately secured
   containers and applies the reviewed replacement grants. The applying owner and
   all reviewed saved worker accounts receive Full Control **only on these
   containers**. Existing Manager and hosting-page access is not changed.
   Use the same intended requester group when reviewing additional environments;
   this is one shared storage security boundary, not a per-solution ACL system.
4. **Download Worker Flow ZIP** generates a non-solution flow import package with
   the installation's verified native storage IDs/folders and fixed environment.
   In Power Automate, use **My Flows > Import Package (Legacy)**, create a **new**
   flow and bind its four Microsoft connector connections: SharePoint, Power
   Automate Management, Power Apps for Makers and Microsoft Dataverse. For SE,
   every SharePoint action must use the existing gateway-backed connection.
   Review the definition and keep the flow disabled until acceptance below.
   If legacy import is blocked (even when its menu is visible), stop and use
   **Native Solution Route** above with a genuine native export.
5. In Manager, **Refresh Worker Requests**, then **Download Source Policy
   Template**. A worker owner reviews it, adds explicitly approved flow/app GUIDs
   to `resources`, and creates the protected `PPPolicies` row. Set **Title** to
   `solutionId.environmentRegistrationId.nativeRequesterId`; set **Payload** to
   the JSON. `environmentRegistrationId` is Manager's registration ID, not the
   native Power Platform environment ID. The flow trusts native **Created By**
   (`AuthorId`), never an identity submitted in the request payload. Membership
   in the requester group alone is not permission to execute cloud operations.
6. Enable the accepted worker. **Discover Flows** or **Discover Apps** queues a
   request; **Refresh Worker Requests** reads protected status. **Show Discovered
   Inventory** displays selectable components. Review and request preparation
   for each approved selection, then **Request Native Capture**. Review and
   explicitly accept the completed native ZIP into the existing artifact model.
   Selecting an existing Manager artifact changes capture to native recapture.
   Its logical ID is retained; changed bytes become a new immutable revision.

The SharePoint worker containers use the configured prefix (for example `SIM`):

| Suffix | Kind | Requester Rights / Purpose |
| --- | --- | --- |
| `PPRequests` | List | Read+Add only; unique indexed Title prevents duplicate request keys |
| `PPResults` | Library | Read only; create-only result filename is also the durable worker claim |
| `PPStaging` | Library | Read only; exact request ID names newly exported native ZIPs |
| `PPPolicies` | List | Read only; owner-maintained account/solution/environment/operation authorization |

Worker setup refuses unrelated containers, incompatible fields/permission levels,
stale reviews and unique child permissions. All requesters in the selected group
can read this registry's worker requests, policies, results and staged packages.
Use separate secured Manager registries when that confidentiality boundary is not
appropriate. Owners/site collection administrators remain trusted. Changing
ordinary Manager access does not implicitly grant or repair worker access.

### Packaging And Discovery Limits

Each Manager solution uses a dedicated unmanaged native solution named
`sim_` plus the first 24 SHA-256 characters of its logical solution ID, with native
description `SPS-SIM:<solutionId>`. Preparation creates it with the configured
publisher if needed and adds approved existing components and required
dependencies without publishing them. Existing managed or differently marked
solutions are not adopted. Extra/unsupported dependencies remain subject to the
existing native ZIP inspector and deployment gates.

`AddSolutionComponent` can only add components that already exist in Dataverse.
When an app/flow has no unambiguous solution-aware native row, the result is
**Maker Preparation Required**: use the maker browser's **Add Existing** path
for the dedicated packaging solution, then request preparation again. This is
not disguised raw-definition capture or an automatic standalone-flow conversion.
Only cloud flows and canvas apps are supported; customized SharePoint forms and
model-driven/business-data migration remain outside this feature.

Discovery uses the shared worker's Power Platform connections, **not automatically
the requester**. **List My Flows** lists flows created by that connected account.
**Get Apps** returns its visible apps, filtered to the configured environment.
At most 500 entries are returned; pagination/connector visibility can omit items.
Results are explicitly partial, never tenant-wide inventory or missing-item proof.
Capture exports the dedicated native solution unchanged; acceptance applies the
existing 20 MB native package limit, byte/hash inspection and dependency review.
Manual ZIP upload, offline/cross-network solution transport and the optional PAC
companion remain available.

### Exact Revision Deployment

1. Deploy and verify SharePoint infrastructure/data, resolve list/site environment
   variables and connection references, review dependencies, publish the unchanged
   solution, select a destination pairing and acknowledge native activation risk.
2. **Review Worker Deployment** runs the existing handoff gates and retains the
   exact release/artifact/hash, resolved settings, environment and stored file ETag.
3. **Download Exact Deployment Approval**. The worker owner reviews the full
   request and settings, then places this approval in the destination `PPPolicies`
   row for the actual requester. A blanket `Deploy` operation grant is insufficient.
4. Acknowledge the protected approval and **Submit Approved Deployment**. The
   browser rechecks normal deployment gates; the worker independently requires
   equality with the approved request, fixed registered environment and native
   package ETag. It rereads request and approval immediately before native import.
   The owner must review the actual native file revision, not blindly approve a
   submitted hash: the worker enforces the approved SharePoint ETag, not an
   independently computed cloud SHA-256.

Automatic deployment is limited to the configured source tenant/cloud. Cross-tenant
and disconnected migration still imports solution packages locally and resets
fresh local configuration. Worker registrations, queues, staging, policies and
results are registry-local and are **not** transported in solution exports.

The worker maps environment variables and connection references through native
`ImportSolution.ComponentParameters`, does not request workflow publication or
overwrite unmanaged customizations, and never rewrites package bytes. Native
import can still affect existing apps/flows: destination runtime acceptance is
required. Protected worker results are separate from optional operator-provided
companion receipts and do not claim runtime verification.

Requests expire within 24 hours. Every connector action disables automatic retries;
result creation uses `overwrite=false`. Deployment keys use the immutable handoff
fingerprint, so another request cannot automatically replay the same revision.
Immediately before import the worker persists **Uncertain**. A timeout, connection
loss or missing terminal update must be investigated in the protected flow run and
native import history; never resubmit/resume the import action or delete its claim
to retry. Success is written only after the synchronous native action returns.
Closing/dismissing Manager does not cancel or replay native work. Refresh shows
the solution's requests within the latest 100 registry requests.

### Required Installation Acceptance

Local TypeScript/tests and package validation do **not** establish cloud flow
importability, connector action binding, licensing, SE gateway support or deployment.
No authenticated Power Platform or live farm validation is available in this
development session. Before enabling production workers, an authorized maker must:

- Import the appropriate package in the actual cloud (genuine native solution
  for solution-only environments, legacy only where permitted); verify all connector action
  parameters, OAuth connections, selected environment and fixed storage endpoints.
  Dataverse is premium and requires suitable solution/publisher privileges.
- On SE, test **Send An HTTP Request To SharePoint**, list trigger, native
  Created By/ETag reads, create-only binary upload, binary HTTP download, result PUT
  and permission enforcement through the actual gateway connection. Microsoft's
  connector documentation names SharePoint 2016/2019, not a blanket SE guarantee.
- Verify authorized/unauthorized native requester accounts, cross-solution and
  cross-environment rejection, owner-policy revocation, expired requests,
  duplicate trigger deliveries and the four container ACLs.
- Round-trip a representative native ZIP (including 20 MB boundary behavior),
  test a solution-aware flow and canvas app, and verify unsupported standalone
  preparation is explicitly reported. Check all discovered dependencies.
- Deploy an approved test revision with real site/list variables and connection
  references. Verify target import history, sharing, owners, credentials,
  connections and app/flow runtime behavior independently.
- Simulate connection loss around import: retained uncertainty and duplicate
  protection must prevent replay. Never infer deployment from a green local build.

The published Logic Apps 2016 workflow JSON schema was also attempted locally,
but it does not include Power Automate's `OpenApiConnection` dialect and rejects
those connector actions. That check is not applicable validation of this worker;
browser import and connector binding in the intended Power Automate cloud remain
required, not claimed as passed.

References: [SharePoint connector](https://learn.microsoft.com/en-us/connectors/sharepointonline/),
[Power Automate Management](https://learn.microsoft.com/en-us/connectors/flowmanagement/),
[Power Apps for Makers](https://learn.microsoft.com/en-us/connectors/powerappsforappmakers/),
[Dataverse connector](https://learn.microsoft.com/en-us/connectors/commondataserviceforapps/),
[AddSolutionComponent](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/webapi/reference/addsolutioncomponent),
[Import component parameters](https://learn.microsoft.com/en-us/power-platform/alm/solution-async),
[Legacy format and solutions-by-default restriction](https://learn.microsoft.com/en-us/power-automate/export-import-flow-non-solution),
[Native authoring and Add Existing](https://learn.microsoft.com/en-us/power-automate/create-flow-solution),
[Workflow SDK/Web API authoring](https://learn.microsoft.com/en-us/power-automate/manage-flows-with-code),
[Connection references and conversion](https://learn.microsoft.com/en-us/power-apps/maker/data-platform/create-connection-reference),
[Native solution export](https://learn.microsoft.com/en-us/power-automate/export-flow-solution),
[Native solution import and state](https://learn.microsoft.com/en-us/power-automate/import-flow-solution),
[Official PAC solution tooling](https://learn.microsoft.com/en-us/power-platform/developer/cli/reference/solution).

## Target Management, Update Imports and Inventory (.91)

- **Global Settings** shows saved SharePoint and Power Platform registrations
  separately from their **Add**, **Edit** and confirmed **Delete** dialogs.
  Editing changes labels only; native identity changes require a new registration.
  Referenced registrations cannot be deleted. Dataverse origins accept trailing
  slashes and normalize them before validation and storage.
- **Initialize / Repair** indexes `SolutionId` only on containers that define it.
  Rerunning repair completes a partially created Power Platform artifact library
  and the Documents `ReporterPublication` upgrade without deleting content or
  changing permissions. Review Manager access separately after schema repair.
- **Review Published Asset Deployment** opens a dialog. Empty snapshots, draft
  additions, already-present assets and blockers have explicit explanations;
  acknowledging a review does not bypass prerequisites.
- New managed security groups include the solution abbreviation. Existing groups
  with verified solution ownership are reused without automatic renaming;
  ambiguous ownership/name collisions require review. External group mappings
  remain explicit. Both privacy sections expand/collapse without applying changes.
- Operations loading displays dismissible progress; hiding it does not cancel or
  replay the request. **Operations Overview** focuses on health and history.
  **Inventory / Analyze** contains **Solution Inventory**, **Environment Inspection**
  and **Historical Evidence And Issue Transfer**. Existing environment drift checks
  still cover managed list/library schema only; they are not whole-solution health
  certification. Other inventory evidence states its coverage explicitly.
- Inventory compares expected solution items with selected destinations, with
  explicit **Found**, **Missing**, **Different**, **Not Checked** and
  **Unable To Verify** statuses, totals, filters and optional technical details.
  Found is evidence of presence, not a guarantee of matching configuration.
  Failed/inaccessible/unsupported checks do not mean missing. Technical exports
  retain detail, and wide reports support keyboard-accessible horizontal scrolling.
- Shared toolbar/form spacing and wrapping prevent touching controls and pairing
  actions, including reporter views and narrow layouts.

These are local package/build changes, not evidence of deployment or runtime
acceptance on SharePoint or Power Platform.

#### Inventory Verification Coverage

| Expected Item | Primary Report Evidence |
| --- | --- |
| Lists, libraries, fields and views | Scoped native inventory and existing schema comparison findings |
| Registered pages | Scoped page observations and portability findings |
| Assets | Destination observations, immutable hashes and asset findings |
| Documents | Saved metadata; destination presence is Not Checked |
| Groups and permission profiles | Saved design is Not Checked in the primary report; use destination Security Review and detailed security evidence for ACL checks |
| Data | Saved dataset definitions, not destination business rows; Not Checked |
| Power Platform | Saved package inventory only; cloud presence and runtime are Not Checked |

Supported checks with stale, unavailable, incomplete or ambiguous evidence report
**Unable To Verify**. **Missing** requires a successful scoped inspection.

### Previous Form Spacing and Shared Target Review (.90)

Labelled text inputs, selects and textareas use a shared 6 px caption-to-control
margin throughout the Manager, including dialogs, settings, security and
inventory. This does not move checkbox/radio captions or change button placement.

In .90, **Review Shared Target** replaced **Add Shared Target** in the same form area
instead of appending another fieldset below it. The review retains the entry
area's height and preserves the dialog's scroll position when moving keyboard
focus. **Edit Target Details** returns to the populated form without registering
anything. Successful confirmation hides the review and restores the empty entry
form; a failed review or save preserves the entered details. In .91 these entry
and review steps are contained in a child dialog rather than the settings surface.

Environment discovery is not provided by SharePoint authentication. The Power
Platform user-environment API requires its own OAuth access token; choosing a
cloud only identifies the appropriate authentication/service endpoints. An
authorized operator can sign into PAC for the intended cloud/tenant and use
[`pac env list`](https://learn.microsoft.com/en-us/power-platform/developer/cli/reference/env#pac-env-list)
to discover accessible Dataverse environments, then review/register their
identities locally. Not all Power Platform environments have Dataverse, and
discovery does not grant deployment permission. Browser-based discovery would
require a separately approved authentication design and appropriate cloud/API
availability; no tokens, client secret, or automatic cloud calls were added.

## Canvas Apps and Cloud Flows (.89)

The **Power Platform** section manages native Power Platform solution ZIPs
containing SharePoint-backed canvas apps and cloud flows. Dataverse/model-driven
business workloads are not managed. A Dataverse-enabled environment may still be
required by Power Platform for native solution packaging. This is not a framework
upgrade or a guarantee of SharePoint SE connector compatibility: verify the
connector, gateway, licensing, policy and network path in the actual installation.
Microsoft's on-premises SharePoint connector guidance names SharePoint 2016/2019;
SE interoperability requires explicit operator acceptance.

### Storage and Environment Setup

Run **Initialize / Repair Manager** through its reviewed storage-access workflow.
It creates the separate versioned `<prefix>PowerPlatformArtifacts` library, using
the Manager storage access policy, not the Pages/Assets publication policy.
Review access again for an existing installation. Captures are immutable binary
revisions with SHA256 checks; removing an association does not delete retained
bytes needed by historical drafts/snapshots.

In **Global Settings**, register each environment's label, tenant ID, environment
ID, cloud, plain HTTPS Dataverse URL and Dev/Test/Production classification.
Registration does not authenticate, discover resources, grant access or certify
the destination. In the solution's **Power Platform** section:

1. Select the Dev environment where the existing authoring apps/flows live.
2. Pair explicitly registered SharePoint and Power Platform destinations of the
   same Dev/Test/Production classification.
3. Supply destination-native connection references and non-secret environment
   variable values in the deployment-settings JSON.
4. Map environment-variable schema names to logical SharePoint resources:
   `[{"schemaName":"abc_List","resourceId":"<logical-resource-id>","parameter":"list"}]`.
   Use `"parameter":"site"` for the destination web URL. List mappings resolve to
   the actual deployed list GUID, never a list title or projected placeholder.
5. Apply the pairing, review the local configuration and save it.

These registrations/pairings are local installation state. Do not enter tokens,
passwords, connection credentials or signed URLs. Destination connection IDs are
references to separately configured connections, not credentials.

### Capture, Recapture and Dependency Review

Install PowerShell 7 and Microsoft Power Platform CLI (`pac`) on an authorized
operator workstation, then authenticate PAC independently to the intended cloud,
tenant and environment. The companion does not create authentication profiles.
From the repository root, export into a new output directory:

```powershell
pwsh .\SolutionInfrastructure\scripts\power-platform.ps1 -Action Capture `
  -EnvironmentUrl 'https://org.crm.dynamics.com' -SolutionName 'Research' `
  -OutputPath '.\new-capture'
```

Capture exports the native **published** solution state; it does not publish
authoring changes. In the web part, choose **Capture Exported Package** (or the
recapture action for an existing package), select the exported ZIP, review its
component/dependency inventory, sensitive-content risk and hash, then accept it.
This saves a draft revision, not a published release. Recapture keeps the logical
artifact identity, creates new immutable content and invalidates prior
capture-specific destination reviews.

Review discovered site/list references, environment variables, connections,
child flows, connectors and unsupported/native missing dependencies. Mark each
dependency for mapping, external management, inclusion or exclusion; selecting
**Exclude** on a required dependency blocks handoff rather than deleting it from
the native package. Associate mapped references with solution resources. Operator
review is destination-local and is not machine verification.

The original native ZIP is never rewritten. Hard-coded source SharePoint URLs
or GUIDs that differ from the destination block handoff: parameterize them in the
authoring app/flow and recapture. Older canvas data sources may require conversion
to environment variables. Canvas binaries and dynamic expressions cannot be
exhaustively inspected and remain **Not Verified**, requiring separate dependency
and runtime review. Unsupported Dataverse/model-driven components, missing native
payloads and customized SharePoint forms require authoring remediation; normal
canvas-app migration is not a supported way to move Customize Forms to a new list.

**Validate Package** checks integrity and the supported native structure; it does
not certify all dependencies or a working destination. Package bytes are limited
to 20 MB each, at most 20 native artifacts, within the Manager package's combined
100 MB binary budget. Native compressed expansion is separately bounded.

### Transfer, Rebinding and Deployment

Manager **ZIP** exports include the exact referenced native packages. Definition
JSON is blocked for solutions containing these artifacts because it cannot carry
their bytes. Review captured definitions for sensitive literals and source
identifiers before crossing a tenant/network boundary; capture performs no
automatic sanitization or authorized network transfer.

**A fresh import resets active destination configuration. An update to the same
existing solution in the receiving Manager retains that installation's local
targets, defaults, bindings, group mappings and Power Platform configuration.**
Update import verifies the existing local solution version, scoped registry and
native destination identities; stale/replaced identities block import. Source
native IDs never replace destination bindings. The import review identifies
retained, changed, new and removed logical items; removed items are not deleted
from the destination. Changed/missing/obsolete mappings still require destination
Compare and Security Review before applying changes.

Fresh/cross-installation imports do not acquire active source destinations,
credentials or mappings. Portable logical resources, native bytes and inert
source provenance remain; destination global catalogs, unrelated solutions and
historical records remain. No imported source URL is automatically contacted.
Both import paths clear current-release authority and imported dependency
verification; publish a reviewed local snapshot before rollout. Retained
destination work blocks replacement, and failed writes retain a recovery lock.

Deploy/verify SharePoint infrastructure and required data first. Whole-solution
deployment with native artifacts ends **Awaiting Power Platform**, not Succeeded.
It does not execute PAC. In **Power Platform**, select the package and pairing,
complete destination dependency review, publish the unchanged saved definition,
acknowledge activation risk and choose **Prepare Deployment Handoff**. The ZIP
contains unchanged `solution.zip`, exact `deployment-settings.json`, and
fingerprinted `deployment.json` binding the release, bytes and destination
identities. Extract it locally on the separately authorized destination workstation:

```powershell
pwsh .\SolutionInfrastructure\scripts\power-platform.ps1 -Action Deploy `
  -BundlePath '.\bundle' -ConfirmEnvironment '<tenantId>/<environmentId>' `
  -ConfirmSolution '<solutionId>/<releaseId>' -ApproveActivationRisk
```

Both confirmations must match the handoff exactly. Native import may activate or
restart flows; omission of an activation flag does not guarantee inactivity.
The runner verifies package/settings hashes and explicit identities, invokes PAC
once, retains output and writes `deployment-result-<GUID>.json` in the bundle
directory. There is no automatic retry, rollback, flow activation or background
deployment. A lost/failed result requires inspecting native import history before
another attempt.

Use **Read Operator Receipt** and **Record Operator Import Result** after reviewing
the result JSON and its sensitive content. Receipts must match a locally retained
handoff and its environment, SharePoint identities and hashes; duplicates are
rejected. Run History labels them **Operator-Reported** evidence. Import success
does not mark runtime verification or rewrite the earlier whole-solution report.
Independently verify app launch, SharePoint bindings, connections/gateway, ownership,
sharing, flow state and actual trigger/action behavior. Pages containing app/flow
identifiers may need a separate reviewed destination configuration after the
native import; this feature does not rewrite arbitrary embedded app IDs.

## Solution Commands and Definition Review (.88)

**Deploy Solution** is in the top solution-wide command bar beside package
import/export, not among the section tabs. It opens the existing deployment
workspace without deploying anything. Destination selection, published-snapshot
review and explicit deployment approvals are unchanged.

**Check Definition** displays its **Definition Review** dialog even when page
checks have no captured web-part version findings. The empty version section
renders safely on React 15 instead of interrupting dialog creation and leaving
the background disabled. Close the dialog with its close icon, Close Dialog
button or Escape to return to the workspace.

## Document Saves, Storage Upgrades and Review Scope (.87)

**Save** in Edit Document Properties saves only that document's category and
description in the solution definition, without uploading the file again or
saving unsaved changes elsewhere. Its progress names the document operation,
not a solution-wide draft save. Publishing and participant visibility remain
separate reviewed actions.

Initialize / Repair verifies the completed Documents metadata schema, including
the writable, plain-text, non-append-only `ReporterPublication` multiline field.
For older storage with unique document permissions and missing metadata fields,
the initial review offers **Repair Missing Storage Fields** without changing
permissions or groups. Review access again after that repair. Unknown sharing
scopes and incompatible existing fields still require administrator inspection;
they are not silently reset or converted.

Solution-specific schema reviews, resolution preflights, page/data reviews,
observations and selected-solution analysis inspect detailed schemas only for
solution resources and explicit capture/adoption selections. Other containers
contribute lightweight identity/name collision checks; destructive cleanup may
also read incoming lookup identities to avoid breaking dependencies.

Data deployment uses a review checkbox for creates and changes that do not
replace populated values. Replacing existing non-empty values retains typed
solution-name confirmation, and Production sample data still needs its separate
approval. The guidance/action area remains in place when confirmation changes.

## Run History Reports

**View Report** in Run History opens an accessible, body-mounted dialog with the
shared close icon, Escape handling, focus containment and return to the invoking
control. The background workspace is disabled and hidden from assistive technology
while the report is open; context navigation is guarded until it closes. Running
deployment reports remain visible inline. Review the journal's metadata,
operations, warnings, errors and recorded data using the sensitive-content
checkbox inside the dialog before downloading; opening another report requires a
new review.

The compact **Report Format** selector beside **Download Run Report** defaults to
HTML. HTML is a self-contained, styled report with escaped journal content and no
scripts or external resources. JSON retains the complete original journal. CSV
includes run metadata, operation statuses/errors, warnings and security results;
cells are quoted and spreadsheet formula prefixes are neutralized. Exports can
contain target URLs, recorded data and error details: review before sharing.

## Whole-Solution Deployment and Dev Authoring (.86)

The default registered target is the **Dev authoring workspace**. Captures,
design and **Infrastructure Compare / Apply** operate there. Setting a new default
requires an existing Dev target and switches the authoring workspace without
deploying. Legacy non-Dev defaults remain recorded but cannot authorize authoring
or a whole-solution rollout until explicitly corrected; no target is reclassified.
Without a default Dev workspace, live authoring tabs stay unavailable. Security
retains its own explicit destination selector.

**Deploy Solution** is separate from Dev authoring. Check the other registered
destinations for this run; none are preselected and Production is never implicitly
included. Review one published snapshot across those exact destinations, including
structure, included/excluded environment datasets, assets, captured pages and any
destination-local security changes. Resolve blockers, acknowledge the reviewed
scope, approve required existing-page/security/Production-sample changes and type
the exact solution name.

Execution processes targets sequentially, with cleanup disabled:

1. Apply and verify reviewed list/library infrastructure.
2. Deploy verified solution assets into their solution-named folder.
3. Review and deploy the snapshot's environment-eligible rows in lookup order.
4. Deploy captured pages into their reviewed folder paths, remapping supported
   captured references to destination list/view/site IDs and page/asset URLs.
5. Verify structure, asset bytes, data matching keys and page content.

For new/changing infrastructure, projected IDs are clearly review-only; native
data review is deferred until infrastructure exists. The displayed snapshot and
matching-key policy are explicitly authorized, and any runtime conflict blocks
the next stage. Missing/incompatible controls, unresolved references and pages
outside a Pages folder block the rollout. This does not rewrite arbitrary script
or text asset contents. Pages preserve the existing minor-draft behavior;
SharePoint publishing/approval remains separate.

A parent **SolutionDeployment** journal records selected targets and phase/child
run outcomes. Existing native phase locks and recovery journals protect each write
stage. Locks are phase-scoped, not an all-target transaction: changes are rechecked
between phases, later phases/targets stop on failure, and completed writes are not
automatically rolled back. Recover any retained native phase lock, then review the
remaining rollout again. Do not treat a partial rollout as overall success.

ZIP export carries the selected saved/published definition, captured pages,
registered asset/document bytes and packaged datasets (all included environments).
It is **transport**, not deployment, and is not an automatic live-site backup.
Import validates and stages a draft. Publish it in the destination Manager,
register locally verified targets, and choose them in Deploy Solution. Offline ZIPs
may cross tenants and sovereign/cloud environments without fetching the original
Dev site. An imported snapshot does not need a reachable original Dev target;
future live authoring needs a local default Dev workspace. Active target REST
operations retain the existing same-origin restriction and the current user's
permissions; no credentials, Graph or cross-cloud REST bridge is introduced.

## Solution-Named Assets Folders (.82)

Assets belong to the solution, not to Solution Manager. Their Site Assets folder
uses the same abbreviation and Prefix/Suffix URL convention as lists/libraries:
`ABCAssets` for Prefix or `AssetsABC` for Suffix. The internal solution ID is
retained for ownership verification, not displayed in the folder name.

Adding an asset creates or verifies that solution-owned folder in the selected,
confirmed destination. Existing unowned folders or folders reserved by another
solution are rejected rather than adopted. A failed folder/save operation is
reported explicitly and preserves the normal save recovery lock. Renaming is not
performed automatically. Naming stays locked while associated asset folders
remain; the abbreviation cannot be changed while those folders are in use.

Only the folder is created on addition. Asset file bytes remain in central
document storage until a published snapshot is reviewed and deployed. Captured
page references, asset deployment, inventory and dependency warnings all use the
same solution-named path. No automatic migration of previously deployed
`SIM-<id>` folders is performed.

Asset checks are shared across **Check Definition** (including solutions without
pages), ZIP import review, **Current Destination** and **Multiple Destinations**
Compare, the Assets deployment review, and live **Analyze**. The checks verify
pending/package or saved source bytes against their manifest, inspect bounded
dependencies, verify destination folder naming/ownership and inspect immutable
destination files. Missing/inaccessible files remain Not Verified; checksum or
ownership conflicts are alerts. Binary assets with no supported text references
are not incorrectly reported as missing dependency inspection.

Comparison and Analyze remain read-only. Asset findings do not silently turn
infrastructure Apply into asset deployment or block unrelated infrastructure
remediation; native asset file writes still require the separate reviewed Assets
action. Each explicitly selected destination receives its own checks. Asset
inspection continues if unrelated security inspection fails, while that security
failure remains visible. CSV and print findings retain asset folder, naming,
integrity and dependency outcomes. Asset folders in ZIP imports are explicitly
disclosed and require a confirmed destination before import.
Asset runs also appear in deployment history, Operations Overview, issue
deployment links and exported operations history. Successful target-bound asset
deployments record their release separately from infrastructure/data/page releases.

## Destination-aware item privacy and private folders

The Security tab exposes the active destination and its selector. Switching
destinations requires saved/discarded edits, retains the Security tab and
invalidates earlier native reviews. Registered solutions cannot silently review
the central storage web as a destination. Review requires a published, saved
design.

**List Item Privacy** is optional and list-wide, separate from profile grants:
read all/own items and create/edit all/own/none. An absent policy means **Leave
Existing Settings Unchanged**, not an instruction to reset the list to public
access. **Own** means SharePoint's **Created By** identity, not an Owner/Assigned
To field or a filtered view. Administrators and users with Manage Lists
(including standard Edit) can bypass this restriction. Imports/service-created
records are not automatically owned by the intended end user. Ordinary reviewer
groups do not get a per-group read-all exception to this native list-wide policy.

Libraries use explicit **Private Library Folders**, not the list-only own-items
switch. Each portable folder definition identifies its library, one top-level
folder name, owner permission and selected reviewer groups/permission. At each
destination an authorized operator explicitly selects an existing local user or
group as owner. A group owner grants its members access; this feature never
enumerates group members or automatically creates per-member folders. Destination
owner identities are not copied into exported solution definitions.

Save/Publish/Review do not apply privacy settings or create these folders.
Native changes require the existing security review, explicit authorization,
solution lease and run journal. New private folders are empty and isolated before
owner/reviewer access is established; this operation does not upload documents.
Unowned folder paths are blockers, not adoption opportunities. Existing unique
child permissions are not reset, and incomplete or inaccessible evidence must
not be certified as private. The applying administrator retains Full Control.
Removing a folder definition never deletes the native folder or its contents.

Optional policies travel with solution definitions/packages and participate in
capture where supported, security review and live Analyze. Review native privacy,
ownership and ACL evidence separately at each destination. Local/browser
verification does not replace permission acceptance tests using distinct
end-user/reviewer/administrator accounts on the target SharePoint SE farm.

## Portable Dependencies, Assets and Explicit Destinations (.81, updated .82)

Deployment Targets now offers a per-solution **Set as Default** action. This
environment-local setting is separate from the active destination. Opening a
solution uses its explicit default; older solutions without one require a
destination choice instead of silently selecting the first registered target.
Assigning a target still does not activate it. Current Destination and Multiple
Destinations comparisons show their exact infrastructure/security scope; data,
page and asset deployment remain separately reviewed actions.

Live analysis has explicit destination selection and preserves central registry
identity separately from native target identity. It inspects authorized current
page/control evidence, names, solution folders and bounded dependency references.
Affected rows carry readable statuses and background indicators, also retained
in CSV/print findings. Absolute URLs, source-web-bound server-relative paths,
hard-coded resource names/IDs and unresolved or external dependencies require
review. Unsupported controls, dynamic references and failed/incomplete reads are
**Not Verified**, not proof of portability. Analysis never moves or rewrites
native content. The report table uses one horizontal scrolling surface with
visible keyboard focus and unclipped headings.

Page capture preserves source component IDs, names, manifest versions and
instance associations per page. These are not canvas `dataVersion`, snapshot
format versions, SPFx versions or solution-package versions. Analyze, Compare
and Pages use the same component-ID/version evaluator for each target: missing
or older components are alerts, newer versions are compatibility warnings, equal
versions match, and unknown/malformed versions or older captures without
baselines remain Not Verified. Version comparisons are numeric, including
prerelease ordering. Findings retain each page baseline rather than overwriting
it with the last capture. Catalog availability does not prove asset loading or
runtime compatibility. No SPFx package is installed or upgraded automatically;
advisory findings do not prevent unrelated infrastructure remediation.

**Assets** sits alongside Pages. Upload images, icons, HTML, CSS, text, JSON, XML and
other permitted files, or acquire a specific file from the selected destination's
SiteAssets library. Assets reuse verified document bytes, checksums and solution
ZIP transport. Existing captured page assets appear here without moving their
files. New uploads/acquisitions retain a readable, sanitized original filename
stem (up to 40 ASCII characters) followed by the full content hash, for example
`SiteAssets/ABCAssets/README-<sha256>.txt` (or `SiteAssets/AssetsABC/` for Suffix).
The portable definition pins that destination filename. Existing asset associations
without a pinned filename retain their original `<sha256>.<ext>` URLs, including
legacy-format replacement revisions; there is no automatic rename or migration.
The private central document store and ZIP entries retain internal IDs. Source
aliases are retained for captured assets.

Adding an asset creates its solution-owned destination folder and saves a central
association, but does not deploy the native file contents.
Publish, then **Review Published Asset Deployment**, acknowledge the destination
and warnings, and **Deploy Reviewed Assets**. This verifies or creates the destination folder,
writes without overwrite, verifies content and records a recoverable locked run.
It does not change permissions. Failed/uncertain operations retain their journal
and recovery lock. Removing an association does not delete deployed files, and
referenced page assets cannot be removed until references are resolved.

Select an asset filename for a read-only dialog using the saved, checksum-verified
content, not the deployed target copy. PNG/JPEG/GIF/WebP/ICO display as images.
Text, CSS, JSON, XML, HTML and SVG display as escaped UTF-8 source; scripts,
styles, entities and external references are never executed or loaded. Source
previews are limited to 1,000,000 bytes; larger or non-UTF-8 files retain Download
with an explicit explanation. Image object URLs are released when the dialog
closes or its context changes. Previewing does not save, publish or deploy.
Other accepted types (including Office documents and PDFs) open the saved file
in a separate tab with opener isolation. Viewing or downloading is then handled
by the browser and the farm's Office integration, not an external viewer.

Farm blocked-file and script policies are not bypassed. CSS/HTML/JSON/XML/text dependencies
are inspected without executing content; the bounded scanner handles UTF-8 text
up to 1 MB, 500 references and 16 JSON levels. Dynamic/unsupported content is
explicitly Not Verified. Asset contents are not automatically rewritten: review
the displayed destination-relative URLs before dependent pages use them.

## Selection Feedback and Focused Schema Reads (.80)

Progress headings use explicit operation labels instead of the focused element's
text, preventing dropdown options or an older progress dialog from becoming the
next operation's heading.

**Name Decoration (Prefix/Suffix)** and **Abbreviation** stay disabled together while this solution has native
bound lists/libraries or an associated assets folder at any registered deployment target, or an active/recovery
operation. After deleting all of those containers, use **Refresh** to verify their
absence without reloading or discarding draft edits. Removing a resource from the
draft is not proof of native deletion. Failed identity, permission or metadata
checks keep the setting locked with an explanation. Because list enumeration can
be security-trimmed, confirming that previously bound containers are all absent
requires site collection administrator visibility on the relevant targets.
The save service also checks naming changes, including import/restore paths;
this is client-side protection, not a server-enforced SharePoint rule.

Capture, recapture and Copy Structure fetch fields/views only for selected lists
or libraries, including acceptance rechecks. They still read lightweight list
catalogs and cross-solution ownership metadata. Compare (including published-data
review) retains the global list identity/title/URL catalog for ownership and collision
checks but reads detailed schemas only for solution resources, bindings and pending
captures. Cleanup additionally reads lightweight global lookup metadata to retain
incoming-dependency blockers. Malformed relevant schemas still fail with list/field
context; unrelated list schemas do not block review. Native computed-field display
patterns may legitimately contain nested `Field` rendering expressions.
Missing selected containers fail explicitly before schema reads.
Progress labels distinguish site-wide collision metadata from solution-scoped
field/view reads, with separate totals for cleanup lookup-dependency checks.
Repeated acceptance rechecks remain in place to detect drift before native writes.

Routine protected/system-column exclusions are available in collapsed technical
details. General copy limitations are ordinary informational text; unsupported
custom columns/settings and recognized hidden/read-only custom business columns
still produce actionable warnings. Protected fields are not copied as editable
columns.

## Automatic Workspace Height (.79)

The Manager workspace now grows and shrinks naturally with its content instead
of being restricted to the remaining viewport height. The command bar scrolls
with the page rather than staying above an internally scrolling content area.

Web part properties **Layout > Minimum Height (px)** optionally reserve a minimum
workspace height. Leave blank for no forced minimum, or enter a non-negative whole
number of pixels. This is a minimum, not a fixed height or maximum: longer content
continues to expand the web part. The setting is retained when selecting deployment
targets and does not reconnect storage or discard a draft. It applies to the
Manager workspace, not issue-reporter-only mode.

Dialog viewport limits, progress overlays and horizontal table scrolling remain
unchanged. No SharePoint page or section styles are modified; a host container
with its own fixed height still controls its own scrolling.

## Progress Backdrop and Target Registration Refresh (.78)

The progress portal keeps a translucent backdrop even when optional site-theme
surface colors are resolved. Its card uses the Manager font rather than the
hosting page's body font. Dismissing progress still leaves the operation running
and guarded against duplicate actions.

Successful registration clears the completed review, reloads the saved solution,
registered targets and shared catalog, and keeps Deployment Targets open. It no
longer changes the active destination automatically; choose **Selected
Destination** separately to switch. This applies to both the original target and
subsequent assignments. If saving succeeds but refresh fails, the dialog reports
the saved change, blocks additional registration/publication and offers **Reload
Targets** to retry reads without repeating the write.
An explicit destination switch also removes the previous Manager's dialog before
handing control to the target-bound Manager.

Registered targets appear in spaced, wrapping rows with an explicit shared-catalog
status. **Review Add to Shared Catalog** is optional: confirmation shares only the
destination details so other solutions can select it, not content, permissions,
solution bindings or deployment history. Destinations already in the shared
catalog are marked accordingly and cannot be published again through the action.

## Button Alignment, Settings Spacing and Target Confirmation (.77)

Buttons no longer reserve a blank icon slot when SharePoint has no glyph rule
for an icon. Visible labels and available icon/label groups are centered,
including Help navigation. Standalone actions have spacing before and after
adjacent form grids and labels, including Deployment Targets in Solution Settings.

Target registration now uses its review acknowledgment and **Register Reviewed
Target**, without an exact-text confirmation field. If unsaved changes or a pending
package import block registration, the dialog explains what to finish first.
Native identity, permissions, environment, review fingerprints, ETags, ownership,
coordination and concurrency checks remain. Registration is not deployment.
Typed confirmations on deployment, overwrite and destructive actions are unchanged.

## Shared Events, Clearer Settings and Definition Reviews (.76)

The central issue tracker now supports a shared event journal for component
submissions, assignment changes, status changes and comments. An administrator
must review **Initialize / Repair Issue Storage** and access changes before using
the new fields/list. See [Event Journal](../SolutionInfrastructure/docs/Event-Journal.md) for the
event contract, durable pending-event recovery, permissions and administrator
automation integration. There is no built-in email sender or deployed flow.
Power Automate gateway/connector/trigger availability must be verified for the
actual SharePoint SE environment; scheduled processing is also possible.

**Request** means a new feature; **Enhancement** means improvement to an existing
feature. Authorized tracker administrators manage Tasks and assignees. Participant
screens do not offer those actions, and the component's save service validates
them independently of the visible fields. This is not native field-level security:
SharePoint own-item editors can still alter editable fields through other clients.
Enforcing that boundary outside Solution Manager needs a trusted service or a
separately approved storage/permissions design.

Global Settings now manages the shared target catalog only. After a successful
catalog addition, the input form and review are cleared; failed additions retain
the entered values. Web part properties remain available through SharePoint's
administrator editing interface, not a shortcut in Global Settings.

Assign shared targets from **Solution Settings > Deployment Targets**. The saved
solution's target picker selects an already assigned destination; it does not
silently register another one. The original-site upgrade, native identity checks,
paused-writer acknowledgment remain; no typed phrase is required. Existing
registered targets can still be explicitly published to the catalog here.

**Check Definition** opens a body-mounted **Definition Review** dialog, including
page dependency checks. Results are not left in the workspace; closing or changing
context invalidates them, including late asynchronous results. Recapture and
Validate uses the same review. Definition validity is not deployment verification.

Button content is centered; ordinary action boundaries and disabled states are
more distinct, with scoped theme-aware styles. Forms and dialogs have consistent
padding, assignee actions have gaps, pagination controls align vertically, and
the analysis progress spinner is centered. Close icons remain borderless.
Visible captions/help now use task-oriented participant language rather than
development-discussion terminology.

Management classification is independent of observed compliance; see
[Management Classification](../SolutionInfrastructure/docs/Management-Classification.md).
Review legacy definition and asset classifications in **Solution Settings >
Review Management Classification**, then Save Draft. This never repairs site
naming, ownership or security, and does not erase live-analysis findings.

## Resource Commands, Reports and Hosting Layout (.75)

Lists and Libraries uses one compact command bar for capture, recapture, Copy
Structure as New, history, add, duplicate, import/export and Advanced. Copy
Structure as New opens a body-mounted dialog; its picker returns to that dialog,
then the existing destination-name/URL review shows capture warnings before any
draft change. Native resources and records are not copied automatically.

The section's **Advanced** dialog is separate from the full solution JSON editor.
Its read-only JSON has `{ formatVersion: 1, resources: [...] }`, with a
**Select All JSON** command for keyboard copying.
Each entry includes the logical ID, kind, effective title, URL, supported columns
and their defaults/choices/constraints/lookup relationships, plus managed built-in
Title metadata. It excludes datasets/records, pages, security, documents and
deployment/recovery state. Copy/paste is manual; no AI request is sent. Review
names, descriptions and defaults for sensitivity before sharing this structure.
Import/Export explanatory guidance is in Help, not a persistent workspace paragraph.
Operation-specific reviews and warnings remain.

Selected-solution Saved-Definition and Analyze reports show the solution name/ID
once above their results, not in every table/print record. All-solutions reports
retain both columns; CSV retains all attribution in either scope. Analysis
progress places the current solution on a separate bold line. The report command
uses the legacy Fabric BulletedList glyph rather than ReportDocument.

The workspace bounds its one intended content scroller to the viewport and
bounded scrollable hosting ancestors. A positioned, clipped workspace also keeps
absolutely positioned accessible-only captions from inflating the page's scroll
extent. Internal scroll events no longer resize the workspace and trigger host
scroll feedback. Host overflow styles are not changed. Nested-host layouts are
checked locally; actual SharePoint page/theme/zoom acceptance is still required.

## Command Bar, Global Settings and Dialog Accessibility (.74, Updated in .75)

The compact top command bar contains the environment, Settings and Help icons,
solution search/selection, Refresh, New Solution, Solutions Report and Import/Export.
Search filters the solution names without discarding the active selection.
The bar stays above an internally scrolling workspace. Its height follows the
available viewport; it does not fix a toolbar over SharePoint's page chrome or
take over the host page's scrolling. Commands wrap in narrow sections.
Site-theme colors remain opt-in; the default bar uses a readable blue palette.

The header no longer displays the central-storage URL. **Global Settings** shows
it instead. The existing web part URL property is now labeled **Central Storage
Web URL**; its stored property name and behavior are unchanged. Blank continues
to use the hosting web, not an automatically discovered site collection root.
Changing this property selects different central storage; it never moves data.

### Shared Targets, Separate Solution State

The existing private Definitions library now supports a registry-wide
`shared-deployment-targets.json` catalog. It contains verified destination
site/web identities, labels and explicit environments only. It is shared by
solutions using the same storage web, prefix and Definitions library, not by
unrelated registries. No extra library, credentials or automatic destination
permission grants are introduced.

1. Open **Global Settings** beside the environment. Review a new shared target's
   label, same-origin native URL and explicit Dev/Test/Production designation,
   then choose **Confirm Add to Catalog** once after review.
   No typed phrase is required for this catalog-only, non-destructive addition.
   Catalog creation does not register a solution or write native coordination.
2. Existing solution targets remain intact. Publish their identity to the shared
   catalog through its explicit review; no automatic migration, deletion,
   environment reclassification or conflict merging occurs.
3. In **Solution Settings > Deployment Targets**, choose a shared target and review assigning it. Its URL
   and environment are reused, but the solution/destination registration review,
   paused-operator acknowledgment and explicit registration action remain
   mandatory, without typing a phrase. A legacy solution must first enable its original central
   web, with its previously confirmed environment, preserving existing bindings,
   staged captures and interrupted runs.
4. Use **Selected Destination** in the solution's Deployment Targets for an already assigned destination. Acquire
   for lists/libraries and pages, comparisons and deployments use that selected
   context. Existing first/default targets are not changed. Before registration,
   a new solution retains the central web as its original default context;
   no environment is guessed and design editing remains available.
5. Compare/Apply offers the solution's enabled targets for multi-selection.
   Enabling a shared target is a separate explicit prerequisite: read-only
   Compare does not secretly register destinations. Bindings, captures, page
   paths, group mappings, locks and recovery journals remain solution/target
   specific and are never copied into the shared catalog or activated by import.

Catalog reads do not create storage. Writes require central permissions, reviewed
native destination permissions/identity, explicit confirmation and stable ETags.
Conflicting identities, environments and stale reviews block changes. The UI
does not edit/remove/reclassify shared targets; use a separately reviewed design
for those operations. Missing native permissions or environment confirmation
must be resolved before enabling/deploying, not bypassed by selecting a default.

### Visible Close Icons and Reachable Report Columns

Every Solution Manager dialog includes the shared, borderless top-right **Close
Dialog** X icon. Inline SVG intentionally avoids dependence on the site's Fabric
font. Accessible labels, focus outlines and Escape handling remain. Closing a
busy operation's progress presentation does not cancel requests, release locks
or re-enable commands; a status banner provides **Show Progress** until completion.
Transactional Settings actions retain their close guard while in flight.

Saved-definition and Analyze reports now use one bounded, keyboard-focusable
two-axis report scroller. The horizontal scrollbar stays inside the visible
dialog, rather than at the bottom of a tall nested table. CSV and isolated
printing still retain every record. UI captions use spaced Title Case; explanatory
prose, native names and user-authored data are not mechanically recased.

Local regression/build/package and mock-browser validation are not deployment.
Real SharePoint permissions, shared-registry upgrade, Acquire against each
selected destination, theme contrast and host-page sizing still require test-farm
acceptance by an authorized operator.

## Dialogs, Audience Sharing and Selected-Target Operations (.73)

Saved-definition reports and live Analyze results open in body-mounted dialogs,
outside SharePoint section-zone sizing. Analyze immediately displays an activity
dialog with real reader stages and elapsed time, not invented percentages. Closing
the activity dialog dismisses that read request's results; it does not cancel REST
requests already in flight. Reports retain completeness/evidence warnings and CSV.
**Print report** is inside each report dialog and prints every record through an
isolated print document, not only visible table rows or surrounding page controls.

**Submit an Issue or Request** opens the existing editor in a dialog in both modes.
Reporter mode provides solution selection, own issues/requests (including current
status and closed items), and a **Solution Documents** tab. This own-item view is
not a change to native tracker confidentiality: existing SharePoint grants still
govern native/API access. Developer Issues no longer repeats the document list;
use Documents for management.

Target registration, destination selection and upgrade reviews now live under
**Global Settings** as described above. On Compare/Apply, check
one or more registered targets, **Compare selected targets**, inspect every plan,
warnings, security mapping/review and exact `solution name @ destination URL`
confirmation. **Apply reviewed selected targets** executes sequentially and stops
on the first failed, incomplete or changed target. Earlier successful changes are
not rolled back; later targets remain not applied. Each operation retains the
existing destination-bound reviews and central solution lock. Recompare before
retrying; resolve blocked column operations through the existing single-target
review flow. Data/page deployments remain separate.

**Use SharePoint site theme** is optional in web part properties and off by default.
Theme tokens are scoped to this component and its body-mounted dialog surfaces;
turning the option off retains existing styling. Error/warning semantics remain
distinct. Test the actual site's light/dark palette and classic/modern hosting
before enabling in production. Close controls use a larger inline SVG X icon
without a visible button border; focus outlines and accessible names remain.
Document-row actions share aligned widths; primary toolbar buttons share sizing.

### Documents in one library, with reviewed reporter access

Keep documents in the existing `<prefix>Documents` library. No extra reporter
library or copies are created. **Edit Document Properties** changes category and
description without reuploading, using the same category dropdown as uploads.
Imported/custom categories remain selectable until explicitly changed. Save
metadata edits first; they do not silently change a shared revision.

The editor exposes **Desired Participant Visibility**: private or read-only
participant sharing. **Check Current Visibility** reads the native publication;
failed checks remain **Not checked**, never a claim that the file is private.
**Review Visibility Change** prepares the selected share/withdraw action and its
audience for explicit confirmation. Sharing requires a published snapshot containing
the document; withdrawal does not require publishing another snapshot.

**Sharing Setup and Audience (Administration)** retains the separate setup/audience
reviews, with an entry point to web part properties for configuring Manager and
Issue Storage Access. Read-only reviews are not configuration forms or permission
changes. Storage checks resolve verified encoded internal names and native REST
property mappings, as document uploads do; ambiguous mappings, unknown sharing
scopes and unsafe storage remain blockers with recovery guidance.

The same explicit sharing reviews are available on the Documents tab:

1. Use the reviewed Manager Storage Access initialization/repair in web part
   properties for the `ReporterPublication` metadata field. Review sharing setup
   to verify the existing private library; that review does not create fields
   or open the library.
2. Review the common native audience of the three tracker lists. Retain Manager
   access; grant reporter Read only on explicitly shared file items.
3. Save/publish the desired snapshot, load its documents, review the exact
   revision/category/size/SHA256 and proposed audience, and confirm sharing.
   The same immutable content file is used. New uploads and later draft category
   edits do not change the explicitly shared snapshot revision.
4. Review withdrawal to remove reporter access without deleting the document.
   Manager storage-access reviews preserve/reconcile recognized sharing scopes;
   unknown or interrupted sharing metadata blocks unsafe permission repair.

Native historical file bytes must also match the approved revision. Unavailable,
different or unstable history blocks sharing; history is never deleted. Native
edits while a file is already shared can expose changed content before the next
service check: this client is not a server-side write policy. Withdraw sharing
before native edits, or enforce appropriate server-side write restrictions.
Downloaded copies cannot be revoked. Existing legacy reporter-library copies are
not migrated, deleted or revoked automatically: explicitly review their access.
Uncertain ACL/metadata changes require native administrator inspection, not blind
retry. Farm-level read-only access, direct-URL/API isolation, upgrade, print and
multi-target acceptance remain required; local build/tests do not deploy anything.

## UI navigation and dialog corrections (.72)

**Solution(s) Report** appears before Import/Export, with Help last at the right
of the wrapping toolbar. Registry reports retain the saved solution selection:
switch **Report scope** to **Selected solution** to report on it, or use **Back to
selected solution**. Loading another saved solution also leaves the report view.
CSV and print remain disabled until a report has actually been generated.

Version Preview opens its inventory/differences in a scrollable dialog instead of
appending it beneath the entire history. The last selected version stays highlighted
after closing. Restore still opens a separate confirmation and saves a draft only.
Dialogs have a persistent top-right X using the same cancel action as their footer;
closing does not save. Existing busy-operation protections remain in effect.

Command text/icon layout and portaled dialog typography are consistent; Help's
section buttons use aligned full-width rows, including wrapped labels. These
corrections do not replace the deferred real SharePoint wide-zone acceptance.

## Isolated deployment targets, issue initialization and current-state migration (.71/.72)

Definitions, documents, issues, target records and run journals remain in the
configured central Manager web. A saved solution can register multiple existing
destination webs on the **same browser origin**, using the signed-in operator's
permissions on both central storage and each destination. This does not provision
site collections or grant destination access.

1. Save/discard edits and confirm the existing storage **Environment Type** first.
   Under **Global Settings**, add or reuse the central web in the shared catalog,
   then open **Solution Settings > Deployment Targets** to review assigning it.
   Review native site/web IDs
   and the preserved legacy bindings, staged captures and interrupted lock.
2. Enter a friendly label and the confirmed environment, select **Review Target
   Registration**, pause other operators, acknowledge the displayed coordination
   storage. No typed phrase is required for target registration.
   Select **Register Reviewed Target**. Upgrade preserves existing ownership,
   registrations, history and incomplete work; it does not release a retained lock.
3. Add or select another shared catalog target and review enabling it for the
   solution. Review its native identity and Dev/Test/Production designation. New targets
   start with independent bindings, captures and group mappings. Registration
   itself does not copy content or deploy infrastructure.
4. Use **Use This Target** in Settings before Acquire or Compare/Apply. Target changes require
   saved/discarded edits and invalidate infrastructure/data/page/security reviews
   and confirmations. The service and run/lease identities remain target-bound.
5. Publish the shared design snapshot, inspect the displayed destination, and
   compare/apply infrastructure there. Data and draft-page deployment remain
   separately reviewed commands, not automatic side effects of infrastructure Apply.
   Production sample-data approval is still separate.

Target records are stored centrally in `targets-<solutionId>.json`. Each
destination also uses the hidden **SPSManagerCoordination** list for native
identity/environment and resource/page ownership coordination across registries.
Registration reviews this minimum storage; it does not initialize another full
Manager. The coordinator inherits destination-web permissions: hidden does not
mean private, and registration does not change its ACL or create permission levels.
All registries using that destination must agree on its confirmed environment.

A central solution-level lock serializes deployment across its targets. Recover
an interrupted operation only while its owning destination is selected, after
stopping other sessions and reviewing uncertain native writes. Lock release is
not rollback and does not erase reservations. Complete pending column operations
and explicitly Save Draft before publishing their retained logical changes.

There is no unreviewed broadcast Apply, cross-origin destination, target edit/removal or
environment reclassification workflow. Inventory remains current-destination
oriented; additional targets block solution-wide Managed certification rather
than being silently treated as verified. Package/build validation does not replace
multi-site REST and permissions acceptance on the target SharePoint SE farm.

The Issues panel now initializes when Manager finishes loading its tab or
synchronizing the catalog. Previously it could mount while the parent operation
disabled it and remain uninitialized until its own Refresh was pressed. The same
dialog editor remains available in normal Manager and reporter-only modes; native
Add Items permission and a synchronized solution catalog are still required.
Issue/comment reads explicitly select their expanded Author/AssignedTo fields,
including item reloads and edit/comment verification, avoiding native query errors
that otherwise prevent the inline editor from loading after catalog synchronization.

Tracker setup also accepts the standard native Read mask, including native Open
and self-service-site permission bits. SPFx 1.5.1 incorrectly aliases its Open
constant to View Pages; that alias must not cause normal Read to be rejected.
Delete, approve, schema/page customization, permission administration and other
elevated grants are still rejected for reporter roles. Setup/access reviews remain
mandatory; no existing permissions are automatically broadened.

The current-state migration workflow adds a versioned, hashed manifest for live
rows, attachments, library files, source ACLs and group-membership observations.
It rechecks source identities, schemas, rows, file ETags and security after reading,
and blocks unsupported fields, unresolved dependencies, unique-child permissions,
missing contents, source drift and size limits rather than silently truncating.
The existing 108 MB archive / 100 MB combined binary / 20 MB per-file budgets remain.
**Documents > Current-state migration** is separate from ordinary definition ZIP
export. Capture/preflight generates the complete supported inventory, refreshed page
snapshots/assets, per-file hashes/sizes and security observations. Review sensitivity
and limitations before downloading. Optionally select all central tracker
issues/comments/evidence; unselected issues are outside that selection. Source
rows, file ETags, schemas, identities and ACL/membership observations are rechecked
before a complete ZIP can be emitted. No rows/files are silently truncated.

Import validates and stages the **exact ZIP bytes**, SHA256 and manifest in the
private central Definitions library, then saves a draft. It never writes destination
content automatically. Legacy definition packages retain their original behavior.
Refresh staged migrations after a reload; archive selection is by exact SHA256.
Archives and journals remain central, not in the destination's libraries or browser
storage. Offline archives may originate from another host/SharePoint instance.
Their source URLs are provenance and inputs to reviewed relocation mappings, not
network endpoints fetched during restore. The same-origin restriction applies to
the **active destination relative to the Manager browser**, not to archived source
provenance.

Restoration requires a registered same-origin target, the exact staged definition
published as a snapshot, and **empty owned destination lists/libraries**:

1. Select the destination; compare/apply infrastructure with cleanup disabled.
2. Deploy/verify the freshly captured pages/assets using the existing separately
   reviewed Pages operation. A compatible modern SitePages library, minor versions
   and installed controls remain prerequisites; migration does not create SitePages.
3. Inspect the staged inventory and explicitly map every source user/site group to
   an existing verified destination principal ID. Resolve the identities; no
   `ensureuser`, source-identity grant or automatic ACL copy is performed.
4. Review memberships separately. The explicit membership action only adds listed
   mapped users to mapped site groups; groups with additional members block strict
   restoration. No members are removed. A failed membership write retains its
   journal/lock; inspect actual membership before explicit lock recovery/review.
5. Apply destination ACLs through the existing separately reviewed Security/Apply
   workflow or administrator process. Migration verifies exact mapped permission
   masks and inheritance for every exported resource/page; mismatches block content
   restore. It does not silently alter live ACLs.
6. Review content restore: immutable target/storage identity, exact archive/manifest,
   published definition, container/schema fingerprints, principal mappings and
   source-to-destination resource/page URL mappings. Explicitly approve the visible,
   unique indexed Text field `SIMMigrationKey`, its deterministic GUID and ownership
   description in every destination container. Type the displayed
   `solution name @ destination URL` before execution.
7. Restore copies list rows, attachment bytes, ordered library folders/files and
   supported writable metadata. Lookups use verified new row IDs; user values use
   reviewed destination IDs. Native source IDs are never copied. Managed file/page
   URL field paths are relocated through reviewed mappings.

Every native write is preceded by a durable operation checkpoint under the existing
private solution/target lock. Reopen Documents, refresh/select the archive, and
**Load retained review** to resume after a reload. Verified completed/uncertain rows
are reconciled using exact markers, metadata and file hashes before advancing.
An uncertain create without a verifiable marker is **blocked**, never blindly
retried, adopted or overwritten. In particular, interrupted file/folder creation
before its marker write needs operator investigation; no automatic deletion/repair
is provided. Do not release a content migration lock to replay a new import.

Completion rechecks row/attachment counts, supported values, binary hashes,
pages/assets and mapped security. Original ZIPs and recovery journals remain
available. Local mock tests/builds do not certify SharePoint REST behavior or live
deployment.

Strict supported limits also block cyclic lookup dependencies, unique child ACLs,
multi-value lookup/user fields, unsupported principal types, custom content-type
selection, required checkout, moderation/publishing, and missing/incompatible native
metadata. Embedded source-local text/HTML references, unmapped local URL fields and
native-ID URL queries/fragments require a separately supported relocation design;
they are not silently left pointing at the source. Full native version history,
audit identities, recycle bins, workflows, external services and automatic SPFx
installation remain excluded. Unsupported required content prevents strict complete
capture/restoration. Partial ZIPs may be inspected by the archive reader but cannot
enter this strict restore workflow. Do not treat an ordinary definition package as
a complete live-site backup.

## Inventory, legacy analysis, history review and help (.70)

The top toolbar offers **All solutions in current registry**; saved solutions also
have an **Inventory / Analyze** tab. Generate a saved-definition report or explicitly
request **Analyze with current live evidence**. Reports include original names/URLs,
resource/page associations, documents, datasets, security definitions, observed
registrations and developer punch-list findings. Download CSV or use the print-friendly
view. This inventories the configured registry, not every solution in the tenant.
Save/discard edits before requesting a report. Failed/inaccessible sections remain
visible as incomplete or not verified, never a successful zero count.

Acquired lists/libraries retain their existing names/URLs, and pages remain in place.
Analyze is read-only: it does not register resources, rename lists, move pages or
change permissions. **Managed** means the inspected current-web solution conforms
to the checked naming, page-folder, exclusive-registration, known-dependency and
group-security rules. **Unmanaged** includes nonconforming and not-yet-verified
solutions, even when registered for management. Read the finding details: custom
control code, free-text prerequisites and unique-child ACL exceptions can prevent
verification. Results expire and must be refreshed after native edits; they are
not continuous monitoring or an authorization to remediate findings.

**Design History** now identifies the selected version, shows its inventory and
differences, and explicitly reports when there are no differences. Preview is
read-only. **Restore selected version as draft** requires a separate confirmation,
rechecks the source and draft state, and saves only a new design draft revision.
It does not restore deployed data, files, pages or permissions. Publish and review
deployment separately.

Manager mode reuses the issue editor dialog. It does not require reporter-only mode.
If creation is unavailable, the panel distinguishes a missing synchronized solution
catalog from missing native Add Items rights on the separate Issues list. Use the
Manager Issues tab's catalog synchronization action or have an administrator review
tracker access, respectively; changing UI mode does not grant permissions.

### Explicitly published reporter documents

Version .73 replaces the earlier separate-library publication design with reviewed
item-level sharing in the existing Documents library; see the current workflow
above. Existing legacy copies retain their permissions until explicitly reviewed
by an administrator. They are never silently migrated or deleted.

**Help** opens role-specific, searchable task guidance with accessible workflow
illustrations (not customer screenshots). Manager help covers design/deployment,
capture, data/pages/security, export limits, history and recovery; reporter help
covers issue/request entry, supporting files and shared documents.

The package command is now labeled **Export Solution Package** rather than implying
a full migration backup. Its existing definition/dataset/reference-file scope is
unchanged. **Central storage with multiple deployment site collections and complete
live-content migration are not implemented in .70.** Compare/Apply still uses the
configured single web. Do not treat reports or classification as enabling those
pending architecture changes.

## Starter security and usability (.69)

New solutions start with editable Owners (Full Control), Members (Contribute) and
Readers (Read) group definitions in a default lockdown profile. They are draft
definitions only: native groups and permissions still require destination review
and approved Apply. Group names follow solution abbreviation naming; memberships
remain environment-local. Existing and imported solutions are not seeded or changed.

**Permission application** replaces the ambiguous **Mode** label; the help separates
lockdown/additive behavior from each grant's read/contribute permissions. Disabled
**Add Grant** controls explain whether groups must be defined first or all groups
already have grants. Internal logical group IDs are hidden, and profile controls
have clearer spacing. **Issues and Requests** uses the legacy **Comment** icon.

## Clearer capture notices (.68)

Capture/register and recapture show a plain-language explanation that existing items,
permissions and SharePoint-managed system columns are left unchanged. The system-column
names and detailed capture limitations are available under **Technical details (optional)**,
collapsed by default. Actual unsupported-column/view warnings and dependency blockers
remain visible for review; capture behavior and supported schema are unchanged.

## Capture, recapture and clear comparison status (.67)

**Lists and Libraries** now separates three workflows:

- **Capture & Register Existing**: browse and select existing ordinary lists/libraries
  together, including related lookup targets. Review the supported schema and
  accept it into the draft without copying containers or records.
- **Recapture From Site**: select a managed resource (or one with a pending capture)
  to pull externally changed structure into its existing draft resource. Logical
  resource, column and view IDs are retained by native identity, then exact
  internal-name/view-title matches for reviewed native replacements.
- **Copy Structure as New**: read supported structure and review an explicit new
  name/URL in the copy dialog. The source list/library is not registered or changed.

Capture/review/accept perform no native schema or permission writes. **Save Draft**
persists accepted definitions and environment-local pending registrations separately.
Publish the snapshot, then **Compare Published Snapshot with Site** stages the
registration rows. **Apply Approved Plan** verifies their current native identities,
ownership and supported mappings before recording claims/bindings under the parent
Apply lock. Pending registrations survive reload but are excluded from JSON/ZIP
solution definitions/packages; destination registrations are reviewed independently.
Clear a pending registration explicitly if abandoning it, then save that change.

Existing display names and URLs are preserved for in-place captures. **Preserve
Existing Display Name** uses an optional portable `titleOverride`; turning it off
returns to solution abbreviation naming. Copies use their new solution-based name.
Native records, ACLs, content types, formatting and unsupported settings are not
captured. Omissions are visible; an unsupported live column/view cannot silently
erase an existing managed definition. Dataset/lookup and registered page-view
dependency failures block acceptance. Arbitrary page-control column settings are
not rewritten; removed-column warnings require their separate review.

The busy overlay names the initiating operation, current phase/list/view or active
child Apply step, completed/total work where known, and elapsed seconds. Compare
and preflight report progress before a run journal exists; no percentage or
completion is fabricated.

A successful comparison with no infrastructure operations, blockers, queued
resolutions or security work prominently reports **Managed lists and libraries are
in sync. Nothing to apply.** Empty operation tables, destructive cautions and Apply
authorization inputs are omitted. Scope/retention notes remain available in a
collapsed disclosure. This describes the compared managed structure, not continuous
monitoring, data/page deployment or proof of matching unreviewed permissions.

## Apply journal drift correction (.66)

Compare, column replacement/recreation reviews and between-step inventory checks
exclude item counts only for this Manager's configured storage containers whose
ownership marker and list/library template match. Creating parent/child run rows
and report files therefore cannot invalidate the approved infrastructure plan.
Inventory still returns the actual counts; solution list/library counts, native
schema, storage identity and permission checks remain enforced.

For a .65 run that failed with **The reviewed site changed while acquiring the
Apply lock**, inspect Run History first. If all operations were skipped and no
child journals were started, no column operation needs resuming. After all other
sessions have stopped, explicitly **Release Interrupted Lock**, reload the updated
web part, compare again and restage the resolutions. Runs with started children
still require inspection and the existing explicit column recovery/resume process.

## Supporting documents and images (.64)

Reporters can stage supporting files while submitting an issue, and add more when
editing their own issues. Operators can manage any issue's files; authorized tracker
readers can download them. Files use **native issue-list attachments**, not private
solution Documents storage, and inherit the issue permissions. Initialize / Repair
Issue Storage explicitly enables attachments on Issues; upgrading alone does not
change farm storage. The Manager and reporter-page instances share the same target
web and tracker prefix.

Supported files: DOCX, XLSX, PPTX, PDF, TXT, PNG, JPG/JPEG. Limits are **20 MB per
file, 20 files / 100 MB per issue**, subject to stricter farm settings. Unsafe names,
scripts, executable and macro-enabled formats are rejected. Downloads use
octet-stream rather than inline active-content rendering. These checks are not
malware scanning; farm security policies still apply.

Save Issue creates/updates the issue before uploading staged files. If an upload
fails, the UI identifies the already-saved item, retains remaining files and retries
against that same issue. A lost upload response is verified against matching bytes
before being skipped; an occupied filename is never overwritten. If creation cannot
be verified, Save is disabled: refresh and locate the saved issue before another
submission. Closing the editor discards staged files, not saved records/files.
Removal requires explicit filename review and fresh item/file ETags.
**Native attachment binaries have no independent version history**; item versioning
does not provide binary restoration.

Supporting-file inclusion is preselected for issue ZIP exports. Review the filename/
size manifest before exporting, or explicitly exclude files. The exporter verifies
file freshness and hashes, and the strict ZIP associates every binary with its issue
and manifest. Documents plus evidence share a **100 MB total binary budget**, with
at most **500 supporting files** and an unchanged 108 MB package limit.

Import remains a separate reviewed Operations action. Each incoming filename has
Add, Keep destination / skip incoming, or Rename choices; collisions require an
explicit decision and destination files omitted from replacement are preserved.
Reviewed issue/file choices and hashes are bound to the durable import journal.
Binaries are not embedded in JSON journals. After navigation or archive recovery,
load the original ZIP in Operations to supply its verified files; resumption requires
the exact journaled issue metadata and hashes. Missing/mismatched bytes block writes,
unless that incoming file was explicitly skipped. Source authors remain provenance,
not destination identities or permission grants.

Target-farm native attachment CRUD, ETag handling and stricter farm limits require
on-premises acceptance; local tests/builds do not certify deployment.

## Solution operations and issue reporters (.63)

The **Issues and Requests** tab manages Bugs, Enhancements, Risks and lightweight
Tasks independently of infrastructure drafts. Status/assignment edits and comments
do not require Publish Snapshot. Closed issues remain available; deployment never
automatically closes them. Fixed-in is a declaration, not deployment evidence.
There are no projects, sprints, boards, scheduling or resource management.

An administrator must explicitly review **Issue Storage Access (Separate
Permissions)** in web part properties. Upgrading does not initialize or grant access
automatically:

1. Review and initialize/repair `<prefix>IssueSolutions`, `<prefix>Issues` and
   `<prefix>IssueComments`. All are separate versioned lists. Newly created lists
   are secured immediately for the applying administrator; repair preserves existing
   grants and reviews schema/relationship identity.
2. Review/apply separately selected reporter principals. Configured Manager operator
   principals receive Full Control on these tracker lists, independently of their
   private-storage grants. The applying administrator retains Full Control.
3. Reporters receive Read on the small public catalog; Read/Add/Edit on Issues with
   native own-item editing (`WriteSecurity=2`); and Read/Add only on Comments.
   The custom roles exclude Delete Items, Manage Lists and Manage Permissions.
   Site administrators retain access, and membership in other groups can increase
   effective permissions. SharePoint has no per-column permissions: own-item
   editing includes all editable issue fields.
4. Synchronize each saved solution from its Issues tab, including existing snapshot
   references. Repeat synchronization after publishing new snapshots or changing
   related identities. The public catalog exposes names and list/library/page/
   component identities, not definitions, documents, business data or run journals.
5. Place another instance on a separately reviewed reporter page and enable
   **Reporter-only mode**. This mode bootstraps only tracker storage, not private
   Manager items or journals. Its page grant review is independent; the private
   Manager instance never supplies its hosting page for reporter grants.

Native views include All Open, My Reported, Assigned to Me, Bugs, Enhancements,
Risks, Tasks and Closed History. Native New Item forms are supported. Views are
filters, not security boundaries: authorized tracker readers see all issues.
Native item GUIDs identify form-created records, and optional portable identities
preserve imported issue/comment identity without reusing source numeric IDs.
The web-part editor checks native ETags and current authors before editing; native
version history remains accessible through the native tracker.

**Snapshot Release Label** and **Snapshot Release Notes** are optional draft fields
captured in immutable snapshots. Existing design Notes are unchanged.
**Operations Overview** shows point-in-time issue counts, snapshots/notes, actual
Infrastructure/Data/Pages deployment journals, retained locks and the last local
inspection. Missing/unconfigured information is explicitly Unknown / Not checked.
Imported source history and metadata-archive runs are never destination deployment
proof; outcomes of Infrastructure, Data and Pages remain distinct.

ZIP export optionally includes strict versioned `operations.json`. Available tracker
issues, including closed issues and their comments, are preselected; sensitivity
review is required. Issues can explicitly be excluded or restricted to open records.
Source deployment summaries and a fresh managed-schema observation are separately
reviewed options. JSON definition-only exports do not include operations metadata.
The STORE-only ZIP path/header/count/size/CRC protections remain enforced; operations
metadata is bounded at 2 MB and issue payloads at 1 MB / 2,000 issues.

Package import archives reviewed operations metadata independently of the draft;
it does not immediately mutate tracker issues. In Operations, initialize/secure the
tracker, synchronize its catalog, then review every conflict as Keep, Create or
Replace. Replace checks destination identity/ETag, preserves native history and
appends missing comments; omitted records are never deletions. Source authors,
assignees and timestamps remain provenance; destination assignments are cleared.
Imports journal payloads/resolutions before writes and retain a run lock on failure.
Inspect/recover the lock and select the exact recorded import in Operations to resume;
lost issue/comment responses are verified by identity/content before retrying.

Drift inspection compares supported managed list/library settings, fields, choices
and views by logical identity, excluding physical GUID noise. It excludes item data,
permissions, unmanaged columns, page canvas and unsupported settings. Imported
observations show their reported source/environment/time and coverage; they are not
live source inspections. Use the existing Compare / Apply workflow for reviewed
configuration changes, rather than treating a drift report as write authorization.

Tracker roles, own-item security, native forms/views, issue import recovery and
environment observations still require acceptance on the target SharePoint SE farm.
Local tests/build/package inspection do not certify farm deployment.

## Availability and limits

Implemented: solution/resource designers, supported-schema capture, JSON uploads,
portable reference/sample datasets, JSON exports, associated solution documents and complete ZIP packages,
published release snapshots, design version comparison
and restore, ownership-aware change planning, explicit adoption, safe create/update,
opt-in destructive cleanup, execution reports, interrupted-run recovery and
post-apply comparison. Saving a draft never provisions infrastructure.

**Data deployment and modern page portability require target-farm acceptance before production use.**
Registration captures content canvas/layout, web-part properties, portable metadata,
an archive of source item metadata, and supported local assets. The SharePoint Title
Area and explicitly marked extension descriptors are excluded from captured markup,
including the markup copies in that archive. Destination
control discovery and dependency checks gate a separate, explicitly authorized
draft-page deployment after infrastructure apply. Snapshots are never rendered
as HTML in the manager. Classic pages and unsupported references/settings are
blocked rather than silently converted. Package/build checks do not certify
the REST page adapter or component rendering on a SharePoint SE farm.

This is not a general SharePoint migration product. The separately reviewed current-state
migration above supports bounded current rows, files/folders and explicit identity mapping;
ordinary definition packages do not. Item/file version histories, automatic source
permission grants, automatic user creation, content types, site columns,
workflows, taxonomy, calculated fields, validation formulas, append-only
settings, custom templates and specialized field settings are not provisioned.
Supported-schema capture lists omissions rather than claiming exact replication.
Existing unsupported settings are not intentionally rewritten.

## Setup

1. Deploy the freshly validated package through an authorized App Catalog process.
2. Add **SPS Solution Manager** to a page. The visible name has changed; existing
   component/solution/feature IDs, aliases, storage and package filename are retained.
   The property-pane heading also uses this name for existing instances saved under
   the former **SPS Solution Infrastructure** name.
3. Configure the target web (blank uses the current web), manager prefix and
   **Definitions Library**. Leave the library field blank to use the manager prefix
   plus `Definitions` (for example, `SIMDefinitions`); the field shows this default
   as placeholder text. The library stores versioned JSON designs and published
   snapshots. An explicit name overrides that default and selects different storage:
   it does not rename or move an existing library. Target web URLs must be on the current browser origin.
   For another farm/origin, export JSON or a complete ZIP and import it from a manager on that farm.
4. Open the web part properties and expand **Manager Storage Access**. Select the
   allowed users/groups, then use **Initialize / Repair Manager**, review the
   affected storage and grants, acknowledge replacement of existing permissions,
   and confirm initialization. The administrator needs Manage Lists and Manage
   Permissions on the target web and Manage Permissions on existing storage and
   any uniquely secured descendants. Initialization creates only manager storage.
   Setup and incomplete-creation repair are property-pane actions, not normal toolbar
   buttons. The page links to properties while storage is missing. Storage settings
   and setup actions are disabled during operations, unsaved edits or execution locks.
   Save or discard edits before changing the target or storage configuration.
5. Before deploying data, select **Environment Type** (Dev, Test or Production)
   and use **Confirm Site Environment**. Existing web parts default to unconfigured:
   lists/pages remain usable, but data deployment is blocked. Confirmation writes
   a non-overwritten shared environment record. All instances sharing storage must
   agree; the UI cannot reclassify confirmed storage. Use a separate destination
   site collection for each environment, with the same solution names/relative paths.
   Changing web part environment configuration recreates the Manager and invalidates
   previous reviews. Environment filtering is not an authorization or confidentiality boundary.

Permission preflight accepts direct `Low`/`High` masks and OData responses wrapping
them inside `EffectiveBasePermissions`, including numeric and decimal-string
values. It uses the SPFx permission helper without bypassing checks for site
administrators. Invalid/missing masks produce an **Unable to read effective
permissions** error, not a misleading missing-rights error. Diagnostics identify
the target web and Manage Lists result. If a valid mask genuinely lacks the
permission, confirm the configured target web and the browser's signed-in account.

Default storage is `SIMSolutions`, `SIMDefinitions`, `SIMRuns` and the versioned
`SIMDocuments` library. Existing managers continue working without the new library;
run **Initialize / repair manager** to enable documents. The definitions-library
name cannot also be the dedicated Documents-library name. These containers
have ownership markers and required columns; unrelated existing names are rejected.
Initialization can finish partially created storage without adopting unrelated lists.
Each resource has its own versioned JSON draft projection, with SolutionId,
ResourceId and ResourceType metadata. Publishing also writes non-overwritten
resource release files. The complete solution draft/release JSON is authoritative:
execution never assembles a solution from independently changing resource drafts.
Use **one manager storage configuration per target web**. Multiple web parts may
share it; separate registries/libraries do not coordinate ownership with one another.
Do not rename the storage containers or edit their internal registry/claim files.

To repair an interrupted initial solution creation, select the saved solution that
fails to load, then use **Repair selected incomplete solution creation** under
**Manager setup**. This action is unavailable for successfully loaded solutions.

The definitions library must retain file version history and permit ordinary file
updates (no required checkout). Existing library checkout, approval, retention and
security policies must be checked on the target farm. Do not initialize in an
arbitrary pre-existing content library. The library setting points to a dedicated
manager-owned definitions library, not an unrestricted JSON source.

### Manager storage and hosting-page access

Reviewed Initialize / Repair now creates manager-scoped **SIM Managers** and
**SIM Issue Reporters** groups (using the configured prefix), and adds the
initializing person to both. Existing members and additional configured access
principals are preserved. Exact managed identities are reused; unrelated
same-name groups require explicit environment-local mapping and member review.
The applying administrator retains the existing direct Full Control protection.
Managers receive the reviewed storage/page grants, not an automatic site-wide
grant. Infrastructure and permission operations still require their native site
permissions.

The property pane has separate native group-member search/add/remove controls.
Removal requires confirmation. These update native membership, not solution
JSON or permission levels; membership and group owners remain environment-local.
Additional direct access principals remain available under Advanced.
Issue Initialize / Repair also prepares these groups and selects the reporter
and Manager groups automatically, but tracker setup and reporter/operator/page
grants retain their separate review/apply step. Do not treat successful group
creation as completed tracker access configuration. Failed partial setup can be
reviewed again without resetting members or duplicating verified groups.

Initialization/repair explicitly sets `OnQuickLaunch` to `false` on all four
Manager containers, including newly created containers. This excludes the normal
Quick Launch entries; it does not remove administrator-created custom links, hide
storage from authorized users in Site Contents, or provide an authorization boundary.

The property-pane **Manager Storage Access** picker loads site users and SharePoint
groups, and searches directory users/security groups when at least two characters
are entered. Search uses SharePoint REST/people search, not Graph. Results are
bounded to 25 per source; refine the search as needed. Selecting an account resolves
its canonical SharePoint identity. Persisted selections are bound to the target web
and revalidated before review/application; changing the target requires reselection.
Changing picker settings alone never changes permissions.

**Search Results** and **Selected** appear in separate panels with counts. Add/Remove
buttons use short labels; full account names remain in their accessible labels.
Long names are shortened visually, with the full name and login available under
**Details**. Already-selected results show **Added** and cannot be added twice.

**Review Access** previews an existing installation. Initialization has the
same explicit review/confirmation before creation or repair. The policy affects only
the four ownership-marked Manager containers, never a solution's lists/libraries.
Selected principals receive the built-in Edit permission level on storage. The
actual applying administrator is automatically retained with Full Control, verified
before other grants are removed. Empty selections mean that administrator only
(plus SharePoint's site collection administrators). These grants do not confer
web-level rights to provision solution resources.

The review starts with **Proposed Access**: affected storage names and each account's
actual proposed permission level, plus a separate hosting-page proposal when opted in.
Selecting your own applying account shows Full Control explicitly, with an explanation
that it is not downgraded to Edit. **Current Access** is a collapsed reference section;
expand it and individual containers to inspect existing grants. The unique-child reset
count and confirmation remain visible. These presentation changes do not change the ACL policy.

Applying replaces inherited/direct container grants and resets all uniquely secured
items/folders inside storage to inherit the new policy, including stored documents,
definitions and history. Review lists the existing grants and unique-descendant
counts. All containers and affected descendants are checked before changes begin;
identities and reviewed permissions are checked again before applying. Built-in
roles are resolved by role type, not localized names or hard-coded role IDs.
Their permission masks are included in the review snapshot; customized Edit/Read
levels that would grant permission management, or Read levels with editing rights,
are rejected before any ACL changes.
Multiple Manager web parts sharing storage share these ACLs; their property values
are not independent policies or a server-enforced restriction on administrators.

**Restrict This Page** applies the same audience to the
verified hosting page item, with Read for selected principals and Full Control for
the applying administrator. It never changes the Site Pages library or other pages.
This option requires a saved SharePoint page whose hosting web is the storage target
web; for other targets, administrators must secure the page manually. Without this
opt-in, page permissions are unchanged.

Permission changes across containers/page are not transactional. Errors identify the
active scope and verified completed scopes, retain recovery access, and require a
fresh review before retrying; no fallback reopens storage. A failed initialization
may leave partially created empty storage requiring repair. Existing installations
are not silently restricted on upgrade. Site collection administrators retain access.
Validate people search, permission transitions, unique descendants, page access,
administrator recovery and failure/retry behavior on the actual SE farm.

## Manager navigation

The initial toolbar offers a single **Import Solution Package** command for ZIP
packages, without a separate visible file input. Definitions-only JSON import
remains available under **Advanced** after creating or opening a solution.

The manager uses tabs rather than one long designer page:

- **Solution Settings**: name, abbreviation, naming convention, owner, lifecycle,
  description, change notes and prerequisites.
- **Lists and Libraries**: resource, column and view designers, schema capture
  and resource history.
- **Data**: reference/sample dataset design, row editing/import, explicit selected
  record capture, destination-filtered comparison and separately approved deployment.
- **Documents**: upload, open in a new tab, download, replace or unlink supporting
  files; export complete packages from saved drafts or published releases.
- **Pages**: solution-folder page authoring, bulk snapshot capture, per-control list/view
  reference inventory and separately approved draft-page deployment.
- **Compare / Apply**: cleanup choice, explicit comparison and approved execution.
  Opening the tab does not generate a plan or change infrastructure.
- **Design History** and **Run History**: saved revisions and execution reports.
  These require a saved solution; each has a refresh action.
- **Advanced**: reviewed JSON import/export, the JSON editor and ownership repair.

New solutions open **Solution Settings**. The first save and loading a saved
solution open **Lists and Libraries**; later saves keep the current tab.
Save, validate and **Publish Snapshot** remain in the common toolbar. Switching tabs preserves
unsaved designer edits, selected resources and page selections. Restore saves a
new draft revision and never executes infrastructure.

**Publish Snapshot** creates a fixed release of the saved design; it does not
deploy list/library infrastructure, records or page contents and does not publish
SharePoint pages. After successful publication, a body-mounted modal explains
this boundary and offers **Go to Compare / Apply** or **Close**. The first action
only selects the tab: it never compares or applies automatically. Close/Escape
returns focus to the initiating control; navigation focuses the Compare / Apply
tab. The modal traps focus, blocks background controls/scrolling, uses the
configured icon/text button mode and is removed when Manager is disposed.
Publication failure shows the error, not a success notice.

The **Compare / Apply** tab always shows **Compare Published Snapshot with Site**
and **Apply Approved Plan** together. Apply is disabled until a saved, unchanged,
unlocked solution has a current comparison for the selected snapshot/site, at
least one operation, no blockers, the exact typed solution name and the existing
review acknowledgement. A no-change comparison needs no Apply action. Starting
a new comparison clears the old plan and approvals; a failed comparison cannot
leave an earlier plan enabled. Applying invalidates that preview while preserving
the run report, including on failure. The server still rechecks the plan and all
ownership, freshness and cleanup safeguards. Apply changes list/library, column
and view infrastructure only; data and page deployment remain separate.

An empty execution-blocker list displays **No blockers discovered** without error
styling. Every solution-name confirmation displays the exact expected name beside
the input, including package import, data/page deployment, adoption and recovery.
Long names wrap, remain selectable and are never prefilled into the approval input.
Below the infrastructure plan, specific unmet Apply requirements update as the
operator types and acknowledges the review. An additional **Apply Approved Plan**
button sits beside those controls and uses the same eligibility checks as the top
button. A ready plan enables both buttons; a no-change plan needs no execution.

All solution-name authorization checks ignore leading/trailing whitespace on both
the entered and saved name, including Apply, import, data/page deployment,
adoption, ownership reconciliation and lock recovery. Case and internal spacing
must still match. This does not rename or rewrite saved definitions/snapshots.

Apply validates real ownership bindings before acquiring its execution lock, and
checks the projected registry against the 60,000-character storage limit separately.
Temporary all-zero GUIDs used only to estimate future record sizes are not real
ownership claims and must not trigger duplicate detection when creating multiple
lists/libraries. Only actual returned SharePoint GUIDs enter checkpointed bindings.
Genuine duplicate resource/list ownership still blocks execution, naming the
conflicting resource IDs and list/library GUIDs. Inspect the registry and run
history; never delete lists or ownership files merely to bypass this check.

Infrastructure inspection accepts well-formed CDATA in SharePoint field schemas
and view queries. Literal markup inside CDATA is text, not a field dependency.
Comparison treats equivalent CDATA and escaped CAML value text identically.
DTD/entity declarations, processing instructions, incomplete CDATA and malformed
XML still fail closed; no field or view is silently skipped. Inspection errors
identify the list/library and field/view name and ID without including raw XML.
If comparison still fails, report that contextual error rather than deleting
resources or repeatedly applying.

The Environment Type badge is in the top-right of the Manager header, beside
the title and target site. It wraps without overlapping the heading on narrow
screens; unconfigured/unconfirmed environment warnings remain visible.

Draft validation errors include their location instead of just a generic rule:
for example, **Lists and Libraries > List "Requests" > Solution Columns >
Column "Is Active" ("isActive"): Boolean defaults must be 0 or 1.**
The first invalid value still blocks saving without changing the draft or
writing manager storage. Views, lookup references, built-in column overrides,
datasets/rows, registered pages, documents and solution settings identify their
corresponding tab and item as well. A dataset cell error also names its list,
dataset, row and column. Fix the reported issue and save or validate again.

Tabs support Left/Right and Home/End to move focus, then Enter/Space to select.
Tabs use centered flex alignment and fixed-size icon slots so labels remain
aligned even if the host does not supply a glyph. Compare uses CheckMark, both
history tabs use History, and publishing uses Upload rather than newer icon names.
Icons still use the host's built-in Fabric font; no icon initialization or newer
UI dependency is introduced.
The obsolete **Back to designer** button is removed. Export review remains
available alongside solution, resource and report downloads. Execution-lock
recovery remains visible regardless of the selected tab.
Recovery fields stay editable while the solution is locked. The panel names each
unmet requirement (saved solution name, current token or stopped-sessions
acknowledgement) instead of leaving the release button disabled without explanation.
Recovery ignores leading/trailing whitespace in the entered name/token and saved
solution name; case and internal spacing remain significant. Other apply/adoption
confirmations retain their existing exact-match behavior. Loading or refreshing a
solution resets the acknowledgement. Releasing a lock is still an explicit action,
and the server verifies the current token with a conditional registry update;
a changed token or ETag is never bypassed.

Lists/libraries, columns and views have a compact **X** beside each item to remove
that item from the draft. These controls remain icon-only in every button-display
mode, with item-specific tooltips and accessible names. Removing the selected item
clears its editor; removing another item preserves the current selection. Removal
does not immediately delete anything in SharePoint. Live cleanup still requires
publishing, explicit cleanup selection, comparison and authorized application.

The resource toolbar groups history, **Add List/Library**, **Duplicate Selected**, **Import List/Library**
and **Export Selected**. Import opens the native JSON file picker directly; selecting
a file automatically validates and loads it into the draft without a second import
action. Cancelling leaves the draft unchanged. **Export Selected** requires a selected
resource and its own definition-only review immediately below the toolbar. The help
text explains how to enable it and that it exports only settings, columns, views and
default values, not live list items, datasets, supporting documents or pages.
This acknowledgement is independent of the solution-wide review. It applies only
to the reviewed definition in the current solution; changing that definition,
switching the selection or saving requires another review. The selected resource
is validated independently, so incomplete designs in other tabs/resources do not
block exporting a valid definition. No saved draft, published snapshot or provisioned
list/library is required. Neither import nor export provisions infrastructure.
Individual downloads use the undecorated base name, such as **Hiring Cycles.json**,
not the source solution's prefix/suffix or a GUID filename. Filename-unsafe characters
are replaced and long names are shortened for portability. The exported URL also
removes the source solution's configured prefix/suffix when present; custom paths
without that marker remain unchanged. URL stems that would otherwise be empty,
numeric-leading or a protected library name receive a list/library qualifier.

The manual GUID inputs for **Adopt Existing** and **Capture Supported Structure**
also have a compact, accessible **Search** icon in every button-display mode.
The read-only picker filters same-web compatible lists/libraries by name, actual
URL and type, shows registered ownership conflicts, and pages results at 20.
Manager storage, unsupported templates/URLs and built-in containers are excluded.
Selecting fills the verified GUID only; it never captures, adopts or provisions.
For adoption, a differing actual URL requires explicit approval to stage that URL
in the **unbound** resource definition. Save Draft before explicitly adopting;
bound URLs remain immutable. Cancel leaves the definition and bindings unchanged.
The explicit capture/adoption actions retain their compatibility, ownership and
confirmation checks.
The source draft and live infrastructure are not modified. Resource, column and view
IDs, names, descriptions, defaults and lookup references remain unchanged.

On individual import, new and unprovisioned resources receive the destination
solution's suggested URL. For example, **Hiring Cycles.json** imported into a
prefix solution **HR** displays **HR Hiring Cycles** at **Lists/HRHiringCycles**;
a suffix solution displays **Hiring Cycles HR** at **Lists/HiringCyclesHR**.
The imported base name is already undecorated: no guessing/removing acronyms from
real names, descriptions or default values. Existing provisioned resources keep
their immutable destination URLs and cannot change list/library type through
import. IDs still identify replacements; URL/title collisions and unavailable
lookup targets block import without changing the draft. No provenance fields are
added. Whole-solution JSON/ZIP export and import retain their existing naming and
URL behavior for site-to-site replication.

### Copying structures and resolving individual import conflicts

**Duplicate Selected** opens **Create a Copy**. The default name is the base name
plus **Copy**, then **Copy 2**, etc., avoiding existing names and suggested URLs.
Edit the undecorated name and site-relative URL before confirming; the URL follows
name edits until you enter a custom URL. The dialog previews the destination title.
Invalid names/URLs, collisions, missing lookup targets and resource limits leave
the draft unchanged and show a dialog error.

A matching-ID individual import no longer silently replaces a definition. Choose:

- **Update Existing Definition**: replace its draft schema, retaining its logical
  identity, bindings and immutable provisioned URL.
- **Create a Copy**: use the same naming dialog and new identities as duplication.
- **Cancel**: discard the pending import without changing the draft.

A different-ID import with an existing name/URL opens the copy dialog instead;
it never selects an update target by name alone. Copies receive new resource,
column and view IDs, preserve column internal names and CAML, and redirect self
lookups to the new resource. Lookups to other solution resources stay pointed at
those resources. Existing resources' lookups are not redirected to the copy.
Only settings, columns, views and supported built-in metadata are copied; no live
items, datasets, pages, documents, run history or physical bindings are duplicated.
The source and existing SharePoint infrastructure remain unchanged.

The modal traps keyboard focus, supports Escape/Cancel and restores command focus.
Background editing and setup are disabled until it closes. Confirming rechecks the
draft snapshot and lock state; stale or locked changes are rejected. Saving,
publishing, comparing and applying remain separate actions.

## Portable data and destination environments

One **Publish Snapshot** action creates an immutable snapshot of the complete design
and all datasets. There is no environment publishing dropdown or environment-specific
release pointer. Destination **Environment Type**, not the package's origin or solution
lifecycle label, chooses eligible datasets when data is reviewed/deployed.
The same ZIP can move from Dev to Test to Production; existing solution naming
conventions remain unchanged, with no environment prefixes/suffixes added.

1. Define the solution lists/libraries and columns. Give each data-bearing container a Text, Choice or
   Number business-key column with **Enforce Unique Values** and **Indexed** enabled.
   Built-in Title and source SharePoint item IDs are not portable matching keys.
   SharePoint's built-in **ID** is unique only within one list, read-only and
   regenerated on the destination; uniqueness alone does not make it portable.
   A custom column displayed as **ID** remains eligible if its actual solution
   column is Text, Choice or Number with **Enforce Unique Values** enabled.
   Text keys are trimmed/nonempty and compared case-insensitively; numeric keys are
   safe integers. Datasets targeting one list must share a matching key column.
2. Add a dataset on **Data**, choose its list/library, purpose and key. Reference datasets
   start in all three environments. Choosing Sample resets its audience to Dev/Test.
   **All Environments** is a shortcut for the three checkboxes, not a fourth value.
   Including sample data in Production is deliberate and requires another approval
   at deployment. Dataset purpose is descriptive, not an access-control mechanism.
3. Edit rows, import CSV/JSON, or browse a managed list and explicitly select records.
   File upload opens **Review Data Import Mapping** before changing the draft.
   For each supported destination column, choose a source header, **Ignore** or
   **Static Value** or **Expression**. Unambiguous internal/display-name matches are selected
   automatically; unknown/ambiguous headers are never guessed. Unused source
   columns are listed explicitly as ignored. Static values apply to every imported
   row. Expressions work for both file and Existing List imports, using source
   fields such as `"Ranking-" + [FieldNameHere] + "-Test"`. The editor inserts
   source fields at the cursor (including safely quoted unusual header names),
   offers function examples and previews five source records. Supported functions
   are `TRIM`, `UPPER`, `LOWER`, `JOINNONEMPTY`, literal all-occurrence `REPLACE`
   and first-nonblank `COALESCE`. This is a bounded string-expression language,
   not JavaScript or Power Fx: it cannot execute code, read other destination rows
   or access the network. Missing/null source values become empty strings;
   unsupported structured values and invalid formulas block import with the row
   and destination column identified. Only evaluated values are stored, never
   executable formulas. Expression results and static values use the same CSV conversion rules (true/false, numeric values,
   semicolon-separated multichoices, calendar dates/ISO timestamps, URLs, or lookup
   business keys); JSON source values retain native types except normalized date
   text. CSV, JSON and static date values accept month/day/year, day/month/year and
   year-first slash/dash dates, optionally with 12/24-hour times. Automatic date
   order rejects ambiguous values such as `2/3/2027`; choose Month/Day or Day/Month
   in the dialog without rewriting the file. Impossible dates, invalid times and
   nonexistent/repeated local times during timezone clock changes are rejected,
   not rolled into another day. Date-only inputs use midnight. Offsetless values
   default to **Browser Local**, using the importing computer's timezone rules
   for that date, not the SharePoint site's timezone. **UTC** is also available.
   Explicit offsets retain their instant. Preview displays canonical UTC ISO
   timestamps, and the same choices are used for import. Stored portable dataset
   validation remains strict ISO; only incoming file/static date text is converted.
   SharePoint regional settings can display a different date/time if its timezone
   differs from the chosen interpretation. Preview the first five
   mapped rows and resolve validation errors before **Import Mapped Rows**.
   **Resolve Choice Values** lists each unavailable Choice/MultiChoice value,
   its column and the affected imported rows. Choose an existing draft choice,
   explicitly add the incoming value to that draft column, or ignore the value
   for optional, non-key columns. Matching is exact; no case/whitespace guesses
   or automatic choice additions occur. MultiChoice ignores remove only the
   selected unavailable values, retaining valid selections. If none remain,
   the imported cell is omitted, preserving an existing value during merge
   rather than clearing it; new/replacement rows leave that cell unset.
   Resolutions that converge on one MultiChoice value are combined, but duplicate
   incoming selections remain invalid. Required/key values cannot be ignored.
   Import stays disabled until all unknown values are resolved and validation
   succeeds, including key uniqueness, choice limits and native JSON types.
   Proposed choice additions are shown before committing and change the schema
   and rows together in the draft only. **Save Draft → Publish Snapshot →
   Compare / Apply** the column changes before deploying data with new choices.
   Data review verifies the values against the live column's available choices
   and blocks deployment until those choices exist; unreadable choice metadata
   also blocks review rather than guessing.
   Cancel changes neither choices nor rows. Resolutions last only for this upload;
   changing a column mapping/static value clears that column's reviewed resolutions.
   The business key cannot be ignored and must remain unique. Required values,
   supported types, choices and lookup dependencies retain their existing
   validation, including live-site required-field checks at data deployment.
   Ignored/omitted values preserve existing draft cells and row IDs during merge.
   **Replace Draft Rows on File Import** instead replaces only this draft dataset.
   Cancel leaves it untouched. Mapping choices last only for this upload; neither
   preview nor import writes live SharePoint data. The modal blocks background
   editing, traps keyboard focus, restores the initiating control on close and
   rejects import if the reviewed draft or execution state changes.
   Date options, column mappings, unavailable-choice resolutions and the preview
   are independently collapsible. Mappings and required choice review start open;
   preview starts closed. One dialog body scroll preserves full mapping-table height,
   with only horizontal table scrolling when needed, and a visible action footer.
   Validation errors stay outside collapsed sections and collapsing never enables
   an otherwise invalid import. Keyboard focus includes the disclosure summaries.
   Nothing automatically captures production/business data. **Capture Existing List Records**
   opens a bounded comparison dialog identifying the current bound site/list and
   its native item count, completed readable-record count and packaged row count.
   The comparison reads every accessible record in ordered batches, including
   previously deployed records and records later added or edited through apps.
   It groups **New**, **Changed**, **Unchanged** and **Dataset Only** by the portable
   business key. Unchanged and dataset-only groups start collapsed; dataset-only
   rows are retained, never deleted. Native counts can include folders or records
   hidden by item permissions and are not a transactional snapshot. A nonzero
   native count with zero readable records is an explicit binding/permissions
   diagnostic, not an empty-list success. Comparisons are capped at 10,000 readable
   records and never accept a truncated result. Explicitly select up to 50 records
   per capture; their live values are re-read and rejected if changed since review.
   Capture stores only supported solution fields and Title (including explicit
   optional clears),
   never source item IDs, user identities, audit metadata, attachments or history.
   Imported rows merge by key, preserving unmentioned values and row identities.
   **Replace Draft Rows on File Import** changes only packaged draft rows, not live items.
4. Configure each lookup column's **Lookup Dataset**. Row cells contain that
   dataset's business keys, not copied SharePoint IDs. Dependencies must cover all
   dependent environments and include the referenced row. Self/cyclic dataset
   dependencies are blocked; parent datasets deploy first and destination IDs are
   resolved before child writes. Overlapping datasets cannot declare the same
   list/key in the same environment.
   For an import reporting a missing mapping, open **Data**, select the named
   dataset and set **&lt;column&gt; - Lookup Dataset**. If the dropdown is empty,
   create a dataset targeting that column's referenced list and configure its
   matching-key column, then return to select it. Save the draft and retry the
   import with matching keys, not native item IDs; no deployment is required.
5. Follow the ordered readiness checklist: save the draft, publish the latest saved
   snapshot, confirm the destination/environment, compare/apply infrastructure,
   review data, approve actionable writes, then deploy. Review stays disabled while
   the latest draft is unsaved or unpublished; its reason explains the next step.
   Infrastructure verification happens during the read-only review and reports
   unapplied changes rather than requiring a previously cached comparison.
   **Review Published Data (Read Only)** opens a bounded dialog showing the
   environment, snapshot, excluded datasets, conflicts and Create/Update/Skip
   operations with current/packaged values. Create/Update sections start expanded
   when nonempty; unchanged rows start collapsed. The visible X/Close dismisses
   the dialog without deploying; **Show Data Review** reopens the same review.
   Approval is disabled for blockers or zero writes, with explicit guidance when
   all eligible rows are already unchanged. Exact solution-name confirmation is
   required when overwriting nonempty fields; Production sample approval remains
   separate. Draft, snapshot, binding, destination or environment changes invalidate
   the review and its approvals. Review is
   read-only and never seeds data automatically. **Review Published Data (Read Only)**
   makes that distinction explicit. **Deploy Reviewed Data** remains visible but
   disabled until a successful current review, with the missing prerequisite shown.
   A failed re-review clears the earlier review; environment/destination mismatches,
   blockers, name confirmation and Production sample approval still prevent writes.

Example CSV (headers may use unambiguous display names or internal names):

```csv
Code,Title,Active
US,United States,true
CA,Canada,true
```

Equivalent row JSON is an array, for example
`[{"Code":"US","Title":"United States","Active":true}]`.
Dataset-row exports open a dataset-specific confirmation naming the dataset and
row count. No file downloads until its sensitive-content acknowledgement is
checked and **Export Dataset Rows JSON** is confirmed; changes to the draft, selected
dataset or destination invalidate that acknowledgement. Whole-solution export
retains its separate confirmation. Dataset exports use internal
column names and can be reimported into a dataset
with the same columns. Complete JSON/ZIP exports also preserve dataset metadata,
logical column IDs, lookup mappings and audiences.

CSV uses standard quoting (including multiline quoted cells), `true`/`false`
booleans, decimal numbers and semicolon-separated multichoice values. Empty CSV
cells and omitted JSON fields mean **not specified**, preserving destination
values on updates and using server defaults on creates. JSON `null` explicitly
clears optional fields, subject to destination required/type constraints.
Dates require ISO timestamps with a UTC offset. URL values use
`{"url":"https://example.test/help","description":"Help"}` in JSON and a URL in CSV.
URLs are preserved, not silently redirected to another environment.
User/group data is unsupported; missing required destination values block creation.
Limits: 50 datasets, 1,000 rows per dataset, 5,000 packaged rows total, 2 MB per
CSV/JSON row upload, and the existing 5 MB complete-definition limit.

Updates use reviewed item ETags; unique indexed keys prevent duplicate creates.
External edits, schema/ownership drift or changed environment/release require
re-review. Each run journals its environment and operations under the shared
solution lock. Failures retain the lock and mark in-flight writes uncertain;
inspect/recover/re-review rather than assuming rollback. Retry matches business
keys and skips already applied values. Removing packaged rows or entire datasets
**never deletes destination records**. This does not prevent an independently
approved infrastructure cleanup from recycling a whole list or deleting a column.

**Every dataset remains inside the complete release and exported ZIP, including
datasets excluded at the destination.** Review the entire package before transfer;
environment filtering does not conceal sensitive values.

### Document Library Sample Datasets

Library datasets use the same mapping, static values, expressions, choices,
business keys and environment approvals as list datasets. They default to
**Sample**, **Dev** and **Test**. Import rows rather than adding an empty library
row: each document needs an explicit relative destination path and file mode.

```csv
Code,Title,FilePath,FileMode,SourceFile
WORD,Sample Document,Examples/Welcome.doc,Generate,
SHEET,Sample Workbook,Examples/Budget.xls,Generate,
PDF,Sample PDF,Examples/Guide.pdf,Generate,
FILE,Provided Document,Examples/Original.docx,Upload,Provided/Original.docx
META,Existing Document,Existing/Native.doc,Metadata,
```

In **Library File Mapping**, choose one **File Action** for all rows, then map
the destination path and optional source-file columns. **Optional Per-Row Action
Column** is disabled in this normal single-action mode, including when generating
sample files. To mix actions, explicitly enable **Use Different File Actions Per
Row (Advanced)** and select the source column containing Upload, Generate or
Metadata. A detected `FileMode` header does not enable mixed actions automatically;
the dialog identifies it as unused until you opt in. Match supplied
files by exact relative path, case-insensitively; selecting individual files uses
their filenames, while a supplied ZIP retains its folders. Unused supplied files
are identified and are not packaged. Missing/ambiguous files, unsafe paths,
unsupported types and duplicate destination paths block import.

Controls follow the modes actually used by the imported rows, not just the
default dropdown. Source-file mapping and file selection/clearing are disabled
when no row uses Upload; the mapped-values checkbox is disabled when no row uses
Generate. In advanced per-row mode, **Default File Action** is disabled when every
row has its own action. Turn off **Use Different File Actions Per Row (Advanced)**
to clear that mapping and apply one File Action to every row. Other file settings
and selected files are retained when actions change, but settings/files that do
not apply are not used. Destination path stays available in every mode.

- **Upload** pins the selected original bytes and mapped metadata in the draft.
  Existing supported document types are accepted; originals are not converted or
  renamed from legacy extensions.
- **Generate** creates genuine DOCX, XLSX, PDF or UTF-8 TXT sample content during
  import. A generated `.doc` becomes `.docx`; `.xls` becomes `.xlsx`,
  case-insensitively, retaining folders and filename stem. The preview shows both
  names, and collisions after modernization block import. Unsupported generated
  types block rather than creating a misleading file. Default contents include
  the filename and a sample notice. **Include Mapped Values in Generated Files**
  optionally embeds the mapped record; review it for sensitive values. PDF sample
  generation currently accepts ASCII text only and explicitly rejects unsupported
  characters; choose DOCX/XLSX/TXT for Unicode content.
- **Metadata** (**Update Existing File Metadata Only**) requires an existing destination file. It
  packages no file bytes and updates only mapped supported columns. It can
  explicitly assign the matching key to an existing unkeyed file, but cannot take
  over a filename already bearing a different key.

**Import From Existing Library** browses a same-origin source web/library and
explicitly selected documents. Relative folders and supported custom columns are
preserved; folder items themselves are excluded. Originals are downloaded only
when committed in Upload mode, with source item ETag, path and length checked
before and after download. Generate instead creates synthetic replacements;
Metadata captures no bytes. User/group fields, UPN resolution, audit metadata,
permissions, versions and native item IDs are not imported.

Samples share the existing solution budget with supporting documents: 50 file
associations, 20 MB per file and 100 MB combined. Supplied ZIPs are bounded before
and during extraction, with CRC verification; conventional STORE/DEFLATE ZIPs
are supported, not encrypted, linked, split or ZIP64 archives. Samples are hidden
from the supporting **Documents** tab. Removing draft rows unlinks unreferenced
sample associations, not historical stored content or destination files.

Save and publish the snapshot, apply library infrastructure, then review and
deploy data. Review shows destination paths and pinned content hashes. Initial
support requires no required checkout, moderation or custom content-type
selection at the destination. Creates use create-only uploads: folders are
created as needed, then metadata is applied using the exact native item ETag.
Existing identical files/metadata are skipped. Existing different bytes, moved
paths and create-mode metadata changes block; explicitly reimport Metadata Only
to retain the real file while updating columns. No file replacement or deletion
is performed. Failed or uncertain writes retain the run lock for inspection;
there is no automatic rollback or overwrite retry.

Complete solution ZIP export/import carries the pinned bytes and hashes, including
datasets excluded by the destination environment. Files are not regenerated during
deployment. Dataset-row JSON export includes `FilePath`, `FileMode` and `SourceFile`
controls but **not** binary contents: use the complete solution ZIP for portable
sample files. Those control names must not conflict with real destination column
names when exporting rows.

## View Designer

**Add View** opens a large tabbed dialog without adding anything to the draft yet.
Select an existing view and choose **Configure View** to edit it. The inline area
shows its display-name column list, paging and query summary instead of requiring
internal-name entry. **Save View** validates and updates only the draft; **Cancel**
or Escape discards dialog edits. Save, publish, compare and apply remain separate.

- **Columns**: searchable display-name selection, including supported built-ins,
  with Move Up/Down ordering and removal. Duplicate display names show an internal
  name hint to distinguish them. Between 1 and 50 columns must be selected.
- **Filters**: match all (AND) or any (OR), using type-appropriate operators and
  controls. Dates use calendar-date comparisons or **Today ([Today])** with a day
  offset. Person conditions support **Current User ([Me])** or a numeric user ID.
  Lookup conditions use numeric target item IDs. These explicit IDs are site-local
  and may need adjustment during environment transfer.
- **Sorting** and **Grouping**: up to two distinct supported columns in each,
  with ascending/descending direction and initially expanded/collapsed groups.
  Multiline text, multiple-choice, hyperlink and display-only columns are not
  offered where their semantics are unsupported by the visual builder.
- **Settings**: view title and 1-500 items per page. Views remain public and paged.
- **Advanced**: CAML editing with the same XML/allowed-element validation used
  during provisioning. Queries retain their exact original contents when only
  columns, title or paging changes. Unsupported visual expressions—including
  mixed AND/OR trees, extra attributes, time-of-day conditions and membership
  expressions—stay in Advanced mode. Loading a fully representable query enables
  visual editing; replacing one requires explicit acknowledgement.

The dialog traps keyboard focus, supports Escape, restores the launching control,
and uses keyboard-operable tabs. Its body scrolls independently on narrow screens.
Totals, folders, default-view changes, styles and specialized view types are not
managed. Existing JSON/ZIP, history, capture and provisioning use the same view
schema; no new API, runtime dependency or live-data preview is introduced.

## Built-in columns and descriptions

The selected resource's name, URL, type, description and versioning controls are
inside **List/Library Settings**, collapsed by default. **Add List/Library** opens
these settings for initial configuration; saving or selecting a resource collapses
them again. Expand the summary to adjust settings later. Ordinary edits and tab
changes preserve the open state. Columns and views remain outside this disclosure,
and collapsing it does not change the draft or provision infrastructure.
**Adopt Existing List/Library and Matching Fields/Views** is directly below those
settings, before **Built-In Columns**, **Solution Columns** and **Views**. Adoption
still requires a saved, unchanged, unlocked solution and exact solution-name
confirmation.
**Solution Columns** and **Views** are independently collapsible and initially
expanded. Their open/collapsed state is retained across resource and tab changes
for the current manager session. Toggling them preserves the draft, selections
and reviewed plan, and never executes infrastructure.
UI labels, headings, actions and tabs use Title Case; explanatory prose and
user-entered names remain unchanged.
The selected resource and its right-hand editor share the same light-blue background,
with a connecting band across the desktop gutter. On narrow screens the editor
stacks below the list and the band is hidden; the matching background remains.
The selected solution column and its detail editor use a slightly deeper blue-gray
background, with their own desktop connector. This distinguishes the nested column
selection from the surrounding list/library selection. Column details remain in a
single readable form column, and screens at 1000px or narrower stack the column
picker above its editor without a connector while
retaining the matching highlight. Views and built-in column sections are unchanged.

New solution-column internal names follow display names in camelCase without
spaces: **Cycle/ID** becomes `cycleId`, and **Due Date** becomes `dueDate`.
All-uppercase words are normalized (`API URL` becomes `apiUrl`). Automatic changes
apply only while the previous name matches its suggestion and the column has no
provisioned/adopted binding, including new columns added to an existing owned list.
Manually entered names are preserved. **Use Suggested Internal Name** explicitly
repairs older `NewField` placeholders or resumes suggestions for a custom name.
Saving an unprovisioned draft does not freeze its generated names.

Provisioned/adopted internal names are read-only and never change when their display
names change. Draft renames update view-column selections, CAML FieldRef names and
lookup display-field references without changing logical column IDs. Invalid view
CAML blocks a rename with a visible error instead of leaving broken references.
Referenced columns cannot be renamed onto an existing name; resolving a temporary
unreferenced-name collision preserves the other column's existing references.
Generated names treat punctuation, slashes, underscores and other non-ASCII-letter/
digit characters as word separators. Names containing no usable characters use
`column`; numeric-leading or reserved built-in names get a `column` prefix
(`123 Name` becomes `column123Name`, `Title` becomes `columnTitle`). Generated names
are truncated to 32 characters and get a case-insensitive numeric suffix (`code2`,
`code3`) if another column in the resource design already uses the name. The base
is shortened as necessary to keep suffixed names within 32 characters. Adding
several new columns also generates distinct initial internal names.

Display names are preserved, including punctuation. Manually entered internal names
are not silently rewritten: invalid syntax, reserved names or duplicates show an
immediate warning beside the editor, with **Use Suggested Internal Name** for repair.
Save/import validation remains authoritative. Existing provisioned names remain
immutable, and existing custom/imported names are not automatically regenerated.

### Row-level comparison resolutions

Compare / Apply shows **Operation**, **Status** and **Resolution** columns.
Issues appear on the affected resource/column/view row, including blocked objects
with no executable operation. Multiple issues for an object share one row.
Create/Update/Delete rows without issues show a disabled **No resolution needed**
dropdown. There is no separate duplicate blocker list above the table.

Selecting a resolution opens a read-only review. **Stage Resolution** records a
pending choice without changing SharePoint, registrations or the saved draft.
Rows display **Pending Apply**, **Change Choice** and **Clear Choice**.
Choose resolutions across the comparison, then use **Apply Approved Plan** once.
Changing the design, repeating Compare or changing a choice invalidates approval.
An already-started legacy column operation remains an explicit execution/resume
workflow; its dialog is clearly distinguished from staging a new choice.
Available actions depend on the verified issue:

- **Repair Column/View Registration** reconnects the selected compatible object
  inside an already solution-owned list/library. Exact column internal name, type,
  SharePoint GUID and list ownership are checked. Stale logical IDs may be
  reconnected only when no current definition uses them. This is not adoption.
  The Resources editor hides list adoption for already registered resources and
  directs operators to these individual comparison resolutions instead.
- **Review External List Adoption** is reserved for an existing URL without a
  resource binding. It retains the existing adoption ownership/compatibility checks.
- **Repair Missing Registration** removes only the selected verified missing
  object's record during Apply, allowing ordinary creation in the same plan;
  deleted content is not restored.
- **Keep Site Column Definition** stages a choice to keep the actual supported schema,
  including canonical internal-name casing and known draft view/lookup references.
  It validates the complete solution, including packaged datasets, without
  dropping incompatible values. Apply saves the resulting draft; publish a new
  snapshot afterward to record the changed design.
- **Edit Definition**, **Review Details**, and **Retain Objects (Turn Cleanup Off)**
  provide explicit routes for protected columns, unsupported settings and cleanup
  dependencies. Review Details alone does not clear a blocker.

Bound internal names remain immutable. The designer explains that changing a
bound column's type changes only the desired design. Compare shows actual and
desired types/names, logical IDs, SharePoint column GUIDs and list item counts,
rather than a generic instruction to run a separate migration.
Missing registration reports actual-versus-published names/types. Matching
columns can stage registration repair; mismatches can stage registration plus
replacement/recreation, or keep the actual definition, when their safety reviews
permit it. Registration alone does not silently change a column's type.

### Portable solution end-user security

The **Security** tab is separate from Manager developer/administrator access and
issue reporter/tester access. Define portable solution groups and named profiles:
Read, Contribute without item/version deletion, Contribute, or explicitly
reviewed Full Control. Use a default profile across solution lists/libraries and
registered individual pages, with per-resource/page overrides.
Group definitions and grants travel in JSON/ZIP packages; native IDs, owners,
membership and destination mappings do not enter the portable security model.

Save and publish the security design, review destination groups and current versus
desired grants, then explicitly authorize security in **Apply Approved Plan**.
Missing groups are created only during execution; unrelated name collisions need
explicit local mapping. Lockdown is the reviewed default; additive profiles
preserve current/inherited grants and cannot guarantee lockdown.
The applying administrator is retained with Full Control.
No site-wide grants, automatic group deletion, shared Pages-library lockdown or
unique-child permission resets are performed. Unique children remain reported
exceptions. Missing pages block their security review until the existing page
creation/deployment workflow supplies a verified destination.

One Apply lock and parent journal cover staged resolutions, ordinary
infrastructure and subsequent security. Security is withheld after infrastructure
failure; current group/ACL changes invalidate the review. Child journals and
security verification details are available in Run History.
Successful runs whose resolutions change the logical design identify the resulting
draft version, retain the compared snapshot separately, and do not claim that the
old snapshot was fully applied.
On failure, inspect
the recorded steps, recover the retained lock, resume any already-started column
operation, then compare and review remaining work again. This is not an atomic
SharePoint transaction and does not pause ordinary item writers.

### Reviewed in-place column recreation

The Compare table also offers **Recreate Column in Place (Discard Values)** for
registered, writable columns whose internal name is unchanged. Data-preserving
replacement remains available; use it when existing values matter.

1. Publish the desired column definition and compare the snapshot with the site.
   Select recreation on the affected row, then **Review Recreation and Dependencies**.
2. An empty list/library requires no configured environment. If it has items,
   the manager's destination environment must be confirmed as **Dev** or **Test**,
   and explicitly check **Discard all existing values** and review again.
   Production and unconfigured destinations cannot override existing data.
   Populated targets must be optional and non-unique; the override does not
   bypass constraints or dependency blockers.
3. Review the item count, reserved physical GUID and every dependency. Managed
   views must match the published definition and are restored. A normal,
   writable default content-type link is recreated with the desired column
   constraints; its default-form position may move to the end. Review form
   ordering manually. Custom/non-default content-type links, physical-GUID
   CAML references, unmanaged views, formulas and incoming lookups block deletion;
   resolve them explicitly first. Content types themselves are not redesigned.
   Personal views, forms, workflows, pages and external consumers
   using physical GUIDs require manual review.
4. Pause other writers, enter the displayed solution name and acknowledge the
   review, then **Stage Resolution**. Apply Approved Plan rechecks the approval,
   item count and dependencies immediately before executing. Recreation retains the internal name and solution logical ID, but
   replaces the physical GUID. It deletes only the selected column, not items
   or other columns. Deletion/creation are non-atomic and discarded values
   cannot be restored through design history.
5. The manager journals and saves an exact pending reservation **before deletion**,
   verifies fresh item/schema ETags, creates only the reserved GUID, checkpoints
   its binding and restores reviewed managed views. Other staged choices and
   reviewed infrastructure proceed under the same lock. A physical-binding-only
   recreation does not require a new design snapshot; publish when the resulting
   logical design changed.

Failures stop and retain the run lock and pending reservation. Inspect Run History
and the actual site before explicit lock recovery. Reload, compare and review/resume
the **same pending recreation**; a missing source or a lost create response does not
authorize adopting a foreign same-name field. Normal saving, restoring, importing,
publishing and snapshot execution remain blocked while recreation is pending.
The solution lock does not pause ordinary SharePoint item writers; keep them
paused throughout review/execution/recovery. REST/package tests do not certify
this destructive workflow on a target farm; operator acceptance is required.

### Reviewed column replacement and conversion

**Review / Resume Column Replacement** creates a distinct new column, never a
delete-and-recreate of the original. It supports the existing schema types and
strict scalar/choice/date/URL conversions; incompatible conversions remain
blocked with value-specific diagnostics. People/group IDs require identical
User selection settings. Lookup IDs require the same verified target list;
cross-list or arbitrary site-local ID mappings are not guessed.

1. Save/publish the current desired design and compare it with the site.
2. Select the affected row's replacement resolution. Review the new internal
   name, item count, original/destination metadata, source values and dependencies.
3. Use validated conversion or explicitly map each affected distinct source value.
   Optional non-key/non-Boolean destinations may be explicitly left empty; the
   original value is still retained. MultiChoice mappings use semicolons.
   Required/unique checks, duplicate converted values, exact choices, finite
   numbers, date ambiguity and timezone handling block invalid copies. Browser
   Local is the default date interpretation; UTC is available.
4. Review again after any option/mapping change, acknowledge the effects and type
   the displayed solution name. **Stage Resolution** is disabled
   until the current review is error-free and explicitly authorized.
5. The copy saves a pending draft/reservation, journals the run, creates an
   optional/non-unique replacement with an exact reserved GUID, checkpoints its
   registration and copies values with conditional item ETags. It verifies source
   and destination values, inventory and schema, then applies the reviewed target
   constraints and relaxes the original column's required/unique constraints.
   Original column GUID, values and incoming live references are retained.
6. During Apply, the complete replacement design is saved as an **unpublished
   draft**. Known draft views, lookup display references and dataset field/key
   references move to the new logical column. Remaining approved infrastructure
   runs against this resulting draft in the same Apply; publish afterward to
   record it. Review external consumers separately.

Copies are real item updates: SharePoint's normal Modified/Editor, versioning and
audit behavior applies. This does not preserve historic item metadata or rewrite
arbitrary page/web-part configurations, forms, workflows, formulas or external
consumers. Dependencies are shown for review; unsupported cutovers remain blocked.
This is a constrained column-resolution workflow, not a general migration product.

Reads follow validated SharePoint continuation links and verify item IDs, ETags
and item counts. Drafts/reports retain their existing 5 MB storage bounds, and
projected registration size is checked before mutation. No dependencies or newer
SharePoint APIs are introduced.

A failure stops this copy, marks uncertain/skipped work in the run journal and
retains the execution lock. Original values are not rolled back or deleted.
Inspect Run History, stop executing sessions and explicitly recover the lock.
Recompare, select the saved **pending replacement** row and review/resume the same
reserved column. A lost create response may reconnect only the exact GUID backed
by its saved run reservation, never an arbitrary same-name column. Existing
destination values that differ require separate explicit overwrite approval and
a fresh review; changed ETags/source values still stop writes.

While a replacement is pending, normal design saves/restores, publication and
portable package transfer are blocked. The UI directs operators to Compare / Apply
and identifies the pending draft separately from the published snapshot. Do not
delete columns, registry records or ownership files to bypass this recovery.
Production package/local mock validation is not target-farm API or App Catalog
deployment evidence.

**Lookup display column** is a dropdown populated from the selected target's
current solution design, including ID, Title and compatible custom Text, Number
and DateTime columns. It works before provisioning and does not query unrelated
site lists. Display labels include internal names to distinguish duplicate display
names; configured Title display-name overrides are shown. The selected internal
name is stored in JSON and used for SharePoint's lookup display field.
Choose a target first to enable this dropdown. Changing targets keeps a compatible
selection or resets it to ID. Imported or existing missing, ambiguous or unsupported
selections are preserved and visibly flagged, not silently replaced during rendering.
Draft target-column renames continue to update lookup references. Existing ownership,
validation and migration restrictions for already-provisioned lookup changes remain.

**Enforce Unique Values** is available for solution columns of type Text, Number,
Currency, DateTime, single Choice, single User and single Lookup. It is disabled
for Note, Boolean, MultiChoice and URL. Enabling it also enables **Indexed** and
locks the index checkbox until uniqueness is disabled; disabling uniqueness keeps
the index unless you explicitly remove it. Changing to an unsupported type clears
uniqueness (and clears indexing for non-indexable types). Built-in Title overrides
remain limited to display name and description.

The optional JSON property `enforceUniqueValues` is captured, exported, versioned,
restored and checked during comparison and post-apply verification. Omitted values
in older definitions remain unmanaged, not implicitly disabled. The UI identifies
this case; change the checkbox to manage it explicitly. An index cannot be removed
from an existing unique column unless uniqueness is explicitly disabled. Existing
column updates establish the index before enabling uniqueness, or disable uniqueness
before removing the index. Missing live metadata blocks explicitly managed updates.
As with other constraint tightening, enabling uniqueness on populated content is
blocked pending a separate data migration; no item values are repaired or deleted.
SharePoint enforces the constraint and any REST failure remains a failed operation
in the execution report. Indexing and uniqueness updates are not an atomic rollback.

The resource designer separates **Built-In Columns** from **Solution Columns**.
The built-in section is collapsed by default; expand its arrow to edit Title.
It stays open while editing, and selecting another resource starts collapsed again.
Title appears automatically; other common columns (ID, Created, Modified,
Created By, Modified By, and library Name) are in an expandable read-only list.
Built-ins have no X/remove control. Their internal names and types cannot change.
Only Title display-name and description overrides are supported initially.
Other built-ins remain protected pending separate SE-farm validation.

For an owned/adopted resource, selection reads actual list-column metadata without
changing the draft. Failed reads display an error, disable Title editing and
provide **Refresh Built-In Metadata** for retry. The canonical Title field ID and
text type must match, and hidden/read-only fields cannot be overridden. Built-in
protection is not relaxed for ordinary column creation, adoption or cleanup.

Check **Override Title Display Name** or **Override Title Description** to manage
that property. Overrides are separate optional `builtInOverrides` entries, not
custom columns or field-ownership records. An omitted property is left alone;
an explicit empty description clears it. Unchecking stops managing the property
and does not automatically reset the site's current value. **Use Target Site
Title Defaults** reads the target web's available Title site column and sets
explicit overrides for review. It does not manufacture English defaults or claim
to reproduce custom list-template/content-type settings.

Saving, capturing, importing, restoring or resetting a draft does not change
SharePoint. Publish, compare and authorize apply separately. The preview shows
old/new Title metadata; execution updates only the list-scoped field's explicit
Title/Description properties, after resource ownership and field identity checks.
It never creates/deletes Title or modifies the shared site column/content types.
New lists/libraries are created before built-in metadata updates. Post-apply
verification includes the metadata differences.

Custom columns also support **Column Description**, including capture, XML
creation, updates, JSON transport and history restore. Existing format-1 designs
without overrides/descriptions remain valid and do not generate metadata updates.
New optional properties are retained in whole-solution/resource JSON and history;
older manager packages that reject unknown properties must be updated before
importing extended definitions.

### Type-specific column settings

- **Date and Time** (`DateTime`): **Date Display Format** selects **Date Only** or
  **Date and Time**. This changes presentation, not stored timestamps; date-only
  display of populated content produces a warning that time components are hidden.
- **Person or Group** (`User`): **Allow Selection of** selects **People Only** or
  **People and Groups**, including SharePoint groups. Fields remain single-value.
  Selection scopes, multiple selections and environment-specific default principals
  are not managed. Narrowing a populated field from groups to people requires a migration.
- **Multiple Lines of Text** (`Note`): **Multiline Text Format** selects **Plain
  Text**, basic **Rich Text**, or **Enhanced Rich Text** (tables/images). Any mode
  change on populated content requires a separate migration to preserve text and
  formatting. Append-only settings/history are not managed.

Newly selected types explicitly default to date-and-time, people-only and plain
text, respectively. Changing types clears incompatible options. Existing JSON
without these optional settings shows **Keep existing / use creation default**:
omission preserves an existing column's setting and does not generate a formatting
update. New legacy/unmanaged Note columns still create as plain text, as before;
DateTime/User creation without options keeps SharePoint's creation defaults.

Portable keys are `dateTimeFormat` (`dateOnly` / `dateTime`), `userSelectionMode`
(`peopleOnly` / `peopleAndGroups`) and `noteTextMode` (`plainText` / `richText` /
`enhancedRichText`). They round-trip through resource/solution JSON, complete ZIPs,
published releases and saved draft history. Selecting the unmanaged option removes
the property instead of resetting a live column. Unsupported values and properties
on incompatible types are rejected.

Capture reads native enum properties and field XML rather than guessing defaults.
Missing/unsupported settings are explicitly reported and left unmanaged; an explicit
desired setting with unreadable live metadata blocks comparison/application.
Date/person updates use native REST field properties. Note-mode updates patch only
the existing field XML's `RichText`, `RichTextMode` and `RestrictedMode` attributes,
retaining IDs, names, defaults, append settings and other schema. Normal column
metadata is applied afterward so stale XML cannot revert a simultaneous rename or
description/default change. Post-apply comparison verifies the selected modes.

## Page selection

On the **Pages** tab, use **Add Existing Pages** to navigate the target web's
SitePages library and its folders. Open a folder, go up one level or return to
**Site Pages**; filtering applies only to the current folder. Select multiple
pages across folders, then choose **Add Selected Pages**. Page links open a
preview in a new tab; no URL copying is needed. The library's system Forms folder
and non-ASPX files are excluded.

Adding a page already registered from the same web refreshes its snapshot while
preserving its logical ID. After a successful **Add Selected Pages**, the page
browser closes automatically. If any selected capture fails, none of that batch is
added; the browser stays open with its filter and selections available for retry. Save the draft to persist these
changes. Capturing pages does not modify the source pages.

### Processing feedback

Every Manager operation uses a viewport-wide gray blocking overlay with a centered
Working message, live status and available run-operation counts/current labels.
It is mounted under the document body so SharePoint canvas transforms, web-part
boundaries and scroll position do not hide or clip it. Background controls and
scrolling are blocked, keyboard focus stays in the overlay, and Escape does not
pretend to cancel SharePoint writes. Do not refresh or close the page during a run.
Reduced-motion settings disable spinner animation.

The overlay is removed on success, failure and component disposal. Success
restores focus to the initiating control when available; failure focuses the
visible error region. Multiple Manager instances do not unlock the page while
another instance is still processing. Operation completion clears a stale generic
Working status without discarding a specific completion message.
The generic Working text appears only once. The live-status line shows distinct
operation messages or current run progress instead of repeating that heading.

### Solution-owned draft pages

**Solution Page Folder** defaults to the solution abbreviation, for example
`SitePages/WFM`. It can be edited before creation; afterward its path is fixed.
Renaming the solution or abbreviation does not rename or move its existing folder.
Restoring an older design retains this fixed folder rather than moving its pages.
Existing pages added from elsewhere remain at their original URLs.

Use **New Page** to define a title, simple `.aspx` filename and description.
**Add Page Definition** adds a planned page to the solution draft without touching
SitePages. Before creation, use **Edit Page Definition** in the page row to change
its title, filename or description; **Update Page Definition** stages the edits and
**Cancel** leaves the definition unchanged. Save the draft, then use **Review New
Pages**, review the folder and listed pages, and click **Create Draft Pages**.
Typing the solution name is not required for this create-only authoring action.
This authoring action does not require
a published release or deployed lists/libraries. It creates a modern blank article
as a minor draft, automatically captures it and saves that result to the solution
draft. Open it separately in SharePoint to add/configure controls, then recapture.
Creation requests `AddTemplateFile` with `TemplateFileType.ClientSidePage` (`3`),
then explicitly sets the modern-page `ClientSideApplicationId` and a verified
modern Site Page content type from the destination library, then verifies both
before and after minor check-in. `PageLayoutType: Article`, an empty canvas, a
SitePages URL or library template 119 alone do not prove that a page is modern.
The [SharePoint template enum](https://learn.microsoft.com/en-us/dotnet/api/microsoft.sharepoint.client.templatefiletype)
defines `2` as `FormPage`, not `ClientSidePage`. Versions through 1.0.0.49 used
that incorrect classic template. Version 1.0.0.50 corrects new authoring pages,
captured-page deployments to missing destinations and missing-owned-page retries.
It does not replace existing files, restore recycle-bin files or convert earlier
classic templates. Valid identity fields alone do not prove the underlying file
template or native modern rendering. Inspect affected existing pages in the
native SharePoint UI before considering recapture.
Page reads explicitly select the hidden `ClientSideApplicationId` and
`ContentTypeId` alongside the item properties; the default item projection is
not assumed to include them. Captured archives retain the verified identity.
Starting with 1.0.0.51, those reads also explicitly select `PageLayoutType` when
the SitePages field schema declares it. Wildcard item reads are not assumed to
include that field, even when it is writable. Review, checkout verification,
post-write verification, capture and repeated deployment comparison use the same
schema-aware projection. Missing list fields are not selected; the existing
native layout reader remains available for those libraries. A different layout,
missing verification evidence or an unreadable native value still blocks the
operation rather than assuming Article or ignoring the mismatch.
Verification errors report only safe identity values or missing/invalid markers,
not canvas or business metadata. Matching explicit identity values resolve a
missing-field verification error, not a classic-template rendering problem.
Do not delete or convert a page merely because an earlier read omitted hidden
identity fields. Do not use recapture or **Complete Modern Setup** to repair a
classic-rendering file; neither replaces its physical template.
Missing/incompatible identity fields or ambiguous/unavailable modern content
types block creation rather than substituting a classic page. Captures, captured
source archives and existing deployment targets must also have modern identity;
recapture older snapshots that do not contain this evidence.
The built-in `ContentTypeId` system field can be hidden and marked read-only.
Manager recognizes its built-in field ID and selects the item's content type
without changing those schema flags; this is not permission to write arbitrary
read-only fields. The modern Site Page content type is selected by its canonical
ID or verified direct parent lineage, not its localized display name, response
order or the shortest ID. Repost/HTML derivatives may share the broad modern
prefix but are not substitutes. Missing or ambiguous parent information blocks
creation rather than guessing a type.
No automatic publication, navigation entries, permission changes or existing-page
overwrites are performed. The folder must be new or already owned by this solution.
Description is optional. When SitePages exposes a compatible writable Text/Note
Description field, creation writes the description there. Otherwise the review
shows a warning, creation omits that field, and the description is retained in the
solution definition through creation and later recaptures. No replacement column
is provisioned and SharePoint's read-only description is not overwritten.
Some SharePoint installations advertise a writable Description but leave it empty
after a blank modern page is saved. For create-only blank authoring pages, Manager
retains the requested description in the solution and records a visible warning
in the run report rather than failing solely on that empty optional field.
Title, canvas, layout and promotion verification remain mandatory; nonempty
description mismatches and captured-page deployment mismatches still block check-in.
Registered solution-authored Article/Home pages whose empty canvas is returned as
null are captured as an empty string after verifying their modern layout and
modern-page identity. Missing
canvas fields, unsupported layouts and unrelated null-canvas pages remain rejected.
Created pages are edited separately in SharePoint, not renamed through the
planned-page editor. Existing-page deployment approvals and typed-name
confirmation for overwrites/destructive actions remain unchanged.

Creation uses solution locks, ownership records, conditional writes and persistent
run reports. Successful pages are saved individually. A partial failure retains
the lock and identifies completed/uncertain operations; inspect the reported pages
and any checkouts before explicitly recovering the lock.
The Manager run lock and a SharePoint file checkout are separate. After stopping
all other editing/execution sessions and reviewing uncertain operations, use
**Release Interrupted Lock** in Manager: match the displayed lock token, enter the
exact saved solution name and confirm that the other sessions have stopped.
This only releases the Manager run lock; it does not check in, approve, publish,
delete or repair a page. An existing-page blocker can keep **Create Draft Pages**
disabled even after the run lock is released; it is not an approval button.
Inspect file checkout ownership in SitePages. Another user's checkout must be
handled by that user or an authorized administrator, not taken over by Manager.
Approval is not required for Manager's minor draft workflow and does not repair
a classic template. A classic-rendering file from an affected version requires
a separately reviewed recovery decision; leave it unchanged rather than blindly
checking in, recapturing, retrying creation or completing identity setup.
After recovery of a verified native modern page, reload
the saved draft and run **Review New Pages**. For an existing page whose ownership
record matches the solution, page ID and URL and whose modern identity is valid,
the row shows **Created - Needs
Capture** and enables **Open Page** and **Recapture Page**. Inspect the page and
save/check it in as a minor draft in SharePoint, then recapture and **Save Draft**
before reviewing the remaining new pages. Recovery capture reads the existing page;
it never recreates, overwrites, checks in, publishes or deletes it. A reserved URL
without an existing file, missing/mismatched ownership, an outstanding checkout or
a non-minor version cannot be recovered through this action. **Add Existing Pages**
enforces the same checks for planned registrations. Bulk recapture includes only
planned pages verified recoverable by the current review, not genuinely uncreated
pages. Retry never replaces an existing page with a blank one.

Deleting a failed page in SharePoint does not delete Manager's independent
ownership reservation. If the file is absent and that reservation still matches
the current solution ID, page ID and URL, **Review New Pages** shows
**Missing - Reserved by This Solution** and a recreation warning. Explicitly
click **Create Draft Pages** to create a new blank minor draft using the existing
reservation. The reservation is neither deleted nor rewritten; this does not
restore the deleted file or its version history. Review freshness, the run lock,
ownership rechecks and a final existence check before template creation still
apply. A reappearing file, changed/unverifiable claim or another solution/page's
reservation blocks the retry. Unregistering/readding a definition with a new page
ID does not authorize taking over its old reservation.

Versions before 1.0.0.47 did not explicitly initialize the modern application ID
and content type after creating the page file. An interrupted page with missing
identity can show **Modern Setup Incomplete** instead. This is an identity-only
action, not a physical template conversion; it must not be used to repair the
classic template created by versions through 1.0.0.49. Checking in
or recapturing does not supply the missing identity. Under **Review New Pages**,
review its **Complete Modern Setup** checks and explicitly approve that page
before applying. This action is only for a registered, solution-owned, uncreated
blank Article page whose original uncustomized template, item ETag, content type,
unpublished promotion and checkout ownership can be verified. Classic Wiki or
publishing content, canvas/layout content, classic shared web parts, customized
or unknown templates, foreign applications/checkouts and unavailable checks block
the action. A current-user draft checkout can be completed; another user's
checkout is never taken over.

The explicit action uses the normal solution lock, fresh review, conditional item
write and journal. It writes only the two modern identity fields, verifies that
page content did not change, checks in a minor draft, then captures and saves the
same page registration. It never replaces/deletes the physical file, clears classic
content, publishes, moves the page or changes permissions. A failed or uncertain
operation retains its lock for inspection; it is not silently retried as a blank
page. Farm acceptance is still required, including rendering the resulting page
in the native modern editor.

Required custom SitePages fields or restrictive library policies may
block creation and require administrator attention. Farm acceptance is required.

The compact page table shows title/description/path, snapshot status, last capture,
canvas control count, discovered list-reference count and actions. Expand **Page
Details** for metadata and collapsible per-control inventory. Narrow screens use
cards. Counts reflect captured configuration, not continuous live monitoring.
Removing a page definition/registration does not delete the physical page.

### Bulk capture and validation

**Recapture All** captures all created registrations whose source is the current
Manager web, in one atomic draft update with progress. A failed capture preserves
the previous snapshots and pending asset set; the error identifies the failed URL.
Uncreated definitions without a verified recovery target and snapshots from other
webs are skipped and counted.
Logical page IDs, managed-page intent and shared assets are preserved. Save Draft
to persist a successful recapture.

**Recapture All & Validate** first stages those captures, then validates that exact
updated definition and its pending assets. Ordinary **Validate Definition** remains
read-only: it does not overwrite imported/restored snapshots or silently change
the draft. Destination validation remains necessary even after a successful capture.

The **Control and List Inventory** disclosure counts content canvas control instances
only. SharePoint's built-in Title Area (`cbe7b0a9-3504-44dd-a3a3-0e5cacd07788`),
often titled **Banner**, is excluded by component identity even when SharePoint stores
it inside `CanvasContent1` instead of `LayoutWebpartsContent`. Explicitly marked
Extension/ApplicationCustomizer descriptors are also excluded. Display names are
not exclusion rules: a different content web part named **Banner** remains.

The same parser removes excluded descriptors and their canvas-control wrappers from
new captures and deployment values, and omits their properties, dependencies and
markup asset references. This is not just a visual filter. Site-level application
customizers execute independently on the destination site; their live DOM is never
scraped. `spoAppComponent` is the application shell, not a content-only boundary.
Existing snapshots use the same content classification for inventory and deployment;
historical definitions are not rewritten. After installing this update, **Recapture
Page** (or **Recapture All**) and **Save Draft** refresh stored/exported markup and
replace obsolete page-asset associations.

Each control is a separate collapsed group. Expand it for **Configured List /
Library**, **Solution Target List** and **Status in Solution**. The target is the
current solution's intended list/library title; status describes solution matching,
**not live-list existence, deployment progress or health**. Captured list/view GUID
and URL matches are distinguished from unverified name-only matches. Recognized
list-name properties (including Calendar data sources) can match a solution's
logical name or generated target title, respecting configured web scope. External,
unmatched or conflicting scopes remain explicit rather than claiming membership.
Calendar display modes such as `dayGridMonth` are not SharePoint list/view references.

Repeated name/ID/view hints for one matched list are grouped into one row.
**Technical Details** separately discloses component/instance IDs, data version
and configuration-path evidence. Source snapshot bindings remain candidates, not
usage proof: unrelated captured bindings are not listed as dependencies. A control
with no discoverable list references is not certified dependency-free;
farm/control-specific verification remains necessary.

### Capture and transfer

**Add Selected Pages** and **Recapture Page** capture modern page content,
including section/control placement, text, instance properties and supported layout
content, excluding the Title Area and marked extension descriptors described above.
Capture archives source list-item metadata as JSON with the same filtered markup;
the disclosure distinguishes this archive from the metadata that can be
reapplied. Audit identities, original item IDs, history and permissions are not
recreated. Supported writable fields are Text, Note, Choice, Number, Integer, Currency,
Boolean, DateTime and URL, provided compatible writable destination fields already
exist. Other custom field types and identity-dependent author metadata are
reported as blockers. News promotion is staged as unpublished news, never a
published announcement.

Supported same-web files referenced by page markup, control properties, layout
and portable metadata are pinned as immutable **Page Asset** document associations.
They share the existing extension, 20 MB/file, 50-file and 100 MB total document
limits. ZIP export includes these exact bytes with existing CRC/SHA256 checks.
JSON-only export includes references, not bytes; use a complete ZIP across sites.
External/unsupported assets are reported rather than silently omitted. Recapture
replaces unshared old asset associations in the draft; historical bytes remain.
Capture does not modify source pages or write manager storage until **Save Draft**.

SharePoint's same-origin `/_layouts/15/images/sitepagethumbnail.png` is a built-in
platform image, not a document to copy or an unresolved solution dependency.
Absolute references are rebased to the destination origin; server-relative
references remain server-relative. Other layout URLs and external images are
not automatically exempted from asset/dependency checks.

Page layout is read from the list item when available, otherwise from the native
`/_api/sitepages/pages(id)` metadata endpoint. Missing/unavailable metadata is
reported as a verification failure, separately from an actual unsupported layout;
Article is never guessed for an unknown source page. The native endpoint requires
target-farm acceptance and is not assumed to be available on every deployment.

Existing inventory-only registrations remain readable, but require recapture
at the source before page deployment. Portable snapshots are versioned, validated
optional extensions; existing definitions without pages/snapshots remain supported.
Page canvas/layout and metadata archives are bounded; the existing 5 MB packaged
definition limit still applies to the complete definition.

### Destination validation and execution

**Validate Definition** and ZIP **Import Solution Package** review enumerate
destination web parts through SharePoint REST, inspect retained canvas and layout
instances, and show each control's component ID, name, instance data version,
installed manifest version and affected pages. Missing controls, unavailable or
invalid catalog responses, malformed descriptors, unsupported settings and
unresolved references block page deployment. Draft import remains available:
it does not install controls, create pages, publish or apply infrastructure.
An available manifest is not proof of data-version compatibility or correct rendering.

Control discovery accepts the endpoint's direct-array, OData collection and
`GetClientSideWebParts` method-result envelopes, including serialized JSON results.
Catalog and manifest component GUIDs are validated and compared after normalizing
letter case and one balanced optional pair of surrounding braces. Matching
`{UPPERCASE-GUID}` and unbraced lowercase forms identify the same control; results
use lowercase, unbraced IDs for dependency matching. Malformed GUIDs, unmatched or
nested braces and genuinely different IDs still block verification.
Malformed, ambiguous or incomplete/paginated results fail closed. A failed catalog
lookup produces one verification blocker and **Not Verified** control statuses,
not repeated missing-control claims. **Not Available on Destination** is used only
after successfully reading the destination catalog and finding no matching ID.
Rejected entries identify their one-based position, a GUID identifier when available,
and the exact invalid field or JSON shape in the dependency report. Missing fields,
null values, incorrect value types and mismatched manifest/catalog IDs are distinguished.
Diagnostics omit raw manifests and arbitrary identifier values. This lets an operator
report a catalog incompatibility without inspecting network responses. Invalid entries
still block verification; these diagnostics do not establish destination availability.

`PageLayoutType` and `PromotedState` are native page settings, not assumed to be
ordinary writable list columns. Compatible writable fields are used when present;
Number/Integer promotion representations are compatible. Otherwise the adapter
omits those fields only when the desired setting matches the verified destination
state, or the Article/unpromoted new-page template. Omitted native settings are
checked before writing and after writing, including new-page creation. Requests
that would change a read-only native setting remain blocked: Home creation or news
promotion is not silently downgraded to an ordinary Article page. Draft-only
check-in, exact-name confirmation, ownership and existing-page update approval
remain mandatory.

For captures from the exact same web/site, existing list GUIDs and view GUIDs can
be verified read-only against that web and the referenced parent list. This does
not adopt those lists or change solution ownership. Verification is scoped to the
individual control/property and its configured web; another control's valid
reference cannot waive an unresolved or external one. Cross-site transfers still
require explicit verified solution bindings and never guess destination GUIDs.

After updating from an older capture adapter, use **Recapture All** and **Save
Draft** to replace persisted capture issues and refresh native metadata. Merely
validating does not rewrite a historical or imported snapshot.

Source web/site IDs and known solution list/view GUIDs, resource URLs, registered
page links and pinned assets are remapped to reviewed destination bindings.
Unknown list/view references, site-local principal IDs and URL-encoded opaque
source configurations require supported adapters; they are not guessed.
Referenced pages must be registered in the same solution. The manager does not
provision custom SitePages columns, content types or remote assets automatically.

After publishing and applying lists/libraries, use **Review Published Page
Deployment** on **Pages**. The report lists Create, Update, Unchanged
and Repair Assets operations and their target URLs. A versioned modern SitePages
library with minor drafts is required, plus SiteAssets when assets are present.
Type the exact solution name, and separately approve existing-page updates where
listed, before **Deploy Draft Pages**. Conflicting manager ownership, existing
checkouts, missing/incompatible metadata fields and pending infrastructure changes
block execution. Reviews are invalidated when the design changes.

Execution revalidates the release, dependencies and destination before writing,
uses solution locks and page ownership records, and writes a persistent run
journal. New pages use the REST client-side page template. Existing-page writes
require reviewed item ETags, checkout and a second content check; MERGE is
conditional. Files are checked in as minor drafts, never published or approved.
Assets use checksum-addressed filenames and overwrite=false; existing mismatched
bytes block rather than being replaced. Unchanged page content is skipped, and
missing assets can be repaired separately.

On failure, the run is marked failed/uncertain and retains its lock and any page
checkout for inspection. Use the reported URL and run history to inspect/check in
or discard the page checkout, explicitly recover the manager lock, then review
again. There is no automatic rollback or overwrite retry. Confirm draft status,
checkout/approval policies, template support, asset loading, component availability
and rendering using an authorized test-farm deployment before production use.

## Design and execution

- Create a solution with a stable logical ID, name, abbreviation, prefix/suffix
  convention, description, responsible team, lifecycle and change notes.
- Add lists/libraries, their site-relative URLs, columns and views. Display names
  may change; list URLs and existing field internal names/types may not.
- Before provisioning, suggested URLs follow resource names, the solution
  abbreviation, prefix/suffix naming and resource type, with whitespace removed.
  For example, `CSH` + `Hiring Cycles` suggests `Lists/CSHHiringCycles` for a list
  or `CSHHiringCycles` for a library. A manually entered different URL is preserved.
  **Use Suggested URL** regenerates a custom/stale draft URL and resumes automatic
  suggestions, including for drafts still using the old `Requests` placeholder.
  Provisioned/adopted resource URLs and types are read-only; renaming changes only
  the display name. URL validation still rejects unsupported characters, duplicate
  paths and overlong names; suggestions are not silently truncated.
- Supported column types: Text, Note (plain text), Number, Currency, DateTime,
  Boolean, Choice, MultiChoice, User (single), URL and Lookup (single).
- Lookup targets use resource IDs, not source-farm GUIDs. Every lookup target must
  belong to the same solution. Lists are created before ordinary columns, lookup
  columns and views.
- Views support selected fields, bounded row limits and validated CAML. System
  fields can be displayed but not owned/modified as ordinary solution columns.
- Capture supported structure by entering an existing list/library GUID. Capture
  does not take ownership. Review exclusions, edit the draft and save it.
- Adopt an existing resource separately, with the exact saved solution name.
  Adoption covers the list/library and matching defined columns/views. It does
  not authorize management of all other fields. Shared ownership is not supported.
- Save, publish a release, then compare the **published release** with the target.
  A release JSON file embeds the complete definitions: it cannot mix independently
  changing resource-file versions. The manager never overwrites a release file.
  Site administrators can still edit files outside the manager; ordinary SharePoint
  permissions are not an immutable-record or approval enforcement mechanism.
- Review every blocker, warning and operator prerequisite. Type the exact solution
  name and acknowledge the plan to apply it.

The plan fingerprints its target, release, actual schema, ownership and cleanup
choice. Apply recomputes it and rejects stale previews. Solution registry ETags,
conditional file updates and explicit execution locks prevent manager editors from
silently overwriting one another. Per-list ownership claim files use non-overwriting
creation to reject competing adoption within the shared manager.

No automatic environment credentials or permissions are exported. Destination
resource GUIDs are resolved during execution; names/relative URLs can be edited in
the imported draft to map environments. External user/group/endpoint dependencies
are operator prerequisites, not automatic mappings or permission provisioning.

## Cleanup and restoring

Cleanup is **off by default**. Removed resources/columns/views remain in SharePoint
and remain tracked in ownership records. Only explicitly owned objects become
cleanup candidates. Built-in/read-only fields and default views are retained.
Incoming lookups, calculated-field references and view field/filter dependencies
block unsafe cleanup; remove dependencies in a separate reviewed run first.

Lists/libraries are recycled through SharePoint. Column deletion removes values
and is not a data backup. Retention and recycling availability remain farm policies.
Field-type changes, URL changes, lookup retargeting and tightening constraints on
populated lists are blocked rather than simulated as destructive migrations.

**Design History** reads native JSON file versions, compares changed properties
and restores the selected historical design by saving a **new draft revision**.
Whole-solution and individual-resource histories show the latest native version
first (numeric version IDs, not lexical labels), with **20 entries per page**.
Refresh or a solution/history-scope change resets pagination to the latest page.
Times are formatted in browser-local time; the stored UTC value is available
in the timestamp tooltip.
The selected resource's history can restore only that list/library definition,
preserving all other current resource definitions. The whole-solution history
restores the complete design. Unchanged resource projections are not rewritten on
metadata-only saves.
Publish and compare afterward. Restoring JSON does not restore deleted data or
automatically remove newer columns. The last successfully verified applied release
is tracked separately from the current published release.

## Interrupted execution

Each run has a Runs-list entry and versioned JSON report. Operations are journaled
before execution; ownership is checkpointed after each operation.
**Run History** is a consistent newest-first table, with 20 entries per page,
snapshot/design version, start/finish or native recorded time, status, run ID and
**View Report**. Opening a historical report does not replace the current execution
report. Metadata is read only for the current page and cached separately from full
operation journals. Missing/unreadable reports are explicit row errors; no missing
version or finish time is guessed. If the native Runs-list status and journal
status disagree, both are shown explicitly rather than silently replacing either.

New snapshots write an immutable `ReleaseAudit` JSON file beside the snapshot,
recording the source draft's native `UIVersionLabel`, draft ETag, publication time
and publishing component version. No storage columns or solution format change is
required. The snapshot and its audit must both be written before Current Release
is updated; a failure retains the publication lock. Loading verifies audit identity
and version. New infrastructure, data, page deployment, draft-page/setup and reviewed
column-replacement journals record their actual draft/snapshot source version and
executing component version. Older snapshots/runs without this metadata remain
readable and explicitly show that the source design version was not recorded.
Audits and native file history are local operational metadata, not ZIP-migrated
history; a destination site's new publications record that site's own design version.

An explicit SharePoint **400 Bad Request** response to an infrastructure mutation
is logged as a **Failed** operation after ownership is safely checkpointed.
Apply continues independent lists/libraries, skips remaining work on the failed
resource and its transitive lookup dependents, and withholds all subsequent
destructive cleanup. Changes that already succeeded remain in place; there is no
rollback. Individual operations can include multiple requests, so a failed
operation can leave a partially updated resource.

Partial runs show **Completed with errors**, with succeeded/failed/skipped counts
and per-operation reasons. They retain the lock and do not update Last Applied.
View creation uses `SP.ViewCreationInformation.Query`; existing-view updates use
`SP.View.ViewQuery`.

Network errors, server failures, authentication/authorization errors, conflicts,
unverifiable responses, lost locks, ownership failures and report/checkpoint
failures still stop immediately. An executing operation is marked **Uncertain**
if completion or checkpointing cannot be established; remaining operations are
marked **Skipped**. Bad requests from ownership or journal/checkpoint writes are
not resource-local failures and never permit continuation. All failed or partial
runs retain the solution lock. The recovery panel is shown immediately using the
run report's lock token, including when Apply throws.

1. Stop other editor/execution sessions. Do not clear an active execution's lock.
2. Refresh, inspect run history and download the report if persistence failed.
3. Release the interrupted lock using its token and the exact solution name.
4. Compare actual state again. Verify and adopt any orphaned resource/column/view
   whose creation succeeded before ownership was checkpointed.
5. If objects were externally removed or recycling succeeded before checkpointing,
   **Reconcile ownership records for missing objects** removes only records for
   objects confirmed absent. It never deletes live infrastructure.
6. Publish/compare/apply again as needed. Already conforming operations are skipped.

For an initial draft creation interrupted before it can load, select that solution
and use **Repair selected incomplete solution creation**. This only repairs a row
marked `initializing` with empty ownership: it unlocks an existing valid draft or
removes the empty registry row so creation can be retried.

There are no automatic lock expirations or background jobs. Keep the browser open.
There is no multi-operation SharePoint transaction, universal undo or guaranteed
unattended continuation after the tab closes. Coordinate other administrative
schema edits during execution; manager locks cannot lock out SharePoint's own UI.
Resource draft projections are written under the solution lock but are not a
multi-file transaction: an interrupted save can leave projection versions ahead of
the authoritative complete draft. Inspect/recover the lock and save again. Such
projection versions are never silently consumed by provisioning or publication.
This tool is for bounded solution infrastructure, not tenant-scale migration.
Ownership JSON is explicitly limited to 60,000 characters; oversized plans fail
before provisioning rather than overflowing the registry's Note field.

## Solution documents and complete packages

The **Documents** tab associates supporting files with the stable solution ID.
Upload category and description apply to a new association. **Upload new version**
keeps that association ID/category/description and increments its revision; the
selected file may have a new name. Duplicate friendly filenames are rejected.
Document changes save the draft immediately, so save or discard other designer
edits first. Locked solutions cannot change documents. **Remove from solution**
unlinks only the current draft: it does not delete the file or old revisions.

**Category for New Document** offers Requirements, Architecture and Design,
Technical Specification, Configuration Guide, User Guide, Training, Meeting Notes,
Status Report, Lessons Learned and Other. **Uncategorized** retains the optional
empty category. Existing categories removed from the dropdown and imported custom
categories remain visible and are preserved through new
document revisions, history and JSON/ZIP transfers; no metadata migration is
required.

Allowed types are `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.txt`, `.png`, `.jpg` and
`.jpeg`, with 20,000,000 bytes per file, 100,000,000 document bytes per solution
and 50 associated documents. Legacy Office and active HTML/script files are not
accepted. Content and exports are processed in browser memory; target farm upload,
antivirus, checkout, approval and retention policies may impose additional limits.
Links always open a separate tab with opener isolation, never the manager page.
Office viewing depends on farm Office integration; use **Download document** when
inline viewing is unavailable. No external viewer or preview service is used.

Each upload creates a distinct content-ID file, never overwriting an earlier
revision. The dedicated versioned library records solution/document/content IDs,
SHA256 and the friendly original name. Draft history and immutable published
releases pin exact content IDs, sizes and hashes. Publication/export fail explicitly
if pinned content is missing, belongs to another solution or has changed; they
never substitute the latest file. Administrators must retain referenced content.
Automatic cleanup/recycling and full native file-version-history transfer are
not implemented.

Document metadata uses each storage field's verified SharePoint
`EntityPropertyName` for REST writes and reads, rather than assuming it equals
the field's internal name. Storage initialization, repair and document lookups
recognize SharePoint's encoded internal names (for example, `Sha256` can be
`_x0053_ha256`, with REST property `OData__x0053_ha256`) and reuse the existing
column. Display-name-only matches and ambiguous logical names are rejected;
columns are not renamed or replaced. Uploads check all required Text fields and their
writable REST properties before sending file bytes or acquiring a draft-save
lock. Missing/incompatible fields require **Initialize/repair** in **Manager
Storage Access**; unverified/conflicting REST properties fail explicitly.
No metadata fields are guessed or created during an upload. Ownership, revision,
size and SHA256 checks still apply to uploads, downloads and package contents.
Earlier interrupted uploads may retain a solution lock and an unlinked immutable
file. Refresh and inspect the saved draft before using the existing lock-recovery
workflow; this update does not release locks or delete files automatically.

**Export Complete Solution Package** creates a ZIP containing `solution.json` and
the exact referenced document bytes. Select the saved draft, current published
release or an older published version in the export review dialog. Import and
Export are adjacent in the top toolbar, rather than split between Documents
and Advanced. Opening export refreshes the available snapshot sources.
The dialog defaults to complete ZIP, also offers advanced definition-only JSON,
and requires its own sensitivity acknowledgement. Changing source or format
invalidates that acknowledgement; report/resource acknowledgements do not enable it.
The document table always shows the current draft, not the selected export source.
The export acknowledgement includes reviewing supporting document content.
Definitions-only JSON retains document references but does not embed bytes:
use ZIP to transfer documents between managers. Ordinary JSON import cannot resolve
references to files absent from the destination and fails on save rather than
creating broken associations.

**Import Solution Package** first validates the archive, metadata, CRC and SHA256
without writing to SharePoint. Review the destination, resource/document counts
and filenames/revisions; download staged files to inspect their contents. Confirm
the dedicated review checkbox and type the exact incoming solution name.
An existing solution ID replaces its draft/association set while preserving the
destination's ownership bindings and retained files/releases; a new ID creates a
new saved solution. Stale/locked destinations fail through existing optimistic
locks. Import never publishes or executes infrastructure automatically.

Packages use uncompressed ZIP STORE entries (Office OpenXML already compresses
its content). Keep exported archives unmodified: recompressed/encrypted archives,
unsafe/extra/duplicate paths, missing entries, malformed headers, split/ZIP64
archives and mismatched sizes/hashes are rejected. The complete ZIP is limited to
106,000,000 bytes. Permissions and full file histories are not transferred.

SharePoint cannot make multi-file uploads and draft saving atomic. An interrupted
upload/import may retain an incomplete file or locked solution, and no success is
reported. Inspect the error/request ID and manager storage, then use the existing
creation/lock recovery workflow before retrying. Do not remove historical files
blindly: published releases or saved design versions may still reference them.

## JSON and export review

[Workflow Management example](../SolutionInfrastructure/examples/workflow-management.json)
is an importable solution with two lists, a logical lookup and a document library.
Select **Import Solution Package** in the top toolbar and choose the JSON file,
review the staged draft, save, publish, compare and apply. The same hidden picker
accepts ZIP and JSON; ZIP retains its explicit destination/package confirmation.
The Advanced tab retains JSON inspection/editing and **Load JSON**, not a second
file-transfer box. A cancelled picker leaves the draft unchanged. Both primary
file-import formats reject dirty, locked or pending-package states.
Individual resources use the same resource object shape and their own upload/export.
Imports reject unknown properties/schema versions, unsafe URL forms, reserved IDs,
invalid field/view definitions and oversized files. Whole solutions are limited to
5 MB; individual resource uploads to 1 MB.
Generated resource draft filenames are limited to 128 characters for portability;
overlong combined solution/resource IDs are rejected before creating registry data.

Importing an existing solution ID loads that target's registry and stages a draft
replacement without discarding its ownership records. A new target retains logical
IDs but does not import the source site's physical bindings, locks or run history.
Use a new solution ID for a separately managed copy in the same site, and assign
different resource URLs before publishing.

Before a whole-solution export, explicitly acknowledge reviewing all packaged
datasets, documents, JSON and captured page properties for sensitive values. This
solution-wide review remains alongside the solution ZIP export on **Documents**
and solution JSON export on **Advanced**. It does not authorize an individual
list/library definition export, and that definition's review does not authorize
a whole-solution export. Individual definitions have their own narrower review
on **Lists and Libraries**. Imported JSON is data, never executable provisioning code.
Do not place secrets in definitions, change notes, page properties or exports.
Use **Manager Storage Access** to review/apply the Manager infrastructure ACLs, or
have an administrator manage ordinary SharePoint permissions directly. Secure the
hosting page separately unless its explicit lockdown option is selected.
Owner/lifecycle metadata is descriptive, not an approval engine.

## Developer validation and farm acceptance

Use the isolated legacy build runtime described in [Deployment](Deployment.md):

```powershell
Set-Location SolutionInfrastructure
npm ci
npm test
npm run lint
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

Run root `npm test` and `npm run validate-se -- --base <base-commit>` with Node 22+
and inspect the fresh package with `scripts\validate-package.ps1`.
The tests execute the actual engine and adapter against controlled SharePoint
responses, not an authenticated farm. The optional local browser fixture in
`SolutionInfrastructure/tests/browser-server.js` serves the actual designer with
in-memory persistence; it is not an SPFx host or deployment test.

Before production, record farm build/CU and perform these authorized SE acceptance
tests, plus existing Online compatibility checks:

| Area | Required acceptance evidence |
|---|---|
| Storage | Initialize/repair, versioned JSON/Documents libraries, metadata columns, permissions denied |
| Environments | Unset defaults, shared-storage agreement, destination filtering, immutable confirmation |
| Data | Typed CSV/JSON, selected capture, unique keys, new/existing lookup IDs, ETag conflicts, no-delete semantics |
| Data recovery | Partial failure, retained lock, uncertainty journal, re-review and idempotent retry |
| Production samples | Exclusion by default and separate approval for deliberately included samples |
| Documents | Upload/replace/unlink, new-tab Office viewing/download, permissions and farm limits |
| ZIP transfer | Review/cancel/confirm, preserved bindings, pinned historical bytes, corrupt/missing file failures |
| Provisioning | Custom URLs, supported field types/defaults/indexes, lookups, views |
| Idempotence | Apply, compare with zero changes, repeat apply |
| Ownership | URL collision, explicit adoption, competing editors/adopters |
| Safety | Populated-field constraints, retained objects, dependency blockers |
| Cleanup | Explicit column deletion and list/library recycling on disposable data |
| Releases | Publish snapshot, draft history/diff, restore without applying |
| Recovery | Interrupted request, uncertain operation, lock recovery, recompare |
| Portability | Export/import into another site, destination logical-ID resolution |
| Pages | Capture metadata/assets, legacy recapture, destination control/metadata checks, remapping, draft-only creation, approved ETag updates, stale review, failed-run recovery and asset repair |
| Host | Asset loading, icon/text modes, keyboard access, responsive layout |

Build/static/package success is not proof of App Catalog deployment, REST
compatibility on a particular CU, data recovery or on-premises acceptance.

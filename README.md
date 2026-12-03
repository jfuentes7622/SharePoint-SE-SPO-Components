# SharePoint-SE-Components

A collection of independent SharePoint Framework (SPFx) projects targeting SharePoint Server Subscription Edition (SE) first and preserving SharePoint Online support. The maintainer's tested deployment baseline is **SPFx 1.5.1**; this is a repository baseline, not a new Microsoft support guarantee. See the [SPFx baseline](docs/SPFx-Version.md) and [SE limitations](docs/SharePointSE-Limitations.md).

All web-part property panes display the deployed solution version. Components with an **Enable diagnostics logging** setting write optional lifecycle and data-loading details to the browser console; genuine failures remain visible even when diagnostic logging is disabled.

## Current Source Versions

These are the current checked-out manifest versions, not proof that every package
has been rebuilt, published or deployed. Older release notes below retain the
versions at which their changes were introduced. Use the current project README
and [deployment validation](docs/Deployment.md) when preparing an upgrade.

| Project Guide | npm Version | Solution/Feature Version |
|---|---|---|
| [Accordion](Accordion/README.md) | `1.0.4` | `1.0.0.24` |
| [Banner Clock](BannerClock/README.md) | `0.0.2` | `2.0.24.2` / `2.0.24.1` |
| [Calendar](Calendar/README.md) | `1.1.11` | `1.1.0.45` |
| [Carousel](Carousel/README.md) | `0.0.8` | `1.0.0.42` |
| [Contacts](Contact/README.md) | `0.0.5` | `3.1.0.22` |
| [Dynamic Forms](DynamicForms/README.md) | `1.0.58` | `1.0.0.128` |
| [Event Registration](EventRegistration/README.md) | `1.3.0` | `1.3.0.1` |
| [Flow Control](FlowControl/README.md) | `0.0.1` | `1.0.0.1` |
| [Form Navigator](FormNavigator/README.md) | `1.0.4` | `1.0.0.6` |
| [Full Width Control](FullWidthControl/README.md) | `1.0.4` | `1.0.0.5` |
| [Grid Control](GridControl/README.md) | `1.0.138` | `1.0.0.138` |
| [Link Button](LinkButton/README.md) | `0.0.4` | `2.0.2.17` |
| [List Control](ListControl/README.md) | `1.0.135` | `1.0.0.135` |
| [Marquee](Marquee/README.md) | `2.0.4` | `2.1.0.27` |
| [Print Control](PrintControl/README.md) | `0.0.12` | `1.0.0.19` |
| [Report Forms](ReportForms/README.md) | `1.0.63` | `1.0.0.93` |
| [Script Editor](ScriptEditor/README.md) | `0.0.4` | `1.0.1.14` |
| [Search Control](SearchControl/README.md) | `1.0.16` | `1.0.0.16` |
| [Solution Manager](SolutionInfrastructure/README.md) | `1.0.104` | `1.0.0.104` |
| [Tabs](Tab/README.md) | `2.0.6` | `3.1.0.39` |
| [Tiles](Tiles/README.md) | `2.0.6` | `2.1.0.23` |

Solution and feature versions match except Banner Clock, whose two versions are
shown separately. These existing manifest identities and versions are unchanged.

## Event Registration And Training

[Event Registration](EventRegistration/README.md) supports Scheduled events and
Anytime training with a Complete By deadline, Open/Restricted eligible attendees,
and per-person Required/Optional assignments. Organization search uses SharePoint
People Picker's configured identity providers, not only existing site users.
The eligible roster is separate from actual assignments and seat bookings.

**My Registrations** and **My Assignments** offer **Current** and **History**,
including bookings made for you. Completion percentages use organizer-confirmed
assignments; Waived/Withdrawn are excluded and an empty denominator is N/A.
Organizers have a **Dashboard** with event/date/status filters, metrics,
report details and matching CSV exports. Session attendance never automatically
confirms training completion.

Each list prefix owns a separate nine-list dataset in the same web. Use distinct
prefixes for independent instances; use the same prefix across participant and
organizer pages that should share records. Changing a prefix does not migrate
existing records. Training upgrades may require non-destructive provisioning;
the 1.3.0.1 history/dashboard update itself does not require list recreation.

## Recent List, Grid And Form Updates

- [List Control](ListControl/README.md) supports published-page and nested
  navigation targets, immediate default-filter preview, hidden filter fields,
  and New/Edit/View focus-and-scroll after publishing the requested record/mode.
- [Grid Control](GridControl/README.md) supports reviewed document uploads,
  required metadata, Generated Values and optional multi-lookup selection ordering.
- [Dynamic Forms](DynamicForms/README.md) supports Generated Values, deferred
  Dynamic Data sources, embedded-grid discovery, form/field clocks and optional
  multi-lookup ordering. Grid and Dynamic Forms offer stacked or side-by-side
  ordered selections with compact accessible actions.
- [Report Forms](ReportForms/README.md) retains read-only record rendering with
  deferred sources, embedded-list discovery and form/field clock settings.
- [Calendar](Calendar/README.md) offers registration-page discovery, dialog/full-page
  registration navigation and 12/24-hour clocks.

These are client-control behaviors, not changes to SharePoint column security,
server validation or native-form behavior. See each project guide for limitations,
regression commands and required authenticated farm acceptance.

## Solution Manager

[Solution Manager](SolutionInfrastructure/README.md) is an independent
SPFx 1.5.1 web part for designing, versioning, comparing and provisioning solution
lists/libraries without runtime PowerShell. It includes portable reference/sample
datasets with destination Dev/Test/Production filtering, JSON import/export,
associated supporting documents with complete ZIP transfer,
explicit ownership/adoption, opt-in cleanup and interrupted-run
recovery. Modern page capture includes portable metadata and assets, destination
control validation, per-instance list-reference inventory and separately approved
draft-page deployment. Data/page REST adapters and component rendering still
require target-farm acceptance. See the documentation for scope,
safeguards and required SharePoint SE acceptance tests.

**Content Transfer** can copy acquired list items/library files directly from the
source to an explicitly selected destination without storing the live dataset in
the solution. Offline content archives support separately reviewed cross-origin
transfer. Metadata preservation depends on destination capabilities, permissions
and resolvable identities; it is not a guarantee of preserved IDs, full version
history or permissions.

**Data** instead manages pinned reference/sample datasets. Library imports support
Upload, Generate and Update Existing File Metadata Only, with irrelevant controls
disabled. Generate creates actual sample files; Metadata Only cannot create a
library document without an existing destination file. Complete solution ZIPs
carry pinned sample bytes; row JSON alone does not. See the
[full operating guide](docs/SolutionInfrastructure.md).

## Flow Control

[Flow Control](FlowControl/README.md) runs ordered HTTP flow collections manually
or after integrated controls confirm completed item operations. Each step must
return final successful JSON before the next starts. Failures stop the collection
without rolling back the already successful SharePoint operation or automatically
retrying a POST.

Windows-authenticated APIs, protected discovery, Entra authentication assets and
Calendar native-form success publishers are operator prerequisites, not deployed
infrastructure. Browser events are not authorization or durable server-side jobs.

## Central solution packages

Successful `gulp package-solution --ship` runs in any component automatically
**copy**, rather than move, its `.sppkg` into `SharePoint-SE-Packages` beside
the repository. In this checkout that is `D:\Source\SharePoint-SE-Packages`.
Rebuilding replaces only that package's previous central copy; original filenames
and project outputs remain unchanged. Failed packaging/copying preserves the
previous central package, and copy errors fail the task.

Run `npm run collect-packages` from the repository root to collect the existing
packages without rebuilding them; this does not certify their freshness.
Ordinary build/bundle and non-production packaging do not refresh central copies.
Nothing is automatically deployed. See [Deployment](docs/Deployment.md).

## Numbered web part names

The four controls with editable instance-name fields now assign page-scoped defaults:

| Control | Default names | Solution version |
|---|---|---|
| ListControl | `ListControl1`, `ListControl2`, ... | `1.0.0.135` |
| GridControl | `GridControl1`, `GridControl2`, ... | `1.0.0.138` |
| DynamicForms | `DynamicForm1`, `DynamicForm2`, ... | `1.0.0.128` |
| ReportForms | `ReportForm1`, `ReportForm2`, ... | `1.0.0.93` |

All four use the label **Web part name**, in a **Web part** section directly below
the version banner and before Appearance/data/form settings. DynamicForms' former
**Form name for linking** and ReportForms' former **Report name for navigation**
are the same saved `instanceName` property, not new settings. Dynamic Data uses
the same label; existing connections and custom names are unchanged.

New controls and existing blank names are named in page edit mode. Save the page to
persist them. Read mode does not rewrite properties. Names remain editable; clearing
one assigns an available numbered name. Existing nonblank names, including `Report`,
are preserved. Copying an automatically named control assigns the copy its own number.
Names do not renumber on refresh, and connection keys remain the original instance GUIDs.

Allocation accounts for saved page canvas metadata, hidden controls and concurrent
additions. Existing custom names matching a generated name are reserved without
case sensitivity. Page-metadata failures are logged and do not silently assign a
potentially conflicting name. Workbench/legacy hosts without a page list item use
their live canvas metadata and page-local reservations.

Calendar, EventRegistration, FormNavigator,
SearchControl and Tab use titles/static labels or navigation identities rather than
this editable instance-name field. Accordion, BannerClock (an application customizer),
Carousel, Contact, FullWidthControl, LinkButton, Marquee, PrintControl, ScriptEditor
and Tiles do not expose the same instance-name setting. No new name fields were
added to these other projects.

Run `node tests\instanceNames.test.js` for allocation and lifecycle regressions.
Build/package inspection is local validation, not proof of SE-farm deployment.

## List Designer grouped-view fix

List Control `1.0.0.130` applies the grouped-view correction to **List Designer**,
not just Grid. Standard-list requests fetch populated item rows rather than
SharePoint group summaries, and document-library grouping is restored. Saved
List Designer grouping is rendered locally, including one/two levels, hidden
grouping fields, imported collapse settings, expanded records and group counts.
Hidden grouping keys are also fetched across standard-list paging without
becoming visible columns.

Selected-view filters, sorting, folder/flat scope, separate folder navigation,
connected selection and large-library safeguards remain. Grouping does not
broaden a folder-based view: open a folder containing matching documents when
the current folder is empty. Existing correctly saved groups need no reimport.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| List Control | `1.0.0.130` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Grid Control | `1.0.0.130` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |

Both controls now have grouped-view fixes. Run `node tests\controlMetadata.test.js`
and `node tests\libraryViews.test.js` along with the existing library regressions.
Tests exercise each actual Designer's import/save path, populated expanded cells,
hidden keys, complete paging and grouped folder navigation. Deploy the appropriate
fresh package, reload, and compare the actual grouped standard lists and libraries
on the target SE farm and Online. Local tests/builds are not deployment proof.

## Grid Designer grouped-view fix

Grid Control `1.0.0.130` restores **Load columns/grouping from view** behavior
for standard lists and document libraries. The Designer import/save format is
unchanged. Runtime requests remove server-side grouping/aggregations so that
SharePoint returns ordinary records rather than group summaries with missing
cell values; Grid applies the saved Designer grouping locally.

Library grouping is no longer disabled by folder support. Hidden grouping fields
are fetched without becoming displayed columns. One/two-level groups, imported
collapsed state, expanded records, group counts and item paging remain supported.
Source filters, sorting, folder/flat scope, separate folder navigation and Grid
draft protection are preserved. Folder-based views still require opening a folder
containing matching documents; grouping does not broaden the selected view.

Deploy [Grid Control 1.0.0.130](GridControl/sharepoint/solution/sps-grid-control.sppkg)
and reload the page. That Grid-only correction left List at `1.0.0.129`; the
subsequent List Designer fix above now restores its grouping too. The Grid version is
above the reported installed `1.0.0.129` to avoid a version regression.

Run `node tests\controlMetadata.test.js` and `node tests\libraryViews.test.js`
with the existing library regressions. Coverage follows actual Designer import,
save and runtime loading, verifies populated cells instead of summary rows,
hidden group keys, collapsed/expanded groups, paging and grouped folder navigation.
Verify the actual grouped views and Grid editing on the target SE farm and Online
after deployment. Local regression/build/package checks are not deployment proof.

## Library selected-view fix

List Control `1.0.0.129` and Grid Control `1.0.0.107` restore selected-view
folder/flat behavior. Settings and runtime view changes use the selected view's
document filter, ordering and columns (explicit Grid schema columns still take
precedence). Switching views clears a previous interactive library sort.

- Folder-based views remain within the browsed folder in folder-scoped mode.
  Views explicitly configured to show documents across folders retain their
  recursive scope and show matching documents together, not just documents
  physically stored at the library root.
- Accessible folders now appear in a separate, collapsible **Browse folders
  (navigation, not view results)** section. They are never inserted into the
  filtered document table or its pagination. Existing breadcrumbs, selection
  clearing, matching-branch pruning and Grid draft protection remain.
- Flat views hydrate only returned document IDs with at most four concurrent,
  indexed item reads; they do not scan all files in matching folders or use a
  library-wide ID `OR` query. Server paging completes before results are committed.
  Counts for flat views explicitly include matching descendants of the browsed
  folder. Folder-based views retain the previous loading-mode count scopes.
- Whole-library matching remains an explicit recursive snapshot option. Folder
  navigation in that mode narrows the completed snapshot without another scan.
  Server-side grouping/aggregations remain inactive; List and Grid Designer
  grouping is rendered locally by the subsequent grouped-view fixes above.
  No view, index, permission or farm threshold is modified.

An unselective flat view or a large individual folder can still be throttled.
Use selective indexed views where required; paging is not a threshold bypass.
Errors remain visible, without falling back to All Documents or claiming partial
results as complete.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| List Control | `1.0.0.129` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Grid Control | `1.0.0.107` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |

Run `node tests\libraryViews.test.js` along with the existing library and metadata
regressions. The new test uses actual selected-view metadata loaders and a
21,000-document fixture: a flat filtered view returns exactly five documents in
the selected order. It covers initial configuration, settings/runtime switching,
pending old responses, folder/flat scope, counts, columns, navigation and Grid drafts.

Deploy both fresh packages and verify the actual filtered views on the target SE
farm and Online. Compare expected documents and ordering with native SharePoint,
switch views in web-part settings and at runtime, open folders, and check connected
forms and Grid editing. Local tests/builds do not certify customer deployment.
The older release descriptions below describe behavior before this correction.

## November 6, 2026 all-page-control navigation targets

The List/Grid **Navigation target** dropdown now includes identifiable controls
placed on the current page, not just this repository's web parts: Microsoft
built-in web parts, third-party web parts, and Text canvas controls are eligible.
Discovery reads standard SharePoint canvas/web-part metadata, feature/instance
markers and legacy web-part hosts, including underscore IDs and `WebPartID`.
It does not require the destination to publish Dynamic Data or repository markers.

Readable names come from configured instance names, SharePoint titles, accessible
labels, headings or host feature labels. Text blocks can use a short rendered-text
preview, with **Text** as the empty-block fallback. Duplicate titles are still
distinguished by stable page-instance GUIDs. Component GUIDs are never substituted
for page-instance GUIDs. Canvas wrappers and their hosted control are listed once;
recognized older wrapper/host IDs remain valid saved targets without rewriting
the configuration.

**Go to details** still focuses and scrolls to the destination container; it does
not submit, edit, activate a tab or republish the selected item. Existing Tab
strip focusing, hidden/missing-target errors and Grid draft protection remain.
The source control, ordinary HTML buttons and layout sections are not targets.
Discovery is limited to rendered controls with identifiable page instances in the
current document; it cannot enumerate unrendered controls, cross-origin iframe
contents or third-party hosts that expose no stable identity.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| List Control | `1.0.0.128` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Grid Control | `1.0.0.106` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |

Deploy these two packages, reload the page, then choose **Refresh page controls**
under **Navigation**. Other repository target packages do not need another rebuild
for this discovery expansion. Existing source/target connections and the prior
large-library, page-name and theme fixes remain included.

Run `node tests\rowNavigation.test.js` for both controls' native/third-party/Text,
legacy-host, duplicate-instance, saved-target and focus regressions. On the target
SE farm and Online, verify the actual built-in/third-party controls and Text blocks
appear with distinct names/IDs and receive focus/scroll without changing form
selection or active tabs. Also test duplicate web-part instances and an existing
saved target after upgrading. Local mocked hosts and successful package inspection
do not establish customer-environment deployment or every vendor's DOM compatibility.

## November 5, 2026 large-library loading fix

List Control and Grid Control now expose **Buttons > Library loading**:

- **Folder-scoped paging (recommended for large libraries)** requests documents
  only in the current folder and lists its immediate accessible child folders.
  It completes server paging within that folder before committing results, not
  across the entire library. Metadata is hydrated from that folder's files rather
  than a library-wide query combining item IDs with `OR`. Empty folders remain
  navigable, and document links, selection/form connections and Grid editing are
  preserved.
- **Whole-library matching (recursive)** retains the previous complete recursive
  snapshot and library-wide counts. **Matching document folders** can prune
  branches without matching documents in this mode only.

Normal browsing without enabled matching defaults to folder-scoped loading.
Existing controls with **Matching document folders** enabled retain whole-library
matching on upgrade. For a large library using that setting, explicitly choose
folder-scoped loading; choosing it disables incompatible branch pruning.
To retain the previous unpruned recursive behavior, explicitly select whole-library
matching and leave pruning off. Standard lists are unchanged.

In folder-scoped mode, file counts and connected `searchResultCount` cover only
matching documents in the current folder, excluding subfolders. Counts are not
partial-page estimates. Whole-library mode retains its previous library-wide
navigation count and descendant-inclusive footer count. Source-view restrictions
and ordering remain in effect in both modes.

HTTP failures now retain the server response text and `SPRequestGuid` when
available, and genuine failures are logged even with optional diagnostics disabled.
Threshold, permission and other terminal errors are not retried with alternate
JSON headers; actual HTTP 406/415 negotiation can still fall back. Failed refreshes
retain the last complete snapshot instead of publishing partial results.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| List Control | `1.0.0.127` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Grid Control | `1.0.0.105` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |

These packages also include the earlier page-name, navigation and theme fixes.
Local regressions model a 21,000-document library spread across folders, reject
unscoped recursive requests with a threshold HTTP 500, and exercise folder paging,
metadata, complete counts, navigation, refresh failures and Grid draft protection.
Run `node tests\libraryLarge.test.js`, `node tests\libraryFolders.test.js` and
`node tests\libraryRuntime.test.js`.

Deploy both fresh packages and test the actual library with folder-scoped loading
on SE and Online. Verify folder navigation, empty folders, views/filters, counts,
selection, Grid add/edit/delete and refresh. A large individual folder or an
unselective whole-library view can still exceed the configured threshold: use a
selective indexed source view/filter where applicable. A client-only filter or
smaller page size is not a threshold bypass. No indexes, views, permissions or
farm thresholds are changed. The reported environment is inaccessible here;
local regressions and package checks are not live deployment evidence.

## November 5, 2026 page-name HTTP 406 fix

New List Control, Grid Control, Dynamic Forms and Report Forms instances read
saved page names before initializing. The page-name helper now explicitly sends
`OData-Version: 3.0` with `Accept: application/json;odata=verbose`, instead of
combining verbose JSON with SPFx 1.5.1's default OData v4 header. This corrects
an incompatible request that can return HTTP 406 and prevent initialization,
leaving SharePoint's host showing a loading indicator.

The request came from the November 4 numbered-name change, not the Tab/render
fix. Naming collision checks, custom names, read-mode behavior, and genuine
failure logging/rejection remain intact. No automatic retry loop or
success-shaped fallback was added. The navigation, Tab/forms and theme fixes
remain included.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| List Control | `1.0.0.126` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Grid Control | `1.0.0.104` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |
| Dynamic Forms | `1.0.0.119` | [sps-dynamic-form.sppkg](DynamicForms/sharepoint/solution/sps-dynamic-form.sppkg) |
| Report Forms | `1.0.0.90` | [sps-report-forms.sppkg](ReportForms/sharepoint/solution/sps-report-forms.sppkg) |

These versions supersede the four corresponding navigation-release versions
below. Deploy all four updated packages using the
[deployment procedure](docs/Deployment.md), reload the page, and add a new
instance of each control in edit mode. On SE and Online, verify the page-name
GET succeeds without HTTP 406, the control leaves the loading state, and its
numbered name is saved with the page. Also check existing custom names and
multiple new controls on one page. Target-farm checks are still required;
local header and initialization tests are not live deployment evidence.

Run `node tests\instanceNames.test.js` for header/406, initialization failure,
name allocation and lifecycle regressions. Genuine authorization or metadata
errors still block naming rather than silently choosing a conflicting name.

## November 5, 2026 navigation target discovery fix

List Control and Grid Control can now discover all 18 repository page web parts
without depending on SharePoint's canvas-wrapper identity attributes. Each web
part publishes its existing instance GUID and framework-provided title on its own host.
Custom instance names and canvas titles take precedence over the web-part-title
fallback; duplicate names remain distinguishable by GUID. This does not introduce
new editable name fields or change existing saved navigation targets.

For a page with forms organized by Tab, select the **SPS Tabs** target in
**Navigation target**. **Go to details** focuses and scrolls to the tab strip,
preserving the selected tab and the list/grid's item selection. Navigation does
not automatically open hidden tabs. Hidden, missing or non-focusable controls
continue to report an explicit navigation error. Full Width Control is listed
but its intentionally hidden read-mode host cannot receive navigation focus.
BannerClock is an application customizer, not a page web part, and is not listed.
Discovery of arbitrary built-in or third-party web parts remains best-effort
through the existing supported SharePoint metadata, not a new guarantee.

Updated solution/feature versions (ScriptEditor has no configured feature):

| Component | Version | Deployment package |
|---|---|---|
| Accordion | `1.0.0.24` | [sps-accordion.sppkg](Accordion/sharepoint/solution/sps-accordion.sppkg) |
| Calendar | `1.1.0.44` | [sps-calendar.sppkg](Calendar/sharepoint/solution/sps-calendar.sppkg) |
| Carousel | `1.0.0.42` | [sps-carousel.sppkg](Carousel/sharepoint/solution/sps-carousel.sppkg) |
| Contact | `3.1.0.22` | [sps-contacts.sppkg](Contact/sharepoint/solution/sps-contacts.sppkg) |
| Dynamic Forms | `1.0.0.118` | [sps-dynamic-form.sppkg](DynamicForms/sharepoint/solution/sps-dynamic-form.sppkg) |
| Event Registration | `1.1.5.1` | [sps-event-registration.sppkg](EventRegistration/sharepoint/solution/sps-event-registration.sppkg) |
| Form Navigator | `1.0.0.6` | [sps-form-navigator.sppkg](FormNavigator/sharepoint/solution/sps-form-navigator.sppkg) |
| Full Width Control | `1.0.0.5` | [sps-full-width-control.sppkg](FullWidthControl/sharepoint/solution/sps-full-width-control.sppkg) |
| Grid Control | `1.0.0.103` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |
| LinkButton | `2.0.2.17` | [sps-linkbutton.sppkg](LinkButton/sharepoint/solution/sps-linkbutton.sppkg) |
| List Control | `1.0.0.125` | [SPS-list-control.sppkg](ListControl/sharepoint/solution/SPS-list-control.sppkg) |
| Marquee | `2.1.0.27` | [sps-marquee.sppkg](Marquee/sharepoint/solution/sps-marquee.sppkg) |
| Print Control | `1.0.0.19` | [sps-print-control.sppkg](PrintControl/sharepoint/solution/sps-print-control.sppkg) |
| Report Forms | `1.0.0.89` | [sps-report-forms.sppkg](ReportForms/sharepoint/solution/sps-report-forms.sppkg) |
| ScriptEditor | `1.0.1.14` | [sps-script-editor-web-part.sppkg](ScriptEditor/sharepoint/solution/sps-script-editor-web-part.sppkg) |
| Search Control | `1.0.0.16` | [sps-search-control.sppkg](SearchControl/sharepoint/solution/sps-search-control.sppkg) |
| Tab | `3.1.0.39` | [sps-tabs.sppkg](Tab/sharepoint/solution/sps-tabs.sppkg) |
| Tiles | `2.1.0.23` | [sps-tiles.sppkg](Tiles/sharepoint/solution/sps-tiles.sppkg) |

Deploy the updated List/Grid package and the packages for desired targets using
the [deployment procedure](docs/Deployment.md). Reload the page and use
**Refresh page controls** before selecting the target. Upgrading List/Grid alone
does not add identity markers to older target packages. The updated Dynamic
Forms, Report Forms and Tab packages also retain the loading fix below.

Run `node tests\rowNavigation.test.js` for discovery and focus regressions.
On SE and Online test pages, verify both pickers with Tab and other repository
controls, duplicate titles, existing saved targets, late-loading controls after
refresh, and hidden-target errors. Confirm navigation does not switch tabs,
republish row selection or discard editing values. Local tests use simulated
page hosts and do not establish target-farm deployment acceptance.

## November 5, 2026 Tab/forms loading fix

Dynamic Forms and Report Forms no longer rewrite their Tab-exclusion attribute
when its value is unchanged. Tab ignores attribute notifications that do not
change exclusion, and both forms ignore repeated activation notifications with
the same state. This breaks a render feedback loop that could contribute to
repeated loading on the initially selected tab. The October theme-loading fix
remains in place; hidden forms still initialize only when activated.

| Component | Solution and feature version | Deployment package |
|---|---|---|
| Dynamic Forms | `1.0.0.117` | [sps-dynamic-form.sppkg](DynamicForms/sharepoint/solution/sps-dynamic-form.sppkg) |
| Report Forms | `1.0.0.88` | [sps-report-forms.sppkg](ReportForms/sharepoint/solution/sps-report-forms.sppkg) |
| Tab | `3.1.0.38` | [sps-tabs.sppkg](Tab/sharepoint/solution/sps-tabs.sppkg) |

Run `node tests\formTabActivation.test.js` and
`node tests\themeLifecycle.test.js` for lifecycle regressions. Build and deploy
all three updated packages using the [deployment procedure](docs/Deployment.md).
On the target SE farm and an Online test page, check initial loading without
clicking a tab, first activation of hidden forms, switching away and back with
unsaved values, repeated theme notifications, and toggling **Exclude from tabs**
in edit mode. Test both section-mode and web-part-mode Tabs. Repeated Tab
discovery/form loading messages should settle without user interaction.
Local checks do not confirm the disconnected customer's exact loading stall
or replace these deployment acceptance checks.

## October 26, 2026 theme-loading fix

SharePoint Online can notify a web part of its theme before properties, the DOM,
or `onInit` are ready. Eleven controls had callbacks that rendered at this stage,
which could leave them blank. They now cache the theme and wait for the first
normal render before processing later theme-driven renders or property-pane
refreshes. Dynamic Forms also applies cached theme CSS during normal rendering.
Manual styling and existing site-theme choices are unchanged.

Updated solution and feature versions:

| Component | Version | Deployment package |
|---|---|---|
| Tiles | `2.1.0.22` | [sps-tiles.sppkg](Tiles/sharepoint/solution/sps-tiles.sppkg) |
| Accordion | `1.0.0.23` | [sps-accordion.sppkg](Accordion/sharepoint/solution/sps-accordion.sppkg) |
| Calendar | `1.1.0.42` | [sps-calendar.sppkg](Calendar/sharepoint/solution/sps-calendar.sppkg) |
| Contact | `3.1.0.21` | [sps-contacts.sppkg](Contact/sharepoint/solution/sps-contacts.sppkg) |
| Dynamic Forms | `1.0.0.114` | [sps-dynamic-form.sppkg](DynamicForms/sharepoint/solution/sps-dynamic-form.sppkg) |
| Form Navigator | `1.0.0.5` | [sps-form-navigator.sppkg](FormNavigator/sharepoint/solution/sps-form-navigator.sppkg) |
| Grid Control | `1.0.0.93` | [sps-grid-control.sppkg](GridControl/sharepoint/solution/sps-grid-control.sppkg) |
| LinkButton | `2.0.2.16` | [sps-linkbutton.sppkg](LinkButton/sharepoint/solution/sps-linkbutton.sppkg) |
| Marquee | `2.1.0.26` | [sps-marquee.sppkg](Marquee/sharepoint/solution/sps-marquee.sppkg) |
| Search Control | `1.0.0.15` | [sps-search-control.sppkg](SearchControl/sharepoint/solution/sps-search-control.sppkg) |
| Tab | `3.1.0.37` | [sps-tabs.sppkg](Tab/sharepoint/solution/sps-tabs.sppkg) |

Carousel, Event Registration, List Control, Print Control, and Report Forms
already guard this lifecycle stage and need no additional change for this fix.
The shared regression suite covers all 16 theme callbacks, including repeated
early notifications and theme updates after the first render:

```powershell
node tests\themeLifecycle.test.js
node tests\tiles.test.js
```

Build and redeploy each affected package from its component directory with
`gulp bundle --ship` and `gulp package-solution --ship`. Replace the package in
the app catalog, deploy it, apply any offered site-app upgrade, and reload the
page. Check the version shown in the property pane, then verify Tiles and other
affected controls on a published SharePoint Online page and after a site-theme
change. Local tests do not replace this live deployment check.

Tiles `2.1.0.22` also prevents the collection editor from saving and closing
while a new or existing tile is missing a required Title or URL. See the
[Tiles guide](Tiles/README.md) for its validation and draft-row behavior.

## October 14, 2026 customer update

Fifteen configurable web parts now support **Manual styling**, **Site theme only**, and **Site theme with overrides**. Manual styling remains the backward-compatible default. Grid Control, List Control, Dynamic Forms, and Report Forms also include metadata-freshness improvements for SharePoint columns and choice options.

See [Customer Update - October 14, 2026](CUSTOMER-UPDATE-2026-10-14.md) for customer impact, versions, package names, and deployment checks.

## Components

| Component | Type | Summary | Detailed guide |
|---|---|---|---|
| [Accordion](#accordion) | Web Part | Collapsible list-driven content sections | [Accordion/README.md](Accordion/README.md) |
| [BannerClock](#bannerclock) | Application Customizer | Centrally configured world-clock banner | [BannerClock/README.md](BannerClock/README.md) |
| [Calendar](#calendar) | Web Part | Multi-source calendar with recurrence, rules, details, and dynamic data | [Calendar/README.md](Calendar/README.md) |
| [Carousel](#carousel) | Web Part | Auto-playing image carousel from a library | [Carousel/README.md](Carousel/README.md) |
| [Contact](#contact) | Web Part | Filterable staff/contact directory cards | [Contact/README.md](Contact/README.md) |
| [Dynamic Forms](#sharepointdform-dynamic-forms) | Web Part | No-code list form designer and runtime | [DynamicForms/README.md](DynamicForms/README.md) |
| [Event Registration](EventRegistration/README.md) | Web Part | Event registration, restricted rosters, training assignments, participant history and organizer reporting | [EventRegistration/README.md](EventRegistration/README.md) |
| [Flow Control](#flow-control) | Web Part | Ordered HTTP automation after confirmed item operations or manual invocation | [FlowControl/README.md](FlowControl/README.md) |
| [Form Navigator](#form-navigator) | Web Part | Grouped direct navigation across Dynamic Forms and Report Forms | [FormNavigator/README.md](FormNavigator/README.md) |
| [Full Width Control](#full-width-control) | Web Part | Expands the containing page section | [FullWidthControl/README.md](FullWidthControl/README.md) |
| [GridControl](#gridcontrol) | Web Part | Designer-configured editable list grid | [GridControl/README.md](GridControl/README.md) |
| [LinkButton](#linkbutton) | Web Part | Styled hyperlink button with optional image | [LinkButton/README.md](LinkButton/README.md) |
| [ListControl](#listcontrol) | Web Part | Sortable/filterable list table and item selector | [ListControl/README.md](ListControl/README.md) |
| [Marquee](#marquee) | Web Part | Static or list-driven scrolling announcements | [Marquee/README.md](Marquee/README.md) |
| [PrintControl](#print-control) | Web Part | Prints page content without SharePoint chrome | [PrintControl/README.md](PrintControl/README.md) |
| [Report Forms](#report-forms) | Web Part | Read-only report for a selected list item | [ReportForms/README.md](ReportForms/README.md) |
| [ScriptEditor](#script-editor) | Web Part | Trusted custom HTML and JavaScript host | [ScriptEditor/README.md](ScriptEditor/README.md) |
| [SearchControl](#search-control) | Web Part | Simple or advanced filtering for connected List Control and Grid Control instances | [SearchControl/README.md](SearchControl/README.md) |
| [Solution Manager](#solution-manager) | Web Part | Versioned solution design, reviewed provisioning, content transfer and portable datasets | [SolutionInfrastructure/README.md](SolutionInfrastructure/README.md) |
| [Tab](#tab) | Web Part | Tabbed organization for sections or web parts | [Tab/README.md](Tab/README.md) |
| [Tiles](#tiles) | Web Part | Responsive clickable navigation tiles | [Tiles/README.md](Tiles/README.md) |

---

## Accordion

Displays collapsible accordion sections populated dynamically from a SharePoint list. Each list item becomes an accordion section, with the header and body content mapped from selected list columns. Content is rendered as HTML (surrounding paragraph tags are stripped). Supports two interaction modes: single-selection (radio-button behavior, only one section open at a time) and multiple-selection (checkbox behavior, multiple sections open simultaneously).

### Properties

**Data Source & Mapping**
| Property | Label | Description |
|---|---|---|
| `listName` | List | SharePoint list to pull accordion data from (populated with non-hidden lists) |
| `itemName` | Header | List column used as the header/title of each accordion section |
| `itemContent` | Content | List column used as the body/content of each accordion section |

**Behavior**
| Property | Label | Description |
|---|---|---|
| `optionChoice` | Accordion Style | Interaction mode: "Single" (radio buttons, one section open at a time) or "Multiple" (checkboxes, several open at once) |

**Header Styling**
| Property | Label | Description |
|---|---|---|
| `headerBackgroundColor` | Header Background Color | Background color applied to each accordion section's header/label |
| `headerTextColor` | Header Text Color | Text color applied to each accordion section's header/label |
| `headerFontBold` | Header Bold Text | Toggles bold font weight on the header text |

**Content Styling**
| Property | Label | Description |
|---|---|---|
| `contentBackgroundColor` | Content Background Color | Background color applied to each accordion section's content panel |
| `contentTextColor` | Content Text Color | Text color applied to each accordion section's content panel |
| `contentFontBold` | Content Bold Text | Toggles bold font weight on the content text |

**Font Settings**
| Property | Label | Description |
|---|---|---|
| `fontFamily` | Font Family | Font family applied to both header and content text (Segoe UI, Arial, Trebuchet MS, Georgia, Times New Roman, Courier New) |
| `fontStyle` | Font Style | Font style applied to both header and content text (Normal, Italic, Oblique) |

**Advanced**
| Property | Label | Description |
|---|---|---|
| `overrideCssUrl` | Override CSS URL | Optional external stylesheet URL loaded after the web part's own CSS to override component styles |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for configuration and list loading |

---

## BannerClock

An SPFx **Application Customizer** (extension), not a web part — display name **KM World Clock**. Injects a world-clock banner showing live, auto-updating time for one or more timezones/locations across the top (and optionally bottom) of classic and modern SharePoint pages. Clocks can render in digital and/or analog format. Configuration (timezones, format, header/footer content) is data-driven from a SharePoint list and JSON settings files in Site Assets, so the display can be updated centrally without redeploying code.

### Properties

**Extension**
| Property | Description |
|---|---|
| `rootUrl` | Root site URL where the central configuration files are stored, enabling tenant-wide configuration from one location |

**Display & Format** (from `settings.txt` / `ISettings`)
| Property | Description |
|---|---|
| `digitalOnly` | When `true`, shows only the digital clock; when `false`, shows both digital and analog clocks |
| `hour12` | When `true`, uses 12-hour time (AM/PM); when `false`, uses 24-hour time |
| `displayDay` | When `true`, shows the weekday name alongside the time |

**Data**
| Property | Description |
|---|---|
| `spList` | Name of the SharePoint list containing timezone/location data (requires `Title` and `Timezone` columns) |

**Page Element Placeholders** (target DOM element IDs for injection)
| Property | Description |
|---|---|
| `ClassicBannerId` | Element ID where the banner renders on classic SharePoint sites |
| `ClassicFooterId` | Element ID where the footer renders on classic SharePoint sites |
| `ModernBannerComId` | Element ID for the banner on modern communication sites |
| `ModernFooterComId` | Element ID for the footer on modern communication sites |
| `ModernBannerTeamId` | Element ID for the banner on modern team sites |
| `ModernFooterTeamId` | Element ID for the footer on modern team sites |

---

## Calendar

Displays events from multiple SharePoint Events lists or lists with calendar views in a full interactive calendar powered by the free, MIT-licensed FullCalendar library. It supports month, week, day, and agenda-style list views; SharePoint recurring events; field-based swim lanes; event filtering and conditional styling; an in-place details panel; configurable target pages; and dynamic-data connections to SharePoint Dynamic Form.

### Properties

| Property | Label | Description |
|---|---|---|
| `dataSources` | Manage data sources | Ordered Events/calendar-view lists with date mappings, source colors, and target pages |
| `listName` | Events list | Legacy single-list fallback retained for existing configurations |
| `defaultView` | Default view | `dayGridMonth`, `timeGridWeek`, `timeGridDay`, or `listWeek` |
| `showWeekends` | Show weekends | Shows or hides Saturday and Sunday |
| `calendarHeight` | Calendar height | Calendar height in pixels |
| `enableSwimlanes` | Use swim lanes | Groups events into horizontal lanes using a selected field and a 7, 14, or 30 day range |
| `filterJson` | Event filters | Conditions created in the filter designer, with static values or user/date expressions |
| `conditionalStyleJson` | Conditional event styles | Priority-based color and typography rules, optionally scoped to one source |
| `enableEventDetails` | Show event details | Opens a configurable in-place details panel when an event is selected |
| `showLinkToItem` | Open the selected event | Opens the default display form or a discovered Site Pages/publishing Pages target |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for calendar and event loading |

Each data source can use its own background color. Conditional rules override source styling, and selected-event styling has the highest priority. Calendar publishes the selected SharePoint item ID and `view` mode so a Dynamic Form web part can display the selected event without leaving the page. See [Calendar/README.md](Calendar/README.md) for recurrence behavior, details-field configuration, filter expressions, conditional-style JSON, and appearance controls.

---

## Carousel

Displays a full-width, auto-playing image slider sourced from a SharePoint document or picture library. Images are sorted by an optional slide order (falling back to library item order), and support optional titles, click-through links, and date-based expiration/visibility columns — none of which are required, so the web part works against a plain library with only image files. Features auto-play with pause-on-hover, configurable slide/transition timing, adjustable dimensions, circular or square image display, and responsive image scaling.

### Properties

| Property | Label | Description |
|---|---|---|
| `carouselSlideLibrary` | Select Carousel Library | Document library that contains the carousel slide images (required) |
| `carouselWidth` | Carousel Width | Width of the carousel container in pixels (default: 500) |
| `carouselHeight` | Carousel Height | Height of the carousel container in pixels; `0` enables dynamic height based on image aspect ratio (default: 0) |
| `carouselBackgroundColor` | Carousel Background Color | Background fill color of the carousel (supports alpha transparency) |
| `carouselSlideInterval` | Slide Interval | How long each slide displays before auto-advancing, in milliseconds (default: 5000) |
| `carouselTransitionInterval` | Transition Interval | Duration of the fade/slide transition animation between slides, in milliseconds (default: 1500) |
| `imageIsCircle` | Display images in a circle | Renders slide images as circles instead of rectangles |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for image loading and carousel behavior |

---

## Contact

Displays a filterable, customizable directory of personnel/contacts organized by organizational hierarchy (directorate, division, branch, group). Supports two data sources: a SharePoint list, or inline custom contact entries authored directly in the property pane. Renders contact cards with configurable photo shape (square, rounded, or circle), job title, name, email, phone, VOIP info, and biography links, with configurable header/title colors, fonts, and styling.

### Properties

**List Configuration**
| Property | Label | Description |
|---|---|---|
| `propertyCheckbox` | Use Existing List | Toggle between a SharePoint list and inline custom contact data |
| `ContactsListId` | Select a list | SharePoint list containing contact data (shown when "Use Existing List" is checked) |
| `customList` | Enter Contacts data with BIO Links and Pictures | Inline table of contacts: Job Title, Full Name and Rank, Email, Phone Number, Link to Biography, Link to Image, Display Photo, VOIP, Group, Display Order (shown when "Use Existing List" is unchecked) |

**Column Mapping** (when using a SharePoint list)
| Property | Label | Description |
|---|---|---|
| `titleField` | Select Job Title Column | List column mapped to Job Title |
| `directorateField` | Select Directorate Column | List column mapped to Directorate (used for filtering) |
| `divisionField` | Select Division Column | List column mapped to Division (used for hierarchical filtering) |

**Filtering & Selection**
| Property | Label | Description |
|---|---|---|
| `directorate` | Directorate | Filter contacts by selected directorate |
| `division` | Division | Filter contacts by division within the selected directorate |

**Appearance & Styling**
| Property | Label | Description |
|---|---|---|
| `PersonnelPanelHeaderBackColor` | Panel Header Background Color | Contact card header background color (default: `#8A1717`) |
| `PersonnelPanelHeaderTextColor` | Panel Header Text Color | Contact card header text color (default: `#FAFAFA`) |
| `headerFontFamily` | Header Font Family | Font family used for the contact card header text |
| `headerFontStyle` | Header Font Style | Font style for the header text: `normal`, `italic`, or `oblique` |
| `headerFontBold` | Bold Header Text | Renders the header text in bold |
| `headerAlignment` | Header Text Alignment | Header text alignment: `left`, `center`, or `right` |
| `headerTopCorners` | Header Top Corners | Header panel top corners: `rounded` or `squared` |
| `tileTitleColor` | Tile Title Color | Job title text color on each contact tile |
| `titleFontFamily` | Title Font Family | Font family used for the tile job title text |
| `titleFontStyle` | Title Font Style | Font style for the tile job title text |
| `titleFontBold` | Bold Title Text | Renders the tile job title text in bold |
| `tileInfoBackgroundColor` | Tile Info Background Color | Background color behind the name/email/phone info area of each contact tile |
| `imageWidth` | Image Diameter (ex:150, no px or %) | Size of contact photos, in pixels |
| `imageShape` | Image Shape | Shape of contact photos: `square`, `rounded`, or `circle` |
| `overridecss` | Override CSS URL | URL to a custom stylesheet that overrides web part styling |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for contact, record, and image loading |

---

## LinkButton

Renders a styled hyperlink displayed as a button (**SPS Link Button**). In addition to text, target URL, and alignment, it supports configurable shape, colors, typography, dimensions, an optional image icon, and an external override stylesheet. Client-side validation blocks HTML injection and limits button text to 50 characters.

### Properties

| Property | Label | Description |
|---|---|---|
| `description` | Button Title | Text displayed on the button (max 50 characters; validated against HTML injection) |
| `Link` | Link | Target URL the button navigates to when clicked (requires a valid URL) |
| `Align` | Align Button | Horizontal alignment of the button: `left`, `center`, or `right` |
| `buttonShape` | Button shape | Square or rounded corners (default: `rounded`) |
| `buttonBackgroundColor` / `buttonFontColor` | Button colors | Background and text colors |
| `fontFamily` / `fontStyle` / `fontBold` / `fontSize` | Typography | Font family, style, weight, and CSS size |
| `buttonHeight` / `buttonWidth` | Dimensions | CSS height and width (defaults: `5vh` and `200px`) |
| `showIcon` | Show icon | Displays an optional image icon |
| `iconImageUrl` / `iconSize` / `iconPosition` | Icon settings | Image URL, CSS size, and left/right placement |
| `overrideCssUrl` | Override CSS URL | Optional external stylesheet URL |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console validation and rendering details |

> Note: Teams tab icon assets exist in the `teams/` folder, but there is no functional Teams tab implementation.

---

## GridControl

An independent SPFx solution derived from ListControl for editing SharePoint items directly in a grid. It preserves list/view selection, sorting, filtering, pagination, conditional styling, target-page discovery, and dynamic-data publication, and adds **+ Add row**, row-level inline editing with Save/Cancel, and checkbox-based bulk deletion. Text, multiline, numeric, Boolean, choice, multi-choice, date/time, and URL fields use type-appropriate controls and save through SharePoint REST.

Use **Open Grid Designer** in the property pane to add and order SharePoint fields and configure each column's label, width, storage-compatible editor, visibility, required/read-only state, defaults, and validation. List-required fields cannot be made optional. Column help appears on hover using the SharePoint field description first and the designer description only as a fallback. Control choices are restricted by the underlying SharePoint field type, while text-backed fields can safely opt into text, multiline, or number controls. Validation includes contextual length/range/pattern rules plus Dynamic Form-compatible cross-field expressions and helper functions. The three-pane designer stores a SharePoint Dynamic Form-compatible schema internally while intentionally omitting form containers, steps, and wizard layout. The selected view supplies fallback display columns until a grid design is saved. Dynamic Form also recognizes GridControl as a source for selected item ID and mode.

See [GridControl/README.md](GridControl/README.md) for the copied feature baseline and build commands.

---

## ListControl

Displays SharePoint list data as a sortable, filterable table (**SPS List Control**) with support for multiple list views, pagination, and consuming/producing SPFx dynamic data. It provides toolbar actions to create/view/edit/delete items (typically paired with the [SharePointDForm](#sharepointdform-dynamic-forms) web part for the actual add/edit UI), and supports conditional formatting rules that apply colors, fonts, and alignment to rows or specific columns based on field-value conditions. The selected item ID and requested New/Edit/View mode can be exposed as dynamic data for other web parts to consume.

### Properties

**Data Source & Display**
| Property | Label | Description |
|---|---|---|
| `instanceName` | Web part name | Identifies this List Control for Dynamic Form web part connections (leave blank for default) |
| `listName` | SharePoint list | List to display |
| `viewId` | Default view | View of the list to show initially |
| `viewColumns` | View columns | Ordered collection of internal field name, display name, and optional CSS width; use Move up/Move down to set display order |
| `pageSize` | Items per page | Number of items per page (`0` or blank shows all items) |

Selecting a list or view rebuilds `viewColumns` from the SharePoint view's field order. Blank widths use automatic sizing, and an empty collection falls back to the selected view's fields.

**View & Navigation**
| Property | Label | Description |
|---|---|---|
| `showViewSelector` | Show view label and dropdown | Show/hide the view selector dropdown in the toolbar |
| `linkTargetPageUrl` | Link target page | Default list display form or an `.aspx` page discovered from Site Pages and publishing Pages; saved custom URLs remain available |
| `linkTargetIdParam` | Link target ID parameter | Query parameter name used to pass the item ID (default: `itemid`) |
| `showLinkToItem` | Show Link to Item | Enable/disable linking to item details on another page |
| `includeReturnUrlParam` | Include return URL parameter | Adds a return URL parameter so the target page can navigate back |

**Button Visibility**
| Property | Label | Description |
|---|---|---|
| `showRefresh` | Show Refresh button | Show/hide the refresh button |
| `showAdd` | Show Add button | Show/hide the new item button |
| `showEdit` | Show Edit button | Show/hide the edit item button |
| `showView` | Show View button | Show/hide the view item details button |
| `showDelete` | Show Delete button | Show/hide the delete item button |

**Body Text Styling**
| Property | Label | Description |
|---|---|---|
| `bodyTextColor` | Body text color | Text color in table data cells |
| `bodyFontFamily` | Body font family | Font family for table data cells |
| `bodyFontSize` | Body font size | Font size for table data cells (12px–20px) |
| `bodyFontStyle` | Body font style | Font style for table data cells (normal, italic, oblique) |
| `bodyTextAlign` | Body text alignment | Text alignment in table data cells |
| `bodyFontBold` | Body text bold | Bold text in table data cells |

**Selected Row Styling**
| Property | Label | Description |
|---|---|---|
| `selectedTextColor` | Selected row text color | Text color for the selected row |
| `selectedBackgroundColor` | Selected row background color | Background color for the selected row |
| `selectedFontStyle` | Selected row font style | Font style applied to the selected row |
| `selectedFontBold` | Selected row text bold | Bold text for the selected row |

**Table Header Styling**
| Property | Label | Description |
|---|---|---|
| `headerTextColor` | Header text color | Column header text color |
| `headerBackgroundColor` | Header background color | Table header row background color |
| `headerFontFamily` | Header font family | Font family for column headers |
| `headerFontSize` | Header font size | Font size for column headers |
| `headerFontStyle` | Header font style | Font style for column headers |
| `headerTextAlign` | Header text alignment | Text alignment in column headers |
| `headerFontBold` | Header text bold | Bold column header text |

**Table Structure & Borders**
| Property | Label | Description |
|---|---|---|
| `tableBackgroundColor` | Table background color | Background color of the entire table |
| `tableBorderColor` | Table border color | Table border color |
| `tableBorderWidth` | Table border width | Thickness of table borders (0px–5px) |
| `tableRowLineWidth` | Table row line width | Thickness of horizontal lines between rows (0–10px) |
| `tableCornerStyle` | Table corner style | Square or rounded corners |
| `tableCornerRadius` | Table corner radius | Radius for rounded corners (0–40px) |
| `alternateRowShading` | Alternate row shading | Enable alternating row background colors |
| `alternateRowShadingColor` | Alternate row shading color | Background color for alternating rows |

**Web Part Container Styling**
| Property | Label | Description |
|---|---|---|
| `webpartBackgroundColor` | Web part background color | Background color of the web part container |
| `webpartBorderColor` | Web part border color | Border color of the web part container |
| `webpartBorderWidth` | Web part border width | Border width of the web part container (0–20px) |
| `cornerStyle` | Corner style | Square or rounded corners for the web part |
| `cornerRadius` | Corner radius | Radius for rounded corners on the web part (0–40px) |

**Button Styling**
| Property | Label | Description |
|---|---|---|
| `buttonTextColor` | Button text color | Text color on action buttons |
| `buttonBackgroundColor` | Button background color | Background color of action buttons |
| `buttonFontFamily` | Button font family | Font family for button labels |
| `buttonFontSize` | Button font size | Font size for button labels |
| `buttonFontStyle` | Button font style | Font style for button labels |
| `buttonFontBold` | Button text bold | Bold button text |
| `buttonCornerStyle` | Button corner style | Square or rounded button corners |
| `buttonCornerRadius` | Button corner radius | Radius for rounded button corners (0–40px) |

**Preset Filtering**
| Property | Label | Description |
|---|---|---|
| `filterJson` | Preset filter JSON | JSON array of filter conditions applied before user filters |
| `filterDesignerField` | Filter field | Field selected in the filter designer UI |
| `filterDesignerOperator` | Operator | Comparison operator (`eq`, `ne`, `contains`, `notcontains`, `startswith`, `endswith`, `gt`, `ge`, `lt`, `le`) |
| `filterDesignerLogical` | Logical | Logical connector between conditions (`AND`/`OR`) |
| `filterDesignerValueType` | Value type | Static value or expression (e.g., `today`, `me`, `date(-3)`) |
| `filterDesignerValue` | Value/Expression | The filter value or expression to compare against |
| `filterDesignerSelectedIndex` | Existing conditions | Condition to load, edit, or remove |
| `filterDesignerLookupPick` | Select item | Item picker for lookup-field filter conditions |

**Conditional Styling**
| Property | Label | Description |
|---|---|---|
| `conditionalStyleJson` | Conditional style JSON | JSON array of rules that style rows/columns based on conditions |
| `conditionalStyleRuleName` | Rule name | Identifier for the conditional style rule |
| `conditionalStyleScope` | Apply style to | Scope of the rule: row or column |
| `conditionalStyleApplyField` | Target column | Column to style (required when scope is column) |
| `conditionalStyleConditionField` | Condition field | Field evaluated for the styling condition |
| `conditionalStyleConditionOperator` | Condition operator | Comparison operator (`eq`, `ne`, `contains`, `notcontains`, `startswith`, `endswith`, `gt`, `ge`, `lt`, `le`) |
| `conditionalStyleConditionLogical` | Condition logical | Logical connector for multiple conditions (`AND`/`OR`) |
| `conditionalStyleConditionValueType` | Value type | Static value or expression |
| `conditionalStyleConditionValue` | Condition value/Expression | Value or expression to compare against |
| `conditionalStyleEnabled` | Enable this rule | Enable/disable the rule without deleting it |
| `conditionalStylePriority` | Priority | Rule priority (lower number = higher priority) |
| `conditionalStyleSelectedIndex` | Existing conditions | Rule to load, edit, or remove |
| `conditionalStyleBackgroundColor` | Background color override | Row/cell background color when the condition matches |
| `conditionalStyleForegroundColor` | Foreground color override | Text color when the condition matches |
| `conditionalStyleFontFamily` | Font family override | Font family when the condition matches |
| `conditionalStyleFontSize` | Font size override | Font size when the condition matches |
| `conditionalStyleFontStyle` | Font style override | Font style when the condition matches |
| `conditionalStyleFontWeight` | Font weight override | Font weight when the condition matches |
| `conditionalStyleTextAlign` | Text align override | Text alignment when the condition matches |
| `conditionalStyleLookupPick` | Select item | Item picker for lookup-field conditions |

**Diagnostics**
| Property | Label | Description |
|---|---|---|
| `enableDiagnostics` | Enable diagnostics logging | Enables console logging for debugging and troubleshooting |

---

## Marquee

Displays a scrolling announcement ticker (**SPS Marquee**) rendered as an animated bar, typically positioned above the Suite Navigation. Ideal for broadcasting company-wide announcements or news items. Supports Microsoft Teams tab deployment.

### Properties

**Content/Text**
| Property | Label | Description |
|---|---|---|
| `description` | Scrolling Text | Announcement text to scroll (max 250 characters, no HTML tags) |
| `listName` | List | Optional SharePoint list containing dynamic announcements |
| `messageField` | Message column | Column containing message text; list values are rendered as plain text |
| `messageDuration` | Seconds to show each message | Time before advancing to the next list message (default: 8) |

**Style/Appearance**
| Property | Label | Description |
|---|---|---|
| `marqueeBackColor` | Announcements Background Color | Background color of the marquee bar (supports alpha transparency) |
| `marqueeTextColor` | Announcements Text Color | Text color of the scrolling announcement (supports alpha transparency) |
| `fontFamily` / `fontSize` / `fontStyle` / `fontBold` | Typography | Announcement font settings |
| `marqueeHeight` | Marquee height | CSS height/minimum height (default: `32px`) |
| `scrollSpeed` | Scroll speed | Seconds per complete pass; lower is faster (default: 50) |
| `scrollDirection` | Scroll direction | Left or right |

**Behavior/Status**
| Property | Label | Description |
|---|---|---|
| `marqueeActive` | Active | Enable/disable display of the marquee announcement |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for message loading and rendering |

---

## SharePointDForm (Dynamic Forms)

**Dynamic Forms** is a no-code visual form builder and runtime for SharePoint lists. It supports 15+ field types (text, number, date/time, choice, multi-select, lookup, person, taxonomy, image, URL, attachment, rich text, and more), conditional field visibility/required/read-only rules, multi-step wizard forms with progress indicators, advanced validation with custom expressions, default value assignment, filtering to resolve which record to load, permission-based access control, and New/Edit/View modes. Forms can redirect on submit/cancel, support custom button styling and label positioning, and consume selected item IDs and modes from [ListControl](#listcontrol), [GridControl](#gridcontrol), or [Calendar](#calendar).

### Properties

**List & Schema Configuration**
| Property | Label | Description |
|---|---|---|
| `listName` | SharePoint list | Target list for the form |
| `mode` | Form mode | New (create), Edit (update), or View (read-only) |

**Item/Record Resolution**
| Property | Label | Description |
|---|---|---|
| `useItemId` | Use fixed item ID | Use a static item ID instead of dynamic resolution |
| `itemId` | Item ID | Fixed record ID to open directly (optional) |
| `itemIdQueryParam` | Item ID query parameter | URL query parameter to read the item ID from (default: `itemid`) |
| `dynamicPreferredSourceInstanceId` | Dynamic Item ID (from another web part) | Connects to a ListControl, GridControl, or Calendar instance to receive a record ID dynamically |

**Dynamic Data Source & Field Targeting**
| Property | Label | Description |
|---|---|---|
| `useDynamicItemIdAsItemId` | Use dynamic ID as form item ID | ON: dynamic value is used as the record ID to load/edit; OFF: dynamic value only populates a field |
| `dynamicItemTargetField` | Parent lookup column | Lookup column to populate with the selected ListControl, GridControl, or Calendar item ID |
| `dynamicItemMode` | Dynamic Mode (new/edit/view) | Form mode sourced from another web part |
| `dynamicItemModeReference` | Dynamic mode reference | Reference string for the dynamic mode source |
| `dynamicItemIdReference` | Dynamic item ID reference | Reference string for the dynamic ID source |

**Record Filtering**
| Property | Label | Description |
|---|---|---|
| `useDynamicValueAsFilter` | Use dynamic value to find record (filter mode) | ON: searches for a record where a column equals the dynamic value; OFF: dynamic value only used as a field value |
| `filterJson` | Record filter JSON | JSON array of filter conditions to find the record to edit/view (supports lookup, choice, text, number, boolean fields and dynamic values) |

**Filter Designer** (UI builder for `filterJson`)
| Property | Label | Description |
|---|---|---|
| `filterDesignerField` | Filter field | Field selector for building a filter condition |
| `filterDesignerType` | Field type | Data type of the filter field (text, number, lookup, boolean, datetime) |
| `filterDesignerOperator` | Operator | Comparison operator: `eq`, `ne`, `gt`, `ge`, `lt`, `le`, `contains`, `startswith`, `endswith` |
| `filterDesignerLogical` | Join with previous | Logical operator to chain conditions: `AND`/`OR` |
| `filterDesignerValueSource` | Value source | Dynamic value, static value, or expression |
| `filterDesignerValue` | Static value / Expression | Static value or expression (e.g., `today`, `date(-3)`, `me.email`) |
| `filterDesignerLookupPick` | Selected lookup item | Helper for selecting a lookup item ID to use in the filter |
| `filterDesignerSelectedIndex` | Existing conditions | Selects an existing filter condition to manage |

**Permissions & Access Control**
| Property | Label | Description |
|---|---|---|
| `permissionBaseLookupField` | Column to base permissions on | Lookup field that determines whether the user can access the form |
| `permissionScope` | Permission scope | List (check list permissions) or Item (check specific item permissions) |
| `permissionScopeItemId` | Permission scope item ID | Specific item ID used for item-level permission checks |
| `permissionScopeLookupPick` | Selected permission item | Helper for selecting the permission reference item |
| `permissionDeniedMessage` | Permission denied message | Form-designer message used consistently for form-list, lookup-list, lookup-item, and blocked-submit denials |

**Recent Field Controls**

- Fields are enabled by default and can be visibly disabled per field without changing configured/default values.
- Field labels support Top and Left; Boolean labels additionally support Bottom and Right.
- Boolean fields show no automatic Yes/No text. Optional **Checkbox text** can be configured beside the checkbox.
- DateTime fields support Date Only, Date and Time, and Time Only formats.
- Date and Time / Time Only fields support UTC (default) or Local browser time interpretation. Existing forms needing browser-local behavior should explicitly select Local.
- Permission-denied UI defaults to “You do not have permission to access or modify this record.” Detailed permission-source diagnostics remain console-only.

**Buttons & Submit Behavior**
| Property | Label | Description |
|---|---|---|
| `addSubmitButtonLabel` | Add button text | Submit button text in New mode (default: "Add") |
| `editSubmitButtonLabel` | Edit button text | Submit button text in Edit mode (default: "Save") |
| `submitButtonLabel` | Submit button text | Generic submit button text (default: "Submit") |
| `showCancelButton` | Show cancel button | Show/hide the cancel button |
| `cancelButtonLabel` | Cancel button text | Text for the cancel button (default: "Cancel") |
| `cancelRedirectUrl` | Redirect URL after cancel | URL to navigate to on cancel (leave empty to reset the form) |
| `submitRedirectUrl` | Redirect URL after submit | URL to navigate to after successful submission (leave empty to show a success message) |
| `onSubmitMessage` | Submit success message | Message shown after successful submission (default: "Form submitted successfully!") |

**Button Styling**
| Property | Label | Description |
|---|---|---|
| `buttonTextColor` | Button text color | Button text color (default: `#000000`) |
| `buttonBackgroundColor` | Button background color | Button background color (default: `#f0f0f0`) |
| `buttonBorderColor` | Button border color | Button border color (default: `#f0f0f0`) |
| `buttonBorderWidth` | Button border width | Border width in pixels (0–10, default: 1) |
| `buttonFontFamily` | Button font family | Font family for button text (default: `inherit`) |
| `buttonFontSize` | Button font size | Font size in pixels (10–40, default: 14) |
| `buttonFontStyle` | Button font style | Normal or Italic (default: normal) |
| `buttonFontBold` | Button font bold | Bold button text (default: false) |
| `buttonCornerStyle` | Button corner style | Square or Rounded (default: square) |
| `buttonCornerRadius` | Button corner radius (px) | Radius for rounded corners (0–40, default: 4) |

**Form Display & Layout**
| Property | Label | Description |
|---|---|---|
| `labelPosition` | Label position | Field labels appear on Top or Left (default: top) |
| `showFieldDescription` | Show field description | Display field descriptions from the form schema (default: false) |

**Advanced Validation Rules**
| Property | Label | Description |
|---|---|---|
| `advancedValidationEnabled` | Enable advanced validation rules | Master toggle for the advanced validation engine (default: false) |
| `advancedValidationJson` | Validation rules JSON | JSON array of validation rules: `[{"expression":"...","message":"...","targetField":"InternalName(optional)"}]` |

**Advanced Validation Designer** (UI builder for `advancedValidationJson`)
| Property | Label | Description |
|---|---|---|
| `validationDesignerExpressionField` | Expression field selector | Field picker for building validation expressions |
| `validationDesignerExpression` | Expression | Validation logic expression using fields, operators, and functions |
| `validationDesignerMessage` | Validation message | Error message shown when validation fails |
| `validationDesignerTargetField` | Message target field (optional) | Field where the inline validation error displays |
| `validationDesignerExpressionTemplate` | Expression helper | Helper templates: `today()`, `now()`, `daysFromToday(n)`, `isEmpty()`, `hasValue()`, `between()`, operators (`==`, `!=`, `>`, `>=`, `<`, `<=`, `&&`, `\|\|`, `!`) |
| `validationDesignerOneClickTemplate` | One-click template | Quick templates for common validations: date range, required pair, conditional required |
| `validationDesignerSelectedIndex` | Existing rules | Selects an existing validation rule to manage |

**Default Values**
| Property | Label | Description |
|---|---|---|
| `defaultValuesJson` | Default values JSON (Add mode) | JSON object mapping field internal names to default values for New mode: `{"Category":"IT","IsActive":true,"DepartmentLookup":1}` |

**Default Values Designer** (UI builder for `defaultValuesJson`)
| Property | Label | Description |
|---|---|---|
| `defaultDesignerField` | Default field | Field selector for setting a default value |
| `defaultDesignerValueType` | Default value type | String, Number, Boolean, JSON, or Expression |
| `defaultDesignerValue` | Default value | The value to set as default |
| `defaultDesignerLookupPick` | Selected lookup item | Helper for selecting a lookup item ID to use as a default |
| `defaultDesignerSelectedField` | Existing defaults | Selects an existing default entry to manage |

**Diagnostics & Development**
| Property | Label | Description |
|---|---|---|
| `enableDynamicDiagnostics` | Enable dynamic diagnostics | Toggle diagnostic console logging for dynamic data sources and runtime behavior (default: true) |
| `formSchemaJson` | Form schema | JSON representation of the entire form structure (generated by the designer; not typically hand-edited) |

**Designer Mode**
| Property | Description |
|---|---|
| `isInDesignerMode` | Internal flag indicating whether the form is in visual designer editing mode |

> Note: Many JSON-backed properties (filter, validation, defaults, conditional styles) have companion "validate" buttons/result fields in the property pane for testing JSON before saving. Expressions support field references (`field("InternalName")`), date functions (`today()`, `date(n)`), and user context (`me`, `me.email`, `me.login`, `me.id`).

---

## Form Navigator

Coordinates multiple Dynamic Forms and Report Forms on the same modern page as grouped navigation. Targets can be organized into named categories, opened directly according to free/completed/sequential/preview policies, and styled as a vertical list, horizontal category navigation, or tree. Status icons identify active, completed, locked, and invalid targets; optional confirmation protects unsaved Dynamic Forms changes.

The navigator discovers compatible web parts through SPFx dynamic data and only controls instances selected in its Forms collection. Deploy Dynamic Forms `1.0.0.96` or later and Report Forms `1.0.0.65` or later as applicable. Report Forms remain read-only and retain their own item-selection configuration. See [FormNavigator/README.md](FormNavigator/README.md) for setup and appearance settings.

---

## Tab

Creates a tabbed interface control (**SPS Tabs**) for modern SharePoint pages and Teams, grouping either page Sections or individual Web Parts into tabs. Supports custom tab shape, fonts, colors, optional tab icons/images with positioning, and custom CSS overrides. Non-active tab content is hidden in view mode while remaining visible in edit mode. Works on modern SharePoint pages, Teams tabs, and Teams personal apps (not classic SharePoint).

> This folder also contains a separate `kmMarquee` web part (**SPS Marquee**) — a distinct scrolling-announcement component with its own text/background color properties and active toggle, not a duplicate. See [Marquee](#marquee) for the equivalent component maintained in its own project.

### Properties

**Tab Content & Management**
| Property | Label | Description |
|---|---|---|
| `collectionData` | Tabs | Collection defining each tab's title, text position (left/center/right), image URL, image position (left/right), and image-only display option |

**Tab Target & Mode**
| Property | Label | Description |
|---|---|---|
| `TabType` | Tab Area Type | Groups "Sections" or "WebParts" into tabs |

**Tab Shape & Layout**
| Property | Label | Description |
|---|---|---|
| `tabShape` | Tab Shape | "Rounded Top Corners" or "Squared" |
| `tabHeight` | Tab Height (px) | Tab height in pixels, 36–160 (default: 60) |
| `autoTabWidth` | Auto Size Width | Automatically calculate tab width |
| `tabWidth` | Tab Width (px) | Tab width in pixels, 60–400 (default: 120); disabled when Auto Size Width is on |

**Font & Text Styling**
| Property | Label | Description |
|---|---|---|
| `fontFamily` | Font | Font family (Segoe UI, Arial, Calibri, Verdana, Tahoma, Trebuchet MS, Georgia, Times New Roman, Courier New; default: Segoe UI) |
| `fontStyle` | Font Style | Normal, Italic, or Oblique (default: Normal) |
| `isBold` | Bold | Bold tab text |
| `fontSize` | Font Size (px) | Font size in pixels, 10–36 (default: 14) |

**Colors**
| Property | Label | Description |
|---|---|---|
| `selectedColor` | Active Tab Color | Active/selected tab highlight color (default: `#8A1717`) |
| `disableColor` | Inactive Tab Color | Inactive/unselected tab color (default: `#393939`) |

**Advanced Styling**
| Property | Label | Description |
|---|---|---|
| `overrideCSS` | Override CSS (URL of CSS) | URL to an external CSS file for custom tab styling |
| `useGlobalCSS` | Use Global CSS for Tabs | Applies a global SharePoint CSS override from `/tabs/css/tabsoverride.css` |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console details for tab-zone discovery and configuration |

---

## Tiles

Displays a responsive grid of clickable navigation tile cards (**SPS Tiles**). Tiles support normal and hover images, image-only modes, per-tile colors, configurable shapes and dimensions, typography, and instant/fade/directional-slide hover transitions. Shows placeholder messaging when no tiles are configured and supports Teams tab deployment.

### Properties

| Property | Label | Description |
|---|---|---|
| `collectionData` | Tile data | Ordered tile collection with title, URL, description, target, color, normal image settings, and hover image settings |
| `title` | — | Web part instance title displayed at the top of the component |
| `tileShape` | Shape | `squared`, `rounded`, or `round` |
| `backgroundColor` / `textColor` / `hoverColor` | Colors | Global tile, text, and hover colors; each tile may override its normal background |
| `hoverSameAsBackground` | Same hover color | Reuses the normal background color while hovering |
| `hoverTransition` | Mouse-over transition | `solid`, `fade`, or slide from top/bottom/left/right |
| `fontFamily` / `fontStyle` / `fontBold` / `fontSize` | Typography | Global tile text settings |
| `tileWidth` / `tileHeight` | Tile dimensions | Width and height in pixels (defaults: 140 × 140) |
| `enableDiagnostics` | Enable diagnostics logging | Enables browser-console tile rendering details |

---

## Full Width Control

**SPS Full Width Control** is a layout-only web part that expands its containing SharePoint section to the available page width. It has no configurable properties. The control displays a selectable marker while the page is being edited and collapses to an invisible, zero-height host in read mode.

### Usage and configuration

1. Place the control in the same section as the content that needs additional width.
2. Publish or preview the page and verify the section with and without the property pane visible.
3. Add one control to each section that should expand; neighboring sections remain unchanged.

Common uses include wide calendars, grids, list tables, reports, tile navigation, and carousels. See [FullWidthControl/README.md](FullWidthControl/README.md) for section behavior and limitations.

---

## Print Control

**SPS Print Control** creates a printable snapshot of the SharePoint page content area without site navigation or chrome. It automatically discovers the page canvas or accepts a custom CSS selector for a specific printable region.

### Key properties

| Property | Purpose |
|---|---|
| `contentSelector` | Optional CSS selector for the printable region |
| `buttonLabel` / `alignment` | Print command text and placement |
| Button color, font, border, and corner properties | Visual presentation of the print command |
| `enableDiagnostics` | Logs content discovery and print preparation |

Use it with Report Forms for individual records or with composed Calendar, List Control, and Grid Control report pages. Always verify browser print preview. See [PrintControl/README.md](PrintControl/README.md).

---

## Report Forms

**Report Forms** renders a SharePoint list item through the Dynamic Forms schema in a permanently read-only mode. The item can be fixed, supplied through a URL parameter, resolved by a filter, or received dynamically from Calendar, List Control, or Grid Control.

### Key properties

| Property | Purpose |
|---|---|
| `listName` | SharePoint list containing report records |
| `formSchemaJson` | Visual designer output for fields and layout |
| Item ID, query parameter, dynamic reference, and filter settings | Resolve the record displayed by the report |
| Full/fixed width and diagnostic settings | Control layout and troubleshooting |

An embedded List Control can display related records. Report Forms does not submit changes or transition into edit mode. See [ReportForms/README.md](ReportForms/README.md).

---

## Script Editor

**SPS Script Editor** hosts trusted custom HTML, CSS, and JavaScript on a page. Authors may enter code directly or load supported text/script files. Optional settings expose classic SharePoint page context and remove container padding for embedded layouts.

### Security and usage

- The manifest requires custom script and the web part executes unsanitized code.
- Restrict page editing and web-part configuration to trusted authors.
- Review scripts as code, never place secrets in page content, and use only trusted external assets.
- Test read/edit mode, navigation, and repeated rendering before publishing.

Use this control for approved legacy integrations or small internal embeds when a dedicated SPFx component is not available. See [ScriptEditor/README.md](ScriptEditor/README.md).

---

## Search Control

**SPS Search Control** connects to an SPS List Control or Grid Control through SPFx Dynamic Data and publishes filters addressed only to the selected target. It provides a compact search surface without duplicating the target control's list configuration.

- **Simple** mode searches one selected field or all compatible fields.
- **Advanced** mode supports multiple typed conditions joined with AND or OR.
- Choice and Boolean fields use fixed options; lookup and person options load on demand.
- Date and time fields use typed browser controls with configurable 12/24-hour display and minute increments.
- The optional Simple/Advanced mode selector is displayed as radio buttons in the top-right corner.
- Command buttons can display icons, icons with names, or names; icons are the default.

### Key properties

| Property | Purpose |
|---|---|
| `targetInstanceId` | Selects the List Control or Grid Control that receives the search state |
| `defaultMode` / `showModeToggle` | Sets the initial mode and whether users may switch between Simple and Advanced |
| `buttonDisplayMode` | Displays commands as icons, icons and names, or names |
| `searchOnType` / `minimumCharacters` / `debounceMilliseconds` | Controls automatic simple searching while typing |
| `timeDisplayFormat` / `timeMinuteIncrement` | Configures typed time values |
| Surface, text, accent, border, corner, and font properties | Controls the search surface appearance |
| `excludeFromTabs` / `overrideCssUrl` / `enableDiagnostics` | Provides integration, styling override, and troubleshooting options |

The connected List Control or Grid Control must be present on the same page and expose searchable field metadata. See [SearchControl/README.md](SearchControl/README.md).

---

## Common configuration

- **List access:** list-backed controls require visitors to have read access to every configured list, library, view, field, lookup source, and image location. Create/update/delete actions additionally require the corresponding SharePoint permissions.
- **Internal field names:** designers and JSON-backed rules refer to SharePoint internal names. Recheck mappings after changing a list, view, or schema.
- **Designer-managed JSON:** use the Calendar, Dynamic Forms, Grid Control, and List Control designers for filters, styles, schemas, defaults, and validation. Hand-edit JSON only when migrating a reviewed advanced configuration.
- **Dynamic data:** give List Control and Grid Control instances meaningful names. Connect their selected item ID/mode to Dynamic Forms or Report Forms, or target them from Search Control to apply simple or advanced filters. Calendar can participate in the same record-selection workflow.
- **Width:** use a control's `forceFullWidth` property when it should expand independently. Use Full Width Control when all web parts in a shared section should expand together.
- **CSS overrides:** host override stylesheets in a stable location readable by the audience. Treat them as versioned code and avoid selectors that affect unrelated page elements.
- **Diagnostics:** enable diagnostic logging temporarily while configuring or troubleshooting, then review the browser console for source discovery, request, rule, and dynamic-data details.

## Common scenarios

### Record selection and editing

Place List Control or Grid Control beside Dynamic Forms. The selector publishes the item ID and New/Edit/View mode; Dynamic Forms loads the corresponding record and workflow.

### Connected list and grid search

Place Search Control on the same page as List Control or Grid Control, select the target instance, and choose Simple or Advanced mode. Search Control publishes an addressed filter state, so other list or grid instances on the page are not affected.

### Read-only report workspace

Use List Control, Grid Control, or Calendar as the selector, Report Forms as the detail surface, and Print Control for a clean browser/PDF output. Add Full Width Control when the complete section needs more room.

### Event operations

Combine multiple Events lists in Calendar, apply filters and conditional styles, and connect selected events to Dynamic Forms for updates or Report Forms for read-only details. Use Event Registration for named seat bookings or per-person training assignments, completion review, participant history and organizer dashboards.

### Reviewed Provisioning And Automation

Use Solution Manager to capture/design infrastructure, publish snapshots and review
destination-specific changes before applying them. Use Content Transfer for live
site-to-site data/files, or Data for intentionally packaged reference/sample rows.
Use Flow Control for ordered follow-up HTTP operations; provide the required
authenticated endpoints and never treat browser completion events as a security boundary.

### Portal navigation

Use Tabs to organize page sections and Tiles or Link Button for navigation. Full Width Control can expand the section into a wide navigation band.

### Communications

Use BannerClock for centrally managed page chrome, Marquee for urgent or rotating announcements, Carousel for visual campaigns, and Accordion for longer supporting information.

## Deployment checklist

1. Build and package each project independently from its folder.
2. Upload the generated `.sppkg` from `sharepoint/solution/` to the SharePoint app catalog and deploy it according to the target scope.
3. Add the app to the target site where required and activate extension features such as BannerClock at the intended scope.
4. Confirm list/library permissions, custom-script policy for Script Editor, Site Assets configuration for BannerClock, and external CSS/image accessibility.
5. Add the component to a test page, configure it, test with representative user permissions, and inspect the browser console when diagnostics are enabled.
6. Publish the page and repeat key workflows in read mode, including property-pane/full-width behavior, dynamic connections, printing, and target-page navigation.

---

## Building

Each of the 21 components is an independent SPFx solution with its own
`package.json`, `gulpfile.js`, and `config/` folder. The root package is validation
tooling, not an SPFx application or npm workspace.

Run repository checks with Node 22+ and PowerShell 7 from the repository root:

```powershell
npm test
$base = git rev-parse origin/main
npm run validate-se -- --base $base
```

Use the actual review base commit when it differs from `origin/main`.
For component restores/builds, use isolated **Node 10.24.1 / npm 6.14.12** and the
checked-in v1 lockfile. Do not restore legacy projects using modern npm or install
a global Gulp as a workaround. Restore when dependencies are missing or manifests
have changed; from the affected component's folder:

```powershell
npm ci
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

Check each exit code and run the project's documented tests. A legacy Karma
zero-test exit is not passing coverage. Fresh production packaging copies the
package to the sibling central collection; it does not deploy it.
Switch back to the repository toolchain and inspect the fresh package:

```powershell
.\scripts\validate-package.ps1 -Project EventRegistration
```

Substitute the affected project name. Follow [Deployment](docs/Deployment.md)
for required evidence, authorized App Catalog rollout and target-farm acceptance.
The old Node runtime is end-of-life; do not use it for privileged persistent services.

## Package downloads

Each deployable `.sppkg` is distributed in a ZIP containing the SharePoint package, component README, solution metadata, and license. The workflow also publishes the same files as a scoped npm package under [GitHub Packages](https://github.com/jfuentes7622/SharePoint-SE-Components/packages), but npm is not required to download or deploy a component.

1. Build the component and commit its final file from `sharepoint/solution/*.sppkg` together with its version changes.
2. Push the working branch and obtain human PR review and required checks; never push directly to protected branches.
3. Publish a GitHub release to publish every component, or run **Publish SPFx packages** from the Actions tab and choose one component or `all`.
4. For a manual run, download the named artifact from the workflow run's **Artifacts** section. GitHub downloads it as a ZIP.
5. For a published release, download the named `.zip` directly from the release's **Assets** section.
6. Extract the `.sppkg` and upload it to the SharePoint app catalog.

The workflow uses the component's three-part `package.json` version in the artifact and ZIP names and as the immutable GitHub package version. It includes the four-part SharePoint solution version as `spfxSolutionVersion` metadata. Publishing an existing npm package version is skipped, while a same-named release ZIP is replaced. Increment and rebuild a component before publishing a replacement.

Packages use names such as `@jfuentes7622/sharepoint-se-grid-control` and are initially subject to the GitHub account's package visibility settings. No personal access token is required in Actions because the workflow publishes to its own repository with `GITHUB_TOKEN` and `packages: write` permission.

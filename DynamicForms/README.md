# SharePoint Dynamic Form

## Current Version And Deployment

- npm package: `1.0.61`; SharePoint solution/feature: `1.0.0.131`.
- Package output: `sharepoint/solution/sps-dynamic-form.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the [SPFx 1.5.1 baseline](../docs/SPFx-Version.md).
Follow [deployment validation](../docs/Deployment.md) for root checks, fresh package
inspection, central package copies and authorized SE-farm acceptance. Release-specific
versions below identify when a change was introduced, not the currently installed app.

### Component CI Tests

Run `npm run test:unit` from DynamicForms with Node 10.24.1 / npm 6.14.12.
It runs the existing DynamicForms Grid Control host regressions using this
project's installed dependencies: discovery, ownership isolation, delayed
mounting, filter/default/read-only synchronization and unmount cleanup.
The shared runner still tests both ReportForms and DynamicForms when invoked
without a project selector.

The previous command required an undeclared `ts-node`; its legacy tests import
engine modules no longer present in this project and use test configuration
unsupported by TypeScript 2.4. Those engine suites are not claimed as coverage.
The separate Node 22+ UI regressions and test-farm acceptance below remain
necessary.

## Field Enablement By Mode

Solution/feature **1.0.0.131** (npm **1.0.61**) replaces the designer's
**Enabled** checkbox with independent **Enable In New** and **Enable In Edit**
settings. For a Status field that users should only change after creation,
clear **Enable In New** and select **Enable In Edit**, leaving the field visible.
New-item defaults and existing values are preserved; the existing submit
serialization is unchanged. Client-side required validation follows the active
mode. SharePoint-required columns still need a valid value/default.

Existing schemas without `enableInNew`/`enableInEdit` inherit their legacy
`disabled` setting separately for each mode. An explicit mode setting supersedes
that legacy flag only in that mode. View mode, read-only/generated fields,
linked fields and conditional disabling remain protected. Post-create editing
and Edit from View use the effective Edit mode. These are client UI settings,
not SharePoint permissions.

Run `node --test tests/lookupOrdering.test.js` from the repository root with
Node 22+ and both projects' dependencies. On SE/SPO, save/reopen the designer,
verify all New/Edit combinations and legacy schemas, and create/save/reload a
visible Status field with New disabled and Edit enabled. Local tests and package
inspection do not establish deployment or authenticated farm acceptance.

## Multi-Select Choice Ordering

Solution/feature **1.0.0.130** (npm **1.0.60**) extends **Enable Selection
Ordering** to multi-select Choice fields. It stays off by default. Enable it
in Form Designer to use the existing **Move Up**, **Move Down**, and **Remove**
actions, with stacked or side-by-side **Selected Items Layout**. New selections
append; missing saved choices remain visible and removable. Required,
exclusive-choice, disabled and read-only protections are unchanged.

The normal item write submits the selected choice strings in their current
sequence. Available SharePoint choices are not reordered, and no companion
column is added. The SE lookup-save fix below remains included. Other clients
or SharePoint itself may normalize multi-choice order; persistence after a
full reload must be confirmed on the target SE/SPO environment.

Run `node --test tests/lookupOrdering.test.js` from the repository root with
Node 22+ and both projects' dependencies. Test-farm acceptance must cover
new/edit, add/reorder/remove/clear, both layouts, required/exclusive/read-only
fields, a full save/reload and comparison with native column readback.

## SE Multi-Value Lookup Saves

Solution/feature **1.0.0.129** (npm **1.0.59**) sends item creates and updates
as OData 3.0 verbose JSON with the list's resolved item entity type and typed
collections, following Grid Control's existing item-write pattern. This fixes
the incompatible request shape independently of **Enable Selection Ordering**.
Selected lookup IDs retain their sequence; no schema or ordering setting changes.
Multi-choice and multi-person values retain their collection formats. Failed
writes are not replayed with different headers, and the submit error includes
the HTTP status and SharePoint response even with diagnostics disabled.

Run `node --test tests/lookupOrdering.test.js` from the repository root with
Node 22+ and both projects' installed dependencies. Request-level regressions
cover adding/clearing selections, ordering on/off, create/edit, collection
formats and failure reporting; Grid Control uses its unchanged write path.
After authorized test-farm deployment, repeat create/edit and full reload with
ordering disabled and enabled on SE and SPO. Compare the selected IDs and their
order with native list readback. Local checks do not certify farm acceptance.

## Compact Ordered Selections

Solution/feature **1.0.0.128** (npm **1.0.58**) removes the redundant visible
**Selected Items** heading in both layouts. The ordered list keeps its accessible
name for screen readers. **Selected Items Layout** remains the designer setting;
compact actions, optional ordering and saved values are unchanged.

## Selected Items Layout

Solution/feature **1.0.0.127** (npm **1.0.57**) adds **Selected Items Layout**
to multi-value lookup settings when **Enable Selection Ordering** is on:
**Below Choices (Stacked)** (the default, including existing designs), or
**Right Of Choices (Side By Side)**. The latter places selected values beside
the available checkboxes and wraps below when the field is too narrow.
The per-field setting is retained when ordering is switched off and back on.
It affects presentation only; selected ID order, compact actions and save behavior
are unchanged. Run `node --test tests/lookupOrdering.test.js` from the repository
root. On the target farm, save/reopen each layout and verify normal/narrow fields,
reordering, removal, disabled states and native list order after save/reload.

## Compact Lookup Ordering Actions

Solution/feature **1.0.0.126** (npm **1.0.56**) condenses **Selected Items**
to content-width rows with 28px icon buttons beside each value: up/down chevrons
to reorder and an X icon to remove. Tooltips and accessible names retain
**Move Up**, **Move Down**, and **Remove** plus the item name. Long labels wrap
inside narrow containers rather than pushing the actions to the far edge.
Icons use the existing SharePoint Fabric font; no icon initialization or new
dependency is added. Selection ordering is still optional and off by default;
storage, exclusive selections and read-only protections are unchanged.

Run `node --test tests/lookupOrdering.test.js`. Verify rendered icons, compact
spacing, keyboard/tooltips and long-label wrapping on the target SharePoint page.

## Multi-Value Lookup Discovery Fix

Solution/feature **1.0.0.125** (npm **1.0.55**) recognizes SharePoint's
`LookupMulti` field type as a lookup instead of falling back to Text. The type
also establishes multi-selection when a metadata response omits
`AllowMultipleValues`. Adding the field now exposes the normal lookup controls
and optional **Enable Selection Ordering** setting.

Existing saved designs are not rewritten. If a lookup was already added as Text,
note its custom settings, remove that control from the form design, and add it
again from the SharePoint fields palette. Reapply its custom settings, enable
selection ordering if wanted, then save the design and page. Do not delete the
SharePoint column or its data. Run `node --test tests/lookupOrdering.test.js`;
the discovery regression covers normal and verbose metadata responses through
adding, configuring, rendering and producing the ordered lookup save payload.

## Optional Lookup Selection Ordering

Solution/feature **1.0.0.124** (npm **1.0.54**) adds **Enable Selection Ordering**
to Form Designer's multi-value lookup field settings. It defaults to **off**,
including existing configurations. When enabled, check values as before, then use
**Move Up**, **Move Down**, or **Remove** in **Selected Items**. New selections
append to the end. The selected list follows the saved ID order, not the available
choices' order. Unavailable lookup IDs remain visible and are not silently dropped.
Read-only/view/linked/conditionally disabled fields cannot be reordered.
Existing exclusive-value rules and validation still apply.

The existing lookup column stores the ordered IDs through the normal item save;
no companion column or list schema change is introduced. This is selection ordering,
not sorting available choices or grid rows. Other applications may change that order.
SharePoint Online native-form saves and REST readback retained order in a live test;
this is not a guarantee of SE behavior or a live test of this control's REST writes.

Run `node --test tests/lookupOrdering.test.js` from the repository root.
After deploying the new package, manually verify on SE: enable the setting and save
the page, select values in a non-default order, move them in both directions, save
the item, fully reload and reopen it, and compare the native list column. Repeat for
new/edit, required, exclusive, disabled/read-only, missing choices, and the default
off state. Local tests and package validation do not certify farm acceptance.

## Form and Field Clock Settings

Solution/feature **1.0.0.123** (npm **1.0.53**) uses the form's
**Time Display Format**, defaulting to **24-Hour**. Time-bearing fields can
choose **Inherit Form**, **24-Hour**, or **12-Hour** in the designer.
Both formats use deterministic selectors; 12-hour entry includes AM/PM.
Date-only fields, stored values, timezone conversion and minute increments
are unchanged. Existing off-increment minutes remain selectable.

Run `node --test tests/uiImprovements.test.js` from the repository root with
Node 22+ and component dependencies. On an authorized test farm, verify
inheritance, field overrides, midnight/noon, saving and reloading values.
This release includes the embedded-grid and deferred-source fixes below.

## Embedded Grid Discovery

Solution/feature **1.0.0.122** (npm **1.0.52**) recognizes the stable
`data-spse-instance-id` published by Grid Control when locating a grid embedded
as a form field. Previously, a grid present on the same page could incorrectly
show **was not found on this page** when legacy SharePoint wrapper IDs were absent.
Legacy IDs, per-field ownership, bounded discovery and restoration of the grid
to its original position remain supported. Parent/child column mappings are
unchanged. The deferred-source initialization fix below is included.

Run `node tests/listControlHost.test.js` from the repository root. The checks
cover published-ID-only hosts, multiple independent grids, ownership, runtime
filter/default forwarding, delayed mounting and cleanup. After authorized
test-farm deployment, verify the existing same-page grid embeds without
reselection, its mapped parent value filters child rows and defaults new rows,
and page edit/refresh and Tab navigation preserve the correct grid instance.
Local validation does not certify deployment or authenticated page acceptance.

## Deferred Dynamic Sources

Solution/feature **1.0.0.121** (npm **1.0.51**) keeps form initialization
functional when a saved List Control, Grid Control or Calendar connection
registers later than the form. Source subscriptions wait for the exact saved
source and retry through SPFx's available-sources event. Missing or removed
sources retain their references; another available control is never selected
automatically. Dynamic diagnostics identify the waiting source.

This addresses an initialization exception that can leave a visible form outside
SPFx's completed first-render lifecycle, blocking its settings pane and page
configuration persistence. Existing designer saves and record operations are
unchanged. SPFx remains **1.5.1**; IDs and deployment scope are preserved.

Run `node --test tests/formTabActivation.test.js` from the repository root with
Node 22+. The regressions exercise the installed SPFx provider, manager,
DynamicProperty and dynamic-data serializer, plus existing Tab activation checks.
After authorized test-farm deployment, verify the form pencil opens directly,
change a designer label, save the page, refresh and confirm that label and its
source binding persist. Test source-before-form and form-before-source layouts,
multiple independent sources, selection changes, source removal/rebinding,
and both standalone and tab-hosted forms. Local tests/packages are not evidence
of App Catalog deployment or authenticated page-save acceptance.

## Generated Values

Solution/feature **1.0.0.120** (npm **1.0.50**) adds **Generated Value** to
Form Designer's field settings for writable Single Line of Text columns,
including Title. Use **Insert Field** to choose Text or single-choice source
columns by friendly name, and **Test Preview** to try sample values.

```text
JoinNonEmpty(' ', [FirstName], [LastName], [PositionTitle])
[LastName] + ', ' + [FirstName] + ' ' + [PositionTitle]
```

The shared [text formula rules](../GridControl/README.md#generated-values) support
text concatenation, quoted literals, `JoinNonEmpty`, `Trim`, `Upper` and `Lower`.
References store column internal names. This is not arbitrary JavaScript or a
SharePoint Calculated column. Date/number/lookup/person/multi-choice conversions
are intentionally not supported.

Visible generated fields have a live, copyable read-only preview in new/edit mode.
Hidden or disabled generated fields are still computed before required/advanced
validation and included in the normal item create/update payload. There is no
manual override. View mode displays the saved value, without rewriting the item.
The next save through the configured form always regenerates the text.

Source controls may be hidden; unplaced source columns are read from the loaded
item on edit. New-item unplaced sources use static SharePoint defaults or empty
text. Dynamic defaults need an explicit source control/value. Invalid formulas,
missing source data/metadata, unsupported column types, cycles, blank required
results and maximum-length overflow block saving without truncation. Destination
limits use the stricter of the SharePoint and configured field lengths.

These are control-level rules. Native SharePoint forms, imports and other
applications do not run them, and read-only presentation is not column security.
Changing a formula does not backfill existing records.

Run `node --test scripts/tests/generated-values.test.js tests/generatedValues.test.js`
from the repository root. The tests use real designer/runtime methods and mocked
SharePoint responses. Authenticated SE acceptance must verify new/edit records,
hidden/disabled required Title, choice sources, document metadata saves, errors,
and unchanged forms without Generated Value.

## Default form names

Current release: npm `1.0.58`, solution/feature `1.0.0.128`.
**Web part name** (previously **Form name for linking**) defaults to
`DynamicForm1`, `DynamicForm2`, etc. per page. It is the first editable setting,
in **Web part** directly below the version banner.
Existing blanks are filled in page edit mode; save the page to persist them.
Custom names and existing GUID-based connections are preserved. See
[numbered naming behavior](../README.md#numbered-web-part-names).

## November 5, 2026 page-name HTTP 406 fix

Solution/feature `1.0.0.119` pairs the page-name request's verbose JSON Accept
header with `OData-Version: 3.0`. This prevents an incompatible OData v4 request
from blocking initialization of a new form. Naming and failure handling are
unchanged; navigation and Tab/theme fixes remain included.
See [deployment and acceptance checks](../README.md#november-5-2026-page-name-http-406-fix).

## November 5, 2026 navigation target discovery fix

Solution/feature `1.0.0.118` publishes a stable host identity and web-part-title
fallback for List/Grid navigation pickers. Custom form names are preserved.
This release includes the loading fix below. See
[versions and acceptance checks](../README.md#november-5-2026-navigation-target-discovery-fix).

## November 5, 2026 Tab/forms loading fix

- Solution/feature version: `1.0.0.117`; SPFx remains `1.5.1`.
- Unchanged Tab-exclusion attributes and repeated activation notifications no
  longer restart the Tab/forms render cycle.
- Hidden forms retain lazy initialization; switching tabs does not unmount an
  initialized form or discard its unsaved values. The theme-loading fix remains.
- Deploy this package together with Tab `3.1.0.38` and Report Forms `1.0.0.88`.
- See [regressions and deployment acceptance checks](../README.md#november-5-2026-tabforms-loading-fix).

## Visual example

![Configured form showing named containers, a choice dropdown, a selected item's text value, and an Edit action](docs/images/dynamic-form-record.png)

Arrange related fields into named containers instead of a single long column.
This demo combines a choice selector, text fields, field guidance and a custom
multi-column layout. It is shown in View mode after selecting a record in the
page's ListControl; the displayed Edit action belongs to the form.

To create a similar experience, choose the source list, use the visual designer
to arrange fields and containers, and connect the form's dynamic item selection
to the list control. Check label widths and field sizing at the intended page width;
this screenshot represents the demo's saved layout, not a default template.

The approved screenshot is stored locally and was captured on SharePoint Online.
It is a visual example, not SharePoint SE deployment validation.

## October 26, 2026 theme-loading fix

- SharePoint solution and feature version: `1.0.0.114`.
- Early theme notifications cache the theme and dark-mode state without accessing
  an uninitialized host or starting rendering before initialization.
- The normal render applies the cached theme's CSS variables before any hidden
  or loading-state return; subsequent theme notifications still refresh the form.
- Rebuild and redeploy `sharepoint/solution/sps-dynamic-form.sppkg`.
- Run `node tests\themeLifecycle.test.js` from the repository root.

## October 22, 2026 release

- npm version: `1.0.47`
- SharePoint solution and feature version: `1.0.0.113`
- Package: `sharepoint/solution/sps-dynamic-form.sppkg`
- Adds **Manual styling**, **Site theme only**, and **Site theme with overrides** for form buttons.
- Existing instances remain in Manual styling unless an author selects a theme mode.
- Choice and MultiChoice controls now refresh their options from the current SharePoint column metadata, avoiding stale saved choice lists.
- SharePoint metadata requests bypass reusable browser responses so refreshed pages receive current field definitions.
- Embedded GridControls recover automatically when they mount after the initial 10-second discovery window. The existing mount/configuration event resumes bounded discovery without continuous polling. Host matching checks all SharePoint instance-ID attributes, and the current filter, default field/value, and read-only state are delivered after embedding.

Each simultaneously embedded GridControl must be its own web-part instance.
A control already owned by another form is not taken over. Source changes and
unmounts cancel pending discovery and restore the control's original position.
GridControl itself does not need updating for this recovery fix.

Run the shared Report Forms/ListControl and Dynamic Forms/GridControl regression
tests from the repository root:

```powershell
node tests\listControlHost.test.js
```

The tests use jsdom and simulated timers, including controls mounting after 30
seconds and twelve independently linked hosts; they do not replace live
SharePoint verification.

<!-- 
  Keywords: SharePoint, SPFx, Dynamic Form, Form Builder, Web Part, React, SharePoint Framework, 
  Form Engine, Visual Designer, No-code Form, SharePoint Online, TypeScript
-->

<p align="center">
  <strong>A powerful SPFx dynamic form builder for SharePoint with visual designer</strong><br>
  <em>SharePoint Server Subscription Edition (SPFx 1.5.1)</em>
</p>

<p align="center">
  <a href="#features">Features</a> •
  <a href="#getting-started">Quick Start</a> •
  <a href="#usage-guide">Usage</a> •
  <a href="#project-structure">Structure</a> •
  <a href="#faq">FAQ</a>
</p>

<p align="center">
  English
</p>

---

## Demo

[demo-recording.mp4](docs/assets/demo-recording.mp4)

---

## What is this project?

SharePoint Dynamic Form is a SharePoint Framework (SPFx) web part that provides a **no-code form builder** for SharePoint lists. Users can visually design forms with drag-and-drop fields, configure conditional logic, and render dynamic forms without writing any code.

### Use Cases

- Business process forms
- Data collection forms
- Approval request forms
- Employee onboarding forms
- Survey and feedback forms
- Multi-step wizard forms

---

## Features

### Recent Runtime Updates

- Plain multiline SharePoint fields now switch to a focusable, scrollable read-only region in View mode and other disabled states. Line breaks are preserved and the content is rendered as text rather than interpreted as HTML. Edit mode continues to use the standard multiline text area.
- Rich-text multiline fields continue to use the visual HTML editor in Edit mode and a scrollable rendered-content region in View mode.
- A fixed **Item ID** configured in the web-part properties is honored on published modern pages. Explicit dynamic, query-string, fixed, and schema item IDs take precedence over the hosting Site Page's own `pageContext.listItem.id`, which is used only as a final fallback.

### Visual Form Designer

| Feature | Description |
|---------|-------------|
| Drag-and-Drop | Add fields by clicking `+` button |
| WYSIWYG Preview | See form layout in real-time |
| Field Configuration | Configure field properties inline |
| Layout Control | Grid and stack layout options |
| Field Spacing | Set form-level vertical spacing between fields from 0 to 100 pixels |

### Rich Field Types (15+)

| Category | Field Types |
|----------|-------------|
| Text | Text, Multiline, Rich Text |
| Number | Number, Integer |
| Date | DateTime, Date Only, Time Only |
| Selection | Dropdown, MultiSelect, Lookup, Boolean |
| People | Person (single/multiple) |
| Metadata | Taxonomy, Term Store |
| Media | Image, URL, Attachment, Document-library upload |

### Field State And Label Controls

- Every field is enabled by default. Clear **Field enabled** in the designer to keep the field visible while preventing user input.
- Disabled fields preserve their configured/default values and are also non-editable in the designer preview.
- Fields hidden by a conditional visibility rule are removed from the form grid so the remaining fields reflow without empty gaps. Hidden fields do not enforce required validation.
- Labels can be placed above or to the left of any field.
- Boolean fields additionally support labels below the checkbox or after it on the right.
- Boolean fields no longer add automatic Yes/No text. Use **Checkbox text** to provide optional text beside the checkbox.

### Date And Time Options

DateTime fields support three per-field display formats:

| Format | Input | Purpose |
|---|---|---|
| `dateOnly` | Date picker | Captures a date without a time control. |
| `dateTime` | Date and time picker | Captures both date and time. This is the default format. |
| `timeOnly` | Time picker | Captures a time and stores it using an internal date anchor. |

DateTime and Time Only fields can interpret values as **UTC (Zulu)** or **Local browser time**. UTC is the default when `timeZone` is not set. Existing forms that require the previous browser-local interpretation should select Local browser time for those fields.

The web part's global time-entry settings apply to every DateTime and Time Only field, including designer default-value inputs. Time entry defaults to a 24-hour clock with 5-minute increments; authors can select a 12-hour clock and 1, 5, 10, or 15-minute increments.

### Permission Messages

The designer's **Form messages** settings include a single customizable permission-denied message. It is used consistently when access is denied based on the form list, a lookup list, or a lookup item, and when a submission is blocked by the same permission check.

The default is: **You do not have permission to access or modify this record.**

Detailed permission-source diagnostics remain in the browser console and are not exposed in the user-facing message. The warning also follows the effective form mode: New checks Add permission, while Edit and View check Edit permission.

### Conditional Logic

- **Visibility Rules**: Show/hide fields based on conditions
- **Required Rules**: Make fields required dynamically
- **Readonly Rules**: Control field editability
- **Value Actions**: Auto-set field values

Form Layout's **Vertical space between fields (px)** is the sole runtime gap between field wrappers in stacked and grid layouts. Values from 0 through 100 are honored directly; transparent runtime wrappers do not add a hidden minimum margin or padding. Fields with a configured background, border, conditional box style, or validation error retain padding inside their visible box.

The designer also provides a dedicated **Conditional styling** workspace. Each ordered rule compares a source field with a value and can apply styles, set visibility, or set the disabled state. The value editor follows the source-field type: lookup fields load selectable target-list items, Choice fields list their configured choices, Yes/No fields offer True/False, numeric fields use a number input, and Date/Time fields use a date picker with an inclusive **Between** option. Lookup conditions save and compare item IDs, including multi-value lookup candidates. **Target fields** is a multi-select list, so one rule can affect several fields; hold Ctrl while clicking to select multiple fields. Style actions can control background, text, border, corner radius, font size, and font weight. Disable actions make matching fields non-editable, and conditionally disabled required fields do not block submission. Use **Move up** and **Move down** to set precedence: matching styles are merged in rule order, and the last matching visibility or disabled-state rule wins. Existing rules with one `targetField` and existing static values remain compatible.

Required and targeted validation failures keep their existing message and add a red border around the complete field. After a failed save, validation reruns as values change, including cross-field rules. When the field becomes valid, the red validation override is removed and its configured or conditional border is rendered again.

### Multi-Step Forms

- Step-by-step wizard navigation
- Progress indicator
- Per-step validation
- Custom step titles and descriptions
- Move container left/right controls reorder wizard steps without deleting or recreating them.
- Form-level and per-container themes can independently set description font size, family, weight, and color.
- Form Layout includes **Vertical space between fields (px)**. It applies to stacked fields and grid rows without changing horizontal grid spacing.

### SharePoint Integration

- Direct binding to SharePoint lists and document libraries
- Automatic field type mapping
- New/Edit/View modes
- Attachment upload support
- Document-library creation uploads one primary file first and then saves its metadata fields
- Document-library Edit mode updates metadata and can replace the current file content while preserving its file name and item ID
- People picker integration
- Term store (taxonomy) support

For a document library, add the synthetic **Document** field from the designer palette. New forms require exactly one file. The file is uploaded to the library root and its resulting list-item ID is used for the metadata update. The primary document cannot be deleted from the form; use SharePoint library actions when the whole document item must be deleted. Ordinary SharePoint lists continue to use multi-file list attachments.

### Dynamic Data Integration

- Connect to a ListControl, GridControl, or Calendar web part on the same page.
- Consume the source's selected SharePoint item ID and selected mode (`new`, `edit`, or `view`).
- Use the dynamic ID as this form's SharePoint item ID to open the same record, or clear **Use dynamic item ID as form item ID** and choose a writable target column to find or create a related record.
- The target can be a supported writable text, number, Boolean, DateTime, lookup, or person column; it is not limited to lookup columns. Lookup and person targets compare or store the numeric SharePoint item ID in the appropriate format.
- When dynamic-ID-as-item-ID is off, the configured `itemid` URL query value is also applied to the selected target column instead of being consumed as the record's SharePoint `ID`.
- Calendar selections publish `view` mode; ListControl actions publish the mode associated with the selected Add, Edit, or View command.
- Dynamic Forms also publishes its most recently saved item ID and View mode, allowing another Dynamic Forms instance to consume the result.

### Redirects And Same-Page Wizards

- Submit and Cancel navigation can target a discovered Site Pages/publishing page or a manually entered same-site URL.
- Submit can append the newly created or updated item ID to the destination using a configurable query parameter such as `itemid`. Cancel can optionally append the current record ID in the same way.
- For a page-to-page process, configure the next page as the submit destination and configure its form to consume the same query parameter.
- For a same-page process, give each form a unique **Form name for linking**, then select its **Previous form** and **Next form**. A form with a previous form stays hidden in read mode until its predecessor saves successfully and passes the saved ID.
- On each form after the first, turn off **Use dynamic ID as form item ID** and select the writable **Target column** that should receive the previous form's saved ID. The target can be a text, number, lookup, person, Boolean, or DateTime column; it does not need to be a lookup.
- Wizard Back/Next controls are available only in preview or on the published page. Edit mode keeps all forms visible for configuration and does not run wizard navigation.
- A successful save advances to the configured next form when no page redirect is configured. Page redirects take precedence when both are present.
- **Back** appears on an active form whenever a previous form is linked, including while the successor is adding or editing its record. Each successor preserves its predecessor's record ID independently, so saving or editing the successor does not replace the Back destination. Back reopens the previous saved record using the ID carried by the wizard, taking precedence over the predecessor's normal dynamic ID and mode bindings. In View mode, **Next** appears when a next form is linked and passes the current record ID forward.
- Filter-resolved Edit forms save against the record that was actually loaded. An Edit submission with no valid record ID is blocked rather than creating a new item, and wizard advancement occurs only after SharePoint accepts the save and the saved record can be loaded again.

---

## Migration Status

This repository retains the maintainer's tested SPFx 1.5.1 deployment baseline
for SharePoint Server Subscription Edition; this is not a new Microsoft support guarantee.

Current status:
- Dependency and build baselines are aligned to SPFx 1.5.1 (on-prem profile).
- Packaging and serve configuration are set for local/on-prem development flow.

## Getting Started

### Prerequisites

| Requirement | Version |
|-------------|---------|
| Node.js | 10.24.1 (isolated legacy builds) |
| npm | 6.14.12 |
| SharePoint Server | SharePoint Server Subscription Edition |
| SPFx target | 1.5.1 (on-prem) |

### Installation

From the repository root, using the legacy build toolchain:

```powershell
Set-Location DynamicForms

# Restore only when dependencies are missing or manifests have changed
npm ci

# Start development server
npm start
```

### Build for Production

```powershell
npm run test:unit
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The solution package (`.sppkg`) will be generated in `sharepoint/solution/`.

---

## Usage Guide

### Step 1: Add Web Part to Page

1. Edit a SharePoint page
2. Add the "SharePoint Dynamic Form" web part
3. Configure the web part properties

### Step 2: Configure List and Mode

| Property | Description |
|----------|-------------|
| List Name | Target SharePoint list |
| Form Mode | New / Edit / View |
| Item ID | Specific item (for Edit/View) |
| Dynamic Item ID | Selected item ID from a connected ListControl, GridControl, or Calendar web part |
| Dynamic Mode | New / Edit / View mode from the connected source |
| Dynamic Target Column | Writable column populated or filtered using the connected or URL value when dynamic-ID-as-item-ID is off |

### Step 3: Design the Form

1. Enable "Designer Mode" in property pane
2. Left panel shows available SharePoint fields
3. Click `+` to add fields to the form
4. Configure field properties (label, required, visible)
5. Arrange fields in grid layout
6. For multi-step forms, use the left/right controls beside the selected container to change step order.
7. Open **Conditional styling** to add, edit, delete, or reorder field style and visibility rules.

### Step 4: Configure Buttons and Actions

| Setting | Purpose |
|---------|---------|
| Submit Button Label | Customize submit button text |
| Show Cancel Button | Add cancel option |
| Submit Redirect URL | Redirect after submit |
| Submit Success Message | Show confirmation |

### Configuration Import/Export

Export and import form configurations as JSON for:
- Backup and restore
- Environment migration
- Version control
- Template sharing

---

## Project Structure

```
src/
├── designer/                    # Form Designer Module
│   ├── index.ts                     # Module entry
│   ├── components/
│   │   ├── FormDesigner.tsx         # Main designer component
│   │   ├── DesignerCanvas.tsx       # Drag-drop canvas
│   │   ├── DesignerFieldRenderer.tsx # Field rendering in designer
│   │   ├── PropertyPanel.tsx        # Field property editor
│   │   └── ConditionBuilder.tsx     # Conditional logic builder
│   └── controls/
│       ├── FieldPalette.tsx         # Available fields panel
│       └── FieldLayout.tsx          # Field layout controls
│
├── formEngine/                  # Form Engine Core
│   ├── index.ts                     # Module entry
│   ├── core/
│   │   ├── types.ts                 # TypeScript type definitions
│   │   ├── FormStateManager.ts      # State management
│   │   └── ValidationEngine.ts      # Field validation
│   ├── components/
│   │   ├── FormRenderer.tsx         # Main form renderer
│   │   ├── FormRenderer.module.scss # Form renderer styles
│   │   ├── FieldContainer.tsx       # Field wrapper container
│   │   ├── StepRenderer.tsx         # Step container
│   │   └── FormStepper.tsx          # Navigation stepper
│   ├── fields/                      # Field Components (15+ types)
│   │   ├── index.tsx                # Field registry
│   │   ├── BaseField.tsx            # Base field component
│   │   ├── TextField.tsx
│   │   ├── MultilineField.tsx
│   │   ├── RichTextField.tsx        # Rich text (Quill editor)
│   │   ├── NumberField.tsx
│   │   ├── DateTimeField.tsx
│   │   ├── DropdownField.tsx
│   │   ├── MultiSelectField.tsx
│   │   ├── LookupField.tsx
│   │   ├── PersonField.tsx
│   │   ├── BooleanField.tsx
│   │   ├── UrlField.tsx
│   │   ├── ImageField.tsx
│   │   ├── TaxonomyField.tsx
│   │   ├── AttachmentField.tsx
│   │   ├── NewLineField.tsx
│   │   ├── PnpControlCompat.css     # PnP controls style patch
│   │   ├── RichTextField.css        # Rich text editor styles
│   │   └── AttachmentField.css      # Attachment field styles
│   ├── hooks/
│   │   └── useDebounce.ts           # Debounce hook
│   ├── utils/
│   │   └── odata/                   # OData expression engine
│   │       ├── ODataLexer.ts        # OData tokenizer
│   │       ├── ODataParser.ts       # OData parser
│   │       ├── ODataEvaluator.ts    # OData expression evaluator
│   │       └── index.ts
│   └── data/
│       └── SharePointDataSource.ts  # SharePoint API layer
│
├── templates/                   # Form Templates
│   ├── index.ts
│   └── formTemplates.ts             # Predefined form templates
│
└── webparts/sharePointDynamicForm/  # SPFx Web Part
    ├── SharePointDynamicFormWebPart.ts       # Entry point
    ├── SharePointDynamicFormWebPart.manifest.json
    ├── components/
    │   ├── SharePointDynamicForm.tsx         # Main component
    │   ├── ISharePointDynamicFormProps.ts    # Props interface
    │   └── SharePointDynamicForm.module.scss # Component styles
    ├── propertyPane/
    │   ├── PropertyPaneConfigIO.ts           # Config import/export pane
    │   └── ConfigIOControl.tsx               # Config IO React control
    ├── utils/
    │   └── configIO.ts                       # Config read/write utilities
    ├── assets/                                # Web part icons
    └── loc/                                   # Localization (en-us)
```

---

## FAQ

### General Questions

<details>
<summary><strong>What SharePoint versions are supported?</strong></summary>

This project is built on SPFx 1.5.1 for SharePoint Server Subscription Edition's on-premises SPFx profile.
</details>

<details>
<summary><strong>Is coding required to use this?</strong></summary>

No coding is required. The visual designer allows you to build forms through a user-friendly interface.
</details>

<details>
<summary><strong>Can I customize field styles?</strong></summary>

Yes, you can modify the CSS files in `src/formEngine/fields/*.css` or use Fluent UI theming.
</details>

### Technical Questions

<details>
<summary><strong>PnP controls have style issues, how to fix?</strong></summary>

This project includes compatibility patches:
- Webpack CSS hash patch: `config/spfx-customize-webpack.js`
- Fallback styles: `src/formEngine/fields/PnpControlCompat.css`

Clear browser cache after deployment.
</details>

<details>
<summary><strong>How do I add custom field types?</strong></summary>

1. Create a new component in `src/formEngine/fields/`
2. Extend `BaseField` component
3. Register in `src/formEngine/fields/index.tsx`
4. Add type definition in `src/formEngine/core/types.ts`
</details>

<details>
<summary><strong>How to handle form validation?</strong></summary>

The form engine includes a `ValidationEngine` that supports:
- Required field validation
- Min/Max length validation
- Pattern (regex) validation
- Custom validation rules
</details>

### Deployment Questions

<details>
<summary><strong>How to deploy to SharePoint?</strong></summary>

1. Run `npm run build`
2. Upload `.sppkg` from `sharepoint/solution/` to App Catalog
3. Add the app to your site
</details>

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| Fields not loading | Check list permissions |
| Styles missing | Clear browser cache |
| Submit fails | Check required fields |
| Designer blank | Select a valid list |

---

## Tech Stack

| Category | Technology |
|----------|------------|
| Framework | SPFx 1.5.1, React 15.6.2 |
| UI Library | Office UI Fabric React 5.135.6 |
| SharePoint | SPHttpClient and sp-pnp-js 3.0.10 |
| Controls | @pnp/spfx-controls-react 1.1.0 |
| Build | Gulp 3 and the SPFx 1.5.1 build rig |
| Language | TypeScript 2.4.2 |

---

## Contributing

Contributions are welcome! 

---

## License

MIT License
---

<p align="center">
  <strong>SharePoint Dynamic Form</strong> - Build dynamic forms without code<br><br>
  Made with ❤️ for SharePoint developers
</p>

## Usage

1. Add **SPS Dynamic Forms** to a page, select the target SharePoint list or document library, and choose New, Edit, or View mode.
2. Open the visual form designer to add, order, and configure fields, containers, steps, validation, and conditional behavior.
3. Choose how an existing item is resolved: fixed ID, URL parameter, filter, or a dynamic connection from Calendar, List Control, or Grid Control.
4. Configure permissions, submit/cancel behavior, labels, and buttons; test each supported mode with an account that matches the intended permissions.
5. Publish only after lookup, person, attachment or document upload, date/time, validation, and redirect behavior have been exercised against the target list or library.

## Properties and common configuration

- **List and mode:** `listName` identifies the target; `mode` controls create, update, or read-only behavior.
- **Designer schema:** `formSchemaJson` stores the complete visual design. Maintain it through the designer unless an advanced migration requires reviewed JSON changes.
- **Item resolution:** fixed item ID, `itemIdQueryParam`, dynamic ID/mode references, target lookup fields, and `filterJson` support direct and connected workflows.
- **Rules and defaults:** visual designers maintain filters, default values, conditional state, required rules, and advanced cross-field validation expressions.
- **Permissions:** list- or item-level checks and optional lookup-based scope control whether a user may load or submit the form.
- **Actions and appearance:** mode-specific submit labels, cancel/redirect behavior, success messages, label position, field descriptions, and button styling control the runtime experience.
- **Layout:** `forceFullWidth` or fixed-width settings adapt the form to the page. Diagnostic settings expose dynamic-source, load, validation, and submission details in the console.

Field internal names and data types must match the SharePoint list. Client-side visibility is a user-experience rule, not a replacement for SharePoint permissions or list validation.

## Common scenarios

- A multi-step onboarding, request, or approval form with conditional sections.
- A List Control or Grid Control selection that opens the chosen record in Edit or View mode.
- A Calendar selection that displays or updates the selected event without leaving the page.
- A parent form with embedded Grid Control line items or an embedded read-only List Control.
- A URL-driven report/edit page using `itemid` plus return and post-submit navigation.

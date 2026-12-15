# Report Forms

Report Forms is a read-only SharePoint Framework web part for displaying a single SharePoint list item with a configurable form-style layout. It is based on DynamicForms' field renderer and visual layout designer, but it does not create or update list items.

## Current Version And Deployment

- npm package: `1.0.63`; SharePoint solution/feature: `1.0.0.93`.
- Package output: `sharepoint/solution/sps-report-forms.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the [SPFx 1.5.1 baseline](../docs/SPFx-Version.md).
Follow [deployment validation](../docs/Deployment.md) for root checks, fresh package
inspection, central package copies and authorized SE-farm acceptance. Release-specific
versions below identify when a change was introduced, not the currently installed app.

### Component CI Tests

Run `npm run test:unit` from ReportForms with Node 10.24.1 / npm 6.14.12.
It runs the existing ReportForms List Control host regressions using this project's
installed dependencies: discovery, ownership isolation, delayed mounting,
filter forwarding and unmount cleanup. The shared runner still tests both
ReportForms and DynamicForms when invoked without a project selector.

The previous command referenced an undeclared `ts-node` and missing parser,
validation, state-manager and value-mapper test files. Those suites are not
present and are not claimed as coverage. The separate Node 22+ UI regressions
and test-farm acceptance below remain necessary.

## Form and Field Clock Settings

Solution/feature **1.0.0.93** (npm **1.0.63**) adds **Time Display Format** at
form level, defaulting to **24-Hour**. Time-bearing fields can choose
**Inherit Form**, **24-Hour**, or **12-Hour** in the designer, with a matching
sample preview. Explicit custom date-format tokens take precedence over clock
settings; date-only fields and timezone handling remain unchanged.

Run `node --test tests/uiImprovements.test.js` from the repository root with
Node 22+ and component dependencies. After authorized test-farm deployment,
verify inherited/overridden clocks, custom formats, repeated reports and
timezone display. This release includes both fixes documented below.

## Embedded List Discovery

Solution/feature **1.0.0.92** (npm **1.0.62**) recognizes the stable
`data-spse-instance-id` published by List Control when locating a list embedded
as a report field. A list present on the same page no longer incorrectly appears
missing solely because legacy SharePoint wrapper IDs are absent.
Legacy IDs, per-field ownership, bounded discovery, runtime filters and
restoration to the original page position remain unchanged. The deferred-source
initialization fix below is included.

Run `node tests/listControlHost.test.js` from the repository root. The checks
cover published-ID-only hosts, multiple controls, ownership, filter forwarding,
delayed mounting and cleanup for both Report Forms and Dynamic Forms.
After authorized test-farm deployment, verify the existing same-page list embeds
without reselection, displays the correctly filtered records, and restores its
original position when the report unmounts. Check page edit/refresh and Tab
navigation. Local checks do not certify deployment or authenticated acceptance.

## Deferred Dynamic Sources

Solution/feature **1.0.0.91** (npm **1.0.61**) completes report initialization
even when its saved List Control, Grid Control or Calendar source registers
later. Subscriptions wait for that exact source and retry through SPFx's existing
available-sources event. Source removal retains the saved connection instead of
throwing during cleanup or silently selecting another control. Dynamic
diagnostics identify the waiting source.

The change addresses a startup exception associated with an inaccessible
settings pane and lost designer configuration after page save/refresh. Report
rendering and designer save behavior otherwise remain unchanged.
SPFx stays **1.5.1**, with existing IDs and deployment scope.

Run `node --test tests/formTabActivation.test.js` from the repository root with
Node 22+. These regressions use the installed SPFx dynamic-data lifecycle and
serializer and preserve the existing Tab checks. After authorized test-farm
deployment, open the report pencil directly, edit a designer label, save the
page and refresh to verify label/binding persistence. Check both source/form
orders, independent sources, selection changes, removal/rebinding and
standalone/tab-hosted reports. Local validation does not certify App Catalog
deployment or authenticated page-save acceptance.

## Default report names

Current release: npm `1.0.63`, solution/feature `1.0.0.93`.
**Web part name** (previously **Report name for navigation**) defaults to
`ReportForm1`, `ReportForm2`, etc. per page. It is the first editable setting,
in **Web part** directly below the version banner.
Existing blanks are filled in page edit mode; save the page to persist them.
Existing nonblank names, including `Report`, and GUID-based connections are preserved.
See [numbered naming behavior](../README.md#numbered-web-part-names).

## November 5, 2026 page-name HTTP 406 fix

Solution/feature `1.0.0.90` pairs the page-name request's verbose JSON Accept
header with `OData-Version: 3.0`. This prevents an incompatible OData v4 request
from blocking initialization of a new report. Naming and failure handling are
unchanged; navigation and Tab/theme fixes remain included.
See [deployment and acceptance checks](../README.md#november-5-2026-page-name-http-406-fix).

## November 5, 2026 navigation target discovery fix

Solution/feature `1.0.0.89` publishes a stable host identity and web-part-title
fallback for List/Grid navigation pickers. Custom report names are preserved.
This release includes the loading fix below. See
[versions and acceptance checks](../README.md#november-5-2026-navigation-target-discovery-fix).

## November 5, 2026 Tab/forms loading fix

- Solution/feature version: `1.0.0.88`; SPFx remains `1.5.1`.
- Unchanged Tab-exclusion attributes and repeated activation notifications no
  longer restart the Tab/forms render cycle.
- Hidden reports retain lazy initialization, and initialized reports remain
  mounted across tab switches. The theme-loading fix remains.
- Deploy this package together with Tab `3.1.0.38` and Dynamic Forms `1.0.0.117`.
- See [regressions and deployment acceptance checks](../README.md#november-5-2026-tabforms-loading-fix).

## Visual example

![Report excerpt with a styled notice header, image, Requester section, read-only title and scrollable rich-text content](docs/images/report-layout.png)

Build a formatted record view with headings, images, colored containers and
read-only list fields. This excerpt shows a custom notice-style report and a
rich-text field that retains its headings and paragraphs in a scrollable region.
The image shows the upper portion of a longer report, not a complete printed page.

Select the source list and item-selection method, then arrange fields and custom
content in the visual designer. Use field/container appearance settings to create
the desired hierarchy. Add [Print Control](../PrintControl/README.md) to the same
page when readers need a print command.

This approved SharePoint Online demo is stored locally. It illustrates the report
layout, not SharePoint SE deployment validation.

## October 22, 2026 release

- npm version: `1.0.58`
- SharePoint solution and feature version: `1.0.0.85`
- Package: `sharepoint/solution/sps-report-forms.sppkg`
- Adds **Manual styling**, **Site theme only**, and **Site theme with overrides** for report buttons.
- Existing instances remain in Manual styling unless an author selects a theme mode.
- Choice and MultiChoice controls now refresh their options from the current SharePoint column metadata.
- SharePoint metadata requests bypass reusable browser responses so refreshed pages receive current field definitions.
- Initial theme notifications are cached without rendering until SharePoint starts the normal render lifecycle. The first render applies the cached CSS theme variables, and later theme changes still update the report.
- Embedded ListControls recover when they mount after the initial discovery timeout, including pages with many independently linked reports.

## Compatibility

- SharePoint Server Subscription Edition
- SharePoint Framework 1.5.1 on-premises profile
- React 15.6.2
- TypeScript 2.4
- Node.js 10.24.x and npm 6.x for the legacy SPFx build toolchain

Do not upgrade Microsoft SPFx packages independently. SharePoint Server Subscription Edition requires the 1.5.1 baseline used by this project.

## Behavior

- One Report Forms instance is connected to one SharePoint list.
- **Repeat report for every list item** is off by default. When enabled, published/runtime view loads every item ID from the selected list in ascending order and renders the configured report once per item. SharePoint paging links are followed so the feature is not limited to the first response page.
- The selected item can come from an item ID, an `itemid` URL query parameter, or a dynamic-data connection to ListControl, GridControl, or Calendar. When **Use dynamic item ID as form item ID** is off, the incoming or URL value filters the configured writable target column instead of being treated as SharePoint `ID`; supported targets include text, number, Boolean, DateTime, lookup, and person columns.
- Multiple instances can be placed on one page and connected to the same or different dynamic-data sources.
- Runtime fields are always rendered in View mode.
- Add, Edit, Save, Cancel, defaults, record-filter, and validation property pages are not exposed.
- The visual designer remains available while editing the SharePoint page so authors can select fields and configure the report layout.
- Form Layout includes **Vertical space between fields (px)** from 0 to 100 pixels. It is the sole runtime gap between field wrappers in stacked and grid layouts, with no hidden minimum margin or transparent-wrapper padding. Fields with a visible background, border, conditional box style, or validation border retain padding inside that box. Horizontal grid spacing is unchanged.
- Date/Time fields support built-in date, date/time, and time-only output plus custom format strings. Custom formats can preserve default text case or force the final output to uppercase or lowercase.
- Lookup fields display their configured lookup values. Multi-value lookups render those display values as a comma-separated list rather than exposing SharePoint item IDs.
- Choice and Lookup fields configured as **Radio buttons** retain the complete radio-button group in the read-only report, with the saved option selected, instead of collapsing to a text value box. MultiChoice fields retain their checkbox list, and Yes/No fields retain their checkbox. All visual controls are disabled and display-only.
- The designer's **Conditional styling** workspace creates ordered field rules that apply background, text, border, corner, and font styles or set visibility. Rule values follow the source-field type: lookup items, configured choices, True/False, numbers, and dates use native selectors instead of free text. Date rules also support an inclusive **Between** range, and lookup rules compare selected item IDs including multi-value candidates. **Target fields** is a multi-select list, so one rule can affect several fields; hold Ctrl while clicking to select multiple fields. Use Move up/down to control precedence; the last matching rule wins for the same style or visibility property. Existing single-target rules and static values remain compatible. Hidden fields are removed from the layout so visible fields reflow without gaps.
- A custom **List Control** field can place a separately configured ListControl web part inside the report layout. The complete web-part host is moved at runtime and returned to its original page position when the report unmounts.
- SharePoint list and item permissions are still enforced by SharePoint. Report permission checks use `ViewListItems`, not Add or Edit permissions.

## Configure

1. Add **Report Forms** to a modern SharePoint page.
2. Select the report list in the property pane.
3. Open the visual designer from the web part while the page is in edit mode.
4. Add and arrange the fields that should appear in the report.
5. Select a fixed item ID, use the configured URL query parameter, or connect the dynamic item source to another supported web part.

To show the same report for the complete list, enable **Repeat report for every list item** in Basic settings. Repeat mode applies only at runtime; page edit mode continues to show one report and one visual designer. Fixed item ID, URL item ID, dynamic selection, and record-filter selection are ignored while repeating because the selected list supplies the record set.

### Navigate multiple reports

1. Deploy SPS Form Navigator 1.0.0.2 or later and add it to the same page as the reports.
2. Set a unique **Report name for navigation** on each Report Forms web part.
3. In Form Navigator, create categories and add each discovered report through **Manage forms**.
4. Publish the page and use the navigator to switch directly between reports.

Only Report Forms instances selected in the navigator are hidden or activated. All reports remain visible while the page is being edited. Navigation does not change a report's record-selection configuration, and Dynamic Forms and Report Forms can be included in the same navigator.

For a Date/Time field, choose **Custom** formatting to enter a token-based format, then select **Text case** as Default, UPPERCASE, or lowercase. The case option is applied after the complete custom date/time value is formatted.

### Embed a ListControl

1. Add and configure a **List Control** web part on the same page. Give it a unique **Web part name** when the page contains more than one ListControl.
2. Open the Report Forms visual designer and add **List Control** from **Custom fields**.
3. Edit the new custom field and select the named ListControl web part.
4. Set its column span or move it to the required report position, then save the designer and publish the page.

The ListControl remains an independently configured web part. Report Forms stores its dynamic source ID in the form schema and moves that web part into the custom field when the report is displayed. It sends the current parent value as a transient ListControl filter and republishes that configuration when the embedded control requests it after mounting. If the configured source field is unavailable on the loaded parent item but represents the same linked target used to resolve the report, Report Forms falls back to the incoming dynamic or URL value.

Initial discovery checks for up to 10 seconds. If the linked ListControl mounts
later, its existing runtime-configuration request resumes discovery automatically;
there is no permanent timeout failure and no continuous polling after the initial
window. Moving the control is deferred until its mount callback finishes.
Instance matching checks all relevant SharePoint host IDs rather than letting a
component-ID attribute mask the instance ID. Truly missing controls still show
the missing-control message. A ListControl already embedded by another report
is not taken over: configure a separate ListControl instance for each simultaneous
embedding.

When using several Report Forms instances, configure each instance with its own list and dynamic item mapping. Page composition provides the combined report.

## Build

```powershell
npm ci
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The deployable package is generated at `sharepoint/solution/sps-report-forms.sppkg`.

Run the Print Control and Report Forms theme lifecycle regression tests from the repository root:

```powershell
node tests\themeLifecycle.test.js
node tests\listControlHost.test.js
```

These tests use mocked SPFx/DOM dependencies, not a live SharePoint site.
The shared embedding tests cover Report Forms/ListControl and Dynamic
Forms/GridControl. They use jsdom and simulated timers to cover late mounting,
twelve independently linked reports, filter delivery, host ID matching,
ownership, source changes, and cleanup.

## Troubleshooting script-resource errors

Errors for `e47c4f0e-0f0d-49d5-bcab-7a4d05742037_<version>/SharePointDynamicFormWebPartStrings` or `/PropertyControlStrings` occur before Report Forms reads list data. They indicate that SharePoint could not load an SPFx localization asset, not that the user lacks access to the report list.

Property-pane version `1.0.0.62` and loader component version `1.0.37` identify the same outdated Report Forms package. The current source targets solution `1.0.0.93` and component version `1.0.63`; build and inspect the fresh package before deployment.

1. Replace `sps-report-forms.sppkg` in the tenant App Catalog and approve the replacement/deployment.
2. Confirm the App Catalog displays the newly built solution version (`1.0.0.93` for this checkout).
3. Apply any available Report Forms update under the target site's **Site contents**.
4. Clear site data for the SharePoint tenant, including its service worker/cache, close all tenant tabs, and retest in a new InPrivate window.
5. In browser developer tools, inspect the failed localization `.js` request. A `404` indicates a stale manifest requesting a removed hashed filename. A `401` or `403` requires a SharePoint administrator to restore the tenant App Catalog and `ClientSideAssets` library to the organization's standard inherited/read-access configuration.

The historical `1.0.37` package contained its localization files, but their generated hashes differ from the current release. A browser retaining the old component manifest can continue requesting obsolete filenames after an App Catalog package upgrade.

## Project Identity

- Solution ID: `1eb4368e-06af-4aef-97f3-7b42fa15f434`
- Feature ID: `b0803cb4-3860-418d-b1b4-d3f613b7c93c`
- Web part component ID: `e47c4f0e-0f0d-49d5-bcab-7a4d05742037`
- Web part alias: `ReportFormsWebPart`

## License

See the repository-level `LICENSE` file.

## Usage

1. Add **Report Forms** to a page, select the SharePoint list, and use the visual designer to arrange the fields and read-only layout.
2. Choose how the report resolves an item: fixed ID, URL query parameter, filter, or dynamic selection from Calendar, List Control, or Grid Control.
3. Optionally add an embedded List Control field for related records.
4. Test the empty-selection, valid-item, missing-item, and permission-denied states before publishing.

## Properties and common configuration

- **Data:** `listName` identifies the report list and `formSchemaJson` stores the visual designer layout.
- **Item resolution:** fixed item ID, `itemIdQueryParam`, dynamic item references, and `filterJson` support direct links and same-page selection workflows.
- **Runtime:** the web part is intentionally read-only and does not expose submit or edit transitions. Date/time fields support custom patterns and final-output text case.
- **Conditional presentation:** ordered style and visibility rules react to report values; later matching rules take precedence and hidden fields reflow the layout.
- **Embedded content:** a designer-configured List Control can show records related to the current parent item using a transient filter that survives embedded-control remounts.
- **Layout and diagnostics:** full-width/fixed-width settings adapt the report to the page; dynamic diagnostics log item resolution, data loading, and embedded-control discovery.

Maintain the schema through the designer and use SharePoint permissions to secure report data. Hiding a field in the layout does not change list or item access.

## Common scenarios

- Select an incident, request, or case in List Control and show a formatted detail report beside it.
- Select a Calendar event and display a richer read-only event record.
- Open a report page directly with an item ID query parameter.
- Show a parent record with an embedded list of related actions, notes, or child items.
- Combine Report Forms with Print Control for a clean printable record.

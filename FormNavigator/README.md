# SPS Form Navigator

Grouped, direct navigation for multiple SPS Dynamic Forms and SPS Report Forms web parts on the same SharePoint page.

## Current Version And Deployment

- npm package: `1.0.4`; SharePoint solution/feature: `1.0.0.6`.
- Package output: `sharepoint/solution/sps-form-navigator.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the [SPFx 1.5.1 baseline](../docs/SPFx-Version.md).
Follow [deployment validation](../docs/Deployment.md) for root checks, fresh package
inspection, central package copies and authorized SE-farm acceptance. Dated release
notes below retain historical versions; validation is not deployment.

## Visual example

![Grouped form navigation with Main forms and Secondary Forms categories, completion counts and a blue active form](docs/images/form-navigator-groups.png)

Organize several forms into named groups while keeping the current step visible.
This vertical example shows two main forms, one secondary form, category
completion counts and a contrasting active node.

Give each target Dynamic Form or Report Form a unique **Web Part Name**. Use
**Manage categories** and **Manage forms** to assign labels, groups and order,
then select a navigation policy. Free, completed-only and sequential policies
control which nodes visitors can open; the screenshot shows one configured state,
not every policy.

This approved SharePoint Online demo is cropped to the navigator and stored
locally. It is not SharePoint SE deployment verification.

## October 14, 2026 release

- npm version: `1.0.4`
- SharePoint solution and feature version: `1.0.0.4`
- Package: `sharepoint/solution/sps-form-navigator.sppkg`
- Adds **Manual styling**, **Site theme only**, and **Site theme with overrides**.
- Existing instances remain in Manual styling unless an author selects a theme mode.
- Site theme modes cover navigator surfaces, nodes, categories, active/completed/disabled states, borders, and the shared font family.

## Usage

1. Deploy SPS Dynamic Forms 1.0.0.96 or later and/or SPS Report Forms 1.0.0.65 or later, then deploy this package.
2. Add the Dynamic Forms and Report Forms to navigate, plus one SPS Form Navigator, to the same page.
3. Give every Dynamic Form and Report Form a unique **Web Part Name**; numbered defaults are editable and GUID-based connections remain unchanged.
4. Open the Form Navigator property pane and select **Manage categories** to add and order categories.
5. Select **Manage forms**, choose each discovered form or report and its category, then set its navigation label and behavior.
6. Select a default navigation policy and configure appearance.

The navigator coordinates targets through page events. It does not move their DOM nodes. In page read mode, selecting a node activates that target and hides the other configured forms and reports. Report Forms remain read-only and continue resolving records from their own fixed ID, URL, filter, or dynamic-data configuration.

## Categories and forms

Categories and forms are managed with collection editors; no JSON editing is required. Category rows contain a unique name and an **Initially collapsed** setting. Form rows provide dropdowns for compatible Dynamic Forms and Report Forms discovered on the current page and the configured categories, plus a navigation label, required setting, and optional policy override.

Drag collection rows to set category display order and global form workflow order. Optional forms do not block later sequential nodes. Existing pages configured with the earlier JSON properties migrate those values into the collections automatically.

## Navigation policies

- **Free navigation:** every configured form is available.
- **Completed forms only:** only the current form and previously completed forms are available.
- **Sequential unlock:** all earlier required forms must be complete.
- **Locked forms open read-only:** follows sequential order, but a locked form with an existing saved item can be previewed in View mode.

When enabled, dirty-form confirmation prevents accidental loss of unsaved input. Status indicators show current, complete, available, locked, and error states.

## Appearance

Appearance mode supports manual styling, strict SharePoint site-theme colors/fonts, or site-theme colors/fonts with non-empty manual overrides. Strict site-theme mode disables the controlled color and font-family fields without clearing saved values.

The property pane configures vertical, horizontal-category, or tree layout; surface/category/form colors; active, complete, locked, and error colors; typography; bold settings; padding; category/form gaps; tree indentation; borders; and corner radius.

## Build

```powershell
npm ci
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The package is generated at `sharepoint/solution/sps-form-navigator.sppkg`.

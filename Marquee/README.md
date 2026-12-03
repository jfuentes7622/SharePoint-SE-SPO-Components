# SPS Marquee

SPFx 1.5.1 scrolling-announcement web part for SharePoint Server Subscription Edition. The marquee is injected into the configured SharePoint page header area so it can span beyond the web part canvas.

## Current Version And Deployment

- npm package: `2.0.4`; SharePoint solution/feature: `2.1.0.27`.
- Package output: `sharepoint/solution/sps-marquee.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the [SPFx 1.5.1 baseline](../docs/SPFx-Version.md).
Follow [deployment validation](../docs/Deployment.md) for root checks, fresh package
inspection, central package copies and authorized SE-farm acceptance. Dated release
notes below retain historical versions; validation is not deployment.

## Visual example

![Full-width red announcement band with bold white demo message text](docs/images/marquee-announcement.png)

Use a contrasting announcement band for maintenance notices, deadlines or
short organizational messages. The screenshot captures one moment of the
scrolling message; it does not demonstrate the motion or message rotation.

Set `description` for static text, or select `listName` and `messageField` for
list-backed announcements. Adjust `marqueeBackColor`, `marqueeTextColor`,
`marqueeHeight`, typography and `scrollSpeed` for readability. Hover pauses the
message so visitors can finish reading.

This approved SharePoint Online demo is cropped to the announcement band and
stored locally. It is not a SharePoint SE deployment verification.

## October 14, 2026 release

- npm version: `2.0.4`
- SharePoint solution and feature version: `2.1.0.25`
- Package: `sharepoint/solution/sps-marquee.sppkg`
- Adds **Manual styling**, **Site theme only**, and **Site theme with overrides**.
- Existing instances remain in Manual styling unless an author selects a theme mode.
- Site theme modes cover marquee background, text, and font family while preserving speed, direction, height, and timing.

## Features

- Display a static announcement or cycle through messages from a SharePoint list.
- Select the list column that contains message text.
- Configure how long each list message remains active.
- Pause scrolling on mouseover and resume from the same position on mouseout.
- Recalculate the full travel distance when the page width changes.
- Customize colors, typography, height, speed, and scroll direction.
- Enable or disable the marquee without removing the web part.
- Render list-sourced content as plain text so stored HTML is not interpreted.
- Enable diagnostic console logging for troubleshooting.

## Configuration

### Content

| Property | Description | Default |
|---|---|---|
| `description` | Static scrolling text. The value is limited to 250 characters and HTML tags are rejected. It is also used as the fallback when a list source is not fully configured. | Empty |
| `listName` | Optional SharePoint list containing dynamic messages. Choose **Use Scrolling Text** to disconnect a list. | Empty |
| `messageField` | Column whose values are displayed. Available columns are loaded after selecting a list. | Empty |
| `messageDuration` | Seconds to wait after a complete pass before advancing to the next message. | `8` |

When both `listName` and `messageField` are selected, the web part loads up to 100 list items in item-ID order and cycles through their non-empty message values. Clear either setting to return to the static announcement.

### Appearance And Behavior

| Property | Description | Default |
|---|---|---|
| `marqueeActive` | Shows or hides the marquee. | Enabled |
| `marqueeBackColor` | Marquee background color, including optional alpha transparency. | `#333333` |
| `marqueeTextColor` | Announcement text color, including optional alpha transparency. | `#FAFAFA` |
| `fontFamily` | Announcement font family. | `Segoe UI` |
| `fontSize` | CSS font size applied to announcement text. | `13px` |
| `fontStyle` | Normal, italic, or oblique text. | `normal` |
| `fontBold` | Uses bold announcement text. | Enabled |
| `marqueeHeight` | CSS height/minimum height for the marquee bar. | `32px` |
| `scrollSpeed` | Seconds required for one complete pass; lower values move faster. | `50` |
| `scrollDirection` | Scrolls left or right. | `left` |
| `excludeFromTabs` | Prevents SPS Tabs from collecting the Marquee web part or containing section as a tab. | Disabled |
| `enableDiagnostics` | Writes lifecycle and data-loading details to the browser console. | Enabled |

## Requirements

- SharePoint Server Subscription Edition
- SharePoint Framework 1.5.1
- Node.js 10.24.x and npm 6.x for local builds
- Read access to the selected list and message column when list-backed mode is used

## Build And Package

From the `Marquee` folder:

```powershell
npm ci
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The deployable package is generated under `sharepoint/solution/`.

## Disclaimer

This code is provided as-is without warranty of any kind, either express or implied.

## Usage

1. Add **SPS Marquee** to a page and choose either static text or a SharePoint list source.
2. For list-driven announcements, select the list and message column and set how long each message remains active.
3. Configure active state, direction, speed, height, colors, and typography.
4. Preview the page long enough to verify cycling, readability, and motion before publishing.

## Properties and common configuration

- **Content:** `description` provides static text. `listName` and `messageField` load a rotating set of plain-text announcements.
- **Behavior:** `marqueeActive` shows or hides the bar, `messageDuration` controls list-message rotation, and scroll speed/direction control movement.
- **Appearance:** background/text colors, font family/size/style/weight, and marquee height define the announcement band.
- **Advanced:** the override stylesheet supports site-specific placement or styling; `enableDiagnostics` logs message loading and rendering.

Keep announcements concise. Long messages combined with slow scrolling can prevent visitors from seeing important content during a normal page visit.

## Common scenarios

- Service interruption or maintenance announcements.
- Rotating organizational news maintained in a SharePoint list.
- Safety, deadline, or event reminders at the top of a frequently used page.
- A static high-visibility message that can be disabled without removing the web part.

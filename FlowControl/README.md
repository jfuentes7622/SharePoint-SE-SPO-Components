# SPS Flow Control

Independent SPFx 1.5.1 web part for SharePoint Server Subscription Edition,
preserving SharePoint Online support. It runs ordered HTTP flow collections
manually or after integrated controls confirm completed item operations.

## Current Version And Deployment

- npm package: `0.0.1`; SharePoint solution/feature: `1.0.0.1`.
- Package output: `sharepoint/solution/sps-flow-control.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12 and the
[SPFx baseline](../docs/SPFx-Version.md). Follow
[deployment validation](../docs/Deployment.md) for root checks, package inspection,
central copies and authorized target-farm acceptance. No endpoint, authentication
infrastructure or App Catalog deployment is performed by this web part.

## Configure And Use

1. Add **SPS Flow Control** to the page containing its source controls.
2. Configure **Flow Collections** with enabled flows, their order, operation,
   endpoint, authentication, payload and timeout. Operations are `manual`, `add`,
   `update` and `delete`; timeouts range from 1 to 120 seconds.
3. Choose the collection run by the manual button. Optional supported parameter
   schemas generate input fields and validate payloads.
4. For automatic execution, enable **Run After Completed Item Operations** and
   filter source control, site, list and/or source instance. Automatic execution
   is disabled while editing the SharePoint page.
5. Configure button appearance and verify explicit success/failure states with
   the intended user permissions.

Grid Control, List Control, Dynamic Forms and Event Registration publish supported
completed operations. Navigating to an editor is not a successful save. Calendar
native forms require a separately installed success publisher. See the
[operation and native-form contracts](../docs/FlowControl.md#completed-operation-event).

## Completion And Failure Behavior

Each step must return a final 2xx JSON response after its work completes:

```json
{ "status": "succeeded", "output": { "reference": "processed-item-reference" } }
```

HTTP 202, invalid JSON/status, token failure, timeout or other failed responses
stop the collection. Payloads can use supported context, input and previous-output
placeholders. No automatic POST retry or rollback occurs. The original SharePoint
save/delete remains successful if follow-up automation fails.

Keep the page open while work runs. Browser events and per-instance queues are
not authorization proof or durable background processing. Cancellation or timeout
does not guarantee cancellation of server work.

## Authentication And Prerequisites

- **Windows:** operator-provided same-origin API with real Windows authentication,
  authorization and CSRF protection.
- **Entra:** approved public-client registration, consent, same-origin HTTPS
  redirect page and browser-ready MSAL asset. Sign in before automatic operations;
  background events never open login popups. No secret is stored by this option.
- **Signed URL:** direct HTTPS invocation with explicit origin approval and
  acknowledgment that the signed URL is exposed to page readers/browser tools.
  Use only for accepted low-risk scenarios.

Protected flow discovery is also operator-provided. Direct endpoints need approved
origins and correct CORS. Do not store passwords, client secrets or static bearer
tokens in page configuration. See the
[full guide](../docs/FlowControl.md) for cloud audiences, payload/schema limits,
discovery requirements, native-form integration and acceptance checks.

## Build, Test And Package

From this directory with the legacy toolchain, restore only when dependencies
are missing or manifests have changed:

```powershell
npm ci
npm test
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

Run root checks with Node 22+ and PowerShell 7, then inspect the fresh package with
`.\scripts\validate-package.ps1 -Project FlowControl` from the repository root.
Tests mock HTTP/authentication; they do not prove live identities, target-cloud
availability or on-premises deployment.

Development serve presets are `default` (SPO) and `navinLab` (SPS), using HTTPS
port 4321 and workbench API port 5432. Run `npx gulp serve` or
`npx gulp serve --config=navinLab` with the legacy toolchain.

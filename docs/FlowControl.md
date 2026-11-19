# SPS Flow Control

FlowControl is an independent SPFx 1.5.1 web part for SharePoint SE, preserving
SharePoint Online support. It does not deploy an API, register an Entra application,
publish native-form customizations, or deploy to an App Catalog.

## Configure a collection

1. Add **SPS Flow Control** to the same page as its source controls.
2. In **Flow collections**, add flows, enable them and choose their operation:
   `manual`, `add`, `update`, or `delete`. Move rows up/down to set execution order.
   The order of matching, enabled rows is the order of execution.
3. Set each flow's endpoint, authentication, payload JSON and timeout (1-120 seconds).
   Optional parameter schemas validate payloads and generate manual input fields.
4. Select which collection the manual button runs. Configure its list/item context
   if needed. Button settings include PrintControl-style manual/site-theme/override
   appearance, alignment, colors, border, font, corners and override CSS, plus
   accessible text/icon modes.
5. To automate item operations, enable **Run after completed item operations**.
   Filter by source control, site, list and/or source web part instance ID.
   Blank site means this web; blank list/instance means all matching lists/instances.
   Automatic execution is disabled while editing the SharePoint page.

For example, three enabled `update` rows can process an item, send email, then
send a notification. The second row starts only after the first reports completed
success; the third starts only after the second reports completed success.

Payload placeholders support:

```json
{
  "siteUrl": "{{siteUrl}}",
  "listName": "{{listName}}",
  "itemId": "{{itemId}}",
  "operation": "{{operation}}",
  "title": "{{values.Title}}",
  "processedReference": "{{previous.reference}}"
}
```

An exact placeholder preserves its JSON type; embedded placeholders become text.
Missing paths are errors, not empty defaults. `values` contains the originating
save payload or saved item where available; delete events normally contain only
the item context. `previous` is the immediately preceding step's `output`.
`inputs` is the current step's manual parameter object. A discovered flow defaults
to payload JSON `"{{inputs}}"`; replace this with item/context placeholders for
automatic execution.

Schemas support object/array/string/boolean/number/integer/null types, required
properties, enums, array items, numeric bounds, string lengths and
`additionalProperties: false`. Remote references, pattern expressions, composition
and union types are rejected. Format annotations are descriptive, not validated.
Invalid configuration fails preflight before the first request.

## Completion contract

Every invoked flow/API must return a final 2xx JSON response **after all work
finishes**, with this shape:

```json
{
  "status": "succeeded",
  "output": { "reference": "processed-item-reference" }
}
```

An HTTP `202`, non-2xx response, non-JSON body, different status, token failure or
timeout stops the collection. No later step starts. Configure the flow's Response
action accordingly; an early Response action is not completion evidence.
The timeout includes token acquisition and HTTP execution.

Incoming operation events queue within each FlowControl instance. Repeated event
IDs are deduplicated. Different instances have independent queues. No automatic
POST retry or rollback is performed: a timeout/cancel can leave server work running.
The item save/delete remains successful even if its follow-up automation fails.

Keep the page open. Configured DynamicForms/EventRegistration redirects wait for
automation and are suppressed on automation failure. The web part warns during
in-flight navigation, but browsers may ignore unload prompts. Forced navigation,
closing the tab and disposal cannot guarantee delivery or completion. Use a durable
server-side orchestrator for that requirement; it is outside this implementation.

## Authentication

- **signedUrl**: direct HTTPS invocation with an explicitly allowed origin.
  The editor must acknowledge that signed URLs are visible in saved page properties,
  network requests and browser tools, and can be reused. Use only for accepted
  low-risk automation. Do not log or share production signed URLs.
- **windows**: a same-origin Windows-authenticated API, normally exposed through
  an operator-configured IIS/reverse proxy. Requests include browser credentials.
  The API must enforce Windows authentication, authorization and CSRF protection;
  JSON content type or a browser-supplied username is not authentication.
- **entra**: direct HTTPS invocation of an Entra-protected HTTP-triggered flow.
  Configure a public-client application ID, tenant ID, explicit cloud, approved
  same-origin SPA redirect page, and approved same-origin browser-ready MSAL asset.
  Configure the trigger's tenant/specific-user restrictions and grant/consent the
  appropriate Flow service permission in that cloud. No client secret, password,
  static bearer token or Graph client is used.

Entra uses `PublicClientApplication.initialize`, `loginPopup` and
`acquireTokenSilent`, through a narrowly typed browser adapter. Host a browser-ready
IIFE bundle exposing `window.msal.PublicClientApplication`, built from a maintained
`@azure/msal-browser` release in a **separate modern asset-build environment**.
Do not load raw CJS/ESM, an obsolete implicit-flow SDK, or install a newer compiler
into the legacy SPFx project. The asset and redirect page must be HTTPS and on the
SharePoint origin; deploying them is an operator prerequisite. Verify the hosted
asset and its dependencies under the organization's software-supply-chain policy.
Modern browser/Web Crypto support is required for this authentication option.

Sign in explicitly **before** automatic operations. Background events never open
login popups; they use silent acquisition and fail visibly if interaction is needed.
Tokens are held in memory, not saved in web part properties.

The configured audiences are Microsoft's documented values, including trailing
slashes:

| Cloud | Authority host | Flow audience |
| --- | --- | --- |
| Commercial | login.microsoftonline.com | `https://service.flow.microsoft.com/` |
| GCC | login.microsoftonline.com | `https://gov.service.flow.microsoft.us/` |
| GCC High | login.microsoftonline.us | `https://high.service.flow.microsoft.us/` |
| DoD | login.microsoftonline.us | `https://service.flow.appsplatform.us/` |

The requested scope is the audience plus `.default`. Verify availability and
permissions in the actual target tenant. This configuration does not certify
government-cloud or on-premises deployment compatibility.

For direct signed/Entra calls, list exact endpoint origins (for example,
`https://your-approved-flow-host`) in **Allowed direct flow origins**. Configure the
endpoint's CORS policy for the SharePoint origin, JSON content type and, for Entra,
Authorization header. Never use a successful opaque `no-cors` request as completion.
Endpoint discovery does not automatically authorize a new origin.

## Protected discovery API contract

No discovery API is included. An operator supplies a same-origin
Windows-authenticated `GET` endpoint returning HTTP 200:

```json
{
  "flows": [{
    "id": "approved-process-flow",
    "displayName": "Process item",
    "endpoint": "https://your-approved-flow-host/trigger",
    "authentication": "entra",
    "schema": {
      "type": "object",
      "required": ["itemId"],
      "properties": { "itemId": { "type": "integer", "minimum": 1 } }
    }
  }]
}
```

Return unique nonempty IDs, names, executable endpoints, supported authentication
modes and supported object schemas. The service must:

- Authenticate/authorize the actual caller; ignore browser identity/role claims.
- Return only operator-approved, runnable HTTP-request-triggered flows and schemas.
- Keep Power Platform administration credentials and privileged enumeration
  permissions server-side, scoped to the configured environment/cloud.
- Enforce its own endpoint allowlist, request validation, rate limits, auditing
  and CSRF protection; never become an arbitrary URL-fetching proxy.
- Avoid leaking secrets in logs/errors. Returning a signed URL explicitly exposes
  that credential to the browser; prefer a protected API endpoint for sensitive work.

The client does not enumerate every tenant flow, use Graph for cloud detection or
assume portal hostnames are API endpoints.

## Completed-operation event

Existing refresh events are unchanged. The shared browser helper in
`scripts/control-operation-events.js` publishes `spse:operation-completed` with
version 1, a unique event ID, timestamp, operation, source control/instance, site,
list and positive item ID. Optional `action`/`values` provide additional context.
Listeners register `waitUntil(Promise<void>)` **during synchronous dispatch**.
Publishers await those promises and report automation errors separately from the
successful SharePoint mutation. Events are browser signals, not authorization proof.

| Source | Published operations |
| --- | --- |
| GridControl | Successful inline add/update and each successful bulk deletion; failed attachment saves do not publish complete success |
| ListControl | Successful deletion; add/edit navigation is not a save event |
| DynamicForms | Successful add/update after attachments and saved-item readback |
| EventRegistration | Registration add; cancellation update (`action=cancel`); event add/update after session generation; session capacity update |
| Calendar | Confirmed native-form add/update/delete through the bridge described below |

ListControl's separate DynamicForms editor publishes as **DynamicForms**, not
ListControl. Filter accordingly. Internal EventRegistration slot/attachment/
provisioning operations are not treated as user-facing completed operations.
Other controls are not wired by this implementation.

## Calendar native-form prerequisite

Calendar keeps its native forms. Out-of-box form close/save/cancel callbacks alone
do **not** identify a successful mutation. Supply an approved same-origin
native-form success publisher. Calendar adds `SpseFlowCorrelationId` to the form URL.
Only after confirmed server-side save/delete, the publisher sends an object:

```javascript
window.parent.postMessage({
  type: 'spse:native-form-operation-completed',
  version: 1,
  correlationId: correlationFromFormUrl,
  listName: configuredCalendarListName,
  itemId: confirmedSavedOrDeletedItemId,
  operation: 'update' // 'add' for creation; 'delete' for deletion
}, window.location.origin);
```

The custom publisher must hold the native form's automatic close/redirect while
Calendar handles confirmation and automation; **do not immediately call the native
close callback after postMessage**, which is asynchronous. Calendar owns closing
the frame after success. Cancellation/validation failure must never send a success
message. Installing that publisher is outside this implementation.

The receiver checks origin, the exact iframe window, correlation, list, form mode
and item ID. It reads the saved item (or confirms HTTP 404 for a deletion) using
SharePoint REST before publishing once. Unmatched/duplicate messages cannot start
a collection. Without the publisher, native forms retain their existing behavior
but cannot trigger flows.

## Validation

Run root tests and base validation per [Deployment](Deployment.md). `FlowControl`
has dependency-free Node assertions using its installed legacy TypeScript transpiler
to exercise the actual request/auth adapter and control mutation handlers:

```powershell
Set-Location FlowControl
npm ci
npm test
npx gulp clean
npx gulp build
npx gulp bundle --ship
npx gulp package-solution --ship
```

The root runtime tests cover sequential completion, preflight/failure behavior,
schema/payload handling, filters, queueing and native bridge matching. Authentication
unit tests use synthetic tokens and mocked HTTP/host services, not live identities.
Production package inspection and test-farm acceptance remain mandatory.

References:
[HTTP trigger OAuth and cloud audiences](https://learn.microsoft.com/en-us/power-automate/oauth-authentication),
[MSAL initialization](https://learn.microsoft.com/en-us/entra/msal/javascript/browser/initialization).

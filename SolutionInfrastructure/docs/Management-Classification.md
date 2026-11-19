# Management and live verification

Management is saved design intent or explicitly reviewed asset adoption, not
evidence of compliance, exclusive native ownership, permission grants or deployment.
Live Analyze retains its independent naming, registration/ownership, security,
dependency and reference findings. Drift, missing assets, stale observations,
failed reads and a saved-only report never alter management classification.

## Metadata and compatibility

Format version **1** remains unchanged. `SolutionDefinition`, `ResourceDefinition`
and `PageRegistration` optionally carry `management: { intent: 'managed' }` or
`management: { intent: 'unmanaged' }`. The strict validators reject null, arrays,
missing/unknown intent values and extra metadata properties. Old packages without
the field remain valid. Missing metadata means **Unclassified**, not Unmanaged
and never implicitly Managed. Names, registration, bindings, `create` flags,
capture timestamps and observations do not substitute for this metadata.

Authoring call sites must explicitly mark each newly authored solution, list,
library and page as managed. Capture call sites mark newly captured existing
resources/pages as unmanaged. Capturing or refreshing previously adopted assets
must preserve their reviewed intent. Adoption is a separate explicit reviewed
settings action on each selected definition/resource/page; it changes metadata
only, does not cascade, and does not rename, move, claim or secure native assets.
Do not silently migrate legacy metadata on load or infer adoption from Analyze.

`solutionManagement.managementStatus(subject)` classifies one subject.
`classifySolutionManagement(solution)` aggregates the definition itself and all
registered resource/page definitions:

- Known Managed and Unmanaged participants together yield **Mixed**, even if
  additional participants are unknown.
- Otherwise any unknown participant yields **Unclassified**.
- Otherwise all participants share **Managed** or **Unmanaged**.
- An explicitly managed empty authored definition is **Managed**.

Thus a managed definition containing unmanaged captures is Mixed. An unmanaged
definition containing only unmanaged captures is Unmanaged. Marking a definition
managed does not implicitly adopt its legacy or captured assets. Fields, views,
datasets and captured controls follow their owning resource/page in inventory;
they have no independent adoption metadata in this schema.

## Reporting API

Analysis `status` and inventory/CSV `management` use the four management values;
`outcome`/row `status` continue to report verification or section state separately.
Target management reflects the saved aggregate intent, not target health.
`buildInventoryReport(source, selectedId, clock, includeLive = true)` ignores all
supplied observations when `includeLive` is false and labels evidence sources
**Live Verification Not Included**. The report's `liveVerification` is `included`
or `not included`. Inspection coverage (`complete`) is never management status or
a claim of native compliance. Selected/all table, print and CSV identity rules
are unchanged.

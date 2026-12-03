export type SolutionHelpRole = 'manager' | 'reporter';
export interface ISolutionHelpFeatures { centralTargets?: boolean; reporterDocuments?: boolean; }
export interface ISolutionHelpSection {
  id: string;
  title: string;
  roles: SolutionHelpRole[];
  feature?: 'centralTargets' | 'reporterDocuments';
  prerequisites: string[];
  steps: string[];
  limitations: string[];
  related: string[];
}
export interface ISolutionHelpContent {
  managerTitle: string; reporterTitle: string; introduction: string;
  search: string; clearSearch: string; navigation: string; results: string; noResults: string;
  prerequisites: string; steps: string; limitations: string; related: string;
  close: string; documentation: string; illustration: string; workflow: string;
  managerFlow: string[]; reporterFlow: string[];
  sections: ISolutionHelpSection[];
}

// A bundled locale, replaceable through the component's content prop; never interpreted as HTML.
export const enUsSolutionHelp: ISolutionHelpContent = {
  managerTitle: 'Solution Manager Help',
  reporterTitle: 'Issues and Requests Help',
  introduction: 'Choose a topic or search for the action you want to complete.',
  search: 'Search Help', clearSearch: 'Clear Search', navigation: 'Help Sections',
  results: 'Matching Sections', noResults: 'No matching sections. Clear the search or try another task name.',
  prerequisites: 'Before You Start', steps: 'Steps', limitations: 'Limits and Cautions', related: 'Related Help and Recovery',
  close: 'Close Help', documentation: 'Open User Documentation',
  illustration: 'Instructional workflow illustration, not a screenshot. The numbered steps are listed alongside it.',
  workflow: 'Workflow',
  managerFlow: ['Edit the draft', 'Save Draft', 'Publish Snapshot', 'Compare published snapshot with site', 'Review and Apply Approved Plan'],
  reporterFlow: ['Select the solution', 'Describe the issue or request', 'Save Issue', 'Verify the saved issue and files'],
  sections: [
    {
      id: 'maker-storage', title: 'Prepare Maker Configuration and Metadata', roles: ['manager'],
      prerequisites: ['Connect private Manager storage. Use Manage Lists and Manage Permissions for setup. Shared infrastructure does not require a loaded solution.'],
      steps: [
        'In web part properties or Global Settings, open Maker Storage. Review Storage Location, Review Storage Setup, acknowledge and Apply Reviewed Setup, then Register Verified Storage Location. Both administration surfaces share one persisted registry.',
        'Load a saved solution and select its SharePoint destination. Under Power Platform > Configurations, select the complete Configuration Makers and Runtime Readers audience. Review and apply the exact native partition permissions, not blanket list-root access.',
        'Review Published Metadata and inspect the exact export, including managed columns. Acknowledge schema visibility and Publish Maker Metadata.',
        'Register New Control Configuration with a resource ID from the metadata. Bind its allocated Configuration ID once. Resource ID identifies its business list; native ID remains numeric. Load before updating; Copy as Independent Configuration allocates a different GUID.',
        'In Power Apps, connect to the displayed shared lists. Use indexed Configuration ID and Scope Key equality, then read the current metadata manifest and its resource item IDs. Validate the actual SE connector/gateway with a nondelegation row limit of 1 and records beyond 2,000 and 5,000.',
        'For old hashed-name lists, use Explicit Legacy Migration: pause writers, review, copy/verify, download the mapping report, acknowledge cutover and manually rebind intended apps. Existing apps and native history are never redirected or deleted automatically.'
      ],
      limitations: [
        'Native solution/destination folders isolate shared rows. Makers receive Contribute on configurations and Read on metadata/themes; runtime readers receive Read on all three. Business-data and private Manager permissions are not granted. Native administrators retain their privileges.',
        'Metadata describes the published design and current managed-column policy, not verified live schema. Read only the resource rows referenced by the current publication; failed exports can leave inactive rows.',
        'This is AI-independent configuration infrastructure, not app generation. Configuration edits remain live and are not pinned by Publish Snapshot. Retain old lists for their native history; copying records does not reconstruct historical revisions.',
        'Direct Maker writes are permitted and untrusted: consuming PCFs must validate settings and metadata contracts. Do not store credentials or secrets.'
      ],
      related: ['managed-columns', 'power-platform']
    },
    {
      id: 'themes', title: 'Manage and Publish App Themes', roles: ['manager'],
      prerequisites: ['Use Global Settings for the shared visual catalog. Configure native Maker storage and the solution/destination runtime audience before app publication.'],
      steps: [
        'Under Global Settings > Themes, edit the first baseline or create/import a standalone theme JSON definition. Review the visual tokens and acknowledge Save Theme. Import stages either a new identity or an explicit matching-identity replacement.',
        'Under Power Platform > Theme Manager, import the global base and save visual overrides. Reimport explicitly either preserves or resets overrides; changing global defaults alone never changes a pinned solution base.',
        'Publish Snapshot pins the resolved solution theme privately. Successful verified infrastructure Apply activates that exact theme in its app-readable Maker Themes partition.',
        'For a theme-only update after infrastructure is verified, Review Runtime Theme, inspect the destination, exact theme and native audience, acknowledge and Publish Reviewed Theme. No native Apply is replayed.',
        'Use Export Theme for an independent version-1 JSON definition. From the solution editor it includes saved resolved overrides. Apps/PCFs must explicitly bind to the runtime theme; generated-app variables remain in the separate Generator roadmap.'
      ],
      limitations: [
        'Themes contain visual colors, fonts, sizes and spacing, not control behavior or permissions. Per-control theme selection is not required.',
        'Partial infrastructure work withholds activation. A runtime publication failure is explicit; inspect uncertain current-manifest writes and retained locks before retrying only the separate theme action.',
        'Local tests and packages are not farm deployment, Canvas connector delegation or native worker import/runtime acceptance evidence.'
      ],
      related: ['maker-storage', 'power-platform']
    },
    {
      id: 'managed-columns', title: 'Manage Required Columns Centrally', roles: ['manager'],
      prerequisites: ['Use Global Settings with an account authorized for the shared Manager storage. Policy scope is that storage, not the entire farm.'],
      steps: [
        'Under Managed Columns, add a Manager-defined column, its choices/default and list/library scope, or browse a same-origin reference site and select supported existing site columns.',
        'Use Add Managed Column or Edit Details dialogs; Add Site Columns opens the searchable native browser. Review and acknowledge changes, then Save Managed Columns. Saving the policy does not change native schema or records.',
        'Lists and Libraries displays policy columns separately as read-only. Compare shows the policy revision and reviewed changes; Apply includes the current policy for both new and existing resources.',
        'If the policy changes after Compare, compare again. Internal names/types/source identities cannot be changed after save.',
        'Retire a column to stop managing it without deleting its deployed fields or values, including during cleanup. Re-enable its existing entry to resume management.',
        'Create Site Column separately reviews and confirms an immediate native write at the verified site collection root. It requires Manage Lists and Manage Web there; canceling the staged managed draft does not delete the native column.',
        'Compare lists supported missing destination site-column creation as explicit operations. Reviewed Apply rechecks root identity, permissions and schema before creating and attaching them. Propagate changes to existing shared native definitions separately.'
      ],
      limitations: [
        'Incompatible destination site-column identities are blockers. No local substitute, existing shared-definition overwrite, implicit adoption, content-type creation or permission change is performed.',
        'Required settings/removal of choices can block on populated content. Default values never silently backfill existing records. Manager protection does not prevent privileged SharePoint edits outside Manager.',
        'Policies are local to Manager storage. Global Settings supports portable settings JSON; ZIP export optionally includes themes and managed columns. Import stages explicit keep/import conflicts and does not provision native fields. Policy columns are not ordinary data-mapping/view-designer columns. Native site-column inheritance needs test-farm verification.'
      ],
      related: ['capture', 'publish', 'compare', 'recovery']
    },
    {
      id: 'start', title: 'Get Started and Check Access', roles: ['manager'],
      prerequisites: ['Use the signed-in account authorized for Manager storage and for native operations on the configured web. Storage access does not grant site-wide provisioning rights.'],
      steps: [
        'In web part properties, verify the target web, Manager prefix and Definitions Library. Initially, the configured web serves storage and native operations; do not assume there is a separate deployment destination.',
        'The Manager grows with its content and scrolls with the SharePoint page. In web part properties under Layout, optionally set Minimum Height (px) to reserve space without limiting growth; blank uses natural content height. Dialogs keep their own scrolling limits.',
        'If storage is missing, an administrator uses Manager Storage Access: Initialize / Repair Manager, reviews affected containers and permissions, then confirms. Existing storage must not be adopted merely because its name matches.',
        'Older Documents storage with missing metadata fields may offer Repair Missing Storage Fields first. This repairs and verifies schema without changing permissions or groups. Review access again afterward; unrecognized sharing permissions and incompatible existing fields are not reset automatically.',
        'Create or select a solution and record its name, abbreviation, purpose, responsible team and lifecycle. Save or discard edits before changing storage settings.',
        'Name Decoration (Prefix/Suffix) and Abbreviation are fixed together while registered lists, libraries or associated assets folders exist at any deployment target. After deleting the native items, use Refresh to verify availability without discarding the draft. If deletion cannot be verified, both settings stay locked; a site collection administrator may need to Refresh with full visibility.',
        'Confirm the existing storage environment in properties before its reviewed single-target upgrade. After registering destinations, use Deployment Targets to select their separately verified Dev/Test/Production environment.'
      ],
      limitations: ['URLs must use the current browser origin. No credentials, elevated identity or App Catalog deployment are supplied by this help or the Manager.', 'Initialization, Manager storage grants, tracker access and hosting-page access are separate reviews. A group name or UI role is not a permission grant.'],
      related: ['targets', 'capture', 'issues-manager', 'recovery']
    },
    {
      id: 'capture', title: 'Capture Existing Lists and Libraries in Place', roles: ['manager'],
      prerequisites: ['Select a solution and use Lists and Libraries. Include related lookup targets in the capture review.'],
      steps: [
        'Choose Capture & Register Existing, select existing lists/libraries, and review supported columns, views, exclusions and dependency blockers.',
        'Accept the reviewed definitions into the draft. Existing display names and URLs remain in place; capture does not copy containers or records.',
        'Save Draft to retain accepted definitions and pending registrations. Publish Snapshot, then compare the published snapshot with the site.',
        'Review and apply the registration plan to verify native identities and record ownership/bindings. For later external schema changes, select the resource and use Recapture From Site.',
        'Use Copy Structure as New only when a separate resource with a reviewed new name/URL is intended.',
        'Capture and Copy Structure read columns and views only for selected lists/libraries. Browsing and ownership checks still read shared catalog/registration metadata; Analyze and Compare retain their full inventory.',
        'Standard system-column exclusions appear in collapsed technical details, not as actionable copy warnings. Review the separate warnings about unsupported business columns and settings; native protected columns remain excluded.',
        'The Lists and Libraries command bar groups capture, copy, history, add, import and export. Advanced opens read-only JSON for all defined list/library structures, including defaults and lookup relationships, without records, pages, security or deployment state. Review schema text for sensitivity before manually sharing it for sample-data authoring.'
      ],
      limitations: ['Capture/review/accept do not rename, move, change native schema or change ACLs. Registration alone is not a compliance or Managed certification.', 'Unsupported columns/settings are not exact replicas. Review warnings and dependencies; arbitrary page-control references are not rewritten. Another solution’s ownership is a blocker.'],
      related: ['publish', 'compare', 'pages']
    },
    {
      id: 'publish', title: 'Save a Draft and Publish a Snapshot', roles: ['manager'],
      prerequisites: ['Resolve draft validation errors and review documents, datasets and captured page properties for sensitive information.'],
      steps: [
        'Edit the solution and its resources, then Save Draft. Saving definitions does not provision native lists, data, pages or permissions.',
        'Review the complete saved design, optional Snapshot Release Label and Snapshot Release Notes.',
        'Save Draft first; Publish Snapshot requires a clean saved draft and pins the full design and its referenced content as a release.',
        'Compare the published snapshot, not an unsaved draft, before authorizing infrastructure changes. Later draft edits require a new publication to deploy them.'
      ],
      limitations: ['Publication is not deployment. Deploy Solution orchestrates the selected destinations; individual stage controls remain available for Dev authoring and recovery.', 'Do not put secrets in definitions, notes, files, captured properties or exports.'],
      related: ['deployment', 'compare', 'data', 'advanced']
    },
    {
      id: 'deployment', title: 'Deploy the Whole Solution to Selected Targets', roles: ['manager'],
      prerequisites: ['Save and publish the intended snapshot. Register verified local deployment targets and check their environments. Compatible web parts and modern SitePages must already be available.'],
      steps: [
        'Use a registered Dev target as the default authoring workspace. Capture, design and Infrastructure Compare / Apply use Dev. Other environments are not silently reclassified.',
        'Choose Deploy Solution in the top command bar to open the deployment workspace; opening it does not deploy anything. Check only the destinations for this run. None are preselected; selecting Test never selects Production. The default Dev workspace is excluded.',
        'Review Selected Solution Deployments displays infrastructure changes, environment-included/excluded datasets, assets, pages, security, warnings and blockers for every checked target.',
        'For new or changing infrastructure, projected IDs are review-only. Native data review runs after structure is verified, using the displayed snapshot and matching keys. A conflict stops execution.',
        'Acknowledge every selected destination and required page-update/security/Production-sample approvals, then type the exact solution name and choose Deploy Reviewed Solution.',
        'Execution is sequential: infrastructure, assets, environment-eligible data, pages, then verification. Supported captured references use destination identities and URLs. Missing controls and unsupported references block completion.',
        'Inspect the parent deployment journal and native phase journals. On failure, later phases and targets do not start. Recover a retained phase lock and review again; completed steps are not rolled back.'
      ],
      limitations: ['Pages retain the existing minor-draft behavior; SharePoint publishing/approval is separate. This is not an atomic transaction or a web-part package installer.',
        'ZIP export/import is offline transport between tenants/clouds, not deployment. An imported published snapshot can deploy to locally registered targets without connecting to its original Dev site. Current active-target REST operations remain same-origin.',
        'Whole-solution deployment handles packaged reference/sample data, not automatic live business-data or library-content copying. Use Content Transfer > Copy Selected Content for separately reviewed selected-content copying, or Advanced Migration for its strict full-scope workflow.'],
      related: ['packages', 'compare', 'data', 'assets', 'pages', 'recovery']
    },
    {
      id: 'compare', title: 'Compare and Apply Infrastructure Safely', roles: ['manager'],
      prerequisites: ['Have a saved, published snapshot and native permissions on the configured destination. Stop if the displayed destination is not the intended web.'],
      steps: [
        'Use the default Dev authoring workspace for Infrastructure Compare / Apply. Its current-destination and Multiple Destinations inspections identify their exact scopes. Use Deploy Solution, with explicit destination checkboxes, for the complete multi-stage rollout.',
        'Review every operation, warning and blocker, including Security Grant Differences. Compare includes current/desired grants; Managed Grants replaces only explicitly defined group permissions and preserves unrelated grants. Resolve supported column conflicts through their individual review dialogs.',
        'Keep destructive cleanup off unless its owned-object deletions and dependencies have been explicitly reviewed.',
        'If work remains, acknowledge the reviewed plan and type the exact confirmation requested by the dialog before Apply Approved Plan.',
        'Inspect the run report and compare again after completion. An in-sync result applies to the compared managed structure, not all data, pages or permissions.'
      ],
      limitations: ['Changes to the draft/release, destination or live state can invalidate reviews. Recompare; do not force a stale plan.', 'Applied steps are not transactional. A failed operation may leave successful or partial native changes; there is no automatic rollback. Cleanup can remove column values and is not a backup.'],
      related: ['security', 'recovery', 'advanced']
    },
    {
      id: 'data', title: 'Review and Deploy Portable Datasets', roles: ['manager'],
      prerequisites: ['Confirm the destination environment and apply required infrastructure first. Define an indexed, unique supported business-key column; source item IDs and built-in Title are not portable matching keys.'],
      steps: [
        'On Data, define a Reference or Sample dataset and its eligible environments. Sample data defaults to Dev/Test.',
        'Enter rows, import CSV/JSON or use Import From Existing List to browse a same-origin generic list and select records. The source is read-only; at most 1,000 selected rows / 2 MB JSON are staged. Unsupported people/audit/attachment fields are listed; single lookups use display values, not native IDs. In Review Data Import Mapping, inspect mapped, ignored and static columns and preview converted values.',
        'Resolve ambiguous date order and local/UTC interpretation explicitly; do not assume the browser and SharePoint site timezones match.',
        'Save and publish, then review the destination data plan. Confirm creates or empty-value fills with the review checkbox. Replacing populated values requires the exact solution name because existing data can be overwritten. Including Sample data in Production requires its additional approval.',
        'Review Published Data reads the displayed immutable published release, not newer saved draft rows. Publish a new snapshot when the draft-version warning applies.',
        'Inspect the Data Run Report dialog independently from infrastructure and page outcomes. Acknowledge sensitive content to enable download; closing preserves the run and never cancels or retries work.'
      ],
      limitations: ['This is supported portable reference/sample data, not arbitrary business-data or full library-content migration. Environment/purpose filters are not confidentiality boundaries.', 'A schema comparison does not deploy rows. Target-farm acceptance is required before production use.'],
      related: ['publish', 'packages', 'recovery']
    },
    {
      id: 'deployment-content', title: 'Copy List and Library Content Without Packaging It in the Definition', roles: ['manager'],
      prerequisites: ['Acquire or recapture resources at their source. Register that same-origin source and the destination, save/publish the selection, and apply destination structure and solution-defined security first.'],
      steps: [
        'In List / Library Settings, check Include Data for Deployments or Include Files and Metadata for Deployments. This saves the acquired source identity and copy intent only, not rows or file bytes. Existing definitions remain unchecked.',
        'Select every lookup dependency. One transfer uses one acquired source web; split resources from different source webs into separate solutions. Acquisition still reads structure only. Recapturing at another destination retains the original content source.',
        'Optionally check Preserve Created / Modified Metadata. After all content writes, Manager attempts Created, Modified, Created By and Modified By restoration, using existing matching destination logins without ensuring accounts. Missing people do not prevent attempting the dates.',
        'Open Content Transfer > Copy Selected Content. Use Select Destination to choose an explicit registered destination; none is preselected and source-equivalent destinations are blocked without changing defaults. Capture Live Content reads the acquired source. Inspect rows, attachments, library folders/files, hashes, metadata and source identities. Capture writes nothing to the destination and export remains available without choosing one.',
        'For direct same-origin copying, map people/group business fields to verified destination principal IDs, resolve the mappings, and Review Content Copy. Source numeric IDs are never reused. Empty owned destination containers and current solution-defined security are required.',
        'Review the exact destination and coordination column, acknowledge the copy, type solution name @ destination URL, then Copy Content. Source changes invalidate the review; ordinary infrastructure Apply does not silently copy content.',
        'For another tenant or host, acknowledge download sensitivity and Export Deployment Content. The ZIP extracts into a folder with solution.json, migration.json and named, URL-encoded deployment-files paths. Keep the ZIP unmodified for import.',
        'At the destination use Import Solution Package, save/publish the exact definition, apply structure/security, then Refresh Imported Content and inspect/review/copy the archive. Offline import never fetches archived source URLs.',
        'Inspect the run report for requested and actual Created/Modified metadata and partial-preservation warnings. Unavailable preservation does not block the content copy or claim a restored audit trail.',
        'After interruption, reload the solution and use Load Live Copy Recovery or select the archive and Load Imported Copy Recovery. Resume the retained review/lock, not a fresh create. Live-source drift blocks recovery; inspect uncertain writes rather than releasing locks to replay them.'
      ],
      limitations: ['Current supported content only, with existing row/file/type/size limits. No merge, overwrite, delete, original native IDs, full version history, source ACL cloning or automatic group membership changes.',
        'Direct-copy payloads remain temporary; central recovery journals retain identities/checkpoints but no live-content ZIP. Imported archives are separately staged centrally for recovery, not embedded in the definition.',
        'Optional system-field preservation is best effort, requires native permissions, and must be accepted on the target SE farm. Preserving Created By can affect native own-item access. Verify real permissions and metadata before production.'],
      related: ['security', 'compare', 'packages', 'recovery']
    },
    {
      id: 'pages', title: 'Capture and Deploy Supported Modern Pages', roles: ['manager'],
      prerequisites: ['Use Pages and verify supported modern pages, required controls/packages, resource mappings and local assets.'],
      steps: [
        'Browse and select existing pages for capture, then review captured layout, supported controls, portable properties, metadata and warnings.',
        'Save and publish the captured design. Existing page capture preserves its source location; capture is not a native page deployment.',
        'Validate destination controls and dependencies. Install required SPFx packages through an independently authorized process when needed.',
        'Page capture records source component manifest versions separately from canvas dataVersion. Analyze and Compare alert when a destination lacks a component or has an older version; newer versions require compatibility review. Old captures without a baseline remain Not Verified until recaptured.',
        'After infrastructure is ready, review the separate page deployment plan, destination paths and update approvals; use its explicit confirmation.',
        'Inspect the Pages run report and the destination draft pages. Native publication and actual rendering require separate verification.'
      ],
      limitations: ['Classic pages and unsupported references/settings are blocked rather than silently converted. Not every SharePoint Title Area or external service is portable.', 'A ZIP does not install SPFx packages, guarantee identical rendering or prove acceptance on SharePoint SE.'],
      related: ['assets', 'packages', 'compare', 'recovery']
    },
    {
      id: 'assets', title: 'Package and Deploy Solution Assets', roles: ['manager'],
      prerequisites: ['Save the solution, initialize document storage, select the intended destination and confirm its environment.'],
      steps: [
        'Use Assets to upload permitted files or acquire a file from the selected destination SiteAssets library. Adding an asset creates the solution folder using the same abbreviation and Prefix/Suffix URL convention as lists/libraries: ABCAssets or AssetsABC. HTML and SVG are never executed or previewed here.',
        'Check Definition and ZIP import review verify source assets even without pages. Current Destination, Multiple Destinations Compare and live Analyze also check solution-folder ownership/naming, immutable destination bytes and dependencies. Read-only checks never create folders or deploy files; unreadable evidence stays Not Verified.',
        'Publish a snapshot, then Review Published Asset Deployment. Review destination-relative URLs and CSS/HTML/JSON dependency warnings; asset contents are not automatically rewritten.',
        'Acknowledge the review and deploy. The operation verifies solution-folder ownership, writes content-hash filenames without overwriting existing files, verifies bytes and records a recoverable run.',
        'Captured page assets use the same solution folder and deployment helper. Asset deployment precedes dependent page use.',
        'Removing an asset from the definition never deletes native files. Update page references first; use a separately authorized process for native cleanup.'
      ],
      limitations: ['Farm blocked-file/script policies still apply. A newer control version is not a rendering guarantee.', 'Dynamic dependencies and text assets above the inspection limit remain Not Verified. Adding an asset creates only its solution folder; native file writes still require reviewed deployment. Existing folders are not adopted automatically.'],
      related: ['pages', 'packages', 'compare']
    },
    {
      id: 'security', title: 'Review Solution Permissions Separately', roles: ['manager'],
      prerequisites: ['Use Security with the required native permissions. Check destination groups, mappings and the exact affected scope.'],
      steps: [
        'Select Current Destination directly on Security. Save or discard draft edits before switching; destination changes invalidate prior reviews and local owner selections. Security review stays unavailable until a registered destination is selected and the saved design is published.',
        'Review desired group definitions and profiles. Starter Owners, Members and Readers are draft definitions, not proof of existing native groups or memberships.',
        'Choose and review Permission application behavior: additive retains existing access; Managed Grants reconciles permissions of explicitly granted groups while preserving other principals; lockdown reviews replacement of all grants in its stated scope. Existing profiles are not converted automatically.',
        'For a list, optionally configure Item Read Access and Item Create / Edit Access. Leave Existing Settings Unchanged performs no privacy update. Own means Created By; it is not based on a Person column, profile membership or a filtered view.',
        'For a library, define each top-level private folder and its owner/reviewer permissions. Choose reviewer groups explicitly. After Save Draft and Publish Snapshot, load people/groups already known to the selected destination and select each folder owner. Folder ownership is destination-local, not an exported user mapping.',
        'Review Security Grant Differences, current/requested privacy, folder identities and ACL changes. Compare / Apply explicitly applies or reapplies the reviewed security even without schema changes. Saving, publishing, checking or reviewing does not change permissions. Review each destination separately for a multi-target deployment.',
        'Inspect proposed grants, retained administrator access and inherited/unique scopes before confirming the supported permission operation.',
        'Verify actual native access after application. Review Manager storage, tracker and hosting-page grants through their separate setup flows.'
      ],
      limitations: ['Group memberships and destination identities remain environment-local. UI filters, metadata and names do not enforce security.', 'Administrators and users with Manage Lists, including standard Edit, can bypass native own-item restrictions. Imported/service-created records are not automatically owned by the intended end user.', 'Native own-item settings are list-wide and do not provide ordinary reviewer groups an exception. Use explicitly secured content for group-aware access. Private folders do not upload documents, adopt unowned paths, reset unique child permissions or automatically change existing content.', 'Do not treat schema comparison, capture or importing security design as authorization to copy source permissions.'],
      related: ['start', 'compare', 'issues-manager']
    },
    {
      id: 'packages', title: 'Import and Export: Definitions Are Not a Full Site Clone', roles: ['manager'],
      prerequisites: ['Save or discard edits and resolve active locks before importing. Review all selected content for sensitivity before export.'],
      steps: [
        'Use Import and Export in the top command bar. Import accepts a solution ZIP package or an advanced definition-only JSON file. ZIP import retains its explicit package review. JSON stages a draft; review and save it before publishing. These packages are not full live-site backups.',
        'Use the toolbar Export review to select a saved draft or published snapshot and choose ZIP or definition-only JSON. Review the selected source and acknowledge sensitivity.',
        'ZIP carries the selected definition and referenced supported document bytes, captured datasets/pages and reviewed optional issues/operations/evidence. JSON does not embed document binaries.',
        'Use Import Solution Package, validate and inspect the staged contents and destination, then provide the requested acknowledgement and exact solution-name confirmation.',
        'An existing solution ID replaces its draft while retaining destination ownership bindings; a new ID creates a separate solution. Check names/URLs for a separately managed copy.',
        'Review destination mappings and dependencies, publish, then use Deploy Solution to select the local destinations. Export/import never activates or deploys a foreign cloud target. Optional issue metadata imports require their own reviewed Operations action.'
      ],
      limitations: [
        'Export Solution Package is not full-fidelity migration: live business data/library files are not automatically captured. Native ACLs/group memberships, full histories, recycle bins, workflows, credentials and SPFx package installation are not cloned.',
        'Definition JSON is limited to 5 MB per solution and 1 MB per resource. Supporting solution documents are limited to 20,000,000 bytes each and 50 documents. Documents and issue evidence share a 100,000,000-byte binary budget, with at most 500 supporting issue files and a 108,000,000-byte ZIP limit. Browser memory and stricter farm limits also apply.',
        'Keep exported ZIP archives unmodified. Recompressed/encrypted, unsafe-path, missing/extra-entry, corrupt or oversized archives are rejected. Stricter farm limits can apply. No silent truncation is promised.',
        'Import does not publish, apply, delete omitted native resources or restore native histories. Interrupted multi-file writes are not atomic; inspect saved state and locks before retrying.'
      ],
      related: ['migration', 'advanced', 'recovery', 'data', 'pages']
    },
    {
      id: 'migration', title: 'Complete Supported Current-State Migration and Recovery', roles: ['manager'],
      prerequisites: ['Use a saved solution with an explicitly registered active destination on the Manager browser origin. Offline ZIPs may originate from another instance/host; restore never fetches archived source URLs. Empty owned destination containers and compatible modern SitePages/minor versions are required. No App Catalog installation or credentials are provided.'],
      steps: [
        'In Content Transfer > Advanced Migration, optionally include central tracker issues/comments/evidence, then capture and preflight from the authoring source. Review the inventory, sizes, sensitivity and limitations before downloading the verified complete ZIP. Explicitly select the registered destination before restore review; Files/Documents is supporting file management, not migration.',
        'Import Solution Package validates and stages the exact migration archive centrally and saves a draft only. After reload, refresh staged migrations and select the archive by its SHA256.',
        'Select/register the destination, publish the exact staged draft, compare/apply infrastructure with cleanup off, and deploy/verify refreshed pages/assets through the existing separate Pages review.',
        'Inspect the staged inventory. Explicitly map every source user/site group to an existing destination principal ID and resolve identities. Separately review/apply additive group memberships; no source account is automatically ensured or granted access.',
        'Review/apply destination ACLs through Security/Apply or administrator review. Exact mapped permission masks, inheritance and memberships must verify before content restoration.',
        'Review the exact target/archive/schema fingerprints and the deterministic SIMMigrationKey field/claim added to each container. Acknowledge the changes and type the displayed solution name @ destination URL to restore current rows, attachments, library folders/files and writable metadata.',
        'After interruption, refresh/select the archive and Load retained review to resume the same target-bound journal/lock. Reconciliation verifies row markers, new lookup IDs, metadata and byte hashes; it never blindly retries uncertain creates.'
      ],
      limitations: [
        'Limits: 5,000 rows, 500 migration files, 50 resources, 100 MB combined binary contents, 20 MB per file and 5 MB manifest. Unsupported required content and source drift block strict complete capture; partial archives cannot enter strict restore.',
        'Cyclic lookups, unique-child permissions, multi-value users/lookups, unsupported identities, custom content types, required checkout/moderation, embedded local text/HTML references and unmapped/native-ID local URLs block supported complete migration.',
        'No full native version/audit/workflow/recycle-bin history, source user creation, silent ACL replacement or automatic deletion/overwrite is supplied. File/folder creation interrupted before its marker is verified needs operator investigation. Do not release a migration lock to replay uncertain writes.',
        'Rows/files, pages/assets, issue import and security are separate reviewed operations. A successful local test/build is not proof of on-premises deployment or live-farm acceptance.'
      ],
      related: ['packages', 'targets', 'pages', 'security', 'recovery']
    },
    {
      id: 'advanced', title: 'Advanced JSON and Design History: Restore a Definition, Not the Site', roles: ['manager'],
      prerequisites: ['Save or discard current edits. Select the intended solution and whole-solution or individual-resource history scope.'],
      steps: [
        'Use Advanced to inspect/edit supported definition JSON and Load JSON into the designer. JSON is data, not executable provisioning code; validate and review before saving.',
        'In Design History, select a version and Preview. Review the selected/current versions and changes; selecting or previewing a version is read-only.',
        'Before confirming Restore selected version as draft, verify the version, solution/resource and affected draft scope. Cancel leaves the draft unchanged.',
        'A confirmed restoration saves a new draft revision. Resource-only restoration preserves other resource definitions; whole-solution restoration replaces the design scope.',
        'Review the restored draft, then separately publish, compare and authorize any desired native changes.'
      ],
      limitations: ['Restore does not revert deployed lists, rows, deleted values, pages or permissions and does not remove newer native columns automatically.', 'Stale edits, locks or pending operations must be resolved rather than overwritten. If preview fails, inspect the displayed error and version/scope; do not assume Restore is a native rollback.'],
      related: ['publish', 'compare', 'recovery']
    },
    {
      id: 'issues-manager', title: 'Set Up Issue Tracking and Participant Access', roles: ['manager'],
      prerequisites: ['Use Issues and Requests. Tracker storage, its public solution catalog and effective Add/Edit permissions must be configured; private Manager access alone is insufficient.'],
      steps: [
        'An administrator uses Issue Storage Access to review tracker setup and administrator/participant permissions.',
        'For existing trackers, review Initialize / Repair Issue Storage to add Request and the shared event journal, then review tracker access again.',
        'Synchronize the saved solution’s public tracker catalog, including current snapshot references. Repeat after relevant publications or identity changes.',
        'Use Add Issue for a Bug, Request for a new feature, Enhancement to an existing feature, or Risk. Authorized administrators can also create Tasks and assign work.',
        'Select affected resources/snapshot where known, describe reproducible steps and expected/actual results, stage supported files, then Save Issue.',
        'If Add or Save is unavailable, read the setup/catalog/access explanation and have an administrator fix the actual prerequisite. Do not bypass native permissions.',
        'If an item saved but its event is pending, use Retry Event Journal. Do not submit the item again. Administrators can connect the journal to their notification automation.'
      ],
      limitations: ['Issue editing is independent of Save Draft and Publish Snapshot. Fixed-in is a declaration, not proof of deployment; deployments do not automatically close issues.', 'Tracker views are filters, not security boundaries. SharePoint has no per-column issue permissions, and other grants can increase effective access.', 'The event journal covers changes made through Solution Manager, not edits made directly in SharePoint. Notification delivery and Power Automate configuration remain separate.'],
      related: ['submit', 'files', 'recovery']
    },
    {
      id: 'submit', title: 'Submit and Follow Up on an Issue or Request', roles: ['manager', 'reporter'],
      prerequisites: ['Select an available solution. If none are listed, ask the solution owner to check tracker setup and your access.'],
      steps: [
        'Open the submission dialog for your solution. Choose Bug for a problem, Request for a new feature, or Enhancement for an improvement to an existing feature. Task creation and assignment are reserved for authorized administrators.',
        'Give a concise title, expected/actual behavior, reproduction steps and impact. Select affected resource, page, component and snapshot references when known.',
        'Stage permitted supporting files if needed, review for sensitive information, and Save Issue.',
        'Check the saved item and any file uploads in My Issues. Open an existing item to add a comment or update your submission when permitted. Closed items remain available.',
        'If no solutions or Add action are available, ask an administrator to verify tracker setup, catalog synchronization and your effective access.'
      ],
      limitations: ['Routine submission does not require the native New Item form, publishing a solution or provisioning infrastructure.', 'Authorized tracker readers can see tracker issues; filters are not confidentiality controls. Do not include passwords, credentials or sensitive customer data. This is lightweight tracking, not a project/sprint scheduler.'],
      related: ['files', 'documents', 'recovery']
    },
    {
      id: 'files', title: 'Supporting Issue Files and Safe Retry', roles: ['manager', 'reporter'],
      prerequisites: ['An administrator must explicitly enable/repair native Issues attachments. Files inherit issue permissions and are not private solution Documents.'],
      steps: [
        'Stage DOCX, XLSX, PPTX, PDF, TXT, PNG or JPG/JPEG supporting files in the issue editor and check the filenames and contents.',
        'Save Issue first saves the issue record, then uploads files. Inspect each upload result rather than submitting a second issue.',
        'If an upload fails after the issue is saved, retain the editor and retry remaining files against that same saved issue.',
        'If creation cannot be verified and Save is disabled, refresh and locate the saved record before submitting again. Existing filenames are not silently overwritten.',
        'Review the filename and confirmation before removing a saved file. Closing the editor discards staged files, not saved records or attachments.'
      ],
      limitations: ['Limits: 20 MB per file, 20 files and 100 MB per issue, subject to stricter farm settings. Executable, script and macro-enabled formats are rejected; these checks are not malware scanning.', 'Native attachment binaries have no independent version history. Item history is not a binary restore mechanism; previously downloaded files cannot be revoked.'],
      related: ['submit', 'recovery']
    },
    {
      id: 'documents', title: 'Find Approved Solution Guidance', roles: ['manager', 'reporter'],
      prerequisites: ['Use Solution Documents to find guidance shared with you. Private solution definitions and documents are not required.'],
      steps: [
        'Ask the solution owner for approved user guides, training material and the revision relevant to your solution.',
        'Select the Solution Documents tab, check the shared published revision and use its verified download action.',
        'If a file is missing or access is denied, ask the owner to verify publication and your audience’s native access. Do not request private-library permissions as a workaround.'
      ],
      limitations: ['Uploading a private document does not share it. The solution owner must review and share a published revision.', 'If document sharing is unavailable, ask the solution owner for an approved copy. Previously downloaded files cannot be recalled.'],
      related: ['submit', 'recovery']
    },
    {
      id: 'shared-documents', title: 'Shared Solution Documents', roles: ['manager', 'reporter'], feature: 'reporterDocuments',
      prerequisites: ['An administrator must set up document sharing and review its audience.'],
      steps: [
        'In Solution Documents, select the solution and review the published title, category and revision.',
        'Download only the approved published revision. Report a missing/denied link to the owner rather than opening private storage.',
        'Operators explicitly publish, replace or withdraw approved revisions through the document publication review. Updating a private draft alone does not publish new bytes.',
        'In Edit Document Properties, Save updates only the selected document category and description in the saved solution definition. It does not reupload, publish, share or deploy the document, or save unsaved edits elsewhere.'
      ],
      limitations: ['Published-document item permissions, not UI filtering, determine the audience. Withdrawals cannot revoke copies already downloaded.', 'Sharing requires verified current and historical bytes and access; a failed review or permission operation is not success. Withdraw sharing before native edits. Legacy reporter-library copies require explicit administrator review.'],
      related: ['documents', 'recovery']
    },
    {
      id: 'targets', title: 'Central Registry and Selected Deployment Targets', roles: ['manager'], feature: 'centralTargets',
      prerequisites: ['Save or discard edits and stop other operators before registration. Confirm the existing storage environment before upgrading its original target. Central storage access does not grant destination permissions.'],
      steps: [
        'Open Global Settings using the icon beside the environment. Define shared destinations here; they become available to all solutions but are not automatically assigned or deployed.',
        'Select a saved solution, open Solution Settings, then Deployment Targets. Choose a shared destination without entering its URL and environment again. For an existing solution, register the original site first to preserve its deployment details.',
        'Check the destination, environment and preserved deployment details. Pause other people making changes, check the review acknowledgment, then choose Register Reviewed Target. Target registration does not require typing a confirmation phrase.',
        'Registration clears the completed review, refreshes the registered targets and keeps Deployment Targets open without switching your active destination. Choose Selected Destination separately to switch. If the change was saved but details could not refresh, use Reload Targets instead of registering again.',
        'Registered targets show whether their native destination is already in the shared catalog. Review Add to Shared Catalog is optional and only shares destination details with other solutions; it does not deploy content or share this solution history.',
        'Use Set as Default on a registered destination to choose the starting destination when this saved solution is opened. Changing the default does not switch the active destination, change bindings or deploy anything. Without an explicit default, select a destination; the first registered row is never silently selected.',
        'Inventory / Analyze discovers central registration metadata first. Check the destinations to inspect, then analyze. Unselected destinations are not read or initialized; inaccessible targets and unknown component versions remain Not Verified.',
        'Keep definitions, documents, issues and run journals central. Choose Selected destination for ordinary operations, or explicitly check multiple targets on Compare/Apply. Compare each selected target, review each plan and security mapping, and type each solution name @ destination URL confirmation.',
        'Changing targets invalidates infrastructure, data, page and security reviews. Recompare and reapprove for the selected destination.',
        'Apply reviewed selected targets runs sequentially and stops at the first failed or incomplete target. Earlier successes are not rolled back; later targets remain not applied. Inspect and recover only the owning target journals and locks.'
      ],
      limitations: [
        'Registration reviews the hidden SPSManagerCoordination destination list. It inherits destination-web permissions; hidden is not private. Registration does not grant access or initialize another full Manager. Registries using that destination must agree on its environment.',
        'Packages do not activate source target bindings or credentials. Signed-in native permissions are required on both central storage and destination.',
        'There is no cross-origin or unreviewed broadcast Apply, target edit/removal or environment reclassification. A central solution-level lock serializes targets; one target must not reuse or release another target’s retained lock.',
        'Management classification describes the saved management intent, not deployment success or verified site compliance. Use live analysis for destination checks; saved-definition reports do not include live verification.'
      ],
      related: ['compare', 'security', 'recovery']
    },
    {
      id: 'run-recovery', title: 'Manager: Inspect Interrupted Operations', roles: ['manager'],
      prerequisites: ['Stop competing sessions and identify the correct solution, destination and operation before changing a lock.'],
      steps: [
        'Inspect Run History and the relevant Infrastructure, Data, Pages or Operations report. Verify partial/uncertain writes before retrying.',
        'View Report opens a dialog containing the recorded run and its download controls. Review the report for sensitive information, then choose HTML, CSV or JSON beside Download Run Report; HTML is the default readable report.',
        'Retain the exact original import ZIP if a journal requires its bytes to resume. Source deployment history is not destination deployment evidence.',
        'Before considering Release Interrupted Lock, inspect active/child operations and follow their explicit recovery/resume workflow. Never clear locks blindly.',
        'For a solution that was saved but cannot load after an interrupted initial creation, select it and review Repair selected incomplete solution creation in the property-pane Manager setup section.'
      ],
      limitations: ['Successful steps remain in place after failure. Recovery cannot promise transaction rollback.', 'Do not delete historical content, ownership files or journals to suppress an error.'],
      related: ['compare', 'packages', 'recovery']
    },
    {
      id: 'recovery', title: 'Errors, Recovery and Further Documentation', roles: ['manager', 'reporter'],
      prerequisites: ['Record the displayed operation, error/request ID, solution and destination without including secrets.'],
      steps: [
        'For an issue save/upload failure, inspect the existing saved issue before retrying. Do not create duplicates while the result is uncertain.',
        'For missing setup, documents or permissions, give the administrator the exact prerequisite/error. A help role or successful sign-in does not grant native access.',
        'If a problem persists, send the solution owner the reproducible steps and the displayed error/request ID through the approved support channel.',
        'Use the maintained Solution Manager user documentation for detailed limitations and recovery. If no documentation action is configured here, request docs/SolutionInfrastructure.md from the maintainer.'
      ],
      limitations: ['Recovery does not promise rollback. Do not delete historical content, ownership files or journals to suppress an error.', 'A local build, package check or in-sync comparison is not proof of App Catalog deployment or production acceptance.'],
      related: ['submit', 'files', 'run-recovery']
    }
  ]
};

export function solutionHelpSections(content: ISolutionHelpContent, role: SolutionHelpRole,
  features: ISolutionHelpFeatures = {}, query: string = ''): ISolutionHelpSection[] {
  const terms = query.toLowerCase().trim().split(/\s+/).filter(term => !!term);
  return content.sections.filter(section => section.roles.indexOf(role) >= 0 &&
    (!section.feature || features[section.feature] === true)).filter(section => {
    const text = [section.title].concat(section.prerequisites, section.steps, section.limitations).join(' ').toLowerCase();
    return terms.every(term => text.indexOf(term) >= 0);
  });
}

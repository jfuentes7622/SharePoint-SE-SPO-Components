# SPS Solution Manager

Independent SPFx 1.5.1 web part for designing, versioning, comparing and provisioning
SharePoint SE solutions, preserving SharePoint Online support. The project,
aliases and package retain their SolutionInfrastructure identities.

## Current Version And Deployment

- npm package: `1.0.104`; SharePoint solution/feature: `1.0.0.104`.
- Package output: `sharepoint/solution/sps-solution-infrastructure.sppkg`.

Use isolated Node 10.24.1 / npm 6.14.12, TypeScript 2.4.2 and React 15.6.2.
Follow the [SPFx baseline](../docs/SPFx-Version.md) and
[deployment validation](../docs/Deployment.md). Package checks and local mocks
do not establish App Catalog deployment or native farm acceptance.

## Setup And Storage

1. Deploy the freshly validated package through an authorized App Catalog process
   and add **SPS Solution Manager** to a page.
2. In web part properties, configure the same-origin target web, Manager prefix
   and dedicated Definitions Library. Default storage uses `SIMSolutions`,
   `SIMDefinitions`, `SIMRuns` and `SIMDocuments`.
3. Under **Manager Storage Access**, select allowed principals. Use
   **Initialize / Repair Manager**, review the exact storage/grants, acknowledge
   permission changes and apply with the required native administrator rights.
4. Confirm Dev, Test or Production environment before data deployment.
5. Create or acquire a solution, save the draft, publish a snapshot, explicitly
   select a registered destination and review changes before applying them.

Initialization creates Manager storage, not business solutions or their data.
Use one Manager storage configuration per target web; pages may share it.
Do not point at unrelated content libraries, rename owned containers or manually
edit registry/claim files. Changing a storage name selects different storage;
it does not migrate existing records. See the
[setup and permission guide](../docs/SolutionInfrastructure.md#setup).

## Workspaces And Safeguards

- **Lists And Libraries:** capture/design schemas, views and deployment-content
  settings; compare native infrastructure before explicit reviewed Apply.
- **Content Transfer:** copy acquired source data/files directly to an explicitly
  selected destination, without saving that live dataset in the solution.
  Offline content archives support separately reviewed cross-origin moves.
- **Data:** package selected reference/sample rows with mapping, keys and
  Dev/Test/Production filtering. Production samples require separate approval.
- **Files/Documents:** maintain supporting documents and complete ZIP transfer.
- **Pages:** capture metadata/assets, review destination control compatibility
  and separately approve draft-page deployment.
- **Power Platform:** manage configurations, themes, metadata, paired environments,
  reviewed packages and connected operations. Shared Maker storage is separate
  from private Manager storage and requires reviewed native permissions.
- **Run History:** inspect retained reports and interrupted-run state; closing a
  progress/report dialog does not cancel, retry or replay native operations.

The web part uses the current user's SharePoint REST permissions, not Graph,
credential storage, permission elevation or browser-run PowerShell.
Content-copy metadata preservation depends on destination capabilities, native
rights and resolvable people. It does not imply preserved native IDs, permissions
or full version history. Power Platform workers and the operator-run companion
have separate authentication and deployment prerequisites.

## Document Library Sample Data

Import rows or explicitly selected source-library documents, then map file paths
and supported metadata. Choose one **File Action** for all rows, or explicitly
enable advanced per-row actions:

- **Upload:** pin supplied original file bytes and mapped metadata.
- **Generate:** create real DOCX, XLSX, PDF or TXT sample files during import.
  Generated `.doc`/`.xls` paths become `.docx`/`.xlsx`; unsupported formats block.
- **Update Existing File Metadata Only:** update an existing destination file.
  It stores no file bytes and cannot create a document without a file.

Irrelevant source-file, supplied-file, generated-content and per-row controls
are disabled according to the actions actually used. Complete solution ZIPs
carry pinned sample bytes/hashes; row JSON alone does not. Import is not a
deployment, and generated files are not regenerated during deployment.
Existing different content is not overwritten; uncertain writes retain the run
lock for inspection rather than automatically retrying or rolling back.

See the [full sample-data contract](../docs/SolutionInfrastructure.md#document-library-sample-datasets)
for limits, same-origin source imports, metadata exclusions, supported destinations,
mapping and collision checks.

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

With the root toolchain, run repository checks and
`.\scripts\validate-package.ps1 -Project SolutionInfrastructure` after a fresh
production build. Central package collection copies the package; it does not deploy.
Verify native permissions, provisioning, upgrades, concurrency, content/files,
metadata preservation and recovery on the actual authorized SE test farm.

Development presets are `default` (SPO) and `navinLab` (SPS), with HTTPS port 4321
and workbench API port 5432. Use `npx gulp serve` or
`npx gulp serve --config=navinLab`.

The [full operating guide](../docs/SolutionInfrastructure.md) is authoritative for
workflow-specific approvals, ownership, storage, cleanup and recovery limitations.

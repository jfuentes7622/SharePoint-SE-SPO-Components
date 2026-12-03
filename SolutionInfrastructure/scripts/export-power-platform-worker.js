'use strict';

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const vm = require('vm');
const JSZip = require('jszip');

const displayName = 'Solution Manager Power Platform Worker - Configure Before Use';
const fields = ['StorageWebUrl', 'RequestsListId', 'PoliciesListId', 'ResultsFolder', 'StagingFolder', 'ArtifactsFolder',
  'TenantId', 'EnvironmentRegistrationId', 'PowerPlatformEnvironmentId', 'DataverseUrl', 'PublisherId'];

function configurationSchema() {
  const guid = { type: 'string', pattern: '^(?!00000000-0000-0000-0000-000000000000$)[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}$' };
  const origin = '(?!.*\\.invalid(?:[:/]|$))[A-Za-z0-9][A-Za-z0-9._-]*(?::[0-9]{1,5})?';
  const folder = { type: 'string', pattern: '^/(?!/|\\.{1,2}(?:/|$))(?!.*(?:REPLACE|/\\.{1,2}(?:/|$)|[\'?#\\\\]))[^\\x00-\\x1f]+$' };
  return { type: 'object', additionalProperties: false, required: ['Configured'].concat(fields), properties: {
    Configured: { type: 'boolean', enum: [true] },
    StorageWebUrl: { type: 'string', pattern: '^https?://' + origin + '(?:/[A-Za-z0-9_~!$&()+,;=@%.-]+)*$' },
    RequestsListId: guid, PoliciesListId: guid, PublisherId: guid, TenantId: guid,
    ResultsFolder: folder, StagingFolder: folder, ArtifactsFolder: folder,
    EnvironmentRegistrationId: { type: 'string', pattern: '^(?!00000000000000000000000000000000$)[a-f0-9]{32}$' },
    PowerPlatformEnvironmentId: { type: 'string', pattern: '^(?!REPLACE)[A-Za-z0-9][A-Za-z0-9-]{0,119}$' },
    DataverseUrl: { type: 'string', pattern: '^https://' + origin + '$' }
  } };
}

function configureDefinition(definition, markers) {
  function expression(field) { return "outputs('Configure_Worker')?['" + field + "']"; }
  function rewrite(value) {
    if (typeof value === 'string') {
      for (const field of fields) {
        const marker = markers[field], reference = expression(field);
        if (value === marker) { return '@' + reference; }
        if (value.charAt(0) === '@' && value.charAt(1) !== '{') {
          value = value.split("'" + marker + "'").join(reference);
          if (value.indexOf(marker) >= 0) { throw new Error('Unmapped worker expression placeholder: ' + field); }
        } else {
          value = value.split(marker).join('@{' + reference + '}');
        }
      }
      return value;
    }
    if (Array.isArray(value)) { return value.map(rewrite); }
    if (value && typeof value === 'object') {
      const result = {};
      Object.keys(value).forEach(key => { result[key] = rewrite(value[key]); });
      return result;
    }
    return value;
  }
  const actions = rewrite(definition.actions), configuration = { Configured: false };
  fields.forEach(field => { configuration[field] = 'REPLACE_' + field; });
  configuration.StorageWebUrl = 'https://configure-before-use.invalid/sites/manager';
  configuration.DataverseUrl = 'https://configure-before-use.invalid';
  const root = "concat(if(equals(uriPath(outputs('Configure_Worker')?['StorageWebUrl']),'/'),'',uriPath(outputs('Configure_Worker')?['StorageWebUrl'])),'/')";
  const sameWeb = ['ResultsFolder', 'StagingFolder', 'ArtifactsFolder'].map(field =>
    'startsWith(toLower(' + expression(field) + '),toLower(' + root + '))');
  definition.actions = {
    Configure_Worker: { type: 'Compose', inputs: configuration, runAfter: {} },
    Validate_Configuration: { type: 'ParseJson', inputs: { content: "@outputs('Configure_Worker')", schema: configurationSchema() },
      runAfter: { Configure_Worker: ['Succeeded'] } },
    Configuration_Ready: { type: 'If', expression: '@and(' + sameWeb.join(',') + ')', actions: {},
      else: { actions: { Reject_Configuration: { type: 'Terminate', inputs: { runStatus: 'Failed',
        runError: { code: 'WorkerNotConfigured', message: 'Configure Worker folders must belong to the configured Manager storage web.' } }, runAfter: {} } } },
      runAfter: { Validate_Configuration: ['Succeeded'] } },
    ...actions
  };
  definition.actions.Read_request.runAfter = { Configuration_Ready: ['Succeeded'] };
  const trigger = definition.triggers.Request_created;
  trigger.inputs.parameters.dataset = configuration.StorageWebUrl;
  trigger.inputs.parameters.table = '00000000-0000-0000-0000-000000000000';
  return definition;
}

async function createReusableWorkerPackage(templates, targets) {
  const environment = { id: '', label: 'Configure Before Use', environment: 'Dev', cloud: 'Commercial',
    tenantId: '44444444-4444-4444-4444-444444444444', environmentId: 'worker-template-environment',
    dataverseUrl: 'https://worker-template-dataverse.invalid' };
  environment.id = targets.powerPlatformEnvironmentId(environment);
  const options = { webUrl: 'https://worker-template-storage.invalid/sites/worker-template', prefix: 'SIM',
    requestsId: '11111111-1111-1111-1111-111111111111', policiesId: '22222222-2222-2222-2222-222222222222',
    publisherId: '33333333-3333-3333-3333-333333333333',
    results: '/sites/worker-template/SIMPPResults', staging: '/sites/worker-template/SIMPPStaging',
    artifacts: '/sites/worker-template/SIMPowerPlatformArtifacts', environment };
  const markers = { StorageWebUrl: options.webUrl, RequestsListId: options.requestsId, PoliciesListId: options.policiesId,
    ResultsFolder: options.results, StagingFolder: options.staging, ArtifactsFolder: options.artifacts,
    TenantId: environment.tenantId, EnvironmentRegistrationId: environment.id,
    PowerPlatformEnvironmentId: environment.environmentId, DataverseUrl: environment.dataverseUrl, PublisherId: options.publisherId };
  const zip = await JSZip.loadAsync(await templates.exportWorkerFlow(options));
  const manifest = JSON.parse(await zip.file('manifest.json').async('string'));
  const flowIds = Object.keys(manifest.resources).filter(id => manifest.resources[id].type === 'Microsoft.Flow/flows');
  if (flowIds.length !== 1) { throw new Error('Expected exactly one reusable worker flow.'); }
  const id = flowIds[0], filename = 'Microsoft.Flow/flows/' + id + '/definition.json';
  const flow = JSON.parse(await zip.file(filename).async('string'));
  flow.properties.definition = configureDefinition(flow.properties.definition, markers);
  flow.properties.displayName = displayName;
  flow.properties.state = 'Stopped';
  manifest.details.displayName = displayName;
  manifest.details.description = 'Legacy non-solution flow package; not for Solutions Import. See IMPORT-README.txt. Configure the trigger and Configure Worker action before enabling. No credentials included.';
  manifest.resources[id].details.displayName = displayName;
  const serialized = JSON.stringify(flow, undefined, 2);
  fields.forEach(field => {
    if (serialized.indexOf(markers[field]) >= 0) { throw new Error('Unreplaced template identity: ' + field); }
  });
  zip.file(filename, serialized);
  zip.file('manifest.json', JSON.stringify(manifest, undefined, 2));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const setupInstructions = `SOLUTION MANAGER POWER PLATFORM WORKER

Legacy import file: solution-manager-power-platform-worker.zip
Compatible contract: Solution Manager 1.0.0.92

PACKAGE FORMAT AND SOLUTION-ONLY ENVIRONMENTS
This generated ZIP is a legacy non-solution flow package, NOT a Dataverse
solution. A Solutions import error about missing solution.xml,
customizations.xml or [Content_Types].xml indicates incompatible package formats.
Do not add placeholder XML, rename/repack the ZIP as a solution, or change
tenant policy. Tenant settings have not been inspected.

Microsoft documents that Create in Dataverse solutions blocks legacy imports.
If that applies, STOP the legacy setup below and use the native solution route:
1. An authorized maker needs an approved Dataverse authoring environment,
   solution/publisher privileges and the four permitted Microsoft connections.
   No such authenticated authoring or native export has been performed here.
2. Where legacy import is already permitted in that authoring environment,
   import the worker there, keep it OFF and add it to a new dedicated unmanaged
   solution using Add Existing > Automation > Cloud Flow > Outside Dataverse.
   This is not permission to change policy or use an unapproved environment.
   Otherwise the worker must be authored natively in an approved solution.
   Microsoft documents authenticated workflow-table authoring via SDK/Web API;
   the legacy definition is not itself a solution component or native export.
3. Add/convert all four connections to native solution connection references.
   Add Existing alone does NOT automatically convert them. Use Flow Checker's
   Use Connection References migration, then select references in the SAME
   solution for the trigger and EVERY connector action. Save and review them.
   Retain all configuration/authorization guards, trigger concurrency=1,
   disabled retries, exact-revision approval and durable no-replay claims.
   Leave Configured=false and the worker OFF for a reusable native template.
4. Export the solution through Solutions > Export to a NEW, distinct native
   solution ZIP. Include the cloud flow and all four connection references.
   A maintainer can instead use authenticated pac solution export --name
   <actual-solution-unique-name> --path <new-native-solution.zip>.
   pac solution init scaffolds a project; it does not convert this worker.
   pac solution pack packages native solution sources; it does not convert
   legacy flow packages or establish native import acceptance.
5. In the solution-only destination use Solutions > Import with that genuine
   native export, bind all four references and verify the worker remains OFF.
   Complete configuration and protected policies below, then the live
   acceptance checklist. Verify no authoring-site bindings remain.
If approved native authoring/export cannot be supplied, the solution-only
delivery is BLOCKED. No fixed native ZIP has been produced by this generator.

ONE WORKER TEMPLATE, ONE COPY PER REGISTERED POWER PLATFORM ENVIRONMENT
This worker supports Discover Flows, Discover Apps, Reviewed Preparation,
Native Capture / Recapture and Exact-Revision Deployment. Policies decide which
operations are allowed. The same package supports SPO storage directly or SE
storage using your existing SharePoint gateway connection.

No local PowerShell, PAC or custom app registration is required for the legacy
browser route where permitted. Microsoft connector sign-ins, premium licensing, maker /
solution privileges, DLP and a working storage connection are still required.

IMPORT AND CONFIGURE
1. In Solution Manager Global Settings, register environments and workers.
   Review / Apply Worker Storage Access to create the secured request, policy,
   result and staging containers. Complete the solution's authoring environment
   and destination pairings. This ZIP does not provision SharePoint storage.
2. In Power Automate My Flows, select Import Package (Legacy), upload the ZIP,
   choose Create As New and bind all four connections:
     - SharePoint
     - Power Automate Management
     - Power Apps for Makers
     - Microsoft Dataverse
   For SE, select the existing gateway-backed SharePoint connection.
   If legacy import is absent or blocked, do not retry through Solutions >
   Import. Use the native solution route above, even if the portal offers
   both import commands.
3. Keep the imported flow OFF while configuring. Its exported state is Stopped;
   verify actual imported state. The unconfigured guard also blocks native work.
4. On Request Created, set Site Address to Manager's storage web and List Name
   to its PPRequests list. The initial .invalid site / zero GUID are intentional.
   Use the same site/list as the Configure Worker action. Keep concurrency at 1.
5. Edit the Configure Worker Compose action's Inputs as a JSON OBJECT. Replace
   all values below. Do not wrap the entire object in quotes.

   Configured                    Keep false until all settings are reviewed.
   StorageWebUrl                 Actual Manager storage web, no trailing slash.
   RequestsListId                Native GUID of <Prefix>PPRequests, no braces.
   PoliciesListId                Native GUID of <Prefix>PPPolicies, no braces.
   ResultsFolder                 Server-relative root of <Prefix>PPResults.
   StagingFolder                 Server-relative root of <Prefix>PPStaging.
   ArtifactsFolder               Server-relative root of
                                 <Prefix>PowerPlatformArtifacts.
   TenantId                      Tenant GUID from Global Settings.
   EnvironmentRegistrationId     Manager's 32-character environment registration
                                 ID, NOT the native Power Platform environment ID.
   PowerPlatformEnvironmentId    Native Power Platform environment ID from
                                 Global Settings (for example Default-<GUID>).
   DataverseUrl                  Registered plain HTTPS Dataverse origin,
                                 without a trailing slash.
   PublisherId                   Existing native Dataverse publisher GUID.

   Example folders: /sites/Manager/SIMPPResults and /sites/Manager/SIMPPStaging.
   Use your ACTUAL paths and prefix; example values are not deployable settings.
   All three folders must be inside StorageWebUrl.
6. Obtain list GUIDs from each SharePoint list's List Settings URL (List=GUID);
   remove URL encoding/braces. Library Settings shows the library web address;
   use its server-relative root, including /sites/... where applicable.
   Copy TenantId, native environment ID and Dataverse URL from Global Settings.
   Manager's downloaded source policy contains EnvironmentRegistrationId as
   environmentId; an exact deployment approval contains the destination ID.
   Obtain PublisherId from the existing publisher record in the maker portal.
7. Leave the other expressions intact. They read Configure Worker automatically,
   including SharePoint action sites/URIs, Dataverse organizations, publisher,
   native flow/app discovery filters and environment authorization checks.
   Review/rebind connector action cards if your cloud's designer requires it.
8. Set Configured to true only after reviewing all values. Save and run Flow
   Checker. Unset/placeholder values fail validation before storage/native
   actions. A mismatched trigger can still require correction in step 4.

AUTHORIZATION IS REQUIRED BEFORE EXECUTION
9. In Manager, Refresh Worker Requests and Download Source Policy Template.
   A worker owner must review the account, solution, environment and operations,
   add approved component GUIDs to resources, and create the protected
   <Prefix>PPPolicies row:
     Title   = solutionId.environmentRegistrationId.nativeSharePointRequesterId
     Payload = reviewed policy JSON
   Use Manager's exact IDs. Never trust a requester ID from submitted JSON.
   The worker checks native SharePoint Created By under its shared connection.
   Requesters must have Read+Add-only queue access and read-only result/staging/
   policy access. Owners and reviewed worker accounts remain trusted.
10. Turn on the flow. Use Manager to Discover, Refresh, Show Discovered Inventory,
    request Reviewed Preparation and then Native Capture. Review and accept the
    returned native ZIP. Some standalone items need maker-browser Add Existing
    preparation before they have a solution-aware Dataverse row.
11. For destination deployment, import/configure another copy for that registered
    environment. Use Manager's Review Worker Deployment and Download Exact
    Deployment Approval. The owner must approve the actual native file revision
    and full request/settings in the destination policy BEFORE submission.
    Blanket Deploy permission is not sufficient. Native import remains limited
    to the configured tenant/cloud and does not prove runtime behavior.

SAFETY AND ACCEPTANCE
- Keep retries disabled. Never resubmit or resume an uncertain import action.
  Persisted claims and exact-revision keys prevent automatic replay.
- No HTTP-trigger secret, passwords or connection credentials are in this ZIP.
  The worker uses Microsoft connector connections, not the browser user's token.
- Discovery is bounded/partial and reflects the worker's connector identity.
  An omitted app/flow is not proof of absence.
- Test browser import, connector action binding, an unauthorized requester,
  native package roundtrip and exact-revision test import before production.
- On SE, explicitly test the SharePoint HTTP action, list trigger, Created By,
  ETags, binary export/download, create-only upload and result PUT through the
  actual gateway. Connector documentation does not establish blanket SE support.
- Generated package structure, configuration substitution and local regressions
  are checked. Actual Power Automate import/execution and SE/SPO acceptance
  require your authenticated installation and have NOT been verified here.
- If import fails, retain the exact portal error for diagnosis. Do not bypass
  the authorization, configuration or duplicate-protection steps.

Legacy alternative: Global Settings > Configure Workers > Download Worker Flow ZIP
creates an installation-specific package with storage/environment values already
filled in. It has the SAME legacy format limitation, not a solution-only bypass.
Use either that package OR this configurable template, not duplicate
active workers for the same environment unless deliberately planned.

Official format, native authoring, connection-reference and packaging references:
https://learn.microsoft.com/en-us/power-automate/export-import-flow-non-solution
https://learn.microsoft.com/en-us/power-automate/create-flow-solution
https://learn.microsoft.com/en-us/power-automate/manage-flows-with-code
https://learn.microsoft.com/en-us/power-apps/maker/data-platform/create-connection-reference
https://learn.microsoft.com/en-us/power-automate/export-flow-solution
https://learn.microsoft.com/en-us/power-platform/developer/cli/reference/solution

See docs/SolutionInfrastructure.md, Power Automate Workers, for the complete
security model, migration behavior, limits and installation acceptance checklist.
`;

function loadTemplates() {
  const ts = require('typescript'), source = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure'), cache = {};
  function load(filename) {
    if (cache[filename]) { return cache[filename]; }
    const exports = cache[filename] = {};
    const code = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5 }
    }).outputText;
    vm.runInNewContext(code, { exports, console, URL, Uint8Array,
      window: { crypto: { getRandomValues: bytes => { bytes.set(crypto.randomBytes(bytes.length)); return bytes; } } },
      require: name => name.charAt(0) === '.' ? load(path.resolve(path.dirname(filename), name + '.ts')) : require(name)
    }, { filename });
    return exports;
  }
  return { templates: load(path.join(source, 'powerPlatformWorkerTemplate.ts')), targets: load(path.join(source, 'powerPlatformTargets.ts')) };
}

function parseExportArguments(args) {
  let directory, format = 'legacy', formatSpecified = false;
  const usage = 'Usage: node scripts\\export-power-platform-worker.js [output-directory] [--format legacy|solution]';
  for (let index = 0; index < args.length; index++) {
    const value = args[index];
    if (value === '--format') {
      if (formatSpecified || !args[index + 1] || !/^(legacy|solution)$/.test(args[index + 1])) { throw new Error(usage); }
      format = args[++index]; formatSpecified = true;
    } else if (value.charAt(0) === '-' || directory !== undefined) { throw new Error(usage); }
    else { directory = value; }
  }
  if (format === 'solution') {
    throw new Error('Native solution generation is blocked: an authenticated Dataverse-authored worker with four native connection references and a genuine solution export is required. ' +
      'This generator only produces legacy flow packages. Do not add placeholder XML or change tenant policy. See docs\\SolutionInfrastructure.md, Native Solution Route. No files were written.');
  }
  return { directory, format };
}

async function main() {
  const args = parseExportArguments(process.argv.slice(2));
  console.warn('PACKAGE FORMAT: legacy non-solution flow; NOT for Solutions Import. Solution-only environments require a genuine native export. Tenant policy was not inspected.');
  const directory = args.directory ? path.resolve(args.directory) :
    path.resolve(__dirname, '..', '..', '..', 'SharePoint-SE-Packages');
  const modules = loadTemplates(), bytes = await createReusableWorkerPackage(modules.templates, modules.targets);
  if (!fs.existsSync(directory)) { fs.mkdirSync(directory, { recursive: true }); }
  const zipPath = path.join(directory, 'solution-manager-power-platform-worker.zip');
  const guidePath = path.join(directory, 'solution-manager-power-platform-worker-setup.txt');
  if ([zipPath, guidePath].some(filename => fs.existsSync(filename))) {
    throw new Error('Output already exists. Choose a new output directory; existing deliverables are not overwritten.');
  }
  fs.writeFileSync(zipPath, bytes, { flag: 'wx' });
  fs.writeFileSync(guidePath, setupInstructions, { flag: 'wx' });
  console.log('Worker ZIP: ' + zipPath);
  console.log('Setup Guide: ' + guidePath);
  console.log('SHA256: ' + crypto.createHash('sha256').update(bytes).digest('hex'));
  console.log('Generated only; no cloud import, configuration or deployment was performed.');
}

module.exports = { createReusableWorkerPackage, configurationSchema, setupInstructions, parseExportArguments };
if (require.main === module) {
  main().catch(error => { console.error('[PowerPlatformWorkerExport]', error); process.exitCode = 1; });
}

import * as JSZip from 'jszip';
import { newId } from './engine';
import { PowerPlatformEnvironment, validatePowerPlatformEnvironments } from './powerPlatformTargets';
import { workerPackagingName, WorkerRequest } from './powerPlatformWorker';

export interface WorkerTemplateOptions {
  webUrl: string; prefix: string; requestsId: string; policiesId: string;
  results: string; staging: string; artifacts: string;
  environment: PowerPlatformEnvironment; publisherId: string;
}
interface Actions { [name: string]: Object; }
export const workerImportNotice: string = `PACKAGE FORMAT: LEGACY NON-SOLUTION FLOW

Use My Flows > Import Package (Legacy) only where organizational policy permits.
This ZIP is NOT a native Dataverse solution. Solutions > Import cannot import it.
Missing solution.xml, customizations.xml or [Content_Types].xml means the wrong
package format was submitted, not that empty XML files should be added.

If Create in Dataverse solutions is enabled, legacy flow imports are blocked.
This generator has not inspected that setting. Do not change tenant policy.
A solution-only destination needs a genuine native solution export containing
the worker cloud flow and its four native connection-reference components.
An authorized maker must author/review that solution in Dataverse and export it.
Where already permitted, a separate approved authoring environment can import
this legacy worker, add it to an unmanaged solution, and convert its connections
to solution connection references before native export. Do not assume Add
Existing alone converts connections. If no such authoring environment is
available, native authoring is a prerequisite; this ZIP is not a workaround.

Keep the worker off and retain configuration, authorization, concurrency=1,
no-retry and durable no-replay guards during authoring and destination setup.
Local structure checks are not native import acceptance. No native solution
export or authenticated cloud validation was performed by this generator.

https://learn.microsoft.com/en-us/power-automate/export-import-flow-non-solution
https://learn.microsoft.com/en-us/power-automate/create-flow-solution
https://learn.microsoft.com/en-us/power-apps/maker/data-platform/create-connection-reference
https://learn.microsoft.com/en-us/power-automate/export-flow-solution
`;
function guid(): string {
  const id = newId(); return [id.slice(0, 8), id.slice(8, 12), id.slice(12, 16), id.slice(16, 20), id.slice(20)].join('-');
}
function after(name?: string): Object { return name ? { [name]: ['Succeeded'] } : {}; }
const request: string = "body('Parse_request')";
const policy: string = "outputs('Policy')";
const native: string = "body('Read_request')?['d']";
function resultValue(value: string, previous?: string): Object {
  const evaluate = 'Evaluate_' + newId(), assign = 'Assign_' + newId();
  return { type: 'Scope', actions: {
    [evaluate]: { type: 'Compose', inputs: value, runAfter: {} },
    [assign]: { type: 'SetVariable', inputs: { name: 'Result', value: "@outputs('" + evaluate + "')" }, runAfter: after(evaluate) }
  }, runAfter: after(previous) };
}
function setResult(values: { [key: string]: string }, previous?: string): Object {
  const data = { ...values }, finished = data.finished !== undefined;
  delete data.finished;
  const merged = "union(variables('Result'),json('" + JSON.stringify(data).replace(/'/g, "''") + "'))";
  return resultValue('@' + (finished ? 'setProperty(' + merged + ",'finished',utcNow())" : merged), previous);
}
export function workerRequestSchema(): Object {
  const identifier = { type: 'string', pattern: '^[a-f0-9]{32}$' };
  const component = { type: 'string', pattern: '^[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}$' };
  return { type: 'object', additionalProperties: false,
    required: ['formatVersion', 'id', 'solutionId', 'environmentId', 'operation', 'created', 'expires'],
    properties: { formatVersion: { type: 'integer', enum: [1] }, id: identifier, environmentId: identifier,
      solutionId: { type: 'string', pattern: '^[A-Za-z0-9_-]{1,100}$' },
      operation: { type: 'string', enum: ['DiscoverFlows', 'DiscoverApps', 'Prepare', 'Capture', 'Deploy'] },
      created: { type: 'string', format: 'date-time' }, expires: { type: 'string', format: 'date-time' },
      resource: { type: 'object', additionalProperties: false, required: ['id', 'kind', 'name'],
        properties: { id: component, kind: { type: 'string', enum: ['flow', 'canvasApp'] }, name: { type: 'string', minLength: 1, maxLength: 240 } } },
      previousArtifactId: { type: 'string', pattern: '^pp-[a-f0-9]{32}$' }, contentId: { type: 'string', pattern: '^pp-[a-f0-9]{32}$' },
      deployment: { type: 'object', required: ['artifactId', 'fingerprint', 'environment'], properties: {
        artifactId: { type: 'string', pattern: '^pp-[a-f0-9]{32}$' },
        fingerprint: { type: 'string', pattern: '^[a-f0-9]{64}$' }, environment: { type: 'object' } } },
      settings: { type: 'object', required: ['EnvironmentVariables', 'ConnectionReferences'], additionalProperties: false,
        properties: { EnvironmentVariables: { type: 'array', maxItems: 200 }, ConnectionReferences: { type: 'array', maxItems: 100 } } } } };
}
export function workerPolicyTemplate(solutionId: string, environmentId: string, requestorId: number, deployment?: WorkerRequest,
  packageEtag?: string): Object {
  return { solutionId, environmentId, requestorId, operations: ['DiscoverFlows', 'DiscoverApps', 'Prepare', 'Capture'],
    packagingName: workerPackagingName(solutionId), resources: [], ...(deployment ? { deployment, packageEtag,
      operations: ['Deploy'] } : {}) };
}
export function workerDefinition(options: WorkerTemplateOptions): Object {
  validatePowerPlatformEnvironments([options.environment]);
  const url = new URL(options.webUrl);
  if (!/^https?:$/.test(url.protocol) || url.username || url.password || url.search || url.hash ||
    !/^[A-Za-z][A-Za-z0-9_]{0,15}$/.test(options.prefix) ||
    ![options.requestsId, options.policiesId, options.publisherId].every(value => /^[a-f0-9-]{36}$/i.test(value)) ||
    ![options.results, options.staging, options.artifacts].every(value => typeof value === 'string' &&
      value.toLowerCase().indexOf(url.pathname.replace(/\/$/, '').toLowerCase() + '/') === 0 &&
      value.indexOf("'") < 0 && !/[\x00-\x1f?#\\]/.test(value) && !/(^|\/)\.\.?($|\/)/.test(value))) {
    throw new Error('Worker templates require verified native storage IDs, safe same-site folders and a publisher GUID.');
  }
  const api = (connector: string, operationId: string, parameters: Object, previous?: string): Object => ({
    type: 'OpenApiConnection', inputs: { host: { apiId: '/providers/Microsoft.PowerApps/apis/' + connector,
      connectionName: connector, operationId }, parameters, authentication: "@parameters('$authentication')",
      retryPolicy: { type: 'none' } }, runAfter: after(previous)
  });
  const sp = (method: string, uri: string, body?: Object | string, previous?: string, headers?: Object): Object =>
    api('shared_sharepointonline', 'HttpRequest', { dataset: options.webUrl, 'parameters/method': method,
      'parameters/uri': uri, 'parameters/headers': { Accept: 'application/json;odata=verbose', ...headers },
      ...(body !== undefined ? { 'parameters/body': body } : {}) }, previous);
  const dv = (actionName: string, item: Object, previous?: string): Object =>
    api('shared_commondataserviceforapps', 'PerformUnboundActionWithOrganization', {
      organization: options.environment.dataverseUrl, actionName, ...item
    }, previous);
  const listDv = (entityName: string, filter: string, select: string, previous?: string): Object =>
    api('shared_commondataserviceforapps', 'ListRecordsWithOrganization', {
      organization: options.environment.dataverseUrl, entityName, '$filter': filter, '$select': select, '$top': 2
    }, previous);
  const resultUri = "_api/web/getFileByServerRelativeUrl('" + options.results + "/@{outputs('Key')}.json')/$value";
  const saveResult = (previous?: string): Object => sp('PUT', resultUri, "@string(variables('Result'))", previous, {
    'Content-Type': 'application/json', 'IF-MATCH': '*'
  });
  const fail = (message: string): Object => ({ type: 'Terminate', inputs: { runStatus: 'Failed',
    runError: { code: 'WorkerPreflight', message } }, runAfter: {} });
  const check = (expression: string, message: string, previous?: string, claimed: boolean = true): Object => {
    const reject = 'Reject_' + newId(), persist = 'Persist_' + newId(), rejected = 'Rejected_' + newId();
    return { type: 'If', expression, actions: {}, else: { actions: claimed ? {
      [rejected]: setResult({ status: 'Failed', message, finished: '@{utcNow()}' }),
      [persist]: saveResult(rejected),
      [reject]: { ...fail(message), runAfter: after(persist) }
    } : { [reject]: fail(message) } }, runAfter: after(previous) };
  };
  const succeeded = (message: string, previous?: string): Object =>
    setResult({ status: 'Succeeded', message, finished: '@{utcNow()}' }, previous);
  const discoverFlows: Actions = {
    List_flows: api('shared_flowmanagement', 'ListMyFlows', { environmentName: options.environment.environmentId }),
    Select_flows: { type: 'Select', inputs: { from: "@take(body('List_flows')?['value'],500)",
      select: { id: "@item()?['name']", kind: 'flow', name: "@substring(item()?['properties']?['displayName'],0,min(length(item()?['properties']?['displayName']),240))" } },
      runAfter: after('List_flows') },
    Flows_complete: resultValue(
      "@union(variables('Result'),json('{\"status\":\"Succeeded\",\"message\":\"Flows visible to the worker connection; not a tenant-wide or complete inventory.\",\"complete\":false}')," +
      "addProperty(json('{}'),'resources',body('Select_flows')),addProperty(json('{}'),'finished',utcNow()))", 'Select_flows')
  };
  const discoverApps: Actions = {
    List_apps: api('shared_powerappsforappmakers', 'Get-Apps', { '$top': 500 }),
    Filter_environment: { type: 'Query', inputs: { from: "@body('List_apps')?['value']",
      where: "@equals(item()?['properties']?['environment']?['name'],'" + options.environment.environmentId + "')" }, runAfter: after('List_apps') },
    Select_apps: { type: 'Select', inputs: { from: "@take(body('Filter_environment'),500)",
      select: { id: "@item()?['name']", kind: 'canvasApp', name: "@substring(item()?['properties']?['displayName'],0,min(length(item()?['properties']?['displayName']),240))" } },
      runAfter: after('Filter_environment') },
    Apps_complete: resultValue(
      "@union(variables('Result'),json('{\"status\":\"Succeeded\",\"message\":\"Apps visible to the worker connection in this environment; not a complete inventory.\",\"complete\":false}')," +
      "addProperty(json('{}'),'resources',body('Select_apps')),addProperty(json('{}'),'finished',utcNow()))", 'Select_apps')
  };
  const solutionQuery = "uniquename eq '@{outputs('Policy')?['packagingName']}'";
  const verifyPackaging = (previous?: string): Actions => ({
    Find_packaging: listDv('solutions', solutionQuery, 'solutionid,description,ismanaged,uniquename', previous),
    Packaging_owned: check("@and(equals(length(body('Find_packaging')?['value']),1)," +
      "equals(first(body('Find_packaging')?['value'])?['description'],concat('SPS-SIM:'," + request + "?['solutionId']))," +
      "equals(first(body('Find_packaging')?['value'])?['ismanaged'],false))", 'The dedicated unmanaged packaging solution is missing or belongs to another design.', 'Find_packaging')
  });
  const prepare: Actions = {
    Resource_approved: check('@contains(' + policy + "?['resources']," + request + "?['resource']?['id'])",
      'The selected component needs a worker-owner policy approval.'),
    Resolve_component: {
      type: 'If', expression: '@equals(' + request + "?['resource']?['kind'],'flow')", runAfter: after('Resource_approved'),
      actions: {
        Resolve_flow: listDv('workflows', "(workflowid eq @{body('Parse_request')?['resource']?['id']} or workflowidunique eq @{body('Parse_request')?['resource']?['id']}) and category eq 5", 'workflowid'),
        Flow_id: { type: 'SetVariable', inputs: { name: 'Components', value: "@body('Resolve_flow')?['value']" }, runAfter: after('Resolve_flow') }
      }, else: { actions: {
        Resolve_app: listDv('canvasapps', "canvasappid eq @{body('Parse_request')?['resource']?['id']} or uniquecanvasappid eq @{body('Parse_request')?['resource']?['id']}", 'canvasappid'),
        App_id: { type: 'SetVariable', inputs: { name: 'Components', value: "@body('Resolve_app')?['value']" }, runAfter: after('Resolve_app') }
      } }
    },
    Prepare_component: { type: 'If', expression: "@equals(length(variables('Components')),1)", runAfter: after('Resolve_component'),
      actions: {
        Find_preparation: listDv('solutions', solutionQuery, 'solutionid,description,ismanaged'),
        Create_if_missing: { type: 'If', expression: "@equals(length(body('Find_preparation')?['value']),0)", runAfter: after('Find_preparation'),
          actions: {
            Create_packaging: api('shared_commondataserviceforapps', 'CreateRecordWithOrganization', {
              organization: options.environment.dataverseUrl, entityName: 'solutions', 'item/uniquename': "@outputs('Policy')?['packagingName']",
              'item/friendlyname': "Manager Packaging @{body('Parse_request')?['solutionId']}", 'item/version': '1.0.0.0',
              'item/description': "SPS-SIM:@{body('Parse_request')?['solutionId']}", 'item/publisherid@odata.bind': '/publishers(' + options.publisherId + ')'
            })
          }, else: { actions: {
            Preparation_owned: check("@and(equals(length(body('Find_preparation')?['value']),1)," +
              "equals(first(body('Find_preparation')?['value'])?['description'],concat('SPS-SIM:'," + request + "?['solutionId']))," +
              "equals(first(body('Find_preparation')?['value'])?['ismanaged'],false))", 'Refusing to adopt an unrelated or managed native solution.')
          } }
        },
        Add_component: dv('AddSolutionComponent', {
          'item/ComponentId': "@coalesce(first(variables('Components'))?['workflowid'],first(variables('Components'))?['canvasappid'])",
          'item/ComponentType': "@if(equals(body('Parse_request')?['resource']?['kind'],'flow'),29,300)",
          'item/SolutionUniqueName': "@outputs('Policy')?['packagingName']", 'item/AddRequiredComponents': true,
          'item/DoNotIncludeSubcomponents': false, 'item/IncludedComponentSettingsValues': []
        }, 'Create_if_missing'),
        Preparation_complete: succeeded('The component and required dependencies were added. Capture and inspect the native package; runtime behavior is not verified.', 'Add_component')
      }, else: { actions: {
        Needs_preparation: setResult({ status: 'NeedsPreparation', finished: '@{utcNow()}',
          message: 'No unambiguous solution-aware native component exists. In the maker browser, add this existing flow/app to the dedicated unmanaged packaging solution, then request preparation again. No raw definition was presented as a deployable package.' })
      } }
    }
  };
  const capture: Actions = {
    ...verifyPackaging(),
    Export_solution: dv('ExportSolution', { 'item/SolutionName': "@outputs('Policy')?['packagingName']", 'item/Managed': false }, 'Packaging_owned'),
    Check_export_size: check("@and(greater(length(body('Export_solution')?['ExportSolutionFile']),0)," +
      "lessOrEquals(length(body('Export_solution')?['ExportSolutionFile']),26666668))", 'Native export exceeds the 20 MB package limit.', 'Export_solution'),
    Stage_capture: sp('POST', "_api/web/getFolderByServerRelativeUrl('" + options.staging +
      "')/files/add(url='@{body('Parse_request')?['id']}.zip',overwrite=false)",
      "@base64ToBinary(body('Export_solution')?['ExportSolutionFile'])", 'Check_export_size', { 'Content-Type': 'application/octet-stream' }),
    Read_capture: sp('GET', "_api/web/getFileByServerRelativeUrl('" + options.staging +
      "/@{body('Parse_request')?['id']}.zip')?$select=ETag,Length", undefined, 'Stage_capture'),
    Capture_size: check("@lessOrEquals(int(body('Read_capture')?['d']?['Length']),20000000)",
      'The native capture exceeds the 20 MB package limit.', 'Read_capture'),
    Capture_complete: resultValue(
      "@union(variables('Result'),json('{\"status\":\"Succeeded\",\"message\":\"Native package staged. Manager must inspect and explicitly accept it.\"}')," +
      "addProperty(json('{}'),'finished',utcNow()),addProperty(json('{}'),'packageEtag',body('Read_capture')?['d']?['ETag'])," +
      "addProperty(json('{}'),'packageSize',int(body('Read_capture')?['d']?['Length'])))", 'Capture_size')
  };
  const deployFile = "_api/web/getFileByServerRelativeUrl('" + options.artifacts +
    "/@{body('Parse_request')?['deployment']?['artifactId']}-@{body('Parse_request')?['contentId']}.zip')";
  const deploy: Actions = {
    Exact_approval: check('@and(equals(' + policy + "?['deployment']," + request + '),' +
      'equals(' + request + "?['deployment']?['environment']?['id'],'" + options.environment.id + "')," +
      'equals(' + request + "?['deployment']?['environment']?['tenantId'],'" + options.environment.tenantId + "')," +
      'equals(' + request + "?['deployment']?['environment']?['environmentId'],'" + options.environment.environmentId + "'))",
      'Deployment requires worker-owner approval of this exact immutable request, not just Deploy permission.'),
    Package_metadata: sp('GET', deployFile + '?$select=ETag,Length', undefined, 'Exact_approval'),
    Approved_revision: check("@and(equals(body('Package_metadata')?['d']?['ETag'],outputs('Policy')?['packageEtag'])," +
      "greater(int(body('Package_metadata')?['d']?['Length']),0),lessOrEquals(int(body('Package_metadata')?['d']?['Length']),20000000))",
      'The approved native package revision changed.', 'Package_metadata'),
    Read_package: sp('GET', deployFile + '/$value', undefined, 'Approved_revision', { Accept: 'application/octet-stream' }),
    Recheck_package: sp('GET', deployFile + '?$select=ETag', undefined, 'Read_package'),
    Same_package: check("@equals(body('Recheck_package')?['d']?['ETag'],outputs('Policy')?['packageEtag'])",
      'The package changed during download.', 'Recheck_package'),
    Select_variables: { type: 'Select', inputs: { from: "@body('Parse_request')?['settings']?['EnvironmentVariables']",
      select: { '@odata.type': 'Microsoft.Dynamics.CRM.environmentvariablevalue', schemaname: "@item()?['SchemaName']", value: "@item()?['Value']" } },
      runAfter: after('Same_package') },
    Select_connections: { type: 'Select', inputs: { from: "@body('Parse_request')?['settings']?['ConnectionReferences']",
      select: { '@odata.type': 'Microsoft.Dynamics.CRM.connectionreference',
        connectionreferencelogicalname: "@item()?['LogicalName']", connectionid: "@item()?['ConnectionId']", connectorid: "@item()?['ConnectorId']" } },
      runAfter: after('Select_variables') },
    Read_approval_again: sp('GET', "_api/web/lists(guid'" + options.policiesId + "')/items?$select=Payload&$filter=Title eq " +
      "'@{body('Parse_request')?['solutionId']}.@{body('Parse_request')?['environmentId']}.@{body('Read_request')?['d']?['AuthorId']}'", undefined, 'Select_connections'),
    Read_request_again: sp('GET', "_api/web/lists(guid'" + options.requestsId +
      "')/items(@{body('Read_request')?['d']?['Id']})?$select=Id,Payload,AuthorId", undefined, 'Read_approval_again'),
    Approval_still_exists: check("@equals(length(body('Read_approval_again')?['d']?['results']),1)",
      'The exact deployment approval was revoked before native import.', 'Read_request_again'),
    Approval_still_current: check("@and(equals(json(first(body('Read_approval_again')?['d']?['results'])?['Payload']),outputs('Policy'))," +
      "equals(body('Read_request_again')?['d']?['__metadata']?['etag'],body('Read_request')?['d']?['__metadata']?['etag'])," +
      "greater(ticks(body('Parse_request')?['expires']),ticks(utcNow())))",
      'The request or exact deployment approval changed or expired before native import.', 'Approval_still_exists'),
    Mark_uncertain: setResult({ status: 'Uncertain', finished: '@{utcNow()}',
      message: 'Native import may have started. Do not retry/resubmit. Inspect this flow run and the destination import history before any new approval.' }, 'Approval_still_current'),
    Persist_before_import: saveResult('Mark_uncertain'),
    Import_solution: dv('ImportSolution', {
      'item/CustomizationFile': "@body('Read_package')?['$content']", 'item/ImportJobId': '@guid()',
      'item/PublishWorkflows': false, 'item/OverwriteUnmanagedCustomizations': false,
      'item/ComponentParameters': "@union(body('Select_variables'),body('Select_connections'))"
    }, 'Persist_before_import'),
    Import_complete: succeeded('Native import completed. Independently validate connections, ownership, sharing and app/flow behavior. Runtime is not verified.', 'Import_solution')
  };
  const authorization: Actions = {
    Read_policy: sp('GET', "_api/web/lists(guid'" + options.policiesId + "')/items?$select=Payload&$filter=Title eq " +
      "'@{body('Parse_request')?['solutionId']}.@{body('Parse_request')?['environmentId']}.@{body('Read_request')?['d']?['AuthorId']}'"),
    Policy_exists: check("@equals(length(body('Read_policy')?['d']?['results']),1)", 'No unique worker-owner authorization exists for the native Created By account.', 'Read_policy'),
    Policy: { type: 'Compose', inputs: "@json(first(body('Read_policy')?['d']?['results'])?['Payload'])", runAfter: after('Policy_exists') },
    Authorized: check('@and(equals(' + policy + "?['solutionId']," + request + "?['solutionId'])," +
      'equals(' + policy + "?['environmentId'],'" + options.environment.id + "')," +
      'equals(' + policy + "?['requestorId']," + native + "?['AuthorId'])," +
      'contains(' + policy + "?['operations']," + request + "?['operation'])," +
      'startsWith(' + policy + "?['packagingName'],'sim_'))", 'Worker policy does not authorize this account, solution, environment and operation.', 'Policy')
  };
  const definition: Object = {
    '$schema': 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#',
    contentVersion: '1.0.0.0', parameters: { '$authentication': { defaultValue: {}, type: 'SecureObject' },
      '$connections': { defaultValue: {}, type: 'Object' } },
    triggers: {
      Request_created: { type: 'OpenApiConnection', inputs: { host: { apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline',
        connectionName: 'shared_sharepointonline', operationId: 'GetOnNewItems' }, parameters: {
        dataset: options.webUrl, table: options.requestsId }, authentication: "@parameters('$authentication')" },
        recurrence: { frequency: 'Minute', interval: 1 }, splitOn: "@triggerOutputs()?['body/value']",
        runtimeConfiguration: { concurrency: { runs: 1 } } }
    },
    actions: {
      Read_request: sp('GET', "_api/web/lists(guid'" + options.requestsId + "')/items(@{triggerBody()?['ID']})?$select=Id,Title,Payload,AuthorId,Created"),
      Parse_request: { type: 'ParseJson', inputs: { content: '@json(' + native + "?['Payload'])", schema: workerRequestSchema() }, runAfter: after('Read_request') },
      Key: { type: 'Compose', inputs: '@if(equals(' + request + "?['operation'],'Deploy'),concat('deploy-'," +
        request + "?['deployment']?['fingerprint'])," + request + "?['id'])", runAfter: after('Parse_request') },
      Valid_request: check('@and(equals(' + request + "?['environmentId'],'" + options.environment.id + "')," +
        'equals(' + native + "?['Title'],outputs('Key')),less(length(" + native + "?['Payload']),60001)," +
        'greater(ticks(' + request + "?['expires']),ticks(utcNow()))," +
        'lessOrEquals(ticks(' + request + "?['expires']),add(ticks(" + native + "?['Created']),864000000000))," +
        'lessOrEquals(ticks(' + native + "?['Created']),add(ticks(utcNow()),3000000000)))",
        'The request identity, environment or expiry is invalid.', 'Key', false),
      Initialize_result: { type: 'InitializeVariable', inputs: { variables: [{ name: 'Result', type: 'object', value: {
        formatVersion: 1, requestId: "@body('Parse_request')?['id']", requestItemId: "@body('Read_request')?['d']?['Id']",
        requestorId: "@body('Read_request')?['d']?['AuthorId']", requestEtag: "@body('Read_request')?['d']?['__metadata']?['etag']",
        solutionId: "@body('Parse_request')?['solutionId']", environmentId: options.environment.id,
        operation: "@body('Parse_request')?['operation']", status: 'Running', message: 'Worker accepted the request. Do not resubmit it.', finished: ''
      } }] }, runAfter: after('Valid_request') },
      Initialize_components: { type: 'InitializeVariable', inputs: { variables: [{ name: 'Components', type: 'array', value: [] }] }, runAfter: after('Initialize_result') },
      Claim: sp('POST', "_api/web/getFolderByServerRelativeUrl('" + options.results +
        "')/files/add(url='@{outputs('Key')}.json',overwrite=false)", "@string(variables('Result'))", 'Initialize_components', { 'Content-Type': 'application/json' }),
      Execute: { type: 'Scope', actions: {
        ...authorization,
        Operation: { type: 'Switch', expression: "@body('Parse_request')?['operation']", cases: {
          DiscoverFlows: { case: 'DiscoverFlows', actions: discoverFlows }, DiscoverApps: { case: 'DiscoverApps', actions: discoverApps },
          Prepare: { case: 'Prepare', actions: prepare }, Capture: { case: 'Capture', actions: capture }, Deploy: { case: 'Deploy', actions: deploy }
        }, default: { actions: { Unknown: fail('Unsupported operation.') } }, runAfter: after('Authorized') }
      }, runAfter: after('Claim') },
      Finish: saveResult('Execute'),
      Failed: { type: 'Scope', actions: {
        Failure_status: { type: 'If', expression: "@not(equals(variables('Result')?['status'],'Uncertain'))", runAfter: {},
          actions: { Fail_result: setResult({ status: 'Failed', finished: '@{utcNow()}',
            message: 'The worker operation failed before confirmed completion. Inspect the protected flow run; do not assume any preparation was rolled back.' }) }, else: { actions: {} } },
        Save_failure: saveResult('Failure_status')
      }, runAfter: { Execute: ['Failed', 'TimedOut'] } }
    }, outputs: {}
  };
  return definition;
}
export async function exportWorkerFlow(options: WorkerTemplateOptions): Promise<Uint8Array> {
  const id = guid(), zip = new JSZip();
  const resources: { [key: string]: Object } = {};
  const connections: { [key: string]: string } = {}, apis: { [key: string]: string } = {};
  const references: { [key: string]: Object } = {};
  const dependsOn: string[] = [];
  ['shared_sharepointonline', 'shared_flowmanagement', 'shared_powerappsforappmakers', 'shared_commondataserviceforapps'].forEach(connector => {
    const apiId = guid(), connectionId = guid();
    resources[apiId] = { id: '/providers/Microsoft.PowerApps/apis/' + connector, name: connector,
      type: 'Microsoft.PowerApps/apis', suggestedCreationType: 'Existing', creationType: 'Existing',
      configurableBy: 'System', hierarchy: 'Child', dependsOn: [], details: { displayName: connector } };
    resources[connectionId] = { type: 'Microsoft.PowerApps/apis/connections', suggestedCreationType: 'Existing',
      creationType: 'Existing', configurableBy: 'User', hierarchy: 'Child', dependsOn: [apiId], details: { displayName: connector } };
    connections[connector] = connectionId; apis[connector] = apiId; dependsOn.push(apiId, connectionId);
    references[connector] = { connectionName: connector, source: 'Embedded', id: '/providers/Microsoft.PowerApps/apis/' + connector,
      apiName: connector };
  });
  const displayName = 'Solution Manager Worker - ' + options.environment.label;
  resources[id] = { id: '/providers/Microsoft.Flow/flows/' + id, name: id, type: 'Microsoft.Flow/flows',
    suggestedCreationType: 'New', creationType: 'New, Update', configurableBy: 'User', hierarchy: 'Root', dependsOn,
    details: { displayName } };
  zip.file('manifest.json', JSON.stringify({ schema: '1.0', details: { displayName,
    description: 'Legacy non-solution flow package; not for Solutions Import. Solution-only environments require a native Dataverse export. See IMPORT-README.txt. Configure and validate before enabling.',
    createdTime: new Date().toISOString(), packageTelemetryId: guid(), creator: 'Solution Manager', sourceEnvironment: '' }, resources }));
  const base = 'Microsoft.Flow/flows/' + id + '/';
  zip.file('Microsoft.Flow/flows/manifest.json', JSON.stringify({ flowAssets: { assetPaths: [id] } }));
  zip.file(base + 'definition.json', JSON.stringify({ name: id, id: '/providers/Microsoft.Flow/flows/' + id,
    type: 'Microsoft.Flow/flows', properties: { displayName, state: 'Stopped', definition: workerDefinition(options), connectionReferences: references } }));
  zip.file(base + 'apisMap.json', JSON.stringify(apis));
  zip.file(base + 'connectionsMap.json', JSON.stringify(connections));
  zip.file('IMPORT-README.txt', workerImportNotice);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

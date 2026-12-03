'use strict';
module.exports = function ({ test, assert, load, solution }) {
  const worker = load('powerPlatformWorker'), templates = load('powerPlatformWorkerTemplate');
  const WorkerStore = load('PowerPlatformWorkerStore').PowerPlatformWorkerStore;
  const clone = value => JSON.parse(JSON.stringify(value));
  const request = operation => worker.newWorkerRequest(solution().id, 'a'.repeat(32), operation);
  const environment = () => {
    const value = { id: '', label: 'Authoring', environment: 'Dev', cloud: 'Commercial',
      tenantId: '11111111-1111-1111-1111-111111111111', environmentId: 'Default-11111111-1111-1111-1111-111111111111',
      dataverseUrl: 'https://authoring.crm.example' };
    value.id = load('powerPlatformTargets').powerPlatformEnvironmentId(value); return value;
  };
  const options = () => ({ webUrl: 'https://farm.example/sites/registry', prefix: 'SIM',
    requestsId: '11111111-1111-1111-1111-111111111111', policiesId: '22222222-2222-2222-2222-222222222222',
    results: '/sites/registry/SIMPPResults', staging: '/sites/registry/SIMPPStaging',
    artifacts: '/sites/registry/SIMPowerPlatformArtifacts', environment: environment(),
    publisherId: '33333333-3333-3333-3333-333333333333' });
  const result = submission => ({ formatVersion: 1, requestId: submission.request.id, requestItemId: submission.itemId,
    requestorId: submission.requestorId, requestEtag: submission.etag, solutionId: submission.request.solutionId,
    environmentId: submission.request.environmentId, operation: submission.request.operation, status: 'Succeeded',
    message: 'Captured', finished: new Date().toISOString(), packageEtag: '"package-1"', packageSize: 20000000 });
  test('worker requests reject payload confusion, arbitrary callbacks, expired lifetimes and unsupported component IDs', () => {
    const value = request('DiscoverApps');
    worker.validateWorkerRequest(value);
    assert.throws(() => worker.validateWorkerRequest({ ...value, callback: 'https://outside.example' }), /Unexpected/);
    assert.throws(() => worker.validateWorkerRequest({ ...value, operation: 'DeleteFlow' }), /operation/);
    assert.throws(() => worker.validateWorkerRequest({ ...value, expires: new Date(Date.parse(value.created) + 86400001).toISOString() }), /expiry/);
    assert.throws(() => worker.validateWorkerRequest({ ...value, resource: { id: 'x', kind: 'flow', name: 'Selected' } }), /Only preparation/);
    assert.throws(() => worker.validateWorkerRequest({ ...value, operation: 'Prepare',
      resource: { id: '../other', kind: 'flow', name: 'Selected' } }), /discovered/);
    assert.throws(() => worker.validateWorkerRequest({ ...value, previousArtifactId: 'pp-' + 'b'.repeat(32) }), /Recapture/);
  });
  test('worker results bind native creator, immutable request revision, solution and environment with exact package size limits', () => {
    const submitted = { request: request('Capture'), itemId: 7, requestorId: 42, etag: '"1"' }, value = result(submitted);
    const validate = output => worker.validateWorkerResult(output, submitted.request, 7, 42, '"1"');
    validate(value);
    ['requestId', 'solutionId', 'environmentId', 'requestEtag'].forEach(key => assert.throws(() => validate({ ...value, [key]: 'other' }), /match/));
    assert.throws(() => validate({ ...value, requestorId: 43 }), /match/);
    assert.throws(() => validate({ ...value, packageSize: 20000001 }), /package/);
    assert.throws(() => validate({ ...value, packageSize: 1.5 }), /package/);
    assert.throws(() => validate({ ...value, packageEtag: '' }), /package/);
    assert.throws(() => validate({ ...value, downloadUrl: 'https://outside.example/file' }), /Unexpected/);
  });
  test('worker discovery requires an explicit bounded typed inventory and never infers missing items', () => {
    const submitted = { request: request('DiscoverFlows'), itemId: 7, requestorId: 42, etag: '"1"' };
    const value = result(submitted); delete value.packageEtag; delete value.packageSize;
    const validate = output => worker.validateWorkerResult(output, submitted.request, 7, 42, '"1"');
    assert.throws(() => validate(value), /inventory/);
    validate({ ...value, resources: [], complete: false });
    const resource = { id: '11111111-2222-3333-4444-555555555555', name: 'Flow', kind: 'flow' };
    assert.throws(() => validate({ ...value, resources: [resource, resource], complete: false }), /duplicate/);
    assert.throws(() => validate({ ...value, resources: [{ ...resource, kind: 'canvasApp' }], complete: false }), /discovery/);
    assert.throws(() => validate({ ...value, resources: Array(501).fill(resource), complete: false }), /bounded/);
  });
  test('worker storage review is read-only and refuses to adopt unrelated storage or elevated requester roles', async () => {
    const writes = [], roles = [{ Id: 102, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '1', High: '0' } }];
    let lists = [];
    const transport = {
      manageLists: async () => {}, managePermissions: async () => {}, validateRole: () => {},
      collection: async path => path.startsWith('/web/roledefinitions') ? clone(roles) : clone(lists),
      request: async (path, method, body) => {
        if (method) { writes.push({ path, method, body }); }
        return { LoginName: 'Requesters' };
      }
    };
    const people = { resolve: async candidate => ({ id: candidate.kind === 'user' ? 8 : candidate.id,
      loginName: candidate.key, title: candidate.key, kind: candidate.kind, webUrl: options().webUrl }) };
    const store = new WorkerStore(transport, people, options().webUrl, 'SIM', 'SIMDefinitions');
    const setup = await store.reviewSetup('worker', 12);
    assert.strictEqual(setup.worker.id, 8); assert.strictEqual(setup.requester.id, 12); assert.deepStrictEqual(writes, []);
    lists = [{ Title: 'SIMPPResults', Description: 'Unrelated', BaseTemplate: 101 }];
    await assert.rejects(() => store.reviewSetup('worker', 12), /storage setup/);
    lists = [];
    roles.push({ Id: 103, Name: 'SIM_PPRequester', RoleTypeKind: 0, BasePermissions: { Low: '7', High: '0' } });
    await assert.rejects(() => store.reviewSetup('worker', 12), /Read\+Add only/);
    assert.deepStrictEqual(writes, []);
    await assert.rejects(() => store.initialize(setup), /Review worker storage/);
  });
  test('duplicate or uncertain queue creation never retries a native request', async () => {
    const submitted = request('Capture'), writes = [];
    const lists = [{ Title: 'SIMPPRequests', Description: '[SPS-SIM:1:SIM] Power Platform worker',
      BaseTemplate: 100, HasUniqueRoleAssignments: true, EnableVersioning: true, ListItemEntityTypeFullName: 'SP.Data.RequestsListItem' }];
    let duplicate = false;
    const transport = {
      collection: async path => path.startsWith('/web/lists?') ? lists : duplicate ? [{ Id: 9 }] : [],
      request: async (path, method, body) => { writes.push(JSON.parse(body)); throw new Error('Uncertain transport'); }
    };
    const store = new WorkerStore(transport, {}, options().webUrl, 'SIM', 'SIMDefinitions');
    await assert.rejects(() => store.submit(submitted), /Uncertain transport/);
    assert.strictEqual(writes.length, 1);
    assert.strictEqual(writes[0].Title, submitted.id);
    duplicate = true;
    await assert.rejects(() => store.submit(submitted), /already exists/);
    assert.strictEqual(writes.length, 1);
  });
  test('worker capture result reads reject changed native requests and result-file races before acceptance', async () => {
    const submitted = { request: request('Capture'), itemId: 7, requestorId: 42, etag: '"1"' };
    let changed = false, racing = false;
    const output = result(submitted), transport = {
      request: async path => path.endsWith('/$value') ? output : { ETag: racing ? '"result-2"' : '"result-1"' },
      collection: async () => [{ Name: submitted.request.id + '.json', ETag: '"result-1"' }]
    };
    const store = new WorkerStore(transport, {}, options().webUrl, 'SIM', 'SIMDefinitions');
    store.submission = async () => changed ? { ...submitted, etag: '"2"' } : clone(submitted);
    store.locations = async () => options();
    assert.strictEqual((await store.result(submitted)).packageSize, 20000000);
    changed = true; await assert.rejects(() => store.result(submitted), /submitted request changed/);
    changed = false; racing = true; await assert.rejects(() => store.result(submitted), /changed while reading/);
  });
  test('worker template guards sensitive paths in its executable request schema', () => {
    const Ajv = require('ajv'), validate = new Ajv().compile(templates.workerRequestSchema());
    const value = request('Deploy');
    value.contentId = 'pp-' + 'b'.repeat(32);
    value.settings = { EnvironmentVariables: [], ConnectionReferences: [] };
    value.deployment = { artifactId: 'pp-' + 'c'.repeat(32), fingerprint: 'd'.repeat(64), environment: environment() };
    assert.strictEqual(validate(value), true, JSON.stringify(validate.errors));
    value.deployment.artifactId = "../other')/files/add";
    assert.strictEqual(validate(value), false);
    assert.throws(() => templates.workerDefinition({ ...options(), staging: "/sites/registry/../outside" }), /verified native storage/);
    assert.throws(() => templates.workerDefinition({ ...options(), staging: "/sites/unrelated/SIMPPStaging" }), /verified native storage/);
  });
  test('worker source requests enforce saved authoring configuration without replacing manual package behavior', async () => {
    const Store = load('SharePointStore').SharePointStore, design = solution();
    const store = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    const stored = { rowId: 7, definition: design, draftEtag: '"draft"', runId: '' };
    const configuration = { setupRequired: false, authoringEnvironmentId: 'a'.repeat(32), pairings: [] };
    store.load = async () => clone(stored);
    store.powerPlatformWorkers = async () => ({ value: [{ environmentId: 'a'.repeat(32) }] });
    store.powerPlatformConfiguration = async () => ({ value: configuration });
    let submitted = 0;
    store.worker.submit = async value => { submitted++; return value; };
    const value = request('DiscoverApps'); value.solutionId = design.id;
    await store.requestPowerPlatform(stored, value);
    configuration.setupRequired = true;
    await assert.rejects(() => store.requestPowerPlatform(stored, value), /Complete local authoring/);
    configuration.setupRequired = false;
    await assert.rejects(() => store.requestPowerPlatform(stored, { ...value, environmentId: 'b'.repeat(32) }), /Configure a worker/);
    store.load = async () => ({ ...stored, draftEtag: '"newer"' });
    await assert.rejects(() => store.requestPowerPlatform(stored, value), /saved solution changed/);
    assert.strictEqual(submitted, 1);
  });
  test('worker deployment reviews are invalidated by artifact, pairing or activation-acknowledgment changes', () => {
    const Panel = load('components/PowerPlatformWorkerPanel').PowerPlatformWorkerPanel;
    const props = { stored: { definition: solution() }, configuration: { authoringEnvironmentId: 'a'.repeat(32), pairings: [] },
      previousArtifactId: 'pp-' + 'b'.repeat(32), pairingId: 'pairing', activationAcknowledged: true };
    const panel = new Panel(props);
    panel.setState = values => Object.assign(panel.state, values);
    ['previousArtifactId', 'pairingId', 'activationAcknowledged'].forEach(key => {
      panel.state.deployment = { request: {}, packageEtag: '"approved"' }; panel.state.approvalReviewed = true;
      panel.componentWillReceiveProps({ ...props, [key]: key === 'activationAcknowledged' ? false : 'changed' });
      assert.strictEqual(panel.state.deployment, undefined);
      assert.strictEqual(panel.state.approvalReviewed, false);
    });
    test('worker deployment approval anchors the ETag to reverified bytes, not a later file revision carrying an old hash', async () => {
      const JSZip = require('jszip'), Store = load('SharePointStore').SharePointStore;
      const store = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
      const definition = solution(), artifact = { id: 'pp-' + 'b'.repeat(32), contentId: 'pp-' + 'c'.repeat(32) };
      definition.powerPlatform = [artifact];
      const destination = environment(), source = { ...environment(), tenantId: environment().tenantId.toUpperCase() };
      const deployment = { solutionId: definition.id, environment: destination, artifactId: artifact.id };
      const zip = new JSZip();
      zip.file('deployment.json', JSON.stringify(deployment));
      zip.file('deployment-settings.json', JSON.stringify({ EnvironmentVariables: [], ConnectionReferences: [] }));
      const bytes = await zip.generateAsync({ type: 'uint8array' });
      store.powerPlatformDeploymentBundle = async () => bytes;
      store.powerPlatformConfiguration = async () => ({ value: { authoringEnvironmentId: source.id } });
      store.powerPlatformEnvironments = async () => ({ value: [source] });
      store.powerPlatformWorkers = async () => ({ value: [{ environmentId: destination.id }] });
      store.powerPlatformUrl = '/sites/registry/SIMPowerPlatformArtifacts';
      let etag = '"reviewed"', reads = 0, changed = false;
      store.centralRequest = async () => ({ ETag: etag });
      store.powerPlatformContent = async () => { reads++; if (changed) { etag = '"replaced"'; } return new Uint8Array([1]); };
      assert.strictEqual((await store.preparePowerPlatformWorkerDeployment({ definition }, 'pairing', artifact.id, true)).packageEtag, '"reviewed"');
      assert.strictEqual(reads, 1);
      changed = true;
      await assert.rejects(() => store.preparePowerPlatformWorkerDeployment({ definition }, 'pairing', artifact.id, true), /approved bytes/);
    });
  });
  test('generated worker ZIP has resolvable connector resources, scoped action dependencies and durable no-replay guards', async () => {
    const JSZip = require('jszip'), zip = await JSZip.loadAsync(await templates.exportWorkerFlow(options()));
    assert(!zip.file('solution.xml') && !zip.file('customizations.xml') && !zip.file('[Content_Types].xml'),
      'Never disguise the legacy definition as a native Dataverse solution');
    const notice = await zip.file('IMPORT-README.txt').async('string');
    assert(notice.includes('LEGACY NON-SOLUTION FLOW') && notice.includes('Do not change tenant policy'));
    assert(notice.includes('native connection-reference components'));
    const manifest = JSON.parse(await zip.file('manifest.json').async('string'));
    const resource = Object.keys(manifest.resources).find(key => manifest.resources[key].type === 'Microsoft.Flow/flows');
    const definition = JSON.parse(await zip.file('Microsoft.Flow/flows/' + resource + '/definition.json').async('string')).properties;
    const names = new Set(), all = [];
    function walk(actions) {
      Object.keys(actions).forEach(name => {
        const action = actions[name];
        assert(!names.has(name), 'Duplicate WDL action ' + name); names.add(name); all.push(action);
        Object.keys(action.runAfter || {}).forEach(dependency => assert(actions[dependency], name + ' missing scoped dependency ' + dependency));
        if (action.actions) { walk(action.actions); }
        if (action.else) { walk(action.else.actions); }
        Object.values(action.cases || {}).forEach(branch => walk(branch.actions));
        if (action.default) { walk(action.default.actions); }
        if (action.type === 'SetVariable' && action.inputs.name === 'Result') {
          assert(!JSON.stringify(action.inputs.value).includes("variables('Result')"), 'Power Automate prohibits variable self-reference');
        }
        if (action.type === 'OpenApiConnection') {
          assert.strictEqual(action.inputs.retryPolicy.type, 'none');
          const parameters = action.inputs.parameters;
          if (parameters.dataset) { assert.strictEqual(parameters.dataset, options().webUrl); }
          if (parameters.organization) { assert.strictEqual(parameters.organization, options().environment.dataverseUrl); }
          assert(!/Admin/.test(action.inputs.host.operationId), 'Do not require tenant administrator actions');
        }
      });
    }
    walk(definition.definition.actions);
    assert(definition.definition.actions.Claim.inputs.parameters['parameters/uri'].includes('overwrite=false'));
    const deploy = definition.definition.actions.Execute.actions.Operation.cases.Deploy.actions;
    assert.deepStrictEqual(deploy.Import_solution.runAfter, { Persist_before_import: ['Succeeded'] });
    assert.deepStrictEqual(deploy.Persist_before_import.runAfter, { Mark_uncertain: ['Succeeded'] });
    assert.strictEqual(deploy.Import_solution.inputs.parameters['item/PublishWorkflows'], false);
    assert(deploy.Exact_approval.expression.includes("equals(outputs('Policy')?['deployment'],body('Parse_request'))"));
    assert(deploy.Approval_still_current.expression.includes("body('Read_request_again')"));
    manifest.resources[resource].dependsOn.forEach(key => assert(manifest.resources[key]));
    const connections = JSON.parse(await zip.file('Microsoft.Flow/flows/' + resource + '/connectionsMap.json').async('string'));
    Object.keys(definition.connectionReferences).forEach(key => assert(manifest.resources[connections[key]]));
  });
  test('reusable worker import centralizes configuration without changing protected operation and no-replay contracts', async () => {
    const reusable = require('../scripts/export-power-platform-worker'), JSZip = require('jszip');
    const bytes = await reusable.createReusableWorkerPackage(templates, load('powerPlatformTargets'));
    const zip = await JSZip.loadAsync(bytes), manifest = JSON.parse(await zip.file('manifest.json').async('string'));
    assert((await zip.file('IMPORT-README.txt').async('string')).includes('NOT a native Dataverse solution'));
    assert(manifest.details.description.includes('Legacy non-solution flow package'));
    const flowId = Object.keys(manifest.resources).find(id => manifest.resources[id].type === 'Microsoft.Flow/flows');
    const flow = JSON.parse(await zip.file('Microsoft.Flow/flows/' + flowId + '/definition.json').async('string')).properties;
    const actions = flow.definition.actions;
    assert.strictEqual(flow.state, 'Stopped');
    assert.strictEqual(actions.Configure_Worker.inputs.Configured, false);
    assert.deepStrictEqual(actions.Read_request.runAfter, { Configuration_Ready: ['Succeeded'] });
    assert.deepStrictEqual(actions.Configuration_Ready.runAfter, { Validate_Configuration: ['Succeeded'] });
    assert.deepStrictEqual(actions.Validate_Configuration.runAfter, { Configure_Worker: ['Succeeded'] });
    const trigger = flow.definition.triggers.Request_created;
    assert(!JSON.stringify(trigger).includes('Configure_Worker'), 'A trigger cannot depend on action outputs');
    assert.strictEqual(trigger.inputs.parameters.table, '00000000-0000-0000-0000-000000000000');
    assert(actions.Read_request.inputs.parameters['parameters/uri'].includes("guid'@{outputs('Configure_Worker')?['RequestsListId']}'"));
    assert.strictEqual(actions.Read_request.inputs.parameters.dataset, "@outputs('Configure_Worker')?['StorageWebUrl']");
    assert.strictEqual(actions.Initialize_result.inputs.variables[0].value.environmentId, "@outputs('Configure_Worker')?['EnvironmentRegistrationId']");
    const cases = actions.Execute.actions.Operation.cases;
    assert.deepStrictEqual(Object.keys(cases).sort(), ['Capture', 'Deploy', 'DiscoverApps', 'DiscoverFlows', 'Prepare']);
    assert.strictEqual(cases.DiscoverFlows.actions.List_flows.inputs.parameters.environmentName, "@outputs('Configure_Worker')?['PowerPlatformEnvironmentId']");
    assert(cases.DiscoverApps.actions.Filter_environment.inputs.where.includes(",outputs('Configure_Worker')?['PowerPlatformEnvironmentId'])"));
    assert.strictEqual(cases.Capture.actions.Export_solution.inputs.parameters.organization, "@outputs('Configure_Worker')?['DataverseUrl']");
    assert(cases.Deploy.actions.Exact_approval.expression.includes("equals(outputs('Policy')?['deployment'],body('Parse_request'))"));
    assert.deepStrictEqual(cases.Deploy.actions.Import_solution.runAfter, { Persist_before_import: ['Succeeded'] });
    assert(actions.Claim.inputs.parameters['parameters/uri'].includes('overwrite=false'));
    const prepare = cases.Prepare.actions.Prepare_component.actions.Create_if_missing.actions.Create_packaging;
    assert.strictEqual(prepare.inputs.parameters['item/publisherid@odata.bind'], "/publishers(@{outputs('Configure_Worker')?['PublisherId']})");
    const originals = JSON.stringify(actions);
    assert(!originals.includes('worker-template-') && !originals.includes('/sites/worker-template'));
    function checkActions(values) {
      Object.keys(values).forEach(name => {
        const action = values[name];
        Object.keys(action.runAfter || {}).forEach(dependency => assert(values[dependency], name + ' invalid scoped dependency ' + dependency));
        if (action.type === 'OpenApiConnection') {
          assert.strictEqual(action.inputs.retryPolicy.type, 'none');
          const parameters = action.inputs.parameters;
          if (parameters.dataset) { assert.strictEqual(parameters.dataset, "@outputs('Configure_Worker')?['StorageWebUrl']"); }
          if (parameters.organization) { assert.strictEqual(parameters.organization, "@outputs('Configure_Worker')?['DataverseUrl']"); }
        }
        if (action.actions) { checkActions(action.actions); }
        if (action.else) { checkActions(action.else.actions); }
        Object.values(action.cases || {}).forEach(branch => checkActions(branch.actions));
        if (action.default) { checkActions(action.default.actions); }
      });
    }
    checkActions(actions);
  });
  test('solution-only export fails before creating files instead of manufacturing a native ZIP', () => {
    const fs = require('fs'), path = require('path'), child = require('child_process');
    const script = path.join(__dirname, '..', 'scripts', 'export-power-platform-worker.js');
    const directory = path.join(__dirname, '..', 'worker-solution-must-not-be-created');
    assert.strictEqual(fs.existsSync(directory), false, 'The regression output path must not already exist');
    const execution = child.spawnSync(process.execPath, [script, directory, '--format', 'solution'], { encoding: 'utf8' });
    assert.strictEqual(execution.status, 1, execution.stderr);
    assert(execution.stderr.includes('authenticated Dataverse-authored worker'));
    assert(execution.stderr.includes('genuine solution export is required'));
    assert(!execution.stdout.includes('Worker ZIP:') && !execution.stdout.includes('SHA256:'));
    assert.strictEqual(fs.existsSync(directory), false);
    const reusable = require('../scripts/export-power-platform-worker');
    for (const args of [['--format'], ['--format', 'other'], ['--format', 'legacy', '--format', 'solution'], ['--solution']]) {
      assert.throws(() => reusable.parseExportArguments(args), /Usage:/);
    }
  });
  test('reusable worker configuration fails closed for placeholders, unsafe endpoints and traversal paths', () => {
    const reusable = require('../scripts/export-power-platform-worker');
    const validate = new (require('ajv'))().compile(reusable.configurationSchema());
    const configuration = { Configured: true, StorageWebUrl: 'https://farm.example/sites/registry',
      RequestsListId: '11111111-1111-1111-1111-111111111111', PoliciesListId: '22222222-2222-2222-2222-222222222222',
      PublisherId: '33333333-3333-3333-3333-333333333333', TenantId: '44444444-4444-4444-4444-444444444444',
      ResultsFolder: '/sites/registry/SIMPPResults', StagingFolder: '/sites/registry/SIMPPStaging',
      ArtifactsFolder: '/sites/registry/SIMPowerPlatformArtifacts', EnvironmentRegistrationId: 'a'.repeat(32),
      PowerPlatformEnvironmentId: 'Default-11111111-1111-1111-1111-111111111111', DataverseUrl: 'https://authoring.crm.example' };
    assert.strictEqual(validate(configuration), true, JSON.stringify(validate.errors));
    assert.strictEqual(validate({ ...configuration, Configured: false }), false);
    assert.strictEqual(validate({ ...configuration, RequestsListId: '00000000-0000-0000-0000-000000000000' }), false);
    assert.strictEqual(validate({ ...configuration, EnvironmentRegistrationId: 'REPLACE_EnvironmentRegistrationId' }), false);
    for (const StorageWebUrl of ['https://configure-before-use.invalid/sites/manager', 'https://user:password@farm.example', 'https://farm.example?token=secret']) {
      assert.strictEqual(validate({ ...configuration, StorageWebUrl }), false);
    }
    for (const ResultsFolder of ['//outside', '/../outside', '/sites/registry/../outside', "/sites/registry/other')", '/sites/registry/other?x=y']) {
      assert.strictEqual(validate({ ...configuration, ResultsFolder }), false);
    }
    assert.strictEqual(validate({ ...configuration, DataverseUrl: 'https://authoring.crm.example/' }), false);
  });
};

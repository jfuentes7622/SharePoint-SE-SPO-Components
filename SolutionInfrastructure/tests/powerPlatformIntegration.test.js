'use strict';
module.exports = function ({ test, assert, load, solution, managerHarness, uiStrings, htmlOf }) {
  const targets = load('powerPlatformTargets');
  const deployment = load('powerPlatformDeployment');
  const Store = load('SharePointStore').SharePointStore;
  const clone = value => JSON.parse(JSON.stringify(value));
  const environment = () => {
    const value = { id: '', label: 'Destination Test', tenantId: '11111111-1111-1111-1111-111111111111',
      environmentId: '22222222-2222-2222-2222-222222222222', cloud: 'DoD',
      dataverseUrl: 'https://destination.example', environment: 'Test' };
    value.id = targets.powerPlatformEnvironmentId(value); return value;
  };
  const settings = () => ({ EnvironmentVariables: [], ConnectionReferences: [] });
  const pairing = () => ({ id: 'a'.repeat(32), sharePointTargetId: 'b'.repeat(32), environmentId: environment().id,
    settings: settings(), resourceVariables: [], reviewedDependencies: [] });
  const handoff = () => {
    const design = solution();
    const value = { formatVersion: 1, solutionId: design.id, releaseId: 'release', artifactId: 'pp-' + 'a'.repeat(32),
      sha256: 'c'.repeat(64), settingsSha256: 'd'.repeat(64), environment: environment(),
      packageFile: 'solution.zip', settingsFile: 'deployment-settings.json',
      sharePoint: { id: 'b'.repeat(32), solutionId: design.id, label: 'Destination', environment: 'Test',
        registry: 'SIM/SIMDefinitions',
        storage: { url: 'https://farm.example/sites/registry', siteId: 'site', webId: 'registry' },
        destination: { url: 'https://farm.example/sites/destination', siteId: 'site', webId: 'destination' } } };
    value.fingerprint = deployment.powerPlatformDeploymentFingerprint(value); return value;
  };
  const receipt = value => ({ formatVersion: 1, runId: '11111111-2222-3333-4444-555555555555',
    solutionId: value.solutionId, releaseId: value.releaseId, artifactId: value.artifactId, sha256: value.sha256,
    settingsSha256: value.settingsSha256, fingerprint: value.fingerprint, environment: clone(value.environment),
    sharePoint: clone(value.sharePoint), started: '2026-01-01T00:00:00Z', finished: '2026-01-01T00:01:00Z',
    status: 'ImportSucceeded', exitCode: 0, error: '', logFile: 'deployment-output-11111111-2222-3333-4444-555555555555.log',
    runtimeVerified: false });
  test('update reconciliation uses stable logical IDs rather than same-name adoption', () => {
    const before = solution(), after = clone(before);
    after.resources[0].name = 'Renamed';
    const reconcile = load('importReconciliation').importIdentityChanges;
    assert(reconcile(after, before).some(item => item.id === before.resources[0].id && item.state === 'Changed'));
    after.resources[0].id = 'replacement-id';
    const changes = reconcile(after, before);
    assert(changes.some(item => item.id === before.resources[0].id && item.state === 'Removed'));
    assert(changes.some(item => item.id === 'replacement-id' && item.state === 'New'));
    assert(reconcile(before).every(item => item.state === 'New'));
  });
  test('update import retains local targets, group IDs and Power Platform configuration under its lease', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    const design = solution(), target = { context: { id: 'target' }, runId: '', groupMappings: { reviewers: 87 },
      bindings: [{ resourceId: design.resources[0].id, listId: 'destination-list' }] };
    const merges = [], stored = { rowId: 7, definition: design };
    s.targetRegistry = async () => ({ value: { targets: [target] } });
    s.centralRequest = async () => ({ RunId: 'lease', __metadata: { etag: '"row"' } });
    s.mergeRow = async (id, etag, values) => merges.push(values);
    s.writeFile = async () => { throw new Error('Update must not reset local configuration'); };
    s.load = async () => stored;
    assert.strictEqual(await s.resetImportedConfiguration(stored, 'lease', true), stored);
    assert.strictEqual(target.groupMappings.reviewers, 87);
    assert.strictEqual(merges.length, 1);
    assert.strictEqual(merges[0].CurrentRelease, '');
    assert.strictEqual(merges[0].Bindings, undefined);
  });
  test('catalog label edits preserve identity and referenced targets cannot be deleted', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false), writes = [];
    s.libraryUrl = '/sites/registry/SIMDefinitions'; s.centralPreflight = async () => {};
    const pp = environment();
    s.powerPlatformEnvironments = async () => ({ value: [clone(pp)], etag: '"catalog"' });
    s.writeFile = async (url, value) => writes.push(clone(value));
    s.listSolutions = async () => [{ SolutionId: 'local', Title: 'Local Solution' }];
    s.powerPlatformConfiguration = async () => ({ value: { authoringEnvironmentId: pp.id, pairings: [] } });
    await s.updatePowerPlatformEnvironment(pp, 'Renamed');
    assert.strictEqual(writes[0].environments[0].id, pp.id);
    assert.strictEqual(writes[0].environments[0].label, 'Renamed');
    await assert.rejects(() => s.deletePowerPlatformEnvironment(pp, true), /used by solution/);
    await assert.rejects(() => s.deletePowerPlatformEnvironment(pp, false), /Confirm/);
    s.powerPlatformConfiguration = async () => ({ value: { authoringEnvironmentId: '', pairings: [] } });
    await s.deletePowerPlatformEnvironment(pp, true);
    assert.strictEqual(writes[1].environments.length, 0);
  });
  test('repeat package imports preserve destination-local IDs and reject stale or replaced destinations before writes', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    const design = solution(), destination = { url: 'https://farm.example/sites/test', siteId: 'site', webId: 'test' };
    const existing = { rowId: 7, definition: design, etag: '"row"', draftEtag: '"draft"',
      captures: [], bindings: [{ resourceId: design.resources[0].id, listId: 'destination-native-id' }] };
    let current = existing, writes = 0, replaced = false;
    s.load = async () => current;
    s.targetRegistry = async () => ({ value: { targets: [{ context: { destination } }] } });
    s.identity = async () => replaced ? { ...destination, webId: 'replacement' } : clone(destination);
    s.save = async (definition, stored, contents, captures, uploads, reset, preserve) => {
      writes++;
      assert.strictEqual(preserve, !!stored);
      assert.strictEqual(reset, true);
      if (stored) { assert.strictEqual(stored.bindings[0].listId, 'destination-native-id'); }
      return stored || { definition };
    };
    const incoming = clone(design); incoming.resources[0].description = 'Second release';
    await s.importSolutionPackage({ solution: incoming, contents: [] }, existing);
    assert.strictEqual(writes, 1);
    current = { ...existing, draftEtag: '"newer"' };
    await assert.rejects(() => s.importSolutionPackage({ solution: incoming, contents: [] }, existing), /changed/);
    current = existing; replaced = true;
    await assert.rejects(() => s.importSolutionPackage({ solution: incoming, contents: [] }, existing), /destination identity changed/);
    assert.strictEqual(writes, 1);
    await s.importSolutionPackage({ solution: incoming, contents: [] });
    assert.strictEqual(writes, 2);
  });
  test('shared target mutations compare the reviewed identity and block deletion of solution registrations', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false), writes = [];
    s.libraryUrl = '/sites/registry/SIMDefinitions'; s.centralPreflight = async () => {};
    const storage = { url: 'https://farm.example/sites/registry', siteId: '11111111-1111-1111-1111-111111111111',
      webId: '22222222-2222-2222-2222-222222222222' };
    const target = { id: 'a'.repeat(32), label: 'Destination', environment: 'Test',
      destination: { ...storage, url: 'https://farm.example/sites/test', webId: '33333333-3333-3333-3333-333333333333' } };
    s.sharedTargetCatalog = async () => ({ etag: '"catalog"', value: {
      formatVersion: 1, storage, registry: 'SIM/SIMDefinitions', targets: [clone(target)] } });
    s.writeFile = async (url, value) => writes.push(clone(value));
    s.listSolutions = async () => [{ SolutionId: 'local', Title: 'Local' }];
    s.deploymentTargets = async () => [{ destination: target.destination }];
    await s.updateSharedDeploymentTarget(target, 'Renamed');
    assert.strictEqual(writes[0].targets[0].label, 'Renamed');
    assert.strictEqual(writes[0].targets[0].id, target.id);
    await assert.rejects(() => s.updateSharedDeploymentTarget({ ...target, environment: 'Production' }, 'Renamed'), /changed/);
    await assert.rejects(() => s.deleteSharedDeploymentTarget(target, true), /used by solution/);
    s.deploymentTargets = async () => [];
    await s.deleteSharedDeploymentTarget(target, true);
    assert.strictEqual(writes[1].targets.length, 0);
  });
  test('native flow ZIPs round-trip unchanged through Manager packages and tampered inventories cannot remove dependency gates', async () => {
    const JSZip = require('jszip'), zip = new JSZip(), id = '11111111-2222-3333-4444-555555555555';
    zip.file('solution.xml', '<ImportExportXml><SolutionManifest><UniqueName>Research</UniqueName><Version>1.2.3.4</Version><Managed>0</Managed>' +
      '<RootComponents><RootComponent type="29" id="' + id + '"/></RootComponents></SolutionManifest></ImportExportXml>');
    zip.file('customizations.xml', '<ImportExportXml/>');
    zip.file('Workflows/Requests-' + id + '.json', JSON.stringify({ properties: { definition: { actions: {}, triggers: {} } } }));
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const content = await load('powerPlatform').inspectPowerPlatformPackage(bytes);
    const storage = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    storage.powerPlatformUrl = '/sites/registry/SIMPowerPlatformArtifacts';
    assert.strictEqual(storage.powerPlatformPath(content.artifact), storage.powerPlatformUrl + '/' +
      content.artifact.id + '-' + content.artifact.contentId + '.zip');
    const design = solution(); design.powerPlatform = [content.artifact];
    content.artifact.source = { tenantId: environment().tenantId, environmentId: environment().environmentId, label: 'Historical Source', cloud: 'DoD' };
    const packages = load('solutionPackage'), value = { solution: design, contents: [], powerPlatformContents: [content] };
    const archive = await packages.exportPackage(value), imported = await packages.importPackage(archive);
    assert.strictEqual(Buffer.compare(Buffer.from(imported.powerPlatformContents[0].bytes), Buffer.from(bytes)), 0);
    assert.strictEqual(imported.solution.powerPlatform[0].source.label, 'Historical Source');
    const modified = await JSZip.loadAsync(archive);
    const manifest = JSON.parse(await modified.file('solution.json').async('string'));
    manifest.powerPlatform[0].dependencies = [];
    modified.file('solution.json', JSON.stringify(manifest), { createFolders: false });
    const tampered = await modified.generateAsync({ type: 'uint8array', compression: 'STORE' });
    await assert.rejects(() => packages.importPackage(tampered), /inventory/);
    value.solution.powerPlatform[0].dependencies = [];
    await assert.rejects(() => packages.exportPackage(value), /inventory/);
  });
  test('operator receipts bind every retained destination identity without turning import success into runtime verification', () => {
    const value = handoff(), report = receipt(value);
    deployment.validatePowerPlatformReceipt(report, value);
    for (const patch of [{ fingerprint: 'x'.repeat(64) }, { artifactId: 'other' }, { runtimeVerified: true },
      { status: 'Succeeded' }, { exitCode: 1 }, { finished: '' }, { finished: '2025-01-01' }, { unexpected: 'not allowed' }]) {
      assert.throws(() => deployment.validatePowerPlatformReceipt({ ...report, ...patch }, value), /receipt/);
    }
    const foreign = clone(report); foreign.sharePoint.destination.webId = 'another-web';
    assert.throws(() => deployment.validatePowerPlatformReceipt(foreign, value), /receipt/);
    const wrongEnvironment = clone(report); wrongEnvironment.environment.environmentId = 'another-environment';
    assert.throws(() => deployment.validatePowerPlatformReceipt(wrongEnvironment, value), /receipt/);
    deployment.validatePowerPlatformReceipt({ ...report, status: 'ImportFailed', exitCode: null, error: 'Interrupted; inspect native history' }, value);
    deployment.validatePowerPlatformReceipt({ ...report, status: 'PreflightFailed', exitCode: null, error: 'Confirmation missing' }, value);
  });
  test('operator result history is destination-bound, explicitly unverified, persistent and idempotent', async () => {
    const value = handoff(), report = receipt(value), files = {}, indexes = [];
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    s.libraryUrl = '/sites/registry/SIMDefinitions';
    let locks = 0, releases = 0;
    s.platformRecord = async name => ({ value: name.startsWith('power-platform-handoff-') ? value : files[name], etag: '' });
    s.acquire = async () => { locks++; };
    s.releaseLock = async () => { releases++; };
    s.writeFile = async (url, data) => { files[url.slice(url.lastIndexOf('/') + 1)] = clone(data); };
    s.centralRequest = async (url, method, data) => { indexes.push(JSON.parse(data)); };
    const stored = { definition: { id: value.solutionId } };
    await assert.rejects(() => s.recordPowerPlatformResult(stored, report, false), /Review/);
    await s.recordPowerPlatformResult(stored, report, true);
    assert.strictEqual(locks, 1); assert.strictEqual(releases, 1); assert.strictEqual(indexes.length, 1);
    const recorded = files[Object.keys(files)[0]];
    assert.strictEqual(recorded.status, 'OperatorReportedImportSucceeded');
    assert.strictEqual(recorded.target, value.sharePoint.destination.url);
    assert.strictEqual(recorded.powerPlatform.receipt.runtimeVerified, false);
    await assert.rejects(() => s.recordPowerPlatformResult(stored, report, true), /already been recorded/);
    assert.strictEqual(locks, 1);
  });
  test('import saves and resets bindings under the same retained lease and preflights other destination work before draft writes', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    const design = solution(); design.resources = []; design.pages = [];
    const stored = { rowId: 7, definition: design, captures: [], draftEtag: '"draft"' };
    let token, resets = 0, writes = 0, busy = false;
    s.acquire = async (current, value) => { token = value; };
    s.targetRegistry = async () => ({ value: { targets: busy ? [{ runId: 'another-native-run' }] : [] } });
    s.writeCaptures = async () => {};
    s.writeFile = async () => { writes++; };
    s.centralRequest = async () => ({ RunId: token, __metadata: { etag: '"row"' } });
    s.mergeRow = async () => {};
    s.releaseLock = async () => { throw new Error('Import must not release its lease before resetting bindings'); };
    s.resetImportedConfiguration = async (current, ownedToken) => {
      assert.strictEqual(ownedToken, token); resets++; return current;
    };
    await s.save(design, stored, [], [], [], true);
    assert.strictEqual(resets, 1); assert.strictEqual(writes, 1);
    busy = true; writes = 0;
    await assert.rejects(() => s.save(design, stored, [], [], [], true), /Recover all retained/);
    assert.strictEqual(writes, 0); assert.strictEqual(resets, 1);
  });
  test('Power Platform registrations require immutable explicit cloud, tenant and environment identities without authentication claims', () => {
    const value = environment();
    targets.validatePowerPlatformEnvironments([value]);
    for (const change of [{ id: 'x' }, { cloud: '' }, { tenantId: '' }, { dataverseUrl: 'https://host.example/path' },
      { dataverseUrl: 'https://user:password@destination.example' }, { environment: 'default' }]) {
      assert.throws(() => targets.validatePowerPlatformEnvironments([{ ...value, ...change }]));
    }
    assert.throws(() => targets.validatePowerPlatformEnvironments([value, value]), /Duplicate/);
    const otherCloud = { ...value, cloud: 'Commercial' };
    assert.notStrictEqual(targets.powerPlatformEnvironmentId(otherCloud), value.id);
  });
  test('Dataverse origin normalization removes every trailing slash but never accepts paths, credentials, query or fragments', () => {
    for (const suffix of ['', '/', '////']) {
      const value = environment();
      value.dataverseUrl = targets.normalizePowerPlatformDataverseUrl('  https://destination.example' + suffix + '  ');
      assert.strictEqual(value.dataverseUrl, 'https://destination.example');
      targets.validatePowerPlatformEnvironments([value]);
    }
    for (const raw of ['http://destination.example///', 'https://destination.example/path///',
      'https://destination.example?test=1///', 'https://destination.example/#fragment///',
      'https://user:password@destination.example///']) {
      const value = environment(); value.dataverseUrl = targets.normalizePowerPlatformDataverseUrl(raw);
      assert.throws(() => targets.validatePowerPlatformEnvironments([value]));
    }
  });
  test('Power Platform child dialogs review normalized origins, preserve failed values, cancel without writes and only edit labels', async () => {
    const Panel = load('components/PowerPlatformEnvironments').PowerPlatformEnvironments;
    const Shared = load('components/TargetManagement');
    const original = environment(), calls = [];
    let existing = [], fail = false, reloads = 0;
    const panel = new Panel({ disabled: false, store: {
      powerPlatformEnvironments: async () => { reloads++; return { value: existing, etag: '"catalog"' }; },
      savePowerPlatformEnvironments: async (...args) => { calls.push(['add', ...args]); if (fail) throw new Error('Changed catalog'); existing = args[0]; },
      updatePowerPlatformEnvironment: async (...args) => { calls.push(['edit', ...args]); },
      deletePowerPlatformEnvironment: async (...args) => { calls.push(['delete', ...args]); throw new Error('Environment is in use'); }
    } });
    panel.setState = (update, callback) => { panel.state = { ...panel.state, ...update }; if (callback) callback(); };
    panel.mounted = true; await panel.reload();
    const find = (tree, type) => {
      if (!tree || !tree.props) return undefined;
      if (tree.type === type) return tree;
      let found; require('react').Children.forEach(tree.props.children, child => { found = found || find(child, type); });
      return found;
    };
    const list = () => find(panel.render(), Shared.TargetManagementList);
    const renderedList = Shared.TargetManagementList(list().props);
    const toolbar = require('react').Children.toArray(renderedList.props.children).find(child =>
      child && child.props && child.props.className === 'sim-toolbar');
    const buttons = require('react').Children.toArray(toolbar.props.children);
    assert.deepStrictEqual(buttons.map(button => button.props['aria-label']),
      [uiStrings.TargetManageAdd, uiStrings.TargetManageReloadEnvironments]);
    assert(!htmlOf(panel.render()).includes(uiStrings.GlobalReload), 'No generic reload appears outside the section toolbar');
    panel.state.loaded = false;
    const retryList = Shared.TargetManagementList(list().props);
    const retryToolbar = require('react').Children.toArray(retryList.props.children).find(child =>
      child && child.props && child.props.className === 'sim-toolbar');
    const retry = require('react').Children.toArray(retryToolbar.props.children)[1];
    assert.strictEqual(retry.props.disabled, false);
    retry.props.onClick(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(reloads, 2); assert.strictEqual(panel.state.loaded, true); assert.strictEqual(calls.length, 0);
    assert.strictEqual(panel.state.editor, undefined);
    list().props.onAdd();
    Object.assign(panel.state, { label: original.label, tenantId: original.tenantId, environmentId: original.environmentId,
      cloud: original.cloud, dataverseUrl: 'https://destination.example/path///', environment: original.environment });
    panel.review(); await new Promise(resolve => setImmediate(resolve));
    assert(panel.state.error); assert.strictEqual(panel.state.dataverseUrl, 'https://destination.example/path///');
    assert.strictEqual(calls.length, 0);
    panel.state.dataverseUrl = 'https://destination.example////';
    panel.review(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(panel.state.reviewed.dataverseUrl, 'https://destination.example');
    assert.strictEqual(panel.state.dataverseUrl, 'https://destination.example////', 'The entered value remains available in Edit Details');
    assert.strictEqual(panel.state.acknowledged, false);
    panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(calls.length, 0, 'Review requires explicit identity acknowledgement');
    panel.state.acknowledged = true; fail = true;
    panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(panel.state.editor, 'add'); assert.strictEqual(panel.state.error, 'Changed catalog');
    assert.strictEqual(panel.state.reviewed.dataverseUrl, 'https://destination.example');
    fail = false; panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(panel.state.editor, undefined);
    assert.strictEqual(calls[1][1][0].dataverseUrl, 'https://destination.example');
    assert.strictEqual(calls[1][2], '"catalog"');
    const stored = existing[0];
    list().props.onEdit(stored.id);
    const editor = find(panel.render(), Shared.TargetManagementDialog);
    const html = htmlOf(editor.props.children);
    assert.strictEqual((html.match(/<input/g) || []).length, 1); assert(!html.includes('<select'));
    panel.state.label = 'Renamed'; panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.deepStrictEqual(calls[2], ['edit', stored, 'Renamed']);
    list().props.onDelete(stored.id);
    assert.strictEqual(calls.length, 3);
    panel.deleteEnvironment(); await new Promise(resolve => setImmediate(resolve));
    assert.deepStrictEqual(calls[3], ['delete', stored, true]);
    assert.strictEqual(panel.state.error, 'Environment is in use'); assert.strictEqual(panel.state.editor, 'delete');
    panel.closeEditor(); list().props.onAdd(); panel.state.label = 'Unsaved'; panel.closeEditor();
    assert.strictEqual(calls.length, 4, 'Cancel does not persist or replay work');
  });
  test('destination settings reject secret-shaped values and resource mappings resolve real destination GUIDs, not source names or placeholders', () => {
    const design = solution(), value = pairing();
    value.resourceVariables = [{ schemaName: 'abc_Site', resourceId: design.resources[0].id, parameter: 'site' },
      { schemaName: 'abc_List', resourceId: design.resources[0].id, parameter: 'list' }];
    const id = '33333333-3333-3333-3333-333333333333';
    const result = targets.resolvedPowerPlatformSettings(value, design, [{ resourceId: design.resources[0].id, listId: id }], 'https://farm.example/sites/destination');
    assert.strictEqual(result.EnvironmentVariables[0].Value, 'https://farm.example/sites/destination');
    assert.strictEqual(result.EnvironmentVariables[1].Value, id);
    assert.throws(() => targets.resolvedPowerPlatformSettings(value, design, [], 'https://farm.example'), /Deploy and verify/);
    assert.throws(() => targets.resolvedPowerPlatformSettings(value, design,
      [{ resourceId: design.resources[0].id, listId: '00000000-0000-0000-0000-000000000000' }], 'https://farm.example'), /Deploy and verify/);
    assert.throws(() => targets.validatePowerPlatformSettings({ ...settings(), EnvironmentVariables: [{ SchemaName: 'abc_password', Value: 'not-for-storage' }] }), /secrets/);
    assert.throws(() => targets.validatePowerPlatformSettings({ ...settings(), EnvironmentVariables: [{ SchemaName: 'abc_Hook', Value: 'https://host.example/?sig=not-for-storage' }] }), /secrets/);
  });
  test('Power Platform dependency handling cannot authorize unsupported, excluded or source-bound dependencies and reviews are capture-specific', () => {
    const value = pairing();
    const artifact = { sha256: 'c'.repeat(64), components: [{ id: 'flow', name: 'Flow', kind: 'flow' }],
      dependencies: [{ id: 'dependency', kind: 'opaqueCanvas', reference: 'CanvasApps/app.msapp', evidence: 'Opaque definition', handling: 'external', verified: true }] };
    assert(deployment.powerPlatformDeploymentBlockers(artifact, value, settings(), [], 'https://farm.example').length);
    value.reviewedDependencies = [deployment.powerPlatformDependencyKey(artifact, 'dependency')];
    assert.deepStrictEqual(Array.from(deployment.powerPlatformDeploymentBlockers(artifact, value, settings(), [], 'https://farm.example')), []);
    assert(deployment.powerPlatformDeploymentBlockers({ ...artifact, sha256: 'd'.repeat(64) }, value, settings(), [], 'https://farm.example').length);
    for (const change of [{ kind: 'unsupportedDataverse' }, { handling: 'exclude' },
      { kind: 'sharepoint-site', reference: 'https://source.example/sites/app' }, { kind: 'sharepoint-list', reference: '11111111-1111-1111-1111-111111111111' }]) {
      assert(deployment.powerPlatformDeploymentBlockers({ ...artifact, dependencies: [{ ...artifact.dependencies[0], ...change }] },
        value, settings(), [], 'https://farm.example').length);
    }
  });
  test('Power Platform handoff fingerprint binds the actual package, settings and destination identities', () => {
    const value = { solutionId: 'solution', releaseId: 'release', artifactId: 'artifact', sha256: 'c'.repeat(64),
      settingsSha256: 'd'.repeat(64), environment: environment(),
      sharePoint: { id: 'e'.repeat(32), destination: { url: 'https://farm.example/sites/destination' } } };
    const before = deployment.powerPlatformDeploymentFingerprint(value);
    for (const field of ['releaseId', 'artifactId', 'sha256', 'settingsSha256']) {
      assert.notStrictEqual(deployment.powerPlatformDeploymentFingerprint({ ...value, [field]: 'changed' }), before);
    }
    const other = clone(value); other.environment.environmentId = 'different';
    assert.notStrictEqual(deployment.powerPlatformDeploymentFingerprint(other), before);
  });
  test('import reset removes only the imported solution live targets, defaults, capture mappings and release authority while preserving global catalogs', async () => {
    const s = new Store({}, 'https://farm.example/sites/registry', 'SIM', 'SIMDefinitions', false);
    const design = solution(), writes = [], merges = [];
    s.libraryUrl = '/sites/registry/SIMDefinitions';
    const row = { SolutionId: design.id, RunId: '', __metadata: { etag: '"row"' } };
    let token;
    s.acquire = async (stored, value) => { token = value; row.RunId = token; };
    s.targetRegistry = async () => ({ etag: '"targets"', value: { formatVersion: 1, solutionId: design.id,
      registry: 'SIM/SIMDefinitions', storage: {}, defaultTargetId: 'old-default',
      targets: [{ runId: token, context: {}, bindings: [{ source: 'old' }] }] } });
    s.powerPlatformConfiguration = async () => ({ etag: '"platform"', value: { pairings: [pairing()], authoringEnvironmentId: environment().id } });
    s.platformRecord = async () => ({ etag: '"captures"', value: { captures: [{ source: 'old' }] } });
    s.writeFile = async (url, data, etag) => { writes.push({ url, data: clone(data), etag }); return '"next"'; };
    s.centralRequest = async () => row;
    s.mergeRow = async (id, etag, values) => { merges.push(values); Object.assign(row, values); };
    const connect = Store.prototype.connect, load = Store.prototype.load;
    Store.prototype.connect = async function () { return true; };
    Store.prototype.load = async function (rowId) { return { rowId, definition: design, targetContext: this.targetContext }; };
    try {
      const result = await s.resetImportedConfiguration({ rowId: 7, definition: design });
      assert.strictEqual(result.targetContext, undefined);
      assert.strictEqual(writes.length, 3);
      assert(writes.every(write => write.url.includes(design.id)));
      const target = writes.find(write => write.url.includes('/targets-')).data;
      assert.deepStrictEqual(target.targets, []); assert.strictEqual(target.defaultTargetId, undefined);
      const platform = writes.find(write => write.url.includes('/power-platform-')).data;
      assert.deepStrictEqual(platform.pairings, []); assert.strictEqual(platform.authoringEnvironmentId, '');
      assert.strictEqual(platform.setupRequired, true);
      assert.strictEqual(writes.find(write => write.url.includes('/capture-')).data.target, s.storageWebUrl);
      assert.strictEqual(merges[0].CurrentRelease, ''); assert.strictEqual(merges[0].Bindings, '[]');
      assert.strictEqual(row.RunId, '');
      s.writeFile = async () => { throw new Error('Simulated settings storage failure'); };
      await assert.rejects(() => s.resetImportedConfiguration({ rowId: 7, definition: design }), /storage failure/);
      assert.strictEqual(row.RunId, token, 'Failed reset retains its recovery lock and never claims deployment readiness');
    } finally { Store.prototype.connect = connect; Store.prototype.load = load; }
  });
  test('Power Platform editing participates in unsaved-change and tab-navigation protection', async () => {
    const manager = managerHarness(solution());
    manager.state.powerPlatformEditing = true;
    assert.strictEqual(manager.dirty(), true);
    manager.state.tab = 'powerPlatform';
    await manager.selectTab('resources');
    assert.strictEqual(manager.state.tab, 'powerPlatform');
    assert.strictEqual(manager.state.error, uiStrings.PPSaveLocalFirst);
    await assert.rejects(() => manager.save(), /Power Platform/);
    assert(manager.tabs().some(tab => tab.key === 'powerPlatform'));
  });
  test('artifact storage is reviewed before initialization and receives Manager-only ACLs alongside existing storage', async () => {
    const f = require('./access-fixture')(load('managerAccess').ManagerAccess);
    const initial = await f.access.preview('initialize', f.selected);
    assert(initial.scopes.some(scope => scope.title === 'SIMPowerPlatformArtifacts' && !scope.id));
    const id = '10000000-0000-0000-0000-000000000005';
    f.lists.push({ Id: id, Title: 'SIMPowerPlatformArtifacts', Description: '[SPS-SIM:1:SIM] owned',
      BaseTemplate: 101, HasUniqueRoleAssignments: true });
    f.scopes[id] = { unique: true, grants: { 1: [105], 99: [106] }, children: [], nav: true };
    const plan = await f.access.preview('storage', f.selected);
    assert(plan.scopes.some(scope => scope.id === id));
    await f.access.apply(plan);
    assert.deepStrictEqual(f.scopes[id].grants, { 1: [105], 2: [106] });
    assert.strictEqual(f.scopes[id].nav, false);
  });
  test('Power Platform tab and global registration render localized SharePoint scope and explicit external execution boundaries', () => {
    const Panel = load('components/PowerPlatformPanel').PowerPlatformPanel;
    const panel = new Panel({ store: { powerPlatformReady: false, makerStorage: () => ({ configurationsTitle: 'MakerConfigurations', metadataTitle: 'MakerMetadata' }) }, stored: { definition: solution() }, disabled: false, targets: [],
      renderButton: (label, icon, onClick, disabled) => require('react').createElement('button', { type: 'button', onClick, disabled }, label) });
    const html = htmlOf(panel.render());
    assert(html.includes(uiStrings.PPScopeHelp)); assert(html.includes(uiStrings.PPStorageRequired));
    assert(html.includes(uiStrings.PPOperatorHelp));
    assert(html.includes(uiStrings.MakerStorageTitle));
    assert(!new RegExp('<button[^>]*disabled[^>]*>' + uiStrings.MakerReviewAccess).test(html));
  });
  test('pending native capture or operator receipt cannot silently discard simultaneous pairing edits', () => {
    const Panel = load('components/PowerPlatformPanel').PowerPlatformPanel;
    const panel = new Panel({ store: { powerPlatformReady: true, makerStorage: () => ({ configurationsTitle: 'MakerConfigurations', metadataTitle: 'MakerMetadata' }) }, stored: { definition: solution() }, disabled: false, targets: [],
      renderButton: (label, icon, onClick, disabled) => require('react').createElement('button', { type: 'button', onClick, disabled }, label) });
    panel.state.configuration = targets.emptyPowerPlatformConfiguration(panel.props.stored.definition.id);
    panel.state.dirty = true;
    for (const pending of ['receipt', 'capture']) {
      panel.state.receipt = pending === 'receipt' ? {} : undefined;
      panel.state.capture = pending === 'capture'
        ? { artifact: { name: 'Research', version: '1.0', components: [], dependencies: [] } } : undefined;
      const html = htmlOf(panel.render());
      assert(new RegExp(uiStrings.PPAuthoringEnvironment + '<select[^>]*disabled').test(html));
      assert(new RegExp(uiStrings.PPSettingsJson.replace(/[()]/g, '\\$&') + '<textarea[^>]*disabled').test(html));
      assert(!new RegExp('<button[^>]*disabled[^>]*>' + uiStrings.PPDiscardConfiguration).test(html));
    }
  });
};

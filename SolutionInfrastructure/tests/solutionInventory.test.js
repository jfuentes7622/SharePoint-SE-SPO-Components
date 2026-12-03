'use strict';

// Standalone focused suite: node tests/solutionInventory.test.js (does not modify tests/run.js).
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const ts = require('typescript');
const uiStrings = require('./inventoryStrings');
Object.assign(uiStrings, { ProgressElapsed: 'Elapsed {0}s', InventoryProgressRegistry: 'Reading saved solutions',
  InventoryColumnManagement: 'Management', InventoryManagement: 'Management', InventoryVerification: 'Live Verification',
  InventoryMixed: 'Mixed', InventoryUnclassified: 'Unclassified', InventoryEvidenceNotIncluded: 'Live Verification Not Included',
  InventoryManagementNotice: 'Management is saved intent/adoption, not compliance or permissions.' });
const root = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure');
vm.runInNewContext(fs.readFileSync(path.join(root, 'loc', 'en-us.js'), 'utf8'), {
  define: (dependencies, factory) => Object.keys(factory()).filter(key => key.indexOf('InvSimple') === 0)
    .forEach(key => { uiStrings[key] = factory()[key]; })
});
const cache = {};
const tests = [];
const test = (name, execute) => tests.push({ name, execute });
const clone = value => JSON.parse(JSON.stringify(value));
const clock = { now: '2026-11-16T22:00:00.000Z', maxAgeMs: 900000 };
const nativeId = '11111111-2222-3333-4444-555555555555';
const componentId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
const resourcePath = "/web/lists(guid'" + nativeId + "')";
const pagePath = resourcePath + '/items(7)';
let writeAttempts = 0;
const browser = {
  setInterval: () => 1, clearInterval: () => {}, setTimeout: () => 1,
  crypto: { getRandomValues: () => { throw new Error('Analyze must not create identities'); } }
};
const react = {
  Component: function (props) { this.props = props; this.setState = update => { this.state = Object.assign({}, this.state, update); }; },
  createElement: (type, props, ...children) => ({ type, props: props || {}, children })
};
class TestPermission {
  constructor(mask) { this.low = Number(mask.Low) >>> 0; }
  hasPermission(permission) { return (this.low & permission) === permission; }
}
Object.assign(TestPermission, { managePermissions: 33554432, addListItems: 2, editListItems: 4, deleteListItems: 8,
  manageLists: 2048, addAndCustomizePages: 262144 });
function load(name) {
  if (cache[name]) { return cache[name].exports; }
  const file = path.join(root, name + (name.indexOf('components' + path.sep) === 0 ? '.tsx' : '.ts'));
  const result = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React },
    fileName: file, reportDiagnostics: true
  });
  assert.deepStrictEqual((result.diagnostics || []).filter(value => value.category === ts.DiagnosticCategory.Error), [], file);
  const module = { exports: {} }; cache[name] = module;
  const context = {
    module, exports: module.exports, console, URL, Uint8Array, ArrayBuffer, Promise, Date, JSON, window: browser,
    DOMParser: require('@xmldom/xmldom').DOMParser,
    document: { createElement: () => { writeAttempts++; throw new Error('Unexpected document/native write'); } },
    require: dependency => {
      if (/\.css$/.test(dependency)) { return {}; }
      if (dependency.endsWith('/generated-values')) { return require('../../scripts/generated-values'); }
      if (dependency === 'react') { return react; }
      if (dependency === 'SolutionInfrastructureWebPartStrings') { return uiStrings; }
      if (dependency === '@microsoft/sp-http') { return { SPHttpClient: { configurations: { v1: {} } } }; }
      if (dependency === '@microsoft/sp-page-context') { return { SPPermission: TestPermission }; }
      if (dependency.charAt(0) === '.') {
        const absolute = path.resolve(path.dirname(file), dependency);
        if (/\.json$/.test(dependency)) { return JSON.parse(fs.readFileSync(absolute, 'utf8')); }
        const resolved = path.relative(root, absolute);
        return load(resolved);
      }
      return require(dependency);
    }
  };
  vm.runInNewContext(result.outputText, context, { filename: file });
  return module.exports;
}
const analysisApi = load('solutionAnalysis');
const inventoryApi = load('solutionInventory');
const managementApi = load('solutionManagement');
const engineApi = load('engine');
function fixture() {
  const solution = {
    management: { intent: 'managed' }, formatVersion: 1, id: 'solution-one', name: 'Research mission', abbreviation: 'RSH', naming: 'prefix',
    description: 'Track research requests', owner: 'Research IT', lifecycle: 'Test', releaseId: 'release-one', notes: '',
    resources: [{
      management: { intent: 'managed' }, id: 'requests', kind: 'list', name: 'Requests', url: 'Lists/RSHRequests', description: 'Original request register',
      versioning: true, fields: [], views: []
    }],
    pages: [{
      management: { intent: 'managed' }, id: 'landing', title: 'Research home', serverRelativeUrl: '/sites/source/SitePages/Research/Home.aspx',
      sourceWeb: 'https://farm.example/sites/source', canvas: '', componentIds: []
    }],
    pageFolder: 'Research', prerequisites: ['Farm package must be installed'], documents: [],
    security: {
      groups: [{ id: 'readers', name: 'Readers', description: 'Destination-local members' }],
      profiles: [{ id: 'standard', name: 'Standard', mode: 'lockdown', grants: [{ groupId: 'readers', permission: 'Read' }] }],
      defaultProfileId: 'standard', overrides: []
    }
  };
  const target = {
    id: 'target-one', url: 'https://farm.example/sites/research', environment: 'Test', active: true,
    siteId: 'site-guid', webId: 'web-guid', mappingRevision: 'mapping-1',
    bindings: [{ resourceId: 'requests', listId: nativeId, url: '/sites/research/Lists/RSHRequests', fields: {}, views: {} }],
    pages: [{ pageId: 'landing', nativeId: 'page-guid', url: '/sites/research/SitePages/Research/Home.aspx', securityPath: pagePath }],
    groupMappings: { readers: 101 }
  };
  const group = { logicalId: 'readers', name: 'RSH Readers', marker: '', description: '', create: false, candidates: [],
    native: { Id: 101, Title: 'RSH Readers', Description: '', PrincipalType: 8 } };
  const scopes = ['resource', 'page'].map(kind => ({
    target: { kind, objectId: kind === 'resource' ? 'requests' : 'landing',
      title: kind === 'resource' ? 'RSH Requests' : 'Research home', path: kind === 'resource' ? resourcePath : pagePath },
    profile: clone(solution.security.profiles[0]), unique: true, children: [],
    current: [
      { principalId: 101, title: 'RSH Readers', roleIds: [902] },
      { principalId: 1, title: 'Retained operator', roleIds: [901] }
    ],
    desired: clone(solution.security.profiles[0].grants)
  }));
  const evidence = {
    solutionId: solution.id, targetId: target.id, key: '', observedAt: clock.now, errors: [], exclusions: [],
    resourcesComplete: true,
    resources: [{ id: nativeId, url: target.bindings[0].url, title: 'RSH Requests', kind: 'list',
      description: '', versioning: true, itemCount: 12, fields: [], views: [] }],
    pagesComplete: true,
    livePages: clone(solution.pages),
    pages: [Object.assign({}, clone(solution.pages[0]), { sourceWeb: target.url, serverRelativeUrl: target.pages[0].url })],
    claimsComplete: true,
    claims: [
      { kind: 'resource', objectId: 'requests', nativeId, url: target.bindings[0].url, registered: true, ownerSolutionId: solution.id },
      { kind: 'page', objectId: 'landing', nativeId: 'page-guid', url: target.pages[0].url, registered: true, ownerSolutionId: solution.id }
    ],
    dependencies: [['solution', solution.id], ['resource', 'requests'], ['page', 'landing']].map(([kind, objectId]) => ({
      kind, objectId, outcome: 'conforming', observed: 'Supported references and installed controls checked by existing readers.',
      expected: 'Resolved supported dependencies', action: 'None', references: [], unsupported: []
    })),
    security: {
      principalKinds: { '101': 'group', '1': 'administrator' }, retainedAdministratorIds: [1], descendantsComplete: true,
      review: {
        fingerprint: 'reader-observation', definition: 'reader-design-token', webUrl: target.url,
        administrator: { id: 1, title: 'Retained operator' }, groupMappings: { readers: 101 },
        groups: [group], roles: [{
          permission: 'Read', name: 'Read', create: false, low: 138612833, high: 432,
          native: { Id: 902, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '138612833', High: '432' } }
        }], scopes, blockers: [], warnings: []
      }
    }
  };
  const key = () => { evidence.key = analysisApi.solutionAnalysisKey(solution, target); };
  key();
  const analyze = () => analysisApi.analyzeSolution(solution, [target], [evidence], clock);
  const registry = () => ({
    registryUrl: 'https://farm.example/sites/it', complete: true, failures: [],
    solutions: [{
      definition: solution, draftReference: 'draft-17', publishedReferences: ['release-one'], targets: [target], evidence: [evidence],
      issues: { state: 'available', open: 2, closed: 3, bugs: 1, enhancements: 1 },
      deploymentState: { state: 'available' }, deployments: [
        { operationKind: 'infrastructure', targetId: target.id, outcome: 'Verified', completedAt: clock.now, releaseId: 'release-one', runId: 'run-1' },
        { operationKind: 'pages', targetId: target.id, outcome: 'Failed', completedAt: clock.now, releaseId: 'release-one', runId: 'run-2' }
      ], errors: [], exclusions: ['External consumers are not discovered.']
    }]
  });
  return { solution, target, evidence, key, analyze, registry };
}
function finding(result, rule, kind) {
  return result.targets[0].findings.find(value => value.ruleId === rule && (!kind || value.kind === kind));
}
test('explicit management and conforming live verification are independent; analysis is pure', () => {
  const f = fixture();
  const before = JSON.stringify([f.solution, f.target, f.evidence]);
  const result = f.analyze();
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'conforming');
  assert(finding(result, 'security.groups', 'page').observed.includes('Retained administrator'));
  assert.strictEqual(JSON.stringify([f.solution, f.target, f.evidence]), before);
  assert.strictEqual(writeAttempts, 0);
});
test('missing and stale observations do not change managed intent, including native or design/mapping changes', () => {
  const f = fixture();
  const missing = analysisApi.analyzeSolution(f.solution, [f.target], [], clock);
  assert.strictEqual(missing.status, 'Managed');
  assert.strictEqual(missing.outcome, 'not verified');
  f.evidence.observedAt = '2026-11-16T21:00:00.000Z';
  assert.strictEqual(f.analyze().targets[0].evidenceState, 'stale');
  f.evidence.observedAt = clock.now;
  f.solution.description += ' updated mission';
  assert.strictEqual(f.analyze().status, 'Managed');
  assert.strictEqual(f.analyze().outcome, 'not verified');
  f.key(); f.target.groupMappings.readers = 102;
  assert.strictEqual(f.analyze().targets[0].evidenceState, 'stale');
  f.key(); f.evidence.nativeStateChanged = true;
  assert.strictEqual(f.analyze().targets[0].evidenceState, 'stale');
});
test('all active targets must pass; no configured active target is not a vacuous pass', () => {
  const f = fixture();
  const noTarget = analysisApi.analyzeSolution(f.solution, [], [], clock);
  assert.strictEqual(noTarget.status, 'Managed');
  assert.strictEqual(noTarget.outcome, 'not verified');
  const second = clone(f.target); second.id = 'other-target';
  const incomplete = analysisApi.analyzeSolution(f.solution, [f.target, second], [f.evidence], clock);
  assert.strictEqual(incomplete.status, 'Managed');
  assert.strictEqual(incomplete.outcome, 'not verified');
  second.active = false;
  assert.strictEqual(analysisApi.analyzeSolution(f.solution, [f.target, second], [f.evidence], clock).outcome, 'conforming');
});
test('registration alone cannot establish conformity and foreign ownership is an explicit blocker', () => {
  const f = fixture();
  delete f.evidence.security;
  assert.strictEqual(finding(f.analyze(), 'security.groups', 'resource').outcome, 'not verified');
  f.evidence.claims[0].ownerSolutionId = 'another-solution';
  const claim = finding(f.analyze(), 'registration.exclusive', 'resource');
  assert.strictEqual(claim.outcome, 'nonconforming');
  assert(claim.action.includes('do not reassign'));
});
test('captured title overrides do not bypass naming; pages outside the solution folder fail', () => {
  const f = fixture();
  f.solution.resources[0].titleOverride = 'Original Legacy List'; f.key();
  f.evidence.resources[0].title = 'Original Legacy List';
  assert.strictEqual(finding(f.analyze(), 'naming.resource').outcome, 'nonconforming');
  f.evidence.pages[0].serverRelativeUrl = '/sites/research/SitePages/Home.aspx';
  assert.strictEqual(finding(f.analyze(), 'pages.folder-name').outcome, 'nonconforming');
  assert.strictEqual(f.solution.resources[0].titleOverride, 'Original Legacy List');
});
test('inherited permissions, direct end-user grants and unique descendant uncertainty are explicit', () => {
  const f = fixture();
  const scope = f.evidence.security.review.scopes[0];
  scope.unique = false;
  assert.strictEqual(finding(f.analyze(), 'security.groups', 'resource').outcome, 'nonconforming');
  scope.unique = true; scope.children = [8, 17];
  assert.strictEqual(finding(f.analyze(), 'security.groups', 'resource').outcome, 'not verified');
  scope.children = []; scope.current.push({ principalId: 77, title: 'Direct end user', roleIds: [902] });
  f.evidence.security.principalKinds['77'] = 'user';
  assert(finding(f.analyze(), 'security.groups', 'resource').observed.includes('Unintended direct end-user grant'));
});
test('desired groups and roles must actually exist, and ACL evidence must match the bound native scope', () => {
  const f = fixture();
  f.evidence.security.review.groups[0].create = true;
  assert.strictEqual(finding(f.analyze(), 'security.groups', 'resource').outcome, 'not verified');
  f.evidence.security.review.groups[0].create = false;
  f.evidence.security.review.scopes[0].target.path = pagePath;
  assert.strictEqual(finding(f.analyze(), 'security.groups', 'resource').outcome, 'not verified');
});
test('unsupported references, inspection failures and missing completeness remain not verified', () => {
  const f = fixture();
  f.evidence.dependencies[0].unsupported.push('Custom control script needs manual review');
  assert.strictEqual(finding(f.analyze(), 'dependencies.known', 'solution').outcome, 'not verified');
  f.evidence.errors.push('Access denied reading target pages');
  assert(f.analyze().targets[0].findings.some(value => value.observed.includes('Access denied')));
  f.evidence.resourcesComplete = false;
  assert.strictEqual(finding(f.analyze(), 'naming.resource').outcome, 'not verified');
});
test('known captured unsupported settings cannot be hidden by otherwise passing dependency observations', () => {
  const f = fixture();
  f.solution.pages[0].canvas = JSON.stringify([{ id: componentId, properties: { listName: 'Unresolved external list' } }]);
  f.key();
  assert.strictEqual(finding(f.analyze(), 'references.captured').outcome, 'not verified');
});
test('single/all reports preserve full identities and associations, operation-kind outcomes and explicit partial failures', () => {
  const f = fixture();
  f.solution.resources[0].titleOverride = 'Original "legacy" requests'; f.key();
  const registry = f.registry();
  registry.failures.push({ solutionId: 'inaccessible', name: 'Restricted solution', error: 'Access denied' });
  const selected = inventoryApi.buildInventoryReport(registry, f.solution.id, clock);
  assert.strictEqual(selected.errors.length, 0);
  assert(selected.rows.some(row => row.originalName === 'Original "legacy" requests'));
  assert(selected.rows.some(row => row.currentUrl === '/sites/research/Lists/RSHRequests'));
  assert(selected.rows.some(row => row.section === 'Page mapping' && row.logicalId === 'landing'));
  const all = inventoryApi.buildInventoryReport(registry, '', clock);
  assert.strictEqual(all.complete, false);
  assert(all.errors.some(error => error.includes('Access denied')));
  assert(all.rows.some(row => row.kind === 'infrastructure' && row.section === 'Deployment outcome'));
  assert(all.rows.some(row => row.kind === 'pages' && row.status === 'Failed'));
  assert(all.exclusions.some(value => value.includes('not tenant-wide')));
});
test('saved-only inventory and target errors do not become empty successful inspections', () => {
  const f = fixture(); const registry = f.registry();
  registry.solutions[0].evidence = [];
  const report = inventoryApi.buildInventoryReport(registry, '', clock);
  assert.strictEqual(report.complete, false);
  assert.strictEqual(report.analyses[0].status, 'Managed');
  assert(report.rows.some(row => row.section === 'Analysis punch list' && row.status === 'not verified'));
  registry.solutions[0].evidence = [f.evidence];
  f.evidence.errors = ['Native read failed'];
  assert.strictEqual(inventoryApi.buildInventoryReport(registry, '', clock).complete, false);
});
test('empty explicitly authored definitions are managed without targets or evidence; legacy definitions stay unclassified', () => {
  const f = fixture();
  f.solution.resources = []; f.solution.pages = [];
  let result = analysisApi.analyzeSolution(f.solution, [], [], clock);
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'not verified');
  delete f.solution.management;
  result = analysisApi.analyzeSolution(f.solution, [], [], clock);
  assert.strictEqual(result.status, 'Unclassified');
});
test('live naming drift and missing native assets retain managed classification and their original blockers', () => {
  const f = fixture();
  f.evidence.resources[0].title = 'Unexpected title';
  let result = f.analyze();
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'nonconforming');
  assert.strictEqual(finding(result, 'naming.resource').outcome, 'nonconforming');
  f.evidence.resources = [];
  result = f.analyze();
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(finding(result, 'naming.resource').outcome, 'nonconforming');
});
test('captured assets remain unmanaged until explicit adoption; unknown participants are conservative', () => {
  const f = fixture();
  [f.solution, f.solution.resources[0], f.solution.pages[0]].forEach(value => { value.management.intent = 'unmanaged'; });
  f.key();
  assert.strictEqual(f.analyze().status, 'Unmanaged');
  assert.strictEqual(f.analyze().outcome, 'conforming', 'Unmanaged is not a compliance failure.');
  f.solution.resources[0].management.intent = 'managed';
  assert.strictEqual(managementApi.classifySolutionManagement(f.solution), 'Mixed');
  delete f.solution.pages[0].management;
  assert.strictEqual(managementApi.classifySolutionManagement(f.solution), 'Mixed');
  f.solution.management.intent = 'managed';
  assert.strictEqual(managementApi.classifySolutionManagement(f.solution), 'Unclassified');
  f.solution.pages[0].management = { intent: 'managed' };
  assert.strictEqual(managementApi.classifySolutionManagement(f.solution), 'Managed');
  [f.solution, f.solution.resources[0], f.solution.pages[0]].forEach(value => { delete value.management; });
  f.key();
  assert.strictEqual(f.analyze().status, 'Unclassified');
  assert.strictEqual(f.analyze().outcome, 'conforming', 'Live evidence cannot manufacture legacy adoption.');
});
test('optional management metadata retains format-one compatibility and strict solution/resource/page validation', () => {
  const f = fixture();
  engineApi.validateSolution(f.solution);
  [f.solution, f.solution.resources[0], f.solution.pages[0]].forEach(subject => {
    const saved = subject.management;
    delete subject.management;
    engineApi.validateSolution(f.solution);
    for (const invalid of [null, [], 'managed', {}, { intent: 'Managed' }, { intent: true },
      { intent: 'managed', verified: true }, { intent: 'unmanaged', owner: 'operator' }]) {
      subject.management = invalid;
      assert.throws(() => engineApi.validateSolution(f.solution), /[Mm]anagement/);
      assert.strictEqual(managementApi.managementStatus(subject), 'Unclassified');
    }
    subject.management = saved;
  });
  f.solution.resources[0].management = { intent: 'managed', verified: true };
  assert.throws(() => engineApi.validateResource(f.solution.resources[0]), /unsupported property/);
});
test('new authored resource copies are managed without adopting their unmanaged or legacy source', () => {
  const f = fixture();
  const source = f.solution.resources[0];
  const previous = browser.crypto.getRandomValues;
  browser.crypto.getRandomValues = bytes => { for (let index = 0; index < bytes.length; index++) { bytes[index] = index + 1; } return bytes; };
  try {
    for (const metadata of [{ intent: 'unmanaged' }, undefined]) {
      if (metadata) { source.management = metadata; } else { delete source.management; }
      const before = JSON.stringify(source);
      const copy = engineApi.copyResourceDefinition(f.solution, source, 'Requests copy', 'Lists/RSHRequestsCopy');
      assert.strictEqual(managementApi.managementStatus(copy), 'Managed');
      assert.strictEqual(JSON.stringify(source), before);
    }
  } finally { browser.crypto.getRandomValues = previous; }
});
test('saved report after live ignores observations but retains management in analysis, rows and CSV', () => {
  const f = fixture();
  const registry = f.registry();
  const before = JSON.stringify(registry);
  const live = inventoryApi.buildInventoryReport(registry, f.solution.id, clock, true);
  const saved = inventoryApi.buildInventoryReport(registry, f.solution.id, clock, false);
  assert.strictEqual(live.analyses[0].status, 'Managed');
  assert.strictEqual(saved.analyses[0].status, 'Managed');
  assert.strictEqual(saved.analyses[0].outcome, 'not verified');
  assert.strictEqual(saved.liveVerification, 'not included');
  assert(!saved.rows.some(row => row.source === 'live observation'));
  assert(saved.rows.some(row => row.section === 'Target' && row.source === 'Live Verification Not Included'));
  assert(saved.rows.some(row => row.section === 'Resource' && row.management === 'Managed'));
  assert(saved.rows.some(row => row.section === 'Page' && row.management === 'Managed'));
  const csv = inventoryApi.inventoryCsv(saved);
  assert(csv.includes('"management"') && csv.includes('"Managed"') && csv.includes('Live Verification Not Included'));
  assert.strictEqual(JSON.stringify(registry), before);
});
test('CSV escapes formula/quote/newline input, redacts URL credentials and omits binary/canvas/issue bodies', () => {
  const f = fixture();
  f.solution.name = '=HYPERLINK("https://example.test")\nNext line';
  f.solution.description = 'Known URL https://user:password@example.test/doc?token=secret-value&title=full';
  f.solution.pages[0].canvas = JSON.stringify([{ id: componentId, properties: { privateValue: 'DO-NOT-EXPORT-OPAQUE-CANVAS' } }]);
  f.key();
  const registry = f.registry();
  registry.solutions[0].privateBinary = 'DO-NOT-EXPORT-BINARY';
  registry.solutions[0].issues.body = 'DO-NOT-EXPORT-ISSUE-BODY';
  const csv = inventoryApi.inventoryCsv(inventoryApi.buildInventoryReport(registry, '', clock));
  assert(csv.startsWith('\ufeff'));
  assert(csv.includes('\'=HYPERLINK(""https://example.test"")'));
  assert(csv.includes('\r\n'));
  assert(!csv.includes('user:password'));
  assert(!csv.includes('secret-value'));
  assert(!csv.includes('DO-NOT-EXPORT'));
});
test('InventoryPanel ignores in-flight results after selection/context invalidation', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture(); let complete;
  const props = { selectedSolutionId: f.solution.id, contextKey: 'one', buttonDisplayMode: 'text',
    load: () => new Promise(resolve => { complete = resolve; }) };
  const panel = new Panel(props); panel.componentDidMount();
  const pending = panel.load(true);
  assert.strictEqual(panel.state.loading, true);
  panel.componentWillReceiveProps(Object.assign({}, props, { contextKey: 'two' }));
  complete(f.registry()); await pending;
  assert.strictEqual(panel.state.source, undefined);
  assert.strictEqual(panel.state.loading, false);
  panel.componentWillUnmount();
});
test('InventoryPanel makes explicit selected/all read requests and reports adapter failure', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture(); const calls = [];
  const props = { selectedSolutionId: f.solution.id, contextKey: 'one', buttonDisplayMode: 'iconText',
    load: async (...args) => { calls.push(args); return f.registry(); } };
  const panel = new Panel(props); panel.componentDidMount();
  await panel.load(false);
  assert.deepStrictEqual(calls[0].slice(0, 3), ['selected', f.solution.id, false]);
  assert.strictEqual(typeof calls[0][3], 'function');
  assert.strictEqual(panel.state.source.solutions[0].evidence.length, 0);
  assert.strictEqual(panel.report().analyses[0].status, 'Managed');
  assert.strictEqual(panel.report().liveVerification, 'not included');
  assert(JSON.stringify(panel.render()).includes('Live Verification Not Included'));
  assert(!JSON.stringify(panel.render()).includes(uiStrings.InventoryEvidenceMissing));
  panel.setState({ scope: 'all' });
  await panel.load(true);
  assert.deepStrictEqual(calls[1].slice(0, 3), ['all', '', true]);
  props.load = async () => { throw new Error('Read access denied'); };
  const originalError = console.error; console.error = () => {};
  try { await panel.load(true); } finally { console.error = originalError; }
  assert.strictEqual(panel.state.source, undefined);
  assert(panel.state.error.includes('Read access denied'));
  panel.componentWillUnmount();
});
test('InventoryPanel labels, columns and its own errors resolve through proposed locale keys', () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const props = { selectedSolutionId: 'solution-one', contextKey: 'one', buttonDisplayMode: 'text', load: async () => fixture().registry() };
  const panel = new Panel(props);
  const original = uiStrings.InventoryHeading; uiStrings.InventoryHeading = 'Localized inventory heading';
  try { assert(JSON.stringify(panel.render()).includes('Localized inventory heading')); }
  finally { uiStrings.InventoryHeading = original; }
  inventoryApi.inventoryColumns.forEach(column => assert.strictEqual(typeof panel.columnLabel(column), 'string'));
  panel.componentWillReceiveProps(Object.assign({}, props, { contextKey: 'two' }));
  assert.strictEqual(panel.state.error, uiStrings.InventoryContextChanged);
});
test('InventoryPanel defaults to all-registry reports when no solution is selected', () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const panel = new Panel({ selectedSolutionId: '', contextKey: 'registry', buttonDisplayMode: 'text', load: async () => fixture().registry() });
  assert.strictEqual(panel.state.scope, 'all');
});
test('InventoryPanel uses dialogs for real progress and dense reports with in-dialog Print and CSV', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture(); let complete;
  const panel = new Panel({ selectedSolutionId: f.solution.id, contextKey: 'one', buttonDisplayMode: 'text',
    load: (scope, id, live, progress) => { progress('Registry', 'Actual solution'); return new Promise(resolve => { complete = resolve; }); } });
  panel.componentDidMount(); const pending = panel.load(true);
  const dialogs = tree => {
    if (!tree || typeof tree !== 'object') { return []; }
    const children = tree.children || tree.props && tree.props.children || [];
    return (tree.type && tree.type.name === 'ManagerModal' ? [tree] : []).concat(
      [].concat(children).reduce((all, child) => all.concat(Array.isArray(child) ? child.reduce((items, value) => items.concat(dialogs(value)), []) : dialogs(child)), []));
  };
  assert.strictEqual(dialogs(panel.render()).length, 1);
  assert(JSON.stringify(panel.render()).includes('Actual solution'));
  assert.strictEqual(panel.state.progress, uiStrings.InventoryProgressRegistry);
  assert.strictEqual(panel.state.progressSolution, 'Actual solution');
  assert(JSON.stringify(panel.render()).includes('"type":"strong"'), 'Current solution has separate bold markup.');
  complete(f.registry()); await pending;
  const reportDialog = dialogs(panel.render())[0];
  assert.strictEqual(reportDialog.props.className, 'si-inventory-dialog');
  assert(JSON.stringify(reportDialog).includes(uiStrings.InventoryPrintReport));
  assert(JSON.stringify(reportDialog).includes(uiStrings.InventoryDownloadCsv));
  reportDialog.props.onClose();
  assert.strictEqual(dialogs(panel.render()).length, 0);
  panel.componentWillUnmount();
});
test('comparison tables stay readable by default; optional evidence and CSV retain full identity', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture();
  const find = (tree, predicate) => {
    if (!tree || typeof tree !== 'object') { return []; }
    if (Array.isArray(tree)) { return tree.reduce((all, child) => all.concat(find(child, predicate)), []); }
    return (predicate(tree) ? [tree] : []).concat(find(tree.children || tree.props && tree.props.children || [], predicate));
  };
  for (const live of [false, true]) {
    const panel = new Panel({ selectedSolutionId: f.solution.id, contextKey: 'one', buttonDisplayMode: 'iconText',
      load: async () => f.registry() });
    panel.componentDidMount(); await panel.load(live);
    let tree = panel.render();
    assert.strictEqual(find(tree, item => item.type === 'th').length, 6);
    assert.strictEqual(find(tree, item => item.type === 'th' && /^(solutionId|solutionName)$/.test(item.props.key)).length, 0);
    assert.strictEqual(find(tree, item => item.props && item.props.className === 'si-inventory-solution').length, 1);
    assert(inventoryApi.inventoryCsv(panel.report()).includes(f.solution.name), 'CSV keeps attribution.');
    panel.setState({ scope: 'all' }); await panel.load(live);
    tree = panel.render();
    assert.strictEqual(find(tree, item => item.type === 'th').length, 7);
    assert.strictEqual(find(tree, item => item.props && item.props.className === 'si-inventory-solution').length, 0);
    panel.setState({ technicalDetails: true });
    assert.strictEqual(find(panel.render(), item => item.type === 'th').length, inventoryApi.inventoryColumns.length + 7);
    panel.componentWillUnmount();
  }
});
test('comparison presence and totals distinguish scoped absence, stale and failed reads without unrelated inventory', () => {
  const f = fixture();
  f.evidence.resources[0].description = f.solution.resources[0].description;
  const report = () => inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock);
  const resource = () => report().comparisons.find(row => row.kind === 'list');
  f.evidence.resources.push(Object.assign({}, f.evidence.resources[0], { id: 'foreign-list', title: 'Unrelated list' }));
  assert.strictEqual(resource().status, 'Found');
  assert(!report().comparisons.some(row => row.name === 'Unrelated list'));
  f.evidence.resources[0].title = 'Drifted name';
  assert.strictEqual(resource().status, 'Different');
  f.evidence.resources = [];
  assert.strictEqual(resource().status, 'Missing');
  f.evidence.errors = ['Access denied'];
  assert.strictEqual(resource().status, 'Unable To Verify');
  f.evidence.errors = []; f.evidence.resourcesComplete = false;
  assert.strictEqual(resource().status, 'Unable To Verify');
  f.evidence.resourcesComplete = true; f.evidence.observedAt = '2026-11-16T21:00:00.000Z';
  assert.strictEqual(resource().status, 'Unable To Verify');
  const saved = inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock, false);
  assert(saved.comparisons.every(row => row.status === 'Not Checked'));
  const totals = inventoryApi.inventoryComparisonTotals(report().comparisons);
  assert.strictEqual(Object.keys(totals).reduce((sum, key) => sum + totals[key], 0), report().comparisons.length);
});
test('fields and views use existing schema comparisons, logical parents and complete scoped evidence', () => {
  const f = fixture(); const resource = f.solution.resources[0]; const live = f.evidence.resources[0];
  resource.fields = [{ id: 'subject', internalName: 'Subject', title: 'Subject', type: 'Text', required: false,
    indexed: false, choices: [], defaultValue: '', lookupResourceId: '', lookupField: '' }];
  resource.views = [{ id: 'all', title: 'All Requests', fields: ['Subject'], rowLimit: 30, query: '' }];
  live.fields = [Object.assign({}, resource.fields[0], { id: 'native-field', protected: false })];
  live.views = [Object.assign({}, resource.views[0], { id: 'native-view', defaultView: true })];
  f.target.bindings[0].fields.subject = { id: 'native-field', name: 'Subject' };
  f.target.bindings[0].views.all = { id: 'native-view', name: 'All Requests' };
  f.key();
  const rows = () => inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock).comparisons;
  assert.strictEqual(rows().find(row => row.kind === 'Field').status, 'Found');
  assert.strictEqual(rows().find(row => row.kind === 'View').status, 'Found');
  assert.strictEqual(rows().find(row => row.kind === 'Field').parent, 'RSH Requests');
  live.fields[0].required = !resource.fields[0].required; live.views[0].rowLimit = 12;
  assert.strictEqual(rows().find(row => row.kind === 'Field').status, 'Different');
  assert.strictEqual(rows().find(row => row.kind === 'View').status, 'Different');
  live.fields = []; live.views = [];
  assert.strictEqual(rows().find(row => row.kind === 'Field').status, 'Missing');
  assert.strictEqual(rows().find(row => row.kind === 'View').status, 'Missing');
  f.evidence.resourcesComplete = false;
  assert.strictEqual(rows().find(row => row.kind === 'Field').status, 'Unable To Verify');
});
test('only active selected destinations are compared; duplicate evidence and unmapped resources never imply missing', () => {
  const f = fixture(); const source = f.registry();
  const inactive = clone(f.target); inactive.id = 'not-selected'; inactive.active = false;
  source.solutions[0].targets.push(inactive);
  source.solutions[0].evidence.push(clone(f.evidence));
  let report = inventoryApi.buildInventoryReport(source, f.solution.id, clock);
  assert(report.comparisons.every(row => row.targetId !== inactive.id));
  assert.strictEqual(report.comparisons.find(row => row.kind === 'list').status, 'Unable To Verify');
  source.solutions[0].evidence.pop(); f.target.bindings = []; f.key();
  report = inventoryApi.buildInventoryReport(source, f.solution.id, clock);
  assert.strictEqual(report.comparisons.find(row => row.kind === 'list').status, 'Unable To Verify');
});
test('page absence requires scoped evidence; saved packages and unsupported item checks never imply runtime verification', () => {
  const f = fixture();
  f.solution.powerPlatform = [{ id: 'native-package', name: 'Research Apps' }]; f.key();
  const report = () => inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock);
  const page = () => report().comparisons.find(row => row.kind === 'Page');
  f.evidence.pages = [];
  assert.strictEqual(page().status, 'Missing');
  f.evidence.pagesComplete = false;
  assert.strictEqual(page().status, 'Unable To Verify');
  f.evidence.pagesComplete = true; f.evidence.errors = ['Page read denied'];
  assert.strictEqual(page().status, 'Unable To Verify');
  const packageRow = report().comparisons.find(row => row.kind === 'Power Platform');
  assert.strictEqual(packageRow.status, 'Not Checked');
  assert(packageRow.reason.includes('runtime were not checked'));
  assert(report().comparisons.some(row => row.kind === 'Portable security profile' && row.status === 'Not Checked'));
  assert(inventoryApi.inventoryCsv(report()).includes('Expected item comparison'));
});
test('status filter changes visible comparison rows but not totals or detailed export, and dismissing progress keeps its read', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture(); let complete; let calls = 0;
  const panel = new Panel({ selectedSolutionId: f.solution.id, contextKey: 'one', buttonDisplayMode: 'text',
    load: () => { calls++; return new Promise(resolve => { complete = resolve; }); } });
  panel.componentDidMount(); const pending = panel.load(true);
  panel.setState({ progressDismissed: true });
  assert.strictEqual(panel.state.loading, true);
  complete(f.registry()); await pending;
  assert.strictEqual(calls, 1); assert.strictEqual(panel.state.reportOpen, true);
  panel.setState({ statusFilter: 'Missing' });
  assert(JSON.stringify(panel.render()).includes('Showing 0 of '));
  assert(panel.report().comparisons.length > 0);
  assert(inventoryApi.inventoryCsv(panel.report()).includes('Resource'));
  panel.componentWillUnmount();
});
test('failed selected reports retain requested identity and the saved report command uses the baseline list glyph', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const panel = new Panel({ selectedSolutionId: 'unreadable', contextKey: 'one', buttonDisplayMode: 'iconText',
    load: async () => ({ registryUrl: '/registry', complete: false, solutions: [],
      failures: [{ solutionId: 'unreadable', name: 'Restricted solution', error: 'Access denied' }] }) });
  panel.componentDidMount(); await panel.load(false);
  const json = JSON.stringify(panel.render());
  assert(json.includes('Restricted solution') && json.includes('unreadable') && json.includes('Access denied'));
  assert(json.includes('ms-Icon--BulletedList') && !json.includes('ms-Icon--ReportDocument'));
  panel.componentWillUnmount();
});
test('registry report entry retains the saved selection for switching to a selected-solution report', async () => {
  const Panel = load('components' + path.sep + 'InventoryPanel').InventoryPanel;
  const f = fixture(); const calls = [];
  const panel = new Panel({ selectedSolutionId: f.solution.id, initialScope: 'all', contextKey: 'registry',
    buttonDisplayMode: 'text', load: async (...args) => { calls.push(args); return f.registry(); } });
  panel.componentDidMount();
  assert.strictEqual(panel.state.scope, 'all');
  panel.setState({ scope: 'selected' });
  await panel.load(false);
  assert.deepStrictEqual(calls[0].slice(0, 3), ['selected', f.solution.id, false]);
  assert(panel.state.source);
  panel.componentWillUnmount();
});

function readerFixture() {
  const f = fixture();
  const calls = [];
  const stored = {
    rowId: 7, etag: '"registry-1"', draftEtag: '"draft-1"', draftVersion: '17.0',
    definition: f.solution, bindings: f.target.bindings, captures: [], currentRelease: 'release-one',
    currentReleaseVersion: '16.0', lastApplied: '', runId: '', resourceEtags: {}
  };
  const store = {
    webUrl: f.target.url, environment: 'Test', environmentReady: true,
    issues: { ready: false },
    listSolutions: async () => { calls.push('listSolutions'); return [{ Id: 7, Title: f.solution.name, SolutionId: f.solution.id }]; },
    load: async id => { calls.push('load:' + id); return clone(stored); },
    inventory: async () => { calls.push('inventory'); return clone(f.evidence.resources); },
    browsePages: async folderUrl => {
      calls.push('browsePages:' + folderUrl);
      return { rootUrl: '/sites/research/SitePages', folderUrl, parentUrl: '/sites/research/SitePages', entries: [
        { name: 'Home.aspx', title: 'Research home', serverRelativeUrl: f.target.pages[0].url, isFolder: false }
      ] };
    },
    publishedReleases: async () => { calls.push('publishedReleases'); return [{ id: 'release-one', created: clock.now }]; },
    runs: async () => { calls.push('runs'); return [{ Id: 1, Title: 'run-one', SolutionId: f.solution.id }]; },
    readRun: async id => {
      calls.push('readRun:' + id);
      return { id, solutionId: f.solution.id, releaseId: 'release-one', target: f.target.url,
        environment: 'Test', status: 'Verified', finished: clock.now, operationKind: 'pages' };
    }
  };
  return { f, stored, calls, store, reader: new (load('solutionInventoryReader').SolutionInventoryReader)(store) };
}
test('current-web reader provides live naming/folder checks without invented identity, ownership, security or controls', async () => {
  const h = readerFixture();
  const bound = h.reader.load;
  const source = await bound('selected', h.f.solution.id, true);
  assert.strictEqual(source.solutions.length, 1);
  const solution = source.solutions[0];
  const evidence = solution.evidence[0];
  const result = analysisApi.analyzeSolution(solution.definition, solution.targets, solution.evidence,
    { now: evidence.observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(result, 'naming.resource').outcome, 'conforming');
  assert.strictEqual(finding(result, 'pages.folder-name').outcome, 'conforming');
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'not verified');
  assert.strictEqual(finding(result, 'target.identity').outcome, 'not verified');
  assert.strictEqual(finding(result, 'registration.exclusive', 'resource').outcome, 'not verified');
  assert.strictEqual(finding(result, 'security.groups', 'page').outcome, 'not verified');
  assert.strictEqual(evidence.pages[0].componentIds, undefined);
  assert.strictEqual(evidence.security, undefined);
  assert.strictEqual(evidence.claims, undefined);
  assert.strictEqual(solution.targets[0].pages[0].nativeId, '');
  assert.strictEqual(solution.issues.state, 'not requested');
  assert.strictEqual(solution.deployments[0].operationKind, 'pages');
  assert.strictEqual(h.calls.filter(call => call === 'inventory').length, 1);
  assert(h.calls.every(call => /^(listSolutions|load:|inventory|browsePages:|publishedReleases|runs|readRun:)/.test(call)));
});
test('current-web reader uses one inventory per all-registry request and preserves per-solution load failures', async () => {
  const h = readerFixture();
  h.store.listSolutions = async () => [
    { Id: 7, Title: h.f.solution.name, SolutionId: h.f.solution.id },
    { Id: 8, Title: 'Restricted', SolutionId: 'restricted' }
  ];
  h.store.load = async id => { if (id === 8) { throw new Error('Access denied'); } return clone(h.stored); };
  const source = await h.reader.load('all', '', true);
  assert.strictEqual(source.complete, false);
  assert.strictEqual(source.solutions.length, 1);
  assert(source.failures.some(value => value.solutionId === 'restricted' && value.error.includes('Access denied')));
  assert.strictEqual(h.calls.filter(call => call === 'inventory').length, 1);
});
test('saved-definition reader makes no live inventory, page, issue or security calls', async () => {
  const h = readerFixture();
  const source = await h.reader.load('selected', h.f.solution.id, false);
  assert.strictEqual(source.solutions[0].evidence.length, 0);
  assert(!h.calls.some(call => call === 'inventory' || call.startsWith('browsePages:')));
  assert.strictEqual(source.solutions[0].draftReference, '17.0');
  assert.strictEqual(source.solutions[0].publishedReferences[0], 'release-one');
});
test('partial/inaccessible live results remain explicit unknown while successfully browsed page folders still analyze', async () => {
  const h = readerFixture();
  h.store.inventory = async () => { throw new Error('Field access denied'); };
  const source = await h.reader.load('selected', h.f.solution.id, true);
  const solution = source.solutions[0];
  const evidence = solution.evidence[0];
  assert(evidence.errors.some(error => error.includes('Field access denied')));
  const result = analysisApi.analyzeSolution(solution.definition, solution.targets, solution.evidence,
    { now: evidence.observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(result, 'naming.resource').outcome, 'not verified');
  assert.strictEqual(finding(result, 'pages.folder-name').outcome, 'conforming');
  h.store.inventory = async () => [];
  h.store.browsePages = async () => ({ entries: [] });
  const missing = await h.reader.load('selected', h.f.solution.id, true);
  const absent = missing.solutions[0];
  const absentResult = analysisApi.analyzeSolution(absent.definition, absent.targets, absent.evidence,
    { now: absent.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(absentResult, 'naming.resource').outcome, 'not verified');
  assert.strictEqual(finding(absentResult, 'pages.folder-name').outcome, 'not verified');
  assert(absent.evidence[0].errors.some(error => error.includes('missing and inaccessible')));
});
test('reader issue counts are permission-filtered metadata only; missing operation kinds remain not recorded', async () => {
  const h = readerFixture();
  h.store.issues = {
    ready: true, catalogs: async () => [{ solutionId: h.f.solution.id }],
    issues: async () => [{ type: 'Bug', status: 'Open' }, { type: 'Enhancement', status: 'Closed' }]
  };
  h.store.readRun = async id => ({ id, solutionId: h.f.solution.id, releaseId: '', target: h.f.target.url, status: 'Failed', finished: '' });
  const source = await h.reader.load('selected', h.f.solution.id, true);
  assert.strictEqual(source.solutions[0].issues.open, 1);
  assert.strictEqual(source.solutions[0].issues.closed, 1);
  assert.strictEqual(source.solutions[0].deployments[0].operationKind, 'not recorded');
});
function explicitInspection(h) {
  const pageId = 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff';
  return {
    solutionId: h.f.solution.id, targetUrl: h.store.webUrl, observedAt: new Date().toISOString(),
    registryEtag: h.stored.etag, draftEtag: h.stored.draftEtag, captureEtag: '',
    siteId: '00000000-1111-2222-3333-444444444444', webId: '11111111-2222-3333-4444-666666666666',
    pages: [Object.assign({}, h.f.target.pages[0], { nativeId: pageId })],
    pageObservations: clone(h.f.evidence.pages), livePages: clone(h.f.evidence.livePages), groupMappings: { readers: 101 },
    claims: h.f.evidence.claims.map(claim => Object.assign({}, claim, claim.kind === 'page' ? { nativeId: pageId } : {})),
    claimsComplete: true, security: clone(h.f.evidence.security), dependencies: clone(h.f.evidence.dependencies),
    nativeStateChanged: false, errors: [], exclusions: ['Current registry scope only.']
  };
}
test('reader consumes explicit native evidence only for live requests, making conformity reachable without hardcoded passes', async () => {
  const h = readerFixture(); h.f.solution.prerequisites = [];
  let inspections = 0;
  h.store.inspectCurrentWebSolution = async () => { inspections++; return explicitInspection(h); };
  await h.reader.load('selected', h.f.solution.id, false);
  assert.strictEqual(inspections, 0);
  const source = await h.reader.load('selected', h.f.solution.id, true);
  const item = source.solutions[0];
  const result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence,
    { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(inspections, 1);
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'conforming');
  assert.strictEqual(item.targets[0].siteId, '00000000-1111-2222-3333-444444444444');
  assert.strictEqual(item.targets[0].pages[0].nativeId, 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff');
  assert.strictEqual(finding(result, 'security.groups', 'page').outcome, 'conforming');
});
test('explicit evidence with native drift or mismatched saved revisions cannot certify the adapter report', async () => {
  const h = readerFixture();
  h.store.inspectCurrentWebSolution = async () => Object.assign(explicitInspection(h), { nativeStateChanged: true });
  let source = await h.reader.load('selected', h.f.solution.id, true);
  let item = source.solutions[0];
  let result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence,
    { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'not verified');
  assert.strictEqual(result.targets[0].evidenceState, 'stale');
  h.store.inspectCurrentWebSolution = async () => Object.assign(explicitInspection(h), { draftEtag: '"changed"' });
  source = await h.reader.load('selected', h.f.solution.id, true);
  item = source.solutions[0];
  result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence,
    { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(result.status, 'Managed');
  assert.strictEqual(result.outcome, 'not verified');
  assert(item.evidence[0].errors.some(value => value.includes('mapping/draft revisions')));
});

function nativeInspectionFixture() {
  const h = readerFixture();
  const definition = h.stored.definition;
  definition.id = '1'.repeat(32); definition.releaseId = '2'.repeat(32); definition.prerequisites = [];
  definition.resources[0].id = '3'.repeat(32); definition.pages[0].id = '4'.repeat(32);
  h.stored.bindings[0].resourceId = definition.resources[0].id;
  const pagesListId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
  const nativePagePath = "/web/lists(guid'" + pagesListId + "')/items(7)";
  const roles = [
    { Id: 901, Name: 'Full Control', RoleTypeKind: 5, BasePermissions: { Low: '4294967295', High: '2147483647' } },
    { Id: 902, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '138612833', High: '432' } }
  ];
  const state = { writes: 0, reads: [], drift: false, administrator: true, foreign: false, uniqueChildren: [], nativeCanvas: '' };
  const prototype = load('SharePointStore').SharePointStore.prototype;
  const native = Object.create(prototype);
  native.webUrl = h.store.webUrl;
  native.security = { review: () => { throw new Error('Analyze must not disturb the active security review'); } };
  native.load = async () => clone(h.stored);
  native.inventory = async () => {
    const resources = clone(h.f.evidence.resources);
    if (state.drift) { resources[0].title += ' changed'; }
    return resources;
  };
  native.registryPath = () => '/registry';
  native.existingClaim = async () => ({ solutionId: definition.id, resourceId: definition.resources[0].id, listId: nativeId });
  native.pageClaim = async () => ({ solutionId: definition.id, pageId: definition.pages[0].id, url: h.f.target.pages[0].url });
  native.lists = async () => [{ Id: pagesListId, BaseTemplate: 119, RootFolder: { ServerRelativeUrl: '/sites/research/SitePages' } }];
  native.readPageItem = async () => ({
    Id: 7, FileRef: h.f.target.pages[0].url, Title: definition.pages[0].title, CanvasContent1: state.nativeCanvas, LayoutWebpartsContent: '',
    ClientSideApplicationId: 'b6917cb1-93a0-4b97-a84d-7cf49975d4ec', ContentTypeId: '0x0101009D1CB255DA76424F860D91F20E6C4118'
  });
  native.request = async (url, method) => {
    state.reads.push(url);
    if (method) { state.writes++; throw new Error('Unexpected native write ' + method); }
    if (url === '/web?$select=Id,Url') { return { Id: '11111111-2222-3333-4444-666666666666', Url: native.webUrl }; }
    if (url === '/site?$select=Id') { return { Id: '00000000-1111-2222-3333-444444444444' }; }
    if (url === '/web/currentuser') { return { Id: 1, Title: 'Retained operator', PrincipalType: 1 }; }
    if (url.includes('/effectiveBasePermissions')) { return { Low: '4294967295', High: '2147483647' }; }
    if (url.includes('/siteusers/getbyid(')) { return { Id: 1, PrincipalType: 1, IsSiteAdmin: state.administrator }; }
    if (url.includes('?$select=UniqueId,ETag,ServerRelativeUrl')) {
      return { UniqueId: 'bbbbbbbb-cccc-dddd-eeee-ffffffffffff', ETag: '"page-1"', ServerRelativeUrl: h.f.target.pages[0].url };
    }
    if (url.includes('?$select=Id,ReadSecurity,WriteSecurity')) { return { Id: nativeId, ReadSecurity: 1, WriteSecurity: 1 }; }
    if (url.includes('?$select=HasUniqueRoleAssignments')) { return { HasUniqueRoleAssignments: true }; }
    if (url.startsWith(resourcePath + '?$select=Id,Title,Description')) {
      return { Id: nativeId, Title: 'RSH Requests', Description: '', BaseTemplate: 100,
        RootFolder: { ServerRelativeUrl: '/sites/research/Lists/RSHRequests' } };
    }
    throw new Error('Unexpected read: ' + url);
  };
  native.collection = async url => {
    state.reads.push(url);
    if (url.startsWith('/registry')) {
      const rows = [{ Id: 7, SolutionId: definition.id, Bindings: JSON.stringify(h.stored.bindings) }];
      if (state.foreign) { rows.push({ Id: 8, SolutionId: '5'.repeat(32), Bindings: JSON.stringify(h.stored.bindings) }); }
      return rows;
    }
    if (url.startsWith('/web/sitegroups?')) {
      return [{ Id: 101, Title: 'RSH Readers', PrincipalType: 8,
        Description: '[SPS-SIM-SECURITY:1:' + definition.id + ':readers]' }];
    }
    if (url === '/web/roledefinitions') { return clone(roles); }
    if (url.includes('/roleassignments?')) {
      return [
        { PrincipalId: 101, Member: { Id: 101, Title: 'RSH Readers', PrincipalType: 8 }, RoleDefinitionBindings: { results: [roles[1]] } },
        { PrincipalId: 1, Member: { Id: 1, Title: 'Retained operator', PrincipalType: 1 }, RoleDefinitionBindings: { results: [roles[0]] } }
      ];
    }
    if (url.includes('/items?$select=Id,HasUniqueRoleAssignments')) {
      return state.uniqueChildren.map(Id => ({ Id, HasUniqueRoleAssignments: true }));
    }
    if (url.startsWith("/web/lists(guid'" + pagesListId + "')/items?$select=Id,FileRef")) {
      return [{ Id: 7, FileRef: h.f.target.pages[0].url }];
    }
    throw new Error('Unexpected collection: ' + url);
  };
  for (const name of ['claim', 'save', 'writeFile', 'mergeRow', 'initialize', 'apply']) {
    native[name] = () => { state.writes++; throw new Error('Unexpected write helper: ' + name); };
  }
  h.store.inspectCurrentWebSolution = (stored, inventory) => native.inspectCurrentWebSolution(stored, inventory);
  return { h, native, state, nativePagePath };
}
test('native read-only inspection verifies real current identities, claims, page item paths, ACL principal kinds and administrators', async () => {
  const { h, state, nativePagePath } = nativeInspectionFixture();
  const source = await h.reader.load('selected', h.stored.definition.id, true);
  const item = source.solutions[0];
  const evidence = item.evidence[0];
  const result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence, { now: evidence.observedAt, maxAgeMs: 900000 });
  assert.strictEqual(result.status, 'Managed', JSON.stringify(result.targets[0].findings.filter(value => value.outcome !== 'conforming')));
  assert.strictEqual(item.targets[0].pages[0].securityPath, nativePagePath);
  assert.strictEqual(evidence.security.principalKinds['101'], 'group');
  assert.strictEqual(evidence.security.principalKinds['1'], 'administrator');
  assert.strictEqual(state.writes, 0);
});
test('native inspection detects drift and foreign registrations and does not excuse non-admin direct grants', async () => {
  const fixture = nativeInspectionFixture();
  const { h, state } = fixture;
  state.drift = true;
  let source = await h.reader.load('selected', h.stored.definition.id, true);
  assert.strictEqual(source.solutions[0].evidence[0].nativeStateChanged, true);
  state.drift = false; state.foreign = true;
  source = await h.reader.load('selected', h.stored.definition.id, true);
  let item = source.solutions[0];
  let result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence, { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(result, 'registration.exclusive', 'resource').outcome, 'nonconforming');
  state.foreign = false; state.administrator = false;
  source = await h.reader.load('selected', h.stored.definition.id, true);
  item = source.solutions[0];
  result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence, { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(result, 'security.groups', 'resource').outcome, 'nonconforming');
  assert.strictEqual(state.writes, 0);
});
test('native inspection retains explicit unknown for unique child exceptions and custom control code', async () => {
  const { h, state } = nativeInspectionFixture();
  state.uniqueChildren = [19];
  let source = await h.reader.load('selected', h.stored.definition.id, true);
  let item = source.solutions[0];
  let result = analysisApi.analyzeSolution(item.definition, item.targets, item.evidence, { now: item.evidence[0].observedAt, maxAgeMs: 900000 });
  assert.strictEqual(finding(result, 'security.groups', 'resource').outcome, 'not verified');
  state.uniqueChildren = [];
  state.nativeCanvas = JSON.stringify([{ id: componentId, properties: {} }]);
  // The actual catalog read fails in this fixture too; neither missing catalog evidence nor arbitrary code is a pass.
  source = await h.reader.load('selected', h.stored.definition.id, true);
  item = source.solutions[0];
  assert(item.evidence[0].dependencies.some(value => value.kind === 'page' && value.unsupported.some(text => text.includes('Control-specific'))));
  assert.strictEqual(item.evidence[0].dependencies.find(value => value.kind === 'page').outcome, 'not verified');
  assert.strictEqual(state.writes, 0);
});

test('registered target discovery never opens destinations and unselected targets make no native reads', async () => {
  const h = readerFixture();
  h.store.storageWebUrl = 'https://farm.example/sites/central';
  h.store.deploymentTargets = async () => ['one', 'two'].map(id => ({
    id, solutionId: h.f.solution.id, label: id, environment: 'Test',
    storage: { url: h.store.storageWebUrl }, destination: { url: 'https://farm.example/sites/' + id, siteId: 'site', webId: id }, registry: 'registry'
  }));
  h.store.forInventoryTarget = async () => { throw new Error('Unselected destination opened'); };
  const options = await h.reader.discover('selected', h.f.solution.id);
  assert.strictEqual(options.length, 2);
  assert.deepStrictEqual(h.calls, ['listSolutions']);
  const source = await h.reader.load('selected', h.f.solution.id, true, []);
  assert.strictEqual(source.registryUrl, h.store.storageWebUrl);
  assert(!h.calls.includes('inventory'));
  assert(!h.calls.some(value => value.startsWith('browsePages:')));
  assert.strictEqual(source.solutions[0].evidence.length, 0);
  assert(source.solutions[0].targets.every(target => !target.active));
});
test('selected destination failures remain incomplete and never fall back to current-web reads', async () => {
  const h = readerFixture();
  h.store.deploymentTargets = async () => [{ id: 'one', solutionId: h.f.solution.id, label: 'One',
    environment: 'Test', storage: {}, destination: { url: 'https://farm.example/sites/one', siteId: 'site', webId: 'one' }, registry: 'registry' }];
  const opened = [];
  h.store.forInventoryTarget = async target => { opened.push(target.id); throw new Error('Access denied'); };
  const source = await h.reader.load('selected', h.f.solution.id, true, [{ solutionId: h.f.solution.id, targetId: 'one' }]);
  assert.deepStrictEqual(opened, ['one']);
  assert.strictEqual(source.complete, false);
  assert(source.solutions[0].errors.some(value => value.includes('Access denied')));
  assert(!h.calls.includes('inventory'));
  assert.strictEqual(source.solutions[0].targets[0].id, 'one');
});
test('only an explicitly selected registered target supplies live evidence with independent central registry identity', async () => {
  const h = readerFixture();
  const context = { id: 'one', solutionId: h.f.solution.id, label: 'One', environment: 'Test',
    storage: {}, destination: { url: 'https://farm.example/sites/one', siteId: 'site', webId: 'one' }, registry: 'registry' };
  h.store.storageWebUrl = 'https://farm.example/sites/central';
  h.store.deploymentTargets = async () => [context];
  const calls = [];
  h.store.forInventoryTarget = async target => {
    calls.push(target.id);
    return Object.assign({}, h.store, {
      webUrl: context.destination.url,
      load: async () => Object.assign(clone(h.stored), { targetContext: context, targetEtag: 'target-revision' }),
      inventory: async () => { calls.push('destination inventory'); return []; },
      browsePages: async () => ({ entries: [] })
    });
  };
  const source = await h.reader.load('selected', h.f.solution.id, true, [{ solutionId: h.f.solution.id, targetId: 'one' }]);
  assert.deepStrictEqual(calls, ['one', 'destination inventory']);
  assert(!h.calls.includes('inventory'));
  assert.strictEqual(source.registryUrl, h.store.storageWebUrl);
  assert.strictEqual(source.solutions[0].evidence[0].targetId, 'one');
  assert.strictEqual(source.solutions[0].targets[0].mappingRevision, 'target-revision');
});
test('control versions retain per-page captured baselines and alert severities, never borrowing live snapshots', () => {
  const f = fixture();
  const saved = f.solution.pages[0];
  saved.componentIds = [componentId];
  saved.snapshot = { issues: [], assets: [], resources: [], controls: [
    { id: componentId, title: 'Source Control', version: '2.0.0', instanceIds: ['one'] }
  ] };
  f.evidence.livePages[0].snapshot = { controls: [{ id: componentId, title: 'Live', version: '0.1.0', instanceIds: [] }] };
  f.evidence.controlCatalog = [{ id: componentId, title: 'Installed', version: '1.0.0' }];
  f.key();
  let version = f.analyze().targets[0].findings.find(value => value.ruleId === 'controls.version.0');
  assert.strictEqual(version.severity, 'blocker');
  assert(version.observed.includes('required: 2.0.0'));
  f.evidence.controlCatalog[0].version = '3.0.0';
  version = f.analyze().targets[0].findings.find(value => value.ruleId === 'controls.version.0');
  assert.strictEqual(version.severity, 'warning');
  saved.snapshot.controls[0].version = '';
  f.key();
  assert.strictEqual(f.analyze().targets[0].findings.find(value => value.ruleId === 'controls.version.0').outcome, 'not verified');
});
test('Analyze checks the solution assets folder, immutable paths and binary assets independently', () => {
  const f = fixture(), portability = load('pagePortability');
  const asset = { id: 'logo', name: 'logo.png', category: 'Page Asset', sha256: 'a'.repeat(64) };
  f.solution.documents = [asset];
  const folder = portability.solutionAssetFolder(f.solution, f.target.url);
  const url = portability.pageAssetTarget(f.solution, asset, f.target.url);
  f.evidence.assetFolder = { url: folder, state: 'verified', reason: 'Verified solution ownership' };
  f.evidence.assetObservations = [{ documentId: asset.id, url, state: 'verified', reason: 'Verified SHA256' }];
  f.evidence.assetReferences = [{ documentId: asset.id, references: [], complete: true, errors: [] }];
  f.key();
  let findings = f.analyze().targets[0].findings.filter(value => value.ruleId.indexOf('assets.') === 0);
  assert(findings.length >= 4); assert(findings.every(value => value.outcome === 'conforming'));
  f.evidence.assetFolder.state = 'conflict';
  f.evidence.assetObservations[0].state = 'conflict';
  f.evidence.assetObservations[0].url = '/sites/research/SiteAssets/WrongFolder/logo.png';
  findings = f.analyze().targets[0].findings;
  for (const rule of ['assets.folder', 'assets.naming', 'assets.integrity']) {
    assert.strictEqual(findings.find(value => value.ruleId === rule).outcome, 'nonconforming');
  }
});
test('native asset inspection continues when security inspection is inaccessible and never writes', async () => {
  const { h, native, state } = nativeInspectionFixture();
  const security = load('SolutionSecurityStore').SolutionSecurityStore.prototype;
  const original = security.review;
  let checks = 0;
  native.validateAssets = async solution => {
    checks++;
    return { solution, folderObservation: { url: '/sites/research/SiteAssets/RSHAssets', state: 'verified', reason: 'Owned' },
      references: [{ documentId: 'logo', references: [], complete: true, errors: [] }],
      assets: [{ document: { id: 'logo' }, url: '/sites/research/SiteAssets/RSHAssets/logo.png',
        state: 'verified', reason: 'Verified SHA256' }] };
  };
  let observed;
  security.review = async () => { throw new Error('Security actor inaccessible'); };
  try { observed = await native.inspectCurrentWebSolution(h.stored, await native.inventory()); }
  finally { security.review = original; }
  assert.strictEqual(checks, 2);
  assert(observed.errors.some(value => value.includes('Security evidence Not Verified: Security actor inaccessible')));
  assert.strictEqual(observed.assetFolder.state, 'verified');
  assert.strictEqual(observed.assetObservations[0].documentId, 'logo');
  assert.strictEqual(state.writes, 0);
});
test('asset bytes and immutable source references remain independently verified and destination-associated', () => {
  const f = fixture();
  f.solution.documents = [{ id: 'style', name: 'theme.css', category: 'Page Asset', sourceUrl: '/sites/source/theme.css', sha256: 'abc' }];
  f.evidence.assetObservations = [{ documentId: 'style', url: '/sites/research/SiteAssets/ABCAssets/theme.css',
    state: 'not verified', reason: 'Target file missing or inaccessible' }];
  f.evidence.assetReferences = [{ documentId: 'style', complete: true, errors: [], references: ['https://farm.example/sites/source/logo.png'] }];
  f.key();
  const report = inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock);
  const findings = report.analyses[0].targets[0].findings;
  assert.strictEqual(findings.find(value => value.ruleId === 'assets.integrity').outcome, 'not verified');
  assert.strictEqual(findings.find(value => value.ruleId === 'assets.references').outcome, 'nonconforming');
  assert(report.rows.some(row => row.section === 'Observed Asset' && row.logicalId === 'style' && row.alert === 'blocker'));
  assert(inventoryApi.inventoryCsv(report).includes('Asset contents are not automatically rewritten'));
});
test('portability inspects live property paths separately and decorates affected page and punch-list rows', () => {
  const f = fixture();
  f.evidence.livePages[0].canvas =
    JSON.stringify([{ id: componentId, instanceId: 'live-instance', properties: {
      imageUrl: 'https://farm.example/sites/source/SiteAssets/logo.png',
      nested: { destination: '/sites/source/Lists/Requests' }, formula: '${runtime}'
    } }]);
  const result = f.analyze();
  const entries = result.targets[0].findings.filter(value => value.ruleId.startsWith('portability.'));
  assert(entries.some(value => value.observed.includes('live.controls[live-instance].properties.imageUrl') && value.outcome === 'nonconforming'));
  assert(entries.some(value => value.observed.includes('properties.nested.destination') && value.outcome === 'nonconforming'));
  assert(entries.some(value => value.observed.includes('properties.formula') && value.outcome === 'not verified'));
  assert.strictEqual(f.solution.pages[0].canvas, '');
  const report = inventoryApi.buildInventoryReport(f.registry(), f.solution.id, clock);
  assert(report.rows.some(row => row.section === 'Page' && row.alert === 'blocker' && row.status.includes('Alert:')));
  assert(report.rows.some(row => row.section === 'Analysis punch list' && row.alert === 'blocker'));
  assert(inventoryApi.inventoryCsv(report).includes('live.controls[live-instance].properties.imageUrl'));
});

async function run() {
  for (const entry of tests) {
    await entry.execute();
    console.log('PASS ' + entry.name);
  }
  console.log(tests.length + ' focused inventory/analysis tests passed.');
}
if (require.main === module) { run().catch(error => { console.error(error); process.exitCode = 1; }); }
module.exports = { run };

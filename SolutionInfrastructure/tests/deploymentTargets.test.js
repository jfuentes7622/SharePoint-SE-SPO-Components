'use strict';
module.exports = function ({ test, assert, load, solution, managerHarness, uiStrings, buttonByLabel, htmlOf }) {
  const model = load('deploymentTargets');
  const Store = load('SharePointStore').SharePointStore;
  const central = 'https://farm.example/sites/it';
  const aUrl = 'https://farm.example/sites/division-a';
  const bUrl = 'https://farm.example/sites/division-b';
  const siteId = '11111111-1111-1111-1111-111111111111';
  const centralWebId = '22222222-2222-2222-2222-222222222222';
  const aWebId = '33333333-3333-3333-3333-333333333333';
  const bWebId = '44444444-4444-4444-4444-444444444444';
  const listId = '55555555-5555-5555-5555-555555555555';
  function context(id, url, webId, environment = 'Test') {
    return { id: id.repeat(32), solutionId: solution().id, label: url, environment,
      storage: { url: central, siteId, webId: centralWebId }, destination: { url, siteId, webId },
      registry: 'SIM/SIMDefinitions' };
  }
  function target(ctx) {
    return { context: ctx, bindings: [], captures: [], runId: '', lastApplied: '', groupMappings: {}, pagePaths: {} };
  }
  function fixture() {
    const definition = solution();
    const a = context('a', aUrl, aWebId, 'Dev'), b = context('b', bUrl, bWebId, 'Production');
    a.solutionId = b.solutionId = definition.id;
    let registry = { formatVersion: 1, solutionId: definition.id, storage: a.storage, registry: a.registry,
      targets: [target(a), target(b)] };
    let etag = 1;
    const rows = { RunId: 'run-a', SolutionId: definition.id, __metadata: { etag: '"registry"' } };
    const writes = [];
    function store(ctx) {
      const s = new Store({}, central, 'SIM', 'SIMDefinitions', false, ctx.environment, ctx);
      s.libraryUrl = '/sites/it/SIMDefinitions';
      s.targetRegistry = async () => ({ value: JSON.parse(JSON.stringify(registry)), etag: '"' + etag + '"' });
      s.writeFile = async (url, value, expected, solutionId, kind) => {
        assert.strictEqual(kind, 'DeploymentTargets');
        assert.strictEqual(url, '/sites/it/SIMDefinitions/targets-' + definition.id + '.json');
        assert.strictEqual(expected, '"' + etag + '"');
        writes.push(JSON.parse(JSON.stringify(value)));
        registry = JSON.parse(JSON.stringify(value)); etag++;
        return '"' + etag + '"';
      };
      s.centralRequest = async () => rows;
      return s;
    }
    return { definition, a, b, sa: store(a), sb: store(b), rows, writes, registry: () => registry };
  }
  function sharedFixture() {
    const h = fixture();
    const s = new Store({}, central, 'SIM', 'SIMDefinitions', false);
    s.libraryUrl = '/sites/it/SIMDefinitions';
    const storage = h.a.storage;
    let catalog = { formatVersion: 1, storage, registry: h.a.registry, targets: [] };
    let etag = '';
    const writes = [];
    s.centralPreflight = async () => {};
    s.identity = async url => url === central ? storage : { url, siteId, webId: url === aUrl ? aWebId : bWebId };
    s.sharedTargetCatalog = async () => ({ value: JSON.parse(JSON.stringify(catalog)), etag });
    s.verifySharedDestination = async target => {
      assert.deepStrictEqual(target.destination, await s.identity(target.destination.url));
    };
    s.writeFile = async (url, value, expected, solutionId, kind) => {
      assert.strictEqual(url, s.libraryUrl + '/shared-deployment-targets.json');
      assert.strictEqual(expected, etag); assert.strictEqual(solutionId, '');
      assert.strictEqual(kind, 'SharedDeploymentTargets');
      catalog = JSON.parse(JSON.stringify(value)); etag = '"saved"'; writes.push(catalog);
      return etag;
    };
    return { h, s, writes, catalog: () => catalog, drift: () => { etag = '"changed"'; } };
  }
  test('per-solution defaults are optional and must reference a registered target', () => {
    const h = fixture(), registry = h.registry();
    const validate = value => model.validateTargetRegistry(value, h.definition.id, h.a.storage, h.a.registry);
    validate(registry);
    validate({ ...registry, defaultTargetId: h.b.id });
    for (const defaultTargetId of ['', null, 3, 'f'.repeat(32)]) {
      assert.throws(() => validate({ ...registry, defaultTargetId }), /default deployment target/);
    }
    assert.strictEqual(registry.defaultTargetId, undefined);
  });
  function defaultFixture() {
    const h = fixture(), s = h.sa;
    h.rows.RunId = '';
    s.centralPreflight = async () => {};
    s.mergeRow = async (rowId, etag, values) => {
      assert.strictEqual(rowId, 7); assert.strictEqual(etag, h.rows.__metadata.etag);
      Object.assign(h.rows, values);
      h.rows.__metadata = { etag: etag + '-next' };
    };
    const stored = { definition: h.definition, rowId: 7, etag: h.rows.__metadata.etag };
    return { ...h, s, stored };
  }
  test('setting a default coordinates the central row and preserves active destination and destination-local state', async () => {
    const h = defaultFixture();
    h.registry().targets[0].bindings = [{ resourceId: 'requests', listId, url: 'Lists/Requests', fields: {}, views: {} }];
    const before = JSON.parse(JSON.stringify(h.registry().targets));
    await h.s.setDefaultDeploymentTarget(h.stored, h.a.id, '"1"');
    assert.strictEqual(h.registry().defaultTargetId, h.a.id);
    assert.deepStrictEqual(h.registry().targets, before);
    assert.strictEqual(h.s.targetContext.id, h.a.id);
    assert.strictEqual(h.rows.RunId, '');
    assert.deepStrictEqual(JSON.parse(JSON.stringify(await h.s.deploymentTargetSettings(h.definition.id))),
      { defaultTargetId: h.a.id, etag: '"2"' });
  });
  test('default selection rejects missing targets, stale registries and active or retained operations without writes', async () => {
    for (const scenario of ['missing', 'etag', 'row', 'lock', 'target-lock', 'retained']) {
      const h = defaultFixture();
      if (scenario === 'row') { h.rows.__metadata.etag = '"changed"'; }
      if (scenario === 'lock') { h.rows.RunId = 'running'; }
      if (scenario === 'target-lock') { h.registry().targets[1].runId = 'interrupted'; }
      if (scenario === 'retained') { h.registry().targets[1].executionDraft = h.definition; }
      await assert.rejects(() => h.s.setDefaultDeploymentTarget(h.stored,
        scenario === 'missing' ? 'f'.repeat(32) : h.a.id, scenario === 'etag' ? '"stale"' : '"1"'));
      assert.strictEqual(h.writes.length, 0);
      assert.strictEqual(h.registry().defaultTargetId, undefined);
    }
  });
  test('default selection detects registry races and releases only its own coordination lock', async () => {
    for (const lost of [false, true]) {
      const h = defaultFixture(), read = h.s.targetRegistry;
      let reads = 0;
      h.s.targetRegistry = async id => {
        const record = await read(id);
        if (++reads === 2) {
          record.etag = '"concurrent"';
          if (lost) { h.rows.RunId = 'other-owner'; }
        }
        return record;
      };
      await assert.rejects(() => h.s.setDefaultDeploymentTarget(h.stored, h.a.id, '"1"'),
        lost ? /cleanup failed.*inspect lock/ : /changed while coordinating/);
      assert.strictEqual(h.writes.length, 0);
      assert.strictEqual(h.rows.RunId, lost ? 'other-owner' : '');
    }
  });
  test('opening a solution selects only its explicit default and leaves legacy registries unselected with notice', async () => {
    for (const defaultTargetId of [undefined, fixture().a.id, fixture().b.id]) {
      const h = fixture(), selections = [];
      const component = managerHarness(h.definition, {
        deploymentTargets: async () => [h.a, h.b],
        deploymentTargetSettings: async () => ({ defaultTargetId, etag: '"1"' })
      });
      component.props.onTargetSelection = async (...args) => { selections.push(args); };
      component.state.design = undefined;
      await component.setStored({ definition: h.definition, rowId: 7, bindings: [], captures: [] }, '');
      if (defaultTargetId === h.a.id) { assert.deepStrictEqual(selections, [[h.a, 7]]); }
      else {
        assert.deepStrictEqual(selections, []);
        assert.strictEqual(component.state.status, uiStrings.TargetDefaultMissing);
        assert(htmlOf(component.renderTargets()).includes(uiStrings.TargetDefaultMissing));
      }
    }
  });
  test('setting the default Dev workspace switches authoring context without deploying', async () => {
    const h = fixture(), calls = [];
    h.b.environment = 'Dev';
    let defaultTargetId = h.a.id;
    const stored = { definition: h.definition, rowId: 7, bindings: [], captures: [], targetContext: h.a };
    const component = managerHarness(h.definition, {
      targetContext: h.a, deploymentTargets: async () => [h.a, h.b],
      deploymentTargetSettings: async () => ({ defaultTargetId, etag: '"1"' }),
      setDefaultDeploymentTarget: async (...args) => { calls.push(args); defaultTargetId = h.b.id; },
      load: async () => stored, sharedDeploymentTargets: async () => [],
      forTarget: async context => { assert.strictEqual(context, h.b); return { targetContext: context }; }
    });
    await component.setStored(stored, '', false);
    component.state.targets = [h.b];
    await buttonByLabel(component.renderTargets(), uiStrings.TargetSetDefault).props.onClick();
    assert.deepStrictEqual(calls, [[stored, h.b.id, '"1"']]);
    assert.strictEqual(component.props.store.targetContext, h.a);
    assert.strictEqual(component.state.defaultTargetId, h.b.id);
    assert.strictEqual(component.state.targetStore.targetContext, h.b);
    assert(htmlOf(component.renderTargets()).includes(uiStrings.TargetDefaultBadge));
  });
  test('setting a non-Dev default is rejected before coordination or resource writes', async () => {
    const h = defaultFixture();
    await assert.rejects(() => h.s.setDefaultDeploymentTarget(h.stored, h.b.id, '"1"'), /must be a Dev/);
    assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.rows.RunId, '');
    assert.strictEqual(h.registry().defaultTargetId, undefined);
  });
  test('Compare names its current destination and scope and blocks unselected registered contexts before native reads', async () => {
    const h = fixture(); let comparisons = 0;
    const component = managerHarness(h.definition, { webUrl: central, environment: 'Test',
      compare: async () => { comparisons++; } });
    component.state.stored = { definition: h.definition, rowId: 7, currentRelease: 'release' };
    component.state.targets = [h.a, h.b];
    let rendered = component.renderCompare();
    assert.strictEqual(buttonByLabel(rendered, uiStrings.Compare).props.disabled, true);
    assert(htmlOf(rendered).includes(uiStrings.CompareCurrentDestination));
    assert(htmlOf(rendered).includes(uiStrings.CompareDestinationRequired));
    assert(htmlOf(rendered).includes(uiStrings.CompareScope));
    assert(component.applyRequirements().includes(uiStrings.CompareDestinationRequired));
    await buttonByLabel(rendered, uiStrings.Compare).props.onClick();
    assert.strictEqual(comparisons, 0);
    component.props.store.targetContext = h.b;
    component.state.stored.targetContext = h.b;
    rendered = component.renderCompare();
    assert.strictEqual(buttonByLabel(rendered, uiStrings.Compare).props.disabled, false);
    const markup = htmlOf(rendered);
    assert(markup.includes(h.b.label)); assert(markup.includes(h.b.destination.url)); assert(markup.includes(h.b.environment));
    component.state.stored.targetContext = h.a;
    assert.strictEqual(buttonByLabel(component.renderCompare(), uiStrings.Compare).props.disabled, true);
  });
  test('service compare refuses central storage fallback when a solution has registered destinations', async () => {
    const h = fixture(), s = new Store({}, central, 'SIM', 'SIMDefinitions', false);
    s.connectedToStorage = true;
    s.deploymentTargets = async () => [h.a, h.b];
    s.preflight = async () => { throw new Error('Native preflight must not run'); };
    await assert.rejects(() => s.compare({ definition: h.definition }, false), /not a fallback destination/);
  });
  test('current compare keeps version findings advisory and catalog failures explicitly Not Verified', async () => {
    for (const failed of [false, true]) {
      const h = fixture();
      const page = { id: 'page-one', title: 'Home', componentIds: [listId], canvas: '',
        sourceWeb: central, serverRelativeUrl: '/sites/it/SitePages/Home.aspx' };
      h.definition.pages = [page];
      const findings = ['missing', 'lower', 'higher', 'unverified'].map(status => ({
        id: listId, title: 'Control', pageId: page.id, pageTitle: page.title,
        requiredVersion: '1.0.0', targetVersion: '', status, message: status
      }));
      const plan = { solution: { ...h.definition, releaseId: 'published' }, target: central, fingerprint: 'infrastructure',
        operations: [{ key: 'create', label: 'Create list' }], issues: [], blockers: [], warnings: [] };
      const component = managerHarness(h.definition, { webUrl: central,
        compare: async () => plan, checkPageControlVersions: async definition => {
          assert.strictEqual(definition, plan.solution);
          if (failed) { throw new Error('Catalog denied'); }
          return findings;
        }
      });
      component.state.stored = { definition: h.definition, rowId: 7, currentRelease: 'published', bindings: [], captures: [] };
      await buttonByLabel(component.renderCompare(), uiStrings.Compare).props.onClick();
      assert.strictEqual(component.state.plan, plan);
      assert.strictEqual(component.state.plan.fingerprint, 'infrastructure');
      if (failed) {
        assert.strictEqual(component.state.compareControlVersionError, uiStrings.CompareControlVersionsUnavailable);
        assert.strictEqual(component.state.compareControlVersions[0].status, 'unverified');
      } else { assert.deepStrictEqual(component.state.compareControlVersions, findings); }
      component.state.confirmation = h.definition.name; component.state.acknowledged = true;
      assert.strictEqual(component.canApplyPlan(), true);
    }
  });
  test('naming remains locked until all registered targets confirm native containers are gone', async () => {
    const h = fixture(), calls = [], secondId = '66666666-6666-6666-6666-666666666666';
    h.rows.RunId = '';
    h.registry().targets[0].bindings = [{ resourceId: 'requests', listId, url: 'Lists/Requests', fields: {}, views: {} }];
    h.registry().targets[1].bindings = [{ resourceId: 'requests', listId: secondId, url: 'Lists/Requests', fields: {}, views: {} }];
    h.sa.identity = async url => url === aUrl ? h.a.destination : h.b.destination;
    let existing = bUrl, admin = true, denied = false;
    h.sa.transportRequest = async (url, path) => {
      calls.push({ url, path }); assert(!/\/fields|\/views/.test(path));
      if (denied && url === bUrl) { throw new Error('Target B denied'); }
      if (path.includes('/currentuser')) { return { IsSiteAdmin: admin }; }
      assert(path.includes("$filter=Id eq guid'"));
      return { results: url === existing ? [{ Id: url === aUrl ? listId : secondId }] : [] };
    };
    const stored = { definition: h.definition, rowId: 1 };
    assert.strictEqual(await h.sa.isNamingLocked(stored), true);
    assert(calls.some(call => call.url === bUrl));
    existing = '';
    assert.strictEqual(await h.sa.isNamingLocked(stored), false);
    admin = false;
    await assert.rejects(() => h.sa.isNamingLocked(stored), /site collection administrator/);
    admin = true; denied = true;
    await assert.rejects(() => h.sa.isNamingLocked(stored), /Target B denied/);
    h.rows.RunId = 'retained-operation';
    assert.strictEqual(await h.sa.isNamingLocked(stored), true);
    assert.strictEqual(h.writes.length, 0);
  });
  test('save and restore reject a naming change before acquiring a lease or writing definitions', async () => {
    const h = fixture(); let acquired = 0;
    const stored = { definition: h.definition, rowId: 1, captures: [] };
    const changed = { ...h.definition, naming: 'suffix' };
    h.sa.isNamingLocked = async () => true;
    h.sa.acquire = async () => { acquired++; };
    await assert.rejects(() => h.sa.save(changed, stored), /Solution naming cannot change/);
    await assert.rejects(() => h.sa.restore(stored, changed), /Solution naming cannot change/);
    assert.strictEqual(acquired, 0); assert.strictEqual(h.writes.length, 0);
  });
  test('naming verification bounds native identity queries and rejects replaced destination identities', async () => {
    const h = fixture(); h.rows.RunId = '';
    h.registry().targets[0].bindings = Array.from({ length: 45 }, (_, index) => ({
      resourceId: 'resource' + index, listId: 'aaaaaaaa-bbbb-cccc-dddd-' + String(index).padStart(12, '0'),
      url: 'Lists/Resource' + index, fields: {}, views: {}
    }));
    h.registry().targets[1].bindings = [];
    h.sa.identity = async () => h.a.destination;
    let queries = 0;
    h.sa.transportRequest = async (url, path) => {
      if (path.includes('/currentuser')) { return { IsSiteAdmin: true }; }
      queries++; assert(encodeURI(path).length < 2048);
      return { results: [] };
    };
    const stored = { definition: h.definition, rowId: 1 };
    assert.strictEqual(await h.sa.isNamingLocked(stored), false); assert.strictEqual(queries, 3);
    h.sa.identity = async () => h.b.destination;
    await assert.rejects(() => h.sa.isNamingLocked(stored), /identity changed/);
    assert.strictEqual(queries, 3);
  });
  test('shared catalog requires explicit reviewed confirmation, strips solution state by construction and preserves native uniqueness', async () => {
    const f = sharedFixture();
    const review = await f.s.reviewSharedDeploymentTarget('Division A', aUrl, 'Test');
    assert.strictEqual(f.writes.length, 0);
    await assert.rejects(() => f.s.addSharedDeploymentTarget(review, false), /Confirm the reviewed/);
    await assert.rejects(() => f.s.addSharedDeploymentTarget({ ...review, target: { ...review.target, environment: 'Production' } },
      true), /Confirm the reviewed/);
    await f.s.addSharedDeploymentTarget(review, true);
    assert.deepStrictEqual(Object.keys(f.catalog().targets[0]).sort(), ['destination', 'environment', 'id', 'label']);
    assert.strictEqual(f.h.writes.length, 0);
    await assert.rejects(() => f.s.reviewSharedDeploymentTarget('Renamed', aUrl, 'Production'), /Duplicate shared/);
    await assert.rejects(() => f.s.reviewSharedDeploymentTarget('Alias', bUrl, ''), /explicit environment/);
    await assert.rejects(() => f.s.addSharedDeploymentTarget(review, true), /Confirm the reviewed/);
  });
  test('shared catalog rejects concurrent changes, denied permissions, identity drift and incompatible records without writes', async () => {
    const f = sharedFixture();
    const review = await f.s.reviewSharedDeploymentTarget('Division A', aUrl, 'Test');
    f.drift();
    await assert.rejects(() => f.s.addSharedDeploymentTarget(review, true), /changed after review/);
    assert.strictEqual(f.writes.length, 0);
    const g = sharedFixture();
    const approved = await g.s.reviewSharedDeploymentTarget('Division A', aUrl, 'Test');
    g.s.verifySharedDestination = async () => { throw new Error('native identity changed'); };
    await assert.rejects(() => g.s.addSharedDeploymentTarget(approved, true), /native identity changed/);
    g.s.centralPreflight = async () => { throw new Error('permission denied'); };
    await assert.rejects(() => g.s.reviewSharedDeploymentTarget('Division B', bUrl, 'Test'), /permission denied/);
    assert.strictEqual(g.writes.length, 0);
    const value = { ...f.catalog(), targets: [review.target] };
    model.validateSharedTargetCatalog(value, value.storage, value.registry);
    for (const mutated of [
      { ...value, solutionId: 'private' },
      { ...value, targets: [{ ...review.target, bindings: [] }] },
      { ...value, targets: [{ ...review.target, destination: { ...review.target.destination, security: [] } }] },
      { ...value, targets: [{ ...review.target, environment: '' }] },
      { ...value, targets: [review.target, { ...review.target, id: 'f'.repeat(32), environment: 'Production' }] },
      { ...value, targets: Array(51).fill(review.target) }
    ]) { assert.throws(() => model.validateSharedTargetCatalog(mutated, value.storage, value.registry)); }
  });
  test('shared catalog read checks native storage and stable ETags and never writes an absent catalog', async () => {
    const h = fixture(); const s = new Store({}, central, 'SIM', 'SIMDefinitions', false);
    s.libraryUrl = '/sites/it/SIMDefinitions'; s.identity = async () => h.a.storage;
    let exists = false; let etag = '"one"'; let writes = 0;
    s.centralCollection = async () => exists ? [{ Name: 'shared-deployment-targets.json', ETag: '"one"' }] : [];
    const value = { formatVersion: 1, storage: h.a.storage, registry: h.a.registry, targets: [] };
    s.centralRequest = async path => path.endsWith('/$value') ? value : { ETag: etag };
    s.writeFile = async () => { writes++; };
    assert.deepStrictEqual(await s.sharedDeploymentTargets(), []);
    exists = true; assert.deepStrictEqual(await s.sharedDeploymentTargets(), []);
    etag = '"two"';
    await assert.rejects(() => s.sharedDeploymentTargets(), /changed while reading/);
    etag = '"one"'; value.storage = { ...h.a.storage, webId: bWebId };
    await assert.rejects(() => s.sharedDeploymentTargets(), /identity or format/);
    s.centralCollection = async () => { throw new Error('REST unavailable'); };
    await assert.rejects(() => s.sharedDeploymentTargets(), /REST unavailable/);
    assert.strictEqual(writes, 0);
  });
  test('explicit registered-target import reviews only public identity and shared enable retains existing solution review safety', async () => {
    const f = sharedFixture(); const existing = { ...f.h.a, bindings: [{ private: true }], captures: [{}] };
    f.s.deploymentTargets = async () => [existing];
    const review = await f.s.importSharedDeploymentTarget(f.h.definition.id, existing.id);
    assert.deepStrictEqual(Object.keys(review.target).sort(), ['destination', 'environment', 'id', 'label']);
    assert.strictEqual(f.writes.length, 0);
    await f.s.addSharedDeploymentTarget(review, true);
    const stored = { definition: f.h.definition, rowId: 7 };
    let args;
    f.s.reviewDeploymentTarget = async (...values) => {
      args = values; return { context: { ...existing, environment: review.target.environment } };
    };
    await f.s.reviewSharedTargetForSolution(stored, review.target.id);
    assert.deepStrictEqual(args, [stored, existing.label, aUrl, existing.environment]);
    f.s.reviewDeploymentTarget = async () => { throw new Error('First register the existing central web'); };
    await assert.rejects(() => f.s.reviewSharedTargetForSolution(stored, review.target.id), /First register/);
    assert.strictEqual(f.h.writes.length, 0);
  });
  test('shared catalog checks existing destination coordination and legacy environment without reclassification or mutation', async () => {
    const h = fixture(); let environment = 'Production'; let coordination = true; let writes = 0;
    const s = new Store({ get: async url => {
      let d;
      if (url.includes('/site?')) { d = { Id: siteId }; }
      else if (url.includes('/web?')) { d = { Id: aWebId, Url: aUrl }; }
      else if (url.includes('effectiveBasePermissions')) { d = { Low: '4294967295', High: '2147483647' }; }
      else if (url.includes('/web/lists?')) { d = { results: coordination
        ? [{ Title: 'SPSManagerCoordination', BaseTemplate: 100, Description: '[SPS-SIM:coordination:1]' }]
        : [{ Title: 'SIMDefinitions', BaseTemplate: 101, Description: '[SPS-SIM:1:SIM]',
          RootFolder: { ServerRelativeUrl: '/sites/division-a/SIMDefinitions' } }] }; }
      else if (url.includes('/items?')) { d = { results: [{ Id: 1, __metadata: { etag: '"one"' },
        Payload: JSON.stringify({ identity: h.a.destination, environment }) }] }; }
      else if (url.includes('/files?')) { d = { results: [{ Name: 'manager-environment.json' }] }; }
      else if (url.includes('/$value')) { d = { formatVersion: 1, target: aUrl, environment }; }
      else { throw new Error('Unexpected shared verification read: ' + url); }
      return { ok: true, text: async () => JSON.stringify({ d }) };
    }, post: async () => { writes++; throw new Error('Unexpected write'); } }, central, 'SIM', 'SIMDefinitions', false);
    const target = { id: h.a.id, label: 'A', environment: 'Dev', destination: h.a.destination };
    await assert.rejects(() => s.verifySharedDestination(target), /environment conflicts/);
    environment = 'Dev'; await s.verifySharedDestination(target);
    coordination = false; environment = 'Production';
    await assert.rejects(() => s.verifySharedDestination(target), /cannot be reclassified/);
    environment = 'Dev'; await s.verifySharedDestination(target);
    assert.strictEqual(writes, 0);
  });
  test('global settings is independent of selected solutions and contains catalog controls only', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const h = fixture(); let registered = 0;
    const store = { storageWebUrl: central, sharedDeploymentTargets: async () => [],
      deploymentTargets: async () => { throw new Error('Global settings must not load solution assignments'); },
      registerDeploymentTarget: async () => { registered++; } };
    const dialog = new Dialog({ store, onClose: () => {} });
    dialog.setState = update => { dialog.state = { ...dialog.state, ...update }; };
    dialog.mounted = true; await dialog.reload();
    assert.strictEqual(dialog.state.environment, '');
    assert.strictEqual(dialog.state.loaded, true);
    assert.strictEqual(dialog.render().props.title, uiStrings.GlobalSettingsTitle);
    dialog.props = { ...dialog.props, stored: { definition: h.definition, rowId: 7, targetContext: h.a } };
    await dialog.reload();
    const html = require('react-dom/server').renderToStaticMarkup(require('react').createElement('div', {}, dialog.render().props.children));
    assert(!html.includes(uiStrings.GlobalReviewEnable));
    assert(!html.includes(uiStrings.OpenSettings));
    assert(!html.includes(uiStrings.GlobalChooseTarget));
    assert(html.includes(uiStrings.TargetManageAdd));
    assert(html.includes(uiStrings.GlobalSharedTargets));
    assert(!html.includes(uiStrings.GlobalReviewAdd), 'Add form is not embedded in settings');
    assert.strictEqual(registered, 0);
  });
  test('catalog confirmation clears the form and review and cannot accidentally submit twice', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const h = fixture(); const calls = [];
    const dialog = new Dialog({ store: { storageWebUrl: central, sharedDeploymentTargets: async () => [],
      deploymentTargets: async () => [], addSharedDeploymentTarget: async (...args) => { calls.push(args); } },
      stored: { definition: h.definition, rowId: 7 }, onClose: () => {}, onTargetEnabled: async () => {} });
    dialog.setState = update => { dialog.state = { ...dialog.state, ...update }; };
    dialog.mounted = true;
    const review = { target: h.a };
    Object.assign(dialog.state, { editor: 'add', loaded: true, sharedReview: review, label: 'New Target', url: aUrl, environment: 'Dev' });
    const buttons = tree => {
      if (!tree || !tree.props) { return []; }
      let found = tree.type === 'button' ? [tree] : [];
      require('react').Children.forEach(tree.props.children, child => { found = found.concat(buttons(child)); });
      return found;
    };
    assert(!JSON.stringify(dialog.render()).includes(uiStrings.GlobalExactConfirmation));
    const confirm = buttons(dialog.render()).find(button => button.props['aria-label'] === uiStrings.GlobalConfirmAdd);
    assert.strictEqual(confirm.props.disabled, false);
    confirm.props.onClick();
    await new Promise(resolve => setImmediate(resolve));
    assert.deepStrictEqual(calls, [[review, true]]);
    assert.strictEqual(dialog.state.label, '');
    assert.strictEqual(dialog.state.url, '');
    assert.strictEqual(dialog.state.environment, '');
    assert.strictEqual(dialog.state.sharedReview, undefined);
    assert.strictEqual(dialog.state.editor, undefined);
    assert(!buttons(dialog.render()).some(button => button.props['aria-label'] === uiStrings.GlobalConfirmAdd));
    dialog.confirm();
    await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(calls.length, 1);
    assert.strictEqual(dialog.state.error, uiStrings.GlobalReviewRequired);
  });
  test('shared target child dialog review retains entered details and editing restores them without registration', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const h = fixture(); let registrations = 0, focuses = 0;
    const review = { target: h.a };
    const dialog = new Dialog({ store: { storageWebUrl: central, powerPlatformEnvironments: async () => ({ value: [], etag: '' }),
      reviewSharedDeploymentTarget: async (...args) => { assert.deepStrictEqual(args, ['A', aUrl, 'Dev']); return review; },
      addSharedDeploymentTarget: async () => { registrations++; } }, onClose: () => {} });
    dialog.setState = (update, callback) => { dialog.state = { ...dialog.state, ...update }; if (callback) callback(); };
    dialog.mounted = true;
    dialog.dialogBody = { scrollTop: 140 };
    dialog.targetEditor = { getBoundingClientRect: () => ({ height: 320 }), focus: () => { focuses++; dialog.dialogBody.scrollTop = 0; } };
    Object.assign(dialog.state, { editor: 'add', loaded: true, label: 'A', url: aUrl, environment: 'Dev' });
    const editor = tree => {
      if (!tree || !tree.props) return undefined;
      if (tree.type === load('components/TargetManagement').TargetManagementDialog) return tree;
      let found; require('react').Children.forEach(tree.props.children, child => { found = found || editor(child); });
      return found;
    };
    const html = () => htmlOf(editor(dialog.render()).props.children);
    assert(html().includes('<legend>' + uiStrings.GlobalAddTarget + '</legend>'));
    dialog.reviewNew();
    await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(dialog.state.sharedReview, review);
    assert.strictEqual(dialog.state.reviewHeight, 320); assert.strictEqual(dialog.dialogBody.scrollTop, 140);
    assert(html().includes('<legend>' + uiStrings.GlobalReviewedTarget + '</legend>'));
    assert(!html().includes('<legend>' + uiStrings.GlobalAddTarget + '</legend>'));
    assert(!html().includes(uiStrings.GlobalReviewAdd));
    assert.strictEqual(registrations, 0);
    buttonByLabel(dialog.render(), uiStrings.GlobalEditTarget).props.onClick();
    assert.strictEqual(dialog.state.sharedReview, undefined); assert.strictEqual(dialog.state.reviewHeight, undefined);
    assert.strictEqual(dialog.state.label, 'A'); assert.strictEqual(dialog.state.url, aUrl); assert.strictEqual(dialog.state.environment, 'Dev');
    assert(html().includes('<legend>' + uiStrings.GlobalAddTarget + '</legend>'));
    assert(!html().includes(uiStrings.GlobalReviewedTarget));
    assert.strictEqual(focuses, 2); assert.strictEqual(dialog.dialogBody.scrollTop, 140);
  });
  test('a failed shared target review keeps entry visible and never creates a destination', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const dialog = new Dialog({ store: {
      reviewSharedDeploymentTarget: async () => { throw new Error('Review denied'); }
    }, onClose: () => {} });
    dialog.setState = update => { dialog.state = { ...dialog.state, ...update }; };
    dialog.mounted = true;
    Object.assign(dialog.state, { editor: 'add', loaded: true, label: 'A', url: aUrl, environment: 'Dev' });
    dialog.reviewNew(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(dialog.state.sharedReview, undefined); assert.strictEqual(dialog.state.error, 'Review denied');
    assert.strictEqual(dialog.state.label, 'A');
    assert(buttonByLabel(dialog.render(), uiStrings.GlobalReviewAdd));
    assert(!buttonByLabel(dialog.render(), uiStrings.GlobalConfirmAdd));
  });
  test('failed catalog confirmation preserves the entered form for correction or retry', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const dialog = new Dialog({ store: { addSharedDeploymentTarget: async () => { throw new Error('Target already exists'); } }, onClose: () => {} });
    dialog.setState = update => { dialog.state = { ...dialog.state, ...update }; };
    dialog.mounted = true;
    Object.assign(dialog.state, { loaded: true, label: 'A', url: aUrl, environment: 'Dev', sharedReview: { target: fixture().a } });
    dialog.confirm();
    await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(dialog.state.label, 'A'); assert.strictEqual(dialog.state.url, aUrl); assert.strictEqual(dialog.state.environment, 'Dev');
    assert.strictEqual(dialog.state.error, 'Target already exists');
  });
  test('saved SharePoint cards open label-only edit and confirmed delete child dialogs; failures and Cancel never save', async () => {
    const Dialog = load('components/GlobalSettingsDialog').GlobalSettingsDialog;
    const Shared = load('components/TargetManagement');
    const original = { id: 'a'.repeat(32), label: 'Destination A', environment: 'Dev', destination: fixture().a.destination };
    const calls = []; let reloads = 0;
    const dialog = new Dialog({ store: { sharedDeploymentTargets: async () => { reloads++; return [original]; },
      updateSharedDeploymentTarget: async (...args) => { calls.push(['edit', ...args]); },
      deleteSharedDeploymentTarget: async (...args) => { calls.push(['delete', ...args]); throw new Error('Target is in use'); }
    }, onClose: () => {} });
    dialog.setState = (update, callback) => { dialog.state = { ...dialog.state, ...update }; if (callback) callback(); };
    dialog.mounted = true; await dialog.reload();
    const find = (tree, type) => {
      if (!tree || !tree.props) return undefined;
      if (tree.type === type) return tree;
      let found; require('react').Children.forEach(tree.props.children, child => { found = found || find(child, type); });
      return found;
    };
    const list = () => find(dialog.render(), Shared.TargetManagementList);
    assert.strictEqual(list().props.items.length, 1);
    const cards = htmlOf(Shared.TargetManagementList(list().props));
    assert(cards.includes(uiStrings.TargetManageAdd) && cards.includes(uiStrings.TargetManageEdit) && cards.includes(uiStrings.TargetManageDelete));
    const renderedList = Shared.TargetManagementList(list().props);
    const reload = buttonByLabel(renderedList, uiStrings.TargetManageReloadSharePoint);
    assert(reload, 'SharePoint reload belongs to the saved-target list');
    assert(!buttonByLabel(dialog.render(), uiStrings.GlobalReload), 'No generic top-level reload remains');
    const toolbar = require('react').Children.toArray(renderedList.props.children).find(child =>
      child && child.props && child.props.className === 'sim-toolbar');
    assert(buttonByLabel(toolbar, uiStrings.TargetManageAdd) && buttonByLabel(toolbar, uiStrings.TargetManageReloadSharePoint),
      'Add and the specifically named reload share a section toolbar');
    Object.assign(dialog.state, { sharedReview: { target: original }, error: 'Prior error' });
    reload.props.onClick(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(reloads, 2); assert.strictEqual(calls.length, 0);
    assert.strictEqual(dialog.state.sharedReview, undefined); assert.strictEqual(dialog.state.error, '');
    dialog.state.loaded = false;
    assert.strictEqual(buttonByLabel(Shared.TargetManagementList(list().props), uiStrings.TargetManageReloadSharePoint).props.disabled, false,
      'A failed initial read can still be retried');
    dialog.state.loaded = true;
    list().props.onEdit(original.id);
    const child = find(dialog.render(), Shared.TargetManagementDialog);
    assert.strictEqual(child.props.help, uiStrings.TargetManageIdentityHelp);
    const edit = htmlOf(child.props.children);
    assert.strictEqual((edit.match(/<input/g) || []).length, 1, 'Only the label is editable');
    assert(!edit.includes('<select'));
    dialog.state.label = 'Canceled Label'; child.props.onClose();
    assert.strictEqual(calls.length, 0); assert.strictEqual(dialog.state.editor, undefined);
    list().props.onEdit(original.id); dialog.state.label = 'Renamed';
    dialog.saveLabel(); await new Promise(resolve => setImmediate(resolve));
    assert.deepStrictEqual(calls, [['edit', original, 'Renamed']]); assert.strictEqual(dialog.state.editor, undefined);
    list().props.onDelete(original.id);
    assert.strictEqual(calls.length, 1, 'Opening confirmation does not delete');
    buttonByLabel(dialog.render(), uiStrings.TargetManageConfirmDelete).props.onClick();
    await new Promise(resolve => setImmediate(resolve));
    assert.deepStrictEqual(calls[1], ['delete', original, true]);
    assert.strictEqual(dialog.state.editor, 'delete'); assert.strictEqual(dialog.state.error, 'Target is in use');
    dialog.closeEditor(); assert.strictEqual(dialog.state.editor, undefined);
    list().props.onAdd(); dialog.state.label = 'Unsaved'; dialog.closeEditor();
    assert.strictEqual(calls.length, 2, 'Canceling Add does not persist');
  });
  test('solution target assignment needs only the review acknowledgement, not a typed phrase', async () => {
    const h = fixture(); const calls = [];
    const component = managerHarness(h.definition, { sharedDeploymentTargets: async () => [{ id: 'shared', label: 'B', environment: 'Test', destination: h.b.destination }],
      registerDeploymentTarget: async (...args) => { calls.push(args); return h.b; },
      load: async () => ({ definition: h.definition, rowId: 7, bindings: [], captures: [] }),
      deploymentTargets: async () => [h.a, h.b], reviewSharedTargetForSolution: async (...args) => { calls.push(args); return { context: h.b, bindings: [], captures: [], definition: h.definition }; } });
    component.state.stored = { definition: h.definition, rowId: 7 };
    component.state.targets = [h.a];
    component.state.sharedTargets = [{ id: 'shared', label: 'B', environment: 'Test', destination: h.b.destination }];
    component.state.sharedTargetId = 'shared';
    await buttonByLabel(component.renderTargets(), uiStrings.SolutionReviewTarget).props.onClick();
    assert.strictEqual(calls[0][0], component.state.stored); assert.strictEqual(calls[0][1], 'shared');
    const register = () => buttonByLabel(component.renderTargets(), uiStrings.TargetRegister);
    assert.strictEqual(register().props.disabled, true);
    component.state.targetAcknowledged = true; assert.strictEqual(register().props.disabled, false);
    const html = require('react-dom/server').renderToStaticMarkup(component.renderTargets());
    assert(!html.includes('type="text"')); assert(!html.includes('<input value='));
    const review = component.state.targetReview, stored = component.state.stored;
    await register().props.onClick();
    assert.deepStrictEqual(calls[1], [stored, review, true]);
    assert.strictEqual(component.state.targetReview, undefined);
    assert.strictEqual(component.state.targetAcknowledged, false);
    assert.strictEqual(component.state.error, '');
    assert.deepStrictEqual(component.state.targets, [h.a, h.b]);
  });
  test('first and subsequent target registrations refresh persisted state without switching services or closing the dialog', async () => {
    for (const first of [true, false]) {
      const h = fixture(); let registrations = 0, selections = 0, reads = 0;
      const selected = first ? h.a : h.b;
      const stored = { definition: h.definition, rowId: 7, bindings: [], captures: [], etag: 'old', draftEtag: 'old' };
      const fresh = { ...stored, etag: 'new', draftEtag: 'new' };
      const component = managerHarness(h.definition, {
        targetContext: first ? undefined : h.a,
        registerDeploymentTarget: async () => { registrations++; return selected; },
        forTarget: async () => { selections++; throw new Error('Registration must not switch services'); },
        load: async rowId => { assert.strictEqual(rowId, 7); reads++; return fresh; },
        deploymentTargets: async () => first ? [h.a] : [h.a, h.b],
        sharedDeploymentTargets: async () => [{ id: 'shared-b', destination: h.b.destination }]
      });
      if (!first) { component.props.onTargetSelection = async () => { selections++; }; }
      component.state.stored = stored; component.state.tab = 'settings'; component.state.targetsOpen = true;
      component.state.targets = first ? [] : [h.a]; component.state.targetAcknowledged = true;
      component.state.targetReview = { context: selected, bindings: [], captures: [], definition: h.definition };
      const originalStore = component.props.store;
      await buttonByLabel(component.renderTargets(), uiStrings.TargetRegister).props.onClick();
      assert.strictEqual(registrations, 1); assert.strictEqual(selections, 0); assert.strictEqual(reads, 1);
      assert.strictEqual(component.props.store, originalStore); assert.strictEqual(component.state.targetStore, undefined);
      assert.strictEqual(component.state.targetsOpen, true); assert.strictEqual(component.state.targetReview, undefined);
      assert.strictEqual(component.state.targetAcknowledged, false); assert.strictEqual(component.state.targetNeedsRefresh, false);
      assert.strictEqual(component.state.stored, fresh); assert.strictEqual(component.state.error, '');
      assert.strictEqual(component.state.targets.length, first ? 1 : 2);
      assert(htmlOf(component.renderTargets()).includes(uiStrings.GlobalRegisteredTargets));
      assert(component.state.targetNotice.includes(selected.label));
    }
  });
  test('saved registration with a failed refresh consumes the review and retries only reads', async () => {
    const h = fixture(); let registrations = 0, failRefresh = true;
    const stored = { definition: h.definition, rowId: 7, bindings: [], captures: [], etag: 'old' };
    const fresh = { ...stored, etag: 'new' };
    const component = managerHarness(h.definition, {
      registerDeploymentTarget: async () => { registrations++; return h.b; },
      load: async () => { if (failRefresh) { throw new Error('Target reload unavailable'); } return fresh; },
      deploymentTargets: async () => [h.a, h.b], sharedDeploymentTargets: async () => []
    });
    component.state.stored = stored; component.state.targets = [h.a]; component.state.targetsOpen = true;
    component.state.targetAcknowledged = true;
    component.state.targetReview = { context: h.b, bindings: [], captures: [], definition: h.definition };
    await buttonByLabel(component.renderTargets(), uiStrings.TargetRegister).props.onClick();
    assert.strictEqual(registrations, 1); assert.strictEqual(component.state.targetsOpen, true);
    assert.strictEqual(component.state.error, 'Target reload unavailable');
    assert.strictEqual(component.state.targetReview, undefined); assert.strictEqual(component.state.targetAcknowledged, false);
    assert.strictEqual(component.state.targetNeedsRefresh, true); assert.strictEqual(component.state.stored, stored);
    assert(htmlOf(component.renderTargets()).includes(uiStrings.TargetRefreshRequired));
    assert.strictEqual(buttonByLabel(component.renderTargets(), uiStrings.SolutionReviewTarget).props.disabled, true);
    assert(!buttonByLabel(component.renderTargets(), uiStrings.TargetRegister));
    const reload = buttonByLabel(component.renderTargets(), uiStrings.GlobalReload);
    assert.strictEqual(reload.props.disabled, false); failRefresh = false;
    await reload.props.onClick();
    assert.strictEqual(registrations, 1); assert.strictEqual(component.state.targetNeedsRefresh, false);
    assert.strictEqual(component.state.stored, fresh); assert.strictEqual(component.state.error, '');
    assert.strictEqual(component.state.targetsOpen, true); assert.deepStrictEqual(component.state.targets, [h.a, h.b]);
  });
  test('registered rows explain native destinations already shared and publication refreshes availability without switching', async () => {
    const h = fixture(); let publications = 0, reviews = 0;
    const shared = [{ id: 'different-id', label: 'Different label', destination: h.a.destination }];
    const stored = { definition: h.definition, rowId: 7, bindings: [], captures: [] };
    const component = managerHarness(h.definition, {
      load: async () => stored, deploymentTargets: async () => [h.a, h.b], sharedDeploymentTargets: async () => shared,
      importSharedDeploymentTarget: async (id, targetId) => {
        assert.strictEqual(id, h.definition.id); assert.strictEqual(targetId, h.b.id);
        reviews++; return { target: { id: 'shared-b', destination: h.b.destination } };
      },
      addSharedDeploymentTarget: async (review, approved) => {
        assert.strictEqual(approved, true); publications++; shared.push(review.target);
      }
    });
    component.state.stored = stored; component.state.targets = [h.a, h.b]; component.state.sharedTargets = shared;
    component.state.targetsOpen = true;
    const rows = htmlOf(component.renderTargets()).match(/<li[^>]*>[\s\S]*?<\/li>/g);
    assert(rows[0].includes(uiStrings.GlobalAlreadyPublished)); assert(/<button[^>]*disabled/.test(rows[0]));
    assert(rows[1].includes(uiStrings.GlobalNotPublished));
    component.state.targets = [h.b];
    assert.strictEqual(buttonByLabel(component.renderTargets(), uiStrings.GlobalReviewPublish).props.disabled, false);
    await buttonByLabel(component.renderTargets(), uiStrings.GlobalReviewPublish).props.onClick();
    assert.strictEqual(reviews, 1); assert.strictEqual(publications, 0);
    await buttonByLabel(component.renderTargets(), uiStrings.GlobalConfirmAdd).props.onClick();
    assert.strictEqual(publications, 1); assert.strictEqual(component.state.targetNeedsRefresh, false);
    assert.strictEqual(component.state.sharedCatalogReview, undefined); assert.strictEqual(component.state.targetsOpen, true);
    assert.strictEqual(component.state.targetStore, undefined); assert.strictEqual(component.state.error, '');
    assert(!htmlOf(component.renderTargets()).includes(uiStrings.GlobalNotPublished));
    assert.strictEqual(buttonByLabel(component.renderTargets(), uiStrings.GlobalReviewPublish).props.disabled, true);
  });
  test('target registration explains unsaved edits and pending imports instead of only disabling its action', () => {
    const h = fixture();
    const component = managerHarness(h.definition, { deploymentTargets: async () => [h.a] });
    component.state.stored = { definition: h.definition, rowId: 7 };
    component.state.design = { ...h.definition, notes: 'Unsaved change' };
    const html = () => require('react-dom/server').renderToStaticMarkup(component.renderTargets());
    assert(html().includes(uiStrings.TargetSaveBeforeRegistration));
    component.state.design = h.definition; component.state.pendingPackage = {};
    assert(html().includes(uiStrings.TargetPackageBeforeRegistration));
  });
  test('target contexts identify native site collections and webs, reject cross-origin URLs and cannot be mutated', () => {
    const h = fixture();
    assert.throws(() => model.canonicalTargetUrl('https://elsewhere.example/sites/a', 'https://farm.example'), /origin/);
    assert.throws(() => model.canonicalTargetUrl(aUrl + '?redirect=1', 'https://farm.example'), /origin/);
    assert.throws(() => model.canonicalTargetUrl(aUrl + '/%2fother', 'https://farm.example'), /origin/);
    assert.notStrictEqual(h.sa.targetContext.destination.webId, h.sb.targetContext.destination.webId);
    assert.strictEqual(h.sa.targetContext.destination.siteId, h.sb.targetContext.destination.siteId);
    assert.strictEqual(h.sa.environment, 'Dev'); assert.strictEqual(h.sb.environment, 'Production');
    assert.throws(() => { h.sa.targetContext.destination.url = bUrl; }, TypeError);
    assert.strictEqual(h.sa.webUrl, aUrl); assert.strictEqual(h.sa.storageWebUrl, central);
  });
  test('native and central transports route identical API paths explicitly and scope continuation URLs separately', async () => {
    const calls = [];
    let foreignNext = false;
    const h = fixture();
    const s = new Store({ get: async url => {
      calls.push(url);
      const d = url.indexOf('/items') >= 0
        ? { results: [], ...(foreignNext ? { __next: central + '/_api/web/items?next=1' } : {}) }
        : { source: url.indexOf(aUrl + '/') === 0 ? 'native' : 'central' };
      return { ok: true, text: async () => JSON.stringify({ d }) };
    } }, central, 'SIM', 'SIMDefinitions', false, 'Dev', h.a);
    assert.strictEqual((await s.request('/web')).source, 'native');
    assert.strictEqual((await s.centralRequest('/web')).source, 'central');
    assert.strictEqual((await s.access.transport.request('/web')).source, 'central');
    assert.strictEqual((await s.security.transport.request('/web')).source, 'native');
    await s.collection('/web/items');
    await s.centralCollection('/web/items');
    foreignNext = true;
    await assert.rejects(() => s.collection('/web/items'), /out-of-scope/);
    assert(calls.some(url => url === central + '/_api/web'));
    assert(calls.some(url => url === aUrl + '/_api/web'));
    await assert.rejects(() => s.centralRequest('https://elsewhere.example/_api/web'), /web-relative/);
  });
  test('private document bytes remain central while migration file bytes use the immutable native destination and exact ETags', async () => {
    const h = fixture(); const bytes = new Uint8Array([1, 2, 3]); const calls = [];
    const s = new Store({ get: async (url, configuration, options) => {
      calls.push({ url, options });
      return { ok: true, headers: { get: () => '3' }, arrayBuffer: async () => bytes.buffer };
    } }, central, 'SIM', 'SIMDefinitions', false, 'Dev', h.a);
    s.documentsUrl = '/sites/it/SIMDocuments';
    s.documentMetadata = async () => {};
    const document = { id: 'a'.repeat(32), contentId: 'b'.repeat(32), name: 'Guide.txt', revision: 1,
      uploaded: '2026-11-11T12:00:00.000Z', category: '', description: '', size: 3, sha256: require('js-sha256').sha256(bytes) };
    assert.deepStrictEqual(Array.from(await s.documentContent(h.definition.id, document)), [1, 2, 3]);
    assert(calls[0].url.startsWith(central + '/_api/'));
    s.verifyTarget = async () => {};
    let etag = '"file"';
    s.request = async () => ({ ETag: etag, Length: '3' });
    const reader = s.migrationSource();
    assert.strictEqual(reader.webUrl, aUrl);
    await reader.readFile('/sites/division-a/Shared Documents/one.txt', 3, '"file"');
    assert(calls[1].url.startsWith(aUrl + '/_api/'));
    assert.strictEqual(calls[1].options.headers['IF-MATCH'], '"file"');
    etag = '"changed"';
    await assert.rejects(() => reader.readFile('/sites/division-a/Shared Documents/one.txt', 3, '"file"'), /changed after inventory/);
    await assert.rejects(() => reader.readFile('/sites/it/SIMDocuments/secret.txt', 3, '"file"'), /target-local path/);
    assert.strictEqual(calls.length, 2);
  });
  test('bindings, staged captures, page paths and execution drafts persist centrally without rewriting another destination', async () => {
    const h = fixture();
    h.registry().targets[0].runId = 'run-a';
    const binding = { resourceId: h.definition.resources[0].id, listId, url: 'Lists/A', fields: {}, views: {} };
    const stored = { rowId: 1, definition: h.definition, draftEtag: '"draft"', centralDraftEtag: '"draft"' };
    await h.sa.checkpoint(stored, 'run-a', [binding]);
    await h.sa.writeCaptures(stored, [{ resourceId: binding.resourceId, listId, binding,
      target: aUrl, sourceFingerprint: 'a'.repeat(64) }]);
    const execution = JSON.parse(JSON.stringify(h.definition));
    execution.notes = 'Target A execution only';
    await h.sa.writeExecutionDraft(stored, execution, 'run-a');
    assert.strictEqual(h.registry().targets[0].bindings[0].listId, listId);
    assert.strictEqual(h.registry().targets[0].captures[0].target, aUrl);
    assert.strictEqual(h.registry().targets[0].executionDraft.notes, execution.notes);
    assert.deepStrictEqual(h.registry().targets[1].bindings, []);
    assert.deepStrictEqual(h.registry().targets[1].captures, []);
    assert.strictEqual(h.registry().targets[1].executionDraft, undefined);
    assert.strictEqual(h.definition.notes === execution.notes, false);
    assert(h.writes.every(value => value.targets.length === 2));
    await assert.rejects(() => h.sb.writeCaptures(stored, h.registry().targets[0].captures), /capture identity/);
  });
  test('page execution resolves explicit destination-local mappings and never rewrites captured source provenance', async () => {
    const h = fixture();
    const page = { id: 'page', title: 'Original', sourceWeb: aUrl, serverRelativeUrl: '/sites/division-a/SitePages/Original.aspx',
      canvas: '', componentIds: [] };
    h.registry().targets[0].pagePaths.page = '/sites/division-a/SitePages/Existing/Kept.aspx';
    h.registry().targets[1].pagePaths.page = '/sites/division-b/SitePages/Other/Destination.aspx';
    await h.sa.selectedTarget(); await h.sb.selectedTarget();
    assert.strictEqual(h.sa.destinationPage(page), '/sites/division-a/SitePages/Existing/Kept.aspx');
    assert.strictEqual(h.sb.destinationPage(page), '/sites/division-b/SitePages/Other/Destination.aspx');
    assert.strictEqual(page.serverRelativeUrl, '/sites/division-a/SitePages/Original.aspx');
    assert.strictEqual(page.sourceWeb, aUrl);
    h.registry().targets[1].pagePaths.page = '/sites/division-a/SitePages/Original.aspx';
    await h.sb.selectedTarget();
    assert.throws(() => h.sb.destinationPage(page), /outside the selected native web/);
  });
  test('native identity changes, environment disagreement and lost unique-key protection block target operations before writes', async () => {
    const h = fixture();
    h.sa.identity = async () => ({ ...h.a.destination, webId: bWebId });
    await assert.rejects(() => h.sa.verifyTarget(), /identity changed/);
    h.sa.identity = async () => h.a.destination;
    h.sa.request = async () => ({ Description: '[SPS-SIM:coordination:1]', BaseTemplate: 100 });
    let unique = true;
    h.sa.collection = async () => [
      { InternalName: 'Title', TypeAsString: 'Text', EnforceUniqueValues: unique },
      { InternalName: 'Payload', TypeAsString: 'Note', ReadOnlyField: false }
    ];
    h.sa.coordinationRecord = async () => ({ value: { identity: h.a.destination, environment: 'Production' } });
    await assert.rejects(() => h.sa.verifyTarget(), /environment\/coordination record changed/);
    unique = false;
    await assert.rejects(() => h.sa.verifyTarget(), /unique-key protection changed/);
    assert.strictEqual(h.writes.length, 0);
  });
  test('another target cannot release or reuse an interrupted central solution lock or its Apply lease', async () => {
    const h = fixture(); h.registry().targets[0].runId = 'run-a';
    const stored = { rowId: 1, definition: h.definition, runId: 'run-a', targetContext: h.b };
    let merges = 0; h.sb.mergeRow = async () => { merges++; };
    await assert.rejects(() => h.sb.recoverLock(stored, 'run-a', h.definition.name), /another deployment target/);
    assert.strictEqual(merges, 0); assert.strictEqual(h.registry().targets[0].runId, 'run-a');
    const lease = { token: 'run-a', expectedDefinition: h.definition, targetFingerprint: model.targetFingerprint(h.a) };
    h.sb.applyLease = lease;
    await assert.rejects(() => h.sb.enterApplyOperation(stored, 'run-a', lease), /nested operation/);
    await assert.rejects(() => h.sb.assertRunTarget({ solutionId: h.definition.id, target: aUrl, targetContext: h.a }), /another deployment target/);
    await assert.rejects(() => h.sb.assertRunTarget({ solutionId: h.definition.id, target: bUrl }), /original destination/);
  });
  test('a durable target lease recovers an interrupted lock-state checkpoint only for its immutable owning destination', async () => {
    const h = fixture();
    const owner = { token: 'run-a', solutionId: h.definition.id, targetContext: h.a };
    h.sa.centralRequest = h.sb.centralRequest = async path => path.includes('lease-') ? owner : h.rows;
    await assert.rejects(() => h.sb.lockedRow(1, 'run-a'), /another deployment target/);
    assert.strictEqual((await h.sa.lockedRow(1, 'run-a')).RunId, 'run-a');
    h.sa.mergeRow = async (rowId, etag, properties) => {
      assert.strictEqual(etag, '"registry"'); h.rows.RunId = properties.RunId;
    };
    h.sa.load = async () => ({ runId: h.rows.RunId });
    const recovered = await h.sa.recoverLock({ rowId: 1, definition: h.definition, runId: 'run-a', targetContext: h.a },
      'run-a', h.definition.name);
    assert.strictEqual(recovered.runId, '');
    assert.strictEqual(h.registry().targets[1].runId, '');
  });
  test('recovering one target lock does not authorize another target to overwrite its pending column recovery state', async () => {
    const h = fixture();
    h.registry().targets[0].executionDraft = { ...h.definition, columnReplacements: [{ resourceId: 'requests' }] };
    h.sa.assertStoredTarget = h.sb.assertStoredTarget = async () => {};
    await assert.rejects(() => h.sb.acquire({ rowId: 1, definition: h.definition, targetContext: h.b }, 'next-run'),
      /Complete the retained column operation/);
    assert.strictEqual(h.writes.length, 0);
    assert.strictEqual(h.registry().targets[0].executionDraft.columnReplacements.length, 1);
  });
  test('infrastructure, data and security reviews cannot be reused under another registry or native identity', async () => {
    const h = fixture();
    const approved = await h.sa.capturedPlan({ captures: [], bindings: [] }, h.definition, [], false);
    const other = await h.sb.capturedPlan({ captures: [], bindings: [] }, h.definition, [], false);
    assert.notStrictEqual(approved.fingerprint, other.fingerprint);
    assert.throws(() => model.assertTargetContext(h.a, h.b), /another deployment target/);
    assert.notStrictEqual(h.sa.security.definition(h.definition), h.sb.security.definition(h.definition));
    for (const s of [h.sa, h.sb]) {
      s.preflight = async () => {};
      s.checkEnvironment = async () => true;
      s.release = async () => h.definition;
      s.compare = async () => ({ blockers: [], operations: [] });
    }
    assert.notStrictEqual((await h.sa.reviewData({})).fingerprint, (await h.sb.reviewData({})).fingerprint);
    assert.notStrictEqual((await h.sa.validatePages(h.definition)).fingerprint, (await h.sb.validatePages(h.definition)).fingerprint);
    h.sa.coordinationRecord = async () => ({ value: {
      storage: { ...h.a.storage, webId: bWebId }, registry: h.a.registry, targetId: h.a.id,
      claim: { solutionId: h.definition.id, resourceId: h.definition.resources[0].id, listId }
    } });
    await assert.rejects(() => h.sa.existingClaim(listId), /another central Manager registry/);
  });
  test('legacy registration review fingerprints preserve pending definitions, physical bindings and interrupted tokens', () => {
    const h = fixture();
    const review = { context: h.a, fingerprint: '', legacy: true, registryEtag: '"registry"',
      draftEtag: '"draft"', bindings: [{ resourceId: 'resource', listId, url: 'Lists/Original', fields: {}, views: {} }],
      captures: [], runId: 'incomplete-run', lastApplied: 'previous-release',
      definition: { ...h.definition, columnRecreations: [{ resourceId: 'resource', fieldId: 'field',
        sourceGuid: aWebId, targetGuid: bWebId, viewIds: [], allowDataLoss: false, reservation: 'incomplete-run' }] } };
    review.fingerprint = model.targetReviewFingerprint(review);
    const copy = JSON.parse(JSON.stringify(review));
    assert.strictEqual(model.targetReviewFingerprint(copy), review.fingerprint);
    copy.runId = '';
    assert.notStrictEqual(model.targetReviewFingerprint(copy), review.fingerprint);
    assert.strictEqual(review.bindings[0].url, 'Lists/Original');
    assert.strictEqual(review.definition.columnRecreations[0].reservation, review.runId);
  });
  test('reviewed legacy upgrade copies destination state without clearing locks, rewriting drafts or dropping incomplete reservations', async () => {
    const definition = solution();
    definition.columnRecreations = [{ resourceId: definition.resources[0].id, fieldId: 'field', sourceGuid: aWebId,
      targetGuid: bWebId, viewIds: [], allowDataLoss: false, reservation: 'retained-child-run' }];
    const binding = { resourceId: definition.resources[0].id, listId, url: 'Lists/Original', fields: {}, views: {} };
    const claim = { solutionId: definition.id, resourceId: binding.resourceId, listId };
    const stored = { rowId: 1, definition, etag: '"registry"', draftEtag: '"draft"',
      bindings: [binding], captures: [], runId: 'retained-parent-run', lastApplied: 'old-release' };
    const row = { SolutionId: definition.id, Bindings: JSON.stringify([binding]), RunId: stored.runId, __metadata: { etag: stored.etag } };
    let saved; let coordination = 0;
    const s = new Store({ get: async url => {
      let d;
      if (url.indexOf('/site?') >= 0) { d = { Id: siteId }; }
      else if (url.indexOf('/web?$select=Id,Url') >= 0) { d = { Id: centralWebId, Url: central }; }
      else if (url.indexOf('effectiveBasePermissions') >= 0) { d = { Low: '4294967295', High: '2147483647' }; }
      else if (url.indexOf('/web/lists?') >= 0) { d = { results: [] }; }
      else { throw new Error('Unexpected read: ' + url); }
      return { ok: true, text: async () => JSON.stringify({ d }) };
    } }, central, 'SIM', 'SIMDefinitions', false, 'Test');
    s.environmentReady = true; s.libraryUrl = '/sites/it/SIMDefinitions';
    s.centralPreflight = async () => {};
    s.targetRegistry = async () => ({ etag: '' });
    s.readDefinition = async () => ({ definition: JSON.parse(JSON.stringify(definition)), etag: '"draft"' });
    s.centralRequest = async (path, method) => {
      if (method) {
        assert(path.includes('SIMRuns'), 'Legacy registry must not be changed');
        return method === 'POST' ? { Id: 1 } : undefined;
      }
      return row;
    };
    s.centralCollection = async () => [];
    s.existingClaim = async () => claim;
    s.writeFile = async (url, value, etag, solutionId, kind) => {
      if (kind === 'Run') { return '"journal"'; }
      assert.strictEqual(kind, 'DeploymentTargets'); assert.strictEqual(etag, '');
      saved = JSON.parse(JSON.stringify(value)); return '"targets"';
    };
    const originalSetup = Store.prototype.setupCoordination;
    const originalWrite = Store.prototype.writeCoordination;
    Store.prototype.setupCoordination = async () => { coordination++; };
    Store.prototype.writeCoordination = async (key, value) => {
      assert.strictEqual(key, 'list:' + listId); assert.strictEqual(value.claim.solutionId, definition.id);
    };
    try {
      await assert.rejects(() => s.reviewDeploymentTarget(stored, 'B', bUrl, 'Test'), /First register/);
      const review = await s.reviewDeploymentTarget(stored, 'Original', central, 'Test');
      await assert.rejects(() => s.registerDeploymentTarget(stored, review), /Confirm/);
      await assert.rejects(() => s.registerDeploymentTarget(stored, { ...review, context: { ...review.context, environment: 'Production' } }, true), /Confirm/);
      row.__metadata.etag = '"concurrent-edit"';
      await assert.rejects(() => s.registerDeploymentTarget(stored, review, true), /changed/);
      row.__metadata.etag = stored.etag;
      assert.strictEqual(coordination, 0);
      const registered = await s.registerDeploymentTarget(stored, review, true);
      assert.strictEqual(registered.destination.webId, centralWebId);
      assert.strictEqual(coordination, 1);
      assert.deepStrictEqual(saved.targets[0].bindings, [binding]);
      assert.strictEqual(saved.targets[0].runId, stored.runId);
      assert.strictEqual(saved.targets[0].lastApplied, 'old-release');
      assert.strictEqual(row.RunId, 'retained-parent-run');
      assert.strictEqual(definition.columnRecreations[0].reservation, 'retained-child-run');
    } finally {
      Store.prototype.setupCoordination = originalSetup; Store.prototype.writeCoordination = originalWrite;
    }
  });
  test('target switching remounts an immutable service and clears every deployment review without releasing locks', async () => {
    const h = fixture();
    const component = managerHarness(h.definition, { forTarget: async ctx => ctx.id === h.b.id ? h.sb : h.sa });
    component.props.minimumHeight = '640px';
    component.state.stored = { definition: JSON.parse(JSON.stringify(h.definition)), captures: [] };
    component.state.plan = {}; component.state.securityReview = {}; component.state.pageReview = {};
    component.state.pageCreation = {}; component.state.dataReview = {}; component.state.targetReview = {};
    component.state.confirmation = 'old'; component.state.pageConfirmation = 'old'; component.state.dataConfirmation = 'old';
    let removedDialogs = 0;
    component.removeUtilityDialog = () => { removedDialogs++; };
    await component.activateTarget(h.b, 1);
    assert.strictEqual(removedDialogs, 1);
    assert.strictEqual(component.state.targetStore, h.sb);
    for (const key of ['plan', 'securityReview', 'pageReview', 'pageCreation', 'dataReview', 'targetReview']) {
      assert.strictEqual(component.state[key], undefined);
    }
    assert.strictEqual(component.state.confirmation, '');
    assert.strictEqual(h.registry().targets[0].runId, '');
    const rendered = component.render();
    assert.strictEqual(rendered.props.store, h.sb);
    assert.strictEqual(rendered.props.initialSolutionRowId, 1);
    assert.strictEqual(rendered.props.minimumHeight, '640px');
    component.state.design.notes = 'Unsaved design';
    await assert.rejects(() => component.activateTarget(h.a, 1), new RegExp(uiStrings.TargetSaveBeforeSwitch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  });
  test('malformed migration packages fail validation before staging or saving a definition-only draft', async () => {
    const h = fixture();
    let writes = 0;
    h.sa.migrationUpload = async () => { writes++; };
    h.sa.save = async () => { writes++; };
    await assert.rejects(() => h.sa.importSolutionPackage({ migration: {}, solution: h.definition }),
      /Migration: Manifest format or solution identity mismatch/);
    assert.strictEqual(writes, 0);
    assert.strictEqual(h.writes.length, 0);
  });
  test('single-target upgrade preserves private-folder owner claims and rejects incomplete ownership', async () => {
    const h = fixture(), { sha256 } = require('js-sha256'), writes = [];
    const claim = { solutionId: h.definition.id, folderId: 'private-one', resourceId: 'library-one',
      url: '/sites/division-a/Private/Case One', owner: { Id: 41, Title: 'Folder Owner', PrincipalType: 1 },
      nativePath: "/web/lists(guid'" + listId + "')/items(7)" };
    const key = sha256(h.sa.webUrl.toLowerCase() + ':' + claim.url.toLowerCase());
    h.sa.centralCollection = async () => [{ Name: 'private-folder-ownership-' + key + '.json' }];
    h.sa.centralRequest = async () => claim;
    const destination = { coordinationOwner: value => ({ claim: value }),
      writeCoordination: async (...args) => { writes.push(args); } };
    await h.sa.registerLegacyOwnership(destination, { bindings: [], context: h.a });
    assert.strictEqual(writes.length, 1); assert.strictEqual(writes[0][0], 'private-folder:' + key);
    assert.strictEqual(writes[0][1].claim.owner.Id, 41);
    delete claim.nativePath; writes.length = 0;
    await assert.rejects(() => h.sa.registerLegacyOwnership(destination, { bindings: [], context: h.a }), /ownership is incomplete/);
    assert.strictEqual(writes.length, 0);
  });
  function batchFixture() {
    const h = fixture(); const calls = []; let fail = ''; let drift = '';
    const stored = { rowId: 1, definition: h.definition, currentRelease: 'release-one', draftEtag: '"draft"',
      bindings: [], captures: [], groupMappings: {}, runId: '' };
    const plan = ctx => ({ solution: { ...h.definition, releaseId: 'release-one' }, target: ctx.destination.url,
      fingerprint: ctx.id, operations: [{ key: 'create', label: 'Create resource' }], issues: [], blockers: [], warnings: [] });
    const stores = {};
    for (const ctx of [h.a, h.b]) {
      stores[ctx.id] = {
        load: async () => ({ ...stored, bindings: drift === ctx.id ? [{ changed: true }] : [] }),
        compare: async () => { calls.push('compare:' + ctx.id); return plan(ctx); },
        apply: async (...args) => {
          calls.push('apply:' + ctx.id);
          assert.strictEqual(args[3], h.definition.name);
          if (fail === ctx.id) { throw new Error('Target write failed'); }
          return { id: 'run-' + ctx.id, status: 'Succeeded' };
        }
      };
    }
    const Panel = load('components/TargetBatchPanel').TargetBatchPanel;
    const panel = new Panel({ store: { forTarget: async ctx => stores[ctx.id], deploymentTargets: async () => [h.a, h.b] },
      stored, targets: [h.a, h.b], cleanup: false, disabled: false, execute: action => action(), reload: async () => {},
      renderButton: () => undefined, progress: () => {} });
    panel.mounted = true;
    panel.setState = update => { panel.state = { ...panel.state, ...update }; };
    const approve = () => panel.state.entries.forEach(entry => {
      entry.acknowledged = true; entry.confirmation = h.definition.name + ' @ ' + entry.context.destination.url;
    });
    return { h, panel, calls, approve, fail: id => { fail = id; }, drift: id => { drift = id; } };
  }
  test('multi-target Compare and Apply touch only explicit selections and require destination confirmations', async () => {
    const f = batchFixture(); f.panel.state.selected = [f.h.b.id];
    await f.panel.compareSelected();
    assert.deepStrictEqual(f.calls, ['compare:' + f.h.b.id]);
    await assert.rejects(() => f.panel.applySelected(), /Select targets/);
    assert(!f.calls.some(call => call.indexOf('apply:') === 0));
    f.approve(); await f.panel.applySelected();
    assert.deepStrictEqual(f.calls.filter(call => call.indexOf('apply:') === 0), ['apply:' + f.h.b.id]);
    assert.strictEqual(f.panel.state.entries[0].applied, true);
    await assert.rejects(() => f.panel.applySelected(), /Select targets/);
  });
  test('batch asset checks use each selected destination and expose failures without deploying asset files', async () => {
    const f = batchFixture(); let deployments = 0;
    f.h.definition.documents = [{ id: 'asset-one', name: 'logo.png', asset: true }];
    const forTarget = f.panel.props.store.forTarget;
    f.panel.props.store.forTarget = async context => {
      const store = await forTarget(context);
      store.validateAssets = async solution => {
        f.calls.push('assets:' + context.id);
        if (context.id === f.h.b.id) { throw new Error('Destination asset access denied'); }
        return { solution, target: context.destination.url, folder: '/sites/a/SiteAssets/ABCAssets', assets: [],
          references: [], blockers: ['Asset content changed'], warnings: [], fingerprint: 'assets-' + context.id };
      };
      store.deployAssets = async () => { deployments++; };
      return store;
    };
    f.panel.state.selected = [f.h.b.id];
    await f.panel.compareSelected();
    assert.deepStrictEqual(f.calls.filter(call => call.indexOf('assets:') === 0), ['assets:' + f.h.b.id]);
    f.calls.length = 0;
    f.panel.state.selected = [f.h.a.id, f.h.b.id];
    await f.panel.compareSelected();
    assert.deepStrictEqual(f.calls.filter(call => call.indexOf('assets:') === 0), ['assets:' + f.h.a.id, 'assets:' + f.h.b.id]);
    assert.strictEqual(f.panel.state.entries[0].assets.target, f.h.a.destination.url);
    assert(f.panel.state.entries[0].assets.blockers.includes('Asset content changed'));
    assert(f.panel.state.entries[1].assetError.includes('Destination asset access denied'));
    assert(f.panel.state.entries.every(entry => !entry.error));
    f.approve(); await f.panel.applySelected();
    assert.strictEqual(deployments, 0, 'Infrastructure Apply never implicitly deploys assets');
  });
  test('batch version checks remain advisory per destination, including unavailable catalogs', async () => {
    const f = batchFixture(), page = { id: 'page-one', title: 'Home', componentIds: [listId], canvas: '',
      sourceWeb: central, serverRelativeUrl: '/sites/it/SitePages/Home.aspx' };
    f.h.definition.pages = [page];
    const finding = { id: listId, title: 'Control', pageId: page.id, pageTitle: page.title,
      requiredVersion: '2.0.0', targetVersion: '1.0.0', status: 'lower', message: 'Destination is lower' };
    const forTarget = f.panel.props.store.forTarget;
    f.panel.props.store.forTarget = async context => {
      const store = await forTarget(context);
      store.checkPageControlVersions = async () => {
        if (context.id === f.h.b.id) { throw new Error('Catalog unavailable'); }
        return [finding];
      };
      return store;
    };
    f.panel.state.selected = [f.h.a.id, f.h.b.id];
    await f.panel.compareSelected();
    assert.strictEqual(f.panel.state.entries[0].controlVersions[0], finding);
    assert.strictEqual(f.panel.state.entries[1].controlVersions[0].status, 'unverified');
    assert.strictEqual(f.panel.state.entries[1].controlVersionError, uiStrings.CompareControlVersionsUnavailable);
    assert(f.panel.state.entries.every(entry => !entry.error));
    f.approve();
    assert.strictEqual(f.panel.completeSelection(), true);
    await f.panel.applySelected();
    assert.strictEqual(f.panel.state.entries.filter(entry => entry.applied).length, 2);
  });
  test('multi-target Apply stops on its first failed target and preserves later not-applied results', async () => {
    const f = batchFixture(); f.panel.state.selected = [f.h.a.id, f.h.b.id];
    await f.panel.compareSelected(); f.approve(); f.fail(f.h.a.id);
    await assert.rejects(() => f.panel.applySelected(), /Stopped after a target failure/);
    assert.deepStrictEqual(f.calls.filter(call => call.indexOf('apply:') === 0), ['apply:' + f.h.a.id]);
    assert(f.panel.state.entries[0].error.includes('Target write failed'));
    assert.strictEqual(f.panel.state.entries[1].applied, undefined);
  });
  test('multi-target Apply refuses target state drift and selection changes invalidate every review', async () => {
    const f = batchFixture(); f.panel.state.selected = [f.h.a.id, f.h.b.id];
    await f.panel.compareSelected(); f.approve(); f.drift(f.h.a.id);
    await assert.rejects(() => f.panel.applySelected(), /changed/);
    assert(!f.calls.some(call => call.indexOf('apply:') === 0));
    f.panel.componentWillReceiveProps({ ...f.panel.props, cleanup: true });
    assert.strictEqual(f.panel.state.entries.length, 0);
    assert.strictEqual(f.panel.completeSelection(), false);
  });
};

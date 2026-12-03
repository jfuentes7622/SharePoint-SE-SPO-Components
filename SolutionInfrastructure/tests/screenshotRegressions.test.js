'use strict';
module.exports = function ({ test, assert, load, e, store, solution, savedDefinition, listId,
  documentStorageFields, dataAdapterHarness, dataDefinition, managerHarness, buttonByLabel, controlByLabel, htmlOf, uiStrings, accessFixture }) {
  const React = require('react');
  function findVisual(node, predicate) {
    if (!node || typeof node !== 'object') { return undefined; }
    if (predicate(node)) { return node; }
    for (const child of React.Children.toArray(node.props && node.props.children)) {
      const found = findVisual(child, predicate); if (found) { return found; }
    }
  }
  function operationsHarness(view, overrides) {
    const definition = solution(), calls = [];
    const s = Object.assign({ webUrl: 'https://farm.example/sites/test',
      runs: async () => { calls.push('runs'); return []; },
      publishedReleases: async () => { calls.push('releases'); return []; },
      issues: { connect: async () => { calls.push('issues'); return false; } }
    }, overrides);
    const Hub = load('components/OperationsHub').OperationsHub;
    const component = new Hub({ store: s, stored: savedDefinition(definition), view, buttonDisplayMode: 'text',
      disabled: false, onProgress: () => {}, onComplete: async () => {}, onClearImport: () => {} });
    component.mounted = true;
    component.setState = function (update) { this.state = Object.assign({}, this.state, update); };
    return { component, calls };
  }
  test('operations views load only their needed data and keep inspection and transfer out of overview', async () => {
    for (const view of [undefined, 'overview', 'inspection', 'evidence']) {
      const h = operationsHarness(view); await h.component.refresh();
      assert.deepStrictEqual(h.calls, view === 'inspection' ? [] : view === 'evidence' ? ['runs'] : ['runs', 'releases', 'issues']);
      const html = htmlOf(h.component.render());
      const heading = view === 'inspection' ? uiStrings.InventoryInspection : view === 'evidence' ? uiStrings.InventoryEvidence : uiStrings.OperationsHub;
      const help = view === 'inspection' ? uiStrings.OperationsDriftHelp : view === 'evidence' ? uiStrings.OperationsSourceOnly : uiStrings.OperationsHelp;
      assert(html.includes('<h2>' + heading + '</h2>'));
      assert.strictEqual(html.split(help).length - 1, 1);
      assert.strictEqual(html.includes(uiStrings.OperationsDriftHelp), view === 'inspection');
      assert.strictEqual(html.includes(uiStrings.OperationsSourceOnly), view === 'evidence');
      assert.strictEqual(html.includes(uiStrings.OperationsReleases), !view || view === 'overview');
      assert.strictEqual(html.includes(uiStrings.OperationsInspection), view === 'inspection');
      assert.strictEqual(html.includes('type="file"'), view === 'inspection' || view === 'evidence');
    }
  });
  test('operations progress appears before reads, dismisses without replay and settles after success or failure', async () => {
    const Modal = load('components/ManagerDialog').ManagerModal;
    for (const fail of [false, true]) {
      let finish, reads = 0;
      const h = operationsHarness('overview', { runs: () => { reads++; return new Promise((resolve, reject) => {
        finish = () => fail ? reject(new Error('Read failed')) : resolve([]);
      }); } });
      const pending = h.component.refresh();
      assert.strictEqual(h.component.state.busy, true); assert.strictEqual(h.component.state.progressOpen, true);
      const modal = findVisual(h.component.render(), node => node.type === Modal);
      assert(modal); modal.props.onClose();
      assert.strictEqual(h.component.state.progressOpen, false); assert.strictEqual(h.component.state.busy, true);
      await h.component.refresh(); assert.strictEqual(reads, 1);
      finish(); await pending;
      assert.strictEqual(h.component.state.busy, false); assert.strictEqual(h.component.state.progressOpen, false);
      assert.strictEqual(h.component.state.error, fail ? 'Read failed' : '');
    }
  });
  test('operations ignore stale reads on unmount or a changed solution and queue only the current view', async () => {
    for (const unmount of [false, true]) {
      let finish, runs = 0;
      const h = operationsHarness('overview', { runs: () => { runs++; return new Promise(resolve => { finish = resolve; }); } });
      const pending = h.component.refresh();
      if (unmount) { h.component.componentWillUnmount(); }
      else {
        const previous = h.component.props;
        h.component.props = Object.assign({}, previous, { view: 'inspection' });
        h.component.componentDidUpdate(previous);
      }
      finish([{ Title: 'stale-run' }]); await pending;
      assert.strictEqual(h.component.state.runs.length, 0);
      assert.strictEqual(h.component.state.checked, ''); assert.strictEqual(runs, 1);
      assert.strictEqual(h.component.state.error, '');
    }
  });
  test('asset review uses shared modal and distinguishes draft additions, empty snapshot and already present assets', () => {
    const Assets = load('components/AssetsPanel'), Modal = load('components/ManagerDialog').ManagerModal;
    const definition = solution(), stored = savedDefinition(definition);
    const document = { id: e.newId(), name: 'draft.png', asset: true, category: 'Solution Asset', sha256: '0'.repeat(64) };
    definition.documents = [document]; stored.definition.documents = [document];
    const plan = { solution: Object.assign({}, definition, { documents: [] }), target: 'https://farm.example/sites/test',
      folder: '/SiteAssets/WFM', assets: [], blockers: [], warnings: [], references: [], fingerprint: 'review' };
    const panel = new Assets.AssetsPanel({ stored, store: { documentsReady: true, environmentReady: true, webUrl: plan.target },
      disabled: false, nativeReady: true, renderButton: (label, icon, action, disabled) =>
        React.createElement('button', { 'aria-label': label, disabled, onClick: action }, label) });
    panel.setState = function (update) { this.state = Object.assign({}, this.state, update); };
    panel.state.review = plan;
    let modal = findVisual(panel.render(), node => node.type === Modal);
    assert(modal); assert(htmlOf(modal.props.children).includes(uiStrings.VisualFixAssetsDraftOnly));
    let summary = htmlOf(Assets.AssetReviewSummary({ plan }));
    assert(summary.includes(uiStrings.VisualFixNoPublishedAssets)); assert(!summary.includes('sim-error')); assert(!summary.includes('sim-warning'));
    assert(buttonByLabel(modal.props.children, uiStrings.DeployAssets).props.disabled);
    plan.assets = [{ document, url: '/SiteAssets/WFM/draft.png', exists: true }];
    summary = htmlOf(Assets.AssetReviewSummary({ plan }));
    assert(summary.includes(uiStrings.VisualFixAssetsPresent));
    panel.state.acknowledged = true;
    assert(buttonByLabel(panel.render(), uiStrings.DeployAssets).props.disabled);
    plan.assets[0].exists = false; plan.blockers.push('Destination blocked');
    assert(buttonByLabel(panel.render(), uiStrings.DeployAssets).props.disabled);
    modal.props.onClose(); assert.strictEqual(panel.state.review, undefined); assert.strictEqual(panel.state.acknowledged, false);
  });
  test('definition review renders empty page control-version findings on the legacy React runtime', async () => {
    const React = require('react'), Table = load('components/PageControlVersionTable').PageControlVersionTable;
    for (const findings of [undefined, []]) {
      const empty = Table({ findings, target: 'https://farm.example/sites/test' });
      assert(React.isValidElement(empty), 'React 15 client rendering rejects an undefined functional-component result');
      assert(!htmlOf(empty).includes(uiStrings.WebPartVersions));
      const definition = solution(), component = managerHarness(definition, {
        validatePages: async () => ({ blockers: [], warnings: [], controls: [], pages: [], controlVersions: findings })
      });
      definition.pages = [{ id: e.newId(), title: 'Page', sourceWeb: 'https://farm.example/sites/test',
        serverRelativeUrl: '/sites/test/SitePages/Page.aspx', canvas: '<div>Page</div>', componentIds: [] }];
      await buttonByLabel(component.renderToolbar(), uiStrings.Validate).props.onClick();
      assert.strictEqual(component.state.busy, false);
      assert.strictEqual(component.state.definitionCheck.summary, uiStrings.ValidationOk);
      assert(htmlOf(component.renderUtilityDialog()).includes(uiStrings.DefinitionCheckTitle));
      component.closeUtilityDialog();
      assert.strictEqual(component.state.definitionCheck, undefined);
      assert(!/<fieldset[^>]*disabled/.test(htmlOf(component.render())));
    }
  });
  test('Deploy Solution is a top-level command opening the existing reviewed workspace rather than a section tab', async () => {
    const definition = solution(), component = managerHarness(definition);
    assert(buttonByLabel(component.render(), uiStrings.SolutionDeployTitle).props.disabled);
    component.state.stored = savedDefinition(definition);
    component.state.tab = 'resources'; component.state.focusedTab = 'resources'; component.state.inventoryAll = true;
    const command = buttonByLabel(component.render(), uiStrings.SolutionDeployTitle);
    assert(!command.props.disabled);
    assert(!component.tabs().some(tab => tab.key === 'deployment'));
    await command.props.onClick();
    assert.strictEqual(component.state.tab, 'deployment');
    assert.strictEqual(component.state.focusedTab, 'resources');
    assert.strictEqual(component.state.inventoryAll, false);
    assert.strictEqual(component.renderTabContent().type, load('components/SolutionDeploymentPanel').SolutionDeploymentPanel);
    const html = htmlOf(component.render());
    assert(html.includes('role="region" aria-label="' + uiStrings.SolutionDeployTitle + '"'));
    assert(!html.includes('-tab-deployment'));
    await component.selectTab('resources');
    assert.strictEqual(component.state.tab, 'resources');
  });
  test('non-destructive data deployment requires a checkbox and accepts explicit native confirmation without typing a name', async () => {
    const h = dataAdapterHarness(), review = await h.s.reviewData(h.stored);
    const component = managerHarness(h.stored.definition, { environmentReady: true, environment: 'Dev' });
    component.state.stored = h.stored; component.state.dataReview = review;
    component.state.dataReviewOpen = true; component.state.dataReviewContext = component.dataContextKey();
    const before = htmlOf(require('react').createElement('div', undefined, component.renderDataReviewDialog().props.children));
    assert(!before.includes(uiStrings.DataConfirmName));
    assert(before.includes(uiStrings.DataConfirmReviewed));
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    await assert.rejects(() => h.s.deployData(h.stored, review, false, false, () => {}), /explicit confirmation/);
    controlByLabel(component.renderDataReviewDialog(), uiStrings.DataConfirmReviewed, 'input').props.onChange({ currentTarget: { checked: true } });
    assert(!buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    assert(htmlOf(component.renderData()).includes('sim-deploy-guidance'));
    const report = await h.s.deployData(h.stored, review, false, true, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.writes.length, 1);
  });
  test('overwriting populated data retains typed confirmation while empty-value fills do not', async () => {
    const h = dataAdapterHarness();
    h.items[listId].push({ Id: 7, Code: 'US', Title: 'Existing value', __metadata: { etag: '"1"' } });
    const review = await h.s.reviewData(h.stored), requiresName = load('dataEngine').dataDeploymentRequiresName;
    assert(requiresName(review));
    const component = managerHarness(h.stored.definition, { environmentReady: true, environment: 'Dev' });
    component.state.stored = h.stored; component.state.dataReview = review; component.state.dataAcknowledged = true;
    component.state.dataReviewOpen = true; component.state.dataReviewContext = component.dataContextKey();
    assert(htmlOf(require('react').createElement('div', undefined, component.renderDataReviewDialog().props.children)).includes(uiStrings.DataOverwriteWarning));
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    await assert.rejects(() => h.s.deployData(h.stored, review, false, true, () => {}), /exact solution name/);
    assert.strictEqual(h.writes.length, 0);
    component.state.dataConfirmation = review.solution.name;
    assert(!buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    const operation = review.operations.find(value => value.action === 'Update');
    const title = Object.keys(operation.before).find(id => operation.before[id] === 'Existing value');
    operation.before[title] = '';
    assert(!requiresName(review));
    operation.before[title] = 0;
    assert(requiresName(review));
  });
  test('Production sample checkbox remains independent of non-destructive data confirmation', async () => {
    const definition = dataDefinition(); definition.dataSets[0].purpose = 'sample';
    const h = dataAdapterHarness(definition, 'Production'), review = await h.s.reviewData(h.stored);
    await assert.rejects(() => h.s.deployData(h.stored, review, false, true, () => {}), /separate explicit approval/);
    assert.strictEqual(h.writes.length, 0);
    await h.s.deployData(h.stored, review, true, true, () => {});
    assert.strictEqual(h.writes.length, 1);
  });
  test('document property saves validate only the changed document and leave other properties and associations unchanged', async () => {
    const definition = solution(), reads = [], s = store();
    const document = name => ({ id: e.newId(), contentId: e.newId(), name, category: '', description: '',
      revision: 1, uploaded: '2026-01-01T00:00:00.000Z', size: 2, sha256: '0'.repeat(64) });
    definition.documents = [document('guide.txt'), document('other.txt')];
    const previous = savedDefinition(definition), changed = e.clone(definition); changed.documents[0].category = 'Training';
    s.documentMetadata = async (id, value) => { reads.push(value.id); };
    s.acquire = async () => { throw new Error('Stopped before writes'); };
    await assert.rejects(() => s.save(changed, previous), /Stopped before writes/);
    assert.deepStrictEqual(reads, [definition.documents[0].id]);
    assert.strictEqual(previous.definition.documents[0].category, '');
    assert.strictEqual(JSON.stringify(changed.resources), JSON.stringify(definition.resources));
    const component = managerHarness(definition);
    await component.perform(async () => {
      component.props.store.onProgress({ phase: 'save', current: definition.name });
      assert.strictEqual(component.busyMessage(), uiStrings.ProgressdocumentProperties + ': guide.txt');
    }, uiStrings.DocumentSavingProperties, { phase: 'documentProperties', current: 'guide.txt' });
  });
  test('older unique document scopes permit schema-only repair review but never permission application', async () => {
    const f = accessFixture(), original = f.transport.collection;
    f.scopes[f.lists.find(value => value.Title === 'SIMDocuments').Id].children = [7];
    f.transport.collection = async path => {
      const rows = await original(path);
      return path.endsWith('/fields') ? rows.filter(field => field.InternalName !== 'ReporterPublication') : rows;
    };
    await assert.rejects(() => f.access.preview('storage', f.selected), /ReporterPublication.*missing/);
    const plan = await f.access.preview('initialize', f.selected);
    assert.strictEqual(plan.schemaRepairOnly, true);
    assert.deepStrictEqual(Array.from(plan.scopes.find(scope => scope.title === 'SIMDocuments').missingFields), ['ReporterPublication']);
    await f.access.beforeInitialization(plan);
    await assert.rejects(() => f.access.apply(plan), /No permissions were changed/);
    assert.strictEqual(f.writes.length, 0);
  });
  test('schema-only repair UI skips group and permission writes and requests a fresh access review', async () => {
    const f = accessFixture(), original = f.transport.collection;
    f.scopes[f.lists.find(value => value.Title === 'SIMDocuments').Id].children = [7];
    f.transport.collection = async path => {
      const rows = await original(path);
      return path.endsWith('/fields') ? rows.filter(field => field.InternalName !== 'ReporterPublication') : rows;
    };
    let repairs = 0;
    const Pane = load('components/ManagerAccessPane').ManagerAccessPane;
    const pane = new Pane({ access: f.access, principals: f.selected, connected: true, restrictPage: false, disabled: false,
      buttonDisplayMode: 'text', run: action => action(), initialize: async () => { repairs++; },
      groups: { preview: async () => { throw new Error('No group setup during schema repair'); } }, onChange: () => {} });
    pane.mounted = true; pane.setState = function (update) { this.state = Object.assign({}, this.state, update); };
    await pane.preview('initialize'); assert.strictEqual(pane.state.error, '');
    assert(htmlOf(pane.render()).includes(uiStrings.AccessRepairFields));
    assert(htmlOf(pane.render()).includes(uiStrings.AccessSchemaConfirm));
    assert(!htmlOf(pane.render()).includes(uiStrings.AccessConfirm));
    pane.state.reviewed = true; await pane.apply();
    assert.strictEqual(repairs, 1); assert.strictEqual(f.writes.length, 0);
    assert.strictEqual(pane.state.plan, undefined); assert.strictEqual(pane.state.status, uiStrings.AccessSchemaRepaired);
  });
  test('Initialize verifies repaired ReporterPublication schema and rejects incomplete or incompatible repairs', async () => {
    for (const scenario of ['repair', 'missing', 'readOnly', 'richText']) {
      const s = store(), writes = [], fields = documentStorageFields();
      const publication = { InternalName: 'ReporterPublication', EntityPropertyName: 'ReporterPublication', TypeAsString: 'Note',
        ReadOnlyField: scenario === 'readOnly', RichText: scenario === 'richText', AppendOnly: false };
      if (scenario === 'readOnly' || scenario === 'richText') { fields.push(publication); }
      s.preflight = async () => {};
      s.lists = async () => ['Solutions', 'Definitions', 'Runs', 'Documents'].map(suffix => ({
        Title: 'SIM' + suffix, Description: s.marker(), BaseTemplate: suffix === 'Solutions' || suffix === 'Runs' ? 100 : 101
      }));
      s.collection = async path => path.includes("getByTitle('SIMDocuments')") ? fields : [];
      s.request = async (path, method, json) => {
        const body = json && JSON.parse(json); writes.push({ path, method, body });
        if (scenario === 'repair' && path.includes("getByTitle('SIMDocuments')") &&
            body && body.parameters && body.parameters.SchemaXml.includes('Name="ReporterPublication"')) {
          fields.push(publication);
        }
      };
      s.connect = async () => true;
      if (scenario === 'repair') {
        await s.initialize(); await s.initialize();
        assert.strictEqual(fields.filter(field => field.InternalName === 'ReporterPublication').length, 1);
      } else {
        await assert.rejects(() => s.initialize(), scenario === 'richText' ? /plain-text/ : /ReporterPublication/);
      }
      assert(writes.every(write => write.method !== 'DELETE' && !/roleassignment|inheritance/i.test(write.path)));
    }
  });
};

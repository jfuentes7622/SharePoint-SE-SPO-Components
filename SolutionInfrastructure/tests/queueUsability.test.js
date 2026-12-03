'use strict';
module.exports = function ({ test, assert, load, e, solution, managerHarness, savedDefinition, buttonByLabel, htmlOf, uiStrings, target, dataDefinition }) {
  const React = require('react');
  const { ExistingListDataReader, existingListImportSource } = load('existingListData');
  const { sameContentWeb, ContentTransferWorkspace } = load('components/ContentTransferWorkspace');
  function manager(definition = dataDefinition()) {
    const component = managerHarness(definition, { documentsReady: true, environmentReady: true, environment: 'Dev' });
    component.state.stored = savedDefinition(definition);
    component.state.stored.currentRelease = e.newId();
    component.state.stored.draftVersion = '2.0';
    component.state.stored.currentReleaseVersion = '1.0';
    component.state.dataSetId = definition.dataSets && definition.dataSets[0].id;
    return component;
  }
  function report(component, kind = 'Data') {
    return { id: e.newId(), solutionId: component.state.design.id, target, operationKind: kind, status: 'Succeeded',
      source: 'snapshot', started: '2026-12-01T00:00:00Z', finished: '2026-12-01T00:01:00Z', operations: [] };
  }
  test('operation errors stay with the originating tab and solution while unscoped storage errors remain visible', async () => {
    const component = manager();
    component.state.tab = 'documents';
    await component.perform(async () => { throw new Error('Sharing failure'); });
    assert.strictEqual(component.visibleError(), 'Sharing failure');
    await component.selectTab('pages');
    assert.strictEqual(component.visibleError(), '');
    assert.strictEqual(component.state.error, 'Sharing failure');
    await component.selectTab('documents');
    assert.strictEqual(component.visibleError(), 'Sharing failure');
    component.state.design = { ...component.state.design, id: e.newId() };
    assert.strictEqual(component.visibleError(), '');
    component.state.errorContext = undefined;
    assert.strictEqual(component.visibleError(), 'Sharing failure');
  });
  test('late operation errors retain their original tab rather than blaming the newly selected workflow', async () => {
    const component = manager(); let reject;
    component.state.tab = 'data';
    const pending = component.perform(() => new Promise((resolve, fail) => { reject = fail; }));
    component.state.tab = 'pages'; reject(new Error('Data failed')); await pending;
    assert.strictEqual(component.visibleError(), '');
    assert.strictEqual(component.state.errorContext.tab, 'data');
  });
  test('completed data report opens a shared dialog with review-gated download and never appears beneath Pages', async () => {
    const component = manager(); const value = report(component);
    await component.perform(async () => { component.setState({ report: value }); });
    assert.strictEqual(component.state.historyReport.id, value.id);
    assert.strictEqual(component.state.historyReportExportReviewed, false);
    assert.strictEqual(buttonByLabel(component.renderRunReportDialog(), uiStrings.DownloadReport).props.disabled, true);
    component.state.historyReportExportReviewed = true;
    assert.strictEqual(buttonByLabel(component.renderRunReportDialog(), uiStrings.DownloadReport).props.disabled, false);
    assert(!component.renderReportLink('Pages'));
    assert(buttonByLabel(component.renderReportLink('Data'), uiStrings.RunViewReport));
    component.closeRunReport();
    assert.strictEqual(component.state.historyReport, undefined);
    assert.strictEqual(component.state.report.id, value.id);
    assert.strictEqual(component.state.stored.runId, '');
  });
  test('report dialog dismissal preserves a retained operation and cannot retry native writes', () => {
    const component = manager();
    const value = report(component); value.status = 'Failed';
    component.state.stored.runId = value.id; component.state.report = value;
    component.showRunReport(value); component.closeRunReport();
    assert.strictEqual(component.state.stored.runId, value.id);
    assert.strictEqual(component.state.report.status, 'Failed');
  });
  test('checking clean and dirty definitions never changes their bytes, saved state or editing availability after closing', async () => {
    for (const dirty of [false, true]) {
      const component = manager(solution());
      if (dirty) { component.state.design.description = 'Unpublished edit'; }
      const before = JSON.stringify(component.state.design), saved = JSON.stringify(component.state.stored.definition);
      await component.perform(() => component.checkDefinition());
      assert.strictEqual(JSON.stringify(component.state.design), before);
      assert.strictEqual(JSON.stringify(component.state.stored.definition), saved);
      assert.strictEqual(component.dirty(), dirty);
      assert.strictEqual(component.state.busy, false);
      component.state.definitionCheck = undefined;
      assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, dirty);
    }
  });
  test('publishing then dismissing confirmation and checking the definition restores clean file actions without another save', async () => {
    const component = manager(solution());
    component.mounted = true;
    component.props.store.publish = async stored => ({ ...stored, currentRelease: e.newId() });
    await component.publishSnapshot();
    assert.strictEqual(component.state.error, '');
    assert.strictEqual(component.state.snapshotPublished, true);
    assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, true);
    component.closeSnapshotDialog(false);
    await component.perform(() => component.checkDefinition());
    component.state.definitionCheck = undefined;
    assert.strictEqual(component.dirty(), false);
    assert.strictEqual(component.state.busy, false);
    assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, false);
  });
  test('definition check failure does not require a redundant save or leave clean file actions disabled', async () => {
    const component = manager(solution());
    component.state.design.pages = [{ id: 'bad' }];
    component.state.stored.definition = e.clone(component.state.design);
    await component.perform(() => component.checkDefinition());
    assert(component.state.definitionCheck.error);
    assert.strictEqual(component.dirty(), false);
    assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, false);
  });
  test('saved draft versions are distinguished from the published dataset snapshot before review', () => {
    const component = manager(); const markup = htmlOf(component.renderData());
    assert(markup.includes(uiStrings.DataUnpublishedChanges));
    assert(markup.includes(component.state.stored.currentRelease));
    component.state.stored.currentReleaseVersion = component.state.stored.draftVersion;
    assert(!htmlOf(component.renderData()).includes(uiStrings.DataUnpublishedChanges));
  });
  test('Files contains only document management and explicitly optional collapsed sharing, not migration execution', () => {
    const component = manager(solution());
    const tree = component.renderDocuments();
    assert(!htmlOf(tree).includes(uiStrings.MigrationTitle));
    const Publisher = load('components/ReporterDocumentPublisher').ReporterDocumentPublisher;
    const publisher = new Publisher({ store: {}, solutionId: component.state.design.id, contextKey: '', disabled: false,
      buttonDisplayMode: 'iconText', source: async () => component.state.design, execute: action => action() });
    const sharing = publisher.render();
    assert.strictEqual(sharing.type, 'details'); assert.strictEqual(sharing.props.open, undefined);
    assert(htmlOf(sharing).includes(uiStrings.ReporterDocumentsPublishTitle));
    assert(htmlOf(sharing).includes('not required'));
  });
  test('source-equivalent copy destinations are detected by native identity as well as normalized URL', () => {
    const source = { url: 'https://farm.example/sites/source', siteId: 'SITE', webId: 'WEB' };
    assert(sameContentWeb(source, { url: 'https://farm.example/sites/alias', siteId: 'site', webId: 'web' }));
    assert(sameContentWeb(source, { url: 'https://farm.example/sites/source/', siteId: 'other', webId: 'other' }));
    assert(!sameContentWeb(source, { url: target, siteId: 'site', webId: 'other' }));
  });
  test('content-transfer destination starts unselected and rejects a source-equivalent selection without changing authoring', async () => {
    const definition = solution();
    definition.resources[0].includeData = true;
    definition.resources[0].contentSource = { webUrl: target, siteId: 's', webId: 'w' };
    let targetLoads = 0;
    const props = { store: { webUrl: target, forTarget: async () => { targetLoads++; } }, stored: savedDefinition(definition),
      targets: [{ id: 'source', destination: { url: target, siteId: 's', webId: 'w' }, label: 'Source', environment: 'Dev' }],
      execute: action => action(), disabled: false, busy: false, dirty: false, buttonDisplayMode: 'iconText' };
    const panel = new ContentTransferWorkspace(props);
    panel.mounted = true; panel.setState = update => { panel.state = { ...panel.state, ...update }; };
    assert.strictEqual(panel.state.selected, '');
    await assert.rejects(() => panel.choose('source'), /Same As Source/);
    assert.strictEqual(targetLoads, 0); assert.strictEqual(props.store.webUrl, target);
    const markup = htmlOf(panel.render()); assert(markup.includes(uiStrings.ContentDestinationRequiredHelp));
  });
  test('transient busy changes do not invalidate content or produce unused-migration warnings', () => {
    for (const [module, name, extra] of [['ContentTransferPanel', 'ContentTransferPanel', {}], ['MigrationPanel', 'MigrationPanel', { dirty: false }]]) {
      const Panel = load('components/' + module)[name];
      const props = { store: { storageWebUrl: target, webUrl: target }, stored: savedDefinition(solution()),
        disabled: false, busy: false, buttonDisplayMode: 'text', ...extra };
      const panel = new Panel(props);
      panel.setState = update => { panel.state = { ...panel.state, ...update }; };
      panel.componentWillReceiveProps({ ...props, disabled: true, busy: true });
      assert.strictEqual(panel.state.message, '');
      panel.componentWillReceiveProps({ ...props, stored: { ...props.stored, currentRelease: e.newId() } });
      assert.strictEqual(panel.state.message, '');
    }
  });
  test('existing-list reader follows source list selection and produces portable values, not lookup IDs', async () => {
    const reads = [], listId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';
    const fields = [
      { InternalName: 'Title', Title: 'Title', TypeAsString: 'Text' },
      { InternalName: 'Department', Title: 'Department', TypeAsString: 'Lookup', LookupField: 'Code' },
      { InternalName: 'Tags', Title: 'Tags', TypeAsString: 'MultiChoice' },
      { InternalName: 'Owner', Title: 'Owner', TypeAsString: 'User' },
      { InternalName: 'Created', Title: 'Created', TypeAsString: 'DateTime', ReadOnlyField: true }
    ];
    const reader = new ExistingListDataReader({
      request: async path => {
        reads.push(path);
        return path.includes('/items?') ? { results: [{ Id: 51, Title: 'Position', Department: { Id: 999, Code: 'ENG' }, Tags: { results: ['One'] } }] } : { BaseTemplate: 100 };
      },
      collection: async () => fields
    });
    const page = await reader.page(listId, 50);
    assert.strictEqual(page.rows[0].values.Department, 'ENG');
    assert.deepStrictEqual(Array.from(page.rows[0].values.Tags), ['One']);
    assert(!('Owner' in page.rows[0].values)); assert(!('Created' in page.rows[0].values));
    assert(page.excluded.some(value => value.includes('Owner')));
    assert(reads.some(path => path.includes('Id gt 50') && path.includes('$top=50') && path.includes('$expand=Department')));
    const source = existingListImportSource(page.rows);
    assert.strictEqual(source.rows[0].Title, 'Position'); assert.strictEqual(source.csv, false);
    await assert.rejects(() => reader.page('../unsafe'), /Invalid source/);
    assert.throws(() => existingListImportSource([]), /Select between/);
    assert.throws(() => existingListImportSource([{ id: 1, values: { Title: 'x'.repeat(2000001) } }]), /2 MB/);
  });
  test('mapping selected existing records uses the existing import pipeline and cancel leaves the draft untouched', () => {
    const component = manager(); const base = e.clone(component.state.design);
    component.state.existingListImport = { base, datasetId: component.state.dataSetId, replace: false };
    assert.strictEqual(component.editable(), false);
    const before = JSON.stringify(component.state.design);
    component.state.existingListImport = undefined;
    assert.strictEqual(JSON.stringify(component.state.design), before);
    assert.strictEqual(component.editable(), true);
    const Designer = load('components/DataDesigner').DataDesigner;
    let selected;
    const designer = new Designer({ solution: component.state.design, dataset: component.state.design.dataSets[0], disabled: false,
      exportAllowed: false, onImportExisting: replace => { selected = replace; }, renderButton: (label, icon, action, disabled) =>
        React.createElement('button', { 'aria-label': label, onClick: action, disabled }) });
    designer.state.replace = true;
    buttonByLabel(designer.render(), uiStrings.DataImportExisting).props.onClick();
    assert.strictEqual(selected, true);
  });
  test('portable ZIP exports select the reviewed snapshot theme without changing the saved current release', async () => {
    for (const source of ['draft', 'current', 'historical']) {
      const component = manager(solution()), current = component.state.stored.currentRelease;
      component.state.solutionExport = { solutionId: component.state.stored.definition.id,
        draftEtag: component.state.stored.draftEtag, sources: [{ key: source }] };
      component.props.store.release = async () => ({ ...component.state.stored.definition, releaseId: current });
      component.props.store.publishedDefinition = async (stored, id) => ({ ...stored.definition, releaseId: id });
      component.props.store.packageContents = async definition => ({ solution: definition });
      let received;
      component.props.store.exportedPortableSettings = async (...args) => { received = args; throw new Error('Stopped before download'); };
      await component.exportSelection(source, 'zip', 'none', false, false, undefined, true);
      assert.deepStrictEqual(received, [component.state.stored, true, true, true,
        source === 'draft' ? undefined : source === 'current' ? current : 'historical']);
      assert.strictEqual(component.state.stored.currentRelease, current);
      assert.strictEqual(component.state.error, 'Stopped before download');
    }
  });
  test('portable settings review prevents file editing until its dialog is dismissed', () => {
    const component = manager(solution());
    component.state.portableSettingsOpen = true;
    assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, true);
    component.state.portableSettingsOpen = false;
    assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, false);
  });
  test('portable settings ZIP inclusion is explicit and resets the export acknowledgment when selected', () => {
    const Export = load('components/SolutionExportDialog').SolutionExportDialog; let received;
    const panel = new Export({ name: 'Example', sources: [{ key: 'draft', text: 'Draft' }], error: '',
      onExport: (...args) => { received = args; }, onCancel: () => {},
      renderButton: (label, icon, action, disabled) => React.createElement('button', { 'aria-label': label, onClick: action, disabled }) });
    panel.setState = update => { panel.state = { ...panel.state, ...update }; };
    assert.strictEqual(panel.state.portable, false);
    panel.state.portable = true; panel.state.reviewed = true;
    buttonByLabel(panel.render(), uiStrings.TransferExport).props.onClick();
    assert.deepStrictEqual(received, ['draft', 'zip', true]);
    panel.state.format = 'json';
    buttonByLabel(panel.render(), uiStrings.TransferExport).props.onClick();
    assert.deepStrictEqual(received, ['draft', 'json', false]);
  });
};

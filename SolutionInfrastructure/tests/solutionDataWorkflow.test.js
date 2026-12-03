'use strict';
module.exports = ({ test, assert, load, store, solution, e, htmlOf, managerHarness, savedDefinition,
  buttonByLabel, controlByLabel, uiStrings, target, dataDefinition, dataAdapterHarness, listId }) => {
  const React = require('react');
  const { ManagerDialog } = load('components/ManagerDialog');
  const markup = dialog => htmlOf(new ManagerDialog(dialog.props).render());
  function find(tree, predicate) {
    if (!tree || !tree.props) return [];
    return (predicate(tree) ? [tree] : []).concat(React.Children.toArray(tree.props.children).reduce((all, child) => all.concat(find(child, predicate)), []));
  }
  function manager() {
    const component = managerHarness(dataDefinition(), { environment: 'Dev', environmentReady: true });
    component.state.stored = savedDefinition(component.state.design);
    component.state.stored.currentRelease = 'release';
    component.state.dataSetId = 'countries';
    component.state.tab = 'data';
    return component;
  }
  function plan(component, action = 'Create', blockers = []) {
    const dataset = component.state.design.dataSets[0], row = dataset.rows[0];
    return { solution: e.clone(component.state.design), target, environment: 'Dev', blockers, excluded: [], productionSamples: false,
      operations: [{ datasetId: dataset.id, rowId: row.id, key: 'US', label: 'Countries / US', listId, itemId: action === 'Create' ? 0 : 7,
        etag: '"1"', action, values: e.clone(row.values), before: {} }], fingerprint: 'review' };
  }
  function reviewed(component, value = plan(component)) {
    component.setState({ dataReview: value, dataReviewContext: component.dataContextKey(), dataReviewOpen: true,
      dataAcknowledged: false, dataConfirmation: '', productionSamplesApproved: false });
    return value;
  }
  test('scoped inventory progress excludes unrelated fields/views while preserving collision metadata and cleanup dependencies', async () => {
    for (const cleanup of [false, true]) {
      const s = store(), definition = solution(), reads = [], progress = [];
      const related = { Id: listId, Title: definition.abbreviation + ' ' + definition.resources[0].name, BaseTemplate: 100,
        RootFolder: { ServerRelativeUrl: '/sites/test/Lists/Relevant' } };
      const unrelatedId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';
      s.lists = async () => [related, { ...related, Id: unrelatedId, Title: 'Unrelated', RootFolder: { ServerRelativeUrl: '/Lists/Other' } }];
      s.collection = async path => {
        reads.push(path);
        if (path.includes('/views?')) return [{ Id: 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb', Title: 'All Items', RowLimit: 30, ViewQuery: '' }];
        return [];
      };
      s.request = async () => ({ Items: { results: ['Title'] } });
      s.onProgress = value => progress.push(value);
      const inventory = await s.solutionInventory(definition, [{ resourceId: definition.resources[0].id, listId }], [], cleanup);
      assert.strictEqual(inventory.length, 2, 'Unrelated collision metadata is retained');
      const detailed = progress.filter(value => value.phase === 'fields' || value.phase === 'views');
      assert(detailed.length > 0);
      assert(detailed.every(value => !value.current.includes('Unrelated') && value.total === 1 && value.completed === 0));
      assert.strictEqual(progress[0].phase, 'inventoryMetadata');
      assert.strictEqual(progress[progress.length - 1].completed, 1);
      const unrelatedReads = reads.filter(path => path.includes(unrelatedId));
      assert.strictEqual(unrelatedReads.length, cleanup ? 1 : 0);
      if (cleanup) {
        assert(unrelatedReads[0].includes("$filter=TypeAsString eq 'Lookup'"));
        assert.strictEqual(progress.find(value => value.phase === 'lookupDependencies').current, 'Unrelated');
      }
    }
  });
  test('dataset export starts an independent scoped confirmation, validates the acknowledgment and preserves package review', async () => {
    const component = manager();
    assert(!htmlOf(component.renderData()).includes(uiStrings.ExportReview));
    const Designer = load('components/DataDesigner').DataDesigner;
    const designer = find(component.renderData(), node => node.type === Designer)[0];
    assert.strictEqual(designer.props.exportAllowed, true);
    designer.props.onExport();
    assert.strictEqual(component.state.dataExport.reviewed, false);
    assert.strictEqual(buttonByLabel(component.renderDatasetExportDialog(), uiStrings.DataExportRows).props.disabled, true);
    assert(markup(component.renderDatasetExportDialog()).includes(uiStrings.DataExportHelp));
    assert.throws(() => component.download('test.json', [], false, 'countries'), /review/i);
    let download;
    component.download = (name, value, resourceOnly, id) => { download = { name, value, resourceOnly, id }; };
    controlByLabel(component.renderDatasetExportDialog(), uiStrings.DataExportApprove).props.onChange({ currentTarget: { checked: true } });
    await buttonByLabel(component.renderDatasetExportDialog(), uiStrings.DataExportRows).props.onClick();
    assert.strictEqual(download.id, 'countries'); assert.strictEqual(download.value[0].Code, 'US');
    assert.strictEqual(component.state.exportReviewed, false);
    assert.strictEqual(component.state.dataExport, undefined);
  });
  test('dataset export acknowledgment is discarded on dataset, draft or target changes and Close never downloads', () => {
    for (const change of [
      c => { c.state.dataSetId = 'other'; }, c => { c.state.design.notes = 'changed'; },
      c => { c.props.store.webUrl += '/other'; }
    ]) {
      const component = manager();
      component.state.dataExport = { datasetId: 'countries', base: e.clone(component.state.design), context: component.dataContextKey(), reviewed: true };
      change(component); component.componentDidUpdate();
      assert.strictEqual(component.state.dataExport, undefined);
    }
    const component = manager(); let downloads = 0;
    component.download = () => { downloads++; };
    component.state.dataExport = { datasetId: 'countries', base: e.clone(component.state.design), context: component.dataContextKey(), reviewed: true };
    component.renderDatasetExportDialog().props.onClose();
    assert.strictEqual(downloads, 0); assert.strictEqual(component.state.dataExport, undefined);
    component.state.dataExport = { datasetId: 'countries', base: e.clone(component.state.design), context: component.dataContextKey(), reviewed: true };
    component.state.design.dataSets = [];
    assert.strictEqual(component.renderDatasetExportDialog(), undefined);
    component.componentDidUpdate();
    assert.strictEqual(component.state.dataExport, undefined);
  });
  test('published data review is a bounded shared dialog with collapsed unchanged rows and expandable change/value groups', () => {
    const component = manager(), value = plan(component);
    value.operations.push({ ...value.operations[0], rowId: 'unchanged', action: 'Skip' });
    reviewed(component, value);
    const dialog = component.renderDataReviewDialog();
    assert.strictEqual(dialog.props.className, 'sim-data-review-dialog');
    const groups = find(dialog, node => node.type === 'details');
    assert.strictEqual(groups.find(node => React.Children.toArray(node.props.children)[0].props.children[0] === uiStrings.DataActionCreate).props.open, true);
    assert.strictEqual(groups.find(node => React.Children.toArray(node.props.children)[0].props.children[0] === uiStrings.DataActionSkip).props.open, false);
    assert(!htmlOf(component.renderData()).includes('Countries / US'));
    const rendered = markup(dialog);
    assert(rendered.includes('sim-close-icon')); assert(rendered.includes('aria-modal="true"'));
    assert(rendered.includes(uiStrings.DataPublishedSnapshot));
    assert(rendered.includes(uiStrings.DataCurrentValues));
    dialog.props.onClose();
    assert.strictEqual(component.state.dataReviewOpen, false);
    assert.strictEqual(component.state.dataReview, value);
    buttonByLabel(component.renderData(), uiStrings.DataShowReview).props.onClick();
    assert.strictEqual(component.state.dataReviewOpen, true);
  });
  test('readiness gives actionable save, publish, destination and review guidance without enabling deployment prematurely', () => {
    const component = manager();
    component.state.stored = undefined;
    assert.strictEqual(component.dataReadiness().reviewReason, uiStrings.DataReadinessSave);
    component.state.stored = savedDefinition(component.state.design);
    assert.strictEqual(component.dataReadiness().reviewReason, uiStrings.DataReadinessPublish);
    component.state.stored.currentRelease = 'release';
    component.state.stored.draftVersion = '2.0'; component.state.stored.currentReleaseVersion = '1.0';
    assert.strictEqual(component.dataReadiness().reviewReason, uiStrings.DataReadinessPublish);
    component.state.stored.currentReleaseVersion = '2.0'; component.props.store.environmentReady = false;
    assert.strictEqual(component.dataReadiness().reviewReason, uiStrings.DataDeployEnvironmentRequired);
    component.props.store.environmentReady = true;
    assert.strictEqual(buttonByLabel(component.renderData(), uiStrings.DataReview).props.disabled, false);
    assert.strictEqual(component.dataReadiness().deployReason, uiStrings.DataDeployReviewRequired);
    assert(htmlOf(component.renderData()).includes(uiStrings.DataReadinessSnapshotHelp));
  });
  test('unchanged and blocked reviews disable and clear approvals and explain the next action without circular enablement', () => {
    for (const [action, blockers, reason] of [['Skip', [], uiStrings.DataReadinessUnchanged], ['Create', ['Infrastructure missing'], uiStrings.DataDeployBlocked]]) {
      const component = manager(); reviewed(component, plan(component, action, blockers));
      const checkbox = controlByLabel(component.renderDataReviewDialog(), uiStrings.DataConfirmReviewed);
      assert.strictEqual(checkbox.props.disabled, true); assert.strictEqual(checkbox.props.checked, false);
      component.setState({ dataAcknowledged: true, productionSamplesApproved: true, dataConfirmation: 'stale' });
      assert.strictEqual(component.state.dataAcknowledged, false); assert.strictEqual(component.state.dataConfirmation, '');
      assert.strictEqual(component.state.productionSamplesApproved, false);
      assert.strictEqual(component.dataReadiness().deployReason, reason);
    }
    const component = manager(); reviewed(component);
    const checkbox = controlByLabel(component.renderDataReviewDialog(), uiStrings.DataConfirmReviewed);
    assert.strictEqual(checkbox.props.disabled, false);
    checkbox.props.onChange({ currentTarget: { checked: true } });
    assert.strictEqual(component.dataReadiness().deployReason, '');
  });
  test('snapshot, destination and environment changes invalidate the data review and all approvals', () => {
    for (const change of [c => { c.state.stored.currentRelease = 'new-release'; },
      c => { c.props.store.webUrl += '/other'; }, c => { c.props.store.environment = 'Production'; }]) {
      const component = manager(); reviewed(component);
      component.state.dataAcknowledged = true; component.state.productionSamplesApproved = true;
      change(component); component.componentDidUpdate();
      assert.strictEqual(component.state.dataReview, undefined);
      assert.strictEqual(component.state.dataAcknowledged, false);
      assert.strictEqual(component.state.productionSamplesApproved, false);
    }
  });
  test('deployed records remain visible to capture and reconcile with app-created, app-changed and dataset-only keys', async () => {
    const h = dataAdapterHarness(), dataset = h.definition.dataSets[0];
    dataset.rows.push({ id: 'gb', values: { code: 'GB', '$title': 'United Kingdom' } },
      { id: 'missing', values: { code: 'FR', '$title': 'France' } });
    h.items[listId].push({ Id: 1, Code: 'US', Title: 'United States', Active: true },
      { Id: 2, Code: 'GB', Title: 'UK' }, { Id: 3, Code: 'CA', Title: 'Canada' });
    const before = JSON.stringify(h.definition);
    const review = await h.s.reviewDataCapture(h.stored, h.definition, 'countries');
    assert.strictEqual(review.items.length, 3); assert.strictEqual(review.reportedCount, 3);
    assert.strictEqual(review.datasetCount, 3); assert.strictEqual(review.site, target);
    assert.strictEqual(review.items.map(item => item.status).join(','), 'Unchanged,Changed,New');
    assert.strictEqual(review.datasetOnly[0].values.code, 'FR');
    assert.strictEqual(JSON.stringify(h.definition), before); assert.strictEqual(h.writes.length, 0);
  });
  test('capture comparison reads beyond 50 records and exposes no partial counts on page failures', async () => {
    const h = dataAdapterHarness();
    for (let id = 1; id <= 113; id++) h.items[listId].push({ Id: id, Code: 'K' + id, Title: 'Record ' + id });
    assert.strictEqual((await h.s.reviewDataCapture(h.stored, h.definition, 'countries')).items.length, 113);
    const request = h.s.request;
    h.s.request = (path, ...args) => path.includes('Id gt 50') ? Promise.reject(new Error('Page read failed')) : request(path, ...args);
    await assert.rejects(() => h.s.reviewDataCapture(h.stored, h.definition, 'countries'), /Page read failed/);
    assert.strictEqual(h.writes.length, 0);
  });
  test('capture distinguishes empty lists, permission/count mismatches, malformed responses and duplicate keys', async () => {
    const empty = dataAdapterHarness();
    assert.strictEqual((await empty.s.reviewDataCapture(empty.stored, empty.definition, 'countries')).items.length, 0);
    const request = empty.s.request;
    empty.s.request = async (path, ...args) => {
      const result = await request(path, ...args);
      if (path.includes('ItemCount')) result.ItemCount = 4;
      return result;
    };
    await assert.rejects(() => empty.s.reviewDataCapture(empty.stored, empty.definition, 'countries'), /reports 4 items.*no readable records/);
    const duplicate = dataAdapterHarness();
    duplicate.items[listId].push({ Id: 1, Code: 'US' }, { Id: 2, Code: 'us' });
    await assert.rejects(() => duplicate.s.reviewDataCapture(duplicate.stored, duplicate.definition, 'countries'), /duplicate matching keys/);
    const malformed = dataAdapterHarness(); const base = malformed.s.request;
    malformed.s.request = (path, ...args) => path.includes('/items?') ? Promise.resolve({ value: [] }) : base(path, ...args);
    await assert.rejects(() => malformed.s.reviewDataCapture(malformed.stored, malformed.definition, 'countries'), /Unexpected data capture response/);
  });
  test('capture uses portable lookup keys and excludes audit fields; explicit nulls are retained for review', async () => {
    const h = dataAdapterHarness(dataDefinition(true));
    h.items[listId].push({ Id: 7, Code: 'US', Title: 'United States' });
    h.items[h.stored.bindings[1].listId].push({ Id: 8, Code: 'NY', Title: 'New York', CountryId: 7, AuthorId: 999 });
    const review = await h.s.reviewDataCapture(h.stored, h.definition, 'states');
    assert.strictEqual(review.items[0].row.values.country, 'US');
    assert(!JSON.stringify(review).includes('Author'));
    h.items[h.stored.bindings[1].listId][0].Title = null;
    const cleared = await h.s.reviewDataCapture(h.stored, h.definition, 'states');
    assert.strictEqual(cleared.items[0].row.values.$title, null);
  });
  test('capture opens only after a complete read and retains existing dataset-only rows on explicit capture', async () => {
    const h = dataAdapterHarness();
    h.items[listId].push({ Id: 7, Code: 'CA', Title: 'Canada', Active: false });
    const component = manager(); component.state.stored = h.stored; component.state.design = h.definition;
    component.props.store.reviewDataCapture = (...args) => h.s.reviewDataCapture(...args);
    component.props.store.captureDataRows = (...args) => h.s.captureDataRows(...args);
    await buttonByLabel(component.renderData(), uiStrings.DataBrowse).props.onClick();
    assert.strictEqual(component.state.dataCaptureOpen, true);
    assert(markup(component.renderDataCaptureDialog()).includes('Dataset Only'));
    component.state.dataSelection = [7];
    await buttonByLabel(component.renderDataCaptureDialog(), uiStrings.DataCaptureSelected).props.onClick();
    assert.strictEqual(component.state.design.dataSets[0].rows.length, 2);
    assert(component.state.design.dataSets[0].rows.some(row => row.values.code === 'US'));
    assert.strictEqual(component.state.dataCapture, undefined);
    assert.strictEqual(component.dirty(), true); assert.strictEqual(h.writes.length, 0);
  });
  test('capture rejects source changes after comparison and leaves the draft unchanged', async () => {
    const h = dataAdapterHarness();
    h.items[listId].push({ Id: 7, Code: 'CA', Title: 'Canada', Active: false });
    const component = manager(); component.state.stored = h.stored; component.state.design = h.definition;
    component.props.store.reviewDataCapture = (...args) => h.s.reviewDataCapture(...args);
    component.props.store.captureDataRows = (...args) => h.s.captureDataRows(...args);
    await buttonByLabel(component.renderData(), uiStrings.DataBrowse).props.onClick();
    const before = JSON.stringify(component.state.design);
    h.items[listId][0].Title = 'Changed after review'; component.state.dataSelection = [7];
    await buttonByLabel(component.renderDataCaptureDialog(), uiStrings.DataCaptureSelected).props.onClick();
    assert.strictEqual(component.state.error, uiStrings.DataCaptureStale);
    assert.strictEqual(JSON.stringify(component.state.design), before);
  });
};

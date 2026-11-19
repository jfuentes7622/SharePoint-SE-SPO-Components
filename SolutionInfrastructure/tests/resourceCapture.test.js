module.exports = function ({ test, assert, e, load, store, solution, live, binding, field, liveField, fieldId, listId, viewId,
  columnCopyHarness, managerHarness, dialogHarness, htmlOf, uiStrings }) {
  const c = load('resourceCapture');
  const writes = h => h.events.filter(event => /^(POST:|MERGE:|DELETE:|write:)/.test(event));
  function sourceIdentity(s) {
    s.identity = async url => ({ url, siteId: listId, webId: viewId });
    return s;
  }
  test('copy, capture review and acceptance read schema only for selected native IDs, while full inventory remains available', async () => {
    const s = sourceIdentity(store()), reads = [], unrelated = '99999999-1111-2222-3333-123456789012';
    const design = solution(); design.resources = [];
    s.lists = async () => [unrelated, listId, viewId].map((id, index) => ({
      Id: id, Title: 'Source ' + index, Description: '', BaseTemplate: 100, EnableVersioning: true,
      RootFolder: { ServerRelativeUrl: '/sites/test/Lists/Source' + index }
    }));
    s.collection = async path => { reads.push(path); return []; };
    s.preflight = async () => {}; s.listSolutions = async () => []; s.existingClaim = async () => undefined;
    await s.captureResource(design, listId.toUpperCase(), []);
    assert.strictEqual(reads.length, 2); assert(reads.every(path => path.includes(listId)));
    reads.length = 0;
    const review = await s.reviewResourceCapture(design, [], [listId, viewId]);
    assert.strictEqual(reads.length, 4); assert(reads.every(path => !path.includes(unrelated)));
    reads.length = 0;
    await s.acceptResourceCapture(review, design, []);
    assert.strictEqual(reads.length, 4); assert(reads.every(path => !path.includes(unrelated)));
    reads.length = 0;
    await assert.rejects(() => s.inventory([]), /distinct/);
    await assert.rejects(() => s.inventory([listId, listId.toUpperCase()]), /distinct/);
    await assert.rejects(() => s.inventory([fieldId]), /no longer available/);
    assert.strictEqual(reads.length, 0);
    await s.inventory();
    assert(reads.some(path => path.includes(unrelated)));
  });
  test('copy excludes standard system columns quietly but warns about protected custom columns', async () => {
    const s = store();
    s.lists = async () => [{ Id: listId, Title: 'Source', Description: '', BaseTemplate: 100,
      EnableVersioning: true, RootFolder: { ServerRelativeUrl: '/sites/test/Lists/Source' } }];
    s.collection = async path => path.endsWith('/fields') ? [
      { Id: fieldId, InternalName: 'Created', Title: 'Created', TypeAsString: 'DateTime', ReadOnlyField: true,
        Hidden: false, FromBaseType: true, SchemaXml: '<Field Type="DateTime" Format="DateTime" />' },
      { Id: viewId, InternalName: '_PlatformField', Title: 'Platform Metadata', TypeAsString: 'Text',
        Hidden: true, FromBaseType: false, SchemaXml: '<Field SourceID="http://schemas.microsoft.com/sharepoint/v3" />' },
      { Id: listId, InternalName: 'BusinessMetadata', Title: 'Business Metadata', TypeAsString: 'Text',
        Hidden: true, FromBaseType: false, SchemaXml: '<Field SourceID="' + listId + '" />' }
    ] : [];
    const result = await s.captureResource(solution(), listId, []);
    assert.deepStrictEqual(result.systemColumns, ['Created', '_PlatformField', 'BusinessMetadata']);
    assert.strictEqual(result.warnings.length, 2);
    const columnWarning = result.warnings.find(value => value.includes('Business Metadata'));
    assert(columnWarning); assert(!columnWarning.includes('Created')); assert(!columnWarning.includes('_PlatformField'));
    assert(result.warnings.some(value => /ReadSecurity\/WriteSecurity.*unavailable/.test(value)));
    assert.strictEqual(result.resource.fields.length, 0);
  });
  test('copy places routine excluded columns in collapsed details, not a warning banner', () => {
    const Dialog = load('components/ResourceTransferDialog').ResourceTransferDialog;
    const design = solution();
    const dialog = dialogHarness(Dialog, { solution: design, source: design.resources[0], conflict: false,
      disabled: false, warnings: [], systemColumns: ['Created', 'Modified', '_PlatformField'], renderButton: () => undefined });
    let html = htmlOf(dialog.render());
    assert(html.includes('<details><summary>' + uiStrings.ResourceCaptureTechnicalDetails));
    assert(html.includes(uiStrings.ResourceCopyLimitations)); assert(!html.includes('sim-warning'));
    assert(!html.includes('<details open'));
    dialog.props.warnings = ['Custom business column could not be copied'];
    html = htmlOf(dialog.render());
    assert(/class="sim-warning"[^>]*><li>Custom business column/.test(html));
  });
  function captureHarness() {
    const h = columnCopyHarness('Text', []);
    sourceIdentity(h.s);
    h.s.listSolutions = async () => [];
    h.s.existingClaim = async () => undefined;
    const originalLoad = h.s.load.bind(h.s);
    h.s.load = async rowId => {
      const stored = await originalLoad(rowId);
      const file = h.reports[h.s.captureUrl(stored.definition.id)];
      return { ...stored, captures: file ? e.clone(file.captures) : [], captureEtag: file ? '"report"' : undefined };
    };
    const request = h.s.request.bind(h.s);
    h.s.request = async (path, method, body, etag) => {
      if (!method && path.includes('capture-') && path.includes('?$select=ETag')) { return { ETag: '"report"' }; }
      return request(path, method, body, etag);
    };
    return h;
  }
  test('native recapture is read-only, retains logical resource/field/view IDs and previews outside changes', async () => {
    const h = captureHarness();
    const desiredView = { id: 'main', title: 'Main', fields: ['ID', 'Status'], rowLimit: 100, query: '' };
    h.definition.resources[0].views = [desiredView];
    const b = JSON.parse(h.registry.Bindings); b[0].views.main = { id: viewId, name: 'Main' }; h.registry.Bindings = JSON.stringify(b);
    h.actual.views = [{ ...desiredView, id: viewId, title: 'Renamed Native View', defaultView: true, references: [] }];
    h.actual.fields[0].title = 'Updated outside Manager';
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.definition, h.saved.draftEtag); await h.refresh(); h.events.length = 0;
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    assert.strictEqual(review.blockers.length, 0); assert.strictEqual(writes(h).length, 0);
    const resource = review.definition.resources[0];
    assert.strictEqual(resource.id, 'requests'); assert.strictEqual(resource.fields[0].id, 'status'); assert.strictEqual(resource.views[0].id, 'main');
    assert.strictEqual(resource.views[0].title, 'Renamed Native View');
    assert.strictEqual(resource.titleOverride, h.actual.title);
    assert.strictEqual(resource.fields[0].title, 'Updated outside Manager');
    assert.deepStrictEqual(JSON.parse(JSON.stringify(resource.contentSource)), { webUrl: h.s.webUrl, siteId: listId, webId: viewId, listId,
      fields: { status: { id: fieldId, name: 'Status' } } });
    assert(review.changes.length);
    const draft = await h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings);
    assert.strictEqual(draft.resources[0].fields[0].id, 'status'); assert.strictEqual(writes(h).length, 0);
    assert.strictEqual(h.registry.RunId, '');
    await assert.rejects(h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings), /review changed/);
  });
  test('native recreation outside Manager keeps logical field identity and explicitly previews its new native GUID', async () => {
    const h = captureHarness();
    h.actual.fields[0].id = '99999999-1111-2222-3333-123456789012';
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    assert.strictEqual(review.definition.resources[0].fields[0].id, 'status');
    assert.strictEqual(review.registrations[0].binding.fields.status.id, h.actual.fields[0].id);
    assert(review.changes.some(change => change.label.includes('Native Registrations') && change.after.includes(h.actual.fields[0].id)));
  });
  test('recapture preserves reviewed management intent and does not classify legacy resources automatically', async () => {
    for (const intent of [undefined, 'managed', 'unmanaged']) {
      const h = captureHarness();
      const draft = e.clone(h.saved.definition);
      if (intent) { draft.resources[0].management = { intent }; }
      const review = await h.s.reviewResourceCapture(draft, h.saved.bindings, [listId], 'requests');
      assert.strictEqual(review.definition.resources[0].management && review.definition.resources[0].management.intent, intent);
      assert.strictEqual(writes(h).length, 0);
    }
  });
  test('capture rejects changed native schema, changed drafts and mutated review payloads before accepting anything', async () => {
    for (const change of ['site', 'draft', 'review']) {
      const h = captureHarness();
      const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
      const draft = e.clone(h.saved.definition);
      if (change === 'site') { h.actual.fields[0].title = 'Concurrent schema change'; }
      if (change === 'draft') { draft.notes = 'Concurrent draft edit'; }
      if (change === 'review') { review.definition.resources[0].description = 'Unreviewed edit'; }
      await assert.rejects(h.s.acceptResourceCapture(review, draft, h.saved.bindings), /changed/);
      assert.strictEqual(writes(h).length, 0);
    }
  });
  test('record count changes do not invalidate schema-only capture acceptance', async () => {
    const h = captureHarness();
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    h.actual.itemCount++;
    await h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings);
    assert.strictEqual(writes(h).length, 0);
  });
  test('related existing lists capture together with lookup targets and original names/URLs without copying native data', async () => {
    const s = sourceIdentity(store()); const design = solution(); design.resources = [];
    const first = live(); first.title = 'Existing Department'; first.url = '/sites/test/Lists/Department'; first.fields = [];
    const second = { ...e.clone(first), id: viewId, title: 'Existing Employee', url: '/sites/test/Lists/Employee' };
    const lookup = { ...liveField(field('Department', 'Lookup')), lookupList: first.id, lookupField: 'ID' };
    second.fields = [lookup];
    s.preflight = async () => {}; s.inventory = async () => [e.clone(first), e.clone(second)];
    s.listSolutions = async () => []; s.existingClaim = async () => undefined;
    s.request = async () => { throw new Error('Schema capture must not write native items'); };
    const review = await s.reviewResourceCapture(design, [], [first.id, second.id]);
    assert.strictEqual(review.blockers.length, 0);
    const department = review.definition.resources.find(resource => resource.titleOverride === first.title);
    const employee = review.definition.resources.find(resource => resource.titleOverride === second.title);
    assert.strictEqual(employee.fields[0].lookupResourceId, department.id);
    assert.strictEqual(department.url, 'Lists/Department'); assert.strictEqual(employee.url, 'Lists/Employee');
    assert.strictEqual(department.management.intent, 'unmanaged'); assert.strictEqual(employee.management.intent, 'unmanaged');
    assert.strictEqual(e.resourceTitle(design, employee), 'Existing Employee');
    const accepted = await s.acceptResourceCapture(review, design, []);
    assert.strictEqual(accepted.resources.find(resource => resource.id === department.id).contentSource.listId, first.id);
    const structure = e.clone(accepted); structure.resources.forEach(resource => delete resource.contentSource);
    const portable = JSON.stringify(structure);
    assert(!portable.includes(first.id)); assert(!portable.includes(second.id)); assert(!portable.includes(lookup.id));
  });
  test('system-column capture details are separate from actionable warnings and capture remains read-only', async () => {
    const h = captureHarness();
    h.actual.fields.push({ ...e.clone(h.actual.fields[0]), id: viewId, internalName: 'Created', title: 'Created', protected: true });
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    assert(review.systemColumns.some(entry => entry.columns.includes('Created')));
    assert(!review.warnings.some(value => /protected\/built-in|Only supported schema/.test(value)));
    assert(!review.definition.resources[0].fields.some(value => value.internalName === 'Created'));
    assert.strictEqual(writes(h).length, 0);
  });
  test('unsupported columns/views remain visible omissions and cannot silently erase existing managed definitions', async () => {
    const h = captureHarness();
    h.actual.fields[0].type = 'Calculated';
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    assert(review.warnings.some(value => /unsupported column/.test(value)));
    assert(review.blockers.some(value => /cannot be silently removed/.test(value)));
    await assert.rejects(h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings), /dependencies/);
    assert.strictEqual(writes(h).length, 0);
  });
  test('recapture reports dataset and registered page-view dependency blockers rather than dropping references', () => {
    const before = solution(); const after = e.clone(before);
    before.pages = [{ id: 'page', title: 'Dashboard', snapshot: { resources: [{ resourceId: 'requests', views: { main: viewId } }] } }];
    const blockers = c.captureDependencyBlockers(before, after);
    assert(blockers.some(value => /page Dashboard/.test(value)));
    const h = captureHarness();
    h.saved.definition.resources[0].fields[0].enforceUniqueValues = true;
    h.saved.definition.resources[0].fields[0].indexed = true;
    h.saved.definition.dataSets = [{ id: 'data', name: 'Data', resourceId: 'requests', purpose: 'sample',
      environments: ['Dev'], keyFieldId: 'status', lookupDataSets: {}, rows: [{ id: 'row1', values: { status: 'sample' } }] }];
    e.validateSolution(h.saved.definition);
    const missing = e.clone(h.saved.definition); missing.resources[0].fields = [];
    assert(c.captureDependencyBlockers(h.saved.definition, missing).some(value => /Dataset.*key column/.test(value)));
  });
  test('foreign claims and bindings, manager containers and unsupported templates cannot be captured', async () => {
    for (const scenario of ['claim', 'binding', 'storage', 'template']) {
      const h = captureHarness();
      if (scenario === 'claim') { h.s.existingClaim = async () => ({ solutionId: 'other', resourceId: 'other', listId }); }
      if (scenario === 'binding') {
        h.s.listSolutions = async () => [{ Id: 2 }];
        const request = h.s.request.bind(h.s);
        h.s.request = async (path, ...args) => path === h.s.registryPath(2) ?
          { SolutionId: 'other', Bindings: JSON.stringify(h.saved.bindings) } : request(path, ...args);
      }
      if (scenario === 'storage') { h.actual.description = '[SPS-SIM:1:SIM] Private storage'; }
      if (scenario === 'template') { h.actual.kind = 'unsupported'; }
      await assert.rejects(h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests'), /claimed|registered|ordinary/);
      assert.strictEqual(writes(h).length, 0);
    }
  });
  test('captured identities persist separately and execute as journaled metadata-only registration under Apply', async () => {
    const h = captureHarness(); h.actual.fields[0].title = 'Captured title';
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    const definition = await h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings);
    const stored = await h.s.save(definition, h.saved, [], review.registrations);
    assert.strictEqual(JSON.stringify(stored.captures), JSON.stringify(review.registrations));
    const reloaded = await h.s.load(stored.rowId); assert.deepStrictEqual(reloaded.captures, stored.captures);
    h.s.release = async () => ({ ...e.clone(stored.definition), releaseId: 'snapshot' });
    h.events.length = 0;
    const plan = await h.s.compare(reloaded, false);
    const issue = plan.issues.find(value => value.code === 'capture');
    const choice = await h.s.stagePlanResolution(reloaded, plan, issue.key, 'capture', false);
    assert.strictEqual(writes(h).length, 0);
    const report = await h.s.applyReviewedPlan(reloaded, plan, [choice], false, stored.definition.name, () => {});
    assert.strictEqual(report.status, 'Succeeded');
    assert(report.operations.some(operation => operation.key.startsWith('resolution:capture:') && operation.status === 'Succeeded'));
    assert(!h.events.some(event => /^(POST|MERGE|DELETE):.*\/web\/lists\(guid'/.test(event)));
    assert.strictEqual(h.registry.RunId, '');
    assert.strictEqual((await h.s.load(stored.rowId)).captures.length, 0);
  });
  test('live drift between capture staging and Apply still prevents registration writes', async () => {
    const h = captureHarness();
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    const stored = { ...h.saved, captures: review.registrations };
    const plan = await h.s.compare(stored, false);
    const issue = plan.issues.find(value => value.code === 'capture');
    const choice = await h.s.stagePlanResolution(stored, plan, issue.key, 'capture', false);
    h.actual.description = 'External drift'; h.events.length = 0;
    await assert.rejects(h.s.applyReviewedPlan(stored, plan, [choice], false, stored.definition.name, () => {}), /changed/);
    assert.strictEqual(writes(h).length, 0);
  });
  test('reverse-built unowned lists register in place without creating resources, renaming them or changing items', async () => {
    const h = captureHarness(); h.definition.resources = []; h.registry.Bindings = '[]';
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.definition, h.saved.draftEtag); await h.refresh(); h.events.length = 0;
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId]);
    assert.strictEqual(review.blockers.length, 0); assert.strictEqual(writes(h).length, 0);
    const draft = await h.s.acceptResourceCapture(review, h.saved.definition, h.saved.bindings);
    assert.strictEqual(draft.resources.length, 1);
    assert.strictEqual(draft.resources[0].titleOverride, h.actual.title);
    const stored = await h.s.save(draft, h.saved, [], review.registrations);
    h.s.release = async () => ({ ...e.clone(stored.definition), releaseId: 'snapshot' });
    const plan = await h.s.compare(stored, false);
    assert.strictEqual(plan.operations.length, 0);
    const choices = await h.s.stageCapturedRegistrations(stored, plan, false);
    assert.strictEqual(choices.length, 1); h.events.length = 0;
    const report = await h.s.applyReviewedPlan(stored, plan, choices, false, stored.definition.name, () => {});
    assert.strictEqual(report.status, 'Succeeded');
    assert.strictEqual(JSON.parse(h.registry.Bindings)[0].listId, listId);
    assert.strictEqual(h.actual.fields.length, 1); assert.strictEqual(h.actual.fields[0].internalName, 'Status');
    assert(!h.events.some(event => /^(POST|MERGE|DELETE):.*\/web\/lists\(guid'/.test(event)));
    assert(!h.events.some(event => /^POST:\/web\/lists$/.test(event)));
  });
  test('native capture state loads with scoped identity and rejects stale native file ETags', async () => {
    const h = captureHarness();
    const review = await h.s.reviewResourceCapture(h.saved.definition, h.saved.bindings, [listId], 'requests');
    const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const definition = h.saved.definition;
    const row = { Id: 1, SolutionId: definition.id, Bindings: JSON.stringify(h.saved.bindings), __metadata: { etag: '"row"' } };
    s.readDefinition = async () => ({ definition, etag: '"draft"' });
    s.collection = async () => [{ Name: 'capture-' + definition.id + '.json', ETag: '"capture"' }];
    let nativeEtag = '"capture"';
    s.request = async path => path === s.registryPath(1) ? row :
      path.endsWith('/$value') ? { solutionId: definition.id, target: s.webUrl, captures: review.registrations } : { ETag: nativeEtag };
    const loaded = await s.load(1);
    assert.strictEqual(loaded.captureEtag, '"capture"');
    assert.strictEqual(JSON.stringify(loaded.captures), JSON.stringify(review.registrations));
    nativeEtag = '"changed"'; await assert.rejects(s.load(1), /Capture registrations|capture registrations changed/);
  });
  test('forged recapture proposals cannot swap native containers or borrow fields from another list', async () => {
    const h = captureHarness(); const inventory = await h.s.inventory();
    const resource = h.saved.definition.resources[0];
    const proposal = c.captureRegistration(resource, inventory[0], h.s.webUrl, h.saved.bindings[0]);
    const swapped = e.clone(proposal); swapped.original.listId = viewId;
    assert.throws(() => c.captureBindings(h.saved.bindings, [swapped], inventory, h.s.webUrl), /changed/);
    const wrongField = e.clone(proposal); wrongField.binding.fields.status.id = viewId;
    assert.throws(() => c.captureBindings(h.saved.bindings, [wrongField], inventory, h.s.webUrl), /do not match/);
  });
  test('preserved titles validate and export while explicit copies use a new solution-named destination', () => {
    const design = solution(); const resource = design.resources[0]; resource.titleOverride = 'Native display name';
    assert.strictEqual(e.resourceTitle(design, resource), 'Native display name');
    assert.strictEqual(e.parseSolution(JSON.stringify(design)).resources[0].titleOverride, 'Native display name');
    const copy = e.copyResourceDefinition(design, resource, 'Copied', 'Lists/WFMCopied');
    assert.strictEqual(copy.titleOverride, undefined); assert.strictEqual(e.resourceTitle(design, copy), 'WFM Copied');
    resource.titleOverride = ''; assert.throws(() => e.validateSolution(design), /display name/);
  });
  test('capture review requires acknowledgment, shows omissions/differences and blocks unresolved dependencies', () => {
    const Dialog = load('components/ResourceCaptureDialog').ResourceCaptureDialog;
    const definition = solution(); const review = { definition, registrations: [{ resourceId: 'requests', binding: binding() }],
      blockers: [], warnings: ['Unsupported settings are not copied'], changes: [{ label: 'Status', before: 'Old', after: 'New' }] };
    const renderButton = (label, icon, action, disabled) => require('react').createElement('button', { disabled, onClick: action }, label);
    const dialog = dialogHarness(Dialog, { review, error: '', onAccept: () => {}, onCancel: () => {}, renderButton });
    let html = htmlOf(dialog.render());
    assert(html.includes('Unsupported settings')); assert(html.includes('Old')); assert(html.includes('New'));
    assert(html.includes(uiStrings.ResourceCaptureBefore)); assert(html.includes(uiStrings.ResourceCaptureAfter));
    assert(/<button disabled[^>]*>Accept into Draft/.test(html));
    dialog.state.acknowledged = true; html = htmlOf(dialog.render());
    assert(!/<button disabled[^>]*>Accept into Draft/.test(html));
    review.blockers = ['Dependent dataset must be resolved']; html = htmlOf(dialog.render());
    assert(/<button disabled[^>]*>Accept into Draft/.test(html));
  });
  test('capture technical details start collapsed while real omissions stay expanded', () => {
    const Dialog = load('components/ResourceCaptureDialog').ResourceCaptureDialog;
    const review = { definition: solution(), registrations: [], blockers: [],
      systemColumns: [{ title: 'ContactsList', columns: ['Created', 'Modified'] }],
      warnings: ['Excluded unsupported column: BusinessRule (Calculated)'], changes: [] };
    const dialog = dialogHarness(Dialog, { review, error: '', onAccept: () => {}, onCancel: () => {},
      renderButton: () => undefined });
    let html = htmlOf(dialog.render());
    assert(html.includes(uiStrings.ResourceCaptureScope));
    assert(html.includes('<details><summary>' + uiStrings.ResourceCaptureTechnicalDetails));
    assert(html.includes('ContactsList')); assert(html.includes('Created, Modified'));
    assert(/<details open[^>]*><summary>/.test(html)); assert(html.includes('BusinessRule'));
    review.warnings = []; html = htmlOf(dialog.render());
    assert(!html.includes('sim-warning')); assert(!/<details open/.test(html));
  });
  test('pending capture guards native names/URLs and keeps registration changes dirty until saved', () => {
    const component = managerHarness(solution());
    component.state.stored = { definition: e.clone(component.state.design), bindings: [], captures: [] };
    const b = binding(); b.fields.status = { id: fieldId, name: 'Status' };
    component.state.captures = [{ resourceId: 'requests', binding: b }];
    assert.strictEqual(component.dirty(), true); assert.strictEqual(component.isResourceBound('requests'), true);
    assert.strictEqual(component.isFieldBound('requests', 'status'), true);
  });
  test('operation progress names current reads and child operations without inventing percentages', async () => {
    const component = managerHarness(solution());
    let release; const pending = component.perform(() => new Promise(resolve => { release = resolve; }));
    component.props.store.onProgress({ phase: 'views', current: 'Workflow Audit / Events', completed: 2, total: 8 });
    assert.strictEqual(component.busyMessage(), uiStrings.Progressviews + ': Workflow Audit / Events (2/8)');
    component.props.store.onProgress({ phase: 'apply', current: 'Recreate Event Type', completed: 1, total: 3 });
    assert(component.busyMessage().includes('Recreate Event Type')); assert(!component.busyMessage().includes('%'));
    release(); await pending; assert.strictEqual(component.props.store.onProgress, undefined);
    assert.strictEqual(component.state.operationProgress, undefined);
  });
  test('no-change comparison prominently reports sync without empty tables, destructive warnings or authorization inputs', () => {
    const component = managerHarness(solution());
    component.state.plan = { target: 'https://example.test', solution: component.state.design, operations: [], blockers: [], warnings: ['Page deployment is separate'], issues: [] };
    const html = htmlOf(component.renderPlan());
    assert(html.includes(uiStrings.InfrastructureSyncedNoWork));
    assert(html.includes(uiStrings.InfrastructureSyncScope));
    assert(!html.includes('<table')); assert(!html.includes(uiStrings.CleanupWarning));
    assert(!html.includes(uiStrings.ApplyRequirements)); assert(!html.includes('<input')); assert(!html.includes(uiStrings.Acknowledge));
    assert(html.includes('Comparison Notes and Scope'));
  });
  test('pending resolutions, blockers and unreviewed security never claim there is nothing to apply', () => {
    for (const scenario of ['blocker', 'queued', 'security']) {
      const component = managerHarness(solution());
      component.state.stored = { definition: e.clone(component.state.design), bindings: [] };
      const plan = { target: 'https://example.test', solution: component.state.design, operations: [], blockers: [], warnings: [], issues: [] };
      component.state.plan = plan;
      if (scenario === 'blocker') { plan.blockers.push('Unreadable column'); }
      if (scenario === 'queued') { component.state.queuedResolutions = [{ action: 'keep', baseFingerprint: '', issue: { key: 'queued' } }]; }
      if (scenario === 'security') { plan.solution.security = { groups: [], profiles: [] }; }
      const html = htmlOf(component.renderPlan());
      assert(!html.includes(uiStrings.InfrastructureSyncedNoWork));
      if (scenario === 'security') { assert(html.includes(uiStrings.SecurityReviewRequired)); }
    }
  });
};

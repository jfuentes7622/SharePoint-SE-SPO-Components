'use strict';
module.exports = function ({ test, assert, load, e, store, solution, live, binding, liveField, target, executionHarness, newResourcesExecutionHarness }) {
  const model = load('managedColumns');
  const Store = load('SharePointStore').SharePointStore;
  const policyId = 'policy_12345678123412341234123456789012';
  const nativeId = '12345678-1234-1234-1234-123456789012';
  function policy() {
    const field = e.blankField();
    Object.assign(field, { id: policyId, internalName: 'Classification', title: 'Classification',
      type: 'Choice', choices: ['Public', 'Internal'], defaultValue: 'Internal' });
    return { formatVersion: 1, revision: 1, columns: [{ field, source: 'local', appliesTo: 'both' }] };
  }
  function native(column) {
    const field = column.field;
    return { Id: e.managedColumnNativeId(column), InternalName: field.internalName, Title: field.title,
      TypeAsString: field.type, Description: field.description || '', Required: field.required, Indexed: field.indexed,
      Choices: { results: field.choices }, DefaultValue: field.defaultValue, ReadOnlyField: false, Hidden: false, FromBaseType: false,
      EnforceUniqueValues: field.enforceUniqueValues === true,
      SchemaXml: e.fieldXml(field).replace('<Field ', '<Field ID="{' + e.managedColumnNativeId(column) +
        '}" SourceID="{aaaaaaaa-1111-2222-3333-123456789012}" ') };
  }
  test('managed policy overlays scope-specific columns without changing definitions and rejects identity/name collisions', () => {
    const raw = solution(); const before = JSON.stringify(raw); const p = policy();
    const library = e.blankResource(); library.id = 'documents'; library.name = 'Documents'; library.kind = 'library'; library.url = 'WFMDocuments';
    raw.resources.push(library);
    p.columns[0].appliesTo = 'library';
    const effective = model.managedColumnDefinition(raw, p);
    assert.strictEqual(effective.resources[0].fields.length, 0);
    assert.strictEqual(effective.resources[1].fields[0].id, policyId);
    raw.resources.pop(); assert.strictEqual(JSON.stringify(raw), before);
    raw.resources[0].fields = [Object.assign(e.blankField(), { internalName: 'classification' })];
    p.columns[0].appliesTo = 'both';
    assert.throws(() => model.managedColumnDefinition(raw, p), /conflicts with an ordinary/);
    raw.resources[0].fields[0].id = policyId;
    assert.throws(() => model.managedColumnDefinition(raw, p), /Reserved policy/);
  });
  test('managed policy additions, retirement and cleanup never delete centrally owned columns or bypass populated-content constraints', () => {
    const raw = solution(); const p = policy(); const actual = live(); const b = binding();
    const desired = model.managedColumnDefinition(raw, p);
    let plan = e.makePlan(desired, target, [actual], [b], true, p);
    assert(plan.operations.some(op => op.action === 'createField' && op.objectId === policyId));
    const field = Object.assign(liveField(p.columns[0].field), { id: nativeId });
    actual.fields = [field]; b.fields[policyId] = { id: nativeId, name: field.internalName };
    p.columns[0].retired = true;
    plan = e.makePlan(model.managedColumnDefinition(raw, p), target, [actual], [b], true, p);
    assert(!plan.operations.some(op => op.action === 'deleteField')); assert(plan.warnings.some(w => w.includes('Retained column')));
    p.columns[0].retired = false; p.columns[0].field.choices = ['Internal']; actual.itemCount = 3;
    plan = e.makePlan(model.managedColumnDefinition(raw, p), target, [actual], [b], false, p);
    assert(plan.blockers.some(message => /removed choices/.test(message)));
    assert(plan.issues.filter(issue => issue.objectId === policyId).every(issue => issue.kind === 'global'));
    actual.fields = []; p.columns[0].field.required = true;
    plan = e.makePlan(model.managedColumnDefinition(raw, p), target, [actual], [b], false, p);
    assert(plan.blockers.some(message => /reviewed backfill/.test(message)));
  });
  test('policy persistence uses central ETags, increments revisions and preserves immutable retired identities', async () => {
    const s = store(); let saved; let version = '"1"'; const current = policy();
    s.managedColumnPolicy = async () => ({ value: e.clone(current), etag: version });
    s.centralPreflight = async () => {};
    s.libraryUrl = '/sites/manager/Definitions';
    s.writeFile = async (url, value, etag) => { assert(url.endsWith('/managed-columns.json')); assert.strictEqual(etag, version); saved = value; };
    const next = e.clone(current); next.columns[0].field.choices.push('Restricted');
    await s.saveManagedColumnPolicy(next, version);
    assert.strictEqual(saved.revision, 2); assert.strictEqual(current.revision, 1);
    await assert.rejects(s.saveManagedColumnPolicy(next, '"stale"'), /changed/);
    const removed = e.clone(current); removed.columns = [];
    await assert.rejects(s.saveManagedColumnPolicy(removed, version), /Retire/);
    const changed = e.clone(current); changed.columns[0].field.type = 'Text'; changed.columns[0].field.choices = [];
    await assert.rejects(s.saveManagedColumnPolicy(changed, version), /identities and types/);
    const retired = e.clone(current); retired.columns[0].retired = true;
    await s.saveManagedColumnPolicy(retired, version); assert.strictEqual(saved.columns[0].retired, true);
    const reads = store(); reads.managedColumnPolicy = Store.prototype.managedColumnPolicy;
    reads.platformRecord = async () => ({ value: current, etag: version });
    assert.strictEqual((await reads.managedColumnPolicy()).value.revision, 1);
    reads.platformRecord = async () => ({ value: { ...current, unexpected: true }, etag: version });
    await assert.rejects(reads.managedColumnPolicy(), /Unsupported/);
  });
  test('site-column browsing is same-origin and paged, and missing destination definitions require sufficient schema and permissions', async () => {
    const s = store(); const p = policy(); const column = p.columns[0];
    column.source = 'site'; column.site = { webUrl: target, fieldId: nativeId };
    let reads = 0;
    const root = { url: target, siteId: 'site', webId: 'web' };
    s.identity = async () => root;
    s.transportRequest = async (url, path) => { reads++; return path.startsWith('/site/rootweb') ? { Url: target } : { results: [native(column)] }; };
    const choices = await s.managedSiteColumns(target);
    assert.strictEqual(choices[0].fieldId, nativeId);
    assert.strictEqual(choices[0].field.defaultValue, 'Internal');
    const before = reads;
    await assert.rejects(s.managedSiteColumns('https://other.example/sites/reference'), /origin/i);
    assert.strictEqual(reads, before);
    const raw = solution(); raw.releaseId = 'release1';
    const stored = { definition: raw, bindings: [binding()], currentRelease: 'release1' };
    s.preflight = async () => {}; s.release = async () => e.clone(raw); s.inventory = async () => [live()];
    s.managedColumnPolicy = async () => ({ value: p, etag: '"1"' });
    s.transportCollection = async () => [];
    const plan = await s.compare(stored, false);
    assert(plan.blockers.some(message => /effective permissions/.test(message)), plan.blockers.join('\n'));
    assert(plan.issues.some(issue => issue.kind === 'global' && issue.code === 'managedSiteColumn'));
    s.transportCollection = async () => [native(column)];
    for (const source of ['{aaaaaaaa-1111-2222-3333-123456789012}', 'incorrect-source']) {
      const actual = live();
      actual.fields = [{ ...liveField(column.field), id: nativeId, siteColumnSource: source }];
      s.inventory = async () => [actual];
      const reviewed = await s.compare(stored, false);
      assert.strictEqual(reviewed.blockers.length > 0, source === 'incorrect-source');
    }
  });
  test('site-column attachment preserves destination schema and SourceID and refuses silent GUID replacement', async () => {
    for (const wrongIdentity of [false, true]) {
      const s = store(); const p = policy(); const column = p.columns[0];
      column.source = 'site'; column.site = { webUrl: target, fieldId: nativeId };
      const row = native(column); const raw = model.managedColumnDefinition(solution(), p); const bindings = [binding()];
      s.assertClaim = async () => {};
      s.managedSiteColumnScope = async () => ({ url: target });
      s.transportCollection = async () => [row];
      s.identity = async () => ({ url: target });
      let writes = 0;
      s.request = async (path, method, body) => {
        if (method === 'POST') {
          writes++; assert.strictEqual(JSON.parse(body).parameters.SchemaXml, row.SchemaXml);
          return { ...row, Id: wrongIdentity ? '99999999-1111-2222-3333-123456789012' : nativeId };
        }
        return row;
      };
      const operation = { action: 'createField', resourceId: raw.resources[0].id, objectId: policyId };
      if (wrongIdentity) { await assert.rejects(s.executeOperation(operation, raw, bindings, p), /could not be verified/); }
      else { await s.executeOperation(operation, raw, bindings, p); assert.strictEqual(bindings[0].fields[policyId].id, nativeId); }
      assert.strictEqual(writes, 1);
    }
  });
  test('reviewed combined Apply includes policy columns without persisting them in the draft and repairs deletion on the next Apply', async () => {
    const h = executionHarness(); const s = h.s; const p = policy();
    h.actual.description = ''; const before = JSON.stringify(h.stored.definition);
    s.preflight = async () => {}; s.release = async () => e.clone(h.stored.definition);
    s.managedColumnPolicy = async () => ({ value: p, etag: '"1"' });
    s.compare = Store.prototype.compare; s.executeOperation = Store.prototype.executeOperation;
    s.assertClaim = async () => {};
    s.request = async (path, method, body) => {
      if (path.endsWith('/fields/createFieldAsXml')) {
        const schema = JSON.parse(body).parameters.SchemaXml;
        const column = p.columns.find(value => schema.includes(e.managedColumnNativeId(value)));
        h.events.push('native:create');
        h.actual.fields.push({ ...liveField(column.field), id: e.managedColumnNativeId(column) });
        return native(column);
      }
      if (path.includes('/fields(guid')) {
        return native(p.columns.find(value => path.endsWith("/fields(guid'" + e.managedColumnNativeId(value) + "')")));
      }
      return { Id: 1 };
    };
    s.checkpoint = async (stored, token, bindings) => { h.stored.bindings = e.clone(bindings); };
    s.load = async () => h.stored;
    for (let attempt = 0; attempt < 2; attempt++) {
      const plan = await s.compare(h.stored, false);
      assert.strictEqual(plan.blockers.length, 0);
      assert(plan.operations.some(operation => operation.objectId === policyId));
      const report = await s.applyReviewedPlan(h.stored, plan, [], false, h.stored.definition.name, () => {});
      assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(report.deferredApply.needsPublish, false);
      assert.strictEqual(JSON.stringify(h.stored.definition), before);
      if (!attempt) { h.actual.fields = []; }
    }
    assert.strictEqual(h.events.filter(event => event === 'native:create').length, 2);
    const department = e.blankField();
    Object.assign(department, { id: 'policy_99999999111122223333123456789012', internalName: 'Department', title: 'Department' });
    p.columns.push({ field: department, source: 'local', appliesTo: 'both' }); p.revision++;
    const expanded = await s.compare(h.stored, false);
    const additional = await s.applyReviewedPlan(h.stored, expanded, [], false, h.stored.definition.name, () => {});
    assert.strictEqual(additional.status, 'Succeeded'); assert.strictEqual(additional.managedColumns.revision, 2);
    assert.strictEqual(h.actual.fields.length, 2); assert.strictEqual(JSON.stringify(h.stored.definition), before);
    const approved = await s.compare(h.stored, false); p.revision++;
    await assert.rejects(s.applyReviewedPlan(h.stored, approved, [], false, h.stored.definition.name, () => {}), /Compare changed/);
  });
  test('recapture retains policy ownership without adding centrally managed columns to ordinary solution fields', async () => {
    const s = store(); const raw = solution(); const p = policy(); const actual = live(); const b = binding();
    actual.fields = [{ ...liveField(p.columns[0].field), id: nativeId }];
    b.fields[policyId] = { id: nativeId, name: 'Classification' };
    s.inventory = async () => [actual]; s.managedColumnPolicy = async () => ({ value: p, etag: '"1"' });
    const captured = await s.captureResource(raw, actual.id, [b]);
    assert.strictEqual(captured.resource.fields.length, 0);
    assert(captured.warnings.some(warning => warning.includes('Centrally managed column')));
    const registration = load('resourceCapture').captureRegistration(raw.resources[0], actual, target, b);
    assert.strictEqual(registration.binding.fields[policyId].id, nativeId);
  });
  test('new lists and libraries receive owned policy columns during their initial native Apply', async () => {
    const h = newResourcesExecutionHarness(2); const p = policy();
    p.columns[0].field.id = 'policy_99999999111122223333123456789012';
    const column = p.columns[0]; const row = native(column);
    const raw = e.clone(h.stored.definition);
    h.s.managedColumnPolicy = async () => ({ value: p, etag: '"1"' });
    h.s.compare = async () => e.makePlan(model.managedColumnDefinition(raw, p), target, h.actual, h.stored.bindings, false, p);
    const request = h.s.request.bind(h.s);
    h.s.request = async (path, method, body) => {
      if (path.endsWith('/fields/createFieldAsXml') && JSON.parse(body).parameters.SchemaXml.includes('Name="Classification"')) {
        const id = path.match(/lists\(guid'([^']+)'\)/)[1];
        h.actual.find(value => value.id === id).fields.push({ ...liveField(column.field), id: row.Id });
        return row;
      }
      if (path.endsWith("/fields(guid'" + row.Id + "')")) { return row; }
      return request(path, method, body);
    };
    const approved = await h.s.compare(h.stored, false);
    const report = await h.s.apply(h.stored, approved, false, raw.name, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.claims.length, 2);
    assert(h.actual.every(resource => resource.fields.some(field => field.internalName === 'Classification' && field.id === row.Id)));
    assert(h.checkpoints[h.checkpoints.length - 1].every(resource => resource.fields[column.field.id].id === row.Id));
    assert.strictEqual(JSON.stringify(h.stored.definition), JSON.stringify(raw));
  });
  test('policy changes during native Apply retain the run lock and never report the old policy as fully applied', async () => {
    const h = executionHarness(); const p = policy(); const effective = model.managedColumnDefinition(h.stored.definition, p);
    h.s.managedColumnPolicy = async () => ({ value: p, etag: '"1"' });
    const plan = e.makePlan(effective, target, [h.actual], h.stored.bindings, false, p);
    h.s.compare = async () => plan;
    h.s.executeOperation = async () => { p.revision++; };
    await assert.rejects(h.s.apply(h.stored, plan, false, h.stored.definition.name, () => {}), /policy changed.*Run lock retained/);
    assert(!h.events.some(event => event.startsWith('release:')));
  });
};

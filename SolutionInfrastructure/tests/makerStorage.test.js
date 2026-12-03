'use strict';
module.exports = function ({ test, assert, load, e, solution, binding, target, accessFixture, store }) {
  const { MakerStorage, makerProjection } = load('MakerStorage');
  const copy = value => JSON.parse(JSON.stringify(value));
  function fixture() {
    const source = { solution: solution(), bindings: [binding()], policy: { formatVersion: 1, revision: 0, columns: [] } };
    source.solution.releaseId = 'release1';
    const lists = [], calls = [];
    let serial = 0, permissionMode = 'read', failResource = false;
    const roles = [
      { Id: 1, Name: 'Limited Access', RoleTypeKind: 1, BasePermissions: { Low: '134287360', High: '48' } },
      { Id: 2, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '1', High: '0' } },
      { Id: 3, Name: 'Contribute', RoleTypeKind: 3, BasePermissions: { Low: '15', High: '0' } },
      { Id: 5, Name: 'Full Control', RoleTypeKind: 5, BasePermissions: { Low: '4294967295', High: '2147483647' } }
    ];
    const matchList = path => {
      const title = path.match(/getByTitle\('([^']+)'\)/);
      const guid = path.match(/lists\(guid'([^']+)'\)/);
      const list = title ? lists.find(row => row.Title === decodeURIComponent(title[1])) : guid ? lists.find(row => row.Id === guid[1]) : undefined;
      if (!list) throw new Error('Unmocked list ' + path);
      return list;
    };
    const transport = {
      manageLists: async () => {}, managePermissions: async () => {}, validateRole: () => {},
      collection: async path => {
        calls.push({ path, method: 'GET' });
        if (path.startsWith('/web/roledefinitions?')) return copy(roles);
        if (path.startsWith('/web/lists?')) {
          const title = path.match(/Title eq '([^']+)'/);
          return lists.filter(row => !title || row.Title === decodeURIComponent(title[1])).map(copy);
        }
        const list = matchList(path);
        if (path.endsWith('/fields')) return copy(list.fields);
        if (path.includes('/roleassignments?')) return [{ RoleDefinitionBindings: { results: [copy(roles[permissionMode === 'read' ? 1 : 2])] } }];
        if (path.includes('/items?$select=Id,HasUniqueRoleAssignments')) {
          return list.items.map(item => ({ Id: item.Id, HasUniqueRoleAssignments: item.HasUniqueRoleAssignments === true }));
        }
        if (path.includes('/items?')) {
          const filter = path.split('$filter=')[1] || '';
          const conditions = [], expression = /([A-Za-z0-9_]+) eq '([^']*)'/g;
          let condition;
          while ((condition = expression.exec(filter))) { conditions.push(condition); }
          return list.items.filter(item => conditions.every(condition => item[condition[1]] === decodeURIComponent(condition[2]))).map(copy);
        }
        throw new Error('Unmocked collection ' + path);
      },
      request: async (path, method = 'GET', body, etag) => {
        const data = body ? JSON.parse(body) : undefined;
        calls.push({ path, method, data, etag });
        if (path === '/web/lists' && method === 'POST') {
          const list = Object.assign({}, data, { Id: '00000000-0000-0000-0000-' + String(++serial).padStart(12, '0'),
            ReadSecurity: 1, WriteSecurity: 1, HasUniqueRoleAssignments: true,
            ListItemEntityTypeFullName: 'SP.Data.MakerListItem', fields: [], items: [] });
          lists.push(list); return copy(list);
        }
        const list = matchList(path);
        if (path.endsWith('?$select=HasUniqueRoleAssignments')) return { HasUniqueRoleAssignments: list.HasUniqueRoleAssignments };
        if (path.endsWith('/fields/createFieldAsXml')) {
          const xml = data.parameters.SchemaXml, name = xml.match(/ Name="([^"]+)"/)[1], type = xml.match(/ Type="([^"]+)"/)[1];
          list.fields.push({ InternalName: name, EntityPropertyName: name, TypeAsString: type, ReadOnlyField: false,
            RichText: false, AppendOnly: false, Indexed: xml.includes('Indexed="TRUE"'), EnforceUniqueValues: xml.includes('EnforceUniqueValues="TRUE"') });
          return {};
        }
        if (path.endsWith('/items') && method === 'POST') {
          if (failResource && data.RecordType === 'resource') throw new Error('Simulated resource write failure');
          const unique = list.fields.filter(field => field.EnforceUniqueValues);
          if (unique.some(field => list.items.some(item => item[field.InternalName] === data[field.InternalName]))) throw new Error('Duplicate unique key');
          const item = Object.assign({}, data, { Id: ++serial, __metadata: { etag: '"1"' } });
          list.items.push(item); return copy(item);
        }
        const itemMatch = path.match(/\/items\((\d+)\)$/);
        if (itemMatch && method === 'MERGE') {
          const item = list.items.find(row => row.Id === Number(itemMatch[1]));
          if (!item || item.__metadata.etag !== etag) throw new Error('412 stale ETag');
          const version = Number(item.__metadata.etag.replace(/"/g, '')) + 1;
          Object.assign(item, data, { __metadata: { etag: '"' + version + '"' } }); return {};
        }
        throw new Error('Unmocked request ' + method + ' ' + path);
      }
    };
    const storage = new MakerStorage(transport, target, 'SIM', source.solution.id, async () => copy(source));
    return { storage, source, lists, calls, transport, roles, setPermission: value => { permissionMode = value; },
      failResource: value => { failResource = value; } };
  }
  async function initialized() {
    const h = fixture(); await h.storage.initialize(); return h;
  }
  test('Maker projection exports only published resource schema, destination bindings and policy fields, never private content', () => {
    const h = fixture();
    h.source.solution.notes = 'PRIVATE-NOTES'; h.source.solution.owner = 'PRIVATE-OWNER';
    h.source.solution.dataSets = [{ rows: [{ values: { password: 'PRIVATE-BUSINESS-ROW' } }] }];
    h.source.solution.pages = [{ canvas: 'PRIVATE-CANVAS' }];
    h.source.solution.resources[0].contentSource = { webUrl: 'https://private.example/sites/PRIVATE-SOURCE',
      siteId: binding().listId, webId: binding().listId, listId: binding().listId, fields: {} };
    const field = Object.assign(e.blankField(), { id: 'policy_12345678123412341234123456789012',
      internalName: 'Classification', title: 'Classification', type: 'Choice', choices: ['Public', 'Internal'] });
    h.source.policy = { formatVersion: 1, revision: 1, columns: [{ field, source: 'local', appliesTo: 'both' }] };
    const result = makerProjection(h.source, target), encoded = JSON.stringify(result);
    for (const secret of ['PRIVATE-NOTES', 'PRIVATE-OWNER', 'PRIVATE-BUSINESS-ROW', 'PRIVATE-CANVAS', 'PRIVATE-SOURCE']) assert(!encoded.includes(secret));
    assert(result.resources[0].fields.some(value => value.internalName === 'Classification'));
    assert(result.resources[0].fields.find(value => value.internalName === 'ID').readOnly);
    assert.strictEqual(result.resources[0].listId, binding().listId);
    assert.strictEqual(h.source.solution.resources[0].fields.length, 0);
    delete h.source.solution.releaseId;
    assert.throws(() => makerProjection(h.source, target), /Publish/);
  });
  test('Maker storage initializes missing fields without deleting settings and rejects unrelated or incompatible lists', async () => {
    const h = await initialized(); assert.strictEqual(h.lists.length, 2);
    assert((await h.storage.status()).ready);
    h.lists[0].items.push({ Id: 100, SettingsJson: 'keep' });
    h.lists[0].fields.pop();
    await h.storage.initialize();
    assert.strictEqual(h.lists[0].items[0].SettingsJson, 'keep');
    assert((await h.storage.status()).ready);
    h.lists[0].Description = 'unrelated';
    await assert.rejects(h.storage.initialize(), /ownership/);
    h.lists[0].Description = h.lists[1].Description;
    h.lists[0].fields[0].EntityPropertyName = 'constructor';
    await assert.rejects(h.storage.status(), /incompatible/);
  });
  test('Maker metadata publishes a verified manifest after resources and leaves current metadata intact on failed exports', async () => {
    const h = await initialized(), projection = await h.storage.previewMetadata();
    await assert.rejects(h.storage.publication(), /Publish Maker/);
    const first = await h.storage.publishMetadata(projection);
    assert.strictEqual(first.resourceCount, 1);
    assert.strictEqual((await h.storage.publication()).publicationId, first.publicationId);
    assert(h.lists[1].items.find(row => row.Id === first.resourceItemIds[0]).RecordType === 'resource');
    h.failResource(true);
    await assert.rejects(h.storage.publishMetadata(projection), /Simulated/);
    assert.strictEqual((await h.storage.publication()).publicationId, first.publicationId);
    h.failResource(false); h.setPermission('write');
    await assert.rejects(h.storage.publishMetadata(projection), /Unsafe/);
    h.setPermission('read'); h.source.solution.releaseId = 'new-release';
    await assert.rejects(h.storage.publishMetadata(projection), /stale/);
  });
  test('Maker configurations roundtrip JSON with exact ETags, reject stale writes and validate resource/publication identity', async () => {
    const h = await initialized();
    const publication = await h.storage.publishMetadata(await h.storage.previewMetadata());
    const value = { configurationId: 'grid-1', resourceId: h.source.solution.resources[0].id, controlType: 'Grid',
      schemaVersion: 1, metadataPublicationId: publication.publicationId, settings: { columns: ['Title'], pageSize: 20 } };
    const first = await h.storage.saveConfiguration(value, '');
    assert.strictEqual(first.etag, '"1"'); assert.deepStrictEqual(copy(first.value), value);
    value.settings.pageSize = 30;
    const second = await h.storage.saveConfiguration(value, first.etag);
    assert.strictEqual(second.etag, '"2"');
    await assert.rejects(h.storage.saveConfiguration(value, first.etag), /changed/);
    assert(!h.calls.some(call => call.method === 'MERGE' && call.etag === '*'));
    await assert.rejects(h.storage.saveConfiguration({ ...value, resourceId: 'missing' }, second.etag), /Select a resource/);
    await h.storage.publishMetadata(await h.storage.previewMetadata());
    await assert.rejects(h.storage.saveConfiguration(value, second.etag), /metadata changed/);
    assert.strictEqual((await h.storage.readConfiguration('grid-1')).value.settings.pageSize, 30);
  });
  test('Maker configuration rejects corrupt JSON, unsafe settings and oversized metadata without silent defaults or truncation', async () => {
    const h = await initialized();
    const publication = await h.storage.publishMetadata(await h.storage.previewMetadata());
    const value = { configurationId: 'grid-1', resourceId: h.source.solution.resources[0].id, controlType: 'Grid',
      schemaVersion: 1, metadataPublicationId: publication.publicationId, settings: { note: 'x'.repeat(56000) } };
    await assert.rejects(h.storage.saveConfiguration(value, ''), /55,000/);
    value.settings = JSON.parse('{"__proto__":{"bad":true}}');
    await assert.rejects(h.storage.saveConfiguration(value, ''), /unsafe/);
    value.settings = {}; await h.storage.saveConfiguration(value, '');
    h.lists[0].items[0].SettingsJson = '{bad';
    await assert.rejects(h.storage.readConfiguration('grid-1'), /JSON|Unexpected/);
    h.source.solution.resources[0].fields = Array.from({ length: 60 }, (_, index) => Object.assign(e.blankField(),
      { internalName: 'Column' + index, title: 'Column' + index, description: 'x'.repeat(900) }));
    assert.throws(() => makerProjection(h.source, target), /55,000/);
  });
  test('reviewed Maker access uses native Read versus Contribute and refuses changed grants or metadata before setup', async () => {
    const h = fixture(), access = accessFixture();
    // Reuse the actual access planner's native ACL fixture; schema repair is exercised above.
    h.transport.collection = async path => {
      if (path.startsWith('/web/roledefinitions?')) return h.roles;
      if (path.startsWith('/web/lists?')) return [];
      return access.transport.collection(path);
    };
    h.transport.request = access.transport.request;
    const review = await h.storage.review([]);
    assert.strictEqual(review.access.scopes.length, 2);
    assert(review.access.scopes.every(scope => !scope.id));
    h.source.solution.releaseId = 'changed-release';
    await assert.rejects(h.storage.apply(review), /changed/);
    await assert.rejects(h.storage.apply(review), /Review/);
  });
  test('Maker reviewed initialization grants only selected Makers Contribute on settings and Read on metadata, retaining administrator', async () => {
    const h = fixture(), access = accessFixture(), request = h.transport.request, collection = h.transport.collection;
    access.roles[0].BasePermissions.High = '2147483647';
    access.roles.push({ Id: 103, Name: 'Contribution', RoleTypeKind: 3, BasePermissions: { Low: '15', High: '0' } });
    h.roles.splice(0, h.roles.length, ...access.roles);
    h.transport.collection = async path => {
      if (path.startsWith('/web/roledefinitions?') || path.includes('/roleassignments?') ||
          path.includes('/items?$select=Id,HasUniqueRoleAssignments')) return access.transport.collection(path);
      if (path.startsWith('/web/lists?')) return (await collection(path)).map(list =>
        Object.assign(list, { HasUniqueRoleAssignments: access.scopes[list.Id].unique }));
      return collection(path);
    };
    h.transport.request = async (path, method = 'GET', body, etag) => {
      if (path === '/web/lists' && method === 'POST') {
        const list = await request(path, method, body, etag);
        access.scopes[list.Id] = { unique: false, grants: { 99: [106] }, children: [], nav: false };
        return list;
      }
      if (path.includes('/fields/createFieldAsXml')) return request(path, method, body, etag);
      return access.transport.request(path, method, body, etag);
    };
    const review = await h.storage.review(access.selected);
    await h.storage.apply(review);
    assert.deepStrictEqual(access.scopes[h.lists[0].Id].grants, { 1: [105], 2: [103] });
    assert.deepStrictEqual(access.scopes[h.lists[1].Id].grants, { 1: [105], 2: [102] });
    assert(access.scopes[h.lists[0].Id].unique && access.scopes[h.lists[1].Id].unique);
    assert(!access.writes.some(write => access.lists.some(list => write.path.includes(list.Id))));
  });
  test('Maker storage factory uses native destination transport and reloads the published source before each review', async () => {
    const s = store(), native = [], draft = solution();
    let latest = { rowId: 7, definition: draft, bindings: [binding()], runId: '' };
    s.load = async rowId => { assert.strictEqual(rowId, 7); return latest; };
    s.release = async stored => ({ ...stored.definition, releaseId: 'release1' });
    s.collection = async path => { native.push(path); return []; };
    s.centralCollection = async () => { throw new Error('Maker native requests must not use central storage'); };
    const maker = s.makerStorage(latest);
    assert.strictEqual(maker, s.makerStorage(latest));
    assert(!(await maker.status()).ready);
    assert.strictEqual(native.length, 2);
    assert.strictEqual((await maker.previewMetadata()).resources[0].listId, binding().listId);
    latest = { ...latest, bindings: [] };
    assert.strictEqual((await maker.previewMetadata()).resources[0].listId, undefined);
    latest = { ...latest, runId: 'active' };
    await assert.rejects(maker.previewMetadata(), /execution is active/);
  });
  test('Maker panel discards late metadata responses when its solution context changes', async () => {
    const Panel = load('components/MakerStoragePanel').MakerStoragePanel;
    let complete, pending;
    const storage = { previewMetadata: () => new Promise(resolve => { complete = resolve; }) };
    const first = { store: { makerStorage: () => storage }, stored: { definition: solution() },
      execute: action => { pending = action(); return pending; } };
    const panel = new Panel(first);
    panel.setState = update => { panel.state = { ...panel.state, ...update }; };
    panel.componentDidMount();
    panel.run(async (maker, current) => {
      const projection = await maker.previewMetadata();
      if (current()) panel.setState({ projection });
    });
    panel.componentWillReceiveProps({ ...first, stored: { definition: solution() } });
    complete({ releaseId: 'late' }); await pending;
    assert.strictEqual(panel.state.projection, undefined);
    panel.componentWillUnmount();
  });
};

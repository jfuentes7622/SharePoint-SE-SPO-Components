'use strict';
module.exports = function ({ test, assert, load, e, solution, binding, target }) {
  const { SharedMakerStorage, sharedMakerScopeKey } = load('SharedMakerStorage');
  const { MakerStorage, makerProjection } = load('MakerStorage');
  const themes = load('themes');
  const copy = value => JSON.parse(JSON.stringify(value));
  function fixture() {
    const calls = [], lists = [];
    let serial = 6000, failRecord, failAfterRecord, loseMergeResponse, corruptReadback, beforeMerge, actingUser = 10;
    const roles = [
      { Id: 1, Name: 'Limited Access', RoleTypeKind: 1, BasePermissions: { Low: '134287360', High: '48' } },
      { Id: 2, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '1', High: '0' } },
      { Id: 3, Name: 'Contribute', RoleTypeKind: 3, BasePermissions: { Low: '15', High: '0' } },
      { Id: 5, Name: 'Full Control', RoleTypeKind: 5, BasePermissions: { Low: '4294967295', High: '2147483647' } }
    ];
    const native = id => ({ Id: id, LoginName: 'user' + id, Title: 'User ' + id, PrincipalType: 1 });
    const principal = id => ({ id, loginName: 'user' + id, title: 'User ' + id, kind: 'user', webUrl: target });
    const grant = (id, role) => ({ PrincipalId: id, Member: { Title: 'User ' + id }, RoleDefinitionBindings: { results: [copy(roles.find(row => row.Id === role))] } });
    const selected = path => {
      const title = path.match(/getByTitle\('([^']+)'\)/), guid = path.match(/lists\(guid'([^']+)'\)/);
      const list = lists.find(row => title ? row.Title === decodeURIComponent(title[1]) : guid && row.Id === guid[1]);
      if (!list) throw new Error('Unmocked list ' + path);
      const item = path.match(/\/items\((\d+)\)/);
      return { list, scope: item ? list.folders.find(row => row.ListItemAllFields.Id === Number(item[1])) ||
        list.items.find(row => row.Id === Number(item[1])) : list };
    };
    const filter = (items, path) => {
      const conditions = [], expression = /([A-Za-z0-9_]+) eq '([^']*)'/g;
      let match;
      while ((match = expression.exec(path.split('$filter=')[1] || ''))) conditions.push(match);
      return items.filter(item => conditions.every(value => item[value[1]] === decodeURIComponent(value[2])));
    };
    const transport = {
      manageLists: async () => { calls.push({ manageLists: true }); },
      managePermissions: async path => { calls.push({ managePermissions: path }); },
      validateRole: () => {},
      collection: async path => {
        calls.push({ path, method: 'GET' });
        if (path.startsWith('/web/roledefinitions?')) return copy(roles);
        if (path.startsWith('/web/lists?')) return copy(filter(lists, path));
        const { list, scope } = selected(path);
        if (path.endsWith('/fields')) return copy(list.fields);
        if (path.includes('/rootFolder/folders?')) return copy(filter(list.folders, path));
        if (path.includes('/roleassignments?')) return copy(scope.grants);
        if (path.includes('/items?')) {
          const rows = path.includes('Id,HasUniqueRoleAssignments') ? list.items.concat(list.folders.map(folder => ({
            Id: folder.ListItemAllFields.Id, HasUniqueRoleAssignments: folder.HasUniqueRoleAssignments
          }))) : list.items;
          const result = copy(filter(rows, path));
          if (corruptReadback) corruptReadback(result, path);
          return result;
        }
        throw new Error('Unmocked collection ' + path);
      },
      request: async (path, method = 'GET', body, etag) => {
        const data = body ? JSON.parse(body) : undefined;
        calls.push({ path, method, data, etag });
        if (path === '/web/currentuser') return native(10);
        if (path === '/web?$select=Url') return { Url: target };
        const user = path.match(/\/web\/siteusers\/getbyid\((\d+)\)/);
        if (user) return native(Number(user[1]));
        if (path === '/web/ensureuser') return native(Number(data.logonName.replace('user', '')));
        const { list, scope } = selected(path);
        if (path.includes('?$select=HasUniqueRoleAssignments')) return { HasUniqueRoleAssignments: scope.HasUniqueRoleAssignments };
        if (path.endsWith('/fields/createFieldAsXml')) {
          const xml = data.parameters.SchemaXml, name = xml.match(/ Name="([^"]+)"/)[1], type = xml.match(/ Type="([^"]+)"/)[1];
          list.fields.push({ InternalName: name, EntityPropertyName: name, TypeAsString: type, ReadOnlyField: false,
            RichText: false, AppendOnly: false, Indexed: xml.includes('Indexed="TRUE"'), EnforceUniqueValues: xml.includes('EnforceUniqueValues="TRUE"') });
          return {};
        }
        if (path.includes('/rootFolder/folders/add')) {
          const name = path.match(/url='([^']+)'/)[1];
          list.folders.push({ Name: name, ServerRelativeUrl: list.RootFolder.ServerRelativeUrl + '/' + name,
            ListItemAllFields: { Id: ++serial }, HasUniqueRoleAssignments: false, grants: copy(list.grants) });
          return {};
        }
        if (path.endsWith('/AddValidateUpdateItemUsingPath')) {
          const fields = {};
          data.formValues.forEach(value => { fields[value.FieldName] = value.FieldName === 'SchemaVersion' ? Number(value.FieldValue) : value.FieldValue; });
          if (fields.RecordType === failRecord) throw new Error('Simulated append failure');
          if (list.items.some(item => item.LookupKey === fields.LookupKey)) throw new Error('Duplicate unique lookup');
          if (fields.ConfigurationId && list.items.some(item => item.ConfigurationId === fields.ConfigurationId)) throw new Error('Duplicate global ConfigurationId');
          list.items.push(Object.assign(fields, { Id: ++serial, __metadata: { etag: '"1"' },
            FileDirRef: data.listItemCreateInfo.FolderPath.DecodedUrl, HasUniqueRoleAssignments: false }));
          if (fields.RecordType === failAfterRecord) { failAfterRecord = undefined; throw new Error('Simulated response loss after append'); }
          return { results: [{ HasException: false }] };
        }
        if (path.includes('/breakroleinheritance')) { scope.HasUniqueRoleAssignments = true; scope.grants = [grant(10, 5)]; return {}; }
        if (path.includes('/roleassignments/addroleassignment')) {
          const match = path.match(/principalid=(\d+),roledefid=(\d+)/);
          scope.grants = scope.grants.filter(row => row.PrincipalId !== Number(match[1])).concat(grant(Number(match[1]), Number(match[2])));
          return {};
        }
        if (path.includes('/roleassignments/getbyprincipalid') && method === 'DELETE') {
          const id = Number(path.match(/getbyprincipalid\((\d+)\)/)[1]);
          scope.grants = scope.grants.filter(row => row.PrincipalId !== id); return {};
        }
        if (method === 'MERGE') {
          if (scope === list) { Object.assign(list, data); return {}; }
          const folder = list.folders.find(row => row.ServerRelativeUrl === scope.FileDirRef);
          if (folder && !folder.grants.some(row => row.PrincipalId === actingUser &&
              row.RoleDefinitionBindings.results.some(role => role.Id === 3 || role.Id === 5))) throw new Error('403 native partition Read cannot edit');
          if (beforeMerge) { const callback = beforeMerge; beforeMerge = undefined; callback(scope, data); }
          if (etag !== scope.__metadata.etag) throw new Error('412 stale ETag');
          const version = Number(scope.__metadata.etag.replace(/"/g, '')) + 1;
          Object.assign(scope, data, { __metadata: { etag: '"' + version + '"' } });
          if (loseMergeResponse) { loseMergeResponse = false; throw new Error('Simulated response loss after native CAS'); }
          return {};
        }
        throw new Error('Unmocked request ' + method + ' ' + path);
      }
    };
    const storage = new SharedMakerStorage(transport, target, 'SIM');
    storage.containers.forEach((container, index) => {
      lists.push({ Id: '00000000-0000-0000-0000-00000000000' + (index + 1), Title: container.title,
        Description: '[SPS-SIM-SHARED-MAKER:1:SIM] Shared Maker Storage; Administrator ID=10', BaseTemplate: 100, EnableVersioning: true,
        EnableFolderCreation: true, ReadSecurity: 1, WriteSecurity: 1, HasUniqueRoleAssignments: true,
        ListItemEntityTypeFullName: 'SP.Data.SharedListItem', RootFolder: { ServerRelativeUrl: '/sites/makers/Lists/' + container.title },
        grants: [grant(10, 5)], folders: [], items: [], fields: container.fields.map(field => ({
          InternalName: field.name, EntityPropertyName: field.name, TypeAsString: field.type, ReadOnlyField: false,
          RichText: false, AppendOnly: false, Indexed: !!field.indexed, EnforceUniqueValues: !!field.unique
        })) });
    });
    const source = { solution: solution(), bindings: [binding()], policy: { formatVersion: 1, revision: 0, columns: [] } };
    source.solution.releaseId = 'release1';
    const partition = storage.forSolution(source.solution.id, target, async () => copy(source));
    const settings = () => ({ resourceId: source.solution.resources[0].id, controlType: 'Grid', schemaVersion: 1,
      metadataPublicationId: lists[1].items.find(item => item.RecordType === 'manifest').PublicationId, settings: { pageSize: 20 } });
    const theme = () => themes.resolveTheme(themes.initialSolutionTheme(source.solution.id, themes.defaultThemeCatalog()));
    return { storage, partition, source, lists, roles, calls, transport, principal, grant, settings, theme,
      fail: type => { failRecord = type; }, corrupt: callback => { corruptReadback = callback; },
      race: callback => { beforeMerge = callback; }, actAs: value => { actingUser = value; },
      failAfter: type => { failAfterRecord = type; }, loseMerge: () => { loseMergeResponse = true; } };
  }
  async function initialized() {
    const h = fixture();
    await h.partition.applyAccess(await h.partition.reviewAccess([h.principal(20)], [h.principal(30)]));
    return h;
  }
  async function published() {
    const h = await initialized(); await h.partition.publishMetadata(await h.partition.previewMetadata()); return h;
  }
  function legacyFixture(h) {
    const legacy = new MakerStorage(h.transport, target, 'OLD', h.source.solution.id, async () => copy(h.source));
    const schemas = [
      [['ConfigurationId', 'Text', true, true], ['ResourceId', 'Text', true], ['ControlType', 'Text'], ['MetadataPublicationId', 'Text'],
        ['SchemaVersion', 'Number'], ['SettingsJson', 'Note']],
      [['MetadataKey', 'Text', true, true], ['PublicationId', 'Text', true], ['ResourceId', 'Text', true],
        ['ReleaseId', 'Text'], ['RecordType', 'Text', true], ['PayloadJson', 'Note']]
    ];
    const lists = [legacy.configurationsTitle, legacy.metadataTitle].map((title, index) => ({
      Id: '00000000-0000-0000-0000-00000000001' + index, Title: title,
      Description: '[SPS-SIM-MAKER:1:OLD:' + h.source.solution.id + '] Legacy Maker Storage',
      BaseTemplate: 100, EnableVersioning: true, ReadSecurity: 1, WriteSecurity: 1, HasUniqueRoleAssignments: true,
      ListItemEntityTypeFullName: 'SP.Data.LegacyMakerListItem', RootFolder: { ServerRelativeUrl: '/sites/makers/Lists/' + title },
      grants: [h.grant(10, 5)], folders: [], items: [], fields: schemas[index].map(([name, type, indexed, unique]) => ({
        InternalName: name, EntityPropertyName: name, TypeAsString: type, ReadOnlyField: false,
        RichText: false, AppendOnly: false, Indexed: !!indexed, EnforceUniqueValues: !!unique
      }))
    }));
    const projection = makerProjection(h.source, target), payload = JSON.stringify(projection.resources[0]);
    const publication = { formatVersion: 1, solutionId: h.source.solution.id, webUrl: target, policyRevision: 0,
      publicationId: 'legacy-publication', releaseId: 'release1', fingerprint: projection.fingerprint, resourceCount: 1, resourceItemIds: [200] };
    const row = (id, values) => Object.assign({ Id: id, __metadata: { etag: '"3"' }, HasUniqueRoleAssignments: false,
      nativeVersionHistory: [{ label: '1.0', preserved: 'original history bytes' }] }, values);
    lists[1].items.push(
      row(200, { MetadataKey: 'legacy-publication:' + projection.resources[0].resourceId, PublicationId: 'legacy-publication',
        ResourceId: projection.resources[0].resourceId, ReleaseId: 'release1', RecordType: 'resource', PayloadJson: payload }),
      row(201, { MetadataKey: 'current', PublicationId: 'legacy-publication', ResourceId: null,
        ReleaseId: 'release1', RecordType: 'manifest', PayloadJson: JSON.stringify(publication) }),
      row(202, { MetadataKey: 'earlier-publication:' + projection.resources[0].resourceId, PublicationId: 'earlier-publication',
        ResourceId: projection.resources[0].resourceId, ReleaseId: 'release0', RecordType: 'resource', PayloadJson: payload })
    );
    ['grid-legacy', 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa', 'inactive-config'].forEach((id, index) => {
      lists[0].items.push(row(100 + index, { ConfigurationId: id, ResourceId: projection.resources[0].resourceId, ControlType: 'Grid',
        MetadataPublicationId: index === 2 ? 'earlier-publication' : 'legacy-publication', SchemaVersion: 1, SettingsJson: JSON.stringify({ pageSize: 20 + index }) }));
    });
    h.lists.push(...lists); return { legacy, lists, original: copy(lists), publication };
  }
  test('shared Maker root setup is solution-independent, administrative only and rejects ownership or schema drift', async () => {
    const h = fixture(), review = await h.storage.reviewSetup();
    assert.strictEqual(review.access.scopes.length, 3); assert.strictEqual(review.access.principals.length, 0);
    await h.storage.applySetup(review); assert((await h.storage.status()).ready);
    h.lists[0].Description = 'unrelated'; await assert.rejects(h.storage.status(), /ownership/);
    h.lists[0].Description = h.lists[1].Description;
    h.lists[0].fields[0].Indexed = false; await assert.rejects(h.storage.reviewSetup(), /schema drift/);
  });
  test('shared Maker partitions use exact reviewed native folder ACLs and reject changed reviews, root grants and audiences', async () => {
    const h = await initialized();
    assert.deepStrictEqual(h.lists[0].folders[0].grants.map(row => [row.PrincipalId, row.RoleDefinitionBindings.results[0].Id]), [[10, 5], [20, 3], [30, 2]]);
    for (const list of h.lists.slice(1)) assert.deepStrictEqual(list.folders[0].grants.map(row => [row.PrincipalId, row.RoleDefinitionBindings.results[0].Id]), [[10, 5], [20, 2], [30, 2]]);
    assert(h.lists.every(list => list.grants.length === 1));
    const review = await h.partition.reviewAccess([h.principal(20)], [h.principal(30)]);
    h.lists[0].folders[0].grants.push(h.grant(99, 3));
    await assert.rejects(h.partition.applyAccess(review), /changed/);
    h.lists[0].folders[0].grants.pop(); h.lists[1].folders[0].grants.push(h.grant(99, 2));
    await assert.rejects(h.partition.publishMetadata(await h.partition.previewMetadata()), /exact reviewed/);
    h.lists[0].grants.push(h.grant(99, 2));
    await assert.rejects(h.storage.status(), /Full Control|Unsafe/);
  });
  test('shared Maker repair preserves partition ACLs and all existing native items and rejects incompatible fields', async () => {
    const h = await published(), previous = copy(h.lists.map(list => ({ folders: list.folders, items: list.items })));
    h.lists[0].fields.pop();
    const review = await h.storage.reviewSetup(); assert(review.preservedRoots && !review.access);
    await h.storage.applySetup(review);
    assert.deepStrictEqual(h.lists.map(list => ({ folders: list.folders, items: list.items })), previous);
    h.lists[0].fields[0].EntityPropertyName = 'constructor';
    await assert.rejects(h.storage.reviewSetup(), /schema drift/);
  });
  test('shared Maker metadata uses indexed scoped lookup beyond 5000, inactive append, verified native IDs and exact manifest CAS', async () => {
    const h = await published(), first = await h.partition.publication();
    assert(first.resourceItemIds.every(id => id > 5000));
    assert(h.calls.filter(call => call.path && call.path.includes('/items?$filter=LookupKey')).every(call => call.path.includes(h.partition.scopeKey)));
    h.fail('resource'); await assert.rejects(h.partition.publishMetadata(await h.partition.previewMetadata()), /append failure/);
    assert.strictEqual((await h.partition.publication()).publicationId, first.publicationId);
    h.fail(undefined);
    h.race(item => { item.__metadata.etag = '"99"'; });
    await assert.rejects(h.partition.publishMetadata(await h.partition.previewMetadata()), /412/);
    assert.strictEqual((await h.partition.publication()).publicationId, first.publicationId);
    const other = h.storage.forSolution('another-solution', target);
    await assert.rejects(other.publication(), /Publish/);
    const manifest = h.lists[1].items.find(row => row.RecordType === 'manifest');
    manifest.SolutionId = 'another-solution'; await assert.rejects(h.partition.publication(), /crossed/);
  });
  test('shared Maker Manager registration creates canonical per-instance GUIDs, retains logical ResourceId and updates exact native IDs with ETags', async () => {
    const h = await published(), first = await h.partition.registerConfiguration(h.settings());
    const retried = await h.partition.registerConfiguration(h.settings(), first.value.configurationId);
    assert.strictEqual(retried.itemId, first.itemId);
    const second = await h.partition.registerConfiguration(h.settings());
    assert(/^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(first.value.configurationId));
    assert.notStrictEqual(first.value.configurationId, second.value.configurationId);
    assert.strictEqual(first.value.resourceId, h.source.solution.resources[0].id);
    assert(h.calls.some(call => call.path && call.path.includes('/items?$filter=ConfigurationId eq ') &&
      call.path.includes(" and ScopeKey eq '" + h.partition.scopeKey + "'")));
    const next = copy(first.value); next.settings.pageSize = 30;
    const saved = await h.partition.saveConfiguration(next, first.etag);
    assert.strictEqual(saved.itemId, first.itemId); assert.strictEqual(saved.etag, '"2"');
    h.actAs(30);
    assert.strictEqual((await h.partition.readConfiguration(first.value.configurationId)).itemId, first.itemId);
    next.settings.pageSize = 40;
    await assert.rejects(h.partition.saveConfiguration(next, saved.etag), /403 native partition Read/);
    h.actAs(10);
    await assert.rejects(h.partition.saveConfiguration(next, first.etag), /changed/);
    await assert.rejects(h.partition.saveConfiguration(next, '*'), /exact/);
    next.configurationId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
    await assert.rejects(h.partition.saveConfiguration(next, '"1"'), /not registered/);
    const other = h.storage.forSolution(h.source.solution.id, target + '/other');
    assert.strictEqual(await other.readConfiguration(first.value.configurationId), undefined);
    const record = h.lists[0].items[0]; record.HasUniqueRoleAssignments = true;
    await assert.rejects(h.partition.readConfiguration(first.value.configurationId), /unique permissions/);
  });
  test('shared Maker append readback failure cannot advance metadata or theme manifests', async () => {
    const h = await published(), first = await h.partition.publication();
    h.corrupt(rows => rows.forEach(row => { if (row.RecordType === 'resource' && row.PublicationId !== first.publicationId) row.PayloadJson = '{}'; }));
    await assert.rejects(h.partition.publishMetadata(await h.partition.previewMetadata()), /readback/);
    h.corrupt(undefined); assert.strictEqual((await h.partition.publication()).publicationId, first.publicationId);
    const theme = h.theme(), publishedTheme = await h.partition.publishTheme(theme, 'release1');
    themes.validateThemeRelease(JSON.parse(h.lists[2].items.find(row => row.RecordType === 'theme').PayloadJson),
      h.source.solution.id, 'release1');
    h.fail('theme'); await assert.rejects(h.partition.publishTheme(theme, 'release2'), /append failure/);
    assert.strictEqual((await h.partition.runtimeTheme('release1')).publicationId, publishedTheme.publicationId);
    await assert.rejects(h.partition.runtimeTheme('release2'), /release/);
    const invalid = copy(theme); invalid.tokens.primaryColor = 'url(javascript:bad)';
    await assert.rejects(h.partition.publishTheme(invalid, 'release2'), /color|fingerprint/i);
    h.fail(undefined);
    h.race(item => { item.__metadata.etag = '"99"'; });
    await assert.rejects(h.partition.publishTheme(theme, 'release2'), /412/);
    assert.strictEqual((await h.partition.runtimeTheme('release1')).publicationId, publishedTheme.publicationId);
  });
  test('shared Maker legacy migration explicitly reviews, copies snapshots and native ID mappings, then acknowledges exact-CAS cutover without changing native history', async () => {
    const h = await initialized(), old = legacyFixture(h), before = h.calls.filter(call => call.method === 'POST' || call.method === 'MERGE').length;
    const review = await h.storage.reviewLegacyMigration(old.legacy);
    assert.strictEqual(review.ready, true); assert.strictEqual(review.preserved, true); assert.deepStrictEqual(review.blockers, []);
    assert.strictEqual(h.calls.filter(call => call.method === 'POST' || call.method === 'MERGE').length, before);
    assert.strictEqual(review.history.reconstructed, false); assert.strictEqual(review.history.requiredForCutover, false);
    const report = await h.storage.copyLegacyMigration(old.legacy, review);
    assert.strictEqual(report.cutoverAcknowledged, false); assert.strictEqual(report.automaticRedirect, false);
    assert.strictEqual(report.configurations.length, 3); assert.strictEqual(report.metadata.length, 2);
    assert(!h.lists[1].items.some(item => item.RecordType === 'manifest'));
    for (const mapping of report.configurations) {
      assert(/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/.test(mapping.configurationId));
      const saved = h.lists[0].items.find(item => item.Id === mapping.targetItemId);
      assert.strictEqual(saved.LegacyConfigurationId, mapping.legacyConfigurationId);
      assert.strictEqual(saved.ResourceId, h.source.solution.resources[0].id);
      assert.notStrictEqual(mapping.sourceItemId, mapping.targetItemId);
    }
    assert.strictEqual(report.configurations.find(value => value.sourceItemId === 101).configurationId, old.lists[0].items[1].ConfigurationId);
    assert.deepStrictEqual(report.manifest.publication.resourceItemIds, [report.metadata.find(value => value.sourceItemId === 200).targetItemId]);
    const freshService = new SharedMakerStorage(h.transport, target, 'SIM');
    const repeated = await freshService.copyLegacyMigration(old.legacy, copy(review));
    assert.deepStrictEqual(copy(repeated), copy(report));
    await assert.rejects(h.storage.acknowledgeLegacyCutover(old.legacy, review, report, {
      migrationId: review.migrationId, mappingFingerprint: report.mappingFingerprint, retainLegacyHistory: false
    }), /Explicitly acknowledge/);
    const acknowledgment = { migrationId: review.migrationId, mappingFingerprint: report.mappingFingerprint, retainLegacyHistory: true };
    const cutover = await h.storage.acknowledgeLegacyCutover(old.legacy, review, report, acknowledgment);
    assert.strictEqual(cutover.acknowledged, true); assert.strictEqual(cutover.automaticRedirect, false);
    assert.strictEqual(cutover.manifest.sourceItemId, 201);
    assert.strictEqual((await h.partition.publication()).publicationId, old.publication.publicationId);
    assert.deepStrictEqual(copy(await h.storage.acknowledgeLegacyCutover(old.legacy, review, report, acknowledgment)), copy(cutover));
    assert.deepStrictEqual(old.lists, old.original);
    assert(!h.calls.some(call => call.method !== 'GET' && call.path &&
      [old.legacy.configurationsTitle, old.legacy.metadataTitle].some(title => call.path.includes(title))));
    assert.strictEqual(sharedMakerScopeKey({ solutionId: 'test', destinationWebUrl: target.toUpperCase() + '/' }),
      sharedMakerScopeKey({ solutionId: 'test', destinationWebUrl: target }));
  });
  test('shared Maker legacy migration resumes partial and lost-response copies idempotently without duplicates or early activation', async () => {
    const h = await initialized(), old = legacyFixture(h), review = await h.storage.reviewLegacyMigration(old.legacy);
    h.fail('configuration');
    await assert.rejects(h.storage.copyLegacyMigration(old.legacy, review), /append failure/);
    const metadataIds = h.lists[1].items.filter(item => item.RecordType === 'resource').map(item => item.Id);
    h.fail(undefined); h.failAfter('configuration');
    await assert.rejects(h.storage.copyLegacyMigration(old.legacy, review), /response loss/);
    assert.strictEqual(h.lists[0].items.length, 1);
    const report = await h.storage.copyLegacyMigration(old.legacy, review);
    assert.strictEqual(h.lists[0].items.length, 3);
    assert.deepStrictEqual(h.lists[1].items.filter(item => item.RecordType === 'resource').map(item => item.Id), metadataIds);
    assert.strictEqual(report.configurations[0].targetItemId, h.lists[0].items[0].Id);
    assert(!h.lists[1].items.some(item => item.RecordType === 'manifest'));
    assert.deepStrictEqual(old.lists, old.original);
  });
  test('shared Maker migration refuses exact source ETag drift, changed native audiences and copied-row edits rather than overwriting them', async () => {
    const h = await initialized(), old = legacyFixture(h), review = await h.storage.reviewLegacyMigration(old.legacy);
    old.lists[0].items[0].__metadata.etag = '"4"';
    await assert.rejects(h.storage.copyLegacyMigration(old.legacy, review), /Legacy source.*ETags/);
    old.lists[0].items[0].__metadata.etag = '"3"';
    await h.partition.applyAccess(await h.partition.reviewAccess([h.principal(20)], [h.principal(30), h.principal(40)]));
    await assert.rejects(h.storage.copyLegacyMigration(old.legacy, review), /audiences changed/);
    const next = await h.storage.reviewLegacyMigration(old.legacy), report = await h.storage.copyLegacyMigration(old.legacy, next);
    h.lists[0].items[0].__metadata.etag = '"9"';
    await assert.rejects(h.storage.acknowledgeLegacyCutover(old.legacy, next, report, {
      migrationId: next.migrationId, mappingFingerprint: report.mappingFingerprint, retainLegacyHistory: true
    }), /exact ETag/);
    assert(!h.lists[1].items.some(item => item.RecordType === 'manifest'));
  });
  test('shared Maker migration requires verified metadata readback, blocks cross-destination GUID conflicts and retains immutable source publication identities', async () => {
    const h = await initialized(), old = legacyFixture(h), review = await h.storage.reviewLegacyMigration(old.legacy);
    h.corrupt((rows, path) => { if (path.includes("getByTitle('SIMMakerMetadata')")) rows.forEach(row => {
      if (row.RecordType === 'resource') row.PayloadJson = '{}';
    }); });
    await assert.rejects(h.storage.copyLegacyMigration(old.legacy, review), /readback/);
    h.corrupt(undefined);
    const report = await h.storage.copyLegacyMigration(old.legacy, review);
    const inactive = h.lists[0].items.find(row => row.LegacyConfigurationId === 'inactive-config');
    assert.strictEqual(inactive.MetadataPublicationId, 'earlier-publication');
    assert(report.metadata.some(value => value.sourceKey.startsWith('earlier-publication:')));
    await assert.rejects(h.storage.reviewLegacyMigration(old.legacy, { solutionId: h.source.solution.id, destinationWebUrl: target + '/other' }), /business destination/);
    const canonical = report.configurations.find(value => value.sourceItemId === 101).configurationId;
    const saved = h.lists[0].items.find(row => row.ConfigurationId === canonical), oldScope = saved.ScopeKey;
    saved.ScopeKey = 'another-partition';
    const conflict = await h.storage.reviewLegacyMigration(old.legacy);
    assert.strictEqual(conflict.ready, false); assert(conflict.blockers.some(value => /another native destination/.test(value)));
    saved.ScopeKey = oldScope;
  });
  test('shared Maker migration cutover preserves the prior manifest on stale CAS and resumes a successful native CAS response loss without replay', async () => {
    const h = await published(), old = legacyFixture(h), review = await h.storage.reviewLegacyMigration(old.legacy);
    const first = await h.partition.publication(), report = await h.storage.copyLegacyMigration(old.legacy, review);
    const acknowledgment = { migrationId: review.migrationId, mappingFingerprint: report.mappingFingerprint, retainLegacyHistory: true };
    h.race(item => { item.__metadata.etag = '"99"'; });
    await assert.rejects(h.storage.acknowledgeLegacyCutover(old.legacy, review, report, acknowledgment), /412/);
    assert.strictEqual((await h.partition.publication()).publicationId, first.publicationId);
    const next = await h.storage.reviewLegacyMigration(old.legacy), nextReport = await h.storage.copyLegacyMigration(old.legacy, next);
    const nextAcknowledgment = { migrationId: next.migrationId, mappingFingerprint: nextReport.mappingFingerprint, retainLegacyHistory: true };
    h.loseMerge();
    await assert.rejects(h.storage.acknowledgeLegacyCutover(old.legacy, next, nextReport, nextAcknowledgment), /response loss after native CAS/);
    const writes = h.calls.filter(call => call.method === 'MERGE').length;
    const cutover = await h.storage.acknowledgeLegacyCutover(old.legacy, next, nextReport, nextAcknowledgment);
    assert.strictEqual(cutover.acknowledged, true);
    assert.strictEqual(h.calls.filter(call => call.method === 'MERGE').length, writes);
    assert.deepStrictEqual(old.lists, old.original);
  });
  test('reviewed theme publication checks the captured current ETag before appending any new snapshot', async () => {
    const h = await initialized(), theme = h.theme();
    await h.partition.publishTheme(theme, 'release1', '');
    const count = h.lists[2].items.length;
    await assert.rejects(h.partition.publishTheme(theme, 'release2', ''), /changed after review/);
    assert.strictEqual(h.lists[2].items.length, count);
    const current = h.lists[2].items.find(row => row.RecordType === 'manifest');
    await h.storage.publishTheme(h.partition.scope, theme, 'release2', current.__metadata.etag);
    assert.strictEqual((await h.partition.runtimeTheme('release2')).releaseId, 'release2');
  });
  test('shared Maker setup panel startup loads independently without taking the parent mutation slot', async () => {
    const { SharedMakerStoragePanel } = load('components/SharedMakerStoragePanel');
    let executes = 0, checks = 0;
    const storage = { webUrl: target, configurationsTitle: 'Configurations', metadataTitle: 'Metadata', themesTitle: 'Themes',
      status: async () => { checks++; return { ready: true }; } };
    const panel = new SharedMakerStoragePanel({ storage, disabled: false,
      execute: async action => { executes++; await action(); }, renderButton: () => undefined });
    panel.setState = update => { panel.state = Object.assign({}, panel.state, update); };
    panel.componentDidMount(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(checks, 1); assert.strictEqual(executes, 0); assert(panel.state.status.includes('verified'));
    panel.componentWillUnmount();
  });
};

if (require.main === module) {
  const fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto'), ts = require('typescript');
  const assert = require('assert'), cache = {}, tests = [];
  const root = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure');
  function load(name) {
    if (cache[name]) return cache[name];
    const filename = path.join(root, name + (name.startsWith('components') ? '.tsx' : '.ts')), exports = {};
    const source = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
    }).outputText;
    vm.runInNewContext(source, { exports, Object, Array, JSON, Number, String, Date, Error, Promise, Uint8Array,
      isFinite, parseInt, encodeURIComponent, decodeURIComponent, console,
      window: { crypto: { getRandomValues: bytes => { bytes.set(crypto.randomBytes(bytes.length)); return bytes; } } },
      require: dependency => dependency === 'SolutionInfrastructureWebPartStrings' ? {} :
        dependency.startsWith('.') ? load(path.join(path.dirname(name), dependency)) : require(dependency)
    }, { filename });
    cache[name] = exports; return exports;
  }
  const e = load('engine');
  module.exports({ test: (name, execute) => tests.push({ name, execute }), assert, load, e,
    solution: () => { const value = e.blankSolution(); value.resources = [e.blankResource()]; return value; },
    binding: () => ({ resourceId: 'unused', listId: '00000000-0000-0000-0000-000000000099' }), target: 'https://farm.example/sites/makers' });
  (async () => {
    let failed = 0;
    for (const test of tests) {
      try { await test.execute(); console.log('PASS ' + test.name); }
      catch (error) { failed++; console.error('FAIL ' + test.name + '\n' + error.stack); }
    }
    console.log((tests.length - failed) + '/' + tests.length + ' passed'); process.exitCode = failed ? 1 : 0;
  })();
}

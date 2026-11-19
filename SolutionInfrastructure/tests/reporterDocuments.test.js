'use strict';
module.exports = function ({ test, load, assert, dialogHarness, htmlOf, uiStrings }) {
  const crypto = require('crypto');
  const Store = load('ReporterDocumentStore').ReporterDocumentStore;
  const model = load('reporterDocuments'), engine = load('engine');
  const webUrl = 'https://farm.example/sites/test', root = '/sites/test/SIMDocuments';
  const roles = [
    { Id: 2, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: 1, High: 0 } },
    { Id: 5, Name: 'Full Control', RoleTypeKind: 5, BasePermissions: { Low: 2147483647, High: 2147483647 } }
  ];
  const clone = value => JSON.parse(JSON.stringify(value));
  function harness() {
    const h = { exists: true, grants: { 1: [5], 2: [5] }, rows: [], writes: [], reads: [], legacy: 0,
      wrongOwner: false, badSchema: false, denied: false, badBytes: false, failMetadata: false, failGrant: false, reporter: false,
      historyUnavailable: false, historyBytesUnavailable: false };
    const library = (title = 'SIMDocuments') => ({
      Id: '10000000-0000-0000-0000-000000000001', Title: title,
      Description: h.wrongOwner ? 'Unrelated' : '[SPS-SIM:1:SIM] owned', BaseTemplate: 101,
      HasUniqueRoleAssignments: true, EnableVersioning: true, EnableMinorVersions: false, EnableModeration: false,
      ListItemEntityTypeFullName: 'SP.Data.DocumentsItem', RootFolder: { ServerRelativeUrl: '/sites/test/' + title }
    });
    const grants = values => Object.keys(values).map(id => ({
      PrincipalId: Number(id), Member: { Title: 'Principal ' + id },
      RoleDefinitionBindings: { results: values[id].map(roleId => clone(roles.find(role => role.Id === roleId))) }
    }));
    h.bytes = new Uint8Array(Buffer.from('Explicitly approved revision'));
    h.snapshot = engine.blankSolution(); h.snapshot.releaseId = '90000000000000000000000000000009';
    h.document = { id: '20000000000000000000000000000002', contentId: '30000000000000000000000000000003',
      revision: 1, name: 'Guide.txt', category: 'Guide', description: '', uploaded: '2026-01-01T00:00:00.000Z',
      size: h.bytes.length, sha256: crypto.createHash('sha256').update(h.bytes).digest('hex') };
    h.snapshot.documents = [clone(h.document)];
    h.revision = model.reporterDocumentRevision(h.snapshot.id, h.snapshot.releaseId, h.document);
    h.add = document => {
      const name = document.id + '-' + document.contentId + '.txt', id = h.rows.length + 1;
      h.rows.push({ bytes: new Uint8Array(h.bytes), versions: [], grants: undefined, row: {
        Id: id, FileLeafRef: name, FileRef: root + '/' + name, FSObjType: 0, HasUniqueRoleAssignments: false,
        SolutionId: h.snapshot.id, DocumentId: document.id, ContentId: document.contentId, Sha256: document.sha256, OriginalName: document.name,
        File: { Length: h.bytes.length, ETag: '"file-' + id + '"', ServerRelativeUrl: root + '/' + name },
        __metadata: { etag: '"item-' + id + '"' }
      } });
    };
    h.add(h.document);
    h.transport = {
      manageLists: async () => { if (h.denied) { throw new Error('Manage Lists required'); } },
      managePermissions: async () => { if (h.denied) { throw new Error('Manage Permissions required'); } },
      validateRole: () => {},
      collection: async path => {
        h.reads.push(path);
        if (h.reporter && /SIMDefinitions/.test(path)) { throw new Error('Private Definitions denied'); }
        if (path.includes('/versions?')) {
          if (h.historyUnavailable) { throw new Error('Native file version enumeration denied'); }
          const file = h.rows.find(value => decodeURIComponent(path).includes(value.row.FileRef));
          assert(file);
          return file.versions.map(version => ({ ID: version.ID, Size: version.Size }));
        }
        if (path.startsWith('/web/roledefinitions?')) { return clone(roles); }
        if (path.startsWith('/web/lists?')) {
          if (path.includes("Title eq 'SIMReporterDocuments'")) {
            return h.legacy ? [{ Id: '50000000-0000-0000-0000-000000000005', ItemCount: h.legacy,
              RootFolder: { ServerRelativeUrl: '/sites/test/SIMReporterDocuments' } }] : [];
          }
          if (path.includes("Title eq 'SIMDefinitions'")) { return [library('SIMDefinitions')]; }
          if (path.includes("Title eq 'SIMDocuments'")) { return h.exists ? [library()] : []; }
          return ['SIMIssueSolutions', 'SIMIssues', 'SIMIssueComments'].map((Title, index) => ({
            Id: '20000000-0000-0000-0000-00000000000' + index, Title, BaseTemplate: 100,
            Description: '[SPS-SIM:1:SIM] Issue tracker', HasUniqueRoleAssignments: true, ReadSecurity: 1, WriteSecurity: index === 1 ? 2 : 1
          }));
        }
        if (path.includes('/roleassignments?')) {
          const item = path.match(/\/items\((\d+)\)/);
          return grants(item ? h.rows.find(value => value.row.Id === Number(item[1])).grants :
            path.includes('SIMDocuments') ? h.grants : { 1: [5], 3: [2] });
        }
        if (path.endsWith('/fields')) {
          return ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName'].map(name =>
            ({ InternalName: name, EntityPropertyName: name, TypeAsString: 'Text', ReadOnlyField: false })).concat([
            { InternalName: 'ReporterPublication', EntityPropertyName: 'ReporterPublication', TypeAsString: 'Note', RichText: h.badSchema, ReadOnlyField: false }
          ]);
        }
        if (path.includes('/items?')) {
          if (!path.includes('SIMDocuments')) { return []; }
          return h.rows.filter(file => !h.reporter || file.grants && file.grants[3]).map(file => clone(file.row));
        }
        throw new Error('Unexpected collection ' + path);
      },
      request: async (path, method, json, etag) => {
        h.reads.push(path);
        if (path === '/web/currentuser') { return { Id: 1 }; }
        if (path.includes('SIMDefinitions') && path.endsWith('/$value')) { return clone(h.snapshot); }
        h.writes.push({ path, method, body: json && JSON.parse(json), etag });
        const item = path.match(/\/items\((\d+)\)/), file = item && h.rows.find(value => value.row.Id === Number(item[1]));
        assert(file, 'Only existing private file items may be changed: ' + path);
        if (method === 'MERGE') {
          if (h.failMetadata) { throw new Error('Metadata write denied'); }
          assert.strictEqual(file.row.__metadata.etag, etag);
          file.versions.push({ ID: (file.versions.length + 1) * 512, Size: file.bytes.length, bytes: new Uint8Array(file.bytes) });
          Object.assign(file.row, JSON.parse(json)); file.row.__metadata.etag += '-saved';
          if (h.afterPendingMetadata && JSON.parse(file.row.ReporterPublication || '{}').state === 'pending') { h.afterPendingMetadata(file); }
          return;
        }
        if (path.includes('/breakroleinheritance')) {
          assert(path.includes('copyRoleAssignments=true'));
          file.row.HasUniqueRoleAssignments = true; file.grants = clone(h.grants); return;
        }
        if (path.includes('/resetroleinheritance')) {
          file.row.HasUniqueRoleAssignments = false; file.grants = undefined; return;
        }
        const principal = path.match(/principalid=(\d+),roledefid=(\d+)/);
        if (principal) {
          const id = Number(principal[1]), role = Number(principal[2]);
          if (path.includes('/addroleassignment')) {
            if (h.failGrant) { throw new Error('Grant denied'); }
            file.grants[id] = [...(file.grants[id] || []), role];
          } else {
            file.grants[id] = file.grants[id].filter(value => value !== role);
            if (!file.grants[id].length) { delete file.grants[id]; }
          }
          return;
        }
        throw new Error('Unexpected write ' + path);
      }
    };
    h.files = {
      read: async (path, size) => {
        h.reads.push(path);
        const file = h.rows.find(value => decodeURIComponent(path).includes(value.row.FileRef));
        assert(file); assert.strictEqual(file.bytes.length, size);
        const historical = path.match(/\/versions\((\d+)\)\/\$value$/);
        if (historical) {
          if (h.historyBytesUnavailable) { throw new Error('Native file version content denied'); }
          const version = file.versions.find(value => value.ID === Number(historical[1]));
          assert(version);
          if (h.afterVersionRead) { const action = h.afterVersionRead; h.afterVersionRead = undefined; action(file); }
          return new Uint8Array(version.bytes);
        }
        return h.badBytes ? new Uint8Array([99]) : new Uint8Array(file.bytes);
      },
      write: async () => { throw new Error('Sharing must not upload or copy files'); }
    };
    h.store = new Store(h.transport, webUrl, 'SIM', 'SIMDefinitions', h.files);
    h.publish = async () => h.store.publish(await h.store.previewPublish(h.revision, h.bytes), h.bytes);
    return h;
  }
  test('reporter documents use readable private-library items without Definitions access, initialization or ACL writes', async () => {
    const h = harness(); h.exists = false;
    assert.strictEqual(await h.store.connect(), false); assert.strictEqual(h.writes.length, 0);
    h.exists = true; const published = await h.publish(); h.writes.length = 0; h.reads.length = 0; h.reporter = true;
    assert.strictEqual(await h.store.connect(), true);
    const documents = await h.store.list(h.snapshot.id); assert.strictEqual(documents.length, 1);
    assert.deepStrictEqual(Buffer.from(await h.store.download(documents[0])), Buffer.from(h.bytes));
    assert.strictEqual(documents[0].itemId, published.itemId);
    assert(!h.reads.some(path => /SIMDefinitions|SIMSolutions|roleassignments/.test(path)));
    assert.strictEqual(h.writes.length, 0);
  });
  test('sharing changes only the exact existing document item ACL and preserves manager/developer and private file access', async () => {
    const h = harness(); const other = clone(h.document); other.id = '40000000000000000000000000000004'; h.add(other);
    const published = await h.publish();
    assert.deepStrictEqual(h.grants, { 1: [5], 2: [5] });
    assert.deepStrictEqual(h.rows[0].grants, { 1: [5], 2: [5], 3: [2] });
    assert.strictEqual(h.rows[1].grants, undefined); assert.strictEqual(h.rows.length, 2);
    assert.strictEqual(published.serverRelativeUrl, h.rows[0].row.FileRef);
    assert(h.writes.every(write => write.path.includes('/items(1)')));
    assert.strictEqual(JSON.parse(h.rows[0].row.ReporterPublication).state, 'shared');
  });
  test('snapshot category stays frozen until explicit re-share and withdrawal revokes item access without deleting source bytes', async () => {
    const h = harness(); const first = await h.publish();
    h.snapshot.documents[0].category = 'Updated draft category';
    assert.strictEqual((await h.store.list(h.snapshot.id))[0].category, 'Guide');
    await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    h.revision.category = h.snapshot.documents[0].category;
    const second = await h.publish(); assert.strictEqual(second.category, 'Updated draft category');
    await assert.rejects(h.store.withdraw(second, 'unreviewed'));
    await h.store.withdraw(second, await h.store.previewWithdraw(second));
    assert.strictEqual(h.rows.length, 1); assert.strictEqual(h.rows[0].row.HasUniqueRoleAssignments, false);
    assert.strictEqual(h.rows[0].row.ReporterPublication, ''); assert.strictEqual(h.rows[0].grants, undefined);
    await assert.rejects(h.store.download(first)); assert.deepStrictEqual(await h.store.list(h.snapshot.id), []);
  });
  test('legacy copies require explicit warning/review and are never migrated, deleted or modified', async () => {
    const h = harness(); h.legacy = 2;
    await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    const setup = await h.store.previewSetup();
    assert.strictEqual(setup.legacyCount, 2); assert(setup.legacyUrl.includes('listedit.aspx'));
    await h.store.initialize(setup); await h.publish();
    assert.strictEqual(h.legacy, 2); assert(!h.writes.some(write => write.path.includes('SIMReporterDocuments')));
  });
  test('stale reviews, library readers, schema errors, permission denials and content mismatch fail explicitly before sharing', async () => {
    const h = harness(); const review = await h.store.previewPublish(h.revision, h.bytes);
    h.grants[77] = [2]; await assert.rejects(h.store.publish(review, h.bytes)); assert.strictEqual(h.writes.length, 0);
    delete h.grants[77]; h.wrongOwner = true; await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    h.wrongOwner = false; h.badSchema = true; await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    h.badSchema = false; h.denied = true; await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    h.denied = false; h.badBytes = true; await assert.rejects(h.store.previewPublish(h.revision, h.bytes));
    assert.strictEqual(h.writes.length, 0);
  });
  test('partial grant failures recover inherited private access and never report a successful publication', async () => {
    const h = harness(); h.failGrant = true;
    await assert.rejects(h.publish());
    assert.strictEqual(h.rows[0].row.HasUniqueRoleAssignments, false);
    assert.strictEqual(h.rows[0].grants, undefined); assert.strictEqual(h.rows[0].row.ReporterPublication, '');
    assert.strictEqual((await h.store.list(h.snapshot.id)).length, 0); assert.strictEqual(h.rows.length, 1);
    const other = harness(); other.failMetadata = true; await assert.rejects(other.publish());
    assert.strictEqual(other.rows[0].grants, undefined);
  });
  test('reporter publication rejects concurrent private-item edits using the reviewed source ETags', async () => {
    const h = harness(), review = await h.store.previewPublish(h.revision, h.bytes);
    h.rows[0].row.__metadata.etag = '"concurrent-metadata"';
    await assert.rejects(h.store.publish(review, h.bytes)); assert.strictEqual(h.writes.length, 0);
    const fresh = await h.store.previewPublish(h.revision, h.bytes);
    h.rows[0].row.File.ETag = '"concurrent-file"';
    await assert.rejects(h.store.publish(fresh, h.bytes)); assert.strictEqual(h.writes.length, 0);
  });
  test('reporter sharing verifies every native file-history version before granting any reporter access', async () => {
    const h = harness();
    h.rows[0].versions.push({ ID: 512, Size: h.bytes.length, bytes: new Uint8Array(h.bytes) });
    const document = await h.publish();
    assert.strictEqual(document.sha256, h.revision.sha256);
    assert(h.reads.some(path => path.includes('/versions(512)/$value')));
    assert(h.rows[0].versions.length >= 3, 'Metadata-created native versions must also be verified');
    assert.deepStrictEqual(h.rows[0].grants, { 1: [5], 2: [5], 3: [2] });
    const privateHistory = harness();
    privateHistory.rows[0].versions.push({ ID: 512, Size: privateHistory.bytes.length,
      bytes: new Uint8Array(privateHistory.bytes.length) });
    await assert.rejects(privateHistory.publish()); assert.strictEqual(privateHistory.writes.length, 0);
    assert.strictEqual(privateHistory.rows[0].versions.length, 1, 'Private history must not be deleted or rewritten');
  });
  test('reporter sharing fails closed when native history metadata or historical content cannot be verified', async () => {
    for (const change of [
      h => { h.historyUnavailable = true; },
      h => { h.historyBytesUnavailable = true; },
      h => { h.rows[0].versions[0].Size = h.bytes.length + 1; },
      h => { h.rows[0].versions[0].ID = 0; },
      h => { h.rows[0].versions.push({ ...h.rows[0].versions[0] }); },
      h => { h.rows[0].versions[0].Size = undefined; }
    ]) {
      const h = harness();
      h.rows[0].versions.push({ ID: 512, Size: h.bytes.length, bytes: new Uint8Array(h.bytes) });
      change(h);
      await assert.rejects(h.publish()); assert.strictEqual(h.writes.length, 0);
      assert.strictEqual(h.rows[0].grants, undefined);
    }
  });
  test('reporter sharing rejects history that changes during inspection or after pending metadata but before any reporter grant', async () => {
    const h = harness();
    h.rows[0].versions.push({ ID: 512, Size: h.bytes.length, bytes: new Uint8Array(h.bytes) });
    h.afterVersionRead = file => file.versions.push({ ID: 1024, Size: h.bytes.length, bytes: new Uint8Array(h.bytes) });
    await assert.rejects(h.publish()); assert.strictEqual(h.writes.length, 0);
    const pending = harness();
    pending.afterPendingMetadata = file => file.versions.push({ ID: 1024, Size: pending.bytes.length,
      bytes: new Uint8Array(pending.bytes.length) });
    await assert.rejects(pending.publish());
    assert(!pending.writes.some(write => write.path.includes('/addroleassignment')));
    assert.strictEqual(pending.rows[0].row.HasUniqueRoleAssignments, false); assert.strictEqual(pending.rows[0].grants, undefined);
    assert(pending.rows[0].versions.some(version => version.ID === 1024), 'Recovery must retain native history');
  });
  test('native history drift blocks reporter reads and Manager reviews without preventing explicitly reviewed withdrawal', async () => {
    const h = harness(), published = await h.publish();
    h.rows[0].versions.push({ ID: 4096, Size: h.bytes.length, bytes: new Uint8Array(h.bytes.length) });
    h.writes.length = 0;
    await assert.rejects(h.store.list(h.snapshot.id));
    await assert.rejects(h.store.download(published));
    await assert.rejects(h.store.reviewPublished());
    await assert.rejects(h.store.previewAccess());
    assert.strictEqual(h.writes.length, 0);
    await h.store.withdraw(published, await h.store.previewWithdraw(published));
    assert.strictEqual(h.rows[0].grants, undefined); assert.strictEqual(h.rows[0].row.HasUniqueRoleAssignments, false);
    assert(h.rows[0].versions.some(version => version.ID === 4096));
    const unavailable = harness(), readable = await unavailable.publish();
    unavailable.historyUnavailable = true;
    await assert.rejects(unavailable.store.list(unavailable.snapshot.id));
    await assert.rejects(unavailable.store.download(readable));
  });
  test('reporter panel exposes only verified revisions without private editing or raw file URLs', async () => {
    const h = harness(), published = await h.publish();
    const panel = dialogHarness(load('components/ReporterDocumentsPanel').ReporterDocumentsPanel,
      { store: h.store, solutionId: h.snapshot.id, buttonDisplayMode: 'iconText' });
    panel.mounted = true; await panel.refresh();
    const markup = htmlOf(panel.render());
    assert(markup.includes('Guide.txt')); assert(!markup.includes('type="file"')); assert(!markup.includes(published.serverRelativeUrl));
  });
  test('Manager storage access reconciles validated shared document scopes rather than resetting them', async () => {
    for (const encoded of [false, true]) {
    const ManagerAccess = load('managerAccess').ManagerAccess;
    const f = require('./access-fixture')(ManagerAccess), documentList = f.lists[3], parent = f.scopes[documentList.Id];
    const h = harness(), revision = h.revision;
    const publication = JSON.stringify({ revision, state: 'shared', published: '2026-01-01T00:00:00.000Z',
      audience: [{ principalId: 3, title: 'Reporter', roleId: 102 }] });
    parent.children = [51];
    f.scopes[documentList.Id + ':51'] = { unique: true, grants: { 1: [105], 99: [106], 3: [102] }, children: [] };
    const request = f.transport.request, collection = f.transport.collection;
    f.transport.collection = async path => {
      const values = await collection(path);
      return encoded && path.endsWith('/fields') ? values.map(field => ({
        ...field, InternalName: field.InternalName === 'Sha256' ? '_x0053_ha256' : field.InternalName,
        EntityPropertyName: 'OData__' + field.InternalName
      })) : values;
    };
    f.transport.request = async (path, method, body, etag) => {
      if ((!method || method === 'GET') && path.includes('/items(51)?$select=')) {
        const row = { ReporterPublication: publication, SolutionId: revision.solutionId, DocumentId: revision.documentId, ContentId: revision.contentId,
          Sha256: revision.sha256, OriginalName: revision.name, FileLeafRef: model.privateDocumentFilename(revision),
          File: { Length: revision.size }, __metadata: { etag: '"shared-1"' } };
        if (encoded) {
          ['ReporterPublication', 'SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName'].forEach(name => {
            row['OData__' + name] = row[name]; delete row[name];
          });
          assert(path.includes('OData__ReporterPublication'));
        }
        return row;
      }
      return request(path, method, body, etag);
    };
    const review = await f.access.preview('storage', f.selected);
    await f.access.apply(review);
    assert.deepStrictEqual(parent.grants, { 1: [105], 2: [106] });
    assert.deepStrictEqual(f.scopes[documentList.Id + ':51'].grants, { 1: [105], 2: [106], 3: [102] });
    assert.deepStrictEqual(parent.children, [51]);
    assert(!f.writes.some(write => write.path.includes('/items(51)/resetroleinheritance')));
    f.scopes[documentList.Id + ':51'].grants[3] = [106];
    await assert.rejects(f.access.preview('storage', f.selected));
    }
  });
  test('editing category and description persists with draft concurrency checks without reuploading or rewriting shared metadata', async () => {
    const h = harness(), definition = clone(h.snapshot); definition.releaseId = '';
    const store = Object.create(load('SharePointStore').SharePointStore.prototype);
    const stored = { definition, draftEtag: '"draft-1"' }; let saves = 0;
    store.documentMetadata = async (solutionId, document) => {
      assert.strictEqual(solutionId, definition.id); assert.strictEqual(document.contentId, h.document.contentId);
    };
    store.save = async (value, previous, uploads) => {
      assert.strictEqual(previous, stored); assert.strictEqual(previous.draftEtag, '"draft-1"');
      assert.strictEqual(uploads, undefined); saves++; return { definition: value, draftEtag: '"draft-2"' };
    };
    const result = await store.updateDocumentProperties(stored, h.document.id, 'Training', 'Updated description');
    assert.strictEqual(result.definition.documents[0].category, 'Training');
    assert.strictEqual(result.definition.documents[0].revision, 1);
    assert.strictEqual(definition.documents[0].category, 'Guide'); assert.strictEqual(saves, 1);
    await assert.rejects(store.updateDocumentProperties(stored, h.document.id, 'x'.repeat(101), ''));
    assert.strictEqual(saves, 1);
    store.save = async () => { throw new Error('412 concurrent edit'); };
    await assert.rejects(store.updateDocumentProperties(stored, h.document.id, 'Other', ''), /412/);
  });
  test('sharing resolves encoded native fields and uses verified REST properties for publication and withdrawal', async () => {
    const h = harness(), names = ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName', 'ReporterPublication'];
    const properties = {};
    names.forEach(name => { properties[name] = 'OData__' + (name === 'Sha256' ? '_x0053_ha256' :
      name === 'ReporterPublication' ? '_x0052_eporterPublication' : name); });
    const collection = h.transport.collection, request = h.transport.request, bodies = [];
    h.transport.collection = async path => {
      const values = await collection(path);
      if (path.endsWith('/fields')) {
        return values.map(field => ({ ...field, InternalName: field.InternalName === 'Sha256' ? '_x0053_ha256' :
          field.InternalName === 'ReporterPublication' ? '_x0052_eporterPublication' : field.InternalName,
          EntityPropertyName: properties[field.InternalName] }));
      }
      if (path.includes('SIMDocuments') && path.includes('/items?')) {
        names.forEach(name => assert(path.includes(properties[name]), path));
        return values.map(row => {
          const result = { ...row };
          names.forEach(name => { result[properties[name]] = row[name]; delete result[name]; });
          return result;
        });
      }
      return values;
    };
    h.transport.request = async (path, method, json, etag) => {
      if (method === 'MERGE') {
        const body = JSON.parse(json); bodies.push(body);
        assert(Object.prototype.hasOwnProperty.call(body, properties.ReporterPublication));
        assert(!Object.prototype.hasOwnProperty.call(body, 'ReporterPublication'));
        json = JSON.stringify({ __metadata: body.__metadata, ReporterPublication: body[properties.ReporterPublication] });
      }
      return request(path, method, json, etag);
    };
    assert.strictEqual(await h.store.connect(), true);
    const published = await h.publish(); assert.strictEqual(published.sha256, h.document.sha256);
    await h.store.withdraw(published, await h.store.previewWithdraw(published));
    assert.strictEqual((await h.store.list(h.snapshot.id)).length, 0);
    assert.strictEqual(h.rows[0].row.HasUniqueRoleAssignments, false); assert(bodies.length >= 3);
  });
  test('sharing rejects ambiguous encoded fields and reports unsupported native library settings without writes', async () => {
    const h = harness(), collection = h.transport.collection;
    h.transport.collection = async path => {
      const values = await collection(path);
      if (path.endsWith('/fields')) {
        return values.concat([{ ...values.find(field => field.InternalName === 'Sha256'),
          InternalName: '_x0053_ha256', EntityPropertyName: 'OData__x0053_ha256' }]);
      }
      return values;
    };
    await assert.rejects(h.store.connect(), /Sha256.*Initialize\/repair/);
    h.transport.collection = async path => {
      const values = await collection(path);
      return path.startsWith('/web/lists?') && path.includes("Title eq 'SIMDocuments'")
        ? values.map(value => ({ ...value, EnableMinorVersions: true })) : values;
    };
    await assert.rejects(h.store.connect(), /minor versions=true.*Manager Storage Access/);
    assert.strictEqual(h.writes.length, 0);
  });
  function find(node, predicate) {
    if (!node || typeof node !== 'object') { return undefined; }
    if (predicate(node)) { return node; }
    for (const child of require('react').Children.toArray(node.props && node.props.children)) {
      const result = find(child, predicate); if (result) { return result; }
    }
  }
  test('document properties offer category choices including the existing custom category and gate sharing during metadata edits', () => {
    const Editor = load('components/DocumentPropertiesEditor').DocumentPropertiesEditor;
    const Publisher = load('components/ReporterDocumentPublisher').ReporterDocumentPublisher, h = harness();
    const editor = dialogHarness(Editor, { store: { issues: { reporterDocuments: h.store } },
      stored: { definition: h.snapshot, currentRelease: h.snapshot.releaseId }, documentId: h.document.id,
      contextKey: 'one', buttonDisplayMode: 'text', disabled: false, onClose: () => {} });
    const category = find(editor.render(), node => node.type === 'select');
    const markup = htmlOf(category);
    assert(markup.includes('value="Training"')); assert(markup.includes('value="Guide"'));
    assert.strictEqual(category.props.value, 'Guide');
    assert.strictEqual(find(editor.render(), node => node.type === Publisher).props.disabled, false);
    category.props.onChange({ currentTarget: { value: 'Training' } });
    assert.strictEqual(find(editor.render(), node => node.type === Publisher).props.disabled, true);
    assert.strictEqual(h.snapshot.documents[0].category, 'Guide'); assert.strictEqual(h.writes.length, 0);
  });
  function publisher(h, overrides = {}) {
    const Publisher = load('components/ReporterDocumentPublisher').ReporterDocumentPublisher;
    const component = dialogHarness(Publisher, Object.assign({ store: h.store, solutionId: h.snapshot.id,
      documentId: h.document.id, contextKey: 'one', buttonDisplayMode: 'text', disabled: false, releaseAvailable: true,
      source: async () => h.snapshot, content: async () => h.bytes, execute: action => action() }, overrides));
    component.componentDidMount(); return component;
  }
  test('explicit document visibility reviews share and withdraw only after confirmation and refresh the native status', async () => {
    const h = harness(), component = publisher(h);
    assert(htmlOf(component.render()).includes(uiStrings.DocumentVisibilityUnchecked));
    component.state.visibility = 'shared';
    await component.work(() => component.reviewVisibility());
    assert(component.state.publication); assert.strictEqual(h.writes.length, 0);
    assert.strictEqual(component.state.published.length, 0);
    component.state.reviewed = true; await component.work(() => component.confirm());
    assert.strictEqual(component.state.error, ''); assert.strictEqual(component.state.published.length, 1);
    const before = h.writes.length;
    component.props.releaseAvailable = false; component.props.source = async () => { throw new Error('No snapshot needed for withdrawal'); };
    component.state.visibility = 'private'; await component.work(() => component.reviewVisibility());
    assert(component.state.withdrawal); assert.strictEqual(h.writes.length, before);
    component.state.reviewed = true; await component.work(() => component.confirm());
    assert.strictEqual(component.state.error, ''); assert.strictEqual(component.state.published.length, 0);
    assert.strictEqual(h.rows[0].row.HasUniqueRoleAssignments, false);
  });
  test('visibility errors remain visible with settings recovery and unknown status for swallowing and rethrowing executors', async () => {
    for (const rethrow of [false, true]) {
      const h = harness(); let captured;
      const component = publisher(h, { onOpenSettings: () => {},
        execute: async action => { try { await action(); } catch (error) { captured = error; if (rethrow) { throw error; } } } });
      h.wrongOwner = true; component.state.published = [{}];
      await component.work(() => component.loadVisibility());
      assert(captured); assert(component.state.error.includes('manager ownership=false'));
      assert.strictEqual(component.state.published, undefined);
      const markup = htmlOf(component.render());
      assert(markup.includes(uiStrings.DocumentVisibilityUnchecked)); assert(markup.includes(uiStrings.OpenSettings));
      assert(markup.includes(uiStrings.ReporterDocumentsStorageRecovery)); assert.strictEqual(h.writes.length, 0);
    }
  });
};

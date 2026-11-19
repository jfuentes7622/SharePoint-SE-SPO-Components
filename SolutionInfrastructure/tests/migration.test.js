'use strict';
module.exports = function ({ test, assert, load, solution, e, dialogHarness, htmlOf, uiStrings }) {
  const model = load('migrationModel');
  const packages = load('solutionPackage');
  const Source = load('MigrationSource').MigrationSource;
  const restore = load('MigrationRestore');
  const hash = require('js-sha256').sha256;
  const listId = '10000000-0000-0000-0000-000000000001';
  const libraryId = '10000000-0000-0000-0000-000000000002';
  const siteId = '20000000-0000-0000-0000-000000000001';
  const webId = '20000000-0000-0000-0000-000000000002';
  const webUrl = 'https://farm.example/sites/source';
  const bytes = new Uint8Array([72, 101, 108, 108, 111]);
  function fixture() {
    const design = solution();
    design.resources = [e.clone(design.resources[0])];
    design.resources[0].fields = []; design.resources[0].views = [];
    design.pages = []; design.documents = []; delete design.dataSets;
    const resourceId = design.resources[0].id;
    const manifest = { formatVersion: 1, solutionId: design.id,
      source: { webUrl, siteId, webId, capturedAt: '2026-01-01T12:00:00Z' },
      completeness: 'complete', omissions: [], limitations: model.migrationLimitations.slice(),
      resources: [{ resourceId, sourceListId: listId, sourceRoot: '/sites/source/Lists/Records',
        schema: hash('schema'), itemCount: 1, rows: [{ sourceId: 7, etag: '"1"', kind: 'item', path: '', values: { $title: 'Example' } }] }],
      files: [{ id: 'a'.repeat(32), resourceId, sourceItemId: 7, kind: 'attachment', path: 'Guide.txt',
        sourceUrl: '/sites/source/Lists/Records/Attachments/7/Guide.txt', etag: '"file-1"', size: bytes.length, sha256: hash(bytes) }],
      principals: [], security: [{ scope: 'resource:' + resourceId, unique: false, grants: [] }],
      pageIds: [], dependencies: [], fingerprint: '' };
    manifest.fingerprint = model.migrationFingerprint(manifest);
    return { solution: design, contents: [], migration: manifest, migrationFiles: [{ fileId: manifest.files[0].id, bytes }] };
  }
  function seal(value) { value.migration.fingerprint = model.migrationFingerprint(value.migration); return value; }
  function contentSelection(value) {
    value.migration.scope = 'deploymentContent'; value.migration.security = []; value.migration.pageIds = [];
    value.solution.resources.forEach(resource => {
      const source = value.migration.resources.find(candidate => candidate.resourceId === resource.id);
      if (source) {
        resource.includeData = true;
        resource.contentSource = { webUrl: value.migration.source.webUrl, siteId: value.migration.source.siteId,
          webId: value.migration.source.webId, listId: source.sourceListId, fields: {} };
      }
    });
    return seal(value);
  }
  function sourceHarness() {
    const value = fixture(); delete value.migration; delete value.migrationFiles;
    const library = e.clone(value.solution.resources[0]); library.id = 'documents'; library.kind = 'library';
    library.name = 'Documents'; library.url = 'WFMMigrationDocuments'; value.solution.resources.push(library);
    const resourceId = value.solution.resources[0].id;
    const bindings = [{ resourceId, listId, fields: {}, views: {} }, { resourceId: library.id, listId: libraryId, fields: {}, views: {} }];
    const group = { Id: 2, Title: 'Readers', LoginName: '', PrincipalType: 8 };
    const user = { Id: 3, Title: 'Example reader', LoginName: 'i:0#.w|example\\reader', PrincipalType: 1 };
    const h = { value, bindings, requests: [], reads: 0, drift: false, failure: false, foreignNext: false, uniqueChild: false };
    const transport = {
      webUrl,
      request: async path => {
        h.requests.push(path);
        if (path === '/web?$select=Id') return { Id: webId };
        if (path === '/site?$select=Id') return { Id: siteId };
        if (path.startsWith('/web/getuserbyid(3)')) return user;
        if (path.includes('/sitegroups/getbyid(2)/users?')) return { results: [user] };
        if (path.includes('/roleassignments?')) return { results: [{ Member: group,
          RoleDefinitionBindings: { results: [{ Name: 'Read', BasePermissions: { Low: '138612833', High: '176' } }] } }] };
        if (path.endsWith('?$select=HasUniqueRoleAssignments')) return { HasUniqueRoleAssignments: false };
        const isLibrary = path.includes(libraryId);
        const root = '/sites/source/' + (isLibrary ? 'Documents' : 'Lists/Records');
        if (path.includes('?$select=Id,ItemCount,')) return { Id: isLibrary ? libraryId : listId, ItemCount: 1,
          BaseTemplate: isLibrary ? 101 : 100, LastItemModifiedDate: '2026-01-01T12:00:00Z', RootFolder: { ServerRelativeUrl: root } };
        if (path.includes('/fields?')) return { results: [{ Id: '30000000-0000-0000-0000-000000000001', InternalName: 'Title',
          EntityPropertyName: 'Title', TypeAsString: 'Text', ReadOnlyField: false, Hidden: false, FromBaseType: true, SchemaXml: '<Field />' }] };
        if (path.includes('/items?')) {
          h.reads++;
          const row = { Id: isLibrary ? 8 : 7, FSObjType: 0, FileRef: root + '/Guide.txt',
            HasUniqueRoleAssignments: h.uniqueChild, Title: h.drift && h.reads > 2 ? 'Changed' : 'Example', __metadata: { etag: '"1"' },
            Created: '2021-01-02T03:04:05Z', Modified: '2022-03-04T05:06:07Z', AuthorId: 3, EditorId: 3 };
          return { results: [row], ...(h.foreignNext ? { __next: 'https://other.example/_api/web/items' } : {}) };
        }
        if (path.includes('/AttachmentFiles?')) return { results: [{ FileName: 'Note.txt',
          ServerRelativeUrl: '/sites/source/Lists/Records/Attachments/7/Note.txt' }] };
        if (path.includes('getFileByServerRelativeUrl')) {
          const name = decodeURIComponent(path.match(/Url\('([^']+)'\)/)[1]);
          return { ETag: '"file-1"', Length: String(bytes.length), ServerRelativeUrl: name };
        }
        throw new Error('Unexpected migration request ' + path);
      },
      collection: async () => { throw new Error('Use bounded capture enumeration'); },
      readFile: async (url, size, etag) => {
        assert.strictEqual(size, bytes.length); assert.strictEqual(etag, '"file-1"');
        if (h.failure) throw new Error('Read denied for ' + url);
        return bytes;
      }
    };
    h.source = new Source(transport, async () => { throw new Error('No pages in fixture'); }, async () => []);
    h.transport = transport;
    return h;
  }
  test('deployment-content capture selects marked resources only, excludes source security/pages, and keeps payloads out of definitions', async () => {
    const h = sourceHarness(); const resource = h.value.solution.resources[0];
    resource.includeData = true; resource.preserveMetadata = true;
    resource.contentSource = { webUrl, siteId, webId, listId, fields: {} };
    const before = JSON.stringify(h.value.solution);
    const value = await h.source.capture(h.value, h.bindings, true);
    assert.strictEqual(value.migration.scope, 'deploymentContent');
    assert.strictEqual(value.migration.resources.length, 1);
    assert.strictEqual(value.migration.files.length, 1);
    assert.strictEqual(value.migration.security.length, 0);
    assert(!h.requests.some(path => path.includes('/roleassignments') || path.includes('/sitegroups')));
    assert(!h.requests.some(path => path.includes(libraryId)));
    assert.strictEqual(JSON.stringify(value.solution), before);
    assert.strictEqual(value.migration.resources[0].rows[0].audit.created, '2021-01-02T03:04:05Z');
    assert.strictEqual(value.migration.resources[0].rows[0].audit.author, 'i:0#.w|example\\reader');
    const restored = await packages.importPackage(await packages.exportPackage(value));
    assert.strictEqual(restored.migration.resources[0].rows[0].audit.modified, '2022-03-04T05:06:07Z');
    const zip = await require('jszip').loadAsync(await packages.exportPackage(value));
    assert(Object.keys(zip.files).some(name => name.endsWith('/7/Note.txt')));
  });
  test('deployment-content manifests reject source-identity tampering, omitted selected containers and unselected lookup dependencies', () => {
    for (const change of [
      value => { value.migration.resources = []; value.migration.files = []; value.migrationFiles = []; },
      value => { value.solution.resources[0].contentSource.listId = libraryId; },
      value => { value.migration.security.push({ scope: 'resource:' + value.solution.resources[0].id, unique: false, grants: [] }); }
    ]) {
      const value = contentSelection(fixture()); change(value); assert.throws(() => packages.verifyPackage(seal(value)), /Migration:/);
    }
    const value = contentSelection(fixture()); const target = e.clone(value.solution.resources[0]);
    target.id = 'lookup-target'; target.name = 'Target'; target.url = 'Target';
    delete target.includeData; delete target.contentSource;
    value.solution.resources.push(target);
    value.solution.resources[0].fields.push({ ...e.blankField(), id: 'target', internalName: 'Target', type: 'Lookup',
      lookupResourceId: target.id, lookupField: 'Title' });
    assert.throws(() => packages.verifyPackage(seal(value)), /lookup dependency/);
  });
  test('optional metadata preservation retains dates despite missing people and records actual partial results', async () => {
    const preserve = load('contentMetadata').preserveContentMetadata;
    const writes = [];
    const result = await preserve({ created: '2021-01-01T00:00:00Z', modified: '2022-01-01T00:00:00Z',
      author: 'missing', editor: 'present', warnings: [] }, 'records:7', 101, false, {
      user: async login => { if (login === 'missing') throw new Error('No existing account'); return login; },
      write: async values => { writes.push(values); return values.map(value => ({ FieldName: value.FieldName, HasException: false })); },
      read: async () => ({ Created: '2021-01-01T00:00:00Z', Modified: '2022-01-01T00:00:00Z', Author: 'operator', Editor: 'present' })
    });
    assert.deepStrictEqual(Array.from(writes[0].map(value => value.FieldName)), ['Editor', 'Created', 'Modified']);
    assert(result.warnings.some(warning => warning.includes('Author')));
    assert(!result.warnings.some(warning => warning.startsWith('Created:') || warning.startsWith('Modified:')));
    assert.strictEqual(result.actual.Author, 'operator'); assert.strictEqual(result.status, 'Completed');
  });
  test('optional metadata reports independently verified dates when a destination person cannot be reread', async () => {
    const audit = { created: '2021-01-01T00:00:00Z', author: 'present', warnings: [] };
    const result = await load('contentMetadata').preserveContentMetadata(audit, 'records:7', 101, true, {
      user: async login => login, write: async () => { throw new Error('Recovery must not write'); },
      read: async warn => { warn('Author: destination identity could not be reread'); return { Created: audit.created }; }
    });
    assert.strictEqual(result.actual.Created, audit.created);
    assert(result.warnings.some(warning => warning.includes('identity could not be reread')));
    assert(!result.warnings.some(warning => warning.startsWith('Created:')));
  });
  test('optional metadata rejects HTTP-success field errors, attempts only the accepted subset, and never blindly retries uncertain writes', async () => {
    const preserve = load('contentMetadata').preserveContentMetadata;
    const writes = [];
    const audit = { created: '2021-01-01T00:00:00Z', modified: '2022-01-01T00:00:00Z', warnings: [] };
    const transport = {
      user: async login => login,
      write: async values => { writes.push(values); return values.map(value =>
        ({ FieldName: value.FieldName, HasException: value.FieldName === 'Modified' })); },
      read: async () => ({ Created: audit.created, Modified: '2026-01-01T00:00:00Z', Author: 'operator', Editor: 'operator' })
    };
    const result = await preserve(audit, 'records:7', 101, false, transport);
    assert.strictEqual(writes.length, 2); assert.deepStrictEqual(Array.from(writes[1].map(value => value.FieldName)), ['Created']);
    assert(result.warnings.some(warning => warning.startsWith('Modified: SharePoint rejected')));
    assert.strictEqual(result.actual.Created, audit.created);
    writes.length = 0;
    transport.write = async values => { writes.push(values); throw new Error('Response lost'); };
    const uncertain = await preserve(audit, 'records:7', 101, false, transport);
    assert.strictEqual(writes.length, 1); assert(uncertain.warnings.some(warning => warning.includes('uncertain')));
    await preserve(audit, 'records:7', 101, true, transport);
    assert.strictEqual(writes.length, 1, 'recovery must inspect metadata without replaying an uncertain update');
  });
  test('live deployment capture resolves registered acquired identities without saving source payloads or changing the definition', async () => {
    const h = sourceHarness(); const Store = load('SharePointStore').SharePointStore;
    const selected = h.value.solution.resources[0];
    selected.includeData = true;
    selected.contentSource = { webUrl, siteId, webId, listId, fields: {} };
    const definition = e.clone(h.value.solution); definition.releaseId = 'c'.repeat(32);
    const s = Object.create(Store.prototype);
    s.webUrl = 'https://farm.example/sites/destination';
    const source = { id: 'source', destination: { url: webUrl, siteId, webId } };
    s.targetContext = { id: 'target', destination: { url: s.webUrl, siteId, webId: libraryId } };
    const stored = { rowId: 1, definition: h.value.solution, currentRelease: definition.releaseId,
      draftEtag: '"1"', targetEtag: '"1"', runId: '', bindings: [] };
    s.migrationTarget = () => 'target';
    s.assertStoredTarget = async () => {};
    s.preflight = async () => {};
    s.release = async () => e.clone(definition);
    s.load = async () => e.clone(stored);
    s.deploymentTargets = async () => [source];
    s.forTarget = async context => { assert.strictEqual(context, source); return { migrationSource: () => h.transport }; };
    s.packageContents = async solution => ({ solution, contents: [] });
    s.writeFile = async () => { throw new Error('Live capture must not persist a payload'); };
    const before = JSON.stringify(stored);
    const transfer = await s.captureDeploymentContent(stored);
    assert.strictEqual(transfer.live, true); assert.strictEqual(transfer.stage.size, 0);
    assert.strictEqual(JSON.stringify(stored), before);
    const refreshed = await s.captureDeploymentContent(stored, transfer.stage.capturedAt);
    assert.strictEqual(refreshed.stage.archiveHash, transfer.stage.archiveHash);
    assert.strictEqual(refreshed.value.migration.fingerprint, transfer.value.migration.fingerprint);
    s.deploymentTargets = async () => [];
    await assert.rejects(s.captureDeploymentContent(stored), /Register the acquired source/);
  });
  test('deployment-content UI requires separate download/copy consent and invalidates captured data on destination changes', () => {
    const Panel = load('components/ContentTransferPanel').ContentTransferPanel;
    const props = { store: { storageWebUrl: 'https://farm.example/registry', webUrl: 'https://farm.example/destination' },
      stored: { definition: contentSelection(fixture()).solution, draftEtag: '"1"', currentRelease: 'release', bindings: [] },
      disabled: false, busy: false, buttonDisplayMode: 'iconText', execute: action => action() };
    const panel = dialogHarness(Panel, props);
    panel.setTransfer({ value: contentSelection(fixture()), live: true, stage: {} });
    panel.state.review = { blockers: [] };
    function buttons(element, result = []) {
      if (!element || typeof element !== 'object') return result;
      if (element.type === 'button') result.push(element);
      require('react').Children.forEach(element.props && element.props.children, child => buttons(child, result));
      return result;
    }
    const controls = buttons(panel.render());
    assert(controls.find(button => button.props.title === uiStrings.ContentCopy).props.disabled);
    assert(controls.find(button => button.props.title === uiStrings.ContentExport).props.disabled);
    assert(htmlOf(panel.render()).includes('gc-command-content'));
    const old = panel.transferContext;
    const next = { ...props, store: { ...props.store, webUrl: 'https://farm.example/other' } };
    panel.componentWillReceiveProps(next); panel.props = next;
    assert.strictEqual(panel.transfer, undefined); assert.strictEqual(panel.state.review, undefined);
    assert.throws(() => panel.assertContext(old), /changed/);
  });
  test('current-state migration ZIP round-trips actual rows and file bytes separately from definition datasets', async () => {
    const value = fixture();
    const restored = await packages.importPackage(await packages.exportPackage(value));
    assert.deepStrictEqual(JSON.parse(JSON.stringify(restored.migration)), JSON.parse(JSON.stringify(value.migration)));
    assert.deepStrictEqual(Buffer.from(restored.migrationFiles[0].bytes), Buffer.from(bytes));
    assert.strictEqual(restored.migration.resources[0].rows[0].sourceId, 7);
    assert.strictEqual(restored.solution.dataSets, undefined);
  });
  test('complete migration rejects missing rows, files, scope coverage, omissions and unresolved dependencies', () => {
    for (const change of [
      value => value.migration.resources[0].itemCount++,
      value => value.migration.resources = [],
      value => value.migration.security = [],
      value => value.migration.omissions.push('Missing attachment'),
      value => value.migration.dependencies.push('Missing control package'),
      value => value.migrationFiles = [],
      value => value.migrationFiles[0].bytes = new Uint8Array([1])
    ]) {
      const value = fixture(); change(value); seal(value); assert.throws(() => packages.verifyPackage(value), /Migration:/);
    }
    const partial = fixture(); partial.migration.completeness = 'partial';
    partial.migration.omissions = ['Unsupported required content excluded by explicit partial review'];
    packages.verifyPackage(seal(partial));
    partial.migration.omissions = []; assert.throws(() => packages.verifyPackage(seal(partial)), /partial package/);
  });
  test('migration rejects unsafe paths, unknown associations and unresolved destination identities before archive import writes', () => {
    for (const path of ['../Guide.txt', '/Guide.txt', 'a//Guide.txt', 'a\\Guide.txt', '%2e%2e/Guide.txt', 'folder/../Guide.txt', 'file.txt?x', 'file.txt:stream']) {
      const value = fixture(); value.migration.files[0].path = path;
      assert.throws(() => packages.verifyPackage(seal(value)), /Migration:/);
    }
    for (const change of [
      value => value.migration.files[0].sourceItemId = 999,
      value => value.migration.files[0].sourceUrl = '/sites/other/secret.txt',
      value => value.migration.files[0].sourceUrl = '/sites/source/Lists/Other/Attachments/7/Guide.txt',
      value => value.migration.resources[0].rows[0].values = {},
      value => value.migration.resources[0].rows[0].values.$title = { principals: ['unmapped'] },
      value => value.migration.resources[0].rows[0].values.$title = { lookup: { resourceId: 'missing', sourceId: 7 } },
      value => value.migration.principals.push({ key: 'source-group', kind: 'group', name: 'Group', login: '', members: ['missing'] })
    ]) {
      const value = fixture(); change(value); assert.throws(() => packages.verifyPackage(seal(value)), /Migration:/);
    }
  });
  test('migration source captures all live list items, attachments, library files, ACLs and group-membership observations', async () => {
    const h = sourceHarness(); const before = JSON.stringify(h.value);
    const captured = await h.source.capture(h.value, h.bindings);
    assert.strictEqual(captured.migration.completeness, 'complete'); assert.strictEqual(captured.migration.resources.length, 2);
    assert.strictEqual(captured.migration.files.length, 2); assert.strictEqual(captured.migrationFiles.length, 2);
    assert.strictEqual(captured.migration.security.length, 2);
    assert.deepStrictEqual(Array.from(captured.migration.principals[0].members), ['user:3']);
    assert.strictEqual(JSON.stringify(h.value), before);
    const result = await packages.importPackage(await packages.exportPackage(captured));
    assert.strictEqual(result.migration.files.length, 2); assert(h.reads >= 4);
  });
  test('migration source blocks source drift, permission failures, unique-child security and out-of-scope continuations', async () => {
    for (const option of ['drift', 'failure', 'uniqueChild', 'foreignNext']) {
      const h = sourceHarness(); h[option] = true;
      await assert.rejects(h.source.capture(h.value, h.bindings),
        option === 'drift' ? /Source changed/ : option === 'failure' ? /Read denied/ : option === 'uniqueChild' ? /unique child permissions/ : /escaped/);
    }
  });
  test('complete capture refuses unverified prerequisites, missing controls and changed native schema rather than exporting a misleading backup', async () => {
    const h = sourceHarness(); h.value.solution.prerequisites = ['External service'];
    await assert.rejects(h.source.capture(h.value, h.bindings), /Free-text prerequisites/);
    assert.strictEqual(h.requests.length, 0);
    h.value.solution.prerequisites = [];
    const missing = new Source(h.transport, async () => {}, async () => ['Missing required control package']);
    await assert.rejects(missing.capture(h.value, h.bindings), /Missing required control package/);
    const request = h.transport.request;
    h.transport.request = async path => {
      const response = await request(path);
      if (path.includes('/fields?')) response.results.push({ Id: '30000000-0000-0000-0000-000000000002',
        InternalName: 'Uncaptured', EntityPropertyName: 'Uncaptured', TypeAsString: 'Text',
        ReadOnlyField: false, Hidden: false, FromBaseType: false, SchemaXml: '<Field />' });
      return response;
    };
    await assert.rejects(h.source.capture(h.value, h.bindings), /Writable fields are not in the solution/);
  });
  test('migration measures UTF-8 metadata and blocks oversized source collections before retaining a complete capture', async () => {
    const value = fixture(); const note = e.blankField();
    note.id = 'notes'; note.internalName = 'Notes'; note.title = 'Notes'; note.type = 'Note'; note.noteTextMode = 'plainText';
    value.solution.resources[0].fields.push(note);
    const resource = value.migration.resources[0]; const original = resource.rows[0];
    resource.rows = Array.from({ length: 50 }, (_, index) => ({ ...original, sourceId: index + 1,
      values: { $title: 'Example', notes: '\u00e9'.repeat(50000) } }));
    resource.itemCount = resource.rows.length;
    assert.throws(() => packages.verifyPackage(seal(value)), /5 MB manifest budget/);
    const h = sourceHarness(); const request = h.transport.request;
    h.transport.request = async path => {
      const response = await request(path);
      if (path.includes('/items?')) response.results[0].Title = 'x'.repeat(5000001);
      return response;
    };
    await assert.rejects(h.source.capture(h.value, h.bindings), /collection metadata exceeds the 5 MB/);
  });
  function restoreHarness() {
    const value = fixture();
    value.migration.files = []; value.migrationFiles = [];
    const field = e.blankField(); field.id = 'owner'; field.internalName = 'Owner'; field.title = 'Owner'; field.type = 'User';
    value.solution.resources[0].fields.push(field);
    value.migration.principals = [{ key: 'user:3', kind: 'user', name: 'Source person', login: 'source', members: [] }];
    value.migration.resources[0].rows[0].values.owner = { principals: ['user:3'] };
    const lookupResource = e.clone(value.solution.resources[0]); lookupResource.id = 'linked'; lookupResource.name = 'Linked';
    lookupResource.url = 'Linked'; lookupResource.fields = [];
    const lookup = e.blankField(); lookup.id = 'reference'; lookup.internalName = 'Reference'; lookup.title = 'Reference';
    lookup.type = 'Lookup'; lookup.lookupResourceId = value.solution.resources[0].id; lookup.lookupField = 'Title';
    lookupResource.fields.push(lookup); value.solution.resources.push(lookupResource);
    value.migration.resources.unshift({ resourceId: 'linked', sourceListId: libraryId, sourceRoot: '/sites/source/Lists/Linked',
      schema: hash('linked'), itemCount: 1, rows: [{ sourceId: 99, kind: 'item', path: '', etag: '"2"',
        values: { $title: 'Child', reference: { lookup: { resourceId: value.solution.resources[0].id, sourceId: 7 } } } }] });
    seal(value);
    const containers = value.migration.resources.map(resource => ({ resourceId: resource.resourceId, listId: resource.sourceListId,
      root: '/sites/destination/' + resource.resourceId, entityType: 'SP.Data.Items', markerId: restore.migrationMarkerId(value.solution.id, resource.resourceId),
      markerExists: false, fingerprint: hash('schema') }));
    const review = { archiveHash: hash('exact archive'), manifest: value.migration.fingerprint,
      definition: hash(JSON.stringify(value.solution)), target: hash('immutable target'), releaseId: 'published',
      mappings: { 'user:3': { id: 501, kind: 'user', login: 'destination', name: 'Destination person' } },
      containers, urlMappings: [], security: hash('mapped ACLs and memberships'), blockers: [], fingerprint: '' };
    review.fingerprint = restore.migrationReviewFingerprint(review);
    const h = { value, review, rows: {}, saves: [], writes: [], markers: {}, failAfterCreate: false, foreignRow: false };
    h.transport = {
      save: async journal => { h.saves.push(JSON.parse(JSON.stringify(journal))); },
      guard: async () => {},
      marker: async (container, verifyOnly) => {
        if (!h.markers[container.resourceId] && verifyOnly) throw new Error('marker missing');
        h.markers[container.resourceId] = container.markerId;
      },
      find: async (container, row, marker) => h.foreignRow ? 900 : h.rows[marker] ? h.rows[marker].id : 0,
      create: async (container, row, marker, values) => {
        h.writes.push({ container, row, marker, values });
        h.rows[marker] = { id: 800 + h.writes.length, values: JSON.stringify(values) };
        if (h.failAfterCreate) { h.failAfterCreate = false; throw new Error('lost response'); }
      },
      verify: async (container, row, marker, values) => h.rows[marker] && h.rows[marker].values === JSON.stringify(values) ? h.rows[marker].id : 0,
      attachment: async () => true
    };
    return h;
  }
  test('preservation runs after all content and reconciles an interrupted metadata checkpoint without duplicate content or metadata writes', async () => {
    const h = restoreHarness(); contentSelection(h.value);
    const resource = h.value.solution.resources[0]; resource.preserveMetadata = true;
    h.value.migration.resources.find(value => value.resourceId === resource.id).rows[0].audit =
      { created: '2021-01-01T00:00:00Z', warnings: [] };
    seal(h.value); h.review.manifest = h.value.migration.fingerprint;
    h.review.definition = hash(JSON.stringify(h.value.solution));
    h.review.fingerprint = restore.migrationReviewFingerprint(h.review);
    let auditWrites = 0; let loseCheckpoint = true;
    h.transport.audit = async (container, row, itemId, verifyOnly) => {
      assert.strictEqual(h.writes.length, 2, 'all content must finish before preservation');
      if (!verifyOnly) auditWrites++;
      return { key: container.resourceId + ':' + row.sourceId, itemId, status: 'Completed',
        requested: { Created: row.audit.created }, actual: { Created: row.audit.created }, warnings: [] };
    };
    h.transport.save = async journal => {
      if (loseCheckpoint && journal.audit && journal.audit[0].status === 'Completed') {
        loseCheckpoint = false; throw new Error('Metadata checkpoint response lost');
      }
      h.saves.push(JSON.parse(JSON.stringify(journal)));
    };
    const journal = restore.newMigrationJournal(h.review, h.value.migration);
    await assert.rejects(restore.restoreMigration(h.value.solution, h.value.migration, journal, h.transport), /checkpoint response lost/);
    const retained = h.saves[h.saves.length - 1];
    assert.strictEqual(retained.audit[0].status, 'Executing');
    await restore.restoreMigration(h.value.solution, h.value.migration, retained, h.transport);
    assert.strictEqual(auditWrites, 1); assert.strictEqual(h.writes.length, 2);
    assert(retained.completed); assert.strictEqual(retained.audit[0].status, 'Completed');
  });
  test('reviewed restoration remaps native row/user IDs and lookup dependencies using verified created identities', async () => {
    const h = restoreHarness(); const journal = restore.newMigrationJournal(h.review, h.value.migration);
    await restore.restoreMigration(h.value.solution, h.value.migration, journal, h.transport);
    assert.strictEqual(journal.completed, true);
    assert.strictEqual(h.writes.length, 2);
    assert.strictEqual(h.writes[0].values.OwnerId, 501);
    assert.strictEqual(h.writes[1].values.ReferenceId, 801);
    assert.notStrictEqual(h.writes[1].values.ReferenceId, 7);
    assert.strictEqual(h.saves[2].steps.find(step => step.key.startsWith('row:')).status, 'Pending');
    assert(h.saves.some(snapshot => snapshot.steps.some(step => step.status === 'Executing')));
    assert(h.saves[h.saves.length - 1].completed);
  });
  test('durable interrupted migration rehydrates exact reviewed identities and verifies uncertain creates without duplicate writes', async () => {
    const h = restoreHarness(); h.failAfterCreate = true;
    const journal = restore.newMigrationJournal(h.review, h.value.migration);
    await assert.rejects(restore.restoreMigration(h.value.solution, h.value.migration, journal, h.transport), /lost response/);
    const retained = JSON.parse(JSON.stringify(h.saves[h.saves.length - 1]));
    assert(retained.steps.some(step => step.status === 'Executing'));
    await restore.restoreMigration(h.value.solution, h.value.migration, retained, h.transport);
    assert.strictEqual(h.writes.length, 2); assert(retained.completed);
    const changed = JSON.parse(JSON.stringify(retained)); changed.review.target = hash('another target');
    await assert.rejects(restore.restoreMigration(h.value.solution, h.value.migration, changed, h.transport), /fingerprint/);
  });
  test('missing/changed uncertain migration writes, collisions and cyclic lookups block without blind retries', async () => {
    const h = restoreHarness(); h.failAfterCreate = true;
    const journal = restore.newMigrationJournal(h.review, h.value.migration);
    await assert.rejects(restore.restoreMigration(h.value.solution, h.value.migration, journal, h.transport), /lost response/);
    h.rows = {};
    await assert.rejects(restore.restoreMigration(h.value.solution, h.value.migration, journal, h.transport), /No create was retried/);
    assert.strictEqual(h.writes.length, 1);
    const collision = restoreHarness(); collision.foreignRow = true;
    await assert.rejects(restore.restoreMigration(collision.value.solution, collision.value.migration,
      restore.newMigrationJournal(collision.review, collision.value.migration), collision.transport), /collision/);
    assert.strictEqual(collision.writes.length, 0);
    const cycle = fixture(); const resource = cycle.migration.resources[0];
    resource.rows[0].values.cycle = { lookup: { resourceId: resource.resourceId, sourceId: 7 } };
    assert.throws(() => restore.migrationRows(cycle.migration), /cyclic/);
  });
  test('restore serializes clearing, multichoice, explicit users and portable library URLs without copying native identities', () => {
    const design = fixture().solution; const resource = design.resources[0];
    for (const [id, type] of [['clear', 'Text'], ['choices', 'MultiChoice'], ['link', 'URL']]) {
      const field = e.blankField(); field.id = id; field.internalName = id; field.title = id; field.type = type; resource.fields.push(field);
    }
    const row = { values: { $title: 'Example', clear: { clear: true }, choices: ['A', 'B'],
      link: { url: '/sites/source/Documents/Guide.txt', description: 'Guide' } } };
    const values = restore.migrationNativeValues(design, resource.id, row, {}, {},
      [{ source: '/sites/source/Documents', destination: '/sites/destination/Files' }]);
    assert.strictEqual(values.clear, null);
    assert.deepStrictEqual(Array.from(values.choices.results), ['A', 'B']);
    assert.strictEqual(values.link.Url, '/sites/destination/Files/Guide.txt');
  });
  test('migration import persists exact archive bytes and recoverable central staging before saving the draft, without native destination writes', async () => {
    const Store = load('SharePointStore').SharePointStore;
    const files = {}; let draftWrites = 0; let uploads = 0;
    function central() {
      const s = Object.create(Store.prototype);
      s.storageWebUrl = 'https://farm.example/sites/registry'; s.libraryUrl = '/sites/registry/Definitions';
      s.migrationUpload = async (web, folder, name, data) => {
        assert.strictEqual(web, s.storageWebUrl); uploads++; files[name] = { bytes: new Uint8Array(data) };
      };
      s.centralCollection = async path => {
        const exact = path.match(/Name eq '([^']+)'/); const prefix = path.match(/startswith\(Name,'([^']+)'\)/);
        return Object.keys(files).filter(name => exact ? name === decodeURIComponent(exact[1]) : prefix ? name.startsWith(prefix[1]) : true)
          .map(Name => ({ Name, ETag: '"1"' }));
      };
      s.centralRequest = async path => {
        const name = decodeURIComponent(path.match(/Url\('([^']+)'\)/)[1]).split('/').pop();
        return files[name].value;
      };
      s.writeFile = async (url, data) => { files[url.split('/').pop()] = { value: JSON.parse(JSON.stringify(data)) }; return '"1"'; };
      s.client = { get: async url => {
        const name = decodeURIComponent(url.match(/Url\('([^']+)'\)/)[1]).split('/').pop();
        const data = files[name].bytes;
        return { ok: true, headers: { get: () => String(data.length) }, arrayBuffer: async () => data.buffer };
      } };
      s.save = async definition => { draftWrites++; return { definition }; };
      s.resetImportedConfiguration = async stored => stored;
      s.request = async () => { throw new Error('Native destination must not be touched during staging'); };
      return s;
    }
    const value = fixture(); const original = await packages.exportPackage(value);
    const s = central();
    await s.importSolutionPackage(value, undefined, original);
    assert.strictEqual(draftWrites, 1); assert.strictEqual(uploads, 1);
    const restarted = central();
    const stages = await restarted.migrationStages(value.solution.id);
    assert.strictEqual(stages.length, 1); assert.strictEqual(stages[0].archiveHash, hash(original));
    const inventory = await restarted.migrationInventory({ definition: value.solution }, stages[0]);
    assert.strictEqual(inventory.manifest.files[0].sha256, hash(bytes));
    await restarted.importSolutionPackage(value, undefined, original);
    assert.strictEqual(uploads, 1);
    const archive = files['migration-archive-' + hash(original) + '.zip']; archive.bytes[100] ^= 1;
    await assert.rejects(restarted.migrationInventory({ definition: value.solution }, stages[0]), /hash\/size/);
  });
  for (const mode of ['strict', 'offline', 'live']) test(mode +
    ' offline foreign-host archives stage, review and restore through native REST adapters with durable mappings/journals and exact file hashes', async () => {
    const contentOnly = mode !== 'strict'; const liveCopy = mode === 'live';
    const Store = load('SharePointStore').SharePointStore;
    const value = fixture(); const original = value.migration.resources[0]; const resourceId = original.resourceId;
    const library = e.clone(value.solution.resources[0]); library.id = 'library'; library.kind = 'library';
    library.name = 'Library'; library.url = 'Library'; value.solution.resources.push(library);
    value.migration.resources.push({ resourceId: library.id, sourceListId: libraryId, sourceRoot: '/sites/source/Library',
      schema: hash('schema'), itemCount: 2, rows: [
        { sourceId: 20, etag: '"1"', kind: 'folder', path: 'Folder', values: { $title: 'Folder metadata' } },
        { sourceId: 21, etag: '"1"', kind: 'file', path: 'Folder/Guide.txt', values: { $title: 'File metadata' } }
      ] });
    const file = { id: 'b'.repeat(32), resourceId: library.id, sourceItemId: 21, kind: 'file', path: 'Folder/Guide.txt',
      sourceUrl: '/sites/source/Library/Folder/Guide.txt', etag: '"1"', size: bytes.length, sha256: hash(bytes) };
    value.migration.files.push(file); value.migrationFiles.push({ fileId: file.id, bytes }); seal(value);
    const containers = value.migration.resources.map(resource => ({ resourceId: resource.resourceId, listId: resource.sourceListId,
      root: '/sites/destination/' + value.solution.resources.find(candidate => candidate.id === resource.resourceId).url,
      entityType: 'SP.Data.Items', markerId: restore.migrationMarkerId(value.solution.id, resource.resourceId),
      markerExists: false, fingerprint: hash('schema') }));
    const review = { archiveHash: hash('bytes'), manifest: value.migration.fingerprint, definition: hash(JSON.stringify(value.solution)),
      target: hash('target'), releaseId: '', mappings: {}, containers, urlMappings: [], security: hash('security'), blockers: [], fingerprint: '' };
    review.fingerprint = restore.migrationReviewFingerprint(review);
    const s = Object.create(Store.prototype); s.webUrl = 'https://farm.example/sites/destination';
    const items = {}; const fields = {}; const binaries = {}; const attachmentNames = {}; let id = 100;
    const writes = [];
    const list = path => containers.find(container => path.includes(container.listId));
    const add = (container, url, kind) => {
      const item = { Id: ++id, FileRef: url, FSObjType: kind === 'folder' ? 1 : 0, HasUniqueRoleAssignments: false,
        __metadata: { etag: '"1"', type: container.entityType } };
      (items[container.listId] || (items[container.listId] = [])).push(item); return item;
    };
    s.lockedRow = async () => {}; s.verifyTarget = async () => {};
    s.assertClaim = async (solutionId, binding) => { assert.strictEqual(solutionId, value.solution.id); assert(binding); };
    s.migrationSchema = () => hash('schema');
    s.pageFileBytes = async (url, size) => { assert.strictEqual(binaries[url].length, size); return binaries[url]; };
    s.migrationUpload = async (web, folder, name, data) => {
      assert.strictEqual(web, s.webUrl); const url = folder + '/' + name;
      writes.push(['file', url]); binaries[url] = new Uint8Array(data);
      add(containers.find(container => url.startsWith(container.root + '/')), url, 'file');
    };
    s.request = async (path, method, raw) => {
      const container = list(path); const body = raw && JSON.parse(raw);
      if (path.includes('?$select=Id,ItemCount,') || path.includes('?$select=Id,Title,Description,')) return {
        Id: container.listId, ItemCount: (items[container.listId] || []).length,
        BaseTemplate: container.resourceId === library.id ? 101 : 100, RootFolder: { ServerRelativeUrl: container.root },
        ListItemEntityTypeFullName: container.entityType, ContentTypesEnabled: false, ForceCheckout: false,
        EnableModeration: false, EnableAttachments: true, Description: ''
      };
      if (path.endsWith('?$select=ItemCount')) return { ItemCount: (items[container.listId] || []).length };
      if (path.endsWith('?$select=HasUniqueRoleAssignments')) return { HasUniqueRoleAssignments: false };
      if (path.endsWith('/fields/createFieldAsXml')) {
        fields[container.listId] = [{ Id: container.markerId, InternalName: 'SIMMigrationKey', TypeAsString: 'Text',
          Description: 'SolutionInfrastructure migration identity ' + value.solution.id + ':' + container.resourceId,
          ReadOnlyField: false, Hidden: false, Indexed: true, EnforceUniqueValues: true }]; return {};
      }
      if (path.includes('/items?')) {
        const marker = path.match(/SIMMigrationKey eq '([^']+)'/)[1];
        return { results: (items[container.listId] || []).filter(item => item.SIMMigrationKey === marker) };
      }
      if (method === 'POST' && path.endsWith('/items')) {
        const item = add(container, '', 'item'); Object.assign(item, body); item.__metadata = { etag: '"1"', type: container.entityType };
        writes.push(['item', body.SIMMigrationKey]); return {};
      }
      if (path === '/web/folders' && method === 'POST') {
        const target = containers.find(candidate => body.ServerRelativeUrl.startsWith(candidate.root + '/'));
        add(target, body.ServerRelativeUrl, 'folder'); writes.push(['folder', body.ServerRelativeUrl]); return {};
      }
      if (path.endsWith('/ListItemAllFields')) {
        const url = decodeURIComponent(path.match(/Url\('([^']+)'\)/)[1]);
        return Object.keys(items).reduce((all, key) => all.concat(items[key]), []).find(item => item.FileRef === url);
      }
      if (method === 'MERGE') {
        const itemId = Number(path.match(/items\((\d+)\)/)[1]);
        const item = items[container.listId].find(candidate => candidate.Id === itemId); Object.assign(item, body);
        item.__metadata = { etag: '"2"', type: container.entityType }; return {};
      }
      throw new Error('Unexpected request ' + method + ' ' + path);
    };
    s.collection = async path => {
      const container = list(path);
      if (path.endsWith('/fields')) return [{ Id: 'fa564e0f-0c70-4ab9-b863-0177e6ddd247', InternalName: 'Title',
        EntityPropertyName: 'Title', TypeAsString: 'Text', Required: false, ReadOnlyField: false, Hidden: false,
        FromBaseType: true, SchemaXml: '<Field Type="Text" Name="Title" />' }].concat(fields[container.listId] || []);
      if (path.includes('/roleassignments?')) return [];
      if (path.includes('/AttachmentFiles?')) {
        const itemId = Number(path.match(/items\((\d+)\)/)[1]); return attachmentNames[itemId] || [];
      }
      if (path.includes('/items?')) {
        const filter = path.match(/FileRef eq '([^']+)'/);
        return filter ? (items[container.listId] || []).filter(item => item.FileRef === decodeURIComponent(filter[1])) : (items[container.listId] || []);
      }
      if (path.includes('/files?')) {
        const folder = decodeURIComponent(path.match(/Url\('([^']+)'\)/)[1]);
        return Object.keys(binaries).filter(url => url.slice(0, url.lastIndexOf('/')) === folder)
          .map(url => ({ Name: url.split('/').pop(), ServerRelativeUrl: url }));
      }
      throw new Error('Unexpected collection ' + path);
    };
    s.client = { post: async (url, configuration, options) => {
      const itemId = Number(url.match(/items\((\d+)\)/)[1]); const name = decodeURIComponent(url.match(/FileName='([^']+)'/)[1]);
      const target = containers.find(container => url.includes(container.listId));
      const fileUrl = target.root + '/Attachments/' + itemId + '/' + name;
      binaries[fileUrl] = new Uint8Array(options.body); attachmentNames[itemId] = [{ FileName: name, ServerRelativeUrl: fileUrl }];
      writes.push(['attachment', fileUrl]); return { ok: true };
    } };
    const journal = restore.newMigrationJournal(review, value.migration); const stored = { definition: value.solution, rowId: 1,
      bindings: containers.map(container => ({ resourceId: container.resourceId, listId: container.listId, fields: {}, views: {} })) };
    let saved;
    const transport = s.migrationRestoreTransport(stored, value, 'token', async () => { saved = JSON.parse(JSON.stringify(journal)); });
    await restore.restoreMigration(value.solution, value.migration, journal, transport);
    assert(saved.completed); assert.strictEqual(writes.length, 4);
    assert.strictEqual(items[libraryId].find(item => item.FSObjType === 1).Title, 'Folder metadata');
    assert.strictEqual(items[libraryId].find(item => item.FSObjType === 0).Title, 'File metadata');
    assert.deepStrictEqual(Buffer.from(binaries[containers[1].root + '/Folder/Guide.txt']), Buffer.from(bytes));
    assert(attachmentNames[101]); assert.notStrictEqual(101, original.rows[0].sourceId);
    const before = writes.length;
    await restore.restoreMigration(value.solution, value.migration, saved, s.migrationRestoreTransport(stored, value, 'token', async () => {}));
    assert.strictEqual(writes.length, before, 'verified replay must not create duplicate files, folders, rows or attachments');

    // Exercise public staging/review/restore over the same mocked native REST service, not only the transport engine.
    for (const map of [items, fields, binaries, attachmentNames]) for (const key of Object.keys(map)) delete map[key];
    id = 100; writes.length = 0;
    value.migration.source.webUrl = 'https://offline-source.example/sites/source';
    value.migration.source.webId = '20000000-0000-0000-0000-000000000009';
    value.migration.security.push({ scope: 'resource:' + library.id, unique: false, grants: [] });
    if (contentOnly) contentSelection(value);
    seal(value);
    const archiveBytes = await packages.exportPackage(value);
    const centralFiles = {}; const runRows = []; const requests = [];
    s.storageWebUrl = 'https://farm.example/sites/registry'; s.libraryUrl = '/sites/registry/Definitions';
    s.prefix = 'SIM'; s.runsType = 'SP.Data.SIMRunsListItem'; s.environment = 'Test'; s.environmentReady = true;
    const target = { id: 'd'.repeat(32), solutionId: value.solution.id, label: 'Destination', environment: 'Test',
      storage: { url: s.storageWebUrl, siteId, webId: '20000000-0000-0000-0000-000000000003' },
      destination: { url: s.webUrl, siteId, webId }, registry: 'SIM/Definitions' };
    s.targetContext = Object.freeze(target);
    const published = e.clone(value.solution); published.releaseId = 'c'.repeat(32);
    let active = { ...stored, definition: e.clone(value.solution), currentRelease: published.releaseId, draftEtag: '"draft"',
      targetEtag: '"target"', targetContext: target, runId: '', draftVersion: '1.0' };
    const nativeUpload = s.migrationUpload; const nativeRequest = s.request; const nativeCollection = s.collection;
    s.migrationUpload = async (web, folder, name, data) => {
      requests.push(web + '/_api' + folder + '/' + name);
      if (web === s.storageWebUrl) centralFiles[name] = { bytes: new Uint8Array(data), etag: '"1"' };
      else { assert.strictEqual(web, target.destination.url); await nativeUpload(web, folder, name, data); }
    };
    s.request = async (path, ...args) => {
      assert(path.startsWith('/web/')); assert.strictEqual(s.webUrl, target.destination.url);
      requests.push(s.webUrl + '/_api' + path); return nativeRequest(path, ...args);
    };
    s.collection = async path => {
      assert(path.startsWith('/web/')); assert.strictEqual(s.webUrl, target.destination.url);
      requests.push(s.webUrl + '/_api' + path); return nativeCollection(path);
    };
    s.client.get = async url => {
      requests.push(url); assert(url.startsWith(s.storageWebUrl + '/_api/'));
      const name = decodeURIComponent(url.match(/Url\('([^']+)'\)/)[1]).split('/').pop();
      const data = centralFiles[name].bytes;
      return { ok: true, headers: { get: () => String(data.length) }, arrayBuffer: async () => data.buffer };
    };
    const nativePost = s.client.post; const nativeBytes = s.pageFileBytes;
    s.client.post = async (url, ...args) => {
      requests.push(url); assert(url.startsWith(target.destination.url + '/_api/')); return nativePost(url, ...args);
    };
    s.pageFileBytes = async (url, size) => {
      assert(url.startsWith('/sites/destination/')); return nativeBytes(url, size);
    };
    s.centralCollection = async path => {
      requests.push(s.storageWebUrl + '/_api' + path);
      if (path.includes('SIMRuns')) return runRows.filter(row => path.includes(row.Title));
      const exact = path.match(/Name eq '([^']+)'/); const prefix = path.match(/startswith\(Name,'([^']+)'\)/);
      return Object.keys(centralFiles).filter(name => exact ? name === decodeURIComponent(exact[1]) : prefix ? name.startsWith(prefix[1]) : true)
        .map(Name => ({ Name, ETag: centralFiles[Name].etag }));
    };
    s.resetImportedConfiguration = async stored => stored;
    s.centralRequest = async (path, method, raw) => {
      requests.push(s.storageWebUrl + '/_api' + path);
      if (path.includes('SIMRuns')) {
        if (method === 'POST') { const row = { Id: runRows.length + 1, ...JSON.parse(raw) }; runRows.push(row); return row; }
        if (method === 'MERGE') {
          Object.assign(runRows.find(row => path.includes('items(' + row.Id + ')')), JSON.parse(raw)); return {};
        }
      }
      const name = decodeURIComponent(path.match(/Url\('([^']+)'\)/)[1]).split('/').pop();
      return JSON.parse(JSON.stringify(centralFiles[name].value));
    };
    s.writeFile = async (url, data, etag) => {
      assert(url.startsWith(s.libraryUrl + '/'));
      const name = url.split('/').pop(); const previous = centralFiles[name];
      if (etag) assert.strictEqual(previous.etag, etag);
      const version = previous ? previous.version + 1 : 1;
      centralFiles[name] = { value: JSON.parse(JSON.stringify(data)), version, etag: '"' + version + '"' };
      return centralFiles[name].etag;
    };
    s.save = async definition => { active.definition = e.clone(definition); return e.clone(active); };
    s.load = async () => e.clone(active);
    s.release = async current => { assert.strictEqual(current.currentRelease, published.releaseId); return e.clone(published); };
    s.compare = async () => ({ operations: [], blockers: [] });
    s.verifyTarget = async () => { assert.strictEqual(s.webUrl, target.destination.url); assert.strictEqual(s.targetContext, target); };
    s.preflight = async () => s.verifyTarget(); s.checkEnvironment = async () => true;
    s.security = { review: async () => ({ scopes: [], groups: [], roles: [], itemPrivacy: [], folders: [], blockers: [], fingerprint: 'desired-security' }) };
    s.resolveSecurityTarget = async (definition, kind, objectId) => ({ kind, objectId,
      path: "/web/lists(guid'" + containers.find(container => container.resourceId === objectId).listId + "')" });
    s.assertStoredTarget = async current => { assert.deepStrictEqual(JSON.parse(JSON.stringify(current.targetContext)), target); };
    s.existingClaim = async nativeId => {
      const bound = containers.find(container => container.listId === nativeId);
      return { solutionId: value.solution.id, resourceId: bound.resourceId, listId: nativeId };
    };
    s.acquire = async (current, token) => {
      await s.assertStoredTarget(current); assert.strictEqual(active.runId, ''); active.runId = token;
    };
    s.lockedRow = async (rowId, token) => { assert.strictEqual(active.runId, token); return {}; };
    s.releaseLock = async (rowId, token) => { assert.strictEqual(active.runId, token); active.runId = ''; };
    const liveTransfer = { live: true, value, stage: { formatVersion: 1, scope: 'deploymentContent', solutionId: value.solution.id,
      archiveHash: model.deploymentContentFingerprint(value.migration), capturedAt: value.migration.source.capturedAt, size: 0 } };
    let sourceReads = 0;
    s.captureDeploymentContent = async (current, capturedAt) => {
      await s.assertStoredTarget(current); sourceReads++;
      assert.strictEqual(current.runId, active.runId);
      assert.strictEqual(capturedAt, liveTransfer.stage.capturedAt);
      return liveTransfer;
    };
    const imported = liveCopy ? active : await s.importSolutionPackage(value, undefined, archiveBytes);
    assert.strictEqual(writes.length, 0, 'foreign-source archive import must only stage centrally');
    const stages = liveCopy ? [liveTransfer.stage] : await s.migrationStages(value.solution.id, contentOnly);
    assert.strictEqual((await s.migrationStages(value.solution.id, !contentOnly)).length, 0);
    assert.strictEqual(stages[0].archiveHash, liveCopy ? model.deploymentContentFingerprint(value.migration) : hash(archiveBytes));
    if (!liveCopy) {
      await s.saveMigrationMappings(imported, stages[0], {});
      assert.deepStrictEqual(JSON.parse(JSON.stringify(await s.loadMigrationMappings(active, stages[0]))), {});
    }
    const transfer = liveCopy ? liveTransfer : contentOnly ? await s.deploymentContentArchive(stages[0]) : undefined;
    const reviewContent = current => contentOnly ? s.reviewDeploymentContent(current, transfer, {}) : s.reviewMigration(current, stages[0], {});
    if (contentOnly) {
      s.security.review = async () => ({ scopes: [], groups: [{ create: true }], roles: [], itemPrivacy: [], folders: [],
        blockers: [], fingerprint: 'unapplied-security' });
      await assert.rejects(reviewContent(active), /apply the solution-defined destination security/);
      assert.strictEqual(writes.length, 0);
      s.security.review = async () => ({ scopes: [], groups: [], roles: [], itemPrivacy: [], folders: [],
        blockers: [], fingerprint: 'desired-security' });
    }
    const reviewed = await reviewContent(active);
    assert.strictEqual(reviewed.manifest, value.migration.fingerprint);
    assert.strictEqual(reviewed.containers.length, 2);
    assert.strictEqual(writes.length, 0, 'reviewing an offline archive must not write native content');
    const requestCount = requests.length;
    await assert.rejects(reviewContent({ ...active, targetContext: { ...target,
      destination: { ...target.destination, url: 'https://farm.example/sites/another' } } }));
    assert.strictEqual(requests.length, requestCount, 'a changed destination must fail before archive/native network access');
    if (contentOnly) {
      if (!liveCopy) await assert.rejects(s.reviewMigration(active, stages[0], {}), /Copy Content/);
      await s.copyDeploymentContent(active, transfer, reviewed, value.solution.name + ' @ ' + s.webUrl, () => {});
    } else await s.restoreMigrationContent(active, stages[0], reviewed, value.solution.name + ' @ ' + s.webUrl, () => {});
    const recovered = await s.migrationRecovery(active, stages[0]);
    assert(recovered.journal.completed); assert.strictEqual(active.runId, '');
    assert.strictEqual(recovered.journal.review.archiveHash, stages[0].archiveHash);
    if (liveCopy) {
      assert.strictEqual(sourceReads, 2, 'live source must be revalidated before and after the content copy');
      assert(!Object.keys(centralFiles).some(name => name.endsWith('.zip')), 'direct copying must not stage content archives');
      const descriptors = Object.keys(centralFiles).filter(name => name.startsWith('deployment-content-live-'));
      assert.strictEqual(descriptors.length, 1);
      assert.deepStrictEqual(Object.keys(centralFiles[descriptors[0]].value), ['stage']);
    }
    assert(recovered.journal.steps.every(step => step.status === 'Succeeded'));
    assert.strictEqual(writes.length, 4); assert.strictEqual(fields[listId].length, 1); assert.strictEqual(fields[libraryId].length, 1);
    assert.strictEqual(items[libraryId].find(item => item.FSObjType === 0).Title, 'File metadata');
    assert.deepStrictEqual(Buffer.from(binaries[containers[1].root + '/Folder/Guide.txt']), Buffer.from(bytes));
    assert.deepStrictEqual(Buffer.from(binaries[containers[0].root + '/Attachments/101/Guide.txt']), Buffer.from(bytes));
    assert.strictEqual(runRows[0].Status, 'Succeeded');
    assert(requests.every(url => url.startsWith(s.storageWebUrl + '/_api') || url.startsWith(target.destination.url + '/_api')));
    assert(!requests.some(url => url.includes('offline-source.example')), 'restore must never fetch archived source provenance');
  });
  test('migration UI invalidates cached ZIPs and approvals on stored-context changes and uses explicit read-only gating', () => {
    const Panel = load('components/MigrationPanel').MigrationPanel;
    const props = { store: { storageWebUrl: 'https://farm.example/registry', webUrl: 'https://farm.example/destination' },
      stored: { definition: fixture().solution, draftEtag: '"1"', currentRelease: 'release', bindings: [] },
      disabled: true, busy: false, dirty: false, buttonDisplayMode: 'text', execute: action => action() };
    const panel = new Panel(props); panel.setState = update => Object.assign(panel.state, update);
    panel.captured = { name: 'migration.zip', bytes, context: panel.contextKey };
    Object.assign(panel.state, { exportReady: true, exportReviewed: true, review: {}, memberships: {}, acknowledged: true });
    const before = panel.contextKey;
    const changed = { ...props, stored: { ...props.stored, draftEtag: '"2"' } };
    panel.componentWillReceiveProps(changed); panel.props = changed;
    assert.strictEqual(panel.captured, undefined); assert.strictEqual(panel.state.review, undefined);
    assert.strictEqual(panel.state.memberships, undefined); assert.strictEqual(panel.state.exportReviewed, false);
    assert.throws(() => panel.assertContext(before), /changed/);
    assert(panel.button('A translated label', 'View', async () => {}).props.disabled);
    assert(!panel.button('Another translated label', 'View', async () => {}, false, true).props.disabled);
    panel.props = { ...changed, busy: true };
    assert(panel.button('Another translated label', 'View', async () => {}, false, true).props.disabled);
  });
  test('a migration capture completing after a draft/target change cannot repopulate the download cache', async () => {
    const Panel = load('components/MigrationPanel').MigrationPanel;
    let finish;
    const pending = new Promise(resolve => { finish = resolve; });
    const props = { store: { storageWebUrl: 'https://farm.example/registry', webUrl: 'https://farm.example/destination',
      exportMigration: () => pending }, stored: { definition: fixture().solution, draftEtag: '"1"', currentRelease: '', bindings: [] },
      disabled: false, busy: false, dirty: false, buttonDisplayMode: 'text', execute: action => action() };
    const panel = new Panel(props); panel.setState = update => Object.assign(panel.state, update);
    function find(element) {
      if (!element || typeof element !== 'object') return undefined;
      if (element.type === 'button' && element.props.title === 'Capture and Preflight Complete Migration') return element;
      for (const child of require('react').Children.toArray(element.props && element.props.children)) {
        const found = find(child); if (found) return found;
      }
    }
    const action = find(panel.render()).props.onClick();
    const changed = { ...props, store: { ...props.store, webUrl: 'https://farm.example/another' } };
    panel.componentWillReceiveProps(changed); panel.props = changed;
    finish(fixture());
    await assert.rejects(action, /changed/);
    assert.strictEqual(panel.captured, undefined); assert.strictEqual(panel.state.exportReady, false);
  });
};

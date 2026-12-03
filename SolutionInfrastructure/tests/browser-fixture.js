/* global modules, React, ReactDOM */
'use strict';
const engine = modules.engine;
const copy = value => JSON.parse(JSON.stringify(value));
const target = window.location.origin + '/sites/mock';
let connected = false;
let records = [];
let site = [];
let reports = [];
const releases = {};
const versions = {};
const documentContents = {};
const platformContents = {}, platformConfigurations = {};
const makerStores = {};
let themeCatalog = load('themes').defaultThemeCatalog(), themeCatalogEtag = '';
const solutionThemes = {};
let sharedMakerRegistration, sharedMakerEtag = '', sharedMakerReady = false, sharedMakerSetup;
const sharedMakerPartitions = {};
const sharedMakerRoot = {
  webUrl: target,
  configurationsTitle: 'SIMMakerConfigurations', metadataTitle: 'SIMMakerMetadata', themesTitle: 'SIMMakerThemes',
  status: async () => ({ ready: sharedMakerReady }),
  reviewSetup: async () => {
    sharedMakerSetup = { administrator: 'Mock Administrator', roots: ['SIMMakerConfigurations', 'SIMMakerMetadata', 'SIMMakerThemes'] };
    return copy(sharedMakerSetup);
  },
  applySetup: async review => {
    if (JSON.stringify(review) !== JSON.stringify(sharedMakerSetup)) throw new Error('Mock shared setup review changed');
    sharedMakerReady = true;
  },
  search: async () => [{ id: 2, key: 'Example Makers', title: 'Example Makers', kind: 'group' },
    { id: 3, key: 'Example Readers', title: 'Example Readers', kind: 'group' }],
  resolve: async candidate => ({ id: candidate.id, loginName: candidate.key, title: candidate.title, kind: candidate.kind, webUrl: target }),
  forSolution: solutionId => {
    if (!sharedMakerPartitions[solutionId]) {
      let access, publication, serial = 0;
      const configurations = {};
      const source = () => records.find(record => record.definition.id === solutionId);
      const partition = {
        scope: { solutionId, destinationWebUrl: target },
        scopeKey: lookup('js-sha256').sha256(solutionId + ':' + target),
        reviewAccess: async (makers, readers) => { access = { makers: copy(makers), readers: copy(readers), scope: partition.scope }; return copy(access); },
        applyAccess: async review => { if (!access || JSON.stringify(review) !== JSON.stringify(access)) throw new Error('Mock shared audience changed'); },
        previewMetadata: async () => load('MakerStorage').makerProjection({
          solution: await store.release(source()), bindings: source().bindings, policy: managedColumnPolicy
        }, target),
        publication: async () => { if (!publication) throw new Error('Publish shared Maker metadata first'); return copy(publication); },
        publishMetadata: async expected => {
          if (JSON.stringify(expected) !== JSON.stringify(await partition.previewMetadata())) throw new Error('Mock metadata review changed');
          publication = { publicationId: engine.newId(), releaseId: expected.releaseId }; return copy(publication);
        },
        registerConfiguration: async value => {
          const raw = engine.newId(), configurationId = raw.slice(0, 8) + '-' + raw.slice(8, 12) + '-' + raw.slice(12, 16) + '-' + raw.slice(16, 20) + '-' + raw.slice(20);
          configurations[configurationId] = { value: { ...copy(value), configurationId }, itemId: ++serial, etag: '"1"' };
          return copy(configurations[configurationId]);
        },
        readConfiguration: async id => configurations[id] ? copy(configurations[id]) : undefined,
        saveConfiguration: async (value, etag) => {
          const before = configurations[value.configurationId];
          if (!before || before.etag !== etag) throw new Error('Mock configuration changed');
          configurations[value.configurationId] = { value: copy(value), itemId: before.itemId, etag: etag + '1' };
          return copy(configurations[value.configurationId]);
        }
      };
      sharedMakerPartitions[solutionId] = partition;
    }
    return sharedMakerPartitions[solutionId];
  }
};
let platformEnvironments = [], platformCatalogEtag = '';
let managedColumnPolicy = { formatVersion: 1, revision: 0, columns: [] }, managedColumnEtag = '';
const assetFiles = {}, assetFolders = new Set();
const assetFolderOwners = {};
const pagesRoot = '/sites/mock/SitePages';
const pages = [
  { title: 'Home page', serverRelativeUrl: pagesRoot + '/Home.aspx' },
  { title: 'Leadership announcements', serverRelativeUrl: pagesRoot + '/Announcements.aspx' },
  { title: 'Operations dashboard', serverRelativeUrl: pagesRoot + '/Operations/Dashboard.aspx' }
];
function assertCurrent(stored) {
  const record = records.filter(row => row.rowId === stored.rowId)[0];
  if (!record || record.etag !== stored.etag || record.runId) { throw new Error('Mock stale editor or execution lock.'); }
  return record;
}
const store = {
  webUrl: target,
  storageWebUrl: target,
  sharedMakerSettings: async () => ({ value: sharedMakerRegistration && copy(sharedMakerRegistration), etag: sharedMakerEtag }),
  sharedMakerCandidate: async url => {
    if (url !== target) throw new Error('Choose the local mock Maker storage web');
    return sharedMakerRoot;
  },
  saveSharedMakerSettings: async (url, etag) => {
    if (!sharedMakerReady || url !== target || etag !== sharedMakerEtag) throw new Error('Mock shared Maker setup or registration changed');
    sharedMakerRegistration = { formatVersion: 1, storage: { url: target }, prefix: 'SIM' }; sharedMakerEtag += '1';
  },
  sharedMakerStorage: async () => {
    if (!sharedMakerRegistration) throw new Error('Configure shared Maker storage in Global Settings first');
    return sharedMakerRoot;
  },
  sharedMakerSolution: async stored => (await store.sharedMakerStorage()).forSolution(stored.definition.id, target),
  themeCatalog: async () => ({ value: copy(themeCatalog), etag: themeCatalogEtag }),
  saveThemeCatalog: async (value, etag) => {
    if (etag !== themeCatalogEtag) throw new Error('Mock global themes changed');
    themeCatalog = load('themes').advanceThemeCatalog(value, themeCatalog); themeCatalogEtag += '1';
  },
  solutionTheme: async solutionId => solutionThemes[solutionId] ? copy(solutionThemes[solutionId]) :
    { value: load('themes').initialSolutionTheme(solutionId, themeCatalog), etag: '' },
  saveSolutionTheme: async (stored, value, etag) => {
    assertCurrent(stored); load('themes').validateSolutionTheme(value, stored.definition.id);
    const current = await store.solutionTheme(stored.definition.id);
    if (current.etag !== etag || current.value.revision !== value.revision) throw new Error('Mock solution theme changed');
    const next = copy(value); next.revision++;
    solutionThemes[stored.definition.id] = { value: next, etag: etag + '1' };
  },
  makerStorage: stored => {
    const solutionId = stored.definition.id;
    if (!makerStores[solutionId]) {
      let ready = false, publication, reviewed;
      const configurations = {};
      const projection = async () => load('MakerStorage').makerProjection({
        solution: await store.release(stored), bindings: assertCurrent(stored).bindings, policy: managedColumnPolicy
      }, target);
      const principals = [{ id: 2, title: 'Example Makers', loginName: 'Example Makers', kind: 'group', webUrl: target }];
      const stem = 'SIMMaker' + lookup('js-sha256').sha256(solutionId).slice(0, 20);
      const storage = {
        configurationsTitle: stem + 'Configurations', metadataTitle: stem + 'Metadata',
        search: async () => principals.map(value => ({ id: value.id, title: value.title, key: value.loginName, kind: value.kind })),
        resolve: async candidate => { const principal = principals.find(value => value.id === candidate.id); if (!principal) throw new Error('Unknown mock Maker'); return copy(principal); },
        status: async () => ({ ready }),
        review: async selected => {
          reviewed = { projection: await projection(), access: { administrator: { title: 'Mock Administrator' }, principals: copy(selected),
            scopes: [storage.configurationsTitle, storage.metadataTitle].map(title => ({ title, children: [], assignments: [] })) } };
          return copy(reviewed);
        },
        apply: async review => {
          if (JSON.stringify(review) !== JSON.stringify(reviewed)) throw new Error('Stale mock review');
          ready = true;
        },
        previewMetadata: projection,
        publishMetadata: async expected => {
          if (!ready || JSON.stringify(expected) !== JSON.stringify(await projection())) throw new Error('Stale mock metadata');
          publication = { publicationId: engine.newId(), releaseId: expected.releaseId }; return copy(publication);
        },
        publication: async () => { if (!publication) throw new Error('Publish Maker metadata first'); return copy(publication); },
        readConfiguration: async id => configurations[id] ? copy(configurations[id]) : undefined,
        saveConfiguration: async (value, etag) => {
          if (!publication || value.metadataPublicationId !== publication.publicationId) throw new Error('Stale mock publication');
          const previous = configurations[value.configurationId];
          if ((previous ? previous.etag : '') !== etag) throw new Error('Stale mock configuration');
          if (!(await projection()).resources.some(resource => resource.resourceId === value.resourceId)) throw new Error('Unknown mock resource');
          configurations[value.configurationId] = { value: copy(value), itemId: 1, etag: etag + '1' };
          return copy(configurations[value.configurationId]);
        }
      };
      makerStores[solutionId] = storage;
    }
    return makerStores[solutionId];
  },
  sharedDeploymentTargets: async () => [],
  deploymentTargets: async () => [],
  environment: undefined,
  environmentReady: false,
  managedColumnPolicy: async () => ({ value: copy(managedColumnPolicy), etag: managedColumnEtag }),
  saveManagedColumnPolicy: async (value, etag) => {
    load('managedColumns').validateManagedColumnPolicy(value);
    if (etag !== managedColumnEtag || value.revision !== managedColumnPolicy.revision) { throw new Error('Mock managed column policy changed'); }
    managedColumnPolicy = copy(value); managedColumnPolicy.revision++; managedColumnEtag += '1';
  },
  managedSiteColumns: async () => [{
    field: Object.assign(engine.blankField(), { id: 'policy_12345678123412341234123456789012',
      internalName: 'Security', title: 'Security', type: 'Choice', choices: ['Internal', 'Restricted'], defaultValue: 'Internal' }),
    fieldId: '12345678-1234-1234-1234-123456789012'
  }],
  documentsReady: true,
  powerPlatformReady: true,
  powerPlatformEnvironments: async () => ({ value: copy(platformEnvironments), etag: platformCatalogEtag }),
  savePowerPlatformEnvironments: async (value, etag) => {
    load('powerPlatformTargets').validatePowerPlatformEnvironments(value);
    if (etag !== platformCatalogEtag) { throw new Error('Mock environment catalog changed'); }
    platformEnvironments = copy(value); platformCatalogEtag += '1';
  },
  powerPlatformConfiguration: async solutionId => ({
    value: copy(platformConfigurations[solutionId] ? platformConfigurations[solutionId].value :
      load('powerPlatformTargets').emptyPowerPlatformConfiguration(solutionId)),
    etag: platformConfigurations[solutionId] ? platformConfigurations[solutionId].etag : ''
  }),
  savePowerPlatformConfiguration: async (stored, value, etag) => {
    assertCurrent(stored); load('powerPlatformTargets').validatePowerPlatformConfiguration(value, stored.definition.id);
    const previous = platformConfigurations[stored.definition.id];
    if ((previous ? previous.etag : '') !== etag) { throw new Error('Mock Power Platform configuration changed'); }
    platformConfigurations[stored.definition.id] = { value: copy(value), etag: etag + '1' };
  },
  powerPlatformContent: async artifact => {
    const bytes = platformContents[artifact.contentId];
    if (!bytes) { throw new Error('Mock Power Platform artifact missing'); }
    load('powerPlatform').verifyPowerPlatformContent({ artifact, bytes }); return new Uint8Array(bytes);
  },
  capturePowerPlatform: async (stored, bytes, previousId) => {
    assertCurrent(stored);
    const previous = (stored.definition.powerPlatform || []).find(artifact => artifact.id === previousId);
    const content = await load('powerPlatform').inspectPowerPlatformPackage(bytes, previous);
    const definition = copy(stored.definition);
    platformContents[content.artifact.contentId] = new Uint8Array(bytes);
    definition.powerPlatform = (definition.powerPlatform || []).filter(artifact => artifact.id !== previousId).concat([content.artifact]);
    return store.save(definition, stored);
  },
  issues: {
    ready: false,
    connect: async () => false,
    reporterDocuments: { connect: async () => false }
  },
  connect: async () => connected,
  initialize: async () => { connected = true; },
  titleDefaults: async () => ({ internalName: 'Title', title: 'Title', description: '' }),
  readBuiltInColumns: async binding => {
    const actual = site.filter(value => value.id === binding.listId)[0];
    if (!actual) { throw new Error('Mock target list not found'); }
    return copy(actual.fields.filter(field => ['Title', 'ID', 'Created', 'Modified', 'Author', 'Editor', 'FileLeafRef'].includes(field.internalName)));
  },
  listSolutions: async () => records.map(row => ({ Id: row.rowId, Title: row.definition.name, SolutionId: row.definition.id })),
  isNamingLocked: async stored => stored.bindings.some(binding => site.some(list => list.id === binding.listId)) ||
    engine.solutionAssets(stored.definition).length > 0 && assetFolders.has(load('pagePortability').solutionAssetFolder(stored.definition, target)),
  load: async rowId => {
    const row = records.filter(record => record.rowId === rowId)[0];
    if (!row) { throw new Error('Mock record not found'); }
    return copy(row);
  },
  save: async (definition, stored, uploads = []) => {
    engine.validateSolution(definition);
    const current = stored ? assertCurrent(stored) : undefined;
    const previousAssets = stored ? engine.solutionAssets(stored.definition) : [];
    if (engine.solutionAssets(definition).some(asset => !previousAssets.some(previous => previous.id === asset.id) ||
      uploads.some(upload => upload.document.id === asset.id))) {
      if (!store.environmentReady) { throw new Error('Confirm the destination environment before adding an asset.'); }
      const folder = load('pagePortability').solutionAssetFolder(definition, target);
      if (assetFolders.has(folder) && assetFolderOwners[folder] !== definition.id) { throw new Error('Asset folder belongs to another solution.'); }
      assetFolderOwners[folder] = definition.id; assetFolders.add(folder);
    }
    uploads.forEach(content => {
      modules.package.verifyDocumentContent(content.document, content.bytes);
      documentContents[definition.id + '-' + content.document.contentId] = new Uint8Array(content.bytes);
    });
    let row;
    if (stored) {
      row = current;
      versions[row.rowId].push({ id: versions[row.rowId].length + 1, definition: copy(row.definition) });
      row.definition = copy(definition);
      row.definition.releaseId = '';
      row.etag += '1'; row.draftEtag = row.etag;
    } else {
      row = { rowId: records.length + 1, definition: copy(definition), etag: '1', draftEtag: '1',
        bindings: [], currentRelease: '', lastApplied: '', runId: '', resourceEtags: {} };
      records.push(row); versions[row.rowId] = [];
    }
    return copy(row);
  },
  publish: async stored => {
    await store.packageContents(stored.definition);
    const row = assertCurrent(stored);
    const release = copy(row.definition); release.releaseId = engine.newId();
    releases[release.releaseId] = release; row.currentRelease = release.releaseId; row.etag += '1';
    return copy(row);
  },
  compare: async (stored, cleanup) => {
    const row = assertCurrent(stored);
    return engine.makePlan(releases[row.currentRelease], target, site, row.bindings, cleanup);
  },
  apply: async (stored, approved, cleanup, confirmation, progress) => {
    const row = assertCurrent(stored);
    if (confirmation !== row.definition.name) { throw new Error('Mock authorization failed'); }
    const current = await store.compare(stored, cleanup);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length) { throw new Error('Mock stale/blocked plan'); }
    const report = { id: engine.newId(), solutionId: row.definition.id, releaseId: row.currentRelease, target,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: current.operations.map(op => ({ key: op.key, label: op.label, status: 'Pending', error: '' })) };
    progress(copy(report));
    for (let index = 0; index < current.operations.length; index++) {
      const op = current.operations[index];
      const resource = approved.solution.resources.filter(value => value.id === op.resourceId)[0];
      let binding = row.bindings.filter(value => value.resourceId === op.resourceId)[0];
      let actual = binding && site.filter(value => value.id === binding.listId)[0];
      if (op.action === 'createResource') {
        const guid = engine.newId().replace(/^(.{8})(.{4})(.{4})(.{4})(.{12})$/, '$1-$2-$3-$4-$5');
        binding = { resourceId: resource.id, listId: guid, url: resource.url, fields: {}, views: {} }; row.bindings.push(binding);
        actual = { id: guid, title: '', url: '/sites/mock/' + resource.url, kind: resource.kind, description: '',
          versioning: false, itemCount: 0, fields: [{
            id: engine.titleFieldId, internalName: 'Title', title: 'Title', description: '', type: 'Text',
            required: false, indexed: false, choices: [], defaultValue: '', lookupList: '', lookupField: '',
            protected: true, metadataWritable: true
          }], views: [] }; site.push(actual);
      } else if (op.action === 'updateResource') {
        actual.title = engine.resourceTitle(approved.solution, resource); actual.description = resource.description; actual.versioning = resource.versioning;
      } else if (op.action === 'updateBuiltInField') {
        Object.assign(actual.fields.filter(field => field.internalName === 'Title')[0], copy(resource.builtInOverrides[0]));
      } else if (op.action === 'createField' || op.action === 'updateField') {
        const field = resource.fields.filter(value => value.id === op.objectId)[0];
        const id = binding.fields[field.id] ? binding.fields[field.id].id : engine.newId();
        const previous = actual.fields.filter(value => value.id === id)[0];
        actual.fields = actual.fields.filter(value => value.id !== id);
        actual.fields.push({ ...copy(field), id, protected: false,
          enforceUniqueValues: field.enforceUniqueValues !== undefined ? field.enforceUniqueValues : previous ? previous.enforceUniqueValues : false,
          dateTimeFormat: field.dateTimeFormat !== undefined ? field.dateTimeFormat : previous ? previous.dateTimeFormat : field.type === 'DateTime' ? 'dateTime' : undefined,
          userSelectionMode: field.userSelectionMode !== undefined ? field.userSelectionMode : previous ? previous.userSelectionMode : field.type === 'User' ? 'peopleOnly' : undefined,
          noteTextMode: field.noteTextMode !== undefined ? field.noteTextMode : previous ? previous.noteTextMode : field.type === 'Note' ? 'plainText' : undefined,
          lookupList: field.lookupResourceId
          ? row.bindings.filter(value => value.resourceId === field.lookupResourceId)[0].listId : '' });
        binding.fields[field.id] = { id, name: field.internalName };
      } else if (op.action === 'createView' || op.action === 'updateView') {
        const view = resource.views.filter(value => value.id === op.objectId)[0];
        const id = binding.views[view.id] ? binding.views[view.id].id : engine.newId();
        actual.views = actual.views.filter(value => value.id !== id); actual.views.push({ ...copy(view), id, defaultView: false });
        binding.views[view.id] = { id, name: view.title };
      } else if (op.action === 'deleteField') {
        actual.fields = actual.fields.filter(value => value.id !== binding.fields[op.objectId].id); delete binding.fields[op.objectId];
      } else if (op.action === 'deleteView') {
        actual.views = actual.views.filter(value => value.id !== binding.views[op.objectId].id); delete binding.views[op.objectId];
      } else if (op.action === 'deleteResource') {
        site = site.filter(value => value.id !== binding.listId); row.bindings = row.bindings.filter(value => value !== binding);
      } else { throw new Error('Unsupported mock operation'); }
      report.operations[index].status = 'Succeeded'; progress(copy(report));
    }
    const verified = engine.makePlan(approved.solution, target, site, row.bindings, cleanup);
    if (verified.operations.length || verified.blockers.length) { throw new Error('Mock post-apply differences'); }
    row.lastApplied = row.currentRelease; row.etag += '1'; report.status = 'Succeeded'; report.finished = new Date().toISOString();
    reports.push(report); progress(copy(report)); return copy(report);
  },
  history: async stored => versions[stored.rowId].map(version => ({ id: version.id, label: version.id + '.0', created: '2026-11-11', author: 'Mock editor' })),
  historical: async (stored, id) => copy(versions[stored.rowId].filter(version => version.id === id)[0].definition),
  historicalResource: async (stored, resourceId, id) => copy(versions[stored.rowId].filter(version => version.id === id)[0].definition.resources.filter(resource => resource.id === resourceId)[0]),
  restore: async (stored, definition) => store.save(definition, stored),
  restoreResource: async (stored, resource) => {
    const definition = copy(stored.definition);
    const index = definition.resources.findIndex(value => value.id === resource.id);
    definition.resources[index] = resource;
    return store.save(definition, stored);
  },
  runs: async solutionId => reports.filter(report => report.solutionId === solutionId).map((report, index) => ({
    Id: index + 1, Title: report.id, SolutionId: solutionId, ReleaseId: report.releaseId, Status: report.status, ReportUrl: ''
  })),
  readRun: async id => copy(reports.filter(report => report.id === id)[0]),
  browsePages: async (folderUrl = '') => {
    const folder = folderUrl || pagesRoot;
    if (!pageFolders.has(folder)) { throw new Error('Mock folder not found'); }
    const entries = pages.filter(page => page.serverRelativeUrl.slice(0, page.serverRelativeUrl.lastIndexOf('/')) === folder).map(page => ({
      name: page.serverRelativeUrl.slice(page.serverRelativeUrl.lastIndexOf('/') + 1), title: page.title,
      serverRelativeUrl: page.serverRelativeUrl, isFolder: false
    }));
    if (folder === pagesRoot) {
      Array.from(pageFolders).filter(url => url.startsWith(pagesRoot + '/') && !url.slice(pagesRoot.length + 1).includes('/')).forEach(url => {
        const name = url.slice(pagesRoot.length + 1);
        entries.unshift({ name, title: name, serverRelativeUrl: url, isFolder: true });
      });
    }
    return { rootUrl: pagesRoot, folderUrl: folder, parentUrl: folder === pagesRoot ? '' : pagesRoot, entries };
  },
  capturePage: async url => {
    const value = pages.filter(page => page.serverRelativeUrl === url)[0];
    if (!value) { throw new Error('Mock page not found'); }
    return { ...copy(value), id: engine.newId(), sourceWeb: target, componentIds: [], canvas: '<div>Mock page snapshot</div>' };
  },
  documentUrl: value => window.location.origin + '/mock-document/' + value.contentId + '?web=1',
  documentContent: async (solutionId, value) => {
    const content = documentContents[solutionId + '-' + value.contentId];
    if (!content) { throw new Error('Mock historical document is missing.'); }
    modules.package.verifyDocumentContent(value, content);
    return new Uint8Array(content);
  },
  packageContents: async definition => ({
    solution: copy(definition),
    powerPlatformContents: await Promise.all((definition.powerPlatform || []).map(async artifact => ({
      artifact: copy(artifact), bytes: await store.powerPlatformContent(artifact)
    }))),
    contents: await Promise.all((definition.documents || []).map(async value => ({
      document: copy(value), bytes: await store.documentContent(definition.id, value)
    })))
  }),
  uploadDocument: async (stored, name, bytes, category, description, previousId, asset, sourceUrl) => {
    assertCurrent(stored);
    const definition = copy(stored.definition);
    const documents = definition.documents || [];
    const previous = documents.filter(value => value.id === previousId)[0];
    if (previousId && !previous) { throw new Error('Mock replacement document is missing.'); }
    const value = { id: previous ? previous.id : engine.newId(), contentId: engine.newId(), revision: previous ? previous.revision + 1 : 1,
      name, category, description, uploaded: new Date().toISOString(), size: bytes.length, sha256: window.sha256(bytes) };
    if (asset || previous && previous.asset) { value.asset = true; }
    if (value.asset && (!previous || previous.assetFileName !== undefined)) { value.assetFileName = engine.readableAssetFileName(value); }
    if (sourceUrl || previous && previous.sourceUrl) { value.sourceUrl = sourceUrl || previous.sourceUrl; }
    definition.documents = previous ? documents.map(document => document.id === previousId ? value : document) : documents.concat([value]);
    engine.validateSolution(definition);
    documentContents[definition.id + '-' + value.contentId] = new Uint8Array(bytes);
    return store.save(definition, stored);
  },
  removeDocument: async (stored, id) => {
    const definition = copy(stored.definition);
    definition.documents = (definition.documents || []).filter(value => value.id !== id);
    return store.save(definition, stored);
  },
  updateDocumentProperties: async (stored, id, category, description) => {
    return modules.store.SharePointStore.prototype.updateDocumentProperties.call({
      documentMetadata: async (solutionId, document) => store.documentContent(solutionId, document),
      save: store.save
    }, stored, id, category, description);
  },
  importSolutionPackage: async (value, existing) => {
    modules.package.verifyPackage(value);
    if (existing) { assertCurrent(existing); }
    value.contents.forEach(content => { documentContents[value.solution.id + '-' + content.document.contentId] = new Uint8Array(content.bytes); });
    const definition = copy(value.solution); definition.releaseId = '';
    return store.save(definition, existing);
  },
  publishedReleases: async stored => Object.keys(releases).filter(id => releases[id].id === stored.definition.id)
    .map(id => ({ id, created: '2026-11-11T00:00:00.000Z' })),
  publishedDefinition: async (stored, id) => {
    const definition = releases[id];
    if (!definition || definition.id !== stored.definition.id) { throw new Error('Mock release is missing.'); }
    return copy(definition);
  },
  release: async stored => store.publishedDefinition(stored, stored.currentRelease),
  captureResource: async () => { throw new Error('Mock schema capture requires a real farm GUID.'); },
  inventory: async () => copy(site),
  adopt: async () => { throw new Error('Mock adoption requires a real farm GUID.'); },
  recoverLock: async () => { throw new Error('Mock has no interrupted execution.'); },
  repairOwnership: async stored => copy(assertCurrent(stored)),
  repairCreation: async () => { throw new Error('Mock has no incomplete creation.'); }
};
const pageComponent = '11111111-2222-3333-4444-555555555555';
const pageTitleRegion = { id: 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788', title: 'Banner', dataVersion: '1.7',
  properties: { imageSource: '/sites/mock/SiteAssets/header-only.png', authorId: 7 } };
const pageFields = [
  { InternalName: 'Title', TypeAsString: 'Text' },
  { InternalName: 'Description', TypeAsString: 'Note' },
  { InternalName: 'PageLayoutType', TypeAsString: 'Choice' }
].map(field => ({ ...field, ReadOnlyField: false, Hidden: false, FromBaseType: true }));
const pageAdapter = new modules.store.SharePointStore({}, target, 'SIM', 'SIMDefinitions', false);
const pageFolders = new Set([pagesRoot, pagesRoot + '/Operations']);
const pageClaims = {};
['CanvasContent1', 'LayoutWebpartsContent', 'PromotedState'].forEach(name => pageFields.push({
  InternalName: name, TypeAsString: name === 'PromotedState' ? 'Number' : 'Note', ReadOnlyField: false, Hidden: false, FromBaseType: true
}));
pageAdapter.libraryUrl = '/sites/mock/SIMDefinitions';
pageAdapter.preflight = async () => {};
pageAdapter.release = stored => store.release(stored);
pageAdapter.compare = (stored, cleanup) => store.compare(stored, cleanup);
pageAdapter.documentContent = (solutionId, value) => store.documentContent(solutionId, value);
pageAdapter.lists = async () => [{
  Id: pageComponent, BaseTemplate: 119, RootFolder: { ServerRelativeUrl: pagesRoot }
}];
pageAdapter.collection = async path => {
  const decoded = decodeURIComponent(path);
  if (path.endsWith('/fields')) {
    const fields = pageFields.map(field => field.InternalName === 'Description' && window.simFixture.readOnlyPageDescription ?
      { ...field, ReadOnlyField: true, TypeAsString: 'Computed' } : field);
    if (!window.simFixture.nativePageMetadata) { return fields; }
    return fields.filter(field => field.InternalName !== 'PageLayoutType').map(field => field.InternalName === 'PromotedState' ?
      { ...field, ReadOnlyField: true, TypeAsString: 'Computed' } : field).concat([{
        InternalName: 'BannerImageUrl', TypeAsString: 'URL', ReadOnlyField: false, Hidden: false, FromBaseType: true
      }]);
  }
  if (decoded.includes('/folders?')) {
    const parent = decoded.match(/getFolderByServerRelativeUrl\('([^']+)'\)/)[1];
    return Array.from(pageFolders).filter(url => url.startsWith(parent + '/') && !url.slice(parent.length + 1).includes('/')).map(ServerRelativeUrl => ({ ServerRelativeUrl }));
  }
  if (decoded.includes('/items?')) {
    const match = decoded.match(/FileRef eq '([^']+)'/);
    return match && pages.some(value => value.serverRelativeUrl === match[1]) ? [{ Id: 1 }] : [];
  }
  if (decoded.includes('SIMDefinitions') && decoded.includes("Name eq '")) {
    const name = decoded.match(/Name eq '([^']+)'/)[1];
    return pageClaims[name] ? [{ Name: name }] : [];
  }
  if (path.includes('SIMDefinitions')) { return []; }
  throw new Error('Unimplemented mock page collection: ' + path);
};
pageAdapter.request = async (path, method, body, etag) => {
  const decoded = decodeURIComponent(path);
  if (path === '/web/GetClientSideWebParts') {
    if (window.simFixture.pageCatalogError) { throw new Error('Mock catalog unavailable'); }
    return { GetClientSideWebParts: JSON.stringify(window.simFixture.missingPageControls ? [] :
      [{ Id: pageComponent, Manifest: JSON.stringify(window.simFixture.invalidPageManifest ? { id: pageComponent } :
        { id: pageComponent, version: window.simFixture.pageControlVersion || '1.0.0', alias: 'FixtureControl' }) }]) };
  }
  if (path.startsWith('/sitepages/pages(')) { return { PageLayoutType: 'Article' }; }
  if (path === '/web?$select=Id' || path === '/site?$select=Id') { return { Id: pageComponent }; }
  if (path === '/web/currentuser?$select=Id') { return { Id: 7 }; }
  if (path.endsWith('/EffectiveBasePermissions')) { return { Low: 6, High: 0 }; }
  if (path.includes('EnableMinorVersions')) { return { EnableVersioning: true, EnableMinorVersions: true }; }
  if (decoded.includes('/web/folders/add')) { pageFolders.add(decoded.match(/url='([^']+)'/)[1]); return {}; }
  if (decoded.includes('AddTemplateFile')) {
    const url = decoded.match(/urlOfFile='([^']+)'/)[1];
    if (pages.some(value => value.serverRelativeUrl === url)) { throw new Error('Mock page already exists'); }
    pages.push({ title: '', serverRelativeUrl: url, checkout: 2, level: 2,
      item: { __metadata: { type: 'SP.Data.SitePagesItem', etag: '"1"' }, Id: pages.length + 1, Title: '', CanvasContent1: '', LayoutWebpartsContent: '', PromotedState: 0 } });
    return {};
  }
  if (decoded.includes('getFileByServerRelativeUrl')) {
    const url = decoded.match(/getFileByServerRelativeUrl\('([^']+)'\)/)[1];
    const name = url.slice(url.lastIndexOf('/') + 1);
    if (path.endsWith('/$value') && pageClaims[name]) { return copy(pageClaims[name]); }
    const value = pages.filter(item => item.serverRelativeUrl === url)[0];
    if (!value) { throw new Error('Mock page not found'); }
    if (path.includes('?$select=CheckOutType')) { return { CheckOutType: value.checkout === undefined ? 2 : value.checkout, CheckedOutByUser: { Id: 7 } }; }
    if (value.item) {
      if (path.endsWith('/CheckOut()')) { value.checkout = 0; return {}; }
      if (path.includes('/CheckIn(')) { value.checkout = 2; value.level = 2; return {}; }
      if (path.includes('?$select=Level')) { return { Level: value.level }; }
      if (path.endsWith('/listItemAllFields') || path.includes('/listItemAllFields?')) {
        if (method === 'MERGE') {
          if (etag !== value.item.__metadata.etag) { throw new Error('Mock stale page'); }
          Object.assign(value.item, JSON.parse(body)); value.item.__metadata.etag = '"2"'; value.title = value.item.Title;
        }
        return copy(value.item);
      }
    }
  }
  if (path.endsWith('/listItemAllFields') || path.includes('/listItemAllFields?')) {
    const url = decodeURIComponent(path).match(/getFileByServerRelativeUrl\('([^']+)'\)/)[1];
    const value = pages.filter(item => item.serverRelativeUrl === url)[0];
    if (!value) { throw new Error('Mock page not found'); }
    return { __metadata: { type: 'SP.Data.SitePagesItem', etag: '"1"' }, Id: pages.indexOf(value) + 1, Title: value.title, Description: 'Mock portable page',
      ClientSideApplicationId: 'b6917cb1-93a0-4b97-a84d-7cf49975d4ec', ContentTypeId: '0x0101009D1CB255DA76424F860D91F20E6C4118',
      PageLayoutType: window.simFixture.nativePageMetadata ? undefined : 'Article', PromotedState: 0,
      BannerImageUrl: { Url: window.location.origin + '/_layouts/15/images/sitepagethumbnail.png', Description: '' },
      CanvasContent1: '<div data-sp-canvascontrol=""><div data-sp-webpartdata="' +
        engine.xml(JSON.stringify(pageTitleRegion)) + '"></div></div><div data-sp-webpartdata="' +
        engine.xml(JSON.stringify({ id: pageComponent, title: 'Fixture Control', dataVersion: '1.0', properties: {} })) + '"></div>',
      LayoutWebpartsContent: JSON.stringify([pageTitleRegion]), AuthorId: 7 };
  }
  if (method === 'POST' && path.endsWith('/items')) { return { Id: reports.length + 1 }; }
  if (method === 'MERGE' && path.includes('SIMRuns')) { return {}; }
  throw new Error('Unimplemented mock page request: ' + path);
};
pageAdapter.readDefinition = async url => {
  const row = records.find(value => url.endsWith('/' + value.definition.id + '-draft.json'));
  if (!row) { throw new Error('Mock definition missing'); }
  return { definition: copy(row.definition), etag: row.draftEtag };
};
pageAdapter.writeFile = async (url, value, etag) => {
  const name = url.slice(url.lastIndexOf('/') + 1);
  if (name.startsWith('page-ownership-')) {
    if (pageClaims[name]) { throw new Error('Mock immutable page claim exists'); } pageClaims[name] = copy(value);
  } else if (name.endsWith('-draft.json')) {
    const row = records.find(record => name === record.definition.id + '-draft.json');
    if (!row || row.draftEtag !== etag) { throw new Error('Mock draft changed'); }
    versions[row.rowId].push({ id: versions[row.rowId].length + 1, definition: copy(row.definition) });
    row.definition = copy(value); row.draftEtag += '1'; return row.draftEtag;
  } else if (name.startsWith('run-')) {
    reports = reports.filter(report => report.id !== value.id).concat([copy(value)]);
  } else { throw new Error('Unsupported mock page write: ' + url); }
  return '"1"';
};
pageAdapter.acquire = async (stored, token) => { const row = assertCurrent(stored); row.runId = token; row.etag += '1'; };
pageAdapter.lockedRow = async (id, token) => {
  const row = records.find(value => value.rowId === id);
  if (!row || row.runId !== token) { throw new Error('Mock page lock lost'); } return row;
};
pageAdapter.releaseLock = async (id, token) => { const row = await pageAdapter.lockedRow(id, token); row.runId = ''; row.etag += '1'; };
pageAdapter.load = (...args) => store.load(...args);
store.recoverLock = (...args) => pageAdapter.recoverLock(...args);
store.capturePage = (...args) => pageAdapter.capturePage(...args);
store.reviewPageCreation = (...args) => pageAdapter.reviewPageCreation(...args);
store.createDraftPages = (...args) => pageAdapter.createDraftPages(...args);
store.validatePages = (...args) => pageAdapter.validatePages(...args);
store.reviewPages = (...args) => pageAdapter.reviewPages(...args);
store.deployPages = async () => { throw new Error('Browser fixture is read-only for page writes. Real adapter writes are covered by REST contract tests; use an authorized SE test farm for deployment.'); };
const dataItems = {};
store.checkPageControlVersions = (...args) => pageAdapter.checkPageControlVersions(...args);
store.validateAssets = async (solution, uploads = []) => {
  const helper = load('solutionAssets'), portability = load('pagePortability');
  const assets = engine.solutionAssets(solution), references = [], blockers = [];
  for (const document of assets) {
    try {
      const pending = uploads.find(upload => upload.document.id === document.id);
      const bytes = pending ? pending.bytes : await store.documentContent(solution.id, document);
      modules.package.verifyDocumentContent(document, bytes);
      references.push(helper.inspectAssetReferences(document, bytes));
    } catch (error) {
      blockers.push(document.name + ': Source asset Not Verified: ' + error.message);
      references.push({ documentId: document.id, references: [], complete: false, errors: [error.message] });
    }
  }
  const folder = helper.solutionAssetFolder(solution, target);
  const owned = assetFolderOwners[folder] === solution.id;
  if (assetFolders.has(folder) && !owned) { blockers.push('Asset folder belongs to another solution.'); }
  const plan = { target, solution, folder: helper.solutionAssetFolder(solution, target),
    folderObservation: { url: folder, state: blockers.length ? 'conflict' : owned && assetFolders.has(folder) ? 'verified' : 'not verified',
      reason: blockers.join(' ') || (owned ? 'Solution folder ownership verified.' : 'Solution folder has not been created.') },
    assets: assets.map(document => { const url = portability.pageAssetTarget(solution, document, target);
      const exists = !!assetFiles[url], verified = exists && window.sha256(assetFiles[url]) === document.sha256;
      if (exists && !verified) { blockers.push('Destination asset checksum conflict: ' + url); }
      return { document: copy(document), url, exists, state: verified ? 'verified' : exists ? 'conflict' : 'not verified',
        reason: verified ? 'Saved SHA256 matches destination bytes.' : exists ? 'Destination asset checksum conflict.' : 'Destination file not deployed or not verified.' }; }),
    references, blockers, warnings: helper.assetReferenceWarnings(solution, target, references), fingerprint: '' };
  plan.fingerprint = portability.pageFingerprint(plan); return plan;
};
store.reviewAssets = async stored => {
  if (!store.environmentReady) { throw new Error('Confirm the destination environment in the mock properties first.'); }
  return store.validateAssets(await store.release(stored));
};
store.deployAssets = async (stored, approved, confirmation, progress) => {
  const row = assertCurrent(stored), current = await store.reviewAssets(stored);
  if (confirmation !== current.solution.name || current.fingerprint !== approved.fingerprint ||
    current.blockers.length || !current.assets.some(asset => !asset.exists)) { throw new Error('Mock asset review changed, blocked or no files require deployment.'); }
  const report = { id: engine.newId(), solutionId: row.definition.id, releaseId: row.currentRelease, target,
    started: new Date().toISOString(), finished: '', operationKind: 'Assets', status: 'Running', error: '',
    operations: current.assets.filter(asset => !asset.exists).map(asset => ({ key: asset.document.id, label: asset.url, status: 'Pending', error: '' })) };
  assetFolderOwners[current.folder] = row.definition.id; assetFolders.add(current.folder);
  for (const operation of report.operations) {
    const asset = current.assets.find(value => value.document.id === operation.key);
    if (assetFiles[asset.url]) { throw new Error('Mock refuses overwriting assets'); }
    assetFiles[asset.url] = await store.documentContent(row.definition.id, asset.document);
    operation.status = 'Succeeded'; progress(copy(report));
  }
  report.status = 'Succeeded'; report.finished = new Date().toISOString(); reports.push(report); row.etag += '1';
  progress(copy(report)); return report;
};
let confirmedEnvironment;
const dataAdapter = new modules.store.SharePointStore({}, target, 'SIM', 'SIMDefinitions', false);
dataAdapter.preflight = async () => {};
dataAdapter.release = stored => store.release(stored);
dataAdapter.compare = (stored, cleanup) => store.compare(stored, cleanup);
dataAdapter.assertClaim = async (solutionId, binding) => {
  if (!binding || !site.some(value => value.id === binding.listId)) { throw new Error('Mock resource is not provisioned.'); }
};
dataAdapter.checkEnvironment = async required => {
  if (required && (!store.environment || confirmedEnvironment !== store.environment)) { throw new Error('Confirm the destination environment in the mock properties first.'); }
  return store.environmentReady;
};
dataAdapter.collection = async path => {
  const match = path.match(/guid'([^']+)'/);
  const list = match && site.filter(value => value.id === match[1])[0];
  if (!list || !path.endsWith('/fields')) { throw new Error('Unexpected mock data collection: ' + path); }
  return list.fields.map(field => ({
    Id: field.id, InternalName: field.internalName, Title: field.title, TypeAsString: field.type,
    Required: field.required, Indexed: field.indexed, EnforceUniqueValues: field.enforceUniqueValues,
    Hidden: false, ReadOnlyField: false, DefaultValue: field.defaultValue || '', LookupList: field.lookupList
  }));
};
dataAdapter.request = async path => {
  const match = path.match(/guid'([^']+)'/);
  const list = match && site.filter(value => value.id === match[1])[0];
  if (!list) { throw new Error('Mock data list not found: ' + path); }
  if (!path.includes('/items')) { return { Id: list.id, Title: list.title, ItemCount: (dataItems[list.id] || []).length,
    RootFolder: { ServerRelativeUrl: list.url }, BaseTemplate: 100, ListItemEntityTypeFullName: 'SP.Data.MockItem' }; }
  const rows = dataItems[list.id] || [];
  const itemId = path.match(/items\((\d+)\)/);
  if (itemId) {
    const item = rows.filter(row => row.Id === Number(itemId[1]))[0];
    if (!item) { throw new Error('Mock source record not found.'); }
    return copy(item);
  }
  const filter = decodeURIComponent(path.slice(path.indexOf('&$filter=') + 9).split('&$orderby=')[0]);
  if (path.includes('$orderby=Id')) {
    const after = Number(filter.match(/Id gt (\d+)/)[1]);
    return { results: copy(rows.filter(row => row.Id > after).slice(0, 50)) };
  }
  const parts = filter.match(/^(\w+) eq (.*)$/);
  let key = parts[2];
  key = key.charAt(0) === "'" ? key.slice(1, -1).replace(/''/g, "'") : Number(key);
  return { results: copy(rows.filter(row => String(row[parts[1]]).toLowerCase() === String(key).toLowerCase()).slice(0, 2)) };
};
store.configureEnvironment = async () => {
  if (!store.environment || confirmedEnvironment && confirmedEnvironment !== store.environment) { throw new Error('Mock shared environment is unset or disagrees.'); }
  confirmedEnvironment = store.environment; store.environmentReady = true;
};
store.reviewData = (...args) => { dataAdapter.environment = store.environment; return dataAdapter.reviewData(...args); };
store.browseDataItems = (...args) => dataAdapter.browseDataItems(...args);
store.captureDataRows = (...args) => dataAdapter.captureDataRows(...args);
store.reviewDataCapture = (...args) => dataAdapter.reviewDataCapture(...args);
store.deployData = async () => { throw new Error('Browser fixture is read-only for data writes. Real adapter writes are covered by REST contract tests; use an authorized SE test farm for deployment.'); };
store.securityPrincipals = async () => [
  { Id: 41, Title: 'Example Folder Owner', PrincipalType: 1 },
  { Id: 42, Title: 'Example Folder Group', PrincipalType: 8 }
];
store.reviewSolutionSecurity = async (stored, plan, resolutions, mappings, cleanup, folderOwners = {}) => {
  const review = { fingerprint: 'local-mock-security', definition: JSON.stringify(plan.solution), webUrl: target,
    administrator: { id: 1, title: 'Mock Administrator' }, groupMappings: copy(mappings || {}),
    folderOwners: copy(folderOwners), groups: [], roles: [], scopes: [], itemPrivacy: [], folders: [],
    blockers: ['LOCAL MOCK: native privacy and folder ACLs cannot be certified or deployed by this fixture.'],
    warnings: ['Save and review UI can be tested here; native permission acceptance requires the SharePoint SE test farm.'] };
  window.simFixture.lastSecurityReview = review;
  return review;
};
const properties = document.createElement('details');
properties.innerHTML = '<summary>Mock Property Pane (Not SPFx)</summary><h2>Manager Setup</h2>' +
  '<p id="setup-status"></p><button id="setup-initialize">Initialize / Repair Manager</button>' +
  '<button id="setup-repair">Repair Selected Incomplete Solution Creation</button>' +
  '<label>Environment Type<select id="setup-environment"><option value="">Not Configured</option><option>Dev</option><option>Test</option><option>Production</option></select></label>' +
  '<button id="setup-confirm-environment">Confirm Site Environment</button>';
document.body.insertBefore(properties, document.getElementById('app'));
let manager;
let renderAccessPane;
let accessPane;
let setupState;
manager = ReactDOM.render(React.createElement(modules.manager.Manager, {
  store, buttonDisplayMode: 'text', enableDiagnostics: false,
  onOpenSettings: () => { properties.open = true; },
  onSetupStateChanged: state => {
    setupState = state;
    const disabled = state.busy || state.dirty || state.locked;
    document.getElementById('setup-status').textContent = state.connected ? 'Manager storage is initialized.' : 'Manager storage is not initialized.';
    document.getElementById('setup-initialize').disabled = disabled;
    document.getElementById('setup-repair').disabled = disabled || !state.canRepairCreation;
    document.getElementById('setup-environment').disabled = disabled;
    document.getElementById('setup-confirm-environment').disabled = disabled || !state.connected;
    if (renderAccessPane) { renderAccessPane(); }
  }
}), document.getElementById('app'));
const accessMock = modules.accessMock.exports(modules.access.ManagerAccess, target);
let accessPrincipals = [];
let restrictHostingPage = false;
const accessElement = document.createElement('div');
accessElement.style.width = '320px'; accessElement.style.maxWidth = '100%';
properties.appendChild(accessElement);
renderAccessPane = () => {
  accessPane = ReactDOM.render(React.createElement(modules.accessPane.ManagerAccessPane, {
    access: accessMock.access, principals: accessPrincipals, restrictPage: restrictHostingPage, hostingPage: accessMock.page,
    disabled: !!setupState && (setupState.busy || setupState.dirty || setupState.locked),
    connected: connected, buttonDisplayMode: 'text',
    onChange: (principals, restrictPage) => { accessPrincipals = copy(principals); restrictHostingPage = restrictPage; renderAccessPane(); },
    run: (action, refresh) => manager.runStorageSetup(action, refresh), initialize: () => store.initialize()
  }), accessElement);
};
renderAccessPane();
document.getElementById('setup-initialize').onclick = () => { accessPane.preview('initialize'); };
document.getElementById('setup-repair').onclick = () => { manager.repairCreation(); };
document.getElementById('setup-environment').onchange = event => {
  store.environment = event.target.value || undefined; store.environmentReady = confirmedEnvironment === store.environment && !!store.environment;
  manager.setState({ dataReview: undefined, dataConfirmation: '', productionSamplesApproved: false });
};
document.getElementById('setup-confirm-environment').onclick = () => { manager.configureEnvironment(); };
window.simFixture = { engine, store, records, releases, versions, manager, documentContents, assetFiles, assetFolders, dataItems,
  package: modules.package, data: modules.data, accessMock, accessPane: () => accessPane };
if (window.location.pathname === '/workflow-tests') {
  window.setTimeout(() => manager.perform(async () => {
    connected = true; store.environment = 'Dev'; confirmedEnvironment = 'Dev'; store.environmentReady = true;
    const definition = engine.blankSolution();
    definition.name = 'Workflow Test'; definition.abbreviation = 'WF';
    const resource = engine.blankResource(); resource.name = 'Countries'; resource.url = 'Lists/WFCountries';
    const code = engine.blankField(); code.internalName = 'Code'; code.title = 'Code'; code.enforceUniqueValues = true; code.indexed = true;
    resource.fields = [code]; definition.resources = [resource];
    definition.dataSets = [{ id: 'countries', name: 'Countries', resourceId: resource.id, keyFieldId: code.id, purpose: 'reference',
      environments: ['Dev', 'Test', 'Production'], lookupDataSets: {}, rows: [
        { id: 'us', values: { [code.id]: 'US', '$title': 'United States' } },
        { id: 'gb', values: { [code.id]: 'GB', '$title': 'United Kingdom' } },
        { id: 'fr', values: { [code.id]: 'FR', '$title': 'France' } }
      ] }];
    let stored = await store.save(definition);
    stored = await store.publish(stored);
    const plan = await store.compare(stored, false);
    if (plan.blockers.length) throw new Error(plan.blockers.join('; '));
    await store.apply(stored, plan, false, definition.name, () => {});
    stored = await store.load(stored.rowId);
    dataItems[stored.bindings[0].listId] = [
      { Id: 1, Code: 'US', Title: 'United States', __metadata: { etag: '"1"' } },
      { Id: 2, Code: 'GB', Title: 'UK - Edited In App', __metadata: { etag: '"1"' } },
      { Id: 3, Code: 'CA', Title: 'Canada - Added In App', __metadata: { etag: '"1"' } }
    ];
    await manager.refresh();
    await manager.setStored(stored, '');
    manager.setState({ dataSetId: 'countries', tab: 'data', focusedTab: 'data' });
    const fixtures = document.createElement('div'); fixtures.className = 'sim-toolbar';
    const expressions = document.createElement('button'); expressions.textContent = 'Preview Import Expressions';
    expressions.onclick = () => {
      const source = modules.data.parseDataImport('Code,Source Name\nUS,Gold\nGB,Silver\n', true);
      manager.setState({ dataImport: { source, fileName: 'workflow-test.csv', replace: false,
        base: copy(manager.state.design), datasetId: 'countries' } });
    };
    const unchanged = document.createElement('button'); unchanged.textContent = 'Match Live Data To Dataset';
    unchanged.onclick = () => {
      dataItems[stored.bindings[0].listId] = definition.dataSets[0].rows.map((row, index) => ({
        Id: index + 1, Code: row.values[code.id], Title: row.values.$title, __metadata: { etag: '"2"' }
      }));
      manager.setState({ dataReview: undefined, dataCapture: undefined, dataSelection: [], status: '' });
    };
    const library = document.createElement('button'); library.textContent = 'Preview Library Sample Import';
    library.onclick = () => {
      const base = copy(manager.state.design);
      base.resources[0].kind = 'library'; base.resources[0].url = 'WorkflowDocuments';
      base.dataSets[0].rows = []; base.dataSets[0].purpose = 'sample'; base.dataSets[0].environments = ['Dev', 'Test'];
      const source = modules.data.parseDataImport('Code,Title,FilePath,FileMode\nDOC,Sample Document,Examples/Report.doc,Generate\n' +
        'XLS,Sample Workbook,Examples/Report.xls,Generate\nPDF,Sample PDF,Examples/Report.pdf,Generate\n', true);
      manager.setState({ design: base, dataImport: { source, fileName: 'library-samples.csv', replace: false,
        base: copy(base), datasetId: 'countries' } });
    };
    fixtures.appendChild(expressions); fixtures.appendChild(unchanged); fixtures.appendChild(library);
    document.body.insertBefore(fixtures, document.getElementById('app'));
  }), 100);
}

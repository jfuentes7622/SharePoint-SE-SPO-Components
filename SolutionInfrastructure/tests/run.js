'use strict';
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const ts = require('typescript');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const root = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure');
const cache = {};
const tests = [];
function test(name, execute) { tests.push({ name, execute }); }
const browser = {
  location: { origin: 'https://farm.example' },
  addEventListener: () => {}, removeEventListener: () => {},
  crypto: { getRandomValues: bytes => { bytes.set(crypto.randomBytes(bytes.length)); return bytes; } }
};
let renderedElement;
const uiStrings = {};
vm.runInNewContext(fs.readFileSync(path.join(root, 'loc', 'en-us.js'), 'utf8'), {
  define: (dependencies, factory) => Object.assign(uiStrings, factory())
});
test('web-part catalogs accept explicit REST collection and method envelopes but reject ambiguous or partial responses', () => {
  const rows = [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: '1.2.3', alias: 'Example' }) }];
  for (const response of [rows, { results: rows }, { value: rows }, { d: { results: rows } },
    { d: { GetClientSideWebParts: { results: rows } } }, { GetClientSideWebParts: JSON.stringify(rows) },
    { d: { GetClientSideWebParts: JSON.stringify({ value: rows }) } }]) {
    assert.strictEqual(pp.pageCatalog(response)[0].id, pageComponent);
  }
  for (const response of [{}, { results: rows, value: [] }, { results: rows, __next: 'https://other.example/next' },
    { value: rows, '@odata.nextLink': '/next' }, { GetClientSideWebParts: 'not JSON' }, [{ Id: pageComponent, Manifest: '{}' }]]) {
    assert.throws(() => pp.pageCatalog(response));
  }
});
test('catalog and manifest GUIDs normalize case and balanced optional braces to one canonical control ID', () => {
  const id = '3fbfa88a-4ac3-4b8e-b7a6-eb5256cc7001';
  const formats = [id, id.toUpperCase(), '{' + id + '}', '{' + id.toUpperCase() + '}'];
  for (const catalogId of formats) {
    for (const manifestId of formats) {
      const controls = pp.pageCatalog({ GetClientSideWebParts: JSON.stringify([
        { Id: catalogId, Manifest: JSON.stringify({ id: manifestId, version: '1.0.0', alias: 'SPS List Control' }) }
      ]) });
      assert.strictEqual(controls[0].id, id);
      assert.strictEqual(controls[0].version, '1.0.0'); assert.strictEqual(controls[0].title, 'SPS List Control');
    }
  }
});
test('catalog GUID normalization still rejects malformed identifiers and different valid GUIDs', () => {
  const malformed = ['not-a-guid', '{' + pageComponent, pageComponent + '}', '{{' + pageComponent + '}}',
    pageComponent + '{}', ' ' + pageComponent, pageComponent + ' ', pageComponent.replace(/-/g, ''), ''];
  for (const id of malformed) {
    assert.throws(() => pp.pageCatalog([{ Id: id, Manifest: JSON.stringify({ id: id, version: '1.0.0' }) }]), /Id is not a valid GUID/);
    if (id) {
      assert.throws(() => pp.pageCatalog([{ Id: pageComponent, Manifest: JSON.stringify({ id, version: '1.0.0' }) }]), /Manifest.id is not a valid GUID/);
    }
  }
  assert.throws(() => pp.pageCatalog([{ Id: '{' + pageComponent.toUpperCase() + '}',
    Manifest: JSON.stringify({ id: '{' + fieldId.toUpperCase() + '}', version: '1.0.0' }) }]), /does not match the catalog Id/);
});
test('definition validation recognizes required controls with braced catalog IDs without page or definition writes', async () => {
  for (const manifestBraced of [false, true]) {
    const h = pageAdapterHarness(); const before = JSON.stringify(h.stored.definition);
    h.s.catalogResponse = { d: { GetClientSideWebParts: JSON.stringify([
      { Id: '{' + pageComponent.toUpperCase() + '}', Manifest: JSON.stringify({
        id: manifestBraced ? '{' + pageComponent.toUpperCase() + '}' : pageComponent, version: '1.2.3', alias: 'Example'
      }) },
      { Id: '{3FBFA88A-4AC3-4B8E-B7A6-EB5256CC7001}', Manifest: JSON.stringify({
        id: '3fbfa88a-4ac3-4b8e-b7a6-eb5256cc7001', version: '1.0.0', alias: 'SPS List Control'
      }) }
    ]) } };
    const plan = await h.s.validatePages(h.stored.definition);
    assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
    assert.strictEqual(plan.controls[0].id, pageComponent);
    assert.strictEqual(plan.controls[0].verification, 'Available');
    assert.strictEqual(JSON.stringify(h.stored.definition), before); assert.strictEqual(h.writes.length, 0);
  }
});
test('destination control discovery parses a real verbose HTTP method response without the generic collection adapter', async () => {
  const h = pageAdapterHarness(); let calls = 0;
  const transport = store({ get: async (url, configuration, options) => {
    calls++; assert(url.endsWith('/_api/web/GetClientSideWebParts'));
    assert.strictEqual(options.headers.Accept, 'application/json;odata=verbose');
    return { ok: true, text: async () => JSON.stringify({ d: { GetClientSideWebParts: JSON.stringify([
      { Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: '1.2.3' }) }
    ]) } }) };
  } });
  const request = h.s.request;
  h.s.request = (path, ...args) => path === '/web/GetClientSideWebParts' ? transport.request(path) : request(path, ...args);
  const plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(calls, 1); assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.controls[0].verification, 'Available');
});
test('catalog rejection identifies the entry and exact invalid field without developer tools', () => {
  const valid = { Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: '1.0.0' }) };
  const cases = [
    [null, /Entry must be an object; received null/],
    [[], /Entry must be an object; received array/],
    [{ Manifest: '{}' }, /Id is missing; expected a string/],
    [{ Id: 42, Manifest: '{}' }, /Id is number; expected a string/],
    [{ Id: pageComponent }, /Manifest is missing; expected a JSON string/],
    [{ Id: pageComponent, Manifest: {} }, /Manifest is object; expected a JSON string/],
    [{ Id: pageComponent, Manifest: '{' }, /Manifest is not valid JSON/],
    [{ Id: pageComponent, Manifest: 'null' }, /Manifest must decode to an object; received null/],
    [{ Id: pageComponent, Manifest: '[]' }, /Manifest must decode to an object; received array/],
    [{ Id: pageComponent, Manifest: '1' }, /Manifest must decode to an object; received number/],
    [{ Id: pageComponent, Manifest: '{}' }, /Manifest.id is missing; expected a nonempty string/],
    [{ Id: pageComponent, Manifest: '{"id":""}' }, /Manifest.id is an empty string/],
    [{ Id: pageComponent, Manifest: '{"id":42}' }, /Manifest.id is number/],
    [{ Id: pageComponent, Manifest: JSON.stringify({ id: fieldId, version: '1.0.0' }) }, /Manifest.id.*does not match the catalog Id/],
    [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent }) }, /Manifest.version is missing; expected a string/],
    [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: null }) }, /Manifest.version is null/],
    [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: 1 }) }, /Manifest.version is number/],
    [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: {} }) }, /Manifest.version is object/]
  ];
  for (const [invalid, reason] of cases) {
    assert.throws(() => pp.pageCatalog({ GetClientSideWebParts: JSON.stringify([valid, invalid]) }), error => {
      assert(error.message.includes('catalog entry 2'));
      assert(reason.test(error.message), error.message);
      if (invalid && invalid.Id === pageComponent) { assert(error.message.includes(pageComponent)); }
      return true;
    });
  }
});
test('catalog diagnostics are bounded and omit raw manifests and invalid identifier values', () => {
  const marker = 'DO-NOT-INCLUDE-RAW-MANIFEST';
  const invalidId = marker.repeat(500);
  const cases = [
    { Id: invalidId, Manifest: JSON.stringify({ id: pageComponent, version: '1.0.0', alias: marker }) },
    { Id: pageComponent, Manifest: JSON.stringify({ id: invalidId, version: '1.0.0' }) },
    { Id: pageComponent, Manifest: marker.repeat(500) },
    { Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: { internal: marker } }) }
  ];
  for (const row of cases) {
    assert.throws(() => pp.pageCatalog([row]), error => {
      assert(error.message.length < 300);
      assert(!error.message.includes(marker));
      return true;
    });
  }
  assert.throws(() => pp.pageCatalog({ GetClientSideWebParts: marker.repeat(500) }), error => {
    assert.strictEqual(error.message, 'The web-part catalog method result is not valid JSON.');
    return true;
  });
});
test('page validation renders actionable catalog diagnostics while retaining one blocker and unverified statuses', async () => {
  const h = pageAdapterHarness();
  const before = JSON.stringify(h.stored.definition);
  h.s.catalogResponse = { GetClientSideWebParts: JSON.stringify([
    { Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: '1.0.0' }) },
    { Id: fieldId, Manifest: JSON.stringify({ id: fieldId }) }
  ]) };
  const plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(plan.blockers.length, 1);
  assert(plan.blockers[0].includes('catalog entry 2 (Id ' + fieldId + ')'));
  assert(plan.blockers[0].includes('Manifest.version is missing'));
  assert(plan.controls.every(control => control.verification === 'Unverified'));
  const component = managerHarness(h.stored.definition);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPageValidation(plan));
  assert(html.includes('Manifest.version is missing'));
  assert(html.includes(fieldId));
  assert(html.includes(uiStrings.PageControlUnverified));
  assert(!html.includes(uiStrings.PageControlMissing));
  assert.strictEqual(JSON.stringify(h.stored.definition), before);
  assert.strictEqual(h.writes.length, 0);
});
test('failed catalog verification reports one lookup blocker and unverified controls, not missing controls', async () => {
  const h = pageAdapterHarness(); h.s.catalogResponse = { unexpected: [] };
  h.stored.definition.pages.push(Object.assign(e.clone(h.stored.definition.pages[0]), { id: 'second', serverRelativeUrl: '/sites/source/SitePages/Second.aspx' }));
  const plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(plan.blockers.length, 1);
  assert(plan.blockers[0].includes('Unable to verify destination controls'));
  assert.strictEqual(plan.controls.length, 1); assert.strictEqual(plan.controls[0].verification, 'Unverified');
  const component = managerHarness(h.stored.definition);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPageValidation(plan));
  assert(html.includes(uiStrings.PageControlUnverified));
  assert(!html.includes(uiStrings.PageControlMissing));
  assert.strictEqual(h.writes.length, 0);
});
test('native layout lookup distinguishes missing list-item metadata from unsupported layouts', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Native.aspx';
  h.fields.splice(h.fields.findIndex(field => field.InternalName === 'PageLayoutType'), 1);
  h.files[url] = { item: { ...modernPageIdentity, Id: 41, Title: 'Native', CanvasContent1: portablePageDefinition().pages[0].canvas, PromotedState: 0 }, checkout: 2, level: 2 };
  const captured = await h.s.capturePage(url, solution(), []);
  assert.strictEqual(captured.snapshot.metadata.PageLayoutType, 'Article');
  assert.strictEqual(captured.snapshot.issues.length, 0);
  h.s.nativeLayout = 'SingleWebPartAppPage';
  const unsupported = await h.s.capturePage(url, solution(), []);
  assert(unsupported.snapshot.issues.some(issue => /Unsupported modern page layout: SingleWebPartAppPage/.test(issue)));
  h.s.nativeLayoutError = true;
  const unavailable = await h.s.capturePage(url, solution(), []);
  assert(unavailable.snapshot.issues.some(issue => /layout could not be verified/.test(issue)));
  assert(!unavailable.snapshot.issues.some(issue => /Unsupported modern page layout/.test(issue)));
});
test('SharePoint default thumbnails are platform references, not pinned solution assets', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Thumbnail.aspx';
  const thumbnail = 'https://farm.example/_layouts/15/images/sitepagethumbnail.png';
  h.fields.push({ InternalName: 'BannerImageUrl', TypeAsString: 'URL', ReadOnlyField: false, Hidden: false, FromBaseType: true });
  h.files[url] = { item: { ...modernPageIdentity, Title: 'Native image', PageLayoutType: 'Article',
    CanvasContent1: '<img src="/_layouts/15/images/sitepagethumbnail.png" />', BannerImageUrl: { Url: thumbnail, Description: '' } }, checkout: 2, level: 2 };
  const definition = solution(); definition.resources = []; const uploads = [];
  const captured = await h.s.capturePage(url, definition, uploads); definition.pages = [captured];
  assert.strictEqual(captured.snapshot.issues.length, 0);
  assert.strictEqual(captured.snapshot.assets.length, 0); assert.strictEqual(uploads.length, 0);
  const issues = [];
  const values = pp.pageValues(captured, definition, [], 'https://destination.example/sites/new', sourceWebId, sourceSiteId, issues);
  assert.strictEqual(issues.length, 0);
  assert.strictEqual(values.BannerImageUrl.Url, 'https://destination.example/_layouts/15/images/sitepagethumbnail.png');
  assert(values.CanvasContent1.includes('src="/_layouts/15/images/sitepagethumbnail.png"'));
  assert(!pp.pagePlatformAsset(new URL('https://external.example/_layouts/15/images/sitepagethumbnail.png'), new URL(target)));
  assert(!pp.pagePlatformAsset(new URL('https://farm.example/_layouts/15/redirect.aspx?ID=' + listId), new URL(target)));
});
test('root-web transfers on the same origin do not double-rewrite platform or registered-page URLs', () => {
  const definition = portablePageDefinition(); const p = definition.pages[0];
  p.sourceWeb = 'https://farm.example'; p.serverRelativeUrl = '/SitePages/Home.aspx';
  p.canvas = '<a href="https://farm.example/SitePages/Home.aspx">Home</a><img src="https://farm.example/_layouts/15/images/sitepagethumbnail.png" />';
  const issues = [];
  const values = pp.pageValues(p, definition, [], target, sourceWebId, sourceSiteId, issues);
  assert.strictEqual(issues.length, 0);
  assert(values.CanvasContent1.includes('href="' + target + '/SitePages/Home.aspx"'));
  assert(values.CanvasContent1.includes('src="https://farm.example/_layouts/15/images/sitepagethumbnail.png"'));
  assert(!values.CanvasContent1.includes('/sites/test/sites/test'));
});
test('single-pass URL remapping retains encoded absolute asset and page paths', () => {
  const definition = portablePageDefinition(); const p = definition.pages[0];
  const document = documentContent('image.png', new Uint8Array([1])).document;
  definition.documents = [document];
  p.serverRelativeUrl = '/sites/source/SitePages/Home Page.aspx';
  p.snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/File Name.png', documentId: document.id }];
  p.canvas = '<img src="https://source.example/sites/source/SiteAssets/File%20Name.png" />' +
    '<a href="https://source.example/sites/source/SitePages/Home%20Page.aspx">Home</a>';
  const issues = [];
  const values = pp.pageValues(p, definition, [], target, sourceWebId, sourceSiteId, issues);
  assert.strictEqual(issues.length, 0);
  assert(values.CanvasContent1.includes('src="https://farm.example' + pp.pageAssetTarget(definition, document, target) + '"'));
  assert(values.CanvasContent1.includes('href="' + target + '/SitePages/Home%20Page.aspx"'));
});
test('read-only promotion and native layout are preserved and verified instead of sent as writable fields', async () => {
  const h = pageAdapterHarness();
  h.fields.splice(h.fields.findIndex(field => field.InternalName === 'PageLayoutType'), 1);
  Object.assign(h.fields.find(field => field.InternalName === 'PromotedState'), { ReadOnlyField: true, TypeAsString: 'Computed' });
  const plan = await h.s.reviewPages(h.stored);
  assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
  assert.strictEqual(plan.pages[0].values.PageLayoutType, undefined);
  assert.strictEqual(plan.pages[0].values.PromotedState, undefined);
  assert.strictEqual(plan.pages[0].native.PageLayoutType, 'Article'); assert.strictEqual(plan.pages[0].native.PromotedState, 0);
  const report = await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(report.status, 'Succeeded');
  const write = h.writes.find(value => value.method === 'MERGE' && value.path.endsWith('/listItemAllFields'));
  assert(!JSON.parse(write.body).hasOwnProperty('PromotedState'));
  assert(!JSON.parse(write.body).hasOwnProperty('PageLayoutType'));
});
test('writable Integer promotion is compatible with legacy Number snapshots without weakening other metadata checks', async () => {
  const h = pageAdapterHarness(); h.stored.definition.pages[0].snapshot.metadata.PromotedState = 0;
  h.stored.definition.pages[0].snapshot.fieldTypes.PromotedState = 'Number';
  h.fields.find(field => field.InternalName === 'PromotedState').TypeAsString = 'Integer';
  const plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.pages[0].values.PromotedState, 0);
});
test('read-only native metadata never silently changes requested news promotion or Home layout', async () => {
  for (const scenario of ['news', 'home']) {
    const h = pageAdapterHarness(); const p = h.stored.definition.pages[0];
    h.fields.splice(h.fields.findIndex(field => field.InternalName === 'PageLayoutType'), 1);
    h.fields.find(field => field.InternalName === 'PromotedState').ReadOnlyField = true;
    if (scenario === 'news') { p.snapshot.metadata.PromotedState = 1; p.snapshot.fieldTypes.PromotedState = 'Integer'; }
    else { p.snapshot.metadata.PageLayoutType = 'Home'; }
    const plan = await h.s.validatePages(h.stored.definition);
    assert(plan.blockers.some(issue => /SharePoint-managed.*cannot be changed/.test(issue)));
    assert.strictEqual(h.writes.length, 0);
  }
});
test('native page metadata is checked during execution and a mismatched template stops before content is written', async () => {
  const h = pageAdapterHarness();
  h.fields.splice(h.fields.findIndex(field => field.InternalName === 'PageLayoutType'), 1);
  const plan = await h.s.reviewPages(h.stored);
  h.s.nativeLayout = 'Home';
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /layout\/promotion differs/);
  assert(!h.writes.some(write => write.method === 'MERGE' && write.path.endsWith('/listItemAllFields')));
});
test('blank page authoring works with a native layout property and read-only promotion', async () => {
  const h = pageCreationHarness();
  h.fields.splice(h.fields.findIndex(field => field.InternalName === 'PageLayoutType'), 1);
  Object.assign(h.fields.find(field => field.InternalName === 'PromotedState'), { ReadOnlyField: true, TypeAsString: 'Computed' });
  const plan = await h.s.reviewPageCreation(h.stored);
  assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
  const report = await h.s.createDraftPages(h.stored, plan, () => {});
  assert.strictEqual(report.status, 'Succeeded');
  assert.strictEqual(h.draft.pages[0].snapshot.metadata.PageLayoutType, 'Article');
  assert.strictEqual(h.draft.pages[0].snapshot.metadata.PromotedState, 0);
});
test('capture retains valid Integer promotion metadata and rejects fractional or malformed native values', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Promotion.aspx';
  h.fields.find(field => field.InternalName === 'PromotedState').TypeAsString = 'Integer';
  h.files[url] = { item: { ...modernPageIdentity, Title: 'News', PageLayoutType: 'Article', CanvasContent1: '', PromotedState: 2 }, checkout: 2, level: 2 };
  const definition = solution(); const p = await h.s.capturePage(url, definition, []);
  assert.strictEqual(p.snapshot.metadata.PromotedState, 1);
  assert.strictEqual(p.snapshot.fieldTypes.PromotedState, 'Integer');
  definition.pages = [p]; e.validateSolution(definition);
  p.snapshot.metadata.PromotedState = 0.5;
  assert.throws(() => e.validateSolution(definition), /whole-number/);
  h.files[url].item.PromotedState = 'invalid';
  assert((await h.s.capturePage(url, solution(), [])).snapshot.issues.some(issue => /Unsupported native page promotion/.test(issue)));
});
function sameWebPageHarness(properties) {
  const definition = portablePageDefinition(); const p = definition.pages[0];
  p.sourceWeb = target; p.serverRelativeUrl = '/sites/test/SitePages/Operations/Home.aspx';
  p.snapshot.sourceWebId = 'eeeeeeee-1111-2222-3333-ffffffffffff';
  p.snapshot.sourceSiteId = '99999999-1111-2222-3333-888888888888';
  inventoryControl(p, properties);
  const h = pageAdapterHarness(definition);
  h.libraries.push({ Id: viewId, Title: 'Existing Events', BaseTemplate: 100, RootFolder: { ServerRelativeUrl: '/sites/test/Lists/ExistingEvents' } });
  h.s.viewsByList = { [viewId]: [{ Id: sourceWebId }] };
  return h;
}
test('same-web existing list and view GUIDs are verified read-only without adopting solution ownership', async () => {
  for (const properties of [
    { listName: viewId },
    { listName: 'Existing Events', viewId: sourceWebId },
    { carouselSlideLibrary: 'Existing Events', carouselViewId: sourceWebId },
    { listName: 'Existing Events', listId: viewId, viewId: sourceWebId }
  ]) {
    const h = sameWebPageHarness(properties);
    const plan = await h.s.validatePages(h.stored.definition);
    assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
    assert.strictEqual(h.stored.bindings.length, 0); assert.strictEqual(h.writes.length, 0);
  }
});
test('same-web GUID verification does not waive missing views, foreign web scopes or cross-site remapping', async () => {
  for (const scenario of ['missing-view', 'foreign-scope', 'cross-site']) {
    const h = sameWebPageHarness({ listName: 'Existing Events', viewId: sourceWebId });
    if (scenario === 'missing-view') { h.s.viewsByList = {}; }
    if (scenario === 'foreign-scope') { inventoryControl(h.stored.definition.pages[0], { webUrl: 'https://other.example', listName: 'Existing Events', viewId: sourceWebId }); }
    if (scenario === 'cross-site') {
      h.stored.definition.pages[0].sourceWeb = 'https://other.example/sites/test';
      h.stored.definition.pages[0].snapshot.sourceWebId = fieldId;
    }
    const plan = await h.s.validatePages(h.stored.definition);
    assert(plan.blockers.some(issue => /unresolved viewId/.test(issue)), scenario);
    assert.strictEqual(h.writes.length, 0);
  }
});
function BaseWebPart() {
  this.properties = {};
  this.domElement = {};
  this.context = {
    manifest: { version: require('../config/package-solution.json').solution.version }, spHttpClient: {},
    pageContext: { web: { absoluteUrl: 'https://farm.example/sites/test' } },
    propertyPane: { refresh: () => {}, open: () => {} }
  };
}
function paneField(targetProperty, properties) { return { targetProperty, properties }; }
Object.defineProperty(BaseWebPart.prototype, 'title', { get: function () { return this._title; } });
function permissionLibrary() {
  const filename = require.resolve('@microsoft/sp-page-context/lib/SPPermission.js');
  const source = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5 }
  }).outputText;
  const exports = {};
  vm.runInNewContext(source, { exports }, { filename });
  return { SPPermission: exports.default };
}
function load(name) {
  if (cache[name]) { return cache[name]; }
  const filename = path.join(root, name + (name.indexOf('components/') === 0 ? '.tsx' : '.ts'));
  const source = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
    fileName: filename,
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
  }).outputText;
  const exports = {};
  vm.runInNewContext(source, {
    exports, window: browser, URL, Uint8Array, ArrayBuffer, DataView, DOMParser, XMLSerializer, Object, Array, JSON, Number, String, Date, Error, Promise,
    Blob: class { constructor(parts, options) { this.parts = parts; this.type = options.type; } },
    FileReader: class {
      readAsArrayBuffer(file) {
        this.result = file.bytes.buffer.slice(file.bytes.byteOffset, file.bytes.byteOffset + file.bytes.byteLength); this.onload();
      }
      readAsText(file) { this.result = file.source; this.onload(); }
    },
    isFinite, parseInt, encodeURIComponent, decodeURIComponent, encodeURI,
    console: { log: () => {}, error: () => {} },
    require: dependency => {
      if (dependency === '../../../../scripts/generated-values' || dependency === '../../../../../scripts/generated-values') { return require('../../scripts/generated-values'); }
      if (dependency === '@microsoft/sp-http') { return { SPHttpClient: { configurations: { v1: {} } } }; }
      if (dependency === '@microsoft/sp-page-context') { return permissionLibrary(); }
      if (dependency === 'react') { return require('react'); }
      if (dependency === 'react-dom') { return { render: element => { renderedElement = element; }, unmountComponentAtNode: () => {} }; }
      if (dependency === 'SolutionInfrastructureWebPartStrings') { return uiStrings; }
      if (dependency === './Manager.css') { return {}; }
      if (dependency === './engine' || dependency === '../engine') { return load('engine'); }
      if (dependency === './viewDesigner' || dependency === '../viewDesigner') { return load('viewDesigner'); }
      if (dependency === './pagePortability' || dependency === '../pagePortability') { return load('pagePortability'); }
      if (dependency === './ViewDesigner') { return load('components/ViewDesigner'); }
      if (dependency === './DataDesigner') { return load('components/DataDesigner'); }
      if (dependency === './ResourceTransferDialog') { return load('components/ResourceTransferDialog'); }
      if (dependency === './SnapshotPublishedDialog') { return load('components/SnapshotPublishedDialog'); }
      if (dependency === './ManagerDialog') { return load('components/ManagerDialog'); }
      if (dependency === './DataImportDialog') { return load('components/DataImportDialog'); }
      if (dependency === './managerAccess' || dependency === '../managerAccess') { return load('managerAccess'); }
      if (dependency === './issueModel' || dependency === '../issueModel') { return load('issueModel'); }
      if (dependency === './issueEvidence' || dependency === '../issueEvidence') { return load('issueEvidence'); }
      if (dependency === './solutionSecurity' || dependency === '../solutionSecurity') { return load('solutionSecurity'); }
      if (dependency === './deferredApply' || dependency === '../deferredApply') { return load('deferredApply'); }
      if (dependency === './resourceCapture' || dependency === '../resourceCapture') { return load('resourceCapture'); }
      if (dependency === './SolutionSecurityStore' || dependency === '../SolutionSecurityStore') { return load('SolutionSecurityStore'); }
      if (dependency === './SolutionSecurityPanel') { return load('components/SolutionSecurityPanel'); }
      if (dependency === './ManagerGroups' || dependency === '../ManagerGroups') { return load('ManagerGroups'); }
      if (dependency === './ManagerGroupsReview') { return load('components/ManagerGroupsReview'); }
      if (dependency === './components/ManagerGroupMembers') { return load('components/ManagerGroupMembers'); }
      if (dependency === './operationsModel' || dependency === '../operationsModel') { return load('operationsModel'); }
      if (dependency === './IssueStore' || dependency === '../IssueStore') { return load('IssueStore'); }
      if (dependency === './IssuesPanel' || dependency === './components/IssuesPanel') { return load('components/IssuesPanel'); }
      if (dependency === './OperationsHub') { return load('components/OperationsHub'); }
      if (dependency === './components/IssueAccessPane') { return load('components/IssueAccessPane'); }
      if (dependency === './ManagerAccessPane') { return load('components/ManagerAccessPane'); }
      if (dependency === './components/ManagerAccessPane') { return load('components/ManagerAccessPane'); }
      if (dependency === './dataEngine' || dependency === '../dataEngine') { return load('dataEngine'); }
      if (dependency === './columnResolution' || dependency === '../columnResolution') { return load('columnResolution'); }
      if (dependency === './CompareResolutionDialog') { return load('components/CompareResolutionDialog'); }
      if (dependency === './ColumnRecreationDialog') { return load('components/ColumnRecreationDialog'); }
      if (dependency === './ResourcePickerDialog') { return load('components/ResourcePickerDialog'); }
      if (dependency === './ResourceCaptureDialog') { return load('components/ResourceCaptureDialog'); }
      if (dependency === './SolutionExportDialog') { return load('components/SolutionExportDialog'); }
      if (dependency === './Pager') { return load('components/Pager'); }
      if (dependency === './solutionPackage' || dependency === '../solutionPackage') { return load('solutionPackage'); }
      if (dependency === 'jszip' || dependency === 'js-sha256') { return require(dependency); }
      if (dependency === './SharePointStore' || dependency === '../SharePointStore') { return load('SharePointStore'); }
      if (dependency === './components/Manager') { return load('components/Manager'); }
      if (dependency === '../../../config/package-solution.json') { return require('../config/package-solution.json'); }
      if (dependency === '@microsoft/sp-core-library') { return { Version: { parse: value => value } }; }
      if (dependency === '@microsoft/sp-webpart-base') {
        return { BaseClientSideWebPart: BaseWebPart, PropertyPaneButtonType: { Primary: 1, Normal: 0 }, PropertyPaneFieldType: { Custom: 1 },
          PropertyPaneButton: paneField, PropertyPaneLabel: paneField, PropertyPaneTextField: paneField,
          PropertyPaneCheckbox: paneField, PropertyPaneDropdown: paneField };
      }
      if (/\.css$/.test(dependency)) { return {}; }
      if (/^\.\.?\//.test(dependency)) {
        const relative = path.join(path.dirname(name), dependency).replace(/\\/g, '/');
        if (relative.indexOf('../') !== 0) { return load(relative); }
      }
      throw new Error('Unexpected dependency ' + dependency);
    }
  }, { filename });
  cache[name] = exports;
  return exports;
}
const e = load('engine');
const { SharePointStore, differences } = load('SharePointStore');
function solution() {
  const value = e.blankSolution();
  value.name = 'Workflow Management'; value.abbreviation = 'WFM';
  const resource = e.blankResource();
  resource.id = 'requests'; resource.url = 'Lists/WFMRequests';
  value.resources.push(resource);
  return value;
}
function field(name = 'Status', type = 'Text') {
  const value = e.blankField();
  value.id = name.toLowerCase(); value.internalName = name; value.title = name; value.type = type;
  return value;
}
const listId = '12345678-1234-1234-1234-123456789012';
const fieldId = '22345678-1234-1234-1234-123456789012';
const viewId = '32345678-1234-1234-1234-123456789012';
const target = 'https://farm.example/sites/test';
function binding() { return { resourceId: 'requests', listId, url: 'Lists/WFMRequests', fields: {}, views: {} }; }
function live() {
  return { id: listId, url: '/sites/test/Lists/WFMRequests', title: 'WFM Requests', description: '', kind: 'list',
    versioning: true, itemCount: 0, fields: [], views: [] };
}
function liveField(value) {
  return { id: fieldId, internalName: value.internalName, title: value.title, type: value.type, required: value.required,
    indexed: value.indexed, enforceUniqueValues: value.enforceUniqueValues === true, choices: value.choices, defaultValue: value.defaultValue, lookupList: '', lookupField: '', protected: false };
}
function store(client = {}) {
  const value = new SharePointStore(client, target, 'SIM', 'SIMDefinitions', false);
  value.managedColumnPolicy = async () => ({ value: { formatVersion: 1, revision: 0, columns: [] }, etag: '' });
  value.themeForPublication = async () => undefined;
  value.activateThemeAfterApply = async () => {};
  return value;
}
function rejects(fn, pattern) { return assert.rejects(fn, pattern); }

test('portable solution roundtrips without target GUIDs or deployment data', () => {
  const value = solution();
  assert.strictEqual(JSON.stringify(e.parseSolution(JSON.stringify(value))), JSON.stringify(value));
  assert.strictEqual(value.resources[0].fields.length, 0);
  assert.strictEqual(value.formatVersion, 1);
});
test('solution-name authorization trims both ends without ignoring case, internal spacing or invalid names', () => {
  const expected = 'Candidate Selection and Hiring';
  for (const outer of ['', ' ', '  ', '\t', '\r\n', '\u00a0']) {
    for (const input of [expected, ' ' + expected + ' ', '\t' + expected + '\r\n']) {
      assert.strictEqual(e.solutionNameMatches(input, outer + expected + outer), true);
    }
  }
  for (const input of ['', ' ', undefined, null, 1, expected.toLowerCase(), expected.replace(' ', '  '), expected.replace(' ', '')]) {
    assert.strictEqual(e.solutionNameMatches(input, expected), false);
  }
  for (const invalid of ['', ' ', undefined, null, 1]) {
    assert.strictEqual(e.solutionNameMatches(expected, invalid), false);
  }
});
test('shipped workflow example imports and plans three resources with logical lookup ordering', () => {
  const value = e.parseSolution(fs.readFileSync(path.join(__dirname, '..', 'examples', 'workflow-management.json'), 'utf8'));
  const plan = e.makePlan(value, target, [], [], false);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.operations.filter(op => op.action === 'createResource').length, 3);
  const fields = plan.operations.filter(op => op.action === 'createField');
  assert.strictEqual(fields[0].objectId, 'request-status');
  assert.strictEqual(fields[1].objectId, 'approval-request');
});
test('rejects unknown schemas, unsupported properties and malformed input', () => {
  const value = solution(); value.formatVersion = 2;
  assert.throws(() => e.validateSolution(value), /format/);
  value.formatVersion = 1; value.script = 'alert(1)';
  assert.throws(() => e.validateSolution(value), /unsupported property/);
  assert.throws(() => e.parseSolution('null'), /object/);
  assert.throws(() => e.parseSolution('[]'), /object/);
});
test('rejects traversal, encoded URLs, duplicate identities and protected fields', () => {
  for (const url of ['../Lists/Test', '/Lists/Test', 'Lists/Test%20', 'https://outside/test', 'SitePages', 'Documents']) {
    const value = solution(); value.resources[0].url = url;
    assert.throws(() => e.validateSolution(value));
  }
  const value = solution(); value.resources.push(e.clone(value.resources[0]));
  assert.throws(() => e.validateSolution(value), /duplicate/);
  value.resources.pop(); value.resources[0].fields.push(field('Title'));
  assert.throws(() => e.validateSolution(value), /Built-in/);
});
test('rejects prototype-property IDs and XML control characters', () => {
  const value = solution(); value.resources[0].fields.push(field());
  value.resources[0].fields[0].id = 'constructor';
  assert.throws(() => e.validateSolution(value), /reserved/);
  value.resources[0].fields[0].id = 'status';
  value.name = 'Bad\u0000Name';
  assert.throws(() => e.validateSolution(value), /control/);
});
test('validates choices, default values, indexes and lookup dependencies', () => {
  const value = solution(); const f = field('Status', 'Choice'); value.resources[0].fields.push(f);
  assert.throws(() => e.validateSolution(value), /choices/);
  f.choices = ['Open', 'Closed']; f.defaultValue = 'Other';
  assert.throws(() => e.validateSolution(value), /Default/);
  f.defaultValue = 'Open'; e.validateSolution(value);
  f.type = 'Lookup'; f.choices = []; f.defaultValue = ''; f.lookupResourceId = 'missing';
  assert.throws(() => e.validateSolution(value), /target/);
  f.type = 'MultiChoice'; f.lookupResourceId = ''; f.choices = ['Open']; f.indexed = true;
  assert.throws(() => e.validateSolution(value), /indexed/);
});
test('validates view fields, integer row limits and CAML declarations', () => {
  const value = solution();
  const view = { id: 'main', title: 'Main', fields: ['ID', 'Modified'], rowLimit: 100, query: '' };
  value.resources[0].views.push(view); e.validateSolution(value);
  view.rowLimit = 1.5; assert.throws(() => e.validateSolution(value), /row limit/);
  view.rowLimit = 100; view.query = '<!DOCTYPE Query>';
  assert.throws(() => e.validateSolution(value), /declarations/);
  view.query = ''; view.fields = ['Missing'];
  assert.throws(() => e.validateSolution(value), /Unknown/);
});
test('XML creation escapes all field and choice values and validates lookup IDs', () => {
  const value = field('Status', 'Choice');
  value.title = 'A "<&'; value.choices = ['<x>', '"&'];
  const xml = e.fieldXml(value);
  assert(xml.includes('A &quot;&lt;&amp;'));
  assert(xml.includes('&lt;x&gt;'));
  assert(!xml.includes('<x>'));
  value.type = 'Lookup';
  assert.throws(() => e.fieldXml(value), /target/);
});
test('creates resources before regular fields, lookup fields and views', () => {
  const value = solution();
  const f = field('Reference', 'Lookup'); f.lookupResourceId = 'requests';
  value.resources[0].fields.push(f, field('Status'));
  value.resources[0].views.push({ id: 'main', title: 'Main', fields: ['ID'], rowLimit: 100, query: '' });
  const plan = e.makePlan(value, target, [], [], false);
  assert.strictEqual(plan.blockers.length, 0);
  assert.deepStrictEqual(Array.from(plan.operations, op => op.action), ['createResource', 'updateResource', 'createField', 'createField', 'createView']);
  assert.strictEqual(plan.operations[2].objectId, 'status');
  assert.strictEqual(plan.operations[3].objectId, 'reference');
});
test('matching owned infrastructure is idempotent', () => {
  const value = solution(); const f = field(); value.resources[0].fields.push(f);
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const actual = live(); actual.fields.push(liveField(f));
  const plan = e.makePlan(value, target, [actual], [b], false);
  assert.strictEqual(plan.operations.length, 0);
  assert.strictEqual(plan.blockers.length, 0);
});
test('does not silently take over an existing URL or column', () => {
  const value = solution();
  assert(e.makePlan(value, target, [live()], [], false).blockers.some(x => /not owned/.test(x)));
  const f = field(); value.resources[0].fields.push(f);
  const actual = live(); actual.fields.push(liveField(f));
  assert(e.makePlan(value, target, [actual], [binding()], false).issues.some(issue => issue.code === 'registration' && issue.kind === 'field'));
});
test('blocks internal-name changes, type conversions and protected field changes', () => {
  const value = solution(); const f = field(); value.resources[0].fields.push(f);
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const actual = live(); actual.fields.push(liveField(f));
  f.internalName = 'Renamed';
  assert(e.makePlan(value, target, [actual], [b], false).issues.some(issue => issue.code === 'shape' && issue.actualField.id === fieldId));
  f.internalName = 'Status'; actual.fields[0].protected = true;
  assert(e.makePlan(value, target, [actual], [b], false).blockers.some(x => /read-only/.test(x)));
});
test('blocks missing owned resources and URL/kind changes', () => {
  const value = solution();
  assert(e.makePlan(value, target, [], [binding()], false).blockers.some(x => /missing/.test(x)));
  const actual = live(); actual.url += 'Other'; actual.kind = 'library';
  const plan = e.makePlan(value, target, [actual], [binding()], false);
  assert(plan.blockers.some(x => /URL changes/.test(x)));
  assert(plan.blockers.some(x => /conversion/.test(x)));
});
test('constraint tightening and new required fields on populated lists are blocked', () => {
  const value = solution(); const f = field(); value.resources[0].fields.push(f);
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const actual = live(); actual.fields.push(liveField(f)); actual.itemCount = 5; f.required = true;
  assert(e.makePlan(value, target, [actual], [b], false).issues.some(issue => issue.code === 'constraints'));
  actual.fields = []; b.fields = {};
  assert(e.makePlan(value, target, [actual], [b], false).issues.some(issue => issue.code === 'newConstraint'));
});
test('removed resources and columns are retained unless cleanup is explicit', () => {
  const value = solution(); const b = binding();
  b.fields.status = { id: fieldId, name: 'Status' };
  const actual = live(); actual.fields.push(liveField(field()));
  const safe = e.makePlan(value, target, [actual], [b], false);
  assert.strictEqual(safe.operations.length, 0);
  assert(safe.warnings.some(x => /Retained column/.test(x)));
  const cleanup = e.makePlan(value, target, [actual], [b], true);
  assert.strictEqual(cleanup.operations[0].action, 'deleteField');
  assert.strictEqual(cleanup.operations[0].destructive, true);
  value.resources = [];
  assert.strictEqual(e.makePlan(value, target, [actual], [b], false).operations.length, 0);
  assert.strictEqual(e.makePlan(value, target, [actual], [b], true).operations[0].action, 'deleteResource');
});
test('cleanup checks incoming lookup and view dependencies, including unmanaged resources', () => {
  const value = solution(); const actual = live(); const b = binding();
  b.fields.status = { id: fieldId, name: 'Status' };
  actual.fields.push(liveField(field()));
  actual.views.push({ id: viewId, title: 'Default', fields: ['Status'], rowLimit: 100, query: '', defaultView: true });
  assert(e.makePlan(value, target, [actual], [b], true).blockers.some(x => /depends/.test(x)));
  value.resources = [];
  const other = live(); other.id = '42345678-1234-1234-1234-123456789012';
  const lookup = liveField(field('Reference', 'Lookup')); lookup.lookupList = '{' + listId + '}'; other.fields.push(lookup);
  assert(e.makePlan(value, target, [actual, other], [b], true).issues.some(issue => issue.code === 'dependency' && issue.kind === 'resource'));
});
test('default views and protected columns are never automatically deleted', () => {
  const value = solution(); const actual = live(); const b = binding();
  const f = liveField(field()); f.protected = true; actual.fields.push(f); b.fields.status = { id: fieldId, name: 'Status' };
  actual.views.push({ id: viewId, title: 'All', fields: ['ID'], rowLimit: 100, query: '', defaultView: true });
  b.views.all = { id: viewId, name: 'All' };
  const plan = e.makePlan(value, target, [actual], [b], true);
  assert.strictEqual(plan.operations.length, 0);
  assert.strictEqual(plan.warnings.length, 2);
});
test('plan fingerprints bind exact definition, site state, ownership and cleanup choice', () => {
  const value = solution();
  const first = e.makePlan(value, target, [live()], [binding()], false);
  const actual = live(); actual.itemCount = 1;
  assert.notStrictEqual(first.fingerprint, e.makePlan(value, target, [actual], [binding()], false).fingerprint);
  assert.notStrictEqual(first.fingerprint, e.makePlan(value, target, [live()], [binding()], true).fingerprint);
  assert.notStrictEqual(first.fingerprint, e.makePlan(value, target + '2', [live()], [binding()], false).fingerprint);
});
test('infrastructure plan never creates pages and requires a separate page review', () => {
  const value = solution(); value.resources = [];
  value.pages.push({ id: 'page', title: 'Dashboard', serverRelativeUrl: '/sites/test/SitePages/Home.aspx',
    componentIds: [], canvas: '<div>Example</div>', sourceWeb: target });
  const plan = e.makePlan(value, target, [], [], false);
  assert.strictEqual(plan.operations.length, 0);
  assert(plan.warnings.some(x => /Deploy captured page contents separately after infrastructure apply/.test(x)));
  assert(plan.warnings.some(x => /Blank authoring pages use a separate reviewed creation action/.test(x)));
});
test('same-origin targets reject credentials, fragments and off-origin requests', () => {
  for (const url of ['https://outside.example/sites/test', 'https://user:pass@farm.example', target + '#x', target + '?q=x']) {
    assert.throws(() => new SharePointStore({}, url, 'SIM', 'SIMDefinitions', false), /Target web/);
  }
  assert.throws(() => new SharePointStore({}, target, '../x', 'Defs', false), /prefix/);
});
test('REST writes include concurrency tags and errors retain status and correlation ID', async () => {
  const calls = [];
  const s = store({
    post: async (url, config, options) => {
      calls.push({ url, options });
      return { ok: true, text: async () => '', headers: { get: () => '' } };
    },
    get: async () => ({ ok: false, status: 412, text: async () => 'Changed', headers: { get: () => 'correlation' } })
  });
  await s.request('/web/lists', 'MERGE', '{}', '"4"');
  assert.strictEqual(calls[0].options.headers['IF-MATCH'], '"4"');
  assert.strictEqual(calls[0].options.headers['X-HTTP-Method'], 'MERGE');
  await rejects(() => s.request('/web'), /412.*Changed.*correlation/);
});
test('collection pagination refuses an off-origin continuation URL', async () => {
  const s = store();
  s.request = async () => ({ results: [], __next: 'https://outside.example/_api/web' });
  await rejects(() => s.collection('/web/lists'), /out-of-scope/);
});
test('preflight rejects users without Manage Lists before writes', async () => {
  const s = store(); let writes = 0;
  s.request = async (path, method) => {
    if (method) { writes++; }
    return { Low: '1', High: '0' };
  };
  await rejects(() => s.initialize(), /Manage Lists/);
  assert.strictEqual(writes, 0);
});
function permissionClient(payload) {
  const calls = [];
  return {
    calls,
    client: {
      get: async url => {
        calls.push({ method: 'GET', url });
        return { ok: true, text: async () => JSON.stringify(payload), headers: { get: () => '' } };
      },
      post: async url => {
        calls.push({ method: 'POST', url });
        throw new Error('Storage creation reached');
      }
    }
  };
}
test('preflight accepts verbose wrapped administrator permissions through the real REST reader', async () => {
  const mock = permissionClient({ d: { EffectiveBasePermissions: { High: '2147483647', Low: '4294967295' } } });
  const s = store(mock.client);
  await s.preflight();
  assert.strictEqual(mock.calls.length, 1);
  assert.strictEqual(mock.calls[0].url, target + '/_api/web/effectiveBasePermissions');
});
test('permission preflight accepts flat and wrapped numeric, string and signed masks', async () => {
  const payloads = [
    { d: { High: '0', Low: '2048' } },
    { High: 0, Low: 2048 },
    { EffectiveBasePermissions: { High: 0, Low: 2048 } },
    { d: { EffectiveBasePermissions: { High: -1, Low: -1 } } },
    { High: '2147483647', Low: '4294967295' }
  ];
  for (const payload of payloads) {
    await store(permissionClient(payload).client).preflight();
  }
});
test('wrapped read-only permissions are denied before any storage mutation', async () => {
  for (const high of ['0', '2147483647']) {
    const mock = permissionClient({ d: { EffectiveBasePermissions: { High: high, Low: '1' } } });
    await rejects(() => store(mock.client).initialize(), /Manage Lists/);
    assert(!mock.calls.some(call => call.method === 'POST'));
  }
});
test('invalid permission responses report unreadable permissions rather than missing rights', async () => {
  const invalid = [
    {}, { d: {} }, { d: { EffectiveBasePermissions: {} } },
    { d: { EffectiveBasePermissions: null } },
    { Low: '', High: '0' }, { Low: '2048garbage', High: '0' },
    { Low: 2048.5, High: 0 }, { Low: true, High: 0 },
    { Low: 4294967296, High: 0 }, { Low: 2048, High: 'not-a-number' },
    { Low: -2147483649, High: 0 }
  ];
  for (const payload of invalid) {
    const mock = permissionClient(payload);
    await rejects(() => store(mock.client).initialize(), /Unable to read effective permissions/);
    assert(!mock.calls.some(call => call.method === 'POST'));
  }
});
test('initialization reaches storage creation for a wrapped full-control response', async () => {
  const mock = permissionClient({ d: { EffectiveBasePermissions: { High: '2147483647', Low: '4294967295' } } });
  const originalGet = mock.client.get;
  mock.client.get = async url => {
    if (url.indexOf('/effectiveBasePermissions') >= 0) { return originalGet(url); }
    return { ok: true, text: async () => JSON.stringify({ d: { results: [] } }), headers: { get: () => '' } };
  };
  await rejects(() => store(mock.client).initialize(), /Storage creation reached/);
  assert.strictEqual(mock.calls.filter(call => call.method === 'POST').length, 1);
});
test('file writes use non-overwriting creation or ETag-conditional content updates', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions';
  const calls = [];
  s.request = async (path, method, body, etag) => {
    calls.push({ path, method, body, etag });
    if (/ListItemEntityTypeFullName/.test(path)) { return { ListItemEntityTypeFullName: 'SP.Data.DefsItem' }; }
    return { ETag: '"1"', ListItemAllFields: { Id: 2 } };
  };
  await s.writeFile(s.libraryUrl + '/draft.json', solution(), '', 's1', 'Draft');
  assert(calls[0].path.includes('overwrite=false'));
  calls.length = 0;
  await s.writeFile(s.libraryUrl + '/draft.json', solution(), '"1"', 's1', 'Draft');
  assert.strictEqual(calls[0].method, 'PUT');
  assert.strictEqual(calls[0].etag, '"1"');
});
test('resource creation uses ListCreationInformation and the specified URL', async () => {
  const s = store(); let call;
  s.claim = async () => {};
  s.request = async (path, method, body) => { call = { path, body: JSON.parse(body) }; return { Id: listId }; };
  const value = solution(); const bindings = [];
  await s.executeOperation({ action: 'createResource', resourceId: 'requests' }, value, bindings);
  assert.strictEqual(call.path, '/web/lists/add');
  assert.strictEqual(call.body.parameters.__metadata.type, 'SP.ListCreationInformation');
  assert.strictEqual(call.body.parameters.Url, 'Lists/WFMRequests');
  assert.strictEqual(bindings[0].listId, listId);
});
test('registry acquisition uses the exact loaded ETag and rejects active locks', async () => {
  const s = store(); let merged;
  s.request = async () => ({ RunId: '', __metadata: { etag: '"2"' } });
  s.mergeRow = async (row, etag, values) => { merged = { row, etag, values }; };
  await s.acquire({ rowId: 1, etag: '"2"', definition: solution() }, 'token');
  assert.strictEqual(merged.etag, '"2"');
  await rejects(() => s.acquire({ rowId: 1, etag: '"1"', definition: solution() }, 'token'), /changed/);
  s.request = async () => ({ RunId: 'other', __metadata: { etag: '"2"' } });
  await rejects(() => s.acquire({ rowId: 1, etag: '"2"', definition: solution() }, 'token'), /locked/);
});
test('publish refuses externally changed drafts instead of publishing stale UI data', async () => {
  const s = store();
  s.readDefinition = async () => ({ definition: solution(), etag: '"new"' });
  await rejects(() => s.publish({ definition: solution(), draftEtag: '"old"' }), /Draft changed/);
});
test('restoring a version saves a new draft and does not apply or publish', async () => {
  const s = store(); const old = solution(); old.releaseId = 'old';
  let saved; s.save = async (definition, stored) => { saved = definition; return stored; };
  s.apply = async () => { throw new Error('Must not execute'); };
  s.publish = async () => { throw new Error('Must not publish'); };
  await s.restore(savedDefinition(old), old);
  assert.strictEqual(saved.releaseId, '');
  assert(saved.notes.includes('Restored prior design'));
  assert.strictEqual(old.releaseId, 'old');
});
test('resource restore preserves the other resources and never applies infrastructure', async () => {
  const s = store(); const value = solution(); const second = e.blankResource();
  second.id = 'documents'; second.kind = 'library'; second.name = 'Documents'; second.url = 'WFMDocuments';
  value.resources.push(second);
  const restored = e.clone(value.resources[0]); restored.description = 'Previous design';
  let saved; s.save = async definition => { saved = definition; };
  await s.restoreResource({ definition: value }, restored);
  assert.strictEqual(saved.resources[0].description, 'Previous design');
  assert.strictEqual(JSON.stringify(saved.resources[1]), JSON.stringify(second));
  assert.strictEqual(value.resources[0].description, '');
});
test('resource draft filenames are bounded before any registry mutation', async () => {
  const s = store(); const value = solution(); value.id = 's'.repeat(80); value.resources[0].id = 'r'.repeat(80);
  let wrote = false; s.request = async () => { wrote = true; };
  await rejects(() => s.save(value), /filename/);
  assert.strictEqual(wrote, false);
});
test('new solutions save a canonical draft before resource mirrors and identify resource files', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const value = solution();
  const files = [];
  s.request = async () => ({ Id: 1, __metadata: { etag: '"1"' } });
  s.writeFile = async (url, data, etag, solutionId, kind, releaseId, resourceId) => { files.push({ url, kind, resourceId }); };
  s.mergeRow = async () => {}; s.load = async () => ({});
  await s.save(value);
  assert.strictEqual(files[0].kind, 'Draft');
  assert.strictEqual(files[1].kind, 'ResourceDraft');
  assert.strictEqual(files[1].resourceId, 'requests');
});
test('unchanged resource mirrors do not accumulate versions on metadata-only saves', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const value = solution();
  const filename = s.resourceDraftUrl(value.id, 'requests').split('/').pop();
  const stored = { definition: e.clone(value), draftEtag: '"1"', resourceEtags: { [filename]: '"2"' } };
  value.notes = 'Metadata-only update';
  const kinds = [];
  s.acquire = async () => {}; s.releaseLock = async () => {}; s.load = async () => ({});
  s.writeFile = async (url, data, etag, solutionId, kind) => { kinds.push(kind); };
  await s.save(value, stored);
  assert.deepStrictEqual(kinds, ['Draft']);
});
test('recovery requires exact lock and solution-name confirmation', async () => {
  const s = store(); const stored = { definition: solution(), runId: 'token', rowId: 1 };
  let released = false; s.releaseLock = async () => { released = true; }; s.load = async () => stored;
  await rejects(() => s.recoverLock(stored, 'other', stored.definition.name), /Recovery/);
  await rejects(() => s.recoverLock(stored, 'token', 'wrong'), /Recovery/);
  await s.recoverLock(stored, 'token', stored.definition.name);
  assert(released);
});
test('lock recovery ignores outer whitespace without changing the saved identity or current token', async () => {
  const s = store(); const definition = solution(); definition.name = ' \tWorkflow Management\u00a0 ';
  const stored = savedDefinition(definition); stored.runId = 'token';
  let released;
  s.releaseLock = async (id, token) => { released = { id, token }; };
  s.load = async () => ({ ...stored, runId: '' });
  const result = await s.recoverLock(stored, '\t token \n', ' Workflow Management ');
  assert.deepStrictEqual(released, { id: stored.rowId, token: 'token' });
  assert.strictEqual(result.runId, '');
  assert.strictEqual(stored.definition.name, ' \tWorkflow Management\u00a0 ');
});
test('lock recovery still rejects wrong names, internal spacing, case, tokens and invalid input types', async () => {
  const s = store(); const stored = savedDefinition(solution()); stored.runId = 'abcdef0123456789abcdef0123456789';
  let released = 0; s.releaseLock = async () => { released++; };
  const invalid = [
    ['wrong', stored.definition.name], [stored.runId.toUpperCase(), stored.definition.name], ['', stored.definition.name],
    [stored.runId, stored.definition.name.toLowerCase()], [stored.runId, stored.definition.name.replace(' ', '  ')],
    [stored.runId, stored.definition.name.replace(' ', '\u00a0')], [stored.runId, ''], [undefined, stored.definition.name],
    [stored.runId, undefined]
  ];
  for (const [token, name] of invalid) { await rejects(() => s.recoverLock(stored, token, name), /Recovery requires/); }
  assert.strictEqual(released, 0);
});
test('lock recovery cannot release a changed server token or bypass a conditional update failure', async () => {
  for (const scenario of ['token', 'etag']) {
    const s = store(); const stored = savedDefinition(solution()); stored.runId = 'token';
    const calls = [];
    s.request = async (path, method, body, etag) => {
      calls.push({ path, method, etag });
      if (!method) { return { RunId: scenario === 'token' ? 'new-owner-token' : 'token', __metadata: { etag: '"fresh"' } }; }
      assert.strictEqual(method, 'MERGE'); assert.strictEqual(etag, '"fresh"');
      throw new Error('412 concurrent registry update');
    };
    s.load = async () => { throw new Error('Do not report successful recovery'); };
    await rejects(() => s.recoverLock(stored, ' token ', stored.definition.name),
      scenario === 'token' ? /Execution lock was lost/ : /412 concurrent registry update/);
    assert.strictEqual(calls.length, scenario === 'token' ? 1 : 2);
  }
});
test('recovery fields stay editable while locked and each disabled-button reason is visible', () => {
  const definition = solution(); const component = managerHarness(definition);
  const stored = savedDefinition(definition); stored.runId = 'token';
  component.state.stored = stored; component.state.lockToken = 'token';
  assert.strictEqual(component.editable(), false);
  assert.strictEqual(controlByLabel(component.renderRecovery(), uiStrings.LockToken).props.disabled, false);
  assert.strictEqual(controlByLabel(component.renderRecovery(), uiStrings.RecoveryConfirm).props.disabled, false);
  const cases = [
    { confirmation: '', lockToken: 'token', stopped: true, reason: uiStrings.RecoveryNameRequired },
    { confirmation: definition.name, lockToken: 'different', stopped: true, reason: uiStrings.RecoveryTokenRequired },
    { confirmation: definition.name, lockToken: 'token', stopped: false, reason: uiStrings.RecoveryStoppedRequired }
  ];
  for (const value of cases) {
    Object.assign(component.state, value);
    const rendered = component.renderRecovery();
    assert.strictEqual(buttonByLabel(rendered, uiStrings.Recover).props.disabled, true);
    assert(require('react-dom/server').renderToStaticMarkup(rendered).includes(value.reason));
  }
  Object.assign(component.state, { confirmation: ' ' + definition.name + ' ', lockToken: ' token ', stopped: true });
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    assert.strictEqual(buttonByLabel(component.renderRecovery(), uiStrings.Recover).props.disabled, false);
  }
  component.state.busy = true;
  assert.strictEqual(controlByLabel(component.renderRecovery(), uiStrings.RecoveryConfirm).props.disabled, true);
  assert.strictEqual(buttonByLabel(component.renderRecovery(), uiStrings.Recover).props.disabled, true);
});
test('recovery happens only on explicit release and reloads an unlocked solution with acknowledgement reset', async () => {
  const definition = solution(); const stored = savedDefinition(definition); stored.runId = 'token';
  let received; let releases = 0;
  const unlocked = { ...stored, runId: '' };
  const component = managerHarness(definition, { recoverLock: async (...args) => { received = args; releases++; return unlocked; } });
  component.state.stored = stored; component.state.lockToken = ' token ';
  component.state.confirmation = ' ' + definition.name + ' '; component.state.stopped = true;
  const rendered = component.renderRecovery();
  assert.strictEqual(releases, 0); assert.strictEqual(buttonByLabel(rendered, uiStrings.Recover).props.disabled, false);
  await buttonByLabel(rendered, uiStrings.Recover).props.onClick();
  assert.strictEqual(releases, 1); assert.strictEqual(received[1], 'token'); assert.strictEqual(received[2], definition.name);
  assert.strictEqual(component.state.stored.runId, ''); assert.strictEqual(component.state.stopped, false);
  assert.strictEqual(component.state.confirmation, ''); assert.strictEqual(component.renderRecovery(), undefined);
  assert.strictEqual(component.editable(), true);
});
test('refreshing a locked solution resets prior acknowledgement and all ordinary confirmation actions remain exact', async () => {
  const definition = solution(); const stored = savedDefinition(definition); stored.runId = 'token';
  const component = managerHarness(definition);
  component.state.stored = stored; component.state.confirmation = definition.name; component.state.stopped = true;
  await component.setStored(stored, '');
  assert.strictEqual(component.state.stopped, false); assert.strictEqual(component.state.confirmation, '');
  assert.strictEqual(component.state.lockToken, 'token');
  assert.strictEqual(controlByLabel(component.confirmation(), uiStrings.Confirm).props.value, '');
  component.state.confirmation = ' ' + definition.name + ' ';
  assert.notStrictEqual(component.state.confirmation, definition.name);
});
test('version comparison reports exact changed properties', () => {
  const result = differences({ name: 'Before', fields: ['A'] }, { name: 'After', fields: ['A', 'B'] });
  assert(result.some(change => change.path === 'name' && change.before === '"Before"' && change.after === '"After"'));
  assert(result.some(change => change.path === 'fields.1'));
});
test('ownership claims use atomic non-overwrite creation and reject a different owner', async () => {
  const s = store(); let written;
  s.existingClaim = async () => undefined;
  s.writeFile = async (url, data, etag) => { written = { url, data, etag }; };
  await s.claim('solution1', 'requests', listId);
  assert(written.url.endsWith('ownership-' + listId + '.json'));
  assert.strictEqual(written.etag, '');
  s.existingClaim = async () => ({ solutionId: 'other', resourceId: 'requests', listId });
  await rejects(() => s.claim('solution1', 'requests', listId), /already claimed/);
  await rejects(() => s.assertClaim('solution1', binding()), /another solution/);
});
test('mutations reject missing ownership claims before changing live schema', async () => {
  const s = store(); let writes = 0;
  s.existingClaim = async () => undefined;
  s.request = async () => { writes++; };
  await rejects(() => s.executeOperation({ action: 'updateResource', resourceId: 'requests' }, solution(), [binding()]), /ownership claim/);
  assert.strictEqual(writes, 0);
});
test('field cleanup detects calculated-column and filter-only view dependencies', () => {
  const value = solution(); const actual = live(); const b = binding();
  actual.fields.push(liveField(field())); b.fields.status = { id: fieldId, name: 'Status' };
  const calculated = liveField(field('Calculated')); calculated.id = viewId; calculated.references = ['Status'];
  actual.fields.push(calculated);
  assert(e.makePlan(value, target, [actual], [b], true).blockers.some(x => /depends/.test(x)));
  actual.fields.pop();
  actual.views.push({ id: viewId, title: 'Filtered', fields: ['ID'], references: ['Status'], rowLimit: 100, query: '', defaultView: false });
  assert(e.makePlan(value, target, [actual], [b], true).blockers.some(x => /depends/.test(x)));
});
test('ownership reconciliation only drops physically missing objects', async () => {
  const s = store(); const b = binding();
  b.fields.missing = { id: fieldId, name: 'Missing' };
  b.views.existing = { id: viewId, name: 'Main' };
  const actual = live(); actual.views.push({ id: viewId, title: 'Main' });
  const stored = { rowId: 1, definition: solution(), bindings: [b] };
  stored.definition.name = ' ' + stored.definition.name + ' ';
  let checkpointed;
  s.inventory = async () => [actual]; s.acquire = async () => {};
  s.checkpoint = async (row, token, bindings) => { checkpointed = bindings; };
  s.releaseLock = async () => {}; s.load = async () => stored;
  await s.repairOwnership(stored, stored.definition.name.trim());
  assert.strictEqual(Object.keys(checkpointed[0].fields).length, 0);
  assert.strictEqual(Object.keys(checkpointed[0].views).length, 1);
  assert.strictEqual(Object.keys(b.fields).length, 1);
});
test('adoption ignores outer name whitespace without changing stored names or bypassing ownership checks', async () => {
  const definition = solution(); definition.name = ' ' + definition.name + ' ';
  const stored = savedDefinition(definition); const s = store(); let claims = 0; let registered;
  s.inventory = async () => [live()]; s.listSolutions = async () => [];
  s.acquire = async () => {}; s.releaseLock = async () => {}; s.load = async () => stored;
  s.claim = async (solutionId, resourceId, id) => {
    assert.strictEqual(solutionId, definition.id); assert.strictEqual(resourceId, 'requests'); assert.strictEqual(id, listId); claims++;
  };
  s.checkpoint = async (row, token, bindings) => { s.validateBindings(bindings); registered = bindings; };
  await rejects(() => s.adopt(stored, 'requests', listId, 'Workflow  Management'), /exact solution name/);
  assert.strictEqual(claims, 0);
  await s.adopt(stored, 'requests', listId, definition.name.trim());
  assert.strictEqual(claims, 1); assert.strictEqual(registered[0].listId, listId);
  assert.strictEqual(stored.definition.name, definition.name); assert.strictEqual(stored.bindings.length, 0);
});
test('incomplete creation repair cannot remove an ordinary solution or ownership', async () => {
  const s = store(); let removed = false;
  s.request = async (path, method) => {
    if (method === 'DELETE') { removed = true; }
    return { RunId: '', Bindings: '[]' };
  };
  await rejects(() => s.repairCreation(1), /Only an interrupted/);
  assert.strictEqual(removed, false);
});
test('schema capture reports unsupported fields instead of silently dropping them', async () => {
  const s = store(); const actual = live();
  actual.fields.push({ ...liveField(field('Computed')), type: 'Calculated' });
  s.inventory = async () => [actual];
  const result = await s.captureResource(solution(), listId, []);
  assert.strictEqual(result.resource.url, 'Lists/WFMRequests');
  assert(result.warnings.some(value => /Excluded unsupported column: Computed/.test(value)));
  assert.strictEqual(result.resource.fields.length, 0);
});

function executionHarness() {
  const s = store();
  const value = solution(); value.releaseId = 'release1';
  const b = binding(); const actual = live(); actual.description = 'old';
  const approved = e.makePlan(value, target, [actual], [b], false);
  const stored = { rowId: 1, definition: value, bindings: [b], etag: '"1"', currentRelease: 'release1' };
  const events = [];
  s.compare = async () => approved;
  s.validateCaml = () => {};
  s.acquire = async () => { events.push('acquire'); };
  s.lockedRow = async () => ({});
  s.request = async (path, method, body) => {
    events.push('request');
    return { Id: 1 };
  };
  s.writeFile = async (url, report) => { events.push('journal:' + report.status); return '"1"'; };
  s.executeOperation = async () => { events.push('execute'); actual.description = ''; };
  s.checkpoint = async () => { events.push('checkpoint'); };
  s.inventory = async () => [actual];
  s.releaseLock = async (id, token, values) => { events.push('release:' + values.LastApplied); };
  return { s, approved, stored, events, actual };
}
function newResourcesExecutionHarness(count) {
  const h = executionHarness(); const definition = solution(); definition.resources = []; definition.releaseId = 'release1';
  const actual = []; const claims = []; const checkpoints = [];
  for (let index = 0; index < count; index++) {
    const resource = e.blankResource(); resource.id = 'resource-' + index; resource.name = 'Resource ' + index;
    resource.kind = index === count - 1 ? 'library' : 'list'; resource.url = (resource.kind === 'list' ? 'Lists/' : '') + 'WFMResource' + index;
    resource.fields = [field('Code')]; definition.resources.push(resource);
  }
  h.stored.definition = definition; h.stored.bindings = [];
  h.approved = e.makePlan(definition, target, actual, [], false);
  h.s.compare = async () => e.makePlan(definition, target, actual, h.stored.bindings, false);
  h.s.executeOperation = SharePointStore.prototype.executeOperation;
  h.s.claim = async (solutionId, resourceId, id) => { claims.push({ solutionId, resourceId, id }); };
  h.s.assertClaim = async (solutionId, binding) => {
    assert(claims.some(claim => claim.solutionId === solutionId && claim.resourceId === binding.resourceId && claim.id === binding.listId));
  };
  h.s.request = async (requestPath, method, json) => {
    h.events.push(method + ':' + requestPath);
    const body = json && JSON.parse(json);
    if (requestPath === '/web/lists/add') {
      const index = actual.length; const resource = definition.resources.filter(value => value.url === body.parameters.Url)[0];
      assert.strictEqual(body.parameters.TemplateType, resource.kind === 'library' ? 101 : 100);
      const value = { id: (index + 1) + '2345678-1111-2222-3333-123456789012', url: '/sites/test/' + resource.url,
        title: body.parameters.Title, description: body.parameters.Description, kind: resource.kind,
        versioning: false, itemCount: 0, fields: [], views: [] };
      actual.push(value); return { Id: value.id };
    }
    const match = requestPath.match(/lists\(guid'([^']+)'\)/);
    if (match) {
      const value = actual.filter(resource => resource.id === match[1])[0]; assert(value);
      if (requestPath.endsWith('/views/add')) {
        assert.strictEqual(method, 'POST');
        const parameters = body.parameters;
        const allowed = ['__metadata', 'Title', 'ViewFields', 'Query', 'RowLimit', 'Paged', 'SetAsDefaultView', 'PersonalView'];
        assert(Object.keys(parameters).every(name => allowed.includes(name)), 'ViewCreationInformation received an unsupported property');
        assert.strictEqual(typeof parameters.Query, 'string', 'Creation requires Query, not ViewQuery');
        const id = (value.views.length + 3) + '2345678-1111-2222-3333-123456789012';
        value.views.push({ id, title: parameters.Title, fields: parameters.ViewFields.results, query: parameters.Query,
          rowLimit: parameters.RowLimit, defaultView: parameters.SetAsDefaultView });
        return { Id: id };
      }
      if (requestPath.endsWith('/fields/createFieldAsXml')) {
        const name = body.parameters.SchemaXml.match(/\bName="([^"]+)"/)[1];
        const metadata = liveField(field(name)); metadata.id = fieldId;
        value.fields.push(metadata); return { Id: metadata.id, InternalName: name };
      }
      assert.strictEqual(method, 'MERGE'); value.title = body.Title; value.description = body.Description; value.versioning = body.EnableVersioning;
      return;
    }
    return { Id: 1 };
  };
  h.s.checkpoint = async (stored, token, bindings) => {
    h.s.validateBindings(bindings); checkpoints.push(e.clone(bindings)); h.events.push('checkpoint');
  };
  h.s.inventory = async () => e.clone(actual);
  return Object.assign(h, { actual, claims, checkpoints });
}
test('Apply creates multiple new lists and a library with real GUIDs, claims and verified checkpoints', async () => {
  for (const count of [2, 9]) {
    const h = newResourcesExecutionHarness(count);
    h.approved.solution.name += ' '; h.stored.definition.name = h.approved.solution.name;
    h.approved = await h.s.compare();
    const report = await h.s.apply(h.stored, h.approved, false, h.approved.solution.name.trim(), () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.actual.length, count);
    assert.strictEqual(h.claims.length, count);
    const final = h.checkpoints[h.checkpoints.length - 1];
    assert.strictEqual(final.length, count); assert.strictEqual(new Set(final.map(binding => binding.listId)).size, count);
    assert(final.every(binding => binding.listId !== '00000000-0000-0000-0000-000000000000' && binding.fields.code.id === fieldId));
    assert(h.checkpoints.every(bindings => bindings.every(binding => h.claims.some(claim => claim.id === binding.listId))));
    assert(h.events.includes('release:release1'));
    assert.strictEqual(h.stored.bindings.length, 0);
    assert.strictEqual(h.stored.definition.name.slice(-1), ' ');
  }
});
test('real duplicate ownership remains blocked with contextual resource IDs and GUIDs before locking or writing', async () => {
  for (const duplicate of ['resource', 'list', 'placeholder']) {
    const h = executionHarness(); const first = h.stored.bindings[0]; const other = e.clone(first);
    if (duplicate === 'resource') { other.listId = fieldId; }
    if (duplicate === 'list') { other.resourceId = 'second-resource'; other.listId = first.listId.toUpperCase(); }
    if (duplicate === 'placeholder') {
      first.listId = other.listId = '00000000-0000-0000-0000-000000000000'; other.resourceId = 'second-resource';
    }
    h.stored.bindings.push(other);
    await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {}), error => {
      assert(error.message.includes('Duplicate resource ownership records'));
      assert(error.message.includes(first.resourceId)); assert(error.message.includes(other.resourceId));
      assert(error.message.includes(first.listId)); assert(error.message.includes(other.listId));
      assert(error.message.includes('Do not delete lists or ownership files')); return true;
    });
    assert.strictEqual(h.events.length, 0);
  }
});
test('ownership size estimation preserves the exact 60000-character boundary and fails oversized projections before writes', async () => {
  const h = executionHarness(); const estimated = [binding()];
  estimated[0].url += 'x'.repeat(60000 - JSON.stringify(estimated).length);
  assert.strictEqual(JSON.stringify(estimated).length, 60000);
  assert.doesNotThrow(() => h.s.validateBindingSize(estimated));
  estimated[0].url += 'x';
  assert.throws(() => h.s.validateBindingSize(estimated), /60,000-character storage limit/);
  h.stored.bindings[0].url = 'x'.repeat(59000);
  h.stored.definition.resources[0].fields = Array.from({ length: 30 }, (_, index) => field('Future' + index));
  h.approved = e.makePlan(h.stored.definition, target, [h.actual], h.stored.bindings, false);
  h.s.compare = async () => h.approved;
  assert.doesNotThrow(() => h.s.validateBindings(h.stored.bindings));
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {}), /60,000-character storage limit/);
  assert.strictEqual(h.events.length, 0);
});
test('Apply authorization accepts outer whitespace but rejects capitalization and internal-space changes before writes', async () => {
  for (const expected of ['Workflow Management', ' Workflow Management ', '\tWorkflow Management\r\n']) {
    const h = executionHarness(); h.approved.solution.name = expected;
    for (const invalid of ['workflow Management', 'Workflow  Management', '', undefined]) {
      await rejects(() => h.s.apply(h.stored, h.approved, false, invalid, () => {}), /exact solution name/);
    }
    assert.strictEqual(h.events.length, 0);
    const report = await h.s.apply(h.stored, h.approved, false, 'Workflow Management', () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.approved.solution.name, expected);
  }
});
test('execution journals before mutation, checkpoints ownership and verifies before LastApplied', async () => {
  const h = executionHarness();
  const report = await h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {});
  assert.strictEqual(report.status, 'Succeeded');
  assert(h.events.indexOf('journal:Running') < h.events.indexOf('execute'));
  assert(h.events.indexOf('execute') < h.events.indexOf('checkpoint'));
  assert(h.events.indexOf('journal:Succeeded') < h.events.indexOf('release:release1'));
});
test('changed plans and missing authorization produce no writes', async () => {
  const h = executionHarness();
  await rejects(() => h.s.apply(h.stored, h.approved, false, 'wrong', () => {}), /exact solution/);
  h.s.compare = async () => ({ ...h.approved, fingerprint: 'changed' });
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {}), /changed after preview/);
  assert.strictEqual(h.events.length, 0);
});
test('failed operations remain uncertain, retain the lock and never set LastApplied', async () => {
  const h = executionHarness(); let last;
  h.s.executeOperation = async () => { throw new Error('Connection interrupted'); };
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /lock retained/);
  assert.strictEqual(last.status, 'Failed');
  assert.strictEqual(last.operations[0].status, 'Uncertain');
  assert(!h.events.some(event => event.startsWith('release:')));
});
test('post-apply drift fails verification and never claims deployment success', async () => {
  const h = executionHarness();
  h.s.executeOperation = async () => {};
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {}), /verification found differences/);
  assert(!h.events.some(event => event.startsWith('release:')));
});
test('journal failure before mutation prevents every infrastructure operation', async () => {
  const h = executionHarness(); let count = 0;
  h.s.writeFile = async () => { count++; throw new Error('Journal unavailable'); };
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {}), /Journal unavailable/);
  assert(!h.events.includes('execute'));
  assert.strictEqual(count, 2);
});
function rejectedInfrastructureRequest(status, requestPath, method, body) {
  const response = async () => ({ ok: false, status, headers: { get: () => 'request-correlation' },
    text: async () => JSON.stringify({ error: { code: '-1, Microsoft.Data.OData.ODataException', message: { value: 'Rejected test mutation' } } }) });
  return store({ post: response, get: response }).request(requestPath, method, body);
}
function executionViews(h, count = 1) {
  h.stored.definition.resources.forEach(resource => {
    resource.views = Array.from({ length: count }, (_, index) => ({
      id: 'view-' + index, title: 'Reviewed ' + index, fields: ['Title'], rowLimit: 37,
      query: '<OrderBy><FieldRef Name="Title" Ascending="TRUE" /></OrderBy>'
    }));
  });
}
test('real Apply creates views using SP.ViewCreationInformation.Query and verifies their saved query and ownership', async () => {
  const h = newResourcesExecutionHarness(3); executionViews(h);
  h.approved = await h.s.compare();
  const report = await h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.actual.length, 3);
  assert(h.actual.every(resource => resource.views.length === 1 && resource.views[0].query.includes('OrderBy') && resource.views[0].rowLimit === 37));
  assert(h.checkpoints[h.checkpoints.length - 1].every(binding => binding.views['view-0'].id));
  assert(h.events.includes('release:release1'));
});
test('existing view updates still send SP.View.ViewQuery and replace fields in the established sequence', async () => {
  const s = store(); const definition = solution(); const b = binding();
  const view = { id: 'review', title: 'Review', fields: ['Title'], rowLimit: 50, query: '<OrderBy><FieldRef Name="ID" /></OrderBy>' };
  definition.resources[0].views = [view]; b.views.review = { id: viewId, name: view.title };
  const writes = []; s.assertClaim = async () => {};
  s.request = async (path, method, body) => { writes.push({ path, method, body: body && JSON.parse(body) }); };
  await s.executeOperation({ action: 'updateView', resourceId: 'requests', objectId: 'review' }, definition, [b]);
  assert.strictEqual(writes[0].body.__metadata.type, 'SP.View'); assert.strictEqual(writes[0].body.ViewQuery, view.query);
  assert(!Object.prototype.hasOwnProperty.call(writes[0].body, 'Query'));
  assert(writes[1].path.endsWith('/viewFields/removeAllViewFields')); assert(writes[2].path.endsWith("/viewFields/addViewField('Title')"));
});
test('resource view rejections are logged, independent resources continue, remaining resource work and all cleanup are skipped', async () => {
  const h = newResourcesExecutionHarness(3); executionViews(h, 2); h.approved = await h.s.compare();
  h.approved.operations.push({ key: 'delete-retired', action: 'deleteResource', resourceId: 'retired', objectId: '', label: 'Recycle retired library', destructive: true });
  h.s.compare = async () => h.approved; const request = h.s.request;
  const savedReports = []; const writeFile = h.s.writeFile;
  h.s.writeFile = async (url, report) => { savedReports.push(e.clone(report)); return writeFile(url, report); };
  h.s.request = async (path, method, body) => {
    if (path.endsWith('/views/add') && (path.includes(h.actual[0].id) || path.includes(h.actual[1].id))) {
      return rejectedInfrastructureRequest(400, path, method, body);
    }
    return request(path, method, body);
  };
  let last;
  await rejects(() => h.s.apply(h.stored, h.approved, true, h.approved.solution.name, report => { last = report; }), /completed with errors.*Run lock retained/);
  assert.strictEqual(last.status, 'CompletedWithErrors');
  assert.strictEqual(last.operations.filter(op => op.status === 'Failed').length, 2);
  assert.strictEqual(last.operations.filter(op => op.status === 'Skipped').length, 3);
  assert(last.operations.filter(op => op.status === 'Failed').every(op => op.error.includes('SharePoint 400') && op.error.includes('request-correlation')));
  assert.strictEqual(h.actual[0].views.length, 0); assert.strictEqual(h.actual[1].views.length, 0); assert.strictEqual(h.actual[2].views.length, 2);
  assert(last.operations.find(op => op.key === 'delete-retired').error.includes('cleanup'));
  assert(last.operations.every(op => !['Pending', 'Executing', 'Uncertain'].includes(op.status)));
  assert.strictEqual(savedReports[savedReports.length - 1].status, 'CompletedWithErrors');
  assert(h.checkpoints[h.checkpoints.length - 1].find(binding => binding.resourceId === 'resource-2').views['view-1'].id);
  assert(!h.events.some(event => event.startsWith('release:')));
});
test('a rejected list creation blocks transitive lookup dependents regardless of resource order but not an independent library', async () => {
  const h = newResourcesExecutionHarness(4); const resources = h.stored.definition.resources;
  const first = field('Parent', 'Lookup'); first.lookupResourceId = resources[2].id;
  const second = field('Parent', 'Lookup'); second.lookupResourceId = resources[1].id;
  resources[0].fields.push(first); resources[2].fields.push(second);
  h.approved = await h.s.compare(); const request = h.s.request;
  h.s.request = async (path, method, body) => {
    if (path === '/web/lists/add' && JSON.parse(body).parameters.Url === resources[1].url) {
      return rejectedInfrastructureRequest(400, path, method, body);
    }
    return request(path, method, body);
  };
  let last;
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /completed with errors/);
  assert.strictEqual(last.status, 'CompletedWithErrors'); assert.strictEqual(h.actual.length, 2);
  const independent = h.actual.find(resource => resource.kind === 'library');
  assert(independent.versioning); assert.strictEqual(independent.fields.length, 1);
  const failed = last.operations.filter(op => op.status === 'Failed'); assert.strictEqual(failed.length, 1);
  for (const id of [resources[0].id, resources[2].id]) {
    assert(last.operations.some(op => op.key.includes(':' + id + ':') && op.status === 'Skipped' && op.error.includes('lookup')));
    assert(!last.operations.some(op => op.key.startsWith('createField:' + id + ':') && op.status === 'Succeeded'));
  }
  assert(!h.events.some(event => event.startsWith('release:')));
});
test('non-400 responses and unknown write outcomes stop every remaining resource and retain the lock', async () => {
  for (const status of [401, 403, 404, 409, 412, 429, 500, 503, 'timeout', 'unverifiable']) {
    const h = newResourcesExecutionHarness(2); const request = h.s.request;
    h.s.request = async (path, method, body) => {
      if (path === '/web/lists/add') {
        if (typeof status === 'number') { return rejectedInfrastructureRequest(status, path, method, body); }
        throw new Error(status === 'timeout' ? 'Response lost after server write' : 'Unexpected response shape');
      }
      return request(path, method, body);
    };
    let last;
    await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /Run lock retained/);
    assert.strictEqual(last.status, 'Failed', String(status)); assert.strictEqual(last.operations[0].status, 'Uncertain');
    assert(last.operations.slice(1).every(op => op.status === 'Skipped')); assert.strictEqual(h.actual.length, 0);
    assert(!h.events.some(event => event.startsWith('release:')));
  }
});
test('a server-side creation followed by a lost response stays uncertain and does not adopt or continue', async () => {
  const h = newResourcesExecutionHarness(2); const request = h.s.request;
  h.s.request = async (path, method, body) => {
    const result = await request(path, method, body);
    if (path === '/web/lists/add') { throw new Error('Connection lost after SharePoint committed the new list'); }
    return result;
  };
  let last;
  await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /Run lock retained/);
  assert.strictEqual(h.actual.length, 1); assert.strictEqual(h.claims.length, 0); assert.strictEqual(h.checkpoints.length, 0);
  assert.strictEqual(last.status, 'Failed'); assert.strictEqual(last.operations[0].status, 'Uncertain');
  assert(last.operations.slice(1).every(op => op.status === 'Skipped')); assert.strictEqual(h.stored.bindings.length, 0);
  assert(!h.events.some(event => event.startsWith('release:')));
});
test('ownership, checkpoint, lock and journal failures cannot be mistaken for recoverable resource bad requests', async () => {
  for (const stage of ['claim', 'assertClaim', 'checkpoint', 'lock', 'journal']) {
    const h = newResourcesExecutionHarness(2); const fail = () => rejectedInfrastructureRequest(400, '/critical-' + stage, 'POST');
    if (stage === 'claim') { h.s.claim = fail; }
    if (stage === 'assertClaim') { h.s.assertClaim = fail; }
    if (stage === 'checkpoint') { h.s.checkpoint = fail; }
    if (stage === 'lock') { h.s.lockedRow = fail; }
    if (stage === 'journal') { h.s.writeFile = fail; }
    let last;
    await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /critical-.*Run lock retained/);
    assert.strictEqual(last.status, 'Failed', stage);
    assert(!last.operations.some(op => op.status === 'Failed'), stage);
    assert(!h.events.some(event => event.startsWith('release:')));
    if (stage === 'claim' || stage === 'checkpoint') { assert.strictEqual(h.actual.length, 1); }
    if (stage === 'assertClaim') { assert.strictEqual(h.actual.length, 2); assert(h.actual.every(resource => !resource.fields.length)); }
    if (stage === 'lock' || stage === 'journal') { assert.strictEqual(h.actual.length, 0); }
  }
});
test('a checkpoint or journal failure after a recoverable rejection stops before the next independent resource', async () => {
  for (const stage of ['checkpoint', 'journal']) {
    const h = newResourcesExecutionHarness(2); const request = h.s.request;
    h.s.request = async (path, method, body) => path === '/web/lists/add' ? rejectedInfrastructureRequest(400, path, method, body) : request(path, method, body);
    const fail = () => rejectedInfrastructureRequest(400, '/critical-after-' + stage, 'POST');
    if (stage === 'checkpoint') { h.s.checkpoint = fail; } else {
      const write = h.s.writeFile; h.s.writeFile = async (url, report) => report.operations.some(op => op.status === 'Failed') ? fail() : write(url, report);
    }
    let last;
    await rejects(() => h.s.apply(h.stored, h.approved, false, h.approved.solution.name, report => { last = report; }), /critical-after-.*Run lock retained/);
    assert.strictEqual(last.status, 'Failed'); assert.strictEqual(h.actual.length, 0);
    assert(last.operations.slice(1).every(op => op.status === 'Skipped'));
    if (stage === 'checkpoint') { assert.strictEqual(last.operations[0].status, 'Uncertain'); assert(last.operations[0].error.includes('/web/lists/add')); }
  }
});

test('page browser reads paginated folders and pages, excluding Forms and non-ASPX files', async () => {
  const rootUrl = '/sites/test/SitePages';
  const folderPath = "/web/getFolderByServerRelativeUrl('" + encodeURIComponent(rootUrl) + "')";
  const replies = [
    { results: [{ Name: 'Forms', ServerRelativeUrl: rootUrl + '/Forms' }],
      __next: target + '/_api' + folderPath + '/folders?$skiptoken=next' },
    { results: [{ Name: 'Operations', ServerRelativeUrl: rootUrl + '/Operations' }] },
    { results: [{ Name: 'Home.aspx', ServerRelativeUrl: rootUrl + '/Home.aspx', ListItemAllFields: { Title: 'Home page' } }],
      __next: target + '/_api' + folderPath + '/files?$skiptoken=next' },
    { results: [{ Name: 'notes.txt', ServerRelativeUrl: rootUrl + '/notes.txt' },
      { Name: 'Other.ASPX', ServerRelativeUrl: rootUrl + '/Other.ASPX' }] }
  ];
  const urls = [];
  const s = store({ get: async url => {
    urls.push(url);
    return { ok: true, text: async () => JSON.stringify({ d: replies.shift() }) };
  } });
  const result = await s.browsePages();
  assert.strictEqual(result.rootUrl, rootUrl);
  assert.strictEqual(result.folderUrl, rootUrl);
  assert.strictEqual(result.parentUrl, '');
  assert.strictEqual(result.entries.map(row => row.name).join('|'), 'Operations|Home.aspx|Other.ASPX');
  assert.strictEqual(result.entries[0].isFolder, true);
  assert.strictEqual(result.entries[1].title, 'Home page');
  assert.strictEqual(result.entries[2].title, 'Other.ASPX');
  assert.strictEqual(urls.length, 4);
  assert(urls.some(url => url.includes('$expand=ListItemAllFields')));
});
test('page browser safely navigates nested folders and escapes apostrophes in REST paths', async () => {
  const s = store();
  const folder = "/sites/test/SitePages/O'Brien Team";
  const calls = [];
  s.collection = async path => { calls.push(path); return []; };
  const result = await s.browsePages(folder);
  assert.strictEqual(result.parentUrl, '/sites/test/SitePages');
  assert.strictEqual(result.folderUrl, folder);
  assert(calls.every(path => path.includes(encodeURIComponent(folder.replace(/'/g, "''")))));
  const rootStore = new SharePointStore({}, 'https://farm.example', 'SIM', 'SIMDefinitions', false);
  rootStore.collection = async () => [];
  assert.strictEqual((await rootStore.browsePages()).rootUrl, '/SitePages');
  const spaced = new SharePointStore({}, 'https://farm.example/sites/Project%20Team', 'SIM', 'SIMDefinitions', false);
  spaced.collection = async () => [];
  assert.strictEqual((await spaced.browsePages()).rootUrl, '/sites/Project Team/SitePages');
});
test('page browser rejects traversal, encoded and out-of-scope navigation before requests', async () => {
  const s = store();
  let requests = 0;
  s.collection = async () => { requests++; return []; };
  for (const folder of ['/sites/other/SitePages', '/sites/test/SitePagesEvil',
    '/sites/test/SitePages/../Lists', '/sites/test/SitePages/./',
    '/sites/test/SitePages/%2e%2e', '/sites/test/SitePages//child',
    '/sites/test/SitePages?query', '/sites/test/SitePages\\child']) {
    await rejects(() => s.browsePages(folder), /within the target web/);
  }
  assert.strictEqual(requests, 0);
});
test('page browser rejects out-of-scope and non-child entries returned by SharePoint', async () => {
  for (const url of ['/sites/other/SitePages/Home.aspx', '//evil.example/Home.aspx',
    '/sites/test/SitePages/../Home.aspx', '/sites/test/SitePages/Child/Nested.aspx',
    '/sites/test/SitePages/Home.aspx#fragment', '/sites/test/SitePages/Home%20Page.aspx']) {
    const s = store();
    s.collection = async path => path.includes('/files?') ? [{ Name: 'Home.aspx', ServerRelativeUrl: url }] : [];
    await rejects(() => s.browsePages(), /out-of-scope/);
  }
  const s = store();
  s.collection = async path => path.includes('/folders?') ? [{ Name: '..', ServerRelativeUrl: '/sites/test/SitePages/..' }] : [];
  await rejects(() => s.browsePages(), /within the target web/);
});
test('page browser surfaces SharePoint failures and rejects external continuation links', async () => {
  const s = store({ get: async () => ({
    ok: false, status: 403, text: async () => 'Access denied', headers: { get: () => 'request-id' }
  }) });
  await rejects(() => s.browsePages(), /SharePoint 403.*Access denied/);
  const unsafe = store({ get: async () => ({
    ok: true, text: async () => JSON.stringify({ d: { results: [], __next: 'https://elsewhere.example/_api/files' } })
  }) });
  await rejects(() => unsafe.browsePages(), /out-of-scope continuation/);
});

function managerHarness(design, overrides = {}, onSetupStateChanged) {
  const Manager = load('components/Manager').Manager;
  const component = new Manager({
    store: Object.assign({ webUrl: target, initialize: async () => {}, issues: { reporterDocuments: {} },
      connect: async () => true, listSolutions: async () => [], isNamingLocked: async stored => !!(stored.bindings || []).length }, overrides),
    enableDiagnostics: false, buttonDisplayMode: 'text', onSetupStateChanged
  });
  component.mounted = true;
  component.setState = function(update) {
    this.state = Object.assign({}, this.state, typeof update === 'function' ? update(this.state, this.props) : update);
    this.componentDidUpdate();
  };
  component.state.design = design;
  component.state.connected = true;
  return component;
}
function page(url, title = 'Page') {
  return { id: e.newId(), title, serverRelativeUrl: url, componentIds: [], canvas: '<div>Snapshot</div>', sourceWeb: target };
}
test('manager setup reports readiness without repeating unchanged callbacks', async () => {
  const states = [];
  let initialized = 0;
  const component = managerHarness(undefined, { initialize: async () => { initialized++; } }, state => states.push(state));
  component.state.connected = false;
  await component.initializeManager();
  assert.strictEqual(initialized, 1);
  assert.strictEqual(component.state.connected, true);
  assert.strictEqual(component.state.status, uiStrings.ManagerReady);
  assert(states.some(state => state.busy));
  assert.strictEqual(states[states.length - 1].busy, false);
  assert.strictEqual(states[states.length - 1].connected, true);
  const count = states.length;
  component.componentDidUpdate();
  assert.strictEqual(states.length, count);
});
test('busy feedback uses current operation progress rather than stale run reports and clears Working after completion', async () => {
  const component = managerHarness(solution());
  const old = { id: 'old-run', status: 'Running', operations: [{ label: 'Old operation', status: 'Executing' }] };
  component.state.report = old;
  let finish;
  const pending = component.perform(() => new Promise(resolve => { finish = resolve; }));
  assert.strictEqual(component.state.busy, true); assert.strictEqual(component.busyMessage(), uiStrings.Progresspreparing);
  component.setState({ status: 'Reading destination pages' });
  assert.strictEqual(component.busyMessage(), 'Reading destination pages');
  component.setState({ status: uiStrings.Working });
  const html = require('react-dom/server').renderToStaticMarkup(component.render());
  assert(html.includes('aria-busy="true"')); assert(/<fieldset[^>]*disabled/.test(html)); assert(html.includes('aria-hidden="true"'));
  component.setState({ report: { id: 'new-run', status: 'Running', operations: [
    { label: 'Finished operation', status: 'Succeeded' }, { label: 'Creating modern page', status: 'Executing' },
    { label: 'Next page', status: 'Pending' }
  ] } });
  assert.strictEqual(component.busyMessage(), uiStrings.BusyOperationProgress.replace('{0}', '1').replace('{1}', '3') + ': Creating modern page');
  finish(); await pending;
  assert.strictEqual(component.state.busy, false); assert.strictEqual(component.state.status, '');
  await component.perform(async () => { component.setState({ status: 'Completed successfully' }); });
  assert.strictEqual(component.state.status, 'Completed successfully');
  await component.perform(async () => { throw new Error('Operation failed visibly'); });
  assert.strictEqual(component.state.busy, false); assert.strictEqual(component.state.error, 'Operation failed visibly');
});
test('progress headings never infer text from a focused dropdown, page or previous dialog', async () => {
  const component = managerHarness(solution());
  component.componentDidUpdate = () => {};
  const originalDocument = global.document;
  const focused = {};
  Object.defineProperty(focused, 'textContent', { get: () => { throw new Error('Do not read focused page/dialog text'); } });
  focused.getAttribute = () => { throw new Error('Progress titles must be explicit, not inferred from focus'); };
  try {
    global.document = { activeElement: focused };
    await component.perform(async () => {
      assert.strictEqual(component.state.operationTitle, uiStrings.LoadingSolution);
      assert.strictEqual(component.busyReturnFocus, focused);
    }, uiStrings.LoadingSolution);
    await component.perform(async () => assert.strictEqual(component.state.operationTitle, uiStrings.Working));
  } finally { global.document = originalDocument; }
});
test('Name Decoration stays locked across targets, refreshes after deletion and fails closed on verification errors', async () => {
  let locked = true, failed = false;
  const component = managerHarness(solution(), { isNamingLocked: async () => {
    if (failed) { throw new Error('Other destination denied verification'); } return locked;
  } });
  const stored = savedDefinition(component.state.design);
  const naming = () => controlByLabel(component.renderSolution(), uiStrings.Naming);
  await component.setStored(stored, '');
  assert.strictEqual(naming().props.disabled, true);
  naming().props.onChange({ currentTarget: { value: 'suffix' } });
  assert.strictEqual(component.state.design.naming, 'prefix');
  assert.strictEqual(component.state.error, uiStrings.NamingLockedHelp);
  assert(htmlOf(component.renderSolution()).includes(uiStrings.NamingLockedHelp));
  locked = false; await component.refresh();
  assert.strictEqual(naming().props.disabled, false);
  naming().props.onChange({ currentTarget: { value: 'suffix' } });
  assert.strictEqual(component.state.design.naming, 'suffix');
  failed = true; await component.refresh();
  assert.strictEqual(naming().props.disabled, true);
  assert(htmlOf(component.renderSolution()).includes(uiStrings.NamingCheckFailed));
});
test('manager setup protects unsaved drafts and execution locks', async () => {
  let initialized = 0;
  const design = solution();
  const component = managerHarness(design, { initialize: async () => { initialized++; } });
  await component.initializeManager();
  assert.strictEqual(component.state.error, uiStrings.SetupBlocked);
  assert.strictEqual(component.state.design, design);
  component.state.stored = { rowId: 1, definition: e.clone(design), runId: 'running' };
  await component.initializeManager();
  assert.strictEqual(component.state.error, uiStrings.SetupBlocked);
  assert.strictEqual(initialized, 0);
});
test('manager setup serializes operations and exposes failures', async () => {
  let finish;
  let calls = 0;
  const component = managerHarness(undefined, { initialize: () => {
    calls++; return new Promise(resolve => { finish = resolve; });
  } });
  const pending = component.initializeManager();
  assert.strictEqual(component.state.busy, true);
  await component.initializeManager();
  assert.strictEqual(component.state.error, uiStrings.OperationInProgress);
  assert.strictEqual(calls, 1);
  finish();
  await pending;
  assert.strictEqual(component.state.busy, false);
  component.props.store.initialize = async () => { throw new Error('Permission denied'); };
  await component.initializeManager();
  assert.strictEqual(component.state.error, 'Permission denied');
  assert.strictEqual(component.state.busy, false);
});
test('incomplete creation repair is restricted and refreshes the selected recovery state', async () => {
  const repaired = [];
  const component = managerHarness(undefined, { repairCreation: async id => { repaired.push(id); } });
  await component.repairCreation();
  assert.strictEqual(repaired.length, 0);
  component.state.selectedRowId = 7;
  await component.repairCreation();
  assert.strictEqual(repaired.join(), '7');
  assert.strictEqual(component.state.selectedRowId, 0);
  const design = solution();
  component.state.design = design;
  component.state.stored = { rowId: 7, definition: e.clone(design), runId: '' };
  component.state.selectedRowId = 7;
  await component.repairCreation();
  assert.strictEqual(repaired.length, 1);
  component.state.selectedRowId = 8;
  component.state.stored.runId = 'running';
  await component.repairCreation();
  assert.strictEqual(repaired.length, 1);
});
test('page selection survives folder navigation and registers a whole batch as an unsaved draft', async () => {
  const root = '/sites/test/SitePages';
  const urls = [root + '/Home.aspx', root + '/Operations/Dashboard.aspx'];
  const captured = [];
  const component = managerHarness(solution(), {
    browsePages: async folderUrl => ({ rootUrl: root, folderUrl, parentUrl: root, entries: [] }),
    capturePage: async url => { captured.push(url); return page(url); }
  });
  component.state.pageSelection = urls.slice();
  component.state.plan = {};
  component.state.exportReviewed = true;
  await component.loadPageFolder(root + '/Operations');
  assert.strictEqual(component.state.pageSelection.join(), urls.join());
  component.state.pageFilter = 'Dashboard';
  await component.perform(() => component.registerSelectedPages());
  assert.strictEqual(component.state.design.pages.length, 2);
  assert.strictEqual(captured.join(), urls.join());
  assert.strictEqual(component.state.pageSelection.length, 0);
  assert.strictEqual(component.state.pageBrowser, undefined);
  assert.strictEqual(component.state.pageFilter, '');
  assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.state.exportReviewed, false);
  assert.strictEqual(component.dirty(), true);
});
test('adding selected pages keeps the browser open until capture completes successfully', async () => {
  const url = '/sites/test/SitePages/Home.aspx';
  let finish;
  const component = managerHarness(solution(), { capturePage: () => new Promise(resolve => { finish = () => resolve(page(url)); }) });
  const browser = { rootUrl: '/sites/test/SitePages', folderUrl: '/sites/test/SitePages', parentUrl: '', entries: [] };
  component.state.pageBrowser = browser;
  component.state.pageSelection = [url];
  const pending = component.perform(() => component.registerSelectedPages());
  assert.strictEqual(component.state.busy, true);
  assert.strictEqual(component.state.pageBrowser, browser);
  finish();
  await pending;
  assert.strictEqual(component.state.pageBrowser, undefined);
  assert.strictEqual(component.state.busy, false);
  assert.strictEqual(component.state.design.pages.length, 1);
});
test('recapturing pages does not dismiss an open page browser or clear its filter', async () => {
  const url = '/sites/test/SitePages/Home.aspx';
  const component = managerHarness(solution(), { capturePage: async selected => page(selected) });
  const browser = { rootUrl: '/sites/test/SitePages', folderUrl: '/sites/test/SitePages', parentUrl: '', entries: [] };
  component.state.pageBrowser = browser;
  component.state.pageFilter = 'Home';
  await component.perform(() => component.registerPageUrls([url]));
  assert.strictEqual(component.state.pageBrowser, browser);
  assert.strictEqual(component.state.pageFilter, 'Home');
});
test('registering an existing page refreshes its snapshot while preserving the logical ID', async () => {
  const design = solution();
  const original = page('/sites/test/SitePages/Home.aspx', 'Original');
  design.pages.push(original);
  const component = managerHarness(design, { capturePage: async url => page(url, 'Updated') });
  component.state.pageSelection = ['/sites/test/sitepages/home.aspx'];
  await component.perform(() => component.registerSelectedPages());
  assert.strictEqual(component.state.design.pages.length, 1);
  assert.strictEqual(component.state.design.pages[0].id, original.id);
  assert.strictEqual(component.state.design.pages[0].title, 'Updated');
});
test('a failed page capture preserves the entire draft, selections and visible error', async () => {
  const design = solution();
  const before = JSON.stringify(design);
  const urls = ['/sites/test/SitePages/Home.aspx', '/sites/test/SitePages/Bad.aspx'];
  const component = managerHarness(design, { capturePage: async url => {
    if (url.endsWith('Bad.aspx')) { throw new Error('No supported canvas'); }
    return page(url);
  } });
  const browser = { rootUrl: '/sites/test/SitePages', folderUrl: '/sites/test/SitePages', parentUrl: '', entries: [] };
  component.state.pageBrowser = browser;
  component.state.pageFilter = 'Bad';
  component.state.pageSelection = urls.slice();
  await component.perform(() => component.registerSelectedPages());
  assert.strictEqual(component.state.design, design);
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.pageSelection.join(), urls.join());
  assert.strictEqual(component.state.pageBrowser, browser);
  assert.strictEqual(component.state.pageFilter, 'Bad');
  assert(component.state.error.includes('No supported canvas'));
  assert(component.state.error.includes('/sites/test/SitePages/Bad.aspx'));
  assert(component.state.error.includes(uiStrings.PageCaptureBatchFailed));
  assert.strictEqual(component.state.busy, false);
});
test('normal toolbar has no setup actions and page picker has navigation instead of a URL input', () => {
  const render = element => require('react-dom/server').renderToStaticMarkup(element);
  const component = managerHarness(solution());
  const html = render(component.render());
  assert(!html.includes('title="' + uiStrings.Initialize + '"'));
  assert(!html.includes('title="' + uiStrings.RepairCreation + '"'));
  component.state.pageBrowser = {
    rootUrl: '/sites/test/SitePages', folderUrl: '/sites/test/SitePages', parentUrl: '',
    entries: [{ name: 'Home.aspx', title: 'Home', serverRelativeUrl: '/sites/test/SitePages/Home.aspx', isFolder: false }]
  };
  const pages = render(component.renderPages());
  assert(pages.includes(uiStrings.SelectPage + ' Home'));
  assert(pages.includes('target="_blank"'));
  assert(pages.includes(uiStrings.CapturePages));
  assert(!pages.includes('Server-relative page URL'));
  assert(pages.includes('<details>'));
});
test('property pane wires setup actions without persisting promises and guards storage settings', () => {
  const WebPart = load('SolutionInfrastructureWebPart').default;
  const webpart = new WebPart();
  const calls = [];
  let opened = 0;
  webpart.context.propertyPane.open = () => { opened++; };
  webpart.render();
  const managerProps = renderedElement.props;
  renderedElement.ref({
    repairCreation: () => { calls.push('repair'); return Promise.resolve(); } });
  renderedElement.props.onOpenSettings();
  assert.strictEqual(opened, 1);
  const setup = { busy: false, dirty: false, connected: true, locked: false, canRepairCreation: false };
  managerProps.onSetupStateChanged(setup);
  const fields = () => webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, group) => all.concat(group.groupFields), []);
  const get = name => fields().filter(field => field.targetProperty === name)[0].properties;
  get('managerAccessPrincipals').onRender({});
  assert.strictEqual(renderedElement.props.disabled, false);
  assert.strictEqual(get('repairManagerCreation').disabled, true);
  managerProps.onSetupStateChanged(Object.assign({}, setup, { canRepairCreation: true }));
  assert.strictEqual(get('repairManagerCreation').disabled, false);
  assert.strictEqual(get('repairManagerCreation').onClick(), undefined);
  assert.strictEqual(calls.join(), 'repair');
  for (const guard of ['busy', 'dirty', 'locked']) {
    managerProps.onSetupStateChanged(Object.assign({}, setup, { [guard]: true }));
    get('managerAccessPrincipals').onRender({});
    assert.strictEqual(renderedElement.props.disabled, true);
    for (const name of ['repairManagerCreation', 'targetWebUrl', 'managerPrefix', 'definitionsLibrary', 'enableDiagnostics', 'minimumHeight']) {
      assert.strictEqual(get(name).disabled, true, guard + ' must disable ' + name);
    }
  }
});
test('optional minimum height is validated and updates layout without reconnecting storage or remounting Manager', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  webpart.render();
  const originalStore = renderedElement.props.store, originalKey = renderedElement.key;
  const setting = () => webpart.getPropertyPaneConfiguration().pages[0].groups
    .reduce((all, group) => all.concat(group.groupFields), [])
    .find(field => field.targetProperty === 'minimumHeight').properties;
  renderedElement.props.onSetupStateChanged({ busy: false, dirty: false, locked: false, connected: true });
  assert.strictEqual(setting().disabled, false);
  for (const [value, expected] of [[undefined, undefined], ['', undefined], ['  ', undefined], ['0', '0px'], [' 640 ', '640px'], ['1200', '1200px'], ['', undefined]]) {
    assert.strictEqual(setting().onGetErrorMessage(value), '');
    webpart.properties.minimumHeight = value; webpart.render();
    assert.strictEqual(renderedElement.props.minimumHeight, expected);
    assert.strictEqual(renderedElement.props.store, originalStore);
    assert.strictEqual(renderedElement.key, originalKey);
  }
  for (const value of ['-1', '12.5', '400px', '1e3', 'Infinity', '9'.repeat(400), '400; color:red', 400]) {
    assert.strictEqual(setting().onGetErrorMessage(value), uiStrings.MinimumHeightInvalid);
  }
});
test('invalid saved minimum height is reported explicitly and remains correctable in web part properties', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  webpart.properties.minimumHeight = '-100';
  webpart.render();
  assert.strictEqual(webpart.domElement.textContent, uiStrings.MinimumHeightInvalid);
  const setting = webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, group) => all.concat(group.groupFields), [])
    .find(field => field.targetProperty === 'minimumHeight').properties;
  assert.strictEqual(setting.disabled, false);
  webpart.properties.minimumHeight = '600'; webpart.render();
  assert.strictEqual(renderedElement.props.minimumHeight, '600px');
});
test('upgraded and new web parts expose the current manifest title instead of the saved infrastructure name', () => {
  const WebPart = load('SolutionInfrastructureWebPart').default;
  const manifest = JSON.parse(fs.readFileSync(path.join(root, 'SolutionInfrastructureWebPart.manifest.json'), 'utf8'));
  for (const savedTitle of [undefined, 'SPS Solution Infrastructure', 'SPS Solution Manager']) {
    const webpart = new WebPart();
    webpart._title = savedTitle;
    assert.strictEqual(webpart.title, manifest.preconfiguredEntries[0].title.default);
    assert.strictEqual(webpart.title, 'SPS ' + uiStrings.Title);
  }
});
test('definitions library settings explain the effective default without persisting an override or changing custom storage', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  for (const config of [
    { prefix: undefined, library: undefined, fallback: 'SIMDefinitions', effective: 'SIMDefinitions' },
    { prefix: 'OPS', library: '', fallback: 'OPSDefinitions', effective: 'OPSDefinitions' },
    { prefix: 'OPS', library: 'ExistingDefinitions', fallback: 'OPSDefinitions', effective: 'ExistingDefinitions' },
    { prefix: 'NEXT', library: '', fallback: 'NEXTDefinitions', effective: 'NEXTDefinitions' }
  ]) {
    webpart.properties.managerPrefix = config.prefix;
    webpart.properties.definitionsLibrary = config.library;
    const before = JSON.stringify(webpart.properties);
    webpart.render();
    assert.strictEqual(renderedElement.props.store.definitionsName, config.effective);
    const fields = webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, group) => all.concat(group.groupFields), []);
    const setting = fields.filter(field => field.targetProperty === 'definitionsLibrary')[0].properties;
    assert.strictEqual(setting.label, uiStrings.Library);
    assert.strictEqual(setting.placeholder, config.fallback);
    assert(setting.description.includes('Blank uses ' + config.fallback));
    assert(setting.description.includes('versioned JSON'));
    assert(setting.description.includes('does not rename or move'));
    assert.strictEqual(JSON.stringify(webpart.properties), before);
  }
});
test('invalid manager configuration remains editable in the property pane', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  webpart.properties.targetWebUrl = 'https://different.example/sites/test';
  webpart.render();
  assert(/current origin/.test(webpart.domElement.textContent));
  const fields = webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, group) => all.concat(group.groupFields), []);
  assert.strictEqual(fields.filter(field => field.targetProperty === 'targetWebUrl')[0].properties.disabled, false);
  const accessElement = {};
  fields.filter(field => field.targetProperty === 'managerAccessPrincipals')[0].properties.onRender(accessElement);
  assert.strictEqual(accessElement.textContent, uiStrings.AccessInvalidTarget);
});

function savedDefinition(definition, rowId = 1) {
  return { rowId, definition: e.clone(definition), etag: '"1"', runId: '', currentRelease: '',
    bindings: [], resourceEtags: {}, draftEtag: '"1"', lastApplied: '' };
}
function buttonByLabel(element, label) {
  if (!element || typeof element !== 'object') { return undefined; }
  if (element.type === 'button' && element.props['aria-label'] === label) { return element; }
  for (const child of require('react').Children.toArray(element.props && element.props.children)) {
    const found = buttonByLabel(child, label);
    if (found) { return found; }
  }
  return undefined;
}
test('initial manager groups package transfer commands and keeps its native picker hidden', () => {
  const component = managerHarness(undefined);
  let pickerOpened = 0;
  component.packageUpload = { click: () => { pickerOpened++; } };
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const rendered = component.render();
    const html = require('react-dom/server').renderToStaticMarkup(rendered);
    const inputs = html.match(/<input[^>]*type="file"[^>]*>/g) || [];
    assert.strictEqual(inputs.length, 1);
    assert(inputs[0].includes('hidden=""'));
    assert(inputs[0].includes('accept=".zip,.json,application/zip,application/json"'));
    assert(buttonByLabel(rendered, uiStrings.ExportPackage).props.disabled);
    assert(!controlByLabel(rendered, uiStrings.ImportSolution));
    const button = buttonByLabel(rendered, uiStrings.ImportPackage);
    assert(button && !button.props.disabled);
    button.props.onClick();
  }
  assert.strictEqual(pickerOpened, 3);
  component.state.busy = true;
  assert(buttonByLabel(component.render(), uiStrings.ImportPackage).props.disabled);
  component.state.connected = false;
  assert(!buttonByLabel(component.render(), uiStrings.ImportPackage));
});
test('header searches solution names without losing selected context and hides storage URL', () => {
  const component = managerHarness(undefined);
  component.state.summaries = [{ Id: 1, Title: 'Selected Long Solution' }, { Id: 2, Title: 'Another Match' }, { Id: 3, Title: 'Unrelated' }];
  component.state.selectedRowId = 1;
  const search = controlByLabel(component.render(), uiStrings.SearchSolutions);
  search.props.onChange({ currentTarget: { value: 'another' } });
  const tree = component.render();
  const markup = htmlOf(tree);
  assert(markup.includes('sim-command-bar')); assert(markup.includes('sim-content-scroll'));
  assert(markup.includes('Selected Long Solution')); assert(markup.includes('Another Match')); assert(!markup.includes('Unrelated'));
  assert(!markup.includes('<p class="sim-target">' + component.props.store.webUrl));
  assert(buttonByLabel(tree, uiStrings.GlobalSettings));
  assert(!buttonByLabel(tree, uiStrings.TargetsTitle));
});
test('dismissing progress keeps the operation locked and can reopen its presentation', async () => {
  const component = managerHarness(undefined);
  let release;
  const pending = component.perform(() => new Promise(resolve => { release = resolve; }));
  assert(component.state.busy); assert(component.working);
  component.dismissBusy();
  assert(component.state.busyDismissed); assert(component.state.busy); assert(component.working);
  const tree = component.render();
  assert(buttonByLabel(tree, uiStrings.ImportPackage).props.disabled);
  buttonByLabel(tree, uiStrings.ShowProgress).props.onClick();
  assert(!component.state.busyDismissed); assert(component.state.busy);
  release(); await pending;
  assert(!component.state.busy); assert(!component.working);
});
test('shared dialog close is an accessible SVG icon independent of Fabric fonts', () => {
  let closed = 0;
  const button = load('components/ManagerDialog').dialogCloseButton(() => { closed++; });
  const markup = htmlOf(button);
  assert(markup.includes('<svg')); assert(markup.includes('stroke="currentColor"'));
  assert(markup.includes('aria-label="' + uiStrings.DialogClose + '"'));
  assert(!markup.includes('ms-Icon--Cancel')); button.props.onClick(); assert.strictEqual(closed, 1);
});
test('new solutions open settings while saved solutions default to lists and libraries', async () => {
  const component = managerHarness(undefined);
  buttonByLabel(component.render(), uiStrings.NewSolution).props.onClick();
  assert.strictEqual(component.state.tab, 'settings');
  assert.strictEqual(component.state.focusedTab, 'settings');
  assert.strictEqual(component.state.design.management.intent, 'managed');
  buttonByLabel(component.renderResources(), uiStrings.AddResource).props.onClick();
  assert.strictEqual(component.state.design.resources[0].management.intent, 'managed');
  const starter = component.state.design.security;
  assert.deepStrictEqual(JSON.parse(JSON.stringify(starter.groups.map(group => group.name))), ['Owners', 'Members', 'Readers']);
  assert.strictEqual(starter.defaultProfileId, 'default-access');
  assert.strictEqual(starter.profiles[0].mode, 'lockdown');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(starter.profiles[0].grants.map(grant => grant.permission))), ['FullControl', 'Contribute', 'Read']);
  assert.strictEqual(component.tabs().find(tab => tab.key === 'issues').icon, 'Comment');
  e.validateSolution(component.state.design);
  await component.setStored(savedDefinition(component.state.design), uiStrings.Saved);
  assert.strictEqual(component.state.tab, 'resources');
  await component.selectTab('settings');
  await component.setStored(savedDefinition(component.state.design), uiStrings.Saved);
  assert.strictEqual(component.state.tab, 'settings');
  await component.setStored(savedDefinition(solution(), 2), '');
  assert.strictEqual(component.state.tab, 'resources');
  assert.strictEqual(component.state.design.security, undefined);
});
test('tabs render only their own content and remove the redundant back button', async () => {
  const component = managerHarness(solution());
  const render = () => require('react-dom/server').renderToStaticMarkup(component.render());
  let html = render();
  assert(html.includes(uiStrings.SolutionName));
  assert(!html.includes(uiStrings.BrowsePages));
  assert(!html.includes('Back to designer'));
  assert.strictEqual((html.match(/role="tab"/g) || []).length, component.tabs().length);
  assert.strictEqual((html.match(/role="tabpanel"/g) || []).length, component.tabs().length);
  assert.strictEqual((html.match(/ hidden=""/g) || []).length, component.tabs().length);
  await component.selectTab('resources');
  html = render();
  assert(!html.includes(uiStrings.SolutionName));
  assert(html.includes(uiStrings.AddResource));
  assert(!html.includes(uiStrings.BrowsePages));
  await component.selectTab('pages');
  html = render();
  assert(html.includes(uiStrings.PageAddExisting));
  assert(!html.includes(uiStrings.AddResource));
  assert(!html.includes(uiStrings.SolutionName));
  await component.selectTab('advanced');
  html = render();
  assert(html.includes(uiStrings.TransferAdvancedHelp));
  assert(!html.includes(uiStrings.ImportSolution));
  assert(html.includes(uiStrings.Json));
  assert(!html.includes(uiStrings.SolutionName));
});
test('tab navigation preserves unsaved metadata, selected resources and page selections', async () => {
  const design = solution();
  const component = managerHarness(design);
  component.state.resourceId = design.resources[0].id;
  component.state.pageSelection = ['/sites/test/SitePages/Home.aspx'];
  component.change(next => { next.owner = 'Draft owner'; });
  component.state.json = '{"unfinished":';
  const dirtyDraft = component.state.design;
  for (const tab of ['resources', 'pages', 'advanced', 'plan', 'settings']) { await component.selectTab(tab); }
  assert.strictEqual(component.state.design, dirtyDraft);
  assert.strictEqual(component.state.design.owner, 'Draft owner');
  assert.strictEqual(component.state.resourceId, design.resources[0].id);
  assert.strictEqual(component.state.pageSelection.length, 1);
  assert.strictEqual(component.state.json, '{"unfinished":');
  assert.strictEqual(component.dirty(), true);
});
test('tabs expose matching panel IDs, keyboard focus navigation and disabled history for unsaved solutions', () => {
  const component = managerHarness(solution());
  const nodes = component.renderTabs().props.children;
  const focuses = [];
  nodes.forEach(node => node.ref({ focus: () => { focuses.push(node.props['aria-label']); node.props.onFocus(); } }));
  const settings = nodes[0];
  assert.strictEqual(settings.props['aria-selected'], true);
  assert.strictEqual(settings.props.tabIndex, 0);
  assert.strictEqual(nodes.filter(node => node.props['aria-label'] === uiStrings.History)[0].props.disabled, true);
  assert.strictEqual(nodes.filter(node => node.props['aria-label'] === uiStrings.Runs)[0].props.disabled, true);
  let prevented = 0;
  settings.props.onKeyDown({ key: 'End', preventDefault: () => { prevented++; } });
  assert.strictEqual(focuses.pop(), uiStrings.Advanced);
  assert.strictEqual(component.state.focusedTab, 'advanced');
  assert.strictEqual(component.state.tab, 'settings');
  nodes.filter(node => node.props['aria-label'] === uiStrings.Advanced)[0].props.onKeyDown({ key: 'ArrowRight', preventDefault: () => { prevented++; } });
  assert.strictEqual(focuses.pop(), uiStrings.SolutionSettings);
  settings.props.onKeyDown({ key: 'ArrowLeft', preventDefault: () => { prevented++; } });
  assert.strictEqual(focuses.pop(), uiStrings.Advanced);
  assert.strictEqual(prevented, 3);
  nodes[1].props.onClick();
  assert.strictEqual(component.state.tab, 'resources');
  const html = require('react-dom/server').renderToStaticMarkup(component.render());
  nodes.forEach(node => assert(html.includes('id="' + node.props['aria-controls'] + '"')));
  const other = managerHarness(solution()).renderTabs().props.children;
  assert.notStrictEqual(other[0].props.id, settings.props.id);
  component.state.busy = true;
  assert(component.renderTabs().props.children.every(node => node.props.disabled));
});
test('history and run tabs load on selection without discarding unsaved changes', async () => {
  const calls = [];
  const design = solution();
  const component = managerHarness(design, {
    history: async (stored, resourceId) => { calls.push('history:' + resourceId); return [{ id: 1, label: '1.0' }]; },
    runs: async id => { calls.push('runs:' + id); return []; }
  });
  component.state.stored = savedDefinition(design);
  component.change(next => { next.owner = 'Unsaved owner'; });
  const draft = component.state.design;
  await component.selectTab('history');
  assert.strictEqual(component.state.tab, 'history');
  assert.strictEqual(component.state.history.length, 1);
  await component.selectTab('runs');
  assert.strictEqual(component.state.tab, 'runs');
  await component.selectTab('resources');
  assert.strictEqual(component.state.design, draft);
  assert.strictEqual(component.dirty(), true);
  assert.strictEqual(calls.length, 2);
});
test('resource-history refresh retains scope, while the history tab opens whole-solution history', async () => {
  const scopes = [];
  const design = solution();
  const component = managerHarness(design, { history: async (stored, id) => { scopes.push(id); return []; } });
  component.state.stored = savedDefinition(design);
  assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.ResourceHistory).props.disabled, true);
  component.state.resourceId = design.resources[0].id;
  await buttonByLabel(component.renderResources(), uiStrings.ResourceHistory).props.onClick();
  assert.strictEqual(component.state.tab, 'history');
  assert.strictEqual(component.state.historyResourceId, design.resources[0].id);
  await buttonByLabel(component.renderHistory(), uiStrings.RefreshHistory).props.onClick();
  await component.selectTab('resources');
  await component.selectTab('history');
  assert.strictEqual(scopes.join('|'), design.resources[0].id + '|' + design.resources[0].id + '|');
});
test('failed tab reads display errors without replacing the current view or draft', async () => {
  const design = solution();
  const component = managerHarness(design, { history: async () => { throw new Error('History unavailable'); } });
  component.state.stored = savedDefinition(design);
  await component.selectTab('resources');
  await component.selectTab('history');
  assert.strictEqual(component.state.tab, 'resources');
  assert.strictEqual(component.state.design, design);
  assert.strictEqual(component.state.error, 'History unavailable');
  assert.strictEqual(component.state.busy, false);
});
test('compare tab does not generate or execute a plan until explicitly requested', async () => {
  let comparisons = 0;
  const design = solution();
  const component = managerHarness(design, { compare: async () => { comparisons++; return { operations: [], blockers: [], warnings: [] }; } });
  await component.selectTab('plan');
  assert.strictEqual(comparisons, 0);
  assert.strictEqual(component.state.cleanup, false);
  assert.strictEqual(buttonByLabel(component.renderCompare(), uiStrings.Compare).props.disabled, true);
  component.state.stored = savedDefinition(design);
  component.state.stored.currentRelease = 'release1';
  assert.strictEqual(buttonByLabel(component.renderCompare(), uiStrings.Compare).props.disabled, false);
  await buttonByLabel(component.renderCompare(), uiStrings.Compare).props.onClick();
  assert.strictEqual(comparisons, 1);
  assert.strictEqual(component.state.acknowledged, false);
});
function approvedPlanHarness(overrides = {}) {
  const design = solution(); const component = managerHarness(design, overrides);
  const stored = savedDefinition(design); stored.currentRelease = 'snapshot-one';
  const snapshot = e.clone(design); snapshot.releaseId = stored.currentRelease;
  component.state.stored = stored; component.state.plan = e.makePlan(snapshot, target, [], [], false);
  component.state.acknowledged = true; component.state.confirmation = snapshot.name;
  return component;
}
test('Compare and Apply remain visible with snapshot wording and Apply requires every fresh-plan approval guard', () => {
  const empty = managerHarness(solution());
  assert.strictEqual(uiStrings.Compare, 'Compare Published Snapshot with Current Destination');
  assert(buttonByLabel(empty.renderCompare(), uiStrings.Apply).props.disabled);
  assert(buttonByLabel(empty.renderCompare(), uiStrings.Compare).props.disabled);
  const ready = approvedPlanHarness();
  assert.strictEqual(buttonByLabel(ready.renderCompare(), uiStrings.Apply).props.disabled, false);
  for (const change of [
    c => { c.state.plan = undefined; }, c => { c.state.acknowledged = false; }, c => { c.state.confirmation = 'wrong'; },
    c => { c.state.plan.blockers.push('Blocked'); }, c => { c.state.plan.operations = []; }, c => { c.state.plan.fingerprint = ''; },
    c => { c.state.plan.solution.releaseId = 'older'; }, c => { c.state.plan.solution.id = 'other'; },
    c => { c.state.plan.target = 'https://other.example'; }, c => { c.state.stored.currentRelease = ''; },
    c => { c.state.stored.runId = 'locked'; }, c => { c.state.busy = true; }, c => { c.state.design.notes = 'Unsaved'; },
    c => { c.state.pendingPackage = {}; }, c => { c.state.snapshotPublished = true; }
  ]) {
    const component = approvedPlanHarness(); change(component);
    assert(buttonByLabel(component.renderCompare(), uiStrings.Apply).props.disabled);
  }
  for (const mode of ['text', 'iconText', 'icon']) {
    ready.props.buttonDisplayMode = mode;
    const button = buttonByLabel(ready.renderCompare(), uiStrings.Apply);
    assert.strictEqual(button.props['aria-label'], uiStrings.Apply);
    const html = require('react-dom/server').renderToStaticMarkup(button);
    assert.strictEqual(html.includes('ms-Icon--Play'), mode !== 'text');
  }
});
test('a failed or pending comparison clears the previous plan and approvals and never leaves Apply enabled', async () => {
  let rejectCompare;
  const component = approvedPlanHarness({ compare: () => new Promise((resolve, reject) => { rejectCompare = reject; }) });
  const pending = buttonByLabel(component.renderCompare(), uiStrings.Compare).props.onClick();
  assert.strictEqual(component.state.plan, undefined); assert.strictEqual(component.state.acknowledged, false);
  assert.strictEqual(component.state.confirmation, '');
  assert(buttonByLabel(component.renderCompare(), uiStrings.Apply).props.disabled);
  rejectCompare(new Error('Cannot inspect field XML')); await pending;
  assert.strictEqual(component.state.error, 'Cannot inspect field XML'); assert.strictEqual(component.state.plan, undefined);
  assert(buttonByLabel(component.renderCompare(), uiStrings.Apply).props.disabled);
});
test('blocker panels show neutral no-blocker text and reserve error styling for actual blockers', () => {
  const component = approvedPlanHarness();
  const render = element => require('react-dom/server').renderToStaticMarkup(element);
  let html = render(component.renderPlan());
  assert(html.includes(uiStrings.NoBlockers));
  assert(!html.includes('class="sim-error"'));
  component.state.plan.blockers = ['A real execution blocker'];
  html = render(component.renderPlan());
  assert(!html.includes(uiStrings.NoBlockers));
  assert(html.includes('class="sim-row-issues"')); assert(html.includes('A real execution blocker'));
  assert(html.includes(uiStrings.ResolutionActionreview));
});
test('every Apply guard has a visible specific reason without weakening exact-name or freshness requirements', () => {
  const cases = [
    [c => { c.state.stored = undefined; }, uiStrings.ApplySaveRequired],
    [c => { c.state.design.notes = 'Unsaved'; }, uiStrings.ApplySaveRequired],
    [c => { c.state.busy = true; }, uiStrings.ApplyOperationRequired],
    [c => { c.state.pendingPackage = {}; }, uiStrings.ApplyOperationRequired],
    [c => { c.state.resourceTransfer = {}; }, uiStrings.ApplyOperationRequired],
    [c => { c.state.snapshotPublished = true; }, uiStrings.ApplyOperationRequired],
    [c => { c.state.stored.runId = 'running'; }, uiStrings.ApplyLockRequired],
    [c => { c.state.stored.currentRelease = ''; }, uiStrings.ApplySnapshotRequired],
    [c => { c.state.plan.fingerprint = ''; }, uiStrings.ApplyCompareRequired],
    [c => { c.state.plan.solution.releaseId = 'old'; }, uiStrings.ApplyCompareRequired],
    [c => { c.state.plan.solution.id = 'other'; }, uiStrings.ApplyCompareRequired],
    [c => { c.state.plan.target = 'https://other.example'; }, uiStrings.ApplyCompareRequired],
    [c => { c.state.plan.blockers.push('Blocked'); }, uiStrings.ApplyBlockersRequired],
    [c => { c.state.plan.operations = []; }, uiStrings.ApplyNoChanges],
    [c => { c.state.confirmation = c.state.plan.solution.name.replace(' ', '  '); }, uiStrings.ApplyNameRequired],
    [c => { c.state.confirmation = c.state.plan.solution.name.toUpperCase(); }, uiStrings.ApplyNameRequired],
    [c => { c.state.acknowledged = false; }, uiStrings.ApplyReviewRequired]
  ];
  for (const [change, reason] of cases) {
    const component = approvedPlanHarness(); change(component);
    assert(component.applyRequirements().includes(reason), reason);
    assert(!component.canApplyPlan());
    const html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
    if (reason === uiStrings.ApplyNoChanges) {
      assert(html.includes(uiStrings.InfrastructureSyncedNoWork));
      assert(!html.includes('<input'));
    } else {
      assert(html.includes(reason), reason);
      assert(buttonByLabel(component.renderPlan(), uiStrings.Apply).props.disabled);
    }
  }
  const missing = approvedPlanHarness(); missing.state.plan = undefined;
  assert(missing.applyRequirements().includes(uiStrings.ApplyCompareRequired));
});
test('typing the displayed long solution name and checking the review enables both Apply buttons', () => {
  const component = approvedPlanHarness();
  const name = '  Long solution name with spaces & <review> ' + 'extended '.repeat(15) + ' ';
  component.state.design.name = name; component.state.stored.definition.name = name; component.state.plan.solution.name = name;
  component.state.confirmation = ''; component.state.acknowledged = false;
  const buttons = element => {
    if (!element || typeof element !== 'object') { return []; }
    return (element.type === 'button' && element.props['aria-label'] === uiStrings.Apply ? [element] : [])
      .concat(...require('react').Children.toArray(element.props && element.props.children).map(buttons));
  };
  assert.strictEqual(buttons(component.renderCompare()).length, 2);
  assert(buttons(component.renderCompare()).every(button => button.props.disabled));
  let html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
  assert(html.includes('class="sim-required-name"'));
  assert(html.includes('&amp; &lt;review&gt;')); assert(!html.includes('value="' + name));
  const input = controlByLabel(component.renderPlan(), uiStrings.Confirm);
  assert.strictEqual(input.props.value, '');
  input.props.onChange({ currentTarget: { value: name } });
  assert(buttons(component.renderCompare()).every(button => button.props.disabled));
  controlByLabel(component.renderPlan(), uiStrings.Acknowledge).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(component.applyRequirements().length, 0);
  assert(buttons(component.renderCompare()).every(button => !button.props.disabled));
  html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
  assert(html.includes(uiStrings.ApplyReady)); assert(!html.includes(uiStrings.ApplyRequirements));
  component.state.plan.solution.releaseId = 'older';
  assert(buttons(component.renderCompare()).every(button => button.props.disabled));
});
test('Apply UI accepts names without saved outer whitespace, displays the trimmed name and preserves internal-space authorization', () => {
  const component = approvedPlanHarness(); const name = '  Candidate Selection and Hiring \t';
  component.state.design.name = component.state.stored.definition.name = component.state.plan.solution.name = name;
  component.state.confirmation = 'Candidate Selection and Hiring'; component.state.acknowledged = true;
  assert(component.canApplyPlan());
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
  assert(html.includes('<strong>Candidate Selection and Hiring</strong>'));
  assert(html.includes(uiStrings.SolutionNameMatchingHelp));
  component.state.confirmation = 'Candidate  Selection and Hiring'; assert(!component.canApplyPlan());
  component.state.confirmation = 'candidate Selection and Hiring'; assert(!component.canApplyPlan());
  assert.strictEqual(component.state.design.name, name); assert.strictEqual(component.state.stored.definition.name, name);
});
test('Apply uses the explicitly entered confirmation, invalidates the plan and retains a failed run report', async () => {
  let applied = 0; let typed;
  const component = approvedPlanHarness({ apply: async (stored, plan, cleanup, confirmation, progress) => {
    applied++; typed = confirmation;
    progress({ id: 'failed-run', status: 'Failed', operations: [], error: 'Apply interrupted',
      solutionId: stored.definition.id, target: component.props.store.webUrl, operationKind: 'Infrastructure', finished: new Date().toISOString() });
    throw new Error('Apply interrupted');
  } });
  const expected = component.state.confirmation;
  await buttonByLabel(component.renderCompare(), uiStrings.Apply).props.onClick();
  assert.strictEqual(applied, 1); assert.strictEqual(typed, expected);
  assert.strictEqual(component.state.plan, undefined);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderCompare());
  assert.strictEqual(component.state.report.id, 'failed-run');
  assert(htmlOf(component.renderRunReportDialog().props.children).includes('failed-run'));
  assert(buttonByLabel(component.renderCompare(), uiStrings.Apply).props.disabled);
  await component.applyPlan(); assert.strictEqual(applied, 1); assert.strictEqual(component.state.error, uiStrings.ApplyNotReady);
});
test('Apply completed-with-errors reports never show success and immediately expose recovery, per-step reasons and readable history status', async () => {
  const report = { id: 'partial-run', status: 'CompletedWithErrors', error: 'Infrastructure apply completed with errors. Run lock retained: partial-run',
    operations: [{ key: 'failed', label: 'Create view: Requests/Review', status: 'Failed', error: 'SharePoint 400 [request correlation]' },
      { key: 'skipped', label: 'Create lookup: Dependent/Request', status: 'Skipped', error: 'Skipped because lookup depends on an unavailable resource' },
      { key: 'ok', label: 'Create view: Independent/Review', status: 'Succeeded', error: '' }] };
  const component = approvedPlanHarness({ apply: async (stored, plan, cleanup, confirmation, progress) => { progress(report); throw new Error(report.error); } });
  const planHtml = require('react-dom/server').renderToStaticMarkup(component.renderPlan()); assert(planHtml.includes(uiStrings.ApplyContinuationHelp));
  await component.applyPlan();
  assert.strictEqual(component.state.report.status, 'CompletedWithErrors'); assert.strictEqual(component.state.stored.runId, report.id);
  assert.strictEqual(component.state.error, report.error); assert.notStrictEqual(component.state.status, uiStrings.Applied);
  assert.strictEqual(component.state.plan, undefined); assert(!component.editable());
  const html = require('react-dom/server').renderToStaticMarkup(component.renderReport(report));
  assert(html.includes('Completed with errors')); assert(html.includes('SharePoint 400')); assert(html.includes('lookup depends')); assert(html.includes('Independent/Review'));
  assert(require('react-dom/server').renderToStaticMarkup(component.renderRecovery()).includes('partial-run'));
  component.state.runs = [{ Id: 1, Title: report.id, Status: report.status }];
  assert(buttonByLabel(component.renderRuns(), uiStrings.RunViewReport));
});
test('busy Apply progress counts both isolated failures and skipped operations as processed work', () => {
  const component = managerHarness(solution()); component.state.status = uiStrings.Working;
  component.state.report = { id: 'continuing', status: 'Running', operations: [
    { status: 'Failed', label: 'Rejected view' }, { status: 'Skipped', label: 'Dependent resource' },
    { status: 'Executing', label: 'Independent view' }
  ] };
  assert.strictEqual(component.busyMessage(), uiStrings.BusyOperationProgress.replace('{0}', '2').replace('{1}', '3') + ': Independent view');
});
test('publishing opens the next-step notice only on success and navigation does not compare or apply', async () => {
  let comparisons = 0; let applications = 0; let publications = 0;
  const design = solution(); const stored = savedDefinition(design); stored.currentRelease = 'snapshot-new';
  const component = managerHarness(design, {
    publish: async () => { publications++; return stored; },
    compare: async () => { comparisons++; }, apply: async () => { applications++; }
  });
  component.state.stored = savedDefinition(design);
  await buttonByLabel(component.renderToolbar(), uiStrings.Publish).props.onClick();
  assert.strictEqual(publications, 1); assert.strictEqual(component.state.busy, false);
  assert.strictEqual(component.state.snapshotPublished, true);
  assert.strictEqual(comparisons, 0); assert.strictEqual(applications, 0);
  component.closeSnapshotDialog(true);
  assert.strictEqual(component.state.tab, 'plan'); assert.strictEqual(component.state.snapshotPublished, false);
  assert.strictEqual(comparisons, 0); assert.strictEqual(applications, 0);
  const failed = managerHarness(design, { publish: async () => { throw new Error('Snapshot storage failed'); } });
  failed.state.stored = savedDefinition(design);
  await buttonByLabel(failed.renderToolbar(), uiStrings.Publish).props.onClick();
  assert(!failed.state.snapshotPublished); assert.strictEqual(failed.state.error, 'Snapshot storage failed');
});
test('snapshot success dialog explains the deployment boundary and preserves standard command buttons', () => {
  const Dialog = load('components/SnapshotPublishedDialog').SnapshotPublishedDialog;
  const component = managerHarness(solution()); let compared = 0; let closed = 0;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const dialog = new Dialog({ onCompare: () => { compared++; }, onClose: () => { closed++; },
      renderButton: (label, icon, action) => component.button(label, icon, action) });
    const html = require('react-dom/server').renderToStaticMarkup(dialog.render());
    assert(html.includes('role="dialog"')); assert(html.includes('aria-modal="true"'));
    assert(html.includes('No live lists, libraries, data or pages'));
    assert(html.includes('does not compare or apply anything'));
    buttonByLabel(dialog.render(), uiStrings.SnapshotGoCompare).props.onClick();
    buttonByLabel(dialog.render(), uiStrings.SnapshotClose).props.onClick();
  }
  assert.strictEqual(compared, 3); assert.strictEqual(closed, 3);
});
test('report review stays independent of the new solution export dialog and individual definition review', async () => {
  const component = managerHarness(solution());
  component.state.resourceId = component.state.design.resources[0].id;
  const report = { id: 'report', status: 'Succeeded', error: '', operations: [] };
  assert.strictEqual(buttonByLabel(component.renderAdvanced(), uiStrings.Export), undefined);
  assert(buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.disabled);
  assert(buttonByLabel(component.renderReport(report), uiStrings.DownloadReport).props.disabled);
  component.state.exportReviewed = true;
  assert.strictEqual(component.state.solutionExport, undefined);
  assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.disabled, true);
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.disabled, false);
  assert.strictEqual(buttonByLabel(component.renderReport(report), uiStrings.DownloadReport).props.disabled, false);
});
test('run-history reports do not replace the current execution report', async () => {
  const execution = { id: 'execution', status: 'Succeeded', error: '', operations: [] };
  const definition = solution();
  const historical = { id: 'historical', solutionId: definition.id, status: 'Failed', error: 'Prior run failed', operations: [] };
  const component = managerHarness(definition, { readRun: async () => historical });
  component.state.report = execution;
  component.state.runs = [{ Id: 1, Title: 'historical', Status: 'Failed' }];
  await buttonByLabel(component.renderRuns(), uiStrings.RunViewReport).props.onClick();
  assert.strictEqual(component.state.report, execution);
  assert.strictEqual(component.state.historyReport, historical);
});

function controlByLabel(element, label) {
  if (!element || typeof element !== 'object') { return undefined; }
  const children = require('react').Children.toArray(element.props && element.props.children);
  if (element.type === 'label' && children.some(child => child === label)) {
    return children.filter(child => child && ['input', 'select', 'textarea'].includes(child.type))[0];
  }
  for (const child of children) {
    const found = controlByLabel(child, label);
    if (found) { return found; }
  }
  return undefined;
}
test('report entry preserves selection, offers a return action and solution loading exits reports without refresh', async () => {
  const definition = solution(); const saved = savedDefinition(definition);
  const component = managerHarness(e.clone(definition));
  component.state.stored = saved; component.state.selectedRowId = saved.rowId;
  buttonByLabel(component.render(), uiStrings.InventoryReports).props.onClick();
  assert.strictEqual(component.state.inventoryAll, true);
  const panel = component.renderInventory(true);
  assert.strictEqual(panel.props.selectedSolutionId, definition.id);
  assert.strictEqual(panel.props.initialScope, 'all');
  buttonByLabel(component.render(), uiStrings.InventoryReturnToSolution).props.onClick();
  assert.strictEqual(component.state.inventoryAll, false);
  component.state.inventoryAll = true;
  await component.setStored(saved, '');
  assert.strictEqual(component.state.inventoryAll, false);
  const html = htmlOf(component.render());
  assert(html.indexOf('aria-label="' + uiStrings.InventoryReports) < html.indexOf('aria-label="' + uiStrings.ImportPackage));
  assert(html.includes('aria-label="' + uiStrings.SolutionHelp)); assert(html.includes('sim-command-context'));
});
function editResource(component, label, value) {
  controlByLabel(component.renderResources(), label).props.onChange({ currentTarget: { value } });
}
function toggleResourceSettings(component) {
  const summary = require('react').Children.toArray(component.renderResourceSettings(component.resource()).props.children)[0];
  assert.strictEqual(summary.type, 'summary');
  let prevented = false;
  summary.props.onClick({ preventDefault: () => { prevented = true; } });
  assert.strictEqual(prevented, true);
}
test('resource settings start collapsed and do not contain the column or view designers', () => {
  const component = removalHarness();
  const settings = component.renderResourceSettings(component.resource());
  assert.strictEqual(settings.type, 'details');
  assert.strictEqual(settings.key, 'resource-settings-requests');
  assert.notStrictEqual(settings.key, component.renderBuiltInColumns(component.resource()).key);
  assert.strictEqual(settings.props.open, false);
  const html = require('react-dom/server').renderToStaticMarkup(settings);
  assert(html.includes(uiStrings.ResourceSettings));
  assert(!html.includes(' open='));
  for (const label of [uiStrings.ResourceName, uiStrings.ResourceUrl, uiStrings.Kind, uiStrings.Description, uiStrings.Versioning]) {
    assert(controlByLabel(settings, label), label);
  }
  assert(!html.includes(uiStrings.BuiltInColumns));
  assert(!html.includes(uiStrings.SolutionColumns));
  assert(!html.includes(uiStrings.AddView));
  assert(buttonByLabel(component.renderResources(), uiStrings.AddField));
  assert(buttonByLabel(component.renderResources(), uiStrings.AddView));
});
test('adding a resource opens its settings, keeps them open while editing, and saving collapses them', async () => {
  const component = managerHarness(solution(), { save: async design => savedDefinition(design) });
  buttonByLabel(component.renderResources(), uiStrings.AddResource).props.onClick();
  const id = component.state.resourceId;
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, true);
  editResource(component, uiStrings.ResourceName, 'Hiring Cycles');
  assert.strictEqual(component.resource().url, 'Lists/WFMHiringCycles');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, true);
  e.validateSolution(component.state.design);
  await component.save();
  assert.strictEqual(component.state.resourceId, id);
  assert.strictEqual(component.resource().name, 'Hiring Cycles');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, false);
  assert.strictEqual(component.dirty(), false);
  assert.strictEqual(component.state.stored.definition.expandedResourceSettingsId, undefined);
});
test('resource settings can reopen and collapse without changing the draft, plan, or export review', async () => {
  const component = removalHarness();
  const before = JSON.stringify(component.state.design);
  const plan = {}; component.state.plan = plan; component.state.exportReviewed = true;
  toggleResourceSettings(component);
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, true);
  await component.selectTab('pages');
  await component.selectTab('resources');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, true);
  toggleResourceSettings(component);
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, false);
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.plan, plan);
  assert.strictEqual(component.state.exportReviewed, true);
  assert.strictEqual(component.dirty(), false);
});
test('selecting another resource collapses settings while preserving unsaved edits', async () => {
  const component = removalHarness();
  toggleResourceSettings(component);
  editResource(component, uiStrings.Description, 'Updated description');
  await component.selectResource('documents');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, false);
  assert.strictEqual(component.resource().kind, 'library');
  toggleResourceSettings(component);
  await component.selectResource('requests');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, false);
  assert.strictEqual(component.resource().description, 'Updated description');
  toggleResourceSettings(component);
  await component.setStored(savedDefinition(component.state.design), uiStrings.Saved);
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, false);
});
test('schema copy capture opens destination review without adding the original native resource', async () => {
  const resource = e.blankResource();
  resource.name = 'Captured'; resource.url = 'Lists/WFMCaptured';
  const component = managerHarness(solution(), { captureResource: async () => ({ resource, warnings: ['Omitted unsupported settings'] }) });
  component.state.resourceId = 'requests'; component.state.captureId = listId;
  toggleResourceSettings(component);
  buttonByLabel(component.renderResources(), uiStrings.CaptureResource).props.onClick();
  assert.strictEqual(component.state.copyStructureOpen, true);
  const dialog = component.renderUtilityDialog();
  assert.strictEqual(dialog.props.title, uiStrings.CaptureResource);
  await buttonByLabel(dialog, uiStrings.CaptureResource).props.onClick();
  assert.strictEqual(component.state.error, '');
  assert.strictEqual(component.state.resourceId, 'requests');
  assert.strictEqual(component.state.design.resources.length, 1);
  assert.deepStrictEqual(component.state.resourceTransfer.source, resource);
  assert.strictEqual(component.state.resourceTransfer.conflict, false);
  assert.strictEqual(component.state.copyStructureOpen, false);
  assert.deepStrictEqual(component.state.captureWarnings, ['Omitted unsupported settings']);
  component.commitResourceTransfer('copy', 'Captured Copy', 'Lists/WFMCapturedCopy');
  assert.strictEqual(component.state.design.resources.length, 2);
  assert.strictEqual(component.state.captureWarnings.length, 0, 'Capture warnings cannot leak into a later import review.');
});

test('resource Advanced exposes all structures without solution content or deployment state and leaves the draft unchanged', () => {
  const design = solution();
  const library = e.blankResource(); library.name = 'Documents'; library.kind = 'library'; library.url = 'DocumentsSchema';
  const choice = field(); choice.enforceUniqueValues = true; choice.choices = ['Open', 'Closed']; choice.defaultValue = 'Open';
  const lookup = field(); lookup.id = 'lookup'; lookup.type = 'Lookup'; lookup.lookupResourceId = 'requests'; lookup.lookupField = 'Title';
  design.resources[0].fields = [choice]; library.fields = [lookup]; design.resources.push(library);
  design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request Name' }];
  design.dataSets = [{ rows: [{ Title: 'Excluded fixture record' }] }];
  design.pages = [{ canvas: 'Excluded fixture page' }]; design.security = { fixture: 'Excluded fixture security' };
  design.resources[0].unexpectedState = 'Excluded fixture state';
  const before = JSON.stringify(design);
  const component = managerHarness(design);
  buttonByLabel(resourceToolbar(component), uiStrings.Advanced).props.onClick();
  const dialog = component.renderUtilityDialog();
  const input = controlByLabel(dialog, uiStrings.ResourceSchemaJson);
  assert.strictEqual(input.props.readOnly, true);
  const json = JSON.parse(input.props.value);
  assert.deepStrictEqual(Object.keys(json).sort(), ['formatVersion', 'resources']);
  assert.strictEqual(json.resources.length, 2);
  assert.strictEqual(json.resources[0].title, e.resourceTitle(design, design.resources[0]));
  assert.strictEqual(json.resources[0].fields[0].defaultValue, 'Open');
  assert.strictEqual(json.resources[0].fields[0].enforceUniqueValues, true);
  assert.strictEqual(json.resources[1].fields[0].lookupResourceId, 'requests');
  assert.strictEqual(json.resources[0].builtInOverrides[0].title, 'Request Name');
  assert(!input.props.value.includes('Excluded fixture'));
  let selected = false; input.ref({ select: () => { selected = true; } });
  buttonByLabel(dialog, uiStrings.ResourceSchemaSelect).props.onClick();
  assert(selected);
  assert.strictEqual(JSON.stringify(design), before);
  dialog.props.onClose();
  assert.strictEqual(component.state.resourceSchemaOpen, false);
});
test('expanding settings preserves bound identities and busy and execution-lock editing guards', () => {
  for (const state of ['bound', 'busy', 'locked']) {
    const component = removalHarness();
    component.state.stored.bindings = [binding()];
    if (state === 'busy') { component.state.busy = true; }
    if (state === 'locked') { component.state.stored.runId = 'other-run'; }
    const before = JSON.stringify(component.state.design);
    toggleResourceSettings(component);
    const settings = component.renderResourceSettings(component.resource());
    assert.strictEqual(settings.props.open, true);
    assert.strictEqual(controlByLabel(settings, uiStrings.ResourceUrl).props.disabled, true);
    assert.strictEqual(controlByLabel(settings, uiStrings.Kind).props.disabled, true);
    assert.strictEqual(controlByLabel(settings, uiStrings.Description).props.disabled, state !== 'bound');
    assert.strictEqual(JSON.stringify(component.state.design), before);
  }
});
test('failed saves retain the expanded settings and report the failure', async () => {
  const component = managerHarness(solution(), { save: async () => { throw new Error('Save unavailable'); } });
  component.state.resourceId = 'requests';
  toggleResourceSettings(component);
  editResource(component, uiStrings.Description, 'Unsaved description');
  await buttonByLabel(component.renderToolbar(), uiStrings.Save).props.onClick();
  assert.strictEqual(component.state.error, 'Save unavailable');
  assert.strictEqual(component.renderResourceSettings(component.resource()).props.open, true);
  assert.strictEqual(component.resource().description, 'Unsaved description');
});
test('suggested resource URLs follow prefix, suffix and kind while removing whitespace only', () => {
  const design = solution();
  const resource = design.resources[0];
  resource.name = ' Hiring \tCycles\u00a0';
  assert.strictEqual(e.suggestedResourceUrl(design, resource), 'Lists/WFMHiringCycles');
  design.naming = 'suffix';
  assert.strictEqual(e.suggestedResourceUrl(design, resource), 'Lists/HiringCyclesWFM');
  resource.kind = 'library';
  assert.strictEqual(e.suggestedResourceUrl(design, resource), 'HiringCyclesWFM');
  design.naming = 'prefix';
  assert.strictEqual(e.suggestedResourceUrl(design, resource), 'WFMHiringCycles');
  assert.strictEqual(resource.name, ' Hiring \tCycles\u00a0');
});
test('suggested URL validation still rejects unsupported characters, collisions and overlong names', () => {
  const design = solution();
  const resource = design.resources[0];
  resource.name = 'Hiring / Cycles';
  resource.url = e.suggestedResourceUrl(design, resource);
  assert.throws(() => e.validateSolution(design), /Resource URL/);
  resource.name = 'A'.repeat(100);
  resource.url = e.suggestedResourceUrl(design, resource);
  assert(resource.url.length > 100);
  assert.throws(() => e.validateSolution(design), /Resource URL/);
  resource.name = 'Hiring Cycles';
  resource.url = e.suggestedResourceUrl(design, resource);
  const second = e.clone(resource); second.id = 'second'; second.name = 'HiringCycles';
  design.resources.push(second);
  assert.throws(() => e.validateSolution(design), /Resource URLs contains duplicate/);
});
test('add resource uses the same URL suggestion for suffix solutions', () => {
  const design = solution(); design.naming = 'suffix';
  const component = managerHarness(design);
  buttonByLabel(component.renderResources(), uiStrings.AddResource).props.onClick();
  const resource = component.resource();
  assert.strictEqual(resource.name, 'Requests');
  assert.strictEqual(resource.url, 'Lists/RequestsWFM');
});
test('resource name and kind controls update an unprovisioned generated URL', () => {
  const design = solution();
  const component = managerHarness(design);
  component.state.resourceId = design.resources[0].id;
  component.state.plan = {};
  component.state.acknowledged = true;
  component.state.exportReviewed = true;
  editResource(component, uiStrings.ResourceName, 'Hiring Cycles');
  assert.strictEqual(component.resource().name, 'Hiring Cycles');
  assert.strictEqual(component.resource().url, 'Lists/WFMHiringCycles');
  assert.strictEqual(design.resources[0].url, 'Lists/WFMRequests');
  assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.state.acknowledged, false);
  assert.strictEqual(component.state.exportReviewed, false);
  editResource(component, uiStrings.Kind, 'library');
  assert.strictEqual(component.resource().url, 'WFMHiringCycles');
  editResource(component, uiStrings.Kind, 'list');
  assert.strictEqual(component.resource().url, 'Lists/WFMHiringCycles');
});
test('solution abbreviation and naming controls update only generated unprovisioned URLs', () => {
  const design = solution();
  const custom = e.blankResource(); custom.id = 'custom'; custom.url = 'Lists/CustomPath';
  design.resources.push(custom);
  const component = managerHarness(design);
  controlByLabel(component.renderSolution(), uiStrings.Abbreviation).props.onChange({ currentTarget: { value: 'CSH' } });
  assert.strictEqual(component.state.design.resources[0].url, 'Lists/CSHRequests');
  controlByLabel(component.renderSolution(), uiStrings.Naming).props.onChange({ currentTarget: { value: 'suffix' } });
  assert.strictEqual(component.state.design.resources[0].url, 'Lists/RequestsCSH');
  assert.strictEqual(component.state.design.resources[1].url, 'Lists/CustomPath');
});
test('custom URL edits survive later naming changes and can explicitly resume suggestions', () => {
  const design = solution();
  const component = managerHarness(design);
  component.state.resourceId = design.resources[0].id;
  editResource(component, uiStrings.ResourceUrl, 'Lists/CustomHiring');
  editResource(component, uiStrings.ResourceName, 'Hiring Decisions');
  editResource(component, uiStrings.Kind, 'library');
  component.change(next => { next.abbreviation = 'NEW'; next.naming = 'suffix'; });
  assert.strictEqual(component.resource().url, 'Lists/CustomHiring');
  buttonByLabel(component.renderResources(), uiStrings.UseSuggestedUrl).props.onClick();
  assert.strictEqual(component.resource().url, 'HiringDecisionsNEW');
  editResource(component, uiStrings.ResourceName, 'Hiring Cycles');
  assert.strictEqual(component.resource().url, 'HiringCyclesNEW');
});
test('saving and reloading an unprovisioned draft does not freeze its generated URL', async () => {
  const design = solution();
  const stored = savedDefinition(design);
  const component = managerHarness(undefined);
  await component.setStored(stored, '');
  component.state.resourceId = design.resources[0].id;
  editResource(component, uiStrings.ResourceName, 'Hiring Cycles');
  assert.strictEqual(component.resource().url, 'Lists/WFMHiringCycles');
  assert.strictEqual(stored.definition.resources[0].url, 'Lists/WFMRequests');
  assert.strictEqual(component.dirty(), true);
});
test('bound resource names and solution naming can change without rewriting immutable URLs', () => {
  const design = solution();
  const component = managerHarness(design);
  component.state.resourceId = design.resources[0].id;
  component.state.stored = savedDefinition(design);
  component.state.stored.bindings.push(binding());
  editResource(component, uiStrings.ResourceName, 'Hiring Cycles');
  component.change(next => { next.abbreviation = 'CSH'; next.naming = 'suffix'; });
  assert.strictEqual(component.resource().url, 'Lists/WFMRequests');
  const view = component.renderResources();
  assert.strictEqual(controlByLabel(view, uiStrings.ResourceUrl).props.disabled, true);
  assert.strictEqual(controlByLabel(view, uiStrings.Kind).props.disabled, true);
  assert.strictEqual(controlByLabel(view, uiStrings.ResourceName).props.disabled, false);
  assert.strictEqual(buttonByLabel(view, uiStrings.UseSuggestedUrl), undefined);
});
test('stale Requests placeholder URLs are repaired explicitly without guessing away custom paths', () => {
  const design = solution(); design.abbreviation = 'CSH';
  const resource = design.resources[0]; resource.name = 'Hiring Cycles'; resource.url = 'Lists/CSHRequests';
  const component = managerHarness(design);
  component.state.resourceId = resource.id;
  assert.strictEqual(component.resource().url, 'Lists/CSHRequests');
  buttonByLabel(component.renderResources(), uiStrings.UseSuggestedUrl).props.onClick();
  assert.strictEqual(component.resource().url, 'Lists/CSHHiringCycles');
  editResource(component, uiStrings.ResourceName, 'New Hiring Cycles');
  assert.strictEqual(component.resource().url, 'Lists/CSHNewHiringCycles');
});

function removalHarness() {
  const design = solution();
  design.resources[0].fields = [field('Status'), field('DueDate')];
  design.resources[0].views = [
    { id: 'current', title: 'Current work', fields: ['ID', 'Title'], rowLimit: 100, query: '' },
    { id: 'all', title: 'All work', fields: ['ID', 'Title'], rowLimit: 100, query: '' }
  ];
  const documents = e.blankResource();
  documents.id = 'documents'; documents.kind = 'library'; documents.name = 'Documents'; documents.url = 'WFMDocuments';
  design.resources.push(documents);
  const unexpected = () => { throw new Error('Inline removal must not call SharePoint'); };
  const component = managerHarness(design, { save: unexpected, publish: unexpected, compare: unexpected, apply: unexpected });
  component.state.stored = savedDefinition(design);
  component.state.resourceId = 'requests'; component.state.fieldId = 'status'; component.state.viewId = 'current';
  return component;
}
function itemRows(element) {
  if (!element || typeof element !== 'object') { return []; }
  const rows = element.type === 'li' && element.props.className === 'sim-item-row' ? [element] : [];
  for (const child of require('react').Children.toArray(element.props && element.props.children)) {
    rows.push(...itemRows(child));
  }
  return rows;
}
test('every resource, column and view has its own adjacent removal control, not an editor delete button', () => {
  const component = removalHarness();
  const panel = component.renderResources();
  const rows = itemRows(panel);
  assert.strictEqual(rows.length, 6);
  rows.forEach(row => {
    const buttons = require('react').Children.toArray(row.props.children);
    assert.strictEqual(buttons.length, 2);
    assert.strictEqual(buttons[0].type, 'button');
    assert.strictEqual(buttons[1].type, 'button');
    assert(buttons[1].props.className.includes('sim-remove'));
    assert(buttons[1].props['aria-label'].includes(': '));
  });
  for (const generic of [uiStrings.RemoveResource, uiStrings.RemoveField, uiStrings.RemoveView]) {
    assert.strictEqual(buttonByLabel(panel, generic), undefined);
  }
});
test('removing an unselected resource preserves the selected editor and changes only the draft', () => {
  const component = removalHarness();
  const saved = JSON.stringify(component.state.stored);
  component.state.plan = {}; component.state.acknowledged = true; component.state.exportReviewed = true;
  buttonByLabel(component.renderResources(), uiStrings.RemoveResource + ': WFM Documents').props.onClick();
  assert.strictEqual(component.state.design.resources.map(value => value.id).join(), 'requests');
  assert.strictEqual(component.state.resourceId, 'requests');
  assert.strictEqual(component.state.fieldId, 'status');
  assert.strictEqual(component.state.viewId, 'current');
  assert.strictEqual(JSON.stringify(component.state.stored), saved);
  assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.state.acknowledged, false);
  assert.strictEqual(component.state.exportReviewed, false);
  assert.strictEqual(component.state.cleanup, false);
  assert.strictEqual(component.dirty(), true);
});
test('removing the selected resource clears its resource, column and view editors', () => {
  const component = removalHarness();
  buttonByLabel(component.renderResources(), uiStrings.RemoveResource + ': WFM Requests').props.onClick();
  assert.strictEqual(component.state.design.resources.map(value => value.id).join(), 'documents');
  assert.strictEqual(component.state.resourceId, '');
  assert.strictEqual(component.state.fieldId, '');
  assert.strictEqual(component.state.viewId, '');
  assert.strictEqual(component.resource(), undefined);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderResources());
  assert(html.includes(uiStrings.SelectResource));
});
test('inline column removal targets the clicked column and clears selection only when needed', () => {
  const component = removalHarness();
  buttonByLabel(component.renderResources(), uiStrings.RemoveField + ': DueDate (DueDate)').props.onClick();
  assert.strictEqual(component.resource().fields.map(value => value.id).join(), 'status');
  assert.strictEqual(component.state.fieldId, 'status');
  assert.strictEqual(component.state.resourceId, 'requests');
  buttonByLabel(component.renderResources(), uiStrings.RemoveField + ': Status (Status)').props.onClick();
  assert.strictEqual(component.resource().fields.length, 0);
  assert.strictEqual(component.state.fieldId, '');
  assert.strictEqual(component.state.viewId, 'current');
  assert.strictEqual(component.state.stored.definition.resources[0].fields.length, 2);
});
test('inline view removal targets the clicked view and preserves unrelated selections', () => {
  const component = removalHarness();
  buttonByLabel(component.renderResources(), uiStrings.RemoveView + ': All work').props.onClick();
  assert.strictEqual(component.resource().views.map(value => value.id).join(), 'current');
  assert.strictEqual(component.state.viewId, 'current');
  buttonByLabel(component.renderResources(), uiStrings.RemoveView + ': Current work').props.onClick();
  assert.strictEqual(component.resource().views.length, 0);
  assert.strictEqual(component.state.viewId, '');
  assert.strictEqual(component.state.fieldId, 'status');
  assert.strictEqual(component.state.resourceId, 'requests');
  assert.strictEqual(component.state.stored.definition.resources[0].views.length, 2);
});
test('compact remove controls retain accessible names and X icons in every button-display mode', () => {
  const component = removalHarness();
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const button = buttonByLabel(component.renderResources(), uiStrings.RemoveResource + ': WFM Requests');
    assert.strictEqual(button.props.type, 'button');
    assert.strictEqual(button.props.title, button.props['aria-label']);
    assert(button.props.className.includes('gc-compact-icon-button'));
    assert(button.props.className.includes('gc-command-button-icon-only'));
    assert(buttonByLabel(component.pickerInput('List', '', 'capture'), uiStrings.ResourcePickerBrowse).props.className.includes('gc-command-button-icon-only'));
    const html = require('react-dom/server').renderToStaticMarkup(button);
    assert(html.includes('ms-Icon--Cancel'));
    assert(html.includes('gc-visually-hidden'));
    assert(html.includes('aria-hidden="true"'));
  }
});
test('busy and execution-locked solutions disable all inline removals', () => {
  const component = removalHarness();
  const controls = () => itemRows(component.renderResources()).map(row => require('react').Children.toArray(row.props.children)[1]);
  assert(controls().every(button => !button.props.disabled));
  component.state.busy = true;
  assert(controls().every(button => button.props.disabled));
  component.state.busy = false; component.state.stored.runId = 'running';
  assert(controls().every(button => button.props.disabled));
  assert.strictEqual(buttonByLabel(component.renderResources(), 'WFM Requests').props.disabled, false);
});

test('compare, run history and publish reuse legacy host icon names', () => {
  const component = managerHarness(solution());
  component.props.buttonDisplayMode = 'iconText';
  const icons = component.tabs().reduce((result, tab) => { result[tab.key] = tab.icon; return result; }, {});
  assert.strictEqual(icons.plan, 'CheckMark');
  assert.strictEqual(icons.runs, 'History');
  const publish = buttonByLabel(component.renderToolbar(), uiStrings.Publish);
  const html = require('react-dom/server').renderToStaticMarkup(publish);
  assert(html.includes('ms-Icon--Upload'));
  const tabs = require('react-dom/server').renderToStaticMarkup(component.renderTabs());
  for (const unsupported of ['ms-Icon--Compare', 'ms-Icon--TaskList', 'ms-Icon--PublishContent']) {
    assert(!html.includes(unsupported));
    assert(!tabs.includes(unsupported));
  }
});
test('comparison and run-row actions use consistent icons without changing button-display modes', () => {
  const component = managerHarness(solution());
  component.state.history = [{ id: 1, label: '1.0', author: 'Editor', created: '' }];
  component.state.runs = [{ Id: 1, Title: 'run', Status: 'Succeeded' }];
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    for (const item of [
      { button: buttonByLabel(component.renderCompare(), uiStrings.Compare), icon: 'CheckMark' },
      { button: buttonByLabel(component.renderHistory(), uiStrings.PreviewVersion), icon: 'CheckMark' },
      { button: buttonByLabel(component.renderRuns(), uiStrings.RunViewReport), icon: 'History' }
    ]) {
      const html = require('react-dom/server').renderToStaticMarkup(item.button);
      assert.strictEqual(html.includes('ms-Icon--' + item.icon), mode !== 'text');
      assert.strictEqual(html.includes('gc-visually-hidden'), mode === 'icon');
      assert.strictEqual(item.button.props.title, item.button.props['aria-label']);
    }
  }
});

function builtInTitle(overrides = {}) {
  return { ...liveField(field('Title')), id: e.titleFieldId, description: '', protected: true, metadataWritable: true, ...overrides };
}
function restTitle(overrides = {}) {
  return { Id: e.titleFieldId, InternalName: 'Title', Title: 'Title', Description: '', TypeAsString: 'Text',
    Required: false, Indexed: false, ReadOnlyField: false, Hidden: false, FromBaseType: true, SchemaXml: '', ...overrides };
}
test('legacy designs roundtrip unchanged and do not manage omitted column metadata', () => {
  const design = solution(); const f = field();
  delete design.resources[0].builtInOverrides; delete f.description;
  design.resources[0].fields.push(f);
  const json = JSON.stringify(design);
  assert.strictEqual(JSON.stringify(e.parseSolution(json)), json);
  const actual = live(); actual.fields = [builtInTitle({ title: 'Existing label', description: 'Existing help' }), liveField(f)];
  actual.fields[1].description = 'Keep this description';
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  assert.strictEqual(e.makePlan(design, target, [actual], [b], true).operations.length, 0);
});
test('built-in overrides accept only explicit Title display-name and description properties', () => {
  const invalid = [null, {}, [{ internalName: 'ID', title: 'Record' }], [{ internalName: 'title', title: 'Record' }],
    [{ internalName: 'Title' }], [{ internalName: 'Title', title: '' }], [{ internalName: 'Title', title: null }],
    [{ internalName: 'Title', description: null }], [{ internalName: 'Title', title: 'x'.repeat(101) }],
    [{ internalName: 'Title', description: 'x'.repeat(1001) }], [{ internalName: 'Title', description: '\u0000' }],
    [{ internalName: 'Title', title: 'Record', required: true }],
    [{ internalName: 'Title', title: 'One' }, { internalName: 'Title', title: 'Two' }]];
  for (const overrides of invalid) {
    const design = solution(); design.resources[0].builtInOverrides = overrides;
    assert.throws(() => e.validateSolution(design));
  }
  for (const override of [{ internalName: 'Title', title: 'Request' }, { internalName: 'Title', description: '' }]) {
    const design = solution(); design.resources[0].builtInOverrides = [override];
    e.validateSolution(design);
  }
  const design = solution(); design.resources[0].fields.push(field('Title'));
  assert.throws(() => e.validateSolution(design), /Built-in/);
});
test('new resources configure built-in metadata after list creation without creating a Title column', () => {
  const design = solution();
  design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request name', description: 'Short name' }];
  design.resources[0].fields.push(field());
  const plan = e.makePlan(design, target, [], [], false);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.operations.map(op => op.action).join(), 'createResource,updateResource,updateBuiltInField,createField');
  assert.strictEqual(plan.operations.filter(op => op.objectId === 'Title').length, 1);
  assert(plan.operations[2].label.includes('Request name'));
});
test('built-in metadata previews exact differences and is idempotent on populated lists', () => {
  const design = solution(); const actual = live(); actual.itemCount = 100;
  actual.fields = [builtInTitle({ description: 'Old help' })];
  design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request name', description: '' }];
  let plan = e.makePlan(design, target, [actual], [binding()], false);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.operations.length, 1);
  assert(plan.operations[0].label.includes('"Title" -> "Request name"'));
  assert(plan.operations[0].label.includes('"Old help" -> ""'));
  actual.fields[0].title = 'Request name'; actual.fields[0].description = '';
  plan = e.makePlan(design, target, [actual], [binding()], true);
  assert.strictEqual(plan.operations.length, 0);
  assert.strictEqual(plan.blockers.length, 0);
});
test('partial overrides leave other metadata alone and removing overrides never deletes or resets Title', () => {
  const design = solution(); const actual = live();
  actual.fields = [builtInTitle({ description: 'Keep help' })];
  design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Title' }];
  assert.strictEqual(e.makePlan(design, target, [actual], [binding()], true).operations.length, 0);
  design.resources[0].builtInOverrides = [];
  actual.fields[0].title = 'Existing label';
  const b = binding(); b.fields.legacyTitle = { id: e.titleFieldId, name: 'Title' };
  const plan = e.makePlan(design, target, [actual], [b], true);
  assert.strictEqual(plan.operations.length, 0);
  assert(plan.warnings.some(warning => /Retained column/.test(warning)));
});
test('missing, replaced, hidden and read-only Title fields block built-in metadata updates', () => {
  const design = solution(); design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request' }];
  for (const fields of [[], [builtInTitle({ id: fieldId })], [builtInTitle({ type: 'Note' })],
    [builtInTitle({ metadataWritable: false })], [builtInTitle({ metadataWritable: undefined })]]) {
    const actual = live(); actual.fields = fields;
    const plan = e.makePlan(design, target, [actual], [binding()], false);
    assert(plan.issues.some(issue => issue.kind === 'builtIn' && issue.code === 'protected'));
    assert.strictEqual(plan.operations.length, 0);
  }
});
test('custom descriptions are validated, XML escaped, explicitly cleared and ignored when omitted', () => {
  const design = solution(); const f = field(); design.resources[0].fields.push(f);
  f.description = 'A "name" & <help>';
  assert(e.fieldXml(f).includes('Description="A &quot;name&quot; &amp; &lt;help&gt;"'));
  f.description = '\u0000'; assert.throws(() => e.validateSolution(design), /description/);
  f.description = 'x'.repeat(1001); assert.throws(() => e.validateSolution(design), /description/);
  f.description = '';
  const actual = live(); actual.fields = [{ ...liveField(f), description: 'Old help' }];
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  assert.strictEqual(e.makePlan(design, target, [actual], [b], false).operations[0].action, 'updateField');
  delete f.description;
  assert.strictEqual(e.makePlan(design, target, [actual], [b], false).operations.length, 0);
  assert(!e.fieldXml(f).includes('Description='));
});
test('inventory and designer metadata reads preserve actual labels, descriptions and canonical Title protection', async () => {
  const s = store();
  s.lists = async () => [{ Id: listId, Title: 'Requests', BaseTemplate: 100, RootFolder: { ServerRelativeUrl: '/sites/test/Lists/WFMRequests' } }];
  s.collection = async path => path.endsWith('/fields') ? [restTitle({ Title: 'Request name', Description: 'Live help', FromBaseType: false })] : [];
  const inventory = await s.inventory();
  const columns = await s.readBuiltInColumns(binding());
  for (const actual of [inventory[0].fields[0], columns[0]]) {
    assert.strictEqual(actual.title, 'Request name');
    assert.strictEqual(actual.description, 'Live help');
    assert.strictEqual(actual.protected, true);
    assert.strictEqual(e.supportsTitleMetadata(actual), true);
  }
});
test('only configured, marked storage with the expected template excludes counts from infrastructure review shapes', async () => {
  const s = store();
  const cases = [
    ['SIMSolutions', 100, '[SPS-SIM:1:SIM]', true],
    ['SIMRuns', 100, '[SPS-SIM:1:SIM]', true],
    ['SIMDefinitions', 101, '[SPS-SIM:1:SIM]', true],
    ['SIMDocuments', 101, '[SPS-SIM:1:SIM]', true],
    ['SIMRuns', 100, 'Unrelated storage', false],
    ['SIMRuns', 100, '[SPS-SIM:1:Other]', false],
    ['SIMRuns', 101, '[SPS-SIM:1:SIM]', false],
    ['BusinessRecords', 100, '[SPS-SIM:1:SIM]', false],
    ['CustomRecords', 0, '[SPS-SIM:1:SIM]', false],
    ['OtherRuns', 100, '[SPS-SIM:1:Other]', false]
  ];
  s.lists = async () => cases.map(([title, template, description], index) => ({
    Id: 'aaaaaaaa-1111-2222-3333-' + String(index + 1).padStart(12, '0'),
    Title: title, BaseTemplate: template, Description: description, ItemCount: 7,
    RootFolder: { ServerRelativeUrl: '/sites/test/' + title }
  }));
  s.collection = async () => [];
  const inventory = await s.inventory();
  const shapes = e.inventoryReviewShape(inventory);
  cases.forEach(([title, template, description, expected], index) => {
    assert.strictEqual(inventory[index].managerStorage === true, expected);
    assert.strictEqual(inventory[index].itemCount, 7);
    assert.strictEqual(shapes[index].itemCount, expected ? undefined : 7);
  });
  const before = e.clone(inventory);
  const after = e.clone(inventory); after[1].itemCount++;
  assert.deepStrictEqual(e.inventoryReviewShape(before), e.inventoryReviewShape(after));
  after[4].itemCount++;
  assert.notDeepStrictEqual(e.inventoryReviewShape(before), e.inventoryReviewShape(after));
  after[4].itemCount--;
  after[1].versioning = true;
  assert.notDeepStrictEqual(e.inventoryReviewShape(before), e.inventoryReviewShape(after));
});
test('Title defaults are read from the target site without writes or hard-coded localized labels', async () => {
  const s = store(); const calls = [];
  s.request = async (path, method) => {
    calls.push({ path, method });
    return restTitle({ Title: 'Site-specific label', Description: 'Site help' });
  };
  const defaults = await s.titleDefaults();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(defaults)), { internalName: 'Title', title: 'Site-specific label', description: 'Site help' });
  assert.strictEqual(calls.length, 1);
  assert(calls[0].path.includes("/web/availablefields(guid'" + e.titleFieldId));
  assert.strictEqual(calls[0].method, undefined);
  s.request = async () => restTitle({ Id: fieldId });
  await rejects(() => s.titleDefaults(), /does not expose supported/);
});
test('built-in execution writes only explicit list-scoped metadata after ownership and identity checks', async () => {
  const design = solution(); design.resources[0].builtInOverrides = [{ internalName: 'Title', description: '' }];
  const s = store(); const calls = [];
  s.assertClaim = async () => calls.push({ claim: true });
  s.request = async (path, method, body) => {
    calls.push({ path, method, body: body && JSON.parse(body) });
    return restTitle();
  };
  const op = { action: 'updateBuiltInField', resourceId: 'requests', objectId: 'Title' };
  await s.executeOperation(op, design, [binding()]);
  assert(calls[0].claim);
  assert.strictEqual(calls[1].method, undefined);
  assert(calls[2].path.includes("/web/lists(guid'" + listId + "')/fields(guid'" + e.titleFieldId + "')"));
  assert.strictEqual(calls[2].method, 'MERGE');
  assert.deepStrictEqual(calls[2].body, { __metadata: { type: 'SP.FieldText' }, Description: '' });
  for (const invalid of [restTitle({ Id: fieldId }), restTitle({ ReadOnlyField: true }), restTitle({ Hidden: true }), restTitle({ TypeAsString: 'Note' })]) {
    s.request = async (path, method) => { assert.notStrictEqual(method, 'MERGE'); return invalid; };
    await rejects(() => s.executeOperation(op, design, [binding()]), /identity\/type/);
  }
  s.assertClaim = async () => { throw new Error('Ownership missing'); };
  await rejects(() => s.executeOperation(op, design, [binding()]), /Ownership/);
});
test('custom column updates omit legacy descriptions but send explicit descriptions including empty strings', async () => {
  const design = solution(); const f = field(); design.resources[0].fields.push(f);
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const s = store(); s.assertClaim = async () => {};
  let body;
  s.request = async (path, method, json) => {
    if (!method) { return { Indexed: false, EnforceUniqueValues: false }; }
    body = JSON.parse(json);
  };
  for (const description of [undefined, '', 'Useful help']) {
    if (description === undefined) { delete f.description; } else { f.description = description; }
    await s.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: f.id }, design, [b]);
    assert.strictEqual(body.Description, description);
    assert.strictEqual(Object.prototype.hasOwnProperty.call(body, 'Description'), description !== undefined);
  }
});
test('capture includes allowed built-in metadata and custom descriptions without owning Title as a custom field', async () => {
  const s = store(); const actual = live();
  actual.fields = [builtInTitle({ title: 'Request name', description: 'Live help' }), { ...liveField(field()), description: 'Status help' }];
  s.inventory = async () => [actual];
  const result = await s.captureResource(solution(), listId, []);
  assert.strictEqual(result.resource.builtInOverrides[0].title, 'Request name');
  assert.strictEqual(result.resource.builtInOverrides[0].description, 'Live help');
  assert.strictEqual(result.resource.fields.length, 1);
  assert.strictEqual(result.resource.fields[0].description, 'Status help');
  const roundtrip = e.parseResource(JSON.stringify(result.resource));
  assert.strictEqual(JSON.stringify(roundtrip), JSON.stringify(result.resource));
  actual.fields[0].metadataWritable = false;
  const unsupported = await s.captureResource(solution(), listId, []);
  assert.strictEqual(unsupported.resource.builtInOverrides.length, 0);
  assert(unsupported.warnings.some(warning => /built-in Title/.test(warning)));
});
test('builtin metadata applies through the journal and post-apply verification detects ignored writes', async () => {
  for (const ignoreWrite of [false, true]) {
    const h = executionHarness();
    h.actual.description = '';
    h.actual.fields = [builtInTitle()];
    h.stored.definition.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request name', description: 'Help' }];
    const approved = e.makePlan(h.stored.definition, target, [h.actual], h.stored.bindings, false);
    h.s.compare = async () => approved;
    h.s.assertClaim = async () => {};
    h.s.executeOperation = SharePointStore.prototype.executeOperation;
    h.s.request = async (path, method, json) => {
      if (path.includes('/fields(')) {
        if (method === 'MERGE' && !ignoreWrite) {
          const body = JSON.parse(json); h.actual.fields[0].title = body.Title; h.actual.fields[0].description = body.Description;
        }
        return restTitle({ Title: h.actual.fields[0].title, Description: h.actual.fields[0].description });
      }
      return { Id: 1 };
    };
    if (ignoreWrite) {
      await rejects(() => h.s.apply(h.stored, approved, false, approved.solution.name, () => {}), /verification found differences/);
      assert(!h.events.some(event => event.startsWith('release:')));
    } else {
      const report = await h.s.apply(h.stored, approved, false, approved.solution.name, () => {});
      assert.strictEqual(report.status, 'Succeeded');
      assert.strictEqual(h.actual.fields[0].title, 'Request name');
    }
    assert.strictEqual(Object.keys(h.stored.bindings[0].fields).length, 0);
  }
});
test('built-in designer is a native initially collapsed disclosure for each selected resource', () => {
  const component = managerHarness(solution());
  component.state.resourceId = 'requests';
  const resource = component.resource();
  for (const customized of [false, true]) {
    resource.builtInOverrides = customized ? [{ internalName: 'Title', title: 'Request name' }] : [];
    const panel = component.renderBuiltInColumns(resource);
    assert.strictEqual(panel.type, 'details');
    assert.strictEqual(panel.key, resource.id);
    assert.strictEqual(panel.props.open, undefined);
    const summary = require('react').Children.toArray(panel.props.children)[0];
    assert.strictEqual(summary.type, 'summary');
    assert(require('react-dom/server').renderToStaticMarkup(summary).includes(uiStrings.BuiltInColumns));
    assert(!require('react-dom/server').renderToStaticMarkup(panel).includes(' open='));
  }
  const other = e.blankResource();
  assert.notStrictEqual(component.renderBuiltInColumns(other).key, component.renderBuiltInColumns(resource).key);
});
test('built-in designer shows protected rows without removal controls or automatic overrides', () => {
  const component = managerHarness(solution()); component.state.resourceId = 'requests';
  const before = JSON.stringify(component.state.design);
  const panel = component.renderBuiltInColumns(component.resource());
  const html = require('react-dom/server').renderToStaticMarkup(panel);
  assert(html.includes(uiStrings.BuiltInColumns));
  assert(html.includes(uiStrings.SystemProtected));
  assert(!html.includes('sim-remove'));
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(controlByLabel(panel, uiStrings.BuiltInDisplayName).props.disabled, true);
  component.resource().kind = 'library';
  assert(require('react-dom/server').renderToStaticMarkup(component.renderBuiltInColumns(component.resource())).includes('FileLeafRef'));
});
test('Title overrides and custom descriptions update only the draft and preserve stable identities', () => {
  const design = solution(); design.resources[0].fields.push(field());
  const component = managerHarness(design);
  component.state.resourceId = 'requests'; component.state.fieldId = 'status';
  component.state.stored = savedDefinition(design);
  const original = JSON.stringify(component.state.stored);
  component.state.plan = {}; component.state.acknowledged = true;
  component.changeTitleMetadata('title', 'Request name');
  component.changeTitleMetadata('description', 'Short help');
  assert.strictEqual(component.resource().builtInOverrides[0].internalName, 'Title');
  assert.strictEqual(component.resource().builtInOverrides[0].title, 'Request name');
  controlByLabel(component.renderColumns(component.resource()), uiStrings.ColumnDescription).props.onChange({ currentTarget: { value: 'Status help' } });
  assert.strictEqual(component.resource().fields[0].description, 'Status help');
  assert.strictEqual(component.resource().fields[0].internalName, 'Status');
  assert.strictEqual(JSON.stringify(component.state.stored), original);
  assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.state.acknowledged, false);
  component.changeTitleMetadata('title', undefined);
  assert.strictEqual(component.resource().builtInOverrides[0].description, 'Short help');
  component.changeTitleMetadata('description', undefined);
  assert.strictEqual(component.resource().builtInOverrides.length, 0);
});
test('selecting a bound resource reads actual metadata without mutating its saved design', async () => {
  const design = solution(); let reads = 0;
  const component = managerHarness(design, { readBuiltInColumns: async b => {
    reads++; assert.strictEqual(b.listId, listId);
    return [builtInTitle({ title: 'Actual name', description: 'Actual help' })];
  } });
  component.state.stored = savedDefinition(design); component.state.stored.bindings = [binding()];
  const before = JSON.stringify(design);
  await component.selectResource('requests');
  const panel = component.renderBuiltInColumns(component.resource());
  assert.strictEqual(reads, 1);
  assert.strictEqual(controlByLabel(panel, uiStrings.BuiltInDisplayName).props.value, 'Actual name');
  assert.strictEqual(controlByLabel(panel, uiStrings.BuiltInDescription).props.value, 'Actual help');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.dirty(), false);
});
test('metadata read failures remain visible and keep bound Title controls disabled for retry', async () => {
  const design = solution();
  const component = managerHarness(design, { readBuiltInColumns: async () => { throw new Error('Metadata read failed'); } });
  component.state.stored = savedDefinition(design); component.state.stored.bindings = [binding()];
  await component.selectResource('requests');
  assert.strictEqual(component.state.error, 'Metadata read failed');
  const panel = component.renderBuiltInColumns(component.resource());
  assert.strictEqual(controlByLabel(panel, uiStrings.ManageBuiltInTitle).props.disabled, true);
  assert.strictEqual(buttonByLabel(panel, uiStrings.RefreshBuiltIn).props.disabled, false);
  assert.strictEqual(component.dirty(), false);
});
test('explicit site-default reset is a draft-only override and a failed read preserves the previous design', async () => {
  const design = solution();
  const component = managerHarness(design, { titleDefaults: async () => ({ internalName: 'Title', title: 'Site label', description: 'Site help' }) });
  component.state.resourceId = 'requests';
  await component.useTitleDefaults('requests');
  assert.strictEqual(component.resource().builtInOverrides[0].title, 'Site label');
  assert.strictEqual(component.resource().builtInOverrides[0].description, 'Site help');
  const before = JSON.stringify(component.state.design);
  component.props.store.titleDefaults = async () => { throw new Error('Defaults unavailable'); };
  await component.useTitleDefaults('requests');
  assert.strictEqual(component.state.error, 'Defaults unavailable');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  component.state.busy = true;
  assert.strictEqual(buttonByLabel(component.renderBuiltInColumns(component.resource()), uiStrings.UseTitleDefaults).props.disabled, true);
});
test('history differences and restored resource drafts retain builtin overrides and column descriptions', async () => {
  const design = solution(); const original = e.clone(design);
  design.resources[0].builtInOverrides = [{ internalName: 'Title', title: 'Request name', description: 'Request help' }];
  const f = field(); f.description = 'Status help'; design.resources[0].fields.push(f);
  const diffs = differences(original, design);
  assert(diffs.some(diff => diff.path.includes('builtInOverrides')));
  const s = store(); let saved;
  s.save = async next => { saved = next; return { definition: next }; };
  await s.restoreResource({ definition: original }, design.resources[0]);
  assert.strictEqual(saved.resources[0].builtInOverrides[0].title, 'Request name');
  assert.strictEqual(saved.resources[0].fields[0].description, 'Status help');
});

function resourceToolbar(component) {
  const children = require('react').Children.toArray(component.renderResources().props.children);
  return children.filter(child => child.props && child.props.className === 'sim-toolbar sim-resource-command-bar')[0];
}
test('resource import and selected export are normal commands on the same toolbar', () => {
  const component = managerHarness(solution());
  component.state.resourceId = 'requests';
  const toolbar = resourceToolbar(component);
  const commands = require('react').Children.toArray(toolbar.props.children);
  assert.strictEqual(commands.filter(child => child.type === 'button').map(button => button.props['aria-label']).join('|'),
    [uiStrings.ResourceCaptureRegister, uiStrings.ResourceRecapture, uiStrings.CaptureResource, uiStrings.ResourceHistory,
      uiStrings.AddResource, uiStrings.ResourceDuplicateSelected, uiStrings.ImportResource, uiStrings.ExportResource, uiStrings.Advanced].join('|'));
  const input = commands.filter(child => child.type === 'input')[0];
  assert.strictEqual(input.props.type, 'file');
  assert.strictEqual(input.props.hidden, true);
  assert.strictEqual(input.props.accept, '.json,application/json');
  const html = require('react-dom/server').renderToStaticMarkup(component.renderResources());
  assert(!html.includes('sim-upload'));
  assert.strictEqual(html.split('aria-label="' + uiStrings.ExportResource + '"').length - 1, 1);
});
test('resource import command opens its native picker and selection invokes the existing automatic import', () => {
  const component = managerHarness(solution());
  let clicks = 0;
  const toolbar = resourceToolbar(component);
  const input = require('react').Children.toArray(toolbar.props.children).filter(child => child.type === 'input')[0];
  input.ref({ click: () => { clicks++; } });
  buttonByLabel(toolbar, uiStrings.ImportResource).props.onClick();
  assert.strictEqual(clicks, 1);
  let received;
  component.readUpload = (event, resourceOnly) => { received = { event, resourceOnly }; };
  const event = { currentTarget: { files: [{ name: 'resource.json' }] } };
  input.props.onChange(event);
  assert.strictEqual(received.event, event);
  assert.strictEqual(received.resourceOnly, true);
});
test('resource picker cancellation preserves the draft and clears its input for another selection', () => {
  const component = managerHarness(solution());
  const before = JSON.stringify(component.state.design);
  const input = { files: [], value: 'old selection' };
  component.readUpload({ currentTarget: input }, true);
  assert.strictEqual(input.value, '');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.error, '');
  assert.strictEqual(component.state.busy, false);
});
test('resource import respects busy and lock guards while selected export retains its review requirement', () => {
  const component = managerHarness(solution());
  component.state.exportReviewed = true;
  assert.strictEqual(buttonByLabel(resourceToolbar(component), uiStrings.ExportResource).props.disabled, true);
  component.state.resourceId = 'requests';
  component.state.exportReviewed = false;
  assert.strictEqual(buttonByLabel(resourceToolbar(component), uiStrings.ExportResource).props.disabled, true);
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(buttonByLabel(resourceToolbar(component), uiStrings.ExportResource).props.disabled, false);
  for (const locked of [false, true]) {
    component.state.busy = !locked;
    component.state.stored = { ...savedDefinition(component.state.design), runId: locked ? 'lock-token' : '' };
    const toolbar = resourceToolbar(component);
    assert.strictEqual(buttonByLabel(toolbar, uiStrings.ImportResource).props.disabled, true);
    const input = require('react').Children.toArray(toolbar.props.children).filter(child => child.type === 'input')[0];
    assert.strictEqual(input.props.disabled, true);
  }
});
test('resource import and export use the shared accessible button modes', () => {
  const component = managerHarness(solution());
  component.state.resourceId = 'requests';
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const toolbar = resourceToolbar(component);
    for (const item of [{ label: uiStrings.ImportResource, icon: 'Upload' }, { label: uiStrings.ExportResource, icon: 'Download' }]) {
      const button = buttonByLabel(toolbar, item.label);
      assert.strictEqual(button.props.title, item.label);
      const html = require('react-dom/server').renderToStaticMarkup(button);
      assert.strictEqual(html.includes('ms-Icon--' + item.icon), mode !== 'text');
      assert.strictEqual(html.includes('gc-visually-hidden'), mode === 'icon');
    }
  }
});

function newColumnHarness() {
  const component = managerHarness(solution());
  component.state.resourceId = 'requests';
  buttonByLabel(component.renderColumns(component.resource()), uiStrings.AddField).props.onClick();
  return component;
}
function editColumn(component, label, value) {
  controlByLabel(component.renderColumns(component.resource()), label).props.onChange({ currentTarget: { value } });
}
test('new column suggestions remove whitespace and normalize camelCase and acronyms', () => {
  for (const [label, expected] of [
    ['Cycle ID', 'cycleId'], ['Due Date', 'dueDate'], ['API URL', 'apiUrl'], ['CycleID', 'cycleId'],
    ['cycleId', 'cycleId'], ['XMLParser', 'xmlParser'], ['ID Number', 'idNumber'],
    ['  Hiring\tCycle\u00a0ID  ', 'hiringCycleId'],     ['Column 2 Value', 'column2Value'], ['', 'column']
  ]) {
    assert.strictEqual(e.suggestedFieldName(label), expected);
  }
  assert.strictEqual(e.blankField().internalName, 'newField');
});
test('new column display-name edits continuously update generated internal names without changing logical IDs', () => {
  const component = newColumnHarness(); const id = component.state.fieldId;
  for (const [label, expected] of [['C', 'c'], ['Cycle', 'cycle'], ['Cycle I', 'cycleI'], ['Cycle ID', 'cycleId'], ['Cycle Name', 'cycleName']]) {
    editColumn(component, uiStrings.DisplayName, label);
    assert.strictEqual(component.resource().fields[0].internalName, expected);
    assert.strictEqual(component.resource().fields[0].id, id);
    assert.strictEqual(controlByLabel(component.renderColumns(component.resource()), uiStrings.InternalName).props.value, expected);
  }
  assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.dirty(), true);
});
test('custom column internal names survive later display-name edits and can explicitly resume suggestions', () => {
  const component = newColumnHarness();
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  editColumn(component, uiStrings.InternalName, 'customCycleCode');
  editColumn(component, uiStrings.DisplayName, 'Hiring Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'customCycleCode');
  buttonByLabel(component.renderColumns(component.resource()), uiStrings.UseSuggestedInternalName).props.onClick();
  assert.strictEqual(component.resource().fields[0].internalName, 'hiringCycleId');
  editColumn(component, uiStrings.DisplayName, 'New Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'newCycleId');
});
test('legacy initial defaults follow the first rename while stale NewField placeholders are repaired explicitly', () => {
  const component = newColumnHarness();
  component.resource().fields[0].internalName = 'NewField';
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'cycleId');
  component.resource().fields[0].internalName = 'NewField';
  editColumn(component, uiStrings.DisplayName, 'Hiring Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'NewField');
  buttonByLabel(component.renderColumns(component.resource()), uiStrings.UseSuggestedInternalName).props.onClick();
  assert.strictEqual(component.resource().fields[0].internalName, 'hiringCycleId');
});
test('saving and reloading an unprovisioned draft keeps generated names following their display names', async () => {
  const component = newColumnHarness();
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  const saved = savedDefinition(component.state.design);
  await component.setStored(saved, uiStrings.Saved);
  editColumn(component, uiStrings.DisplayName, 'Cycle Number');
  assert.strictEqual(component.resource().fields[0].internalName, 'cycleNumber');
  assert.strictEqual(saved.definition.resources[0].fields[0].internalName, 'cycleId');
});
test('new columns in an existing owned list still generate names until that specific column is bound', () => {
  const component = newColumnHarness();
  component.state.stored = savedDefinition(component.state.design);
  component.state.stored.bindings = [binding()];
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'cycleId');
  assert.strictEqual(controlByLabel(component.renderColumns(component.resource()), uiStrings.InternalName).props.disabled, false);
});
test('bound column display-name edits preserve the immutable internal name and produce only metadata updates', () => {
  const component = newColumnHarness();
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  const f = component.resource().fields[0];
  const actual = live(); actual.fields = [liveField(f)];
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  component.state.stored = savedDefinition(component.state.design);
  component.state.stored.bindings = [b];
  editColumn(component, uiStrings.DisplayName, 'Hiring Cycle ID');
  assert.strictEqual(component.resource().fields[0].internalName, 'cycleId');
  const panel = component.renderColumns(component.resource());
  assert.strictEqual(controlByLabel(panel, uiStrings.InternalName).props.disabled, true);
  assert.strictEqual(buttonByLabel(panel, uiStrings.UseSuggestedInternalName), undefined);
  const plan = e.makePlan(component.state.design, target, [actual], [b], false);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.operations.map(op => op.action).join(), 'updateField');
});
test('existing explicitly named imported columns are not silently converted to camelCase', () => {
  const design = solution(); design.resources[0].fields = [field('CycleID')];
  const component = managerHarness(e.parseSolution(JSON.stringify(design)));
  component.state.resourceId = 'requests'; component.state.fieldId = 'cycleid';
  editColumn(component, uiStrings.DisplayName, 'Cycle Number');
  assert.strictEqual(component.resource().fields[0].internalName, 'CycleID');
});
test('draft internal-name changes update view selections and lookup display references by resource identity', () => {
  const component = newColumnHarness();
  const resource = component.resource();
  resource.views = [{ id: 'main', title: 'Main', fields: ['ID', 'newField'], query: '', rowLimit: 100 }];
  const approvals = e.blankResource(); approvals.id = 'approvals'; approvals.name = 'Approvals'; approvals.url = 'Lists/WFMApprovals';
  const lookup = field('Request', 'Lookup'); lookup.lookupResourceId = resource.id; lookup.lookupField = 'newField';
  approvals.fields = [lookup]; component.state.design.resources.push(approvals);
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  assert.strictEqual(component.resource().views[0].fields.join(), 'ID,cycleId');
  assert.strictEqual(component.state.design.resources[1].fields[0].lookupField, 'cycleId');
  editColumn(component, uiStrings.InternalName, 'customCycleId');
  assert.strictEqual(component.resource().views[0].fields.join(), 'ID,customCycleId');
  assert.strictEqual(component.state.design.resources[1].fields[0].lookupField, 'customCycleId');
  e.validateSolution(component.state.design);
});
test('generated names avoid collisions without stealing another column view or lookup references', () => {
  const component = newColumnHarness();
  const existing = field('Code'); existing.internalName = 'code';
  component.resource().fields.unshift(existing);
  component.resource().views = [{ id: 'main', title: 'Main', fields: ['ID', 'code'], query: '', rowLimit: 100 }];
  const approvals = e.blankResource(); approvals.id = 'approvals'; approvals.name = 'Approvals'; approvals.url = 'Lists/WFMApprovals';
  const lookup = field('Request', 'Lookup'); lookup.lookupResourceId = 'requests'; lookup.lookupField = 'code';
  approvals.fields = [lookup]; component.state.design.resources.push(approvals);
  editColumn(component, uiStrings.DisplayName, 'Code');
  assert.strictEqual(component.resource().fields[1].internalName, 'code2');
  editColumn(component, uiStrings.DisplayName, 'Code Number');
  assert.strictEqual(component.resource().fields[1].internalName, 'codeNumber');
  assert.strictEqual(component.resource().views[0].fields.join(), 'ID,code');
  assert.strictEqual(component.state.design.resources[1].fields[0].lookupField, 'code');
  e.validateSolution(component.state.design);
});
test('referenced columns cannot be renamed onto an existing internal name or partially retarget references', () => {
  const component = newColumnHarness();
  component.resource().fields.push(field('Status'));
  component.resource().views = [{ id: 'main', title: 'Main', fields: ['newField'], query: '', rowLimit: 100 }];
  const before = JSON.stringify(component.state.design);
  editColumn(component, uiStrings.InternalName, 'Status');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert(component.state.error.includes('unique internal name'));
});
test('unsupported draft CAML blocks internal-name changes visibly without partially updating the design', () => {
  const component = newColumnHarness();
  component.resource().views = [{ id: 'main', title: 'Main', fields: ['newField'], query: '<!DOCTYPE Query>', rowLimit: 100 }];
  const before = JSON.stringify(component.state.design);
  editColumn(component, uiStrings.DisplayName, 'Cycle ID');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert(component.state.error.includes('Fix unsupported CAML'));
  assert(component.state.error.includes('Main'));
});
test('suggested internal names sanitize punctuation, numeric-leading names, reserved names and exact lengths', () => {
  const design = solution(); const f = e.blankField(); design.resources[0].fields = [f];
  f.title = 'X'.repeat(32); f.internalName = e.suggestedFieldName(f.title);
  e.validateSolution(design);
  assert.strictEqual(f.internalName.length, 32);
  for (const label of ['X'.repeat(33), '123 Name', 'Cycle-ID', 'Title', 'ID', '///']) {
    f.title = label; f.internalName = e.suggestedFieldName(label);
    e.validateSolution(design);
    assert.strictEqual(e.fieldInternalNameIssue(f.internalName), '');
  }
  f.title = 'Cycle ID'; f.internalName = e.suggestedFieldName(f.title);
  const duplicate = e.blankField(); duplicate.title = 'Cycle id'; duplicate.internalName = e.suggestedFieldName(duplicate.title, [f.internalName]);
  design.resources[0].fields.push(duplicate);
  assert.strictEqual(duplicate.internalName, 'cycleId2');
  e.validateSolution(design);
});
test('busy and execution-locked designers cannot change names or request suggested-name repairs', () => {
  const component = newColumnHarness();
  component.resource().fields[0].title = 'Cycle ID';
  component.resource().fields[0].internalName = 'NewField';
  const before = JSON.stringify(component.state.design);
  for (const locked of [false, true]) {
    component.state.busy = !locked;
    component.state.stored = { ...savedDefinition(component.state.design), runId: locked ? 'lock-token' : '' };
    editColumn(component, uiStrings.DisplayName, 'Different name');
    assert.strictEqual(JSON.stringify(component.state.design), before);
    assert.strictEqual(buttonByLabel(component.renderColumns(component.resource()), uiStrings.UseSuggestedInternalName).props.disabled, true);
  }
});

test('unique-value definitions support exactly the compatible single-value types and require indexing', () => {
  for (const type of e.fieldTypes) {
    const design = solution(); const f = field('Reference', type);
    f.indexed = true; f.enforceUniqueValues = true;
    if (type === 'Choice' || type === 'MultiChoice') { f.choices = ['A', 'B']; }
    if (type === 'Lookup') { f.lookupResourceId = 'requests'; f.lookupField = 'Title'; }
    design.resources[0].fields.push(f);
    const supported = ['Text', 'Number', 'Currency', 'DateTime', 'Choice', 'User', 'Lookup'].includes(type);
    assert.strictEqual(e.supportsUniqueValues(type), supported);
    if (supported) {
      e.validateSolution(design);
      f.indexed = false;
      assert.throws(() => e.validateSolution(design), /must be indexed/);
    } else { assert.throws(() => e.validateSolution(design), /cannot be indexed|cannot enforce unique/); }
  }
  for (const value of ['true', 1, null, {}, []]) {
    const design = solution(); const f = field(); f.enforceUniqueValues = value;
    design.resources[0].fields.push(f);
    assert.throws(() => e.validateSolution(design), /must be boolean/);
  }
});
test('uniqueness survives solution and resource transport, history diffs, and field XML', () => {
  const design = solution(); const f = field(); f.indexed = true; f.enforceUniqueValues = true;
  design.resources[0].fields.push(f);
  assert.strictEqual(e.parseSolution(JSON.stringify(design)).resources[0].fields[0].enforceUniqueValues, true);
  assert.strictEqual(e.parseResource(JSON.stringify(design.resources[0])).fields[0].enforceUniqueValues, true);
  assert(e.fieldXml(f).includes('Indexed="TRUE" EnforceUniqueValues="TRUE"'));
  const previous = e.clone(design); previous.resources[0].fields[0].enforceUniqueValues = false;
  assert(differences(previous, design).some(value => value.path === 'resources.0.fields.0.enforceUniqueValues'));
  f.enforceUniqueValues = false;
  assert(e.fieldXml(f).includes('EnforceUniqueValues="FALSE"'));
  delete f.enforceUniqueValues;
  assert(!e.fieldXml(f).includes('EnforceUniqueValues='));
  assert.strictEqual(e.parseSolution(JSON.stringify(design)).resources[0].fields[0].enforceUniqueValues, undefined);
});
test('legacy definitions preserve existing uniqueness and block implicit index removal', () => {
  const design = solution(); const f = field(); f.indexed = true; delete f.enforceUniqueValues;
  design.resources[0].fields.push(f);
  const actual = live(); actual.fields = [{ ...liveField(f), enforceUniqueValues: true }];
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  assert.strictEqual(e.makePlan(design, target, [actual], [b], false).operations.length, 0);
  f.indexed = false;
  assert(e.makePlan(design, target, [actual], [b], false).issues.some(issue => issue.code === 'index'));
  f.enforceUniqueValues = false;
  const explicit = e.makePlan(design, target, [actual], [b], false);
  assert.strictEqual(explicit.blockers.length, 0);
  assert.strictEqual(explicit.operations[0].action, 'updateField');
});
test('uniqueness differences are planned, verified, fingerprinted and blocked when metadata is missing', () => {
  const design = solution(); const f = field(); f.indexed = true; f.enforceUniqueValues = true;
  design.resources[0].fields.push(f);
  const actual = live(); actual.fields = [{ ...liveField(f), enforceUniqueValues: false }];
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const before = e.makePlan(design, target, [actual], [b], false);
  assert.strictEqual(before.blockers.length, 0);
  assert.strictEqual(before.operations.length, 1);
  assert(before.operations[0].label.includes('enforce unique values: true'));
  actual.fields[0].enforceUniqueValues = true;
  const after = e.makePlan(design, target, [actual], [b], false);
  assert.strictEqual(after.operations.length, 0);
  assert.notStrictEqual(after.fingerprint, before.fingerprint);
  delete actual.fields[0].enforceUniqueValues;
  assert(e.makePlan(design, target, [actual], [b], false).issues.some(issue => issue.code === 'metadata'));
  delete f.enforceUniqueValues; f.indexed = false;
  assert(e.makePlan(design, target, [actual], [b], false).issues.some(issue => issue.code === 'metadata'));
});
test('enabling uniqueness on populated resources requires migration, but existing unique columns remain editable', () => {
  const design = solution(); const f = field(); f.indexed = true; f.enforceUniqueValues = true;
  design.resources[0].fields.push(f);
  const actual = live(); actual.itemCount = 1; actual.fields = [{ ...liveField(f), enforceUniqueValues: false }];
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  assert(e.makePlan(design, target, [actual], [b], false).issues.some(issue => issue.code === 'constraints'));
  actual.fields[0].enforceUniqueValues = true; f.title = 'New display name';
  assert.strictEqual(e.makePlan(design, target, [actual], [b], false).blockers.length, 0);
  actual.fields = []; b.fields = {};
  assert(e.makePlan(design, target, [actual], [b], false).issues.some(issue => issue.code === 'newConstraint'));
});
test('unique-value UI automatically indexes, prevents unindexing, and preserves the index when uniqueness is disabled', () => {
  const component = newColumnHarness();
  const control = label => controlByLabel(component.renderColumns(component.resource()), label);
  control(uiStrings.EnforceUniqueValues).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(component.resource().fields[0].enforceUniqueValues, true);
  assert.strictEqual(component.resource().fields[0].indexed, true);
  assert.strictEqual(control(uiStrings.Indexed).props.disabled, true);
  control(uiStrings.Indexed).props.onChange({ currentTarget: { checked: false } });
  assert.strictEqual(component.resource().fields[0].indexed, true);
  control(uiStrings.EnforceUniqueValues).props.onChange({ currentTarget: { checked: false } });
  assert.strictEqual(component.resource().fields[0].enforceUniqueValues, false);
  assert.strictEqual(component.resource().fields[0].indexed, true);
  assert.strictEqual(control(uiStrings.Indexed).props.disabled, false);
  control(uiStrings.Indexed).props.onChange({ currentTarget: { checked: false } });
  assert.strictEqual(component.resource().fields[0].indexed, false);
});
test('unsupported types clear uniqueness and incompatible indexes while legacy and busy UI states remain explicit', () => {
  for (const type of ['Note', 'Boolean', 'MultiChoice', 'URL']) {
    const component = newColumnHarness();
    component.resource().fields[0].enforceUniqueValues = true; component.resource().fields[0].indexed = true;
    editColumn(component, uiStrings.FieldType, type);
    const panel = component.renderColumns(component.resource());
    assert.strictEqual(component.resource().fields[0].enforceUniqueValues, false);
    assert.strictEqual(controlByLabel(panel, uiStrings.EnforceUniqueValues).props.disabled, true);
    if (type !== 'Boolean') { assert.strictEqual(component.resource().fields[0].indexed, false); }
    assert(require('react-dom/server').renderToStaticMarkup(panel).includes(uiStrings.UniqueValuesUnsupported));
  }
  const component = newColumnHarness(); delete component.resource().fields[0].enforceUniqueValues;
  assert(require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource())).includes(uiStrings.UniqueValuesUnmanaged));
  const before = JSON.stringify(component.state.design);
  for (const state of ['busy', 'locked']) {
    component.state.busy = state === 'busy';
    component.state.stored = { ...savedDefinition(component.state.design), runId: state === 'locked' ? 'run' : '' };
    const control = controlByLabel(component.renderColumns(component.resource()), uiStrings.EnforceUniqueValues);
    assert.strictEqual(control.props.disabled, true);
    control.props.onChange({ currentTarget: { checked: true } });
    assert.strictEqual(JSON.stringify(component.state.design), before);
  }
});
function uniqueUpdateHarness(indexed, unique, desiredIndex, desiredUnique) {
  const design = solution(); const f = field(); f.indexed = desiredIndex;
  if (desiredUnique === undefined) { delete f.enforceUniqueValues; } else { f.enforceUniqueValues = desiredUnique; }
  design.resources[0].fields.push(f);
  const b = binding(); b.fields[f.id] = { id: fieldId, name: f.internalName };
  const calls = []; const s = store(); s.assertClaim = async () => calls.push({ claim: true });
  s.request = async (path, method, json) => {
    calls.push({ path, method, body: json && JSON.parse(json) });
    return { Indexed: indexed, EnforceUniqueValues: unique };
  };
  return { s, design, f, b, calls, execute: () => s.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: f.id }, design, [b]) };
}
test('REST updates create the index before enabling uniqueness and disable uniqueness before removing the index', async () => {
  for (const enabling of [true, false]) {
    const h = uniqueUpdateHarness(!enabling, !enabling, enabling, enabling);
    await h.execute();
    assert(h.calls[0].claim);
    const writes = h.calls.filter(value => value.method === 'MERGE');
    assert.strictEqual(writes.length, 2);
    assert.deepStrictEqual(writes[0].body, enabling
      ? { __metadata: { type: 'SP.FieldText' }, Indexed: true }
      : { __metadata: { type: 'SP.FieldText' }, EnforceUniqueValues: false });
    assert.strictEqual(writes[1].body.EnforceUniqueValues, enabling);
    assert.strictEqual(writes[1].body.Indexed, enabling);
    assert(writes.every(value => value.path.includes("/fields(guid'" + fieldId + "')")));
  }
});
test('REST updates preserve omitted uniqueness and do not send unnecessary prerequisite writes', async () => {
  const legacy = uniqueUpdateHarness(true, true, true, undefined);
  await legacy.execute();
  assert.strictEqual(legacy.calls.filter(value => value.path).length, 1);
  assert.strictEqual(legacy.calls[1].body.EnforceUniqueValues, undefined);
  for (const unique of [true, false]) {
    const h = uniqueUpdateHarness(true, unique, true, unique);
    await h.execute();
    assert.strictEqual(h.calls.filter(value => value.method === 'MERGE').length, 1);
  }
  const missing = uniqueUpdateHarness(false, undefined, true, true);
  await rejects(missing.execute, /Unable to read/);
  assert.strictEqual(missing.calls.filter(value => value.method === 'MERGE').length, 0);
});
test('field creation sends uniqueness in XML and records its field binding only on success', async () => {
  const design = solution(); const f = field(); f.indexed = true; f.enforceUniqueValues = true;
  design.resources[0].fields.push(f);
  const b = binding(); const s = store(); s.assertClaim = async () => {};
  let xml;
  s.request = async (path, method, json) => {
    assert(path.endsWith('/fields/createFieldAsXml'));
    assert.strictEqual(method, 'POST');
    xml = JSON.parse(json).parameters.SchemaXml;
    return { Id: fieldId, InternalName: f.internalName };
  };
  await s.executeOperation({ action: 'createField', resourceId: 'requests', objectId: f.id }, design, [b]);
  assert(xml.includes('Indexed="TRUE" EnforceUniqueValues="TRUE"'));
  assert.strictEqual(b.fields[f.id].id, fieldId);
  b.fields = {}; s.request = async () => { throw new Error('Index creation failed'); };
  await rejects(() => s.executeOperation({ action: 'createField', resourceId: 'requests', objectId: f.id }, design, [b]), /Index creation failed/);
  assert.strictEqual(Object.keys(b.fields).length, 0);
});
test('live metadata mapping and capture retain explicit uniqueness or warn when it is unavailable', async () => {
  const s = store();
  s.collection = async () => [restTitle({ Indexed: true, EnforceUniqueValues: true })];
  assert.strictEqual((await s.readBuiltInColumns(binding()))[0].enforceUniqueValues, true);
  const actual = live(); const f = field(); f.indexed = true; f.enforceUniqueValues = true;
  actual.fields = [liveField(f)]; s.inventory = async () => [actual];
  const captured = await s.captureResource(solution(), listId, []);
  assert.strictEqual(captured.resource.fields[0].enforceUniqueValues, true);
  assert.strictEqual(e.parseResource(JSON.stringify(captured.resource)).fields[0].enforceUniqueValues, true);
  delete actual.fields[0].enforceUniqueValues;
  const unknown = await s.captureResource(solution(), listId, []);
  assert.strictEqual(unknown.resource.fields[0].enforceUniqueValues, undefined);
  assert(unknown.warnings.some(value => /Uniqueness metadata was unavailable/.test(value)));
});
test('uniqueness verification detects ignored writes and REST failures remain journaled without release success', async () => {
  for (const mode of ['success', 'ignored', 'failure']) {
    const h = executionHarness(); h.actual.description = '';
    const f = field(); f.indexed = true; f.enforceUniqueValues = true;
    h.stored.definition.resources[0].fields.push(f);
    h.stored.bindings[0].fields[f.id] = { id: fieldId, name: f.internalName };
    h.actual.fields = [{ ...liveField(f), enforceUniqueValues: false }];
    const approved = e.makePlan(h.stored.definition, target, [h.actual], h.stored.bindings, false);
    h.s.compare = async () => approved; h.s.assertClaim = async () => {};
    h.s.executeOperation = SharePointStore.prototype.executeOperation;
    h.s.request = async (path, method) => {
      if (path.includes('/fields(')) {
        if (method === 'MERGE') {
          if (mode === 'failure') { throw new Error('SharePoint uniqueness update failed'); }
          if (mode === 'success') { h.actual.fields[0].enforceUniqueValues = true; }
        }
        return { Indexed: true, EnforceUniqueValues: h.actual.fields[0].enforceUniqueValues };
      }
      return { Id: 1 };
    };
    let report;
    if (mode === 'success') {
      report = await h.s.apply(h.stored, approved, false, approved.solution.name, () => {});
      assert.strictEqual(report.status, 'Succeeded');
    } else {
      await rejects(() => h.s.apply(h.stored, approved, false, approved.solution.name, value => { report = value; }),
        mode === 'ignored' ? /verification found differences/ : /SharePoint uniqueness update failed/);
      assert.strictEqual(report.status, 'Failed');
      assert(!h.events.some(value => value.startsWith('release:')));
    }
  }
});

function lookupColumnHarness() {
  const design = solution();
  const target = e.blankResource(); target.id = 'cycles'; target.name = 'Hiring Cycles'; target.url = 'Lists/WFMHiringCycles';
  target.builtInOverrides = [{ internalName: 'Title', title: 'Cycle name' }];
  target.fields = e.fieldTypes.map(type => {
    const f = field('Target' + type, type);
    if (type === 'Text') { f.title = 'Cycle ID'; f.internalName = 'cycleId'; }
    if (type === 'Choice' || type === 'MultiChoice') { f.choices = ['A', 'B']; }
    if (type === 'Lookup') { f.lookupResourceId = 'requests'; f.lookupField = 'Title'; }
    return f;
  });
  design.resources.push(target);
  const lookup = field('Cycle', 'Lookup'); lookup.lookupResourceId = target.id; lookup.lookupField = 'ID';
  design.resources[0].fields.push(lookup, field('LocalOnly'));
  const component = managerHarness(design, { save: async definition => savedDefinition(definition) });
  component.state.resourceId = 'requests'; component.state.fieldId = lookup.id;
  return component;
}
function lookupControl(component) { return controlByLabel(component.renderColumns(component.resource()), uiStrings.LookupField); }
function lookupOptions(component) {
  return require('react').Children.toArray(lookupControl(component).props.children);
}
test('lookup display dropdown lists target design columns by display name with stable internal-name values', () => {
  const component = lookupColumnHarness();
  const control = lookupControl(component);
  assert.strictEqual(control.type, 'select');
  assert.strictEqual(control.props.value, 'ID');
  assert.strictEqual(control.props.disabled, false);
  const options = lookupOptions(component);
  assert.strictEqual(options.map(option => option.props.value).join('|'), '|ID|Title|cycleId|TargetNumber|TargetDateTime');
  assert.strictEqual(options.filter(option => option.props.value === 'cycleId')[0].props.children, 'Cycle ID (cycleId)');
  assert.strictEqual(options.filter(option => option.props.value === 'Title')[0].props.children, 'Cycle name (Title)');
  assert(!options.some(option => option.props.value === 'LocalOnly'));
  assert.strictEqual(options[0].props.disabled, true);
});
test('lookup selection stores the internal name through save, transport and SharePoint field XML', async () => {
  const component = lookupColumnHarness();
  editColumn(component, uiStrings.LookupField, 'cycleId');
  assert.strictEqual(component.resource().fields[0].lookupField, 'cycleId');
  await component.save();
  const saved = e.parseSolution(JSON.stringify(component.state.stored.definition));
  assert.strictEqual(saved.resources[0].fields[0].lookupField, 'cycleId');
  assert(e.fieldXml(saved.resources[0].fields[0], listId).includes('ShowField="cycleId"'));
  assert.strictEqual(lookupControl(component).props.value, 'cycleId');
});
test('lookup display selection is disabled until a target is selected without rewriting the draft on render', () => {
  const component = lookupColumnHarness();
  component.resource().fields[0].lookupResourceId = '';
  component.resource().fields[0].lookupField = 'ImportedName';
  const before = JSON.stringify(component.state.design);
  assert.strictEqual(lookupControl(component).props.disabled, true);
  assert.strictEqual(lookupControl(component).props.value, '');
  assert.strictEqual(lookupOptions(component)[0].props.children, uiStrings.SelectLookupTarget);
  assert.strictEqual(JSON.stringify(component.state.design), before);
  editColumn(component, uiStrings.LookupResource, 'cycles');
  assert.strictEqual(lookupControl(component).props.disabled, false);
  assert.strictEqual(component.resource().fields[0].lookupField, 'ID');
});
test('changing lookup targets preserves compatible selections and resets unavailable selections to ID', () => {
  const component = lookupColumnHarness();
  const other = e.blankResource(); other.id = 'documents'; other.name = 'Documents'; other.kind = 'library'; other.url = 'WFMDocuments';
  component.state.design.resources.push(other);
  editColumn(component, uiStrings.LookupField, 'cycleId');
  editColumn(component, uiStrings.LookupResource, other.id);
  assert.strictEqual(component.resource().fields[0].lookupField, 'ID');
  assert.strictEqual(lookupControl(component).props.value, 'ID');
  editColumn(component, uiStrings.LookupField, 'Title');
  editColumn(component, uiStrings.LookupResource, 'cycles');
  assert.strictEqual(component.resource().fields[0].lookupField, 'Title');
  assert(lookupOptions(component).some(option => option.props.children === 'Cycle name (Title)'));
});
test('missing, unsupported and ambiguous imported lookup selections stay visible until explicitly replaced', () => {
  for (const name of ['MissingColumn', 'TargetNote', 'TargetLookup', 'cycleId']) {
    const component = lookupColumnHarness();
    component.resource().fields[0].lookupField = name;
    if (name === 'cycleId') {
      const duplicate = field('Duplicate'); duplicate.internalName = 'cycleId';
      component.state.design.resources[1].fields.push(duplicate);
    }
    const before = JSON.stringify(component.state.design);
    const selected = lookupOptions(component).filter(option => option.props.value === name);
    assert.strictEqual(selected.length, 1);
    assert.strictEqual(selected[0].props.disabled, true);
    assert(selected[0].props.children.includes(uiStrings.UnavailableLookupField));
    assert(require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource())).includes(uiStrings.LookupFieldUnavailable));
    assert.strictEqual(JSON.stringify(component.state.design), before);
    editColumn(component, uiStrings.LookupField, 'Title');
    assert.strictEqual(component.resource().fields[0].lookupField, 'Title');
    assert(!require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource())).includes(uiStrings.LookupFieldUnavailable));
  }
});
test('lookup options follow target label and internal-name edits without rewriting the wrong resource', () => {
  const component = lookupColumnHarness();
  editColumn(component, uiStrings.LookupField, 'cycleId');
  component.change(design => design.resources[1].fields[0].title = 'Selection Cycle');
  assert.strictEqual(component.resource().fields[0].lookupField, 'selectionCycle');
  assert(lookupOptions(component).some(option => option.props.value === 'selectionCycle' && option.props.children === 'Selection Cycle (selectionCycle)'));
  const duplicate = field('OtherCode'); duplicate.title = 'Selection Cycle';
  component.state.design.resources[1].fields.push(duplicate);
  const labelled = lookupOptions(component).filter(option => typeof option.props.children === 'string' && option.props.children.indexOf('Selection Cycle (') === 0);
  assert.strictEqual(labelled.length, 2);
  const reserved = field('ID'); component.state.design.resources[1].fields.push(reserved);
  assert.strictEqual(lookupOptions(component).filter(option => option.props.value === 'ID').length, 1);
});
test('busy and execution locks disable lookup selectors and guard their change handlers', () => {
  for (const locked of [false, true]) {
    const component = lookupColumnHarness();
    component.state.busy = !locked;
    component.state.stored = { ...savedDefinition(component.state.design), runId: locked ? 'run' : '' };
    const before = JSON.stringify(component.state.design);
    assert.strictEqual(lookupControl(component).props.disabled, true);
    assert.strictEqual(controlByLabel(component.renderColumns(component.resource()), uiStrings.LookupResource).props.disabled, true);
    editColumn(component, uiStrings.LookupField, 'cycleId');
    editColumn(component, uiStrings.LookupResource, '');
    assert.strictEqual(JSON.stringify(component.state.design), before);
  }
});

const packages = load('solutionPackage');
function documentContent(name = 'Guide.docx', text = 'Approved solution guide') {
  const bytes = new Uint8Array(Buffer.from(text));
  return { document: { id: e.newId(), contentId: e.newId(), name, category: 'Design', description: 'Supporting document',
    revision: 1, uploaded: '2026-11-11T12:00:00.000Z', size: bytes.length, sha256: require('js-sha256').sha256(bytes) }, bytes };
}
function packageValue() {
  const content = documentContent();
  const definition = solution(); definition.documents = [content.document];
  return { solution: definition, contents: [content] };
}
function documentStore(client = {}) {
  const instance = store(client);
  instance.documentsUrl = '/sites/test/SIMDocuments'; instance.documentsType = 'SP.Data.SIMDocumentsItem';
  instance.libraryUrl = '/sites/test/SIMDefinitions';
  const collection = instance.collection;
  instance.collection = async path => path.includes("getByTitle('SIMDocuments')/fields?")
    ? documentStorageFields() : collection.call(instance, path);
  return instance;
}
function documentStorageFields() {
  return ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName'].map(name => ({
    InternalName: name, EntityPropertyName: name, TypeAsString: 'Text', ReadOnlyField: false
  }));
}
test('legacy definitions without documents remain valid and empty packages roundtrip', async () => {
  const definition = solution(); delete definition.documents;
  const parsed = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [] }));
  assert.strictEqual(parsed.solution.documents, undefined);
  assert.strictEqual(parsed.contents.length, 0);
});
test('document model accepts every approved extension but rejects active and legacy files', () => {
  for (const extension of e.documentExtensions) { e.validateDocument(documentContent('Guide.' + extension.toUpperCase()).document); }
  for (const name of ['guide.doc', 'guide.xls', 'guide.ppt', 'guide.html', '../Guide.pdf', 'a\\b.pdf', ' a.pdf', 'a?.pdf']) {
    assert.throws(() => e.validateDocument(documentContent(name).document), /filename|type/i);
  }
});
test('document limits enforce exact size, count and aggregate thresholds', () => {
  const value = packageValue().solution;
  value.documents[0].size = e.maxDocumentBytes;
  e.validateSolution(value);
  value.documents[0].size++;
  assert.throws(() => e.validateSolution(value), /20 MB/);
  value.documents = Array.from({ length: 5 }, (_, index) => ({ ...documentContent('File' + index + '.pdf').document, size: e.maxDocumentBytes }));
  e.validateSolution(value);
  value.documents.push(documentContent('Extra.pdf').document);
  assert.throws(() => e.validateSolution(value), /100 MB/);
  value.documents = Array.from({ length: 50 }, (_, index) => documentContent('File' + index + '.txt', '').document);
  e.validateSolution(value);
  value.documents.push(documentContent('Extra.txt', '').document);
  assert.throws(() => e.validateSolution(value), /50/);
});
test('document metadata rejects duplicate names, IDs, extra properties and invalid revision/hash/date', () => {
  const value = packageValue().solution;
  value.documents.push({ ...documentContent('guide.DOCX').document });
  assert.throws(() => e.validateSolution(value), /unique|duplicate/i);
  value.documents[1].name = 'Other.pdf'; value.documents[1].id = value.documents[0].id;
  assert.throws(() => e.validateSolution(value), /unique|duplicate/i);
  for (const change of [{ revision: 0 }, { revision: 1.5 }, { sha256: 'bad' }, { uploaded: 'yesterday' },
    { uploaded: '2026-02-31T12:00:00.000Z' }, { unknown: true }]) {
    assert.throws(() => e.validateDocument({ ...documentContent().document, ...change }));
  }
});
test('complete package roundtrip preserves friendly names, metadata and exact bytes', async () => {
  const value = packageValue(); value.contents[0].document.name = 'Design résumé.docx';
  const parsed = await packages.importPackage(await packages.exportPackage(value));
  assert.strictEqual(JSON.stringify(parsed.solution), JSON.stringify(value.solution));
  assert.deepStrictEqual(Array.from(parsed.contents[0].bytes), Array.from(value.contents[0].bytes));
  const zip = await require('jszip').loadAsync(await packages.exportPackage(value));
  assert.deepStrictEqual(Object.keys(zip.files), ['solution.json', packages.documentEntry(value.contents[0].document)]);
});
test('packages reject missing, duplicate, mismatched and corrupted content before exporting', async () => {
  const value = packageValue();
  await rejects(() => packages.exportPackage({ ...value, contents: [] }), /contents/);
  await rejects(() => packages.exportPackage({ ...value, contents: value.contents.concat(value.contents) }), /contents/);
  value.contents[0].bytes[0] ^= 1;
  await rejects(() => packages.exportPackage(value), /SHA256/);
  value.contents[0] = { ...value.contents[0], document: { ...value.contents[0].document, category: 'Other' } };
  await rejects(() => packages.exportPackage(value), /metadata/);
});
async function customArchive(value, configure, compression = 'STORE') {
  const zip = new (require('jszip'))();
  zip.file('solution.json', JSON.stringify(value.solution), { createFolders: false });
  value.contents.forEach(content => zip.file(packages.documentEntry(content.document), content.bytes, { createFolders: false }));
  configure(zip);
  return zip.generateAsync({ type: 'uint8array', compression });
}
test('archive import rejects compression, traversal, extra entries and missing manifest content', async () => {
  const value = packageValue();
  await rejects(async () => packages.importPackage(await customArchive(value, () => {}, 'DEFLATE')), /STORE/);
  await rejects(async () => packages.importPackage(await customArchive(value, zip => zip.file('../escape.txt', 'x'))), /unsafe|unexpected/i);
  await rejects(async () => packages.importPackage(await customArchive(value, zip => zip.file('extra.txt', 'x'))), /unsafe|unexpected/i);
  await rejects(async () => packages.importPackage(await customArchive(value, zip => zip.remove(packages.documentEntry(value.contents[0].document)))), /count/);
});
test('archive import checks CRC and independently verifies manifest SHA256', async () => {
  const value = packageValue();
  const bytes = await packages.exportPackage(value);
  const marker = Buffer.from('Approved solution guide');
  const index = Buffer.from(bytes).indexOf(marker);
  assert(index > 0); bytes[index] ^= 1;
  await rejects(() => packages.importPackage(bytes), /CRC/);
  value.solution.documents[0].sha256 = '0'.repeat(64);
  await rejects(async () => packages.importPackage(await customArchive(value, () => {})), /SHA256/);
});
test('archive import rejects truncated directories, mismatched local names and invalid size fields', async () => {
  const original = await packages.exportPackage(packageValue());
  await rejects(() => packages.importPackage(original.slice(0, -1)), /directory/i);
  const mismatch = new Uint8Array(original); mismatch[30] ^= 1;
  await rejects(() => packages.importPackage(mismatch), /filename/);
  const oversized = new Uint8Array(original);
  const view = new DataView(oversized.buffer);
  const central = view.getUint32(oversized.length - 6, true);
  view.setUint32(central + 20, 5000001, true); view.setUint32(central + 24, 5000001, true);
  await rejects(() => packages.importPackage(oversized), /size limit/);
});
test('new document uploads and replacements preserve stable IDs and retain immutable revisions', async () => {
  const instance = documentStore();
  const uploads = [];
  instance.save = async (definition, stored, contents) => { uploads.push(contents[0]); return savedDefinition(definition); };
  let saved = savedDefinition(solution());
  saved = await instance.uploadDocument(saved, 'Guide.pdf', new Uint8Array([1, 2]), 'Design', 'First');
  const first = e.clone(saved.definition.documents[0]);
  saved = await instance.uploadDocument(saved, 'Guide.pdf', new Uint8Array([3, 4]), 'Design', 'Second', first.id);
  const second = saved.definition.documents[0];
  assert.strictEqual(second.id, first.id); assert.strictEqual(second.revision, 2);
  assert.notStrictEqual(second.contentId, first.contentId);
  assert.notStrictEqual(second.sha256, first.sha256);
  assert.strictEqual(uploads[0].bytes[0], 1); assert.strictEqual(uploads[1].bytes[0], 3);
  e.validateSolution(saved.definition);
  await rejects(() => instance.uploadDocument(saved, 'x.pdf', new Uint8Array(), '', '', e.newId()), /no longer exists/);
});
test('unlink saves associations only and preserves old release references', async () => {
  const instance = documentStore();
  const value = packageValue();
  const saved = savedDefinition(value.solution);
  instance.save = async (definition, original, uploads) => {
    assert.strictEqual(original, saved); assert.strictEqual(uploads, undefined);
    return savedDefinition(definition);
  };
  const unlinked = await instance.removeDocument(saved, value.solution.documents[0].id);
  assert.strictEqual(unlinked.definition.documents.length, 0);
  assert.strictEqual(saved.definition.documents.length, 1);
  await rejects(() => instance.removeDocument(unlinked, e.newId()), /associated/);
});
test('documents require dedicated storage and generate same-origin URL paths', () => {
  const value = documentContent().document;
  assert.throws(() => store().documentUrl(value), /Initialize/);
  const url = new URL(documentStore().documentUrl(value));
  assert.strictEqual(url.origin, new URL(target).origin);
  assert(url.pathname.startsWith('/sites/test/SIMDocuments/'));
  assert.strictEqual(url.search, '?web=1');
});
test('document download checks ownership and revision before reading any bytes', async () => {
  let gets = 0;
  const instance = documentStore({ get: async () => { gets++; } });
  const value = documentContent().document;
  instance.request = async () => ({ Length: value.size, ListItemAllFields: {
    SolutionId: 'other', DocumentId: value.id, ContentId: value.contentId, Sha256: value.sha256
  } });
  await rejects(() => instance.documentContent('expected', value), /ownership/);
  assert.strictEqual(gets, 0);
});
test('document download rejects HTTP errors, changed lengths and changed bytes explicitly', async () => {
  const value = documentContent();
  let response = { ok: false, status: 403, headers: { get: () => 'request-id' }, text: async () => 'Forbidden' };
  const instance = documentStore({ get: async () => response });
  instance.documentMetadata = async () => ({});
  await rejects(() => instance.documentContent('solution', value.document), /403.*Forbidden.*request-id/);
  response = { ok: true, headers: { get: () => String(value.document.size + 1) } };
  await rejects(() => instance.documentContent('solution', value.document), /size changed/);
  response = { ok: true, headers: { get: () => null }, arrayBuffer: async () => new Uint8Array(value.bytes.length).buffer };
  await rejects(() => instance.documentContent('solution', value.document), /SHA256/);
  response.arrayBuffer = async () => value.bytes.buffer;
  assert.deepStrictEqual(Array.from(await instance.documentContent('solution', value.document)), Array.from(value.bytes));
});
test('existing immutable document files are reused only after verification and never overwritten', async () => {
  const instance = documentStore();
  const value = documentContent();
  instance.collection = async path => path.includes('/fields?') ? documentStorageFields() : [{ Name: 'existing.pdf' }];
  let verified = 0;
  instance.documentContent = async () => { verified++; return value.bytes; };
  await instance.writeDocument('solution', value);
  assert.strictEqual(verified, 1);
  instance.documentContent = async () => { throw new Error('Unrelated file ownership'); };
  await rejects(() => instance.writeDocument('solution', value), /Unrelated/);
});
test('new document files upload without overwrite then stamp and verify ownership', async () => {
  const value = documentContent();
  const calls = [];
  const instance = documentStore({ post: async (url, config, options) => {
    calls.push('upload'); assert(url.includes('overwrite=false'));
    assert(options.body instanceof ArrayBuffer); assert.strictEqual(options.body.byteLength, value.bytes.length);
    return { ok: true };
  } });
  instance.collection = async path => path.includes('/fields?') ? documentStorageFields() : [];
  instance.request = async (url, method, body) => {
    if (!method) { return { ListItemAllFields: { Id: 2 } }; }
    calls.push('metadata'); const fields = JSON.parse(body);
    assert.strictEqual(fields.SolutionId, 'solution'); assert.strictEqual(fields.Sha256, value.document.sha256);
  };
  instance.documentContent = async () => { calls.push('verify'); return value.bytes; };
  await instance.writeDocument('solution', value);
  assert.deepStrictEqual(calls, ['upload', 'metadata', 'verify']);
});
test('real document REST transport uses reported property names for upload, download and immutable reuse', async () => {
  for (const mode of ['literal', 'mapped', 'encoded']) {
    const mapped = mode !== 'literal';
    const upload = documentContent();
    const fields = documentStorageFields().map(field => {
      const internalName = mode === 'encoded' && field.InternalName === 'Sha256' ? '_x0053_ha256' : field.InternalName;
      return { ...field, InternalName: internalName, EntityPropertyName: mapped ? 'OData__' + internalName : internalName };
    });
    const names = {}; fields.forEach((field, index) => { names[documentStorageFields()[index].InternalName] = field.EntityPropertyName; });
    fields.push({ Title: 'Sha256', InternalName: 'UnrelatedHash', EntityPropertyName: 'UnrelatedHash', TypeAsString: 'Text', ReadOnlyField: false });
    let uploaded = false; let metadata = { Id: 2 }; let uploads = 0; let stamps = 0; let byteReads = 0;
    const queries = [];
    const response = value => ({ ok: true, text: async () => JSON.stringify({ d: value }) });
    const instance = store({
      get: async url => {
        const request = decodeURIComponent(url); queries.push(request);
        if (request.includes("getByTitle('SIMDocuments')/fields?")) {
          assert(!request.includes('$filter='), 'Encoded internal names must not be excluded by a literal-name filter');
          return response({ results: fields });
        }
        if (request.includes('/files?')) { return response({ results: uploaded ? [{ Name: 'existing.pdf' }] : [] }); }
        if (request.endsWith('/$value')) {
          byteReads++;
          return { ok: true, headers: { get: () => undefined }, arrayBuffer: async () => upload.bytes.buffer };
        }
        assert(request.includes('getFileByServerRelativeUrl'));
        return response({ ETag: '"1"', Length: String(upload.document.size), ListItemAllFields: metadata });
      },
      post: async (url, config, options) => {
        if (options.headers['X-HTTP-Method'] === 'MERGE') {
          stamps++; const body = JSON.parse(options.body);
          assert.strictEqual(body[names.SolutionId], 'solution');
          assert.strictEqual(body[names.DocumentId], upload.document.id);
          assert.strictEqual(body[names.ContentId], upload.document.contentId);
          assert.strictEqual(body[names.Sha256], upload.document.sha256);
          assert.strictEqual(body[names.OriginalName], upload.document.name);
          assert.deepStrictEqual(Object.keys(body).sort(), ['__metadata'].concat(Object.values(names)).sort());
          metadata = { ...metadata, ...body }; return response({});
        }
        uploads++; assert(url.includes('overwrite=false')); assert(!uploaded);
        assert.strictEqual(options.body.byteLength, upload.document.size);
        uploaded = true; return response({});
      }
    });
    instance.documentsUrl = '/sites/test/SIMDocuments'; instance.documentsType = 'SP.Data.SIMDocumentsItem';
    await instance.writeDocument('solution', upload);
    const downloaded = await instance.documentContent('solution', upload.document);
    assert.deepStrictEqual(Array.from(downloaded), Array.from(upload.bytes));
    await instance.writeDocument('solution', upload);
    assert.strictEqual(uploads, 1); assert.strictEqual(stamps, 1);
    const verification = queries.filter(query => query.includes('ListItemAllFields/' + names.Sha256));
    assert(verification.length >= 3);
    if (mapped) { assert(verification.every(query => !query.includes('ListItemAllFields/Sha256'))); }
    const previousReads = byteReads;
    metadata[names.Sha256] = 'incorrect-hash';
    await rejects(() => instance.documentContent('solution', upload.document), /ownership, size or content revision mismatch/);
    assert.strictEqual(byteReads, previousReads);
  }
});
test('invalid document storage fails before binary uploads or save locks and identifies the field', async () => {
  for (const scenario of ['missing', 'duplicate', 'encodedDuplicate', 'displayNameOnly', 'doubleEncoded', 'type', 'readonly', 'missingProperty', 'invalidProperty', 'conflict', 'reserved']) {
    const fields = documentStorageFields(); const hash = fields.find(field => field.InternalName === 'Sha256');
    if (scenario === 'missing') { fields.splice(fields.indexOf(hash), 1); }
    if (scenario === 'duplicate') { fields.push({ ...hash }); }
    if (scenario === 'encodedDuplicate') { fields.push({ ...hash, InternalName: '_x0053_ha256', EntityPropertyName: 'OData__x0053_ha256' }); }
    if (scenario === 'displayNameOnly') { hash.InternalName = 'UnrelatedHash'; hash.Title = 'Sha256'; }
    if (scenario === 'doubleEncoded') { hash.InternalName = '_x005f_x0053_ha256'; }
    if (scenario === 'type') { hash.TypeAsString = 'Number'; }
    if (scenario === 'readonly') { hash.ReadOnlyField = true; }
    if (scenario === 'missingProperty') { delete hash.EntityPropertyName; }
    if (scenario === 'invalidProperty') { hash.EntityPropertyName = 'Sha256/Unexpected'; }
    if (scenario === 'conflict') { hash.EntityPropertyName = 'SolutionId'; }
    if (scenario === 'reserved') { hash.EntityPropertyName = '__metadata'; }
    let locks = 0; let posts = 0;
    const instance = documentStore({ post: async () => { posts++; throw new Error('Unexpected upload'); } });
    instance.collection = async path => {
      assert(path.includes('/fields?'), 'File operations must wait for schema verification');
      return fields;
    };
    instance.acquire = async () => { locks++; };
    const upload = documentContent(); const definition = solution(); definition.documents = [upload.document];
    await rejects(() => instance.writeDocument(definition.id, upload), /Documents storage.*Sha256/);
    const saved = savedDefinition(solution());
    definition.id = saved.definition.id;
    await rejects(() => instance.save(definition, saved, [upload]), /Documents storage.*Sha256/);
    assert.strictEqual(posts, 0, scenario); assert.strictEqual(locks, 0, scenario);
  }
});
test('read-only document metadata remains readable but cannot be stamped by an upload', async () => {
  const instance = documentStore(); const upload = documentContent();
  const fields = documentStorageFields().map(field => ({ ...field, ReadOnlyField: true, EntityPropertyName: 'OData__' + field.InternalName }));
  instance.collection = async () => fields;
  const item = { Id: 1, OData__SolutionId: 'solution', OData__DocumentId: upload.document.id,
    OData__ContentId: upload.document.contentId, OData__Sha256: upload.document.sha256 };
  instance.request = async () => ({ Length: upload.document.size, ListItemAllFields: item });
  await instance.documentMetadata('solution', upload.document);
  await rejects(() => instance.writeDocument('solution', upload), /not writable: SolutionId/);
});
test('document schema HTTP failures surface before upload rather than guessing REST properties', async () => {
  let posts = 0;
  const instance = store({
    get: async () => ({ ok: false, status: 403, text: async () => 'Field metadata denied', headers: { get: () => 'schema-request' } }),
    post: async () => { posts++; }
  });
  instance.documentsUrl = '/sites/test/SIMDocuments'; instance.documentsType = 'SP.Data.SIMDocumentsItem';
  await rejects(() => instance.writeDocument('solution', documentContent()), /403.*Field metadata denied.*schema-request/);
  assert.strictEqual(posts, 0);
});
test('failed document upload surfaces SharePoint response and request ID', async () => {
  const instance = documentStore({ post: async () => ({
    ok: false, status: 413, text: async () => 'Too large', headers: { get: () => 'upload-request' }
  }) });
  instance.collection = async path => path.includes('/fields?') ? documentStorageFields() : [];
  await rejects(() => instance.writeDocument('solution', documentContent()), /413.*Too large.*upload-request/);
});
test('save acquires the destination lock before document writes and preserves failed locks', async () => {
  const instance = documentStore();
  const value = packageValue();
  const old = savedDefinition(solution()); old.definition.id = value.solution.id;
  const calls = [];
  instance.acquire = async () => { calls.push('acquire'); };
  instance.writeDocument = async () => { calls.push('document'); throw new Error('Interrupted upload'); };
  instance.releaseLock = async () => { calls.push('unlock'); };
  await rejects(() => instance.save(value.solution, old, value.contents), /Interrupted/);
  assert.deepStrictEqual(calls, ['acquire', 'document']);
  instance.acquire = async () => { throw new Error('Stale editor'); };
  calls.length = 0;
  await rejects(() => instance.save(value.solution, old, value.contents), /Stale editor/);
  assert.strictEqual(calls.length, 0);
});
test('successful document save orders immutable uploads before the draft and keeps ownership bindings', async () => {
  const instance = documentStore();
  const value = packageValue();
  const saved = savedDefinition(value.solution); saved.definition.documents = []; saved.bindings = [binding()];
  const calls = [];
  instance.acquire = async () => { calls.push('lock'); };
  instance.writeDocument = async () => { calls.push('document'); };
  instance.writeFile = async (url, definition) => { calls.push(definition.formatVersion ? 'draft' : 'resource'); };
  instance.releaseLock = async (id, token, properties) => {
    calls.push('unlock'); assert.strictEqual(properties.Bindings, undefined);
  };
  instance.load = async () => ({ ...saved, definition: value.solution });
  const result = await instance.save(value.solution, saved, value.contents);
  assert.deepStrictEqual(calls, ['lock', 'document', 'resource', 'draft', 'unlock']);
  assert.strictEqual(result.bindings[0].listId, listId);
});
test('changing package source requires a fresh sensitive-content export acknowledgement', () => {
  const Dialog = load('components/SolutionExportDialog').SolutionExportDialog;
  const dialog = new Dialog({ name: 'Example', sources: [{ key: 'draft', text: 'Draft' }, { key: 'current', text: 'Snapshot' }],
    error: '', onExport: () => {}, onCancel: () => {}, renderButton: managerHarness(solution()).button.bind(managerHarness(solution())) });
  dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); };
  dialog.state.reviewed = true;
  controlByLabel(dialog.render(), uiStrings.PackageSource).props.onChange({ currentTarget: { value: 'current' } });
  assert.strictEqual(dialog.state.reviewed, false);
});
test('publish rejects unavailable pinned documents before acquiring a publication lock', async () => {
  const instance = documentStore();
  const value = packageValue();
  let acquired = false;
  const saved = savedDefinition(value.solution);
  instance.readDefinition = async () => ({ definition: saved.definition, etag: saved.draftEtag, version: '1.0' });
  instance.documentContent = async () => { throw new Error('Historical content missing'); };
  instance.acquire = async () => { acquired = true; };
  await rejects(() => instance.publish(saved), /Historical content missing/);
  assert.strictEqual(acquired, false);
});
test('package export reads exact historical content IDs and fails instead of substituting latest', async () => {
  const instance = documentStore();
  const value = packageValue();
  const oldId = value.solution.documents[0].contentId;
  instance.documentContent = async (solutionId, document) => {
    assert.strictEqual(document.contentId, oldId); return value.contents[0].bytes;
  };
  const archive = await instance.packageContents(value.solution);
  assert.strictEqual(archive.contents[0].document.contentId, oldId);
  instance.documentContent = async () => { throw new Error('Pinned revision deleted'); };
  await rejects(() => instance.packageContents(value.solution), /Pinned revision deleted/);
});
test('package update clears release authority but retains verified local destination bindings', async () => {
  const instance = documentStore();
  const value = packageValue(); value.solution.releaseId = e.newId();
  const existing = savedDefinition(value.solution); existing.bindings = [binding()];
  let reset = 0;
  instance.load = async () => existing;
  instance.targetRegistry = async () => ({ value: undefined });
  instance.save = async (definition, stored, contents, captures, platformUploads, resetOnImport, preserveLocal) => {
    assert.strictEqual(definition.releaseId, '');
    assert.strictEqual(stored, existing); assert.strictEqual(stored.bindings[0].listId, listId);
    assert.strictEqual(contents, value.contents); assert.strictEqual(captures.length, 0);
    assert.strictEqual(resetOnImport, true); assert.strictEqual(preserveLocal, true); reset++; return stored;
  };
  await instance.importSolutionPackage(value, existing);
  assert.strictEqual(reset, 1);
  assert(value.solution.releaseId);
});
test('documents tab links never replace the manager page and locked actions stay disabled', async () => {
  const value = packageValue();
  const component = managerHarness(value.solution, { documentsReady: true, documentUrl: () => target + '/guide.pdf?web=1', publishedReleases: async () => [] });
  await component.setStored(savedDefinition(value.solution), '');
  await component.selectTab('documents');
  const html = require('react-dom/server').renderToStaticMarkup(component.render());
  assert(html.includes('target="_blank" rel="noopener noreferrer"'));
  assert(html.includes(uiStrings.DocumentNewVersion));
  component.state.stored.runId = 'locked';
  assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, true);
  assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.RemoveDocument).props.disabled, true);
  component.state.stored.runId = '';
  component.change(next => { next.notes = 'Unsaved'; });
  assert.strictEqual(buttonByLabel(component.renderDocuments(), uiStrings.UploadDocument).props.disabled, true);
});
test('new-document category dropdown contains exactly the approved choices', () => {
  const component = managerHarness(solution(), { documentsReady: true });
  const before = JSON.stringify(component.state.design);
  const control = controlByLabel(component.renderDocuments(), uiStrings.DocumentCategory);
  assert.strictEqual(control.type, 'select');
  const options = require('react').Children.toArray(control.props.children);
  const values = options.map(option => option.props.value);
  assert.deepStrictEqual(values, ['', 'Requirements', 'Architecture and Design', 'Technical Specification',
    'Configuration Guide', 'User Guide', 'Training', 'Meeting Notes', 'Status Report', 'Lessons Learned', 'Other']);
  assert.strictEqual(options[0].props.value, '');
  assert.strictEqual(options[0].props.children, uiStrings.DocumentCategoryNone);
  control.props.onChange({ currentTarget: { value: 'Requirements' } });
  assert.strictEqual(component.state.documentCategory, 'Requirements');
  assert.strictEqual(JSON.stringify(component.state.design), before);
  component.state.busy = true;
  assert(controlByLabel(component.renderDocuments(), uiStrings.DocumentCategory).props.disabled);
  component.state.busy = false; component.state.stored = savedDefinition(component.state.design); component.state.stored.runId = 'locked';
  assert(controlByLabel(component.renderDocuments(), uiStrings.DocumentCategory).props.disabled);
});
test('document uploads use the chosen category while new revisions keep legacy category metadata', async () => {
  for (const replacing of [false, true]) {
    const value = packageValue(); value.solution.documents[0].category = 'Legacy Custom Category';
    const calls = [];
    const component = managerHarness(value.solution, { documentsReady: true, uploadDocument: async (...args) => {
      calls.push(args); return savedDefinition(value.solution);
    } });
    component.state.stored = savedDefinition(value.solution);
    component.state.documentCategory = 'Status Report'; component.state.documentDescription = 'New upload description';
    component.replacingDocumentId = replacing ? value.solution.documents[0].id : '';
    component.readBytes = async () => value.contents[0].bytes;
    component.readDocumentUpload({ currentTarget: { files: [{ name: 'Guide.docx' }], value: 'selected-file' } });
    await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(calls.length, 1, component.state.error);
    assert.strictEqual(calls[0][3], replacing ? 'Legacy Custom Category' : 'Status Report');
    assert.strictEqual(calls[0][4], replacing ? value.solution.documents[0].description : 'New upload description');
    assert.strictEqual(calls[0][5], replacing ? value.solution.documents[0].id : '');
    assert.strictEqual(component.state.error, '');
    assert.strictEqual(component.state.busy, false);
  }
});
test('custom and removed document categories remain visible and survive JSON and complete-package transfers', async () => {
  for (const category of ['Legacy Custom Category', 'Test Plan']) {
    const value = packageValue(); value.solution.documents[0].category = category;
    const component = managerHarness(value.solution, { documentsReady: true, documentUrl: () => target + '/guide.docx' });
    const html = require('react-dom/server').renderToStaticMarkup(component.renderDocuments());
    assert(html.includes(category));
    const parsed = e.parseSolution(JSON.stringify(value.solution));
    assert.strictEqual(parsed.documents[0].category, category);
    const imported = await packages.importPackage(await packages.exportPackage(value));
    assert.strictEqual(imported.solution.documents[0].category, category);
  }
});
test('package review requires separate acknowledgement and exact name, then imports without provisioning', async () => {
  const value = packageValue();
  let imported = 0;
  const component = managerHarness(undefined, {
    documentsReady: true, importSolutionPackage: async incoming => { imported++; assert.strictEqual(incoming, value); return savedDefinition(incoming.solution); }
  });
  component.state.pendingPackage = value;
  assert.strictEqual(component.editable(), false);
  assert.strictEqual(buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.disabled, true);
  const confirmation = controlByLabel(component.renderPackageReview(), uiStrings.PackageConfirmName);
  const packageHtml = require('react-dom/server').renderToStaticMarkup(component.renderPackageReview());
  assert(packageHtml.includes('class="sim-required-name"'));
  assert(packageHtml.includes('<strong>' + value.solution.name + '</strong>'));
  assert.strictEqual(confirmation.props.disabled, false);
  confirmation.props.onChange({ currentTarget: { value: value.solution.name } });
  component.state.packageReviewed = true;
  const button = buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport);
  assert.strictEqual(button.props.disabled, false);
  await button.props.onClick();
  assert.strictEqual(imported, 1); assert.strictEqual(component.state.pendingPackage, undefined);
  assert.strictEqual(component.state.tab, 'documents');
});
test('package import accepts outer whitespace but still requires matching internal spacing and explicit review', async () => {
  const value = packageValue(); value.solution.name = ' ' + value.solution.name + ' ';
  let imported = 0;
  const component = managerHarness(undefined, { documentsReady: true,
    importSolutionPackage: async incoming => { imported++; return savedDefinition(incoming.solution); } });
  component.state.pendingPackage = value; component.state.packageConfirmation = value.solution.name.trim();
  assert(buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.disabled);
  component.state.packageReviewed = true;
  assert(!buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.disabled);
  component.state.packageConfirmation = value.solution.name.trim().replace(' ', '  ');
  assert(buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.disabled);
  component.state.packageConfirmation = value.solution.name.trim();
  await buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.onClick();
  assert.strictEqual(imported, 1); assert.strictEqual(component.state.stored.definition.name, value.solution.name);
});
test('cancelling package review leaves the destination and current draft unchanged', () => {
  const value = packageValue();
  const component = managerHarness(value.solution);
  const original = component.state.design;
  component.state.pendingPackage = value;
  buttonByLabel(component.renderPackageReview(), uiStrings.CancelPackageImport).props.onClick();
  assert.strictEqual(component.state.design, original);
  assert.strictEqual(component.state.pendingPackage, undefined);
});
test('packages containing documents cannot be confirmed until manager Documents storage exists', () => {
  const value = packageValue();
  const component = managerHarness(undefined);
  component.state.pendingPackage = value; component.state.packageReviewed = true; component.state.packageConfirmation = value.solution.name;
  assert.strictEqual(buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport).props.disabled, true);
});
test('published release readers reject foreign identities and malformed release IDs', async () => {
  const instance = documentStore();
  const definition = solution(); const saved = savedDefinition(definition); const releaseId = e.newId();
  instance.readDefinition = async () => ({ definition: { ...definition, id: e.newId(), releaseId } });
  await rejects(() => instance.publishedDefinition(saved, releaseId), /identity mismatch/);
  await rejects(() => instance.publishedDefinition(saved, '../bad'), /Invalid/);
});
test('ZIP selection stages review without server writes and detects locked destinations', async () => {
  const value = packageValue();
  const bytes = await packages.exportPackage(value);
  for (const locked of [false, true]) {
    const existing = savedDefinition(value.solution); existing.runId = locked ? 'interrupted' : '';
    let writes = 0;
    const component = managerHarness(undefined, {
      listSolutions: async () => [{ Id: 1, SolutionId: value.solution.id }],
      load: async () => existing, save: async () => { writes++; }, importSolutionPackage: async () => { writes++; }
    });
    component.readBytes = async () => bytes;
    let operation;
    component.perform = action => { operation = action(); };
    const input = { files: [{ name: 'solution.zip' }], value: 'selected' };
    component.readPackageUpload({ currentTarget: input });
    if (locked) { await rejects(() => operation, /locked/i); }
    else {
      await operation;
      assert.strictEqual(component.state.pendingPackage.solution.id, value.solution.id);
      assert.strictEqual(component.state.packageExisting, existing);
    }
    assert.strictEqual(writes, 0); assert.strictEqual(input.value, '');
  }
});
test('existing managers connect without Documents storage and detect unrelated document libraries', async () => {
  const instance = store();
  const lists = [
    { Title: 'SIMSolutions', BaseTemplate: 100 }, { Title: 'SIMDefinitions', BaseTemplate: 101 }, { Title: 'SIMRuns', BaseTemplate: 100 }
  ].map(value => ({ ...value, Description: '[SPS-SIM:1:SIM] owned', EnableVersioning: true,
    RootFolder: { ServerRelativeUrl: '/sites/test/' + value.Title }, ListItemEntityTypeFullName: 'SP.Data.Item' }));
  instance.lists = async () => lists;
  assert.strictEqual(await instance.connect(), true); assert.strictEqual(instance.documentsReady, false);
  lists.push({ ...lists[1], Title: 'SIMDocuments', Description: 'Unrelated files' });
  await rejects(() => instance.connect(), /Documents storage/);
  lists[3].Description = '[SPS-SIM:1:SIM] owned';
  assert.strictEqual(await instance.connect(), true); assert.strictEqual(instance.documentsReady, true);
});

const typedOptions = [
  ['DateTime', 'dateTimeFormat', 'dateOnly'], ['DateTime', 'dateTimeFormat', 'dateTime'],
  ['User', 'userSelectionMode', 'peopleOnly'], ['User', 'userSelectionMode', 'peopleAndGroups'],
  ['Note', 'noteTextMode', 'plainText'], ['Note', 'noteTextMode', 'richText'], ['Note', 'noteTextMode', 'enhancedRichText']
];
function typedField(type, property, value) {
  const definition = field('Details', type); definition[property] = value;
  return definition;
}
function typedPlan(definition, currentOptions, count = 0) {
  const design = solution(); design.resources[0].fields = [definition];
  const actual = live(); actual.itemCount = count;
  actual.fields = [{ ...liveField(definition), ...currentOptions }];
  const owned = binding(); owned.fields[definition.id] = { id: fieldId, name: definition.internalName };
  return { plan: e.makePlan(design, target, [actual], [owned], false), design, actual, owned };
}
test('all supported type-specific options validate and roundtrip through portable JSON', () => {
  for (const [type, property, value] of typedOptions) {
    const design = solution(); design.resources[0].fields = [typedField(type, property, value)];
    assert.strictEqual(e.parseSolution(JSON.stringify(design)).resources[0].fields[0][property], value);
    assert.strictEqual(e.parseResource(JSON.stringify(design.resources[0])).fields[0][property], value);
  }
});
test('complete ZIP export and reviewed-import data retain every type-specific field setting', async () => {
  const design = solution();
  design.resources[0].fields = typedOptions.map(([type, property, value], index) => {
    const definition = field('Option' + index, type); definition[property] = value;
    return definition;
  });
  const imported = await packages.importPackage(await packages.exportPackage({ solution: design, contents: [] }));
  assert.strictEqual(JSON.stringify(imported.solution.resources[0].fields), JSON.stringify(design.resources[0].fields));
  assert.strictEqual(imported.contents.length, 0);
});
test('type-specific settings reject invalid values and properties on incompatible column types', () => {
  for (const [type, property, value] of typedOptions) {
    const resource = e.blankResource();
    for (const invalid of ['invalid', null, 0, true]) {
      resource.fields = [typedField(type, property, invalid)];
      assert.throws(() => e.validateResource(resource), /Date format|Person\/group selection|Text mode/);
    }
    resource.fields = [typedField('Text', property, value)];
    assert.throws(() => e.validateResource(resource), /only supported/);
  }
});
test('field XML creates both date formats, both principal modes and all three note formats', () => {
  for (const [type, property, value] of typedOptions) {
    const xml = e.fieldXml(typedField(type, property, value));
    const schema = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    if (type === 'DateTime') { assert.strictEqual(schema.getAttribute('Format'), value === 'dateOnly' ? 'DateOnly' : 'DateTime'); }
    if (type === 'User') { assert.strictEqual(schema.getAttribute('UserSelectionMode'), value === 'peopleOnly' ? 'PeopleOnly' : 'PeopleAndGroups'); }
    if (type === 'Note') {
      assert.strictEqual(schema.getAttribute('RichText'), value === 'plainText' ? 'FALSE' : 'TRUE');
      assert.strictEqual(schema.getAttribute('RichTextMode'), value === 'enhancedRichText' ? 'FullHtml' : 'Compatible');
      assert.strictEqual(schema.getAttribute('RestrictedMode'), value === 'enhancedRichText' ? 'FALSE' : 'TRUE');
      assert.strictEqual(schema.getAttribute('AppendOnly'), 'FALSE');
    }
  }
});
test('omitted type-specific options preserve legacy live settings and creation behavior', async () => {
  for (const [type, property, value] of [['DateTime', 'dateTimeFormat', 'dateOnly'], ['User', 'userSelectionMode', 'peopleAndGroups'], ['Note', 'noteTextMode', 'enhancedRichText']]) {
    const definition = field('Details', type);
    const { plan, design, owned } = typedPlan(definition, { [property]: value });
    assert.strictEqual(plan.operations.length, 0); assert.strictEqual(plan.blockers.length, 0);
    const instance = store(); instance.assertClaim = async () => {};
    let update;
    instance.request = async (url, method, json) => {
      if (!method) { return { Indexed: false, EnforceUniqueValues: false }; }
      update = JSON.parse(json);
    };
    await instance.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: definition.id }, design, [owned]);
    for (const name of ['DisplayFormat', 'SelectionMode', 'SchemaXml', 'RichText', 'RestrictedMode']) {
      assert.strictEqual(Object.prototype.hasOwnProperty.call(update, name), false);
    }
    const xml = e.fieldXml(definition);
    if (type === 'Note') { assert(xml.includes('RichText="FALSE"')); }
    else { assert(!xml.includes(' Format=') && !xml.includes(' UserSelectionMode=')); }
  }
});
test('comparison detects and labels type-option changes, then converges when live settings match', () => {
  for (const [type, property, value] of typedOptions) {
    const different = typedOptions.filter(option => option[0] === type && option[2] !== value)[0][2];
    const definition = typedField(type, property, value);
    const { plan } = typedPlan(definition, { [property]: different });
    assert.strictEqual(plan.blockers.length, 0);
    assert.strictEqual(plan.operations.length, 1); assert.strictEqual(plan.operations[0].action, 'updateField');
    assert(/date format:|selection:|text mode:/.test(plan.operations[0].label));
    assert.strictEqual(typedPlan(definition, { [property]: value }).plan.operations.length, 0);
  }
});
test('comparison blocks unreadable explicit settings rather than treating missing metadata as a default', () => {
  for (const [type, property, value] of typedOptions) {
    const { plan } = typedPlan(typedField(type, property, value), { [property]: undefined });
    assert(plan.issues.some(issue => issue.code === 'metadata' && /type-specific/.test(issue.message)));
  }
});
test('populated content blocks note-format migrations and narrowing group selection but allows widening', () => {
  for (const mode of ['plainText', 'richText', 'enhancedRichText']) {
    for (const previous of ['plainText', 'richText', 'enhancedRichText'].filter(value => value !== mode)) {
      const { plan } = typedPlan(typedField('Note', 'noteTextMode', mode), { noteTextMode: previous }, 1);
      assert(plan.issues.some(issue => issue.code === 'formatting'));
    }
  }
  assert(typedPlan(typedField('User', 'userSelectionMode', 'peopleOnly'), { userSelectionMode: 'peopleAndGroups' }, 1).plan.issues.some(issue => issue.code === 'selection'));
  assert.strictEqual(typedPlan(typedField('User', 'userSelectionMode', 'peopleAndGroups'), { userSelectionMode: 'peopleOnly' }, 1).plan.blockers.length, 0);
  const date = typedPlan(typedField('DateTime', 'dateTimeFormat', 'dateOnly'), { dateTimeFormat: 'dateTime' }, 1).plan;
  assert.strictEqual(date.blockers.length, 0); assert(date.warnings.some(value => /stored timestamps are not migrated/.test(value)));
});
async function inventoryColumn(type, properties = {}) {
  const instance = store();
  instance.lists = async () => [{ Id: listId, Title: 'WFM Requests', BaseTemplate: 100, EnableVersioning: true,
    RootFolder: { ServerRelativeUrl: '/sites/test/Lists/WFMRequests' }, Description: '', ItemCount: 0 }];
  instance.collection = async url => url.endsWith('/fields') ? [{
    Id: fieldId, InternalName: 'Details', Title: 'Details', TypeAsString: type, Required: false, Indexed: false,
    EnforceUniqueValues: false, ReadOnlyField: false, Hidden: false, FromBaseType: false, ...properties
  }] : [];
  return { instance, resource: (await instance.inventory())[0] };
}
test('inventory reads derived REST date/person modes and schema-only fallbacks without defaulting unknown values', async () => {
  for (const [type, property, value] of typedOptions.filter(option => option[0] !== 'Note')) {
    const rawProperty = type === 'DateTime' ? 'DisplayFormat' : 'SelectionMode';
    const rawValue = value === 'dateOnly' || value === 'peopleOnly' ? 0 : 1;
    const result = await inventoryColumn(type, { [rawProperty]: rawValue });
    assert.strictEqual(result.resource.fields[0][property], value);
    const schema = await inventoryColumn(type, { SchemaXml: e.fieldXml(typedField(type, property, value)) });
    assert.strictEqual(schema.resource.fields[0][property], value);
    const missing = await inventoryColumn(type);
    assert.strictEqual(missing.resource.fields[0][property], undefined);
    const invalid = await inventoryColumn(type, { [rawProperty]: 99 });
    assert.strictEqual(invalid.resource.fields[0][property], undefined);
  }
});
test('inventory distinguishes plain, compatible and full HTML note schemas and rejects unsupported modes', async () => {
  for (const mode of ['plainText', 'richText', 'enhancedRichText']) {
    const result = await inventoryColumn('Note', { SchemaXml: e.fieldXml(typedField('Note', 'noteTextMode', mode)) });
    assert.strictEqual(result.resource.fields[0].noteTextMode, mode);
  }
  for (const schema of [
    '<Field Type="Note" />', '<Field Type="Note" RichText="TRUE" RichTextMode="ThemeHtml" />',
    '<Field Type="Note" RichText="TRUE" RichTextMode="FullHtml" RestrictedMode="TRUE" />'
  ]) {
    const result = await inventoryColumn('Note', { SchemaXml: schema });
    assert.strictEqual(result.resource.fields[0].noteTextMode, undefined);
  }
  const plain = await inventoryColumn('Note', { RichText: false });
  assert.strictEqual(plain.resource.fields[0].noteTextMode, 'plainText');
});
test('SharePoint field schemas accept CDATA display content without treating literal markup as dependency references', async () => {
  const schema = '<Field Type="Note" Name="Details" RichText="TRUE" RichTextMode="FullHtml"><Default><![CDATA[' +
    '<p>A & B</p><FieldRef Name="NotAReference" />]]></Default><FieldRefs><FieldRef Name="ActualReference" /></FieldRefs></Field>';
  const result = await inventoryColumn('Note', { SchemaXml: schema });
  assert.strictEqual(result.resource.fields[0].noteTextMode, 'enhancedRichText');
  assert.deepStrictEqual(Array.from(result.resource.fields[0].references), ['ActualReference']);
});
test('schema inspection fails closed with field and list identities instead of exposing XML or skipping malformed entries', async () => {
  const marker = 'RAW-XML-MUST-NOT-BE-SHOWN';
  for (const schema of ['<!DOCTYPE Field [<!ENTITY x "' + marker + '">]><Field />',
    '<!ENTITY x "' + marker + '"><Field />', '<?xml version="1.0"?><Field />',
    '<Field><![CDATA[' + marker + '</Field>']) {
    await assert.rejects(() => inventoryColumn('Note', { SchemaXml: schema }), error => {
      assert(error.message.includes('list/library "WFM Requests" (' + listId + ')'));
      assert(error.message.includes('field "Details" (' + fieldId + ')'));
      assert(error.message.includes('malformed field/view XML')); assert(!error.message.includes(marker));
      return true;
    });
  }
});
test('view inspection accepts CDATA values and reports the exact list and view on malformed XML', async () => {
  const s = store(); let query = '<Where><Eq><FieldRef Name="Title" /><Value Type="Text"><![CDATA[A & B]]></Value></Eq></Where>';
  s.lists = async () => [{ Id: listId, Title: 'WFM Requests', BaseTemplate: 100, RootFolder: { ServerRelativeUrl: '/sites/test/Lists/Requests' } }];
  s.collection = async url => url.endsWith('/fields') ? [] : [{ Id: viewId, Title: 'My View', RowLimit: 30, ViewQuery: query, DefaultView: false }];
  s.request = async () => ({ Items: { results: ['Title'] } });
  const resources = await s.inventory();
  assert.deepStrictEqual(Array.from(resources[0].views[0].references), ['Title']);
  query = '<!DOCTYPE Query><Where />';
  await assert.rejects(() => s.inventory(), error => {
    assert(error.message.includes('list/library "WFM Requests"')); assert(error.message.includes('view "My View" (' + viewId + ')'));
    return true;
  });
});
test('comparison normalizes escaped and CDATA text identically while still rejecting XML declarations', () => {
  const value = content => '<Where><Eq><FieldRef Name="Title" /><Value Type="Text">' + content + '</Value></Eq></Where>';
  assert.strictEqual(e.normalizeCaml(value('<![CDATA[A & B]]>')), e.normalizeCaml(value('A &amp; B')));
  assert.strictEqual(e.normalizeCaml(value('A<![CDATA[ & ]]><![CDATA[B]]>')), e.normalizeCaml(value('A &amp; B')));
  assert.notStrictEqual(e.normalizeCaml(value('<![CDATA[A & C]]>')), e.normalizeCaml(value('A &amp; B')));
  for (const xml of ['<!DOCTYPE Query>', '<!ENTITY x "x">', '<?instruction x?>', '<![CDATA[unfinished']) {
    assert.throws(() => e.normalizeCaml(xml), /declarations and entities/);
  }
});
test('capture retains supported type settings and reports missing settings without inventing defaults', async () => {
  for (const [type, property, value] of typedOptions) {
    const instance = store();
    const definition = typedField(type, property, value);
    const actual = live(); actual.fields = [{ ...liveField(definition), [property]: value }];
    instance.inventory = async () => [actual];
    const result = await instance.captureResource(solution(), listId, []);
    assert.strictEqual(result.resource.fields[0][property], value);
    delete actual.fields[0][property];
    const missing = await instance.captureResource(solution(), listId, []);
    assert.strictEqual(missing.resource.fields[0][property], undefined);
    assert(missing.warnings.some(warning => /Type-specific settings/.test(warning)));
  }
});
test('date and person REST updates send exact native enum values and derived field metadata', async () => {
  for (const [type, property, value] of typedOptions.filter(option => option[0] !== 'Note')) {
    const definition = typedField(type, property, value);
    const { design, owned } = typedPlan(definition, { [property]: value });
    const instance = store(); instance.assertClaim = async () => {};
    let update;
    instance.request = async (url, method, json) => {
      if (!method) { return { Indexed: false, EnforceUniqueValues: false }; }
      update = JSON.parse(json);
    };
    await instance.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: definition.id }, design, [owned]);
    assert.strictEqual(update.__metadata.type, type === 'User' ? 'SP.FieldUser' : 'SP.FieldDateTime');
    assert.strictEqual(update[type === 'User' ? 'SelectionMode' : 'DisplayFormat'], value === 'dateOnly' || value === 'peopleOnly' ? 0 : 1);
    assert.strictEqual(update.SchemaXml, undefined);
  }
});
test('note updates preserve unrelated schema, defaults and append settings before applying normal metadata', async () => {
  for (const mode of ['plainText', 'richText', 'enhancedRichText']) {
    const definition = typedField('Note', 'noteTextMode', mode); definition.title = 'New display'; definition.description = 'New help'; definition.defaultValue = 'Updated default';
    const { design, owned } = typedPlan(definition, { noteTextMode: mode });
    const instance = store(); instance.assertClaim = async () => {};
    const updates = [];
    instance.request = async (url, method, json) => {
      if (!method) { return { Indexed: false, EnforceUniqueValues: false,
        SchemaXml: '<Field Type="Note" ID="{' + fieldId + '}" Name="Details" DisplayName="Old display" NumLines="12" AppendOnly="TRUE" RichText="TRUE" RichTextMode="FullHtml"><Default>a &amp; b</Default></Field>' }; }
      updates.push(JSON.parse(json));
    };
    await instance.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: definition.id }, design, [owned]);
    assert.strictEqual(updates.length, 2);
    const schema = new DOMParser().parseFromString(updates[0].SchemaXml, 'text/xml').documentElement;
    assert.strictEqual(schema.getAttribute('AppendOnly'), 'TRUE'); assert.strictEqual(schema.getAttribute('NumLines'), '12');
    assert.strictEqual(schema.getAttribute('ID'), '{' + fieldId + '}');
    assert.strictEqual(schema.getElementsByTagName('Default')[0].textContent, 'a & b');
    assert.strictEqual(schema.getAttribute('RichTextMode'), mode === 'enhancedRichText' ? 'FullHtml' : 'Compatible');
    assert.strictEqual(schema.getAttribute('RichText'), mode === 'plainText' ? 'FALSE' : 'TRUE');
    assert.strictEqual(updates[1].Title, 'New display'); assert.strictEqual(updates[1].Description, 'New help');
    assert.strictEqual(updates[1].DefaultValue, 'Updated default'); assert.strictEqual(updates[1].SchemaXml, undefined);
  }
});
test('note updates fail explicitly without writes when the live schema is absent, invalid or contains declarations', async () => {
  const definition = typedField('Note', 'noteTextMode', 'enhancedRichText');
  const { design, owned } = typedPlan(definition, { noteTextMode: 'plainText' });
  for (const schema of [undefined, '<NotAField />', '<Field /><Field />', '<!DOCTYPE Field><Field />']) {
    const instance = store(); instance.assertClaim = async () => {};
    let writes = 0;
    instance.request = async (url, method) => {
      if (!method) { return { Indexed: false, EnforceUniqueValues: false, SchemaXml: schema }; }
      writes++;
    };
    await rejects(() => instance.executeOperation({ action: 'updateField', resourceId: 'requests', objectId: definition.id }, design, [owned]), /schema|XML/i);
    assert.strictEqual(writes, 0);
  }
});
test('type-specific changes survive history restore and remain draft-only', async () => {
  const instance = store(); const old = solution();
  old.resources[0].fields = [typedField('Note', 'noteTextMode', 'richText')];
  const current = e.clone(old); current.resources[0].fields[0].noteTextMode = 'plainText';
  instance.save = async definition => savedDefinition(definition);
  const restored = await instance.restore(savedDefinition(current), old);
  assert.strictEqual(restored.definition.resources[0].fields[0].noteTextMode, 'richText');
  assert.strictEqual(restored.definition.releaseId, '');
});
test('designer exposes only relevant controls, uses descriptive type labels and clears stale options on type changes', () => {
  const component = newColumnHarness();
  for (const [type, property, value] of typedOptions) {
    editColumn(component, uiStrings.FieldType, type);
    const label = type === 'DateTime' ? uiStrings.DateFormat : type === 'User' ? uiStrings.PersonGroupSelection : uiStrings.NoteTextMode;
    editColumn(component, label, value);
    assert.strictEqual(component.resource().fields[0][property], value);
    const html = require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource()));
    assert(html.includes(uiStrings.PersonOrGroup)); assert(html.includes(uiStrings.MultilineText));
    for (const other of ['dateTimeFormat', 'userSelectionMode', 'noteTextMode'].filter(name => name !== property)) {
      assert.strictEqual(component.resource().fields[0][other], undefined);
    }
    editColumn(component, label, '');
    assert.strictEqual(Object.prototype.hasOwnProperty.call(component.resource().fields[0], property), false);
  }
  editColumn(component, uiStrings.FieldType, 'Text');
  const html = require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource()));
  assert(!html.includes(uiStrings.DateFormat)); assert(!html.includes(uiStrings.PersonGroupSelection)); assert(!html.includes(uiStrings.NoteTextMode));
});
test('legacy field options show unmanaged until selected and disabled controls cannot change drafts', () => {
  for (const [type, label] of [['DateTime', uiStrings.DateFormat], ['User', uiStrings.PersonGroupSelection], ['Note', uiStrings.NoteTextMode]]) {
    const design = solution(); const definition = field('Details', type); design.resources[0].fields = [definition];
    const component = managerHarness(design); component.state.resourceId = 'requests'; component.state.fieldId = definition.id;
    assert.strictEqual(controlByLabel(component.renderColumns(component.resource()), label).props.value, '');
    for (const locked of [false, true]) {
      component.state.busy = !locked; component.state.stored = { ...savedDefinition(design), runId: locked ? 'lock' : '' };
      const control = controlByLabel(component.renderColumns(component.resource()), label);
      assert.strictEqual(control.props.disabled, true);
      const before = JSON.stringify(component.state.design); control.props.onChange({ currentTarget: { value: 'dateOnly' } });
      assert.strictEqual(JSON.stringify(component.state.design), before);
    }
  }
});
test('post-apply verification rejects ignored type-specific writes and never marks the release applied', async () => {
  for (const [type, property, value] of typedOptions) {
    const h = executionHarness();
    h.actual.description = '';
    const definition = typedField(type, property, value);
    const previous = typedOptions.filter(option => option[0] === type && option[2] !== value)[0][2];
    h.stored.definition.resources[0].fields = [definition];
    h.stored.bindings[0].fields[definition.id] = { id: fieldId, name: definition.internalName };
    h.actual.fields = [{ ...liveField(definition), [property]: previous }];
    const approved = e.makePlan(h.stored.definition, target, [h.actual], h.stored.bindings, false);
    h.s.compare = async () => approved; h.s.executeOperation = async () => {};
    await rejects(() => h.s.apply(h.stored, approved, false, approved.solution.name, () => {}), /verification found differences/);
    assert(!h.events.some(event => event.startsWith('release:')));
  }
});

test('generated column names remove unsafe characters and preserve display labels across punctuation-heavy inputs', () => {
  for (const [label, expected] of [
    ['Start/End Date', 'startEndDate'], ['Owner\\Group', 'ownerGroup'], ['Cycle-ID', 'cycleId'],
    ['Amount ($)', 'amount'], ['Email@Address', 'emailAddress'], ['First_Name', 'firstName'],
    ["Manager's Approval", 'managerSApproval'], ['A/B:C?D*E<F>G|H', 'aBCDEFGH'],
    ['123 Name', 'column123Name'], ['---', 'column'], ['\u65e5\u4ed8', 'column'], ['Title', 'columnTitle'],
    ['ID', 'columnId'], ['Content Type ID', 'columnContentTypeId'], ['Created', 'columnCreated']
  ]) {
    assert.strictEqual(e.suggestedFieldName(label), expected);
    const component = newColumnHarness();
    editColumn(component, uiStrings.DisplayName, label);
    assert.strictEqual(component.resource().fields[0].title, label);
    assert.strictEqual(component.resource().fields[0].internalName, expected);
    e.validateSolution(component.state.design);
    assert(!require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource())).includes(uiStrings.InternalNameInvalid));
  }
});
test('generated names remain valid and unique at the 32-character limit and multi-digit suffix boundary', () => {
  const label = 'A'.repeat(60);
  const existing = [e.suggestedFieldName(label)];
  for (let index = 2; index <= 100; index++) {
    const suggestion = e.suggestedFieldName(label, existing.map(value => value.toUpperCase()));
    assert.strictEqual(e.fieldInternalNameIssue(suggestion), '');
    assert.strictEqual(suggestion.length, 32);
    assert(suggestion.endsWith(String(index)));
    assert(!existing.includes(suggestion)); existing.push(suggestion);
  }
});
test('new field placeholders and repeated sanitized display names receive unique internal names', () => {
  const component = newColumnHarness();
  buttonByLabel(component.renderColumns(component.resource()), uiStrings.AddField).props.onClick();
  buttonByLabel(component.renderColumns(component.resource()), uiStrings.AddField).props.onClick();
  assert.strictEqual(component.resource().fields.map(value => value.internalName).join(), 'newField,newField2,newField3');
  for (const definition of component.resource().fields.slice()) {
    component.state.fieldId = definition.id;
    editColumn(component, uiStrings.DisplayName, 'Owner/Group');
  }
  assert.strictEqual(component.resource().fields.map(value => value.internalName).join(), 'ownerGroup,ownerGroup2,ownerGroup3');
  const secondId = component.resource().fields[1].id;
  component.state.fieldId = secondId; editColumn(component, uiStrings.DisplayName, 'Owner/Team');
  assert.strictEqual(component.resource().fields[1].internalName, 'ownerTeam');
  e.validateSolution(component.state.design);
});
test('sanitized generated renames update CAML and lookup references without touching another column', () => {
  const component = newColumnHarness();
  const other = field('Code'); other.internalName = 'code'; component.resource().fields.push(other);
  component.resource().views = [{ id: 'main', title: 'Main', fields: ['newField', 'code'], rowLimit: 100,
    query: '<OrderBy><FieldRef Name="newField" /><FieldRef Name="code" /></OrderBy>' }];
  const target = e.blankResource(); target.id = 'approvals'; target.name = 'Approvals'; target.url = 'Lists/WFMApprovals';
  const lookup = field('Source', 'Lookup'); lookup.lookupResourceId = 'requests'; lookup.lookupField = 'newField'; target.fields = [lookup];
  component.state.design.resources.push(target);
  editColumn(component, uiStrings.DisplayName, 'Code/');
  assert.strictEqual(component.resource().fields[0].internalName, 'code2');
  assert.strictEqual(component.resource().views[0].fields.join(), 'code2,code');
  assert(component.resource().views[0].query.includes('Name="code2"'));
  assert(component.resource().views[0].query.includes('Name="code"'));
  assert.strictEqual(component.state.design.resources[1].fields[0].lookupField, 'code2');
  e.validateSolution(component.state.design);
});
test('manual internal-name errors are visible immediately and suggested repairs clear them', () => {
  const component = newColumnHarness();
  component.resource().fields.push(field('Taken'));
  for (const [value, warning] of [
    ['a/b', uiStrings.InternalNameInvalid], ['1name', uiStrings.InternalNameInvalid], ['x'.repeat(33), uiStrings.InternalNameInvalid],
    ['Title', uiStrings.InternalNameReserved], ['taken', uiStrings.InternalNameDuplicate]
  ]) {
    editColumn(component, uiStrings.InternalName, value);
    assert.strictEqual(component.resource().fields[0].internalName, value);
    const html = require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource()));
    assert(html.includes('role="alert"')); assert(html.includes(warning));
    buttonByLabel(component.renderColumns(component.resource()), uiStrings.UseSuggestedInternalName).props.onClick();
    assert.strictEqual(component.resource().fields[0].internalName, 'newField');
    assert(!require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource())).includes(warning));
  }
});
test('sanitizing display-name suggestions never rewrites explicit or bound internal names', () => {
  for (const bound of [false, true]) {
    const component = newColumnHarness();
    editColumn(component, uiStrings.InternalName, 'customName');
    if (bound) {
      component.state.stored = savedDefinition(component.state.design);
      const owned = binding(); owned.fields[component.state.fieldId] = { id: fieldId, name: 'customName' };
      component.state.stored.bindings = [owned];
    }
    editColumn(component, uiStrings.DisplayName, 'Owner/Group');
    assert.strictEqual(component.resource().fields[0].internalName, 'customName');
    assert.strictEqual(component.resource().fields[0].title, 'Owner/Group');
  }
});
test('generated reserved-name avoidance uses the same restrictions as save validation', () => {
  for (const name of ['ID', 'GUID', 'ContentType', 'ContentTypeId', 'Attachments', 'Created', 'Modified', 'Author', 'Editor',
    'FileRef', 'FileLeafRef', 'FSObjType', 'Title']) {
    assert.strictEqual(e.fieldInternalNameIssue(name), 'reserved');
    assert.strictEqual(e.fieldInternalNameIssue(e.suggestedFieldName(name)), '');
  }
});

test('selected resource editor has one scoped visual surface without changing the draft when switching resources', async () => {
  const design = solution();
  const library = e.blankResource(); library.id = 'documents'; library.name = 'Documents'; library.kind = 'library'; library.url = 'WFMDocuments';
  design.resources.push(library);
  const component = managerHarness(design);
  const before = JSON.stringify(component.state.design);
  const render = () => require('react-dom/server').renderToStaticMarkup(component.renderResources());
  assert(render().includes('sim-resource-workspace'));
  assert(!render().includes('sim-resource-editor'));
  for (const resource of design.resources) {
    await component.selectResource(resource.id);
    const html = render();
    assert.strictEqual((html.match(/class="sim-editor sim-resource-editor"/g) || []).length, 1);
    assert.strictEqual(component.resource().id, resource.id);
    assert(buttonByLabel(component.renderResources(), e.resourceTitle(design, resource)));
    assert.strictEqual(JSON.stringify(component.state.design), before);
  }
  buttonByLabel(component.renderResources(), uiStrings.RemoveResource + ': WFM Documents').props.onClick();
  assert(!render().includes('sim-resource-editor'));
});

test('selected column has a scoped connected editor and switching columns preserves the draft', () => {
  const component = removalHarness();
  const before = JSON.stringify(component.state.design);
  const render = () => require('react-dom/server').renderToStaticMarkup(component.renderColumns(component.resource()));
  assert(render().includes('sim-column-workspace'));
  assert.strictEqual((render().match(/class="sim-grid sim-column-editor"/g) || []).length, 1);
  for (const field of component.resource().fields) {
    buttonByLabel(component.renderColumns(component.resource()), field.title + ' (' + field.type + ')').props.onClick();
    assert.strictEqual(component.state.fieldId, field.id);
    const editor = require('react').Children.toArray(
      require('react').Children.toArray(component.renderColumns(component.resource()).props.children)
        .filter(child => child.props && child.props.className === 'sim-split sim-column-workspace')[0].props.children
    ).filter(child => child.props && child.props.className === 'sim-grid sim-column-editor')[0];
    assert.strictEqual(controlByLabel(editor, uiStrings.DisplayName).props.value, field.title);
    assert.strictEqual(JSON.stringify(component.state.design), before);
  }
  component.state.fieldId = '';
  assert(!render().includes('sim-column-editor'));
  assert(render().includes(uiStrings.SelectColumn));
  const views = require('react-dom/server').renderToStaticMarkup(component.renderViews(component.resource()));
  assert(!views.includes('sim-column-workspace'));
  assert(!views.includes('sim-column-editor'));
});

test('adoption appears once directly after resource settings and before all column and view disclosures', () => {
  const component = removalHarness();
  const html = require('react-dom/server').renderToStaticMarkup(component.renderResources());
  const summaries = [uiStrings.ResourceSettings, uiStrings.Adopt, uiStrings.BuiltInColumns, uiStrings.SolutionColumns, uiStrings.Views]
    .map(label => '<summary><strong>' + label + '</strong></summary>');
  let previous = -1;
  for (const summary of summaries) {
    const position = html.indexOf(summary);
    assert(position > previous, summary);
    assert.strictEqual(html.indexOf(summary, position + summary.length), -1, summary);
    previous = position;
  }
});
test('column and view disclosures toggle independently without changing selections, draft or plan', async () => {
  const component = removalHarness();
  const before = JSON.stringify(component.state.design);
  const plan = { approved: true };
  component.state.plan = plan; component.state.acknowledged = true;
  const fieldIdBefore = component.state.fieldId; const viewIdBefore = component.state.viewId;
  const renderColumns = () => component.renderColumns(component.resource());
  const renderViews = () => component.renderViews(component.resource());
  const toggle = render => {
    const disclosure = render();
    assert.strictEqual(disclosure.type, 'details');
    const summary = require('react').Children.toArray(disclosure.props.children)[0];
    assert.strictEqual(summary.type, 'summary');
    let prevented = false;
    summary.props.onClick({ preventDefault: () => { prevented = true; } });
    assert(prevented);
  };
  assert.strictEqual(renderColumns().props.open, true);
  assert.strictEqual(renderViews().props.open, true);
  assert.notStrictEqual(renderColumns().key, renderViews().key);
  toggle(renderColumns);
  assert.strictEqual(renderColumns().props.open, false);
  assert.strictEqual(renderViews().props.open, true);
  toggle(renderViews);
  assert.strictEqual(renderColumns().props.open, false);
  assert.strictEqual(renderViews().props.open, false);
  await component.selectTab('settings');
  await component.selectTab('resources');
  assert.strictEqual(renderColumns().props.open, false);
  assert.strictEqual(renderViews().props.open, false);
  toggle(renderColumns); toggle(renderViews);
  assert.strictEqual(renderColumns().props.open, true);
  assert.strictEqual(renderViews().props.open, true);
  assert.strictEqual(component.state.fieldId, fieldIdBefore);
  assert.strictEqual(component.state.viewId, viewIdBefore);
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.plan, plan);
  assert.strictEqual(component.state.acknowledged, true);
});
test('relocated adoption preserves saved, clean, unlocked and exact-name authorization guards', async () => {
  const calls = [];
  const component = managerHarness(solution(), { adopt: async (...args) => { calls.push(args); return args[0]; } });
  component.state.resourceId = 'requests';
  const adopt = () => buttonByLabel(component.renderResources(), uiStrings.Adopt);
  component.state.confirmation = component.state.design.name;
  assert.strictEqual(adopt().props.disabled, true);
  const saved = savedDefinition(component.state.design);
  component.state.stored = saved;
  assert.strictEqual(adopt().props.disabled, false);
  component.state.confirmation = component.state.design.name.toLowerCase();
  assert.strictEqual(adopt().props.disabled, true);
  component.state.confirmation = component.state.design.name;
  component.state.design.description = 'Unsaved change';
  assert.strictEqual(adopt().props.disabled, true);
  component.state.design = e.clone(saved.definition);
  component.state.busy = true;
  assert.strictEqual(adopt().props.disabled, true);
  component.state.busy = false; saved.runId = 'another-session';
  assert.strictEqual(adopt().props.disabled, true);
  saved.runId = ''; component.state.adoptionId = listId;
  await adopt().props.onClick();
  assert.strictEqual(calls.length, 1);
  assert.strictEqual(calls[0][0], saved);
  assert.deepStrictEqual(calls[0].slice(1), ['requests', listId, saved.definition.name]);
});
test('navigation and designer labels use Title Case while instructional prose remains sentence case', () => {
  for (const [key, expected] of Object.entries({
    Resources: 'Lists and Libraries', ResourceSettings: 'List/Library Settings', BuiltInColumns: 'Built-In Columns',
    SolutionColumns: 'Solution Columns', SolutionSettings: 'Solution Settings', Pages: 'Pages',
    DisplayName: 'Display Name', FieldType: 'Column Type', EnforceUniqueValues: 'Enforce Unique Values',
    DateFormat: 'Date Display Format', PeopleAndGroups: 'People and Groups', EnhancedRichText: 'Enhanced Rich Text',
    Setup: 'Manager Setup', ButtonDisplayMode: 'Button Display Mode', ExportResource: 'Export Selected'
  })) { assert.strictEqual(uiStrings[key], expected, key); }
  assert(uiStrings.FieldNameHelp.startsWith('New column internal names follow'));
  assert(uiStrings.PageScope.startsWith('Define new pages'));
});

const vd = load('viewDesigner');
const { ViewDesigner } = load('components/ViewDesigner');
function viewFixture() {
  const resource = solution().resources[0];
  resource.fields = [field('PositionId'), field('Status', 'Choice'), field('Amount', 'Number'), field('DueDate', 'DateTime'),
    field('Approved', 'Boolean'), field('Assignee', 'User'), field('Related', 'Lookup'), field('Notes', 'Note'), field('Tags', 'MultiChoice')];
  resource.fields[0].title = 'Position ID';
  resource.fields[1].choices = ['Open', 'Closed'];
  return resource;
}
function viewDialogHarness(resource = viewFixture(), view = { id: 'my-view', title: 'Current Positions', fields: ['ID', 'Title'], rowLimit: 100, query: '' }) {
  const manager = managerHarness(solution());
  const saved = [];
  let cancelled = false;
  const component = new ViewDesigner({ resource, view, disabled: false,
    renderButton: (label, icon, action, disabled) => manager.button(label, icon, action, disabled),
    onSave: value => saved.push(value), onCancel: () => { cancelled = true; } });
  component.setState = (patch, callback) => {
    Object.assign(component.state, typeof patch === 'function' ? patch(component.state) : patch);
    if (callback) { callback(); }
  };
  return { component, saved, cancelled: () => cancelled };
}
test('view column catalog uses display names, built-ins and library-only display options', () => {
  const resource = viewFixture();
  resource.builtInOverrides = [{ internalName: 'Title', title: 'Position Title' }];
  const listColumns = vd.viewColumns(resource);
  assert.strictEqual(listColumns.find(value => value.name === 'PositionId').title, 'Position ID');
  assert.strictEqual(listColumns.find(value => value.name === 'Title').title, 'Position Title');
  assert.strictEqual(listColumns.find(value => value.name === 'Author').title, uiStrings.BuiltInAuthor);
  assert(!listColumns.some(value => value.name === 'FileLeafRef'));
  resource.kind = 'library';
  for (const name of ['FileLeafRef', 'LinkFilename', 'DocIcon']) { assert(vd.viewColumns(resource).some(value => value.name === name)); }
  for (const name of ['Notes', 'Tags', 'LinkTitle', 'Edit']) {
    const column = listColumns.find(value => value.name === name);
    assert(!column.filter && !column.sort && !column.group, name);
  }
});
test('visual queries round-trip supported typed conditions, AND/OR, sorting and grouping', () => {
  const columns = vd.viewColumns(viewFixture());
  for (const join of ['And', 'Or']) {
    for (const [name, value, source] of [
      ['PositionId', 'A & B < C "quoted"', 'literal'], ['Status', 'Open', 'literal'], ['Amount', '-12.5', 'literal'],
      ['DueDate', '2026-11-11', 'literal'], ['DueDate', '-7', 'today'], ['Approved', '0', 'literal'],
      ['Assignee', '', 'me'], ['Assignee', '42', 'literal'], ['Related', '12', 'literal']
    ]) {
      const config = vd.blankViewQuery(); config.join = join;
      const filter = vd.blankViewFilter(columns.find(column => column.name === name));
      Object.assign(filter, { value, source });
      config.filters.push(filter, { field: 'Title', operator: 'IsNotNull', value: '', source: 'literal' });
      config.sorts = [{ field: 'Modified', ascending: false }, { field: 'Title', ascending: true }];
      config.groups = [{ field: 'Status', ascending: true }, { field: 'Approved', ascending: false }];
      config.collapse = true;
      assert.strictEqual(vd.viewQueryIssue(config, columns), '');
      const query = vd.writeViewQuery(config, columns);
      e.validateViewCaml({ title: 'Test', query });
      const read = vd.readViewQuery(query, columns);
      assert.strictEqual(read.supported, true, query);
      assert.strictEqual(e.normalizeCaml(vd.writeViewQuery(read.design, columns)), e.normalizeCaml(query), query);
      assert(query.indexOf('<GroupBy') < query.indexOf('<OrderBy'));
    }
  }
});
test('visual query operator matrix is type appropriate and blocks invalid values', () => {
  const columns = vd.viewColumns(viewFixture());
  const issue = (name, value, source = 'literal') => {
    const config = vd.blankViewQuery(); const filter = vd.blankViewFilter(columns.find(column => column.name === name));
    Object.assign(filter, { value, source }); config.filters.push(filter); return vd.viewQueryIssue(config, columns);
  };
  assert(vd.viewFilterOperators(columns.find(value => value.name === 'PositionId')).includes('Contains'));
  assert(!vd.viewFilterOperators(columns.find(value => value.name === 'Approved')).includes('Gt'));
  assert.strictEqual(issue('Amount', 'NaN'), 'ViewInvalidNumber');
  assert.strictEqual(issue('Amount', '1e9999'), 'ViewInvalidNumber');
  assert.strictEqual(issue('Amount', '0x10'), 'ViewInvalidNumber');
  for (const value of ['0', '-1', '1.5', '2147483648']) { assert.strictEqual(issue('Related', value), 'ViewInvalidId'); }
  assert.strictEqual(issue('DueDate', '2026-02-30'), 'ViewInvalidDate');
  assert.strictEqual(issue('DueDate', '1.5', 'today'), 'ViewInvalidDate');
  assert.strictEqual(issue('Status', 'Not a choice'), 'ViewInvalidFilter');
  assert.strictEqual(issue('Approved', 'true'), 'ViewInvalidFilter');
  assert.strictEqual(issue('PositionId', ''), 'ViewMissingValue');
});
test('visual reader retains native defaults and refuses every unrepresented query feature', () => {
  const columns = vd.viewColumns(viewFixture());
  assert(vd.readViewQuery('', columns).supported);
  assert(vd.readViewQuery('<OrderBy><FieldRef Name="Title" /></OrderBy><GroupBy><FieldRef Name="Status" /></GroupBy>', columns).supported);
  const eq = '<Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq>';
  for (const query of [
    '<Where><And>' + eq + '<Or>' + eq + eq + '</Or></And></Where>',
    '<Where><Membership Type="SPWeb.AllUsers"><FieldRef Name="Assignee" /></Membership></Where>',
    '<GroupBy GroupLimit="30"><FieldRef Name="Status" /></GroupBy>',
    '<OrderBy Override="TRUE"><FieldRef Name="Title" /></OrderBy>',
    '<OrderBy><FieldRef Name="Title"/><FieldRef Name="ID"/><FieldRef Name="Created"/></OrderBy>',
    '<Where><Eq><FieldRef Name="Assignee"/><Value Type="User">Someone</Value></Eq></Where>',
    '<Where><Eq><FieldRef Name="DueDate"/><Value Type="DateTime" IncludeTimeValue="TRUE">2026-01-01T12:00:00Z</Value></Eq></Where>',
    '<Where><Eq><FieldRef Name="Gone"/><Value Type="Text">A</Value></Eq></Where>',
    '<!-- preserve me -->' + '<Where>' + eq + '</Where>',
    '<Where>' + eq + '</Where><Where>' + eq + '</Where>',
    '<!DOCTYPE Query><Where>' + eq + '</Where>',
    '<OrderBy><FieldRef Name="Title" Ascending="unexpected"/></OrderBy>'
  ]) { assert.strictEqual(vd.readViewQuery(query, columns).supported, false, query); }
});
test('visual sort and group validation enforces supported columns, uniqueness and two-column limits', () => {
  const columns = vd.viewColumns(viewFixture());
  for (const kind of ['sorts', 'groups']) {
    for (const fields of [['Title', 'Title'], ['Title', 'ID', 'Created'], ['Notes'], ['Missing']]) {
      const config = vd.blankViewQuery(); config[kind] = fields.map(name => ({ field: name, ascending: true }));
      assert.strictEqual(vd.viewQueryIssue(config, columns), 'ViewInvalidOrder');
    }
  }
});
test('view dialog saves local edits without modifying the source and Cancel never saves', () => {
  const harness = viewDialogHarness(); const component = harness.component;
  const before = JSON.stringify(component.props.view);
  controlByLabel(component.renderColumns(), 'Position ID').props.onChange({ currentTarget: { checked: true } });
  component.moveColumn(2, -1);
  component.state.tab = 'settings';
  controlByLabel(component.renderPanel(), uiStrings.ViewName).props.onChange({ currentTarget: { value: 'My View' } });
  component.save();
  assert.strictEqual(harness.saved.length, 1);
  assert.strictEqual(harness.saved[0].title, 'My View');
  assert.deepStrictEqual(Array.from(harness.saved[0].fields), ['ID', 'PositionId', 'Title']);
  assert.strictEqual(JSON.stringify(component.props.view), before);
  buttonByLabel(component.render(), uiStrings.ViewCancel).props.onClick();
  assert(harness.cancelled());
  assert.strictEqual(harness.saved.length, 1);
});
test('existing advanced queries remain byte-for-byte unchanged when columns or settings are edited', () => {
  const resource = viewFixture();
  const raw = ' <Where>\n<Membership Type="SPWeb.AllUsers"><FieldRef Name="Assignee" /></Membership></Where> ';
  const view = { id: 'special', title: 'Special View', fields: ['Title'], rowLimit: 100, query: raw };
  const { component, saved } = viewDialogHarness(resource, view);
  assert.strictEqual(component.state.visual, false);
  component.state.view.rowLimit = 200;
  controlByLabel(component.renderColumns(), 'Position ID').props.onChange({ currentTarget: { checked: true } });
  component.save();
  assert.strictEqual(saved[0].query, raw);
  assert.strictEqual(view.rowLimit, 100);
  assert(buttonByLabel(component.renderQueryGuard(), uiStrings.ViewReplaceQuery).props.disabled);
  buttonByLabel(component.renderQueryGuard(), uiStrings.ViewLoadVisual).props.onClick();
  assert.strictEqual(component.state.error, uiStrings.ViewCannotLoadVisual);
  component.state.replaceConfirmed = true;
  buttonByLabel(component.renderQueryGuard(), uiStrings.ViewReplaceQuery).props.onClick();
  component.save();
  assert.strictEqual(saved[1].query, '');
});
test('representable queries preserve their original formatting until a visual query setting actually changes', () => {
  const raw = ' <OrderBy>\n <FieldRef Name="Title" />\n</OrderBy> ';
  const { component, saved } = viewDialogHarness(viewFixture(), { id: 'format', title: 'Formatted', fields: ['Title'], rowLimit: 100, query: raw });
  assert.strictEqual(component.state.visual, true);
  component.save(); assert.strictEqual(saved[0].query, raw);
  component.update(config => config.sorts[0].ascending = false);
  component.save(); assert(saved[1].query.includes('Ascending="FALSE"'));
});
test('advanced edits disable visual editing until lossless conversion succeeds', () => {
  const { component, saved } = viewDialogHarness();
  component.state.tab = 'advanced';
  const raw = '<Where><Eq><FieldRef Name="Title" /><Value Type="Text">Ready</Value></Eq></Where>';
  controlByLabel(component.renderPanel(), uiStrings.Caml).props.onChange({ currentTarget: { value: raw } });
  assert.strictEqual(component.state.visual, false);
  buttonByLabel(component.renderQueryGuard(), uiStrings.ViewLoadVisual).props.onClick();
  assert.strictEqual(component.state.visual, true);
  assert.strictEqual(component.state.config.filters[0].value, 'Ready');
  component.save(); assert.strictEqual(saved[0].query, raw);
});
test('view dialog validates exact field, title, paging and query bounds before saving', () => {
  for (const rowLimit of [1, 500]) {
    const { component, saved } = viewDialogHarness(); component.state.view.rowLimit = rowLimit; component.save();
    assert.strictEqual(saved.length, 1);
  }
  for (const mutate of [
    view => view.fields = [], view => view.fields = ['Gone'], view => view.fields = ['Title', 'title'],
    view => view.fields = Array.from({ length: 51 }, (_, index) => 'Field' + index),
    view => view.title = '', view => view.title = 'x'.repeat(101), view => view.rowLimit = 0,
    view => view.rowLimit = 501, view => view.rowLimit = 1.5, view => view.query = 'x'.repeat(10001),
    view => view.query = '<Script />'
  ]) {
    const { component, saved } = viewDialogHarness(); mutate(component.state.view); component.save();
    assert.strictEqual(saved.length, 0); assert(component.state.error);
  }
  const { component, saved } = viewDialogHarness();
  component.props.resource.views = [{ id: 'other', title: component.state.view.title, fields: ['Title'], rowLimit: 100, query: '' }];
  component.save(); assert.strictEqual(saved.length, 0); assert(component.state.error.includes('duplicate'));
});
test('invalid visual conditions and newly locked dialogs surface errors without saving', () => {
  const { component, saved } = viewDialogHarness();
  component.update(config => config.filters.push({ field: 'Amount', operator: 'Eq', value: '', source: 'literal' }));
  component.save();
  assert.strictEqual(saved.length, 0);
  assert.strictEqual(component.state.error, uiStrings.ViewMissingValue);
  component.props.disabled = true; component.save();
  assert.strictEqual(component.state.error, uiStrings.ViewEditorLocked);
});
function viewEditorElement(component) {
  return require('react').Children.toArray(component.renderViews(component.resource()).props.children).find(child => child.type === ViewDesigner);
}
test('Add View and Configure View open a dialog; Cancel and opening alone never dirty the draft', () => {
  const component = removalHarness(); const before = JSON.stringify(component.state.design);
  buttonByLabel(component.renderViews(component.resource()), uiStrings.AddView).props.onClick();
  assert(viewEditorElement(component));
  assert.strictEqual(JSON.stringify(component.state.design), before);
  viewEditorElement(component).props.onCancel();
  assert(!component.state.viewEditor);
  buttonByLabel(component.renderViews(component.resource()), uiStrings.ViewConfigure).props.onClick();
  const dialog = viewEditorElement(component);
  assert.strictEqual(dialog.props.view.id, component.state.viewId);
  dialog.props.onCancel();
  assert.strictEqual(JSON.stringify(component.state.design), before);
});
test('dialog Save adds or updates only the draft view and invalidates prior review without SharePoint writes', () => {
  const component = removalHarness();
  const beforeCount = component.resource().views.length;
  component.state.plan = { old: true }; component.state.acknowledged = true;
  buttonByLabel(component.renderViews(component.resource()), uiStrings.AddView).props.onClick();
  const next = e.clone(component.state.viewEditor); next.title = 'New Approved View';
  viewEditorElement(component).props.onSave(next);
  assert.strictEqual(component.resource().views.length, beforeCount + 1);
  assert.strictEqual(component.state.viewId, next.id);
  assert.strictEqual(component.state.plan, undefined); assert.strictEqual(component.state.acknowledged, false);
  buttonByLabel(component.renderViews(component.resource()), uiStrings.ViewConfigure).props.onClick();
  const updated = e.clone(component.state.viewEditor); updated.rowLimit = 25;
  viewEditorElement(component).props.onSave(updated);
  assert.strictEqual(component.resource().views.length, beforeCount + 1);
  assert.strictEqual(component.resource().views.find(view => view.id === next.id).rowLimit, 25);
});
test('view dialog exposes named modal, tabs and panels and retains existing command button modes', () => {
  const { component } = viewDialogHarness();
  const render = element => require('react-dom/server').renderToStaticMarkup(element);
  const html = render(component.render());
  assert(html.includes('role="dialog"')); assert(html.includes('aria-modal="true"'));
  assert(html.includes('role="tablist"')); assert(html.includes('role="tabpanel"'));
  assert(html.includes('sim-tab'));
  assert(html.includes('Position ID'));
  assert(!html.includes(uiStrings.ViewFields));
  for (const tab of component.tabs()) { assert(buttonByLabel(component.render(), tab.label)); }
  for (const mode of ['text', 'iconText', 'icon']) {
    const manager = managerHarness(solution()); manager.props.buttonDisplayMode = mode;
    component.props.renderButton = (label, icon, action, disabled) => manager.button(label, icon, action, disabled);
    const markup = render(component.render());
    assert(markup.includes('sim-dialog-close'));
    const commands = render(component.renderColumns());
    assert.strictEqual(commands.includes('gc-command-content'), mode !== 'text');
    assert.strictEqual(commands.includes('gc-command-button-icon-only'), mode === 'icon');
  }
});
test('generated view configuration survives JSON and complete-package transfers without schema extensions', async () => {
  const definition = solution(); const resource = definition.resources[0];
  const status = field('Status', 'Choice'); status.choices = ['Open', 'Closed']; resource.fields = [status];
  const columns = vd.viewColumns(resource); const config = vd.blankViewQuery();
  config.filters = [vd.blankViewFilter(columns.find(column => column.name === 'Status'))];
  config.sorts = [{ field: 'Created', ascending: false }]; config.groups = [{ field: 'Status', ascending: true }];
  const query = vd.writeViewQuery(config, columns);
  resource.views = [{ id: 'public-view', title: 'Open Work', fields: ['Title', 'Status', 'Created'], rowLimit: 50, query }];
  const parsed = e.parseSolution(JSON.stringify(definition));
  assert.strictEqual(parsed.resources[0].views[0].query, query);
  const packages = load('solutionPackage');
  const transferred = await packages.importPackage(await packages.exportPackage({ solution: parsed, contents: [] }));
  assert.strictEqual(transferred.solution.resources[0].views[0].query, query);
  assert.strictEqual(JSON.stringify(Object.keys(transferred.solution.resources[0].views[0]).sort()), JSON.stringify(['fields', 'id', 'query', 'rowLimit', 'title']));
});

const pp = load('pagePortability');
const pageComponent = '11111111-2222-3333-4444-555555555555';
const sourceWebId = 'aaaaaaaa-1111-2222-3333-bbbbbbbbbbbb';
const sourceSiteId = 'cccccccc-1111-2222-3333-dddddddddddd';
function portablePageDefinition() {
  const definition = solution(); definition.resources = [];
  const registration = page('/sites/source/SitePages/Operations/Home.aspx', 'Portable Dashboard');
  registration.id = 'portable-page'; registration.sourceWeb = 'https://source.example/sites/source';
  registration.componentIds = [pageComponent];
  registration.canvas = '<div data-sp-webpartdata="' + e.xml(JSON.stringify({
    id: pageComponent, title: 'Example Control', dataVersion: '1.0', properties: { title: 'Operations' }
  })) + '"></div>';
  registration.snapshot = {
    version: 1, layout: '', metadata: { PageLayoutType: 'Article', Description: 'Portable page metadata' },
    fieldTypes: { PageLayoutType: 'Choice', Description: 'Note' }, archive: JSON.stringify({ ...modernPageIdentity, ID: 37, AuthorId: 12, Title: registration.title }),
    sourceWebId, sourceSiteId, resources: [], assets: [], issues: []
  };
  definition.pages = [registration];
  return definition;
}
const modernPageIdentity = { ClientSideApplicationId: 'b6917cb1-93a0-4b97-a84d-7cf49975d4ec',
  ContentTypeId: '0x0101009D1CB255DA76424F860D91F20E6C41180011223344556677889900112233445566' };
function pageAdapterHarness(definition = portablePageDefinition()) {
  const files = {}; const assets = {}; const folders = new Set(['/sites/test/SitePages', '/sites/test/SiteAssets']);
  const claims = {}; const writes = []; const reports = []; const contents = {};
  const fields = ['Title', 'Description', 'PageLayoutType', 'PromotedState', 'CanvasContent1', 'LayoutWebpartsContent'].map(name => ({
    InternalName: name, TypeAsString: name === 'Title' ? 'Text' : name === 'PageLayoutType' ? 'Choice' : name === 'PromotedState' ? 'Number' : 'Note',
    ReadOnlyField: false, Hidden: false, FromBaseType: true
  }));
  fields.push({ InternalName: 'ClientSideApplicationId', TypeAsString: 'Guid', ReadOnlyField: false, Hidden: true, FromBaseType: true },
    { Id: '03e45e84-1992-4d42-9116-26f756012634', InternalName: 'ContentTypeId', TypeAsString: 'ContentTypeId', ReadOnlyField: true, Hidden: true, FromBaseType: true });
  const contentTypes = [
    { Id: { StringValue: modernPageIdentity.ContentTypeId }, Hidden: false,
      Parent: { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C4118' } } },
    { Id: { StringValue: '0x01200011223344556677889900112233445566' }, Hidden: false },
    { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C411800FFEEDDCCBBAA998877665544332211000012345678901234567890123456789012' },
      Hidden: false, Parent: { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C411800FFEEDDCCBBAA99887766554433221100' } } },
    { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C411800AABBCCDDEEFF001122334455667788990011223344556677889900112233445566' },
      Hidden: true, Parent: { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C411800AABBCCDDEEFF00112233445566778899' } } }
  ];
  const libraries = [
    { Id: listId, BaseTemplate: 119, RootFolder: { ServerRelativeUrl: '/sites/test/SitePages' } },
    { Id: fieldId, BaseTemplate: 101, RootFolder: { ServerRelativeUrl: '/sites/test/SiteAssets' } }
  ];
  const s = store({
    get: async url => {
      const path = decodeURIComponent(url).match(/getFileByServerRelativeUrl\('([^']+)'\)/)[1];
      const bytes = assets[path];
      if (!bytes) { return { ok: false, status: 404, text: async () => 'Missing asset' }; }
      return { ok: true, headers: { get: () => String(bytes.length) }, arrayBuffer: async () => Uint8Array.from(bytes).buffer };
    },
    post: async (url, config, options) => {
      writes.push({ path: decodeURIComponent(url), body: options.body, binary: true });
      const decoded = decodeURIComponent(url);
      const parent = decoded.match(/getFolderByServerRelativeUrl\('([^']+)'\)/)[1];
      const name = decoded.match(/add\(url='([^']+)'/)[1];
      const path = parent + '/' + name;
      if (assets[path]) { throw new Error('Refusing to overwrite an existing asset'); }
      assets[path] = new Uint8Array(options.body);
      return { ok: true };
    }
  });
  s.libraryUrl = '/sites/test/SIMDefinitions'; s.runsType = 'SP.Data.SIMRunsListItem';
  s.lists = async () => libraries;
  s.preflight = async () => {};
  s.documentContent = async (id, document) => {
    if (!contents[document.id]) { throw new Error('Historical page asset missing'); }
    packages.verifyDocumentContent(document, contents[document.id]);
    return contents[document.id];
  };
  s.collection = async path => {
    const decoded = decodeURIComponent(path);
    if (decoded.endsWith('/fields')) { return fields; }
    if (decoded.includes('/contenttypes?')) { return contentTypes; }
    if (decoded.includes('/getLimitedWebPartManager')) {
      if (s.classicPartsError) { throw new Error('Classic web parts unavailable'); }
      const url = decoded.match(/getFileByServerRelativeUrl\('([^']+)'\)/)[1];
      return files[url].parts || [];
    }
    if (decoded.endsWith('/views?$select=Id')) {
      const id = decoded.match(/lists\(guid'([^']+)'\)/)[1];
      return (s.viewsByList || {})[id] || [];
    }
    if (decoded.includes('/items?$select=Id&$filter=FileRef')) {
      const url = decoded.match(/FileRef eq '([^']+)'/)[1];
      return files[url] || assets[url] ? [{ Id: 1 }] : [];
    }
    if (decoded.includes('SIMDefinitions') && decoded.includes('$filter=Name eq')) {
      const name = decoded.match(/Name eq '([^']+)'/)[1];
      return claims[name] ? [{ Name: name }] : [];
    }
    if (decoded.includes('/folders?')) {
      const parent = decoded.match(/getFolderByServerRelativeUrl\('([^']+)'\)/)[1];
      return Array.from(folders).filter(url => url.startsWith(parent + '/') && !url.slice(parent.length + 1).includes('/'))
        .map(url => ({ ServerRelativeUrl: url }));
    }
    if (decoded.includes('/files?$select=Name')) {
      const parent = decoded.match(/getFolderByServerRelativeUrl\('([^']+)'\)/)[1];
      return Object.keys(assets).filter(url => url.startsWith(parent + '/')).map(url => ({ Name: url.slice(parent.length + 1) }));
    }
    throw new Error('Unexpected page collection: ' + path);
  };
  s.request = async (path, method, body, etag) => {
    const decoded = decodeURIComponent(path);
    if (method) { writes.push({ path: decoded, method, body, etag }); }
    if (path === '/web/GetClientSideWebParts') {
      if (s.catalogError) { throw new Error('Catalog unavailable'); }
      return s.catalogResponse === undefined ? { GetClientSideWebParts: JSON.stringify(s.catalogMissing ? [] :
        [{ Id: pageComponent, Manifest: JSON.stringify({ id: pageComponent, version: '1.2.3', alias: 'ExampleControl' }) }]) } : s.catalogResponse;
    }
    if (path.startsWith('/sitepages/pages(')) {
      if (s.nativeLayoutError) { throw new Error('Native page metadata unavailable'); }
      return { PageLayoutType: s.nativeLayout || 'Article' };
    }
    if (path === '/web?$select=Id') { return { Id: 'eeeeeeee-1111-2222-3333-ffffffffffff' }; }
    if (path === '/site?$select=Id') { return { Id: '99999999-1111-2222-3333-888888888888' }; }
    if (path === '/web/currentuser?$select=Id') { return { Id: 7 }; }
    if (decoded.includes('EnableMinorVersions')) { return { EnableVersioning: true, EnableMinorVersions: s.minorVersions !== false }; }
    if (decoded.includes('/web/folders/add')) { folders.add(decoded.match(/url='([^']+)'/)[1]); return {}; }
    if (decoded.includes('AddTemplateFile')) {
      assert.strictEqual(method, 'POST');
      const templateFileType = Number(decoded.match(/templateFileType=(\d+)\)/)[1]);
      assert.strictEqual(templateFileType, 3, 'Modern page creation must use ClientSidePage (3), never FormPage (2)');
      const url = decoded.match(/urlOfFile='([^']+)'/)[1];
      if (files[url]) { throw new Error('Page already exists'); }
      files[url] = { item: { __metadata: { etag: '"1"', type: 'SP.Data.SitePagesItem' }, Title: '',
        Id: 41, CanvasContent1: '', LayoutWebpartsContent: '', PromotedState: 0, WikiField: '',
        ...modernPageIdentity },
        templateFileType, checkout: s.autoCheckout ? 0 : 2, level: 2, customized: 1 };
      return {};
    }
    if (decoded.includes('getFileByServerRelativeUrl')) {
      const url = decoded.match(/getFileByServerRelativeUrl\('([^']+)'\)/)[1];
      const name = url.slice(url.lastIndexOf('/') + 1);
      if (decoded.endsWith('/$value') && claims[name]) { return e.clone(claims[name]); }
      const file = files[url];
      if (decoded.includes('?$select=Length') && assets[url]) { return { Length: String(assets[url].length) }; }
      if (!file) { throw new Error('Missing mock page: ' + url); }
      if (decoded.endsWith('/CheckOut()')) { file.checkout = 0; return {}; }
      if (decoded.includes('/CheckIn(')) {
        if (s.failCheckIn) { throw new Error('Check-in interrupted'); }
        file.checkout = 2; file.level = s.publishedInstead ? 1 : 2; return {};
      }
      if (decoded.includes('?$select=CheckOutType')) { return { CheckOutType: file.checkout, Level: file.level, CustomizedPageStatus: file.customized, CheckedOutByUser: { Id: s.checkoutOwner || 7 } }; }
      if (decoded.includes('?$select=Level')) { return { Level: file.level }; }
      if (/\/listItemAllFields(?:\?\$select=\*,ClientSideApplicationId,ContentTypeId(?:,PageLayoutType)?)?$/.test(decoded)) {
        const selectedLayout = decoded.endsWith(',PageLayoutType');
        if (selectedLayout && !fields.some(field => field.InternalName === 'PageLayoutType')) {
          throw new Error('PageLayoutType is not a list field; use native layout metadata');
        }
        if (method === 'MERGE') {
          if (!etag || etag !== file.item.__metadata.etag) { throw new Error('412 stale page'); }
          Object.assign(file.item, JSON.parse(body));
          if (s.normalizeEmptyPageContent) { file.item.CanvasContent1 = null; file.item.LayoutWebpartsContent = null; }
          if (s.ignorePageDescription) { file.item.Description = null; }
          if (s.pageWriteOverride) { Object.assign(file.item, s.pageWriteOverride); }
          file.item.__metadata.etag = '"' + (Number(etag.replace(/"/g, '')) + 1) + '"';
        }
        const item = e.clone(file.item);
        if (!method && decoded.endsWith('/listItemAllFields')) { delete item.ClientSideApplicationId; delete item.ContentTypeId; }
        if (!method && !selectedLayout) { delete item.PageLayoutType; }
        return item;
      }
    }
    if (method === 'POST' && decoded.endsWith('/items')) { return { Id: 17 }; }
    if (method === 'MERGE' && decoded.includes('/items(17)')) { return {}; }
    throw new Error('Unexpected page request: ' + path);
  };
  s.writeFile = async (url, value) => {
    writes.push({ path: url, journal: e.clone(value) });
    if (url.includes('/page-ownership-')) { claims[url.slice(url.lastIndexOf('/') + 1)] = e.clone(value); }
    else { reports.push(e.clone(value)); }
    return '"1"';
  };
  const release = e.clone(definition); release.releaseId = 'page-release';
  const stored = savedDefinition(definition); stored.currentRelease = release.releaseId;
  s.release = async () => e.clone(release);
  s.compare = async () => ({ operations: [], blockers: [] });
  s.acquire = async (value, token) => { if (s.lock) { throw new Error('Already locked'); } s.lock = token; };
  s.lockedRow = async (row, token) => { if (s.lock !== token) { throw new Error('Lost lock'); } };
  s.releaseLock = async (row, token) => { if (s.lock !== token) { throw new Error('Lost lock'); } s.lock = ''; };
  return { s, stored, release, files, assets, contents, fields, contentTypes, libraries, claims, writes, reports, folders };
}
function plannedPageDefinition() {
  const definition = solution(); definition.resources = []; definition.pageFolder = 'WFM';
  definition.pages = [{ id: 'new-page', title: 'Workflow Home', description: 'Solution landing page', create: true,
    sourceWeb: target, serverRelativeUrl: '/sites/test/SitePages/WFM/Home.aspx', canvas: '', componentIds: [] }];
  return definition;
}
test('captured manifest versions compare numerically per page, not against canvas dataVersion', () => {
  const evaluate = load('pageControlVersions').evaluatePageControlVersions;
  const definition = portablePageDefinition(); const captured = definition.pages[0];
  captured.snapshot.controls = [{ id: pageComponent, title: 'Captured Control', version: '1.9.0', instanceIds: [] }];
  const installed = version => [{ id: pageComponent, title: 'Target Control', version }];
  for (const [value, expected] of [['1.8.9', 'lower'], ['1.9.0', 'matched'], ['1.10.0', 'higher'],
    ['1.9.0.0', 'matched'], ['1.9.0-beta.2', 'lower'], ['1.9.0+build.9', 'matched'], ['*', 'unverified']]) {
    assert.strictEqual(evaluate(captured, installed(value))[0].status, expected, value);
  }
  assert.strictEqual(evaluate(captured, [])[0].status, 'missing');
  assert.strictEqual(evaluate(captured)[0].status, 'unverified');
  const later = e.clone(captured); later.id = 'later-page'; later.snapshot.controls[0].version = '2.0.0';
  assert.strictEqual(evaluate(later, installed('1.10.0'))[0].status, 'lower');
  assert.strictEqual(evaluate(captured, installed('1.10.0'))[0].status, 'higher');
  delete captured.snapshot.controls;
  assert.strictEqual(evaluate(captured, installed('1.0.0'))[0].status, 'unverified');
});
test('page capture records source catalog versions and package transfer preserves the baseline', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Existing.aspx';
  h.files[url] = { item: { ...modernPageIdentity, __metadata: { type: 'SP.Data.SitePagesItem', etag: '"1"' },
    Title: 'Existing', CanvasContent1: h.stored.definition.pages[0].canvas, LayoutWebpartsContent: '', PageLayoutType: 'Article' },
    checkout: 2, level: 2 };
  const definition = solution(); definition.resources = []; definition.pages = [];
  const captured = await h.s.capturePage(url, definition, [], []);
  assert.strictEqual(captured.snapshot.controls[0].version, '1.2.3');
  assert.strictEqual(captured.snapshot.controls[0].id, pageComponent);
  definition.pages = [captured];
  const restored = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [] }));
  assert.strictEqual(restored.solution.pages[0].snapshot.controls[0].version, '1.2.3');
  captured.snapshot.controls[0].version = '2.0.0';
  const checks = await h.s.checkPageControlVersions(definition);
  assert.strictEqual(checks[0].status, 'lower'); assert.strictEqual(h.writes.length, 0);
});
test('solution assets package permitted active-content files as bytes without executing them', async () => {
  for (const name of ['logo.svg', 'theme.css', 'config.json', 'snippet.html']) {
    const content = documentContent(name, name.endsWith('.json') ? '{"image":"logo.png"}' : '<script>neverExecute()</script>');
    content.document.asset = true;
    const definition = solution(); definition.documents = [content.document];
    const transferred = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [content] }));
    assert.deepStrictEqual(Array.from(transferred.contents[0].bytes), Array.from(content.bytes));
    assert.strictEqual(transferred.solution.documents[0].asset, true);
    const invalid = e.clone(content.document); delete invalid.asset;
    assert.throws(() => e.validateDocument(invalid), /Unsupported/);
  }
  const content = documentContent('danger.js'); content.document.asset = true;
  assert.throws(() => e.validateDocument(content.document), /Unsupported/);
});
test('asset dependency inspection surfaces CSS and JSON references and unsupported dynamic content', () => {
  const helper = load('solutionAssets');
  const css = documentContent('theme.css', '@import "base.css"; .hero { background:url("../images/logo.png") }');
  css.document.asset = true;
  const observed = helper.inspectAssetReferences(css.document, css.bytes);
  assert(observed.references.includes('base.css')); assert(observed.references.includes('../images/logo.png'));
  const json = documentContent('settings.json', '{"image":"/sites/source/SiteAssets/logo.png"}'); json.document.asset = true;
  assert(helper.inspectAssetReferences(json.document, json.bytes).references.includes('/sites/source/SiteAssets/logo.png'));
  const dynamic = documentContent('snippet.html', '<script>makeUrl()</script><img src="https://elsewhere.example/logo.png">'); dynamic.document.asset = true;
  const unknown = helper.inspectAssetReferences(dynamic.document, dynamic.bytes);
  assert.strictEqual(unknown.complete, false); assert(unknown.errors.some(value => /manual review/.test(value)));
  const svg = documentContent('icon.svg', '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><image xlink:href="logo.png"/></svg>');
  svg.document.asset = true;
  assert.deepStrictEqual(Array.from(helper.inspectAssetReferences(svg.document, svg.bytes).references), ['logo.png']);
  let nested = { file: 'icon.png' };
  for (let depth = 0; depth < 17; depth++) { nested = { a: nested }; }
  const deep = documentContent('nested.json', JSON.stringify({ a: nested, b: nested })); deep.document.asset = true;
  const limited = helper.inspectAssetReferences(deep.document, deep.bytes);
  assert.strictEqual(limited.complete, false);
  assert.strictEqual(limited.errors.length, 1);
  assert(/nesting/.test(limited.errors[0]));
  const definition = solution(); definition.documents = [css.document];
  const warnings = helper.assetReferenceWarnings(definition, target, [observed]);
  assert.strictEqual(warnings.length, 2); assert(warnings.every(value => /not automatically rewritten/.test(value)));
});
test('solution asset folders follow the list/library URL naming convention on each destination', () => {
  const definition = solution(); definition.abbreviation = 'ABC';
  for (const naming of ['prefix', 'suffix']) {
    definition.naming = naming;
    const name = naming === 'prefix' ? 'ABCAssets' : 'AssetsABC';
    const content = documentContent('icon.png', 'image');
    assert.strictEqual(pp.solutionAssetFolder(definition, target), '/sites/test/SiteAssets/' + name);
    assert.strictEqual(pp.solutionAssetFolder(definition, 'https://farm.example'), '/SiteAssets/' + name);
    assert.strictEqual(pp.pageAssetTarget(definition, content.document, target),
      '/sites/test/SiteAssets/' + name + '/' + content.document.sha256 + '.png');
    content.document.asset = true; content.document.assetFileName = e.readableAssetFileName(content.document);
    assert.strictEqual(pp.pageAssetTarget(definition, content.document, target),
      '/sites/test/SiteAssets/' + name + '/icon-' + content.document.sha256 + '.png');
  }
});
function assetSaveHarness(naming = 'prefix') {
  const definition = solution(); definition.resources = []; definition.pages = []; definition.documents = [];
  definition.abbreviation = 'ABC'; definition.naming = naming;
  const h = pageAdapterHarness(definition);
  let latest = e.clone(definition);
  h.s.checkEnvironment = async required => { assert.strictEqual(required, true); return true; };
  h.s.documentProperties = async () => ({});
  h.s.documentMetadata = async () => ({});
  h.s.writeDocument = async (id, upload) => {
    packages.verifyDocumentContent(upload.document, upload.bytes);
    h.writes.push({ centralDocument: upload.document.name });
  };
  h.s.writeCaptures = async () => {};
  const writeFile = h.s.writeFile;
  h.s.writeFile = async (path, value) => {
    if (value.formatVersion === 1) { latest = e.clone(value); }
    return writeFile(path, value);
  };
  h.s.load = async () => savedDefinition(latest);
  return h;
}
test('adding an asset creates its owned solution folder before saving, without deploying file contents', async () => {
  for (const naming of ['prefix', 'suffix']) {
    const h = assetSaveHarness(naming);
    const saved = await h.s.uploadDocument(h.stored, 'logo.png', new Uint8Array([1, 2]), 'Solution Asset', '', '', true);
    const folder = '/sites/test/SiteAssets/' + (naming === 'prefix' ? 'ABCAssets' : 'AssetsABC');
    assert(h.folders.has(folder));
    const claim = h.claims['page-ownership-' + pp.pageFingerprint(folder.toLowerCase()) + '.json'];
    assert.strictEqual(claim.solutionId, saved.definition.id); assert.strictEqual(claim.pageId, '$assets');
    const folderIndex = h.writes.findIndex(write => write.path && write.path.includes('/web/folders/add'));
    const uploadIndex = h.writes.findIndex(write => write.centralDocument === 'logo.png');
    assert(folderIndex >= 0 && uploadIndex > folderIndex);
    assert.strictEqual(saved.definition.documents[0].asset, true);
    assert.strictEqual(Object.keys(h.assets).length, 0);
    assert.strictEqual(h.s.lock, '');
    await h.s.uploadDocument(saved, 'second.png', new Uint8Array([3]), 'Solution Asset', '', '', true);
    assert.strictEqual(h.writes.filter(write => write.path && write.path.includes('/web/folders/add')).length, 1);
  }
});
test('asset addition rejects unconfirmed destinations and folder collisions without uploading a document', async () => {
  const denied = assetSaveHarness();
  denied.s.checkEnvironment = async () => { throw new Error('Confirm destination environment'); };
  await rejects(() => denied.s.uploadDocument(denied.stored, 'logo.png', new Uint8Array([1]), 'Solution Asset', '', '', true), /Confirm destination/);
  assert.strictEqual(denied.writes.length, 0);
  for (const owned of [false, true]) {
    const h = assetSaveHarness();
    const folder = '/sites/test/SiteAssets/ABCAssets'; h.folders.add(folder);
    if (owned) {
      h.claims['page-ownership-' + pp.pageFingerprint(folder.toLowerCase()) + '.json'] = {
        solutionId: 'another-solution', pageId: '$assets', url: folder
      };
    }
    await rejects(() => h.s.uploadDocument(h.stored, 'logo.png', new Uint8Array([1]), 'Solution Asset', '', '', true),
      owned ? /reserved by another solution/ : /without verified solution ownership/);
    assert(!h.writes.some(write => write.centralDocument || write.method === 'POST'));
    assert(h.s.lock, 'A failed save retains its recovery lock');
  }
  const document = assetSaveHarness();
  document.s.checkEnvironment = async () => { throw new Error('Ordinary documents must not access the destination'); };
  await document.s.uploadDocument(document.stored, 'guide.pdf', new Uint8Array([1]), 'Design', '');
  assert.strictEqual(document.folders.size, 2);
});
test('solution naming remains locked while an associated asset folder exists', async () => {
  const definition = solution(); definition.abbreviation = 'ABC';
  const content = documentContent('logo.png'); content.document.asset = true; definition.documents = [content.document];
  const stored = savedDefinition(definition), s = store();
  s.centralRequest = async () => ({ SolutionId: definition.id, Bindings: '[]', RunId: '' });
  s.targetRegistry = async () => ({ value: undefined });
  let exists = true, administrator = true;
  s.transportRequest = async (web, path) => path.includes('/folders?') ?
    { results: exists ? [{ ServerRelativeUrl: '/sites/test/SiteAssets/ABCAssets' }] : [] } : { IsSiteAdmin: administrator };
  assert.strictEqual(await s.isNamingLocked(stored), true);
  const renamed = e.clone(definition); renamed.abbreviation = 'XYZ';
  await rejects(() => s.save(renamed, stored), /Solution naming cannot change/);
  exists = false;
  assert.strictEqual(await s.isNamingLocked(stored), false);
  administrator = false;
  await rejects(() => s.isNamingLocked(stored), /administrator/);
});
test('page deployment flags an unowned solution assets folder during review without creating a page', async () => {
  const definition = portablePageDefinition(), content = documentContent('banner.png', new Uint8Array([4, 5]));
  definition.documents = [content.document];
  definition.pages[0].snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/banner.png', documentId: content.document.id }];
  definition.pages[0].canvas += '<img src="/sites/source/SiteAssets/banner.png" />';
  const h = pageAdapterHarness(definition); h.contents[content.document.id] = content.bytes;
  h.folders.add(pp.solutionAssetFolder(definition, target));
  const reviewed = await h.s.reviewPages(h.stored);
  assert(reviewed.blockers.some(value => /without verified solution ownership/.test(value)));
  assert.strictEqual(Object.keys(h.files).length, 0); assert.strictEqual(h.writes.length, 0);
});
test('draft and package asset checks verify pending binary bytes without creating folders or requiring pages', async () => {
  const definition = solution(), content = documentContent('logo.png', new Uint8Array([1, 2]));
  content.document.asset = true; definition.resources = []; definition.pages = []; definition.documents = [content.document];
  const h = pageAdapterHarness(definition);
  const checked = await h.s.validateAssets(definition, [content]);
  assert.strictEqual(checked.blockers.length, 0);
  assert.strictEqual(checked.references[0].complete, true);
  assert.strictEqual(checked.references[0].references.length, 0);
  assert.strictEqual(checked.assets[0].state, 'not verified');
  assert.strictEqual(checked.folderObservation.state, 'not verified');
  assert.strictEqual(h.folders.size, 2); assert.strictEqual(h.writes.length, 0);
  const corrupt = await h.s.validateAssets(definition, [{ document: content.document, bytes: new Uint8Array([3, 4]) }]);
  assert(corrupt.blockers.some(value => /source asset Not Verified/.test(value)));
  assert.strictEqual(corrupt.references[0].complete, false);
  assert.strictEqual(h.writes.length, 0);
});
test('Check Definition and current Compare include standalone asset failures without deploying files', async () => {
  const definition = solution(), content = documentContent('logo.png', new Uint8Array([1, 2]));
  content.document.asset = true; definition.resources = []; definition.pages = []; definition.documents = [content.document];
  const h = pageAdapterHarness(definition), released = e.clone(definition); released.releaseId = 'release-one';
  const component = managerHarness(definition, {
    validateAssets: (...args) => h.s.validateAssets(...args),
    compare: async () => e.makePlan(released, target, [], [], false)
  });
  component.state.stored = savedDefinition(definition); component.state.stored.currentRelease = released.releaseId;
  await component.checkDefinition();
  assert.strictEqual(component.state.definitionCheck.summary, uiStrings.AssetValidationBlocked);
  assert(component.state.definitionCheck.assets.blockers.some(value => /source asset Not Verified/.test(value)));
  const dialog = require('react-dom/server').renderToStaticMarkup(component.renderUtilityDialog());
  assert(dialog.includes(uiStrings.AssetValidationTitle)); assert(dialog.includes('logo.png'));
  component.state.definitionCheck = undefined;
  await buttonByLabel(component.renderCompare(), uiStrings.Compare).props.onClick();
  assert(component.state.compareAssets.blockers.length);
  assert.strictEqual(component.state.plan.blockers.length, 0, 'Asset findings do not silently change infrastructure Apply scope');
  assert.strictEqual(Object.keys(h.assets).length, 0); assert.strictEqual(h.writes.length, 0);
});
test('asset deployment reviews without writes, creates only immutable files and rejects drift', async () => {
  const content = documentContent('logo.png', 'image content'); content.document.asset = true;
  content.document.assetFileName = e.readableAssetFileName(content.document);
  const definition = solution(); definition.resources = []; definition.pages = []; definition.documents = [content.document];
  const h = pageAdapterHarness(definition); h.contents[content.document.id] = content.bytes;
  h.s.checkEnvironment = async () => true;
  const collection = h.s.collection;
  h.s.collection = async path => path.includes('/items?$select=FileRef&$filter=FileDirRef')
    ? Object.keys(h.assets).map(FileRef => ({ FileRef })) : collection(path);
  const reviewed = await h.s.reviewAssets(h.stored);
  assert.strictEqual(reviewed.assets[0].url, reviewed.folder + '/logo-' + content.document.sha256 + '.png');
  assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.folders.has(reviewed.folder), false);
  assert.strictEqual(reviewed.assets[0].exists, false);
  const report = await h.s.deployAssets(h.stored, reviewed, definition.name, () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(report.operationKind, 'Assets');
  assert(h.folders.has(reviewed.folder)); assert.deepStrictEqual(Array.from(h.assets[reviewed.assets[0].url]), Array.from(content.bytes));
  assert(h.writes.some(write => write.path.includes('overwrite=false')));
  const writes = h.writes.length;
  await rejects(() => h.s.deployAssets(h.stored, reviewed, definition.name, () => {}), /changed|no files/);
  assert.strictEqual(h.writes.length, writes);
  h.assets[reviewed.assets[0].url] = new Uint8Array(content.bytes.length);
  const drift = await h.s.reviewAssets(h.stored);
  assert(drift.blockers.some(value => /differs/.test(value))); assert.strictEqual(h.writes.length, writes);
});
test('asset deployments appear in operations history and deployment overview without including administrative runs', async () => {
  const definition = solution(), s = store();
  const reports = ['Assets', 'IssueImport'].map(operationKind => ({ id: e.newId(), solutionId: definition.id,
    releaseId: 'release-one', operationKind, target: s.webUrl, environment: 'Dev', status: 'Succeeded',
    started: new Date().toISOString(), finished: new Date().toISOString(), operations: [] }));
  s.runs = async () => reports.map(report => ({ Title: report.id }));
  s.readRun = async id => reports.find(report => report.id === id);
  const exported = await s.exportedOperations(savedDefinition(definition), 'none', false, true);
  assert.deepStrictEqual(exported.history.map(run => run.kind), ['Assets']);
  const hub = dialogHarness(load('components/OperationsHub').OperationsHub,
    { store: s, stored: savedDefinition(definition), buttonDisplayMode: 'text' });
  hub.state.runs = reports;
  const html = htmlOf(hub.render());
  assert(html.includes('Assets: Succeeded')); assert(!html.includes('IssueImport: Succeeded'));
});
test('successful asset runs track their own target release without claiming infrastructure deployment', async () => {
  const s = store(), targetState = {};
  s.targetContext = { id: 'target-one' };
  s.centralRequest = async () => ({ ETag: '"saved"', ListItemAllFields: { Id: 1 }, ListItemEntityTypeFullName: 'SP.Data.Definitions' });
  s.updateTarget = async action => action(targetState);
  await s.writeFile('/definitions/run.json', { operationKind: 'Assets', status: 'Succeeded', releaseId: 'asset-release' },
    '"old"', solution().id, 'Run', 'asset-release');
  assert.strictEqual(targetState.lastSuccessful.Assets, 'asset-release');
  assert.strictEqual(targetState.lastSuccessful.Infrastructure, undefined);
  await s.writeFile('/definitions/run.json', { operationKind: 'Assets', status: 'Failed', releaseId: 'failed-release' },
    '"saved"', solution().id, 'Run', 'failed-release');
  assert.strictEqual(targetState.lastSuccessful.Assets, 'asset-release');
});
test('asset deployment retains a recoverable failed run and never overwrites collided content', async () => {
  const content = documentContent('logo.png', 'logo'); content.document.asset = true;
  const definition = solution(); definition.resources = []; definition.pages = []; definition.documents = [content.document];
  const h = pageAdapterHarness(definition); h.contents[content.document.id] = content.bytes; h.s.checkEnvironment = async () => true;
  const collection = h.s.collection;
  h.s.collection = async path => path.includes('/items?$select=FileRef&$filter=FileDirRef') ? [] : collection(path);
  const reviewed = await h.s.reviewAssets(h.stored);
  h.s.deployAssetFiles = async () => { throw new Error('Farm blocked asset upload'); };
  await rejects(() => h.s.deployAssets(h.stored, reviewed, definition.name, () => {}), /Farm blocked asset upload.*Run lock retained/);
  assert(h.s.lock); assert(h.reports.some(report => report.status === 'Failed' && report.operations[0].status === 'Uncertain'));
});
function pageCreationHarness(definition = plannedPageDefinition()) {
  const h = pageAdapterHarness(definition);
  let draft = e.clone(definition); let draftEtag = h.stored.draftEtag;
  const read = h.s.request; const write = h.s.writeFile;
  h.s.request = async (path, ...args) => path.endsWith('/EffectiveBasePermissions')
    ? { Low: h.s.denyPageAdd ? 0 : 6, High: 0 } : read(path, ...args);
  h.s.readDefinition = async () => ({ definition: e.clone(draft), etag: draftEtag });
  h.s.writeFile = async (url, value, etag, ...args) => {
    if (url.includes('/page-ownership-') && h.claims[url.slice(url.lastIndexOf('/') + 1)] && !etag) { throw new Error('409 duplicate immutable claim'); }
    if (url.endsWith('-draft.json')) {
      assert.strictEqual(etag, draftEtag);
      draft = e.clone(value); draftEtag = '"' + (Number(draftEtag.replace(/"/g, '')) + 1) + '"';
      h.draft = e.clone(draft);
      await write(url, value, etag, ...args); return draftEtag;
    }
    return write(url, value, etag, ...args);
  };
  h.draft = draft;
  return h;
}
function incompleteModernPageHarness() {
  const definition = plannedPageDefinition(); definition.pageFolderLocked = true;
  const h = pageCreationHarness(definition); const page = definition.pages[0]; const url = page.serverRelativeUrl;
  h.folders.add('/sites/test/SitePages/WFM');
  for (const [path, pageId] of [['/sites/test/SitePages/WFM', '$folder'], [url, page.id]]) {
    h.claims['page-ownership-' + pp.pageFingerprint(path.toLowerCase()) + '.json'] = { solutionId: definition.id, pageId, url: path };
  }
  h.fields.push({ InternalName: 'WikiField', TypeAsString: 'Note', ReadOnlyField: false, FromBaseType: true });
  h.files[url] = { item: { __metadata: { etag: '"1"', type: 'SP.Data.SitePagesItem' }, Id: 41, Title: page.title,
    CanvasContent1: null, LayoutWebpartsContent: null, WikiField: null, PageLayoutType: 'Article', PromotedState: 0, Description: null,
    ClientSideApplicationId: '00000000-0000-0000-0000-000000000000', ContentTypeId: '0x0101080011223344556677889900112233445566' },
    checkout: 0, level: 255, customized: 1, parts: [] };
  return h;
}
test('page reads explicitly include hidden identity and recover an already-modern page without rewriting it', async () => {
  const h = incompleteModernPageHarness(); const definition = h.stored.definition; const page = definition.pages[0]; const url = page.serverRelativeUrl;
  const file = h.files[url]; Object.assign(file.item, modernPageIdentity); file.checkout = 2; file.level = 2;
  const raw = await h.s.request("/web/getFileByServerRelativeUrl('" + url + "')/listItemAllFields");
  assert.strictEqual(raw.ClientSideApplicationId, undefined); assert.strictEqual(raw.ContentTypeId, undefined);
  const plan = await h.s.reviewPageCreation(h.stored);
  assert.strictEqual(plan.pages[0].recoverable, true); assert.strictEqual(plan.pages[0].needsModernSetup, false);
  const captured = await h.s.capturePage(url, definition);
  const archive = JSON.parse(captured.snapshot.archive);
  assert.strictEqual(archive.ClientSideApplicationId, modernPageIdentity.ClientSideApplicationId);
  assert.strictEqual(archive.ContentTypeId, modernPageIdentity.ContentTypeId);
  assert.strictEqual(captured.description, page.description); assert.strictEqual(h.writes.length, 0);
  file.item.ClientSideApplicationId = '00000000-0000-0000-0000-000000000000';
  await rejects(() => h.s.capturePage(url, definition), /application: 00000000-0000-0000-0000-000000000000/);
  file.item.ClientSideApplicationId = 'Unexpected private text';
  await rejects(() => h.s.capturePage(url, definition), /application: missing or invalid/);
  assert.strictEqual(h.writes.length, 0);
});
test('explicit layout selection verifies authoring and deployment when wildcard item reads omit PageLayoutType', async () => {
  for (const authoring of [true, false]) {
    const h = authoring ? pageCreationHarness() : pageAdapterHarness();
    const plan = authoring ? await h.s.reviewPageCreation(h.stored) : await h.s.reviewPages(h.stored);
    const report = await (authoring ? h.s.createDraftPages(h.stored, plan, () => {}) :
      h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}));
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
    const url = plan.pages[0].url;
    const raw = await h.s.request("/web/getFileByServerRelativeUrl('" + url + "')/listItemAllFields?$select=*,ClientSideApplicationId,ContentTypeId");
    assert.strictEqual(raw.PageLayoutType, undefined);
    const captured = await h.s.capturePage(url, authoring ? h.draft : undefined);
    assert.strictEqual(captured.snapshot.metadata.PageLayoutType, 'Article');
    assert.strictEqual(JSON.parse(captured.snapshot.archive).PageLayoutType, 'Article');
    if (authoring) {
      assert.strictEqual(h.draft.pages[0].snapshot.metadata.PageLayoutType, 'Article');
    } else {
      const repeated = await h.s.reviewPages(h.stored);
      assert.strictEqual(repeated.pages[0].action, 'Unchanged');
    }
  }
});
test('new authored and deployed pages initialize both modern identity fields using the verified library content type', async () => {
  for (const authoring of [true, false]) {
    const h = authoring ? pageCreationHarness() : pageAdapterHarness();
    const plan = authoring ? await h.s.reviewPageCreation(h.stored) : await h.s.reviewPages(h.stored);
    assert.strictEqual(plan.blockers.length, 0);
    await (authoring ? h.s.createDraftPages(h.stored, plan, () => {}) : h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}));
    const item = h.files[plan.pages[0].url].item;
    assert.strictEqual(item.ClientSideApplicationId, modernPageIdentity.ClientSideApplicationId);
    assert.strictEqual(item.ContentTypeId, h.contentTypes[0].Id.StringValue);
    const write = h.writes.findIndex(value => value.method === 'MERGE' && value.path.endsWith('/listItemAllFields'));
    const checkin = h.writes.findIndex(value => /CheckIn/.test(value.path));
    assert(write >= 0 && checkin > write);
    assert.strictEqual(JSON.parse(h.writes[write].body).ClientSideApplicationId, modernPageIdentity.ClientSideApplicationId);
  }
});
test('authoring, deployment and missing-owned-page retries create a ClientSidePage file, not a classic template with modern metadata', async () => {
  for (const scenario of ['authoring', 'deployment', 'reserved-retry']) {
    const h = scenario === 'deployment' ? pageAdapterHarness() :
      scenario === 'reserved-retry' ? incompleteModernPageHarness() : pageCreationHarness();
    if (scenario === 'reserved-retry') { delete h.files[h.stored.definition.pages[0].serverRelativeUrl]; }
    const plan = scenario === 'deployment' ? await h.s.reviewPages(h.stored) : await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.blockers.length, 0, scenario);
    if (scenario === 'reserved-retry') { assert.strictEqual(plan.pages[0].reuseReservation, true); }
    await (scenario === 'deployment' ? h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}) :
      h.s.createDraftPages(h.stored, plan, () => {}));
    const creations = h.writes.filter(write => /AddTemplateFile/.test(write.path));
    assert.strictEqual(creations.length, 1, scenario);
    assert(/,templateFileType=3\)$/.test(creations[0].path), scenario);
    assert.strictEqual(h.files[plan.pages[0].url].templateFileType, 3, scenario);
    assert.strictEqual(h.files[plan.pages[0].url].checkout, 2, scenario);
    assert.strictEqual(h.files[plan.pages[0].url].level, 2, scenario);
    assert(!h.writes.some(write => /\/Publish|\/Approve|\/recycle|\/delete|overwrite=true/i.test(write.path)), scenario);
  }
});
test('modern identity capability and content-type failures block authoring before any write', async () => {
  for (const scenario of ['missing-app', 'readonly-app', 'wrong-app-type', 'missing-type-field', 'readonly-impostor-type', 'no-modern-type', 'hidden-type', 'ambiguous-types', 'missing-parent']) {
    const h = pageCreationHarness();
    const app = h.fields.find(value => value.InternalName === 'ClientSideApplicationId');
    const type = h.fields.find(value => value.InternalName === 'ContentTypeId');
    if (scenario === 'missing-app') { h.fields.splice(h.fields.indexOf(app), 1); }
    if (scenario === 'readonly-app') { app.ReadOnlyField = true; }
    if (scenario === 'wrong-app-type') { app.TypeAsString = 'Text'; }
    if (scenario === 'missing-type-field') { h.fields.splice(h.fields.indexOf(type), 1); }
    if (scenario === 'readonly-impostor-type') { type.Id = fieldId; }
    if (scenario === 'no-modern-type') { h.contentTypes[0].Id.StringValue = '0x010108'; }
    if (scenario === 'hidden-type') { h.contentTypes[0].Hidden = true; }
    if (scenario === 'ambiguous-types') { h.contentTypes.push({ Id: { StringValue: modernPageIdentity.ContentTypeId.slice(0, -2) + 'FF' }, Hidden: false,
      Parent: { Id: { StringValue: '0x0101009D1CB255DA76424F860D91F20E6C4118' } } }); }
    if (scenario === 'missing-parent') { delete h.contentTypes[0].Parent; }
    const plan = await h.s.reviewPageCreation(h.stored);
    assert(plan.blockers.length, scenario);
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /blocked|changed/);
    assert.strictEqual(h.writes.length, 0, scenario);
  }
});
test('built-in read-only ContentTypeId and mixed Site Page, Repost, Folder and HTML types select the verified Site Page without schema changes', async () => {
  const h = pageCreationHarness();
  const field = h.fields.find(value => value.InternalName === 'ContentTypeId'); const before = e.clone(field);
  h.contentTypes.forEach(value => { value.Name = 'Localized name'; }); h.contentTypes.reverse();
  const plan = await h.s.reviewPageCreation(h.stored);
  assert.strictEqual(plan.blockers.length, 0); assert.strictEqual(plan.modernContentTypeId, modernPageIdentity.ContentTypeId);
  assert.strictEqual(field.ReadOnlyField, true); assert.strictEqual(field.Hidden, true); assert.strictEqual(h.writes.length, 0);
  await h.s.createDraftPages(h.stored, plan, () => {});
  assert.deepStrictEqual(field, before); assert.strictEqual(h.files[plan.pages[0].url].item.ContentTypeId, modernPageIdentity.ContentTypeId);
  assert(!h.writes.some(value => /\/fields(?:\/|\(|$)/.test(value.path)));
  assert(h.draft.pages[0].snapshot);
  const repostOnly = pageCreationHarness(); repostOnly.contentTypes.splice(0, 1);
  const blocked = await repostOnly.s.reviewPageCreation(repostOnly.stored);
  assert(blocked.blockers.some(issue => /parent lineage/.test(issue)));
  assert.strictEqual(repostOnly.writes.length, 0);
});
test('a deleted owned page can be recreated using its unchanged matching reservation without deleting or rewriting the claim', async () => {
  for (const uppercaseUrl of [false, true]) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const url = page.serverRelativeUrl;
    const oldFile = h.files[url]; delete h.files[url];
    const name = 'page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json';
    const claim = h.claims[name]; if (uppercaseUrl) { claim.url = claim.url.toUpperCase(); }
    const before = e.clone(claim);
    const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.pages[0].reuseReservation, true); assert.strictEqual(plan.pages[0].recoverable, false);
    assert.strictEqual(plan.blockers.length, 0); assert(plan.warnings.some(issue => /matching ownership reservation/.test(issue)));
    assert.strictEqual(h.writes.length, 0);
    const report = await h.s.createDraftPages(h.stored, plan, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
    assert.notStrictEqual(h.files[url], oldFile); assert.strictEqual(h.claims[name], claim); assert.deepStrictEqual(claim, before);
    assert(!h.writes.some(value => value.path.endsWith('/' + name)));
    assert(!h.writes.some(value => /\/recycle|\/delete|overwrite=true/i.test(value.path)));
    assert.strictEqual(h.files[url].item.ContentTypeId, modernPageIdentity.ContentTypeId);
    assert.strictEqual(h.files[url].item.ClientSideApplicationId, modernPageIdentity.ClientSideApplicationId);
    assert.strictEqual(h.files[url].checkout, 2); assert.strictEqual(h.files[url].level, 2);
    assert(h.draft.pages[0].snapshot); assert.strictEqual(h.draft.pages[0].id, page.id); assert.strictEqual(h.draft.pages[0].create, true);
    assert(report.operations[0].label.includes('Recreate missing owned draft page'));
  }
});
test('missing-page retries never reuse a foreign or unverifiable reservation', async () => {
  for (const scenario of ['solution', 'page', 'url', 'missing-url', 'invalid-url']) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const url = page.serverRelativeUrl;
    delete h.files[url];
    const claim = h.claims['page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json'];
    if (scenario === 'solution') { claim.solutionId = 'another-solution'; }
    if (scenario === 'page') { claim.pageId = 'another-page'; }
    if (scenario === 'url') { claim.url = '/sites/test/SitePages/WFM/Another.aspx'; }
    if (scenario === 'missing-url') { delete claim.url; }
    if (scenario === 'invalid-url') { claim.url = 42; }
    const before = e.clone(h.claims); const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.pages[0].reuseReservation, false, scenario); assert(plan.blockers.length, scenario);
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /changed|blocked/);
    assert.strictEqual(h.writes.length, 0, scenario); assert.deepStrictEqual(h.claims, before, scenario); assert(!h.files[url]);
  }
});
test('a changed reservation or a reappearing page invalidates a missing-page retry before writes', async () => {
  for (const scenario of ['file', 'claim', 'removed-claim']) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const url = page.serverRelativeUrl; delete h.files[url];
    const plan = await h.s.reviewPageCreation(h.stored);
    const name = 'page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json';
    if (scenario === 'file') { h.files[url] = { item: { ...modernPageIdentity, Title: 'External page' }, checkout: 2, level: 2 }; }
    if (scenario === 'claim') { h.claims[name].pageId = 'another-page'; }
    if (scenario === 'removed-claim') { delete h.claims[name]; }
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /changed|blocked/);
    assert.strictEqual(h.writes.length, 0, scenario);
    if (scenario === 'file') { assert.strictEqual(h.files[url].item.Title, 'External page'); }
  }
});
test('missing-page retries recheck reservation ownership under lock and file absence immediately before template creation', async () => {
  for (const scenario of ['claim-under-lock', 'file-before-template']) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const url = page.serverRelativeUrl; delete h.files[url];
    const plan = await h.s.reviewPageCreation(h.stored);
    if (scenario === 'claim-under-lock') {
      const original = h.s.lockedRow;
      h.s.lockedRow = async (...args) => {
        await original(...args); h.claims['page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json'].pageId = 'another-page';
      };
    } else {
      const ensure = h.s.ensurePageFolder;
      h.s.ensurePageFolder = async (...args) => {
        await ensure.apply(h.s, args);
        if (args[0] === '/sites/test/SitePages/WFM') { h.files[url] = { item: { Title: 'Concurrent external file' } }; }
      };
    }
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /appeared|reservation changed/);
    assert(h.s.lock); assert(!h.writes.some(value => /AddTemplateFile/.test(value.path)));
    assert(!h.draft.pages[0].snapshot);
    assert(h.reports.some(value => value.status === 'Failed' && value.operations[0].status === 'Uncertain'));
    if (scenario === 'file-before-template') { assert.strictEqual(h.files[url].item.Title, 'Concurrent external file'); }
  }
});
test('missing owned reservation review enables only explicit creation and keeps recapture unavailable in every button mode', async () => {
  const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; delete h.files[page.serverRelativeUrl];
  const plan = await h.s.reviewPageCreation(h.stored); const component = managerHarness(e.clone(h.stored.definition));
  component.state.stored = h.stored; component.state.pageCreation = plan;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode; const rendered = component.renderPages();
    const html = require('react-dom/server').renderToStaticMarkup(rendered);
    assert(html.includes(uiStrings.PageReservedRetry)); assert(html.includes(uiStrings.PageReservedRetryHelp));
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageCreateDrafts).props.disabled, false);
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageRefresh).props.disabled, true);
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageRecaptureAll).props.disabled, true);
  }
  component.state.stored = Object.assign({}, h.stored, { runId: 'active-run' });
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageCreateDrafts).props.disabled, true);
  assert.strictEqual(h.writes.length, 0);
});
test('Article metadata and an empty canvas are not accepted as proof of a modern page', async () => {
  for (const identity of [{}, { ContentTypeId: modernPageIdentity.ContentTypeId },
    { ClientSideApplicationId: modernPageIdentity.ClientSideApplicationId, ContentTypeId: '0x010108' },
    { ClientSideApplicationId: '00000000-0000-0000-0000-000000000000', ContentTypeId: modernPageIdentity.ContentTypeId }]) {
    const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Classic.aspx';
    h.files[url] = { item: { ...identity, Title: 'Classic', PageLayoutType: 'Article', CanvasContent1: '', LayoutWebpartsContent: '', PromotedState: 0 } };
    await rejects(() => h.s.capturePage(url, solution()), /Not a verified modern Site Page/);
    assert.strictEqual(h.writes.length, 0);
  }
  const h = pageAdapterHarness(); const first = await h.s.reviewPages(h.stored);
  h.files[first.pages[0].url] = { item: { __metadata: { etag: '"1"' }, Title: 'Classic', PageLayoutType: 'Article', CanvasContent1: '' }, checkout: 2, level: 2 };
  const blocked = await h.s.reviewPages(h.stored);
  assert(blocked.blockers.some(issue => /Not a verified modern Site Page/.test(issue)));
  assert.strictEqual(h.writes.length, 0);
  const archived = pageAdapterHarness();
  archived.stored.definition.pages[0].snapshot.archive = JSON.stringify({ PageLayoutType: 'Article', CanvasContent1: '', ContentTypeId: '0x010108' });
  assert((await archived.s.validatePages(archived.stored.definition)).blockers.some(issue => /Not a verified modern Site Page/.test(issue)));
  assert.strictEqual(archived.writes.length, 0);
});
test('modern setup preserves native Article layout and tolerates only equivalent null/empty content normalization', async () => {
  const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0];
  delete h.files[page.serverRelativeUrl].item.PageLayoutType;
  const plan = await h.s.reviewPageCreation(h.stored);
  h.s.pageWriteOverride = { PageLayoutType: 'Article', CanvasContent1: '', LayoutWebpartsContent: '', Description: '' };
  const report = await h.s.completeModernPageSetup(h.stored, plan, page.id, true, () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.draft.pages[0].description, page.description);
  assert.strictEqual(h.draft.pages[0].canvas, '');
  const changed = incompleteModernPageHarness(); const review = await changed.s.reviewPageCreation(changed.stored);
  changed.s.pageWriteOverride = { WikiField: 'Unexpected classic content' };
  await rejects(() => changed.s.completeModernPageSetup(changed.stored, review, review.pages[0].id, true, () => {}),
    /content changed while completing modern setup.*Run lock retained/);
  assert(changed.s.lock); assert(!changed.writes.some(value => /CheckIn/.test(value.path)));
});
test('explicit modern setup preserves the owned blank page file and content then saves a verified modern minor draft', async () => {
  for (const checkout of [0, 2]) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const file = h.files[page.serverRelativeUrl];
    file.checkout = checkout; file.level = checkout === 0 ? 255 : 2;
    const before = e.clone(file.item); const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.pages[0].needsModernSetup, true); assert.strictEqual(plan.pages[0].recoverable, false);
    assert.strictEqual(plan.pages[0].setupBlockers.length, 0); assert.strictEqual(h.writes.length, 0);
    await rejects(() => h.s.capturePage(page.serverRelativeUrl, h.stored.definition), /minor draft|Not a verified modern/);
    await rejects(() => h.s.completeModernPageSetup(h.stored, plan, page.id, false, () => {}), /explicit confirmation/);
    assert.strictEqual(h.writes.length, 0);
    const report = await h.s.completeModernPageSetup(h.stored, plan, page.id, true, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
    assert.strictEqual(h.files[page.serverRelativeUrl], file);
    assert.strictEqual(file.item.ClientSideApplicationId, modernPageIdentity.ClientSideApplicationId);
    assert.strictEqual(file.item.ContentTypeId, modernPageIdentity.ContentTypeId);
    for (const name of Object.keys(before).filter(name => !['__metadata', 'ClientSideApplicationId', 'ContentTypeId'].includes(name))) {
      assert.deepStrictEqual(file.item[name], before[name], name);
    }
    const writes = h.writes.filter(value => value.method === 'MERGE' && value.path.endsWith('/listItemAllFields'));
    assert.strictEqual(writes.length, 1);
    assert.deepStrictEqual(Object.keys(JSON.parse(writes[0].body)).sort(), ['ClientSideApplicationId', 'ContentTypeId', '__metadata'].sort());
    assert(!h.writes.some(value => /AddTemplateFile|\/Publish|\/Approve|\/recycle|\/delete|overwrite=true/i.test(value.path)));
    assert.strictEqual(file.checkout, 2); assert.strictEqual(file.level, 2);
    assert(h.draft.pages[0].snapshot); assert.strictEqual(h.draft.pages[0].id, page.id);
    assert.strictEqual(h.draft.pages[0].create, true); assert.strictEqual(h.draft.pages[0].description, page.description);
    assert(h.reports.some(value => value.status === 'Succeeded' && /Complete modern draft setup/.test(value.operations[0].label)));
  }
});
test('modern setup refuses classic content, customized templates, foreign state and unverifiable prerequisites without writes', async () => {
  for (const scenario of ['canvas', 'layout-content', 'wiki', 'publishing-content', 'parts', 'parts-unavailable', 'customized', 'unknown-template',
    'foreign-app', 'unknown-type', 'missing-canvas', 'missing-wiki', 'etag', 'foreign-checkout', 'unknown-checkout', 'published',
    'title', 'layout', 'promotion', 'permission', 'minor', 'missing-content-type']) {
    const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const file = h.files[page.serverRelativeUrl];
    if (scenario === 'canvas') { file.item.CanvasContent1 = '<p>Modern content</p>'; }
    if (scenario === 'layout-content') { file.item.LayoutWebpartsContent = 'Existing banner'; }
    if (scenario === 'wiki') { file.item.WikiField = '<p>Classic content</p>'; }
    if (scenario === 'publishing-content') { file.item.PublishingPageContent = '<p>Publishing content</p>'; }
    if (scenario === 'parts') { file.parts.push({ Id: fieldId }); }
    if (scenario === 'parts-unavailable') { h.s.classicPartsError = true; }
    if (scenario === 'customized') { file.customized = 2; }
    if (scenario === 'unknown-template') { delete file.customized; }
    if (scenario === 'foreign-app') { file.item.ClientSideApplicationId = fieldId; }
    if (scenario === 'unknown-type') { file.item.ContentTypeId = '0x01010000'; }
    if (scenario === 'missing-canvas') { delete file.item.CanvasContent1; }
    if (scenario === 'missing-wiki') { delete file.item.WikiField; }
    if (scenario === 'etag') { delete file.item.__metadata.etag; }
    if (scenario === 'foreign-checkout') { h.s.checkoutOwner = 99; }
    if (scenario === 'unknown-checkout') { delete file.checkout; }
    if (scenario === 'published') { file.checkout = 2; file.level = 1; }
    if (scenario === 'title') { file.item.Title = 'Changed title'; }
    if (scenario === 'layout') { file.item.PageLayoutType = 'Home'; }
    if (scenario === 'promotion') { file.item.PromotedState = 2; }
    if (scenario === 'permission') { h.s.denyPageAdd = true; }
    if (scenario === 'minor') { h.s.minorVersions = false; }
    if (scenario === 'missing-content-type') { h.contentTypes.splice(0); }
    const before = e.clone(file); const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.pages[0].needsModernSetup, true, scenario);
    assert(plan.pages[0].setupBlockers.length, scenario);
    await rejects(() => h.s.completeModernPageSetup(h.stored, plan, page.id, true, () => {}), /changed|blocked/);
    assert.deepStrictEqual(e.clone(file), before, scenario); assert.strictEqual(h.writes.length, 0, scenario);
  }
});
test('modern setup rejects stale reviews and rechecks page content after checkout with an uncertain journal on races', async () => {
  const stale = incompleteModernPageHarness(); const first = await stale.s.reviewPageCreation(stale.stored);
  stale.files[first.pages[0].url].item.__metadata.etag = '"99"';
  await rejects(() => stale.s.completeModernPageSetup(stale.stored, first, first.pages[0].id, true, () => {}), /changed|blocked/);
  assert.strictEqual(stale.writes.length, 0);
  const h = incompleteModernPageHarness(); const page = h.stored.definition.pages[0]; const file = h.files[page.serverRelativeUrl];
  file.checkout = 2; file.level = 2;
  const plan = await h.s.reviewPageCreation(h.stored); const original = h.s.request;
  h.s.request = async (...args) => {
    const result = await original(...args);
    if (args[0].endsWith('/CheckOut()')) { file.item.WikiField = 'Concurrent classic edit'; }
    return result;
  };
  await rejects(() => h.s.completeModernPageSetup(h.stored, plan, page.id, true, () => {}), /content changed.*Run lock retained/);
  assert(h.s.lock); assert.strictEqual(file.item.WikiField, 'Concurrent classic edit');
  assert(!h.writes.some(value => /CheckIn/.test(value.path) || value.method === 'MERGE' && value.path.endsWith('/listItemAllFields')));
  assert(h.reports.some(value => value.status === 'Failed' && value.operations[0].status === 'Uncertain'));
});
test('ignored modern identity writes never reach check-in or successful capture for creation or setup', async () => {
  for (const setup of [false, true]) {
    for (const [name, value] of [['ClientSideApplicationId', '00000000-0000-0000-0000-000000000000'], ['ContentTypeId', '0x010108']]) {
      const h = setup ? incompleteModernPageHarness() : pageCreationHarness();
      const plan = await h.s.reviewPageCreation(h.stored); h.s.pageWriteOverride = { [name]: value };
      await rejects(() => setup ? h.s.completeModernPageSetup(h.stored, plan, plan.pages[0].id, true, () => {})
        : h.s.createDraftPages(h.stored, plan, () => {}), /Not a verified modern Site Page.*Run lock retained/);
      assert(h.s.lock); assert(!h.writes.some(value => /CheckIn/.test(value.path))); assert(!h.draft.pages[0].snapshot);
    }
  }
});
test('modern setup UI requires page-specific approval and wires the explicit action in every button mode', async () => {
  const h = incompleteModernPageHarness(); const plan = await h.s.reviewPageCreation(h.stored); let received;
  const component = managerHarness(e.clone(h.stored.definition), {
    completeModernPageSetup: async (...args) => { received = args; return { id: 'modern-setup-run', status: 'Succeeded', operations: [] }; },
    load: async () => h.stored
  });
  component.state.stored = h.stored; component.state.pageCreation = plan;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode; component.state.pageSetupApproved = undefined;
    const rendered = component.renderPages(); const html = require('react-dom/server').renderToStaticMarkup(rendered);
    assert(html.includes(uiStrings.PageSetupNeeded)); assert(html.includes(uiStrings.PageSetupHelp)); assert(html.includes(uiStrings.PageSetupApprove));
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageRefresh).props.disabled, true);
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageSetupComplete).props.disabled, true);
    component.state.pageSetupApproved = plan.pages[0].id;
    assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageSetupComplete).props.disabled, false);
  }
  await buttonByLabel(component.renderPages(), uiStrings.PageSetupComplete).props.onClick();
  assert.strictEqual(received[1], plan); assert.strictEqual(received[2], plan.pages[0].id); assert.strictEqual(received[3], true);
  assert.strictEqual(typeof received[4], 'function'); assert.strictEqual(component.state.error, '');
});
test('planned pages roundtrip through ZIP and reject unsafe folders, filenames and duplicate URLs', async () => {
  const definition = plannedPageDefinition();
  e.validateSolution(definition);
  const transferred = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [] }));
  assert.deepStrictEqual(transferred.solution.pages, definition.pages);
  assert.strictEqual(transferred.solution.pageFolder, 'WFM');
  for (const folder of ['Forms', '../WFM', 'WFM/Sub', '', 'WFM%2f']) {
    const invalid = e.clone(definition); invalid.pageFolder = folder;
    assert.throws(() => e.validateSolution(invalid), /folder|Forms/i);
  }
  for (const filename of ['../Home.aspx', 'Nested/Home.aspx', 'Home.html', 'Home.aspx?x=1']) {
    const invalid = e.clone(definition); invalid.pages[0].serverRelativeUrl = '/sites/test/SitePages/WFM/' + filename;
    assert.throws(() => e.validateSolution(invalid));
  }
  const duplicate = e.clone(definition.pages[0]); duplicate.id = 'other-page'; duplicate.serverRelativeUrl = duplicate.serverRelativeUrl.toLowerCase();
  definition.pages.push(duplicate);
  assert.throws(() => e.validateSolution(definition), /Page URLs/i);
});
test('blank page authoring reviews and creates without a published release then saves captured minor drafts', async () => {
  const h = pageCreationHarness(); h.stored.currentRelease = '';
  const plan = await h.s.reviewPageCreation(h.stored);
  assert.strictEqual(plan.blockers.length, 0); assert.strictEqual(h.writes.length, 0);
  const report = await h.s.createDraftPages(h.stored, plan, () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
  const item = h.files[plan.pages[0].url];
  assert.strictEqual(item.item.Title, 'Workflow Home');
  assert.strictEqual(item.item.Description, 'Solution landing page');
  assert.strictEqual(item.item.CanvasContent1, ''); assert.strictEqual(item.level, 2); assert.strictEqual(item.checkout, 2);
  assert.strictEqual(h.draft.pageFolderLocked, true);
  assert.strictEqual(h.draft.pages[0].id, 'new-page'); assert.strictEqual(h.draft.pages[0].create, true);
  assert(h.draft.pages[0].snapshot); assert(h.draft.pages[0].capturedAt);
  assert(h.writes.some(write => /checkintype=0/.test(write.path)));
  assert(!h.writes.some(write => /\/Publish|\/Approve|breakroleinheritance|navigation/i.test(write.path)));
});
test('blank page authoring accepts null empty content and preserves a description SharePoint leaves empty', async () => {
  const h = pageCreationHarness(); h.s.normalizeEmptyPageContent = true; h.s.ignorePageDescription = true;
  const plan = await h.s.reviewPageCreation(h.stored);
  assert.strictEqual(plan.writeDescription, true);
  const progress = [];
  const report = await h.s.createDraftPages(h.stored, plan, value => progress.push(value));
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
  assert.strictEqual(report.warnings.length, 1); assert(report.warnings[0].includes('optional Description empty'));
  const file = h.files[plan.pages[0].url];
  assert.strictEqual(file.item.CanvasContent1, null); assert.strictEqual(file.item.LayoutWebpartsContent, null);
  assert.strictEqual(file.item.Description, null); assert.strictEqual(file.level, 2); assert.strictEqual(file.checkout, 2);
  assert.strictEqual(h.draft.pages[0].description, 'Solution landing page');
  assert.strictEqual(h.draft.pages[0].canvas, ''); assert(h.draft.pages[0].snapshot);
  assert.strictEqual(h.draft.pages[0].snapshot.metadata.Description, undefined);
  const recaptured = await h.s.capturePage(plan.pages[0].url, h.draft, []);
  assert.strictEqual(recaptured.description, 'Solution landing page'); assert.strictEqual(recaptured.canvas, '');
  const transferred = await packages.importPackage(await packages.exportPackage({ solution: h.draft, contents: [] }));
  assert.strictEqual(transferred.solution.pages[0].description, 'Solution landing page');
  assert(h.reports.some(value => value.status === 'Succeeded' && value.warnings && value.warnings.length === 1));
  assert.strictEqual(progress[progress.length - 1].warnings.length, 1);
  const html = require('react-dom/server').renderToStaticMarkup(managerHarness(solution()).renderReport(report, false));
  assert(html.includes('optional Description empty')); assert(html.includes('role="status"'));
});
test('blank page warnings never waive changed title, canvas, layout, promotion or nonempty description', async () => {
  for (const [name, value] of [['Title', 'Wrong title'], ['CanvasContent1', '<p>Unexpected content</p>'],
    ['LayoutWebpartsContent', 'Unexpected layout'], ['PageLayoutType', 'Home'], ['PageLayoutType', ''],
    ['PageLayoutType', null], ['PageLayoutType', undefined], ['PromotedState', 2], ['Description', 'Different description']]) {
    const h = pageCreationHarness(); h.s.ignorePageDescription = true; h.s.pageWriteOverride = { [name]: value };
    const plan = await h.s.reviewPageCreation(h.stored);
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), new RegExp('verification failed.*' + name + '.*Run lock retained'));
    assert(h.s.lock, name); assert.strictEqual(h.files[plan.pages[0].url].checkout, 0, name);
    assert(!h.writes.some(write => /CheckIn/.test(write.path)), name);
    assert(h.reports.some(value => value.status === 'Failed' && value.operations[0].status === 'Uncertain'), name);
  }
});
test('published page content still requires an exact Description write even when SharePoint leaves it empty', async () => {
  const h = pageAdapterHarness(); h.s.ignorePageDescription = true;
  const plan = await h.s.reviewPages(h.stored);
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /verification failed.*Description.*Run lock retained/);
  assert(h.s.lock); assert(!h.writes.some(write => /CheckIn/.test(write.path)));
});
test('null canvases require a registered solution-authored page and a verified modern layout', async () => {
  const h = pageCreationHarness();
  const url = '/sites/test/SitePages/WFM/Home.aspx';
  h.files[url] = { item: { Id: 41, Title: 'Workflow Home', CanvasContent1: null, LayoutWebpartsContent: null, PageLayoutType: 'Article' } };
  await rejects(() => h.s.capturePage(url), /does not expose a supported canvas/);
  h.files[url].item.PageLayoutType = 'WikiPage';
  await rejects(() => h.s.capturePage(url, h.stored.definition), /verified modern Article\/Home/);
  delete h.files[url].item.CanvasContent1;
  await rejects(() => h.s.capturePage(url, h.stored.definition), /does not expose a supported canvas/);
});
test('page creation rejects unowned folders, conflicting files, missing permissions and required custom fields before writes', async () => {
  for (const scenario of ['folder', 'file', 'permission', 'minor', 'custom']) {
    const h = pageCreationHarness();
    if (scenario === 'folder') { h.s.collection = ((original) => async path => {
      const result = await original(path);
      if (path.includes('/folders?')) { result.push({ ServerRelativeUrl: '/sites/test/SitePages/WFM' }); } return result;
    })(h.s.collection); }
    if (scenario === 'file') { h.files['/sites/test/SitePages/WFM/Home.aspx'] = {}; }
    if (scenario === 'permission') { h.s.denyPageAdd = true; }
    if (scenario === 'minor') { h.s.minorVersions = false; }
    if (scenario === 'custom') { h.fields.push({ InternalName: 'RequiredCode', Required: true, ReadOnlyField: false }); }
    const plan = await h.s.reviewPageCreation(h.stored);
    assert(plan.blockers.length, scenario);
    await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /blocked|changed/);
    assert.strictEqual(h.writes.length, 0, scenario);
  }
});
test('interrupted creation enables read-only owned-page recovery and preserves remaining planned definitions', async () => {
  const definition = plannedPageDefinition();
  const second = e.clone(definition.pages[0]); second.id = 'second'; second.serverRelativeUrl = '/sites/test/SitePages/WFM/Second.aspx';
  definition.pages.push(second);
  const h = pageCreationHarness(definition); h.s.failCheckIn = true;
  const originalPlan = await h.s.reviewPageCreation(h.stored);
  await rejects(() => h.s.createDraftPages(h.stored, originalPlan, () => {}), /Check-in interrupted.*Run lock retained/);
  assert(h.s.lock); assert(!h.draft.pages[0].snapshot);
  const current = await h.s.readDefinition();
  const recoveredStored = Object.assign({}, h.stored, { definition: current.definition, draftEtag: current.etag });
  h.s.lock = ''; h.files[originalPlan.pages[0].url].checkout = 2; h.s.failCheckIn = false;
  const writes = h.writes.length;
  const plan = await h.s.reviewPageCreation(recoveredStored);
  assert.strictEqual(plan.pages[0].recoverable, true); assert.strictEqual(plan.pages[1].recoverable, false);
  assert(plan.blockers.some(issue => /Recapture Page and Save Draft/.test(issue)));
  const captured = [];
  const component = managerHarness(e.clone(current.definition), {
    capturePage: async (...args) => { captured.push(args[0]); return h.s.capturePage(...args); },
    save: async draft => savedDefinition(draft)
  });
  component.state.stored = recoveredStored; component.state.pageCreation = plan;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const rendered = component.renderPages();
    const html = require('react-dom/server').renderToStaticMarkup(rendered);
    assert(html.includes(uiStrings.PageRecoveryNeeded)); assert(html.includes(uiStrings.PageOpen));
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageEditDefinition).props.disabled, true);
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageRefresh).props.disabled, false);
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageCreateDrafts).props.disabled, true);
  }
  await buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.onClick();
  assert.strictEqual(component.state.error, ''); assert.deepStrictEqual(captured, [originalPlan.pages[0].url]);
  assert(component.state.design.pages[0].snapshot);
  assert.strictEqual(component.state.design.pages[0].id, definition.pages[0].id);
  assert.strictEqual(component.state.design.pages[0].create, true);
  assert.strictEqual(component.state.design.pages[0].description, definition.pages[0].description);
  assert(!component.state.design.pages[1].snapshot); assert.strictEqual(component.dirty(), true);
  assert(!component.state.stored.definition.pages[0].snapshot); assert.strictEqual(component.state.pageCreation, undefined);
  await component.save();
  assert(component.state.stored.definition.pages[0].snapshot); assert.strictEqual(component.dirty(), false);
  h.s.readDefinition = async () => ({ definition: e.clone(component.state.stored.definition), etag: component.state.stored.draftEtag });
  const remaining = await h.s.reviewPageCreation(component.state.stored);
  assert.strictEqual(remaining.pages.length, 1); assert.strictEqual(remaining.pages[0].id, 'second');
  assert.strictEqual(remaining.blockers.length, 0); assert.strictEqual(h.writes.length, writes);
});
test('planned recovery never adopts missing, reserved-only, foreign or mismatched ownership targets', async () => {
  for (const scenario of ['missing-file', 'reserved-only', 'unowned', 'foreign-solution', 'foreign-page', 'foreign-url', 'invalid-url', 'changed-after-review']) {
    const h = pageCreationHarness(); const definition = h.stored.definition; const page = definition.pages[0]; const url = page.serverRelativeUrl;
    const name = 'page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json';
    h.files[url] = { item: { ...modernPageIdentity, Id: 41, Title: page.title, CanvasContent1: '', PageLayoutType: 'Article' }, checkout: 2, level: 2 };
    h.claims[name] = { solutionId: definition.id, pageId: page.id, url };
    if (scenario === 'missing-file') { delete h.files[url]; delete h.claims[name]; }
    if (scenario === 'reserved-only') { delete h.files[url]; }
    if (scenario === 'unowned') { delete h.claims[name]; }
    if (scenario === 'foreign-solution') { h.claims[name].solutionId = 'another-solution'; }
    if (scenario === 'foreign-page') { h.claims[name].pageId = 'another-page'; }
    if (scenario === 'foreign-url') { h.claims[name].url = '/sites/test/SitePages/WFM/Other.aspx'; }
    if (scenario === 'invalid-url') { delete h.claims[name].url; }
    const plan = await h.s.reviewPageCreation(h.stored);
    if (scenario === 'changed-after-review') {
      assert.strictEqual(plan.pages[0].recoverable, true); h.claims[name].pageId = 'another-page';
    } else {
      assert.strictEqual(plan.pages[0].recoverable, false, scenario);
      const component = managerHarness(definition); component.state.stored = h.stored; component.state.pageCreation = plan;
      assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.disabled, true, scenario);
    }
    await rejects(() => h.s.capturePage(url, definition), /ownership record must match|Missing mock page/);
    assert.strictEqual(h.writes.length, 0, scenario);
  }
});
test('planned recovery requires an inspected checked-in minor draft without changing checkout or content', async () => {
  for (const [checkout, level] of [[0, 2], [1, 2], [undefined, 2], [2, 1], [2, undefined]]) {
    const h = pageCreationHarness(); const definition = h.stored.definition; const page = definition.pages[0]; const url = page.serverRelativeUrl;
    h.files[url] = { item: { ...modernPageIdentity, Id: 41, Title: page.title, CanvasContent1: null, PageLayoutType: 'Article' }, checkout, level };
    h.claims['page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json'] = { solutionId: definition.id, pageId: page.id, url };
    const before = Object.assign({}, h.files[url], { item: e.clone(h.files[url].item) });
    await rejects(() => h.s.capturePage(url, definition), /save\/check it in as a minor draft/);
    assert.deepStrictEqual(h.files[url], before); assert.strictEqual(h.writes.length, 0);
  }
});
test('bulk recovery skips truly uncreated pages and all recovery controls retain stale-review, editor and lock gates', async () => {
  const definition = plannedPageDefinition();
  const second = e.clone(definition.pages[0]); second.id = 'second'; second.serverRelativeUrl = '/sites/test/SitePages/WFM/Second.aspx'; definition.pages.push(second);
  const h = pageCreationHarness(definition); const page = definition.pages[0]; const url = page.serverRelativeUrl;
  h.files[url] = { item: { ...modernPageIdentity, Id: 41, Title: page.title, CanvasContent1: '', PageLayoutType: 'Article' }, checkout: 2, level: 2 };
  h.claims['page-ownership-' + pp.pageFingerprint(url.toLowerCase()) + '.json'] = { solutionId: definition.id, pageId: page.id, url };
  const plan = await h.s.reviewPageCreation(h.stored); const captured = [];
  const component = managerHarness(e.clone(definition), { capturePage: async (...args) => { captured.push(args[0]); return h.s.capturePage(...args); } });
  component.state.stored = h.stored;
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.disabled, true);
  component.state.pageCreation = plan;
  for (const state of [{ busy: true }, { newPageOpen: true }, { pageEditId: page.id }]) {
    Object.assign(component.state, state);
    assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.disabled, true);
    assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRecaptureAll).props.disabled, true);
    Object.keys(state).forEach(key => { component.state[key] = undefined; });
  }
  component.state.stored = Object.assign({}, h.stored, { runId: 'active-run' });
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.disabled, true);
  await rejects(() => component.registerPageUrls([url]), /Unlock the solution/);
  component.state.stored = h.stored;
  component.state.design.name += ' changed';
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageRefresh).props.disabled, true);
  component.state.design = e.clone(definition);
  await component.recaptureAll(false);
  assert.deepStrictEqual(captured, [url]); assert(component.state.design.pages[0].snapshot); assert(!component.state.design.pages[1].snapshot);
  assert(component.state.pageCaptureSummary.includes('skipped 1'));
  assert.strictEqual(h.writes.length, 0);
});
test('creation requires the reviewed target, solution and fresh review and never replaces an existing authored page', async () => {
  const h = pageCreationHarness(); const plan = await h.s.reviewPageCreation(h.stored);
  for (const invalid of [Object.assign({}, plan, { target: 'https://other.example' }),
    Object.assign({}, plan, { solution: Object.assign({}, plan.solution, { id: 'another-solution' }) })]) {
    await rejects(() => h.s.createDraftPages(h.stored, invalid, () => {}), /reviewed target and solution/);
  }
  h.files[plan.pages[0].url] = { item: { CanvasContent1: 'User configuration' } };
  await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /blocked|changed/);
  assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.files[plan.pages[0].url].item.CanvasContent1, 'User configuration');
});
test('optional page descriptions survive creation and recapture when the SharePoint field cannot be written', async () => {
  for (const scenario of ['missing', 'readonly', 'computed', 'incompatible', 'empty']) {
    const definition = plannedPageDefinition();
    if (scenario === 'empty') { definition.pages[0].description = ''; }
    const h = pageCreationHarness(definition);
    const field = h.fields.find(value => value.InternalName === 'Description');
    if (scenario === 'missing') { h.fields.splice(h.fields.indexOf(field), 1); }
    else if (scenario === 'incompatible') { field.TypeAsString = 'Number'; }
    else { field.ReadOnlyField = true; if (scenario === 'computed') { field.TypeAsString = 'Computed'; } }
    const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.blockers.length, 0, scenario + ': ' + plan.blockers.join('\n'));
    assert.strictEqual(plan.writeDescription, false);
    assert.strictEqual(plan.warnings.length, 1);
    assert(plan.warnings[0].includes('kept in the solution only'));
    const report = await h.s.createDraftPages(h.stored, plan, () => {});
    assert.strictEqual(report.status, 'Succeeded');
    const writes = h.writes.filter(write => write.method === 'MERGE' && write.path.endsWith('/listItemAllFields'));
    assert(writes.length);
    assert(writes.every(write => !Object.prototype.hasOwnProperty.call(JSON.parse(write.body), 'Description')));
    assert.strictEqual(h.draft.pages[0].description, definition.pages[0].description);
    assert.strictEqual(h.draft.pages[0].snapshot.metadata.Description, undefined);
    h.files[plan.pages[0].url].item.Description = 'SharePoint-generated description';
    const recaptured = await h.s.capturePage(plan.pages[0].url, h.draft, []);
    assert.strictEqual(recaptured.description, definition.pages[0].description, scenario);
    const transferred = await packages.importPackage(await packages.exportPackage({ solution: h.draft, contents: [] }));
    assert.strictEqual(transferred.solution.pages[0].description, definition.pages[0].description);
  }
});
test('writable Text and Note page descriptions are applied and captured without a warning', async () => {
  for (const type of ['Text', 'Note']) {
    const h = pageCreationHarness();
    h.fields.find(field => field.InternalName === 'Description').TypeAsString = type;
    const plan = await h.s.reviewPageCreation(h.stored);
    assert.strictEqual(plan.writeDescription, true); assert.strictEqual(plan.warnings.length, 0);
    await h.s.createDraftPages(h.stored, plan, () => {});
    assert.strictEqual(h.draft.pages[0].description, 'Solution landing page');
    assert.strictEqual(h.draft.pages[0].snapshot.metadata.Description, 'Solution landing page');
    assert.strictEqual(h.draft.pages[0].snapshot.fieldTypes.Description, type);
  }
});
test('page creation rejects stale Description capabilities and unsupported required custom Description fields', async () => {
  const h = pageCreationHarness();
  const plan = await h.s.reviewPageCreation(h.stored);
  h.fields.find(field => field.InternalName === 'Description').ReadOnlyField = true;
  await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /review changed/);
  assert.strictEqual(h.writes.length, 0);
  const required = pageCreationHarness();
  Object.assign(required.fields.find(field => field.InternalName === 'Description'),
    { TypeAsString: 'Choice', Required: true, FromBaseType: false });
  const blocked = await required.s.reviewPageCreation(required.stored);
  assert(blocked.blockers.some(issue => /Required custom page field has no value: Description/.test(issue)));
  await rejects(() => required.s.createDraftPages(required.stored, blocked, () => {}), /blocked/);
  assert.strictEqual(required.writes.length, 0);
});
test('new page creation shows description warnings and needs no typed-name confirmation in any button mode', async () => {
  const h = pageCreationHarness();
  h.fields.find(field => field.InternalName === 'Description').ReadOnlyField = true;
  const plan = await h.s.reviewPageCreation(h.stored);
  let received;
  const component = managerHarness(h.stored.definition, {
    createDraftPages: async (...args) => { received = args; return { id: 'page-run', status: 'Succeeded', operations: [] }; },
    load: async () => h.stored
  });
  component.state.stored = h.stored; component.state.pageCreation = plan;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const rendered = component.renderPages();
    const html = require('react-dom/server').renderToStaticMarkup(rendered);
    assert(html.includes('kept in the solution only'));
    assert(!html.includes('Type the Exact Solution Name to Create Pages'));
    assert.strictEqual(buttonByLabel(rendered, uiStrings.PageCreateDrafts).props.disabled, false);
  }
  await buttonByLabel(component.renderPages(), uiStrings.PageCreateDrafts).props.onClick();
  assert.strictEqual(received.length, 3); assert.strictEqual(received[1], plan);
  assert.strictEqual(typeof received[2], 'function');
});
test('imported managed pages claim their destination folder during published deployment without adopting unrelated folders', async () => {
  const definition = portablePageDefinition(); definition.pageFolder = 'Operations'; definition.pageFolderLocked = true; definition.pages[0].create = true;
  const h = pageAdapterHarness(definition);
  const plan = await h.s.reviewPages(h.stored);
  assert.strictEqual(plan.blockers.length, 0);
  await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  const name = 'page-ownership-' + pp.pageFingerprint('/sites/test/SitePages/Operations'.toLowerCase()) + '.json';
  assert.strictEqual(h.claims[name].solutionId, definition.id);
  assert.strictEqual(h.claims[name].pageId, '$folder');
  const repeated = await h.s.reviewPages(h.stored);
  assert.strictEqual(repeated.blockers.length, 0); assert.strictEqual(repeated.pages[0].action, 'Unchanged');
  h.claims[name].solutionId = 'another-solution';
  assert((await h.s.reviewPages(h.stored)).blockers.some(issue => /folder is owned/.test(issue)));
});
test('a page appearing after the creation lock is acquired is never overwritten', async () => {
  const h = pageCreationHarness(); const plan = await h.s.reviewPageCreation(h.stored);
  const locked = h.s.lockedRow;
  h.s.lockedRow = async (...args) => {
    await locked(...args); h.files[plan.pages[0].url] = { item: { CanvasContent1: 'Concurrent page' } };
  };
  await rejects(() => h.s.createDraftPages(h.stored, plan, () => {}), /appeared.*Run lock retained/);
  assert.strictEqual(h.files[plan.pages[0].url].item.CanvasContent1, 'Concurrent page');
  assert(!h.writes.some(write => /AddTemplateFile/.test(write.path)));
});
test('partial blank page failures persist earlier captures and retain the lock and uncertain operation', async () => {
  const definition = plannedPageDefinition();
  const second = e.clone(definition.pages[0]); second.id = 'second'; second.serverRelativeUrl = '/sites/test/SitePages/WFM/Second.aspx'; definition.pages.push(second);
  const h = pageCreationHarness(definition); const original = h.s.capturePage;
  h.s.capturePage = async (...args) => {
    if (args[0].includes('Second.aspx')) { throw new Error('Second capture denied'); } return original.apply(h.s, args);
  };
  const plan = await h.s.reviewPageCreation(h.stored); const progress = [];
  await rejects(() => h.s.createDraftPages(h.stored, plan, report => progress.push(report)), /Second capture denied.*Run lock retained/);
  assert(h.s.lock); assert(h.draft.pages[0].snapshot); assert(!h.draft.pages[1].snapshot);
  const report = progress[progress.length - 1];
  assert.strictEqual(report.status, 'Failed');
  assert.strictEqual(report.operations[0].status, 'Succeeded'); assert.strictEqual(report.operations[1].status, 'Uncertain');
});
test('created folders cannot be renamed or unlocked through save and planned pages cannot be published', async () => {
  const definition = plannedPageDefinition(); definition.pageFolderLocked = true;
  const saved = savedDefinition(definition);
  for (const change of ['rename', 'unlock']) {
    const draft = e.clone(definition);
    if (change === 'rename') { draft.pageFolder = 'Other'; draft.pages[0].serverRelativeUrl = '/sites/test/SitePages/Other/Home.aspx'; }
    else { draft.pageFolderLocked = false; }
    await rejects(() => store().save(draft, saved), /folder is fixed/);
  }
  await rejects(() => store().publish(saved), /Create and capture planned pages/);
});
test('restoring an older design retains the physical solution folder without moving existing registrations', async () => {
  const definition = plannedPageDefinition(); definition.pageFolderLocked = true;
  const historical = solution(); historical.resources = []; historical.pages = [page('/sites/test/SitePages/Existing.aspx')];
  const s = store(); let restored;
  s.save = async draft => { restored = draft; return savedDefinition(draft); };
  await s.restore(savedDefinition(definition), historical);
  assert.strictEqual(restored.pageFolder, 'WFM'); assert.strictEqual(restored.pageFolderLocked, true);
  assert.strictEqual(restored.pages[0].serverRelativeUrl, historical.pages[0].serverRelativeUrl);
  assert(restored.notes.includes('folder retained'));
});
test('first save keeps the Pages workspace selected and publishing is disabled for uncreated definitions', async () => {
  const definition = plannedPageDefinition();
  const component = managerHarness(definition, { save: async draft => savedDefinition(draft) });
  component.state.tab = 'pages'; component.state.focusedTab = 'pages';
  await component.save();
  assert.strictEqual(component.state.tab, 'pages'); assert.strictEqual(component.state.focusedTab, 'pages');
  assert.strictEqual(buttonByLabel(component.renderToolbar(), uiStrings.Publish).props.disabled, true);
});
test('new page definitions use the solution folder without writes and compact rows retain details and button modes', async () => {
  const component = managerHarness(solution());
  component.state.pageTitle = 'Team Landing'; component.state.pageDescription = 'A solution page';
  await component.savePageDefinition();
  assert.strictEqual(component.state.design.pageFolder, 'WFM');
  assert.strictEqual(component.state.design.pages[0].serverRelativeUrl, '/sites/test/SitePages/WFM/Team-Landing.aspx');
  assert.strictEqual(component.state.design.pages[0].description, 'A solution page');
  assert.strictEqual(component.state.design.pages[0].management.intent, 'managed');
  assert.strictEqual(component.dirty(), true);
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const html = require('react-dom/server').renderToStaticMarkup(component.renderPages());
    assert(html.includes('sim-pages-table')); assert(html.includes(uiStrings.PageNotCreated)); assert(html.includes('A solution page'));
    assert(html.includes(uiStrings.PageDetails)); assert(html.includes('data-label="' + uiStrings.PageControls + '"'));
    assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageReviewCreation).props.disabled, true);
  }
  component.state.stored = savedDefinition(component.state.design);
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageReviewCreation).props.disabled, false);
});
test('planned pages can be edited in place before creation while preserving identity and invalidating reviews', async () => {
  const definition = plannedPageDefinition(); definition.pageFolderLocked = true;
  const component = managerHarness(e.clone(definition));
  component.state.stored = savedDefinition(definition);
  component.state.pageCreation = { marker: 'stale-review' };
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageEditDefinition).props.disabled, false);
  }
  buttonByLabel(component.renderPages(), uiStrings.PageEditDefinition).props.onClick();
  assert.strictEqual(component.state.pageCreation, undefined);
  assert.strictEqual(component.state.pageTitle, 'Workflow Home'); assert.strictEqual(component.state.pageFileName, 'Home.aspx');
  assert.strictEqual(component.state.pageDescription, 'Solution landing page');
  assert.strictEqual(component.dirty(), false);
  assert.strictEqual(buttonByLabel(component.renderToolbar(), uiStrings.Save).props.disabled, true);
  assert.strictEqual(buttonByLabel(component.renderPages(), uiStrings.PageReviewCreation).props.disabled, true);
  for (const [label, value] of [[uiStrings.PageTitle, 'Revised Landing'], [uiStrings.PageFileName, 'Revised.aspx'], [uiStrings.Description, 'Edited before creation']]) {
    controlByLabel(component.renderPages(), label).props.onChange({ currentTarget: { value } });
  }
  assert.strictEqual(JSON.stringify(component.state.design), JSON.stringify(definition));
  component.state.pageValidation = {}; component.state.plan = {}; component.state.exportReviewed = true;
  await buttonByLabel(component.renderPages(), uiStrings.PageUpdateDefinition).props.onClick();
  assert.strictEqual(component.state.design.pages.length, 1);
  assert.strictEqual(component.state.design.pages[0].id, definition.pages[0].id);
  assert.strictEqual(component.state.design.pages[0].title, 'Revised Landing');
  assert.strictEqual(component.state.design.pages[0].serverRelativeUrl, '/sites/test/SitePages/WFM/Revised.aspx');
  assert.strictEqual(component.state.design.pages[0].description, 'Edited before creation');
  assert.strictEqual(component.state.design.pageFolderLocked, true);
  assert.strictEqual(component.state.design.pages[0].snapshot, undefined);
  assert.strictEqual(component.state.pageEditId, undefined); assert.strictEqual(component.dirty(), true);
  assert.strictEqual(component.state.pageValidation, undefined); assert.strictEqual(component.state.plan, undefined);
  assert.strictEqual(component.state.exportReviewed, false);
  assert.strictEqual(buttonByLabel(component.renderToolbar(), uiStrings.Save).props.disabled, false);
});
test('cancelled planned-page edits leave the design unchanged and New Page does not reuse edited values', () => {
  const definition = plannedPageDefinition();
  const component = managerHarness(e.clone(definition));
  component.openPageEditor(component.state.design.pages[0]);
  component.state.pageTitle = 'Cancelled'; component.state.pageDescription = 'Cancelled description';
  buttonByLabel(component.renderPages(), uiStrings.PageCancelDefinition).props.onClick();
  assert.strictEqual(JSON.stringify(component.state.design), JSON.stringify(definition));
  assert.strictEqual(component.state.pageEditId, undefined);
  assert.strictEqual(component.state.pageTitle, '');
  component.openPageEditor(component.state.design.pages[0]);
  buttonByLabel(component.renderPages(), uiStrings.PageNew).props.onClick();
  assert.strictEqual(component.state.newPageOpen, true); assert.strictEqual(component.state.pageEditId, undefined);
  assert.strictEqual(component.state.pageTitle, ''); assert.strictEqual(component.state.pageDescription, '');
});
test('invalid planned-page edits retain the editor and do not mutate the definition', async () => {
  for (const scenario of ['duplicate', 'path', 'description', 'created', 'removed', 'locked']) {
    const definition = plannedPageDefinition();
    const second = e.clone(definition.pages[0]); second.id = 'second'; second.serverRelativeUrl = '/sites/test/SitePages/WFM/Other.aspx';
    definition.pages.push(second);
    const component = managerHarness(e.clone(definition));
    component.openPageEditor(component.state.design.pages[0]);
    if (scenario === 'duplicate') { component.state.pageFileName = 'other.aspx'; }
    if (scenario === 'path') { component.state.pageFileName = '../Escape.aspx'; }
    if (scenario === 'description') { component.state.pageDescription = 'x'.repeat(1001); }
    if (scenario === 'created') { component.state.design.pages[0].snapshot = {}; }
    if (scenario === 'removed') { component.state.design.pages.shift(); }
    if (scenario === 'locked') { component.state.stored = savedDefinition(definition); component.state.stored.runId = 'running'; }
    const before = JSON.stringify(component.state.design);
    await buttonByLabel(component.renderPageEditor(), uiStrings.PageUpdateDefinition).props.onClick();
    assert(component.state.error, scenario);
    assert.strictEqual(JSON.stringify(component.state.design), before, scenario);
    assert.strictEqual(component.state.pageEditId, 'new-page');
  }
});
test('created pages cannot use the planned-page editor and removing an edited definition closes it', () => {
  const definition = plannedPageDefinition(); const component = managerHarness(definition);
  component.openPageEditor(definition.pages[0]);
  buttonByLabel(component.renderPageRow(definition.pages[0]), uiStrings.RemovePage).props.onClick();
  assert.strictEqual(component.state.pageEditId, undefined); assert.strictEqual(component.state.design.pages.length, 0);
  const captured = portablePageDefinition(); captured.pages[0].create = true; captured.pageFolder = 'Operations';
  const created = managerHarness(captured);
  assert.strictEqual(buttonByLabel(created.renderPages(), uiStrings.PageEditDefinition), undefined);
  created.openPageEditor(captured.pages[0]);
  assert.strictEqual(created.state.error, uiStrings.PageEditUnavailable); assert.strictEqual(created.state.pageEditId, undefined);
});
test('bulk recapture skips foreign and uncreated pages while preserving local IDs and managed intent', async () => {
  const definition = plannedPageDefinition();
  const local = e.clone(definition.pages[0]); local.id = 'local'; local.snapshot = e.clone(portablePageDefinition().pages[0].snapshot); definition.pages.push(local);
  local.serverRelativeUrl = '/sites/test/SitePages/WFM/Local.aspx';
  const foreign = e.clone(portablePageDefinition().pages[0]); definition.pages.push(foreign);
  const captured = [];
  const component = managerHarness(definition, { capturePage: async url => {
    captured.push(url); const next = e.clone(local); next.id = 'transient'; next.capturedAt = new Date().toISOString(); return next;
  } });
  await component.recaptureAll(false);
  assert.deepStrictEqual(captured, [local.serverRelativeUrl]);
  assert.strictEqual(component.state.design.pages[1].id, 'local');
  assert.strictEqual(component.state.design.pages[1].create, true);
  assert(component.state.pageCaptureSummary.includes('Recaptured 1'));
  assert(component.state.pageCaptureSummary.includes('skipped 2'));
  assert.deepStrictEqual(component.state.design.pages[2], foreign);
});
test('bulk recapture failure preserves snapshots and uploads and identifies the failing URL', async () => {
  const definition = portablePageDefinition(); definition.pages[0].sourceWeb = target; definition.pages[0].serverRelativeUrl = '/sites/test/SitePages/First.aspx';
  const second = e.clone(definition.pages[0]); second.id = 'second'; second.serverRelativeUrl = '/sites/test/SitePages/Second.aspx'; definition.pages.push(second);
  const component = managerHarness(definition, { capturePage: async url => {
    if (url.includes('Second')) { throw new Error('Capture denied'); } const next = e.clone(second); next.title = 'New capture'; next.serverRelativeUrl = url; return next;
  } });
  const uploads = []; component.state.pageUploads = uploads;
  await rejects(() => component.recaptureAll(false), /Second\.aspx.*Capture denied/);
  assert.strictEqual(component.state.design, definition); assert.strictEqual(component.state.pageUploads, uploads);
});
test('recapture and validate uses the exact fresh captures and uploads even with deferred React state', async () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  registration.sourceWeb = target; registration.serverRelativeUrl = '/sites/test/SitePages/Home.aspx';
  const next = documentContent('fresh.png', 'fresh'); next.document.category = 'Page Asset';
  const checked = [], assetsChecked = [];
  const component = managerHarness(definition, {
    capturePage: async (url, draft, uploads) => {
      draft.documents.push(next.document); uploads.push(next);
      const captured = e.clone(registration); captured.title = 'Fresh title';
      captured.snapshot.assets = [{ sourceUrl: '/sites/test/SiteAssets/fresh.png', documentId: next.document.id }]; return captured;
    },
    validatePages: async (...args) => { checked.push(args); return { blockers: [] }; },
    validateAssets: async (...args) => { assetsChecked.push(args); return { blockers: [] }; }
  });
  const queued = []; component.setState = update => { queued.push(update); };
  await component.recaptureAll(true);
  assert.strictEqual(checked[0][0].pages[0].title, 'Fresh title');
  assert.strictEqual(checked[0][2][0].bytes, next.bytes);
  assert.strictEqual(assetsChecked[0][0].pages[0].title, 'Fresh title');
  assert.strictEqual(assetsChecked[0][1][0].bytes, next.bytes);
  assert.strictEqual(component.state.design.pages[0].title, registration.title);
  assert(queued.some(update => update.pageValidation));
});
test('ordinary definition validation never recaptures or replaces page snapshots', async () => {
  const definition = portablePageDefinition(); let captures = 0; let validations = 0;
  const component = managerHarness(definition, {
    capturePage: async () => { captures++; throw new Error('Must not capture'); },
    validatePages: async () => { validations++; return { blockers: [] }; }
  });
  const before = JSON.stringify(definition);
  await buttonByLabel(component.renderToolbar(), uiStrings.Validate).props.onClick();
  assert.strictEqual(captures, 0); assert.strictEqual(validations, 1);
  assert.strictEqual(JSON.stringify(component.state.design), before);
});
test('portable page metadata and assets roundtrip without weakening legacy registrations', async () => {
  const definition = portablePageDefinition();
  e.validateSolution(definition);
  const imported = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [] }));
  assert.deepStrictEqual(imported.solution.pages, definition.pages);
  const legacy = solution(); legacy.pages = [page('/sites/test/SitePages/Legacy.aspx')];
  e.validateSolution(legacy);
  const h = pageAdapterHarness(legacy);
  assert((await h.s.validatePages(legacy)).blockers.some(issue => /recapture/i.test(issue)));
});
test('portable page snapshots reject unknown shapes and missing pinned assets', () => {
  for (const change of [
    value => { value.snapshot.version = 2; },
    value => { value.snapshot.fieldTypes.Description = 'User'; },
    value => { value.snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/x.png', documentId: 'missing' }]; },
    value => { value.snapshot.metadata.constructor = 'unsafe'; },
    value => { value.sourceWeb = 'javascript:unsafe'; }
  ]) {
    const definition = portablePageDefinition(); change(definition.pages[0]);
    assert.throws(() => e.validateSolution(definition));
  }
});
test('page controls include canvas and JSON title-layout instances without rendering snapshots', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  const layout = JSON.stringify([{ id: sourceWebId, title: 'Title Region', properties: { imageSource: '/sites/source/SiteAssets/banner.png' } }]);
  const markup = pp.pageMarkup(registration.canvas, layout);
  assert.deepStrictEqual(Array.from(markup.controls, control => control.id), [pageComponent, sourceWebId]);
  assert(markup.references.includes('/sites/source/SiteAssets/banner.png'));
  assert(pp.pageMarkup('<div onclick="unsafe()">Text</div>').issues.length);
  assert.throws(() => pp.pageMarkup('<div data-sp-webpartdata="bad"></div>'));
});
test('page remapping changes logical lists, views, web IDs, asset URLs and registered page links', () => {
  const definition = portablePageDefinition(); const resource = solution().resources[0];
  resource.views = [{ id: 'main', title: 'Main', fields: ['Title'], rowLimit: 30, query: '' }]; definition.resources = [resource];
  const registration = definition.pages[0];
  registration.snapshot.resources = [{ resourceId: resource.id, listId, url: '/sites/source/Lists/WFMRequests', views: { main: viewId } }];
  const document = documentContent('banner.png', new Uint8Array([1, 2, 3])).document;
  definition.documents = [document]; registration.snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/banner.png', documentId: document.id }];
  registration.canvas = '<a href="https://source.example/sites/source/SitePages/Operations/Home.aspx">Home</a><img src="/sites/source/SiteAssets/banner.png" />' +
    '<div data-sp-webpartdata="' + e.xml(JSON.stringify({ id: pageComponent, properties: {
      listId, viewId, webId: sourceWebId, siteId: sourceSiteId, listUrl: '/sites/source/Lists/WFMRequests'
    } })) + '"></div>';
  const bound = { resourceId: resource.id, listId: fieldId, url: 'Lists/NewRequests', fields: {}, views: { main: { id: sourceWebId, name: 'Main' } } };
  const issues = [];
  const values = pp.pageValues(registration, definition, [bound], target, 'new-web', 'new-site', issues);
  assert.deepStrictEqual(issues, []);
  assert(values.CanvasContent1.includes(fieldId));
  assert(values.CanvasContent1.includes('/sites/test/Lists/NewRequests'));
  assert(values.CanvasContent1.includes(target + '/SitePages/Operations/Home.aspx'));
  assert(values.CanvasContent1.includes(pp.pageAssetTarget(definition, document, target)));
  assert(!values.CanvasContent1.includes('source.example'));
  const mappedControl = pp.pageMarkup(values.CanvasContent1).controls[0];
  assert.strictEqual(mappedControl.properties.viewId, sourceWebId, 'Mapped values must not be remapped a second time');
  assert.strictEqual(values.PromotedState, 0);
});
test('slash-escaped control JSON and serialized configuration references are remapped or explicitly blocked', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  const data = { id: pageComponent, properties: {
    link: registration.sourceWeb + registration.serverRelativeUrl.slice('/sites/source'.length),
    configuration: JSON.stringify({ listId })
  } };
  registration.canvas = '<div data-sp-webpartdata="' + e.xml(JSON.stringify(data).replace(/\//g, '\\/')) + '"></div>';
  const issues = [];
  const values = pp.pageValues(registration, definition, [], target, sourceWebId, sourceSiteId, issues);
  const mapped = pp.pageMarkup(values.CanvasContent1).controls[0];
  assert.strictEqual(mapped.properties.link, target + '/SitePages/Operations/Home.aspx');
  assert(issues.some(issue => /unresolved listId/.test(issue)));
});
test('unmapped IDs and unregistered source page links explicitly block page remapping', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  registration.canvas = '<a href="/sites/source/SitePages/Missing.aspx">Missing</a><div data-sp-webpartdata="' +
    e.xml(JSON.stringify({ id: pageComponent, properties: { listId } })) + '"></div>';
  const issues = [];
  pp.pageValues(registration, definition, [], target, sourceWebId, sourceSiteId, issues);
  assert(issues.some(issue => /unresolved source-site reference/.test(issue)));
  assert(issues.some(issue => /unresolved listId/.test(issue)));
  registration.serverRelativeUrl = '/sites/source/Lists/Bad.aspx';
  assert.throws(() => pp.pageTarget(registration, target), /outside/);
});
test('destination dependency reports show installed manifests and missing controls without writes', async () => {
  const h = pageAdapterHarness(); let plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.controls[0].version, '1.2.3');
  assert.strictEqual(plan.controls[0].dataVersion, '1.0');
  assert.strictEqual(plan.pages[0].action, 'Create');
  assert.strictEqual(h.writes.length, 0);
  h.s.catalogMissing = true; plan = await h.s.validatePages(h.stored.definition);
  assert(plan.blockers.some(issue => /control is not available on the destination/.test(issue)));
  assert.strictEqual(plan.controls[0].verification, 'Missing');
  h.s.catalogError = true; plan = await h.s.validatePages(h.stored.definition);
  assert(plan.blockers.some(issue => /Unable to verify destination controls/.test(issue)));
  assert.strictEqual(plan.controls[0].verification, 'Unverified');
  assert(!plan.blockers.some(issue => /control is not available on the destination/.test(issue)));
});
test('unverifiable descriptors, unsafe markup, minor-version settings and metadata fail closed', async () => {
  for (const scenario of ['descriptor', 'script', 'minor', 'metadata']) {
    const h = pageAdapterHarness();
    if (scenario === 'descriptor') { h.stored.definition.pages[0].canvas = '<div data-sp-webpartdata="bad"></div>'; }
    if (scenario === 'script') { h.stored.definition.pages[0].canvas += '<script>unsafe()</script>'; }
    if (scenario === 'minor') { h.s.minorVersions = false; }
    if (scenario === 'metadata') { h.fields.find(field => field.InternalName === 'Description').ReadOnlyField = true; }
    const plan = await h.s.validatePages(h.stored.definition);
    assert(plan.blockers.length, scenario);
    assert.strictEqual(h.writes.length, 0);
  }
});
test('page capture archives all metadata but only reapplies supported writable fields', async () => {
  const h = pageAdapterHarness();
  const url = '/sites/test/SitePages/Home.aspx';
  h.files[url] = { item: { ...modernPageIdentity, __metadata: { type: 'SP.Data.SitePagesItem', etag: '"1"' }, Title: 'Source',
    CanvasContent1: portablePageDefinition().pages[0].canvas, LayoutWebpartsContent: '', PageLayoutType: 'Article',
    Description: 'Description', AuthorId: 87, PromotedState: 2, BusinessCode: 'ABC', Owner: { Id: 14 } }, checkout: 2, level: 2 };
  h.fields.push({ InternalName: 'BusinessCode', TypeAsString: 'Text', FromBaseType: false, Hidden: false, ReadOnlyField: false },
    { InternalName: 'Owner', TypeAsString: 'User', FromBaseType: false, Hidden: false, ReadOnlyField: false });
  const definition = solution(); definition.resources = [];
  const captured = await h.s.capturePage(url, definition, []);
  assert.strictEqual(JSON.parse(captured.snapshot.archive).AuthorId, 87);
  assert.strictEqual(captured.snapshot.metadata.BusinessCode, 'ABC');
  assert.strictEqual(captured.snapshot.metadata.PromotedState, 1);
  assert(!('AuthorId' in captured.snapshot.metadata));
  assert(captured.snapshot.issues.some(issue => /Owner/.test(issue)));
  definition.pages = [captured]; e.validateSolution(definition);
});
test('page capture pins local assets as immutable documents included in ZIP transfer', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Home.aspx'; const asset = '/sites/test/SiteAssets/banner.png';
  h.assets[asset] = new Uint8Array([1, 2, 3, 4]);
  h.files[url] = { item: { ...modernPageIdentity, __metadata: { type: 'SP.Data.SitePagesItem', etag: '"1"' }, Title: 'Images',
    CanvasContent1: '<img src="' + asset + '" />', LayoutWebpartsContent: '', PageLayoutType: 'Article' }, checkout: 2, level: 2 };
  const definition = solution(); definition.resources = []; const uploads = [];
  const captured = await h.s.capturePage(url, definition, uploads);
  definition.pages = [captured];
  assert.strictEqual(uploads.length, 1); assert.strictEqual(captured.snapshot.assets[0].documentId, uploads[0].document.id);
  assert.strictEqual(uploads[0].document.assetFileName, e.readableAssetFileName(uploads[0].document));
  assert(uploads[0].document.assetFileName.includes('-banner-'));
  const transferred = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: uploads }));
  assert.strictEqual(transferred.contents[0].document.assetFileName, uploads[0].document.assetFileName);
  assert.strictEqual(transferred.contents[0].document.sha256, crypto.createHash('sha256').update(h.assets[asset]).digest('hex'));
  assert.deepStrictEqual(Array.from(transferred.contents[0].bytes), [1, 2, 3, 4]);
});
test('asset preflight accepts verified import bytes before storage exists and reports missing history otherwise', async () => {
  const definition = portablePageDefinition(); const content = documentContent('banner.png', new Uint8Array([4, 5]));
  definition.documents = [content.document];
  definition.pages[0].snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/banner.png', documentId: content.document.id }];
  const h = pageAdapterHarness(definition);
  const pending = await h.s.validatePages(definition, [], [content]);
  assert.strictEqual(pending.blockers.length, 0);
  const missing = await h.s.validatePages(definition);
  assert(missing.blockers.some(issue => /asset content cannot be verified/.test(issue)));
});
test('reviewing pages requires completed published infrastructure', async () => {
  const h = pageAdapterHarness(); h.s.compare = async () => ({ operations: [{}], blockers: [] });
  const plan = await h.s.reviewPages(h.stored);
  assert(plan.blockers.some(issue => /Apply and verify/.test(issue)));
  await rejects(() => h.s.deployPages(h.stored, plan, true, plan.solution.name, () => {}), /resolve every blocker/);
  assert.strictEqual(h.writes.length, 0);
});
test('page deployment creates folders and a modern template then conditionally writes and checks in a minor draft', async () => {
  const h = pageAdapterHarness(); const plan = await h.s.reviewPages(h.stored);
  const report = await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, '');
  const url = plan.pages[0].url;
  assert.strictEqual(h.files[url].item.Description, 'Portable page metadata');
  assert.strictEqual(h.files[url].level, 2); assert.strictEqual(h.files[url].checkout, 2);
  assert(h.writes.some(write => /templateFileType=3/.test(write.path)));
  const write = h.writes.find(value => value.method === 'MERGE' && value.path.endsWith('/listItemAllFields'));
  assert.strictEqual(write.etag, '"1"');
  assert(h.writes.some(value => /checkintype=0/.test(value.path)));
  assert(!h.writes.some(value => /\/Publish|\/Approve|checkintype=1/.test(value.path)));
  const repeated = await h.s.reviewPages(h.stored);
  assert.strictEqual(repeated.pages[0].action, 'Unchanged');
  const second = await h.s.deployPages(h.stored, repeated, false, repeated.solution.name, () => {});
  assert.strictEqual(second.operations.length, 0);
});
test('existing pages cannot be overwritten without separate approval and an exact solution confirmation', async () => {
  const h = pageAdapterHarness(); const first = await h.s.reviewPages(h.stored);
  await h.s.deployPages(h.stored, first, false, first.solution.name, () => {});
  h.files[first.pages[0].url].item.Description = 'Existing content';
  const plan = await h.s.reviewPages(h.stored);
  assert.strictEqual(plan.pages[0].action, 'Update');
  const before = h.writes.length;
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /explicit review and approval/);
  await rejects(() => h.s.deployPages(h.stored, plan, true, 'Wrong name', () => {}), /exact solution name/);
  assert.strictEqual(h.writes.length, before);
  await h.s.deployPages(h.stored, plan, true, plan.solution.name, () => {});
  assert.strictEqual(h.files[first.pages[0].url].item.Description, 'Portable page metadata');
});
test('page deployment UI and execution accept a saved trailing-space name without requiring the space', async () => {
  const definition = portablePageDefinition(); definition.name += ' ';
  const h = pageAdapterHarness(definition); const plan = await h.s.reviewPages(h.stored);
  const component = managerHarness(h.stored.definition); component.state.stored = h.stored; component.state.pageReview = plan;
  component.state.pageConfirmation = definition.name.trim();
  assert(!buttonByLabel(component.renderPages(), uiStrings.PageDeploy).props.disabled);
  const report = await h.s.deployPages(h.stored, plan, false, definition.name.trim(), () => {});
  assert.strictEqual(report.status, 'Succeeded');
  assert.strictEqual(h.stored.definition.name, definition.name);
});
test('changed page etags and missing controls invalidate previously approved page deployments before writes', async () => {
  for (const change of ['etag', 'control']) {
    const h = pageAdapterHarness(); let plan = await h.s.reviewPages(h.stored);
    if (change === 'etag') {
      await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
      h.files[plan.pages[0].url].item.Description = 'Edited';
      plan = await h.s.reviewPages(h.stored);
      h.files[plan.pages[0].url].item.__metadata.etag = '"99"';
    } else { h.s.catalogMissing = true; }
    const count = h.writes.length;
    await rejects(() => h.s.deployPages(h.stored, plan, true, plan.solution.name, () => {}), /changed|resolve every blocker/);
    assert.strictEqual(h.writes.length, count);
  }
});
test('page failures retain an uncertain journal, solution lock and checkout instead of reporting success', async () => {
  const h = pageAdapterHarness(); h.s.failCheckIn = true;
  const plan = await h.s.reviewPages(h.stored); const progress = [];
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, report => progress.push(report)), /Check-in interrupted.*Run lock retained/);
  assert(h.s.lock);
  assert.strictEqual(progress[progress.length - 1].status, 'Failed');
  assert.strictEqual(progress[progress.length - 1].operations[0].status, 'Uncertain');
  assert.strictEqual(h.files[plan.pages[0].url].checkout, 0);
  assert(h.reports.some(report => report.status === 'Failed'));
});
test('page publishing policies cannot turn a published result into a success-shaped draft result', async () => {
  const h = pageAdapterHarness(); h.s.publishedInstead = true;
  const plan = await h.s.reviewPages(h.stored);
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /not saved as a minor draft/);
  assert(h.s.lock);
});
test('new modern templates with automatic checkout are written only when the checkout belongs to the current user', async () => {
  for (const owner of [7, 99]) {
    const h = pageAdapterHarness(); h.s.autoCheckout = true; h.s.checkoutOwner = owner;
    const plan = await h.s.reviewPages(h.stored);
    if (owner === 7) {
      assert.strictEqual((await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {})).status, 'Succeeded');
    } else {
      await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /Cannot verify ownership/);
      assert(!h.writes.some(write => write.method === 'MERGE' && write.path.endsWith('/listItemAllFields')));
    }
  }
});
test('page assets deploy with pinned checksums and can be repaired without rewriting unchanged page content', async () => {
  const definition = portablePageDefinition(); const content = documentContent('banner.png', new Uint8Array([4, 5]));
  definition.documents = [content.document];
  definition.pages[0].snapshot.assets = [{ sourceUrl: '/sites/source/SiteAssets/banner.png', documentId: content.document.id }];
  definition.pages[0].canvas += '<img src="/sites/source/SiteAssets/banner.png" />';
  const h = pageAdapterHarness(definition); h.contents[content.document.id] = content.bytes;
  let plan = await h.s.reviewPages(h.stored);
  await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  const assetUrl = pp.pageAssetTarget(definition, content.document, target);
  assert.deepStrictEqual(Array.from(h.assets[assetUrl]), [4, 5]);
  delete h.assets[assetUrl];
  plan = await h.s.reviewPages(h.stored);
  assert.strictEqual(plan.pages[0].action, 'Repair Assets');
  const pageEtag = h.files[plan.pages[0].url].item.__metadata.etag;
  await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.files[plan.pages[0].url].item.__metadata.etag, pageEtag);
  assert.deepStrictEqual(Array.from(h.assets[assetUrl]), [4, 5]);
});
test('Validate Definition displays page blockers instead of a generic validation success', async () => {
  const definition = portablePageDefinition(); const h = pageAdapterHarness(definition); h.s.catalogMissing = true;
  const component = managerHarness(definition, { validatePages: (...args) => h.s.validatePages(...args) });
  await buttonByLabel(component.renderToolbar(), uiStrings.Validate).props.onClick();
  assert(component.state.pageValidation.blockers.length);
  assert.strictEqual(component.state.status, '');
  assert.strictEqual(component.state.definitionCheck.summary, uiStrings.PageValidationBlocked);
  assert(require('react-dom/server').renderToStaticMarkup(component.renderUtilityDialog()).includes(uiStrings.PageControlMissing));
  assert(!require('react-dom/server').renderToStaticMarkup(component.render()).includes(uiStrings.PageControlMissing));
  component.closeUtilityDialog();
  assert.strictEqual(component.state.pageValidation, undefined);
  assert.strictEqual(component.state.definitionCheck, undefined);
});
test('definition checks are scoped to their dialog and ignore late results after navigation or solution changes', async () => {
  const definition = portablePageDefinition(); let finish;
  const component = managerHarness(definition, { validatePages: () => new Promise(resolve => { finish = resolve; }) });
  const pending = component.checkDefinition();
  await component.selectTab('resources');
  finish({ blockers: [], warnings: [], controls: [], pages: [] });
  await pending;
  assert.strictEqual(component.state.definitionCheck, undefined);
  const second = component.checkDefinition();
  component.setState({ design: solution() });
  finish({ blockers: [], warnings: [], controls: [], pages: [] });
  await second;
  assert.strictEqual(component.state.definitionCheck, undefined);
  const invalid = solution(); invalid.name = '';
  component.setState({ design: invalid });
  await component.checkDefinition();
  assert(component.state.definitionCheck.error);
  component.setState({ design: definition });
  assert.strictEqual(component.state.definitionCheck, undefined);
});
test('page review UI gates updates and calls neither deployment nor provisioning during review', async () => {
  const definition = portablePageDefinition(); const h = pageAdapterHarness(definition);
  let deployed = 0;
  const component = managerHarness(definition, { reviewPages: value => h.s.reviewPages(value), deployPages: async () => { deployed++; } });
  component.state.stored = h.stored;
  await buttonByLabel(component.renderPages(), uiStrings.PageReview).props.onClick();
  const pageHtml = require('react-dom/server').renderToStaticMarkup(component.renderPages());
  assert(pageHtml.includes('class="sim-required-name"'));
  assert(pageHtml.includes('<strong>' + definition.name + '</strong>'));
  assert.strictEqual(deployed, 0);
  assert(buttonByLabel(component.renderPages(), uiStrings.PageDeploy).props.disabled);
  component.state.pageConfirmation = definition.name;
  assert(!buttonByLabel(component.renderPages(), uiStrings.PageDeploy).props.disabled);
  component.state.pageReview.pages[0].action = 'Update';
  assert(buttonByLabel(component.renderPages(), uiStrings.PageDeploy).props.disabled);
  component.state.pageUpdatesApproved = true;
  assert(!buttonByLabel(component.renderPages(), uiStrings.PageDeploy).props.disabled);
  component.change(next => { next.notes = 'Changed after review'; });
  assert.strictEqual(component.state.pageReview, undefined);
});
test('ZIP import shows missing-control validation while still allowing an explicitly reviewed draft import', async () => {
  const definition = portablePageDefinition(); const h = pageAdapterHarness(definition); h.s.catalogMissing = true;
  let imports = 0;
  const component = managerHarness(undefined, {
    validatePages: (...args) => h.s.validatePages(...args),
    importSolutionPackage: async value => { imports++; return savedDefinition(value.solution); }
  });
  component.state.pageReview = {};
  const bytes = await packages.exportPackage({ solution: definition, contents: [] });
  component.readBytes = async () => bytes;
  component.readPackageUpload({ currentTarget: { files: [{ name: 'solution.zip' }], value: 'selected' } });
  for (let index = 0; index < 100 && component.state.busy; index++) { await new Promise(resolve => setImmediate(resolve)); }
  assert.strictEqual(component.state.error, '');
  assert(component.state.pendingPackage);
  assert.strictEqual(component.state.pageReview, undefined);
  assert(buttonByLabel(component.renderToolbar(), uiStrings.Validate).props.disabled);
  assert(component.state.packagePageValidation.blockers.some(issue => /control is not available on the destination/.test(issue)));
  component.state.packageReviewed = true; component.state.packageConfirmation = definition.name;
  const confirm = buttonByLabel(component.renderPackageReview(), uiStrings.ConfirmPackageImport);
  assert(!confirm.props.disabled);
  await confirm.props.onClick();
  assert.strictEqual(imports, 1);
  assert.strictEqual(component.state.pendingPackage, undefined);
  assert.strictEqual(h.writes.length, 0);
});
test('recapturing pages replaces staged unshared assets atomically and save persists their exact bytes', async () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  registration.sourceWeb = target; registration.serverRelativeUrl = '/sites/test/SitePages/Home.aspx';
  const old = documentContent('old.png', 'old'); old.document.category = 'Page Asset';
  const next = documentContent('new.png', 'new'); next.document.category = 'Page Asset';
  definition.documents = [old.document];
  registration.snapshot.assets = [{ sourceUrl: '/sites/test/SiteAssets/old.png', documentId: old.document.id }];
  const saved = [];
  const component = managerHarness(definition, {
    capturePage: async (url, draft, uploads) => {
      draft.documents.push(next.document); uploads.push(next);
      const captured = e.clone(registration);
      captured.snapshot.assets = [{ sourceUrl: '/sites/test/SiteAssets/new.png', documentId: next.document.id }];
      return captured;
    },
    save: async (draft, stored, uploads) => { saved.push({ draft, uploads }); return savedDefinition(draft); }
  });
  await component.registerPageUrls([registration.serverRelativeUrl]);
  assert.strictEqual(component.state.design.documents.length, 1);
  assert.strictEqual(component.state.design.documents[0].id, next.document.id);
  assert.strictEqual(component.state.design.pages[0].id, registration.id);
  await component.save();
  assert.strictEqual(saved[0].uploads[0].bytes, next.bytes);
  assert.strictEqual(component.state.pageUploads.length, 0);
});
test('page ownership collisions and existing checkouts block destination writes', async () => {
  const h = pageAdapterHarness(); let plan = await h.s.reviewPages(h.stored);
  const name = 'page-ownership-' + pp.pageFingerprint(plan.pages[0].url.toLowerCase()) + '.json';
  h.claims[name] = { solutionId: 'other-solution', pageId: plan.pages[0].id, url: plan.pages[0].url };
  plan = await h.s.reviewPages(h.stored);
  assert(plan.blockers.some(issue => /owned by a different/.test(issue)));
  delete h.claims[name];
  plan = await h.s.reviewPages(h.stored);
  await h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {});
  h.files[plan.pages[0].url].checkout = 0;
  const blocked = await h.s.reviewPages(h.stored);
  assert(blocked.blockers.some(issue => /checked out/.test(issue)));
});
test('dependency changes between pages stop later pages and preserve the partial execution journal', async () => {
  const definition = portablePageDefinition();
  const second = e.clone(definition.pages[0]); second.id = 'second-page'; second.serverRelativeUrl = '/sites/source/SitePages/Second.aspx';
  definition.pages.push(second);
  const h = pageAdapterHarness(definition);
  const execute = h.s.executePage.bind(h.s);
  h.s.executePage = async (...args) => { await execute(...args); h.s.catalogMissing = true; };
  const plan = await h.s.reviewPages(h.stored);
  await rejects(() => h.s.deployPages(h.stored, plan, false, plan.solution.name, () => {}), /dependencies or destination changed/);
  const report = h.reports[h.reports.length - 1];
  assert.strictEqual(report.status, 'Failed');
  assert.strictEqual(report.operations[0].status, 'Succeeded');
  assert.strictEqual(report.operations[1].status, 'Pending');
  assert.strictEqual(Object.keys(h.files).length, 1);
  assert(h.s.lock);
});

const data = load('dataEngine');
test('imported dates accept common calendar formats without requiring ISO input', () => {
  const utc = { order: 'auto', timezone: 'utc' };
  for (const value of ['1/15/2027', '15/1/2027', '2027-01-15', '2027/1/15', '1-15-2027', '15-1-2027', ' 1/15/2027 ']) {
    assert.strictEqual(data.importDataDate(value, utc), '2027-01-15T00:00:00.000Z', value);
  }
  assert.strictEqual(data.importDataDate('2/2/2027', utc), '2027-02-02T00:00:00.000Z');
  assert.strictEqual(data.importDataDate('2/29/2028', utc), '2028-02-29T00:00:00.000Z');
  assert.strictEqual(data.importDataDate('0001-01-01', utc), '0001-01-01T00:00:00.000Z');
});
test('ambiguous imported dates require a visible date-order choice rather than a locale guess', () => {
  assert.throws(() => data.importDataDate('2/3/2027'), /Ambiguous.*Date Order/);
  assert.strictEqual(data.importDataDate('2/3/2027', { order: 'mdy', timezone: 'utc' }), '2027-02-03T00:00:00.000Z');
  assert.strictEqual(data.importDataDate('2/3/2027', { order: 'dmy', timezone: 'utc' }), '2027-03-02T00:00:00.000Z');
  assert.throws(() => data.importDataDate('15/1/2027', { order: 'mdy', timezone: 'utc' }), /Invalid calendar/);
});
test('imported dates support 12/24-hour times, fractional seconds and explicit offsets without changing instants', () => {
  const utc = { order: 'auto', timezone: 'utc' };
  const cases = [
    ['1/15/2027 9:30 PM', '2027-01-15T21:30:00.000Z'],
    ['1/15/2027 12:05 AM', '2027-01-15T00:05:00.000Z'],
    ['1/15/2027 12:05 PM', '2027-01-15T12:05:00.000Z'],
    ['2027-01-15T09:30:04.25Z', '2027-01-15T09:30:04.250Z'],
    ['2027-01-15T09:30:04.1234567Z', '2027-01-15T09:30:04.123Z'],
    ['2027-01-15T09:30:00-05:00', '2027-01-15T14:30:00.000Z'],
    ['2027-01-15T09:30:00+0530', '2027-01-15T04:00:00.000Z'],
    ['1/15/2027 9 AM -0500', '2027-01-15T14:00:00.000Z'],
    ['2027-01-15T00:30:00+14:00', '2027-01-14T10:30:00.000Z']
  ];
  for (const [source, expected] of cases) {
    assert.strictEqual(data.importDataDate(source, utc), expected);
    if (/Z|[+-]\d\d:?\d\d$/.test(source)) {
      assert.strictEqual(data.importDataDate(source, { order: 'auto', timezone: 'local' }), expected);
    }
  }
});
test('invalid imported dates, times and UTC offsets never roll over into another valid date', () => {
  const utc = { order: 'auto', timezone: 'utc' };
  for (const value of ['2/30/2027', '2/29/2027', '2/29/1900', '4/31/2027', '13/14/2027', '0/15/2027', '0000-01-01',
    '2027-01-15T24:00:00Z', '2027-01-15T09:60:00Z', '2027-01-15T09:30:60Z', '1/15/2027 0 AM',
    '1/15/2027 13 PM', '2027-01-15T09:30:00+14:01', '2027-01-15T09:30:00+05:60', '', 'not a date', '1/15/27']) {
    assert.throws(() => data.importDataDate(value, utc), undefined, value);
  }
  assert.throws(() => data.importDataDate('1/15/2027', { order: 'unknown', timezone: 'utc' }), /valid date order/);
});
test('offsetless imports use the browser local timezone by default, including clock-change safeguards', () => {
  const expected = new Date(2027, 0, 15, 0, 0, 0, 0).toISOString();
  assert.strictEqual(data.importDataDate('1/15/2027'), expected);
  assert.strictEqual(data.importDataDate('1/15/2027 9:30 PM'), new Date(2027, 0, 15, 21, 30).toISOString());
  const spring = new Date(2027, 2, 14, 2, 30);
  if (spring.getHours() !== 2) { assert.throws(() => data.importDataDate('2027-03-14 2:30'), /does not exist/); }
  const fall = new Date(2027, 10, 7, 1, 30); const later = new Date(fall.getTime() + 3600000);
  if (fall.getHours() === later.getHours() && fall.getTimezoneOffset() !== later.getTimezoneOffset()) {
    assert.throws(() => data.importDataDate('2027-11-07 1:30'), /occurs twice/);
    assert.strictEqual(data.importDataDate('2027-11-07T01:30:00-04:00'), '2027-11-07T05:30:00.000Z');
    assert.strictEqual(data.importDataDate('2027-11-07T01:30:00-05:00'), '2027-11-07T06:30:00.000Z');
  }
});
function dataDefinition(lookups = false) {
  const definition = solution(); const resource = definition.resources[0];
  const code = field('Code'); code.enforceUniqueValues = true; code.indexed = true;
  resource.fields = [code, field('Active', 'Boolean'), field('Memo', 'Note'), field('Rank', 'Number'), field('Link', 'URL'), field('Tags', 'MultiChoice')];
  resource.fields[5].choices = ['One', 'Two'];
  definition.dataSets = [{
    id: 'countries', name: 'Countries', resourceId: resource.id, purpose: 'reference',
    environments: ['Dev', 'Test', 'Production'], keyFieldId: code.id, lookupDataSets: {},
    rows: [{ id: 'us', values: { '$title': 'United States', code: 'US', active: true } }]
  }];
  if (lookups) {
    const states = e.blankResource(); states.id = 'states'; states.name = 'States'; states.url = 'Lists/WFMStates';
    const country = field('Country', 'Lookup'); country.lookupResourceId = resource.id; country.lookupField = 'Title';
    states.fields = [e.clone(code), country]; definition.resources.push(states);
    definition.dataSets.unshift({
      id: 'states', name: 'States', resourceId: states.id, purpose: 'reference', environments: ['Dev', 'Test', 'Production'],
      keyFieldId: code.id, lookupDataSets: { country: 'countries' }, rows: [{ id: 'ny', values: { '$title': 'New York', code: 'NY', country: 'US' } }]
    });
  }
  return definition;
}
test('mapping review accepts unknown headers, auto-matches unambiguous columns and permits explicit renaming', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  const source = data.parseDataImport('Identifier,Display Name,Extra Column\nCA,Canada,ignored\n', true);
  const mappings = data.autoDataMapping(source, definition, dataset);
  assert(mappings.every(mapping => mapping.mode === 'ignore'));
  Object.assign(mappings.find(mapping => mapping.fieldId === 'code'), { mode: 'column', column: 'Identifier' });
  Object.assign(mappings.find(mapping => mapping.fieldId === '$title'), { mode: 'column', column: 'Display Name' });
  const incoming = data.mappedDataRows(source, mappings, definition, dataset, false);
  assert.strictEqual(incoming[0].values.code, 'CA'); assert.strictEqual(incoming[0].values.$title, 'Canada');
  assert.strictEqual(Object.keys(incoming[0].values).length, 2);
  const exact = data.autoDataMapping(data.parseDataImport('code,Title,Active\nCA,Canada,true\n', true), definition, dataset);
  assert.strictEqual(exact.find(mapping => mapping.fieldId === 'code').column, 'code');
  definition.resources[0].fields[1].title = definition.resources[0].fields[2].title = 'Label';
  const ambiguous = data.autoDataMapping(data.parseDataImport('Code,Label\nCA,anything\n', true), definition, dataset);
  assert.strictEqual(ambiguous.find(mapping => mapping.fieldId === 'active').mode, 'ignore');
  assert.strictEqual(ambiguous.find(mapping => mapping.fieldId === 'memo').mode, 'ignore');
});
test('mapped static values reuse typed CSV conversions and apply to every imported row', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  const source = data.parseDataImport('Code\nCA\nMX\n', true); const mappings = data.autoDataMapping(source, definition, dataset);
  for (const [fieldId, value] of [['active', 'false'], ['rank', '12.5'], ['tags', 'One;Two'], ['link', '/help'], ['memo', 'Static note']]) {
    Object.assign(mappings.find(mapping => mapping.fieldId === fieldId), { mode: 'static', value });
  }
  const rows = data.mappedDataRows(source, mappings, definition, dataset, false);
  for (const row of rows) {
    assert.strictEqual(row.values.active, false); assert.strictEqual(row.values.rank, 12.5);
    assert.strictEqual(row.values.tags.join(';'), 'One;Two'); assert.strictEqual(row.values.link.url, '/help');
    assert.strictEqual(row.values.memo, 'Static note');
  }
  mappings.find(mapping => mapping.fieldId === 'active').value = 'yes';
  assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /Imported row 1.*Active.*true or false/);
});
test('mapped import preserves typed sparse JSON values and safely ignores prototype-like headers', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  const source = data.parseDataImport('[{"Code":"CA","Active":false,"Memo":null,"__proto__":"ignored"},{"Code":"MX","Rank":7}]', false);
  const mappings = data.autoDataMapping(source, definition, dataset);
  const rows = data.mappedDataRows(source, mappings, definition, dataset, false);
  assert.strictEqual(rows[0].values.active, false); assert.strictEqual(rows[0].values.memo, null);
  assert.strictEqual(rows[1].values.rank, 7); assert(!Object.prototype.hasOwnProperty.call(rows[1].values, 'active'));
  assert.strictEqual({}.ignored, undefined);
  const invalid = data.parseDataImport('[{"Code":"CA","Rank":"7"}]', false);
  assert.throws(() => data.mappedDataRows(invalid, data.autoDataMapping(invalid, definition, dataset), definition, dataset, false), /finite number/);
});
test('mapped imports preserve merge values and identities, while replace changes only the draft dataset', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0]; const original = JSON.stringify(definition);
  const source = data.parseDataImport('Code,Title,Active\nUS,Updated Name,false\n', true);
  const mappings = data.autoDataMapping(source, definition, dataset); mappings.find(mapping => mapping.fieldId === 'active').mode = 'ignore';
  const rows = data.mappedDataRows(source, mappings, definition, dataset, false);
  const merged = data.mergeDataRows(dataset.rows, rows, dataset.keyFieldId);
  assert.strictEqual(merged[0].id, 'us'); assert.strictEqual(merged[0].values.active, true);
  assert.strictEqual(merged[0].values.$title, 'Updated Name');
  const replaced = data.mappedDataRows(source, mappings, definition, dataset, true);
  assert.notStrictEqual(replaced[0].id, 'us'); assert(!Object.prototype.hasOwnProperty.call(replaced[0].values, 'active'));
  assert.strictEqual(JSON.stringify(definition), original);
});
test('key omission, duplicate keys, invalid mappings and invalid static types remain blocking', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  const source = data.parseDataImport('Code\nCA\nMX\n', true); const mappings = data.autoDataMapping(source, definition, dataset);
  const key = mappings.find(mapping => mapping.fieldId === 'code');
  key.mode = 'ignore'; assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /key.*ignored/);
  key.mode = 'static'; key.value = 'CA';
  assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /duplicate matching keys/);
  key.mode = 'column'; key.column = 'Missing';
  assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /valid source column/);
  assert.throws(() => data.mappedDataRows(source, mappings.slice(1), definition, dataset, false), /exactly one mapping/);
  assert.throws(() => data.mappedDataRows(source, mappings.concat(mappings[0]), definition, dataset, false), /exactly one mapping/);
});
test('static lookup business keys, choices and required-value clearing retain portable-data validation', () => {
  const definition = dataDefinition(true); const dataset = definition.dataSets[0];
  const source = data.parseDataImport('Code\nCA-ON\n', true); const mappings = data.autoDataMapping(source, definition, dataset);
  const lookup = mappings.find(mapping => mapping.fieldId === 'country'); lookup.mode = 'static'; lookup.value = 'US';
  assert.strictEqual(data.mappedDataRows(source, mappings, definition, dataset, false)[0].values.country, 'US');
  lookup.value = 'Missing'; assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /packaged key/);
  const countries = definition.dataSets[1]; const countrySource = data.parseDataImport('Code\nCA\n', true);
  const countryMappings = data.autoDataMapping(countrySource, definition, countries);
  const tags = countryMappings.find(mapping => mapping.fieldId === 'tags'); tags.mode = 'static'; tags.value = 'Unknown';
  assert.throws(() => data.mappedDataRows(countrySource, countryMappings, definition, countries, false), /multichoice/);
  tags.mode = 'ignore'; const memo = countryMappings.find(mapping => mapping.fieldId === 'memo'); memo.mode = 'static'; memo.value = '';
  definition.resources[0].fields.find(field => field.id === 'memo').required = true;
  assert.throws(() => data.mappedDataRows(countrySource, countryMappings, definition, countries, false), /Memo.*text/);
});
async function dataMappingHarness(text, replace = false, overrides = {}, definition = dataDefinition()) {
  const component = managerHarness(definition, overrides);
  component.state.stored = savedDefinition(definition); component.state.dataSetId = 'countries';
  component.readTextFile = async () => text;
  await component.perform(async () => component.importData({ name: 'rows.csv', size: text.length }, replace, definition.dataSets[0]));
  const Dialog = load('components/DataImportDialog').DataImportDialog;
  const dialog = component.state.dataImport && new Dialog(component.renderDataImportDialog().props);
  if (dialog) { dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); }; }
  return { component, dialog, definition };
}
function choiceDefinition() {
  const definition = dataDefinition(); const status = field('Status', 'Choice');
  status.choices = ['Draft', 'Open', 'Closed']; status.defaultValue = 'Draft';
  definition.resources[0].fields.push(status);
  definition.dataSets[0].rows[0].values.status = 'Draft'; definition.dataSets[0].rows[0].values.tags = ['One'];
  return definition;
}
function choiceImport(text, csv = true, replace = false, definition = choiceDefinition()) {
  const dataset = definition.dataSets[0]; const source = data.parseDataImport(text, csv);
  const mappings = data.autoDataMapping(source, definition, dataset);
  return { definition, dataset, source, mappings, review: choices => data.reviewMappedDataImport(source, mappings, definition, dataset, replace, undefined, choices) };
}
function choiceResolution(fieldId, value, mode, target = '') { return { fieldId, value, mode, target }; }
test('choice review lists distinct exact unavailable values with column IDs and all affected imported rows', () => {
  const h = choiceImport('Code,Status,Tags\nCA,Legacy,One;Green\nMX,Legacy,Two;Green;Red\nUK,Open,One\n');
  const before = JSON.stringify(h.definition);
  const issues = data.dataImportChoiceIssues(h.source, h.mappings, h.definition, h.dataset);
  assert.strictEqual(issues.length, 3);
  assert.strictEqual(issues.find(issue => issue.fieldId === 'status').value, 'Legacy');
  assert.strictEqual(issues.find(issue => issue.value === 'Legacy').rows.join(','), '1,2');
  assert.strictEqual(issues.find(issue => issue.value === 'Green').rows.join(','), '1,2');
  assert.strictEqual(issues.find(issue => issue.value === 'Red').rows.join(','), '2');
  assert.throws(() => h.review([]), /Resolve 3.*Tags.*"Green".*rows 1, 2/);
  assert.strictEqual(JSON.stringify(h.definition), before);
});
test('reviewing map, add and ignore decisions returns an isolated schema-and-data draft with a precise additions preview', () => {
  const h = choiceImport('Code,Status,Tags\nCA,Legacy,One;Green\nMX,Legacy,Two;Green;Red\n');
  const before = JSON.stringify(h.definition);
  const result = h.review([choiceResolution('status', 'Legacy', 'map', 'Open'), choiceResolution('tags', 'Green', 'add'), choiceResolution('tags', 'Red', 'ignore')]);
  assert.strictEqual(result.rows[0].values.status, 'Open'); assert.strictEqual(result.rows[1].values.tags.join(';'), 'Two;Green');
  assert.strictEqual(result.solution.resources[0].fields.find(field => field.id === 'tags').choices.join(';'), 'One;Two;Green');
  assert.strictEqual(result.additions.length, 1); assert.strictEqual(result.additions[0].fieldId, 'tags'); assert.strictEqual(result.additions[0].value, 'Green');
  assert.strictEqual(result.solution.dataSets[0].rows.length, 3);
  assert.strictEqual(result.solution.dataSets[0].rows[0].id, h.dataset.rows[0].id);
  assert.strictEqual(JSON.stringify(h.definition), before);
});
test('unknown choices are never silently trimmed, case-folded or added and invalid additions retain normal schema constraints', () => {
  const h = choiceImport('Code,Status\nCA,open\nMX, Open \nUK,Open\n');
  assert.strictEqual(data.dataImportChoiceIssues(h.source, h.mappings, h.definition, h.dataset).length, 2);
  const mapped = h.review([choiceResolution('status', 'open', 'map', 'Open'), choiceResolution('status', ' Open ', 'map', 'Open')]);
  assert(mapped.rows.every(row => row.values.status === 'Open'));
  assert.throws(() => h.review([choiceResolution('status', 'open', 'add'), choiceResolution('status', ' Open ', 'map', 'Open')]), /duplicate/i);
  for (const value of ['x'.repeat(256), '\u0001', '   ']) {
    const invalid = choiceImport(JSON.stringify([{ Code: 'CA', Status: value }]), false);
    assert.throws(() => invalid.review([choiceResolution('status', value, 'add')]), /Choice.*text/);
    assert.strictEqual(invalid.definition.resources[0].fields.find(field => field.id === 'status').choices.length, 3);
  }
  const capped = choiceDefinition(); capped.resources[0].fields.find(field => field.id === 'status').choices.push(...Array.from({ length: 97 }, (_, index) => 'Choice' + index));
  const full = choiceImport('Code,Status\nCA,Extra\n', true, false, capped);
  assert.throws(() => full.review([choiceResolution('status', 'Extra', 'add')]), /at most 100/);
});
test('optional Choice ignores omit cells, preserving merge values and identities but not fabricating values for new or replacement rows', () => {
  for (const replace of [false, true]) {
    const h = choiceImport('Code,Status\nUS,Legacy\nCA,Legacy\n', true, replace);
    const result = h.review([choiceResolution('status', 'Legacy', 'ignore')]);
    assert(result.rows.every(row => !Object.prototype.hasOwnProperty.call(row.values, 'status')));
    const us = result.solution.dataSets[0].rows.find(row => row.values.code === 'US');
    assert.strictEqual(us.values.status, replace ? undefined : 'Draft');
    if (!replace) { assert.strictEqual(us.id, h.dataset.rows[0].id); }
    assert(!Object.prototype.hasOwnProperty.call(result.solution.dataSets[0].rows.find(row => row.values.code === 'CA').values, 'status'));
  }
});
test('MultiChoice resolution retains valid selections, combines converging mappings and preserves explicit empty/null JSON semantics', () => {
  const h = choiceImport('Code,Tags\nCA,One;Legacy\nMX,Legacy;Another\nUS,Discard\n');
  const result = h.review([choiceResolution('tags', 'Legacy', 'map', 'One'), choiceResolution('tags', 'Another', 'map', 'One'), choiceResolution('tags', 'Discard', 'ignore')]);
  assert.strictEqual(result.rows[0].values.tags.join(';'), 'One'); assert.strictEqual(result.rows[1].values.tags.join(';'), 'One');
  assert(!Object.prototype.hasOwnProperty.call(result.rows[2].values, 'tags'));
  assert.strictEqual(result.solution.dataSets[0].rows.find(row => row.values.code === 'US').values.tags.join(';'), 'One');
  const json = choiceImport('[{"Code":"US","Tags":[]},{"Code":"CA","Tags":null},{"Code":"MX","Tags":["Discard"]}]', false);
  const review = json.review([choiceResolution('tags', 'Discard', 'ignore')]);
  assert.strictEqual(review.rows[0].values.tags.length, 0); assert.strictEqual(review.rows[1].values.tags, null);
  assert(!Object.prototype.hasOwnProperty.call(review.rows[2].values, 'tags'));
  const duplicate = choiceImport('Code,Tags\nCA,One;One;Legacy\n');
  assert.throws(() => duplicate.review([choiceResolution('tags', 'Legacy', 'map', 'Two')]), /row 1.*Tags.*unique before mapping/);
});
test('required and matching-key choice values cannot be ignored and mapped key collisions remain invalid in merge and replace', () => {
  for (const required of [true, false]) {
    const definition = choiceDefinition(); const status = definition.resources[0].fields.find(field => field.id === 'status');
    status.required = required;
    if (!required) { status.enforceUniqueValues = true; status.indexed = true; definition.dataSets[0].keyFieldId = 'status'; }
    const h = choiceImport('Code,Status\nCA,Legacy\n', true, false, definition);
    assert.throws(() => h.review([choiceResolution('status', 'Legacy', 'ignore')]), /required or matching-key.*Status/);
  }
  for (const replace of [true, false]) {
    const definition = choiceDefinition(); const status = definition.resources[0].fields.find(field => field.id === 'status');
    status.enforceUniqueValues = true; status.indexed = true; definition.dataSets[0].keyFieldId = 'status';
    const h = choiceImport('Code,Status\nCA,Legacy\nMX,Another\n', true, replace, definition);
    assert.throws(() => h.review([choiceResolution('status', 'Legacy', 'map', 'Open'), choiceResolution('status', 'Another', 'map', 'Open')]), /duplicate|matching keys/i);
  }
});
test('choice resolution rejects stale/forged/duplicate decisions and unavailable targets instead of bypassing validation', () => {
  const h = choiceImport('Code,Status\nCA,Legacy\n'); const original = JSON.stringify(h.definition);
  for (const resolutions of [
    [choiceResolution('status', 'Other', 'add')], [choiceResolution('code', 'CA', 'add')],
    [choiceResolution('status', 'Legacy', 'map', 'Missing')], [choiceResolution('status', 'Legacy', 'unsupported')],
    [choiceResolution('status', 'Legacy', 'map', 'Open'), choiceResolution('status', 'Legacy', 'add')],
    [{ fieldId: 'status', value: 'Legacy', mode: 'map', target: 7 }]
  ]) { assert.throws(() => h.review(resolutions)); assert.strictEqual(JSON.stringify(h.definition), original); }
  const resolution = [choiceResolution('status', 'Legacy', 'add')];
  h.mappings.find(mapping => mapping.fieldId === 'status').mode = 'ignore';
  assert.throws(() => h.review(resolution), /no longer match/);
});
test('JSON choice review preserves native types and static choice resolutions apply to every imported row', () => {
  const h = choiceImport('[{"Code":"CA","Status":"Legacy","Tags":["Green"],"Active":false,"Rank":7}]', false);
  const result = h.review([choiceResolution('status', 'Legacy', 'add'), choiceResolution('tags', 'Green', 'map', 'Two')]);
  assert.strictEqual(result.rows[0].values.active, false); assert.strictEqual(result.rows[0].values.rank, 7);
  assert.strictEqual(result.rows[0].values.status, 'Legacy'); assert.strictEqual(result.rows[0].values.tags.join(';'), 'Two');
  for (const input of ['[{"Code":"CA","Status":7}]', '[{"Code":"CA","Tags":["One",7]}]']) {
    const invalid = choiceImport(input, false); assert.throws(() => invalid.review([]), /must be text|Invalid multichoice/);
  }
  const csv = choiceImport('Code\nCA\nMX\n');
  Object.assign(csv.mappings.find(mapping => mapping.fieldId === 'status'), { mode: 'static', value: 'Legacy' });
  const issues = data.dataImportChoiceIssues(csv.source, csv.mappings, csv.definition, csv.dataset);
  assert.strictEqual(issues[0].rows.join(','), '1,2');
  assert(csv.review([choiceResolution('status', 'Legacy', 'map', 'Closed')]).rows.every(row => row.values.status === 'Closed'));
});
test('dialog choice additions and ignored values preview and commit atomically to the draft with no store writes', async () => {
  let writes = 0; const definition = choiceDefinition(); const before = JSON.stringify(definition);
  const h = await dataMappingHarness('Code,Status,Tags\nCA,Legacy,One;Green\nMX,Legacy,Green\n', false,
    { saveDraft: async () => { writes++; }, apply: async () => { writes++; } }, definition);
  assert(buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  const firstHtml = require('react-dom/server').renderToStaticMarkup(h.dialog.render());
  assert(firstHtml.includes('Resolve Choice Values')); assert(firstHtml.includes('&quot;Legacy&quot;')); assert(firstHtml.includes('1, 2'));
  controlByLabel(h.dialog.render(), 'Status - "Legacy" - Resolution').props.onChange({ currentTarget: { value: 'add' } });
  assert(buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  controlByLabel(h.dialog.render(), 'Tags - "Green" - Resolution').props.onChange({ currentTarget: { value: 'ignore' } });
  assert(!buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  assert(require('react-dom/server').renderToStaticMarkup(h.dialog.render()).includes(uiStrings.DataImportChoicePublishHelp));
  assert.strictEqual(JSON.stringify(h.component.state.design), before); assert.strictEqual(h.dialog.preview().additions[0].value, 'Legacy');
  buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(h.component.state.design.resources[0].fields.find(field => field.id === 'status').choices.join(';'), 'Draft;Open;Closed;Legacy');
  assert.strictEqual(h.component.state.design.dataSets[0].rows.find(row => row.values.code === 'CA').values.tags.join(';'), 'One');
  assert(!Object.prototype.hasOwnProperty.call(h.component.state.design.dataSets[0].rows.find(row => row.values.code === 'MX').values, 'tags'));
  assert.strictEqual(h.component.state.dataImport, undefined); assert.strictEqual(h.component.state.plan, undefined);
  assert.strictEqual(JSON.stringify(h.component.state.stored.definition), before); assert.strictEqual(writes, 0);
});
test('cancel, stale drafts and changed column/static mappings never apply or retain unreviewed choice additions', async () => {
  const h = await dataMappingHarness('Code,Status\nCA,Legacy\n', false, {}, choiceDefinition());
  controlByLabel(h.dialog.render(), 'Status - "Legacy" - Resolution').props.onChange({ currentTarget: { value: 'add' } });
  const before = JSON.stringify(h.component.state.design); h.dialog.props.onCancel(); assert.strictEqual(JSON.stringify(h.component.state.design), before);
  const changed = await dataMappingHarness('Code\nCA\n', false, {}, choiceDefinition());
  controlByLabel(changed.dialog.render(), 'Status - ' + uiStrings.DataImportSource).props.onChange({ currentTarget: { value: 'static' } });
  controlByLabel(changed.dialog.render(), 'Status - ' + uiStrings.DataImportStatic).props.onChange({ currentTarget: { value: 'Legacy' } });
  controlByLabel(changed.dialog.render(), 'Status - "Legacy" - Resolution').props.onChange({ currentTarget: { value: 'add' } });
  controlByLabel(changed.dialog.render(), 'Status - ' + uiStrings.DataImportStatic).props.onChange({ currentTarget: { value: 'Another' } });
  assert.strictEqual(changed.dialog.state.choices.length, 0); assert(buttonByLabel(changed.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  controlByLabel(changed.dialog.render(), 'Status - "Another" - Resolution').props.onChange({ currentTarget: { value: 'add' } });
  changed.component.state.design.description = 'Changed outside the reviewed import';
  buttonByLabel(changed.dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(changed.dialog.state.error, uiStrings.DataImportChanged);
  assert.strictEqual(changed.component.state.design.resources[0].fields.find(field => field.id === 'status').choices.length, 3);
  assert.strictEqual(changed.component.state.design.dataSets[0].rows.length, 1);
});
test('choice-resolution controls never offer Ignore for required or matching-key fields', async () => {
  for (const required of [true, false]) {
    const definition = choiceDefinition(); const status = definition.resources[0].fields.find(field => field.id === 'status');
    status.required = required;
    if (!required) { status.indexed = true; status.enforceUniqueValues = true; definition.dataSets[0].keyFieldId = 'status'; }
    const h = await dataMappingHarness('Code,Status\nCA,Legacy\n', false, {}, definition);
    const select = controlByLabel(h.dialog.render(), 'Status - "Legacy" - Resolution');
    const html = require('react-dom/server').renderToStaticMarkup(select);
    assert(!html.includes('value="ignore"')); assert(html.includes('value="add"')); assert(html.includes('value="map:Open"'));
  }
});
test('CSV, JSON and static mapped date values are normalized while portable dataset storage stays strict', () => {
  const definition = dataDefinition(); const date = field('OpenDate', 'DateTime'); date.dateTimeFormat = 'dateOnly';
  definition.resources[0].fields.push(date); const dataset = definition.dataSets[0]; const utc = { order: 'auto', timezone: 'utc' };
  for (const [source, csv] of [['Code,OpenDate\nCA,1/15/2027\n', true], ['[{"Code":"CA","OpenDate":"1/15/2027"}]', false]]) {
    const parsed = data.parseDataImport(source, csv); const mapping = data.autoDataMapping(parsed, definition, dataset);
    assert.strictEqual(data.mappedDataRows(parsed, mapping, definition, dataset, false, utc)[0].values.opendate, '2027-01-15T00:00:00.000Z');
    assert.strictEqual(data.importDataRows(source, csv, definition, dataset, false, utc)[0].values.opendate, '2027-01-15T00:00:00.000Z');
  }
  const parsed = data.parseDataImport('Code\nCA\n', true); const mapping = data.autoDataMapping(parsed, definition, dataset);
  Object.assign(mapping.find(value => value.fieldId === 'opendate'), { mode: 'static', value: '1/15/2027' });
  assert.strictEqual(data.mappedDataRows(parsed, mapping, definition, dataset, false, utc)[0].values.opendate, '2027-01-15T00:00:00.000Z');
  dataset.rows[0].values.opendate = '1/15/2027';
  assert.throws(() => e.validateDataSets(definition), /ISO timestamps/);
});
test('mapped date errors identify the imported row and destination column, and ignored dates remain untouched', () => {
  const definition = dataDefinition(); definition.resources[0].fields.push(field('OpenDate', 'DateTime'));
  const dataset = definition.dataSets[0]; const source = data.parseDataImport('Code,OpenDate\nCA,2/30/2027\n', true);
  const mappings = data.autoDataMapping(source, definition, dataset);
  assert.throws(() => data.mappedDataRows(source, mappings, definition, dataset, false), /Imported row 1.*OpenDate.*Invalid calendar/);
  mappings.find(value => value.fieldId === 'opendate').mode = 'ignore';
  assert(!Object.prototype.hasOwnProperty.call(data.mappedDataRows(source, mappings, definition, dataset, false)[0].values, 'opendate'));
});
test('date conversion preserves omitted CSV dates, explicit JSON nulls and existing offset-bearing ISO values', () => {
  const definition = dataDefinition(); definition.resources[0].fields.push(field('OpenDate', 'DateTime'));
  const dataset = definition.dataSets[0];
  for (const [text, csv, supplied, expected] of [
    ['Code,OpenDate\nCA,\n', true, false, undefined],
    ['[{"Code":"CA","OpenDate":null}]', false, true, null],
    ['[{"Code":"CA","OpenDate":"2027-01-15T09:30:00-05:00"}]', false, true, '2027-01-15T14:30:00.000Z']
  ]) {
    const source = data.parseDataImport(text, csv);
    const row = data.mappedDataRows(source, data.autoDataMapping(source, definition, dataset), definition, dataset, false)[0];
    assert.strictEqual(Object.prototype.hasOwnProperty.call(row.values, 'opendate'), supplied);
    assert.strictEqual(row.values.opendate, expected);
  }
});
test('date-order and timezone selections are used identically by the dialog preview and actual draft import', async () => {
  const definition = dataDefinition(); definition.resources[0].fields.push(field('OpenDate', 'DateTime'));
  const component = managerHarness(definition); component.state.stored = savedDefinition(definition);
  component.readTextFile = async () => 'Code,OpenDate\nCA,2/3/2027\n';
  await component.perform(async () => component.importData({ name: 'dates.csv', size: 40 }, false, definition.dataSets[0]));
  const Dialog = load('components/DataImportDialog').DataImportDialog; const dialog = new Dialog(component.renderDataImportDialog().props);
  dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); };
  assert.strictEqual(dialog.state.dates.timezone, 'local'); assert.strictEqual(dialog.state.dates.order, 'auto');
  assert(buttonByLabel(dialog.render(), uiStrings.DataImportCommit).props.disabled);
  controlByLabel(dialog.render(), uiStrings.DataImportDateOrder).props.onChange({ currentTarget: { value: 'dmy' } });
  controlByLabel(dialog.render(), uiStrings.DataImportTimezone).props.onChange({ currentTarget: { value: 'utc' } });
  assert(!buttonByLabel(dialog.render(), uiStrings.DataImportCommit).props.disabled);
  const preview = dialog.preview().rows[0].values.opendate; assert.strictEqual(preview, '2027-03-02T00:00:00.000Z');
  buttonByLabel(dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(component.state.design.dataSets[0].rows[1].values.opendate, preview);
  assert.strictEqual(component.state.stored.definition.dataSets[0].rows.length, 1);
});
test('mapping dialog exposes automatic selections, Ignore/static choices, unused headers and mapped preview', async () => {
  const h = await dataMappingHarness('Code,Title,Unrelated\nCA,Canada,not imported\n');
  assert.strictEqual(h.component.dirty(), false); assert.strictEqual(h.component.editable(), false);
  for (const mode of ['text', 'iconText', 'icon']) {
    h.component.props.buttonDisplayMode = mode;
    const html = require('react-dom/server').renderToStaticMarkup(h.dialog.render());
    assert(html.includes('role="dialog"')); assert(html.includes(uiStrings.DataImportPreview));
    assert(html.includes(uiStrings.DataImportUnused)); assert(html.includes('Unrelated'));
    assert.strictEqual(controlByLabel(h.dialog.render(), 'Code - ' + uiStrings.DataImportSource).props.value, 'column:Code');
    assert(buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit));
  }
  controlByLabel(h.dialog.render(), 'Active - ' + uiStrings.DataImportSource).props.onChange({ currentTarget: { value: 'static' } });
  controlByLabel(h.dialog.render(), 'Active - ' + uiStrings.DataImportStatic).props.onChange({ currentTarget: { value: 'false' } });
  buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(h.component.state.dataImport, undefined);
  assert.strictEqual(h.component.state.design.dataSets[0].rows[1].values.active, false);
  assert.strictEqual(h.component.state.design.dataSets[0].rows[1].values.code, 'CA');
});
test('manual column mapping resolves mismatched headers, while invalid keys and types disable import', async () => {
  const h = await dataMappingHarness('Identifier,Other Title\nCA,Canada\n');
  assert(buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  controlByLabel(h.dialog.render(), 'Code - ' + uiStrings.DataImportSource).props.onChange({ currentTarget: { value: 'column:Identifier' } });
  controlByLabel(h.dialog.render(), 'Title - ' + uiStrings.DataImportSource).props.onChange({ currentTarget: { value: 'column:Other Title' } });
  assert(!buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  controlByLabel(h.dialog.render(), 'Active - ' + uiStrings.DataImportSource).props.onChange({ currentTarget: { value: 'static' } });
  controlByLabel(h.dialog.render(), 'Active - ' + uiStrings.DataImportStatic).props.onChange({ currentTarget: { value: 'yes' } });
  assert(buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  assert(require('react-dom/server').renderToStaticMarkup(h.dialog.render()).includes('Imported row 1'));
  assert.strictEqual(h.component.dirty(), false);
});
test('mapping cancellation never changes draft rows or writes to SharePoint; replacement stays explicit', async () => {
  let writes = 0; const overrides = { save: async () => { writes++; }, apply: async () => { writes++; }, deployData: async () => { writes++; } };
  const canceled = await dataMappingHarness('Code\nCA\n', false, overrides);
  buttonByLabel(canceled.dialog.render(), uiStrings.ViewCancel).props.onClick();
  assert.strictEqual(canceled.component.state.dataImport, undefined); assert(!canceled.component.dirty());
  const replaced = await dataMappingHarness('Code\nCA\n', true, overrides);
  assert(require('react-dom/server').renderToStaticMarkup(replaced.dialog.render()).includes(uiStrings.DataImportReplaceHelp));
  buttonByLabel(replaced.dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(replaced.component.state.design.dataSets[0].rows.length, 1);
  assert.strictEqual(replaced.component.state.design.dataSets[0].rows[0].values.code, 'CA');
  assert.strictEqual(replaced.definition.dataSets[0].rows[0].values.code, 'US');
  assert.strictEqual(writes, 0);
});
test('mapping commit rejects a changed draft or active execution state without partial staging', async () => {
  for (const change of [
    component => { component.state.design.notes = 'Changed'; },
    component => { component.state.stored.runId = 'running'; },
    component => { component.state.busy = true; },
    component => { component.state.pendingPackage = {}; }
  ]) {
    const h = await dataMappingHarness('Code\nCA\n'); change(h.component);
    const before = JSON.stringify(h.component.state.design);
    assert.throws(() => h.component.commitDataImport(h.dialog.state.mappings), /changed during import review/);
    assert.strictEqual(JSON.stringify(h.component.state.design), before);
  }
});
test('malformed or oversized file imports do not open mapping, and empty data cannot clear a dataset', async () => {
  for (const text of ['Code,Code\nCA,CA\n', 'Code,Title\nCA\n', 'Code\n"unterminated']) {
    const h = await dataMappingHarness(text); assert(h.component.state.error); assert(!h.component.state.dataImport);
    assert(!h.component.dirty());
  }
  const empty = await dataMappingHarness('Code\n', true);
  assert(buttonByLabel(empty.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  assert.throws(() => empty.component.commitDataImport(empty.dialog.state.mappings), /no data rows/);
  assert.strictEqual(empty.component.state.design.dataSets[0].rows[0].values.code, 'US');
  assert.throws(() => data.parseDataImport('x'.repeat(2000001), true), /2 MB/);
  assert.throws(() => data.parseDataImport(JSON.stringify(Array.from({ length: 1001 }, () => ({ Code: 'CA' }))), false), /1,000 records/);
});
test('portable datasets remain optional and survive JSON, immutable release and ZIP transfer', async () => {
  e.validateSolution(solution());
  const definition = dataDefinition(true); e.validateSolution(definition);
  const result = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: [] }));
  assert(e.equal(result.solution.dataSets, definition.dataSets));
  assert(!JSON.stringify(result.solution.dataSets).includes('itemId'));
});
test('dataset audiences filter only destination execution and order logical lookup dependencies first', () => {
  const definition = dataDefinition(true);
  definition.dataSets[0].purpose = 'sample'; definition.dataSets[0].environments = ['Dev', 'Test'];
  assert.strictEqual(data.orderedDataSets(definition, 'Dev').map(value => value.id).join(), 'countries,states');
  assert.strictEqual(data.orderedDataSets(definition, 'Test').length, 2);
  assert.strictEqual(data.orderedDataSets(definition, 'Production').map(value => value.id).join(), 'countries');
  assert.strictEqual(definition.dataSets.length, 2);
});
test('dataset matching requires unique business columns, not copied SharePoint item IDs', () => {
  const definition = dataDefinition();
  definition.resources[0].fields[0].enforceUniqueValues = false;
  assert.throws(() => e.validateSolution(definition), /Enforce Unique Values/);
  definition.resources[0].fields[0].enforceUniqueValues = true;
  definition.dataSets[0].keyFieldId = '$title';
  assert.throws(() => e.validateSolution(definition), /key column/);
});
test('dataset validation rejects duplicate keys, overlapping audiences and inconsistent list keys', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  dataset.rows.push({ id: 'duplicate', values: { code: 'us' } });
  assert.throws(() => e.validateSolution(definition), /duplicate/);
  dataset.rows.pop();
  const other = e.clone(dataset); other.id = 'other'; other.name = 'Other'; other.environments = ['Dev'];
  definition.dataSets.push(other);
  assert.throws(() => e.validateSolution(definition), /overlapping environments/);
  dataset.environments = ['Production']; e.validateSolution(definition);
  other.keyFieldId = 'rank'; Object.assign(definition.resources[0].fields.filter(value => value.id === 'rank')[0], { enforceUniqueValues: true, indexed: true });
  assert.throws(() => e.validateSolution(definition), /same matching key/);
});
test('dataset validation rejects unsupported types, malformed typed values and unsafe URLs', () => {
  const definition = dataDefinition(); const values = definition.dataSets[0].rows[0].values;
  for (const [name, invalid] of [['active', 'true'], ['rank', Infinity], ['tags', ['Unknown']], ['link', { url: 'javascript:alert(1)', description: '' }]]) {
    values[name] = invalid; assert.throws(() => e.validateSolution(definition)); delete values[name];
  }
  definition.resources[0].fields.push(field('Person', 'User')); values.person = null;
  assert.throws(() => e.validateSolution(definition), /site-local/);
  delete values.person;
  values.ID = 17; assert.throws(() => e.validateSolution(definition), /unsupported property/);
});
test('lookup data requires packaged matching keys, audience coverage and an acyclic dataset graph', () => {
  const definition = dataDefinition(true); const states = definition.dataSets[0]; const countries = definition.dataSets[1];
  states.rows[0].values.country = 'XX'; assert.throws(() => e.validateSolution(definition), /packaged key/);
  states.rows[0].values.country = 'US'; countries.environments = ['Production'];
  assert.throws(() => e.validateSolution(definition), /every environment/);
  countries.environments = ['Dev', 'Test', 'Production'];
  const state = field('State', 'Lookup'); state.lookupResourceId = 'states'; state.lookupField = 'Title';
  definition.resources[0].fields.push(state); countries.lookupDataSets.state = states.id;
  assert.throws(() => e.validateSolution(definition), /cycle/);
});
test('dataset limits reject oversized arrays and invalid audiences before storage', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  dataset.environments = []; assert.throws(() => e.validateSolution(definition), /environment/);
  dataset.environments = ['Production', 'Production']; assert.throws(() => e.validateSolution(definition), /duplicate/);
  dataset.environments = ['Dev'];
  dataset.rows = Array.from({ length: 1001 }, (_, index) => ({ id: 'row-' + index, values: { code: String(index) } }));
  assert.throws(() => e.validateSolution(definition), /1,000/);
});
test('CSV import handles quotes, newlines, booleans, blanks and typed multichoice values', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  const rows = data.importDataRows('\uFEFFCode,Title,Active,Memo,Rank,Tags\r\nCA,"Canada, North",false,"Line 1\r\nLine ""2""",,One;Two\r\n', true, definition, dataset);
  assert.strictEqual(rows[0].values.code, 'CA'); assert.strictEqual(rows[0].values.active, false);
  assert.strictEqual(rows[0].values.memo, 'Line 1\r\nLine "2"');
  assert.strictEqual(rows[0].values.rank, undefined);
  assert.strictEqual(rows[0].values.tags.join(), 'One,Two');
  dataset.rows = rows; e.validateSolution(definition);
});
test('row import reports bad quoting, duplicate/unknown columns, ambiguous labels and nonliteral booleans', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  for (const csv of ['Code,Code\nUS,CA', 'Code\n"US', 'Code\n"US"x', 'Code,ID\nUS,1', 'Code,Active\nUS,Yes', 'Code,Rank\nUS,12oops', 'Code,Title\nUS']) {
    assert.throws(() => data.importDataRows(csv, true, definition, dataset));
  }
  definition.resources[0].fields[0].title = 'Label'; definition.resources[0].fields[2].title = 'Label';
  assert.throws(() => data.importDataRows('[{"Label":"US"}]', false, definition, dataset), /ambiguous/);
});
test('JSON import/export preserves typed values and explicit optional clears without source item identities', () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  dataset.rows = data.importDataRows('[{"Code":"CA","Title":"Canada","Active":false,"Memo":null,"Link":{"url":"/help","description":"Help"}}]', false, definition, dataset);
  e.validateSolution(definition);
  const exported = JSON.parse(data.dataFileRows(definition, dataset));
  assert.strictEqual(exported[0].Memo, null); assert.strictEqual(exported[0].Active, false);
  assert(!Object.prototype.hasOwnProperty.call(exported[0], 'ID'));
});
test('row merge is idempotent, preserves unmentioned fields and never removes absent rows', () => {
  const rows = [{ id: 'a', values: { code: 'US', '$title': 'United States' } }, { id: 'b', values: { code: 'CA' } }];
  const incoming = [{ id: 'new-id', values: { code: 'US', active: false } }];
  const result = data.mergeDataRows(rows, incoming, 'code');
  assert.strictEqual(result.length, 2); assert.strictEqual(result[0].id, 'a');
  assert.strictEqual(result[0].values.$title, 'United States');
  assert(e.equal(result, data.mergeDataRows(result, incoming, 'code')));
  assert.throws(() => data.mergeDataRows(rows, incoming.concat(incoming), 'code'), /duplicate/);
});

function dataAdapterHarness(definition = dataDefinition(), environment = 'Dev') {
  definition = e.clone(definition); definition.releaseId = 'release-data';
  const s = new SharePointStore({}, target, 'SIM', 'SIMDefinitions', false, environment);
  s.managedColumnPolicy = async () => ({ value: { formatVersion: 1, revision: 0, columns: [] }, etag: '' });
  const stored = savedDefinition(definition); stored.currentRelease = definition.releaseId;
  const items = {}; const writes = []; const reports = []; const metadata = {};
  definition.resources.forEach((resource, index) => {
    const id = index ? '42345678-1234-1234-1234-123456789012' : listId;
    const fields = {};
    metadata[id] = e.dataFields(resource).map((field, fieldIndex) => {
      const guid = (fieldIndex + 1) + '2345678-1111-2222-3333-123456789012';
      if (field.id !== '$title') { fields[field.id] = { id: guid, internalName: field.internalName }; }
      return { Id: guid, InternalName: field.internalName, TypeAsString: field.type, Title: field.title,
        Required: field.id === '$title', EnforceUniqueValues: !!field.enforceUniqueValues, Indexed: !!field.indexed,
        ReadOnlyField: false, Hidden: false, DefaultValue: '', LookupList: field.lookupResourceId ? listId : '',
        ...(field.type === 'Choice' || field.type === 'MultiChoice' ? { Choices: { results: field.choices.slice() } } : {}) };
    });
    stored.bindings.push({ resourceId: resource.id, listId: id, url: resource.url, fields, views: {} });
    items[id] = [];
  });
  s.libraryUrl = '/sites/test/SIMDefinitions'; s.preflight = async () => {};
  s.release = async () => e.clone(definition); s.compare = async () => ({ operations: [], blockers: [] });
  s.assertClaim = async () => {}; s.checkEnvironment = async required => { if (!environment && required) { throw new Error('Environment Type is not configured'); } return true; };
  s.acquire = async () => { if (s.lock) { throw new Error('Locked'); } s.lock = true; };
  s.lockedRow = async () => { if (!s.lock) { throw new Error('Lock lost'); } return {}; };
  s.releaseLock = async () => { s.lock = false; };
  s.writeFile = async (url, report) => { reports.push(e.clone(report)); return '"report"'; };
  s.collection = async path => {
    const id = path.match(/guid'([^']+)'/);
    if (id && path.endsWith('/fields')) { return metadata[id[1]]; }
    throw new Error('Unexpected collection: ' + path);
  };
  s.request = async (path, method = 'GET', body, etag) => {
    if (path.includes("getByTitle('SIMRuns')")) { return method === 'POST' ? { Id: 1 } : undefined; }
    const match = path.match(/guid'([^']+)'/);
    if (!match) { throw new Error('Unexpected request: ' + path); }
    const id = match[1]; const rows = items[id];
    if (!path.includes('/items')) { return { Id: id, Title: definition.resources[Object.keys(items).indexOf(id)].name,
      ItemCount: rows.length, RootFolder: { ServerRelativeUrl: '/sites/test/Lists/' + definition.resources[Object.keys(items).indexOf(id)].name },
      BaseTemplate: 100, ListItemEntityTypeFullName: 'SP.Data.MockItem' }; }
    if (method === 'GET') {
      const itemId = path.match(/items\((\d+)\)/);
      if (itemId) {
        const row = rows.filter(value => value.Id === Number(itemId[1]))[0];
        if (!row) { throw new Error('Source item missing'); }
        return e.clone(row);
      }
      if (path.includes('$orderby=Id')) {
        const after = Number(path.match(/Id gt (\d+)/)[1]);
        return { results: e.clone(rows.filter(row => row.Id > after).slice(0, 50)) };
      }
      const filter = decodeURIComponent(path.slice(path.indexOf('&$filter=') + 9));
      const parts = filter.match(/^(\w+) eq (.*)$/);
      let key = parts[2];
      key = key.charAt(0) === "'" ? key.slice(1, -1).replace(/''/g, "'") : Number(key);
      return { results: e.clone(rows.filter(row => String(row[parts[1]]).toLowerCase() === String(key).toLowerCase()).slice(0, 2)) };
    }
    const value = JSON.parse(body); writes.push({ path, method, etag, body: value });
    if (s.failWrite) { throw new Error('Mock write failure'); }
    const itemId = path.match(/items\((\d+)\)/);
    let row = itemId && rows.filter(item => item.Id === Number(itemId[1]))[0];
    if (method === 'MERGE') {
      if (!row || row.__metadata.etag !== etag || etag === '*') { throw new Error('ETag conflict'); }
    } else {
      if (rows.some(item => item.Code === value.Code)) { throw new Error('Unique key conflict'); }
      row = { Id: rows.length + 1, __metadata: { etag: '"0"', type: 'SP.Data.MockItem' } }; rows.push(row);
    }
    const version = Number(row.__metadata.etag.replace(/"/g, '')) + 1;
    Object.keys(value).filter(name => name !== '__metadata').forEach(name => { row[name] = value[name]; });
    row.__metadata = { etag: '"' + version + '"', type: 'SP.Data.MockItem' };
    return e.clone(row);
  };
  return { s, stored, definition, items, writes, reports, metadata };
}
test('data review blocks new imported choices until the destination column exposes them, without attempting data writes', async () => {
  for (const type of ['Choice', 'MultiChoice']) {
    const definition = choiceDefinition(); const fieldId = type === 'Choice' ? 'status' : 'tags';
    const field = definition.resources[0].fields.find(value => value.id === fieldId); field.choices.push('Legacy');
    definition.dataSets[0].rows[0].values[fieldId] = type === 'Choice' ? 'Legacy' : ['One', 'Legacy'];
    const h = dataAdapterHarness(definition); const live = h.metadata[listId].find(value => value.InternalName === field.internalName);
    live.Choices.results = field.choices.filter(value => value !== 'Legacy');
    let plan = await h.s.reviewData(h.stored);
    assert(plan.blockers.some(blocker => blocker.includes('Legacy') && blocker.includes('Compare and apply')));
    assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.s.lock, undefined);
    live.Choices.results.push('Legacy'); plan = await h.s.reviewData(h.stored);
    assert.strictEqual(plan.blockers.length, 0);
    delete live.Choices; plan = await h.s.reviewData(h.stored);
    assert(plan.blockers.some(blocker => blocker.includes('Unable to verify destination choices')));
    assert.strictEqual(h.writes.length, 0);
  }
});
test('data preflight plans creates, deploys and verifies once, then skips unchanged rows', async () => {
  const h = dataAdapterHarness();
  let plan = await h.s.reviewData(h.stored);
  assert.strictEqual(plan.blockers.length, 0); assert.strictEqual(plan.operations[0].action, 'Create');
  const report = await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(report.environment, 'Dev'); assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.s.lock, false);
  assert.strictEqual(h.writes.length, 1); assert.strictEqual(h.writes[0].method, 'POST');
  plan = await h.s.reviewData(h.stored); assert.strictEqual(plan.operations[0].action, 'Skip');
  await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.writes.length, 1); assert.strictEqual(h.stored.lastApplied, '');
});
test('data updates use exact ETags, preserve omitted values and never delete unrelated destination rows', async () => {
  const h = dataAdapterHarness();
  h.items[listId].push({ Id: 7, Code: 'US', Title: 'Old name', Active: false, Memo: 'Preserve me', __metadata: { etag: '"3"' } },
    { Id: 8, Code: 'CA', Title: 'Canada', __metadata: { etag: '"1"' } });
  const plan = await h.s.reviewData(h.stored);
  assert.strictEqual(plan.operations[0].action, 'Update');
  await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.writes[0].etag, '"3"'); assert.strictEqual(h.writes[0].method, 'MERGE');
  assert.strictEqual(h.items[listId][0].Memo, 'Preserve me'); assert.strictEqual(h.items[listId].length, 2);
  assert(h.writes.every(write => write.method !== 'DELETE'));
});
test('data lookup deployment resolves newly created parent keys to destination IDs in dependency order', async () => {
  const h = dataAdapterHarness(dataDefinition(true));
  const plan = await h.s.reviewData(h.stored);
  assert.strictEqual(plan.blockers.length, 0);
  assert.strictEqual(plan.operations.map(value => value.datasetId).join(), 'countries,states');
  await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.writes[1].body.CountryId, h.items[listId][0].Id);
  assert.strictEqual((await h.s.reviewData(h.stored)).operations.map(value => value.action).join(), 'Skip,Skip');
});
test('data preflight blocks unset environment, pending infrastructure, missing unique indexes and duplicate matches', async () => {
  const unset = dataAdapterHarness(dataDefinition(), undefined);
  unset.s.checkEnvironment = async () => { throw new Error('Environment Type not configured'); };
  await rejects(() => unset.s.reviewData(unset.stored), /Environment Type/);
  const h = dataAdapterHarness(); h.s.compare = async () => ({ operations: [{}], blockers: [] });
  assert((await h.s.reviewData(h.stored)).blockers.some(value => /infrastructure/.test(value)));
  h.s.compare = async () => ({ operations: [], blockers: [] });
  h.metadata[listId][1].EnforceUniqueValues = false;
  assert((await h.s.reviewData(h.stored)).blockers.some(value => /unique/.test(value)));
  h.metadata[listId][1].EnforceUniqueValues = true;
  h.items[listId].push({ Id: 1, Code: 'US', __metadata: { etag: '"1"' } }, { Id: 2, Code: 'US', __metadata: { etag: '"1"' } });
  assert((await h.s.reviewData(h.stored)).blockers.some(value => /duplicated/.test(value)));
  assert.strictEqual(h.writes.length, 0);
});
test('data preflight and execution reject stale values, environment, confirmation and changed schema', async () => {
  const h = dataAdapterHarness(); const plan = await h.s.reviewData(h.stored);
  await rejects(() => h.s.deployData(h.stored, plan, false, 'wrong name', () => {}), /exact solution name/);
  const other = e.clone(plan); other.environment = 'Production';
  await rejects(() => h.s.deployData(h.stored, other, false, plan.solution.name, () => {}), /environment/);
  h.items[listId].push({ Id: 9, Code: 'US', Title: 'Concurrent insert', __metadata: { etag: '"1"' } });
  await rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /changed/);
  assert.strictEqual(h.writes.length, 0);
});
test('data deployment UI and execution accept a saved trailing-space name without requiring the space', async () => {
  const definition = dataDefinition(); definition.name += ' ';
  const h = dataAdapterHarness(definition); const plan = await h.s.reviewData(h.stored);
  const component = managerHarness(h.stored.definition, { environmentReady: true, environment: 'Dev' });
  component.state.stored = h.stored; component.state.dataReview = plan; component.state.dataReviewContext = component.dataContextKey(); component.state.dataAcknowledged = true;
  assert(!buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
  const report = await h.s.deployData(h.stored, plan, false, definition.name.trim(), () => {});
  assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.writes.length, 1);
  assert.strictEqual(h.stored.definition.name, definition.name);
});
test('Production excludes Dev/Test samples and requires separate approval for deliberately included samples', async () => {
  const definition = dataDefinition(); const dataset = definition.dataSets[0];
  dataset.purpose = 'sample'; dataset.environments = ['Dev', 'Test'];
  const excluded = dataAdapterHarness(definition, 'Production');
  const excludedPlan = await excluded.s.reviewData(excluded.stored);
  assert.strictEqual(excludedPlan.operations.length, 0); assert.strictEqual(excludedPlan.excluded[0], 'Countries');
  dataset.environments.push('Production'); const h = dataAdapterHarness(definition, 'Production'); const plan = await h.s.reviewData(h.stored);
  assert.strictEqual(plan.productionSamples, true);
  await rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /separate explicit approval/);
  assert.strictEqual(h.writes.length, 0);
  await h.s.deployData(h.stored, plan, true, plan.solution.name, () => {});
  assert.strictEqual(h.writes.length, 1);
});
test('data failures retain locks and uncertain journals; recovery and re-review can safely retry', async () => {
  const h = dataAdapterHarness(); const plan = await h.s.reviewData(h.stored); h.s.failWrite = true;
  await rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /Run lock retained/);
  assert.strictEqual(h.s.lock, true);
  assert.strictEqual(h.reports[h.reports.length - 1].operations[0].status, 'Uncertain');
  h.s.lock = false; h.s.failWrite = false;
  await h.s.deployData(h.stored, await h.s.reviewData(h.stored), false, plan.solution.name, () => {});
  assert.strictEqual(h.items[listId].length, 1);
});
test('data concurrency changes immediately before execution fail without overwriting the changed item', async () => {
  const h = dataAdapterHarness(); const plan = await h.s.reviewData(h.stored);
  const execute = h.s.executeDataRow.bind(h.s);
  h.s.executeDataRow = async (...args) => {
    h.items[listId].push({ Id: 8, Code: 'US', Title: 'Concurrent', __metadata: { etag: '"8"' } });
    return execute(...args);
  };
  await rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /changed after review/);
  assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.items[listId][0].Title, 'Concurrent');
});
test('data required-field conflicts block before writes and optional JSON null clears roundtrip', async () => {
  const h = dataAdapterHarness(); delete h.definition.dataSets[0].rows[0].values.$title;
  assert((await h.s.reviewData(h.stored)).blockers.some(value => /required/.test(value)));
  h.definition.dataSets[0].rows[0].values.$title = 'US';
  h.definition.dataSets[0].rows[0].values.memo = null;
  const plan = await h.s.reviewData(h.stored);
  await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.writes[0].body.Memo, null);
});
test('record capture is explicit and bounded, converts lookup IDs to portable keys and drops audit metadata', async () => {
  const h = dataAdapterHarness(dataDefinition(true)); const stateList = h.stored.bindings[1].listId;
  h.items[listId].push({ Id: 7, Code: 'US', Title: 'United States', Active: false, AuthorId: 99, __metadata: { etag: '"1"' } });
  h.items[stateList].push({ Id: 8, Code: 'NY', Title: 'New York', CountryId: 7, __metadata: { etag: '"1"' } });
  const candidates = await h.s.browseDataItems(h.stored, h.definition, 'states');
  assert.strictEqual(candidates[0].id, 8);
  await rejects(() => h.s.captureDataRows(h.stored, h.definition, 'states', []), /Explicitly select/);
  const rows = await h.s.captureDataRows(h.stored, h.definition, 'states', [8]);
  assert.strictEqual(rows[0].values.country, 'US');
  assert(!JSON.stringify(rows).includes('Author')); assert(!JSON.stringify(rows).includes('CountryId'));
  assert.strictEqual(h.writes.length, 0);
});
test('environment registration is immutable, checks shared storage and permits old unset instances without data writes', async () => {
  let record; let created = 0;
  const s = new SharePointStore({}, target, 'SIM', 'SIMDefinitions', false, 'Dev');
  s.libraryUrl = '/sites/test/SIMDefinitions'; s.preflight = async () => {}; s.connect = async () => true;
  s.collection = async () => record ? [{ Name: 'manager-environment.json' }] : [];
  s.request = async () => record;
  s.writeFile = async (url, value, etag) => { assert.strictEqual(etag, ''); created++; record = value; };
  assert.strictEqual(await s.checkEnvironment(false), false);
  await rejects(() => s.checkEnvironment(true), /Confirm/);
  await s.configureEnvironment(); assert.strictEqual(created, 1); assert.strictEqual(s.environmentReady, true);
  await s.configureEnvironment(); assert.strictEqual(created, 1);
  const other = new SharePointStore({}, target, 'SIM', 'SIMDefinitions', false, 'Production');
  other.collection = s.collection; other.request = s.request; other.libraryUrl = s.libraryUrl;
  await rejects(() => other.checkEnvironment(true), /disagrees/);
  const old = store(); assert.strictEqual(await old.checkEnvironment(false), false);
  await rejects(() => old.checkEnvironment(true), /Select and confirm/);
});
test('environment property changes recreate the Manager and property-pane guards cover environment setup', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  webpart.render(); const initial = renderedElement;
  webpart.properties.environmentType = 'Dev'; webpart.render();
  assert.notStrictEqual(renderedElement.key, initial.key);
  assert.strictEqual(renderedElement.props.store.environment, 'Dev');
  renderedElement.props.onSetupStateChanged({ busy: false, dirty: true, connected: true, locked: false, canRepairCreation: false });
  const fields = webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, group) => all.concat(group.groupFields), []);
  for (const name of ['environmentType', 'confirmEnvironment']) { assert(fields.filter(field => field.targetProperty === name)[0].properties.disabled); }
});
test('Data UI reviews asynchronous file mapping before staging and preserves selected-record capture', async () => {
  const definition = dataDefinition();
  const component = managerHarness(definition, { captureDataRows: async () => [{ id: 'ca', values: { code: 'CA', '$title': 'Canada' } }] });
  component.state.stored = savedDefinition(definition); component.state.dataSetId = 'countries';
  component.readTextFile = async () => 'Code,Title,Active\nUS,Updated Name,false\n';
  await component.perform(async () => component.importData({ name: 'rows.csv', size: 50 }, false, definition.dataSets[0]));
  assert(component.state.dataImport); assert.strictEqual(component.dirty(), false);
  const Dialog = load('components/DataImportDialog').DataImportDialog;
  const dialog = new Dialog(component.renderDataImportDialog().props);
  buttonByLabel(dialog.render(), uiStrings.DataImportCommit).props.onClick();
  assert.strictEqual(component.state.dataImport, undefined);
  assert.strictEqual(component.state.error, ''); assert.strictEqual(component.state.design.dataSets[0].rows[0].values.$title, 'Updated Name');
  assert.strictEqual(component.dirty(), true); assert.strictEqual(component.state.design.dataSets[0].rows[0].values.active, false);
  component.state.dataSelection = [5]; component.state.dataCaptureOpen = true;
  component.state.dataCapture = { datasetId: 'countries', base: e.clone(component.state.design), context: component.dataContextKey(),
    review: { site: target, listId, listTitle: 'Countries', listUrl: '/Lists/Countries', reportedCount: 1, datasetCount: 1, datasetOnly: [],
      items: [{ id: 5, title: 'Canada', key: 'CA', status: 'New', row: { id: 'ca', values: { code: 'CA', '$title': 'Canada' } } }] } };
  await buttonByLabel(component.renderDataCaptureDialog(), uiStrings.DataCaptureSelected).props.onClick();
  assert.strictEqual(component.state.design.dataSets[0].rows.length, 2);
});
test('Data designer defaults sample data to Dev/Test and renders accessible buttons in all display modes', () => {
  const definition = dataDefinition(); const component = managerHarness(definition);
  component.state.dataSetId = 'countries';
  const Designer = load('components/DataDesigner').DataDesigner;
  const designer = new Designer({
    solution: definition, dataset: definition.dataSets[0], disabled: false, exportAllowed: true,
    onChange: dataset => { definition.dataSets[0] = dataset; designer.props.dataset = dataset; },
    onImport: () => {}, onExport: () => {}, renderButton: (...args) => component.button(...args)
  });
  designer.setState = update => { designer.state = Object.assign({}, designer.state, update); };
  const purpose = controlByLabel(designer.render(), uiStrings.DataPurpose, 'select');
  purpose.props.onChange({ currentTarget: { value: 'sample' } });
  assert.strictEqual(definition.dataSets[0].environments.join(), 'Dev,Test');
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const html = require('react-dom/server').renderToStaticMarkup(designer.render());
    assert(html.includes('aria-label="' + uiStrings.DataAddRow + '"'));
    assert(html.includes('aria-label="' + uiStrings.DataImportRows + '"'));
    assert(html.includes('type="file" hidden=""'));
  }
});
test('Data review UI gates Production sample writes and invalidates reviews after any draft change', async () => {
  const h = dataAdapterHarness(dataDefinition(), 'Production');
  h.definition.dataSets[0].purpose = 'sample';
  const component = managerHarness(h.stored.definition, { environmentReady: true, environment: 'Production', reviewData: value => h.s.reviewData(value) });
  component.state.stored = h.stored;
  await buttonByLabel(component.renderData(), uiStrings.DataReview).props.onClick();
  const dataHtml = htmlOf(require('react').createElement('div', undefined, component.renderDataReviewDialog().props.children));
  assert(!dataHtml.includes('class="sim-required-name"'));
  assert(dataHtml.includes(uiStrings.DataConfirmReviewed));
  assert(dataHtml.includes(uiStrings.NoBlockers)); assert(!dataHtml.includes('class="sim-error"'));
  component.state.dataAcknowledged = true;
  assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
  component.state.productionSamplesApproved = true;
  assert(!buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
  component.change(next => next.notes = 'Changed');
  assert.strictEqual(component.state.dataReview, undefined);
});
test('page inventory reports actual per-instance binding evidence instead of every captured candidate resource', () => {
  const definition = dataDefinition(true); const registration = portablePageDefinition().pages[0];
  registration.snapshot.resources = [
    { resourceId: 'requests', listId, url: '/sites/source/Lists/Countries', views: { view: viewId } },
    { resourceId: 'states', listId: fieldId, url: '/sites/source/Lists/States', views: {} }
  ];
  registration.canvas = [1, 2].map(index => '<div data-sp-webpartdata="' + e.xml(JSON.stringify({
    id: pageComponent, instanceId: 'instance-' + index, title: 'Control ' + index, dataVersion: '1.0',
    properties: index === 1 ? { listId, viewId } : { listId: fieldId, remoteListUrl: 'https://other.example/Lists/Other', unknownListId: sourceWebId }
  })) + '"></div>').join('');
  const inventory = pp.pageInventory(registration, definition);
  assert.strictEqual(inventory.length, 2); assert.strictEqual(inventory[0].instanceId, 'instance-1');
  assert(inventory[0].references.every(reference => reference.title !== 'States'));
  assert(inventory[1].references.some(reference => reference.status === 'External'));
  assert(inventory[1].references.some(reference => reference.status === 'Unresolved'));
});
test('page inventory leaves undiscoverable controls honest and never treats unused bindings as usage', () => {
  const definition = dataDefinition(); const registration = portablePageDefinition().pages[0];
  registration.snapshot.resources = [{ resourceId: 'requests', listId, url: '/sites/source/Lists/Countries', views: {} }];
  assert.strictEqual(pp.pageInventory(registration, definition)[0].references.length, 0);
});
test('malformed inventory markup surfaces a local error instead of crashing the registered-pages UI', () => {
  const definition = portablePageDefinition(); definition.pages[0].canvas = '<div data-sp-webpartdata="not-json"></div>';
  const component = managerHarness(definition);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPages());
  assert(html.includes(uiStrings.PageInventoryFailed)); assert(html.includes(uiStrings.Pages));
});
test('nonfinite JSON numbers are rejected before row merging can coerce them into clears', () => {
  const definition = dataDefinition();
  assert.throws(() => data.importDataRows('[{"Code":"US","Rank":1e999}]', false, definition, definition.dataSets[0]), /finite number/);
  assert.throws(() => data.importDataRows('[{"Code":"US","Active":null}]', false, definition, definition.dataSets[0]), /true or false/);
});
test('data normalization makes empty SharePoint text/multichoice values idempotent without conflating false and zero', () => {
  assert.strictEqual(data.normalizedDataValue(null, field('Text')), data.normalizedDataValue('', field('Text')));
  assert.strictEqual(data.normalizedDataValue(null, field('Tags', 'MultiChoice')), data.normalizedDataValue([], field('Tags', 'MultiChoice')));
  assert.notStrictEqual(data.normalizedDataValue(false, field('Active', 'Boolean')), data.normalizedDataValue(null, field('Active', 'Boolean')));
  assert.notStrictEqual(data.normalizedDataValue(0, field('Rank', 'Number')), data.normalizedDataValue(null, field('Rank', 'Number')));
});
test('data deployment stops schema drift between dependent writes and retains the partial journal', async () => {
  const h = dataAdapterHarness(dataDefinition(true)); const plan = await h.s.reviewData(h.stored);
  const execute = h.s.executeDataRow.bind(h.s);
  h.s.executeDataRow = async (...args) => {
    await execute(...args);
    h.metadata[h.stored.bindings[1].listId][1].EnforceUniqueValues = false;
  };
  await rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /Run lock retained/);
  const report = h.reports[h.reports.length - 1];
  assert.strictEqual(report.operations[0].status, 'Succeeded'); assert.strictEqual(report.operations[1].status, 'Pending');
  assert.strictEqual(h.writes.length, 1); assert.strictEqual(h.s.lock, true);
});
test('optional multichoice clears use SharePoint collection payloads and verify without repeated updates', async () => {
  const h = dataAdapterHarness(); h.definition.dataSets[0].rows[0].values.tags = null;
  h.items[listId].push({ Id: 1, Code: 'US', Title: 'United States', Active: true, Tags: { results: ['One'] }, __metadata: { etag: '"1"' } });
  const plan = await h.s.reviewData(h.stored);
  await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
  assert.strictEqual(h.writes[0].body.Tags.results.length, 0);
  assert.strictEqual((await h.s.reviewData(h.stored)).operations[0].action, 'Skip');
});
test('data-row export requires the sensitive-content acknowledgement and import review lists all dataset audiences', () => {
  const definition = dataDefinition(); const component = managerHarness(definition); component.state.dataSetId = 'countries';
  const designerElement = require('react').Children.toArray(component.renderData().props.children).filter(element => element && element.type === 'div')
    .map(element => require('react').Children.toArray(element.props.children)).reduce((left, right) => left.concat(right), [])
    .filter(element => element && element.type === load('components/DataDesigner').DataDesigner)[0];
  assert(designerElement); const designer = new (load('components/DataDesigner').DataDesigner)(designerElement.props);
  assert(!buttonByLabel(designer.render(), uiStrings.DataExportRows).props.disabled);
  buttonByLabel(designer.render(), uiStrings.DataExportRows).props.onClick();
  assert(buttonByLabel(component.renderDatasetExportDialog(), uiStrings.DataExportRows).props.disabled);
  component.state.pendingPackage = { solution: definition, contents: [] };
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPackageReview());
  assert(html.includes(uiStrings.DataPackageWarning)); assert(html.includes('Countries')); assert(html.includes('Production'));
});

function inventoryControl(registration, properties, title = 'SPS Calendar') {
  registration.canvas = '<div data-sp-webpartdata="' + e.xml(JSON.stringify({
    id: pageComponent, instanceId: 'calendar-instance', title, dataVersion: '1.0', properties
  })) + '"></div>';
}
test('page inventory and portable markup exclude the SharePoint Title Area in layout and canvas', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  const banner = { id: 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788', title: 'Banner', dataVersion: '1.7', properties: {} };
  registration.snapshot.layout = JSON.stringify([banner]); registration.componentIds.push(banner.id);
  assert.strictEqual(pp.pageMarkup(registration.canvas, registration.snapshot.layout).controls.length, 1);
  assert.strictEqual(pp.pageMarkup(registration.canvas, registration.snapshot.layout).layout, '');
  const inventory = pp.pageInventory(registration, definition);
  assert.strictEqual(inventory.length, 1); assert.strictEqual(inventory[0].title, 'Example Control');
  registration.canvas = ''; assert.strictEqual(pp.pageInventory(registration, definition).length, 0);
});
test('Banner inside CanvasContent1 is excluded by component identity with its wrapper and references', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  const original = registration.canvas;
  const banner = { id: 'CBE7B0A9-3504-44DD-A3A3-0E5CACD07788', title: 'Banner', dataVersion: '1.7',
    properties: { imageSource: '/sites/source/SiteAssets/title-only.png', authorId: 87 } };
  registration.canvas = '<div data-sp-canvascontrol="" data-sp-controldata="header"><div data-sp-webpartdata="' +
    e.xml(JSON.stringify(banner)) + '"><img src="/sites/source/SiteAssets/title-only.png" /></div></div>' +
    '<div data-sp-canvascontrol="" data-sp-controldata="content">' + original + '<p>Keep this text.</p></div>';
  registration.componentIds.push(banner.id);
  const markup = pp.pageMarkup(registration.canvas);
  assert.strictEqual(markup.controls.length, 1);
  assert.strictEqual(pp.pageInventory(registration, definition).length, 1);
  assert(!markup.canvas.includes('title-only.png')); assert(!markup.canvas.includes('CBE7B0A9'));
  assert(!markup.canvas.includes('data-sp-controldata="header"'));
  assert(markup.canvas.includes('Keep this text.')); assert(markup.canvas.includes('data-sp-controldata="content"'));
  assert(!markup.references.some(reference => reference.includes('title-only.png')));
  const issues = [];
  const values = pp.pageValues(registration, definition, [], 'https://farm.example/sites/test', sourceWebId, sourceSiteId, issues);
  assert.strictEqual(issues.length, 0); assert(!values.CanvasContent1.includes('title-only.png'));
  assert(values.CanvasContent1.includes('Keep this text.'));
});
test('real content controls named Banner remain and marked application customizers do not', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  inventoryControl(registration, { imageSource: '/sites/source/SiteAssets/content.png' }, 'Banner');
  const extension = { id: '6fad0110-ac0c-46b4-a16b-337c1c6df3c4', title: 'Site Header',
    componentType: 'Extension', extensionType: 'ApplicationCustomizer', properties: { imageSource: '/sites/source/SiteAssets/chrome.png' } };
  registration.canvas += '<div data-sp-webpartdata="' + e.xml(JSON.stringify(extension)) + '"></div>';
  const markup = pp.pageMarkup(registration.canvas);
  assert.strictEqual(markup.controls.length, 1); assert.strictEqual(markup.controls[0].title, 'Banner');
  assert(markup.references.some(reference => reference.includes('content.png')));
  assert(!markup.references.some(reference => reference.includes('chrome.png')));
  assert.strictEqual(pp.pageInventory(registration, definition)[0].title, 'Banner');
});
test('recapturing removes canvas and layout title regions from saved and exported page snapshots', async () => {
  const h = pageAdapterHarness(); const url = '/sites/test/SitePages/Home.aspx';
  const banner = { id: 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788', title: 'Banner',
    properties: { imageSource: '/sites/test/SiteAssets/header-only.png' } };
  h.files[url] = { item: { ...modernPageIdentity, Title: 'Content only', PageLayoutType: 'Article',
    CanvasContent1: '<div data-sp-webpartdata="' + e.xml(JSON.stringify(banner)) + '"></div>' + portablePageDefinition().pages[0].canvas,
    LayoutWebpartsContent: JSON.stringify([banner]), AuthorId: 87 }, checkout: 2, level: 2 };
  const definition = solution(); definition.resources = []; const uploads = [];
  const captured = await h.s.capturePage(url, definition, uploads);
  assert.strictEqual(captured.componentIds.join(), pageComponent);
  assert(!captured.canvas.includes(banner.id)); assert.strictEqual(captured.snapshot.layout, '');
  assert(!captured.snapshot.archive.includes(banner.id)); assert(!captured.snapshot.archive.includes('header-only.png'));
  assert.strictEqual(JSON.parse(captured.snapshot.archive).AuthorId, 87);
  assert.strictEqual(captured.snapshot.assets.length, 0); assert.strictEqual(uploads.length, 0);
  definition.pages = [captured]; e.validateSolution(definition);
  const transferred = await packages.importPackage(await packages.exportPackage({ solution: definition, contents: uploads }));
  assert(!transferred.solution.pages[0].canvas.includes(banner.id));
  assert.strictEqual(pp.pageInventory(transferred.solution.pages[0], transferred.solution).length, 1);
  h.stored.definition.pages[0].canvas = h.files[url].item.CanvasContent1;
  h.stored.definition.pages[0].snapshot.layout = JSON.stringify([banner]);
  h.stored.definition.pages[0].componentIds.push(banner.id);
  const plan = await h.s.validatePages(h.stored.definition);
  assert.strictEqual(plan.controls.length, 1);
  assert(!plan.blockers.some(issue => /inventory|missing or unverifiable control/.test(issue)));
  h.release.pages = e.clone(h.stored.definition.pages);
  const review = await h.s.reviewPages(h.stored);
  assert.strictEqual(review.blockers.length, 0, review.blockers.join('\n'));
  const report = await h.s.deployPages(h.stored, review, false, review.solution.name, () => {});
  assert.strictEqual(report.status, 'Succeeded');
  const deployed = h.files[review.pages[0].url].item;
  assert(!deployed.CanvasContent1.includes(banner.id));
  assert.strictEqual(deployed.LayoutWebpartsContent, '');
});
test('calendar display modes are not list dependencies and unregistered list names remain visible', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  inventoryControl(registration, {
    dataSources: [{ listName: 'Another One' }, { listName: 'Events' }],
    defaultView: 'dayGridMonth', viewName: 'dayGridWeek', viewId: 'listWeek', calendarHeight: 600
  });
  const references = pp.pageInventory(registration, definition)[0].references;
  assert.strictEqual(references.length, 2);
  assert.strictEqual(references.map(reference => reference.configured).join(), 'Another One,Events');
  assert(references.every(reference => reference.status === 'Unresolved' && !reference.title));
});
test('plain list names match current solution targets with explicitly unverified name status', () => {
  const definition = dataDefinition(true); definition.resources[0].name = 'Countries';
  const registration = portablePageDefinition().pages[0];
  inventoryControl(registration, { dataSources: [{ listName: 'countries' }, { listName: 'WFM States' }] });
  const references = pp.pageInventory(registration, definition)[0].references;
  assert.strictEqual(references[0].title, 'WFM Countries'); assert.strictEqual(references[1].title, 'WFM States');
  assert(references.every(reference => reference.status === 'NameMatch'));
});
test('external and nested web scopes do not falsely match same-named solution lists', () => {
  const definition = dataDefinition(); definition.resources[0].name = 'Events';
  const registration = portablePageDefinition().pages[0];
  inventoryControl(registration, { webUrl: 'https://source.example/sites/other', dataSources: [
    { listName: 'Events' }, { listName: 'Events', siteUrl: registration.sourceWeb + '/' }
  ] });
  const references = pp.pageInventory(registration, definition)[0].references;
  assert.strictEqual(references.length, 2);
  assert.strictEqual(references[0].status, 'External'); assert.strictEqual(references[0].title, '');
  assert.strictEqual(references[1].status, 'NameMatch');
});
test('malformed or conflicting configured webs surface inspection issues and prevent name-only matches', () => {
  const definition = dataDefinition(); definition.resources[0].name = 'Events';
  const registration = portablePageDefinition().pages[0];
  for (const properties of [
    { listName: 'Events', webUrl: 'javascript:alert(1)' },
    { listName: 'Events', webUrl: registration.sourceWeb, siteUrl: 'https://source.example/sites/other' }
  ]) {
    inventoryControl(registration, properties);
    const inventory = pp.pageInventory(registration, definition)[0];
    assert(inventory.issues.length); assert.strictEqual(inventory.references[0].status, 'Unresolved');
  }
});
test('multiple name and GUID hints for one solution list collapse into one row with preserved technical evidence', () => {
  const definition = dataDefinition(); definition.resources[0].name = 'Countries';
  const registration = portablePageDefinition().pages[0];
  registration.snapshot.resources = [{ resourceId: 'requests', listId, url: '/sites/source/Lists/Countries', views: { view: viewId } }];
  inventoryControl(registration, { listName: 'Countries', listId, viewId });
  const references = pp.pageInventory(registration, definition)[0].references;
  assert.strictEqual(references.length, 1); assert.strictEqual(references[0].status, 'Confirmed');
  assert.strictEqual(references[0].evidence.length, 3); assert.strictEqual(references[0].title, 'WFM Countries');
});
test('deleted solution resources are not reported as current solution targets from stale captured bindings', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  registration.snapshot.resources = [{ resourceId: 'removed-resource', listId, url: '/sites/source/Lists/Removed', views: {} }];
  inventoryControl(registration, { listId });
  const reference = pp.pageInventory(registration, definition)[0].references[0];
  assert.strictEqual(reference.status, 'Unresolved'); assert.strictEqual(reference.title, '');
});
test('inventory groups each control collapsed by default with clear solution membership labels and nested technical details', () => {
  const definition = dataDefinition(); const registration = portablePageDefinition().pages[0];
  inventoryControl(registration, { listName: 'Events', defaultView: 'dayGridMonth' });
  definition.pages = [registration];
  const component = managerHarness(definition);
  const html = require('react-dom/server').renderToStaticMarkup(component.renderPageInventory(registration));
  const document = new DOMParser().parseFromString('<html><body>' + html + '</body></html>', 'text/html');
  const groups = Array.from(document.getElementsByTagName('details')).filter(node => node.getAttribute('class') === 'sim-control-inventory');
  assert.strictEqual(groups.length, 1); assert(!groups[0].hasAttribute('open'));
  assert.strictEqual(groups[0].firstChild.tagName, 'summary');
  assert(html.includes(uiStrings.PageConfiguredList)); assert(html.includes(uiStrings.PageSolutionTarget)); assert(html.includes(uiStrings.PageStatusInSolution));
  assert(html.includes(uiStrings.PageTechnicalDetails)); assert(html.includes('Events')); assert(!html.includes('dayGridMonth'));
  assert(html.includes(uiStrings.PageNoSolutionTarget)); assert(html.includes(uiStrings.PageReferenceUnresolved));
});

test('individual export shows only definition review and cannot enable solution-wide export', () => {
  const component = managerHarness(solution()); component.state.resourceId = 'requests';
  const html = require('react-dom/server').renderToStaticMarkup(component.renderResources());
  assert(html.includes(uiStrings.ResourceExportReview)); assert(html.includes(uiStrings.ResourceExportHelp));
  assert(!html.includes(uiStrings.ExportReview));
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(component.resourceExportReviewed(), true); assert.strictEqual(component.state.exportReviewed, false);
  assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.disabled, false);
  assert.strictEqual(buttonByLabel(component.renderAdvanced(), uiStrings.Export), undefined);
  assert.strictEqual(component.state.solutionExport, undefined);
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: false } });
  assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.disabled, true);
});
test('resource review follows exact definition content and resets on selection and save', async () => {
  const definition = solution(); const second = e.clone(definition.resources[0]); second.id = 'second'; second.name = 'Second'; second.url = 'Lists/Second';
  definition.resources.push(second);
  const component = managerHarness(definition); component.state.resourceId = 'requests';
  const review = () => controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  review(); component.change(value => { value.notes = 'Unrelated solution notes'; });
  assert.strictEqual(component.resourceExportReviewed(), true);
  component.changeResource(value => { value.description = 'Updated definition'; });
  assert.strictEqual(component.resourceExportReviewed(), false);
  assert.strictEqual(controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.checked, false);
  review(); await component.selectResource('second'); assert.strictEqual(component.resourceExportReviewed(), false);
  await component.selectResource('requests'); assert.strictEqual(component.resourceExportReviewed(), false);
  review(); await component.setStored(savedDefinition(component.state.design), '');
  assert.strictEqual(component.resourceExportReviewed(), false);
  review(); component.state.design.id = e.newId(); assert.strictEqual(component.resourceExportReviewed(), false);
});
test('resource download enforces its own review and exact payload rather than the shared acknowledgement', () => {
  const component = managerHarness(solution()); component.state.resourceId = 'requests'; component.state.exportReviewed = true;
  assert.throws(() => component.download('requests.json', component.resource(), true), error => error.message === uiStrings.ResourceExportHelp);
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  component.state.exportReviewed = false;
  assert.throws(() => component.download('solution.json', component.state.design), error => error.message === uiStrings.ExportReview);
  const changed = e.clone(component.resource()); changed.description = 'Not reviewed';
  assert.throws(() => component.download('requests.json', changed, true), error => error.message === uiStrings.ResourceExportHelp);
});
test('selected definition exports before saving or provisioning despite unrelated incomplete resources and tabs', async () => {
  const definition = solution(); const other = e.blankResource(); other.id = 'incomplete'; other.name = ''; other.url = 'Lists/Incomplete';
  definition.resources.push(other); definition.documents = [{ name: 'Incomplete document' }]; definition.dataSets = [{ name: 'Incomplete dataset' }];
  const component = managerHarness(definition); component.state.resourceId = 'requests';
  const downloads = []; component.download = (name, value, resourceOnly) => downloads.push({ name, value: e.clone(value), resourceOnly });
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  assert.strictEqual(component.state.stored, undefined);
  await buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.onClick();
  assert.strictEqual(component.state.error, ''); assert.strictEqual(downloads.length, 1);
  assert.strictEqual(downloads[0].name, 'Requests.json'); assert.strictEqual(downloads[0].resourceOnly, true);
  assert(e.equal(downloads[0].value, e.resourceExportDefinition(definition, definition.resources[0])));
  assert.strictEqual(downloads[0].value.url, 'Lists/Requests');
  assert.strictEqual(definition.resources[0].url, 'Lists/WFMRequests');
  assert.strictEqual(downloads[0].value.documents, undefined); assert.strictEqual(downloads[0].value.dataSets, undefined);
  component.changeResource(value => { value.name = ''; });
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  await buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.onClick();
  assert.strictEqual(downloads.length, 1); assert(/Resource name/.test(component.state.error));
});
test('resource export filenames exclude solution markers without changing internal identities', () => {
  const definition = solution(); const resource = definition.resources[0]; resource.id = e.newId(); resource.name = 'Hiring Cycles';
  definition.abbreviation = 'CSH';
  assert.strictEqual(e.resourceExportFileName(resource), 'Hiring Cycles.json');
  definition.naming = 'suffix';
  assert.strictEqual(e.resourceExportFileName(resource), 'Hiring Cycles.json');
  const imported = e.parseResource(JSON.stringify(resource));
  assert.strictEqual(imported.id, resource.id); assert.strictEqual(imported.name, resource.name);
  assert(!e.resourceExportFileName(resource).includes(resource.id));
});
test('resource export filenames remove unsafe path characters and bound length while preserving readable Unicode', () => {
  const definition = solution(); const resource = definition.resources[0];
  resource.name = '  Hiring / Cycles: "Review"\\2026?*<>|.  ';
  const filename = e.resourceExportFileName(resource);
  assert(filename.startsWith('Hiring')); assert(filename.endsWith('.json'));
  assert(!/[<>:"/\\|?*\u0000-\u001f]/.test(filename));
  assert(!/[. ]\.json$/.test(filename));
  resource.name = '\u00c9quipe \u65e5\u672c\u8a9e'; assert.strictEqual(e.resourceExportFileName(resource), '\u00c9quipe \u65e5\u672c\u8a9e.json');
  definition.abbreviation = ''; resource.name = 'a'.repeat(119) + '\ud83d\ude00tail';
  const bounded = e.resourceExportFileName(resource);
  assert(bounded.length <= 128); assert(!/[\uD800-\uDBFF]\.json$/.test(bounded));
  resource.name = 'a'.repeat(119) + ' .tail';
  assert(!/[. ]\.json$/.test(e.resourceExportFileName(resource)));
  resource.name = '...'; assert.strictEqual(e.resourceExportFileName(resource), 'list-definition.json');
  for (const reserved of ['CON', 'con.txt', 'PRN', 'AUX', 'NUL', 'COM1', 'LPT9']) {
    resource.name = reserved; assert.strictEqual(e.resourceExportFileName(resource), 'list-' + reserved + '.json');
  }
  resource.name = 'CON.' + 'x'.repeat(150); assert(e.resourceExportFileName(resource).length <= 128);
});
test('selected library export uses its human-readable title and preserves the original resource JSON', async () => {
  const definition = solution(); const resource = definition.resources[0];
  resource.id = e.newId(); resource.name = 'Evidence Library'; resource.kind = 'library'; resource.url = 'Evidence';
  const before = JSON.stringify(resource); const component = managerHarness(definition); component.state.resourceId = resource.id;
  const downloads = []; component.download = (name, value) => downloads.push({ name, json: JSON.stringify(value) });
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  await buttonByLabel(component.renderResources(), uiStrings.ExportResource).props.onClick();
  assert.strictEqual(component.state.error, ''); assert.strictEqual(downloads.length, 1);
  assert.strictEqual(downloads[0].name, 'Evidence Library.json'); assert.strictEqual(downloads[0].json, before);
  assert.strictEqual(e.parseResource(downloads[0].json).id, resource.id);
});
async function importIndividualDefinition(component, definition) {
  const json = JSON.stringify(definition);
  const perform = component.perform.bind(component);
  let pending;
  component.perform = action => { pending = perform(action); return pending; };
  component.readTextFile = async () => json;
  const input = { files: [{ size: Buffer.byteLength(json) }], value: 'selected.json' };
  try {
    component.readUpload({ currentTarget: input }, true);
    await pending;
  } finally { component.perform = perform; }
  assert.strictEqual(input.value, '');
}
test('individual export strips URL markers for lists/libraries without changing source schemas or unrelated text', () => {
  for (const naming of ['prefix', 'suffix']) {
    for (const kind of ['list', 'library']) {
      const source = solution(); source.abbreviation = 'CSH'; source.naming = naming;
      const resource = source.resources[0]; resource.kind = kind; resource.name = 'Hiring Cycles';
      resource.url = e.suggestedResourceUrl(source, resource);
      resource.description = 'CSH reference text'; const text = field('Status'); text.defaultValue = 'CSH draft'; resource.fields = [text];
      resource.views = [{ id: 'all', title: 'CSH All', fields: ['ID', 'Status'], rowLimit: 100, query: '' }];
      const before = JSON.stringify(source); const exported = e.resourceExportDefinition(source, resource);
      assert.strictEqual(exported.url, kind === 'list' ? 'Lists/HiringCycles' : 'HiringCycles');
      assert.strictEqual(e.resourceExportFileName(exported), 'Hiring Cycles.json');
      assert.strictEqual(exported.name, 'Hiring Cycles'); assert.strictEqual(exported.id, resource.id);
      assert(e.equal(exported.fields, resource.fields)); assert(e.equal(exported.views, resource.views));
      assert.strictEqual(exported.description, 'CSH reference text'); assert.strictEqual(JSON.stringify(source), before);
      e.validateResource(exported);
    }
  }
});
test('portable URL formatting keeps custom stems, real base-name acronyms and valid protected/numeric URL forms', () => {
  const source = solution(); source.abbreviation = 'CSH'; const resource = source.resources[0];
  resource.name = 'CSH Notes'; resource.url = 'Lists/CSHCSHNotes';
  assert.strictEqual(e.resourceExportDefinition(source, resource).url, 'Lists/CSHNotes');
  assert.strictEqual(e.resourceExportFileName(resource), 'CSH Notes.json');
  resource.url = 'Lists/CustomNotes'; assert.strictEqual(e.resourceExportDefinition(source, resource).url, 'Lists/CustomNotes');
  resource.url = 'Lists/CSH2026Notes'; assert.strictEqual(e.resourceExportDefinition(source, resource).url, 'Lists/list_2026Notes');
  resource.url = 'Lists/CSH'; assert.strictEqual(e.resourceExportDefinition(source, resource).url, 'Lists/list_');
  resource.kind = 'library'; resource.url = 'CSHDocuments';
  assert.strictEqual(e.resourceExportDefinition(source, resource).url, 'library_Documents');
  resource.url = 'CSH' + '1'.repeat(97);
  const portable = e.resourceExportDefinition(source, resource); e.validateResource(portable); assert(portable.url.length <= 100);
});
test('individual imports rebase list/library URLs and titles to the receiving prefix or suffix solution', async () => {
  for (const naming of ['prefix', 'suffix']) {
    for (const kind of ['list', 'library']) {
      const source = solution(); source.abbreviation = 'CSH'; source.naming = naming === 'prefix' ? 'suffix' : 'prefix';
      const resource = source.resources[0]; resource.kind = kind; resource.name = 'Hiring Cycles'; resource.url = e.suggestedResourceUrl(source, resource);
      resource.fields = [field('Status')];
      const portable = e.resourceExportDefinition(source, resource);
      const target = e.blankSolution(); target.name = 'Human Resources'; target.abbreviation = 'HR'; target.naming = naming;
      const component = managerHarness(target); component.state.exportReviewed = true;
      component.state.plan = {}; component.state.pageValidation = {}; component.state.dataReview = {};
      await importIndividualDefinition(component, portable);
      assert.strictEqual(component.state.error, ''); assert.strictEqual(component.state.design.resources.length, 1);
      const imported = component.resource(); assert.strictEqual(imported.id, resource.id); assert(e.equal(imported.fields, resource.fields));
      const stem = naming === 'prefix' ? 'HRHiringCycles' : 'HiringCyclesHR';
      assert.strictEqual(imported.url, (kind === 'list' ? 'Lists/' : '') + stem);
      assert.strictEqual(e.resourceTitle(target, imported), naming === 'prefix' ? 'HR Hiring Cycles' : 'Hiring Cycles HR');
      assert.strictEqual(component.state.stored, undefined); assert.strictEqual(component.state.exportReviewed, false);
      assert.strictEqual(component.state.resourceExportReview, undefined); assert.strictEqual(component.state.plan, undefined);
      assert.strictEqual(component.state.pageValidation, undefined); assert.strictEqual(component.state.dataReview, undefined);
    }
  }
});
test('legacy individual exports rebase source URLs and update unprovisioned resources instead of retaining old markers', async () => {
  const target = solution(); target.abbreviation = 'HR';
  const source = e.clone(target.resources[0]); source.name = 'Hiring Cycles'; source.url = 'Lists/CSHHiringCycles';
  const component = managerHarness(target);
  await importIndividualDefinition(component, source);
  assert(component.state.resourceTransfer.conflict);
  component.commitResourceTransfer('update');
  assert.strictEqual(component.state.error, ''); assert.strictEqual(component.state.design.resources.length, 1);
  assert.strictEqual(component.resource().url, 'Lists/HRHiringCycles');
  assert.strictEqual(component.resource().id, source.id);
});
test('bound individual import preserves destination URL and bindings and refuses list/library type changes', async () => {
  const target = solution(); target.abbreviation = 'HR'; target.resources[0].url = 'Lists/ImmutableTarget';
  const stored = savedDefinition(target); stored.bindings = [binding()]; stored.bindings[0].url = 'Lists/ImmutableTarget';
  const component = managerHarness(target); component.state.stored = stored;
  const beforeStored = JSON.stringify(stored); const incoming = e.clone(target.resources[0]); incoming.url = 'Lists/CSHRequests';
  incoming.description = 'Updated design'; await importIndividualDefinition(component, incoming);
  assert(component.state.resourceTransfer.conflict); component.commitResourceTransfer('update');
  assert.strictEqual(component.state.error, ''); assert.strictEqual(component.resource().url, 'Lists/ImmutableTarget');
  assert.strictEqual(component.resource().description, 'Updated design'); assert.strictEqual(JSON.stringify(stored), beforeStored);
  const before = JSON.stringify(component.state.design); incoming.kind = 'library'; incoming.url = 'CSHRequests';
  await importIndividualDefinition(component, incoming);
  assert.throws(() => component.commitResourceTransfer('update'), /Import cannot change the type/);
  assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(JSON.stringify(stored), beforeStored);
});
test('individual import rejects destination collisions, unsupported generated URLs and missing lookups without changing the draft', async () => {
  for (const issue of ['collision', 'url', 'lookup']) {
    const target = solution(); target.abbreviation = 'HR'; target.resources[0].url = 'Lists/HRRequests';
    const incoming = e.clone(target.resources[0]); incoming.id = 'incoming'; incoming.url = 'Lists/CSHRequests';
    if (issue === 'url') { incoming.name = 'Hiring / Cycles'; }
    if (issue === 'lookup') {
      incoming.name = 'Dependent'; const lookup = field('Parent', 'Lookup'); lookup.lookupResourceId = 'absent'; lookup.lookupField = 'Title'; incoming.fields = [lookup];
    }
    const component = managerHarness(target); const before = JSON.stringify(target);
    await importIndividualDefinition(component, incoming);
    if (issue === 'collision') {
      assert(component.state.resourceTransfer); assert.strictEqual(component.state.resourceTransfer.conflict, false);
      assert.throws(() => component.commitResourceTransfer('copy', 'Requests', 'Lists/HRRequests'), /already exists/);
    } else {
      assert(new RegExp(issue === 'url' ? 'Resource URL' : 'Lookup target').test(component.state.error), component.state.error);
    }
    assert.strictEqual(JSON.stringify(component.state.design), before); assert.strictEqual(component.state.busy, false);
  }
});
test('resource review accepts only the normalized portable payload and rejects source-decorated payloads', () => {
  const definition = solution(); const component = managerHarness(definition); component.state.resourceId = 'requests';
  controlByLabel(component.renderResources(), uiStrings.ResourceExportReview).props.onChange({ currentTarget: { checked: true } });
  assert.throws(() => component.download('Requests.json', component.resource(), true), error => error.message === uiStrings.ResourceExportHelp);
});
function resourceTransferDialog(component) {
  const pending = component.state.resourceTransfer;
  const Dialog = load('components/ResourceTransferDialog').ResourceTransferDialog;
  const dialog = new Dialog({ solution: component.state.design, source: pending.source, conflict: pending.conflict, disabled: false,
    onApply: (action, name, url) => component.commitResourceTransfer(action, name, url),
    onCancel: () => component.closeResourceTransfer(), renderButton: component.button.bind(component) });
  dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); };
  return dialog;
}
test('copy names avoid case-insensitive name/URL collisions, number copies and stay within display limits', () => {
  const definition = solution(); const resource = definition.resources[0]; resource.name = 'Hiring Cycles';
  assert.strictEqual(e.suggestedResourceCopyName(definition, resource, 'Copy'), 'Hiring Cycles Copy');
  const first = e.clone(resource); first.id = 'first'; first.name = 'Hiring Cycles Copy'; first.url = 'Lists/First'; definition.resources.push(first);
  const second = e.clone(resource); second.id = 'second'; second.name = 'Different Name'; second.url = 'lists/wfmhiringcyclescopy2';
  definition.resources.push(second);
  assert.strictEqual(e.suggestedResourceCopyName(definition, resource, 'Copy'), 'Hiring Cycles Copy 3');
  resource.name = 'A'.repeat(100); assert(e.suggestedResourceCopyName(definition, resource, 'Copy').length <= 100);
});
test('copying regenerates every schema identity, remaps self lookups and preserves external lookups/internal names/CAML', () => {
  const definition = solution(); const resource = definition.resources[0];
  const target = e.blankResource(); target.id = 'other'; target.name = 'Other'; target.url = 'Lists/Other'; definition.resources.push(target);
  const self = field('Parent', 'Lookup'); self.lookupResourceId = resource.id; self.lookupField = 'Title';
  const external = field('Other', 'Lookup'); external.lookupResourceId = target.id; external.lookupField = 'Title';
  resource.fields = [field('Status'), self, external]; resource.builtInOverrides = [{ internalName: 'Title', title: 'Request Name' }];
  resource.views = [{ id: 'all', title: 'All', fields: ['ID', 'Status'], rowLimit: 100, query: '<OrderBy><FieldRef Name="Status"/></OrderBy>' }];
  const before = JSON.stringify(definition);
  const copy = e.copyResourceDefinition(definition, resource, 'Requests Copy', 'Lists/WFMRequestsCopy');
  assert.notStrictEqual(copy.id, resource.id);
  copy.fields.forEach((value, index) => {
    assert.notStrictEqual(value.id, resource.fields[index].id); assert.strictEqual(value.internalName, resource.fields[index].internalName);
  });
  assert.notStrictEqual(copy.views[0].id, resource.views[0].id); assert.strictEqual(copy.views[0].query, resource.views[0].query);
  assert.strictEqual(copy.fields[1].lookupResourceId, copy.id); assert.strictEqual(copy.fields[2].lookupResourceId, target.id);
  assert(e.equal(copy.builtInOverrides, resource.builtInOverrides)); assert.strictEqual(JSON.stringify(definition), before);
  definition.resources.push(copy); e.validateSolution(definition);
});
test('Duplicate Selected opens a draft-only copy dialog, supports cancel, edits names/URLs and avoids copying bindings or data', () => {
  const definition = dataDefinition(); const component = managerHarness(definition); component.state.resourceId = 'requests';
  component.state.stored = savedDefinition(definition); component.state.stored.bindings = [binding()];
  const before = JSON.stringify(definition); const stored = JSON.stringify(component.state.stored);
  buttonByLabel(component.renderResources(), uiStrings.ResourceDuplicateSelected).props.onClick();
  assert.strictEqual(component.editable(), false); assert.strictEqual(JSON.stringify(component.state.design), before);
  component.closeResourceTransfer(); assert.strictEqual(JSON.stringify(component.state.design), before);
  component.openResourceCopy(); const dialog = resourceTransferDialog(component);
  assert.strictEqual(dialog.state.name, 'Requests Copy');
  controlByLabel(dialog.render(), uiStrings.ResourceCopyName).props.onChange({ currentTarget: { value: 'Shared Countries' } });
  assert.strictEqual(dialog.state.url, 'Lists/WFMSharedCountries');
  controlByLabel(dialog.render(), uiStrings.ResourceCopyUrl).props.onChange({ currentTarget: { value: 'Lists/CustomCountries' } });
  controlByLabel(dialog.render(), uiStrings.ResourceCopyName).props.onChange({ currentTarget: { value: 'Reference Countries' } });
  assert.strictEqual(dialog.state.url, 'Lists/CustomCountries');
  buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
  assert.strictEqual(dialog.state.error, ''); assert.strictEqual(component.state.design.resources.length, 2);
  assert.strictEqual(component.resource().name, 'Reference Countries'); assert.strictEqual(component.resource().url, 'Lists/CustomCountries');
  assert.strictEqual(component.state.resourceTransfer, undefined); assert.strictEqual(component.state.design.dataSets.length, 1);
  assert.strictEqual(JSON.stringify(component.state.stored), stored); assert.strictEqual(JSON.stringify(component.state.design.resources[0]), JSON.stringify(definition.resources[0]));
});
test('same-ID import stages explicit choices without changing the draft and cancel preserves selections', async () => {
  const definition = solution(); const component = managerHarness(definition); component.state.resourceId = 'requests'; component.state.fieldId = 'chosen';
  const incoming = e.clone(definition.resources[0]); incoming.description = 'Incoming replacement'; const before = JSON.stringify(definition);
  await importIndividualDefinition(component, incoming);
  assert(component.state.resourceTransfer.conflict); assert.strictEqual(JSON.stringify(component.state.design), before);
  const dialog = resourceTransferDialog(component);
  assert(buttonByLabel(dialog.render(), uiStrings.ResourceUpdateExisting));
  assert(buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy));
  buttonByLabel(dialog.render(), uiStrings.ViewCancel).props.onClick();
  assert.strictEqual(component.state.resourceTransfer, undefined); assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.resourceId, 'requests'); assert.strictEqual(component.state.fieldId, 'chosen');
});
test('conflicting imports can explicitly update or create a copy without silently overwriting the original', async () => {
  for (const action of ['update', 'copy']) {
    const definition = solution(); const component = managerHarness(definition); component.state.resourceId = 'requests';
    const incoming = e.clone(definition.resources[0]); incoming.description = 'Imported schema';
    await importIndividualDefinition(component, incoming); const dialog = resourceTransferDialog(component);
    if (action === 'update') {
      buttonByLabel(dialog.render(), uiStrings.ResourceUpdateExisting).props.onClick();
      assert.strictEqual(component.state.design.resources.length, 1); assert.strictEqual(component.resource().id, incoming.id);
      assert.strictEqual(component.resource().description, 'Imported schema');
    } else {
      buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
      assert(dialog.state.copying); assert.strictEqual(component.state.design.resources.length, 1);
      buttonByLabel(dialog.render(), uiStrings.ResourceBackToChoices).props.onClick(); assert.strictEqual(dialog.state.copying, false);
      buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
      buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
      assert.strictEqual(component.state.design.resources.length, 2); assert.notStrictEqual(component.resource().id, incoming.id);
      assert.strictEqual(component.state.design.resources[0].description, ''); assert.strictEqual(component.resource().description, 'Imported schema');
    }
    assert.strictEqual(dialog.state.error, ''); assert.strictEqual(component.state.resourceTransfer, undefined);
  }
});
test('different-ID name collisions offer copy/rename only and never update an existing resource by name', async () => {
  const component = managerHarness(solution()); const incoming = e.clone(component.state.design.resources[0]); incoming.id = 'new-resource';
  await importIndividualDefinition(component, incoming);
  assert.strictEqual(component.state.resourceTransfer.conflict, false);
  const dialog = resourceTransferDialog(component); assert(dialog.state.copying);
  assert.throws(() => component.commitResourceTransfer('update'), /draft changed/i);
  buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
  assert.strictEqual(dialog.state.error, ''); assert.strictEqual(component.state.design.resources.length, 2);
  assert.strictEqual(component.state.design.resources[0].id, 'requests');
});
test('copy dialog keeps errors local and preserves the draft on invalid names, paths, collisions and resource limits', () => {
  for (const issue of ['name', 'url', 'collision', 'limit']) {
    const definition = solution();
    if (issue === 'limit') {
      for (let index = 1; index < 50; index++) { const item = e.blankResource(); item.id = 'r' + index; item.name = 'R' + index; item.url = 'Lists/R' + index; definition.resources.push(item); }
    }
    const component = managerHarness(definition); component.state.resourceId = 'requests'; component.openResourceCopy();
    const before = JSON.stringify(definition); const dialog = resourceTransferDialog(component);
    if (issue === 'name') { dialog.state.name = ' '; }
    if (issue === 'url') { dialog.state.url = '../bad'; }
    if (issue === 'collision') { dialog.state.url = definition.resources[0].url; }
    buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
    assert(dialog.state.error); assert(require('react-dom/server').renderToStaticMarkup(dialog.render()).includes('role="alert"'));
    assert.strictEqual(JSON.stringify(component.state.design), before); assert(component.state.resourceTransfer);
  }
});
test('copy/update confirmation rejects stale drafts, busy state, package reviews and execution locks', async () => {
  for (const issue of ['stale', 'busy', 'package', 'lock']) {
    const component = managerHarness(solution()); component.state.resourceId = 'requests'; component.openResourceCopy();
    const dialog = resourceTransferDialog(component);
    if (issue === 'stale') { component.state.design = e.clone(component.state.design); component.state.design.notes = 'Concurrent change'; }
    if (issue === 'busy') { component.state.busy = true; }
    if (issue === 'package') { component.state.pendingPackage = {}; }
    if (issue === 'lock') { component.state.stored = savedDefinition(component.state.design); component.state.stored.runId = 'lock'; }
    const before = JSON.stringify(component.state.design); dialog.apply('copy');
    assert(dialog.state.error); assert.strictEqual(JSON.stringify(component.state.design), before); assert(component.state.resourceTransfer);
  }
});
test('copy/import modal has accessible naming and command modes and background is disabled', () => {
  for (const mode of ['text', 'iconText', 'icon']) {
    const component = managerHarness(solution()); component.props.buttonDisplayMode = mode; component.state.resourceId = 'requests'; component.state.tab = 'resources'; component.openResourceCopy();
    const dialog = resourceTransferDialog(component);
    const html = require('react-dom/server').renderToStaticMarkup(dialog.render());
    assert(html.includes('role="dialog"')); assert(html.includes('aria-modal="true"')); assert(html.includes('aria-labelledby='));
    assert(html.includes('aria-label="' + uiStrings.ResourceCreateCopy + '"'));
    if (mode !== 'text') { assert(html.includes('ms-Icon--Copy')); }
    const root = require('react').Children.toArray(component.render().props.children)[0];
    assert.strictEqual(root.type, 'fieldset'); assert.strictEqual(root.props.disabled, true); assert.strictEqual(root.props['aria-hidden'], true);
    assert(buttonByLabel(root, uiStrings.Validate)); assert(buttonByLabel(root, uiStrings.ResourceDuplicateSelected));
    const backgroundHtml = require('react-dom/server').renderToStaticMarkup(root);
    assert(backgroundHtml.includes('role="tablist"')); assert(backgroundHtml.includes('role="tabpanel"'));
    assert(!backgroundHtml.includes('role="dialog"'));
  }
});
const accessFixture = () => require('./access-fixture')(load('managerAccess').ManagerAccess);
test('initialization and repeat repairs reuse encoded storage fields without creating replacement columns', async () => {
  for (const scenario of ['encoded', 'ambiguous', 'wrongType']) {
    const s = store(), writes = [];
    const fields = documentStorageFields().concat([{
      InternalName: 'ReporterPublication', EntityPropertyName: 'ReporterPublication', TypeAsString: 'Note',
      ReadOnlyField: false, RichText: false, AppendOnly: false
    }]).map(field => field.InternalName === 'Sha256'
      ? { ...field, InternalName: '_x0053_ha256', EntityPropertyName: 'OData__x0053_ha256',
        TypeAsString: scenario === 'wrongType' ? 'Number' : 'Text' } : field);
    if (scenario === 'ambiguous') { fields.push(documentStorageFields().find(field => field.InternalName === 'Sha256')); }
    s.preflight = async () => {};
    s.lists = async () => ['Solutions', 'Definitions', 'Runs', 'Documents'].map(suffix => ({
      Title: 'SIM' + suffix, Description: s.marker(), BaseTemplate: suffix === 'Solutions' || suffix === 'Runs' ? 100 : 101
    }));
    s.collection = async path => path.includes("getByTitle('SIMDocuments')") ? fields : [];
    s.request = async (path, method, json) => { writes.push({ path, method, body: json && JSON.parse(json) }); };
    s.connect = async () => true;
    if (scenario === 'encoded') {
      await s.initialize(); await s.initialize();
    } else {
      await rejects(() => s.initialize(), scenario === 'ambiguous' ? /Ambiguous storage field: SIMDocuments\/Sha256/ : /Storage field type mismatch: SIMDocuments\/Sha256/);
    }
    assert.strictEqual(writes.filter(write => write.path.includes("getByTitle('SIMDocuments')") && write.path.endsWith('/fields/createFieldAsXml')).length, 0);
    assert(writes.every(write => write.method !== 'DELETE'));
  }
});
test('Manager storage initialization and repair exclude all five containers including Power Platform artifacts from Quick Launch', async () => {
  const s = store(), lists = [], writes = [];
  s.preflight = async () => {};
  s.lists = async () => lists;
  s.collection = async path => path.includes("getByTitle('SIMDocuments')") ? documentStorageFields().concat([{
    InternalName: 'ReporterPublication', EntityPropertyName: 'ReporterPublication', TypeAsString: 'Note',
    ReadOnlyField: false, RichText: false, AppendOnly: false
  }]) : [];
  s.request = async (path, method, body) => {
    if (path.includes("getByTitle('SIMPowerPlatformArtifacts')/fields/getByInternalNameOrTitle('SolutionId')")) {
      throw new Error("Column 'SolutionId' does not exist.");
    }
    const value = body && JSON.parse(body); writes.push({ path, method, value });
    if (path === '/web/lists' && method === 'POST') { lists.push({ Title: value.Title, Description: value.Description, BaseTemplate: value.BaseTemplate }); }
  };
  s.connect = async () => true;
  await s.initialize(); await s.initialize();
  const create = writes.filter(w => w.path === '/web/lists' && w.method === 'POST');
  const repair = writes.filter(w => w.method === 'MERGE' && w.value.__metadata.type === 'SP.List');
  assert.strictEqual(create.length, 5); assert.strictEqual(repair.length, 10);
  create.concat(repair).forEach(w => assert.strictEqual(w.value.OnQuickLaunch, false));
});
test('access preview is read-only, scoped to Manager ownership and retains the actual administrator', async () => {
  const f = accessFixture();
  f.roles.splice(f.roles.findIndex(role => role.RoleTypeKind === 2), 1);
  const plan = await f.access.preview('storage', f.selected);
  assert.strictEqual(f.writes.length, 0); assert.strictEqual(plan.scopes.length, 4);
  assert.strictEqual(plan.administrator.id, 1); assert.strictEqual(plan.roles.edit.Id, 106);
  f.lists[0].Description = 'unrelated solution list';
  await rejects(() => f.access.preview('storage', f.selected), /unrelated storage/);
  assert.strictEqual(f.writes.length, 0);
});
test('storage ACL application uses Edit, keeps verified administrator Full Control, resets unique descendants and leaves other lists alone', async () => {
  const f = accessFixture(), plan = await f.access.preview('storage', f.selected);
  f.scopes[f.lists[1].Id].grants[99] = [106, 101];
  const reviewed = await f.access.preview('storage', f.selected);
  await f.access.apply(reviewed);
  for (const list of f.lists) {
    const actual = f.scopes[list.Id]; assert.deepStrictEqual(actual.grants, { 1: [105], 2: [106] });
    assert.strictEqual(actual.unique, true); assert.strictEqual(actual.nav, false); assert.deepStrictEqual(actual.children, []);
  }
  assert.deepStrictEqual(f.scopes[f.page.listId + ':17'].grants, { 99: [106] });
  assert(!f.writes.some(w => w.path.includes('principalid=1,roledefid=105')));
  await rejects(() => f.access.apply(plan), /review is missing or changed/);
});
test('optional page access grants Read only to the verified page item and never changes the Site Pages library ACL', async () => {
  const f = accessFixture(), plan = await f.access.preview('storage', f.selected, f.page);
  await f.access.apply(plan);
  assert.deepStrictEqual(f.scopes[f.page.listId + ':17'].grants, { 1: [105], 2: [102] });
  const pageWrites = f.writes.filter(w => w.path.includes(f.page.listId));
  assert(pageWrites.length); assert(pageWrites.every(w => w.path.includes('/items(17)/')));
  assert(!pageWrites.some(w => w.method === 'MERGE'));
});
test('access review rejects foreign targets, unresolved/stale principals, modified plans and stale ACLs without permission writes', async () => {
  for (const change of [
    f => { f.selected[0].webUrl = 'https://farm.example/sites/other'; },
    f => { f.selected[0].loginName = 'different group'; },
    f => { f.selected.push(f.selected[0]); }
  ]) {
    const f = accessFixture(); change(f);
    await rejects(() => f.access.preview('storage', f.selected), /principal|identity|duplicated/); assert.strictEqual(f.writes.length, 0);
  }
  const f = accessFixture(), plan = await f.access.preview('storage', f.selected);
  plan.principals = []; await rejects(() => f.access.apply(plan), /review is missing or changed/);
  const valid = await f.access.preview('storage', f.selected);
  f.scopes[f.lists[0].Id].grants[3] = [106];
  await rejects(() => f.access.apply(valid), /changed after review/); assert.strictEqual(f.writes.length, 0);
});
test('access preview fails closed for insufficient root or descendant permissions and unverifiable hosting pages', async () => {
  const f = accessFixture();
  f.denied.push("/web/lists(guid'" + f.lists[2].Id + "')/items(41)");
  await rejects(() => f.access.preview('storage', f.selected), /Manage Permissions denied/);
  f.denied = [];
  await rejects(() => f.access.preview('storage', f.selected, Object.assign({}, f.page, { webUrl: target + '/other' })), /same web/);
  await rejects(() => f.access.preview('storage', f.selected, Object.assign({}, f.page, { url: '/sites/test/SitePages/Another.aspx' })), /identity could not be verified/);
  assert.strictEqual(f.writes.length, 0);
});
test('access application reports partial failure and cannot silently succeed or reopen storage', async () => {
  const f = accessFixture(), plan = await f.access.preview('storage', f.selected);
  f.fail = path => { if (path.includes(f.lists[1].Id) && path.includes('breakroleinheritance')) { throw new Error('Farm ACL failure'); } };
  await rejects(() => f.access.apply(plan), /stopped at SIMDefinitions.*Verified completed: SIMSolutions.*Farm ACL failure/);
  assert.deepStrictEqual(f.scopes[f.lists[0].Id].grants, { 1: [105], 2: [106] });
  assert.deepStrictEqual(f.scopes[f.lists[2].Id].grants, { 1: [105], 99: [106] });
  await rejects(() => f.access.apply(plan), /review is missing or changed/);
  assert(!f.writes.some(w => /resetroleinheritance$/.test(w.path) && !w.path.includes('/items(')));
});
test('storage access never removes existing grants before verifying applying-administrator Full Control', async () => {
  const f = accessFixture(); f.scopes[f.lists[0].Id].grants = { 99: [106] };
  const request = f.transport.request;
  f.transport.request = async (path, method, body, etag) => path.includes('addroleassignment(principalid=1,') ? undefined : request(path, method, body, etag);
  const plan = await f.access.preview('storage', f.selected);
  await rejects(() => f.access.apply(plan), /Full Control grant could not be verified.*existing grants were not removed/);
  assert.deepStrictEqual(f.scopes[f.lists[0].Id].grants, { 99: [106] });
  assert(!f.writes.some(write => write.method === 'DELETE'));
});
test('Manager access permission adapter requires real Manage Permissions masks on the exact scope without administrator bypass', async () => {
  const scope = "/web/lists(guid'" + listId + "')";
  const full = permissionClient({ d: { EffectiveBasePermissions: { Low: '4294967295', High: '2147483647' } } });
  await store(full.client).access.transport.managePermissions(scope);
  assert.strictEqual(full.calls[0].url, target + '/_api' + scope + '/effectiveBasePermissions');
  for (const payload of [{ d: { Low: 2048, High: 0 } }, { d: { Low: 1, High: 2147483647 } }]) {
    const mock = permissionClient(payload);
    await rejects(() => store(mock.client).access.transport.managePermissions(scope), /Manage Permissions is required/);
    assert(!mock.calls.some(call => call.method === 'POST'));
  }
  await rejects(() => store(permissionClient({ d: {} }).client).access.transport.managePermissions(scope), /Unable to read effective permissions/);
  const adapter = store().access.transport;
  const role = { Id: 2, Name: 'Custom Reader', RoleTypeKind: 2, BasePermissions: { Low: '1', High: '0' } };
  adapter.validateRole(role, true);
  assert.throws(() => adapter.validateRole(Object.assign({}, role, { BasePermissions: { Low: '2048', High: '0' } }), true), /elevated\/customized/);
  assert.throws(() => adapter.validateRole(Object.assign({}, role, { BasePermissions: { Low: '4294967295', High: '2147483647' } }), false), /elevated\/customized/);
});
test('initialization access review validates before creation and safely resolves newly created owned containers', async () => {
  const f = accessFixture(), existing = f.lists.slice(); f.lists = [];
  const platformId = '10000000-0000-0000-0000-000000000005';
  existing.push({ Id: platformId, Title: 'SIMPowerPlatformArtifacts', Description: '[SPS-SIM:1:SIM] owned',
    BaseTemplate: 101, HasUniqueRoleAssignments: false });
  f.scopes[platformId] = { unique: false, grants: { 99: [106] }, children: [], nav: true };
  const plan = await f.access.preview('initialize', f.selected);
  await f.access.beforeInitialization(plan); assert.strictEqual(f.writes.length, 0);
  f.lists = existing;
  existing.forEach(list => { f.scopes[list.Id].unique = false; f.scopes[list.Id].children = []; });
  await f.access.apply(plan);
  existing.forEach(list => assert.deepStrictEqual(f.scopes[list.Id].grants, { 1: [105], 2: [106] }));
  const denied = accessFixture(); denied.denied.push('/web');
  await rejects(() => denied.access.preview('initialize', []), /Manage Permissions denied/);
});
test('principal discovery uses SharePoint site and people search, resolves accounts canonically and rejects substituted identities', async () => {
  const f = accessFixture(), matches = await f.access.search("O'Brien");
  assert(f.reads.some(path => path.includes("O''Brien"))); assert(f.writes.some(w => w.path.includes('clientPeoplePickerSearchUser')));
  const directory = matches.filter(value => value.key.includes('directory-group'))[0];
  const resolved = await f.access.resolve(directory); assert.strictEqual(resolved.id, 4);
  await rejects(() => f.access.resolve({ kind: 'group', id: 2, key: 'Site Owners', title: 'Owners' }), /different account/);
  await rejects(() => f.access.search('x'.repeat(201)), /at most 200/);
});
test('property pane persists access selection without replacing the active manager and restricts page opt-in to verified hosting context', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)(); webpart.render();
  const managerProps = renderedElement.props, key = renderedElement.key;
  renderedElement.ref({ runStorageSetup: async action => action() });
  managerProps.onSetupStateChanged({ busy: false, dirty: false, connected: true, locked: false, canRepairCreation: false });
  const field = () => webpart.getPropertyPaneConfiguration().pages[0].groups.reduce((all, g) => all.concat(g.groupFields), [])
    .filter(value => value.targetProperty === 'managerAccessPrincipals')[0];
  const changes = []; field().properties.onRender({}, undefined, (name, value) => changes.push([name, value]));
  assert.strictEqual(renderedElement.props.hostingPage, undefined);
  renderedElement.props.onChange(accessFixture().selected, true);
  assert.strictEqual(changes.length, 2); assert.strictEqual(webpart.properties.managerRestrictPage, true);
  webpart.render(); assert.strictEqual(renderedElement.key, key);
  webpart.context.pageContext.list = { id: { toString: () => listId } }; webpart.context.pageContext.listItem = { id: 17 };
  webpart.context.pageContext.site = { serverRequestPath: '/sites/test/SitePages/Manager.aspx' };
  field().properties.onRender({}); assert.strictEqual(renderedElement.props.hostingPage.itemId, 17);
});
test('setup access actions are serialized, reject dirty/modal/locked states and propagate failures to property pane and Manager', async () => {
  const component = managerHarness(undefined);
  await rejects(() => component.runStorageSetup(async () => { throw new Error('Access failure'); }), /Access failure/);
  assert.strictEqual(component.state.error, 'Access failure'); assert.strictEqual(component.state.busy, false);
  for (const guard of ['busy', 'resourceTransfer', 'viewEditor', 'pendingPackage']) {
    component.state[guard] = true;
    await rejects(() => component.runStorageSetup(async () => { throw new Error('must not execute'); }), /Save|finish|changes|operation/i);
    component.state[guard] = undefined;
  }
});
test('access pane requires explicit confirmation, exposes failed writes and renders accessible command modes', async () => {
  const Pane = load('components/ManagerAccessPane').ManagerAccessPane, f = accessFixture();
  let initialized = 0;
  const props = { access: f.access, principals: f.selected, restrictPage: false, hostingPage: f.page, disabled: false, connected: true,
    buttonDisplayMode: 'text', run: async action => action(), initialize: async () => { initialized++; }, onChange: () => {} };
  const component = new Pane(props); component.mounted = true;
  component.setState = update => { component.state = Object.assign({}, component.state, update); };
  await component.preview('initialize'); assert(component.state.plan); assert.strictEqual(initialized, 0);
  await component.apply(); assert(component.state.error); assert.strictEqual(f.writes.length, 0);
  await component.preview('storage'); component.state.reviewed = true; await component.apply();
  assert.strictEqual(component.state.status, uiStrings.AccessApplied);
  for (const mode of ['text', 'icon', 'iconText']) {
    component.props = Object.assign({}, props, { buttonDisplayMode: mode });
    const html = require('react-dom/server').renderToStaticMarkup(component.render());
    assert(html.includes('aria-label="' + uiStrings.Initialize + '"')); assert(html.includes('aria-checked="false"'));
    if (mode !== 'text') { assert(html.includes('ms-Icon--Permissions')); }
  }
});
test('access pane refuses a confirmed plan after permission selections or hosting-page opt-in change', async () => {
  const Pane = load('components/ManagerAccessPane').ManagerAccessPane, f = accessFixture();
  const component = new Pane({ access: f.access, principals: f.selected, restrictPage: false, hostingPage: f.page, disabled: false,
    connected: true, buttonDisplayMode: 'text', run: async action => action(), initialize: async () => {}, onChange: () => {} });
  component.mounted = true; component.setState = update => { component.state = Object.assign({}, component.state, update); };
  await component.preview('storage'); component.state.reviewed = true;
  component.props = Object.assign({}, component.props, { restrictPage: true });
  await component.apply();
  assert.strictEqual(component.state.error, uiStrings.AccessSettingsChanged); assert.strictEqual(f.writes.length, 0);
});
function accessPaneHarness(f, overrides = {}) {
  const Pane = load('components/ManagerAccessPane').ManagerAccessPane;
  const component = new Pane(Object.assign({ access: f.access, principals: f.selected, restrictPage: false, hostingPage: f.page, disabled: false,
    connected: true, buttonDisplayMode: 'text', run: async action => action(), initialize: async () => {}, onChange: () => {} }, overrides));
  component.mounted = true; component.setState = update => { component.state = Object.assign({}, component.state, update); };
  return component;
}
function accessMarkup(element) {
  const html = require('react-dom/server').renderToStaticMarkup(element);
  const document = new DOMParser().parseFromString(html, 'text/html');
  const byClass = name => Array.from(document.getElementsByTagName('*')).filter(node => (node.getAttribute('class') || '').split(' ').includes(name));
  return { html, document, byClass };
}
test('access picker separates results from selected accounts and keeps Add/Remove short with full accessible identities', () => {
  const f = accessFixture(), component = accessPaneHarness(f);
  const longName = 'SLinkClaim.' + '12345678-9abc-4def-8123-456789abcdef.'.repeat(3);
  component.state.results = [
    { key: f.selected[0].loginName, title: f.selected[0].title, kind: 'group', id: 2 },
    { key: 'long-directory-claim', title: longName, kind: 'user' }
  ];
  component.state.searched = true;
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props = Object.assign({}, component.props, { buttonDisplayMode: mode });
    const root = component.render(), markup = accessMarkup(root);
    assert(markup.byClass('sim-access-matches')[0].textContent.includes(uiStrings.AccessResults + ' (2)'));
    assert(markup.byClass('sim-access-chosen')[0].textContent.includes(uiStrings.AccessSelected + ' (1)'));
    const add = buttonByLabel(root, uiStrings.AccessAdd + ': ' + longName);
    assert.strictEqual(accessMarkup(add).document.documentElement.textContent, uiStrings.AccessAdd);
    assert.strictEqual(add.props.title, uiStrings.AccessAdd + ': ' + longName);
    const remove = buttonByLabel(root, uiStrings.AccessRemove + ': ' + f.selected[0].title);
    assert.strictEqual(accessMarkup(remove).document.documentElement.textContent, uiStrings.AccessRemove);
    assert.strictEqual(buttonByLabel(root, uiStrings.AccessAdded + ': ' + f.selected[0].title).props.disabled, true);
    assert(markup.byClass('sim-access-identity-details').some(node => node.textContent.includes(longName) && node.textContent.includes('long-directory-claim')));
  }
});
test('access review shows proposed storage Edit and page Read grants before collapsed current access without mixing in existing principals', async () => {
  const f = accessFixture(), component = accessPaneHarness(f, { restrictPage: true });
  await component.preview('storage');
  const markup = accessMarkup(component.render()), proposed = markup.byClass('sim-access-proposed')[0], current = markup.byClass('sim-access-current')[0];
  assert(proposed.textContent.includes(uiStrings.AccessProposed));
  f.lists.forEach(list => assert(proposed.textContent.includes(list.Title)));
  const grants = markup.byClass('sim-access-grants');
  assert.strictEqual(grants.length, 2);
  assert(grants[0].textContent.includes('Solution OperatorsModifier'));
  assert(grants[1].textContent.includes('Solution OperatorsLecture'));
  grants.forEach(node => assert(node.textContent.includes('administratorControle total')));
  assert(!proposed.textContent.includes('Site Members')); assert(current.textContent.includes('Site Members'));
  assert(!current.hasAttribute('open')); markup.byClass('sim-access-current-scope').forEach(node => assert(!node.hasAttribute('open')));
  assert(markup.html.indexOf('class="sim-access-proposed"') < markup.html.indexOf('class="sim-access-current"'));
  assert(markup.byClass('sim-warning')[0].textContent.includes('3'));
  assert.strictEqual(f.writes.length, 0);
});
test('selecting the applying account shows its proposed Full Control explicitly rather than hiding or downgrading it', async () => {
  const f = accessFixture(), admin = f.people[0];
  const self = { id: admin.Id, title: admin.Title, loginName: admin.LoginName, kind: 'user', webUrl: f.webUrl };
  const component = accessPaneHarness(f, { principals: [self] });
  await component.preview('storage');
  const markup = accessMarkup(component.render()), grants = markup.byClass('sim-access-grants')[0];
  assert.strictEqual(grants.getElementsByTagName('li').length, 1);
  assert(grants.textContent.includes(admin.Title)); assert(grants.textContent.includes(component.state.plan.roles.full.Name));
  assert(!grants.textContent.includes(component.state.plan.roles.edit.Name));
  assert.strictEqual(markup.byClass('sim-access-self-note')[0].textContent, uiStrings.AccessSelfSelected);
  assert(markup.byClass('sim-access-proposed')[0].textContent.includes(uiStrings.AccessNoOthers));
  assert.strictEqual(f.writes.length, 0);
});
test('import choices and copy actions share one wrapping toolbar without nested toolbar margins in every button mode', () => {
  const React = require('react');
  for (const mode of ['text', 'iconText', 'icon']) {
    const component = managerHarness(solution()); component.props.buttonDisplayMode = mode; component.state.resourceId = 'requests';
    component.openResourceCopy(); component.state.resourceTransfer.conflict = true;
    const dialog = resourceTransferDialog(component);
    const actions = () => {
      const body = React.Children.only(dialog.render().props.children);
      const footer = React.Children.toArray(body.props.children).filter(child => child.type === 'footer')[0];
      assert.strictEqual(footer.props.className, 'sim-toolbar');
      const buttons = React.Children.toArray(footer.props.children);
      assert(buttons.every(child => child.type === 'button'));
      return buttons.map(button => button.props['aria-label']);
    };
    assert.deepStrictEqual(actions(), [uiStrings.ResourceUpdateExisting, uiStrings.ResourceCreateCopy, uiStrings.ViewCancel]);
    buttonByLabel(dialog.render(), uiStrings.ResourceCreateCopy).props.onClick();
    assert.deepStrictEqual(actions(), [uiStrings.ResourceCreateCopy, uiStrings.ResourceBackToChoices, uiStrings.ViewCancel]);
    dialog.props = Object.assign({}, dialog.props, { conflict: false });
    assert.deepStrictEqual(actions(), [uiStrings.ResourceCreateCopy, uiStrings.ViewCancel]);
  }
});
test('publishing uses snapshot wording without changing saved-design publication guards', () => {
  const component = managerHarness(solution());
  assert.strictEqual(uiStrings.Publish, 'Publish Snapshot');
  assert.strictEqual(buttonByLabel(component.renderToolbar(), 'Publish Snapshot').props.disabled, true);
  component.state.stored = savedDefinition(component.state.design);
  assert.strictEqual(buttonByLabel(component.renderToolbar(), 'Publish Snapshot').props.disabled, false);
  assert(uiStrings.Published.includes('No site infrastructure was changed'));
});

test('column validation names the tab, resource kind, display name and internal name without duplicate breadcrumbs', () => {
  const definition = solution();
  const library = e.blankResource(); library.id = 'documents'; library.name = 'Evidence'; library.kind = 'library'; library.url = 'Evidence';
  const active = field('IsActive', 'Boolean'); active.title = 'Is Active'; active.defaultValue = 'true';
  library.fields = [active]; definition.resources.push(library);
  const expected = 'Lists and Libraries > Library "Evidence" > Solution Columns > Column "Is Active" ("IsActive"): Boolean defaults must be 0 or 1.';
  for (const validate of [() => e.validateSolution(definition), () => e.validateResource(library), () => e.parseSolution(JSON.stringify(definition))]) {
    assert.throws(validate, error => error.message === expected && error.name === 'SolutionValidationError');
  }
  active.defaultValue = '0'; e.validateSolution(definition);
  active.defaultValue = '1'; e.validateSolution(definition);
  active.title = ''; assert.throws(() => e.validateSolution(definition), /Column "IsActive" \("IsActive"\).*Field title/);
});
test('lookup, built-in column and view validation identify their own resource and designer section', () => {
  const definition = solution(); const resource = definition.resources[0];
  const lookup = field('ParentRequest', 'Lookup'); lookup.lookupResourceId = 'missing'; lookup.lookupField = 'Title'; resource.fields = [lookup];
  assert.throws(() => e.validateSolution(definition), /Lists and Libraries > List "Requests" > Solution Columns > Column "ParentRequest".*Lookup target/);
  resource.fields = [];
  resource.builtInOverrides = [{ internalName: 'Title', title: '', description: '' }];
  assert.throws(() => e.validateResource(resource), /List "Requests" > Built-In Columns > Column "Title".*display name/i);
  resource.builtInOverrides = [];
  const view = { id: 'active', title: 'Active Requests', fields: ['Title'], rowLimit: 0, query: '' };
  assert.throws(() => e.validateViewDefinition(view, resource), /List "Requests" > Views > View "Active Requests".*row limit/i);
});
test('document, page and solution-setting errors name the correct tab rather than lists', () => {
  const definition = solution(); definition.name = '';
  assert.throws(() => e.validateSolution(definition), /^SolutionValidationError: Solution Settings: Solution name/);
  definition.name = 'Workflow Management';
  const document = documentContent('Deployment.pdf').document; document.category = 'x'.repeat(101); definition.documents = [document];
  assert.throws(() => e.validateSolution(definition), /Documents > Document "Deployment.pdf".*category/);
  delete definition.documents;
  definition.pages = [page('/sites/test/SitePages/Home.aspx', 'Home')]; definition.pages[0].sourceWeb = 'ftp://farm.example';
  assert.throws(() => e.validateSolution(definition), /Pages > Page "Home".*source/i);
});
test('dataset cell errors identify list, dataset, one-based row and both column names', () => {
  const definition = dataDefinition(); definition.resources[0].fields[1].title = 'Is Active'; definition.dataSets[0].rows[0].values.active = null;
  assert.throws(() => e.validateSolution(definition),
    /Data > List "Requests" > Dataset "Countries" > Row 1 > Column "Is Active" \(Active\): Boolean values must be true or false/);
  definition.dataSets[0].rows[0].values.active = false; e.validateSolution(definition);
});
test('portable page metadata validation identifies the registered page and metadata column', () => {
  const definition = portablePageDefinition(); const registration = definition.pages[0];
  registration.title = 'Dashboard'; registration.snapshot.metadata.IsActive = 'true'; registration.snapshot.fieldTypes.IsActive = 'Boolean';
  assert.throws(() => e.validateSolution(definition),
    /Pages > Page "Dashboard" > Metadata > Column "IsActive": Page Boolean metadata requires Boolean values/);
  registration.snapshot.metadata.IsActive = true; e.validateSolution(definition);
});
test('Save Draft shows contextual errors before any REST write and preserves draft and selection', async () => {
  const definition = solution(); const active = field('IsActive', 'Boolean'); active.title = 'Is Active'; active.defaultValue = 'true';
  const resource = e.blankResource(); resource.id = 'archive'; resource.name = 'Archive'; resource.url = 'Lists/Archive'; resource.fields = [active];
  definition.resources.push(resource);
  let requests = 0; const failRequest = () => { requests++; throw new Error('Validation must run before REST.'); };
  const instance = store({ get: failRequest, post: failRequest });
  const component = managerHarness(definition, { save: instance.save.bind(instance) });
  const baseline = e.clone(definition); baseline.resources[1].fields[0].defaultValue = '0';
  component.state.stored = { definition: baseline, bindings: [], rowId: 1, etag: '1' };
  component.state.resourceId = 'requests'; component.state.fieldId = ''; component.state.tab = 'settings';
  assert.strictEqual(component.dirty(), true);
  const before = JSON.stringify(definition);
  await component.perform(() => component.save());
  assert(/Lists and Libraries > List "Archive" > Solution Columns > Column "Is Active" \("IsActive"\): Boolean defaults must be 0 or 1/.test(component.state.error));
  assert.strictEqual(requests, 0); assert.strictEqual(JSON.stringify(component.state.design), before);
  assert.strictEqual(component.state.resourceId, 'requests'); assert.strictEqual(component.state.fieldId, '');
  assert.strictEqual(component.state.tab, 'settings'); assert.strictEqual(component.dirty(), true);
  assert.strictEqual(component.state.stored.definition.resources[1].fields[0].defaultValue, '0');
  assert.strictEqual(component.state.busy, false); assert.strictEqual(component.state.status, '');
  assert(require('react-dom/server').renderToStaticMarkup(component.render()).includes('Boolean defaults must be 0 or 1.'));
});
test('header renders one environment badge beside its heading and preserves every environment warning', () => {
  for (const environment of [undefined, 'Dev', 'Test', 'Production']) {
    for (const ready of [false, true]) {
      const component = managerHarness(undefined, { environment, environmentReady: ready });
      const html = require('react-dom/server').renderToStaticMarkup(component.render());
      const document = new DOMParser().parseFromString('<html><body>' + html + '</body></html>', 'text/html');
      const header = Array.from(document.getElementsByTagName('header')).filter(node => node.getAttribute('class') === 'sim-command-bar')[0];
      assert(header); assert.strictEqual(header.getElementsByTagName('h1').length, 1);
      const badges = Array.from(header.getElementsByTagName('div')).filter(node => node.getAttribute('class') === 'sim-environment');
      assert.strictEqual(badges.length, 1); assert.strictEqual(badges[0].parentNode.getAttribute('class'), 'sim-command-context');
      assert(badges[0].textContent.includes(environment ? uiStrings['Environment' + environment] : uiStrings.EnvironmentUnset));
      assert.strictEqual(badges[0].textContent.includes(uiStrings.EnvironmentUnconfirmed), !!environment && !ready);
    }
  }
});

const cr = load('columnResolution');
test('every infrastructure blocker has a unique, object-addressed issue and never conflates column registration with list adoption', () => {
  const definition = solution(); const f = field('Status', 'Number'); definition.resources[0].fields.push(f);
  const actual = live(); actual.fields = [liveField(field())]; actual.itemCount = 2;
  const b = binding();
  let plan = e.makePlan(definition, target, [actual], [b], false);
  assert.strictEqual(plan.issues[0].code, 'registration'); assert.strictEqual(plan.issues[0].actualField.id, fieldId);
  assert(!/Adopt it/.test(plan.blockers.join('')));
  b.fields.status = { id: fieldId, name: 'Status' };
  plan = e.makePlan(definition, target, [actual], [b], false);
  const issue = plan.issues.filter(value => value.code === 'shape')[0];
  assert.strictEqual(issue.actualField.type, 'Text'); assert.strictEqual(issue.itemCount, 2);
  assert(issue.message.includes('Status (Text)')); assert(issue.message.includes('Status (Number)'));
  assert.strictEqual(cr.compareRows(plan).length, 1); assert.strictEqual(cr.compareRows(plan)[0].issues[0].key, issue.key);
  f.required = true; f.enforceUniqueValues = true; f.indexed = true; b.fields = {}; actual.fields = [];
  plan = e.makePlan(definition, target, [actual], [b], false);
  assert.strictEqual(plan.blockers.length, plan.issues.length);
  assert.strictEqual(new Set(plan.issues.map(value => value.key)).size, plan.issues.length);
  assert.strictEqual(cr.compareRows(plan).length, 1); assert.strictEqual(cr.compareRows(plan)[0].operations[0].action, 'createField');
});
test('compare table contains Resolution dropdowns on blocked rows, including issues without operations and legacy/global blockers', () => {
  const definition = solution(); const f = field('Status', 'Number'); definition.resources[0].fields.push(f);
  const actual = live(); actual.fields = [liveField(field())];
  const b = binding(); b.fields.status = { id: fieldId, name: 'Status' };
  const component = managerHarness(e.clone(definition)); component.state.stored = savedDefinition(definition);
  component.state.stored.bindings = [b]; component.state.stored.currentRelease = 'snapshot';
  component.state.plan = e.makePlan(definition, target, [actual], [b], false);
  let html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
  const table = new DOMParser().parseFromString('<html>' + html + '</html>', 'text/html').getElementsByTagName('table')[0];
  assert.strictEqual(table.getElementsByTagName('th').length, 3);
  assert.strictEqual(table.getElementsByTagName('select').length, 1);
  assert(table.textContent.includes(uiStrings.ResolutionBlocked)); assert(table.textContent.includes(uiStrings.ResolutionActionreplace));
  assert(table.textContent.includes(uiStrings.ResolutionActionkeep)); assert(!html.includes('<h3>' + uiStrings.Blockers));
  component.state.plan.blockers.push('Global compatibility issue');
  html = require('react-dom/server').renderToStaticMarkup(component.renderPlan());
  assert(html.includes('Global compatibility issue')); assert.strictEqual(cr.compareRows(component.state.plan).length, 2);
});
test('keeping site metadata stages only a validated clone and rewrites canonical view references without dropping data', () => {
  const definition = solution(); const f = field('Status', 'Number'); definition.resources[0].fields.push(f);
  const view = { id: 'main', title: 'Main', fields: ['Status'], query: '<OrderBy><FieldRef Name="Status" /></OrderBy>', rowLimit: 30 };
  definition.resources[0].views.push(view);
  const actual = liveField(field()); actual.internalName = 'status';
  const before = JSON.stringify(definition); const next = cr.keepSiteColumn(definition, 'requests', f.id, actual, []);
  assert.strictEqual(next.resources[0].fields[0].type, 'Text'); assert.strictEqual(next.resources[0].fields[0].internalName, 'status');
  assert.strictEqual(next.resources[0].views[0].fields.join(), 'status'); assert(next.resources[0].views[0].query.includes('Name="status"'));
  assert.strictEqual(JSON.stringify(definition), before);
  actual.protected = true; assert.throws(() => cr.keepSiteColumn(definition, 'requests', f.id, actual, []), /protected/);
});
test('column conversion preserves falsy values, rejects lossy/ambiguous conversions and validates explicit mappings', () => {
  const dates = { order: 'auto', timezone: 'utc' };
  assert.strictEqual(cr.convertedColumnValue('0', field('Amount', 'Number'), dates), 0);
  assert.strictEqual(cr.convertedColumnValue('false', field('Flag', 'Boolean'), dates), false);
  assert.strictEqual(cr.convertedColumnValue(0, field('Text'), dates), '0');
  assert.strictEqual(cr.convertedColumnValue(false, field('Text'), dates), 'false');
  assert.strictEqual(cr.convertedColumnValue('1/15/2027', field('Date', 'DateTime'), dates), '2027-01-15T00:00:00.000Z');
  for (const value of ['', ' ', '1,234', 'NaN', 'Infinity', '1e999']) { assert.throws(() => cr.convertedColumnValue(value, field('Amount', 'Number'), dates), /number/); }
  assert.throws(() => cr.convertedColumnValue('1/2/2027', field('Date', 'DateTime'), dates), /ambiguous/i);
  assert.throws(() => cr.convertedColumnValue(['A', 'B'], field('Text'), dates), /text/);
  const choice = field('State', 'Choice'); choice.choices = ['Ready', 'Done'];
  assert.throws(() => cr.convertedColumnValue('ready', choice, dates), /destination choice/);
  assert.strictEqual(cr.convertedColumnValue('Ready', choice, dates, true), 'Ready');
  const multi = field('Tags', 'MultiChoice'); multi.choices = ['A', 'B'];
  assert.strictEqual(cr.convertedColumnValue('A;B', multi, dates, true).join(), 'A,B');
  assert.throws(() => cr.convertedColumnValue(['A', 'A'], multi, dates), /distinct/);
  assert.throws(() => cr.convertedColumnValue('5', field('Person', 'User'), dates, true), /IDs/);
  const required = field('Text'); required.required = true;
  assert.throws(() => cr.convertedColumnValue(null, required, dates), /required/);
});
function columnCopyHarness(type = 'Number', values = ['1', '2']) {
  const definition = solution(); const desired = field('Status', type);
  if (type === 'Choice' || type === 'MultiChoice') { desired.choices = ['Ready', 'Done']; }
  definition.resources[0].fields = [desired];
  const actual = live(); actual.fields = [liveField(field())]; actual.itemCount = values.length;
  const b = binding(); b.fields.status = { id: fieldId, name: 'Status' };
  let saved = savedDefinition(definition); saved.currentRelease = 'snapshot'; saved.bindings = [b];
  const s = store(); s.environment = 'Test';
  const events = []; const reports = {};
  const items = values.map((value, index) => ({ Id: index + 1, Status: value, __metadata: { etag: '"i1"', type: 'SP.Data.RequestsListItem' } }));
  const registry = { Id: 1, RunId: '', Bindings: JSON.stringify([b]), __metadata: { etag: '"1"' } };
  let draft = e.clone(definition); let draftVersion = 1; let registryVersion = 1;
  const resourceEtags = {};
  const replacement = { resourceId: 'requests', sourceFieldId: 'status', targetFieldId: e.newId(), mappings: [], dateOrder: 'auto', timezone: 'local' };
  const metadata = f => ({ Id: f.id, InternalName: f.internalName, TypeAsString: f.type, Title: f.title, Description: f.description || '',
    Required: f.required, Indexed: f.indexed, EnforceUniqueValues: f.enforceUniqueValues === true, DefaultValue: f.defaultValue,
    Choices: { results: f.choices }, ReadOnlyField: false, Hidden: false, FromBaseType: false,
    SchemaXml: '<Field Type="' + f.type + '" Name="' + f.internalName + '" />' });
  s.preflight = async () => {}; s.checkEnvironment = async () => {}; s.assertClaim = async () => { events.push('claim'); };
  s.inventory = async () => [e.clone({ ...actual, fields: actual.fields.map(f => ({
    id: f.id, internalName: f.internalName, title: f.title, description: f.description || '', type: f.type,
    required: f.required, indexed: f.indexed, enforceUniqueValues: f.enforceUniqueValues === true, choices: f.choices,
    defaultValue: f.defaultValue || '', lookupList: f.lookupList || '', lookupField: f.lookupField || '',
    protected: f.protected === true, metadataWritable: true, references: f.references || []
  })) })];
  s.release = async () => { const released = e.clone(definition); released.releaseId = 'snapshot'; return released; };
  s.readDefinition = async () => ({ definition: e.clone(draft), etag: '"d' + draftVersion + '"' });
  saved.draftEtag = '"d1"';
  s.load = async () => {
    saved = Object.assign(savedDefinition(draft), { draftEtag: '"d' + draftVersion + '"', currentRelease: 'snapshot',
      etag: registry.__metadata.etag, bindings: JSON.parse(registry.Bindings), runId: registry.RunId, resourceEtags: Object.assign({}, resourceEtags) });
    return e.clone(saved);
  };
  s.writeFile = async (url, body, etag) => {
    events.push('write:' + (body.status || 'draft'));
    if (h.failJournal && body.operations && body.operations.some(op => op.key === 'column:item:1' && op.status === 'Executing')) {
      h.failJournal = false; throw new Error('Journal unavailable');
    }
    if (url === s.draftUrl(definition.id)) {
      assert.strictEqual(etag, '"d' + draftVersion + '"'); draft = e.clone(body); draftVersion++; return '"d' + draftVersion + '"';
    }
    if (url === s.resourceDraftUrl(definition.id, 'requests')) { resourceEtags[url.slice(url.lastIndexOf('/') + 1)] = '"r1"'; return '"r1"'; }
    reports[url] = e.clone(body); return '"report"';
  };
  s.collection = async path => {
    if (path.endsWith('/fields')) { return actual.fields.map(metadata); }
    if (path.includes('/items?')) { return e.clone(items); }
    if (path.includes('/contenttypes?')) { return h.contentTypes || []; }
    if (path.includes('/fieldlinks?')) { return h.fieldLinks || []; }
    throw new Error('Unexpected collection ' + path);
  };
  s.request = async (path, method, json, etag) => {
    const body = json && JSON.parse(json); events.push((method || 'GET') + ':' + path);
    if (path === s.registryPath(1)) {
      if (method === 'MERGE') {
        assert.strictEqual(etag, registry.__metadata.etag);
        Object.keys(body).filter(key => key !== '__metadata').forEach(key => { registry[key] = body[key]; });
        registry.__metadata.etag = '"' + (++registryVersion) + '"'; return;
      }
      return e.clone(registry);
    }
    if (path.includes("getByTitle('SIMRuns')/items")) { return { Id: 17 }; }
    if (path.includes('/rootfolder?$select=ContentTypeOrder')) {
      return { ContentTypeOrder: { results: h.defaultContentTypeId ? [{ StringValue: h.defaultContentTypeId }] : [] },
        UniqueContentTypeOrder: null };
    }
    if (path.includes('getFileByServerRelativeUrl') && path.endsWith('/$value')) {
      const report = Object.keys(reports).filter(url => path.includes(encodeURIComponent(url.replace(/'/g, "''"))))[0];
      if (!report) { throw new Error('No reserved report'); } return e.clone(reports[report]);
    }
    if (path.endsWith('/fields/createFieldAsXml')) {
      const xml = new DOMParser().parseFromString(body.parameters.SchemaXml, 'text/xml').documentElement;
      const field = draft.resources[0].fields.filter(value => value.internalName === xml.getAttribute('Name'))[0];
      const created = liveField(field); created.id = xml.getAttribute('ID').replace(/[{}]/g, '');
      created.required = xml.getAttribute('Required') === 'TRUE'; created.enforceUniqueValues = false; created.defaultValue = '';
      actual.fields.push(created); items.forEach(item => { item[field.internalName] = field.type === 'Boolean' ? false : null; });
      if (body.parameters.Options & 1) {
        h.fieldLinks.push({ Id: created.id, Name: created.internalName, Required: created.required, Hidden: false, ReadOnly: false });
      }
      if (h.loseCreateResponse) { h.loseCreateResponse = false; throw new Error('Response lost after create'); }
      return metadata(created);
    }
    const matchView = path.match(/\/views\(guid'([^']+)'\)(.*)$/);
    if (matchView) {
      const view = actual.views.filter(value => value.id === matchView[1])[0]; assert(view);
      if (method === 'MERGE') {
        view.title = body.Title; view.query = body.ViewQuery; view.rowLimit = body.RowLimit; return;
      }
      if (matchView[2] === '/viewFields/removeAllViewFields') { view.fields = []; return; }
      const add = matchView[2].match(/\/viewFields\/addViewField\('([^']+)'\)/);
      if (add) {
        if (h.failViewAdd) { h.failViewAdd = false; throw new Error('View restoration interrupted'); }
        view.fields.push(add[1]); return;
      }
    }
    const matchField = path.match(/\/fields\(guid'([^']+)'\)$/);
    if (matchField) {
      const f = actual.fields.filter(value => value.id === matchField[1])[0]; assert(f);
      if (method === 'DELETE') {
        actual.fields.splice(actual.fields.indexOf(f), 1);
        if (h.fieldLinks) { h.fieldLinks = h.fieldLinks.filter(link => link.Id !== f.id); }
        items.forEach(item => { delete item[f.internalName]; });
        actual.views.forEach(view => { view.fields = view.fields.filter(name => name !== f.internalName); });
        if (h.loseDeleteResponse) { h.loseDeleteResponse = false; throw new Error('Response lost after delete'); }
        return;
      }
      if (method === 'MERGE') {
        ['Title', 'Description', 'Required', 'Indexed', 'EnforceUniqueValues', 'DefaultValue'].forEach(key => {
          if (Object.prototype.hasOwnProperty.call(body, key)) {
            const property = key.charAt(0).toLowerCase() + key.slice(1); f[property] = body[key];
          }
        });
        if (body.Choices) { f.choices = body.Choices.results; }
        return;
      }
      return metadata(f);
    }
    const matchItem = path.match(/\/items\((\d+)\)$/);
    if (matchItem) {
      const item = items.filter(value => value.Id === Number(matchItem[1]))[0];
      if (method === 'MERGE') {
        if (h.failItem === item.Id) { h.failItem = 0; throw new Error('Rejected item copy'); }
        assert.strictEqual(etag, item.__metadata.etag);
        Object.keys(body).filter(key => key !== '__metadata').forEach(key => { item[key] = body[key]; });
        item.__metadata.etag = '"' + item.__metadata.etag + 'next"';
        if (h.loseItemResponse) { h.loseItemResponse = false; throw new Error('Response lost after item write'); }
        return;
      }
      if (h.beforeItemRead) { const action = h.beforeItemRead; h.beforeItemRead = undefined; action(item); }
      return e.clone(item);
    }
    if (path.includes('?$select=ListItemEntityTypeFullName')) { return { ListItemEntityTypeFullName: 'SP.Data.RequestsListItem' }; }
    throw new Error('Unexpected request ' + method + ' ' + path);
  };
  const h = { s, actual, events, items, replacement, registry, reports, saved, definition, failItem: 0, loseCreateResponse: false,
    refresh: async () => { h.saved = await s.load(); return h.saved; },
    recover: async () => { assert(registry.RunId); registry.RunId = ''; registry.__metadata.etag = '"' + (++registryVersion) + '"'; return h.refresh(); } };
  return h;
}
test('reviewing replacement values and dependencies makes no writes and exposes precise conversion failures', async () => {
  const h = columnCopyHarness('Number', ['1', 'unknown', '', '0']);
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  assert.strictEqual(review.rows.length, 4); assert.strictEqual(review.rows.filter(row => row.error).length, 2);
  assert(review.blockers.length); assert(review.dependencies.some(value => /external consumers/.test(value)));
  assert(!h.events.some(event => /^(POST|MERGE|write:)/.test(event))); assert.strictEqual(h.actual.fields.length, 1);
  h.replacement.mappings = [{ source: '"unknown"', value: '2' }, { source: '""', value: '3' }];
  const resolved = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  assert.strictEqual(resolved.blockers.length, 0); assert.strictEqual(resolved.rows.map(row => row.value).join(), '1,2,3,0');
});
test('copying a reviewed replacement uses a reserved GUID, conditional item writes, journals and an unpublished saved draft', async () => {
  const h = columnCopyHarness(); const progress = [];
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  const updated = await h.s.copyColumn(h.saved, review, ' ' + h.definition.name + ' ', report => progress.push(report));
  assert.strictEqual(h.items.map(item => item.Status).join(), '1,2'); assert.strictEqual(h.items.map(item => item.StatusReplacement).join(), '1,2');
  assert(h.items.every(item => typeof item.StatusReplacement === 'number'));
  assert.strictEqual(h.actual.fields.length, 2); assert.strictEqual(updated.bindings[0].fields[h.replacement.targetFieldId].id, cr.replacementGuid(h.replacement.targetFieldId));
  assert.strictEqual(updated.definition.resources[0].fields[0].id, 'status'); assert.strictEqual(updated.definition.columnReplacements, undefined);
  assert.strictEqual(updated.definition.releaseId, ''); assert.strictEqual(updated.currentRelease, 'snapshot'); assert.strictEqual(updated.runId, '');
  assert.strictEqual(progress[progress.length - 1].status, 'Succeeded'); assert(progress[progress.length - 1].operations.every(op => op.status === 'Succeeded'));
  assert(!h.events.some(event => /^DELETE/.test(event)));
});
test('copying an empty column preserves the original and validates uniqueness/required constraints only after verified backfill', async () => {
  for (const values of [[], ['1', '2']]) {
    const h = columnCopyHarness('Number', values);
    h.definition.resources[0].fields[0].required = true; h.definition.resources[0].fields[0].indexed = true;
    h.definition.resources[0].fields[0].enforceUniqueValues = true;
    h.saved.definition = e.clone(h.definition); h.s.readDefinition = async () => ({ definition: e.clone(h.saved.definition), etag: h.saved.draftEtag });
    // Keep the harness's normal draft reads after the first real saved replacement is written.
    const originalWrite = h.s.writeFile;
    h.s.writeFile = async (...args) => { const result = await originalWrite(...args); if (args[0] === h.s.draftUrl(h.definition.id)) {
      h.saved.definition = e.clone(args[1]); h.saved.draftEtag = result;
    } return result; };
    const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
    const updated = await h.s.copyColumn(h.saved, review, h.definition.name, () => {});
    assert.strictEqual(updated.definition.resources[0].fields[0].required, false);
    const destination = h.actual.fields[1]; assert.strictEqual(destination.required, true); assert.strictEqual(destination.enforceUniqueValues, true);
    assert.strictEqual(h.items.map(item => item.Status).join(), values.join());
  }
});
test('conversion review blocks unique collisions, stale mappings, changed source data and wrong authorization before writes', async () => {
  const h = columnCopyHarness('Number', ['1', '01']);
  const desired = h.definition.resources[0].fields[0]; desired.enforceUniqueValues = true; desired.indexed = true;
  h.saved.definition = e.clone(h.definition); h.s.readDefinition = async () => ({ definition: e.clone(h.saved.definition), etag: h.saved.draftEtag });
  let review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  assert(review.rows.some(row => /duplicate/.test(row.error)));
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /changed|resolve|review/i);
  const other = columnCopyHarness(); review = await other.s.reviewColumnCopy(other.saved, other.replacement, 'StatusReplacement');
  await rejects(() => other.s.copyColumn(other.saved, review, 'Wrong name', () => {}), /Authorize/);
  other.items[0].Status = '9';
  await rejects(() => other.s.copyColumn(other.saved, review, other.definition.name, () => {}), /changed/);
  assert(!other.events.some(event => /^(POST|MERGE|write:)/.test(event)));
  other.replacement.mappings = [{ source: '"absent"', value: '1' }];
  assert((await other.s.reviewColumnCopy(other.saved, other.replacement, 'StatusReplacement')).blockers.some(value => /stale/.test(value)));
});
test('an interrupted item copy retains original values, journals skipped work and resumes the same saved replacement after explicit recovery', async () => {
  const h = columnCopyHarness(); h.failItem = 2; let last;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, report => { last = report; }), /Run lock retained/);
  assert.strictEqual(last.status, 'Failed'); assert(last.operations.some(op => op.status === 'Uncertain')); assert(last.operations.some(op => op.status === 'Skipped'));
  await h.refresh(); assert(h.saved.runId); assert.strictEqual(h.saved.definition.columnReplacements.length, 1);
  await rejects(() => h.s.reviewColumnCopy(h.saved, h.saved.definition.columnReplacements[0], 'StatusReplacement'), /recover/);
  await h.recover(); const pending = h.saved.definition.columnReplacements[0];
  const resumed = await h.s.reviewColumnCopy(h.saved, pending, 'StatusReplacement'); assert.strictEqual(resumed.blockers.length, 0);
  const updated = await h.s.copyColumn(h.saved, resumed, h.definition.name, () => {});
  assert.strictEqual(updated.runId, ''); assert.strictEqual(updated.definition.columnReplacements, undefined);
  assert.strictEqual(h.actual.fields.length, 2); assert.strictEqual(h.items.map(item => item.Status).join(), '1,2');
  assert.strictEqual(h.items.map(item => item.StatusReplacement).join(), '1,2');
});
test('a lost create response is recovered only through the exact saved GUID/run reservation, never by adopting a same-name column', async () => {
  const h = columnCopyHarness(); h.loseCreateResponse = true;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /Response lost/);
  await h.recover(); assert.strictEqual(h.actual.fields.length, 2); assert(!h.saved.bindings[0].fields[h.replacement.targetFieldId]);
  const pending = h.saved.definition.columnReplacements[0];
  const resumed = await h.s.reviewColumnCopy(h.saved, pending, 'StatusReplacement');
  await h.s.copyColumn(h.saved, resumed, h.definition.name, () => {});
  assert.strictEqual(h.actual.fields.length, 2);
});
test('conflicting pending destination values require separate explicit overwrite approval and a fresh conditional review', async () => {
  const h = columnCopyHarness(); h.failItem = 1;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /Run lock retained/); await h.recover();
  h.items[0].StatusReplacement = 99;
  const pending = e.clone(h.saved.definition.columnReplacements[0]);
  let resumed = await h.s.reviewColumnCopy(h.saved, pending, 'StatusReplacement');
  assert(resumed.rows[0].error.includes('different value'));
  pending.overwrite = true; resumed = await h.s.reviewColumnCopy(h.saved, pending, 'StatusReplacement');
  assert.strictEqual(resumed.blockers.length, 0);
  await h.s.copyColumn(h.saved, resumed, h.definition.name, () => {});
  assert.strictEqual(h.items[0].StatusReplacement, 1); assert.strictEqual(h.items[0].Status, '1');
});
test('pending replacements block normal save/publication/portable export and remain visible as actionable compare rows', async () => {
  const h = columnCopyHarness(); h.failItem = 1;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /Run lock retained/); await h.recover();
  await rejects(() => h.s.save(h.saved.definition, h.saved), /Complete the saved column replacement/);
  await rejects(() => h.s.publish(h.saved), /pending column replacement/);
  assert.throws(() => load('solutionPackage').verifyPackage({ solution: h.saved.definition, contents: [] }), /pending column replacement/);
  const plan = await h.s.compare(h.saved, false);
  assert(plan.issues.some(issue => issue.code === 'replacement'));
  const component = managerHarness(e.clone(h.saved.definition)); component.state.stored = h.saved; component.state.tab = 'resources';
  assert(require('react-dom/server').renderToStaticMarkup(component.renderTabContent()).includes(uiStrings.ResolutionPendingDraft));
});
test('single-column registration repair reuses the parent ownership claim and never calls broad list adoption', async () => {
  const definition = solution(); definition.resources[0].fields = [field()]; const actual = live(); actual.fields = [liveField(field())];
  const saved = savedDefinition(definition); saved.bindings = [binding()];
  const s = store(); const plan = e.makePlan(definition, target, [actual], saved.bindings, false);
  s.compare = async () => plan; s.readDefinition = async () => ({ definition, etag: saved.draftEtag });
  let claims = 0; let changes; let released = 0;
  s.assertClaim = async () => { claims++; }; s.acquire = async () => {}; s.checkpoint = async (ignored, token, bindings) => { changes = bindings; };
  s.releaseLock = async () => { released++; }; s.load = async () => saved;
  await s.repairIssueRegistration(saved, plan, plan.issues[0].key, false, definition.name);
  assert.strictEqual(changes[0].fields.status.id, fieldId); assert.strictEqual(saved.bindings[0].fields.status, undefined);
  assert.strictEqual(released, 1); assert(claims >= 2);
  saved.bindings[0].fields.foreign = { id: fieldId, name: 'Status' }; definition.resources[0].fields.push(field('Foreign'));
  saved.definition = e.clone(definition);
  const updatedPlan = e.makePlan(definition, target, [actual], saved.bindings, false); s.compare = async () => updatedPlan;
  await rejects(() => s.repairIssueRegistration(saved, updatedPlan, updatedPlan.issues[0].key, false, definition.name), /another current definition ID/);
});
test('resolution dialog requires a current review, explicit acknowledgement and trimmed exact-name authorization', () => {
  const h = columnCopyHarness(); const issue = e.makePlan(h.definition, target, [h.actual], h.saved.bindings, false).issues[0];
  const Dialog = load('components/CompareResolutionDialog').CompareResolutionDialog; const component = managerHarness(h.definition);
  const dialog = new Dialog({ solution: h.definition, issue, action: 'replace', error: '',
    onReview: () => {}, onCommit: () => {}, onCancel: () => {},
    renderButton: (label, icon, action, disabled) => component.button(label, icon, action, disabled) });
  dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); };
  assert(buttonByLabel(dialog.render(), uiStrings.ResolutionCopyAndSave).props.disabled);
  dialog.props.review = { replacement: e.clone(dialog.state.replacement), field: { ...h.definition.resources[0].fields[0], internalName: dialog.state.name },
    rows: [], dependencies: [], blockers: [] };
  dialog.state.acknowledged = true; dialog.state.confirmation = ' ' + h.definition.name + ' ';
  assert.strictEqual(buttonByLabel(dialog.render(), uiStrings.ResolutionCopyAndSave).props.disabled, false);
  dialog.state.name += 'Other'; assert(buttonByLabel(dialog.render(), uiStrings.ResolutionCopyAndSave).props.disabled);
});
test('replacement draft retains the source identity and rewires views, lookup displays and packaged dataset keys atomically', () => {
  const definition = solution(); const f = field('Status', 'Number'); f.enforceUniqueValues = true; f.indexed = true;
  definition.resources[0].fields = [f];
  definition.resources[0].views = [{ id: 'main', title: 'Main', fields: ['Status'], query: '', rowLimit: 30 }];
  const other = e.blankResource(); other.id = 'other'; other.name = 'Other'; other.url = 'Lists/Other';
  const lookup = field('Parent', 'Lookup'); lookup.lookupResourceId = 'requests'; lookup.lookupField = 'Status';
  other.fields = [lookup]; definition.resources.push(other);
  definition.dataSets = [{ id: 'data', name: 'Values', resourceId: 'requests', keyFieldId: f.id, lookupDataSets: {},
    purpose: 'reference', environments: ['Test'], rows: [{ id: 'one', values: { status: 1 } }] }];
  const replacement = { resourceId: 'requests', sourceFieldId: 'status', targetFieldId: e.newId(), mappings: [], dateOrder: 'auto', timezone: 'local' };
  const before = JSON.stringify(definition); const next = cr.replacementDraft(definition, replacement, 'StatusReplacement', liveField(field()), []);
  assert.strictEqual(next.resources[0].fields[0].id, f.id); assert.strictEqual(next.resources[0].fields[0].type, 'Text');
  assert.strictEqual(next.resources[0].fields[1].id, replacement.targetFieldId);
  assert.strictEqual(next.resources[0].views[0].fields[0], 'StatusReplacement'); assert.strictEqual(next.resources[1].fields[0].lookupField, 'StatusReplacement');
  assert.strictEqual(next.dataSets[0].keyFieldId, replacement.targetFieldId); assert.strictEqual(next.dataSets[0].rows[0].values[replacement.targetFieldId], 1);
  assert.strictEqual(next.dataSets[0].rows[0].values.status, undefined); assert.strictEqual(JSON.stringify(definition), before);
});
test('post-review item ETag changes stop a column copy even when the source value is unchanged', async () => {
  const h = columnCopyHarness(); const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  h.beforeItemRead = item => { item.__metadata.etag = '"concurrent edit"'; };
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /changed after review/);
  assert.strictEqual(h.items[0].StatusReplacement, null); assert.strictEqual(h.items[0].Status, '1');
  assert(h.registry.RunId); assert(!h.events.some(event => /^MERGE:.*\/items\(1\)$/.test(event) && !event.includes('SIM')));
});
test('lost item responses remain uncertain and a fresh resumed review verifies already copied values without overwriting them', async () => {
  const h = columnCopyHarness(); h.loseItemResponse = true;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /Response lost after item write/);
  assert.strictEqual(h.items[0].StatusReplacement, 1); await h.recover();
  const resumed = await h.s.reviewColumnCopy(h.saved, h.saved.definition.columnReplacements[0], 'StatusReplacement');
  assert.strictEqual(resumed.blockers.length, 0); await h.s.copyColumn(h.saved, resumed, h.definition.name, () => {});
  assert.strictEqual(h.items[0].Status, '1'); assert.strictEqual(h.actual.fields.length, 2);
});
test('journal failures stop before data writes and keep the original column, pending reservation and recovery lock', async () => {
  const h = columnCopyHarness(); h.failJournal = true;
  const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
  await rejects(() => h.s.copyColumn(h.saved, review, h.definition.name, () => {}), /Journal unavailable.*Run lock retained/);
  assert.strictEqual(h.items[0].StatusReplacement, null); assert.strictEqual(h.items[1].StatusReplacement, null);
  assert(h.registry.RunId); assert.strictEqual(h.items.map(item => item.Status).join(), '1,2');
});
test('unregistered, foreign and same-name replacement destinations are never silently taken over', async () => {
  const h = columnCopyHarness();
  h.actual.fields.push({ ...liveField(field('StatusReplacement', 'Number')), id: viewId });
  await rejects(() => h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement'), /already exists/);
  h.actual.fields.pop(); h.s.assertClaim = async () => { throw new Error('Foreign ownership claim'); };
  await rejects(() => h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement'), /Foreign ownership/);
  assert(!h.events.some(event => /^(POST|MERGE|write:)/.test(event)));
});
test('missing registration repair changes only the chosen absent object and requires exact-name/fresh-plan approval', async () => {
  const definition = solution(); definition.resources[0].fields = [field()]; const b = binding();
  b.fields.status = { id: fieldId, name: 'Status' }; b.fields.retained = { id: viewId, name: 'Retained' };
  const saved = savedDefinition(definition); saved.bindings = [b];
  const s = store(); const plan = e.makePlan(definition, target, [live()], [b], false);
  s.compare = async () => plan; s.readDefinition = async () => ({ definition, etag: saved.draftEtag });
  let repaired; s.acquire = async () => {}; s.assertClaim = async () => {};
  s.checkpoint = async (ignored, token, bindings) => { repaired = bindings; }; s.releaseLock = async () => {}; s.load = async () => saved;
  await rejects(() => s.repairMissingIssue(saved, plan, plan.issues[0].key, false, 'wrong'), /required solution name/);
  await s.repairMissingIssue(saved, plan, plan.issues[0].key, false, definition.name);
  assert.strictEqual(repaired[0].fields.status, undefined); assert.strictEqual(repaired[0].fields.retained.id, viewId);
  assert.strictEqual(saved.bindings[0].fields.status.id, fieldId);
  s.compare = async () => ({ ...plan, fingerprint: 'changed' });
  await rejects(() => s.repairMissingIssue(saved, plan, plan.issues[0].key, false, definition.name), /changed/);
});
test('solution-owned resources show registration guidance instead of offering misleading list adoption', () => {
  const definition = solution(); const component = managerHarness(e.clone(definition));
  component.state.stored = savedDefinition(definition); component.state.stored.bindings = [binding()]; component.state.resourceId = 'requests';
  const html = require('react-dom/server').renderToStaticMarkup(component.renderResources());
  assert(html.includes(uiStrings.ResolutionOwnedResourceHelp)); assert.strictEqual(buttonByLabel(component.renderResources(), uiStrings.Adopt), undefined);
});
test('reviewed Boolean, Choice and MultiChoice copies preserve source values and exact destination types', async () => {
  for (const [type, values] of [['Boolean', ['true', 'false']], ['Choice', ['Ready', 'Done']], ['MultiChoice', ['Ready', 'Done']]]) {
    const h = columnCopyHarness(type, values); const review = await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
    assert.strictEqual(review.blockers.length, 0); await h.s.copyColumn(h.saved, review, h.definition.name, () => {});
    assert.strictEqual(h.items.map(item => item.Status).join(), values.join());
    if (type === 'Boolean') { assert.strictEqual(h.items[0].StatusReplacement, true); assert.strictEqual(h.items[1].StatusReplacement, false); }
    if (type === 'Choice') { assert.strictEqual(h.items[0].StatusReplacement, 'Ready'); }
    if (type === 'MultiChoice') { assert.strictEqual(h.items[0].StatusReplacement.results.join(), 'Ready'); }
  }
});

function dialogHarness(Dialog, properties, component = managerHarness(solution())) {
  const dialog = new Dialog({ error: '', onCancel: () => {}, renderButton: component.button.bind(component), ...properties });
  dialog.setState = update => { dialog.state = Object.assign({}, dialog.state, update); };
  return dialog;
}
function htmlOf(element) { return require('react-dom/server').renderToStaticMarkup(element); }
test('both manual identity shortcuts gain always-icon accessible browse controls without automatic mutations', async () => {
  const definition = solution(); let reads = 0;
  const entry = { id: listId, title: 'Actual requests', kind: 'list', url: '/sites/test/Lists/WFMRequests', owner: '' };
  const component = managerHarness(definition, { browseResources: async () => { reads++; return [entry]; } });
  component.state.stored = savedDefinition(definition); component.state.resourceId = 'requests';
  for (const mode of ['text', 'iconText', 'icon']) {
    component.props.buttonDisplayMode = mode;
    const capture = component.pickerInput(uiStrings.CaptureId, '', 'capture');
    assert(controlByLabel(capture, uiStrings.CaptureId));
    const button = buttonByLabel(capture, uiStrings.ResourcePickerBrowse);
    assert(htmlOf(button).includes('ms-Icon--Search')); assert(htmlOf(button).includes('gc-visually-hidden'));
    assert.strictEqual(button.props.title, button.props['aria-label']);
  }
  await component.openResourcePicker('capture');
  assert.strictEqual(reads, 1); assert.strictEqual(component.state.design, definition);
  assert.strictEqual(component.state.resourcePicker.mode, 'capture');
  component.selectPickedResource(entry, false);
  assert.strictEqual(component.state.captureId, listId); assert.strictEqual(component.state.resourcePicker, undefined);
  assert.strictEqual(component.state.design, definition); assert.strictEqual(component.state.stored.bindings.length, 0);
});
test('picker selection explicitly stages an actual unbound URL and requires Save before adoption', async () => {
  const definition = solution(); const before = JSON.stringify(definition);
  const entry = { id: listId, title: 'Existing requests', kind: 'list', url: '/sites/test/Lists/ActualRequests', owner: '' };
  const component = managerHarness(definition, { browseResources: async () => [entry] });
  component.state.stored = savedDefinition(e.clone(definition)); component.state.resourceId = 'requests';
  await component.openResourcePicker('adopt');
  component.selectPickedResource(entry, false);
  assert(component.state.error.includes('selected URL differs')); assert.strictEqual(JSON.stringify(component.state.design), before);
  component.selectPickedResource(entry, true);
  assert.strictEqual(component.state.design.resources[0].url, 'Lists/ActualRequests');
  assert.strictEqual(component.state.stored.definition.resources[0].url, 'Lists/WFMRequests');
  assert.strictEqual(component.state.adoptionId, listId); assert(component.dirty());
  assert(buttonByLabel(component.renderResources(), uiStrings.Adopt).props.disabled);
});
test('picker rejects stale drafts, foreign ownership and bound URL changes without changing saved state', async () => {
  for (const change of ['stale', 'owner', 'bound']) {
    const definition = solution(); const entry = { id: listId, title: 'Requests', kind: 'list', url: '/sites/test/Lists/WFMRequests', owner: '' };
    const component = managerHarness(definition, { browseResources: async () => [entry] });
    component.state.stored = savedDefinition(e.clone(definition)); component.state.resourceId = 'requests';
    await component.openResourcePicker('adopt');
    if (change === 'stale') { component.state.design = e.clone(definition); component.state.design.notes = 'Changed'; }
    if (change === 'owner') { entry.owner = 'Another solution'; }
    if (change === 'bound') { component.state.stored.bindings = [binding()]; }
    component.selectPickedResource(entry, true);
    assert(component.state.error); assert.strictEqual(component.state.adoptionId, '');
    assert.strictEqual(component.state.stored.definition.resources[0].url, 'Lists/WFMRequests');
  }
});
test('picker filtering, type restriction, reviewed selection and 20-row paging do not depend on pasted URLs', () => {
  const entries = Array.from({ length: 25 }, (_, i) => ({ id: String(i), title: 'Request ' + i,
    kind: 'list', url: '/sites/test/Lists/Request' + i, owner: i === 0 ? 'Other' : '' }));
  let picked;
  const Dialog = load('components/ResourcePickerDialog').ResourcePickerDialog;
  const dialog = dialogHarness(Dialog, { entries, kind: 'list', expectedUrl: '/sites/test/Lists/Desired',
    onSelect: (entry, align) => { picked = { entry, align }; } });
  assert.strictEqual((htmlOf(dialog.render()).match(/<tr/g) || []).length, 21);
  dialog.state.page = 1; assert.strictEqual((htmlOf(dialog.render()).match(/<tr/g) || []).length, 6);
  dialog.state.page = 0; dialog.state.selected = '1';
  assert(buttonByLabel(dialog.render(), uiStrings.ResourcePickerUse).props.disabled);
  controlByLabel(dialog.render(), uiStrings.ResourcePickerAlignUrl).props.onChange({ currentTarget: { checked: true } });
  buttonByLabel(dialog.render(), uiStrings.ResourcePickerUse).props.onClick();
  assert.strictEqual(picked.entry, entries[1]); assert.strictEqual(picked.align, true);
  dialog.state.selected = '0'; assert(buttonByLabel(dialog.render(), uiStrings.ResourcePickerUse).props.disabled);
  controlByLabel(dialog.render(), uiStrings.ResourcePickerFilter).props.onChange({ currentTarget: { value: 'Request24' } });
  assert.strictEqual(dialog.state.page, 0); assert.strictEqual(dialog.state.selected, '');
  assert.strictEqual((htmlOf(dialog.render()).match(/<tr/g) || []).length, 2);
  assert(controlByLabel(dialog.render(), uiStrings.ResourcePickerKind).props.disabled);
});
test('browse API excludes manager/built-in/unsupported/out-of-web targets and exposes registered ownership without writes', async () => {
  const s = store(); const make = (Id, Title, url, BaseTemplate = 100, Description = '') => ({
    Id, Title, BaseTemplate, Description, RootFolder: { ServerRelativeUrl: url }
  });
  s.lists = async () => [
    make(listId, 'Available', '/sites/test/Lists/Available'), make(fieldId, 'Owned', '/sites/test/Lists/Owned'),
    make(viewId, 'Documents', '/sites/test/TeamDocs', 101), make(e.newId(), 'Manager', '/sites/test/SIMDefinitions', 101, '[SPS-SIM:1:SIM]'),
    make(e.newId(), 'Pages', '/sites/test/SitePages', 101), make(e.newId(), 'Calendar', '/sites/test/Lists/Calendar', 106),
    make(e.newId(), 'Outside', '/sites/other/Lists/Outside'), make(e.newId(), 'Unsupported URL', '/sites/test/Lists/Has Spaces')
  ];
  const owned = binding(); owned.listId = fieldId;
  s.collection = async () => [{ Title: 'Other Solution', Bindings: JSON.stringify([owned]) }];
  s.request = async () => { throw new Error('Browsing must not write or inspect all fields/items'); };
  const entries = await s.browseResources();
  assert.strictEqual(entries.length, 3); assert.strictEqual(entries.find(entry => entry.id === fieldId).owner, 'Other Solution / requests');
  assert.strictEqual(entries.find(entry => entry.id === viewId).kind, 'library');
});
test('import mapping has one body scroll, expanded mappings and collapsed preview without bypassing validation', async () => {
  const h = await dataMappingHarness('Code,Name,Tags\nCA,Canada,One\n');
  const html = htmlOf(h.dialog.render());
  assert(html.includes('sim-dialog-body')); assert(html.includes('<details open=""><summary>' + uiStrings.DataImportMapping));
  assert(html.includes('<details><summary>' + uiStrings.DataImportPreview));
  assert(!buttonByLabel(h.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  const invalid = await dataMappingHarness('Code,Status\nCA,Unavailable\n', false, {}, choiceDefinition());
  assert(buttonByLabel(invalid.dialog.render(), uiStrings.DataImportCommit).props.disabled);
  assert(htmlOf(invalid.dialog.render()).includes('role="alert"'));
  assert(htmlOf(invalid.dialog.render()).indexOf('role="alert"') < htmlOf(invalid.dialog.render()).indexOf('<details'));
});
test('native design history sorts numeric version identities newest-first rather than lexical labels', async () => {
  const s = store();
  s.collection = async () => [1, 9, 10, 2].map(i => ({ ID: i * 512, VersionLabel: i + '.0',
    Created: '2027-01-15T00:00:00.000Z', CreatedBy: { Title: 'Test author' } }));
  const history = await s.history(savedDefinition(solution()));
  assert.strictEqual(history.map(row => row.label).join(','), '10.0,9.0,2.0,1.0');
});
test('solution and resource history show exactly 20 entries per page and reset on refresh/scope/solution changes', async () => {
  const entries = Array.from({ length: 25 }, (_, i) => ({ id: i + 1, label: (i + 1) + '.0', author: 'Test author', created: '2027-01-15T12:00:00.000Z' }));
  const component = managerHarness(solution(), { history: async () => entries });
  component.state.stored = savedDefinition(component.state.design);
  await component.selectTab('history'); assert.strictEqual(component.state.history[0].label, '25.0');
  assert.strictEqual((htmlOf(component.renderHistory()).match(/<tr/g) || []).length, 21);
  component.state.historyPage = 1; assert.strictEqual((htmlOf(component.renderHistory()).match(/<tr/g) || []).length, 6);
  await component.selectTab('history', 'requests'); assert.strictEqual(component.state.historyPage, 0);
  assert.strictEqual(component.state.historyResourceId, 'requests');
  component.state.historyPage = 1; component.state.runPage = 2;
  await component.setStored(savedDefinition(solution(), 2), '');
  assert.strictEqual(component.state.historyPage, 0); assert.strictEqual(component.state.runPage, 0); assert.strictEqual(component.state.runs.length, 0);
});
test('run history sorts by native recorded time then ID, with bounded metadata and full reports kept separate', async () => {
  const definition = solution(); const rows = Array.from({ length: 25 }, (_, i) => ({ Id: i + 1, Title: e.newId(),
    ReleaseId: 'snapshot-id', Status: 'Succeeded', Created: '2027-01-' + ('0' + (i + 1)).slice(-2) + 'T12:00:00.000Z' }));
  let reads = 0;
  const component = managerHarness(definition, { runs: async () => rows, readRun: async id => {
    reads++; return { id, solutionId: definition.id, releaseId: 'snapshot-id', started: rows.find(row => row.Title === id).Created,
      finished: '2027-01-26T12:00:00.000Z', status: 'Succeeded', error: '', operations: [{ key: 'x', label: 'Actual operation', status: 'Succeeded', error: '' }],
      source: 'snapshot', sourceVersion: '10.0', componentVersion: '1.0.0.61', operationKind: 'Infrastructure' };
  } });
  component.state.stored = savedDefinition(definition);
  await component.selectTab('runs'); assert.strictEqual(reads, 20); assert.strictEqual(component.state.runs[0].Id, 25);
  assert.strictEqual((htmlOf(component.renderRuns()).match(/<tr/g) || []).length, 21);
  const metadata = component.state.runDetails[rows[24].Title].metadata;
  assert.strictEqual(metadata.sourceVersion, '10.0'); assert.strictEqual(metadata.operations, undefined);
  const html = htmlOf(component.renderRuns()); assert(html.includes('Version 10.0')); assert(html.includes('snapshot-id'));
  await component.changeRunPage(1); assert.strictEqual(reads, 25); assert.strictEqual((htmlOf(component.renderRuns()).match(/<tr/g) || []).length, 6);
  await component.changeRunPage(0); assert.strictEqual(reads, 25);
  await buttonByLabel(component.renderRuns(), uiStrings.RunViewReport).props.onClick();
  assert.strictEqual(reads, 26); assert.strictEqual(component.state.historyReport.operations[0].label, 'Actual operation');
});
test('unavailable legacy run versions and report-read failures are explicit without hiding other rows', async () => {
  const definition = solution(); const rows = [{ Id: 1, Title: 'older', ReleaseId: 'old-snapshot', Status: 'Failed', Created: '2027-01-15T12:00:00.000Z' },
    { Id: 2, Title: 'missing', ReleaseId: 'old-snapshot', Status: 'Failed', Created: '2027-01-16T12:00:00.000Z' }];
  const component = managerHarness(definition, { runs: async () => rows, readRun: async id => {
    if (id === 'missing') { throw new Error('Report removed'); }
    return { id, solutionId: definition.id, releaseId: 'old-snapshot', status: 'Failed', started: '', finished: '', operations: [], error: '' };
  } });
  component.state.stored = savedDefinition(definition); await component.selectTab('runs');
  const html = htmlOf(component.renderRuns());
  assert(html.includes('Report removed')); assert(html.includes(uiStrings.RunLegacyVersion));
  assert(html.includes(uiStrings.RunRecorded)); assert.strictEqual((html.match(/<tr/g) || []).length, 3);
  assert.strictEqual(component.state.error, '');
});
test('snapshot publication records the precise source design version before publishing Current Release', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const saved = savedDefinition(solution()); const events = [];
  s.readDefinition = async () => ({ definition: saved.definition, etag: saved.draftEtag, version: '10.0' });
  s.acquire = async () => events.push('acquire'); s.load = async () => saved;
  s.writeFile = async (url, value, etag, solutionId, type) => { events.push({ type, value }); };
  s.releaseLock = async (id, token, properties) => events.push({ published: properties.CurrentRelease });
  await s.publish(saved);
  const audit = events.find(event => event.type === 'ReleaseAudit').value;
  assert.strictEqual(audit.sourceVersion, '10.0'); assert.strictEqual(audit.draftEtag, saved.draftEtag);
  assert.strictEqual(audit.componentVersion, require('../config/package-solution.json').solution.version);
  assert.strictEqual(events[events.length - 1].published, audit.releaseId);
  assert.strictEqual(events.find(event => event.type === 'Release').value.releaseId, audit.releaseId);
  assert.strictEqual(saved.definition.releaseId, '');
});
test('missing native version prevents publication without writes; audit-write failure retains the acquired lock', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const saved = savedDefinition(solution()); let acquired = 0; let unlocked = 0;
  s.acquire = async () => acquired++; s.releaseLock = async () => unlocked++;
  s.readDefinition = async () => ({ definition: saved.definition, etag: saved.draftEtag });
  await rejects(() => s.publish(saved), /saved design version/); assert.strictEqual(acquired, 0);
  s.readDefinition = async () => ({ definition: saved.definition, etag: saved.draftEtag, version: '9.0' });
  s.writeFile = async (url, value, etag, id, type) => { if (type === 'ReleaseAudit') { throw new Error('Audit write interrupted'); } };
  await rejects(() => s.publish(saved), /Audit write interrupted/); assert.strictEqual(acquired, 1); assert.strictEqual(unlocked, 0);
});
test('load validates snapshot audit identities and preserves honest unknown versions for legacy snapshots', async () => {
  const s = store(); s.libraryUrl = '/sites/test/SIMDefinitions'; const definition = solution(); const release = e.newId();
  let audit = { solutionId: definition.id, releaseId: release, sourceVersion: '10.0' }; let exists = true;
  s.request = async path => path.endsWith('/$value') ? audit : {
    Id: 1, SolutionId: definition.id, CurrentRelease: release, Bindings: '[]', __metadata: { etag: '"1"' }
  };
  s.readDefinition = async () => ({ definition, etag: '"draft"', version: '12.0' });
  s.collection = async () => exists ? [{ Name: s.auditName(definition.id, release) }] : [];
  const loaded = await s.load(1); assert.strictEqual(loaded.draftVersion, '12.0'); assert.strictEqual(loaded.currentReleaseVersion, '10.0');
  audit = { ...audit, solutionId: 'foreign' }; await rejects(() => s.load(1), /audit identity/);
  exists = false; assert.strictEqual((await s.load(1)).currentReleaseVersion, undefined);
});
test('new infrastructure and data journals record snapshot version and executing component version', async () => {
  const h = executionHarness(); h.stored.currentReleaseVersion = '17.0'; h.stored.draftVersion = '21.0';
  const report = await h.s.apply(h.stored, h.approved, false, h.approved.solution.name, () => {});
  assert.strictEqual(report.source, 'snapshot'); assert.strictEqual(report.sourceVersion, '17.0');
  assert.strictEqual(report.operationKind, 'Infrastructure'); assert.strictEqual(report.componentVersion, require('../config/package-solution.json').solution.version);
  const d = dataAdapterHarness(); d.stored.currentReleaseVersion = '18.0';
  const reviewed = await d.s.reviewData(d.stored);
  const deployed = await d.s.deployData(d.stored, reviewed, false, reviewed.solution.name, () => {});
  assert.strictEqual(deployed.sourceVersion, '18.0'); assert.strictEqual(deployed.operationKind, 'Data');
});
test('new page deployment, draft-page and column-replacement journals identify the actual source version', async () => {
  const p = pageAdapterHarness(); p.stored.currentReleaseVersion = '17.0';
  const reviewed = await p.s.reviewPages(p.stored);
  const pages = await p.s.deployPages(p.stored, reviewed, false, reviewed.solution.name, () => {});
  assert.strictEqual(pages.sourceVersion, '17.0'); assert.strictEqual(pages.operationKind, 'Pages');
  const created = pageCreationHarness(); created.stored.draftVersion = '21.0';
  const creation = await created.s.reviewPageCreation(created.stored);
  const draft = await created.s.createDraftPages(created.stored, creation, () => {});
  assert.strictEqual(draft.source, 'draft'); assert.strictEqual(draft.sourceVersion, '21.0'); assert.strictEqual(draft.operationKind, 'PageCreation');
  const c = columnCopyHarness(); c.saved.draftVersion = '22.0'; c.saved.currentReleaseVersion = '17.0'; let copy;
  const replacement = await c.s.reviewColumnCopy(c.saved, c.replacement, 'StatusReplacement');
  await c.s.copyColumn(c.saved, replacement, c.definition.name, value => { copy = value; });
  assert.strictEqual(copy.source, 'draft'); assert.strictEqual(copy.sourceVersion, '22.0'); assert.strictEqual(copy.operationKind, 'ColumnReplacement');
});
test('top-level Import and Export are adjacent and the advanced editor no longer duplicates transfer commands', async () => {
  const component = managerHarness(solution(), { publishedReleases: async () => [], issues: { connect: async () => false } });
  component.state.stored = savedDefinition(component.state.design);
  const html = htmlOf(component.render());
  assert(html.indexOf(uiStrings.ExportPackage) > html.indexOf(uiStrings.ImportPackage));
  assert(!buttonByLabel(component.renderDocuments(), uiStrings.ExportPackage));
  assert(!buttonByLabel(component.renderAdvanced(), uiStrings.Export));
  assert(controlByLabel(component.renderAdvanced(), uiStrings.Json));
  await component.openSolutionExport(); assert.strictEqual(component.state.solutionExport.sources[0].key, 'draft');
  assert.strictEqual(component.state.exportReviewed, false);
});
test('export format and source changes invalidate dialog approval; unreviewed downloads never fire', () => {
  const Dialog = load('components/SolutionExportDialog').SolutionExportDialog; let exported = 0;
  const dialog = dialogHarness(Dialog, { name: 'Example', sources: [{ key: 'draft', text: 'Draft' }], onExport: () => exported++ });
  buttonByLabel(dialog.render(), uiStrings.TransferExport).props.onClick(); assert.strictEqual(exported, 0);
  controlByLabel(dialog.render(), uiStrings.ExportReview).props.onChange({ currentTarget: { checked: true } });
  assert(!buttonByLabel(dialog.render(), uiStrings.TransferExport).props.disabled);
  controlByLabel(dialog.render(), uiStrings.TransferFormat).props.onChange({ currentTarget: { value: 'json' } });
  assert.strictEqual(dialog.state.reviewed, false); assert(htmlOf(dialog.render()).includes(uiStrings.TransferJsonHelp));
  dialog.state.reviewed = true; buttonByLabel(dialog.render(), uiStrings.TransferExport).props.onClick(); assert.strictEqual(exported, 1);
});
test('reviewed exports retain exact selected draft/current/historical sources and supporting content for ZIP', async () => {
  const value = packageValue(); const component = managerHarness(value.solution); const saved = savedDefinition(value.solution);
  const current = e.clone(value.solution); current.releaseId = e.newId(); const historical = e.clone(value.solution); historical.releaseId = e.newId();
  let contentReads = 0; let download;
  component.state.stored = saved; component.props.store.release = async () => current;
  component.props.store.publishedDefinition = async (stored, id) => { assert.strictEqual(id, historical.releaseId); return historical; };
  component.props.store.packageContents = async definition => { contentReads++; return { ...value, solution: definition }; };
  component.downloadBytes = (name, bytes) => { download = { name, bytes }; };
  component.download = (name, definition, reviewed) => { assert.strictEqual(reviewed, true); download = { name, definition }; };
  for (const source of ['draft', 'current', historical.releaseId]) {
    component.state.solutionExport = { solutionId: saved.definition.id, draftEtag: saved.draftEtag, sources: [{ key: source, text: source }] };
    await component.exportSelection(source, 'zip'); assert.strictEqual(component.state.error, '');
    const imported = await load('solutionPackage').importPackage(download.bytes);
    assert.strictEqual(imported.solution.releaseId, source === 'draft' ? '' : source === 'current' ? current.releaseId : historical.releaseId);
    assert.strictEqual(imported.contents[0].bytes.length, value.contents[0].bytes.length);
  }
  assert.strictEqual(contentReads, 3);
  component.state.solutionExport = { solutionId: saved.definition.id, draftEtag: saved.draftEtag, sources: [{ key: 'current', text: 'Current' }] };
  await component.exportSelection('current', 'json'); assert.strictEqual(download.definition, current); assert.strictEqual(contentReads, 3);
  component.state.solutionExport = { solutionId: saved.definition.id, draftEtag: 'stale', sources: [{ key: 'draft', text: 'Draft' }] };
  await component.exportSelection('draft', 'zip'); assert(component.state.error); assert.strictEqual(contentReads, 3);
});
test('unified import preserves advanced JSON staging with no save or provisioning and cancel leaves the draft unchanged', async () => {
  const definition = solution(); const component = managerHarness(undefined);
  component.readTextFile = async () => JSON.stringify(definition);
  const input = { files: [{ name: 'definition.JSON', size: 100 }], value: 'selected' };
  component.readPackageUpload({ currentTarget: input });
  await new Promise(resolve => setTimeout(resolve, 0));
  assert.strictEqual(input.value, ''); assert.strictEqual(component.state.design.id, definition.id); assert.strictEqual(component.state.stored, undefined);
  assert.strictEqual(component.state.tab, 'settings'); assert.strictEqual(component.state.design.releaseId, '');
  const before = JSON.stringify(component.state.design);
  component.readPackageUpload({ currentTarget: { files: [], value: '' } });
  assert.strictEqual(JSON.stringify(component.state.design), before);
});
test('late JSON import cannot overwrite a now-dirty draft or bypass a retained run lock', async () => {
  for (const locked of [false, true]) {
    const component = managerHarness(solution()); let read = 0;
    if (locked) { component.state.stored = savedDefinition(component.state.design); component.state.stored.runId = e.newId(); }
    component.readTextFile = async () => { read++; return JSON.stringify(solution()); };
    const before = JSON.stringify(component.state.design);
    component.readPackageUpload({ currentTarget: { files: [{ name: 'definition.json', size: 10 }], value: 'selected' } });
    await new Promise(resolve => setTimeout(resolve, 0));
    assert(component.state.error); assert.strictEqual(read, 0); assert.strictEqual(JSON.stringify(component.state.design), before);
  }
});
test('run report reads reject mismatched, malformed and invalid-version journals but retain legacy reports', async () => {
  const s = store(); const id = e.newId();
  const report = { id, solutionId: 'solution', releaseId: '', target, started: '', finished: '', status: 'Failed', error: '', operations: [] };
  let value = report; s.request = async () => value;
  assert.strictEqual(await s.readRun(id), report);
  for (const changes of [{ id: e.newId() }, { operations: undefined }, { sourceVersion: 'not a version' }, { source: 'invalid' }]) {
    value = { ...report, ...changes }; await rejects(() => s.readRun(id), /identity\/content/);
  }
});
test('run history preserves native status and explicitly surfaces a conflicting journal status', () => {
  const component = managerHarness(solution()); component.state.runs = [{ Id: 1, Title: 'run', Status: 'Failed', ReleaseId: '' }];
  component.state.runDetails.run = { metadata: { id: 'run', releaseId: '', status: 'Running', started: '', finished: '' } };
  const html = htmlOf(component.renderRuns());
  assert(html.includes('Failed')); assert(html.includes(uiStrings.RunJournalStatus)); assert(html.includes('Running'));
});
test('empty history and run pagers render safely under React 15 without visible navigation or invented pages', () => {
  const component = managerHarness(solution());
  const history = htmlOf(component.renderHistory()); const runs = htmlOf(component.renderRuns());
  assert(history.includes(uiStrings.NoHistory)); assert(runs.includes(uiStrings.NoRuns));
  assert(!history.includes('<nav')); assert(!runs.includes('<nav'));
  assert(!history.includes('Page 1 of')); assert(!runs.includes('Page 1 of'));
});

function recreationHarness(values = [], environment = undefined) {
  const h = columnCopyHarness('Choice', values); h.s.environment = environment;
  h.s.checkEnvironment = async () => h.configured === true;
  h.configured = false;
  h.review = (allowDataLoss = false, previous) => h.s.reviewColumnRecreation(h.saved, 'requests', 'status', allowDataLoss, previous);
  h.commit = review => h.s.recreateColumn(h.saved, review, h.saved.definition.name + ' ', true, () => {});
  return h;
}
for (const environment of [undefined, 'Dev', 'Test', 'Production']) {
  test('empty column recreation preserves name/logical ID and changes only physical binding in ' + environment, async () => {
    const h = recreationHarness([], environment); const reviewed = await h.review();
    h.s.checkEnvironment = async () => { throw new Error('Empty recreation must not require environment configuration'); };
    assert.strictEqual(reviewed.itemCount, 0); assert.strictEqual(reviewed.blockers.length, 0);
    assert(!h.events.some(event => /^POST:|^MERGE:|^DELETE:|^write:/.test(event)));
    const updated = await h.commit(reviewed);
    assert.strictEqual(updated.runId, ''); assert.strictEqual(updated.definition.columnRecreations, undefined);
    assert.strictEqual(updated.definition.resources[0].fields.length, 1);
    assert.strictEqual(updated.definition.resources[0].fields[0].id, 'status');
    assert.strictEqual(updated.bindings[0].fields.status.name, 'Status');
    assert.strictEqual(updated.bindings[0].fields.status.id, reviewed.recreation.targetGuid);
    assert.notStrictEqual(updated.bindings[0].fields.status.id, fieldId);
    assert.strictEqual(h.actual.fields.length, 1); assert.strictEqual(h.actual.fields[0].type, 'Choice');
    assert.strictEqual(h.items.length, 0);
    const report = Object.values(h.reports).filter(value => value.operations)[0];
    assert.strictEqual(report.operationKind, 'ColumnRecreation'); assert.strictEqual(report.status, 'Succeeded');
    assert(report.operations.every(op => op.status === 'Succeeded'));
    const pendingWrite = h.events.indexOf('write:draft');
    assert(pendingWrite >= 0 && pendingWrite < h.events.findIndex(event => event.startsWith('DELETE:')));
  });
}
for (const environment of [undefined, 'Dev', 'Test', 'Production']) {
  test('populated recreation requires confirmed Dev/Test plus explicit discard approval in ' + environment, async () => {
    const h = recreationHarness(['sample'], environment);
    assert((await h.review(true)).blockers.length);
    h.configured = true;
    assert((await h.review(false)).blockers.length);
    const review = await h.review(true);
    if (environment === 'Dev' || environment === 'Test') {
      assert.strictEqual(review.blockers.length, 0);
      h.items[0].OtherColumn = 'unchanged';
      const fresh = await h.review(true, review.recreation);
      await h.commit(fresh);
      assert.strictEqual(h.items.length, 1); assert.strictEqual(h.items[0].Id, 1);
      assert.strictEqual(h.items[0].OtherColumn, 'unchanged'); assert.strictEqual(h.items[0].Status, null);
      assert(!h.events.some(event => /MERGE:.*\/items\(1\)/.test(event) && !event.includes('SIM')));
    } else {
      assert(review.blockers.length);
      await rejects(h.commit(review), /blockers/);
      assert(!h.events.some(event => event.startsWith('DELETE:')));
    }
  });
}
test('recreation refuses changed items/ETags, exact-name mismatch and unpaused writers before deletion', async () => {
  const h = recreationHarness(['sample'], 'Dev'); h.configured = true;
  const review = await h.review(true);
  await rejects(h.s.recreateColumn(h.saved, review, 'different', true, () => {}), /exact reviewed solution/);
  await rejects(h.s.recreateColumn(h.saved, review, h.saved.definition.name, false, () => {}), /Pause other writers/);
  h.items[0].__metadata.etag = '"changed"';
  await rejects(h.commit(review), /review changed/);
  assert(!h.events.some(event => event.startsWith('DELETE:')));
});
test('late items block an empty-container recreation before any deletion even with an unchanged item count claim', async () => {
  const h = recreationHarness(); const review = await h.review();
  h.items.push({ Id: 1, __metadata: { etag: '"late"' } });
  await rejects(h.commit(review), /count\/ETags/);
  assert(!h.events.some(event => event.startsWith('DELETE:')));
});
test('recreation blocks protected fields, formula dependencies, content-type links and unmanaged views', async () => {
  const protectedField = recreationHarness(); protectedField.actual.fields[0].protected = true;
  await rejects(protectedField.review(), /protected/);
  const formula = recreationHarness();
  formula.actual.fields.push({ ...formula.actual.fields[0], id: e.newId(), internalName: 'Formula',
    title: 'Formula', type: 'Calculated', references: ['Status'] });
  assert((await formula.review()).blockers.some(value => /Formula dependency/.test(value)));
  const links = recreationHarness(); links.contentTypes = [{ StringId: '0x0100AA', Name: 'Custom Item' }];
  links.defaultContentTypeId = '0x0100BB';
  links.contentTypes.push({ StringId: links.defaultContentTypeId, Name: 'Item', ReadOnly: false, Sealed: false });
  links.fieldLinks = [{ Id: fieldId, Name: 'Status' }];
  assert((await links.review()).blockers.some(value => /content-type field link/.test(value)));
  const views = recreationHarness(); views.actual.views = [{ id: listId, title: 'Foreign View', fields: ['Status'], references: [], query: '', rowLimit: 20 }];
  assert((await views.review()).blockers.some(value => /Unmanaged view/.test(value)));
});
test('data-loss approval cannot bypass populated required or unique target constraints', async () => {
  for (const key of ['required', 'enforceUniqueValues']) {
    const h = recreationHarness(['sample'], 'Test'); h.configured = true;
    h.definition.resources[0].fields[0][key] = true;
    h.saved.definition.resources[0].fields[0][key] = true;
    if (key === 'enforceUniqueValues') {
      h.definition.resources[0].fields[0].indexed = true;
      h.saved.definition.resources[0].fields[0].indexed = true;
    }
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.saved.definition, h.saved.draftEtag); await h.refresh();
    assert((await h.review(true)).blockers.some(value => /optional, non-unique/.test(value)));
  }
});
for (const loss of ['loseDeleteResponse', 'loseCreateResponse']) {
  test('recreation safely resumes exact durable identities after ' + loss, async () => {
    const h = recreationHarness(); const review = await h.review(); h[loss] = true;
    await rejects(h.commit(review), /Run lock retained/);
    assert(h.registry.RunId); await h.recover();
    assert.strictEqual(h.saved.definition.columnRecreations[0].targetGuid, review.recreation.targetGuid);
    assert(e.makePlan(h.saved.definition, h.s.webUrl, [h.actual], h.saved.bindings, false).blockers.length);
    await rejects(h.s.save(h.saved.definition, h.saved), /column replacement/);
    await rejects(h.s.publish(h.saved), /pending column/);
    assert.throws(() => packages.verifyPackage({ solution: h.saved.definition, contents: [] }), /pending column/);
    const resumed = await h.review(); const updated = await h.commit(resumed);
    assert.strictEqual(updated.runId, ''); assert.strictEqual(updated.definition.columnRecreations, undefined);
    assert.strictEqual(h.actual.fields.length, 1);
    assert.strictEqual(updated.bindings[0].fields.status.id, review.recreation.targetGuid);
    assert.strictEqual(h.events.filter(event => event.startsWith('DELETE:')).length, 1);
    assert.strictEqual(h.events.filter(event => event.endsWith('/fields/createFieldAsXml') && event.startsWith('POST:')).length, 1);
  });
}
test('pending recreation cannot adopt a foreign same-name column or a mismatched run journal', async () => {
  const h = recreationHarness(); const review = await h.review(); h.loseDeleteResponse = true;
  await rejects(h.commit(review), /Run lock retained/); await h.recover();
  h.actual.fields.push({ ...liveField(field()), id: listId });
  await rejects(h.review(), /conflicting column/);
  h.actual.fields.length = 0;
  const journal = Object.values(h.reports).filter(value => value.operations)[0];
  journal.solutionId = 'foreign';
  await rejects(h.review(), /reservation/);
});
test('pending recreation metadata strictly validates GUIDs, view identities and mutual exclusion', () => {
  const definition = solution();
  definition.resources[0].fields = [field()];
  const pending = { resourceId: 'requests', fieldId: 'status', sourceGuid: fieldId,
    targetGuid: cr.replacementGuid(e.newId()), viewIds: [], allowDataLoss: false, reservation: e.newId() };
  definition.columnRecreations = [pending]; e.validateSolution(definition);
  pending.targetGuid = pending.sourceGuid; assert.throws(() => e.validateSolution(definition), /physical identities/);
  pending.targetGuid = cr.replacementGuid(e.newId()); pending.viewIds = ['foreign'];
  assert.throws(() => e.validateSolution(definition), /view identities/);
  pending.viewIds = []; pending.allowDataLoss = 'yes';
  assert.throws(() => e.validateSolution(definition), /data-loss approval/);
  pending.allowDataLoss = false;
  const targetFieldId = e.newId(); definition.resources[0].fields.push({ ...field('Replacement'), id: targetFieldId });
  definition.columnReplacements = [{ resourceId: 'requests', sourceFieldId: 'status', targetFieldId,
    dateOrder: 'auto', timezone: 'local', mappings: [] }];
  assert.throws(() => e.validateSolution(definition), /pending column resolution/);
});
test('owned views are restored and interrupted restoration resumes without a second delete/create', async () => {
  const h = recreationHarness();
  const view = { id: 'current', title: 'Current', fields: ['Title', 'Status'], query: '', rowLimit: 100 };
  h.definition.resources[0].views = [view]; h.saved.definition.resources[0].views = [e.clone(view)];
  h.actual.views = [{ id: viewId, title: view.title, fields: view.fields.slice(), query: view.query, rowLimit: view.rowLimit, references: [] }];
  const bindings = h.saved.bindings; bindings[0].views.current = { id: viewId, name: view.title };
  h.registry.Bindings = JSON.stringify(bindings);
  await h.s.writeFile(h.s.draftUrl(h.definition.id), h.saved.definition, h.saved.draftEtag); await h.refresh();
  const reviewed = await h.review();
  assert.strictEqual(reviewed.blockers.length, 0); assert.strictEqual(reviewed.recreation.viewIds[0], 'current');
  h.failViewAdd = true; await rejects(h.commit(reviewed), /View restoration interrupted.*Run lock retained/);
  assert.strictEqual(h.actual.views[0].fields.length, 0);
  await h.recover(); const resumed = await h.review(); assert.strictEqual(resumed.blockers.length, 0);
  await h.commit(resumed);
  assert.strictEqual(JSON.stringify(h.actual.views[0].fields), JSON.stringify(view.fields));
  assert.strictEqual(h.events.filter(event => event.startsWith('DELETE:')).length, 1);
  assert.strictEqual(h.events.filter(event => event.endsWith('/fields/createFieldAsXml') && event.startsWith('POST:')).length, 1);
});
test('pending recreation centrally blocks other run acquisitions, portable JSON transfer and snapshot execution', async () => {
  const h = recreationHarness(); const review = await h.review(); h.loseDeleteResponse = true;
  await rejects(h.commit(review), /Run lock retained/); await h.recover();
  await rejects(h.s.acquire(h.saved, e.newId()), /pending column/);
  await rejects(store().release(h.saved), /pending column recreation/);
  const component = managerHarness(h.saved.definition); component.state.stored = h.saved;
  await component.openSolutionExport(); assert.strictEqual(component.state.solutionExport, undefined);
  assert(component.state.error.includes(uiStrings.ResolutionPendingDraft));
  component.state.error = '';
  component.readUpload({ currentTarget: { value: 'input', files: [{ size: 10, name: 'solution.json', text: async () => JSON.stringify(solution()) }] } }, false);
  await new Promise(resolve => setImmediate(resolve)); assert(component.state.error.includes(uiStrings.SaveBeforePackage));
});
test('recreation dialog requires fresh review, paused writers, exact solution name and explicit acknowledgement', async () => {
  const h = recreationHarness(['sample'], 'Test'); h.configured = true;
  const review = await h.review(true);
  const Dialog = load('components/ColumnRecreationDialog').ColumnRecreationDialog;
  const dialog = dialogHarness(Dialog, { solution: h.saved.definition, review, onReview: () => {}, onCommit: () => {} });
  const commit = () => buttonByLabel(dialog.render(), uiStrings.RecreateCommit);
  assert(commit().props.disabled);
  dialog.state = { confirmation: h.saved.definition.name + ' ', allowDataLoss: true, writersPaused: true, acknowledged: true };
  assert(!commit().props.disabled);
  dialog.state.allowDataLoss = false; assert(commit().props.disabled);
  dialog.state.allowDataLoss = true; dialog.state.writersPaused = false; assert(commit().props.disabled);
  dialog.state.writersPaused = true;
  dialog.componentWillReceiveProps({ ...dialog.props, review: { ...review, fingerprint: 'new-review' } });
  assert(!dialog.state.acknowledged);
  const html = htmlOf(dialog.render());
  assert(html.includes(uiStrings.RecreateHelp)); assert(html.includes(uiStrings.RecreatePhysicalId));
  assert(!html.includes(uiStrings.ResolutionReplacementName));
});
test('recreation resolves type changes alongside preserving replacement and pending toolbars disable other writes', async () => {
  const h = recreationHarness();
  const component = managerHarness(h.saved.definition); component.state.stored = h.saved;
  component.state.plan = e.makePlan(h.saved.definition, h.s.webUrl, [h.actual], h.saved.bindings, false);
  const html = htmlOf(component.renderPlan());
  assert(html.includes(uiStrings.ResolutionActionreplace)); assert(html.includes(uiStrings.ResolutionActionrecreate));
  const review = await h.review(); h.loseDeleteResponse = true;
  await rejects(h.commit(review), /Run lock retained/); await h.recover();
  component.state.stored = h.saved; component.state.design = e.clone(h.saved.definition);
  const toolbar = component.renderToolbar();
  assert(buttonByLabel(toolbar, uiStrings.Save).props.disabled); assert(buttonByLabel(toolbar, uiStrings.Publish).props.disabled);
});
test('incoming lookup dependencies block destructive recreation even in an empty container', async () => {
  const h = recreationHarness(); const inventory = h.s.inventory.bind(h.s);
  h.s.inventory = async () => (await inventory()).concat([{ ...live(), id: viewId, title: 'External',
    fields: [{ ...liveField(field('Lookup')), type: 'Lookup', lookupList: '{' + listId + '}', lookupField: 'Status' }] }]);
  const review = await h.review(); assert(review.blockers.some(value => /Incoming lookup/.test(value)));
  await rejects(h.commit(review), /blockers/); assert(!h.events.some(event => event.startsWith('DELETE:')));
});
for (const existingItems of [false, true]) {
  test('recreation restores the ordinary default content-type link with existing items=' + existingItems, async () => {
    const h = recreationHarness(existingItems ? ['sample'] : [], existingItems ? 'Dev' : undefined); h.configured = true;
    h.defaultContentTypeId = '0x0100' + e.newId();
    h.contentTypes = [{ StringId: h.defaultContentTypeId, Name: 'Item', ReadOnly: false, Sealed: false }];
    h.fieldLinks = [{ Id: fieldId, Name: 'Status', Required: false, Hidden: false, ReadOnly: false }];
    const review = await h.review(existingItems);
    assert.strictEqual(review.blockers.length, 0); assert.strictEqual(review.recreation.defaultContentTypeId, h.defaultContentTypeId);
    assert(review.dependencies.some(value => /Default-form column order may change/.test(value)));
    h.loseCreateResponse = true; await rejects(h.commit(review), /Run lock retained/); await h.recover();
    const resumed = await h.review(existingItems); await h.commit(resumed);
    assert.strictEqual(h.fieldLinks.length, 1); assert.strictEqual(h.fieldLinks[0].Id, review.recreation.targetGuid);
    assert.strictEqual(h.fieldLinks[0].Name, 'Status');
    assert.strictEqual(h.events.filter(event => event.startsWith('DELETE:')).length, 1);
  });
}
test('default content-type drift or independent link constraints block deletion', async () => {
  const h = recreationHarness();
  h.defaultContentTypeId = '0x0100' + e.newId();
  h.contentTypes = [{ StringId: h.defaultContentTypeId, Name: 'Item', ReadOnly: false, Sealed: false }];
  h.fieldLinks = [{ Id: fieldId, Name: 'Status', Required: true, Hidden: false, ReadOnly: false }];
  assert((await h.review()).blockers.some(value => /custom content-type/.test(value)));
  h.fieldLinks[0].Required = false;
  const review = await h.review();
  h.contentTypes[0].ReadOnly = true;
  await rejects(h.commit(review), /review changed/); assert(!h.events.some(event => event.startsWith('DELETE:')));
});
test('physical-GUID CAML references are explicit recreation blockers', async () => {
  const h = recreationHarness();
  h.actual.views = [{ id: viewId, title: 'GUID view', fields: ['Title'], rowLimit: 100, references: [],
    query: '<Where><Eq><FieldRef ID="{' + fieldId + '}" /><Value Type="Text">sample</Value></Eq></Where>' }];
  assert((await h.review()).blockers.some(value => /Physical-GUID CAML/.test(value)));
});

test('reporter mode constructs no private Manager surface or RPC', () => {
  const webpart = new (load('SolutionInfrastructureWebPart').default)();
  webpart.properties.issueReporterMode = true;
  webpart.context.spHttpClient = { get: () => { throw new Error('Unexpected RPC'); }, post: () => { throw new Error('Unexpected write'); } };
  webpart.render();
  assert.strictEqual(renderedElement.type, load('components/IssuesPanel').IssuesPanel);
  assert.strictEqual(renderedElement.props.store, webpart.store.issues);
  assert.strictEqual(webpart.manager, undefined);
});
test('tracker access assigns per-list reporter roles and operator Full Control without touching private scopes', async () => {
  const f = accessFixture();
  const Reader = { Id: 120, Name: 'SIM_IssueReporter', RoleTypeKind: 0, BasePermissions: { Low: 7, High: 0 } };
  const Commenter = { Id: 121, Name: 'SIM_IssueCommenter', RoleTypeKind: 0, BasePermissions: { Low: 3, High: 0 } };
  f.roles.push(Reader, Commenter);
  const original = JSON.stringify(f.scopes[f.lists[0].Id].grants);
  const titles = ['SIMIssueSolutions', 'SIMIssues', 'SIMIssueComments'];
  titles.forEach((title, index) => {
    const Id = '20000000-0000-0000-0000-00000000000' + index;
    f.lists.push({ Id, Title: title, Description: '[SPS-SIM:1:SIM] Issue tracker', BaseTemplate: 100, HasUniqueRoleAssignments: true,
      ReadSecurity: 1, WriteSecurity: index === 1 ? 2 : 1, EnableVersioning: true });
    f.scopes[Id] = { unique: true, grants: { 1: [105], 99: [106] }, children: [] };
  });
  const store = new (load('IssueStore').IssueStore)(f.transport, f.access, f.webUrl, 'SIM', 'SIMDefinitions');
  const access = store.access(f.selected);
  const reporter = await f.access.resolve({ id: 3, key: f.people[2].LoginName, kind: 'user' });
  const plan = await access.preview('storage', [reporter], f.page);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(plan.fullPrincipalIds)), [2]);
  await access.apply(plan);
  titles.forEach((title, index) => {
    const scope = f.scopes[f.lists.filter(list => list.Title === title)[0].Id];
    assert.deepStrictEqual(scope.grants[2], [105]);
    assert.deepStrictEqual(scope.grants[3], [index === 0 ? 102 : index === 1 ? 120 : 121]);
  });
  assert.deepStrictEqual(f.scopes[f.page.listId + ':17'].grants[2], [105]);
  assert.deepStrictEqual(f.scopes[f.page.listId + ':17'].grants[3], [102]);
  assert.strictEqual(JSON.stringify(f.scopes[f.lists[0].Id].grants), original);
});
function trackerHarness() {
  const model = load('issueModel'); const Store = load('IssueStore').IssueStore;
  const catalog = { Id: 10, Title: 'Example', SolutionKey: solution().id, References: '[]', Releases: '[]', __metadata: { etag: '"catalog1"' } };
  const h = { writes: [], rows: [], comments: [], loseIssue: false, loseComment: false };
  const transport = {
    collection: async path => {
      if (path.includes('SIMIssueSolutions') && path.includes('/items')) { return [catalog]; }
      if (path.includes('SIMIssueComments') && path.includes('/items')) {
        return path.includes('PortableKey eq') ? h.comments.filter(comment => path.includes(comment.PortableKey)) : h.comments;
      }
      if (path.includes('SIMIssues') && path.includes('/items')) { return h.rows; }
      if (path.startsWith('/web/lists?')) { return []; }
      throw new Error('Unexpected collection: ' + path);
    },
    request: async (path, method = 'GET', body, etag) => {
      if (method === 'GET' && path.includes('/items(')) { return h.rows[0]; }
      if (method === 'GET' && path.includes('/siteusers/')) { return { Id: 3, PrincipalType: 1 }; }
      h.writes.push({ path, method, body: body && JSON.parse(body), etag });
      const data = body && JSON.parse(body);
      if (path.includes('SIMIssueComments')) {
        h.comments.push(Object.assign({}, data, { Id: h.comments.length + 1, GUID: '30000000-0000-0000-0000-00000000000' + h.comments.length,
          Author: { Title: 'Destination operator' }, Created: '2027-01-01T00:00:00Z' }));
        if (h.loseComment) { h.loseComment = false; throw new Error('Lost comment response'); }
      } else if (path.includes('SIMIssues')) {
        const row = Object.assign({}, method === 'MERGE' ? h.rows[0] : {}, data, { Id: 1, GUID: '40000000-0000-0000-0000-000000000001', Author: { Id: 1, Title: 'Destination operator' },
          Created: '2027-01-01T00:00:00Z', Modified: '2027-01-01T00:00:00Z', __metadata: { etag: '"issue' + h.writes.length + '"' } });
        if (method === 'MERGE') { h.rows[0] = row; } else { h.rows.push(row); }
        if (h.loseIssue) { h.loseIssue = false; throw new Error('Lost issue response'); }
        return row;
      }
    }
  };
  h.store = new Store(transport, {}, 'https://farm.example/sites/test', 'SIM', 'SIMDefinitions');
  h.store.ready = true; h.store.canManage = true; h.store.canAdd = true; h.store.canEdit = true; h.store.canComment = true; h.store.currentUserId = 1;
  h.store.lists = {}; h.store.names().forEach(name => h.store.lists[name] = { ListItemEntityTypeFullName: 'SP.Data.TrackerListItem' });
  h.input = { title: 'Bug', description: '<script>alert(1)</script>', type: 'Bug', severity: 'High', status: 'New', assignedToId: 0, foundIn: '', fixedIn: '', runId: '' };
  h.transfer = { formatVersion: 1, solutionId: catalog.SolutionKey, source: 'https://source.example', issues: [Object.assign({}, h.input, {
    key: '50000000-0000-0000-0000-000000000001', solutionId: catalog.SolutionKey, author: 'Source author', assignedTo: 'Source assignee',
    created: '2027-01-01T00:00:00Z', modified: '2027-01-01T00:00:00Z',
    comments: [{ key: '60000000-0000-0000-0000-000000000001', body: 'Source comment', author: 'Source author', created: '2027-01-01T00:00:00Z' }]
  })] };
  h.model = model; return require('./issueEvents.test').upgradeTrackerHarness(h);
}
test('issue imports resume lost issue and comment responses without duplicate writes or copied user IDs', async () => {
  for (const failure of ['loseIssue', 'loseComment']) {
    const h = trackerHarness(); h[failure] = true;
    const choice = { key: h.transfer.issues[0].key, action: 'create' };
    if (failure === 'loseIssue') {
      await assert.rejects(h.store.importRecord(h.transfer, choice, 'fingerprint', false), /Lost/);
    } else {
      await h.store.importRecord(h.transfer, choice, 'fingerprint', false);
    }
    await h.store.importRecord(h.transfer, choice, 'fingerprint', true);
    assert.strictEqual(h.rows.length, 1); assert.strictEqual(h.comments.length, 1);
    assert.strictEqual(h.rows[0].AssignedToId, null);
    assert(JSON.parse(h.rows[0].SourceArchive).assignedTo === 'Source assignee');
    assert.strictEqual(h.rows[0].Author.Title, 'Destination operator');
  }
});
test('issue import refuses stale replacements, duplicate identities and altered resumed data', async () => {
  const h = trackerHarness(); const choice = { key: h.transfer.issues[0].key, action: 'create' };
  await h.store.importRecord(h.transfer, choice, 'fingerprint', false);
  await assert.rejects(h.store.importRecord(h.transfer, choice, 'fingerprint', false), /changed after conflict review/);
  h.rows[0].Title = 'Concurrent change';
  await assert.rejects(h.store.importRecord(h.transfer, choice, 'fingerprint', true), /changed after conflict review/);
  const writes = h.writes.length;
  await h.store.importRecord(h.transfer, { key: choice.key, action: 'keep' }, 'fingerprint', false);
  assert.strictEqual(h.writes.length, writes);
});
test('reporter edits are own-item/ETag guarded and cannot assign portable provenance', async () => {
  const h = trackerHarness(); const catalog = (await h.store.catalogs())[0];
  await h.store.save(catalog, h.input);
  const issue = (await h.store.issues(catalog))[0]; h.store.canManage = false; h.store.currentUserId = 3;
  await assert.rejects(h.store.save(catalog, h.input, issue), /only items you submitted/);
  await assert.rejects(h.store.save(catalog, h.input, undefined, h.transfer.issues[0].key), /Portable identities/);
  h.store.currentUserId = 1; h.rows[0].__metadata.etag = '"changed"';
  await assert.rejects(h.store.save(catalog, h.input, issue), /issue changed/);
  h.store.canComment = false;
  const fresh = (await h.store.issues(catalog))[0];
  await assert.rejects(h.store.comment(catalog, fresh, 'Comment'), /permission to add comments/);
});
test('native tracker reads explicitly select expanded people fields for list, reload, edit and comment flows', async () => {
  const h = trackerHarness(); const transport = h.store.transport; let issueReads = 0; let commentReads = 0;
  const request = transport.request; const collection = transport.collection;
  function verify(path) {
    if (!path.includes('$expand=')) return;
    const query = new URL('https://farm.example' + path).searchParams;
    const select = (query.get('$select') || '').split(',');
    const expand = (query.get('$expand') || '').split(',');
    if (path.includes('SIMIssues')) {
      issueReads++;
      assert(expand.includes('Author') && expand.includes('AssignedTo'));
      assert(select.includes('*') && select.includes('Author/Id') && select.includes('Author/Title') && select.includes('AssignedTo/Title'),
        'SharePoint requires explicit selected fields for expanded Author and AssignedTo');
    } else if (path.includes('SIMIssueComments')) {
      commentReads++; assert(expand.includes('Author') && select.includes('Author/Title'));
    }
  }
  transport.request = async (path, ...args) => { verify(path); return request(path, ...args); };
  transport.collection = async path => { verify(path); return collection(path); };
  const catalog = (await h.store.catalogs())[0];
  let issue = await h.store.save(catalog, h.input);
  assert.strictEqual((await h.store.issues(catalog)).length, 1);
  issue = await h.store.issue(catalog, issue.id);
  issue = await h.store.save(catalog, { ...h.input, type: 'Enhancement' }, issue);
  await h.store.comment(catalog, issue, 'Reviewed request');
  assert.strictEqual((await h.store.comments(issue)).length, 1);
  assert(issueReads >= 5); assert(commentReads >= 1);
});
test('tracker roles reject elevated, missing and comment-edit permissions', () => {
  const h = trackerHarness();
  h.store.validateRole({ Name: 'Read', BasePermissions: { Low: 1, High: 0 } }, true);
  h.store.validateRole({ Name: 'SIM_IssueReporter', BasePermissions: { Low: 7, High: 0 } }, false);
  h.store.validateRole({ Name: 'SIM_IssueCommenter', BasePermissions: { Low: 3, High: 0 } }, false);
  for (const role of [{ Name: 'SIM_IssueCommenter', BasePermissions: { Low: 7, High: 0 } },
    { Name: 'SIM_IssueReporter', BasePermissions: { Low: 3, High: 0 } },
    { Name: 'SIM_IssueReporter', BasePermissions: { Low: 15, High: 0 } },
    { Name: 'Read', BasePermissions: { Low: 17, High: 0 } },
    { Name: 'SIM_IssueReporter', BasePermissions: { Low: 7, High: 2147483647 } }]) {
    assert.throws(() => h.store.validateRole(role, role.Name === 'Read'), /missing or elevated/);
  }
});
test('tracker setup accepts native Read and derived reporter roles without admitting elevated list rights', () => {
  const h = trackerHarness();
  const reader = { Id: 1073741826, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: '138612833', High: '176' } };
  h.store.validateRole(reader, true);
  const derived = h.store.desiredRoles(reader);
  derived.forEach(role => h.store.validateRole(role, false));
  for (const low of [8, 16, 128, 2048, 262144, 33554432, 1073741824]) {
    assert.throws(() => h.store.validateRole({ ...reader,
      BasePermissions: { Low: String(Number(reader.BasePermissions.Low) | low), High: '176' } }, true), /missing or elevated/);
  }
  for (const high of [64, 1073741824]) {
    assert.throws(() => h.store.validateRole({ ...derived[0],
      BasePermissions: { Low: derived[0].BasePermissions.Low, High: 176 | high } }, false), /missing or elevated/);
  }
});
test('repeated reviewed issue replacements preserve existing immutable comments across new run fingerprints', async () => {
  const h = trackerHarness(); const key = h.transfer.issues[0].key;
  await h.store.importRecord(h.transfer, { key, action: 'create' }, 'first-run', false);
  const issue = (await h.store.issues((await h.store.catalogs())[0]))[0];
  h.transfer.issues[0].status = 'Resolved';
  await h.store.importRecord(h.transfer, { key, action: 'replace', etag: issue.etag, nativeGuid: issue.nativeGuid }, 'second-run', false);
  assert.strictEqual(h.rows[0].Status, 'Resolved'); assert.strictEqual(h.comments.length, 1);
  assert.strictEqual(JSON.parse(h.comments[0].SourceArchive).fingerprint, 'first-run');
});
test('issue editor uses issue-specific command labels and escapes descriptions', () => {
  const Panel = load('components/IssuesPanel').IssuesPanel; const h = trackerHarness();
  const panel = new Panel({ store: h.store, buttonDisplayMode: 'text' });
  panel.state.ready = true; panel.state.catalogs = [{ id: 10, solutionId: h.transfer.solutionId, releases: [], references: [] }];
  panel.state.solutionId = h.transfer.solutionId; panel.state.input = h.input;
  const markup = require('react-dom/server').renderToStaticMarkup(require('react').createElement('div', undefined, panel.editor().props.children));
  assert(markup.includes('Save Issue')); assert(markup.includes('Close Issue')); assert(!markup.includes('Save Draft'));
  assert(markup.includes('&lt;script&gt;')); assert(!markup.includes('<script>'));
});
test('Manager issues initialize after the parent operation releases its disabled mount', async () => {
  const Panel = load('components/IssuesPanel').IssuesPanel; const h = trackerHarness();
  let connects = 0;
  const catalog = { id: 10, solutionId: h.transfer.solutionId, name: 'Example', releases: [], references: [] };
  const store = { canAdd: true, currentUserId: 1, nativeUrl: () => '#',
    connect: async () => { connects++; return true; }, catalogs: async () => [catalog], issues: async () => [] };
  const props = { store, solutionId: catalog.solutionId, buttonDisplayMode: 'text', disabled: true };
  const panel = dialogHarness(Panel, props);
  panel.componentDidMount(); assert.strictEqual(connects, 0); assert.strictEqual(panel.state.ready, false);
  panel.props = { ...props, disabled: false };
  panel.componentDidUpdate(props);
  await new Promise(resolve => setImmediate(resolve));
  assert.strictEqual(connects, 1); assert.strictEqual(panel.state.ready, true);
  panel.edit();
  assert(require('react-dom/server').renderToStaticMarkup(require('react').createElement('div', undefined, panel.editor().props.children)).includes('Save Issue'));
  panel.componentDidUpdate(panel.props);
  assert.strictEqual(connects, 1);
  panel.componentWillUnmount();
});
test('resuming a disabled issues panel preserves initialization errors and ready editors', async () => {
  const Panel = load('components/IssuesPanel').IssuesPanel; let connects = 0;
  const store = { connect: async () => { connects++; throw new Error('Tracker read denied'); } };
  const props = { store, solutionId: 'example', buttonDisplayMode: 'text', disabled: true };
  const panel = dialogHarness(Panel, props); panel.mounted = true; panel.props = { ...props, disabled: false };
  panel.componentDidUpdate(props);
  await new Promise(resolve => setImmediate(resolve));
  assert.strictEqual(connects, 1); assert.strictEqual(panel.state.error, 'Tracker read denied');
  panel.componentDidUpdate(props);
  assert.strictEqual(connects, 1);
  panel.state.error = ''; panel.state.ready = true; panel.state.input = { title: 'Unsubmitted issue' };
  panel.componentDidUpdate(props);
  assert.strictEqual(connects, 1); assert.strictEqual(panel.state.input.title, 'Unsubmitted issue');
});
test('portable issue validation rejects foreign solutions, IDs, duplicates and malformed timestamps', () => {
  const h = trackerHarness();
  h.model.validateIssueTransfer(h.transfer, h.transfer.solutionId);
  for (const mutate of [value => value.issues[0].assignedToId = 3, value => value.issues.push(value.issues[0]),
    value => value.issues[0].modified = 'not a date', value => value.issues[0].solutionId = 'foreign',
    value => value.issues[0].comments.push(value.issues[0].comments[0])]) {
    const value = JSON.parse(JSON.stringify(h.transfer)); mutate(value);
    assert.throws(() => h.model.validateIssueTransfer(value, h.transfer.solutionId));
  }
});
test('operations ZIP round-trips optional metadata without changing legacy solution content', async () => {
  const h = trackerHarness(); const sp = load('solutionPackage');
  const value = { solution: solution(), contents: [], operations: { formatVersion: 1, issues: h.transfer, history: [] } };
  value.solution.id = h.transfer.solutionId;
  const result = await sp.importPackage(await sp.exportPackage(value));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(result.operations)), value.operations);
  assert.strictEqual(result.solution.notes, value.solution.notes);
  const invalid = JSON.parse(JSON.stringify(value)); invalid.operations.issues.solutionId = 'foreign';
  await assert.rejects(sp.exportPackage(invalid), /identity/);
});
test('release labels and notes remain distinct from design notes and validate their exact limits', () => {
  const value = solution(); value.notes = 'Design notes'; value.releaseLabel = 'Release 2'; value.releaseNotes = 'Fixed defect';
  const parsed = e.parseSolution(JSON.stringify(value)); assert.strictEqual(parsed.notes, 'Design notes');
  assert.strictEqual(parsed.releaseNotes, 'Fixed defect');
  value.releaseLabel = 'x'.repeat(101); assert.throws(() => e.validateSolution(value), /release label/);
});
test('drift normalizes physical field/list/view IDs but detects changed choices and missing resources', () => {
  const operations = load('operationsModel'); const value = solution(); const resource = value.resources[0];
  resource.fields = [field('Status', 'Choice')];
  resource.views = [{ id: 'view', title: 'Open', fields: ['Status'], rowLimit: 20, query: '' }];
  const observe = (suffix, choices) => {
    const listId = '10000000-0000-0000-0000-00000000000' + suffix;
    const fieldGuid = '20000000-0000-0000-0000-00000000000' + suffix;
    const viewGuid = '30000000-0000-0000-0000-00000000000' + suffix;
    const binding = { resourceId: resource.id, listId, fields: { status: { id: fieldGuid, name: 'Status' } }, views: { view: { id: viewGuid, name: 'Open' } } };
    const live = [{ id: listId, title: 'List', description: '', kind: 'list', versioning: true,
      fields: [{ id: fieldGuid, internalName: 'Status', title: 'Status', type: 'Choice', required: false, indexed: false, choices, defaultValue: '', lookupList: '', lookupField: '' }],
      views: [{ id: viewGuid, title: 'Open', fields: ['Status'], rowLimit: 20, query: '<Where><Eq><FieldRef ID="{' + fieldGuid + '}"/><Value Type="Choice">Open</Value></Eq></Where>' }] }];
    return operations.observeEnvironment(value, [binding], live, 'https://farm.example/sites/' + suffix, 'Test');
  };
  const left = observe(1, ['Open', 'Closed']); const right = observe(2, ['Open', 'Closed']);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(left.resources)), JSON.parse(JSON.stringify(right.resources)));
  assert(load('SharePointStore').differences(left.resources, observe(2, ['Open']).resources).length > 0);
  const missing = operations.observeEnvironment(value, [], [], 'https://farm.example', 'Dev');
  assert.strictEqual(missing.resources[resource.id].status, 'Missing');
  assert.throws(() => operations.validateObservation(Object.assign({}, left, { coverage: 'all data and permissions' }), value.id), /coverage/);
});
test('tracker absence is explicit and never requests private Manager lists or items', async () => {
  const paths = []; const Store = load('IssueStore').IssueStore;
  const store = new Store({ collection: async path => { paths.push(path); return []; } }, {}, 'https://farm.example', 'SIM', 'SIMDefinitions');
  assert.strictEqual(await store.connect(), false);
  assert.strictEqual(paths.length, 1); assert(paths[0].includes("$filter=Title eq 'SIMIssueSolutions'"));
  assert(!paths[0].includes("'SIMSolutions'")); assert(!paths[0].includes('SIMDefinitions'));
});

const evidenceModel = load('issueEvidence');
function evidenceBytes(text = 'supporting evidence') { return new Uint8Array(Buffer.from(text)); }
async function evidenceHarness() {
  const h = trackerHarness(); h.nativeFiles = []; h.uploads = 0; h.deletes = 0;
  const root = '/sites/test/Lists/SIMIssues';
  h.store.attachmentsReady = true; h.store.lists.SIMIssues.RootFolder = { ServerRelativeUrl: root };
  const request = h.store.transport.request; const collection = h.store.transport.collection;
  const filename = path => {
    const match = /(?:getByFileName\('|FileName=')((?:[^']|'')*)'/.exec(decodeURIComponent(path));
    if (!match) { throw new Error('Unexpected evidence path: ' + path); }
    return match[1].replace(/''/g, "'");
  };
  const touch = () => { h.rows[0].__metadata.etag = '"attachment-' + (h.uploads + h.deletes) + '"'; };
  h.store.transport.collection = async path => {
    if (path.includes('/AttachmentFiles')) {
      return h.nativeFiles.map(file => ({ FileName: file.name, ServerRelativeUrl: (h.badFolder ? '/sites/foreign' : root) + '/Attachments/1/' + file.name }));
    }
    return collection(path);
  };
  h.store.transport.request = async (path, method = 'GET', body, etag) => {
    if (path.startsWith('/web/getFileByServerRelativeUrl')) {
      const file = h.nativeFiles.filter(value => decodeURIComponent(path).includes('/' + value.name.replace(/'/g, "''") + "')"))[0];
      if (!file) { throw new Error('Unknown evidence metadata path: ' + path); }
      return { Length: String(file.bytes.length), ETag: file.etag };
    }
    if (path.includes('/AttachmentFiles') && method === 'DELETE') {
      const file = h.nativeFiles.filter(value => value.name === filename(path))[0];
      if (!file || file.etag !== etag) { throw new Error('Stale evidence delete'); }
      h.deletes++; h.nativeFiles = h.nativeFiles.filter(value => value !== file); touch(); return {};
    }
    return request(path, method, body, etag);
  };
  h.store.files = {
    read: async path => {
      const file = h.nativeFiles.filter(value => value.name === filename(path))[0];
      const bytes = new Uint8Array(file.bytes);
      if (h.changeRead) { file.etag += '-changed'; }
      return h.shortRead ? bytes.slice(1) : bytes;
    },
    write: async (path, bytes) => {
      const name = filename(path);
      if (h.nativeFiles.some(value => value.name.toLowerCase() === name.toLowerCase())) { throw new Error('Server refused overwrite'); }
      h.uploads++; h.nativeFiles.push({ name, bytes: new Uint8Array(bytes), etag: '"file-' + h.uploads + '"' }); touch();
      if (h.loseUpload) { h.loseUpload = false; throw new Error('Lost upload response'); }
    }
  };
  h.catalog = (await h.store.catalogs())[0];
  h.issue = await h.store.save(h.catalog, h.input);
  h.addNative = (name, bytes = evidenceBytes()) => h.nativeFiles.push({ name, bytes, etag: '"native-' + h.nativeFiles.length + '"' });
  return h;
}
test('supporting filenames accept approved extensions and reject unsafe or active-content names', () => {
  for (const name of ['report.docx', 'sheet.xlsx', 'slides.pptx', 'file.pdf', 'note.txt', 'photo.png', 'a.jpg', 'a.jpeg', "admin's note.txt"]) {
    evidenceModel.validateAttachmentName(name);
  }
  for (const name of ['', ' x.txt', 'x.txt ', '../x.txt', 'x/y.txt', 'x\\y.txt', '.hidden.txt', 'x%.txt', 'x#.txt', 'CON.txt', 'lpt1.txt', 'x.docm', 'x.html', 'x.exe', 'x.svg', 'x'.repeat(117) + '.txt']) {
    assert.throws(() => evidenceModel.validateAttachmentName(name), /safe filename/);
  }
});
test('evidence validates exact 20 MB, 20-file and 100 MB boundaries plus hashes', () => {
  const manifest = evidenceModel.attachmentManifest('file.txt', evidenceBytes());
  evidenceModel.verifyAttachment(manifest, evidenceBytes());
  assert.throws(() => evidenceModel.verifyAttachment(manifest, evidenceBytes('wrong')), /mismatch/);
  evidenceModel.validateAttachmentManifest({ ...manifest, size: 20000000 });
  for (const size of [-1, 20000001, 1.5, NaN, Infinity]) { assert.throws(() => evidenceModel.validateAttachmentManifest({ ...manifest, size }), /invalid size/); }
  evidenceModel.validateAttachmentSet(Array.from({ length: 20 }, (_, index) => ({ ...manifest, name: index + '.txt', size: 5000000 })));
  assert.throws(() => evidenceModel.validateAttachmentSet(Array.from({ length: 21 }, (_, index) => ({ ...manifest, name: index + '.txt', size: 1 }))), /20 supporting/);
  assert.throws(() => evidenceModel.validateAttachmentSet(Array.from({ length: 6 }, (_, index) => ({ ...manifest, name: index + '.txt', size: 20000000 }))), /100 MB/);
  assert.throws(() => evidenceModel.validateAttachmentSet([manifest, { ...manifest, name: 'FILE.TXT' }]), /Duplicate/);
});
test('native attachment reads verify scoped paths, byte lengths and stable file ETags', async () => {
  const h = await evidenceHarness(); h.addNative("admin's note.txt");
  const content = await h.store.attachmentContent(h.catalog, h.issue, "admin's note.txt");
  assert.strictEqual(content.issueKey, h.issue.key); assert.strictEqual(content.attachment.sha256, evidenceModel.attachmentManifest('x.txt', evidenceBytes()).sha256);
  h.badFolder = true; await rejects(h.store.attachments(h.catalog, h.issue), /outside this issue/); h.badFolder = false;
  h.shortRead = true; await rejects(h.store.attachmentContent(h.catalog, h.issue, "admin's note.txt"), /recorded size/); h.shortRead = false;
  h.changeRead = true; await rejects(h.store.attachmentContent(h.catalog, h.issue, "admin's note.txt"), /changed while reading/);
});
test('reporter own-item uploads, operator uploads and reader-only downloads preserve native authorization', async () => {
  const h = await evidenceHarness(); h.store.canManage = false;
  h.issue = await h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes());
  h.store.currentUserId = 3;
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'two.txt', evidenceBytes()), /person who submitted/);
  await rejects(h.store.removeAttachment(h.catalog, h.issue, (await h.store.attachments(h.catalog, h.issue))[0]), /person who submitted/);
  h.store.canEdit = false;
  assert((await h.store.attachmentContent(h.catalog, h.issue, 'one.txt')).bytes.length > 0);
  h.store.canManage = true; h.store.canEdit = true;
  await h.store.uploadAttachment(h.catalog, h.issue, 'two.txt', evidenceBytes());
  assert.strictEqual(h.uploads, 2); assert.strictEqual(h.deletes, 0);
});
test('lost attachment responses resume identical bytes without overwrite or duplicate files', async () => {
  const h = await evidenceHarness(); h.loseUpload = true;
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes()), /Lost upload/);
  h.issue = await h.store.issue(h.catalog, h.issue.id);
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes()), /already exists/);
  h.issue = await h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes(), true);
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes('different'), true), /mismatch/);
  assert.strictEqual(h.uploads, 1); assert.strictEqual(h.nativeFiles.length, 1);
});
test('native supporting file removal requires current issue and file ETags and verifies absence', async () => {
  const h = await evidenceHarness(); h.addNative('one.txt');
  const file = (await h.store.attachments(h.catalog, h.issue))[0];
  h.nativeFiles[0].etag = '"changed"';
  await rejects(h.store.removeAttachment(h.catalog, h.issue, file), /changed/);
  h.nativeFiles[0].etag = file.etag;
  h.issue = await h.store.removeAttachment(h.catalog, h.issue, file);
  assert.strictEqual(h.nativeFiles.length, 0); assert.strictEqual(h.deletes, 1);
});
test('native attachment quotas reject writes before transport calls', async () => {
  const h = await evidenceHarness();
  for (let index = 0; index < 20; index++) { h.addNative(index + '.txt'); }
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'extra.txt', evidenceBytes()), /20 supporting/);
  h.nativeFiles = Array.from({ length: 5 }, (_, index) => ({ name: index + '.txt', etag: '"file"', bytes: { length: 20000000 } }));
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'extra.txt', evidenceBytes()), /100 MB/);
  assert.strictEqual(h.uploads, 0);
});
test('reviewed evidence exports disclose files and reject drift before producing manifests', async () => {
  const h = await evidenceHarness(); h.addNative('one.txt');
  const review = await h.store.evidenceReview(h.transfer.solutionId, 'all');
  assert.strictEqual(review[0].name, 'one.txt'); assert.strictEqual(review[0].size, evidenceBytes().length);
  const transfer = await h.store.export(h.transfer.solutionId, 'all');
  const files = await h.store.packageEvidence(transfer, review);
  assert.strictEqual(files.length, 1); assert.strictEqual(transfer.issues[0].attachments[0].sha256, files[0].attachment.sha256);
  h.nativeFiles[0].etag += '-changed';
  await rejects(h.store.packageEvidence(transfer, review), /changed after export review/);
});
test('strict ZIP roundtrips evidence association and rejects omitted, extra or altered bytes', async () => {
  const h = trackerHarness(); const bytes = evidenceBytes(); const attachment = evidenceModel.attachmentManifest('one.txt', bytes);
  h.transfer.issues[0].attachments = [attachment];
  const definition = solution(); definition.id = h.transfer.solutionId;
  const payload = { solution: definition, contents: [], operations: { formatVersion: 1, issues: h.transfer },
    issueAttachments: [{ issueKey: h.transfer.issues[0].key, attachment, bytes }] };
  const result = await packages.importPackage(await packages.exportPackage(payload));
  assert.strictEqual(result.issueAttachments[0].attachment.name, 'one.txt');
  assert.deepStrictEqual(Buffer.from(result.issueAttachments[0].bytes), Buffer.from(bytes));
  await rejects(packages.exportPackage({ ...payload, issueAttachments: [] }), /missing/);
  await rejects(packages.exportPackage({ ...payload, issueAttachments: payload.issueAttachments.concat(payload.issueAttachments) }), /missing/);
  await rejects(packages.exportPackage({ ...payload, issueAttachments: [{ ...payload.issueAttachments[0], bytes: evidenceBytes('altered') }] }), /mismatch/);
  const Zip = require('jszip'); const zip = await new Zip().loadAsync(await packages.exportPackage(payload));
  zip.file(evidenceModel.attachmentEntry(payload.issueAttachments[0]), evidenceBytes('modified'), { createFolders: false });
  await rejects(packages.importPackage(await zip.generateAsync({ type: 'uint8array', compression: 'STORE' })), /mismatch/);
});
test('evidence import choices require verified payloads, explicit collisions and distinct safe names', () => {
  const bytes = evidenceBytes(); const attachment = evidenceModel.attachmentManifest('one.txt', bytes);
  const choice = { name: 'one.txt', action: 'add', targetName: 'one.txt' };
  const contents = [{ issueKey: 'issue', attachment, bytes }];
  evidenceModel.validateAttachmentImport('issue', [attachment], [choice], contents);
  assert.throws(() => evidenceModel.validateAttachmentImport('issue', [attachment], [choice], []), /original package/);
  assert.throws(() => evidenceModel.validateAttachmentImport('issue', [attachment], [], contents), /Resolve every/);
  assert.throws(() => evidenceModel.validateAttachmentImport('issue', [attachment], [{ ...choice, action: '' }], contents), /Invalid/);
  assert.throws(() => evidenceModel.validateAttachmentImport('issue', [attachment], [{ ...choice, targetName: 'other.txt' }], contents), /Rename/);
  evidenceModel.validateAttachmentImport('issue', [attachment], [{ ...choice, action: 'keep' }], []);
});
test('issue replacement preserves existing evidence and supports explicit renamed incoming files', async () => {
  const h = await evidenceHarness(); h.rows[0].PortableKey = h.transfer.issues[0].key; h.addNative('one.txt', evidenceBytes('destination'));
  h.issue = await h.store.issue(h.catalog, 1);
  const bytes = evidenceBytes('source'); const attachment = evidenceModel.attachmentManifest('one.txt', bytes);
  h.transfer.issues[0].attachments = [attachment];
  const conflicts = await h.store.conflicts(h.transfer); assert.strictEqual(conflicts[0].attachments.length, 1);
  const choice = { key: h.issue.key, action: 'replace', etag: h.issue.etag, nativeGuid: h.issue.nativeGuid,
    attachments: [{ name: 'one.txt', action: 'rename', targetName: 'source.txt' }] };
  const content = [{ issueKey: h.issue.key, attachment, bytes }];
  await h.store.importRecord(h.transfer, choice, 'run', false, content);
  assert.strictEqual(h.nativeFiles.length, 2); assert.strictEqual(Buffer.from(h.nativeFiles[0].bytes).toString(), 'destination');
  await h.store.importRecord(h.transfer, choice, 'run', true, content);
  assert.strictEqual(h.uploads, 1); assert.strictEqual(h.nativeFiles.length, 2);
});
test('issue evidence imports reject occupied target names before issue or binary writes', async () => {
  const h = await evidenceHarness(); h.rows[0].PortableKey = h.transfer.issues[0].key; h.addNative('one.txt');
  h.issue = await h.store.issue(h.catalog, 1);
  const bytes = evidenceBytes('incoming'); const attachment = evidenceModel.attachmentManifest('one.txt', bytes);
  h.transfer.issues[0].attachments = [attachment];
  const choice = { key: h.issue.key, action: 'replace', etag: h.issue.etag, nativeGuid: h.issue.nativeGuid,
    attachments: [{ name: 'one.txt', action: 'add', targetName: 'one.txt' }] };
  const writes = h.writes.length;
  await rejects(h.store.importRecord(h.transfer, choice, 'run', false, [{ issueKey: h.issue.key, attachment, bytes }]), /occupied/);
  assert.strictEqual(h.writes.length, writes); assert.strictEqual(h.uploads, 0);
});
test('private import preflight rejects missing binaries before acquiring locks or creating journals', async () => {
  const h = trackerHarness(); const s = store(); let locks = 0;
  h.store.connect = async () => true; s.issues = h.store; s.acquire = async () => { locks++; throw new Error('Unexpected lock'); };
  h.transfer.issues[0].attachments = [evidenceModel.attachmentManifest('one.txt', evidenceBytes())];
  const definition = solution(); definition.id = h.transfer.solutionId;
  await rejects(s.importIssues({ definition }, h.transfer, [{ key: h.transfer.issues[0].key, action: 'create',
    attachments: [{ name: 'one.txt', action: 'add', targetName: 'one.txt' }] }], definition.name, () => {}), /original package/);
  assert.strictEqual(locks, 0); assert.strictEqual(h.writes.length, 0);
});
test('reporter editor partial upload retry retains saved item and never submits a duplicate issue', async () => {
  const h = trackerHarness(); const Panel = load('components/IssuesPanel').IssuesPanel;
  h.store.attachmentsReady = true; let attempts = 0;
  h.store.attachments = async () => [];
  h.store.uploadAttachment = async (catalog, issue, name, bytes, resume) => {
    attempts++; if (attempts === 1) { throw new Error('Upload failed'); }
    assert(resume); return issue;
  };
  const panel = dialogHarness(Panel, { store: h.store, buttonDisplayMode: 'text' });
  panel.mounted = true; panel.state.catalogs = await h.store.catalogs(); panel.state.solutionId = h.transfer.solutionId;
  panel.state.input = h.input; panel.state.pendingEvidence = [{ name: 'one.txt', bytes: evidenceBytes(), resume: false }];
  await rejects(panel.saveIssue(), /already saved/);
  assert.strictEqual(panel.state.issue.id, 1); assert(panel.state.pendingEvidence[0].resume);
  await panel.saveIssue();
  assert.strictEqual(h.rows.length, 1); assert.strictEqual(h.writes.filter(value => value.method === 'POST' && value.path.includes('SIMIssues')).length, 1);
  assert.strictEqual(panel.state.input, undefined);
});
test('unknown issue creation disables resubmission and cancellation discards staged evidence without writes', async () => {
  const h = trackerHarness(); const Panel = load('components/IssuesPanel').IssuesPanel;
  const panel = dialogHarness(Panel, { store: h.store, buttonDisplayMode: 'text' });
  panel.mounted = true; panel.state.ready = true; panel.state.catalogs = await h.store.catalogs(); panel.state.solutionId = h.transfer.solutionId;
  panel.state.input = h.input; panel.state.pendingEvidence = [{ name: 'one.txt', bytes: evidenceBytes(), resume: false }];
  h.loseIssue = true; await rejects(panel.saveIssue(), /uncertain/);
  assert(panel.state.creationUncertain); assert(buttonByLabel(panel.render(), uiStrings.IssuesSave).props.disabled);
  const writes = h.writes.length; buttonByLabel(panel.render(), uiStrings.IssuesClose).props.onClick();
  assert.strictEqual(panel.state.pendingEvidence.length, 0); assert.strictEqual(h.writes.length, writes);
});
test('export defaults include evidence but requires a displayed fresh file manifest review', async () => {
  const Dialog = load('components/SolutionExportDialog').SolutionExportDialog; let exported;
  const dialog = dialogHarness(Dialog, { name: 'Example', sources: [{ key: 'draft', text: 'Draft' }], issuesAvailable: true,
    onEvidenceReview: async () => [{ issueKey: 'issue', title: 'Bug', name: 'one.txt', size: 4, etag: '"file"' }],
    onOperationsExport: (...args) => exported = args });
  dialog.componentDidMount(); dialog.state.reviewed = true;
  assert(dialog.state.includeEvidence); assert(buttonByLabel(dialog.render(), uiStrings.TransferExport).props.disabled);
  await dialog.reviewEvidence(); dialog.state.reviewed = true;
  assert(htmlOf(dialog.render()).includes('one.txt'));
  buttonByLabel(dialog.render(), uiStrings.TransferExport).props.onClick();
  assert.strictEqual(exported[5][0].name, 'one.txt'); dialog.componentWillUnmount();
});
test('operations import makes missing evidence explicit and preserves exact resume choices', async () => {
  const h = trackerHarness(); const Hub = load('components/OperationsHub').OperationsHub; const definition = solution(); definition.id = h.transfer.solutionId;
  const attachment = evidenceModel.attachmentManifest('one.txt', evidenceBytes()); h.transfer.issues[0].attachments = [attachment];
  const choice = { key: h.transfer.issues[0].key, action: 'create', attachments: [{ name: 'one.txt', action: 'add', targetName: 'one.txt' }] };
  const hub = dialogHarness(Hub, { store: store(), stored: { definition }, buttonDisplayMode: 'text', onClearImport: () => {} });
  hub.state.imported = { formatVersion: 1, issues: h.transfer }; hub.state.resumeId = 'original'; hub.state.resumeChoices = [choice];
  hub.state.conflicts = [{ key: choice.key, incoming: h.transfer.issues[0], title: 'Bug' }]; hub.state.choices = { [choice.key]: 'create' };
  assert.strictEqual(hub.evidenceProblem(), uiStrings.IssuesEvidenceLoadPackage);
  hub.state.evidence = [{ issueKey: choice.key, attachment, bytes: evidenceBytes() }];
  assert.strictEqual(hub.evidenceProblem(), ''); assert.strictEqual(hub.selectedChoices()[0], choice);
});
test('operations resume reloads the original ZIP and rejects mismatched metadata without losing choices', async () => {
  const h = trackerHarness(); const Hub = load('components/OperationsHub').OperationsHub; const definition = solution(); definition.id = h.transfer.solutionId;
  const bytes = evidenceBytes(); const attachment = evidenceModel.attachmentManifest('one.txt', bytes);
  h.transfer.issues[0].attachments = [attachment];
  const operations = { formatVersion: 1, issues: h.transfer };
  const payload = { solution: definition, contents: [], operations,
    issueAttachments: [{ issueKey: h.transfer.issues[0].key, attachment, bytes }] };
  const hub = dialogHarness(Hub, { store: store(), stored: { definition }, buttonDisplayMode: 'text' });
  hub.state.imported = operations; hub.state.resumeId = 'journal'; const choices = [{ key: h.transfer.issues[0].key, action: 'create' }];
  hub.state.resumeChoices = choices;
  let loading; hub.work = action => loading = action(() => true);
  const loadZip = async value => {
    const data = await packages.exportPackage(value);
    hub.upload({ currentTarget: { value: 'input', files: [{ name: 'original.zip', size: data.length, bytes: data }] } });
    await loading;
  };
  await loadZip(payload);
  assert.strictEqual(hub.state.resumeChoices, choices); assert.strictEqual(hub.state.resumeId, 'journal');
  assert.strictEqual(hub.state.evidence[0].attachment.sha256, attachment.sha256);
  const changed = JSON.parse(JSON.stringify(operations)); changed.issues.issues[0].title = 'Changed metadata';
  await rejects(loadZip({ ...payload, operations: changed }), /exact journaled/);
  assert.strictEqual(hub.state.resumeChoices, choices); assert.strictEqual(hub.state.imported, operations);
});
test('combined binary budget accepts 100 MB before integrity checks and rejects any excess', () => {
  const h = trackerHarness(); const definition = solution(); definition.id = h.transfer.solutionId;
  const manifest = evidenceModel.attachmentManifest('one.txt', evidenceBytes());
  const issues = [0, 1].map(index => ({ ...h.transfer.issues[0], comments: [],
    key: '50000000-0000-0000-0000-00000000000' + index,
    attachments: [0, 1, 2].map(file => ({ ...manifest, name: file + '.txt', size: 20000000 })) }));
  const make = () => ({ solution: definition, contents: [], operations: { formatVersion: 1, issues: { ...h.transfer, issues } },
    issueAttachments: issues.reduce((files, issue) => files.concat(issue.attachments.map(attachment =>
      ({ issueKey: issue.key, attachment, bytes: { length: attachment.size } }))), []) });
  assert.throws(() => packages.verifyPackage(make()), /100 MB combined/);
  issues[1].attachments.pop();
  assert.throws(() => packages.verifyPackage(make()), /size\/SHA256 mismatch/);
});
test('packages reject 501 supporting files despite valid per-issue metadata', () => {
  const h = trackerHarness(); const definition = solution(); definition.id = h.transfer.solutionId;
  const bytes = evidenceBytes(); const manifest = evidenceModel.attachmentManifest('one.txt', bytes);
  const issues = Array.from({ length: 26 }, (_, index) => ({ ...h.transfer.issues[0], comments: [],
    key: '50000000-0000-0000-0000-' + String(index + 1).padStart(12, '0'),
    attachments: Array.from({ length: index === 25 ? 1 : 20 }, (_, file) => ({ ...manifest, name: file + '.txt' })) }));
  const payload = { solution: definition, contents: [], operations: { formatVersion: 1, issues: { ...h.transfer, issues } },
    issueAttachments: issues.reduce((files, issue) => files.concat(issue.attachments.map(attachment => ({ issueKey: issue.key, attachment, bytes }))), []) };
  assert.throws(() => packages.verifyPackage(payload), /500 evidence/);
});
test('evidence selection preflights bounds and stages real bytes without issue writes', async () => {
  const h = trackerHarness(); const Panel = load('components/IssuesPanel').IssuesPanel;
  const panel = dialogHarness(Panel, { store: h.store, buttonDisplayMode: 'text' }); panel.mounted = true;
  let staging; panel.work = action => staging = action();
  panel.stageFiles({ currentTarget: { value: 'input', files: [{ name: 'one.txt', size: 20000001 }] } });
  await rejects(staging, /20 MB/); assert.strictEqual(panel.state.pendingEvidence.length, 0);
  const bytes = evidenceBytes();
  panel.stageFiles({ currentTarget: { value: 'input', files: [{ name: 'one.txt', size: bytes.length, bytes }] } }); await staging;
  assert.strictEqual(panel.state.pendingEvidence[0].name, 'one.txt');
  assert.deepStrictEqual(Buffer.from(panel.state.pendingEvidence[0].bytes), Buffer.from(bytes));
  assert.strictEqual(h.writes.length, 0);
});
test('native upload rejects stale item identities and issue quotas before any binary write', async () => {
  const h = await evidenceHarness(); h.rows[0].__metadata.etag = '"concurrent"';
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes()), /issue changed/);
  assert.strictEqual(h.uploads, 0);
  h.issue = await h.store.issue(h.catalog, 1); h.rows[0].GUID = '40000000-0000-0000-0000-000000000002';
  await rejects(h.store.uploadAttachment(h.catalog, h.issue, 'one.txt', evidenceBytes()), /issue changed/);
  assert.strictEqual(h.uploads, 0);
});
test('issue save verification retains known IDs instead of accepting mismatched saved values', async () => {
  const h = trackerHarness(); const catalog = (await h.store.catalogs())[0]; const request = h.store.transport.request;
  h.store.transport.request = async (path, method, body, etag) => {
    const result = await request(path, method, body, etag);
    if ((!method || method === 'GET') && path.includes('/items(')) { return { ...result, Title: 'Concurrent edit' }; }
    return result;
  };
  let failure; try { await h.store.save(catalog, h.input); } catch (error) { failure = error; }
  assert(failure.message.includes('could not be verified')); assert.strictEqual(failure.savedItemId, 1); assert(!failure.creationUncertain);
  h.store.transport.request = async () => ({ ...h.rows[0], Id: 2 });
  await rejects(h.store.issue(catalog, 1), /different issue item identity/);
});

require('./solutionSecurity.test')({ test, load, assert, solution, store, dialogHarness, htmlOf });
require('./solutionPrivacy.test')({ test, load, assert, solution });
require('./securityPrivacyUi.test')({ test, assert, load, solution, managerHarness, uiStrings, buttonByLabel, htmlOf });
require('./deferredApply.test')({ test, assert, e, load, recreationHarness, columnCopyHarness, managerHarness, htmlOf, uiStrings, field, liveField, fieldId });
require('./managerGroups.test')({ test, load, assert, dialogHarness, htmlOf, uiStrings });
require('./resourceCapture.test')({ test, assert, e, load, store, solution, live, binding, field, liveField, fieldId, listId, viewId,
  columnCopyHarness, managerHarness, dialogHarness, htmlOf, uiStrings });
require('./historyReview.test')({ test, assert, e, solution, managerHarness, htmlOf, uiStrings });
require('./solutionHelp.test')({ test, assert, load, htmlOf });
require('./reporterDocuments.test')({ test, load, assert, dialogHarness, htmlOf, uiStrings });
require('./assetPreview.test')({ test, load, assert, dialogHarness, htmlOf, uiStrings });
require('./solutionDeployment.test')({ test, load, assert, dataDefinition, portablePageDefinition, dialogHarness, htmlOf });
require('./publisherReview.test')({ test, assert, load, e, uiStrings });
require('./runReport.test')({ test, assert, load, solution, managerHarness, htmlOf, uiStrings });
require('./screenshotRegressions.test')({ test, assert, load, e, store, solution, savedDefinition, binding, listId, fieldId,
  documentStorageFields, dataAdapterHarness, dataDefinition, managerHarness, buttonByLabel, controlByLabel, htmlOf, uiStrings, accessFixture });
require('./queuedFixes.test')({ test, assert, load, e, store, solution, binding, listId, fieldId, target,
  managerHarness, savedDefinition, buttonByLabel, controlByLabel, htmlOf, uiStrings, dataDefinition, dataAdapterHarness, pageAdapterHarness });
require('./migration.test')({ test, assert, load, solution, e, dialogHarness, htmlOf, uiStrings });
require('./managedColumns.test')({ test, assert, load, e, store, solution, live, binding, liveField, target, executionHarness, newResourcesExecutionHarness });
require('./managedColumnAdministration.test')({ test, assert, load, e, store, solution, live, binding, liveField, target, browser, executionHarness });
require('./makerStorage.test')({ test, assert, load, e, solution, binding, target, accessFixture, store });
require('./themes.test')({ test, assert, load, store, solution, htmlOf, uiStrings });
require('./sharedMakerStorage.test')({ test, assert, load, e, solution, binding, target });
require('./deploymentTargets.test')({ test, assert, load, solution, managerHarness, uiStrings, buttonByLabel, htmlOf });
require('./powerPlatformIntegration.test')({ test, assert, load, solution, managerHarness, uiStrings, htmlOf });
require('./powerPlatformWorker.test')({ test, assert, load, solution });
require('./issueEvents.test')({ test, load, assert, dialogHarness, htmlOf, uiStrings });
require('./queueUsability.test')({ test, assert, load, e, solution, managerHarness, savedDefinition, buttonByLabel, htmlOf, uiStrings, target, dataDefinition });
require('./portableSettings.test')({ test, assert, load, store, solution, e, htmlOf });
require('./solutionDataWorkflow.test')({ test, assert, load, store, solution, e, htmlOf, managerHarness, savedDefinition,
  buttonByLabel, controlByLabel, uiStrings, target, dataDefinition, dataAdapterHarness, listId });
require('./importExpressions.test')({ test });
require('./sampleFileGenerator.test')({ test, assert, load });
require('./libraryData.test')({ test, assert, load, e, dataDefinition, dataAdapterHarness, listId, managerHarness, htmlOf, uiStrings });

(async () => {
  let failures = 0;
  for (const item of tests) {
    try { await item.execute(); console.log('PASS ' + item.name); }
    catch (error) { failures++; console.error('FAIL ' + item.name + '\n' + error.stack); }
  }
  console.log(tests.length + ' tests; ' + failures + ' failures');
  process.exitCode = failures ? 1 : 0;
})();

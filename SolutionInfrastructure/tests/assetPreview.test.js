'use strict';
module.exports = function ({ test, assert, load, dialogHarness, htmlOf, uiStrings }) {
  const React = require('react'), crypto = require('crypto'), engine = load('engine');
  const Preview = load('components/AssetPreview').AssetPreview;
  const Panel = load('components/AssetsPanel').AssetsPanel;
  function content(name, source) {
    const bytes = typeof source === 'string' ? new Uint8Array(Buffer.from(source, 'utf8')) : source;
    return { bytes, document: { id: engine.newId(), contentId: engine.newId(), asset: true,
      revision: 1, name, category: 'Solution Asset', description: '', uploaded: '2026-01-01T00:00:00.000Z',
      size: bytes.length, sha256: crypto.createHash('sha256').update(bytes).digest('hex') } };
  }
  function preview(value, props = {}) {
    const component = dialogHarness(Preview, Object.assign({ document: value.document, contextKey: 'one',
      buttonDisplayMode: 'text', load: async () => value.bytes, download: () => {}, onClose: () => {} }, props));
    component.mounted = true; return component;
  }
  function markup(component) { return htmlOf(React.createElement('div', undefined, component.render().props.children)); }
  function find(node, predicate) {
    if (!node || typeof node !== 'object') { return undefined; }
    if (predicate(node)) { return node; }
    for (const child of React.Children.toArray(node.props && node.props.children)) {
      const result = find(child, predicate); if (result) { return result; }
    }
  }
  test('new native asset uploads and acquisitions retain readable names and portable pinned destinations', async () => {
    const Store = load('SharePointStore').SharePointStore, paths = load('pagePortability'), packages = load('solutionPackage');
    const store = Object.create(Store.prototype), value = content('Project logo (dark).PNG', 'Saved image');
    store.webUrl = 'https://farm.example/sites/test';
    store.save = async (definition, stored, uploads) => {
      uploads.forEach(upload => packages.verifyDocumentContent(upload.document, upload.bytes));
      return { definition };
    };
    let stored = await store.uploadDocument({ definition: engine.blankSolution() }, value.document.name, value.bytes, 'Solution Asset', '', '', true);
    const uploaded = stored.definition.documents[0];
    assert.strictEqual(uploaded.assetFileName, 'Project-logo-dark-' + value.document.sha256 + '.png');
    store.assertStoredTarget = async () => {};
    store.request = async () => ({ Length: String(value.bytes.length) });
    store.pageFileBytes = async () => value.bytes;
    stored = await store.captureAsset(stored, store.webUrl + '/SiteAssets/Acquired%20config.xml');
    const acquired = stored.definition.documents[1];
    assert.strictEqual(acquired.assetFileName, 'Acquired-config-' + value.document.sha256 + '.xml');
    const restored = await packages.importPackage(await packages.exportPackage({ solution: stored.definition,
      contents: stored.definition.documents.map(document => ({ document, bytes: value.bytes })) }));
    for (const naming of ['prefix', 'suffix']) {
      restored.solution.naming = naming;
      for (const target of ['https://farm.example/sites/one', 'https://other.example/sites/two']) {
        assert.strictEqual(paths.pageAssetTarget(restored.solution, restored.solution.documents[0], target),
          paths.solutionAssetFolder(restored.solution, target) + '/' + uploaded.assetFileName);
      }
    }
  });
  test('new asset uploads preserve legacy URLs and retain each association naming style on replacement', async () => {
    const Store = load('SharePointStore').SharePointStore, paths = load('pagePortability'), store = Object.create(Store.prototype);
    const legacy = content('legacy.png', 'Old image'), next = content('Project logo.png', 'New image');
    store.save = async definition => ({ definition });
    const definition = engine.blankSolution(); definition.documents = [legacy.document];
    const target = 'https://farm.example/sites/target', original = paths.pageAssetTarget(definition, legacy.document, target);
    let stored = await store.uploadDocument({ definition }, next.document.name, next.bytes, 'Solution Asset', '', '', true);
    assert.strictEqual(paths.pageAssetTarget(stored.definition, stored.definition.documents[0], target), original);
    stored = await store.uploadDocument(stored, legacy.document.name, legacy.bytes, 'Solution Asset', '', legacy.document.id, true);
    assert.strictEqual(stored.definition.documents[0].assetFileName, undefined);
    assert.strictEqual(paths.pageAssetTarget(stored.definition, stored.definition.documents[0], target), original);
    const modern = stored.definition.documents[1], previousName = modern.assetFileName;
    stored = await store.uploadDocument(stored, modern.name, legacy.bytes, 'Solution Asset', '', modern.id, true);
    assert.strictEqual(stored.definition.documents[1].assetFileName, 'Project-logo-' + legacy.document.sha256 + '.png');
    assert.notStrictEqual(stored.definition.documents[1].assetFileName, previousName);
    assert.strictEqual(stored.definition.documents[1].id, modern.id);
  });
  test('readable asset filenames are bounded safe leaves and reject altered or non-asset destinations', () => {
    for (const name of ['R\u00e9sum\u00e9 logo (draft).PNG', 'A'.repeat(120) + '.txt', '\u00e9'.repeat(120) + '.xml']) {
      const value = content(name, 'Saved bytes'), document = value.document;
      document.assetFileName = engine.readableAssetFileName(document);
      engine.validateDocument(document);
      assert(/^[A-Za-z0-9][A-Za-z0-9_-]{0,39}-[a-f0-9]{64}\.[a-z]+$/.test(document.assetFileName));
      assert.strictEqual(document.assetFileName.slice(-(document.sha256.length + engine.documentExtension(name).length + 2)),
        '-' + document.sha256 + '.' + engine.documentExtension(name));
      for (const assetFileName of ['../outside.png', document.assetFileName.replace(document.sha256, '0'.repeat(64)), 'wrong-' + document.sha256 + '.png']) {
        assert.throws(() => engine.validateDocument(Object.assign({}, document, { assetFileName })), /Asset filename/);
      }
      assert.throws(() => engine.validateDocument(Object.assign({}, document, { asset: false, assetFileName: 'outside.txt', name: 'file.txt' })), /Asset filename/);
    }
  });
  test('asset previews render HTML, SVG, XML and other text as escaped source without executable markup', async () => {
    for (const extension of ['html', 'htm', 'svg', 'xml', 'json', 'css', 'txt']) {
      const source = '<script>window.pwned=1</script><img src="https://outside.example/a" onerror="run()"> \u00e9';
      const component = preview(content('source.' + extension, source)); await component.load();
      assert.strictEqual(component.state.text, source); assert.strictEqual(component.state.error, '');
      const html = markup(component);
      assert(html.includes('&lt;script&gt;')); assert(!/<script|<iframe|<img|<svg/.test(html));
      assert(!html.includes('dangerouslySetInnerHTML')); assert(!component.state.image);
    }
  });
  test('asset source preview enforces the exact byte limit and retains the complete verified download', async () => {
    for (const size of [1000000, 1000001]) {
      const value = content('large.txt', new Uint8Array(size).fill(65)); let downloaded;
      const component = preview(value, { download: (name, bytes) => { downloaded = { name, bytes }; } });
      await component.load();
      assert.strictEqual(component.state.error, '');
      if (size === 1000000) { assert.strictEqual(component.state.text.length, size); }
      else { assert.strictEqual(component.state.text, undefined); assert.strictEqual(component.state.notice, uiStrings.AssetPreviewTextLimit); }
      const button = find(component.render(), node => node.type === 'button' && node.props['aria-label'] === uiStrings.DownloadDocument);
      assert.strictEqual(button.props.disabled, false); button.props.onClick();
      assert.strictEqual(downloaded.bytes.length, size); assert.strictEqual(downloaded.name, value.document.name);
    }
    const malformed = preview(content('bad.xml', new Uint8Array([255])));
    await malformed.load(); assert.strictEqual(malformed.state.error, uiStrings.AssetPreviewEncoding);
    assert.strictEqual(malformed.state.text, undefined);
  });
  test('asset preview refuses changed bytes and does not substitute a newer revision or enable download', async () => {
    const value = content('readme.txt', 'Pinned bytes');
    const component = preview(value, { load: async () => new Uint8Array([1, 2, 3]) });
    await component.load(); assert(component.state.error.includes('SHA256 mismatch'));
    assert.strictEqual(component.state.text, undefined); assert.strictEqual(component.bytes, undefined);
    assert.strictEqual(find(component.render(), node => node.type === 'button' &&
      node.props['aria-label'] === uiStrings.DownloadDocument).props.disabled, true);
  });
  test('image previews use raster MIME types and release object URLs on context changes and unmount', async () => {
    const create = URL.createObjectURL, revoke = URL.revokeObjectURL, created = [], revoked = [];
    try {
      URL.createObjectURL = blob => { created.push(blob); return 'blob:preview-' + created.length; };
      URL.revokeObjectURL = url => revoked.push(url);
      const component = preview(content('picture.png', new Uint8Array([137, 80, 78, 71])));
      await component.load(); assert.strictEqual(created[0].type, 'image/png');
      assert.strictEqual(component.state.image, 'blob:preview-1');
      component.componentWillReceiveProps(Object.assign({}, component.props, { contextKey: 'two' }));
      assert.deepStrictEqual(revoked, ['blob:preview-1']);
      await component.load(); component.componentWillUnmount();
      assert.deepStrictEqual(revoked, ['blob:preview-1', 'blob:preview-2']);
    } finally { URL.createObjectURL = create; URL.revokeObjectURL = revoke; }
  });
  test('closing an asset preview or changing context discards a pending previous load', async () => {
    for (const close of [false, true]) {
      const value = content('readme.txt', 'Previous solution'); let finish;
      const component = preview(value, { load: () => new Promise(resolve => { finish = resolve; }) });
      const pending = component.load();
      if (close) { component.componentWillUnmount(); }
      else { component.componentWillReceiveProps(Object.assign({}, component.props, { contextKey: 'other-solution' })); }
      finish(value.bytes); await pending;
      assert.strictEqual(component.state.text, undefined); assert.strictEqual(component.bytes, undefined);
    }
  });
  test('XML assets round-trip in solution packages and inspect references without resolving entities or namespace URLs', async () => {
    const value = content('config.xml', '<root xmlns="urn:example"><file href="https://outside.example/a.xml"/></root>');
    const solution = engine.blankSolution(); solution.documents = [value.document];
    const packages = load('solutionPackage'), assets = load('solutionAssets');
    const parsed = await packages.importPackage(await packages.exportPackage({ solution, contents: [value] }));
    assert.strictEqual(parsed.solution.documents[0].name, 'config.xml');
    assert.deepStrictEqual(Buffer.from(parsed.contents[0].bytes), Buffer.from(value.bytes));
    const references = assets.inspectAssetReferences(value.document, value.bytes);
    assert.strictEqual(references.complete, true); assert.deepStrictEqual(Array.from(references.references), ['https://outside.example/a.xml']);
    const dtd = content('entity.xml', '<!DOCTYPE root SYSTEM "https://outside.example/schema.dtd"><root/>');
    assert.strictEqual(assets.inspectAssetReferences(dtd.document, dtd.bytes).complete, false);
    const html = content('normal.html', '<!DOCTYPE html><html><body>Static</body></html>');
    assert.strictEqual(assets.inspectAssetReferences(html.document, html.bytes).complete, true);
  });
  test('asset filenames open safe previews while Office and PDF assets use isolated native new-tab links', () => {
    const solution = engine.blankSolution(), names = ['readme.txt', 'photo.png', 'page.html', 'config.xml', 'office.docx', 'sheet.xlsx', 'file.pdf'];
    solution.documents = names.map(name => content(name, 'Saved file').document);
    let selected, urls = [];
    const component = dialogHarness(Panel, { stored: { definition: solution }, disabled: false, nativeReady: true,
      store: { documentsReady: true, environmentReady: true, webUrl: 'https://farm.example/sites/test',
        documentUrl: document => { urls.push(document.name); return '/documents/' + document.contentId + '?web=1'; } },
      onPreview: document => { selected = document; } });
    const rendered = component.render();
    find(rendered, node => node.type === 'button' && node.props['aria-label'] === uiStrings.AssetPreviewTitle + ': readme.txt').props.onClick();
    assert.strictEqual(selected.name, 'readme.txt');
    assert.deepStrictEqual(urls.sort(), ['file.pdf', 'office.docx', 'sheet.xlsx']);
    for (const name of ['office.docx', 'sheet.xlsx', 'file.pdf']) {
      const link = find(rendered, node => node.type === 'a' && node.props.children === name);
      assert.strictEqual(link.props.target, '_blank'); assert.strictEqual(link.props.rel, 'noopener noreferrer');
    }
  });
};

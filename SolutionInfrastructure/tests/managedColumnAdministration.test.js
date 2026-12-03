'use strict';
module.exports = function ({ test, assert, load, e, store, solution, live, binding, liveField, target, browser, executionHarness }) {
  const model = load('managedColumns');
  const fieldId = '12345678-1234-1234-1234-123456789012';
  const root = { url: target, siteId: 'aaaaaaaa-1111-2222-3333-123456789012', webId: 'bbbbbbbb-1111-2222-3333-123456789012' };
  function column(name = 'Classification') {
    const field = Object.assign(e.blankField(), { id: 'policy_' + fieldId.replace(/-/g, ''),
      internalName: name, title: name, enforceUniqueValues: false });
    return { field, appliesTo: 'both', source: 'site', site: { fieldId, webUrl: target } };
  }
  function native(value) {
    const field = value.field;
    return { Id: fieldId, InternalName: field.internalName, Title: field.title, TypeAsString: field.type,
      Required: field.required, Indexed: field.indexed, EnforceUniqueValues: false,
      ReadOnlyField: false, Hidden: false, FromBaseType: false, Description: '', DefaultValue: '',
      SchemaXml: e.fieldXml(field).replace('<Field ', '<Field ID="{' + fieldId + '}" SourceID="{' + root.siteId + '}" ') };
  }
  function harness(value = column()) {
    const s = store(); const raw = solution(); raw.releaseId = 'release1';
    const stored = { definition: raw, bindings: [binding()], currentRelease: 'release1' };
    let rows = [], writes = 0, permissionReads = 0;
    const policy = { formatVersion: 1, revision: 1, columns: [value] };
    s.preflight = async () => {}; s.centralPreflight = async () => {};
    s.release = async () => e.clone(raw); s.inventory = async () => [live()];
    s.managedColumnPolicy = async () => ({ value: e.clone(policy), etag: '"1"' });
    s.managedSiteColumnScope = async () => root; s.identity = async () => root;
    s.transportCollection = async () => e.clone(rows);
    s.transportRequest = async (url, path, method, body) => {
      assert.strictEqual(url, root.url);
      if (path.includes('effectiveBasePermissions')) { permissionReads++; return { Low: '4294967295', High: '2147483647' }; }
      assert.strictEqual(path, '/web/fields/createFieldAsXml'); assert.strictEqual(method, 'POST');
      const xml = JSON.parse(body).parameters.SchemaXml;
      assert(xml.includes('ID="{' + fieldId + '}"')); assert(xml.includes('Name="' + value.field.internalName + '"'));
      writes++; rows = [native(value)]; return rows[0];
    };
    return { s, stored, value, policy, rows: next => { rows = next; }, writes: () => writes, permissionReads: () => permissionReads };
  }
  function browserScreen(panel) {
    const Modal = load('components/ManagerDialog').ManagerModal;
    const modal = panel.render().props.children.find(child => child && child.type === Modal);
    return { modal, markup: modal ? require('react-dom/server').renderToStaticMarkup(
      require('react').createElement('div', undefined, modal.props.children)) : '' };
  }
  test('native leading-underscore names browse with native provenance while new local names remain invalid', async () => {
    const h = harness(column('_DCDateModified')); h.value.field.type = 'DateTime'; h.value.field.dateTimeFormat = 'dateTime';
    h.rows([native(h.value)]);
    const result = await h.s.managedSiteColumns(target);
    assert.strictEqual(result[0].field.internalName, '_DCDateModified');
    assert.strictEqual(result[0].fieldId, fieldId);
    model.validateManagedColumnPolicy(h.policy);
    const local = e.clone(h.policy); local.columns[0].source = 'local'; delete local.columns[0].site;
    assert.throws(() => model.validateManagedColumnPolicy(local), /New column internal names/);
    assert.strictEqual(e.fieldInternalNameIssue('_DCDateModified'), 'format');
    const resource = e.blankResource(); resource.fields = [{ ...h.value.field, id: 'ordinary' }];
    assert.throws(() => e.validateResource(resource), /must start with a letter/);
  });
  test('Compare explicitly plans root creation before attachment and Apply reuses verified native identity without rewriting', async () => {
    const h = harness(); const plan = await h.s.compare(h.stored, false);
    assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
    assert.strictEqual(plan.operations[0].action, 'createManagedSiteField');
    assert(plan.operations.some(op => op.action === 'createField'));
    assert(plan.warnings.some(w => w.includes(root.url) && w.includes(fieldId)));
    assert(h.permissionReads() > 0);
    await h.s.executeOperation(plan.operations[0], plan.solution, h.stored.bindings, h.policy);
    assert.strictEqual(h.writes(), 1);
    await h.s.executeOperation(plan.operations[0], plan.solution, h.stored.bindings, h.policy);
    assert.strictEqual(h.writes(), 1);
    const after = await h.s.compare(h.stored, false);
    assert(!after.operations.some(op => op.action === 'createManagedSiteField'));
    assert.notStrictEqual(after.fingerprint, plan.fingerprint);
  });
  test('reviewed Apply provisions a missing native root field before linked list attachment and verifies both without persisting policy overlays', async () => {
    const h = executionHarness(); const s = h.s; const value = column();
    const policy = { formatVersion: 1, revision: 1, columns: [value] };
    const row = native(value); let rows = []; const events = [];
    h.actual.description = '';
    const before = JSON.stringify(h.stored.definition);
    s.preflight = s.centralPreflight = s.assertClaim = async () => {};
    s.release = async () => e.clone(h.stored.definition);
    s.managedColumnPolicy = async () => ({ value: e.clone(policy), etag: '"1"' });
    s.managedSiteColumnScope = s.identity = async () => root;
    s.transportCollection = async () => e.clone(rows);
    s.transportRequest = async (url, path, method) => {
      if (path.includes('effectiveBasePermissions')) return { Low: '4294967295', High: '2147483647' };
      assert.strictEqual(path, '/web/fields/createFieldAsXml'); assert.strictEqual(method, 'POST');
      rows = [row]; events.push('native:root'); return row;
    };
    s.compare = load('SharePointStore').SharePointStore.prototype.compare;
    s.executeOperation = load('SharePointStore').SharePointStore.prototype.executeOperation;
    s.request = async (path, method, body) => {
      if (path.endsWith('/fields/createFieldAsXml')) {
        assert.strictEqual(rows.length, 1);
        assert.strictEqual(JSON.parse(body).parameters.SchemaXml, row.SchemaXml);
        events.push('native:list');
        h.actual.fields.push({ ...liveField(value.field), id: fieldId, siteColumnSource: '{' + root.siteId + '}' });
        return row;
      }
      if (path.includes('/fields(guid')) return row;
      return { Id: 1 };
    };
    s.checkpoint = async (stored, token, bindings) => { h.stored.bindings = e.clone(bindings); };
    s.load = async () => h.stored;
    const plan = await s.compare(h.stored, false);
    assert.strictEqual(plan.blockers.length, 0);
    const result = await s.applyReviewedPlan(h.stored, plan, [], false, h.stored.definition.name, () => {});
    assert.strictEqual(result.status, 'Succeeded');
    assert.deepStrictEqual(events, ['native:root', 'native:list']);
    assert.strictEqual(h.stored.bindings[0].fields[value.field.id].id, fieldId);
    assert.strictEqual(JSON.stringify(h.stored.definition), before);
  });
  test('same-name/different-GUID, incompatible shared schema and denied root writes block native provisioning', async () => {
    const h = harness();
    for (const row of [{ ...native(h.value), Id: '99999999-1111-2222-3333-123456789012' },
      { ...native(h.value), Title: 'Changed Shared Title' }]) {
      h.rows([row]); const plan = await h.s.compare(h.stored, false);
      assert(plan.blockers.length > 0); assert(plan.issues.some(issue => issue.code === 'managedSiteColumn'));
    }
    h.rows([]); h.s.transportRequest = async () => ({ Low: '0', High: '0' });
    const denied = await h.s.compare(h.stored, false);
    assert(denied.blockers.some(reason => reason.includes('Manage Web')));
    assert.strictEqual(h.writes(), 0);
  });
  test('immediate native creation requires explicit confirmation, checks conflict again and returns a staged site identity', async () => {
    const h = harness(); const field = e.clone(h.value.field);
    const review = await h.s.reviewManagedSiteColumnCreation(target, field);
    await assert.rejects(h.s.createManagedSiteColumn(review, false), /Confirm/);
    assert.strictEqual(h.writes(), 0);
    h.rows([native(h.value)]);
    await assert.rejects(h.s.createManagedSiteColumn(review, true), /already uses/);
    assert.strictEqual(h.writes(), 0);
    h.rows([]);
    const result = await h.s.createManagedSiteColumn(review, true);
    assert.strictEqual(result.fieldId, fieldId); assert.strictEqual(result.webUrl, root.url);
    assert.strictEqual(h.writes(), 1);
    assert.strictEqual(h.policy.revision, 1);
  });
  test('native-create success followed by verification failure explains reconciliation and never blindly retries or deletes', async () => {
    const h = harness(); const review = await h.s.reviewManagedSiteColumnCreation(target, h.value.field);
    const request = h.s.transportRequest; let created = false;
    h.s.transportRequest = async (...args) => { const row = await request(...args); if (args[2] === 'POST') created = true; return row; };
    h.s.transportCollection = async () => { if (created) throw new Error('Read failed'); return []; };
    await assert.rejects(h.s.createManagedSiteColumn(review, true), error =>
      error.message.includes(fieldId) && error.message.includes('No rollback or retry') && error.message.includes('Refresh Site Columns'));
    assert.strictEqual(h.writes(), 1);
  });
  test('root resolution rejects cross-origin and changing site-collection identity before querying fields', async () => {
    const s = store(); let calls = 0;
    s.identity = async url => { calls++; return { ...root, url, siteId: calls === 1 ? root.siteId : root.webId }; };
    s.transportRequest = async () => ({ Url: target });
    await assert.rejects(s.managedSiteColumnScope('https://other.example/sites/reference'), /origin/);
    assert.strictEqual(calls, 0);
    await assert.rejects(s.managedSiteColumnScope(target), /identity changed/);
  });
  test('managed editor stages dialog changes, preserves selections through filtering and retires only successfully saved entries', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const h = harness(); const changes = [];
    const panel = new Panel({ store: h.s, disabled: false, onDirtyChange: value => changes.push(value),
      renderButton: () => undefined });
    panel.setState = (value, after) => { Object.assign(panel.state, value); if (after) after(); };
    panel.mounted = true; panel.state.loaded = true;
    panel.edit(); panel.change(value => { value.field.internalName = 'Draft'; value.field.title = 'Draft'; });
    panel.closeDialog(); assert.strictEqual(panel.state.policy.columns.length, 0);
    panel.edit(); panel.change(value => { value.field.internalName = 'Draft'; value.field.title = 'Draft'; });
    panel.accept(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(panel.state.policy.columns.length, 1); assert.strictEqual(panel.savedIds.length, 0);
    assert.strictEqual(panel.state.dirty, true);
    const staged = e.clone(panel.state.policy);
    h.s.saveManagedColumnPolicy = async () => {};
    h.s.managedColumnPolicy = async () => { throw new Error('Refresh failed after successful save'); };
    panel.state.acknowledged = true; panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(panel.savedIds[0], staged.columns[0].field.id);
    assert.strictEqual(panel.state.loaded, false); assert.strictEqual(panel.state.dirty, false);
    panel.state.selected = ['a']; panel.setState({ search: 'filtered out' });
    assert.deepStrictEqual(panel.state.selected, ['a']);
    assert(changes.includes(true) && changes.includes(false));
  });
  test('site-column browser rejects stale root queries and preserves checked selections while rendering filtered results', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const timers = []; const pending = {};
    const previousSetTimeout = browser.setTimeout, previousClearTimeout = browser.clearTimeout;
    browser.setTimeout = action => { timers.push(action); return timers.length; }; browser.clearTimeout = () => {};
    try {
      const s = { storageWebUrl: target, managedSiteColumnScope: url => new Promise(resolve => { pending[url] = resolve; }),
        managedSiteColumns: async url => [{ field: { ...column().field, title: url }, fieldId }] };
      const panel = new Panel({ store: s, disabled: false, renderButton: () => undefined });
      panel.setState = value => Object.assign(panel.state, value); panel.mounted = true; panel.state.loaded = true;
      panel.openBrowser(); timers.shift()();
      panel.browse(target + '/new'); timers.shift()();
      pending[target + '/new']({ ...root, url: target + '/new' });
      await new Promise(resolve => setImmediate(resolve));
      pending[target](root); await new Promise(resolve => setImmediate(resolve));
      assert.strictEqual(panel.state.root.url, target + '/new');
      assert.strictEqual(panel.state.available[0].field.title, target + '/new');
      panel.state.selected = [fieldId]; panel.state.search = 'not found';
      function find(element, name) {
        if (!element || typeof element !== 'object') return;
        if (element.type === name) return element;
        const children = element.props && element.props.children;
        for (const child of [].concat(children || [])) {
          const found = Array.isArray(child) ? child.map(value => find(value, name)).find(Boolean) : find(child, name);
          if (found) return found;
        }
      }
      const Modal = load('components/ManagerDialog').ManagerModal;
      const modal = find(panel.render(), Modal);
      const markup = require('react-dom/server').renderToStaticMarkup(
        require('react').createElement('div', undefined, modal.props.children));
      assert(markup.includes('No supported site columns match'));
      assert.deepStrictEqual(panel.state.selected, [fieldId]);
      panel.state.search = '';
      const visible = find(panel.render(), Modal);
      const checked = require('react-dom/server').renderToStaticMarkup(
        require('react').createElement('div', undefined, visible.props.children));
      assert(checked.includes('checked=""'));
      panel.componentWillUnmount();
      assert.strictEqual(panel.mounted, false);
    } finally { browser.setTimeout = previousSetTimeout; browser.clearTimeout = previousClearTimeout; }
  });
  test('site-column progress remains visible through debounce, root resolution and field retrieval before showing results', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const timers = [];
    const previousSetTimeout = browser.setTimeout, previousClearTimeout = browser.clearTimeout;
    browser.setTimeout = action => { timers.push(action); return timers.length; }; browser.clearTimeout = () => {};
    try {
      let resolveRoot, resolveFields;
      const s = { storageWebUrl: target,
        managedSiteColumnScope: () => new Promise(resolve => { resolveRoot = resolve; }),
        managedSiteColumns: () => new Promise(resolve => { resolveFields = resolve; }) };
      const panel = new Panel({ store: s, disabled: false, renderButton: () => undefined });
      panel.setState = value => Object.assign(panel.state, value); panel.mounted = true; panel.state.loaded = true;
      panel.openBrowser();
      const loadingKey = browserScreen(panel).modal.key;
      function assertLoading() {
        const screen = browserScreen(panel);
        assert.strictEqual(screen.modal.props.title, 'Loading Site Columns');
        assert(screen.markup.includes('sim-busy-spinner'));
        assert(screen.markup.includes('aria-busy="true"'));
        assert(screen.markup.includes('Reference Site URL'));
        assert(!screen.markup.includes('Search Site Columns'));
        assert(!screen.markup.includes('Available Supported Site Columns'));
        assert(!screen.markup.includes('No supported site columns match'));
      }
      assertLoading();
      timers.shift()(); assertLoading();
      resolveRoot(root); await new Promise(resolve => setImmediate(resolve)); assertLoading();
      resolveFields([{ field: column().field, fieldId }]); await new Promise(resolve => setImmediate(resolve));
      const ready = browserScreen(panel);
      assert.strictEqual(ready.modal.props.title, 'Add Site Columns');
      assert.strictEqual(ready.modal.key, loadingKey, 'Keep the reference URL input mounted while loading changes');
      assert(!ready.markup.includes('sim-busy-spinner'));
      assert(ready.markup.includes('Available Supported Site Columns'));
      assert(ready.markup.includes('Classification'));
      panel.componentWillUnmount();
    } finally { browser.setTimeout = previousSetTimeout; browser.clearTimeout = previousClearTimeout; }
  });
  test('failed site-column retrieval replaces progress with an explicit error and an enabled retry rather than empty results', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const timers = [];
    const previousSetTimeout = browser.setTimeout, previousClearTimeout = browser.clearTimeout;
    browser.setTimeout = action => { timers.push(action); return timers.length; }; browser.clearTimeout = () => {};
    try {
      const panel = new Panel({ store: { storageWebUrl: target, managedSiteColumnScope: async () => root,
        managedSiteColumns: async () => { throw new Error('Site columns could not be read'); } },
        disabled: false, renderButton: (label, icon, action, disabled) =>
          require('react').createElement('button', { onClick: action, disabled }, label) });
      panel.setState = value => Object.assign(panel.state, value); panel.mounted = true; panel.state.loaded = true;
      panel.openBrowser(); timers.shift()(); await new Promise(resolve => setImmediate(resolve));
      const screen = browserScreen(panel);
      assert.strictEqual(panel.state.browserBusy, false);
      assert(!screen.markup.includes('sim-busy-spinner'));
      assert(screen.markup.includes('role="alert">Site columns could not be read'));
      assert(!screen.markup.includes('No supported site columns match'));
      assert(screen.markup.includes('<button>Refresh Site Columns</button>'));
      panel.componentWillUnmount();
    } finally { browser.setTimeout = previousSetTimeout; browser.clearTimeout = previousClearTimeout; }
  });
  test('dismissing site-column progress ignores late field results without reopening the selection dialog', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const timers = [];
    const previousSetTimeout = browser.setTimeout, previousClearTimeout = browser.clearTimeout;
    browser.setTimeout = action => { timers.push(action); return timers.length; }; browser.clearTimeout = () => {};
    try {
      let resolveFields;
      const panel = new Panel({ store: { storageWebUrl: target, managedSiteColumnScope: async () => root,
        managedSiteColumns: () => new Promise(resolve => { resolveFields = resolve; }) },
        disabled: false, renderButton: () => undefined });
      panel.setState = value => Object.assign(panel.state, value); panel.mounted = true; panel.state.loaded = true;
      panel.openBrowser(); timers.shift()(); await new Promise(resolve => setImmediate(resolve));
      browserScreen(panel).modal.props.onClose();
      resolveFields([{ field: column().field, fieldId }]); await new Promise(resolve => setImmediate(resolve));
      assert.strictEqual(browserScreen(panel).modal, undefined);
      assert.strictEqual(panel.state.browserBusy, false);
      assert.strictEqual(panel.state.root, undefined);
      assert.strictEqual(panel.state.available.length, 0);
      panel.componentWillUnmount();
    } finally { browser.setTimeout = previousSetTimeout; browser.clearTimeout = previousClearTimeout; }
  });
  test('native editor Back returns to the browser without losing its search or checked columns or writing natively', () => {
    const React = require('react');
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const Modal = load('components/ManagerDialog').ManagerModal;
    let writes = 0;
    const panel = new Panel({ store: { storageWebUrl: target, createManagedSiteColumn: () => { writes++; } },
      disabled: false, renderButton: (label, icon, action, disabled) =>
        React.createElement('button', { onClick: action, disabled }, label) });
    panel.setState = value => Object.assign(panel.state, value);
    panel.state.loaded = true; panel.state.dialog = 'browser'; panel.state.root = root;
    panel.state.available = [{ field: column().field, fieldId }]; panel.state.selected = [fieldId]; panel.state.search = 'Class';
    const modal = () => panel.render().props.children.find(child => child && child.type === Modal);
    const browserKey = modal().key;
    panel.edit(undefined, true);
    assert.notStrictEqual(modal().key, browserKey);
    const footer = modal().props.children.find(child => child && child.type === 'footer');
    footer.props.children.find(child => child && child.props.children === 'Back').props.onClick();
    assert.strictEqual(panel.state.dialog, 'browser');
    assert.strictEqual(panel.state.root, root);
    assert.strictEqual(panel.state.search, 'Class');
    assert.deepStrictEqual(panel.state.selected, [fieldId]);
    assert.strictEqual(panel.state.available.length, 1);
    assert.strictEqual(panel.state.policy.columns.length, 0);
    assert.strictEqual(writes, 0);
  });
  test('native confirmation Back restores the entered editor details and does not interrupt a pending native operation', () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    const Modal = load('components/ManagerDialog').ManagerModal;
    const panel = new Panel({ store: { storageWebUrl: target }, disabled: false, renderButton: () => undefined });
    panel.setState = value => Object.assign(panel.state, value);
    panel.edit(undefined, true);
    panel.change(value => { value.field.internalName = 'Classification'; value.field.title = 'Classification'; });
    const before = e.clone(panel.state.draft);
    const modal = () => panel.render().props.children.find(child => child && child.type === Modal);
    const editorKey = modal().key;
    panel.state.nativeReview = { root, field: e.clone(before.field), nativeId: fieldId };
    assert.notStrictEqual(modal().key, editorKey);
    panel.working = true; panel.back();
    assert(panel.state.nativeReview);
    panel.working = false; panel.back();
    assert.strictEqual(panel.state.nativeReview, undefined);
    assert.strictEqual(panel.state.dialog, 'create');
    assert.deepStrictEqual(panel.state.draft, before);
    assert.strictEqual(modal().key, editorKey);
  });
  test('a pending managed draft cannot be saved into a different Manager storage context', async () => {
    const Panel = load('components/ManagedColumnsPanel').ManagedColumnsPanel;
    let writes = 0;
    const original = { storageWebUrl: target };
    const panel = new Panel({ store: original, disabled: false, renderButton: () => undefined });
    panel.setState = value => Object.assign(panel.state, value); panel.mounted = true;
    const policy = { formatVersion: 1, revision: 1, columns: [column()] };
    panel.stage(policy);
    panel.props = { ...panel.props, store: { storageWebUrl: target + '/other', saveManagedColumnPolicy: async () => { writes++; } } };
    panel.save(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(writes, 0);
    assert.strictEqual(panel.state.dirty, true);
    assert(panel.state.error.includes('Manager storage changed'));
    assert.strictEqual(panel.state.policy.columns[0].field.id, policy.columns[0].field.id);
  });
};

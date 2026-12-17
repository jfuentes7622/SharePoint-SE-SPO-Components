'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const json = value => JSON.parse(JSON.stringify(value));
const snapshots = [];
function nodes(node) {
  if (!node || typeof node !== 'object') { return []; }
  if (Array.isArray(node)) { return node.flatMap(nodes); }
  return [node].concat(nodes(node.props && node.props.children));
}
function fixture(project, multiChoice = false) {
  const root = path.join(__dirname, '..', project);
  const ts = require(path.join(root, 'node_modules', 'typescript'));
  const React = require(path.join(root, 'node_modules', 'react'));
  const server = require(path.join(root, 'node_modules', 'react-dom', 'server'));
  const document = require(path.join(root, 'node_modules', 'jsdom')).jsdom('<html><body></body></html>');
  const window = document.defaultView;
  const errors = [];
  const grid = project === 'GridControl';
  const base = path.join(root, 'src', 'webparts', grid ? 'gridControl' : 'sharePointDynamicForm');
  let strings;
  vm.runInNewContext(fs.readFileSync(path.join(base, 'loc', 'en-us.js'), 'utf8'), {
    define: (deps, factory) => { strings = factory(); }
  });
  function load(file) {
    const exports = {};
    vm.runInNewContext(ts.transpileModule(fs.readFileSync(file, 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
    }).outputText, {
      exports, window, document, DOMParser: window.DOMParser,
      console: { log() {}, warn() {}, error(...args) { errors.push(args); } },
      require(name) {
        if (name === 'react') { return React; }
        if (name.endsWith('WebPartStrings')) { return strings; }
        if (name.endsWith('/generated-values')) { return require('../scripts/generated-values'); }
        if (name.endsWith('/control-operation-events')) { return { publishOperation: async () => ({ errors: [] }) }; }
        if (name === '@microsoft/sp-http') { return { SPHttpClient: { configurations: { v1: {} } } }; }
        if (name === '@microsoft/sp-page-context') { return {}; }
        if (name === 'office-ui-fabric-react') {
          return { MessageBar: props => React.createElement('div', {}, props.children), MessageBarType: { warning: 2 } };
        }
        if (name.endsWith('/core/types')) { return load(path.join(root, 'src', 'formEngine', 'core', 'types.ts')); }
        if (name.endsWith('.scss')) {
          const generated = path.join(root, 'lib', 'webparts', 'sharePointDynamicForm', 'components', path.basename(name) + '.js');
          const styles = {};
          if (fs.existsSync(generated)) {
            vm.runInNewContext(fs.readFileSync(generated, 'utf8'), { exports: styles, require() {} });
          }
          styles.default = new Proxy(styles.default || {}, { get: (target, key) => target[key] || key });
          return styles;
        }
        if (name.endsWith('.css')) { return {}; }
        if (name === './LibraryBrowser') { return require('./loadLibraryBrowser')(root, window); }
        if (name === './GridValidation') { return load(path.join(base, 'components', 'GridValidation.ts')); }
        if (/FormDesigner$|RichTextEditor$|ReadOnlyRichText$|GridControlHost$|DateTime24HourInput$/.test(name)) { return {}; }
        throw new Error('Unexpected import: ' + name);
      }
    }, { filename: file });
    return exports;
  }
  function synchronous(component) {
    component.setState = function(update, callback) {
      this.state = Object.assign({}, this.state, typeof update === 'function' ? update(this.state, this.props) : update);
      if (callback) { callback(); }
    };
    return component;
  }
  const choices = ['First', 'Second', 'Third'];
  const field = { id: 'main', fieldName: 'Main', label: 'Main',
    type: multiChoice ? 'multiselect' : 'lookup', sharePointType: multiChoice ? 'MultiChoice' : 'LookupMulti',
    config: multiChoice ? { choices } : { allowMultiple: true } };
  const schema = { id: 'test', name: 'Test', listName: 'SubList', steps: [{ id: 'step', title: 'Main', fields: [field] }] };
  const props = { context: { instanceId: 'fixture', pageContext: { web: { absoluteUrl: 'https://example.test' } } },
    listName: 'SubList', mode: 'new', enableDiagnostics: false, gridSchemaJson: JSON.stringify(schema),
    formSchemaJson: JSON.stringify(schema), views: [], viewColumns: [], onSelectionChange() {}, onFilteredCountChange() {} };
  const Runtime = load(path.join(base, 'components', grid ? 'GridControl.tsx' : 'SharePointDynamicForm.tsx'))[
    grid ? 'GridControl' : 'SharePointDynamicFormContainer'];
  const c = synchronous(new Runtime(props));
  const metadata = { internalName: 'Main', title: 'Main', typeAsString: multiChoice ? 'MultiChoice' : 'LookupMulti',
    allowMultiple: !multiChoice, required: false, readOnly: false, hidden: false, choices: multiChoice ? choices : [] };
  const options = [{ id: 1, text: 'First' }, { id: 2, text: 'Second' }, { id: 3, text: 'Third' }];
  Object.assign(c.state, grid ? {
    accessLoading: false, hasReadAccess: true, hasEditAccess: true, fields: [{ Name: 'Main', DisplayName: 'Main' }],
    fieldMetadataByName: { main: metadata }, lookupOptionsByField: { main: options }, editingItemId: 0,
    editingValues: { Main: multiChoice ? ['Third', 'First'] : ['3', '1'] }
  } : {
    schema, loading: false, values: { main: multiChoice ? ['Third', 'First'] : ['3', '1'] },
    lookupOptions: { main: options.map(option => ({ Id: option.id, Title: option.text })) }
  });
  function configure(enabled) {
    field.config.enableSelectionOrdering = enabled;
    props.gridSchemaJson = JSON.stringify(schema);
  }
  const tree = () => grid ? c.renderEditingControl({ Name: 'Main' }) : c.renderField(field);
  const values = () => grid ? c.state.editingValues.Main : c.state.values.main;
  const setValues = value => { if (grid) { c.state.editingValues.Main = value; } else { c.state.values.main = value; } };
  const payload = () => grid ? c.buildEditingPayload() : c.buildSubmitPayload(schema);
  const selected = () => nodes(tree()).find(node => node.type === 'ol');
  const selectedLabels = () => nodes(selected()).filter(node => node.type === 'li')
    .map(item => nodes(item).find(node => node.type === 'span').props.children);
  const action = label => nodes(tree()).find(node => node.type === 'button' && node.props['aria-label'] === label);
  return { c, grid, field, schema, props, metadata, configure, tree, values, setValues, payload, selected, selectedLabels, action,
    load, base, synchronous, strings, errors, React, markup: element => server.renderToStaticMarkup(element) };
}

for (const project of ['DynamicForms', 'GridControl']) {
  test(project + ' applies New/Edit enablement independently and inherits legacy disabled settings', () => {
    const f = fixture(project, true);
    f.field.required = true;
    for (const settings of [{}, { disabled: true }, { enableInNew: false, enableInEdit: true },
      { enableInNew: true, enableInEdit: false }, { enableInNew: false, enableInEdit: false },
      { disabled: true, enableInNew: false, enableInEdit: true }]) {
      delete f.field.disabled; delete f.field.enableInNew; delete f.field.enableInEdit;
      Object.assign(f.field, settings);
      f.configure(true);
      for (const mode of ['new', 'edit']) {
        f.props.mode = mode;
        f.c.state.resolvedItemId = mode === 'new' ? 0 : 8;
        f.c.state.editingItemId = mode === 'new' ? 0 : 8;
        const setting = mode === 'new' ? settings.enableInNew : settings.enableInEdit;
        const enabled = setting === undefined ? settings.disabled !== true : setting;
        f.setValues(['Third', 'First']);
        if (f.grid) { assert.equal(f.tree() !== null, enabled); }
        else {
          assert.ok(nodes(f.tree()).filter(node => node.type === 'input')
            .every(node => !!node.props.disabled === !enabled));
          assert.equal(nodes(f.tree()).some(node => node.type === 'button' && !node.props.disabled), enabled);
        }
        assert.deepEqual(json(f.values()), ['Third', 'First'], 'Disabling must not clear selections');
        const payload = json(f.payload());
        if (f.grid && !enabled) { assert.equal(Object.hasOwn(payload, 'Main'), false); }
        else { assert.deepEqual(payload.Main, ['Third', 'First']); }
        f.setValues([]);
        const errors = f.grid ? f.c.validateEditingValues() : f.c.validateForm(f.schema).fieldErrors;
        assert.equal(!!errors[f.grid ? 'Main' : 'main'], enabled, 'Required validation follows the active mode');
      }
    }
    f.metadata.readOnly = true; f.field.readOnly = true;
    f.field.enableInNew = true; f.field.enableInEdit = true;
    f.configure(true);
    if (f.grid) { assert.equal(f.tree(), null, 'Mode settings cannot unlock a SharePoint read-only column'); }
    else { assert.ok(nodes(f.tree()).filter(node => node.type === 'input').every(node => node.props.disabled)); }
  });

  test(project + ' designer saves and reopens independent mode settings from legacy disabled fields', () => {
    const f = fixture(project, true);
    f.field.disabled = true;
    const Designer = f.load(path.join(f.base, 'components', f.grid ? 'GridDesigner.tsx' : 'FormDesigner.tsx'))[
      f.grid ? 'GridDesigner' : 'FormDesigner'];
    let saved;
    const props = Object.assign({}, f.props, {
      schema: f.schema, schemaJson: JSON.stringify(f.schema), onSave: value => { saved = JSON.parse(value); },
      onChange: value => { props.schema = value; }
    });
    const d = f.synchronous(new Designer(props));
    d.state.loading = false; d.state.selectedFieldId = 'main';
    const editor = () => f.grid ? d.renderFieldEditor() : d.renderFieldEditor(props.schema.steps[0].fields[0]);
    const toggle = label => {
      const wrapper = nodes(editor()).find(node => node.type === 'label'
        && nodes(node).some(child => child.props && [].concat(child.props.children).includes(label)));
      return nodes(wrapper).find(node => node.type === 'input');
    };
    assert.equal(toggle('Enable In New').props.checked, false);
    assert.equal(toggle('Enable In Edit').props.checked, false);
    toggle('Enable In Edit').props.onChange({ currentTarget: { checked: true } });
    assert.equal(toggle('Enable In New').props.checked, false, 'Changing Edit must not enable New');
    toggle('Enable In New').props.onChange({ currentTarget: { checked: true } });
    toggle('Enable In New').props.onChange({ currentTarget: { checked: false } });
    if (f.grid) { d.save(); } else { saved = json(props.schema); }
    assert.equal(saved.steps[0].fields[0].enableInNew, false);
    assert.equal(saved.steps[0].fields[0].enableInEdit, true);
    const reopenedProps = Object.assign({}, props, { schema: saved, schemaJson: JSON.stringify(saved) });
    const reopened = f.synchronous(new Designer(reopenedProps));
    reopened.state.loading = false; reopened.state.selectedFieldId = 'main';
    const reopenedEditor = () => f.grid ? reopened.renderFieldEditor() : reopened.renderFieldEditor(saved.steps[0].fields[0]);
    const modeLabels = () => nodes(reopenedEditor()).filter(node => node.type === 'label'
      && nodes(node).some(child => child.props && [].concat(child.props.children).some(text =>
        text === 'Enable In New' || text === 'Enable In Edit')));
    const modeInputs = () => modeLabels().map(label => nodes(label).find(node => node.type === 'input'));
    assert.deepEqual(modeInputs().map(input => input.props.checked), [false, true]);
    snapshots.push('<section class="mode-settings" id="mode-settings-' + project + '"><h2>' + project + ' - Mode Settings</h2>'
      + f.markup(f.React.cloneElement(reopenedEditor(), {}, modeLabels())) + '</section>');
    const reopenedField = f.grid ? reopened.state.fields[0] : saved.steps[0].fields[0];
    reopenedField.generatedValue = { formula: "'Generated'" };
    assert.ok(modeInputs().every(input => input.props.disabled && !input.props.checked));
    delete reopenedField.generatedValue;
    if (f.grid) {
      reopened.state.sharePointFields = [{ internalName: 'Main', type: 'MultiChoice', readOnly: true }];
    } else { reopenedField.readOnly = true; }
    assert.ok(modeInputs().every(input => input.props.disabled && !input.props.checked));
  });

  test(project + ' defaults to stacked selections and supports side-by-side without changing selection behavior', () => {
    const f = fixture(project);
    const sideBySide = () => nodes(f.tree()).find(node =>
      /lookupSelectionSideBySide|gc-lookup-selection-side-by-side/.test(node.props && node.props.className || ''));
    f.field.config.selectionOrderingLayout = 'sideBySide';
    assert.equal(sideBySide(), undefined, 'A saved layout has no effect with ordering off');
    f.configure(true);
    delete f.field.config.selectionOrderingLayout;
    f.configure(true);
    assert.equal(sideBySide(), undefined, 'Existing configurations stay stacked');
    for (const layout of ['stacked', 'sideBySide']) {
      f.field.config.selectionOrderingLayout = layout;
      f.configure(true);
      f.setValues(['3', '1']);
      assert.equal(!!sideBySide(), layout === 'sideBySide');
      assert.equal(nodes(f.tree()).some(node => node.type === 'strong' && node.props.children === f.strings.LookupSelectedItems), false);
      assert.equal(f.selected().props['aria-label'], 'Main - ' + f.strings.LookupSelectedItems);
      if (layout === 'sideBySide') {
        const panels = [].concat(sideBySide().props.children).filter(Boolean);
        assert.equal(panels.length, 2);
        assert.ok(nodes(panels[0]).some(node => node.type === 'input' && node.props.type === 'checkbox'));
        assert.ok(nodes(panels[1]).some(node => node.type === 'ol'));
      }
      snapshots.push('<section class="layout"><h2>' + project + ' - ' + layout + '</h2>' + f.markup(f.tree()) + '</section>');
      if (layout === 'sideBySide') {
        snapshots.push('<section class="narrow"><h2>' + project + ' - Side By Side, Narrow</h2>' + f.markup(f.tree()) + '</section>');
      }
      f.action('Move Down: Third').props.onClick();
      assert.deepEqual(json(f.values()), ['1', '3']);
      assert.deepEqual(json(f.payload().MainId.results || f.payload().MainId), [1, 3]);
      f.action('Remove: First').props.onClick();
      assert.deepEqual(json(f.values()), ['3']);
    }
    f.configure(false);
    assert.equal(sideBySide(), undefined);
    assert.equal(f.selected(), undefined);
  });

  test(project + ' renders compact ordering icons with accessible item-specific names in every button mode', () => {
    const f = fixture(project);
    f.configure(true);
    for (const mode of ['text', 'iconText', 'icon']) {
      f.props.buttonDisplayMode = mode;
      const buttons = nodes(f.tree()).filter(node => node.type === 'button');
      assert.equal(buttons.length, 6);
      for (const button of buttons) {
        assert.equal(button.props.title, button.props['aria-label']);
        assert.match(button.props.title, /^(Move Up|Move Down|Remove): (Third|First)$/);
        const icon = nodes(button).find(node => node.type === 'i');
        assert.ok(icon, 'Ordering actions must have icons even in toolbar text mode');
        assert.equal(icon.props['aria-hidden'], 'true');
        assert.match(icon.props.className, /ms-Icon--(ChevronUp|ChevronDown|Cancel)/);
      }
    }
    f.props.buttonDisplayMode = 'text';
    const longTitle = 'A Selected Lookup Value With A Long Descriptive Name';
    if (f.grid) { f.c.state.lookupOptionsByField.main[2].text = longTitle; }
    else { f.c.state.lookupOptions.main[2].Title = longTitle; }
    f.field.config.selectionOrderingLayout = 'sideBySide';
    f.configure(true);
    snapshots.push('<section class="narrow"><h2>' + project + ' - Long Labels, Side By Side</h2>' + f.markup(f.tree()) + '</section>');
  });

  test(project + ' keeps legacy checkboxes by default and orders only multi-value lookup selections', () => {
    const f = fixture(project);
    assert.equal(f.selected(), undefined);
    f.configure(false);
    assert.equal(f.selected(), undefined);
    f.configure(true);
    assert.deepEqual(f.selectedLabels(), ['Third', 'First']);
    assert.equal(f.action('Move Up: Third').props.disabled, true);
    assert.equal(f.action('Move Down: First').props.disabled, true);
    f.action('Move Up: First').props.onClick();
    assert.deepEqual(json(f.values()), ['1', '3']);
    f.action('Move Down: First').props.onClick();
    assert.deepEqual(json(f.values()), ['3', '1']);
    const unchecked = nodes(f.tree()).filter(node => node.type === 'input' && node.props.type === 'checkbox')[1];
    unchecked.props.onChange({ currentTarget: { checked: true } });
    assert.deepEqual(json(f.values()), ['3', '1', '2'], 'New selections append without sorting');
    f.action('Remove: First').props.onClick();
    assert.deepEqual(json(f.values()), ['3', '2']);
    if (f.grid) { f.metadata.allowMultiple = false; f.metadata.typeAsString = 'Lookup'; }
    else { f.field.config.allowMultiple = false; }
    assert.equal(f.selected(), undefined);
    if (f.grid) {
      f.metadata.allowMultiple = true; f.metadata.typeAsString = 'UserMulti'; f.field.type = 'person';
      f.props.gridSchemaJson = JSON.stringify(f.schema);
      assert.equal(f.selected(), undefined, 'Ordering does not apply to people fields');
    }
  });

  test(project + ' preserves unavailable selections, removal, empty/required and read-only protections', () => {
    const f = fixture(project);
    f.configure(true);
    f.setValues(['3', '99', '1']);
    f.action('Move Up: 99').props.onClick();
    assert.deepEqual(json(f.values()), ['99', '3', '1']);
    assert.deepEqual(json(f.payload().MainId.results || f.payload().MainId), [99, 3, 1]);
    f.action('Remove: 99').props.onClick();
    assert.deepEqual(json(f.values()), ['3', '1']);
    if (f.grid) {
      f.c.state.saving = true;
      assert.ok(nodes(f.tree()).filter(node => node.type === 'button').every(node => node.props.disabled));
      f.c.state.saving = false;
      f.field.readOnly = true; f.props.gridSchemaJson = JSON.stringify(f.schema);
      assert.equal(f.tree(), null);
      delete f.field.readOnly; f.field.disabled = true; f.props.gridSchemaJson = JSON.stringify(f.schema);
      assert.equal(f.tree(), null);
      delete f.field.disabled; f.props.gridSchemaJson = JSON.stringify(f.schema);
    } else {
      for (const protection of ['readOnly', 'disabled', 'view', 'linked', 'conditional', 'submitting']) {
        f.field.readOnly = protection === 'readOnly';
        f.field.disabled = protection === 'disabled';
        f.props.mode = protection === 'view' ? 'view' : 'new';
        f.c.state.resolvedItemId = protection === 'view' ? 8 : 0;
        f.props.linkedFieldTarget = protection === 'linked' ? 'Main' : '';
        f.c.state.isSubmitting = protection === 'submitting';
        f.schema.conditionalRules = protection === 'conditional'
          ? [{ id: 'disable', sourceField: 'Main', operator: 'contains', value: '3', targetField: 'Main', action: 'disable' }] : [];
        assert.ok(nodes(f.tree()).filter(node => node.type === 'button').every(node => node.props.disabled), protection);
      }
      f.c.state.isSubmitting = false;
    }
    f.setValues([]);
    assert.ok(f.markup(f.tree()).includes(f.strings.LookupOrderEmpty));
    if (f.grid) {
      f.metadata.required = true;
      assert.ok(f.c.validateEditingValues().Main);
    } else {
      f.field.required = true;
      assert.ok(f.c.validateForm(f.schema).fieldErrors.main);
    }
    assert.deepEqual(json(f.payload().MainId.results || f.payload().MainId), []);
  });

  for (const multiChoice of [false, true]) {
  test(project + ' designer persists ordering and layout for ' + (multiChoice ? 'Choice' : 'Lookup') + ' fields', () => {
    const f = fixture(project, multiChoice);
    const Designer = f.load(path.join(f.base, 'components', f.grid ? 'GridDesigner.tsx' : 'FormDesigner.tsx'))[
      f.grid ? 'GridDesigner' : 'FormDesigner'];
    let saved;
    const props = Object.assign({}, f.props, {
      schema: f.schema, schemaJson: JSON.stringify(f.schema), onSave: value => { saved = JSON.parse(value); },
      onChange: value => { props.schema = value; }
    });
    const d = f.synchronous(new Designer(props));
    d.state.loading = false; d.state.selectedFieldId = 'main';
    const editor = () => f.grid ? d.renderFieldEditor() : d.renderFieldEditor(props.schema.steps[0].fields[0]);
    const toggle = () => {
      const label = nodes(editor()).find(node => node.type === 'label'
        && [].concat(node.props.children).some(child => typeof child === 'string' && child.includes('Enable Selection Ordering')));
      return nodes(label).find(node => node.type === 'input');
    };
    const layout = () => nodes(editor()).find(node => node.type === 'select' && node.props.title === f.strings.LookupOrderLayout);
    assert.equal(toggle().props.checked, false);
    assert.equal(layout(), undefined, 'Layout is only offered when ordering is enabled');
    toggle().props.onChange({ currentTarget: { checked: true } });
    assert.equal(layout().props.value, 'stacked');
    assert.deepEqual(nodes(layout()).filter(node => node.type === 'option').map(node => node.props.value), ['stacked', 'sideBySide']);
    layout().props.onChange({ currentTarget: { value: 'sideBySide' } });
    if (f.grid) { d.save(); }
    else { saved = json(props.schema); }
    assert.equal(saved.steps[0].fields[0].config.enableSelectionOrdering, true);
    assert.equal(saved.steps[0].fields[0].config.selectionOrderingLayout, 'sideBySide');
    if (multiChoice) { assert.deepEqual(saved.steps[0].fields[0].config.choices, ['First', 'Second', 'Third']); }
    else { assert.equal(saved.steps[0].fields[0].config.allowMultiple, true); }
    toggle().props.onChange({ currentTarget: { checked: false } });
    assert.equal(toggle().props.checked, false);
    assert.equal(layout(), undefined);
    toggle().props.onChange({ currentTarget: { checked: true } });
    assert.equal(layout().props.value, 'sideBySide', 'Turning ordering off must not lose the saved layout');
    const reopenedProps = Object.assign({}, props, { schema: json(saved), schemaJson: JSON.stringify(saved) });
    const reopened = f.synchronous(new Designer(reopenedProps));
    reopened.state.loading = false; reopened.state.selectedFieldId = 'main';
    const reopenedEditor = f.grid ? reopened.renderFieldEditor() : reopened.renderFieldEditor(reopenedProps.schema.steps[0].fields[0]);
    assert.equal(nodes(reopenedEditor).find(node => node.type === 'select' && node.props.title === f.strings.LookupOrderLayout).props.value, 'sideBySide');
  });
  }

  test(project + ' sends the reordered ID sequence through existing create/edit REST payloads and hydrates it unchanged', async () => {
    const f = fixture(project);
    f.configure(true);
    f.action('Move Down: Third').props.onClick();
    const payload = f.payload();
    assert.deepEqual(json(payload.MainId.results || payload.MainId), [1, 3]);
    const writes = [];
    if (f.grid) {
      f.c.loadListItemEntityTypeName = async () => 'SP.Data.SubListListItem';
      f.c.postJsonWithFallback = async (url, body, headers, verbose) => {
        writes.push({ url, body, headers, verbose });
        return { ok: true, clone() { return this; }, json: async () => ({ Id: 8 }) };
      };
      f.c.loadRows = async () => {};
      await f.c.saveEditingRow();
      assert.equal(f.c.state.error, null);
      f.c.state.editingItemId = 8; f.setValues(['1', '3']);
      await f.c.saveEditingRow();
      assert.equal(f.c.state.error, null);
      for (const write of writes) {
        assert.deepEqual(json(write.body.MainId), [1, 3]);
        assert.deepEqual(json(write.verbose.MainId), { __metadata: { type: 'Collection(Edm.Int32)' }, results: [1, 3] });
      }
      f.setValues(f.c.normalizeEditingValue({ results: [1, 3] }, f.metadata));
    } else {
      f.props.context.spHttpClient = {
        get: async () => ({ ok: true, json: async () => ({ d: { ListItemEntityTypeFullName: 'SP.Data.SubListListItem' } }) }),
        post: async (url, config, options) => {
        writes.push({ url, body: JSON.parse(options.body), headers: options.headers });
        return { ok: true, status: 200, json: async () => ({ Id: 8 }) };
      } };
      await f.c.createItem('SubList', payload);
      await f.c.updateItem('SubList', 8, payload);
      for (const write of writes) {
        assert.deepEqual(json(write.body.MainId), { __metadata: { type: 'Collection(Edm.Int32)' }, results: [1, 3] });
      }
      f.c.state.values = f.c.mapItemToValues(f.schema, { MainId: { results: [1, 3] } }, {});
    }
    assert.equal(writes.length, 2);
    assert.match(writes[0].url, /\/items$/);
    assert.match(writes[1].url, /\/items\(8\)$/);
    assert.equal(writes[1].headers['X-HTTP-Method'], 'MERGE');
    assert.deepEqual(f.selectedLabels(), ['First', 'Third']);
  });

  test(project + ' writes added and cleared lookup selections with SE-compatible requests, ordering on or off', async () => {
    for (const enabled of [false, true]) {
      const f = fixture(project);
      f.configure(enabled);
      const writes = [];
      f.props.context.spHttpClient = {
        get: async url => {
          assert.match(url, /\?\$select=ListItemEntityTypeFullName$/);
          return { ok: true, json: async () => ({ d: { ListItemEntityTypeFullName: 'SP.Data.SubListListItem' } }) };
        },
        post: async (url, config, options) => {
          const body = JSON.parse(options.body);
          const compatible = options.headers['OData-Version'] === '3.0'
            && options.headers.Accept === 'application/json;odata=verbose'
            && options.headers['Content-Type'].includes('odata=verbose')
            && body.__metadata && body.__metadata.type === 'SP.Data.SubListListItem'
            && body.MainId && Array.isArray(body.MainId.results);
          writes.push({ url, body, headers: options.headers });
          return { ok: !!compatible, status: compatible ? 200 : 400, statusText: compatible ? 'OK' : 'Bad Request',
            text: async () => 'Invalid item or collection metadata',
            json: async () => ({ d: { Id: 8 } }), clone() { return this; } };
        }
      };
      nodes(f.tree()).find(node => node.type === 'input' && !node.props.checked)
        .props.onChange({ currentTarget: { checked: true } });
      if (enabled) { f.action('Move Up: Second').props.onClick(); }
      const expectedIds = enabled ? [3, 2, 1] : [3, 1, 2];
      if (f.grid) {
        f.c.loadRows = async () => {};
        await f.c.saveEditingRow();
        assert.equal(f.c.state.error, null);
        f.c.state.editingItemId = 8;
        f.setValues([]);
        await f.c.saveEditingRow();
        assert.equal(f.c.state.error, null);
      } else {
        assert.equal(await f.c.createItem('SubList', f.payload()), 8);
        f.setValues([]);
        await f.c.updateItem('SubList', 8, f.payload());
      }
      assert.equal(writes.length, 2, 'Each save must make one write, without replaying failures');
      assert.deepEqual(writes[0].body.MainId.results, expectedIds);
      assert.deepEqual(writes[1].body.MainId.results, []);
      assert.equal(writes[1].headers['X-HTTP-Method'], 'MERGE');
      assert.equal(writes[1].headers['IF-MATCH'], '*');
    }
  });

  test(project + ' Choice ordering is optional and reuses compact actions in both layouts', () => {
    const f = fixture(project, true);
    assert.equal(f.selected(), undefined);
    for (const layout of ['stacked', 'sideBySide']) {
      f.setValues(['Third', 'First']);
      f.field.config.selectionOrderingLayout = layout;
      f.configure(true);
      assert.deepEqual(f.selectedLabels(), ['Third', 'First']);
      assert.equal(f.action('Move Up: Third').props.disabled, true);
      assert.equal(f.action('Move Down: First').props.disabled, true);
      f.action('Move Down: Third').props.onClick();
      assert.deepEqual(json(f.values()), ['First', 'Third']);
      nodes(f.tree()).find(node => node.type === 'input' && !node.props.checked)
        .props.onChange({ currentTarget: { checked: true } });
      assert.deepEqual(json(f.values()), ['First', 'Third', 'Second']);
      f.action('Move Up: Second').props.onClick();
      f.action('Remove: Third').props.onClick();
      assert.deepEqual(json(f.payload().Main), ['First', 'Second']);
      assert.deepEqual(json(f.field.config.choices), ['First', 'Second', 'Third']);
      const sideBySide = nodes(f.tree()).find(node =>
        /lookupSelectionSideBySide|gc-lookup-selection-side-by-side/.test(node.props && node.props.className || ''));
      assert.equal(!!sideBySide, layout === 'sideBySide');
      for (const mode of ['text', 'iconText', 'icon']) {
        f.props.buttonDisplayMode = mode;
        const buttons = nodes(f.tree()).filter(node => node.type === 'button');
        assert.equal(buttons.length, 6);
        for (const button of buttons) {
          assert.equal(button.props.title, button.props['aria-label']);
          assert.ok(nodes(button).some(node => node.type === 'i' && node.props['aria-hidden'] === 'true'));
        }
      }
      const longChoice = 'A Selected Choice With A Long Descriptive Name';
      f.setValues(['First', longChoice]);
      snapshots.push('<section class="layout"><h2>' + project + ' - Choice, ' + layout + '</h2>' + f.markup(f.tree()) + '</section>');
      snapshots.push('<section class="narrow"><h2>' + project + ' - Choice, ' + layout + ', Narrow</h2>' + f.markup(f.tree()) + '</section>');
    }
    f.configure(false);
    assert.equal(f.selected(), undefined);
  });

  test(project + ' Choice ordering preserves missing values, required validation and save/read-only protections', () => {
    const f = fixture(project, true);
    f.configure(true);
    f.setValues(['Third', 'Retired Choice', 'First']);
    f.action('Move Up: Retired Choice').props.onClick();
    assert.deepEqual(json(f.payload().Main), ['Retired Choice', 'Third', 'First']);
    f.action('Remove: Retired Choice').props.onClick();
    assert.deepEqual(json(f.values()), ['Third', 'First']);
    if (f.grid) {
      f.c.state.saving = true;
      assert.ok(nodes(f.tree()).filter(node => node.type === 'button').every(node => node.props.disabled));
      f.c.state.saving = false;
      for (const protection of ['readOnly', 'disabled']) {
        f.field[protection] = true; f.configure(true);
        assert.equal(f.tree(), null);
        delete f.field[protection];
      }
      f.configure(true);
      f.metadata.required = true;
    } else {
      for (const protection of ['readOnly', 'disabled', 'view', 'submitting', 'conditional']) {
        f.field.readOnly = protection === 'readOnly';
        f.field.disabled = protection === 'disabled';
        f.props.mode = protection === 'view' ? 'view' : 'new';
        f.c.state.resolvedItemId = protection === 'view' ? 8 : 0;
        f.c.state.isSubmitting = protection === 'submitting';
        f.schema.conditionalRules = protection === 'conditional'
          ? [{ id: 'disable', sourceField: 'Main', operator: 'contains', value: 'Third', targetField: 'Main', action: 'disable' }] : [];
        assert.ok(nodes(f.tree()).filter(node => node.type === 'button').every(node => node.props.disabled), protection);
      }
      f.c.state.isSubmitting = false;
      f.schema.conditionalRules = [];
      f.field.required = true;
    }
    f.setValues([]);
    assert.ok(f.markup(f.tree()).includes(f.strings.LookupOrderEmpty));
    assert.ok(f.grid ? f.c.validateEditingValues().Main : f.c.validateForm(f.schema).fieldErrors.main);
    assert.deepEqual(json(f.payload().Main), []);
  });

  test(project + ' Choice create/edit requests carry reordered strings and hydrate in returned order', async () => {
    const f = fixture(project, true);
    f.configure(true);
    f.action('Move Up: First').props.onClick();
    let stored;
    const writes = [];
    f.props.context.spHttpClient = {
      get: async () => ({ ok: true, json: async () => ({ d: { ListItemEntityTypeFullName: 'SP.Data.SubListListItem' } }) }),
      post: async (url, config, options) => {
        const body = JSON.parse(options.body);
        assert.equal(options.headers['OData-Version'], '3.0');
        assert.deepEqual(body.Main.__metadata, { type: 'Collection(Edm.String)' });
        stored = body.Main.results;
        writes.push(stored);
        return { ok: true, status: 200, json: async () => ({ d: { Id: 8 } }), clone() { return this; } };
      }
    };
    const hydrate = () => {
      if (f.grid) { f.setValues(f.c.normalizeEditingValue({ results: stored }, f.metadata)); }
      else { f.c.state.values = f.c.mapItemToValues(f.schema, { Main: { results: stored } }, {}); }
    };
    if (f.grid) {
      f.c.loadRows = async () => {};
      await f.c.saveEditingRow();
      assert.equal(f.c.state.error, null);
      f.c.state.editingItemId = 8;
    } else {
      assert.equal(await f.c.createItem('SubList', f.payload()), 8);
    }
    hydrate();
    assert.deepEqual(f.selectedLabels(), ['First', 'Third']);
    f.action('Remove: First').props.onClick();
    if (f.grid) {
      await f.c.saveEditingRow();
      assert.equal(f.c.state.error, null);
    } else {
      await f.c.updateItem('SubList', 8, f.payload());
    }
    hydrate();
    assert.deepEqual(f.selectedLabels(), ['Third']);
    assert.deepEqual(writes, [['First', 'Third'], ['Third']]);
  });
}

test('Grid Control initializes the destination mode and displays disabled new-row defaults without writing them', async () => {
  const f = fixture('GridControl', true);
  f.field.enableInNew = false; f.field.enableInEdit = true;
  f.field.defaultValue = ['Second'];
  f.configure(true);
  f.c.state.editingItemId = 8;
  f.c.beginNewRow();
  assert.equal(f.c.state.editingItemId, 0);
  assert.deepEqual(json(f.values()), ['Second']);
  assert.equal(f.tree(), null);
  const row = () => f.c.renderEditingRow(f.c.state.fields, {}, {}, []);
  assert.match(f.markup(row()), /gc-read-only-value[^>]*>Second</);
  assert.equal(Object.hasOwn(f.payload(), 'Main'), false);
  snapshots.push('<section class="mode-new"><h2>Grid Control - Disabled In New</h2><table><tbody>'
    + f.markup(row()) + '</tbody></table></section>');
  await f.c.beginRowEdit({ ID: 8, Main: { results: ['First'] } });
  assert.equal(f.c.state.editingItemId, 8);
  assert.deepEqual(json(f.values()), ['First'], 'Edit hydration uses Edit settings even when leaving New mode');
  assert.ok(f.tree());
  f.field.enableInNew = true; f.field.enableInEdit = false; f.configure(true);
  f.c.beginNewRow();
  assert.deepEqual(json(f.values()), ['Second'], 'New initialization uses New settings even when leaving Edit mode');
  assert.ok(f.tree());
  await f.c.beginRowEdit({ ID: 8, Main: { results: ['Third'] } });
  assert.equal(f.tree(), null);
  assert.equal(Object.hasOwn(f.payload(), 'Main'), false);
});

test('Dynamic Forms uses effective Edit transitions without bypassing View, linked or conditional locks', () => {
  const f = fixture('DynamicForms', true);
  f.field.enableInNew = false; f.field.enableInEdit = true;
  f.configure(true);
  const inputs = () => nodes(f.tree()).filter(node => node.type === 'input');
  assert.ok(inputs().every(node => node.props.disabled));
  snapshots.push('<section class="mode-new"><h2>Dynamic Forms - Disabled In New</h2>' + f.markup(f.tree()) + '</section>');
  f.c.state.resolvedItemId = 8; f.c.state.isPostCreateEditing = true;
  assert.ok(inputs().every(node => !node.props.disabled), 'A just-created item uses Edit settings');
  f.props.mode = 'view'; f.c.state.isPostCreateEditing = false;
  assert.ok(inputs().every(node => node.props.disabled));
  f.c.state.isViewEditing = true;
  assert.ok(inputs().every(node => !node.props.disabled), 'Edit from View uses Edit settings');
  f.props.linkedFieldTarget = 'Main';
  assert.ok(inputs().every(node => node.props.disabled));
  f.props.linkedFieldTarget = '';
  f.schema.conditionalRules = [{ id: 'lock', sourceField: 'main', targetField: 'main', action: 'disable',
    operator: 'contains', value: 'First', disabled: true }];
  assert.ok(inputs().every(node => node.props.disabled));
});

test('Dynamic Forms ordered Choice selections retain exclusive-value locking', () => {
  const f = fixture('DynamicForms', true);
  f.configure(true);
  f.field.config.exclusiveChoiceValue = 'Second';
  nodes(f.tree()).find(node => node.type === 'input' && !node.props.checked)
    .props.onChange({ currentTarget: { checked: true } });
  assert.deepEqual(json(f.values()), ['Second']);
  assert.equal(nodes(f.tree()).filter(node => node.type === 'input' && node.props.disabled).length, 2);
  f.action('Remove: Second').props.onClick();
  assert.deepEqual(json(f.values()), []);
  assert.equal(nodes(f.tree()).filter(node => node.type === 'input' && node.props.disabled).length, 0);
});

test('Dynamic Forms verbose writes retain multi-choice, people, linked lookup and scalar values', async () => {
  const f = fixture('DynamicForms');
  f.schema.steps[0].fields.push(
    { id: 'choices', fieldName: 'Choices', type: 'multiselect' },
    { id: 'people', fieldName: 'People', type: 'person', config: { allowMultiple: true } },
    { id: 'title', fieldName: 'Title', type: 'text' }
  );
  Object.assign(f.c.state.values, { choices: ['Blue', 'Red'], people: ['7', '2'], title: 'Unchanged' });
  Object.assign(f.props, { useDynamicValueAsFilter: true, linkedFieldTarget: 'Parent', linkedFieldValue: 9 });
  f.c._listFieldInternalNameLookup.parent = 'Parent';
  f.c._listFieldTypeLookup.parent = 'lookupmulti';
  const payload = f.payload();
  f.props.context.spHttpClient = {
    get: async url => {
      assert.ok(url.includes("getByTitle('O''Brien')"));
      return { ok: true, json: async () => ({ ListItemEntityTypeFullName: 'SP.Data.CustomListItem' }) };
    },
    post: async (url, config, options) => {
      const body = JSON.parse(options.body);
      assert.equal(body.__metadata.type, 'SP.Data.CustomListItem');
      assert.deepEqual(body.Choices, { __metadata: { type: 'Collection(Edm.String)' }, results: ['Blue', 'Red'] });
      assert.deepEqual(body.PeopleId.results, [7, 2]);
      assert.deepEqual(body.ParentId.results, [9]);
      assert.equal(body.Title, 'Unchanged');
      return { ok: true, json: async () => ({ d: { Id: 8 } }) };
    }
  };
  assert.equal(await f.c.createItem("O'Brien", payload), 8);
  assert.deepEqual(json(payload.Choices), ['Blue', 'Red'], 'Do not mutate the source payload');
});

test('Dynamic Forms exposes SharePoint submit errors with diagnostics off and never retries a failed write', async () => {
  const f = fixture('DynamicForms');
  f.props.mode = 'edit';
  f.props.enableDynamicDiagnostics = false;
  Object.assign(f.c.state, { resolvedItemId: 8, canEditRecords: true });
  let writes = 0;
  f.props.context.spHttpClient = {
    get: async () => ({ ok: true, json: async () => ({ d: { ListItemEntityTypeFullName: 'SP.Data.SubListListItem' } }) }),
    post: async () => {
      writes++;
      return { ok: false, status: 400, statusText: 'Bad Request',
        text: async () => '{"error":{"message":{"value":"Lookup value does not exist."}}}' };
    }
  };
  await f.c.handleSubmit();
  assert.equal(writes, 1);
  assert.match(f.c.state.submitError, /400/);
  assert.match(f.c.state.submitError, /Lookup value does not exist/);
  assert.equal(f.c.state.submitSuccess, null);
  assert.equal(f.c.state.isSubmitting, false);
  assert.ok(f.errors.some(entry => entry.join(' ').includes('Lookup value does not exist')));
});

test('Dynamic Forms blocks writes when the list item entity type is unavailable', async () => {
  const f = fixture('DynamicForms');
  f.props.context.spHttpClient = {
    get: async () => ({ ok: true, json: async () => ({ d: {} }) }),
    post: async () => { assert.fail('Do not write an item with missing entity metadata'); }
  };
  await assert.rejects(() => f.c.createItem('SubList', f.payload()), /ListItemEntityTypeFullName/);
});

test('Dynamic Forms discovers LookupMulti metadata as a multi-value lookup and renders ordering after adding the field', async () => {
  for (const verbose of [false, true]) {
    const f = fixture('DynamicForms');
    const Designer = f.load(path.join(f.base, 'components', 'FormDesigner.tsx')).FormDesigner;
    const lookupList = '{11111111-2222-3333-4444-555555555555}';
    const fields = [
      { Id: 'main', InternalName: 'Main', Title: 'Main', TypeAsString: 'LookupMulti',
        LookupList: lookupList, LookupField: 'Title', AllowMultipleValues: verbose ? undefined : true },
      { Id: 'single', InternalName: 'Single', Title: 'Single', TypeAsString: 'Lookup',
        LookupList: lookupList, LookupField: 'Title', AllowMultipleValues: false },
      { Id: 'title', InternalName: 'Title', Title: 'Title', TypeAsString: 'Text' }
    ];
    const props = Object.assign({}, f.props, {
      schema: Object.assign({}, f.schema, { steps: [{ id: 'step', title: 'Main', fields: [] }] }),
      onChange: value => { props.schema = value; }
    });
    const requests = [];
    props.context.spHttpClient = { get: async url => {
      requests.push(url);
      const body = url.includes('/fields?') ? (verbose ? { d: { results: fields } } : { value: fields })
        : (verbose ? { d: { BaseType: 0 } } : { BaseType: 0 });
      return { ok: true, status: 200, json: async () => body };
    } };
    const d = f.synchronous(new Designer(props));
    await d.loadFields();
    assert.equal(d.state.fieldsError, null);
    assert.ok(requests.some(url => url.includes('TypeAsString')));
    const discovered = d.state.spFields.find(field => field.internalName === 'Main');
    d.addFieldFromSPField(discovered);
    let added = props.schema.steps[0].fields[0];
    assert.equal(added.type, 'lookup', 'SharePoint LookupMulti must not fall through to Text');
    assert.equal(added.config.allowMultiple, true, 'LookupMulti itself establishes multiplicity');
    assert.equal(added.config.lookupList, lookupList);
    assert.equal(added.config.lookupField, 'Title');
    const label = nodes(d.renderFieldEditor(added)).find(node => node.type === 'label'
      && [].concat(node.props.children).some(child => typeof child === 'string' && child.includes('Enable Selection Ordering')));
    const toggle = nodes(label).find(node => node.type === 'input');
    assert.equal(toggle.props.checked, false);
    toggle.props.onChange({ currentTarget: { checked: true } });
    added = props.schema.steps[0].fields[0];
    f.c.state.schema = json(props.schema);
    f.c.state.values = { [added.id]: ['3', '1'] };
    f.c.state.lookupOptions = { [added.id]: [{ Id: 1, Title: 'First' }, { Id: 3, Title: 'Third' }] };
    const rendered = f.c.renderField(added);
    assert.equal(nodes(rendered).filter(node => node.type === 'input' && node.props.type === 'text').length, 0);
    assert.equal(nodes(rendered).filter(node => node.type === 'input' && node.props.type === 'checkbox').length, 2);
    assert.ok(nodes(rendered).some(node => node.type === 'ol'));
    assert.deepEqual(json(f.c.buildSubmitPayload(f.c.state.schema).MainId.results), [3, 1]);
    d.addFieldFromSPField(d.state.spFields.find(field => field.internalName === 'Single'));
    d.addFieldFromSPField(d.state.spFields.find(field => field.internalName === 'Title'));
    assert.equal(props.schema.steps[0].fields[1].type, 'lookup');
    assert.notEqual(props.schema.steps[0].fields[1].config.allowMultiple, true);
    assert.equal(props.schema.steps[0].fields[2].type, 'text');
  }
});

test('Dynamic Forms ordered selections retain exclusive-value locking and clearing behavior', () => {
  const f = fixture('DynamicForms');
  f.configure(true);
  f.field.config.exclusiveChoiceValue = '2';
  const exclusive = nodes(f.tree()).find(node => node.type === 'input' && !node.props.checked);
  exclusive.props.onChange({ currentTarget: { checked: true } });
  assert.deepEqual(json(f.values()), ['2']);
  assert.equal(nodes(f.tree()).filter(node => node.type === 'input' && node.props.disabled).length, 2);
  f.action('Remove: Second').props.onClick();
  assert.deepEqual(json(f.values()), []);
  assert.equal(nodes(f.tree()).filter(node => node.type === 'input' && node.props.disabled).length, 0);
});

test.after(() => {
  if (!process.env.LOOKUP_ORDER_HTML) { return; }
  const dynamicCss = fs.readFileSync(path.join(__dirname, '..', 'DynamicForms', 'lib', 'webparts',
    'sharePointDynamicForm', 'components', 'SharePointDynamicForm.module.css'), 'utf8');
  const gridCss = fs.readFileSync(path.join(__dirname, '..', 'GridControl', 'src', 'webparts',
    'gridControl', 'components', 'GridControl.css'), 'utf8');
  const gridDesignerCss = fs.readFileSync(path.join(__dirname, '..', 'GridControl', 'src', 'webparts',
    'gridControl', 'components', 'GridDesigner.css'), 'utf8');
  const fabricCss = fs.readFileSync(path.join(__dirname, '..', 'DynamicForms', 'node_modules',
    'office-ui-fabric-react', 'dist', 'css', 'fabric.css'), 'utf8');
  const iconCss = fabricCss.match(/@font-face\s*\{[^}]*'FabricMDL2Icons'[^}]*\}|\.ms-Icon(?:--(?:ChevronUp|ChevronDown|Cancel)::before)?\s*\{[^}]*\}/g).join('\n');
  fs.writeFileSync(process.env.LOOKUP_ORDER_HTML, '<!doctype html><html><head><meta charset="utf-8"><style>' +
    iconCss + dynamicCss + gridCss + gridDesignerCss + 'body{font:16px Segoe UI;padding:24px;display:flex;flex-wrap:wrap;align-items:flex-start;gap:24px}' +
    'section{max-width:760px;flex-shrink:0}section.layout{width:360px}' +
    'section.narrow{width:240px;border:1px solid #ccc;padding:8px}h2{font-size:18px}' +
    '</style></head><body>' + snapshots.join('') + '</body></html>');
});

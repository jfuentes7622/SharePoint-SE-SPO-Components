'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const generated = require('../scripts/generated-values');

function fixture(project) {
  const root = path.join(__dirname, '..', project);
  const ts = require(path.join(root, 'node_modules', 'typescript'));
  const React = require(path.join(root, 'node_modules', 'react'));
  const server = require(path.join(root, 'node_modules', 'react-dom', 'server'));
  const document = require(path.join(root, 'node_modules', 'jsdom')).jsdom('<html><body></body></html>');
  const window = document.defaultView;
  const folder = project === 'GridControl' ? 'gridControl' : 'sharePointDynamicForm';
  const base = path.join(root, 'src', 'webparts', folder);
  let strings;
  vm.runInNewContext(fs.readFileSync(path.join(base, 'loc', 'en-us.js'), 'utf8'), {
    define: (deps, factory) => { strings = factory(); }
  });
  const errors = [];
  function load(file) {
    const exports = {};
    const compiled = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
    }).outputText;
    vm.runInNewContext(compiled, {
      exports, window, document, DOMParser: window.DOMParser,
      console: { log() {}, warn() {}, error(...args) { errors.push(args); } },
      require(name) {
        if (name === 'react') { return React; }
        if (name.endsWith('/generated-values')) { return generated; }
        if (name.endsWith('/control-operation-events')) { return { publishOperation: async () => ({ errors: [] }) }; }
        if (name === 'GridControlWebPartStrings' || name === 'SharePointDynamicFormWebPartStrings') { return strings; }
        if (name === '@microsoft/sp-http') { return { SPHttpClient: { configurations: { v1: {} } } }; }
        if (name === '@microsoft/sp-page-context') { return { SPPermission: {} }; }
        if (name === 'office-ui-fabric-react') {
          return { MessageBar: props => React.createElement('div', { role: 'alert' }, props.children), MessageBarType: { error: 1 } };
        }
        if (name.endsWith('/core/types')) { return load(path.join(root, 'src', 'formEngine', 'core', 'types.ts')); }
        if (/\.scss$/.test(name)) { return { default: {} }; }
        if (/\.css$/.test(name)) { return {}; }
        if (name === './LibraryBrowser') { return require('./loadLibraryBrowser')(root, window); }
        if (name === './GridValidation') { return load(path.join(base, 'components', 'GridValidation.ts')); }
        if (['./FormDesigner', './RichTextEditor', './GridControlHost', './DateTime24HourInput', './ReadOnlyRichText', './GridRichTextEditor'].includes(name)) { return {}; }
        throw new Error('Unexpected import: ' + name);
      }
    }, { filename: file });
    return exports;
  }
  const name = project === 'GridControl' ? 'GridControl' : 'SharePointDynamicForm';
  const Runtime = load(path.join(base, 'components', name + '.tsx'))[project === 'GridControl' ? name : name + 'Container'];
  const Designer = load(path.join(base, 'components', project === 'GridControl' ? 'GridDesigner.tsx' : 'FormDesigner.tsx'))[project === 'GridControl' ? 'GridDesigner' : 'FormDesigner'];
  const columns = ['Title', 'FirstName', 'LastName', 'PositionTitle'].map(internalName => ({
    internalName, title: internalName, typeAsString: internalName === 'PositionTitle' ? 'Choice' : 'Text',
    required: internalName === 'Title', readOnly: false, hidden: false, description: '', choices: [], maxLength: 255, defaultValue: ''
  }));
  const fields = columns.map(column => ({
    id: 'field_' + column.internalName, fieldName: column.internalName, label: column.title,
    type: column.typeAsString === 'Choice' ? 'dropdown' : 'text', visible: column.internalName === 'FirstName',
    required: column.required, readOnly: column.internalName === 'Title',
    defaultValue: ({ FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' })[column.internalName] || '',
    generatedValue: column.internalName === 'Title' ? { formula: "JoinNonEmpty(' ', [FirstName], [LastName], [PositionTitle])" } : undefined
  }));
  const schema = { id: 'employees', listName: 'Employees', steps: [{ id: 'main', fields }],
    advancedValidation: { enabled: true, rules: [{ expression: "Field('Title') != ''", message: 'Generated Title is required', targetField: 'Title' }] } };
  const props = {
    context: { instanceId: 'fixture', pageContext: { web: { absoluteUrl: 'https://example.test/sites/team' } } },
    listName: 'Employees', mode: 'new', gridSchemaJson: JSON.stringify(schema), formSchemaJson: JSON.stringify(schema),
    views: [], viewColumns: [], enableDiagnostics: false, onSelectionChange() {}, onFilteredCountChange() {}
  };
  const control = new Runtime(props);
  function synchronous(component) {
    component.setState = function(update, callback) {
      this.state = Object.assign({}, this.state, typeof update === 'function' ? update(this.state, this.props) : update);
      if (callback) { callback(); }
    };
    return component;
  }
  synchronous(control);
  if (project === 'GridControl') {
    Object.assign(control.state, { accessLoading: false, hasReadAccess: true, hasEditAccess: true,
      fieldMetadataByName: Object.fromEntries(columns.map(column => [column.internalName.toLowerCase(), column])),
      fields: columns.map(column => ({ Name: column.internalName, DisplayName: column.title })) });
  } else {
    control.state.schema = schema;
    control.state.loading = false;
    control.state.values = Object.fromEntries(fields.map(field => [field.id, field.defaultValue]));
    control._generatedColumns = columns.map(column => ({ fieldName: column.internalName, type: column.typeAsString,
      required: column.required, maxLength: column.maxLength, readOnly: false, defaultValue: column.defaultValue }));
  }
  return { control, Designer, synchronous, columns, fields, schema, props, errors,
    markup: element => server.renderToStaticMarkup(element), React, document };
}
const json = value => JSON.parse(JSON.stringify(value));
const response = value => ({ ok: true, status: 200, json: async () => value, clone() { return response(value); } });
function elements(node) {
  if (!node || typeof node !== 'object') { return []; }
  if (Array.isArray(node)) { return node.flatMap(elements); }
  return [node].concat(elements(node.props && node.props.children));
}

test('Grid generates hidden/read-only Title before required and advanced validation and persists hidden sources', async () => {
  const f = fixture('GridControl');
  const c = f.control;
  c.beginNewRow();
  assert.equal(c.getEffectiveEditingValues().Title, 'Jose Fuentes Senior CSA');
  assert.deepEqual(json(c.validateEditingValues()), {});
  assert.deepEqual(json(c.buildEditingPayload()), { FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA', Title: 'Jose Fuentes Senior CSA' });
  c.updateEditingValue('FirstName', 'Ana');
  assert.equal(c.buildEditingPayload().Title, 'Ana Fuentes Senior CSA');
  const markup = f.markup(c.renderEditingControl({ Name: 'Title' }));
  assert.match(markup, /readonly=""/);
  assert.match(markup, /Ana Fuentes Senior CSA/);
  const writes = [];
  c.loadListItemEntityTypeName = async () => 'SP.Data.EmployeesListItem';
  c.postJsonWithFallback = async (url, payload) => { writes.push({ url, payload }); return response({ Id: 41 }); };
  c.loadRows = async () => {};
  await c.saveEditingRow();
  assert.equal(writes.length, 1, 'One record create, no follow-up formula update');
  assert.equal(writes[0].payload.Title, 'Ana Fuentes Senior CSA');
  assert.equal(c.state.error, null);
});

test('Grid edit hydrates raw hidden dependencies and refuses inaccessible or unavailable source data', async () => {
  const f = fixture('GridControl'), c = f.control;
  const requests = [];
  c.props.context.spHttpClient = { get: async url => { requests.push(url); return response({ FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' }); } };
  await c.beginRowEdit({ ID: '12', FirstName: '&lt;formatted&gt;' });
  assert.match(requests[0], /items\(12\)\?\$select=FirstName,LastName,PositionTitle/);
  assert.equal(c.getEffectiveEditingValues().Title, 'Jose Fuentes Senior CSA');
  assert.deepEqual(json(c.buildEditingPayload()), { FirstName: 'Jose', Title: 'Jose Fuentes Senior CSA' });
  c.state.editingValues.PositionTitle = undefined;
  assert.match(c.validateEditingValues().__form, /not loaded/);
  c.cancelRowEdit();
  c.props.context.spHttpClient.get = async () => ({ ok: false, status: 403, statusText: 'Denied' });
  await c.beginRowEdit({ ID: 12 });
  assert.equal(c.state.editingItemId, -1);
  assert.match(c.state.error, /403/);
});

test('Grid cancellation invalidates in-flight source hydration and bad formulas never write', async () => {
  const f = fixture('GridControl'), c = f.control;
  let release;
  c.props.context.spHttpClient = { get: () => new Promise(resolve => { release = resolve; }) };
  const pending = c.beginRowEdit({ ID: 12 });
  c.cancelRowEdit();
  release(response({ FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' }));
  await pending;
  assert.equal(c.state.editingItemId, -1);
  c.props.gridSchemaJson = JSON.stringify({ steps: [{ fields: [{ fieldName: 'Title', generatedValue: { formula: '[Missing]' } }] }] });
  let writes = 0;
  c.postJsonWithFallback = async () => { writes++; };
  await c.saveEditingRow();
  assert.equal(writes, 0);
  assert.match(c.state.editingErrors.__form, /Unknown source/);
});

test('Dynamic Forms generates hidden/disabled required Title and exposes a copyable read-only preview', async () => {
  const f = fixture('DynamicForms'), c = f.control;
  f.fields[0].disabled = true;
  assert.deepEqual(json(c.validateForm(f.schema)), { fieldErrors: {}, formErrors: [] });
  assert.equal(c.buildSubmitPayload(f.schema).Title, 'Jose Fuentes Senior CSA');
  c.setFieldValue('field_FirstName', 'Ana');
  f.fields[0].visible = true;
  assert.match(f.markup(c.renderField(f.fields[0])), /Ana Fuentes Senior CSA/);
  assert.match(f.markup(c.renderField(f.fields[0])), /readonly=""/);
  f.fields[0].visible = false;
  const writes = [];
  c.createItem = async (list, payload) => { writes.push({ list, payload }); return 42; };
  c.uploadAttachments = async () => {};
  c.deleteMarkedAttachments = async () => {};
  c.loadItem = async () => Object.assign({ Id: 42 }, writes[0].payload);
  c.notifyListControlRefresh = () => {};
  await c.handleSubmit();
  assert.equal(writes.length, 1);
  assert.equal(writes[0].payload.Title, 'Ana Fuentes Senior CSA');
  assert.equal(c.state.submitError, null);
});

test('Dynamic Forms edit reads unplaced sources from loaded item and leaves view-mode stored values unchanged', () => {
  const f = fixture('DynamicForms'), c = f.control;
  c.props.mode = 'edit';
  c.state.resolvedItemId = 12;
  c.state.loadedItem = { FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA', Title: 'Original' };
  f.schema.steps[0].fields = f.fields.slice(0, 2);
  assert.equal(c.buildSubmitPayload(f.schema).Title, 'Jose Fuentes Senior CSA');
  c.props.mode = 'view';
  c.state.values.field_Title = 'Original';
  f.fields[0].visible = true;
  assert.match(f.markup(c.renderField(f.fields[0])), /Original/);
  assert.doesNotMatch(f.markup(c.renderField(f.fields[0])), /Jose Fuentes Senior CSA/);
  delete c.state.loadedItem.PositionTitle;
  assert.match(c.validateForm(f.schema).formErrors[0], /not loaded/);
  f.schema.steps[0].fields = f.fields;
  assert.match(c.validateForm(f.schema).formErrors[0], /not loaded/, 'A placed field blank/default must not mask a missing REST property');
  c.state.loadedItem = null;
  assert.match(c.validateForm(f.schema).formErrors[0], /not loaded/, 'Edit must not fall back to new-item defaults');
});

test('Both save pipelines fail closed for empty required text, length overflow, missing metadata and unsupported types', async () => {
  for (const project of ['GridControl', 'DynamicForms']) {
    const f = fixture(project), c = f.control;
    if (project === 'GridControl') { c.beginNewRow(); c.state.editingValues.FirstName = 'x'.repeat(256); }
    else { c.state.values.field_FirstName = 'x'.repeat(256); }
    let writes = 0;
    c.postJsonWithFallback = c.createItem = c.updateItem = async () => { writes++; };
    if (project === 'GridControl') { await c.saveEditingRow(); assert.match(c.state.editingErrors.__form, /maximum length/); }
    else { await c.handleSubmit(); assert.match(c.state.submitError, /maximum length/); }
    assert.equal(writes, 0);
    if (project === 'GridControl') {
      c.state.editingValues = { FirstName: '', LastName: '', PositionTitle: '' };
      assert.match(c.validateEditingValues().__form, /required/);
      c.state.fieldMetadataByName = {};
      assert.match(c.validateEditingValues().__form, /Destination/);
    } else {
      c.state.values = { field_FirstName: '', field_LastName: '', field_PositionTitle: '' };
      assert.match(c.validateForm(f.schema).formErrors[0], /required/);
      c._generatedColumns = [];
      assert.match(c.validateForm(f.schema).formErrors[0], /Destination/);
    }
  }
});

test('Both designers insert friendly-name fields, preserve formula JSON, preview samples and reject broken configuration', () => {
  for (const project of ['GridControl', 'DynamicForms']) {
    const f = fixture(project);
    let saved;
    const props = Object.assign({}, f.props, { schema: f.schema, schemaJson: JSON.stringify(f.schema), onSave: value => { saved = JSON.parse(value); } });
    props.onChange = value => { props.schema = value; };
    const d = f.synchronous(new f.Designer(props));
    if (project === 'GridControl') {
      d.state.sharePointFields = f.columns.map(column => ({ internalName: column.internalName, title: column.title, type: column.typeAsString,
        readOnly: false, required: column.required, maxLength: 255, choices: [] }));
      d.state.selectedFieldId = 'field_Title';
    } else {
      d.state.spFields = f.columns.map(column => ({ internalName: column.internalName, title: column.title,
        sharePointType: column.typeAsString, type: column.typeAsString, readOnly: false, required: column.required, maxLength: 255 }));
      d.state.selectedFieldId = 'field_Title';
    }
    d.state.generatedPreviewValues = { FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' };
    const field = project === 'GridControl' ? d.state.fields[0] : props.schema.steps[0].fields[0];
    const markup = f.markup(d.renderGeneratedValue(field));
    assert.match(markup, /Jose Fuentes Senior CSA/);
    assert.match(markup, /Insert Field/);
    assert.match(markup, /LastName \(LastName\)/);
    const tree = d.renderGeneratedValue(field);
    const input = elements(tree).find(element => element.type === 'textarea');
    input.props.onChange({ currentTarget: { value: '[FirstName]' } });
    const updated = project === 'GridControl' ? d.state.fields[0] : props.schema.steps[0].fields[0];
    assert.equal(updated.generatedValue.formula, '[FirstName]');
    const select = elements(d.renderGeneratedValue(updated)).find(element => element.type === 'select');
    select.props.onChange({ currentTarget: { value: 'LastName' } });
    const final = project === 'GridControl' ? d.state.fields[0] : props.schema.steps[0].fields[0];
    assert.equal(final.generatedValue.formula, '[FirstName] + [LastName]');
    assert.equal(JSON.parse(JSON.stringify(final)).generatedValue.formula, '[FirstName] + [LastName]');
    if (project === 'GridControl') {
      d.save();
      assert.equal(saved.steps[0].fields[0].generatedValue.formula, '[FirstName] + [LastName]');
      d.state.fields[0].generatedValue.formula = '[Missing]';
      saved = undefined;
      d.save();
      assert.equal(saved, undefined);
      assert.match(d.state.validationDesignerMessage, /Unknown source/);
    } else {
      cAssertDesignerRejects(f.control, props.schema);
    }
  }
});
test('Both edit save paths persist generated text in the ordinary update and preserve non-generated configuration', async () => {
  for (const project of ['GridControl', 'DynamicForms']) {
    const f = fixture(project), c = f.control, writes = [];
    if (project === 'GridControl') {
      c.props.context.spHttpClient = { get: async () => response({ FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' }) };
      await c.beginRowEdit({ ID: 12, FirstName: 'Jose' });
      c.updateEditingValue('FirstName', 'Ana');
      c.loadListItemEntityTypeName = async () => 'SP.Data.EmployeesListItem';
      c.postJsonWithFallback = async (url, payload) => { writes.push({ url, payload }); return response({}); };
      c.loadRows = async () => {};
      await c.saveEditingRow();
      assert.equal(c.state.error, null);
      assert.equal(writes.length, 1);
      assert.match(writes[0].url, /items\(12\)$/);
      assert.equal(writes[0].payload.Title, 'Ana Fuentes Senior CSA');
      f.fields.forEach(field => { delete field.generatedValue; });
      c.props.gridSchemaJson = JSON.stringify(f.schema);
      c.beginNewRow();
      assert.deepEqual(json(c.buildEditingPayload()), { FirstName: 'Jose' });
    } else {
      c.props.mode = 'edit';
      c.state.resolvedItemId = 12;
      c.state.loadedItem = { FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' };
      c.setFieldValue('field_FirstName', 'Ana');
      c.updateItem = async (list, id, payload) => { writes.push({ list, id, payload }); };
      c.uploadAttachments = c.deleteMarkedAttachments = async () => {};
      c.loadItem = async () => Object.assign({ Id: 12 }, writes[0].payload);
      c.notifyListControlRefresh = () => {};
      await c.handleSubmit();
      assert.equal(c.state.submitError, null);
      assert.equal(writes.length, 1);
      assert.equal(writes[0].id, 12);
      assert.equal(writes[0].payload.Title, 'Ana Fuentes Senior CSA');
      delete f.fields[0].generatedValue;
      c.state.values.field_Title = 'Manual Title';
      assert.equal(c.buildSubmitPayload(f.schema).Title, 'Manual Title');
    }
  }
});

test('Both metadata adapters enforce actual SharePoint writability and maximum length', async () => {
  for (const project of ['GridControl', 'DynamicForms']) {
    const f = fixture(project), c = f.control;
    const fields = f.columns.map(column => ({ InternalName: column.internalName, Title: column.title, TypeAsString: column.typeAsString,
      Required: column.required, ReadOnlyField: false, Hidden: false, MaxLength: 10, DefaultValue: 'Static Default' }));
    c.props.context.spHttpClient = { get: async url => response(url.includes('/fields?') ? { value: fields } : { BaseType: 0 }) };
    if (project === 'GridControl') {
      c.state.fieldMetadataByName = await c.loadGridFieldMetadata();
      c.beginNewRow();
      assert.match(c.validateEditingValues().__form, /maximum length of 10/);
      c.state.fieldMetadataByName.title.readOnly = true;
      assert.throws(() => c.buildEditingPayload(), /writable/);
    } else {
      await c.loadFieldDescriptions(f.schema);
      assert.match(c.validateForm(f.schema).formErrors[0], /maximum length of 10/);
      c._generatedColumns[0].readOnly = true;
      assert.throws(() => c.buildSubmitPayload(f.schema), /writable/);
    }
  }
});

test('Dynamic Forms unplaced new sources use static defaults and explicit controls override dynamic defaults', () => {
  const f = fixture('DynamicForms'), c = f.control;
  f.schema.steps[0].fields = f.fields.slice(0, 2);
  c._generatedColumns.find(column => column.fieldName === 'LastName').defaultValue = 'Fuentes';
  c._generatedColumns.find(column => column.fieldName === 'PositionTitle').defaultValue = 'Senior CSA';
  assert.equal(c.buildSubmitPayload(f.schema).Title, 'Jose Fuentes Senior CSA');
  c._generatedColumns.find(column => column.fieldName === 'LastName').defaultValue = '[Unresolved]';
  assert.match(c.validateForm(f.schema).formErrors[0], /dynamic default/);
  f.schema.steps[0].fields.push(f.fields[2]);
  assert.equal(c.buildSubmitPayload(f.schema).Title, 'Jose Fuentes Senior CSA');
});

test('Grid surfaces hidden generated column validation errors in the row summary', () => {
  const f = fixture('GridControl'), c = f.control;
  f.fields[0].validation = [{ type: 'pattern', value: '^Other$', message: 'Use the required title format.' }];
  c.props.gridSchemaJson = JSON.stringify(f.schema);
  c.beginNewRow();
  assert.match(c.validateEditingValues().__form, /Use the required title format/);
});
function cAssertDesignerRejects(control, schema) {
  let saved = false;
  control.state.schema = schema;
  control.props.onSaveSchema = () => { saved = true; };
  control.props.onToggleDesignerMode = () => {};
  schema.steps[0].fields[0].generatedValue.formula = '[Missing]';
  control.handleDesignerSave();
  assert.equal(saved, false);
  assert.match(control.state.submitError, /Unknown source/);
}

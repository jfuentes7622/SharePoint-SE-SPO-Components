'use strict';

const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

let passed = 0;
let failed = 0;
const actionSnapshots = [];

function serializeXml(node) {
  function escape(value) {
    return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  }
  if (node.nodeType === 9) { return serializeXml(node.documentElement); }
  if (node.nodeType === 3) { return escape(node.nodeValue); }
  const attributes = Array.from(node.attributes).map(function(attribute) {
    return ' ' + attribute.name + '="' + escape(attribute.value) + '"';
  }).join('');
  return '<' + node.nodeName + attributes + '>' + Array.from(node.childNodes).map(serializeXml).join('')
    + '</' + node.nodeName + '>';
}

async function runProject(project) {
  const root = path.join(__dirname, '..', project);
  const componentName = project === 'ListControl' ? 'listControl' : 'gridControl';
  const ts = require(path.join(root, 'node_modules', 'typescript'));
  const React = require(path.join(root, 'node_modules', 'react'));
  const ReactDomServer = require(path.join(root, 'node_modules', 'react-dom', 'server'));
  const jsdom = require(path.join(root, 'node_modules', 'jsdom'));
  const document = jsdom.jsdom('<!doctype html><html><body></body></html>');
  const window = document.defaultView;
  const base = path.join(root, 'src', 'webparts', componentName);
  let renderedElement;
  let strings;
  vm.runInNewContext(fs.readFileSync(path.join(base, 'loc', 'en-us.js'), 'utf8'), {
    define: (dependencies, factory) => { strings = factory(); }
  });

  function load(file) {
    const source = fs.readFileSync(file, 'utf8');
    const output = ts.transpileModule(source, {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
    }).outputText;
    const exports = {};
    const imports = {
      react: React, 'react-dom': { render(element) { renderedElement = element; } },
      '@microsoft/sp-http': { SPHttpClient: { configurations: { v1: {} } } },
      '@microsoft/sp-webpart-base': { BaseClientSideWebPart: function() {} },
      '@microsoft/sp-core-library': { DisplayMode: { Edit: 2 } },
      '@microsoft/sp-component-base/lib/DynamicProperty': {},
      '@microsoft/sp-webpart-base/lib/propertyPane/propertyPaneFields/propertyPaneCustomField/PropertyPaneCustomField': {
        PropertyPaneCustomField: properties => ({ properties })
      },
      '@microsoft/sp-webpart-base/lib/propertyPane/propertyPaneFields/propertyPaneCollectionData/PropertyPaneCollectionData': {},
      '@pnp/spfx-property-controls/lib/PropertyFieldColorPicker': {
        PropertyFieldColorPicker: (targetProperty, properties) => ({ targetProperty, properties }),
        PropertyFieldColorPickerStyle: { Inline: 0 }
      },
      '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData': {},
      './components/ListControl': {}, './components/GridControl': { GridControl: function GridControlStub() {} },
      './components/ListDesigner': {}, './components/GridDesigner': {},
      './components/PageNavigation': { getPageNavigationTargets: function() { return []; } },
      './DateTime24HourInput': {}, './GridValidation': {}, './GridRichTextEditor': {},
      './ListControl.css': {}, './GridControl.css': {},
      './ListDesigner.css': {}, './GridDesigner.css': {},
      '../shared/deterministicFullWidth': { updateResponsiveOptionalFullWidth() {} },
      '../shared/overrideCss': { applyOverrideCss() {}, PropertyPaneOverrideCss: () => ({}) },
      '../shared/instanceNames': require('./loadInstanceNames')(root),
      '../../../config/package-solution.json': require(path.join(root, 'config', 'package-solution.json'))
    };
    ['PropertyPaneButton', 'PropertyPaneCheckbox', 'PropertyPaneDropdown', 'PropertyPaneLabel',
      'PropertyPaneTextField', 'PropertyPaneSlider'].forEach(name => {
      imports['@microsoft/sp-webpart-base'][name] = (targetProperty, properties) => ({ targetProperty, properties });
    });
    imports['@microsoft/sp-webpart-base'].PropertyPaneButtonType = { Normal: 0, Primary: 1 };
    imports[project + 'WebPartStrings'] = strings;
    vm.runInNewContext(output, {
      exports: exports, document: document, window: window,
      DOMParser: window.DOMParser,
      XMLSerializer: function() {
        this.serializeToString = serializeXml;
      },
      console: console, setTimeout: setTimeout, clearTimeout: clearTimeout,
      require: function(name) {
        if (name.endsWith('/control-operation-events')) { return require('../scripts/control-operation-events'); }
        if (name.endsWith('/generated-values')) { return require('../scripts/generated-values'); }
        if (name === './LibraryBrowser') { return require('./loadLibraryBrowser')(root, window); }
        assert.ok(Object.prototype.hasOwnProperty.call(imports, name), 'Unexpected import: ' + name);
        return imports[name];
      }
    }, { filename: file });
    return exports;
  }

  const Control = load(path.join(base, 'components', project + '.tsx'))[project];
  const Designer = load(path.join(base, 'components', project === 'ListControl' ? 'ListDesigner.tsx' : 'GridDesigner.tsx'))[
    project === 'ListControl' ? 'ListDesigner' : 'GridDesigner'];
  const WebPart = load(path.join(base, project + 'WebPart.ts')).default;

  function schema(multi) {
    return { steps: [{ fields: [
      { id: 'title', fieldName: 'Title', type: 'text', label: 'Title' },
      { id: 'status', fieldName: 'Status', type: multi ? 'multiselect' : 'dropdown', config: { choices: ['Old choice'] } },
      { id: 'new', fieldName: 'NewColumn', type: 'text', label: 'New column', gridWidth: '160px' }
    ] }] };
  }

  function fixture(options) {
    options = options || {};
    const requests = [];
    const server = { choices: ['Current choice', 'New choice'], metadataFailure: false };
    function metadata() {
      return [
        { InternalName: 'Title', Title: 'Title', TypeAsString: 'Text' },
        { InternalName: 'Status', Title: 'Status', TypeAsString: options.multi ? 'MultiChoice' : 'Choice', Choices: server.choices },
        { InternalName: 'NewColumn', Title: 'New column', TypeAsString: 'Text' }
      ].concat(options.created ? [
        { InternalName: 'Created', Title: 'Created', TypeAsString: 'DateTime', DisplayFormat: 1 }
      ] : []);
    }
    function response(data, status) {
      return Promise.resolve({
        ok: !status || status === 200, status: status || 200, statusText: status ? 'Forbidden' : 'OK',
        json: function() { return Promise.resolve(data); }, text: function() { return Promise.resolve(JSON.stringify(data)); }
      });
    }
    const context = {
      pageContext: { web: { absoluteUrl: 'https://example.test/site' } },
      spHttpClient: {
        get: function(url, configuration, requestOptions) {
          requests.push({ method: 'GET', url: url, options: requestOptions });
          if (url.endsWith('?$select=BaseType')) { return response({ BaseType: 0 }); }
          if (url.indexOf('/ViewFields') >= 0) { return response({ value: ['Title', 'Status'] }); }
          if (url.indexOf('/views/') >= 0) {
            return response({ ViewQuery: '<Where><Eq><FieldRef Name="Status"/><Value Type="Choice">Current choice</Value></Eq></Where><OrderBy><FieldRef Name="Title" Ascending="FALSE"/></OrderBy>'
              + (options.grouped ? '<GroupBy Collapse="TRUE"><FieldRef Name="Status"/><FieldRef Name="NewColumn"/></GroupBy><Aggregations Value="On"><FieldRef Name="ID" Type="COUNT"/></Aggregations>' : ''),
              Scope: 1, RowLimit: 50 });
          }
          if (url.indexOf('/fields?') >= 0) {
            if (server.metadataFailure) { return response({}, 403); }
            return response(options.verbose ? { d: { results: metadata().map(function(field) {
              return Object.assign({}, field, field.Choices ? { Choices: { results: field.Choices } } : {});
            }) } } : { value: metadata() });
          }
          if (url.indexOf('/items?') >= 0) {
            const itemId = decodeURIComponent(url).indexOf('ID eq 2') >= 0 ? 2 : 1;
            return response({ value: [{ ID: itemId, Title: 'Row', Status: 'Current choice', NewColumn: 'New value',
              Created: new Date(Date.now() - (itemId === 1 ? 48 : 1) * 3600000).toISOString() }] });
          }
          throw new Error('Unexpected GET ' + url);
        },
        post: function(url, configuration, requestOptions) {
          requests.push({ method: 'POST', url: url, options: requestOptions });
          assert.ok(url.indexOf('/RenderListDataAsStream') >= 0, 'Unexpected POST ' + url);
          const body = JSON.parse(requestOptions.body);
          const xml = new window.DOMParser().parseFromString(body.parameters.ViewXml, 'text/xml');
          if (options.grouped && xml.getElementsByTagName('GroupBy').length) {
            return response({ Row: [{ Status: 'Current choice', 'Status.group.count': '2' }],
              ListSchema: { Field: [{ Name: 'Title' }, { Name: 'Status' }] } });
          }
          let names = Array.from(xml.getElementsByTagName('FieldRef')).filter(function(ref) {
            return ref.parentNode.nodeName === 'ViewFields';
          }).map(function(ref) { return ref.getAttribute('Name'); });
          if (!names.length) { names = ['Title', 'Status']; }
          const row = { ID: body.parameters.Paging ? 2 : 1 };
          const values = { Title: 'Row', Status: 'Current choice', NewColumn: 'New value',
            Created: new Date(Date.now() - (row.ID === 1 ? 48 : 1) * 3600000).toISOString() };
          names.forEach(function(name) { row[name] = values[name]; });
          return response({
            ListSchema: { Field: names.map(function(name) { return { Name: name, DisplayName: name }; }) },
            Row: [row], NextHref: options.paging && !body.parameters.Paging ? '?Paged=TRUE&p_ID=1' : ''
          });
        }
      }
    };
    const props = {
      context: context, listName: 'Items', defaultViewId: options.noView ? '' : 'view-id', views: [],
      viewColumns: [
        { fieldName: 'Title', displayName: 'Title' }, { fieldName: 'Status', displayName: 'Status' },
        { fieldName: 'NewColumn', displayName: 'New column', width: '160px' }
      ],
      gridSchemaJson: JSON.stringify(schema(options.multi)), isEditMode: false, enableDiagnostics: false,
      fetchBatchSize: 500, pageSize: 50, onFilteredCountChange: function() {}, onSelectionChange: function() {}
    };
    const control = new Control(props);
    control.setState = function(update, callback) {
      this.state = Object.assign({}, this.state, update);
      if (callback) { callback(); }
    };
    control.state.accessLoading = false;
    control.state.hasReadAccess = true;
    control.loadIsDocumentLibrary = async function() { return false; };
    control.loadLookupOptionsByField = async function() { return {}; };
    return { control: control, props: props, requests: requests, server: server, metadata: metadata };
  }

  async function test(name, run) {
    try {
      await run();
      passed += 1;
      console.log('PASS ' + project + ': ' + name);
    } catch (error) {
      failed += 1;
      console.error('FAIL ' + project + ': ' + name + ': ' + error.message);
    }
  }

  if (project === 'GridControl') {
    await test('web part button settings preserve legacy defaults and forward independent visibility choices', async function() {
      const page = fixture();
      const webpart = new WebPart();
      webpart.context = page.props.context;
      webpart.context.instanceId = 'grid-actions';
      webpart.domElement = document.createElement('div');
      webpart.properties = { listName: 'Items' };
      webpart._versioningEnabledByListName = { items: true };
      const keys = ['showRefresh', 'showAdd', 'showEdit', 'showAddAttachments', 'showDelete', 'showHistory'];
      for (const enabled of [true, false]) {
        if (!enabled) { keys.forEach(key => { webpart.properties[key] = false; }); }
        const configuration = webpart.getPropertyPaneConfiguration();
        const group = configuration.pages.reduce((groups, page) => groups.concat(page.groups), [])
          .find(group => group.groupName === strings.PropertyGroupButtons);
        for (const key of keys) {
          const field = group.groupFields.find(field => field.targetProperty === key);
          assert(field, key + ' is independently configurable');
          assert.strictEqual(field.properties.checked, enabled, key);
        }
        webpart.render();
        for (const key of keys) {
          assert.strictEqual(renderedElement.props[key], enabled, key + ' reaches the runtime without resetting stored false');
        }
      }
    });

    await test('row action visibility removes the whole Actions column and preserves attachment viewing and active edits', async function() {
      const page = fixture();
      const c = page.control;
      await c.loadRows();
      c.state.hasEditAccess = true;
      c.state.fieldMetadataByName.attachments = {
        internalName: 'Attachments', title: 'Attachments', typeAsString: 'Attachments', readOnly: true
      };
      c.state.rows[0].Attachments = true;
      const container = () => {
        const result = document.createElement('div');
        result.innerHTML = ReactDomServer.renderToStaticMarkup(c.render());
        return result;
      };
      const labels = result => Array.from(result.querySelectorAll('tbody .gc-row-actions button'), button => button.getAttribute('aria-label'));
      for (const position of ['beginning', 'end']) {
        c.props.actionButtonsPosition = position;
        delete c.props.showEdit; delete c.props.showAddAttachments; delete c.props.showHistory;
        c.props.historyAvailable = true;
        assert.deepStrictEqual(labels(container()), [strings.RuntimeEdit, strings.RuntimeAttachmentsAdd, strings.RuntimeHistory]);
        for (const key of ['showEdit', 'showAddAttachments', 'showHistory']) {
          c.props[key] = false;
          const hiddenLabel = { showEdit: strings.RuntimeEdit, showAddAttachments: strings.RuntimeAttachmentsAdd,
            showHistory: strings.RuntimeHistory }[key];
          assert(!labels(container()).includes(hiddenLabel), key);
          c.props[key] = true;
        }
        c.props.showEdit = false; c.props.showAddAttachments = false; c.props.showHistory = false;
        let result = container();
        assert.strictEqual(result.querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0);
        assert(result.querySelector('.gc-attachment-count'), 'Attachment viewing is independent of the upload button');
        assert.strictEqual(result.querySelector('thead tr').children.length, result.querySelector('tbody tr').children.length);
        actionSnapshots.push('<section><h2>All Row Actions Hidden - ' + position + '</h2>' + result.innerHTML + '</section>');
        c.state.editingItemId = 0;
        result = container();
        assert(result.querySelector('.gc-actions-header'), 'New rows retain their Save/Cancel column');
        assert(result.querySelector('.gc-new-attachments input[type="file"]'), 'New-item uploads are not hidden');
        c.state.editingItemId = 1;
        c.state.editingValues = { Title: 'Keep draft' };
        result = container();
        assert(result.querySelector('button[aria-label="' + strings.RuntimeSave + '"]'));
        assert(result.querySelector('button[aria-label="' + strings.RuntimeCancel + '"]'));
        assert.strictEqual(result.querySelector('thead tr').children.length, result.querySelector('tr.gc-row-editing').children.length);
        assert.strictEqual(c.state.editingValues.Title, 'Keep draft');
        c.state.editingItemId = -1;
        assert.strictEqual(container().querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0);
        c.props.showHistory = true;
        c.props.historyAvailable = false;
        assert.strictEqual(container().querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0, 'Unavailable history does not leave a blank column');
        c.props.showAddAttachments = true;
        const attachmentMetadata = c.state.fieldMetadataByName.attachments;
        delete c.state.fieldMetadataByName.attachments;
        assert.strictEqual(container().querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0, 'No upload action on lists without attachments');
        c.state.fieldMetadataByName.attachments = attachmentMetadata;
        assert.deepStrictEqual(labels(container()), [strings.RuntimeAttachmentsAdd]);
        c.state.hasEditAccess = false;
        assert.strictEqual(container().querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0, 'Visibility cannot bypass edit access');
        c.props.historyAvailable = true;
        assert.deepStrictEqual(labels(container()), [strings.RuntimeHistory], 'History remains available to readers');
        c.state.hasEditAccess = true;
      }
      for (const mode of ['text', 'iconText', 'icon']) {
        Object.assign(c.props, { showEdit: true, showAddAttachments: true, showHistory: false, buttonDisplayMode: mode });
        actionSnapshots.push('<section><h2>Edit And Attachments - ' + mode + '</h2>' + container().innerHTML + '</section>');
      }
    });

    await test('grouped row colspans match visible columns with all row actions hidden', async function() {
      const page = fixture();
      const c = page.control;
      await c.loadRows();
      Object.assign(c.props, { showEdit: false, showAddAttachments: false, showHistory: false, showDelete: true });
      c.state.hasEditAccess = true;
      c.getGridGroupingConfig = () => ({ enabled: true, fields: ['Status'], collapsed: false });
      const result = document.createElement('div');
      result.innerHTML = ReactDomServer.renderToStaticMarkup(c.render());
      assert.strictEqual(result.querySelectorAll('.gc-actions-header, .gc-row-actions').length, 0);
      const span = result.querySelector('tbody td[colspan]');
      assert(span, 'Grouped rows are rendered');
      assert.strictEqual(Number(span.getAttribute('colspan')), result.querySelector('thead tr').children.length);
    });
  }

  for (const noView of [false, true]) {
    await test('published columns are requested and populated (selected view ' + !noView + ')', async function() {
      const page = fixture({ noView: noView });
      await page.control.loadRows();
      assert.strictEqual(page.control.state.error, null);
      const xml = JSON.parse(page.requests.find(function(request) { return request.method === 'POST'; }).options.body).parameters.ViewXml;
      assert.ok(/Name="NewColumn"/.test(xml), 'New column must be included in RenderListDataAsStream, not only designer state');
      assert.strictEqual(page.control.getDisplayFields().some(function(field) { return field.Name === 'NewColumn'; }), true);
      assert.strictEqual(page.control.state.rows[0].NewColumn, 'New value');
      if (!noView) {
        assert.ok(xml.indexOf('<Where>') >= 0, 'Selected-view filtering is preserved');
        assert.ok(xml.indexOf('<OrderBy>') >= 0, 'Selected-view sorting is preserved');
      }
    });
  }

  for (const multi of [false, true]) {
  await test('refresh uses current ' + (multi ? 'MultiChoice' : 'Choice') + ' options, including removal of all options', async function() {
    const page = fixture({ verbose: true, multi: multi });
    for (const choices of [['New option', 'Another option'], []]) {
      page.server.choices = choices;
      await page.control.loadRows();
      assert.strictEqual(page.control.state.error, null);
      const field = page.control.state.fields.find(function(candidate) { return candidate.Name === 'Status'; });
      const actual = project === 'ListControl' ? page.control.getStaticFilterOptions(field).map(function(option) {
        return option.value;
      }) : page.control.getGridFieldMetadata(field).choices;
      assert.strictEqual(JSON.stringify(actual), JSON.stringify(choices));
    }
  });
  }

  await test('saving an added column reloads its runtime data without recreating the component', async function() {
    const page = fixture();
    const oldSchema = { steps: [{ fields: [{ fieldName: 'Title', type: 'text' }] }] };
    page.control.props = Object.assign({}, page.props, {
      viewColumns: [{ fieldName: 'Title', displayName: 'Title' }], gridSchemaJson: JSON.stringify(oldSchema)
    });
    await page.control.loadRows();
    assert.strictEqual(page.control.getDisplayFields().some(function(field) { return field.Name === 'NewColumn'; }), false);
    const previous = page.control.props;
    const loadRows = page.control.loadRows.bind(page.control);
    let pending;
    page.control.loadRows = function() { pending = loadRows(); return pending; };
    page.control.props = page.props;
    page.control.componentDidUpdate(previous, page.control.state);
    assert.ok(pending, 'Saving the design must trigger a data reload');
    await pending;
    assert.strictEqual(page.control.state.error, null);
    assert.strictEqual(page.control.getDisplayFields().some(function(field) { return field.Name === 'NewColumn'; }), true);
    assert.strictEqual(page.control.state.rows[0].NewColumn, 'New value');
  });

  await test('configured columns remain in subsequent paging requests', async function() {
    const page = fixture({ paging: true });
    await page.control.loadRows();
    assert.strictEqual(page.control.state.error, null);
    await page.control.loadNextBatch();
    const requests = page.requests.filter(function(request) { return request.method === 'POST'; });
    assert.strictEqual(requests.length, 2);
    requests.forEach(function(request) {
      assert.ok(JSON.parse(request.options.body).parameters.ViewXml.indexOf('Name="NewColumn"') >= 0);
    });

    await test('default Created > now(-24h) loads hidden list filter fields and preserves filtering across pages', async function() {
      const page = fixture({ paging: true, created: true });
      page.control.loadAllRemainingRows = function() {};
      page.props.filterJson = JSON.stringify([{ field: 'Created', operator: 'gt', valueType: 'expression', value: 'now(-24h)' }]);
      await page.control.loadRows();
      assert.strictEqual(page.control.state.error, null);
      assert(!page.control.getDisplayFields().some(field => field.Name === 'Created'), 'Support column stays hidden.');
      assert.deepStrictEqual(Array.from(page.control.getProcessedRows(), row => row.ID), [], 'Old first-page record is excluded.');
      await page.control.loadNextBatch();
      assert.strictEqual(page.control.state.error, null);
      assert.deepStrictEqual(Array.from(page.control.getProcessedRows(), row => row.ID), [2],
        'Recent record on the next page is retained: ' + JSON.stringify({ rows: page.control.state.rows, fields: page.control.state.fields,
          referenceTime: page.control._filterReferenceTime }));
      const posts = page.requests.filter(request => request.method === 'POST');
      posts.forEach(request => assert(JSON.parse(request.options.body).parameters.ViewXml.includes('Name="Created"')));
      const cutoff = page.control._filterReferenceTime - 86400000;
      page.control.state.rows = [-1, 0, 1].map((delta, index) => ({ ID: index + 10, Created: new Date(cutoff + delta).toISOString() }));
      assert.deepStrictEqual(Array.from(page.control.getProcessedRows(), row => row.ID), [12], 'Strict gt honors the exact timestamp boundary.');
    });
    assert.strictEqual(page.control.state.rows.length, 2);
    assert.strictEqual(page.control.state.rows[1].NewColumn, 'New value');
  });

  for (const isEditMode of [true, false]) {
    await test('adding, changing and clearing default filters reloads hidden fields immediately (edit mode ' + isEditMode + ')', async function() {
      const page = fixture({ created: true }), control = page.control;
      control.props = Object.assign({}, page.props, { isEditMode: isEditMode });
      await control.loadRows();
      assert(!control.state.fields.some(field => field.Name === 'Created'));
      const loadRows = control.loadRows.bind(control);
      let pending;
      control.loadRows = function() { pending = loadRows(); return pending; };
      for (const operator of ['gt', 'lt', '']) {
        const previous = control.props, previousState = Object.assign({}, control.state);
        const before = page.requests.filter(request => request.method === 'POST').length;
        control.state.currentPage = 3;
        pending = undefined;
        control.props = Object.assign({}, previous, { filterJson: operator
          ? JSON.stringify([{ field: 'Created', operator: operator, valueType: 'expression', value: 'now(-24h)' }]) : '' });
        control.componentDidUpdate(previous, previousState);
        assert(pending, 'Default-filter edits must reload without publishing or changing edit mode.');
        await pending;
        assert.strictEqual(control.state.error, null);
        assert.strictEqual(control.state.currentPage, 0);
        assert.deepStrictEqual(Array.from(control.getProcessedRows(), row => row.ID), operator === 'gt' ? [] : [1]);
        assert(!control.getDisplayFields().some(field => field.Name === 'Created'), 'Support fields never become displayed columns.');
        const posts = page.requests.filter(request => request.method === 'POST');
        assert.strictEqual(posts.length, before + 1, 'Each edit starts one reload.');
        const xml = new window.DOMParser().parseFromString(JSON.parse(posts[posts.length - 1].options.body).parameters.ViewXml, 'text/xml');
        assert.strictEqual(xml.getElementsByTagName('RowLimit')[0].textContent, isEditMode ? '5' : '500');
      }
    });
  }

  await test('a superseded default-filter response cannot replace the newer unfiltered preview', async function() {
    const page = fixture({ created: true }), control = page.control;
    control.props = Object.assign({}, page.props, { isEditMode: true });
    await control.loadRows();
    const loadRows = control.loadRows.bind(control), post = control.postJsonWithFallback.bind(control);
    let pending, release, started;
    const held = new Promise(resolve => { release = resolve; });
    const requested = new Promise(resolve => { started = resolve; });
    let holdNext = true;
    control.loadRows = function() { pending = loadRows(); return pending; };
    control.postJsonWithFallback = async function(url, body) {
      const response = await post(url, body);
      if (holdNext) { holdNext = false; started(); await held; }
      return response;
    };
    const previous = control.props;
    control.props = Object.assign({}, previous, {
      filterJson: JSON.stringify([{ field: 'Created', operator: 'gt', valueType: 'expression', value: 'now(-24h)' }])
    });
    control.componentDidUpdate(previous, control.state);
    assert(pending, 'Filter change must start a reload.');
    const obsolete = pending;
    await requested;
    const filtered = control.props;
    control.props = Object.assign({}, filtered, { filterJson: '' });
    control.componentDidUpdate(filtered, control.state);
    await pending;
    const rows = control.state.rows, fields = control.state.fields;
    release(); await obsolete;
    assert.strictEqual(control.state.rows, rows);
    assert.strictEqual(control.state.fields, fields);
    assert(!fields.some(field => field.Name === 'Created'));
    assert.deepStrictEqual(Array.from(control.getProcessedRows(), row => row.ID), [1]);
  });

  if (project === 'GridControl') {
    await test('default-filter changes defer library reloads until the active Grid draft closes', async function() {
      const page = fixture(), control = page.control;
      control.isLibraryBrowsing = function() { return true; };
      const draft = { Title: 'Keep my unsaved changes' };
      control.state.editingItemId = 0; control.state.editingValues = draft; control.state.currentPage = 2;
      let reloads = 0;
      control.loadRows = function() { reloads++; return Promise.resolve(); };
      const previous = control.props;
      control.props = Object.assign({}, previous, {
        filterJson: JSON.stringify([{ field: 'Created', operator: 'gt', valueType: 'expression', value: 'now(-24h)' }])
      });
      control.componentDidUpdate(previous, control.state);
      assert.strictEqual(reloads, 0);
      assert.strictEqual(control.state.editingValues, draft);
      assert.strictEqual(control.state.editingItemId, 0);
      assert.strictEqual(control._libraryRefreshPending, true);
      const editingState = Object.assign({}, control.state);
      control.state.editingItemId = -1;
      control.componentDidUpdate(control.props, editingState);
      assert.strictEqual(reloads, 1);
      assert.strictEqual(control.state.currentPage, 0);
      assert.strictEqual(control._libraryRefreshPending, false);
    });
  }

  await test('runtime GET fallbacks bypass the browser cache', async function() {
    const page = fixture();
    const calls = [];
    page.props.context.spHttpClient.get = async function(url, configuration, options) {
      calls.push(options);
      return { ok: calls.length === 4, status: calls.length === 4 ? 200 : 406, statusText: 'Not acceptable' };
    };
    await page.control.getJsonWithFallback('https://example.test/site/_api/web/lists');
    assert.strictEqual(calls.length, 4);
    calls.forEach(function(options) {
      assert.strictEqual(options.cache, 'no-store');
      assert.strictEqual(options.headers['Cache-Control'], 'no-cache, no-store');
    });
  });

  await test('designer field/view GET fallbacks bypass the browser cache', async function() {
    const page = fixture();
    const calls = [];
    const designer = new Designer({
      context: page.props.context, listName: 'Items', viewId: 'view-id',
      schemaJson: JSON.stringify(schema()), viewColumns: page.props.viewColumns, enableDiagnostics: false
    });
    page.props.context.spHttpClient.get = async function(url, configuration, options) {
      calls.push(options);
      return { ok: calls.length === 4, status: calls.length === 4 ? 200 : 406, statusText: 'Not acceptable' };
    };
    await designer.getFieldsResponse('https://example.test/site/_api/web/lists/fields');
    assert.strictEqual(calls.length, 4);
    calls.forEach(function(options) {
      assert.strictEqual(options && options.cache, 'no-store');
      assert.strictEqual(options.headers['Cache-Control'], 'no-cache, no-store');
    });
  });

  await test('property-pane metadata GET fallbacks bypass the browser cache', async function() {
    const page = fixture();
    const calls = [];
    const webpart = new WebPart();
    webpart.context = page.props.context;
    page.props.context.spHttpClient.get = async function(url, configuration, options) {
      calls.push(options);
      return { ok: calls.length === 3, status: calls.length === 3 ? 200 : 406, statusText: 'Not acceptable',
        json: async function() { return { value: [] }; } };
    };
    await webpart.getJsonWithAcceptFallback('https://example.test/site/_api/web/lists');
    assert.strictEqual(calls.length, 3);
    calls.forEach(function(options) {
      assert.strictEqual(options.cache, 'no-store');
      assert.strictEqual(options.headers['Cache-Control'], 'no-cache, no-store');
    });
  });

  await test('field metadata errors remain visible instead of using saved choices', async function() {
    const page = fixture();
    page.server.metadataFailure = true;
    await page.control.loadRows();
    assert.ok(page.control.state.error, 'Metadata failures must surface in the runtime error state');
    assert.ok(page.control.state.error.indexOf('403') >= 0);
  });

  {
    await test('grouped source views return populated rows when Designer grouping is disabled', async function() {
      const page = fixture({ grouped: true });
      await page.control.loadRows();
      assert.strictEqual(page.control.state.error, null);
      const grouping = project === 'ListControl' ? page.control.getGroupingConfig() : page.control.getGridGroupingConfig();
      assert.strictEqual(grouping.enabled, false);
      assert.strictEqual(page.control.state.rows[0].ID, 1);
      assert.strictEqual(page.control.state.rows[0].Title, 'Row');
    });

    await test('Designer-imported grouped lists load real values and hidden group keys across pages', async function() {
      const page = fixture({ grouped: true, paging: true });
      let saved;
      let savedColumns;
      const designer = new Designer({
        context: page.props.context, listName: 'Items', viewId: 'view-id', schemaJson: '',
        viewColumns: [], groupingJson: '', enableDiagnostics: false,
        onSave: (value, groupingJson) => {
          if (project === 'ListControl') { savedColumns = value; saved = groupingJson; }
          else { saved = value; }
        }
      });
      designer.setState = function(update) { this.state = Object.assign({}, this.state, update); };
      await designer.loadFields();
      await designer.loadFromView();
      designer.save();
      assert(saved, 'Designer import must produce a saved schema.');
      const schema = JSON.parse(saved);
      const importedGrouping = project === 'ListControl' ? schema : schema.grouping;
      const columns = project === 'ListControl' ? savedColumns : schema.steps[0].fields;
      assert.strictEqual(importedGrouping.field1, 'Status');
      assert.strictEqual(importedGrouping.field2, 'NewColumn');
      assert.strictEqual(importedGrouping.collapsedByDefault, true);
      assert(!columns.some(field => field.fieldName === 'NewColumn'), 'Second group key is not a displayed column.');
      if (project === 'ListControl') { page.props.groupingJson = saved; page.props.viewColumns = savedColumns; }
      else { page.props.gridSchemaJson = saved; }
      await page.control.loadRows();
      for (let attempt = 0; attempt < 100 && (page.control.state.nextPageHref || page.control.state.loadingMore); attempt++) {
        await new Promise(resolve => setImmediate(resolve));
      }
      assert.strictEqual(page.control.state.error, null);
      assert.strictEqual(page.control.state.nextPageHref, '');
      assert.deepStrictEqual(Array.from(page.control.state.rows, row => row.ID), [1, 2]);
      assert(page.control.state.rows.every(row => row.Title === 'Row' && row.NewColumn === 'New value'), 'Groups must contain real populated records, not server group-summary rows.');
      const posts = page.requests.filter(request => request.method === 'POST');
      assert.strictEqual(posts.length, 2, 'Grouped client rendering completes server item paging.');
      posts.forEach(request => {
        const xml = JSON.parse(request.options.body).parameters.ViewXml;
        assert(!xml.includes('GroupBy') && !xml.includes('Aggregations'), 'Server requests return ordinary item rows.');
        assert(xml.includes('Where') && xml.includes('OrderBy') && xml.includes('Scope="Recursive"'), 'Flattening grouping preserves filters, sorting and scope.');
        assert(xml.includes('Name="NewColumn"'), 'Hidden grouping fields must be fetched.');
      });
      const config = project === 'ListControl' ? page.control.getGroupingConfig() : page.control.getGridGroupingConfig();
      const groups = page.control.buildRowGroups(page.control.getProcessedRows(), config);
      assert.strictEqual(groups.length, 1);
      assert.strictEqual(groups[0].subGroups[0].label, 'New value');
      assert.strictEqual(page.control.countGroupRows(groups[0]), 2);
      assert(!page.control.getDisplayFields().some(field => (field.RealFieldName || field.Name) === 'NewColumn'), 'Hidden group keys do not become visible columns.');
      let html = ReactDomServer.renderToStaticMarkup(page.control.render());
      assert(html.includes('gc-group-row') && !html.includes('>Row<'), 'Imported collapsed state hides item rows, not their data.');
      page.control.toggleGroupCollapsed(groups[0].key, true);
      page.control.toggleGroupCollapsed(groups[0].key + '/' + groups[0].subGroups[0].key, true);
      html = ReactDomServer.renderToStaticMarkup(page.control.render());
      assert(html.includes('>Row<'), 'Expanding both group levels reveals populated item cells.');
    });

  }
  if (project === 'GridControl') {
    await test('saved schema columns are not hidden by the old SharePoint view column snapshot', async function() {
      const page = fixture();
      page.props.viewColumns = [{ fieldName: 'Title', displayName: 'Title' }];
      await page.control.loadRows();
      assert.strictEqual(page.control.state.error, null);
      const fields = page.control.getDisplayFields();
      assert.strictEqual(JSON.stringify(fields.map(function(field) { return field.Name; })), '["Title","Status","NewColumn"]');
      assert.strictEqual(fields[2].ConfiguredWidth, '160px');
    });

    await test('Grid Designer refreshes saved Choice options from SharePoint', async function() {
      const page = fixture();
      const designer = new Designer({
        context: page.props.context, listName: 'Items', schemaJson: JSON.stringify(schema()), enableDiagnostics: false
      });

      await test('Grid Designer marks SharePoint choices as managed by the list', async function() {
        const page = fixture();
        const designer = new Designer({
          context: page.props.context, listName: 'Items', schemaJson: JSON.stringify(schema()), enableDiagnostics: false
        });
        designer.setState = function(update) { this.state = Object.assign({}, this.state, update); };
        await designer.loadFields();
        designer.state.selectedFieldId = 'status';
        const controls = [];
        function visit(element) {
          if (!element || !element.props) { return; }
          if (element.type === 'textarea') { controls.push(element.props); }
          React.Children.forEach(element.props.children, visit);
        }
        visit(designer.renderFieldEditor());
        const choices = controls.find(function(props) { return props.value === page.server.choices.join('\n'); });
        assert.ok(choices);
        assert.strictEqual(choices.readOnly, true);
      });

      await test('legacy view-column layouts still work when no grid schema is configured', async function() {
        const page = fixture();
        page.props.gridSchemaJson = '';
        await page.control.loadRows();
        assert.strictEqual(page.control.state.error, null);
        assert.strictEqual(page.control.getDisplayFields().some(function(field) { return field.Name === 'NewColumn'; }), true);
        assert.strictEqual(page.control.state.rows[0].NewColumn, 'New value');
      });
      designer.setState = function(update) { this.state = Object.assign({}, this.state, update); };
      for (const choices of [['Current option'], []]) {
        page.server.choices = choices;
        await designer.loadFields();
        assert.strictEqual(designer.state.error, '');
        const status = designer.state.fields.find(function(field) { return field.fieldName === 'Status'; });
        assert.strictEqual(JSON.stringify(status.config.choices), JSON.stringify(choices));
      }
    });
  }
  window.close();
}

async function main() {
  await runProject('ListControl');
  await runProject('GridControl');
  if (process.env.GRID_ACTIONS_HTML && !failed) {
    const css = fs.readFileSync(path.join(__dirname, '..', 'GridControl', 'src', 'webparts',
      'gridControl', 'components', 'GridControl.css'), 'utf8');
    const fabricCss = fs.readFileSync(path.join(__dirname, '..', 'DynamicForms', 'node_modules',
      'office-ui-fabric-react', 'dist', 'css', 'fabric.css'), 'utf8');
    const iconCss = fabricCss.match(/@font-face\s*\{[^}]*'FabricMDL2Icons'[^}]*\}|\.ms-Icon(?:--(?:Edit|Attach)::before)?\s*\{[^}]*\}/g).join('\n');
    fs.writeFileSync(process.env.GRID_ACTIONS_HTML, '<!doctype html><html><head><meta charset="utf-8"><style>'
      + iconCss + css + 'body{font:14px Segoe UI;padding:24px}section{margin-bottom:24px}</style></head><body>'
      + actionSnapshots.join('') + '</body></html>');
  }
  console.log(passed + ' passed, ' + failed + ' failed');
  process.exitCode = failed ? 1 : 0;
}
main().catch(function(error) { console.error(error); process.exitCode = 1; });

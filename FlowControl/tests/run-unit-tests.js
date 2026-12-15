'use strict';

var assert = require('assert');
var fs = require('fs');
var path = require('path');
var vm = require('vm');
var ts = require('typescript');
var events = require('../../scripts/control-operation-events');
var tests = [];
var listeners = {};
var published = [];
var requests = [];
var behavior;
var tokenCalls = [];

function element(tag) {
  return {
    tagName: tag, children: [], style: {}, attributes: {}, value: '', textContent: '',
    appendChild: function (child) { this.children.push(child); return child; },
    setAttribute: function (key, value) { this.attributes[key] = value; },
    getAttribute: function (key) { return this.attributes[key]; }
  };
}
var document = {
  head: element('head'),
  createElement: element,
  getElementById: function () { return undefined; },
  createEvent: function () {
    return { initCustomEvent: function (type, bubbles, cancelable, detail) { this.type = type; this.detail = detail; } };
  }
};
var window = {
  location: { origin: 'https://example.test', protocol: 'https:', href: 'https://example.test/sites/test/page.aspx' },
  setTimeout: setTimeout, clearTimeout: clearTimeout, confirm: function () { return true; },
  addEventListener: function (type, handler) { (listeners[type] || (listeners[type] = [])).push(handler); },
  removeEventListener: function (type, handler) { listeners[type] = (listeners[type] || []).filter(function (value) { return value !== handler; }); },
  dispatchEvent: function (event) {
    if (event.type === events.EVENT_NAME) published.push(event.detail);
    (listeners[event.type] || []).slice().forEach(function (handler) { handler(event); });
  }
};
function XMLHttpRequest() {
  this.headers = {};
}
XMLHttpRequest.prototype.open = function (method, url) { this.method = method; this.url = url; };
XMLHttpRequest.prototype.setRequestHeader = function (key, value) { this.headers[key] = value; };
XMLHttpRequest.prototype.send = function (body) { this.body = body; requests.push(this); if (behavior) behavior(this); };
XMLHttpRequest.prototype.abort = function () { this.aborted = true; if (this.onabort) this.onabort(); };
function Component() {}
Component.prototype.setState = function (update, callback) {
  Object.keys(update).forEach(function (key) { this.state[key] = update[key]; }, this);
  if (callback) callback();
};
function Base() {
  this.properties = {};
  this.context = { instanceId: 'flow-instance', pageContext: { web: { absoluteUrl: 'https://example.test/sites/test' } },
    propertyPane: { refresh: function () {} }, manifest: { version: '1.0.0.1' } };
  this.domElement = element('div');
}
var fakeMsal = {
  initialize: function () { return Promise.resolve(); },
  loginPopup: function () { return Promise.resolve({ account: { homeAccountId: 'account' } }); },
  acquireTokenSilent: function (request) {
    tokenCalls.push(request);
    return Promise.resolve({ accessToken: 'TEST-TOKEN-NOT-A-CREDENTIAL', account: request.account });
  }
};
var loaderCalls = [];
function load(file, exportName) {
  var source = fs.readFileSync(file, 'utf8');
  var output = ts.transpileModule(source, {
    fileName: file,
    compilerOptions: { target: ts.ScriptTarget.ES5, module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React }
  }).outputText;
  var module = { exports: {} };
  var sandbox = {
    module: module, exports: module.exports, window: window, document: document, console: console,
    XMLHttpRequest: XMLHttpRequest, URL: require('url').URL, Promise: Promise, setTimeout: setTimeout,
    require: function (name) {
      if (name.indexOf('scripts/control-operation-events') >= 0) return events;
      if (name.indexOf('scripts/flow-control-runtime') >= 0) return require('../../scripts/flow-control-runtime');
      if (name.indexOf('package-solution.json') >= 0) return { solution: { version: '1.0.0.1' } };
      if (name === '../shared/applyOverrideCss') return { applyOverrideCss: function () {} };
      if (name === 'react') return { Component: Component };
      if (name === '@microsoft/sp-core-library') return { DisplayMode: { Read: 1, Edit: 2 } };
      if (name === '@microsoft/sp-webpart-base') return { BaseClientSideWebPart: Base, PropertyPaneFieldType: { Custom: 1 } };
      if (name === '@microsoft/sp-http') return { SPHttpClient: { configurations: { v1: {} } } };
      if (name === '@microsoft/sp-loader') return { SPComponentLoader: {
        loadScript: function (url) {
          loaderCalls.push(url);
          return Promise.resolve({ PublicClientApplication: function () { return fakeMsal; } });
        }
      } };
      if (name === '../helpers/displayMode') return { getDisplayMode: function () { return 'combined'; } };
      if (name === '../services/schema') return { listTitle: function (prefix, key) { return prefix + ' ' + key; } };
      if (name.indexOf('Strings') >= 0) return {
        Run: 'Run flows', SignIn: 'Sign in', KeepOpen: 'Keep open', RuntimeSaveFailed: 'Save failed',
        RuntimeDeleteFailed: 'Delete failed', RuntimeDeleteConfirm: 'Delete?', RuntimeDeleteFailedCount: '{0} failed',
        FormSubmitSuccessEdit: 'Saved', FormSubmitSuccessNew: 'Created',
        FormAutomationFailed: 'SharePoint save succeeded, but automation failed: {0}',
        RuntimeAutomationSaveFailed: 'SharePoint save succeeded, but automation failed: {0}',
        RuntimeAutomationDeleteFailed: 'SharePoint deletion succeeded, but automation failed: {0}',
        RuntimeAutomationItemIdMissing: 'Saved item ID unavailable.'
      };
      return {};
    }
  };
  vm.runInNewContext(output, sandbox, { filename: file });
  return exportName ? module.exports[exportName] : module.exports.default;
}
var root = path.resolve(__dirname, '..', '..');
var FlowControl = load(path.join(root, 'FlowControl', 'src', 'webparts', 'flowControl', 'FlowControlWebPart.ts'));
var GridControl = load(path.join(root, 'GridControl', 'src', 'webparts', 'gridControl', 'components', 'GridControl.tsx'), 'GridControl');
var ListControl = load(path.join(root, 'ListControl', 'src', 'webparts', 'listControl', 'components', 'ListControl.tsx'), 'ListControl');
var Calendar = load(path.join(root, 'Calendar', 'src', 'webparts', 'calendar', 'components', 'Calendar.tsx'));
var DynamicForm = load(path.join(root, 'DynamicForms', 'src', 'webparts', 'sharePointDynamicForm', 'components', 'SharePointDynamicForm.tsx'), 'SharePointDynamicFormContainer');
var EventRegistration = load(path.join(root, 'EventRegistration', 'src', 'webparts', 'eventRegistration', 'components', 'EventRegistration.tsx'));

function test(name, run) { tests.push({ name: name, run: run }); }
function control() {
  var value = new FlowControl();
  value.properties = {
    steps: [], cloud: 'Commercial', enableDiagnostics: false, allowedEndpointOrigins: 'https://flow.example.test',
    signedUrlAcknowledged: true, manualOperation: 'manual'
  };
  return value;
}
function response(xhr, status, body) {
  xhr.status = status;
  xhr.responseText = JSON.stringify(body);
  xhr.onload();
}
function rowControl(Type) {
  var value = Object.create(Type.prototype);
  value.props = { context: { instanceId: 'source-instance' }, listName: 'Tasks', enableDiagnostics: false,
    onSelectionChange: function () {} };
  value.state = { editingItemId: 0, editingValues: {}, pendingNewAttachments: [], documentQueue: [],
    selectedItemId: 42, selectedItemIds: [42], selectedMode: 'view' };
  value.getWebUrl = function () { return 'https://example.test/sites/test'; };
  value.loadRows = function () { return Promise.resolve(); };
  value.isReadOnly = function () { return false; };
  return value;
}

test('signed and Windows requests use correct credentials and do not leak a bearer token', async function () {
  var value = control();
  behavior = function (xhr) { response(xhr, 200, { status: 'succeeded' }); };
  await value.request('https://flow.example.test/run?sig=TEST-SIGNATURE', 'signedUrl', 1000, { id: 42 });
  assert.strictEqual(requests[0].withCredentials, false);
  assert.strictEqual(requests[0].headers.Authorization, undefined);
  await value.request('/automation/run', 'windows', 1000, {});
  assert.strictEqual(requests[1].withCredentials, true);
  assert.strictEqual(requests[1].headers.Authorization, undefined);
  await assert.rejects(value.request('https://other.example.test/run', 'windows', 1000, {}), /SharePoint origin/);
  value.properties.signedUrlAcknowledged = false;
  await assert.rejects(value.request('https://flow.example.test/run', 'signedUrl', 1000, {}), /Acknowledge/);
});

test('direct Entra initializes an approved browser bundle and acquires tokens silently for the cloud audience', async function () {
  var value = control();
  behavior = function (xhr) { response(xhr, 200, { status: 'succeeded' }); };
  Object.assign(value.properties, {
    clientId: '11111111-1111-1111-1111-111111111111', tenantId: '22222222-2222-2222-2222-222222222222',
    redirectUri: '/auth/redirect.html', msalBundleUrl: '/auth/msal.bundle.js', cloud: 'GCC High'
  });
  await value.prepareAuthentication();
  assert.strictEqual(loaderCalls[0], 'https://example.test/auth/msal.bundle.js');
  value._account = { homeAccountId: 'account' };
  await value.request('https://flow.example.test/run', 'entra', 1000, {});
  assert.strictEqual(requests[requests.length - 1].headers.Authorization, 'Bearer TEST-TOKEN-NOT-A-CREDENTIAL');
  assert.strictEqual(tokenCalls[0].scopes[0], 'https://high.service.flow.microsoft.us/.default');
  assert.strictEqual(JSON.stringify(value.properties).indexOf('TEST-TOKEN'), -1);
  value._account = undefined;
  await assert.rejects(value.request('https://flow.example.test/run', 'entra', 1000, {}), /Sign in/);
});

test('request timeout covers token acquisition and prevents a late token from starting a POST', async function () {
  var value = control();
  var releaseToken;
  value._account = { homeAccountId: 'account' };
  value._msal = { acquireTokenSilent: function () { return new Promise(function (resolve) { releaseToken = resolve; }); } };
  var before = requests.length;
  var start = Date.now();
  await assert.rejects(value.request('https://flow.example.test/run', 'entra', 1000, {}), /timed out/);
  assert.ok(Date.now() - start >= 900);
  releaseToken({ accessToken: 'TEST-TOKEN' });
  await Promise.resolve();
  assert.strictEqual(requests.length, before);
});

test('network errors and disposal reject requests without starting later work', async function () {
  var value = control();
  behavior = function (xhr) { xhr.onerror(); };
  await assert.rejects(value.request('/automation/run', 'windows', 1000, {}), /CORS/);
  behavior = undefined;
  var pending = value.request('/automation/run', 'windows', 1000, {});
  await Promise.resolve();
  value._cancelRequests[0]();
  await assert.rejects(pending, /disposed/);
  assert.strictEqual(requests[requests.length - 1].aborted, true);
});

test('GridControl emits add/update only after a successful item save', async function () {
  for (var id of [0, 42]) {
    var value = rowControl(GridControl);
    value.state.editingItemId = id;
    value.validateEditingValues = function () { return {}; };
    value.isDocumentLibrary = function () { return false; };
    value.isLibraryBrowsing = function () { return false; };
    value.buildEditingPayload = function () { return { Title: 'Saved' }; };
    value.loadListItemEntityTypeName = function () { return Promise.resolve('SP.Data.TasksListItem'); };
    value.buildVerboseEditingPayload = function (payload) { return payload; };
    value.postJsonWithFallback = function () { return Promise.resolve({ ok: true }); };
    value.getCreatedItemId = function () { return Promise.resolve(42); };
    var before = published.length;
    await value.saveEditingRow();
    assert.strictEqual(published.length, before + 1);
    assert.strictEqual(published[before].operation, id ? 'update' : 'add');
    assert.strictEqual(published[before].itemId, 42);
    value.state.editingItemId = 42;
    value.postJsonWithFallback = function () { return Promise.resolve({ ok: false, text: function () { return Promise.resolve('Save denied'); } }); };
    before = published.length;
    await value.saveEditingRow();
    assert.strictEqual(published.length, before);
  }
});

test('ListControl retains the actual deleted item ID and failed deletions emit no operation', async function () {
  var value = rowControl(ListControl);
  value.props.context.spHttpClient = { post: function () { return Promise.resolve({ ok: true }); } };
  var before = published.length;
  await value.deleteSelected();
  assert.strictEqual(published[before].itemId, 42);
  assert.strictEqual(published[before].operation, 'delete');
  value.state.selectedItemId = 43;
  value.props.context.spHttpClient.post = function () { return Promise.resolve({ ok: false }); };
  before = published.length;
  await value.deleteSelected();
  assert.strictEqual(published.length, before);
});

test('Calendar confirms a native save before publication and never invents a deletion', async function () {
  var value = rowControl(Calendar);
  value.props.spfxContext = { instanceId: 'calendar-instance' };
  value._nativeListName = 'Events';
  value.closeNewEventDialog = function () { this.closed = true; };
  value.getWithAcceptFallback = function () { return Promise.resolve({ ok: true, json: function () { return Promise.resolve({ Id: 42, Title: 'Event' }); } }); };
  var before = published.length;
  await value.confirmNativeOperation({ operation: 'update', itemId: 42 });
  assert.strictEqual(published[before].sourceControl, 'Calendar');
  assert.strictEqual(value.closed, true);
  before = published.length;
  await value.confirmNativeOperation({ operation: 'delete', itemId: 42 });
  assert.strictEqual(published.length, before);
  assert.ok(value.state.newEventFormError.indexOf('did not confirm') >= 0);
});

test('DynamicForms waits for automation before scheduling a configured redirect', async function () {
  var value = rowControl(DynamicForm);
  value.state = { schema: { listName: 'Tasks', steps: [] }, canEditRecords: true, canAddRecords: true,
    resolvedItemId: 42, values: {} };
  value.props.mode = 'edit';
  value.props.submitRedirectUrl = '/next';
  value.getEffectiveMode = function () { return 'edit'; };
  value.validateForm = function () { return { fieldErrors: {}, formErrors: [] }; };
  value.buildSubmitPayload = function () { return { Title: 'Saved' }; };
  value.updateItem = function () { return Promise.resolve(); };
  value.loadItem = function () { return Promise.resolve({ Id: 42, Title: 'Saved' }); };
  value.mapItemToValues = function () { return {}; };
  value.getPreferredRedirectUrl = function (url) { return url; };
  var redirected = false;
  value.tryRedirect = function () { redirected = true; return true; };
  var complete;
  window.addEventListener(events.EVENT_NAME, function (event) {
    event.detail.waitUntil(new Promise(function (resolve) { complete = resolve; }));
  });
  var submit = value.handleSubmit();
  await new Promise(function (resolve) { setImmediate(resolve); });
  assert.strictEqual(redirected, false);
  assert.strictEqual(published[0].operation, 'update');
  assert.strictEqual(published[0].sourceControl, 'DynamicForms');
  complete();
  await submit;
  await new Promise(function (resolve) { setTimeout(resolve, 1100); });
  assert.strictEqual(redirected, true);
});

test('EventRegistration waits before redirecting and cancellation publishes update rather than delete', async function () {
  var value = rowControl(EventRegistration);
  value.props.instanceId = 'registration-instance';
  value.props.webUrl = 'https://example.test/sites/test';
  value.props.listPrefix = 'Registration';
  value.props.onRegistrationSelected = function () {};
  value.state = { sessions: [{ Id: 20 }], selectedSessionId: 20, users: [], selectedAttendeeIds: [], user: { id: 1 } };
  value.sessionsForEvent = function () { return []; };
  value.service = {
    register: function () { return Promise.resolve({ registration: { Id: 42, ERConfirmationNumber: 'R42' }, status: 'confirmed' }); },
    cancelRegistration: function () { return Promise.resolve(); }
  };
  var redirected = false;
  value.redirectIfRequested = function () { redirected = true; };
  var reloaded = false;
  value.reload = function () { reloaded = true; return Promise.resolve(); };
  var complete;
  window.addEventListener(events.EVENT_NAME, function (event) {
    event.detail.waitUntil(new Promise(function (resolve) { complete = resolve; }));
  });
  value.submitRegistration({ Id: 10 });
  await new Promise(function (resolve) { setImmediate(resolve); });
  assert.strictEqual(redirected, false);
  assert.strictEqual(reloaded, false);
  complete();
  await new Promise(function (resolve) { setImmediate(resolve); });
  assert.strictEqual(redirected, true);
  value.cancelRegistration({ Id: 42, ERConfirmationNumber: 'R42' });
  await new Promise(function (resolve) { setImmediate(resolve); });
  assert.strictEqual(published[1].operation, 'update');
  assert.strictEqual(published[1].action, 'cancel');
  assert.strictEqual(published[1].values.ERStatus, 'cancelled');
  complete();
  await new Promise(function (resolve) { setImmediate(resolve); });
});

test('PrintControl-style button appearance preserves zero-width/radius settings and accessible icon labels', function () {
  var value = control();
  Object.assign(value.properties, {
    appearanceMode: 'siteTheme', buttonDisplayMode: 'icon', buttonBorderWidth: 0,
    buttonCornerStyle: 'rounded', buttonCornerRadius: 0, alignment: 'left'
  });
  value._theme = { semanticColors: { primaryButtonBackground: '#123456', primaryButtonText: '#ffffff' },
    fonts: { medium: { fontFamily: 'Segoe UI' } } };
  value.render();
  assert.strictEqual(value._runButton.style.backgroundColor, '#123456');
  assert.strictEqual(value._runButton.style.color, '#ffffff');
  assert.strictEqual(value._runButton.style.borderWidth, '0px');
  assert.strictEqual(value._runButton.style.borderRadius, '0px');
  assert.strictEqual(value._runButton.style.fontFamily, 'Segoe UI');
  assert.strictEqual(value._runButton.attributes['aria-label'], 'Run flows');
  assert.strictEqual(value._runButton.children[0].children[1].className, 'gc-visually-hidden');
  assert.strictEqual(value._runButton.children[0].children[0].attributes['aria-hidden'], 'true');
  assert.strictEqual(value.domElement.children[0].textContent.indexOf('.spse-flow-control .gc-command-content'), 0);
});

test('flow collection edits notify the SPFx property pane and persist ordering', function () {
  var value = control();
  var changes = 0;
  var change = function (target, rows) {
    assert.strictEqual(target, 'steps');
    value.properties.steps = rows;
    changes++;
  };
  var pane = element('div');
  value.flowCollectionField().properties.onRender(pane, undefined, change);
  pane.children[pane.children.length - 1].onclick();
  pane.children[pane.children.length - 1].onclick();
  assert.strictEqual(value.properties.steps.length, 2);
  var firstId = value.properties.steps[0].id;
  var secondId = value.properties.steps[1].id;
  var nextPane = element('div');
  value.flowCollectionField().properties.onRender(nextPane, undefined, change);
  var groups = nextPane.children.filter(function (child) { return child.tagName === 'fieldset'; });
  groups[1].children.filter(function (child) { return child.title === 'Move up'; })[0].onclick();
  assert.strictEqual(value.properties.steps[0].id, secondId);
  assert.strictEqual(value.properties.steps[1].id, firstId);
  assert.strictEqual(changes, 3);
});

(async function () {
  for (var item of tests) {
    requests = [];
    loaderCalls = [];
    tokenCalls = [];
    published = [];
    listeners = {};
    behavior = undefined;
    await item.run();
    console.log('PASS: ' + item.name);
  }
  console.log('FlowControl: ' + tests.length + ' tests passed.');
})().catch(function (error) { console.error(error.stack || error); process.exitCode = 1; });

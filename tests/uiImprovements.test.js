'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function fixture(project) {
  const root = path.join(__dirname, '..', project);
  const ts = require(path.join(root, 'node_modules', 'typescript'));
  const React = require(path.join(root, 'node_modules', 'react'));
  const server = require(path.join(root, 'node_modules', 'react-dom', 'server'));
  const document = require(path.join(__dirname, '..', 'DynamicForms', 'node_modules', 'jsdom'))
    .jsdom('<html><body></body></html>');
  const window = document.defaultView;
  const folder = project === 'Calendar' ? 'calendar' : project === 'EventRegistration' ? 'eventRegistration' : 'sharePointDynamicForm';
  const base = path.join(root, 'src', 'webparts', folder);
  const cache = new Map();
  const cssClasses = {};
  const timers = new Map();
  let nextTimer = 0;
  window.setTimeout = callback => { timers.set(++nextTimer, callback); return nextTimer; };
  window.clearTimeout = id => timers.delete(id);
  let strings = {};
  const locale = path.join(base, 'loc', 'en-us.js');
  if (fs.existsSync(locale)) {
    vm.runInNewContext(fs.readFileSync(locale, 'utf8'), { define: (deps, factory) => { strings = factory(); } });
  }
  const pane = (property, options) => ({ property, options });
  const baseClass = function() {};
  const errors = [];
  function load(file) {
    if (cache.has(file)) { return cache.get(file); }
    const exports = {};
    cache.set(file, exports);
    vm.runInNewContext(ts.transpileModule(fs.readFileSync(file, 'utf8'), {
      fileName: file, compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
    }).outputText, {
      exports, window, document, URL, CustomEvent: window.CustomEvent, setTimeout: window.setTimeout,
      console: { log() {}, warn() {}, error(...args) { errors.push(args); } },
      require(name) {
        if (name === 'react') { return React; }
        if (name === 'react-dom') { return require(path.join(root, 'node_modules', 'react-dom')); }
        if (name.endsWith('WebPartStrings')) { return strings; }
        if (name === '@microsoft/sp-http') { return { SPHttpClient: { configurations: { v1: {} } } }; }
        if (name === '@microsoft/sp-core-library') { return { DisplayMode: { Read: 1, Edit: 2 } }; }
        if (name === '@microsoft/sp-webpart-base') {
          return { BaseClientSideWebPart: baseClass, PropertyPaneButton: pane, PropertyPaneDropdown: pane,
            PropertyPaneLabel: pane, PropertyPaneTextField: pane, PropertyPaneCheckbox: pane,
            PropertyPaneSlider: pane, PropertyPaneToggle: pane, PropertyPaneButtonType: {} };
        }
        if (name.endsWith('/PropertyPaneCustomField')) { return { PropertyPaneCustomField: pane }; }
        if (name.endsWith('/PropertyPaneCheckbox')) { return { PropertyPaneCheckbox: pane }; }
        if (name.includes('PropertyFieldColorPicker')) { return { PropertyFieldColorPicker: pane, PropertyFieldColorPickerStyle: {} }; }
        if (name.includes('PropertyFieldCollectionData')) { return { PropertyFieldCollectionData: pane, CustomCollectionFieldType: {} }; }
        if (name.endsWith('control-operation-events')) { return { publishOperation: async () => ({ errors: [] }) }; }
        if (name.endsWith('/generated-values')) { return require('../scripts/generated-values'); }
        if (name === '@microsoft/sp-component-base/lib/DynamicProperty' || name === '@microsoft/sp-page-context') { return {}; }
        if (name === 'office-ui-fabric-react') { return {}; }
        if (name.endsWith('.scss')) {
          const generated = path.join(root, 'lib', 'webparts', folder, 'components', path.basename(name) + '.js');
          if (fs.existsSync(generated)) {
            const styles = {};
            vm.runInNewContext(fs.readFileSync(generated, 'utf8'), { exports: styles, require() {} });
            Object.assign(cssClasses, styles.default);
            return styles;
          }
          return { default: new Proxy({}, { get: (target, key) => String(key) }) };
        }
        if (name.endsWith('.css')) { return {}; }
        if (name === '../../../config/package-solution.json') { return require(path.join(root, 'config', 'package-solution.json')); }
        if (name.startsWith('@pnp/')) { return {}; }
        if (name === 'rrule/dist/es5/rrule' || name === 'dompurify') { return require(path.join(root, 'node_modules', name)); }
        if (/FormDesigner$|RichTextEditor$|ReadOnlyRichText$|GridControlHost$|ListControlHost$|RepeatedReportForms$/.test(name)) { return {}; }
        if (name === './components/Calendar' || name === './components/SharePointDynamicForm') { return {}; }
        if (name.startsWith('../shared/')) { return { PropertyPaneOverrideCss: pane }; }
        if (name.startsWith('.')) {
          const next = path.resolve(path.dirname(file), name);
          const resolved = [next, next + '.ts', next + '.tsx'].find(candidate => fs.existsSync(candidate) && fs.statSync(candidate).isFile());
          if (resolved) { return load(resolved); }
        }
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
  const f = { load: relative => load(path.join(base, relative)), classes: cssClasses, React, document, window, strings, errors, timers,
    synchronous, markup: element => server.renderToStaticMarkup(element),
    flushTimers() { const pending = Array.from(timers.values()); timers.clear(); pending.forEach(callback => callback()); } };
  return f;
}

function nodes(node) {
  if (!node || typeof node !== 'object') { return []; }
  if (Array.isArray(node)) { return node.flatMap(nodes); }
  return [node].concat(nodes(node.props && node.props.children));
}
const json = value => JSON.parse(JSON.stringify(value));
const snapshots = [];

test('Calendar registration dialog preserves destination parameters, keyboard dismissal and return focus', () => {
  const f = fixture('Calendar');
  const Calendar = f.load('components\\Calendar.tsx').default;
  const c = f.synchronous(new Calendar({
    enableRegistration: true, registrationPageUrl: '/sites/events/SitePages/Register.aspx?mode=view#booking',
    registrationSessionIdParam: 'session', registrationEventIdParam: 'event', includeRegistrationReturnUrl: false,
    spfxContext: { pageContext: { web: { absoluteUrl: 'https://example.test/sites/events' } } }
  }));
  const url = c.getRegistrationUrl(42, { EREventId: 7 });
  assert.equal(url, 'https://example.test/sites/events/SitePages/Register.aspx?mode=view&session=42&event=7#booking');
  const trigger = f.document.createElement('button');
  f.document.body.appendChild(trigger);
  c.openRegistrationDialog(url, trigger);
  const dialog = c.renderRegistrationDialog();
  const rendered = f.markup(dialog);
  assert.match(rendered, /role="dialog"/);
  assert.match(rendered, /Open Full Page/);
  assert.equal(nodes(dialog).find(node => node.type === 'iframe').props.src, url);
  assert.equal(nodes(dialog).find(node => node.type === 'a').props.href, url);
  snapshots.push('<div class="calendar-snapshot"><h2>Calendar Registration</h2><div class="' +
    f.classes.calendar + '">' + rendered.replace(/src="[^"]*"/, 'src="about:blank"') + '</div></div>');
  c.handleDocumentKeyDown({ key: 'Escape' });
  assert.equal(c.state.registrationDialogUrl, '');
  assert.equal(f.document.activeElement, trigger);
});

test('Calendar page picker reuses discovered pages and retains a saved destination outside the current list', () => {
  const f = fixture('Calendar');
  const Part = f.load('CalendarWebPart.ts').default;
  const p = new Part();
  p.properties = { enableRegistration: true, registrationPageUrl: '/sites/other/SitePages/Existing.aspx' };
  p.context = { manifest: { version: '1' } };
  p._sitePages = [{ key: '__defaultForm__', text: 'Default Form' }, { key: '/SitePages/Register.aspx', text: 'Register' }];
  const fields = p.getPropertyPaneConfiguration().pages.flatMap(page => page.groups.flatMap(group => group.groupFields));
  const picker = fields.find(field => field.property === 'registrationPageUrl');
  assert.equal(picker.options.selectedKey, p.properties.registrationPageUrl);
  assert.ok(picker.options.options.some(option => option.key === '/SitePages/Register.aspx'));
  assert.ok(picker.options.options.some(option => option.key === p.properties.registrationPageUrl));
  assert.ok(!picker.options.options.some(option => option.key === '__defaultForm__'));
});

test('Calendar defaults month and lane clocks to 24-hour and supports explicit 12-hour', () => {
  const f = fixture('Calendar');
  const Calendar = f.load('components\\Calendar.tsx').default;
  const c = new Calendar({});
  const date = new Date(2026, 11, 1, 13, 5);
  assert.equal(c.formatMonthEventStartTime(date), '13:05');
  assert.equal(c.formatEventTime({ start: date }), '13:05');
  c.props.timeDisplayFormat = '12hour';
  assert.match(c.formatMonthEventStartTime(date), /1:05pm/);
});

test('Dynamic Forms clock pickers use deterministic 12/24-hour controls and preserve midnight/noon values', () => {
  const f = fixture('DynamicForms');
  const Input = f.load('components\\DateTime24HourInput.tsx').DateTime24HourInput;
  let saved;
  const props = { value: '00:07', displayFormat: 'timeOnly', minuteIncrement: 5, ariaLabel: 'Start Time',
    onChange: value => { saved = value; } };
  let tree = Input(props);
  assert.equal(nodes(tree).find(node => node.type === 'select').props.value, '00');
  assert.match(f.markup(tree), /value="07"/, 'Existing off-step minutes must survive');
  tree = Input(Object.assign({}, props, { timeDisplayFormat: '12hour' }));
  let selects = nodes(tree).filter(node => node.type === 'select');
  assert.equal(selects[0].props.value, '12');
  const period = selects.find(node => node.props['aria-label'].endsWith('AM/PM'));
  assert.equal(period.props.value, 'AM');
  period.props.onChange({ currentTarget: { value: 'PM' } });
  assert.equal(saved, '12:07');
  tree = Input(Object.assign({}, props, { value: '12:07', timeDisplayFormat: '12hour' }));
  selects = nodes(tree).filter(node => node.type === 'select');
  selects.find(node => node.props['aria-label'].endsWith('AM/PM')).props.onChange({ currentTarget: { value: 'AM' } });
  assert.equal(saved, '00:07');
  snapshots.push('<h2>Form Time Controls</h2>' + f.markup(Input(props)) + f.markup(tree));
});

test('Report Forms inherits the global clock, honors field overrides and preserves custom/date-only formats', () => {
  const f = fixture('ReportForms');
  const Runtime = f.load('components\\SharePointDynamicForm.tsx').SharePointDynamicFormContainer;
  const c = new Runtime({ timeDisplayFormat: '24hour' });
  assert.match(c.formatReportDateTime('13:05', 'timeOnly'), /13:05/);
  assert.match(c.formatReportDateTime('13:05', 'timeOnly', undefined, undefined, '12hour'), /01:05.*PM/i);
  c.props.timeDisplayFormat = '12hour';
  assert.match(c.formatReportDateTime('13:05', 'timeOnly'), /01:05.*PM/i);
  assert.match(c.formatReportDateTime('13:05', 'timeOnly', undefined, undefined, '24hour'), /13:05/);
  const custom = c.formatReportDateTime('2026-12-01T13:05', 'custom', 'HH:mm', undefined, '12hour');
  assert.equal(custom, '13:05');
  assert.doesNotMatch(c.formatReportDateTime('2026-12-01', 'dateOnly'), /AM|PM|:/);
});

test('Dynamic Forms field override takes precedence over its form clock in the rendered field', () => {
  const f = fixture('DynamicForms');
  const Runtime = f.load('components\\SharePointDynamicForm.tsx').SharePointDynamicFormContainer;
  const c = new Runtime({ timeDisplayFormat: '12hour', mode: 'edit', context: { instanceId: 'clock' } });
  c.state.values = { start: '13:05' };
  const field = { id: 'start', fieldName: 'Start', label: 'Start Time', type: 'datetime',
    visible: true, config: { displayFormat: 'timeOnly', timeDisplayFormat: '24hour' } };
  let picker = nodes(c.renderField(field)).find(node => typeof node.type === 'function' && node.props.minuteIncrement);
  assert.equal(picker.props.timeDisplayFormat, '24hour');
  field.config.timeDisplayFormat = undefined;
  picker = nodes(c.renderField(field)).find(node => typeof node.type === 'function' && node.props.minuteIncrement);
  assert.equal(picker.props.timeDisplayFormat, '12hour');
  c.props.timeDisplayFormat = undefined;
  picker = nodes(c.renderField(field)).find(node => typeof node.type === 'function' && node.props.minuteIncrement);
  assert.equal(picker.props.timeDisplayFormat, '24hour');
});

function registrationFixture() {
  const f = fixture('EventRegistration');
  const Registration = f.load('components\\EventRegistration.tsx').default;
  const c = f.synchronous(new Registration({ webUrl: 'https://example.test', listPrefix: 'Test',
    enableDiagnostics: false, buttonDisplayMode: 'text' }));
  c.state.user = { id: 1, title: 'Registrant' };
  c.state.selectedEventId = 10;
  c.state.selectedSessionId = 20;
  c.state.events = [{ Id: 10, Title: 'Design Workshop', ERStatus: 'open', ERRegistrationMode: 'perOccurrence',
    ERMaxSeatsPerRegistration: 1 }];
  c.state.sessions = [{ Id: 20, EREventId: 10, Title: 'Workshop Session', ERStatus: 'open',
    ERStart: new Date(Date.now() + 3600000).toISOString(), EREnd: new Date(Date.now() + 7200000).toISOString(),
    ERCapacity: 1, ERWaitlistCapacity: 1 }];
  c.state.availability = { '20': { available: 1, capacity: 1, claimed: 0, waitlistCapacity: 1, waitlisted: 0 } };
  return Object.assign(f, { c });
}

test('My Registrations displays titles for closed events from lookup expansion and retains confirmation', () => {
  const f = registrationFixture();
  f.c.state.registrations = [{ Id: 2, EREventId: 10, ERRegistrantId: 1, ERStatus: 'cancelled',
    ERConfirmationNumber: 'CONF-GUID', ERCreatedAt: '2026-12-01', EREvent: { Title: 'Closed Workshop' } }];
  assert.doesNotMatch(f.markup(f.c.renderMyRegistrations()), /<strong>Closed Workshop<\/strong>/);
  f.c.state.registrationView = 'history';
  const markup = f.markup(f.c.renderMyRegistrations());
  assert.match(markup, /<strong>Closed Workshop<\/strong>/);
  assert.match(markup, /Confirmation: CONF-GUID/);
  assert.equal(f.c.getRegistrationEventTitle({ EREventId: 99 }), 'Event unavailable (deleted or inaccessible)');
  snapshots.push('<h2>My Registrations</h2>' + markup);
});

test('Weekday checkboxes retain numeric recurrence storage without requiring users to enter numbers', () => {
  const f = registrationFixture();
  f.c.state.draft.recurrenceType = 'weekly';
  f.c.state.draft.recurrenceDays = ['1', '3'];
  const tree = f.c.renderEventsAdmin();
  const fieldset = nodes(tree).find(node => node.type === 'fieldset');
  assert.match(f.markup(fieldset), /Wednesday/);
  const checkboxes = nodes(fieldset).filter(node => node.type === 'input');
  assert.equal(checkboxes.length, 7);
  assert.equal(checkboxes[3].props.checked, true);
  checkboxes[3].props.onChange({ currentTarget: { checked: false } });
  assert.deepEqual(json(f.c.state.draft.recurrenceDays), ['1']);
  snapshots.push('<h2>Organizer Weekdays</h2>' + f.markup(fieldset));
});

test('Attendee picker searches, ignores stale results and enforces configured single/multiple limits', async () => {
  const f = registrationFixture();
  const c = f.c;
  const pending = [];
  c.service = { searchAttendees(query) { return new Promise(resolve => pending.push({ query, resolve })); } };
  c.searchAttendees('Al');
  f.flushTimers();
  c.searchAttendees('Be');
  f.flushTimers();
  pending[0].resolve([{ id: 2, title: 'Alice' }]);
  await Promise.resolve();
  assert.equal(c.state.attendeeResults.length, 0);
  pending[1].resolve([{ id: 3, title: 'Beth', email: 'beth@example.test' }]);
  await Promise.resolve();
  assert.equal(c.state.attendeeResults[0].title, 'Beth');
  const event = { Id: 10, ERMaxSeatsPerRegistration: 1 };
  snapshots.push('<h2>Search Results</h2>' + f.markup(c.renderRegistrationForm(event)));
  c.selectAttendee(c.state.attendeeResults[0], 1);
  snapshots.push('<h2>Selected Attendee (Single Seat)</h2>' + f.markup(c.renderRegistrationForm(event)));
  c.selectAttendee({ id: 2, title: 'Alice' }, 1);
  assert.deepEqual(json(c.state.selectedAttendeeIds), [3]);
  assert.match(c.state.error, /at most 1/);
  c.toggleAttendee(3, 1);
  c.selectAttendee({ id: 2, title: 'Alice' }, 2);
  c.selectAttendee({ id: 3, title: 'Beth' }, 2);
  assert.deepEqual(json(c.state.selectedAttendeeIds), [2, 3]);
  c.searchAttendees('Ca');
  f.flushTimers();
  c.componentWillUnmount();
  pending[2].resolve([{ id: 4, title: 'Carol' }]);
  await Promise.resolve();
  assert.equal(c.state.attendeeResults.length, 0);
});

test('Registration service expands event titles and safely bounds site-user searches', async () => {
  const f = fixture('EventRegistration');
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  const urls = [];
  service.rest.get = async url => { urls.push(url); return { data: { value: [] } }; };
  await service.getRegistrations(7);
  assert.match(urls[0], /EREvent\/Title/);
  assert.match(urls[0], /\$expand=ERRegistrant,EREvent/);
  await service.getSiteUsers("O'Neil");
  assert.match(decodeURIComponent(urls[1]), /startswith\(Title,'O''Neil'\)/);
  assert.match(urls[1], /\$top=20/);
});

test('Attendee search reports errors and discards results after the selected event changes', async () => {
  const f = registrationFixture();
  const c = f.c;
  c.service = { searchAttendees: () => Promise.reject(new Error('Access denied')) };
  c.searchAttendees('Al');
  f.flushTimers();
  await Promise.resolve();
  await Promise.resolve();
  assert.equal(c.state.attendeeSearchLoading, false);
  assert.match(c.state.attendeeSearchError, /Access denied/);
  assert.ok(f.errors.some(entry => entry[0] === '[EventRegistration] Attendee search failed.'));
  let resolveSearch;
  c.service.searchAttendees = () => new Promise(resolve => { resolveSearch = resolve; });
  c.searchAttendees('Be');
  f.flushTimers();
  c.componentDidUpdate(c.props, Object.assign({}, c.state, { selectedEventId: 99 }));
  resolveSearch([{ id: 3, title: 'Beth' }]);
  await Promise.resolve();
  assert.equal(c.state.attendeeResults.length, 0);
  assert.equal(c.state.attendeeSearch, '');
});

test('Directory people search resolves a selected account without requiring an existing site user', async () => {
  const f = registrationFixture();
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  const requests = [];
  service.rest.post = async (url, body) => {
    requests.push({ url, body });
    return { data: url === 'web/ensureuser'
      ? { Id: 32, Title: 'New Person', LoginName: 'i:0#.f|membership|new@example.test', Email: 'new@example.test' }
      : { ClientPeoplePickerSearchUser: JSON.stringify([
        { IsResolved: true, EntityType: 'User', Key: 'i:0#.f|membership|new@example.test',
          DisplayText: 'New Person', EntityData: { Email: 'new@example.test' } },
        { IsResolved: true, EntityType: 'SecGroup', Key: 'group', DisplayText: 'Not A Person' }
      ]) } };
  };
  const people = await service.searchPeople("O'Neil");
  assert.equal(people.length, 1);
  assert.equal(people[0].id, 0);
  assert.match(requests[0].url, /clientPeoplePickerSearchUser$/);
  assert.equal(requests[0].body.queryParams.PrincipalType, 1);
  assert.equal(requests[0].body.queryParams.QueryString, "O'Neil");
  const resolved = await service.resolvePerson(people[0]);
  assert.equal(resolved.id, 32);
  assert.deepEqual(json(requests[1].body), { logonName: people[0].loginName });
  service.rest.post = async () => ({ data: { Id: 99, LoginName: 'different-account' } });
  await assert.rejects(service.resolvePerson(people[0]), /same SharePoint account/);
  service.rest.post = async () => ({ data: {} });
  await assert.rejects(service.searchPeople('New'), /unexpected people search response/);
});

test('Picker waits for account resolution, reports failure and discards a late selection after navigation', async () => {
  const f = registrationFixture();
  let resolvePerson;
  f.c.service = { resolvePerson: () => new Promise(resolve => { resolvePerson = resolve; }) };
  const person = { id: 0, loginName: 'new@example.test', title: 'New Person' };
  f.c.selectAttendee(person, 1);
  assert.equal(f.c.state.attendeeSearchLoading, true);
  assert.equal(f.c.state.selectedAttendeeIds.length, 0);
  resolvePerson({ id: 32, loginName: person.loginName, title: person.title });
  await Promise.resolve();
  assert.deepEqual(json(f.c.state.selectedAttendeeIds), [32]);
  assert.equal(f.c.state.attendeeSearchLoading, false);
  f.c.toggleAttendee(32, 1);
  f.c.service.resolvePerson = async () => { throw new Error('Cannot resolve account'); };
  f.c.selectAttendee(person, 1);
  await Promise.resolve();
  await Promise.resolve();
  assert.match(f.c.state.attendeeSearchError, /Cannot resolve/);
  f.c.service.resolvePerson = () => new Promise(resolve => { resolvePerson = resolve; });
  f.c.selectAttendee(person, 1);
  f.c.searchAttendees('');
  resolvePerson({ id: 32, loginName: person.loginName, title: person.title });
  await Promise.resolve();
  assert.deepEqual(json(f.c.state.selectedAttendeeIds), []);
});

function savedRegistration() {
  return { Id: 2, EREventId: 10, ERSessionId: 20, ERRegistrantId: 1, ERStatus: 'confirmed',
    ERScope: 'perOccurrence', ERSeatCount: 1, ERConfirmationNumber: 'CONF-IDENTIFIER',
    ERCreatedAt: '2026-12-01', EREvent: { Title: 'Design Workshop' } };
}
function savedAttendee(id = 11, userId = 2, sessionId = 20) {
  return { Id: id, ERRegistrationId: 2, EREventId: 10, ERSessionId: sessionId, ERAttendeeId: userId,
    ERAttendee: { id: userId, title: userId === 2 ? 'Already Assigned Person' : 'Other Attendee' },
    ERAttendeeKey: 'person' + userId + '@example.test', ERStatus: 'confirmed', ERSlotId: id + 100 };
}

test('Saved attendees and removal scope are visible while new-selection counts stay explicitly separate', () => {
  const f = registrationFixture();
  f.c.state.registrations = [savedRegistration()];
  f.c.state.attendees = [savedAttendee()];
  f.c.state.availability['20'].available = 0;
  f.c.state.attendeeResults = [{ id: 0, title: 'Already Assigned Person', email: 'person2@example.test' }];
  let tree = f.c.renderRegistrationForm(f.c.state.events[0]);
  let html = f.markup(tree);
  assert.match(html, /Existing Attendees/);
  assert.match(html, /Already Assigned Person/);
  f.c.state.sessions[0].Title = 'e758253f-da1d-4883-b5a0-47a86d07f753';
  const sessionsHtml = f.markup(f.c.renderSessionsAdmin());
  assert.match(sessionsHtml, /<td>Design Workshop<\/td>/);
  assert.doesNotMatch(sessionsHtml, /e758253f-da1d-4883-b5a0-47a86d07f753/);
  assert.match(html, /New Named Attendees \(0 Of 1 Per Registration\)/);
  assert.match(html, /Confirmed Seats Available: 0/);
  assert.match(html, /Already Registered/);
  const remove = nodes(tree).find(node => node.type === 'button' && node.props.title === 'Remove Already Assigned Person');
  remove.props.onClick();
  html = f.markup(f.c.renderRegistrationForm(f.c.state.events[0]));
  assert.match(html, /from this session/);
  assert.match(html, /Other attendees will keep their places/);
  f.c.state.registrations[0].ERScope = 'series';
  assert.match(f.markup(f.c.renderRegistrationForm(f.c.state.events[0])), /from the entire series/);
  snapshots.unshift('<h2>Existing Attendees And Full Session</h2>' + html);
  f.c.state.registrations[0].ERRegistrantId = 99;
  assert.doesNotMatch(f.markup(f.c.renderRegistrationForm(f.c.state.events[0])), /Already Assigned Person · confirmed/);
});

test('Organizer registration and waitlist cards use event titles instead of confirmation identifiers', () => {
  const f = registrationFixture();
  f.c.state.organizer = true;
  f.c.state.registrations = [savedRegistration()];
  f.c.state.attendees = [savedAttendee()];
  let html = f.markup(f.c.renderRegistrationsAdmin(false));
  assert.match(html, /<strong>Design Workshop<\/strong>/);
  assert.match(html, /Confirmation: CONF-IDENTIFIER/);
  assert.match(html, /Already Assigned Person/);
  f.c.state.registrations[0].ERStatus = 'waitlisted';
  f.c.props.buttonDisplayMode = 'iconText';
  html = f.markup(f.c.renderRegistrationsAdmin(true));
  assert.match(html, /<strong>Design Workshop<\/strong>/);
  snapshots.push('<h2>Organizer Registration</h2>' + html);
});

test('Full sessions offer explicit waitlisting and block additions when both capacities are exhausted', () => {
  const f = registrationFixture();
  const c = f.c;
  c.state.selectedAttendeeIds = [3];
  c.state.users = [{ id: 3, title: 'New Attendee' }];
  c.state.availability['20'].available = 0;
  let tree = c.renderRegistrationForm(c.state.events[0]);
  let submit = nodes(tree).find(node => node.type === 'button' && node.props.title === 'Add To Waitlist');
  assert.equal(submit.props.disabled, false);
  snapshots.push('<h2>Explicit Waitlist Selection</h2>' + f.markup(tree));
  let waitlistOnly;
  c.submitRegistration = (event, value) => { waitlistOnly = value; };
  submit.props.onClick();
  assert.equal(waitlistOnly, true);
  c.state.availability['20'].waitlisted = 1;
  tree = c.renderRegistrationForm(c.state.events[0]);
  assert.equal(nodes(tree).find(node => node.type === 'button' && node.props.title === 'Add To Waitlist').props.disabled, true);
  assert.match(f.markup(tree), /session and its waitlist are full/);
  c.props.buttonDisplayMode = 'icon';
  snapshots.push('<h2>Full Session And Waitlist (Icon Mode)</h2>' + f.markup(c.renderRegistrationForm(c.state.events[0])));
  c.state.events[0].ERRegistrationMode = 'series';
  c.state.sessions.push(Object.assign({}, c.state.sessions[0], { Id: 21 }));
  c.state.availability['20'] = { available: 3, waitlistCapacity: 3, waitlisted: 0 };
  c.state.availability['21'] = { available: 0, waitlistCapacity: 1, waitlisted: 1 };
  assert.equal(nodes(c.renderRegistrationForm(c.state.events[0]))
    .find(node => node.type === 'button' && node.props.title === 'Add To Waitlist').props.disabled, true);
});

test('Participant reload scopes attendee discovery to self and owned bookings, even for an organizer on a participant page', async () => {
  const f = registrationFixture();
  const attendeeRequests = [];
  f.c.state.organizer = true;
  f.c.props.displayMode = 'registration';
  Object.assign(f.c.service, {
    getEvents: async () => [], getSessions: async () => [], getSiteUsers: async () => [],
    getCurrentUser: async () => ({ id: 1 }),
    isOrganizer: async () => true,
    getRegistrations: async id => id ? [savedRegistration()] : [savedRegistration(), Object.assign(savedRegistration(), { Id: 9, ERRegistrantId: 99 })],
    getAvailability: async () => [],
    getAttendeePolicy: async () => ({ id: 0, mode: 'open', etag: '' }),
    getAssignments: async organizer => { assert.equal(organizer, f.c.props.displayMode === 'organizer'); return []; },
    getEligibleAttendees: async () => [],
    getAttendees: async (id, personId) => {
      attendeeRequests.push([id, personId]);
      return personId ? [] : [Object.assign(savedAttendee(), { ERSessionId: undefined })];
    }
  });
  f.c.service.getItem = async (key, id) => ({ Id: id });
  await f.c.reload();
  assert.deepEqual(attendeeRequests, [[undefined, 1], [2, undefined]]);
  assert.equal(f.c.state.attendees[0].ERAttendee.title, 'Already Assigned Person');
  f.c.props.displayMode = 'organizer';
  await f.c.reload();
  assert.deepEqual(attendeeRequests, [[undefined, 1], [2, undefined], [undefined, undefined]]);
});

test('Individual removal cancels one person across a series, preserves others and promotes released sessions', async () => {
  const f = fixture('EventRegistration');
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  const registration = Object.assign(savedRegistration(), { ERScope: 'series', ERSeatCount: 2 });
  const attendees = [savedAttendee(11, 2, 20), savedAttendee(12, 2, 21), savedAttendee(13, 3, 20), savedAttendee(14, 3, 21)];
  const released = [], promotions = [], notifications = [];
  service.getCurrentUser = async () => ({ id: 1 });
  service.eventAssignments = async () => [];
  service.registrationState = async () => ({ registration: Object.assign({}, registration), etag: '"5"' });
  service.getAttendees = async () => attendees.map(row => Object.assign({}, row));
  service.releaseAttendeeSlots = async rows => { released.push(...rows.map(row => row.Id)); return []; };
  service.setAttendeeStatuses = async (rows, status) => rows.forEach(row => { attendees.find(saved => saved.Id === row.Id).ERStatus = status; });
  service.updateItem = async (key, id, fields, etag) => { assert.equal(etag, '"5"'); Object.assign(registration, fields); };
  service.promoteWaitlist = async id => { promotions.push(id); };
  service.createNotification = async type => { notifications.push(type); };
  await assert.rejects(service.removeAttendee(registration, attendees[0], { id: 99 }, false), /own registrations/);
  assert.deepEqual(released, []);
  await service.removeAttendee(registration, attendees[0], { id: 1 }, false);
  assert.deepEqual(released, [11, 12]);
  assert.equal(attendees[2].ERStatus, 'confirmed');
  assert.equal(registration.ERSeatCount, 1);
  assert.equal(registration.ERStatus, 'confirmed');
  assert.deepEqual(promotions, [20, 21]);
  assert.deepEqual(notifications, []);
  await service.removeAttendee(registration, attendees[2], { id: 1 }, false);
  assert.equal(registration.ERStatus, 'cancelled');
  assert.equal(registration.ERSeatCount, 0);
  assert.deepEqual(notifications, ['registrationCancelled']);
});

test('Removal never releases a seat that now belongs to another attendee', async () => {
  const f = fixture('EventRegistration');
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  let writes = 0;
  service.getRawItem = async () => ({ ERStatus: 'claimed', ERRegistrationId: 99, ERAttendeeId: 99, etag: '"9"' });
  service.updateItem = async () => { writes++; };
  const errors = await service.releaseAttendeeSlots([savedAttendee()]);
  assert.equal(writes, 0);
  assert.match(errors[0], /ownership changed/);
});

test('Explicit waitlist registration skips confirmed-seat claims and rejects a full waitlist', async () => {
  const f = registrationFixture();
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  let full = false, cleaned = 0, waitlistQuery;
  service.assertNoDuplicates = async () => {};
  service.createItem = async () => savedRegistration();
  service.createPendingAttendees = async () => [savedAttendee()];
  service.getCurrentUser = async () => ({ id: 1 });
  service.getSessions = async () => f.c.state.sessions;
  service.getAttendeePolicy = async () => ({ id: 0, mode: 'open', etag: '' });
  service.getItem = async key => key === 'events' ? f.c.state.events[0] : { ERWaitlistCapacity: 1 };
  service.getRows = async (key, query) => { waitlistQuery = query; return full ? [{ Id: 99 }] : []; };
  service.claimAll = async () => { throw new Error('Confirmed-seat claims must not run for waitlist requests'); };
  service.setAttendeeStatuses = async () => {};
  service.updateItem = async () => {};
  service.createNotification = async () => {};
  service.deleteRegistrationArtifacts = async () => { cleaned++; };
  const request = { event: f.c.state.events[0], session: f.c.state.sessions[0], scope: 'perOccurrence',
    registrant: { id: 1 }, attendees: [{ id: 2 }], waitlistOnly: true };
  const result = await service.register(request);
  assert.equal(result.status, 'waitlisted');
  assert.match(waitlistQuery, /ERStatus eq 'pending'/);
  assert.match(waitlistQuery, /ERRegistrationId ne 2/);
  full = true;
  await assert.rejects(service.register(request), /waitlist does not have enough room/);
  assert.equal(cleaned, 1);
  service.claimAll = async () => { throw new Error('No seats remain'); };
  service.rollbackClaimsForRegistration = async () => [];
  await assert.rejects(service.register(Object.assign({}, request, { waitlistOnly: false })), /choose Add To Waitlist/);
  assert.equal(cleaned, 2);
});

test('Attendee queries follow SharePoint pagination instead of hiding later assigned users', async () => {
  const f = fixture('EventRegistration');
  const Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', {}, 'Test', false);
  const urls = [];
  service.rest.get = async url => {
    urls.push(url);
    return { data: urls.length === 1
      ? { value: [savedAttendee()], 'odata.nextLink': 'https://example.test/_api/next-page' }
      : { value: [savedAttendee(12, 3)] } };
  };
  const rows = await service.getAttendees(2);
  assert.equal(rows.length, 2);
  assert.match(decodeURIComponent(urls[0]), /ERRegistrationId eq 2/);
  assert.equal(urls[1], 'https://example.test/_api/next-page');
});

test('Personal views separate current work and history, include named attendees and retain completion summaries', () => {
  const f = registrationFixture(), c = f.c;
  c.state.loading = false;
  c.state.registrations = [Object.assign(savedRegistration(), { ERRegistrantId: 99 })];
  c.state.attendees = [savedAttendee(11, 1)];
  let tree = c.renderMyRegistrations();
  assert.match(f.markup(tree), /Design Workshop/);
  assert.match(f.markup(tree), /Booked for you/);
  assert.ok(!nodes(tree).some(node => node.type === 'button' && /Cancel|Remove/.test(node.props.title)));
  snapshots.push('<h2>Current Booked-For-You Registration</h2>' + f.markup(tree));
  c.state.sessions[0].EREnd = '2020-01-01';
  assert.doesNotMatch(f.markup(c.renderMyRegistrations()), /<strong>Design Workshop/);
  const selector = nodes(c.renderMyRegistrations()).find(node => node.type === 'select');
  selector.props.onChange({ target: { value: 'history' } });
  assert.match(f.markup(c.renderMyRegistrations()), /<strong>Design Workshop/);
  const assignment = (id, status, required = true) => ({ Id: id, EREventId: 10, ERPersonId: 1,
    ERRequired: required, ERProgress: status, EREvent: { Title: 'Training ' + id, ERCompleteBy: '2020-01-01' } });
  c.state.assignments = [assignment(1, 'submitted'), assignment(2, 'completed'), assignment(3, 'waived', false),
    Object.assign(assignment(4, 'completed'), { ERPersonId: 99 })];
  let html = f.markup(c.renderAssignments(false));
  assert.match(html, /Training 1/);
  assert.doesNotMatch(html, /<h4>Training 2/);
  assert.match(html, /1 \/ 2 \(50%\)/);
  assert.match(html, /Overdue/);
  assert.doesNotMatch(html, /Training 4/);
  snapshots.push('<h2>Current Training And Progress</h2>' + html);
  nodes(c.renderAssignments(false)).find(node => node.type === 'select' && node.props['aria-label'] === 'Training View')
    .props.onChange({ target: { value: 'history' } });
  html = f.markup(c.renderAssignments(false));
  assert.match(html, /<h4>Training 2/);
  assert.doesNotMatch(html, /<h4>Training 1/);
  assert.match(html, /Assignment History/);
  snapshots.push('<h2>Training History</h2>' + html);
});

test('Dashboard filters drive matching detail/export rows, correct series metrics and visible invalid-date errors', () => {
  const f = registrationFixture(), c = f.c;
  c.state.loading = false;
  c.state.organizer = true;
  c.state.loadedOn = new Date().toISOString();
  c.state.sessions.push(Object.assign({}, c.state.sessions[0], { Id: 21 }));
  c.state.availability['20'].claimed = 1;
  c.state.availability['21'] = { claimed: 1 };
  c.state.registrations = [Object.assign(savedRegistration(), { ERScope: 'series' })];
  c.state.attendees = [savedAttendee(11, 1, 20), savedAttendee(12, 1, 21)];
  c.state.assignments = [{ Id: 1, EREventId: 10, ERPersonId: 1, ERRequired: true, ERProgress: 'completed',
    EREvent: { Title: 'Design Workshop' } }];
  const data = f.load('helpers\\reporting.ts').filterReport(c.state.assignments, c.state.registrations,
    c.state.attendees, c.state.sessions, c.state.reportFilter);
  const metrics = Object.fromEntries(c.dashboardMetrics(data).map(row => [row.label, row.value]));
  assert.equal(metrics.Bookings, '1');
  assert.equal(metrics['Distinct Named Attendees'], '1');
  assert.equal(metrics['Confirmed Seat Occurrences'], '2');
  assert.equal(metrics['Session Occupancy (All Bookings)'], '2 / 2 (100%)');
  let tree = c.renderDashboard();
  assert.match(f.markup(tree), /Overall Completed/);
  snapshots.push('<h2>Organizer Dashboard</h2>' + f.markup(tree));
  let exported;
  c.downloadRows = (name, rows) => { exported = { name, rows: json(rows) }; };
  nodes(tree).find(node => node.type === 'button' && node.props.title === 'Download Dashboard CSV').props.onClick();
  assert.equal(exported.rows.filter(row => row[0] === 'Attendance').length, 2);
  assert.equal(exported.rows.filter(row => row[0] === 'Registration').length, 1);
  nodes(tree).find(node => node.type === 'select' && node.props['aria-label'] === 'Training Status')
    .props.onChange({ target: { value: 'submitted' } });
  tree = c.renderDashboard();
  nodes(tree).find(node => node.type === 'button').props.onClick();
  assert.equal(exported.rows.filter(row => row[0] === 'Training').length, 0);
  assert.equal(exported.rows.filter(row => row[0] === 'Attendance').length, 2);
  c.state.error = 'Refresh failed';
  assert.match(f.markup(c.renderDashboard()), /previously loaded figures/);
  c.state.reportFilter.from = '2026-12-31';
  c.state.reportFilter.to = '2026-01-01';
  assert.match(f.markup(c.renderDashboard()), /role="alert"/);
  assert.doesNotMatch(f.markup(c.renderDashboard()), /Download Dashboard CSV/);
  c.props.displayMode = 'catalog';
  assert.match(f.markup(c.renderDashboard()), /Organizer access is required/);
  c.props.displayMode = 'organizer';
  c.state.reportFilter.from = c.state.reportFilter.to = '';
  c.state.assignments = c.state.registrations = c.state.attendees = c.state.sessions = [];
  assert.match(f.markup(c.renderDashboard()), /0 \/ 0 \(N\/A\)/);
});

test('Setup guidance distinguishes organization People Picker from restricted roster and explains empty training selection', () => {
  const f = registrationFixture(), c = f.c;
  assert.match(f.markup(c.renderAssignments(true)), /Enable Training and Completion Tracking/);
  assert.match(f.markup(c.renderEventsAdmin()), /Enable Training and Completion Tracking/);
  assert.match(f.markup(c.renderAttendeePicker(1, false, undefined, true)), /People need not have visited this site/);
  c.state.policy = { mode: 'restricted' };
  c.state.attendeeSearch = 'Nobody';
  assert.match(f.markup(c.renderAttendeePicker(1)), /No matching active eligible attendees found/);
  assert.doesNotMatch(f.markup(c.renderAttendeePicker(1)), /People need not have visited/);
  assert.match(f.markup(c.renderAttendeePicker(1, false, undefined, true)), /Search Your Organization/);
  assert.match(f.markup(c.renderRegistrationsAdmin(false)), /Registrations and Named Attendees/);
  assert.match(f.markup(c.renderRegistrationsAdmin(false)), /No Registrations Found/);
  snapshots.push('<h2>Training Setup Guidance</h2>' + f.markup(c.renderAssignments(true)));
});

test.after(() => {
  if (process.env.UI_IMPROVEMENTS_HTML) {
    const css = ['Calendar', 'EventRegistration'].map(project => {
      const folder = project === 'Calendar' ? 'calendar' : 'eventRegistration';
      return fs.readFileSync(path.join(__dirname, '..', project, 'lib', 'webparts', folder, 'components', project + '.module.css'), 'utf8');
    }).join('\n');
    fs.writeFileSync(process.env.UI_IMPROVEMENTS_HTML, '<!doctype html><html><head><meta charset="utf-8">' +
      '<style>' + css + 'body{font:16px Segoe UI;padding:24px}' +
      '.calendar-snapshot [role=presentation]{position:static;background:white;padding:0}' +
      '.calendar-snapshot [role=dialog]{position:relative;max-height:none;min-height:0}iframe{height:120px!important}' +
      'select,input{font:inherit;margin:5px;padding:5px}</style>' +
      '</head><body>' + snapshots.join('<hr>') + '</body></html>');
  }
});

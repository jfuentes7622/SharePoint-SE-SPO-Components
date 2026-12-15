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
  const frameUrl = new URL(nodes(dialog).find(node => node.type === 'iframe').props.src);
  assert.equal(frameUrl.searchParams.get('IsDlg'), '1');
  frameUrl.searchParams.delete('IsDlg');
  assert.equal(frameUrl.href, url);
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
  service.getItem = async key => { assert.equal(key, 'events'); return { Id: registration.EREventId }; };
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
  nodes(c.renderAssignments(false)).find(node => node.type === 'select' && node.props['aria-label'] === 'Assignment View')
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
  nodes(tree).find(node => node.type === 'select' && node.props['aria-label'] === 'Completion Status')
    .props.onChange({ target: { value: 'submitted' } });
  tree = c.renderDashboard();
  nodes(tree).find(node => node.type === 'button').props.onClick();
  assert.equal(exported.rows.filter(row => row[0] === 'Assignment').length, 0);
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
  assert.match(f.markup(c.renderAssignments(true)), /Enable Completion Tracking/);
  assert.match(f.markup(c.renderEventsAdmin()), /Enable Completion Tracking/);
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

test('Plan items render as configurable compact rows with typed durations and icon-only actions', () => {
  const f = fixture('EventRegistration');
  const Registration = f.load('components\\EventRegistration.tsx').default;
  const Planning = f.load('components\\PlanningPanel.tsx').default;
  const commands = new Registration({ buttonDisplayMode: 'text' });
  const c = f.synchronous(new Planning({
    webUrl: 'https://example.test', prefix: 'Training', diagnostics: false, organizerGroupId: 0, ownerGroupId: 0,
    organizer: true, user: { id: 1 }, people: [], selectedPeople: [], singular: 'Event', plural: 'Events',
    childSingular: 'Course', childPlural: 'Courses',
    command: (label, icon, action, disabled, iconOnly) =>
      commands.commandButton(label, icon, action, disabled, false, false, iconOnly)
  }));
  c.state.draft.subjects[0].title = 'Safety';
  let tree = c.renderPlans();
  let all = nodes(tree);
  assert.equal(all.filter(n => n.type === 'fieldset').length, 0);
  assert.equal(all.find(n => n.type === 'h3').props.children, 'Courses');
  assert.deepEqual(all.filter(n => n.type === 'th').map(n => n.props.children),
    ['Key', 'Title', 'Days', 'Hours', 'Minutes', 'Location Details', 'Actions']);
  const row = all.find(n => n.type === 'tbody').props.children[0];
  assert.equal(nodes(row).filter(n => n.type === 'td').length, 7);
  const durations = nodes(row).filter(n => n.type === 'input' && n.props.type === 'number');
  assert.equal(durations.length, 3);
  durations.forEach(n => {
    assert.equal(n.props.min, 0);
    assert.equal(n.props.step, 1);
    assert.equal(n.props.required, true);
  });
  const actions = nodes(row).filter(n => n.type === 'button');
  assert.deepEqual(actions.map(n => n.props['aria-label']), ['Move Up', 'Move Down', 'Remove Course']);
  actions.forEach(n => {
    assert.equal(n.props.title, n.props['aria-label']);
    assert.ok(nodes(n).find(child => child.type === 'i' && child.props['aria-hidden'] === 'true'));
    assert.ok(nodes(n).find(child => child.type === 'span' && child.props.className === f.classes.visuallyHidden));
  });
  assert.equal(actions[0].props.disabled, true);
  assert.equal(actions[1].props.disabled, true);
  const html = f.markup(tree);
  assert.ok(!html.includes('Subject Key') && !html.includes('Days 1') && !html.includes('<legend'));
  snapshots.push('<h2>Plan Editor Grid</h2><section id="plan-grid">' + html + '</section>');
  durations[0].props.onChange({ currentTarget: { value: '' } });
  assert.ok(Number.isNaN(c.state.draft.subjects[0].days));
  const { validateEventPlan, defaultPlanningSettings } = f.load('helpers\\planning.ts');
  c.state.draft.key = 'course-plan'; c.state.draft.title = 'Course Plan';
  assert.throws(() => validateEventPlan(c.state.draft, defaultPlanningSettings()), /nonnegative whole numbers/);
  durations[0].props.onChange({ currentTarget: { value: '-1' } });
  assert.throws(() => validateEventPlan(c.state.draft, defaultPlanningSettings()), /nonnegative whole numbers/);
  durations[0].props.onChange({ currentTarget: { value: '1.5' } });
  assert.throws(() => validateEventPlan(c.state.draft, defaultPlanningSettings()), /nonnegative whole numbers/);
  durations[0].props.onChange({ currentTarget: { value: '0' } });
  durations[1].props.onChange({ currentTarget: { value: '0' } });
  assert.throws(() => validateEventPlan(c.state.draft, defaultPlanningSettings()), /positive duration/);
  durations[2].props.onChange({ currentTarget: { value: '30' } });
  assert.doesNotThrow(() => validateEventPlan(c.state.draft, defaultPlanningSettings()));
  all.find(n => n.type === 'button' && n.props['aria-label'] === 'Add Course').props.onClick();
  assert.equal(c.state.draft.subjects.length, 2);
  c.editSubject(1, { title: 'Practice' });
  c.moveSubject(1, -1);
  assert.equal(c.state.draft.subjects[0].title, 'Practice');
  assert.deepEqual(json(c.state.draft.subjects.map(s => s.order)), [1, 2]);
  all = nodes(c.renderPlans());
  nodes(all.find(n => n.type === 'tbody').props.children[0])
    .find(n => n.type === 'button' && n.props['aria-label'] === 'Remove Course').props.onClick();
  assert.equal(c.state.draft.subjects.length, 1);
  assert.equal(c.state.draft.subjects[0].title, 'Safety');
  assert.equal(c.state.draft.subjects[0].order, 1);
  c.props = Object.assign({}, c.props, { childSingular: undefined, childPlural: undefined });
  assert.ok(f.markup(c.renderPlans()).includes('Add Subject'));
});

test('Plans and global settings have separate top-level entry points with organizer-only editing', async () => {
  const f = registrationFixture();
  const c = f.c;
  c.props.displayMode = 'combined';
  c.state.initialized = true; c.state.loading = false; c.state.organizer = true;
  let tree = c.render();
  const header = nodes(tree).find(n => n.props && n.props.className === f.classes.header);
  assert.deepEqual(nodes(header).filter(n => n.type === 'button').map(n => n.props['aria-label']), ['Global Settings', 'Refresh']);
  const nav = nodes(tree).find(n => n.props && n.props['aria-label'] === 'Main Views');
  const plans = nodes(nav).find(n => n.type === 'button' && n.props['aria-label'] === 'Plans');
  assert.ok(plans);
  snapshots.push('<h2>Global Header And Main Navigation</h2>' + f.markup(header) + f.markup(nav));
  plans.props.onClick();
  tree = c.render();
  const panel = nodes(tree).find(n => typeof n.type === 'function' && n.props.settingsOnly === false);
  assert.equal(panel.props.organizer, true);
  assert.equal(panel.props.recordsOnly, false);
  assert.ok(!f.markup(tree).includes('Plans / Global Settings'));
  c.state.participantTab = 'records';
  const records = nodes(c.render()).find(n => typeof n.type === 'function' && n.props.recordsOnly);
  assert.equal(records.props.organizer, true, 'organizers retain transcript management rights');
  c.state.settingsVisible = true;
  const modal = nodes(c.render()).find(n => typeof n.type === 'function' && n.props.title === 'Global Settings');
  const settings = modal.props.children;
  const editor = f.synchronous(new settings.type(settings.props));
  const calls = [];
  editor.service.settings = async () => { calls.push('calendar'); return undefined; };
  editor.service.records = async () => { throw new Error('Settings must not depend on plan or participant records'); };
  await editor.load();
  assert.deepEqual(calls, ['calendar']);
  assert.ok(!nodes(editor.render()).some(n => n.type === 'button' && n.props['aria-label'] === 'Plans'));
  settings.props.onBusyChange(true);
  modal.props.onClose();
  assert.equal(c.state.settingsVisible, false);
  const disabledEntry = nodes(c.render()).find(n => n.type === 'button' && n.props['aria-label'] === 'Global Settings');
  assert.equal(disabledEntry.props.disabled, true);
  settings.props.onBusyChange(false);
  settings.props.onSettingsSaved();
  assert.equal(c.state.settingsVersion, 1);
  c.state.organizer = false;
  assert.ok(!nodes(c.render()).some(n => n.type === 'button' && ['Plans', 'Global Settings'].includes(n.props['aria-label'])));
});

test('Global settings uses numbered edit grids, property-driven commands and a separate Cancel/Save footer', () => {
  const f = registrationFixture();
  const c = f.c;
  c.state.initialized = true; c.state.organizer = true; c.state.settingsVisible = true;
  for (const mode of ['text', 'iconText', 'icon']) {
    c.props.buttonDisplayMode = mode;
    const modal = nodes(c.render()).find(n => typeof n.type === 'function' && n.props.title === 'Global Settings');
    const panel = modal.props.children;
    const editor = f.synchronous(new panel.type(panel.props));
    if (mode === 'iconText') {
      snapshots.push('<h2>Global Settings: Full Holiday Year</h2><section id="full-settings-preview"><div class="'
        + f.classes.eventRegistration + '">' + f.markup(editor.renderSettings()) + '</div></section>');
    }
    editor.state.settings.exclusions = [{ date: '2027-01-01', title: 'Holiday' }, { date: '2027-01-02', title: 'Closure' }];
    const tree = editor.renderSettings();
    const tables = nodes(tree).filter(n => n.type === 'table');
    assert.equal(tables.length, 2);
    assert.deepEqual(tables.map(t => nodes(t).filter(n => n.type === 'thead')
      .flatMap(n => nodes(n).filter(cell => cell.type === 'th').map(cell => cell.props.children))),
    [['No.', 'Name', 'Start', 'End', 'Actions'], ['No.', 'Date', 'Name', 'Actions']]);
    const rows = nodes(tables[1]).filter(n => n.type === 'tr').slice(1);
    assert.deepEqual(rows.map(row => nodes(row).find(n => n.type === 'th').props.children), [1, 2]);
    nodes(rows[1]).find(n => n.type === 'input' && n.props.type === 'text').props.onChange({ currentTarget: { value: 'Family Day' } });
    assert.equal(editor.state.settings.exclusions[1].title, 'Family Day');
    nodes(editor.renderSettings()).find(n => n.type === 'button' && n.props['aria-label'] === 'Remove Excluded Date').props.onClick();
    assert.equal(editor.state.settings.exclusions.length, 1);
    assert.equal(editor.state.settings.exclusions[0].title, 'Family Day');
    const footer = nodes(tree).find(n => n.type === 'footer');
    const commands = nodes(footer).filter(n => n.type === 'button');
    assert.deepEqual(commands.map(n => n.props['aria-label']), ['Cancel', 'Save Global Settings']);
    for (const command of nodes(tree).filter(n => n.type === 'button')) {
      const icon = nodes(command).find(n => n.type === 'i');
      assert.equal(!!icon, mode !== 'text', command.props['aria-label'] + ' follows ' + mode);
      if (mode !== 'text') {
        assert.equal(nodes(command).find(n => n.type === 'span' && n.props.children === command.props['aria-label'])
          .props.className === f.classes.visuallyHidden, mode === 'icon');
      }
    }
    const html = f.markup(tree);
    for (const table of tables) {
      for (const label of nodes(table).filter(n => n.type === 'label')) {
        assert.equal(nodes(label).find(n => n.type === 'span').props.className, f.classes.visuallyHidden);
      }
    }
    snapshots.push('<h2>Global Settings: ' + mode + '</h2><section class="settings-preview" data-mode="' + mode
      + '"><div class="' + f.classes.eventRegistration + '">' + html + '</div></section>');
    let saves = 0;
    editor.service.saveSettings = async () => { saves++; };
    commands[0].props.onClick();
    assert.equal(c.state.settingsVisible, false);
    assert.equal(saves, 0, 'Cancel never saves the edited draft');
    c.state.settingsVisible = true;
  }
});

test('Holiday year rejects blank, past, fractional and out-of-range values before adding exclusions', () => {
  const f = registrationFixture();
  const panel = f.c.renderPlanning(true, true);
  const editor = f.synchronous(new panel.type(panel.props));
  const { addHolidayYear, defaultPlanningSettings } = f.load('helpers\\planning.ts');
  const current = new Date().getFullYear();
  const input = nodes(editor.renderSettings()).find(n => n.type === 'input' && n.props['aria-label'] === 'Holiday Year');
  assert.equal(input.props.min, current);
  assert.equal(input.props.max, 9998);
  assert.equal(input.props.step, 1);
  for (const value of ['', String(current - 1), String(current + 0.5), '10000', 'Infinity']) {
    input.props.onChange({ currentTarget: { value } });
    const tree = editor.renderSettings();
    assert.equal(nodes(tree).find(n => n.type === 'button' && n.props['aria-label'] === 'Add Federal Holiday Year').props.disabled, true);
    assert.ok(nodes(tree).some(n => n.props && n.props.role === 'alert'));
    assert.throws(() => addHolidayYear(defaultPlanningSettings(), editor.state.holidayYear), /whole holiday year/);
  }
  for (const value of [current, current + 1, 9998]) {
    input.props.onChange({ currentTarget: { value: String(value) } });
    assert.equal(nodes(editor.renderSettings()).find(n => n.type === 'button' && n.props['aria-label'] === 'Add Federal Holiday Year').props.disabled, false);
    assert.ok(addHolidayYear(defaultPlanningSettings(), value).exclusions.length > 0);
  }
  const historical = defaultPlanningSettings();
  historical.holidayYears = [current - 1];
  historical.exclusions = [{ date: (current - 1) + '-01-01', title: 'Saved Holiday' }];
  assert.equal(addHolidayYear(historical, current).exclusions[0].title, 'Saved Holiday');
});

test('Timezone dropdown includes worldwide ICU zones, UTC, browser detection and saved aliases', () => {
  const f = registrationFixture();
  const panel = f.c.renderPlanning(true, true);
  const editor = f.synchronous(new panel.type(panel.props));
  editor.state.settings.timezone = 'US/Eastern';
  const select = nodes(editor.renderSettings()).find(n => n.type === 'select' && n.props['aria-label'] === 'Timezone');
  assert.equal(select.props.value, 'US/Eastern');
  const values = nodes(select).filter(n => n.type === 'option').map(n => n.props.value);
  for (const zone of ['', 'UTC', 'US/Eastern'].concat(Intl.supportedValuesOf('timeZone'))) {
    assert.ok(values.includes(zone), 'Timezone can be selected: ' + zone);
  }
  select.props.onChange({ currentTarget: { value: 'Pacific/Auckland' } });
  assert.equal(editor.state.settings.timezone, 'Pacific/Auckland');
  select.props.onChange({ currentTarget: { value: '' } });
  assert.equal(editor.state.settings.timezone, '');
});

test('Dismissing global settings lets an in-flight save finish once without reloading the dismissed panel', async () => {
  const f = registrationFixture();
  const c = f.c;
  c.state.initialized = true; c.state.organizer = true; c.state.settingsVisible = true;
  const modal = nodes(c.render()).find(n => typeof n.type === 'function' && n.props.title === 'Global Settings');
  const settings = modal.props.children;
  const editor = f.synchronous(new settings.type(settings.props));
  let release;
  const pending = new Promise(resolve => { release = resolve; });
  let finished;
  const completion = new Promise(resolve => { finished = resolve; });
  const busy = [];
  editor.props = Object.assign({}, editor.props, {
    onBusyChange(value) { busy.push(value); settings.props.onBusyChange(value); if (!value) { finished(); } }
  });
  let saves = 0;
  let reloads = 0;
  editor.service.saveSettings = async () => { saves++; await pending; };
  editor.load = async () => { reloads++; };
  nodes(editor.renderSettings()).find(n => n.type === 'button' && n.props['aria-label'] === 'Save Global Settings').props.onClick();
  assert.equal(c.state.settingsBusy, true);
  modal.props.onClose();
  editor.componentWillUnmount();
  assert.equal(c.state.settingsVisible, false);
  assert.equal(saves, 1);
  release();
  await completion;
  assert.equal(saves, 1);
  assert.equal(reloads, 0);
  assert.equal(c.state.settingsVersion, 1);
  assert.equal(c.state.settingsBusy, false);
  assert.deepEqual(busy, [true, false]);
});

test('Regular event review uses the shared calendar for every occurrence and occupied local date', async () => {
  const f = registrationFixture();
  const service = f.c.service;
  const { defaultPlanningSettings } = f.load('helpers\\planning.ts');
  const settings = defaultPlanningSettings();
  settings.timezone = 'America/Los_Angeles';
  settings.exclusions = [{ date: '2027-01-18', title: 'Martin Luther King Jr. Day' }];
  service.getRows = async key => {
    assert.equal(key, 'planningSettings');
    return [{ ERJson: JSON.stringify(settings) }];
  };
  const draft = Object.assign({}, f.c.state.draft, {
    title: 'Regular Training', firstStart: '2027-01-15T23:00', firstEnd: '2027-01-16T00:00',
    recurrenceType: 'none', recurrenceUntil: '', registrationOpen: '', registrationClose: ''
  });
  let review = await service.reviewEventSchedule(draft);
  assert.deepEqual(json(review.warnings), [], 'exclusive midnight end does not include Saturday');
  assert.equal(review.draft.firstStart, '2027-01-16T07:00:00.000Z', 'review uses configured local date, not UTC date');
  assert.equal(draft.firstStart, '2027-01-15T23:00', 'review never mutates the editable draft');
  draft.firstStart = '2027-01-15T09:00'; draft.firstEnd = '2027-01-18T10:00';
  review = await service.reviewEventSchedule(draft);
  assert.equal(review.warnings.length, 3);
  assert.match(review.warnings.join('\n'), /2027-01-16 \(Saturday\)/);
  assert.match(review.warnings.join('\n'), /2027-01-17 \(Sunday\)/);
  assert.match(review.warnings.join('\n'), /2027-01-18 is excluded: Martin Luther King Jr. Day/);
  draft.firstEnd = '2027-01-15T10:00'; draft.recurrenceType = 'daily'; draft.recurrenceUntil = '2027-01-18T09:00';
  review = await service.reviewEventSchedule(draft);
  assert.equal(review.warnings.length, 3, 'later recurring occurrences are reviewed, not just the first');
  settings.weekdays.push(6);
  review = await service.reviewEventSchedule(draft);
  assert.equal(review.warnings.length, 2, 'configured working Saturdays are not treated as weekends');
  draft.timing = 'anytime'; draft.completeBy = '2027-01-18T09:00';
  review = await service.reviewEventSchedule(draft);
  assert.equal(review.warnings.length, 0, 'anytime deadlines do not reserve calendar dates');
  service.getRows = async () => { throw new Error('Calendar unavailable'); };
  await assert.rejects(() => service.reviewEventSchedule(draft), /Calendar unavailable/);
});

test('Schedule warnings prevent writes until explicit current-calendar confirmation and never replay a save', async () => {
  const f = registrationFixture();
  const c = f.c;
  const { defaultPlanningSettings } = f.load('helpers\\planning.ts');
  const settings = defaultPlanningSettings(); settings.timezone = 'UTC';
  c.service.getGlobalSettings = async () => settings;
  c.state.loading = false;
  Object.assign(c.state.draft, { title: 'Weekend Training', firstStart: '2027-01-16T08:00',
    firstEnd: '2027-01-16T09:00', recurrenceUntil: '', registrationOpen: '', registrationClose: '' });
  const writes = [];
  c.service.saveEvent = async draft => { writes.push(draft); return { Id: 90, Title: draft.title }; };
  c.service.generateSessionsForEvent = async () => ({ created: 1, existing: 0 });
  c.publishCompletedOperation = async () => ({ errors: [] });
  c.reload = async () => { c.setState({ loading: false }); };
  await c.saveEvent();
  assert.equal(writes.length, 0);
  assert.equal(c.state.pendingSchedule.warnings.length, 1);
  const modal = nodes(c.render()).find(n => typeof n.type === 'function' && n.props.title === 'Schedule Warnings');
  snapshots.push('<h2>Schedule Conflict Confirmation</h2>' + f.markup(f.React.createElement('div', {}, modal.props.children)));
  modal.props.onClose();
  assert.equal(c.state.pendingSchedule, undefined);
  assert.equal(writes.length, 0);
  await c.saveEvent();
  const stale = c.state.pendingSchedule;
  settings.exclusions.push({ date: '2027-01-16', title: 'Family Day' });
  await c.saveEvent(stale);
  assert.equal(writes.length, 0);
  assert.equal(c.state.pendingSchedule.warnings.length, 2, 'changed calendar requires renewed consent');
  const approved = c.state.pendingSchedule;
  const first = c.saveEvent(approved);
  const duplicate = c.saveEvent(approved);
  await Promise.all([first, duplicate]);
  assert.equal(writes.length, 1);
  assert.equal(writes[0].firstStart, '2027-01-16T08:00:00.000Z');
  assert.equal(c.state.pendingSchedule, undefined);
  Object.assign(c.state.draft, { title: 'Weekday Training', firstStart: '2027-01-19T08:00',
    firstEnd: '2027-01-19T09:00', recurrenceUntil: '', registrationOpen: '', registrationClose: '' });
  await c.saveEvent();
  assert.equal(writes.length, 2, 'nonconflicting events save normally');
  c.service.getGlobalSettings = async () => { throw new Error('Calendar permission denied'); };
  await c.saveEvent();
  assert.equal(writes.length, 2);
  assert.match(c.state.error, /Calendar permission denied/);
});

test('Global dialogs mount outside the control, trap focus, close with Escape and restore focus without an icon font', () => {
  const f = fixture('EventRegistration');
  const previousWindow = global.window;
  const previousDocument = global.document;
  global.window = f.window; global.document = f.document;
  const ReactDOM = require('../EventRegistration/node_modules/react-dom');
  const Dialog = f.load('components\\RegistrationDialog.tsx').default;
  const trigger = f.document.createElement('button');
  const container = f.document.createElement('div');
  f.document.body.appendChild(trigger); f.document.body.appendChild(container);
  trigger.focus();
  let closed = 0;
  try {
    ReactDOM.render(f.React.createElement(Dialog, { title: 'Global Settings', help: 'Shared Calendar Settings',
      onClose: () => { closed++; } }, f.React.createElement('input', { 'aria-label': 'Timezone' })), container);
    const dialog = f.document.querySelector('[role="dialog"]');
    assert.ok(dialog && !container.contains(dialog), 'body-mounted modal escapes clipped web-part containers');
    assert.equal(dialog.getAttribute('aria-modal'), 'true');
    assert.ok(f.document.activeElement === dialog, 'dialog receives initial focus');
    const close = dialog.querySelector('button[aria-label="Close"]');
    const icon = close.getElementsByTagNameNS('http://www.w3.org/2000/svg', 'svg')[0];
    assert.ok(icon && icon.getElementsByTagNameNS('http://www.w3.org/2000/svg', 'path').length,
      'close icon does not depend on Fabric font: ' + close.outerHTML);
    assert.equal(close.querySelector('i'), null);
    const input = dialog.querySelector('input');
    [close, input].forEach(element => { element.getClientRects = () => [{}]; });
    const tab = new f.window.KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true });
    input.focus(); input.dispatchEvent(tab);
    assert.ok(f.document.activeElement === close, 'Tab wraps to the close button');
    const backTab = new f.window.KeyboardEvent('keydown', { key: 'Tab', shiftKey: true, bubbles: true, cancelable: true });
    close.dispatchEvent(backTab);
    assert.ok(f.document.activeElement === input, 'Shift+Tab wraps to the last input');
    trigger.focus();
    assert.ok(f.document.activeElement === dialog, 'focus cannot escape the modal');
    dialog.dispatchEvent(new f.window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    assert.equal(closed, 1);
    close.click(); assert.equal(closed, 2);
    snapshots.push('<h2>Global Settings Dialog Chrome</h2>' + dialog.outerHTML.replace('data-er-dialog="true"', 'data-preview-dialog="true"'));
    ReactDOM.unmountComponentAtNode(container);
    assert.ok(f.document.activeElement === trigger, 'closing restores focus to the trigger');
    assert.equal(f.document.querySelector('[role="dialog"]'), null);
    assert.ok(!f.document.body.classList.contains(f.classes.dialogOpen));
  } finally {
    ReactDOM.unmountComponentAtNode(container);
    global.window = previousWindow; global.document = previousDocument;
  }
});

function planningFixture(properties = {}) {
  const f = registrationFixture(), Planning = f.load('components\\PlanningPanel.tsx').default;
  const c = f.synchronous(new Planning(Object.assign({
    webUrl: 'https://example.test', prefix: 'Test', diagnostics: false, organizerGroupId: 77, ownerGroupId: 88,
    organizer: true, user: f.c.state.user, people: [], selectedPeople: [], singular: 'Event', plural: 'Events',
    personPicker: (label, id) => f.React.createElement('span', null, label + ': Selected Person ' + id),
    command: (label, icon, action, disabled, iconOnly) => f.c.commandButton(label, icon, action, disabled, false, false, iconOnly)
  }, properties)));
  return Object.assign(f, { panel: c });
}

test('Single-person picker loads only the saved identity, debounces search and rejects stale resolutions', async () => {
  const f = registrationFixture(), Picker = f.load('components\\PersonPicker.tsx').default;
  const loaded = [], chosen = [];
  let resolveSearch, resolveSelection;
  const c = f.synchronous(new Picker({ label: 'Overall Owner', value: 7,
    command: (...args) => f.c.commandButton(...args),
    onChange: person => chosen.push(person.id),
    service: { getPerson: async id => { loaded.push(id); return { id, title: 'Saved Owner' }; },
      searchPeople: query => new Promise(resolve => { resolveSearch = resolve; }),
      resolvePerson: person => new Promise(resolve => { resolveSelection = resolve; }) }
  }));
  c.componentDidMount(); await new Promise(setImmediate);
  assert.deepEqual(loaded, [7]);
  assert.match(f.markup(c.render()), /Saved Owner/);
  c.search('Al'); c.search('Alex'); assert.equal(f.timers.size, 1);
  f.flushTimers();
  c.search('Be'); resolveSearch([{ id: 0, title: 'Stale', loginName: 'stale' }]);
  await new Promise(setImmediate); assert.equal(c.state.results.length, 0);
  f.flushTimers(); resolveSearch([{ id: 0, title: 'Bea', loginName: 'bea' }]);
  await new Promise(setImmediate);
  nodes(c.render()).find(node => node.type === 'button').props.onClick();
  assert.deepEqual(chosen, []);
  c.props = Object.assign({}, c.props, { value: 8, person: { id: 8, title: 'Next Owner' } });
  c.componentDidUpdate({ value: 7, service: c.props.service });
  resolveSelection({ id: 9, title: 'Bea' }); await new Promise(setImmediate);
  assert.deepEqual(chosen, []); assert.equal(c.state.selected.id, 8);
  c.props.service.resolvePerson = async () => { throw new Error('Account resolution failed'); };
  c.select({ id: 0, loginName: 'bea' }); await new Promise(setImmediate);
  assert.match(f.markup(c.render()), /role="alert".*Account resolution failed/);
  c.props.service.resolvePerson = async () => ({ id: 9, title: 'Bea' });
  c.select({ id: 0, loginName: 'bea' }); await new Promise(setImmediate);
  assert.deepEqual(chosen, [9]);
  c.props = Object.assign({}, c.props, { value: 9 }); f.c.props.buttonDisplayMode = 'iconAndText';
  c.state.query = 'Be'; c.state.results = [{ id: 0, title: 'Bea Example', email: 'bea@example.test', loginName: 'bea' }];
  snapshots.push('<section id="single-owner-picker"><h2>Search And Pick An Owner</h2>' + f.markup(c.render()) + '</section>');
  c.search('Late'); f.flushTimers(); c.componentWillUnmount();
  resolveSearch([{ id: 0, title: 'Late' }]); await new Promise(setImmediate);
  assert.equal(c.state.results.length, 0);
});

test('Existing event actions use standard commands, retain user titles and expose neutral completion wording', () => {
  const f = registrationFixture(), c = f.c;
  c.state.loading = false; c.props.buttonDisplayMode = 'iconAndText';
  c.state.events[0].Title = 'Customer Training';
  const tree = c.renderEventsAdmin(), html = f.markup(tree);
  const edit = nodes(tree).find(node => node.type === 'button' && node.props.title === 'Edit');
  assert.ok(edit); assert.ok(!edit.props.className.includes(f.classes.secondary));
  assert.equal(nodes(edit).filter(node => node.type === 'i').length, 1);
  assert.ok(nodes(tree).some(node => node.props.className && node.props.className.includes(f.classes.existingEvent)));
  assert.match(html, /Customer Training/); assert.match(html, /Enable Completion Tracking/);
  assert.doesNotMatch(html, /Enable Training|Anytime Training/);
  snapshots.push('<section id="existing-events"><h2>Existing Event Actions</h2>' + html + '</section>');
});

test('New Plan resets authoring while generation keys are automatic, editable and stable across retries', () => {
  const f = planningFixture(), c = f.panel;
  const plan = Object.assign({}, json(c.state.draft), { key: 'workshop', title: 'Workshop Plan', revision: 2 });
  c.state.plans = [plan];
  nodes(c.renderPlans()).find(node => node.type === 'select').props.onChange({ currentTarget: { value: 'workshop' } });
  const initial = c.state.generationKey;
  assert.match(initial, /^workshop-.+/); assert.match(f.markup(c.renderPlans()), /Save Plan Revision/);
  const generation = c.renderGeneration();
  assert.match(f.markup(generation), /Overall Owner: Selected Person 1/);
  nodes(generation).find(node => node.type === 'input' && node.props['aria-label'] === 'Generation Key')
    .props.onChange({ currentTarget: { value: 'my-occurrence' } });
  c.renderGeneration(); assert.equal(c.state.generationKey, 'my-occurrence');
  nodes(c.render()).find(node => node.type === 'button' && node.props.title === 'Generate Events').props.onClick();
  assert.equal(c.state.generationKey, 'my-occurrence');
  nodes(c.renderGeneration()).find(node => node.type === 'select').props.onChange({ currentTarget: { value: 'workshop' } });
  assert.notEqual(c.state.generationKey, initial);
  c.state.owners = { subject: 99 }; c.state.preview = { warnings: [], subjects: [] }; c.state.reviewed = true;
  nodes(c.renderPlans()).find(node => node.type === 'button' && node.props.title === 'New Plan').props.onClick();
  assert.equal(c.state.draft.revision, 0); assert.equal(c.state.draft.key, '');
  assert.equal(c.state.generationKey, ''); assert.deepEqual(json(c.state.owners), {});
  assert.equal(c.state.preview, undefined); assert.equal(c.state.reviewed, false);
  assert.match(f.markup(c.renderPlans()), /Create Plan/);
  assert.doesNotMatch(f.markup(c.render()), /My Assigned Events \/ Transcripts/);
});

test('Owner records exclude unowned participant records and keep authoring data out of owner mode', async () => {
  const f = planningFixture({ organizer: false, recordsOnly: true, ownerOnly: true }), c = f.panel;
  const row = (id, ownerIds) => ({ Id: id, value: { person: { id: 1, title: 'Attendee' },
    ownerIds, eventId: id, eventTitle: 'Event ' + id, runKey: 'Occurrence', subjectKey: 'child',
    membership: 'confirmed', attendance: 'Not Recorded', scheduled: [], completed: false, completedOn: '',
    pendingActions: [], history: [], planTitle: 'Workshop', revision: 1 } });
  c.service.isOwnerRole = async () => true;
  c.service.ownedEvents = async () => [{ Id: 10, Title: 'Event 10', ERStatus: 'open', ERTiming: 'scheduled' }];
  c.service.records = async key => { assert.equal(key, 'participation'); return [row(10, [1]), row(11, [2])]; };
  c.service.settings = c.service.mapping = async () => { throw new Error('Owner view must not load authoring data'); };
  await c.load();
  assert.deepEqual(json(c.filteredRecords()).map(record => record.Id), [10]);
  let html = f.markup(c.render());
  assert.match(html, /My Events Dashboard/);
  assert.doesNotMatch(html, /Overall Cohort Additions/);
  nodes(c.render()).find(node => node.type === 'button' && node.props.title === 'Attendance').props.onClick();
  html = f.markup(c.render());
  assert.match(html, /Take Attendance And Record Completion/); assert.match(html, /Save Attendance \/ Completion/);
  assert.doesNotMatch(html, /Event 11|Create Plan|Planning Storage Access/);
  snapshots.push('<section id="owner-records">' + html + '</section>');
  const main = f.c; main.props.displayMode = 'owner'; main.props.ownerGroupId = 88;
  main.service.getAssignments = async (organizer, group) => { assert.equal(organizer, false); assert.equal(group, 88); return []; };
  main.service.getEvents = async () => { throw new Error('Owner reload must not request the organizer catalog'); };
  await main.reload();
  assert.equal(main.state.initialized, true); assert.equal(main.canManage(), false);
  assert.match(f.markup(main.renderMainNavigation()), /My Owned Events/);
  assert.doesNotMatch(f.markup(main.renderMainNavigation()), /Plans|My Assigned Events/);
});

function ownerParticipation(id, changes = {}) {
  return { Id: id, key: 'record-' + id, etag: '"3"', value: Object.assign({
    person: { id: id + 20, title: 'Person ' + id }, ownerIds: [1], eventId: 10, eventTitle: 'Workshop',
    runKey: 'January Workshop', subjectKey: 'child', membership: 'confirmed', attendance: 'Not Recorded',
    scheduled: [{ start: '2026-12-01T13:00:00Z', end: '2026-12-01T14:00:00Z' }],
    completed: false, completedOn: '', pendingActions: [], history: [], planTitle: 'Workshop Plan',
    revision: 1, childManagement: false
  }, changes) };
}

test('Owner dashboard counts scoped attendance places without double-counting parents and marks unsynced data unavailable', () => {
  const f = planningFixture({ organizer: false, recordsOnly: true, ownerOnly: true }), c = f.panel;
  c.state.loaded = c.state.ownerRole = true;
  c.state.ownedEvents = [{ Id: 10, Title: 'Workshop' }, { Id: 12, Title: 'Uninitialized Event' }];
  c.state.participation = [
    ownerParticipation(1, { subjectKey: 'parent' }),
    ownerParticipation(2, { attendance: 'Attended', completed: true, completedOn: '2026-12-01' }),
    ownerParticipation(3, { membership: 'waitlisted' }),
    ownerParticipation(4, { standalone: true, attendance: 'No Show', eventId: 11, eventTitle: 'Session Event' }),
    ownerParticipation(5, { ownerIds: [99], person: { id: 1, title: 'Other Owner Record' }, completed: true })
  ];
  let tree = c.renderOwnerDashboard(c.filteredRecords());
  assert.deepEqual(nodes(tree).filter(node => node.type === 'dd').map(node => node.props.children), [2, 1, 1, 1, 1, 1]);
  assert.doesNotMatch(f.markup(tree), /Other Owner Record/);
  const unsynced = nodes(tree).find(node => node.type === 'tr' && nodes(node).some(child => child.props.children === 'Uninitialized Event'));
  assert.deepEqual(nodes(unsynced).filter(node => node.type === 'td').map(node => node.props.children),
    ['N/A', 'N/A', 'N/A', 'N/A', 'Roster Sync Required / No Synced Records']);
  snapshots.push('<section id="owner-dashboard">' + f.markup(c.render()) + '</section>');
  nodes(c.render()).find(node => node.type === 'select' && node.props['aria-label'] === 'Event')
    .props.onChange({ currentTarget: { value: '11' } });
  tree = c.renderOwnerDashboard(c.filteredRecords());
  assert.deepEqual(nodes(tree).filter(node => node.type === 'dd').map(node => node.props.children), [1, 0, 0, 1, 0, 0]);
  c.state.recordEvent = '12';
  tree = c.renderOwnerDashboard(c.filteredRecords());
  assert.ok(nodes(tree).filter(node => node.type === 'dd').every(node => node.props.children === 'N/A'));
  assert.match(f.markup(c.render()), /ask an organizer to Sync Overall Rosters/);
});

test('Owner attendance grid saves one person with the displayed ETag and retains edits on a failed save', async () => {
  const f = planningFixture({ organizer: false, recordsOnly: true, ownerOnly: true }), c = f.panel;
  c.state.loaded = c.state.ownerRole = true; c.state.ownerSection = 'attendance';
  c.state.participation = [ownerParticipation(1, { subjectKey: 'parent' }), ownerParticipation(2),
    ownerParticipation(3, { membership: 'waitlisted' })];
  const select = nodes(c.render()).find(node => node.type === 'select' && /^Attendance For/.test(node.props['aria-label']));
  assert.deepEqual(nodes(select).filter(node => node.type === 'option').map(node => node.props.value),
    ['Not Recorded', 'Attended', 'No Show', 'Medical/Sick', 'Excused', 'Other']);
  select.props.onChange({ currentTarget: { value: 'Attended' } });
  nodes(c.render()).find(node => node.type === 'input' && node.props.type === 'checkbox')
    .props.onChange({ currentTarget: { checked: true } });
  nodes(c.render()).find(node => node.type === 'input' && node.props.type === 'date')
    .props.onChange({ currentTarget: { value: '2026-12-01' } });
  const saves = nodes(c.render()).filter(node => node.type === 'button' && node.props.title === 'Save Attendance / Completion');
  assert.equal(saves.length, 1, 'Only admitted non-parent records have an outcome editor');
  let saved, reloads = 0;
  c.service.updateOutcome = async (...args) => { saved = args; throw new Error('Participation changed. Refresh before updating.'); };
  c.load = async () => { reloads++; };
  saves[0].props.onClick(); await new Promise(setImmediate);
  assert.match(c.state.error, /Participation changed/); assert.equal(reloads, 0);
  assert.equal(c.state.participation[1].value.completed, true);
  c.service.updateOutcome = async (...args) => { saved = args; };
  nodes(c.render()).find(node => node.type === 'button' && node.props.title === 'Save Attendance / Completion').props.onClick();
  await new Promise(setImmediate);
  assert.equal(saved[0].Id, 2); assert.equal(saved[0].etag, '"3"');
  assert.deepEqual(saved.slice(1), ['Attended', true, '2026-12-01', false]); assert.equal(reloads, 1);
  assert.equal(c.state.participation[0].value.attendance, 'Not Recorded');
  assert.equal(c.state.participation[2].value.membership, 'waitlisted');
  snapshots.push('<section id="owner-attendance-grid">' + f.markup(c.render()) + '</section>');
});

test('Owner waitlist separates overall, child and session queues and exposes only authorized child admission', async () => {
  const f = planningFixture({ organizer: false, recordsOnly: true, ownerOnly: true }), c = f.panel;
  c.state.loaded = c.state.ownerRole = true; c.state.ownerSection = 'waitlist';
  c.state.participation = [
    ownerParticipation(1, { subjectKey: 'parent', membership: 'waitlisted' }),
    ownerParticipation(2, { membership: 'waitlisted' }),
    ownerParticipation(3, { standalone: true, membership: 'waitlisted' }),
    ownerParticipation(4, { ownerIds: [9, 1], membership: 'waitlisted' }),
    ownerParticipation(5, { ownerIds: [99], membership: 'waitlisted' })
  ];
  const tree = c.render();
  const admits = nodes(tree).filter(node => node.type === 'button' && node.props.title === 'Admit To This Child Only');
  assert.equal(admits.length, 1);
  const html = f.markup(tree);
  assert.match(html, /Overall Waitlist \(1 Synced Records\)/); assert.match(html, /Subject Waitlist \(2 Synced Records\)/);
  assert.match(html, /Session Waitlist \(1 Synced Records\)/);
  assert.match(html, /Child Management Is Not Enabled For This Owner/);
  assert.equal(nodes(tree).filter(node => node.type === 'button' && /Promote/.test(node.props.title)).length, 0);
  let admitted;
  c.service.admitChild = async record => { admitted = record; throw new Error('No child seat is available.'); };
  c.load = async () => {};
  admits[0].props.onClick(); await new Promise(setImmediate);
  assert.equal(admitted.Id, 2); assert.match(c.state.error, /No child seat/);
  assert.equal(c.state.participation[1].value.membership, 'waitlisted');
  snapshots.push('<section id="owner-waitlist">' + f.markup(c.render()) + '</section>');
  c.state.ownerSection = 'cohort'; c.state.participation = [ownerParticipation(4, { ownerIds: [9, 1] })];
  assert.doesNotMatch(f.markup(c.render()), /Overall Cohort Additions/);
});

function ownerServiceFixture() {
  const f = registrationFixture(), Service = f.load('services\\EventRegistrationService.ts').default;
  const service = new Service('https://example.test', undefined, 'Test', false, 77);
  const actor = { id: 1, title: 'Owner' }, events = [
    { Id: 10, Title: 'Owned Anytime Event', EROrganizerId: 1, ERTiming: 'anytime' },
    { Id: 11, Title: 'Other Event', EROrganizerId: 2, ERTiming: 'anytime' },
    { Id: 12, Title: 'Owned Scheduled Event', EROrganizerId: 1, ERTiming: 'scheduled' }
  ];
  const row = { Id: 5, EREventId: 10, ERPersonId: 2, ERProgress: 'submitted', ERRequired: true,
    ERCompletedOn: '2026-01-01T12:00:00Z', ERHistory: '[]' };
  const reads = [], writes = [];
  const access = { owner: true, organizer: false, etag: '"1"' };
  service.getCurrentUser = async () => actor;
  service.isOrganizer = async group => group === 88 ? access.owner : access.organizer;
  service.getRows = async (key, query) => {
    reads.push({ key, query });
    if (key === 'events') {
      assert.match(query, /EROrganizerId eq 1/); return events.filter(event => event.EROrganizerId === 1);
    }
    assert.match(query, /&\$filter=EREventId eq 10/); assert.doesNotMatch(query, /\$filter=[^&]*EREvent\//);
    return [row];
  };
  service.getItem = async (key, id) => Object.assign({}, events.find(event => event.Id === id));
  service.trainingState = async () => ({ item: Object.assign({}, row), etag: access.etag });
  service.updateItem = async (key, id, body, etag) => writes.push({ key, id, body: json(body), etag });
  return Object.assign(f, { service, actor, events, row, reads, writes, access });
}

test('Anytime owners read only their events and approve or return submitted assignments with exact ETags', async () => {
  const f = ownerServiceFixture(), s = f.service;
  const rows = await s.getAssignments(false, 88);
  assert.equal(rows.length, 1); assert.equal(rows[0].EREvent.EROrganizerId, 1);
  assert.equal(f.reads.filter(read => read.key === 'assignments').length, 1);
  await s.updateAssignment(5, '"1"', 'completed', {}, 88);
  assert.equal(f.writes[0].body.ERConfirmedById, 1); assert.equal(f.writes[0].etag, '"1"');
  await s.updateAssignment(5, '"1"', 'inProgress', { notes: 'Please review your evidence' }, 88);
  assert.equal(f.writes[1].body.ERProgress, 'inProgress');
  assert.equal(JSON.parse(f.writes[1].body.ERHistory)[0].by, 1);
});

test('Anytime owner review denies other owners, wrong groups, changed ownership, non-submitted work and requirement changes', async () => {
  const f = ownerServiceFixture(), s = f.service;
  await assert.rejects(s.getOwnedEvents(0), /Configure the Event Owner/);
  f.access.owner = false;
  await assert.rejects(s.getAssignments(false, 88), /Membership/);
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', {}, 88), /cannot change/);
  f.access.owner = true; f.events[0].EROrganizerId = 2;
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', {}, 88), /cannot change/);
  f.access.organizer = true;
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', {}, 88), /cannot change/);
  f.access.organizer = false; f.events[0].EROrganizerId = 1;
  f.events[0].ERTiming = 'scheduled';
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', {}, 88), /cannot change/);
  f.events[0].ERTiming = 'anytime'; f.access.etag = '"2"';
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', {}, 88), /changed/);
  f.access.etag = '"1"';
  await assert.rejects(s.updateAssignment(5, '"1"', 'completed', { required: false }, 88), /requirement/);
  await assert.rejects(s.updateAssignment(5, '"1"', 'waived', { notes: 'Not needed' }, 88), /Only the assigned/);
  f.row.ERProgress = 'notStarted';
  await assert.rejects(s.updateAssignment(5, '"1"', 'inProgress', {}, 88), /Only the assigned/);
  assert.equal(f.writes.length, 0);
});

test('Planning access reports missing group separately from admin status and renders readable grants without raw IDs', async () => {
  const f = planningFixture(), c = f.panel, s = c.service;
  s.organizer = async () => {};
  const actor = { id: 1, isSiteAdmin: true };
  s.events.getCurrentUser = async () => actor;
  s.organizerGroupId = 0;
  s.rest = { escape: value => value, item: value => value, get: async () => ({ data: { HasUniqueRoleAssignments: true } }) };
  s.collection = async () => [{ PrincipalId: 77123, Member: { Title: 'Event Organizers' },
    RoleDefinitionBindings: { results: [{ Id: 1073741829, Name: 'Full Control' }] } }];
  let review = await s.reviewNativeAccess();
  assert.match(review.blockedReason, /Select an Organizer SharePoint Group/);
  await assert.rejects(s.applyNativeAccess(review), /Select an Organizer SharePoint Group/);
  s.organizerGroupId = 77; actor.isSiteAdmin = false;
  await assert.rejects(s.applyNativeAccess(review), /Only a Site Collection Administrator/);
  actor.isSiteAdmin = true; review = await s.reviewNativeAccess();
  assert.equal(review.blockedReason, '');
  c.state.accessReview = review;
  const html = f.markup(c.renderAccess());
  assert.match(html, /Event Organizers: Full Control/);
  assert.doesNotMatch(html, /77123|1073741829/);
  snapshots.push('<section id="planning-access">' + html + '</section>');
  s.organizerGroupId = 78;
  await assert.rejects(s.applyNativeAccess(review), /Permissions changed/);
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

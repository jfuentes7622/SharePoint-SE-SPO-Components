import { assert } from 'chai';
import { renderToStaticMarkup } from 'react-dom/server';
import EventRegistration from '../components/EventRegistration';
import { IEventRegistrationProps } from '../components/IEventRegistrationProps';
import { getDisplayMode, getRegistrationPageUrl } from '../helpers/displayMode';
import { IEventItem, ISessionItem } from '../models';

describe('Event Registration display modes', function(): void {
  var component: any;
  var event: IEventItem;
  var session: ISessionItem;
  var commands: { [label: string]: () => void };

  beforeEach(function(): void {
    var props: IEventRegistrationProps = {
      title: 'Events', description: '', webUrl: 'https://example.test', spHttpClient: undefined,
      instanceId: 'test-event-registration',
      listPrefix: 'Test Events', organizerGroupId: 0, buttonDisplayMode: 'text', enableDiagnostics: false,
      initialEventId: 0, initialSessionId: 0, sourceUrl: '', onRegistrationSelected: function(): void { return; }
    };
    component = new EventRegistration(props);
    commands = {};
    var renderCommand = component.commandButton;
    component.commandButton = function(label: string, icon: string, onClick: () => void,
      disabled?: boolean, secondary?: boolean, danger?: boolean): React.ReactNode {
      commands[label] = onClick;
      return renderCommand.call(component, label, icon, onClick, disabled, secondary, danger);
    };
    component.setState = function(update: any): void {
      Object.keys(update).forEach(function(key: string): void { component.state[key] = update[key]; });
    };
    event = {
      Id: 10, Title: 'Design workshop', ERDescription: 'Hands-on session', ERLocation: 'Room A',
      ERStatus: 'open', ERRegistrationMode: 'perOccurrence', ERRecurrenceType: 'none',
      ERRecurrenceInterval: 1, ERMaxSeatsPerRegistration: 2
    };
    session = {
      Id: 20, Title: 'Workshop session', EREventId: 10,
      ERStart: new Date(Date.now() + 86400000).toISOString(),
      EREnd: new Date(Date.now() + 90000000).toISOString(),
      ERCapacity: 20, ERWaitlistCapacity: 5, ERStatus: 'open', EROccurrenceKey: 'workshop'
    };
    component.setState({
      initialized: true, loading: false, events: [event], sessions: [session],
      user: { id: 1, title: 'Participant' },
      availability: { '20': { sessionId: 20, available: 12, waitlistCapacity: 5, waitlisted: 2 } }
    });
  });

  function markup(): string {
    return renderToStaticMarkup(component.render());
  }

  function showRoster(): any {
    var person = { Id: 7, ERPersonId: 2, ERPerson: { Id: 2, Title: 'Roster Person' }, ERActive: false, etag: '"3"' };
    component.props.displayMode = 'organizer';
    component.setState({ organizer: true, organizerTab: 'eligible', eligible: [person] });
    return person;
  }

  it('requires confirmation to remove an inactive roster entry and allows cancellation', function(): void {
    var person = showRoster();
    var removed = 0;
    component.removeEligibleAttendee = function(selected: any): void {
      assert.strictEqual(selected, person);
      removed++;
    };
    var container = document.createElement('div');
    container.innerHTML = markup();
    assert.isFalse((container.querySelector('button[title="Remove Attendee"]') as HTMLButtonElement).disabled);
    commands['Remove Attendee']();
    assert.equal(removed, 0);
    assert.include(markup(), 'Confirm Roster Removal');
    commands['Keep Attendee']();
    assert.notInclude(markup(), 'Confirm Roster Removal');
    assert.lengthOf(component.state.eligible, 1);
    commands['Remove Attendee']();
    markup();
    commands['Confirm Removal']();
    assert.equal(removed, 1);
    person.ERActive = true;
    container.innerHTML = markup();
    assert.isTrue((container.querySelector('button[title="Remove Attendee"]') as HTMLButtonElement).disabled);
    assert.notInclude(container.innerHTML, 'Confirm Roster Removal');
  });

  it('refreshes the roster after confirmed removal using the displayed entry version', function(): Promise<void> {
    var person = showRoster();
    component.state.removingEligibleAttendeeId = person.Id;
    var reloads = 0;
    component.service.removeEligibleAttendee = function(id: number, etag: string): Promise<void> {
      assert.equal(id, 7);
      assert.equal(etag, '"3"');
      assert.isTrue(component.state.loading);
      return Promise.resolve();
    };
    component.reload = function(): Promise<void> {
      reloads++;
      component.setState({ eligible: [], loading: false });
      return Promise.resolve();
    };
    return component.removeEligibleAttendee(person).then(function(): void {
      assert.equal(reloads, 1);
      assert.lengthOf(component.state.eligible, 0);
      assert.isUndefined(component.state.removingEligibleAttendeeId);
      assert.include(component.state.message, 'Roster entry removed');
    });
  });

  it('shows removal failures without hiding the attendee or retrying', function(): Promise<void> {
    var person = showRoster();
    var attempts = 0;
    component.service.removeEligibleAttendee = function(): Promise<void> {
      attempts++;
      return Promise.reject(new Error('HTTP 412: changed'));
    };
    component.reload = function(): Promise<void> { assert.fail('Failed removal must not report a successful reload'); return Promise.resolve(); };
    return component.removeEligibleAttendee(person).then(function(): void {
      assert.equal(attempts, 1);
      assert.lengthOf(component.state.eligible, 1);
      assert.isFalse(component.state.loading);
      assert.equal(component.state.message, '');
      assert.include(component.state.error, 'HTTP 412');
      assert.include(component.state.error, 'Refresh');
    });
  });

  it('defaults existing and invalid configurations to Combined', function(): void {
    assert.equal(getDisplayMode(undefined), 'combined');
    assert.equal(getDisplayMode('invalid'), 'combined');
    component.state.organizer = true;
    var html = markup();
    assert.include(html, 'Participant registration');
    assert.include(html, 'Organizer administration');
    assert.include(html, 'Register for this session');
  });

  it('shows only management to authorized organizers and starts on event creation', function(): void {
    var previousProps: IEventRegistrationProps = Object.assign({}, component.props);
    component.props.displayMode = 'organizer';
    component.initialize = function(): void { return; };
    component.componentDidUpdate(previousProps);
    assert.equal(component.state.organizerTab, 'events');
    component.setState({ initialized: true, loading: false, organizer: true });
    var html = markup();
    assert.include(html, 'Organizer administration');
    assert.include(html, 'Create event');
    assert.notInclude(html, 'Participant registration');
  });

  it('never grants organizer access based on display mode', function(): void {
    component.props.displayMode = 'organizer';
    var html = markup();
    assert.include(html, 'You do not have permission to manage events.');
    assert.notInclude(html, 'Organizer administration');
    assert.notInclude(html, 'Create event');
    assert.notInclude(html, 'Participant registration');
  });

  it('shows searchable upcoming published events without organizer controls', function(): void {
    component.props.displayMode = 'catalog';
    component.state.organizer = true;
    var html = markup();
    assert.include(html, 'Design workshop');
    assert.include(html, 'Search events');
    assert.include(html, '12 seats; 3 waitlist seats available');
    assert.include(html, 'View / Register');
    assert.notInclude(html, 'Organizer administration');
    assert.notInclude(html, 'Named Attendees');
    component.state.search = 'room a';
    assert.include(markup(), 'Design workshop');
    component.state.search = 'missing';
    assert.include(markup(), 'No upcoming events match your search.');
  });

  ['combined', 'catalog', 'registration'].forEach(function(mode: string): void {
    it('shows location type and preserves legacy details in ' + mode + ' views', function(): void {
      component.props.displayMode = mode;
      if (mode === 'registration') { component.state.selectedEventId = event.Id; }
      var container = document.createElement('div');
      container.innerHTML = markup();
      assert.include(container.textContent, 'Location Type: To Be Determined');
      assert.include(container.textContent, 'Location Details: Room A');
      event.ERLocationType = 'Hybrid';
      event.ERLocation = 'Room A and Teams Meeting';
      container.innerHTML = markup();
      assert.include(container.textContent, 'Location Type: Hybrid');
      assert.include(container.textContent, 'Location Details: Room A and Teams Meeting');
    });
  });

  it('searches location type as well as free-form details', function(): void {
    component.props.displayMode = 'catalog';
    event.ERLocationType = 'Online';
    component.state.search = 'online';
    assert.include(markup(), 'Design workshop');
    component.state.search = 'hybrid';
    assert.include(markup(), 'No upcoming events match your search.');
  });

  it('edits optional location type and details without adding a Meeting URL field', function(): void {
    component.props.displayMode = 'organizer';
    component.setState({ organizer: true, organizerTab: 'events' });
    component.editEvent(event);
    assert.equal(component.state.draft.locationType, 'To Be Determined');
    assert.equal(component.state.draft.location, 'Room A');
    var container = document.createElement('div');
    container.innerHTML = markup();
    var type = container.querySelector('select[aria-label="Location Type"]') as HTMLSelectElement;
    var details = container.querySelector('input[aria-label="Location Details"]') as HTMLInputElement;
    assert.equal(type.value, 'To Be Determined');
    assert.isFalse(type.required);
    assert.isFalse(details.required);
    assert.equal(details.value, 'Room A');
    assert.isNull(container.querySelector('[aria-label="Meeting URL"]'));
    component.updateDraft('locationType', 'Online');
    component.updateDraft('location', '');
    container.innerHTML = markup();
    assert.equal((container.querySelector('select[aria-label="Location Type"]') as HTMLSelectElement).value, 'Online');
    assert.equal((container.querySelector('input[aria-label="Location Details"]') as HTMLInputElement).value, '');
    event.ERLocationType = 'Hybrid';
    component.editEvent(event);
    assert.equal(component.state.draft.locationType, 'Hybrid');
  });

  it('excludes drafts, closed events and events without upcoming sessions from the catalog', function(): void {
    component.props.displayMode = 'catalog';
    event.ERStatus = 'draft';
    assert.notInclude(markup(), 'Design workshop');
    event.ERStatus = 'closed';
    assert.notInclude(markup(), 'Design workshop');
    event.ERStatus = 'open';
    session.EREnd = new Date(Date.now() - 86400000).toISOString();
    assert.notInclude(markup(), 'Design workshop');
  });

  it('allows browsing published events before registration opens but prevents registration', function(): void {
    component.props.displayMode = 'catalog';
    event.ERRegistrationOpen = new Date(Date.now() + 3600000).toISOString();
    assert.include(markup(), 'Design workshop');
    assert.include(markup(), 'Registration not currently open');
    component.openEvent(10);
    var html = markup();
    assert.include(html, 'Registration opens:');
    assert.notInclude(html, 'Register for this session');
    assert.notInclude(html, 'Named Attendees');
  });

  it('opens focused inline details and returns to the filtered catalog', function(): void {
    component.props.displayMode = 'catalog';
    component.state.search = 'room a';
    markup();
    commands['View / Register']();
    var html = markup();
    assert.include(html, 'Back to events');
    assert.include(html, 'Register for this session');
    assert.notInclude(html, 'Search events');
    commands['Register for this session']();
    assert.include(markup(), 'Named Attendees');
    component.state.selectedAttendeeIds = [1];
    commands['Back to events']();
    assert.equal(component.state.selectedEventId, 0);
    assert.equal(component.state.selectedSessionId, 0);
    assert.deepEqual(component.state.selectedAttendeeIds, []);
    assert.equal(component.state.search, 'room a');
    assert.include(markup(), 'Search events');
  });

  it('renders only the selected event on a registration page and keeps My registrations', function(): void {
    component.props.displayMode = 'registration';
    component.state.selectedEventId = 10;
    component.state.selectedSessionId = 20;
    var html = markup();
    assert.include(html, 'Design workshop');
    assert.include(html, 'Named Attendees');
    assert.include(html, 'My Registrations');
    assert.notInclude(html, 'Search events');
    assert.notInclude(html, 'Back to events');
    commands['Close']();
    assert.equal(component.state.selectedEventId, 10);
    assert.equal(component.state.selectedSessionId, 0);
    component.state.participantTab = 'mine';
    assert.include(markup(), 'No Registrations Found');
    assert.notInclude(markup(), 'Named Attendees');
  });

  it('reports missing selections and unavailable events without exposing drafts', function(): void {
    component.props.displayMode = 'registration';
    assert.include(markup(), 'configure a default event ID');
    component.state.selectedEventId = 999;
    assert.include(markup(), 'This event is unavailable');
    component.state.selectedEventId = 10;
    event.ERStatus = 'draft';
    assert.notInclude(markup(), 'Design workshop');
  });

  it('does not open a registration form for a session belonging to another event', function(): void {
    component.props.displayMode = 'registration';
    component.state.selectedEventId = 10;
    component.state.selectedSessionId = 999;
    assert.notInclude(markup(), 'Named Attendees');
  });

  it('supports series selection and hides registration after the window closes', function(): void {
    component.props.displayMode = 'registration';
    component.state.selectedEventId = 10;
    event.ERRegistrationMode = 'series';
    assert.include(markup(), 'Select series');
    assert.notInclude(markup(), 'Register for this session');
    commands['Select series']();
    assert.equal(component.state.selectedSessionId, 20);
    assert.include(markup(), 'Register for series');
    event.ERRegistrationClose = new Date(Date.now() - 3600000).toISOString();
    assert.notInclude(markup(), 'Select series');
    assert.notInclude(markup(), 'Named Attendees');
  });

  it('clears stale attendee/session choices when external selections are removed', function(): void {
    var previousProps: IEventRegistrationProps = Object.assign({}, component.props, { initialEventId: 10, initialSessionId: 20 });
    component.setState({ selectedEventId: 10, selectedSessionId: 20, selectedAttendeeIds: [1] });
    component.componentDidUpdate(previousProps);
    assert.equal(component.state.selectedEventId, 0);
    assert.equal(component.state.selectedSessionId, 0);
    assert.deepEqual(component.state.selectedAttendeeIds, []);
  });

  it('loads organizer data only in Combined or management mode', function(): Promise<void> {
    var receivedOrganizer: boolean;
    var receivedOverview: boolean;
    var receivedAssignments: boolean;
    component.state.organizer = true;
    component.service = {
      getEvents: function(organizer: boolean): Promise<any[]> { receivedOrganizer = organizer; return Promise.resolve([]); },
      getSessions: function(): Promise<any[]> { return Promise.resolve([]); },
      getSiteUsers: function(): Promise<any[]> { return Promise.resolve([]); },
      getRegistrationOverview: function(organizer: boolean): Promise<any> {
        receivedOverview = organizer;
        return Promise.resolve({ registrations: [], attendees: [], sessions: [] });
      },
      getAvailability: function(): Promise<any[]> { return Promise.resolve([]); },
      getAttendeePolicy: function(): Promise<any> { return Promise.resolve({ id: 0, mode: 'open', etag: '' }); },
      getAssignments: function(organizer: boolean): Promise<any[]> { receivedAssignments = organizer; return Promise.resolve([]); },
      getEligibleAttendees: function(): Promise<any[]> { return Promise.resolve([]); }
    };
    component.props.displayMode = 'catalog';
    return component.reload().then(function(): Promise<void> {
      assert.isFalse(receivedOrganizer);
      assert.isFalse(receivedAssignments);
      assert.isFalse(receivedOverview);
      component.props.displayMode = 'registration';
      return component.reload();
    }).then(function(): Promise<void> {
      assert.isFalse(receivedOrganizer);
      assert.isFalse(receivedOverview);
      component.props.displayMode = 'organizer';
      return component.reload();
    }).then(function(): void {
      assert.isTrue(receivedOrganizer);
      assert.isTrue(receivedAssignments);
      assert.isTrue(receivedOverview);
    });
  });

  it('does not expose provisioning in participant modes, including for organizers', function(): void {
    component.setState({ initialized: false, organizer: true });
    component.props.displayMode = 'catalog';
    assert.notInclude(markup(), 'Provision lists and fields');
    component.props.displayMode = 'registration';
    assert.notInclude(markup(), 'Provision lists and fields');
    component.props.displayMode = 'organizer';
    assert.include(markup(), 'Provision lists and fields');
  });

  it('preserves the Combined registration close behavior', function(): void {
    component.setState({ selectedEventId: 10, selectedSessionId: 20, selectedAttendeeIds: [1] });
    markup();
    commands['Close']();
    assert.equal(component.state.selectedEventId, 0);
    assert.equal(component.state.selectedSessionId, 0);
    assert.deepEqual(component.state.selectedAttendeeIds, []);
  });

  it('retains the focused event after a successful registration', function(): Promise<void> {
    component.props.displayMode = 'registration';
    component.setState({ selectedEventId: 10, selectedSessionId: 20 });
    component.service = {
      register: function(): Promise<any> {
        return Promise.resolve({ registration: { Id: 100, ERConfirmationNumber: 'CONF-100' }, status: 'confirmed' });
      }
    };
    component.reload = function(): Promise<void> { return Promise.resolve(); };
    component.submitRegistration(event);
    return new Promise<void>(function(resolve): void {
      setTimeout(function(): void {
        assert.equal(component.state.selectedEventId, 10);
        assert.equal(component.state.selectedSessionId, 0);
        assert.include(component.state.message, 'CONF-100');
        resolve();
      }, 0);
    });
  });

  it('builds same-origin registration links preserving page parameters but replacing selections', function(): void {
    var target = new URL(getRegistrationPageUrl('/sites/events/Register.aspx?EventId=1&SessionId=2&view=details#form',
      'https://example.test/sites/events/Events.aspx', 10));
    assert.equal(target.pathname, '/sites/events/Register.aspx');
    assert.equal(target.searchParams.get('eventid'), '10');
    assert.isFalse(target.searchParams.has('SessionId'));
    assert.isFalse(target.searchParams.has('EventId'));
    assert.equal(target.searchParams.get('view'), 'details');
    assert.equal(target.hash, '#form');
  });

  it('rejects external or executable registration page URLs', function(): void {
    ['https://other.test/Register.aspx', '//other.test/Register.aspx', 'javascript:alert(1)'].forEach(function(url: string): void {
      assert.throws(function(): void { getRegistrationPageUrl(url, 'https://example.test/Events.aspx', 10); });
    });
  });
});

/// <reference types="mocha" />
import { assert } from 'chai';
import Calendar from '../components/Calendar';
import CalendarWebPart from '../CalendarWebPart';

describe('Calendar registration integration', (): void => {
  var calendar: any;
  var webPart: any;

  beforeEach((): void => {
    calendar = Object.create(Calendar.prototype);
    calendar.props = {
      enableRegistration: true,
      registrationPageUrl: '/sites/events/SitePages/Register.aspx',
      includeRegistrationReturnUrl: false,
      enableEventDetails: false,
      spfxContext: { pageContext: { web: { absoluteUrl: 'https://example.test/sites/events' } } }
    };
    calendar.setState = (): void => { return; };
    calendar.rerenderSelectedEvents = (): void => { return; };
    calendar.logDiagnostic = (): void => { return; };
    webPart = Object.create(CalendarWebPart.prototype);
    webPart.properties = { enableDiagnostics: false };
    webPart.notifyDynamicData = (): void => { return; };
  });

  it('links a session to its parent registration event, not to the session ID', (): void => {
    var url = calendar.getRegistrationUrl(42, { extendedProps: { item: { EREventId: 7 } } });
    assert.equal(url, 'https://example.test/sites/events/SitePages/Register.aspx?sessionid=42&eventid=7');
  });

  it('marks cancelled sessions and cancelled parents without offering registration', (): void => {
    ['session', 'parent'].forEach((scope): void => {
      var item = scope === 'session' ? { EREventId: 7, ERStatus: 'cancelled' }
        : { EREventId: 7, ERStatus: 'open', _registrationParentStatus: 'cancelled' };
      var event = { title: 'Training', extendedProps: { item: item, sourceItemId: 42 } };
      assert.isTrue(calendar.registrationCancelled(event));
      assert.equal(calendar.getRegistrationUrl(42, event), '');
      var content = calendar.renderEventContent({ event: event });
      assert.isNotNull(content.domNodes[0].querySelector('[aria-label="Cancelled"]'));
      var selected: any;
      calendar.props.onEventSelectionChange = (): void => { return; };
      calendar.setState = (state: any): void => { selected = state; };
      calendar.handleEventActivated(42, event);
      assert.strictEqual(selected.selectedEvent, event, 'Cancelled events explain cancellation even when ordinary details are disabled');
    });
  });

  it('hydrates overall cancellation for child sessions while retaining compatibility with older event schemas', async (): Promise<void> => {
    calendar.logRestItems = (): void => { return; };
    for (var hasPlanParent of [true, false]) {
      var requests: string[] = [];
      calendar.getWithAcceptFallback = async (url: string): Promise<any> => {
        requests.push(url);
        var data: any;
        if (url.indexOf('getByInternalNameOrTitle') >= 0) { data = { LookupList: '11111111-2222-3333-4444-555555555555' }; }
        else if (url.indexOf('/fields?') >= 0) { data = { value: hasPlanParent ? [{ InternalName: 'ERPlanParentId' }] : [] }; }
        else if (url.indexOf("getByTitle('Sessions')/items") >= 0) {
          data = { value: [{ Id: 42, EREventId: 7, ERStart: '2027-01-04T08:00:00Z', EREnd: '2027-01-04T09:00:00Z' }] };
        } else if (decodeURIComponent(url).indexOf('Id eq 9') >= 0) { data = { value: [{ Id: 9, ERStatus: 'cancelled' }] }; }
        else { data = { value: [{ Id: 7, ERStatus: 'open', ERPlanParentId: hasPlanParent ? 9 : undefined }] }; }
        return { ok: true, json: async (): Promise<any> => data };
      };
      var rows = await calendar.fetchSourceItems('Sessions', 'ERStart', 'EREnd', false, '2027-01-01', '2027-02-01');
      assert.equal(rows[0]._registrationParentStatus, hasPlanParent ? 'cancelled' : 'open');
      assert.equal(requests.some((url): boolean => url.indexOf('$select=Id,ERStatus,ERPlanParentId') >= 0), hasPlanParent);
    }
  });

  it('infers the Sessions date defaults from the provisioned classic calendar query', (): void => {
    var query = '<Where><DateRangesOverlap><FieldRef Name="ERStart" /><FieldRef Name="EREnd" />'
      + '<Value Type="DateTime"><Month /></Value></DateRangesOverlap></Where>';
    assert.deepEqual(webPart.getCalendarDateFields(query), { startFieldName: 'ERStart', endFieldName: 'EREnd' });
  });

  it('preserves web-relative destinations, custom parameter names, queries and fragments', (): void => {
    calendar.props.registrationPageUrl = 'SitePages/Register.aspx?mode=register#booking';
    calendar.props.registrationSessionIdParam = 'session';
    calendar.props.registrationEventIdParam = 'event';
    var url = calendar.getRegistrationUrl(42, { EREventId: 7 });
    assert.equal(url, 'https://example.test/sites/events/SitePages/Register.aspx?mode=register&session=42&event=7#booking');
  });

  it('sets dialog mode only on the iframe and replaces conflicting case-insensitive flags', (): void => {
    var url = 'https://example.test/sites/events/SitePages/Register.aspx?sessionid=42&eventid=7'
      + '&isdlg=0&IsDlg=0&return=%2Fsites%2Fevents%2FSitePages%2FCalendar.aspx#booking';
    calendar.state = { registrationDialogUrl: url };
    var dialog = calendar.renderRegistrationDialog();
    var children = dialog.props.children.props.children;
    var frame = children.filter((child: any): boolean => child && child.type === 'iframe')[0];
    var link = children.filter((child: any): boolean => child && child.type === 'a')[0];
    var embedded = new URL(frame.props.src);
    assert.equal(embedded.searchParams.get('IsDlg'), '1');
    assert.isFalse(embedded.searchParams.has('isdlg'));
    assert.equal(embedded.searchParams.get('sessionid'), '42');
    assert.equal(embedded.searchParams.get('eventid'), '7');
    assert.equal(embedded.searchParams.get('return'), '/sites/events/SitePages/Calendar.aspx');
    assert.equal(embedded.hash, '#booking');
    assert.strictEqual(link.props.href, url);
    assert.strictEqual(calendar.state.registrationDialogUrl, url);
  });

  it('reads registration lookup IDs at each supported event level', (): void => {
    assert.equal(calendar.getRegistrationParentEventId({ EREventId: 7 }), 7);
    assert.equal(calendar.getRegistrationParentEventId({ extendedProps: { EREventId: 8 } }), 8);
    assert.equal(calendar.getRegistrationParentEventId({ extendedProps: { item: { EREventId: 9 } } }), 9);
    assert.equal(calendar.getRegistrationParentEventId({ EREventId: 7, EventId: 42 }), 7);
  });

  it('preserves legacy lookup fields and omits unavailable parent IDs', (): void => {
    assert.equal(calendar.getRegistrationParentEventId({ EventId: 8 }), 8);
    assert.equal(calendar.getRegistrationParentEventId({ extendedProps: { item: { EventLookupId: { Id: 9 } } } }), 9);
    assert.equal(calendar.getRegistrationParentEventId(undefined), 0);
    assert.notInclude(calendar.getRegistrationUrl(42), 'eventid=');
    calendar.props.enableRegistration = false;
    assert.equal(calendar.getRegistrationUrl(42, { EREventId: 7 }), '');
  });

  it('publishes the distinct parent event and session while preserving the original item identity', (): void => {
    var notifications: string[] = [];
    webPart.notifyDynamicData = (property: string): void => { notifications.push(property); };
    calendar.props.onEventSelectionChange = webPart.handleEventSelectionChange.bind(webPart);
    calendar.handleEventActivated(42, { extendedProps: { sourceItemKey: 'sessions:42', item: { EREventId: 7 } } });
    assert.equal(webPart.getPropertyValue('selectedItemId'), 42);
    assert.equal(webPart.getPropertyValue('selectedSessionId'), 42);
    assert.equal(webPart.getPropertyValue('selectedEventId'), 7);
    assert.equal(webPart.getPropertyValue('selectedEventKey'), 'sessions:42');
    assert.include(notifications, 'selectedEventId');
    assert.isTrue(webPart.getPropertyDefinitions().some((definition: any): boolean => {
      return definition.id === 'selectedEventId';
    }));
    webPart.handleEventSelectionChange(0, 'view');
    assert.equal(webPart.getPropertyValue('selectedEventId'), 0);
    assert.equal(webPart.getPropertyValue('selectedSessionId'), 0);
    webPart.handleEventSelectionChange(42, 'view');
    assert.equal(webPart.getPropertyValue('selectedEventId'), 0);
    assert.equal(webPart.getPropertyValue('selectedItemId'), 42);
  });
});

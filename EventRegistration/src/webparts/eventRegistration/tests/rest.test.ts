import { assert } from 'chai';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import SharePointRestClient from '../services/SharePointRestClient';
import EventRegistrationService from '../services/EventRegistrationService';

describe('Event Registration REST protocol', function(): void {
  var rest: SharePointRestClient;
  var requestedUrl: string;
  var requestOptions: ISPHttpClientOptions;
  var status: number;
  var responseBody: string;

  beforeEach(function(): void {
    status = 200;
    responseBody = '{"value":[]}';
    var send = function(url: string, configuration: any, options: ISPHttpClientOptions): Promise<SPHttpClientResponse> {
      requestedUrl = url;
      requestOptions = options;
      return Promise.resolve({
        ok: status >= 200 && status < 300,
        status: status,
        statusText: 'Bad Request',
        text: function(): Promise<string> { return Promise.resolve(responseBody); }
      } as SPHttpClientResponse);
    };
    var client = { get: send, post: send } as SPHttpClient;
    rest = new SharePointRestClient('https://example.test', client, false);
  });

  it('uses OData 3.0 for list discovery instead of the SDK v1 default of 4.0', function(): Promise<void> {
    return rest.get('web/lists?$select=Title').then(function(result): void {
      assert.equal(requestedUrl, 'https://example.test/_api/web/lists?$select=Title');
      assert.equal(requestOptions.headers['OData-Version'], '3.0');
      assert.equal(requestOptions.headers['Accept'], 'application/json;odata=nometadata');
      assert.deepEqual(rest.rows(result.data), []);
    });
  });

  it('sends list creation metadata using the matching OData 3.0 protocol', function(): Promise<void> {
    var body = { __metadata: { type: 'SP.List' }, BaseTemplate: 100, Title: 'Events' };
    responseBody = '{"d":{"Id":"list-id"}}';
    return rest.post('web/lists', body).then(function(result): void {
      assert.equal(requestedUrl, 'https://example.test/_api/web/lists');
      assert.equal(requestOptions.headers['OData-Version'], '3.0');
      assert.equal(requestOptions.headers['Content-Type'], 'application/json;odata=verbose');
      assert.equal(requestOptions.headers['Accept'], 'application/json;odata=nometadata');
      assert.deepEqual(JSON.parse(requestOptions.body), body);
      assert.equal(rest.item(result.data).Id, 'list-id');
    });
  });

  it('preserves field creation parameters and exact ETags for item updates', function(): Promise<void> {
    var body = { parameters: {
      __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
      SchemaXml: '<Field Type="Text" Name="ERLocation" />',
      Options: 8
    } };
    return rest.post("web/lists/getByTitle('Events')/fields/CreateFieldAsXml", body).then(function(): Promise<any> {
      assert.equal(requestOptions.headers['OData-Version'], '3.0');
      assert.deepEqual(JSON.parse(requestOptions.body), body);
      return rest.post("web/lists/getByTitle('Slots')/items(1)", { ERStatus: 'claimed' }, {
        'X-HTTP-Method': 'MERGE',
        'IF-MATCH': '"7"'
      });
    }).then(function(): void {
      assert.equal(requestOptions.headers['OData-Version'], '3.0');
      assert.equal(requestOptions.headers['X-HTTP-Method'], 'MERGE');
      assert.equal(requestOptions.headers['IF-MATCH'], '"7"');
      assert.deepEqual(JSON.parse(requestOptions.body), { ERStatus: 'claimed' });
    });
  });

  it('uses the projected person EMail field for events, registrations and attendees', function(): Promise<void> {
    var service: any = new EventRegistrationService('https://example.test', undefined, 'Test', false);
    service.rest = rest;
    responseBody = JSON.stringify({ value: [{
      Id: 1,
      EROrganizer: { Id: 2, Title: 'Organizer', EMail: 'organizer@example.test' },
      ERRegistrant: { Id: 3, Title: 'Registrant', EMail: 'registrant@example.test' },
      ERAttendee: { Id: 4, Title: 'Attendee', EMail: 'attendee@example.test' }
    }] });
    return service.getEvents(true).then(function(events: any[]): Promise<any[]> {
      assert.include(requestedUrl, 'EROrganizer/EMail');
      assert.notInclude(requestedUrl, 'EROrganizer/Email');
      assert.equal(events[0].EROrganizer.email, 'organizer@example.test');
      return service.getRegistrations();
    }).then(function(registrations: any[]): Promise<any[]> {
      assert.include(requestedUrl, 'ERRegistrant/EMail');
      assert.equal(registrations[0].ERRegistrant.email, 'registrant@example.test');
      return service.getAttendees();
    }).then(function(attendees: any[]): void {
      assert.include(requestedUrl, 'ERAttendee/EMail');
      assert.equal(attendees[0].ERAttendee.email, 'attendee@example.test');
      assert.equal(service.normalizePerson({ Id: 2, Email: 'legacy@example.test' }).email, 'legacy@example.test');
    });
  });

  it('keeps SharePoint setup errors visible', function(): Promise<void> {
    status = 400;
    responseBody = '{"error":{"message":{"value":"Invalid list schema"}}}';
    return rest.post('web/lists', {}).then(function(): void {
      assert.fail('Expected list creation to fail');
    }, function(error): void {
      assert.equal(error.status, 400);
      assert.include(error.message, 'POST https://example.test/_api/web/lists failed with HTTP 400');
      assert.include(error.message, 'Invalid list schema');
    });
  });

  ['Physical', 'Online', 'Hybrid', 'To Be Determined', undefined].forEach(function(locationType: string): void {
    it('persists and reads optional location type ' + String(locationType) + ' with existing details', function(): Promise<void> {
      var service: any = new EventRegistrationService('https://example.test', undefined, 'Test', false);
      service.rest = rest;
      service.entityTypes.events = 'SP.Data.EventsListItem';
      return service.saveEvent({
        title: 'Location Event', maxSeatsPerRegistration: 1, locationType: locationType,
        location: locationType === 'Online' ? '' : 'Original Room'
      }).then(function(): Promise<any[]> {
        var saved = JSON.parse(requestOptions.body);
        assert.equal(saved.ERLocationType, locationType || 'To Be Determined');
        assert.equal(saved.ERLocation, locationType === 'Online' ? '' : 'Original Room');
        responseBody = JSON.stringify({ value: [saved] });
        return service.getEvents();
      }).then(function(events: any[]): void {
        assert.include(requestedUrl, 'ERLocationType');
        assert.equal(events[0].ERLocationType, locationType || 'To Be Determined');
        assert.equal(events[0].ERLocation, locationType === 'Online' ? '' : 'Original Room');
      });
    });
  });

  it('rejects unsupported location types before sending a write', function(): Promise<void> {
    var service = new EventRegistrationService('https://example.test', undefined, 'Test', false);
    var draft: any = { title: 'Location Event', maxSeatsPerRegistration: 1, locationType: 'Conference Room' };
    return service.saveEvent(draft).then(function(): void {
      assert.fail('Expected invalid location type to fail');
    }, function(error: Error): void {
      assert.include(error.message, 'Choose a valid Location Type.');
    });
  });

  ['value', 'named', 'verbose'].forEach(function(format: string): void {
    it('reads ' + format + ' people search responses without changing claims keys', function(): Promise<void> {
      var service: any = new EventRegistrationService('https://example.test', undefined, 'Test', false);
      service.rest = rest;
      var trustedKey = 'i:0e.t|test-issuer|attendee';
      var windowsKey = 'i:0#.w|test\\attendee';
      var serializedPeople = JSON.stringify([
        { Key: trustedKey, DisplayText: 'Trusted Attendee', EntityType: 'User', IsResolved: true, EntityData: {} },
        { Key: windowsKey, DisplayText: 'Windows Attendee', EntityType: 'User', IsResolved: true,
          EntityData: { Email: 'attendee@example.test' } },
        { Key: 'unresolved', DisplayText: 'Unresolved', EntityType: 'User', IsResolved: false },
        { Key: 'group', DisplayText: 'Group', EntityType: 'SecGroup', IsResolved: true }
      ]);
      responseBody = JSON.stringify(format === 'value' ? { value: serializedPeople }
        : format === 'named' ? { ClientPeoplePickerSearchUser: serializedPeople }
        : { d: { ClientPeoplePickerSearchUser: serializedPeople } });
      return service.searchPeople('attendee').then(function(people: any[]): void {
        assert.deepEqual(people, [
          { id: 0, title: 'Trusted Attendee', loginName: trustedKey, email: '' },
          { id: 0, title: 'Windows Attendee', loginName: windowsKey, email: 'attendee@example.test' }
        ]);
      });
    });
  });

  it('accepts an empty directory search without treating it as an error', function(): Promise<void> {
    var service: any = new EventRegistrationService('https://example.test', undefined, 'Test', false);
    service.rest = rest;
    responseBody = '{"value":"[]"}';
    return service.searchPeople('absent').then(function(people: any[]): void {
      assert.deepEqual(people, []);
    });
  });

  [
    { body: '{}', message: 'unexpected people search response' },
    { body: '{"value":[]}', message: 'unexpected people search response' },
    { body: '{"value":"{}"}', message: 'invalid people search results' },
    { body: '{"value":"not JSON"}', message: '' }
  ].forEach(function(test: { body: string; message: string }): void {
    it('rejects malformed people search response ' + test.body, function(): Promise<void> {
      var service: any = new EventRegistrationService('https://example.test', undefined, 'Test', false);
      service.rest = rest;
      responseBody = test.body;
      return service.searchPeople('attendee').then(function(): void {
        assert.fail('Expected malformed people search to fail');
      }, function(error: Error): void {
        assert.instanceOf(error, Error);
        if (test.message) { assert.include(error.message, test.message); }
      });
    });
  });
});

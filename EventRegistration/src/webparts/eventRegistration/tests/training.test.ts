import { assert } from 'chai';
import { renderToStaticMarkup } from 'react-dom/server';
import EventRegistrationService from '../services/EventRegistrationService';
import EventRegistration from '../components/EventRegistration';
import { listSchemas, listTitle } from '../services/schema';

describe('Event Registration training workflows', function(): void {
  var service: any;
  var tables: { [key: string]: any[] };
  var versions: { [key: string]: number };
  var organizer: boolean;
  var actor: any;
  var reads: string[];
  var writes: any[];
  var directoryCalls: number;
  var missingEtag: boolean;
  var readFailure: string;

  function copy(value: any): any { return JSON.parse(JSON.stringify(value)); }
  function rejected(work: Promise<any>, message: string): Promise<void> {
    return work.then(function(): void { assert.fail('Expected failure: ' + message); }, function(error: Error): void {
      assert.include(error.message, message);
    });
  }
  function seedAssignment(required: boolean = true, personId: number = 1): any {
    var row = { Id: tables.assignments.length + 1, EREventId: 10, ERPersonId: personId, ERRequired: required,
      ERProgress: 'notStarted', ERAssignmentKey: '10:' + personId, ERHistory: '[]' };
    tables.assignments.push(row);
    return row;
  }
  function assignment(id: number = 1): Promise<any> {
    return service.getAssignments(organizer).then(function(rows: any[]): any {
      return rows.filter(function(row: any): boolean { return row.Id === id; })[0];
    });
  }
  function restricted(): void {
    tables.policy.push({ Id: 1, ERPolicyKey: 'default', ERAttendeeMode: 'restricted' });
    tables.eligible.push({ Id: 1, ERPersonKey: '1', ERPersonId: 1, ERActive: true,
      ERPerson: { Id: 1, Title: 'Participant', EMail: 'participant@example.test' } });
  }

  beforeEach(function(): void {
    service = new EventRegistrationService('https://example.test', undefined, 'Training', false, 77);
    tables = {};
    listSchemas.forEach(function(schema): void {
      tables[schema.key] = [];
      service.entityTypes[schema.key] = 'SP.Data.TestListItem';
    });
    tables.events.push({ Id: 10, Title: 'Safety Training', ERStatus: 'open', ERTrainingEnabled: true,
      ERTiming: 'anytime', EREnrollment: 'open', ERRegistrationMode: 'perOccurrence',
      ERMaxSeatsPerRegistration: 2, ERCompleteBy: new Date(Date.now() - 86400000).toISOString() });
    versions = {}; organizer = false; actor = { id: 1, title: 'Participant', loginName: 'participant@example.test' };
    reads = []; writes = []; directoryCalls = 0; missingEtag = false; readFailure = '';
    service.getCurrentUser = function(): Promise<any> { return Promise.resolve(copy(actor)); };
    service.isOrganizer = function(groupId: number): Promise<boolean> {
      assert.equal(groupId, 77, 'Management actions must use the configured organizer group');
      return Promise.resolve(organizer);
    };
    service.searchPeople = function(): Promise<any[]> { directoryCalls++; return Promise.resolve([{ id: 9, title: 'Directory Person' }]); };
    function identity(url: string): { key: string; id: number } {
      var schema = listSchemas.filter(function(candidate): boolean {
        return url.indexOf("getByTitle('" + listTitle('Training', candidate.key) + "')") >= 0;
      })[0];
      assert.isDefined(schema, url);
      var match = /\/items\((\d+)\)/.exec(url);
      return { key: schema.key, id: match ? Number(match[1]) : 0 };
    }
    service.rest = {
      escape: function(value: string): string { return value.replace(/'/g, "''"); },
      item: function(data: any): any { return data.d || data; },
      rows: function(data: any): any[] { return data.value; },
      get: function(url: string): Promise<any> {
        reads.push(url);
        var target = identity(url);
        if (readFailure === target.key) { return Promise.reject(new Error('Read failed: ' + target.key)); }
        if (target.key === 'eligible' && url.indexOf('ERPerson/LoginName') >= 0) {
          return Promise.reject(new Error("The query to field 'ERPerson/LoginName' is not valid."));
        }
        if (target.key === 'assignments' && /EREvent\/(ERTiming|ERCompleteBy)/.test(url)) {
          return Promise.reject(new Error('Custom event metadata cannot be expanded through this lookup.'));
        }
        var rows = copy(tables[target.key]);
        var query = decodeURIComponent(url);
        ['EREventId', 'ERPersonId', 'ERRegistrantId', 'ERRegistrationId', 'ERAttendeeId'].forEach(function(field: string): void {
          var filter = new RegExp(field + ' eq (\\d+)').exec(query);
          if (filter) { rows = rows.filter(function(row: any): boolean { return row[field] === Number(filter[1]); }); }
        });
        ['ERAssignmentKey', 'ERPersonKey'].forEach(function(field: string): void {
          var filter = new RegExp(field + " eq '([^']+)'").exec(query);
          if (filter) { rows = rows.filter(function(row: any): boolean { return row[field] === filter[1]; }); }
        });
        if (query.indexOf('ERActive eq 1') >= 0) { rows = rows.filter(function(row: any): boolean { return row.ERActive; }); }
        if (target.key === 'assignments') {
          rows.forEach(function(row: any): void {
            var event = tables.events.filter(function(item: any): boolean { return item.Id === row.EREventId; })[0];
            row.EREvent = event ? { Title: event.Title } : undefined;
            row.ERPerson = { Title: 'Person ' + row.ERPersonId, EMail: 'person' + row.ERPersonId + '@example.test' };
          });
        }
        var value = target.id ? rows.filter(function(row: any): boolean { return row.Id === target.id; })[0] : { value: rows };
        if (!value) { return Promise.reject(new Error('Item not found')); }
        return Promise.resolve({ data: value, response: { headers: { get: function(): string {
          return missingEtag ? undefined : '"' + (versions[target.key + ':' + target.id] || 1) + '"';
        } } } });
      },
      post: function(url: string, body: any, headers: any): Promise<any> {
        var target = identity(url);
        var key = target.key + ':' + target.id;
        if (target.id) {
          assert.equal(headers['IF-MATCH'], '"' + (versions[key] || 1) + '"', 'Never use wildcard item updates');
          if (headers['X-HTTP-Method'] === 'DELETE') {
            writes.push({ target, headers });
            tables[target.key] = tables[target.key].filter(function(candidate: any): boolean { return candidate.Id !== target.id; });
            return Promise.resolve({ data: {} });
          }
          var row = tables[target.key].filter(function(candidate: any): boolean { return candidate.Id === target.id; })[0];
          Object.keys(body).forEach(function(field: string): void { row[field] = body[field]; });
          versions[key] = (versions[key] || 1) + 1;
          writes.push({ target, body: copy(body), headers });
          return Promise.resolve({ data: copy(row) });
        }
        var unique = target.key === 'assignments' ? 'ERAssignmentKey' : target.key === 'policy' ? 'ERPolicyKey' : 'ERPersonKey';
        if (body[unique] && tables[target.key].some(function(row: any): boolean { return row[unique] === body[unique]; })) {
          return Promise.reject(new Error('Duplicate unique key'));
        }
        var created = { ...copy(body), Id: tables[target.key].length + 1 };
        tables[target.key].push(created);
        writes.push({ target, body: copy(body) });
        return Promise.resolve({ data: copy(created) });
      }
    };
  });

  it('defaults only a successfully read empty shared policy to Open', function(): Promise<void> {
    return service.getAttendeePolicy().then(function(policy: any): Promise<void> {
      assert.equal(policy.mode, 'open'); readFailure = 'policy';
      return rejected(service.searchAttendees('Person'), 'Read failed');
    }).then(function(): void { assert.equal(directoryCalls, 0); });
  });

  it('searches only the active roster in Restricted mode, without directory fallback', function(): Promise<void> {
    restricted();
    return service.searchAttendees('Part').then(function(rows: any[]): Promise<void> {
      assert.deepEqual(rows.map(function(row: any): number { return row.id; }), [1]);
      assert.equal(directoryCalls, 0);
      assert.include(decodeURIComponent(reads[reads.length - 1]), 'ERActive eq 1');
      readFailure = 'eligible';
      return rejected(service.searchAttendees('Part'), 'Read failed');
    }).then(function(): void { assert.equal(directoryCalls, 0); });
  });

  it('loads roster collections and item ETags using supported person projections without requiring a login name', function(): Promise<void> {
    restricted(); organizer = true;
    return service.getEligibleAttendees(false).then(function(rows: any[]): Promise<any[]> {
      assert.equal(rows[0].ERPerson.EMail, 'participant@example.test');
      return service.getEligibleAttendees(true);
    }).then(function(rows: any[]): Promise<any[]> {
      assert.equal(rows[0].etag, '"1"');
      assert.isUndefined(rows[0].ERPerson.LoginName);
      return service.searchAttendees('Part');
    }).then(function(people: any[]): void {
      assert.equal(people[0].id, 1);
      assert.equal(people[0].email, 'participant@example.test');
      assert.equal(people[0].loginName, '');
      var rosterReads = reads.filter(function(url: string): boolean { return url.indexOf("Eligible Attendees')/items") >= 0; });
      assert.isAbove(rosterReads.length, 0);
      rosterReads.forEach(function(url: string): void {
        assert.include(url, 'ERPerson/EMail');
        assert.notInclude(url, 'ERPerson/LoginName');
      });
    });
  });

  it('requires organizer authorization for roster, shared policy and Required assignment mutations', function(): Promise<void> {
    return rejected(service.addEligibleAttendee(actor), 'authorized organizer').then(function(): Promise<void> {
      return rejected(service.saveAttendeePolicy({ id: 0, etag: '', mode: 'open' }, 'restricted'), 'authorized organizer');
    }).then(function(): Promise<void> {
      return rejected(service.assignTraining(10, [actor], true), 'authorized organizer');
    }).then(function(): void { assert.lengthOf(writes, 0); });
  });

  it('preserves roster history and uses the displayed ETag when deactivating', function(): Promise<void> {
    restricted(); organizer = true;
    return service.getEligibleAttendees(true).then(function(rows: any[]): Promise<void> {
      versions['eligible:1'] = 2;
      return rejected(service.setEligibleAttendee(1, false, rows[0].etag), 'changed');
    }).then(function(): Promise<any[]> { return service.getEligibleAttendees(true); }).then(function(rows: any[]): Promise<void> {
      return service.setEligibleAttendee(1, false, rows[0].etag);
    }).then(function(): void { assert.lengthOf(tables.eligible, 1); assert.isFalse(tables.eligible[0].ERActive); });
  });

  it('removes only an inactive roster entry without deleting bookings or training history', function(): Promise<void> {
    restricted(); organizer = true; tables.eligible[0].ERActive = false;
    seedAssignment();
    tables.registrations.push({ Id: 2, ERRegistrantId: 1, ERStatus: 'confirmed' });
    tables.attendees.push({ Id: 3, ERAttendeeId: 1, ERRegistrationId: 2, ERStatus: 'confirmed' });
    var history = copy({ assignments: tables.assignments, registrations: tables.registrations, attendees: tables.attendees });
    return service.removeEligibleAttendee(1, '"1"').then(function(): void {
      assert.lengthOf(tables.eligible, 0);
      assert.lengthOf(writes, 1);
      assert.deepEqual(writes[0].target, { key: 'eligible', id: 1 });
      assert.equal(writes[0].headers['X-HTTP-Method'], 'DELETE');
      assert.equal(writes[0].headers['IF-MATCH'], '"1"');
      assert.deepEqual({ assignments: tables.assignments, registrations: tables.registrations, attendees: tables.attendees }, history);
    });
  });

  it('requires organizer access and deactivation before roster removal', function(): Promise<void> {
    restricted();
    return rejected(service.removeEligibleAttendee(1, '"1"'), 'authorized organizer').then(function(): Promise<void> {
      assert.lengthOf(reads, 0);
      organizer = true;
      return rejected(service.removeEligibleAttendee(1, '"1"'), 'Deactivate');
    }).then(function(): void {
      assert.lengthOf(tables.eligible, 1);
      assert.lengthOf(writes, 0);
    });
  });

  it('rejects stale, missing and wildcard displayed roster ETags without deleting', function(): Promise<void> {
    restricted(); organizer = true; tables.eligible[0].ERActive = false;
    versions['eligible:1'] = 2;
    return ['"1"', '', '*'].reduce(function(chain: Promise<void>, etag: string): Promise<void> {
      return chain.then(function(): Promise<void> { return rejected(service.removeEligibleAttendee(1, etag), 'changed'); });
    }, Promise.resolve()).then(function(): Promise<void> {
      missingEtag = true;
      return rejected(service.removeEligibleAttendee(1, '"2"'), 'exact item ETag');
    }).then(function(): void {
      assert.lengthOf(tables.eligible, 1);
      assert.lengthOf(writes, 0);
    });
  });

  it('keeps roster read and delete conflicts visible without retrying deletion', function(): Promise<void> {
    restricted(); organizer = true; tables.eligible[0].ERActive = false;
    readFailure = 'eligible';
    var attempts = 0;
    service.rest.post = function(): Promise<void> {
      attempts++;
      return Promise.reject(new Error('HTTP 412: roster entry changed after reading'));
    };
    return rejected(service.removeEligibleAttendee(1, '"1"'), 'Read failed').then(function(): Promise<void> {
      assert.equal(attempts, 0);
      readFailure = '';
      return rejected(service.removeEligibleAttendee(1, '"1"'), 'HTTP 412');
    }).then(function(): void {
      assert.equal(attempts, 1);
      assert.lengthOf(tables.eligible, 1);
    });
  });

  it('rejects a stale shared policy rather than creating another singleton row', function(): Promise<void> {
    organizer = true;
    return service.saveAttendeePolicy({ id: 0, etag: '', mode: 'open' }, 'restricted').then(function(): Promise<void> {
      return rejected(service.saveAttendeePolicy({ id: 0, etag: '', mode: 'open' }, 'open'), 'changed');
    }).then(function(): void { assert.lengthOf(tables.policy, 1); assert.equal(tables.policy[0].ERAttendeeMode, 'restricted'); });
  });

  it('enforces active eligibility again at assignment creation and rejects duplicate people', function(): Promise<void> {
    restricted(); organizer = true; tables.eligible[0].ERActive = false;
    return rejected(service.assignTraining(10, [actor], true), 'not active').then(function(): Promise<void> {
      tables.eligible[0].ERActive = true;
      return rejected(service.assignTraining(10, [actor, actor], true), 'distinct');
    }).then(function(): void { assert.lengthOf(tables.assignments, 0); });
  });

  it('self-enrolls only the caller as Optional and blocks Assigned Only self-enrollment', function(): Promise<void> {
    return rejected(service.assignTraining(10, [{ id: 2, title: 'Other' }], false, true), 'self-enrollment')
      .then(function(): Promise<void> { return service.assignTraining(10, [actor], false, true); })
      .then(function(): Promise<void> {
        assert.isFalse(tables.assignments[0].ERRequired);
        tables.events[0].EREnrollment = 'assigned';
        return rejected(service.assignTraining(10, [actor], false, true), 'self-enrollment');
      });
  });

  it('uses the unique event/person key to prevent concurrent duplicate assignments', function(): Promise<void> {
    organizer = true;
    var attempts = [service.assignTraining(10, [actor], true), service.assignTraining(10, [actor], true)];
    return Promise.all(attempts.map(function(attempt: Promise<void>): Promise<string> {
      return attempt.then(function(): string { return 'saved'; }, function(error: Error): string {
        assert.include(error.message, 'Duplicate unique key'); return 'rejected';
      });
    })).then(function(results: string[]): void {
      assert.deepEqual(results.sort(), ['rejected', 'saved']); assert.lengthOf(tables.assignments, 1);
    });
  });

  it('completes overdue training through submission and organizer confirmation, retaining actual completion time', function(): Promise<void> {
    seedAssignment();
    var completedOn = new Date(Date.now() - 3600000).toISOString();
    return assignment().then(function(row: any): Promise<void> {
      return service.updateAssignment(row.Id, row.etag, 'inProgress');
    }).then(function(): Promise<any> { return assignment(); }).then(function(row: any): Promise<void> {
      return service.updateAssignment(row.Id, row.etag, 'submitted', { completedOn, evidence: 'https://example.test/evidence', notes: 'Finished' });
    }).then(function(): Promise<any> { return assignment(); }).then(function(row: any): Promise<void> {
      assert.equal(row.ERCompletedOn, completedOn);
      return rejected(service.updateAssignment(row.Id, row.etag, 'completed'), 'not permitted');
    }).then(function(): Promise<any> { organizer = true; actor.id = 7; return assignment(); }).then(function(row: any): Promise<void> {
      return service.updateAssignment(row.Id, row.etag, 'completed');
    }).then(function(): void {
      var row = tables.assignments[0];
      assert.equal(row.ERCompletedOn, completedOn); assert.equal(row.ERConfirmedById, 7); assert.isDefined(row.ERConfirmedOn);
      assert.lengthOf(JSON.parse(row.ERHistory), 3); assert.equal(row.EREvidenceUrl, 'https://example.test/evidence');
    });
  });

  it('blocks participant requirement changes, withdrawal of Required work and transitions on other people', function(): Promise<void> {
    seedAssignment();
    return assignment().then(function(row: any): Promise<void> {
      return rejected(service.updateAssignment(1, row.etag, 'notStarted', { required: false }), 'cannot change');
    }).then(function(): Promise<any> { return assignment(); }).then(function(row: any): Promise<void> {
      return rejected(service.updateAssignment(1, row.etag, 'withdrawn', { notes: 'Skip' }), 'not permitted');
    }).then(function(): Promise<void> {
      actor.id = 2; return rejected(service.updateAssignment(1, '"1"', 'inProgress'), 'cannot change');
    }).then(function(): void { assert.lengthOf(writes, 0); });
  });

  it('preserves actual completion when an organizer changes a submitted assignment requirement', function(): Promise<void> {
    var row = seedAssignment();
    row.ERProgress = 'submitted';
    row.ERCompletedOn = '2026-01-02T10:00:00.000Z';
    organizer = true;
    return service.updateAssignment(row.Id, '"1"', 'submitted', { required: false }).then(function(): void {
      assert.isFalse(tables.assignments[0].ERRequired);
      assert.equal(tables.assignments[0].ERCompletedOn, '2026-01-02T10:00:00.000Z');
      assert.equal(JSON.parse(tables.assignments[0].ERHistory)[0].required, false);
    });
  });

  it('rejects stale or missing ETags, future completion dates and unsafe evidence links without writes', function(): Promise<void> {
    seedAssignment();
    return rejected(service.updateAssignment(1, '"old"', 'inProgress'), 'changed').then(function(): Promise<void> {
      missingEtag = true; return rejected(service.updateAssignment(1, '"1"', 'inProgress'), 'exact item ETag');
    }).then(function(): Promise<void> {
      missingEtag = false;
      return rejected(service.updateAssignment(1, '"1"', 'submitted', { completedOn: new Date(Date.now() + 86400000).toISOString() }), 'future');
    }).then(function(): Promise<void> {
      return rejected(service.updateAssignment(1, '"1"', 'submitted', { evidence: 'javascript:alert(1)' }), 'HTTP or HTTPS');
    }).then(function(): void { assert.lengthOf(writes, 0); });
  });

  it('preserves completion access after roster deactivation and retains waived history', function(): Promise<void> {
    restricted(); tables.eligible[0].ERActive = false; seedAssignment();
    return service.updateAssignment(1, '"1"', 'submitted').then(function(): Promise<any> {
      organizer = true; return assignment();
    }).then(function(row: any): Promise<void> {
      return rejected(service.updateAssignment(1, row.etag, 'waived'), 'reason is required');
    }).then(function(): Promise<any> { return assignment(); }).then(function(row: any): Promise<void> {
      return service.updateAssignment(1, row.etag, 'waived', { notes: 'Prior equivalent training' });
    }).then(function(): Promise<any> { return assignment(); }).then(function(row: any): Promise<void> {
      assert.lengthOf(JSON.parse(row.ERHistory), 2);
      return rejected(service.updateAssignment(1, row.etag, 'notStarted'), 'finalized');
    });
  });

  it('requests only the current participant assignments and rejects organizer-wide reads without authorization', function(): Promise<void> {
    seedAssignment(); seedAssignment(false, 2);
    return service.getAssignments().then(function(rows: any[]): Promise<void> {
      assert.lengthOf(rows, 1); assert.equal(rows[0].ERPersonId, 1);
      assert.isTrue(reads.some(function(url: string): boolean { return url.indexOf('&$filter=ERPersonId eq 1') >= 0; }));
      return rejected(service.getAssignments(true), 'authorized organizer');
    });
  });

  it('reads event metadata directly once per distinct assigned event, including closed events, and refreshes it on reload', function(): Promise<void> {
    organizer = true;
    seedAssignment(); seedAssignment(false, 2);
    tables.events[0].ERStatus = 'closed';
    tables.events.push({ Id: 20, Title: 'Other Training', ERStatus: 'closed', ERTiming: 'scheduled', ERCompleteBy: '2026-01-03T10:00:00Z' });
    var other = seedAssignment(false, 3);
    other.EREventId = 20; other.ERAssignmentKey = '20:3';
    return service.getAssignments(true).then(function(rows: any[]): Promise<any[]> {
      assert.equal(rows[0].EREvent.ERCompleteBy, tables.events[0].ERCompleteBy);
      assert.equal(rows[1].EREvent.ERTiming, 'anytime');
      assert.equal(rows[2].EREvent.Title, 'Other Training');
      assert.equal(rows[2].EREvent.ERCompleteBy, '2026-01-03T10:00:00Z');
      assert.equal(rows[2].etag, '"1"');
      var eventReads = reads.filter(function(url: string): boolean { return url.indexOf("Training Events')/items(") >= 0; });
      assert.lengthOf(eventReads, 2);
      eventReads.forEach(function(url: string): void { assert.include(url, '?$select=Id,Title,ERCompleteBy,ERTiming'); });
      reads.filter(function(url: string): boolean { return url.indexOf("Training Assignments')/items") >= 0; }).forEach(function(url: string): void {
        assert.notMatch(url, /EREvent\/(ERTiming|ERCompleteBy)/);
      });
      tables.events[0].ERCompleteBy = '2027-01-01T10:00:00Z';
      return service.getAssignments(true);
    }).then(function(rows: any[]): void {
      assert.equal(rows[0].EREvent.ERCompleteBy, '2027-01-01T10:00:00Z');
    });
  });

  it('keeps event metadata read failures visible instead of showing an assignment without its deadline', function(): Promise<void> {
    seedAssignment(); readFailure = 'events';
    return rejected(service.getAssignments(), 'Read failed: events');
  });

  it('does not request parent event metadata when no assignments exist', function(): Promise<void> {
    return service.getAssignments().then(function(rows: any[]): void {
      assert.lengthOf(rows, 0);
      assert.isFalse(reads.some(function(url: string): boolean { return url.indexOf("Training Events')/items") >= 0; }));
    });
  });

  it('does not generate sessions for Anytime training and requires a valid deadline', function(): Promise<void> {
    return service.generateSessionsForEvent(tables.events[0], {}).then(function(summary: any): Promise<void> {
      assert.equal(summary.created, 0); assert.lengthOf(writes, 0); assert.lengthOf(reads, 0);
      return rejected(service.saveEvent({ title: 'Training', maxSeatsPerRegistration: 1, timing: 'anytime' }), 'Complete By');
    });
  });

  it('checks the authoritative event, eligibility and Assigned Only requirement before booking', function(): Promise<void> {
    tables.events[0].ERTiming = 'scheduled'; tables.events[0].EREnrollment = 'assigned';
    var bookings = 0;
    service.getSessions = function(): Promise<any[]> { return Promise.resolve([{ Id: 20, EREventId: 10 }]); };
    service.registerBooking = function(request: any): Promise<any> {
      bookings++; assert.equal(request.event.EREnrollment, 'assigned'); return Promise.resolve({});
    };
    var request = { event: { Id: 10, EREnrollment: 'open' }, session: { Id: 20 }, scope: 'perOccurrence', registrant: actor, attendees: [actor] };
    return rejected(service.register(request), 'active assignment').then(function(): Promise<any> {
      seedAssignment(); return service.register(request);
    }).then(function(): Promise<void> {
      assert.equal(bookings, 1); restricted(); tables.eligible[0].ERActive = false;
      return rejected(service.register(request), 'not active');
    }).then(function(): void { assert.equal(bookings, 1); });
  });

  it('protects Required attendees before releasing any registration slots', function(): Promise<void> {
    seedAssignment();
    var releases = 0;
    service.registrationState = function(): Promise<any> { return Promise.resolve({
      registration: { Id: 8, ERRegistrantId: 1, EREventId: 10, ERStatus: 'confirmed' }, etag: '"1"'
    }); };
    service.getAttendees = function(): Promise<any[]> { return Promise.resolve([
      { Id: 4, ERRegistrationId: 8, ERPersonId: 1, ERAttendeeId: 1, ERSessionId: 20, ERStatus: 'confirmed' }
    ]); };
    service.releaseAttendeeSlots = function(): Promise<string[]> { releases++; return Promise.resolve([]); };
    return rejected(service.cancelRegistration({ Id: 8 }, actor, false), 'Required assignment').then(function(): void {
      assert.equal(releases, 0);
    });
  });

  it('preserves legacy Scheduled booking defaults when training and policy are unused', function(): Promise<void> {
    delete tables.events[0].ERTiming; delete tables.events[0].ERTrainingEnabled; delete tables.events[0].EREnrollment;
    service.getSessions = function(): Promise<any[]> { return Promise.resolve([{ Id: 20, EREventId: 10 }]); };
    service.registerBooking = function(request: any): Promise<any> {
      assert.equal(request.session.Id, 20); assert.isUndefined(request.event.ERTrainingEnabled); return Promise.resolve({ status: 'confirmed' });
    };
    return service.register({ event: { Id: 10 }, session: { Id: 20 }, scope: 'perOccurrence', registrant: actor, attendees: [actor] })
      .then(function(result: any): void { assert.equal(result.status, 'confirmed'); });
  });

  it('renders Anytime catalog entries without sessions, hides session settings and keeps overdue assignments visible', function(): void {
    var component: any = new EventRegistration({ webUrl: 'https://example.test', listPrefix: 'Training', organizerGroupId: 77,
      enableDiagnostics: false, buttonDisplayMode: 'text', displayMode: 'catalog' } as any);
    component.state = { ...component.state, loading: false, initialized: true, events: tables.events, user: actor,
      draft: { ...component.state.draft, timing: 'anytime', trainingEnabled: true, completeBy: '2026-01-01T10:00' } };
    var html = renderToStaticMarkup(component.render());
    assert.include(html, 'Safety Training'); assert.include(html, 'Anytime'); assert.notInclude(html, 'Availability loading');
    var editor = renderToStaticMarkup(component.renderEventsAdmin());
    assert.include(editor, 'Complete By'); assert.include(editor, 'Save Anytime Event');
    assert.notInclude(editor, 'First session starts'); assert.notInclude(editor, 'Waitlist capacity');
    seedAssignment();
    component.state.assignments = [{ ...tables.assignments[0], EREvent: tables.events[0] }];
    var assignments = renderToStaticMarkup(component.renderAssignments(false));
    assert.include(assignments, 'Overdue'); assert.include(assignments, 'Submit For Review');
    assert.notInclude(assignments, 'Make Optional'); assert.notInclude(assignments, 'Withdraw Optional Assignment');
  });

  it('loads personal owned and named-attendee history without reading unrelated attendee collections', function(): Promise<void> {
    tables.registrations = [
      { Id: 2, ERRegistrantId: 1, EREventId: 10 },
      { Id: 3, ERRegistrantId: 9, EREventId: 10 },
      { Id: 4, ERRegistrantId: 8, EREventId: 10 }
    ];
    tables.attendees = [
      { Id: 1, ERRegistrationId: 2, ERAttendeeId: 8, ERSessionId: 20 },
      { Id: 2, ERRegistrationId: 3, ERAttendeeId: 1, ERSessionId: 20 },
      { Id: 3, ERRegistrationId: 3, ERAttendeeId: 1, ERSessionId: 21 },
      { Id: 4, ERRegistrationId: 3, ERAttendeeId: 8, ERSessionId: 21 },
      { Id: 5, ERRegistrationId: 4, ERAttendeeId: 8, ERSessionId: 21 }
    ];
    tables.sessions = [{ Id: 20, Title: 'Past Closed Session', ERStatus: 'closed' }, { Id: 21, Title: 'Future Session' }];
    return service.getRegistrationOverview().then(function(result: any): void {
      assert.deepEqual(result.registrations.map(function(row: any): number { return row.Id; }), [3, 2]);
      assert.sameMembers(result.attendees.map(function(row: any): number { return row.Id; }), [1, 2, 3]);
      assert.sameMembers(result.sessions.map(function(row: any): number { return row.Id; }), [20, 21]);
      var urls = reads.map(decodeURIComponent);
      assert.equal(urls.filter(function(url: string): boolean { return url.indexOf('/items(3)?') >= 0; }).length, 1);
      assert.equal(urls.filter(function(url: string): boolean { return url.indexOf("Sessions')/items(20)") >= 0; }).length, 1);
      urls.filter(function(url: string): boolean { return url.indexOf("Registration Attendees')/items?") >= 0; })
        .forEach(function(url: string): void { assert.match(url, /ERAttendeeId eq 1|ERRegistrationId eq 2/); });
    });
  });

  it('pages personal attendee history and does not issue historical session reads for empty history', function(): Promise<void> {
    return service.getRegistrationOverview().then(function(empty: any): Promise<any> {
      assert.lengthOf(empty.sessions, 0);
      assert.isFalse(reads.some(function(url: string): boolean { return /Sessions'\)\/items/.test(url); }));
      tables.registrations = [{ Id: 2, ERRegistrantId: 9 }, { Id: 3, ERRegistrantId: 9 }];
      tables.attendees = [{ Id: 1, ERRegistrationId: 2, ERAttendeeId: 1 }];
      var originalGet = service.rest.get;
      service.rest.get = function(url: string): Promise<any> {
        if (url.indexOf('$skiptoken=late') >= 0) {
          return Promise.resolve({ data: { value: [{ Id: 2, ERRegistrationId: 3, ERAttendeeId: 1 }] } });
        }
        return originalGet(url).then(function(result: any): any {
          if (url.indexOf("Registration Attendees')/items?") >= 0) { result.data['odata.nextLink'] = url + '&$skiptoken=late'; }
          return result;
        });
      };
      return service.getRegistrationOverview();
    }).then(function(result: any): void { assert.lengthOf(result.registrations, 2); assert.lengthOf(result.attendees, 2); });
  });

  it('rejects unauthorized organizer history, mismatched personal data and historical read failures', function(): Promise<void> {
    return rejected(service.getRegistrationOverview(true), 'authorized organizer').then(function(): Promise<void> {
      assert.lengthOf(reads, 0);
      tables.attendees = [{ Id: 1, ERRegistrationId: 2, ERAttendeeId: 1 }];
      tables.registrations = [{ Id: 2, ERRegistrantId: 9, ERSessionId: 20 }];
      readFailure = 'sessions';
      return rejected(service.getRegistrationOverview(), 'Read failed: sessions');
    }).then(function(): Promise<void> {
      readFailure = '';
      service.getAttendees = function(): Promise<any[]> { return Promise.resolve([{ ERAttendeeId: 99 }]); };
      return rejected(service.getRegistrationOverview(), 'another person');
    });
  });
});

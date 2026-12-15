import { assert } from 'chai';
import { defaultPlanningSettings, previewPlan, IEventPlan, IPlanningDecision, planningInstant, federalPlanningHolidays,
  addHolidayYear, validatePlanningSettings, parsePlanningCsv, planningCsv } from '../helpers/planning';
import { reviewPlanImport, eventPlansCsvRows, planImportColumns } from '../helpers/planImport';
import PlanningService from '../services/PlanningService';
import { generateOccurrences } from '../helpers/recurrence';
import EventRegistrationService from '../services/EventRegistrationService';

describe('Reusable event planning', function(): void {
  function plan(): IEventPlan {
    return { key: 'mechanics', title: 'Mechanic Training', revision: 1, capacity: 2, waitlistCapacity: 1,
      exposed: false, allowUnregister: true, subjects: [
        { key: 'safety', title: 'Safety', order: 1, days: 1, hours: 4, minutes: 0, location: 'Room A' }
      ] };
  }
  function decision(): IPlanningDecision { return { continuation: 'continue', includeNonWorkingDays: false, includeExcludedDates: false }; }
  it('schedules a day plus four hours as twelve instructional hours, excluding lunch and weekends', function(): void {
    var settings = defaultPlanningSettings(); settings.timezone = 'America/New_York';
    var result = previewPlan(plan(), settings, '2027-01-08T08:00', decision());
    assert.isFalse(result.blocked);
    assert.equal(result.subjects[0].minutes, 720);
    assert.deepEqual(result.subjects[0].segments, [
      { start: '2027-01-08T13:00:00.000Z', end: '2027-01-08T17:00:00.000Z' },
      { start: '2027-01-08T18:00:00.000Z', end: '2027-01-08T22:00:00.000Z' },
      { start: '2027-01-11T13:00:00.000Z', end: '2027-01-11T17:00:00.000Z' }
    ]);
    assert.isAtLeast(result.warnings.filter(function(text): boolean { return text.indexOf('Non-Working') >= 0; }).length, 2);
  });
  it('blocks implicit class splitting and reports the exact shortfall', function(): void {
    var settings = defaultPlanningSettings(); settings.timezone = 'UTC';
    var value = plan(); value.subjects[0].days = 0; value.subjects[0].hours = 3;
    var options = decision(); options.continuation = 'stop';
    var result = previewPlan(value, settings, '2027-01-04T16:00', options);
    assert.isTrue(result.blocked); assert.include(result.warnings[0], '120 instructional minutes');
    options.continuation = 'overtime';
    result = previewPlan(value, settings, '2027-01-04T16:00', options);
    assert.isFalse(result.blocked); assert.equal(result.subjects[0].segments[0].end, '2027-01-04T19:00:00.000Z');
  });
  it('honors explicit weekend and named-date overrides without changing global settings', function(): void {
    var settings = defaultPlanningSettings(); settings.timezone = 'UTC';
    settings.exclusions = [{ date: '2027-01-09', title: 'Family Day' }];
    var value = plan(); value.subjects[0].days = 0; value.subjects[0].hours = 1;
    var before = JSON.stringify(settings); var options = decision();
    var normal = previewPlan(value, settings, '2027-01-09T08:00', options);
    assert.equal(normal.subjects[0].segments[0].start, '2027-01-11T08:00:00.000Z');
    options.includeExcludedDates = true; options.includeNonWorkingDays = true;
    var overridden = previewPlan(value, settings, '2027-01-09T08:00', options);
    assert.equal(overridden.subjects[0].segments[0].start, '2027-01-09T08:00:00.000Z');
    assert.equal(JSON.stringify(settings), before);
  });
  it('rejects invalid timezone, missing timezone, nonexistent and ambiguous DST times', function(): void {
    var settings = defaultPlanningSettings();
    assert.throws(function(): void { previewPlan(plan(), settings, '2027-01-04T08:00', decision()); }, 'No timezone');
    settings.timezone = 'Not/A_Timezone';
    assert.throws(function(): void { previewPlan(plan(), settings, '2027-01-04T08:00', decision(), 'UTC'); }, 'Invalid timezone');
    assert.throws(function(): void { planningInstant('2027-03-14T02:30', 'America/New_York'); }, 'nonexistent');
    assert.throws(function(): void { planningInstant('2027-11-07T01:30', 'America/New_York'); }, 'ambiguous');
  });
  it('applies browser fallback only when global timezone is unset', function(): void {
    var settings = defaultPlanningSettings();
    var result = previewPlan(plan(), settings, '2027-01-04T08:00', decision(), 'America/Los_Angeles');
    assert.equal(result.timezone, 'America/Los_Angeles');
    assert.equal(result.subjects[0].segments[0].start, '2027-01-04T16:00:00.000Z');
  });
  it('keeps recurring global wall-clock times stable across DST independently of browser timezone', function(): void {
    var occurrences = generateOccurrences(10, new Date('2027-03-13T13:00:00Z'), new Date('2027-03-13T14:00:00Z'),
      { type: 'daily', interval: 1, weekdays: [], until: new Date('2027-03-15T12:00:00Z'), timezone: 'America/New_York' });
    assert.deepEqual(occurrences.map(function(row): string { return row.start.toISOString(); }),
      ['2027-03-13T13:00:00.000Z', '2027-03-14T12:00:00.000Z', '2027-03-15T12:00:00.000Z']);
  });
  it('loads the explicitly selected cancelled session without widening the public query to closed sessions', async function(): Promise<void> {
    var service: any = new EventRegistrationService('https://example.test', undefined, 'Training', false, 77);
    var query = '';
    service.getRows = async function(key: string, value: string): Promise<any[]> { query = value; return []; };
    await service.getSessions(7, false, 42);
    assert.include(query, "EREventId eq 7 and ((ERStatus eq 'open' and EREnd ge datetime'");
    assert.include(query, "or (Id eq 42 and ERStatus eq 'cancelled'))");
    await service.getSessions(7, false);
    assert.notInclude(query, "ERStatus eq 'cancelled'");
  });
  it('validates net working hours and rejects overlapping breaks', function(): void {
    var settings = defaultPlanningSettings(); settings.hoursPerDay = 9;
    assert.throws(function(): void { validatePlanningSettings(settings); }, 'minus lunch');
    settings.hoursPerDay = 8; settings.breaks.push({ title: 'Break', start: '12:30', end: '12:45' });
    assert.throws(function(): void { validatePlanningSettings(settings); }, 'overlap');
  });
  it('accepts a forward manual start and rejects overlap with the preceding subject', function(): void {
    var settings = defaultPlanningSettings(); settings.timezone = 'UTC';
    var value = plan(); value.subjects[0].days = 0; value.subjects[0].hours = 1;
    value.subjects.push({ key: 'next', title: 'Next', order: 2, days: 0, hours: 1, minutes: 0, location: '' });
    var options = decision(); options.startOverrides = { next: '2027-01-05T08:00' };
    assert.equal(previewPlan(value, settings, '2027-01-04T08:00', options).subjects[1].segments[0].start, '2027-01-05T08:00:00.000Z');
    options.startOverrides.next = '2027-01-04T08:30';
    assert.throws(function(): void { previewPlan(value, settings, '2027-01-04T08:00', options); }, 'overlap');
  });
  it('reserves the parent sentinel while accepting ordinary prototype-like external subject keys', function(): void {
    var settings = defaultPlanningSettings(); settings.timezone = 'UTC';
    var value = plan(); value.subjects[0].key = 'constructor';
    var options = decision(); options.startOverrides = {};
    assert.isFalse(previewPlan(value, settings, '2027-01-04T08:00', options).blocked);
    value.subjects[0].key = 'parent';
    assert.throws(function(): void { previewPlan(value, settings, '2027-01-04T08:00', options); }, 'reserved');
  });
  it('generates movable and cross-year observed federal holidays and preserves annual overrides', function(): void {
    var holidays = federalPlanningHolidays(2021);
    assert.include(holidays.map(function(day): string { return day.date; }), '2021-12-31');
    assert.equal(holidays.filter(function(day): boolean { return day.title === 'Thanksgiving Day'; })[0].date, '2021-11-25');
    var settings = addHolidayYear(defaultPlanningSettings(), 2027);
    settings.exclusions = settings.exclusions.filter(function(day): boolean { return day.date !== '2027-01-01'; });
    assert.throws(function(): void { addHolidayYear(settings, 2027); }, 'already initialized');
    assert.isFalse(settings.exclusions.some(function(day): boolean { return day.date === '2027-01-01'; }));
  });

  describe('Plan generation snapshots and native access', function(): void {
    var service: any; var tables: { [key: string]: any[] }; var events: any[]; var bookings: any[];
    var run: any; var failChild: boolean;
    function copy(value: any): any { return JSON.parse(JSON.stringify(value)); }
    beforeEach(function(): void {
      service = new PlanningService('https://example.test', undefined, 'Training', false, 77, 88);
      tables = { planRuns: [], participation: [], planSeats: [] }; events = []; bookings = []; failChild = false;
      service.organizer = async function(): Promise<void> { return; };
      service.assertNativeAccess = async function(): Promise<void> { return; };
      service.protectRecord = async function(): Promise<void> { return; };
      service.find = async function(key: string, identity: string): Promise<any> {
        var row = tables[key].filter(function(item): boolean { return item.key === identity; })[0];
        return row ? copy(row) : undefined;
      };
      service.read = async function(key: string, id: number): Promise<any> {
        return copy(tables[key].filter(function(item): boolean { return item.Id === id; })[0]);
      };
      service.write = async function(key: string, identity: string, value: any, existing?: any): Promise<any> {
        var index = tables[key].map(function(item): string { return item.key; }).indexOf(identity);
        if (existing && (index < 0 || existing.etag !== tables[key][index].etag)) { throw new Error('HTTP 412'); }
        if (!existing && index >= 0) { throw new Error('Duplicate unique key'); }
        var record = { Id: existing ? existing.Id : tables[key].length + 1, key: identity, value: copy(value),
          etag: '"' + (existing ? Number(existing.etag.replace(/"/g, '')) + 1 : 1) + '"' };
        if (index >= 0) { tables[key][index] = record; } else { tables[key].push(record); }
        return copy(record);
      };
      service.events.getCurrentUser = async function(): Promise<any> { return { id: 9 }; };
      service.events.getEvents = async function(): Promise<any[]> { return copy(events); };
      service.events.saveEvent = async function(draft: any): Promise<any> {
        if (draft.planParentId && failChild) { throw new Error('Interrupted child creation'); }
        var event = { Id: events.length + 10, Title: draft.title, ERStatus: draft.status,
          EROrganizerId: draft.organizerId, ERGenerationKey: draft.generationKey, ERPlanSnapshot: draft.planSnapshot };
        events.push(event); return copy(event);
      };
      service.events.generateSessionsForEvent = async function(): Promise<void> { return; };
      service.events.getRegistrationOverview = async function(): Promise<any> { return { attendees: copy(bookings) }; };
      service.events.reservePlannedAttendee = async function(event: any, person: any): Promise<any> {
        var attendee = { Id: bookings.length + 1, ERRegistrationId: bookings.length + 1, EREventId: event.Id,
          ERAttendeeId: person.id, ERStatus: bookings.length < 2 ? 'confirmed' : 'waitlisted' };
        bookings.push(attendee); return { attendees: [copy(attendee)] };
      };
      service.events.publishPlannedEvent = async function(event: any): Promise<void> {
        events.filter(function(row): boolean { return row.Id === event.Id; })[0].ERStatus = 'open';
      };
      var settings = defaultPlanningSettings(); settings.timezone = 'UTC';
      var plan: IEventPlan = { key: 'p', title: 'Plan', revision: 1, capacity: 2, waitlistCapacity: 1,
        exposed: true, allowUnregister: true, subjects: [{ key: 'a', title: 'Subject', order: 1, days: 0, hours: 1, minutes: 0, location: 'Room' }] };
      var options: IPlanningDecision = { continuation: 'stop', includeNonWorkingDays: false, includeExcludedDates: false };
      run = { key: 'January', plan: plan, settings: settings, start: '2027-01-04T08:00',
        preview: previewPlan(plan, settings, '2027-01-04T08:00', options), decision: options,
        parentId: 0, children: {}, ownerId: 9, owners: { a: 10 }, childManagement: true,
        cohort: [1, 2, 3].map(function(id): any { return { id: id, title: 'Person ' + id }; }),
        state: 'generating', created: '2026-12-14T00:00:00.000Z' };
    });
    it('creates cohort/waitlist snapshots and reuses them on retry without duplicate events or registrations', async function(): Promise<void> {
      await service.generate(copy(run));
      assert.lengthOf(events, 2); assert.lengthOf(bookings, 3); assert.lengthOf(tables.participation, 6);
      assert.lengthOf(tables.planSeats, 2);
      assert.equal(tables.participation.filter(function(row): boolean { return row.key === 'January:parent:3'; })[0].value.membership, 'waitlisted');
      assert.equal(events[0].ERStatus, 'open'); assert.equal(events[1].ERStatus, 'closed');
      await service.generate(copy(run));
      assert.lengthOf(events, 2); assert.lengthOf(bookings, 3); assert.lengthOf(tables.participation, 6);
      assert.equal(tables.planRuns[0].value.plan.revision, 1);
    });
    it('retains an interrupted manifest, requires explicit unlock and resumes without recreating the parent', async function(): Promise<void> {
      failChild = true;
      try { await service.generate(copy(run)); assert.fail('Expected interruption'); }
      catch (error) { assert.include(error.message, 'Interrupted child'); }
      assert.lengthOf(events, 1); assert.isAbove(tables.planRuns[0].value.parentId, 0);
      try { await service.generate(copy(run)); assert.fail('Expected generation lock'); }
      catch (error) { assert.include(error.message, 'locked'); }
      tables.planRuns[0].value.lease = '2020-01-01T00:00:00.000Z';
      await service.unlockGeneration(copy(tables.planRuns[0]));
      failChild = false;
      await service.generate(copy(run));
      assert.lengthOf(events, 2); assert.lengthOf(bookings, 3);
    });
    it('synchronizes withdrawals with durable history before freeing child capacity and does not repeat the audit', async function(): Promise<void> {
      await service.generate(copy(run));
      bookings.forEach(function(row): void { row.ERAttendee = run.cohort.filter(function(person): boolean { return person.id === row.ERAttendeeId; })[0]; });
      bookings[0].ERStatus = 'cancelled';
      service.records = async function(key: string): Promise<any[]> { return copy(tables[key]); };
      await service.syncOverallRosters();
      var subject = tables.participation.filter(function(row): boolean { return row.key === 'January:a:1'; })[0];
      assert.equal(subject.value.membership, 'withdrawn');
      assert.lengthOf(subject.value.history, 1); assert.lengthOf(subject.value.pendingActions, 1);
      assert.equal(tables.planSeats[0].value.personId, 0);
      await service.syncOverallRosters();
      subject = tables.participation.filter(function(row): boolean { return row.key === 'January:a:1'; })[0];
      assert.lengthOf(subject.value.history, 1); assert.lengthOf(subject.value.pendingActions, 1);
    });
    it('initializes standalone session outcomes without overwriting their historical schedule on later sync', async function(): Promise<void> {
      events.push({ Id: 25, Title: 'Briefing', EROrganizerId: 9 });
      bookings.push({ Id: 1, EREventId: 25, ERSessionId: 30, ERRegistrationId: 40,
        ERAttendeeId: 1, ERAttendee: { id: 1, title: 'Person' }, ERStatus: 'confirmed' });
      var sessions = [{ Id: 30, EREventId: 25, Title: 'Briefing Session', ERStart: '2027-01-04T08:00:00Z',
        EREnd: '2027-01-04T09:00:00Z', ERCapacity: 10 }];
      service.records = async function(key: string): Promise<any[]> { return copy(tables[key]); };
      service.events.getRegistrationOverview = async function(): Promise<any> { return { attendees: copy(bookings), sessions: copy(sessions) }; };
      await service.syncOverallRosters();
      assert.lengthOf(tables.participation, 1); assert.equal(tables.participation[0].value.minutes, 60);
      assert.deepEqual(tables.participation[0].value.ownerIds, [9]);
      sessions[0].ERStart = '2027-02-04T08:00:00Z';
      await service.syncOverallRosters();
      assert.lengthOf(tables.participation, 1);
      assert.equal(tables.participation[0].value.scheduled[0].start, '2027-01-04T08:00:00Z');
    });
    it('reads compact/verbose native grants, rejects broad access and preserves idempotent owner/person grants', async function(): Promise<void> {
      var native: any = new PlanningService('https://example.test', undefined, 'Training', false, 77, 88);
      native.organizer = async function(): Promise<void> { return; };
      native.events.getCurrentUser = async function(): Promise<any> { return { id: 9, isSiteAdmin: true }; };
      native.nativeRoles = async function(): Promise<any> { return { full: 1, read: 2, edit: 3 }; };
      var inherited = false; var grants: any[] = [{ PrincipalId: 77, Member: { Title: 'Organizers' },
        RoleDefinitionBindings: [{ Id: 1, Name: 'Full Control' }] }];
      var posts = 0;
      native.rest = { escape: function(value: string): string { return value; }, item: function(data: any): any { return data; },
        rows: function(data: any): any[] { return data.value; },
        get: async function(path: string): Promise<any> {
          return { data: path.indexOf('roleassignments') >= 0 ? { value: grants }
            : path.indexOf('siteusers') >= 0 ? { value: [{ Id: 9 }] } : { HasUniqueRoleAssignments: !inherited } };
        },
        post: async function(): Promise<void> { posts++; }
      };
      await native.assertNativeAccess();
      grants[0].RoleDefinitionBindings = { results: [{ Id: 1, Name: 'Full Control' }] };
      await native.assertNativeAccess();
      inherited = true;
      try { await native.assertNativeAccess(); assert.fail('Expected inherited access rejection'); }
      catch (error) { assert.include(error.message, 'not configured'); }
      inherited = false; grants.push({ PrincipalId: 100, Member: { Title: 'Visitors' }, RoleDefinitionBindings: [{ Id: 2, Name: 'Read' }] });
      try { await native.assertNativeAccess(); assert.fail('Expected broad access rejection'); }
      catch (error) { assert.include(error.message, 'not configured'); }
      grants = [{ PrincipalId: 9, RoleDefinitionBindings: [{ Id: 3 }] },
        { PrincipalId: 2, RoleDefinitionBindings: { results: [{ Id: 2 }] } }];
      await native.protectRecord('participation', 1, [9], 2);
      assert.equal(posts, 0, 'Existing native owner/person grants are not added again');
    });
    it('does not silently treat a malformed collection as an empty successful transcript', async function(): Promise<void> {
      var native: any = new PlanningService('https://example.test', undefined, 'Training', false, 77, 88);
      native.rest = { escape: function(value: string): string { return value; },
        get: async function(): Promise<any> { return { data: {} }; } };
      try { await native.records('participation'); assert.fail('Expected malformed collection rejection'); }
      catch (error) { assert.include(error.message, 'unexpected planning collection'); }
    });
  });
  it('imports mapped quoted CSV as new revisions while preserving omitted subjects and historical input', function(): void {
    var original = plan();
    original.subjects.push({ key: 'other', title: 'Another Subject', order: 2, days: 0, hours: 1, minutes: 0, location: '' });
    var incoming = plan(); incoming.subjects[0].title = 'Safety, "Advanced"\nPart Two';
    var csv = planningCsv(eventPlansCsvRows([incoming]));
    var mapping: { [key: string]: string } = {};
    planImportColumns.forEach(function(column): void { mapping[column] = column; });
    var before = JSON.stringify(original);
    var review = reviewPlanImport(parsePlanningCsv(csv), mapping, [original], defaultPlanningSettings());
    assert.lengthOf(review.plans, 1); assert.lengthOf(review.plans[0].subjects, 2);
    assert.equal(review.plans[0].subjects[0].title, incoming.subjects[0].title);
    assert.lengthOf(review.missing, 1); assert.equal(JSON.stringify(original), before);
    assert.throws(function(): void { parsePlanningCsv('a,b\n"unclosed,b'); }, 'unclosed');
  });
});

describe('Private child participation', function(): void {
  var service: any; var tables: { [key: string]: any[] }; var writes: string[];
  function copy(value: any): any { return JSON.parse(JSON.stringify(value)); }
  function record(id: number, personId: number, subject: string, membership: string): any {
    return { Id: id, key: 'run:' + subject + ':' + personId, etag: '"1"', value: {
      runKey: 'run', parentId: 10, eventId: subject === 'parent' ? 10 : subject === 'a' ? 11 : 12,
      eventTitle: subject, planTitle: 'Plan', revision: 1, subjectKey: subject,
      person: { id: personId, title: 'Person ' + personId }, ownerIds: [9], membership: membership,
      attendance: 'Not Recorded', completed: false, completedOn: '', scheduled: [], minutes: 60,
      history: [], pendingActions: [], capacity: 1, childManagement: true, allowUnregister: true
    } };
  }
  beforeEach(function(): void {
    service = new PlanningService('https://example.test', undefined, 'Training', false, 77, 88);
    tables = { participation: [record(1, 1, 'parent', 'confirmed'), record(2, 1, 'a', 'confirmed'),
      record(3, 1, 'b', 'confirmed'), record(4, 2, 'a', 'waitlisted')],
      planSeats: [{ Id: 1, key: 'run:a:seat:0', etag: '"1"', value: { runKey: 'run', subjectKey: 'a', personId: 1, ownerIds: [9] } }] };
    writes = [];
    service.events.getCurrentUser = function(): Promise<any> { return Promise.resolve({ id: 9 }); };
    service.events.isOrganizer = function(): Promise<boolean> { return Promise.resolve(false); };
    service.isOwnerRole = function(): Promise<boolean> { return Promise.resolve(true); };
    service.read = function(key: string, id: number): Promise<any> {
      return Promise.resolve(copy(tables[key].filter(function(row): boolean { return row.Id === id; })[0]));
    };
    service.records = function(key: string): Promise<any[]> { return Promise.resolve(copy(tables[key])); };
    service.write = function(key: string, identity: string, value: any, existing: any): Promise<any> {
      var index = tables[key].map(function(row): number { return row.Id; }).indexOf(existing.Id);
      if (tables[key][index].etag !== existing.etag) { return Promise.reject(new Error('HTTP 412')); }
      var saved = { ...existing, value: copy(value), etag: '"' + (Number(existing.etag.replace(/"/g, '')) + 1) + '"' };
      tables[key][index] = saved; writes.push(key + ':' + identity); return Promise.resolve(copy(saved));
    };
  });
  it('records absence without releasing the seat or changing parent/sibling membership', async function(): Promise<void> {
    await service.updateOutcome(copy(tables.participation[1]), 'No Show', false, '', false);
    assert.equal(tables.planSeats[0].value.personId, 1);
    assert.equal(tables.participation[0].value.membership, 'confirmed');
    assert.equal(tables.participation[2].value.membership, 'confirmed');
    assert.lengthOf(tables.participation[1].value.pendingActions, 1);
  });
  it('rejects impossible completion calendar dates without changing participation', async function(): Promise<void> {
    try { await service.updateOutcome(copy(tables.participation[1]), 'Attended', true, '2024-02-30', false); assert.fail('Expected date rejection'); }
    catch (error) { assert.include(error.message, 'valid completion date'); }
    assert.lengthOf(writes, 0);
  });
  it('releases only the selected child then admits standby without promoting parent/siblings', async function(): Promise<void> {
    await service.updateOutcome(copy(tables.participation[1]), 'No Show', false, '', true);
    assert.equal(tables.participation[1].value.membership, 'excluded');
    assert.equal(tables.planSeats[0].value.personId, 0);
    await service.admitChild(copy(tables.participation[3]));
    assert.equal(tables.participation[3].value.membership, 'childOnly');
    assert.equal(tables.planSeats[0].value.personId, 2);
    assert.equal(tables.participation[0].value.membership, 'confirmed');
    assert.equal(tables.participation[2].value.membership, 'confirmed');
  });
  it('blocks standby when full and rejects stale outcome updates', async function(): Promise<void> {
    try { await service.admitChild(copy(tables.participation[3])); assert.fail('Expected full capacity'); }
    catch (error) { assert.include(error.message, 'No child seat'); }
    var stale = copy(tables.participation[1]); stale.etag = '"0"';
    try { await service.updateOutcome(stale, 'Attended', false, '', false); assert.fail('Expected conflict'); }
    catch (error) { assert.include(error.message, 'changed'); }
    assert.lengthOf(writes, 0);
  });
  it('limits the child-management switch to sub owners and never treats standalone sessions as child seats', async function(): Promise<void> {
    var child = tables.participation[1];
    child.value.ownerIds = [10, 9]; child.value.childManagement = false;
    try { await service.updateOutcome(copy(child), 'No Show', false, '', true); assert.fail('Expected sub-owner restriction'); }
    catch (error) { assert.include(error.message, 'may not release'); }
    assert.lengthOf(writes, 0);
    child.value.ownerIds = [9, 10];
    await service.updateOutcome(copy(child), 'No Show', false, '', true);
    assert.equal(tables.planSeats[0].value.personId, 0);
    var standby = tables.participation[3]; standby.value.standalone = true;
    try { await service.admitChild(copy(standby)); assert.fail('Expected standalone rejection'); }
    catch (error) { assert.include(error.message, 'not authorized'); }
  });
  it('requires assigned owner scope and keeps completion separate from attendance', async function(): Promise<void> {
    var row = copy(tables.participation[1]);
    try { await service.updateOutcome(row, 'No Show', true, '2027-01-01', false); assert.fail('Expected invalid completion'); }
    catch (error) { assert.include(error.message, 'Completion requires'); }
    tables.participation[1].value.ownerIds = [100];
    try { await service.updateOutcome(row, 'Attended', false, '', false); assert.fail('Expected ownership rejection'); }
    catch (error) { assert.include(error.message, 'assigned owner'); }
    assert.lengthOf(writes, 0);
  });
  it('reconciles an interrupted notification acknowledgement without duplicating actions or losing concurrent intents', async function(): Promise<void> {
    service.organizer = async function(): Promise<void> { return; };
    var pending = { key: 'first', type: 'outcomeRecorded', at: '2026-01-01T00:00:00Z' };
    tables.participation[0].value.pendingActions = [pending];
    tables.participation[0].value.attendance = 'Medical/Sick';
    var choices = ['registrationConfirmed']; var queue: any[] = [];
    service.type = async function(): Promise<string> { return 'SP.Data.TestListItem'; };
    service.collection = async function(path: string): Promise<any[]> {
      if (path.indexOf('ERActionKey') >= 0) {
        var key = /ERActionKey eq '([^']+)'/.exec(decodeURIComponent(path))[1];
        return queue.filter(function(row): boolean { return row.ERActionKey === key; });
      }
      return [];
    };
    service.rest = { escape: function(value: string): string { return value; }, item: function(data: any): any { return data; },
      get: async function(): Promise<any> { return { data: { Choices: { results: choices } } }; },
      post: async function(path: string, value: any): Promise<void> {
        if (value.Choices) { choices = value.Choices.results; return; }
        queue.push(value);
        if (value.ERActionKey === 'first') {
          tables.participation[0].value.pendingActions.push({ key: 'concurrent', type: 'outcomeRecorded', at: pending.at });
          tables.participation[0].etag = '"2"';
        }
      }
    };
    var write = service.write; var interrupted = true;
    service.write = async function(key: string, identity: string, value: any, existing: any): Promise<any> {
      if (interrupted) { interrupted = false; throw new Error('Acknowledgement interrupted'); }
      return write(key, identity, value, existing);
    };
    try { await service.publishPendingActions(); assert.fail('Expected acknowledgement interruption'); }
    catch (error) { assert.include(error.message, 'Acknowledgement interrupted'); }
    assert.lengthOf(queue, 1); assert.lengthOf(tables.participation[0].value.pendingActions, 2);
    await service.publishPendingActions();
    assert.lengthOf(queue, 2); assert.lengthOf(tables.participation[0].value.pendingActions, 0);
    assert.include(choices, 'workflowAction');
    assert.equal(queue[0].ERNotificationType, 'workflowAction');
    assert.notInclude(queue[0].ERPayloadJson, 'Medical');
  });
});

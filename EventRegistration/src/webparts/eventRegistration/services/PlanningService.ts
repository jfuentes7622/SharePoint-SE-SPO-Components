import { SPHttpClient } from '@microsoft/sp-http';
import SharePointRestClient from './SharePointRestClient';
import EventRegistrationService from './EventRegistrationService';
import { listTitle } from './schema';
import { IUserInfo, IEventItem, IEventDraft, IRegistrationOverview } from '../models';
import { IEventPlan, IPlanningSettings, ISchedulePreview, IPlanningDecision, previewPlan,
  validateEventPlan, validatePlanningSettings, defaultPlanningSettings } from '../helpers/planning';

export interface IPlanningRecord<T> { Id: number; key: string; value: T; etag: string; }
export interface IPlanningRun {
  key: string; plan: IEventPlan; settings: IPlanningSettings; preview: ISchedulePreview; start: string;
  decision: IPlanningDecision; parentId: number; children: { [key: string]: number };
  ownerId: number; owners: { [key: string]: number }; childManagement: boolean;
  cohort: IUserInfo[]; state: 'generating' | 'ready'; created: string;
  lease?: string;
}
export type AttendanceState = 'Not Recorded' | 'Attended' | 'No Show' | 'Medical/Sick' | 'Excused' | 'Other';
export var attendanceStates: AttendanceState[] = ['Not Recorded', 'Attended', 'No Show', 'Medical/Sick', 'Excused', 'Other'];
export interface IParticipation {
  runKey: string; parentId: number; eventId: number; eventTitle: string; planTitle: string; revision: number;
  subjectKey: string; person: IUserInfo; ownerIds: number[];
  membership: 'confirmed' | 'waitlisted' | 'excluded' | 'withdrawn' | 'childOnly' | 'releasing';
  attendance: AttendanceState; completed: boolean; completedOn: string;
  scheduled: { start: string; end: string }[]; minutes: number;
  history: { actor: number; at: string; action: string }[];
  pendingActions: { key: string; type: string; at: string }[];
  capacity: number; childManagement: boolean; allowUnregister: boolean;
  registrationId?: number; attendeeId?: number;
  standalone?: boolean;
}
interface IPlanSeat { runKey: string; subjectKey: string; personId: number; ownerIds: number[]; }
export interface INativeAccessReview {
  fingerprint: string; blockedReason?: string;
  scopes: { key: string; title: string; unique: boolean; grants: string[]; grantLabels?: string[] }[];
}

var privateLists = ['planningSettings', 'plans', 'planRuns', 'participation', 'planSeats'];

export default class PlanningService {
  private rest: SharePointRestClient;
  private events: EventRegistrationService;
  private types: { [key: string]: string } = {};
  constructor(webUrl: string, client: SPHttpClient, private prefix: string,
    private diagnostics: boolean, private organizerGroupId: number, private ownerGroupId: number = 0) {
    this.rest = new SharePointRestClient(webUrl, client, diagnostics);
    this.events = new EventRegistrationService(webUrl, client, prefix, diagnostics, organizerGroupId);
  }
  private path(key: string): string { return "web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')"; }
  private async collection(path: string): Promise<any[]> {
    var result = await this.rest.get(path);
    var data = result.data;
    if (!data || !Array.isArray(data.value) && !(data.d && Array.isArray(data.d.results))) {
      throw new Error('SharePoint returned an unexpected planning collection.');
    }
    var rows = this.rest.rows(data);
    var next = data['odata.nextLink'] || data['@odata.nextLink'] || data.d && data.d.__next;
    return next ? rows.concat(await this.collection(next)) : rows;
  }
  private decode<T>(row: any, etag?: string): IPlanningRecord<T> {
    if (!row || !row.Id || typeof row.ERJson !== 'string' || typeof row.ERRecordKey !== 'string') {
      throw new Error('A planning record is incomplete. Ask an organizer to inspect the list.');
    }
    return { Id: Number(row.Id), key: row.ERRecordKey, value: JSON.parse(row.ERJson),
      etag: etag || row['odata.etag'] || row['@odata.etag'] || row.__metadata && row.__metadata.etag || '' };
  }
  public async records<T>(key: string): Promise<IPlanningRecord<T>[]> {
    return (await this.collection(this.path(key) + '/items?$select=Id,ERRecordKey,ERJson&$top=200')).map((row): IPlanningRecord<T> => this.decode<T>(row));
  }
  private async find<T>(key: string, recordKey: string): Promise<IPlanningRecord<T>> {
    var rows = await this.collection(this.path(key) + '/items?$select=Id,ERRecordKey,ERJson&$filter='
      + encodeURIComponent("ERRecordKey eq '" + this.rest.escape(recordKey) + "'"));
    if (rows.length > 1) { throw new Error('Duplicate planning identity: ' + recordKey); }
    return rows.length ? this.read<T>(key, Number(rows[0].Id)) : undefined;
  }
  private async read<T>(key: string, id: number): Promise<IPlanningRecord<T>> {
    var result = await this.rest.get(this.path(key) + '/items(' + id + ')?$select=Id,ERRecordKey,ERJson');
    return this.decode<T>(this.rest.item(result.data), result.response.headers.get('ETag'));
  }
  private async type(key: string): Promise<string> {
    if (!this.types[key]) {
      var result = await this.rest.get(this.path(key) + '?$select=ListItemEntityTypeFullName');
      this.types[key] = String(this.rest.item(result.data).ListItemEntityTypeFullName || '');
      if (!this.types[key]) { throw new Error('Missing planning list entity type.'); }
    }
    return this.types[key];
  }
  private async write<T>(key: string, recordKey: string, value: T, existing?: IPlanningRecord<T>): Promise<IPlanningRecord<T>> {
    if (existing && (!existing.etag || existing.etag === '*')) { throw new Error('Refresh before updating this planning record; its exact version is missing.'); }
    var json = JSON.stringify(value);
    if (json.length > 63000) { throw new Error('This planning snapshot exceeds the SharePoint multiline-text limit. Divide the catalogue/cohort into smaller plans.'); }
    var body = { __metadata: { type: await this.type(key) }, Title: recordKey, ERRecordKey: recordKey, ERJson: json };
    var result = await this.rest.post(this.path(key) + '/items' + (existing ? '(' + existing.Id + ')' : ''), body,
      existing ? { 'IF-MATCH': existing.etag, 'X-HTTP-Method': 'MERGE' } : undefined);
    return this.read<T>(key, existing ? existing.Id : Number(this.rest.item(result.data).Id));
  }
  public async isOwnerRole(): Promise<boolean> {
    return this.ownerGroupId > 0 && this.events.isOrganizer(this.ownerGroupId);
  }
  public ownedEvents(): Promise<IEventItem[]> { return this.events.getOwnedEvents(this.ownerGroupId); }
  private async organizer(): Promise<void> {
    if (!await this.events.isOrganizer(this.organizerGroupId)) { throw new Error('Organizer access is required.'); }
  }
  public async settings(): Promise<IPlanningRecord<IPlanningSettings>> {
    return this.find<IPlanningSettings>('planningSettings', 'calendar');
  }
  public async saveSettings(value: IPlanningSettings, existing?: IPlanningRecord<IPlanningSettings>): Promise<void> {
    await this.organizer(); validatePlanningSettings(value); await this.assertNativeAccess();
    await this.write('planningSettings', 'calendar', value, existing);
  }
  public async saveMapping(value: { [field: string]: string }): Promise<void> {
    await this.organizer(); await this.assertNativeAccess();
    var existing = await this.find<{ [field: string]: string }>('planningSettings', 'csvMapping');
    await this.write('planningSettings', 'csvMapping', value, existing);
  }
  public async mapping(): Promise<{ [field: string]: string }> {
    var record = await this.find<{ [field: string]: string }>('planningSettings', 'csvMapping');
    return record ? record.value : {};
  }
  public async savePlan(value: IEventPlan, expectedRevision: number): Promise<IEventPlan> {
    await this.organizer(); await this.assertNativeAccess();
    var config = await this.settings();
    validateEventPlan(value, config ? config.value : defaultPlanningSettings());
    var revisions = (await this.records<IEventPlan>('plans')).filter((row): boolean => row.value.key === value.key);
    var latest = revisions.reduce((max, row): number => Math.max(max, row.value.revision), 0);
    if (latest !== expectedRevision) { throw new Error('The plan changed. Reload and review its latest revision before saving.'); }
    var next = { ...value, revision: latest + 1, subjects: value.subjects.slice().sort((a, b): number => a.order - b.order) };
    await this.write('plans', value.key + ':' + next.revision, next);
    return next;
  }
  public async reviewNativeAccess(): Promise<INativeAccessReview> {
    await this.organizer();
    var actor = await this.events.getCurrentUser();
    var blockedReason = !actor.isSiteAdmin ? 'Only a Site Collection Administrator can apply planning storage access.'
      : !this.organizerGroupId ? 'Select an Organizer SharePoint Group in the web-part properties, then review access again. Administrator status alone does not configure this group.' : '';
    var scopes: INativeAccessReview['scopes'] = [];
    for (var key of privateLists) {
      var state = this.rest.item((await this.rest.get(this.path(key) + '?$select=HasUniqueRoleAssignments')).data);
      var assignments = await this.collection(this.path(key) + '/roleassignments?$expand=Member,RoleDefinitionBindings');
      var labels = assignments.map((row): string => {
        var roles = row.RoleDefinitionBindings;
        var bindings = Array.isArray(roles) ? roles : roles && roles.results;
        if (!row.Member || !row.Member.Title || !Array.isArray(bindings)
          || bindings.some((role): boolean => !role.Name)) {
          throw new Error('SharePoint did not return readable permission details. Review Planning Access again.');
        }
        return row.Member.Title + ': ' + bindings.map((role): string => role.Name).sort().join(', ');
      }).sort();
      scopes.push({ key: key, title: listTitle(this.prefix, key), unique: state.HasUniqueRoleAssignments === true,
        grantLabels: labels,
        grants: assignments.map((row): string => String(row.PrincipalId) + ':' +
          this.bindingRoles(row).sort().join(',')).sort() });
    }
    var fingerprint = JSON.stringify({ organizerGroupId: this.organizerGroupId, scopes: scopes.map((scope): any =>
      ({ key: scope.key, unique: scope.unique, grants: scope.grants })) });
    if (this.diagnostics) { console.log('[EventRegistrationPlanning] Native access IDs: ' + fingerprint); }
    return { scopes: scopes, fingerprint: fingerprint, blockedReason: blockedReason };
  }
  private bindingRoles(assignment: any): number[] {
    var bindings = assignment && assignment.RoleDefinitionBindings;
    var rows = Array.isArray(bindings) ? bindings : bindings && bindings.results;
    if (!Array.isArray(rows) || rows.some((role): boolean => !role || !isFinite(Number(role.Id)) || Number(role.Id) <= 0)) {
      throw new Error('SharePoint returned unexpected native permission bindings.');
    }
    return rows.map((role): number => Number(role.Id));
  }
  private async nativeRoles(): Promise<{ full: number; read: number; edit: number }> {
    var roles = await this.collection('web/roledefinitions?$select=Id,RoleTypeKind,BasePermissions');
    var get = (kind: number): number => {
      var matches = roles.filter((role): boolean => Number(role.RoleTypeKind) === kind);
      if (matches.length !== 1) { throw new Error('Native SharePoint permission levels require administrator review.'); }
      var low = Number(matches[0].BasePermissions.Low); var high = Number(matches[0].BasePermissions.High);
      if (kind === 5 && (low !== 4294967295 || high !== 2147483647)
        || kind === 2 && (low & (2 | 4 | 8 | 2048 | 262144) || high & 64)
        || kind === 3 && ((low & 7) !== 7 || low & (2048 | 262144) || high & 64)) {
        throw new Error('Customized SharePoint permission levels are not safe to apply automatically.');
      }
      return Number(matches[0].Id);
    };
    return { full: get(5), read: get(2), edit: get(3) };
  }
  private async assertNativeAccess(): Promise<void> {
    var review = await this.reviewNativeAccess();
    var administrators = (await this.collection('web/siteusers?$select=Id,IsSiteAdmin&$filter=IsSiteAdmin eq true')).map((user): number => Number(user.Id));
    var roles = await this.nativeRoles();
    if (review.scopes.some((scope): boolean => !scope.unique || scope.grants.some((grant): boolean => {
      var principal = Number(grant.split(':')[0]);
      return principal !== this.organizerGroupId && administrators.indexOf(principal) < 0;
    }) || !scope.grants.some((grant): boolean => grant === this.organizerGroupId + ':' + roles.full))) {
      throw new Error('Native planning permissions are not configured. A site administrator must review and apply Planning Storage Access.');
    }
  }
  public async applyNativeAccess(review: INativeAccessReview): Promise<void> {
    var actor = await this.events.getCurrentUser();
    if (!actor.isSiteAdmin) { throw new Error('Only a Site Collection Administrator can apply planning storage access.'); }
    if (!this.organizerGroupId || this.organizerGroupId <= 0 || Math.floor(this.organizerGroupId) !== this.organizerGroupId) {
      throw new Error('Select an Organizer SharePoint Group in the web-part properties, then review access again. Administrator status alone does not configure this group.');
    }
    var fresh = await this.reviewNativeAccess();
    if (review.fingerprint !== fresh.fingerprint) { throw new Error('Permissions changed. Review access again before applying.'); }
    var roles = await this.nativeRoles();
    for (var scope of fresh.scopes) {
      var children = await this.collection(this.path(scope.key) + '/items?$select=Id,HasUniqueRoleAssignments&$top=200');
      if (children.some((row): boolean => row.HasUniqueRoleAssignments === true)) {
        throw new Error('This storage already contains private item permissions. Do not replace its group configuration; native administrator migration/review is required.');
      }
    }
    for (var target of fresh.scopes) {
      var path = this.path(target.key);
      if (!target.unique) { await this.rest.post(path + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)', undefined); }
      var grants = await this.collection(path + '/roleassignments?$expand=RoleDefinitionBindings');
      var organizerGrant = grants.filter((row): boolean => Number(row.PrincipalId) === this.organizerGroupId)[0];
      if (!organizerGrant || this.bindingRoles(organizerGrant).length !== 1
        || this.bindingRoles(organizerGrant)[0] !== roles.full) {
        if (organizerGrant) { await this.rest.post(path + '/roleassignments/getbyprincipalid(' + this.organizerGroupId + ')', undefined, { 'X-HTTP-Method': 'DELETE' }); }
        await this.rest.post(path + '/roleassignments/addroleassignment(principalid=' + this.organizerGroupId + ',roledefid=' + roles.full + ')', undefined);
      }
      for (var grant of grants) {
        if (Number(grant.PrincipalId) !== this.organizerGroupId && Number(grant.PrincipalId) !== actor.id) {
          await this.rest.post(path + '/roleassignments/getbyprincipalid(' + Number(grant.PrincipalId) + ')', undefined, { 'X-HTTP-Method': 'DELETE' });
        }
      }
    }
    await this.assertNativeAccess();
  }
  private async protectRecord(key: string, id: number, ownerIds: number[], personId?: number): Promise<void> {
    var roles = await this.nativeRoles();
    var path = this.path(key) + '/items(' + id + ')';
    var state = this.rest.item((await this.rest.get(path + '?$select=HasUniqueRoleAssignments')).data);
    if (!state.HasUniqueRoleAssignments) { await this.rest.post(path + '/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)', undefined); }
    var grants = await this.collection(path + '/roleassignments?$expand=RoleDefinitionBindings');
    for (var owner of ownerIds) {
      if (!grants.some((grant): boolean => Number(grant.PrincipalId) === owner
        && this.bindingRoles(grant).some((role): boolean => role === roles.edit || role === roles.full))) {
        await this.rest.post(path + '/roleassignments/addroleassignment(principalid=' + owner + ',roledefid=' + roles.edit + ')', undefined);
      }
    }
    if (personId && ownerIds.indexOf(personId) < 0) {
      if (!grants.some((grant): boolean => Number(grant.PrincipalId) === personId)) {
        await this.rest.post(path + '/roleassignments/addroleassignment(principalid=' + personId + ',roledefid=' + roles.read + ')', undefined);
      }
    }
  }
  public async generate(value: IPlanningRun): Promise<number> {
    await this.organizer(); await this.assertNativeAccess();
    if (!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,99}$/.test(value.key)) { throw new Error('Use a stable unique Generation Key (letters, digits, dot, dash or underscore).'); }
    var preview = previewPlan(value.plan, value.settings, value.start, value.decision, value.preview.timezone);
    if (preview.blocked || JSON.stringify(preview) !== JSON.stringify(value.preview)) { throw new Error('Review a current, unblocked schedule before generating.'); }
    var assignedOwners = [value.ownerId].concat(value.plan.subjects.map((subject): number => value.owners[subject.key]));
    if (assignedOwners.some((owner): boolean => !isFinite(owner) || owner <= 0 || Math.floor(owner) !== owner)) {
      throw new Error('Assign the overall owner and every child owner.');
    }
    var ids: number[] = [];
    value.cohort.forEach((person): void => {
      if (!person.id || ids.indexOf(person.id) >= 0) { throw new Error('Resolve each attendee and remove duplicate attendees.'); }
      ids.push(person.id);
    });
    if (ids.length > value.plan.capacity + value.plan.waitlistCapacity) { throw new Error('The cohort exceeds overall capacity plus waitlist capacity.'); }
    var existing = await this.find<IPlanningRun>('planRuns', value.key);
    if (existing) {
      var old = existing.value;
      if (JSON.stringify({ ...old, parentId: 0, children: {}, state: 'generating', lease: '' }) !==
        JSON.stringify({ ...value, parentId: 0, children: {}, state: 'generating', created: old.created, lease: '' })) {
        throw new Error('This Generation Key belongs to a different snapshot. Restore its original configuration or use a new key.');
      }
      if (old.lease) { throw new Error('Generation is locked. Use Resume Interrupted Generation only after stopping any other generation attempt.'); }
    } else { existing = await this.write('planRuns', value.key, value); }
    existing = await this.write('planRuns', value.key, { ...existing.value, lease: new Date().toISOString() }, existing);
    var run = existing.value;
    var events = await this.events.getEvents(true);
    var ensure = async (key: string, title: string, owner: number, parentId: number, first: string, last: string, snapshot: string, location: string = ''): Promise<IEventItem> => {
      var matches = events.filter((event): boolean => event.ERGenerationKey === key);
      if (matches.length > 1) { throw new Error('Duplicate generated event identity. Resolve before retrying.'); }
      var event: IEventItem;
      if (matches.length) {
        event = matches[0];
        if (event.Title !== title || event.EROrganizerId !== owner || event.ERPlanSnapshot !== snapshot) {
          throw new Error('An existing generated event conflicts with the original snapshot. It was not overwritten.');
        }
      } else {
        var draft: IEventDraft = { title: title, description: '', location: location, organizerId: owner,
          status: 'closed', registrationMode: 'perOccurrence',
          recurrenceType: 'none', recurrenceInterval: 1, recurrenceDays: [], recurrenceUntil: '',
          registrationOpen: '', registrationClose: '', maxSeatsPerRegistration: 1, firstStart: first, firstEnd: last,
          capacity: run.plan.capacity, waitlistCapacity: run.plan.waitlistCapacity, trainingEnabled: false,
          timing: 'scheduled', enrollment: parentId ? 'assigned' : 'open', completeBy: '', planParentId: parentId,
          generationKey: key, planSnapshot: snapshot, timezone: preview.timezone, allowUnregister: run.plan.allowUnregister };
        event = await this.events.saveEvent(draft); events.push(event);
      }
      var sessionDraft: IEventDraft = { title: title, description: '', location: '', organizerId: owner,
        status: event.ERStatus, registrationMode: 'perOccurrence', recurrenceType: 'none', recurrenceInterval: 1,
        recurrenceDays: [], recurrenceUntil: '', registrationOpen: '', registrationClose: '', maxSeatsPerRegistration: 1,
        firstStart: first, firstEnd: last, capacity: run.plan.capacity, waitlistCapacity: run.plan.waitlistCapacity };
      await this.events.generateSessionsForEvent(event, sessionDraft);
      return event;
    };
    var scheduled = run.preview.subjects;
    var firstStart = scheduled[0].segments[0].start;
    var finalSegments = scheduled[scheduled.length - 1].segments;
    var lastEnd = finalSegments[finalSegments.length - 1].end;
    var root = await ensure(run.key + ':parent', run.plan.title, run.ownerId, 0, firstStart, lastEnd, JSON.stringify({
      key: run.key, plan: run.plan, settings: run.settings, preview: run.preview, decision: run.decision
    }));
    run.parentId = root.Id;
    existing = await this.write('planRuns', run.key, run, existing);
    for (var subject of scheduled) {
      var definition = run.plan.subjects.filter((item): boolean => item.key === subject.key)[0];
      var child = await ensure(run.key + ':' + subject.key, subject.title, run.owners[subject.key], root.Id,
        subject.segments[0].start, subject.segments[subject.segments.length - 1].end, JSON.stringify({ definition: definition, schedule: subject }), definition.location);
      run.children[subject.key] = child.Id;
      existing = await this.write('planRuns', run.key, run, existing);
    }
    var overview = await this.events.getRegistrationOverview(true);
    for (var index = 0; index < run.cohort.length; index++) {
      var person = run.cohort[index];
      var booked = overview.attendees.filter((row): boolean => row.EREventId === root.Id && row.ERAttendeeId === person.id && row.ERStatus !== 'cancelled');
      if (booked.length > 1 || booked.length && booked[0].ERStatus === 'pending') { throw new Error('An incomplete/duplicate parent registration needs organizer reconciliation before resuming.'); }
      var booking = booked[0];
      if (!booking) {
        var reservation = await this.events.reservePlannedAttendee(root, person);
        booking = reservation.attendees[0];
      }
      var membership: IParticipation['membership'] = booking.ERStatus === 'confirmed' ? 'confirmed' : 'waitlisted';
      for (var key of ['parent'].concat(scheduled.map((item): string => item.key))) {
        var subjectSchedule = scheduled.filter((item): boolean => item.key === key)[0];
        var recordKey = run.key + ':' + key + ':' + person.id;
        var record = await this.find<IParticipation>('participation', recordKey);
        if (!record) {
          var recordValue: IParticipation = { runKey: run.key, parentId: root.Id,
            eventId: key === 'parent' ? root.Id : run.children[key],
            eventTitle: key === 'parent' ? run.plan.title : subjectSchedule.title,
            planTitle: run.plan.title, revision: run.plan.revision, subjectKey: key, person: person,
            ownerIds: key === 'parent' || run.ownerId === run.owners[key] ? [run.ownerId] : [run.ownerId, run.owners[key]],
            membership: membership, attendance: 'Not Recorded', completed: false, completedOn: '',
            scheduled: subjectSchedule ? subjectSchedule.segments : [{ start: firstStart, end: lastEnd }],
            minutes: subjectSchedule ? subjectSchedule.minutes : 0, history: [], pendingActions: [],
            capacity: run.plan.capacity, childManagement: run.childManagement, allowUnregister: run.plan.allowUnregister,
            registrationId: booking.ERRegistrationId, attendeeId: booking.Id };
          record = await this.write('participation', recordKey, recordValue);
        }
        await this.protectRecord('participation', record.Id, record.value.ownerIds, record.value.person.id);
      }
    }
    for (var childKey of Object.keys(run.children)) {
      for (var seat = 0; seat < run.plan.capacity; seat++) {
        var seatKey = run.key + ':' + childKey + ':seat:' + seat;
        var allocation = await this.find<IPlanSeat>('planSeats', seatKey);
        if (!allocation) {
          allocation = await this.write('planSeats', seatKey, { runKey: run.key, subjectKey: childKey,
            personId: run.cohort[seat] ? run.cohort[seat].id : 0,
            ownerIds: run.ownerId === run.owners[childKey] ? [run.ownerId] : [run.ownerId, run.owners[childKey]] });
        }
        await this.protectRecord('planSeats', allocation.Id, allocation.value.ownerIds);
      }
    }
    run.state = 'ready'; run.lease = '';
    await this.write('planRuns', run.key, run, existing);
    await this.events.publishPlannedEvent(root, run.plan.exposed);
    return root.Id;
  }
  public async updateOutcome(record: IPlanningRecord<IParticipation>, attendance: AttendanceState,
    completed: boolean, completedOn: string, exclude: boolean): Promise<void> {
    var actor = await this.events.getCurrentUser();
    var organizer = await this.events.isOrganizer(this.organizerGroupId);
    var fresh = await this.read<IParticipation>('participation', record.Id);
    if (fresh.etag !== record.etag) { throw new Error('Participation changed. Refresh before updating.'); }
    var row = fresh.value;
    if (!organizer && (!await this.isOwnerRole() || row.ownerIds.indexOf(actor.id) < 0)) { throw new Error('Only an assigned owner or organizer can record outcomes.'); }
    if (attendanceStates.indexOf(attendance) < 0 || completed && (attendance !== 'Attended' || !completedOn
      || !/^\d{4}-\d{2}-\d{2}$/.test(completedOn) || !isFinite(Date.parse(completedOn))
      || new Date(completedOn).toISOString().slice(0, 10) !== completedOn
      || completedOn > new Date().toISOString().slice(0, 10))) {
      throw new Error('Completion requires Attended and a valid completion date.');
    }
    if (['confirmed', 'childOnly'].indexOf(row.membership) < 0 && (completed || attendance === 'Attended')) {
      throw new Error('A waitlisted, excluded or withdrawn person must be admitted before recording attendance/completion.');
    }
    if (exclude && (row.standalone || row.subjectKey === 'parent'
      || !organizer && !row.childManagement && row.ownerIds[0] !== actor.id)) {
      throw new Error('This owner may not release this child seat.');
    }
    var at = new Date().toISOString();
    var next = { ...row, attendance: attendance, completed: completed, completedOn: completed ? completedOn : '',
      membership: exclude ? 'releasing' as IParticipation['membership'] : row.membership,
      history: row.history.concat([{ actor: actor.id, at: at,
        action: JSON.stringify({ attendance: attendance, completed: completed, completedOn: completedOn, childSeatReleased: exclude }) }]),
      pendingActions: row.pendingActions.concat([{ key: fresh.key + ':' + fresh.etag, type: exclude ? 'childSeatReleased' : 'outcomeRecorded', at: at }]) };
    var saved = await this.write('participation', fresh.key, next, fresh);
    if (exclude) { await this.finishChildRelease(saved); }
  }
  public async finishChildRelease(record: IPlanningRecord<IParticipation>): Promise<void> {
    var actor = await this.events.getCurrentUser();
    var fresh = await this.read<IParticipation>('participation', record.Id);
    var row = fresh.value;
    if (fresh.etag !== record.etag || row.membership !== 'releasing' || row.standalone || row.subjectKey === 'parent'
      || !await this.events.isOrganizer(this.organizerGroupId)
      && ((!row.childManagement && row.ownerIds[0] !== actor.id) || !await this.isOwnerRole() || row.ownerIds.indexOf(actor.id) < 0)) {
      throw new Error('Refresh and select an authorized pending child-seat release.');
    }
    var seats = (await this.records<IPlanSeat>('planSeats')).filter((item): boolean => item.value.runKey === row.runKey
      && item.value.subjectKey === row.subjectKey && item.value.personId === row.person.id);
    for (var seat of seats) { await this.write('planSeats', seat.key, { ...seat.value, personId: 0 }, seat); }
    await this.write('participation', fresh.key, { ...row, membership: 'excluded' as IParticipation['membership'] }, fresh);
  }
  public async admitChild(record: IPlanningRecord<IParticipation>): Promise<void> {
    var actor = await this.events.getCurrentUser();
    var fresh = await this.read<IParticipation>('participation', record.Id);
    var row = fresh.value;
    if (row.standalone || row.subjectKey === 'parent' || !await this.events.isOrganizer(this.organizerGroupId)
      && ((!row.childManagement && row.ownerIds[0] !== actor.id) || !await this.isOwnerRole() || row.ownerIds.indexOf(actor.id) < 0)) {
      throw new Error('Child attendee management is not authorized.');
    }
    if (fresh.etag !== record.etag || ['waitlisted', 'excluded'].indexOf(row.membership) < 0) {
      throw new Error('Refresh and select a child waitlist/exclusion record before admitting.');
    }
    var seats = (await this.records<IPlanSeat>('planSeats')).filter((item): boolean =>
      item.value.runKey === row.runKey && item.value.subjectKey === row.subjectKey);
    var seat = seats.filter((item): boolean => item.value.personId === row.person.id)[0]
      || seats.filter((item): boolean => !item.value.personId)[0];
    if (!seat) { throw new Error('No child seat is available. Release a seat explicitly; attendance markings do not release seats.'); }
    if (!seat.value.personId) { await this.write('planSeats', seat.key, { ...seat.value, personId: row.person.id }, seat); }
    var at = new Date().toISOString();
    await this.write('participation', fresh.key, { ...row, membership: 'childOnly' as IParticipation['membership'],
      history: row.history.concat([{ actor: actor.id, at: at, action: 'Admitted To This Child Only' }]),
      pendingActions: row.pendingActions.concat([{ key: fresh.key + ':' + fresh.etag, at: at, type: 'childOnlyAdmission' }]) }, fresh);
  }
  public async unlockGeneration(record: IPlanningRecord<IPlanningRun>): Promise<void> {
    await this.organizer();
    var fresh = await this.read<IPlanningRun>('planRuns', record.Id);
    if (fresh.etag !== record.etag) { throw new Error('Generation changed. Refresh before resuming.'); }
    if (fresh.value.lease && Date.now() - Date.parse(fresh.value.lease) < 10 * 60000) {
      throw new Error('Wait at least ten minutes after the last generation write, and stop the other attempt before resuming.');
    }
    await this.write('planRuns', fresh.key, { ...fresh.value, lease: '' }, fresh);
  }
  public async unregister(record: IPlanningRecord<IParticipation>): Promise<void> {
    var actor = await this.events.getCurrentUser();
    var fresh = await this.read<IParticipation>('participation', record.Id);
    if (fresh.value.subjectKey !== 'parent' || fresh.value.person.id !== actor.id || !fresh.value.allowUnregister
      || !fresh.value.registrationId || !fresh.value.attendeeId) {
      throw new Error('Self-unregistration is not available for this overall record.');
    }
    await this.events.unregisterNamedAttendee(fresh.value.registrationId, fresh.value.attendeeId);
  }
  public async removeOverallAttendee(record: IPlanningRecord<IParticipation>): Promise<void> {
      var actor = await this.events.getCurrentUser();
      var row = (await this.read<IParticipation>('participation', record.Id)).value;
      if (row.subjectKey !== 'parent' || !row.registrationId || !row.attendeeId || row.ownerIds.indexOf(actor.id) < 0
        && !await this.events.isOrganizer(this.organizerGroupId)) { throw new Error('Overall owner access is required.'); }
      if (await this.events.isOrganizer(this.organizerGroupId)) {
        await this.events.removeManagedAttendee(row.registrationId, row.attendeeId);
      } else { await this.events.cancelOwnedAttendee(row.registrationId, row.attendeeId, this.ownerGroupId); }
    }
  public async addOverallAttendees(record: IPlanningRecord<IParticipation>, people: IUserInfo[]): Promise<void> {
      var actor = await this.events.getCurrentUser();
      var row = (await this.read<IParticipation>('participation', record.Id)).value;
      var organizer = await this.events.isOrganizer(this.organizerGroupId);
      if (row.subjectKey !== 'parent' || !people.length || !organizer && (!await this.isOwnerRole() || row.ownerIds.indexOf(actor.id) < 0)) {
        throw new Error('Select an authorized overall occurrence and at least one resolved person.');
      }
      var event = (await this.events.getEvents(true)).filter((item): boolean => item.Id === row.parentId)[0];
      if (!event) { throw new Error('The overall event is unavailable.'); }
      for (var person of people) {
        if (organizer) { await this.events.reservePlannedAttendee(event, person); }
        else { await this.events.reserveOwnedPlanAttendee(row.parentId, person, this.ownerGroupId); }
      }
    }
  public async syncOverallRosters(): Promise<string[]> {
    await this.organizer(); await this.assertNativeAccess();
    var runs = (await this.records<IPlanningRun>('planRuns')).filter((record): boolean => record.value.state === 'ready');
    var overview = await this.events.getRegistrationOverview(true);
    var records = await this.records<IParticipation>('participation');
    var warnings: string[] = [];
    for (var stored of runs) {
      var run = stored.value;
      var people: { [id: string]: typeof overview.attendees[0] } = {};
      overview.attendees.filter((row): boolean => row.EREventId === run.parentId && row.ERStatus !== 'pending').forEach((row): void => {
        var old = people[String(row.ERAttendeeId)];
        if (!old || old.ERStatus === 'cancelled' || row.ERStatus !== 'cancelled' && row.Id > old.Id) { people[String(row.ERAttendeeId)] = row; }
      });
      var sourceRows = Object.keys(people).map((id): typeof overview.attendees[0] => people[id])
        .sort((a, b): number => (a.ERStatus === 'cancelled' ? 0 : 1) - (b.ERStatus === 'cancelled' ? 0 : 1));
      for (var source of sourceRows) {
        if (!source.ERAttendee) { throw new Error('The parent roster has an unresolved attendee. No empty person record was substituted.'); }
        for (var subjectKey of ['parent'].concat(run.plan.subjects.map((subject): string => subject.key))) {
          var key = run.key + ':' + subjectKey + ':' + source.ERAttendeeId;
          var record = records.filter((row): boolean => row.key === key)[0];
          var membership: IParticipation['membership'] = source.ERStatus === 'cancelled' ? 'withdrawn'
            : source.ERStatus === 'confirmed' ? 'confirmed' : 'waitlisted';
          if (record && ['excluded', 'childOnly', 'releasing'].indexOf(record.value.membership) >= 0) { continue; }
          var schedule = run.preview.subjects.filter((subject): boolean => subject.key === subjectKey)[0];
          if (!record) {
            var first = run.preview.subjects[0].segments[0];
            var last = run.preview.subjects[run.preview.subjects.length - 1].segments;
            record = await this.write<IParticipation>('participation', key, {
              runKey: run.key, parentId: run.parentId, eventId: subjectKey === 'parent' ? run.parentId : run.children[subjectKey],
              eventTitle: schedule ? schedule.title : run.plan.title, planTitle: run.plan.title, revision: run.plan.revision,
              subjectKey: subjectKey, person: source.ERAttendee, ownerIds: subjectKey === 'parent' || run.ownerId === run.owners[subjectKey]
                ? [run.ownerId] : [run.ownerId, run.owners[subjectKey]], membership: 'waitlisted', attendance: 'Not Recorded',
              completed: false, completedOn: '', scheduled: schedule ? schedule.segments : [{ start: first.start, end: last[last.length - 1].end }],
              minutes: schedule ? schedule.minutes : 0, history: [], pendingActions: [], capacity: run.plan.capacity,
              childManagement: run.childManagement, allowUnregister: run.plan.allowUnregister,
              registrationId: source.ERRegistrationId, attendeeId: source.Id
            });
            records.push(record);
          }
          if (subjectKey !== 'parent') {
            var seats = (await this.records<IPlanSeat>('planSeats')).filter((row): boolean =>
              row.value.runKey === run.key && row.value.subjectKey === subjectKey);
            var claimed = seats.filter((row): boolean => row.value.personId === source.ERAttendeeId)[0];
            if (membership === 'confirmed' && !claimed) {
              var free = seats.filter((row): boolean => !row.value.personId)[0];
              if (!free) {
                warnings.push(source.ERAttendee.title + ': parent is confirmed but ' + subjectKey + ' needs a child-seat decision.');
                membership = 'waitlisted';
              } else { await this.write('planSeats', free.key, { ...free.value, personId: source.ERAttendeeId }, free); }
            }
          }
          var actor = await this.events.getCurrentUser(); var at = new Date().toISOString();
          if (record.value.membership !== membership || record.value.registrationId !== source.ERRegistrationId || record.value.attendeeId !== source.Id) {
            record = await this.write('participation', key, { ...record.value, membership: membership,
              registrationId: source.ERRegistrationId, attendeeId: source.Id,
              history: record.value.history.concat([{ actor: actor.id, at: at, action: 'Overall Roster Sync: ' + membership }]),
              pendingActions: record.value.pendingActions.concat([{ key: key + ':' + record.etag, at: at, type: 'cohortMembershipChanged' }]) }, record);
          }
          if (subjectKey !== 'parent' && membership === 'withdrawn' && claimed) {
            await this.write('planSeats', claimed.key, { ...claimed.value, personId: 0 }, claimed);
          }
          await this.protectRecord('participation', record.Id, record.value.ownerIds, record.value.person.id);
        }
      }
    }
    await this.syncStandaloneRecords(overview, records, warnings);
    return warnings;
  }
  private async syncStandaloneRecords(overview: IRegistrationOverview, records: IPlanningRecord<IParticipation>[],
    warnings: string[]): Promise<void> {
    var events = (await this.events.getEvents(true)).filter((event): boolean => !event.ERGenerationKey
      && overview.attendees.some((person): boolean => person.EREventId === event.Id));
    var actor = await this.events.getCurrentUser();
    for (var event of events) {
      if (!event.EROrganizerId) {
        warnings.push(event.Title + ': assign an owner before synchronizing standalone attendance.');
        continue;
      }
      for (var session of overview.sessions.filter((item): boolean => item.EREventId === event.Id)) {
        var people: { [id: string]: typeof overview.attendees[0] } = {};
        overview.attendees.filter((row): boolean => row.EREventId === event.Id && row.ERStatus !== 'pending'
          && (!row.ERSessionId || row.ERSessionId === session.Id)).forEach((row): void => {
          var old = people[String(row.ERAttendeeId)];
          if (!old || old.ERStatus === 'cancelled' || row.ERStatus !== 'cancelled' && row.Id > old.Id) {
            people[String(row.ERAttendeeId)] = row;
          }
        });
        for (var personId of Object.keys(people)) {
          var source = people[personId];
          if (!source.ERAttendee) { throw new Error('Resolve the standalone attendee before synchronizing attendance.'); }
          var key = 'standalone:' + event.Id + ':' + session.Id + ':' + personId;
          var record = records.filter((row): boolean => row.key === key)[0];
          var membership: IParticipation['membership'] = source.ERStatus === 'confirmed' ? 'confirmed'
            : source.ERStatus === 'cancelled' ? 'withdrawn' : 'waitlisted';
          if (!record) {
            var minutes = (Date.parse(session.EREnd) - Date.parse(session.ERStart)) / 60000;
            if (!isFinite(minutes) || minutes <= 0) { throw new Error('The standalone session has invalid schedule dates.'); }
            record = await this.write<IParticipation>('participation', key, {
              runKey: 'standalone:' + event.Id, parentId: event.Id, eventId: event.Id, standalone: true,
              eventTitle: session.Title || event.Title, planTitle: event.Title, revision: 0,
              subjectKey: 'session-' + session.Id, person: source.ERAttendee, ownerIds: [event.EROrganizerId],
              membership: membership, attendance: 'Not Recorded', completed: false, completedOn: '',
              scheduled: [{ start: session.ERStart, end: session.EREnd }], minutes: minutes,
              history: [], pendingActions: [], capacity: session.ERCapacity, childManagement: false,
              allowUnregister: event.ERAllowUnregister !== false, registrationId: source.ERRegistrationId, attendeeId: source.Id
            });
            records.push(record);
          } else if (record.value.membership !== membership || record.value.registrationId !== source.ERRegistrationId
            || record.value.attendeeId !== source.Id) {
            var at = new Date().toISOString();
            record = await this.write('participation', key, { ...record.value, membership: membership,
              registrationId: source.ERRegistrationId, attendeeId: source.Id,
              history: record.value.history.concat([{ actor: actor.id, at: at, action: 'Standalone Roster Sync: ' + membership }]),
              pendingActions: record.value.pendingActions.concat([{ key: key + ':' + record.etag, at: at, type: 'cohortMembershipChanged' }]) }, record);
          }
          await this.protectRecord('participation', record.Id, record.value.ownerIds, record.value.person.id);
        }
      }
    }
  }
  public async publishPendingActions(): Promise<number> {
    await this.organizer();
    var fieldPath = this.path('notifications') + "/fields/getByInternalNameOrTitle('ERNotificationType')";
    var field = this.rest.item((await this.rest.get(fieldPath + '?$select=Choices')).data);
    var choices: string[] = field.Choices && (field.Choices.results || field.Choices);
    if (!Array.isArray(choices)) { throw new Error('Notification choices could not be verified. Ask an administrator to inspect Notification Type.'); }
    if (choices.indexOf('workflowAction') < 0) {
      await this.rest.post(fieldPath, { __metadata: { type: 'SP.FieldChoice' },
        Choices: { results: choices.concat(['workflowAction']) } }, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
      var verified = this.rest.item((await this.rest.get(fieldPath + '?$select=Choices')).data);
      var persisted: string[] = verified.Choices && (verified.Choices.results || verified.Choices);
      if (!Array.isArray(persisted) || persisted.indexOf('workflowAction') < 0) { throw new Error('Workflow Action choice did not persist; no notifications were published.'); }
    }
    var records = await this.records<IParticipation>('participation');
    var count = 0;
    for (var record of records) {
      for (var action of record.value.pendingActions) {
        var path = this.path('notifications');
        var duplicate = await this.collection(path + '/items?$select=Id&$filter='
          + encodeURIComponent("ERActionKey eq '" + this.rest.escape(action.key) + "'"));
        if (!duplicate.length) {
          await this.rest.post(path + '/items', { __metadata: { type: await this.type('notifications') }, Title: action.type,
            ERNotificationType: 'workflowAction', ERActionKey: action.key, ERPayloadVersion: 1,
            ERProcessingStatus: 'pending', ERAttempts: 0, ERProcessed: false,
            EREventId: record.value.eventId, ERRecipientEmails: record.value.person.email,
            ERPayloadJson: JSON.stringify({ version: 1, action: action.type, actionId: action.key,
              occurredAt: action.at, participationId: record.Id, eventId: record.value.eventId,
              parentId: record.value.parentId, runKey: record.value.runKey }) });
        }
        count++;
      }
      if (record.value.pendingActions.length) {
        var fresh = await this.read<IParticipation>('participation', record.Id);
        var completedKeys = record.value.pendingActions.map((action): string => action.key);
        await this.write('participation', fresh.key, { ...fresh.value, pendingActions: fresh.value.pendingActions.filter((action): boolean =>
          completedKeys.indexOf(action.key) < 0) }, fresh);
      }
    }
    var eventRows = await this.collection(this.path('events') + '/items?$select=Id,ERActionIntents');
    for (var event of eventRows) {
      var intents: { key: string; type: string; at: string }[] = JSON.parse(event.ERActionIntents || '[]');
      for (var intent of intents) {
        var duplicates = await this.collection(this.path('notifications') + '/items?$select=Id&$filter='
          + encodeURIComponent("ERActionKey eq '" + this.rest.escape(intent.key) + "'"));
        if (!duplicates.length) {
          await this.rest.post(this.path('notifications') + '/items', { __metadata: { type: await this.type('notifications') },
            Title: intent.type, ERNotificationType: 'workflowAction', ERActionKey: intent.key, ERPayloadVersion: 1,
            ERProcessingStatus: 'pending', ERAttempts: 0, ERProcessed: false, EREventId: event.Id,
            ERPayloadJson: JSON.stringify({ version: 1, action: intent.type, actionId: intent.key, eventId: event.Id, occurredAt: intent.at }) });
        }
        count++;
      }
      if (intents.length) {
        var freshEvent = await this.rest.get(this.path('events') + '/items(' + event.Id + ')?$select=ERActionIntents');
        var etag = freshEvent.response.headers.get('ETag');
        if (!etag || etag === '*') { throw new Error('An exact event ETag is required to acknowledge notification intents.'); }
        var done = intents.map((intent): string => intent.key);
        var remaining = JSON.parse(this.rest.item(freshEvent.data).ERActionIntents || '[]')
          .filter((intent: { key: string }): boolean => done.indexOf(intent.key) < 0);
        await this.rest.post(this.path('events') + '/items(' + event.Id + ')', { __metadata: { type: await this.type('events') },
          ERActionIntents: JSON.stringify(remaining) }, { 'IF-MATCH': etag, 'X-HTTP-Method': 'MERGE' });
      }
    }
    return count;
  }
}

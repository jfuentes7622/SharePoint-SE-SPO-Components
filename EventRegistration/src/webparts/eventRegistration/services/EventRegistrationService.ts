import { SPHttpClient } from '@microsoft/sp-http';
import {
  IAttendeeItem,
  IAvailability,
  IEventDraft,
  IEventItem,
  IRegistrationItem,
  IRegistrationRequest,
  IRegistrationResult,
  ISessionItem,
  ISetupResult,
  ISlotItem,
  IUserInfo, IAttendeePolicy, IEligibleAttendee, ITrainingAssignment, TrainingStatus, IRegistrationOverview
} from '../models';
import { eventOccurrences, eventCalendarWarnings } from '../helpers/recurrence';
import { validateCapacityDecrease } from '../helpers/capacity';
import SharePointRestClient, { IRestResult } from './SharePointRestClient';
import { eventLocationTypes, IFieldSchema, IListSchema, listSchemas, listTitle } from './schema';
import { resolvePlanningTimezone, browserPlanningTimezone, planningInstant,
  IPlanningSettings, defaultPlanningSettings, validatePlanningSettings } from '../helpers/planning';

export interface IEventScheduleReview {
  draft: IEventDraft;
  warnings: string[];
  signature: string;
}

interface IClaimRecord {
  slot: ISlotItem;
  attendee: IAttendeeItem;
}

export default class EventRegistrationService {
  private rest: SharePointRestClient;
  private prefix: string;
  private entityTypes: { [key: string]: string } = {};
  private listIds: { [key: string]: string } = {};
  private organizerGroupId: number;

  constructor(webUrl: string, client: SPHttpClient, prefix: string, enableDiagnostics: boolean, organizerGroupId: number = 0) {
    this.rest = new SharePointRestClient(webUrl, client, enableDiagnostics);
    this.prefix = String(prefix || 'SPS Event Registration').trim() || 'SPS Event Registration';
    this.organizerGroupId = organizerGroupId;
  }

  public setDiagnostics(enabled: boolean): void {
    this.rest.setDiagnostics(enabled);
  }

  public hasRequiredLists(): Promise<boolean> {
    var titles = listSchemas.map((schema: IListSchema): string => listTitle(this.prefix, schema.key));
    var filter = titles.map((title: string): string => "Title eq '" + this.rest.escape(title) + "'").join(' or ');
    return this.rest.get('web/lists?$select=Title&$filter=' + encodeURIComponent(filter)
      + '&$top=' + String(titles.length)).then((result: IRestResult): boolean => {
        var lists = this.rest.rows(result.data);
        return titles.every(function(title: string): boolean {
          return lists.some(function(list: any): boolean { return list.Title === title; });
        });
      });
  }

  public hasRequiredSchema(): Promise<boolean> {
    return this.hasRequiredLists().then((exists: boolean): Promise<boolean> | boolean => {
      if (!exists) {
        return false;
      }
      return Promise.all(listSchemas.map((schema: IListSchema): Promise<boolean> => {
        return this.getFields(schema, schema.fields).then((fields: any[]): Promise<boolean> | boolean => {
          var ready = schema.fields.every((field: IFieldSchema): boolean => {
            var existing = fields.filter(function(candidate: any): boolean {
              return candidate.InternalName === field.internalName;
            })[0];
            if (!existing) {
              return false;
            }
            this.validateField(field, existing);
            return true;
          });
          if (!ready) {
            return false;
          }
          return Promise.all(schema.fields.filter(function(field: IFieldSchema): boolean {
            return !!field.lookupListKey;
          }).map((field: IFieldSchema): Promise<boolean> => {
            return this.getLookupState(schema, field).then(function(lookup: any): boolean {
              return lookup.Indexed === true && Number(lookup.RelationshipDeleteBehavior) === 2;
            });
          })).then(function(lookups: boolean[]): boolean {
            return lookups.every(function(value: boolean): boolean { return value; });
          });
        });
      })).then((ready: boolean[]): boolean => ready.every(function(value: boolean): boolean { return value; }));
    });
  }

  public getCurrentUser(): Promise<IUserInfo & { isSiteAdmin: boolean }> {
    return this.rest.get('web/currentuser?$select=Id,Title,Email,LoginName,IsSiteAdmin').then((result: IRestResult): any => {
      var item = this.rest.item(result.data);
      return {
        id: Number(item.Id),
        title: String(item.Title || item.LoginName || ''),
        email: String(item.Email || ''),
        loginName: String(item.LoginName || ''),
        isSiteAdmin: item.IsSiteAdmin === true
      };
    });
  }

  public isOrganizer(groupId: number): Promise<boolean> {
    return this.getCurrentUser().then((user: any): Promise<boolean> | boolean => {
      if (user.isSiteAdmin) {
        return true;
      }
      if (!groupId || groupId <= 0) {
        return false;
      }
      return this.rest.get("web/sitegroups/getById(" + String(groupId) + ")/users?$select=Id")
        .then((result: IRestResult): boolean => {
          return this.rest.rows(result.data).some(function(member: any): boolean {
            return Number(member.Id) === Number(user.id);
          });
        });
    });
  }

  public getSiteGroups(): Promise<Array<{ key: number; text: string }>> {
    return this.rest.get('web/sitegroups?$select=Id,Title&$orderby=Title').then((result: IRestResult): any[] => {
      return this.rest.rows(result.data).map(function(group: any): any {
        return { key: Number(group.Id), text: String(group.Title || '') };
      });
    });
  }

  public getSiteUsers(search?: string): Promise<IUserInfo[]> {
    var query = String(search || '').trim();
    var filter = 'PrincipalType eq 1';
    if (query) {
      var escaped = this.rest.escape(query);
      filter += " and (startswith(Title,'" + escaped + "') or startswith(Email,'" + escaped
        + "') or startswith(LoginName,'" + escaped + "'))";
    }
    return this.rest.get('web/siteusers?$select=Id,Title,Email,LoginName&$filter=' + encodeURIComponent(filter)
      + '&$orderby=Title' + (query ? '&$top=20' : ''))
      .then((result: IRestResult): IUserInfo[] => {
        return this.rest.rows(result.data).map(function(user: any): IUserInfo {
          return {
            id: Number(user.Id),
            title: String(user.Title || user.LoginName || ''),
            email: String(user.Email || ''),
            loginName: String(user.LoginName || '')
          };
        }).filter(function(user: IUserInfo): boolean { return user.id > 0; });
      });
  }

  public searchPeople(search: string): Promise<IUserInfo[]> {
    var query = search.trim();
    if (query.length < 2 || query.length > 200) {
      return Promise.reject(new Error('Enter between 2 and 200 characters to search for a person.'));
    }
    return this.rest.post('SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser', {
      queryParams: {
        __metadata: { type: 'SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters' },
        AllowEmailAddresses: true, AllowMultipleEntities: true, AllUrlZones: false,
        MaximumEntitySuggestions: 20, PrincipalSource: 15, PrincipalType: 1, QueryString: query
      }
    }).then((result: IRestResult): IUserInfo[] => {
      var response = this.rest.item(result.data);
      var serializedPeople = response && (typeof response.ClientPeoplePickerSearchUser === 'string'
        ? response.ClientPeoplePickerSearchUser : response.value);
      if (typeof serializedPeople !== 'string') {
        throw new Error('SharePoint returned an unexpected people search response.');
      }
      var people = JSON.parse(serializedPeople);
      if (!Array.isArray(people)) { throw new Error('SharePoint returned invalid people search results.'); }
      return people.filter(function(person: any): boolean {
        return person.IsResolved === true && person.EntityType === 'User';
      }).map(function(person: any): IUserInfo {
        if (!person.Key || !person.DisplayText) { throw new Error('SharePoint returned an invalid person. Search again.'); }
        return { id: 0, title: person.DisplayText, loginName: person.Key,
          email: String(person.EntityData && person.EntityData.Email || '') };
      });
    });
  }

  public getPerson(id: number): Promise<IUserInfo> {
    if (!isFinite(id) || id <= 0 || Math.floor(id) !== id) { return Promise.reject(new Error('Choose a valid person.')); }
    return this.rest.get('web/siteusers/getById(' + id + ')?$select=Id,Title,Email,LoginName').then((result): IUserInfo => {
      var person = this.normalizePerson(this.rest.item(result.data));
      if (person.id !== id) { throw new Error('The saved person could not be resolved. Select the person again.'); }
      return person;
    });
  }

  public resolvePerson(user: IUserInfo): Promise<IUserInfo> {
    if (!user.loginName) { return Promise.reject(new Error('Select a person returned by SharePoint people search.')); }
    return this.rest.post('web/ensureuser', { logonName: user.loginName }).then((result: IRestResult): IUserInfo => {
      var resolved = this.normalizePerson(this.rest.item(result.data));
      if (!resolved.id || !resolved.loginName || resolved.loginName.toLowerCase() !== user.loginName.toLowerCase()) {
        throw new Error('The selected person could not be resolved to the same SharePoint account. Search again.');
      }
      return resolved;
    });
  }

  private requireOrganizer(): Promise<void> {
    return this.isOrganizer(this.organizerGroupId).then(function(allowed: boolean): void {
      if (!allowed) { throw new Error('This action requires an authorized organizer.'); }
    });
  }

  private trainingState<T>(key: string, id: number, query: string = ''): Promise<{ item: T; etag: string }> {
    if (!isFinite(id) || id <= 0 || Math.floor(id) !== id) { return Promise.reject(new Error('Invalid item identity.')); }
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items(" + id + ')' + query)
      .then((result: IRestResult): { item: T; etag: string } => {
        var etag = result.response.headers.get('ETag');
        if (!etag || etag === '*') { throw new Error('An exact item ETag is required. Refresh before making changes.'); }
        return { item: this.rest.item(result.data) as T, etag };
      });
  }

  public getAttendeePolicy(): Promise<IAttendeePolicy> {
    return this.getRows('policy', "?$select=Id&$filter=ERPolicyKey eq 'default'").then((rows: any[]): Promise<IAttendeePolicy> | IAttendeePolicy => {
      if (rows.length > 1) { throw new Error('The shared attendee policy is duplicated. Ask an administrator to repair it.'); }
      if (!rows.length) { return { id: 0, mode: 'open', etag: '' }; }
      return this.trainingState<{ ERPolicyKey: string; ERAttendeeMode: 'open' | 'restricted' }>('policy', rows[0].Id).then(function(state): IAttendeePolicy {
        if (state.item.ERPolicyKey !== 'default' || ['open', 'restricted'].indexOf(state.item.ERAttendeeMode) < 0) {
          throw new Error('The shared attendee policy is invalid; attendee changes are blocked.');
        }
        return { id: rows[0].Id, mode: state.item.ERAttendeeMode, etag: state.etag };
      });
    });
  }

  public saveAttendeePolicy(expected: IAttendeePolicy, mode: 'open' | 'restricted'): Promise<void> {
    if (['open', 'restricted'].indexOf(mode) < 0) { return Promise.reject(new Error('Choose a valid attendee selection mode.')); }
    return this.requireOrganizer().then((): Promise<IAttendeePolicy> => this.getAttendeePolicy()).then((fresh): Promise<void> => {
      if (fresh.id !== expected.id || fresh.etag !== expected.etag) { throw new Error('The attendee policy changed. Refresh before saving.'); }
      return fresh.id ? this.updateItem('policy', fresh.id, { ERAttendeeMode: mode }, fresh.etag)
        : this.createItem('policy', { Title: 'Shared Attendee Policy', ERPolicyKey: 'default', ERAttendeeMode: mode }).then((): void => undefined);
    });
  }

  public getEligibleAttendees(includeInactive: boolean = false, search: string = ''): Promise<IEligibleAttendee[]> {
    var allowed = includeInactive ? this.requireOrganizer() : Promise.resolve();
    var filter = includeInactive ? '' : 'ERActive eq 1';
    if (search) {
      var escaped = this.rest.escape(search.trim());
      filter += (filter ? ' and ' : '') + "(startswith(ERPerson/Title,'" + escaped + "') or startswith(ERPerson/EMail,'" + escaped + "'))";
    }
    return allowed.then((): Promise<IEligibleAttendee[]> => this.getRows('eligible',
      '?$select=Id,ERPersonId,ERPerson/Id,ERPerson/Title,ERPerson/EMail,ERActive&$expand=ERPerson'
      + (filter ? '&$filter=' + encodeURIComponent(filter) : '') + '&$orderby=Title'))
      .then((rows: IEligibleAttendee[]): Promise<IEligibleAttendee[]> | IEligibleAttendee[] => {
        if (!includeInactive) { return rows; }
        return Promise.all(rows.map((row): Promise<IEligibleAttendee> => this.trainingState<IEligibleAttendee>('eligible', row.Id,
          '?$select=Id,ERPersonId,ERPerson/Id,ERPerson/Title,ERPerson/EMail,ERActive&$expand=ERPerson')
          .then(function(state): IEligibleAttendee { return { ...state.item, etag: state.etag }; })));
      });
  }

  public searchAttendees(search: string): Promise<IUserInfo[]> {
    return this.getAttendeePolicy().then((policy): Promise<IUserInfo[]> => {
      if (policy.mode === 'open') { return this.searchPeople(search); }
      return this.getEligibleAttendees(false, search).then((rows): IUserInfo[] => rows.map((row): IUserInfo => {
        if (!row.ERPerson || row.ERPerson.Id !== row.ERPersonId || row.ERActive !== true) { throw new Error('Invalid eligible attendee record.'); }
        return this.normalizePerson(row.ERPerson);
      }));
    });
  }

  public addEligibleAttendee(user: IUserInfo): Promise<void> {
    return this.requireOrganizer().then((): Promise<IUserInfo> => user.id > 0 ? Promise.resolve(user) : this.resolvePerson(user))
      .then((resolved): Promise<void> => {
        if (!isFinite(resolved.id) || resolved.id <= 0 || Math.floor(resolved.id) !== resolved.id) { throw new Error('Select a resolved SharePoint person.'); }
        return this.createItem('eligible', { Title: resolved.title, ERPersonId: resolved.id, ERPersonKey: String(resolved.id), ERActive: true })
          .then((): void => undefined);
      });
  }

  public setEligibleAttendee(id: number, active: boolean, expectedEtag: string): Promise<void> {
    return this.requireOrganizer().then((): Promise<{ item: IEligibleAttendee; etag: string }> => this.trainingState<IEligibleAttendee>('eligible', id))
      .then((state): Promise<void> => {
        if (state.etag !== expectedEtag) { throw new Error('The roster entry changed. Refresh before saving.'); }
        return this.updateItem('eligible', id, { ERActive: active }, state.etag);
      });
  }

  public removeEligibleAttendee(id: number, expectedEtag: string): Promise<void> {
    return this.requireOrganizer().then((): Promise<{ item: IEligibleAttendee; etag: string }> =>
      this.trainingState<IEligibleAttendee>('eligible', id)).then((state): Promise<void> => {
        if (state.etag !== expectedEtag) { throw new Error('The roster entry changed. Refresh before removing it.'); }
        if (state.item.ERActive !== false) { throw new Error('Deactivate the attendee before removing the roster entry.'); }
        return this.deleteItem('eligible', id, state.etag);
      });
  }

  private assertEligible(users: IUserInfo[]): Promise<void> {
    if (!users.length || users.some(function(user: IUserInfo): boolean {
      return !isFinite(user.id) || user.id <= 0 || Math.floor(user.id) !== user.id;
    }) || users.some(function(user: IUserInfo, index: number): boolean {
      return users.slice(0, index).some(function(other: IUserInfo): boolean { return user.id === other.id; });
    })) { return Promise.reject(new Error('Select distinct, resolved attendees.')); }
    return this.getAttendeePolicy().then((policy): Promise<void> | void => {
      if (policy.mode === 'open') { return; }
      return users.reduce((chain: Promise<void>, user: IUserInfo): Promise<void> => chain.then((): Promise<void> =>
        this.getRows('eligible', "?$select=Id,ERPersonId,ERActive&$filter=ERPersonKey eq '" + user.id + "'").then(function(rows: IEligibleAttendee[]): void {
          if (rows.length !== 1 || rows[0].ERPersonId !== user.id || rows[0].ERActive !== true) { throw new Error('An attendee is not active in the eligible roster: ' + user.title); }
        })), Promise.resolve());
    });
  }

  private assignmentQuery(): string {
    return '?$select=Id,EREventId,EREvent/Title,ERPersonId,ERPerson/Title,ERPerson/EMail,'
      + 'ERRequired,ERProgress,ERCompletedOn,ERConfirmedOn,ERConfirmedById,ERNotes,EREvidenceUrl,ERHistory&$expand=EREvent,ERPerson';
  }

  public getAssignments(organizer: boolean = false, ownerGroupId?: number): Promise<ITrainingAssignment[]> {
    var participantId: number;
    var events: { [id: string]: Promise<IEventItem> } = {};
    return (organizer ? this.requireOrganizer() : Promise.resolve()).then((): Promise<IUserInfo> => this.getCurrentUser())
      .then((user): Promise<ITrainingAssignment[]> => {
        participantId = user.id;
        if (!organizer && ownerGroupId !== undefined) {
          return this.getOwnedEvents(ownerGroupId).then((owned): Promise<ITrainingAssignment[]> =>
            owned.filter((event): boolean => event.ERTiming === 'anytime').reduce((chain, event): Promise<ITrainingAssignment[]> =>
              chain.then((rows): Promise<ITrainingAssignment[]> => this.getRows('assignments',
                this.assignmentQuery() + '&$filter=EREventId eq ' + event.Id + '&$orderby=Id desc')
                .then((next): ITrainingAssignment[] => rows.concat(next))), Promise.resolve([] as ITrainingAssignment[])));
        }
        return this.getRows('assignments', this.assignmentQuery()
          + (organizer ? '' : '&$filter=ERPersonId eq ' + user.id) + '&$orderby=Id desc');
      })
      .then((rows: ITrainingAssignment[]): Promise<ITrainingAssignment[]> => Promise.all(rows.map((row): Promise<ITrainingAssignment> =>
        this.trainingState<ITrainingAssignment>('assignments', row.Id, this.assignmentQuery()).then((state): Promise<ITrainingAssignment> => {
          if (!organizer && ownerGroupId === undefined && state.item.ERPersonId !== participantId) { throw new Error('Assignment ownership changed. Refresh before continuing.'); }
          var eventId = state.item.EREventId;
          if (!isFinite(eventId) || eventId <= 0 || Math.floor(eventId) !== eventId) { throw new Error('The assignment has an invalid event reference.'); }
          var key = String(eventId);
          if (!events[key]) {
            events[key] = this.getItem<IEventItem>('events', eventId, '?$select=Id,Title,ERCompleteBy,ERTiming,EROrganizerId');
          }
          return events[key].then(function(event: IEventItem): ITrainingAssignment {
            if (event.Id !== eventId) { throw new Error('The assignment event identity changed. Refresh before continuing.'); }
            if (!organizer && ownerGroupId !== undefined && (event.EROrganizerId !== participantId || event.ERTiming !== 'anytime')) {
              throw new Error('Event ownership changed. Refresh the owner view before continuing.');
            }
            return { ...state.item, EREvent: { Title: event.Title, ERCompleteBy: event.ERCompleteBy, ERTiming: event.ERTiming,
              EROrganizerId: event.EROrganizerId }, etag: state.etag };
          });
        }))));
  }

  private eventAssignments(eventId: number, userId: number): Promise<ITrainingAssignment[]> {
    return this.getRows('assignments', "?$filter=ERAssignmentKey eq '" + eventId + ':' + userId + "'");
  }

  public assignTraining(eventId: number, users: IUserInfo[], required: boolean, self: boolean = false): Promise<void> {
    return (self ? Promise.resolve() : this.requireOrganizer()).then((): Promise<IUserInfo> => this.getCurrentUser())
      .then((actor): Promise<void> => this.getItem<IEventItem>('events', eventId).then((event): Promise<void> => {
        if (!event.ERTrainingEnabled || ['draft', 'open'].indexOf(event.ERStatus) < 0) { throw new Error('Choose an active event with completion tracking enabled.'); }
        if (self && (required || users.length !== 1 || users[0].id !== actor.id || event.EREnrollment === 'assigned'
          || event.ERStatus !== 'open' || event.ERRegistrationOpen && new Date(event.ERRegistrationOpen).getTime() > Date.now()
          || event.ERRegistrationClose && new Date(event.ERRegistrationClose).getTime() < Date.now())) {
          throw new Error('This event does not permit this self-enrollment.');
        }
        return this.assertEligible(users).then((): Promise<void> => users.reduce((chain: Promise<void>, person: IUserInfo): Promise<void> =>
          chain.then((): Promise<void> => this.eventAssignments(event.Id, person.id).then((existing): Promise<void> | void => {
            if (existing.length) {
              if (existing.length !== 1 || existing[0].ERRequired !== required
                || ['withdrawn', 'waived'].indexOf(existing[0].ERProgress) >= 0) {
                throw new Error('An assignment already exists for ' + person.title + '. Review its requirement and history instead of creating another.');
              }
              return;
            }
            return this.createItem('assignments', { Title: (event.Title + ' - ' + person.title).slice(0, 255), EREventId: event.Id,
              ERPersonId: person.id, ERAssignmentKey: event.Id + ':' + person.id, ERRequired: required, ERProgress: 'notStarted',
              ERHistory: JSON.stringify([{ at: new Date().toISOString(), by: actor.id, action: 'assigned', required }]) })
              .then((): void => undefined);
          })), Promise.resolve()));
      }));
  }

  public updateAssignment(id: number, expectedEtag: string, progress: TrainingStatus,
    changes: { required?: boolean; notes?: string; evidence?: string; completedOn?: string } = {}, ownerGroupId?: number): Promise<void> {
    return Promise.all([this.getCurrentUser(), this.isOrganizer(this.organizerGroupId)])
      .then((access: [IUserInfo, boolean]): Promise<void> => this.trainingState<ITrainingAssignment>('assignments', id)
        .then((state): Promise<void> => {
          var row = state.item; var actor = access[0]; var organizer = ownerGroupId === undefined && access[1];
          if (state.etag !== expectedEtag) { throw new Error('The assignment changed. Refresh before saving.'); }
          var ownerAccess = !organizer && ownerGroupId !== undefined && ownerGroupId > 0
            ? this.isOrganizer(ownerGroupId).then((member): Promise<boolean> | boolean => member
              ? this.getItem<IEventItem>('events', row.EREventId, '?$select=Id,EROrganizerId,ERTiming')
                .then((event): boolean => event.Id === row.EREventId && event.EROrganizerId === actor.id && event.ERTiming === 'anytime') : false)
            : Promise.resolve(false);
          return ownerAccess.then((owner): Promise<void> => {
          if (!organizer && (changes.required !== undefined || !owner && row.ERPersonId !== actor.id)) { throw new Error('You cannot change this assignment or its requirement.'); }
          if (ownerGroupId !== undefined && (!owner || row.ERProgress !== 'submitted' || ['completed', 'inProgress'].indexOf(progress) < 0)) {
            throw new Error('Only the assigned event owner in the configured Event Owner Group may review this Anytime completion.');
          }
          if (['completed', 'withdrawn', 'waived'].indexOf(row.ERProgress) >= 0) { throw new Error('This assignment is finalized; its history is retained.'); }
          var allowed = progress === row.ERProgress && organizer && changes.required !== undefined
            || progress === 'inProgress' && (row.ERProgress === 'notStarted' || (organizer || owner) && row.ERProgress === 'submitted')
            || progress === 'submitted' && ['notStarted', 'inProgress'].indexOf(row.ERProgress) >= 0
            || (organizer || owner) && progress === 'completed' && row.ERProgress === 'submitted'
            || organizer && progress === 'waived'
            || progress === 'withdrawn' && (organizer || !row.ERRequired);
          if (!allowed) { throw new Error('The requested completion transition is not permitted.'); }
          if (['waived', 'withdrawn'].indexOf(progress) >= 0 && !String(changes.notes || '').trim()) {
            throw new Error('A reason is required to withdraw or waive an assignment.');
          }
          var body: any = { ERProgress: progress };
          if (changes.required !== undefined) { body.ERRequired = changes.required; }
          if (changes.notes !== undefined) { body.ERNotes = changes.notes; }
          if (changes.evidence !== undefined) {
            if (changes.evidence && !/^https?:\/\/[^ \r\n]+$/i.test(changes.evidence)) { throw new Error('Evidence must be an HTTP or HTTPS link.'); }
            body.EREvidenceUrl = changes.evidence;
          }
          if (progress === 'submitted' && row.ERProgress !== 'submitted') {
            var completed = changes.completedOn ? new Date(changes.completedOn) : new Date();
            if (!isFinite(completed.getTime()) || completed.getTime() > Date.now() + 60000) { throw new Error('Choose a valid completion date that is not in the future.'); }
            body.ERCompletedOn = completed.toISOString();
          }
          if (progress === 'completed') {
            if (!row.ERCompletedOn) { throw new Error('A submitted completion date is required.'); }
            body.ERConfirmedById = actor.id; body.ERConfirmedOn = new Date().toISOString();
          }
          var history = row.ERHistory ? JSON.parse(row.ERHistory) : [];
          if (!Array.isArray(history) || history.length >= 500) { throw new Error('Assignment history is invalid or full; ask an administrator to review it.'); }
          history.push({ at: new Date().toISOString(), by: actor.id, from: row.ERProgress, to: progress,
            required: body.ERRequired === undefined ? row.ERRequired : body.ERRequired, notes: changes.notes, evidence: changes.evidence,
            completedOn: body.ERCompletedOn });
          body.ERHistory = JSON.stringify(history);
          if (body.ERHistory.length > 60000) { throw new Error('Assignment history is full; ask an administrator to archive this assignment cycle.'); }
          return this.updateItem('assignments', id, body, state.etag);
          });
        }));
  }

  public provision(groupId: number): Promise<ISetupResult> {
    return this.getCurrentUser().then((user: any): Promise<ISetupResult> => {
      if (!user.isSiteAdmin && (!groupId || groupId <= 0)) {
        throw new Error('Only a Site Collection Administrator can run setup until an organizer group is configured.');
      }
      return this.isOrganizer(groupId).then((allowed: boolean): Promise<ISetupResult> => {
        if (!allowed) {
          throw new Error('Setup requires Site Collection Administrator or configured organizer group membership.');
        }
        var result: ISetupResult = { createdLists: [], createdFields: [], validatedLists: [], errors: [] };
        return this.provisionLists(0, result).then((): Promise<ISetupResult> => {
          return this.provisionFields(0, result);
        }).then((): Promise<void> => {
          if (result.errors.length > 0) {
            throw new Error('Setup did not complete: ' + result.errors.join(' | '));
          }
          return this.ensureSessionsCalendarView();
        }).then((): ISetupResult => {
          return result;
        });
      });
    });
  }

  public getOwnedEvents(ownerGroupId: number): Promise<IEventItem[]> {
    if (!isFinite(ownerGroupId) || ownerGroupId <= 0 || Math.floor(ownerGroupId) !== ownerGroupId) {
      return Promise.reject(new Error('Configure the Event Owner SharePoint Group in web-part properties to use the owner view.'));
    }
    return Promise.all([this.getCurrentUser(), this.isOrganizer(ownerGroupId)]).then((access): Promise<IEventItem[]> => {
      if (!access[1]) { throw new Error('Membership in the configured Event Owner SharePoint Group is required.'); }
      return this.getEvents(true, access[0].id);
    });
  }

  public getEvents(includeAll?: boolean, ownerId?: number): Promise<IEventItem[]> {
    var filter = ownerId ? '&$filter=EROrganizerId eq ' + ownerId
      : includeAll ? '' : "&$filter=(ERStatus eq 'open' or ERStatus eq 'cancelled' or ERPlanParentId gt 0)";
    return this.getRows('events', '?$select=Id,Title,ERDescription,ERLocation,ERLocationType,EROrganizerId,EROrganizer/Id,EROrganizer/Title,'
      + 'EROrganizer/EMail,ERStatus,ERRegistrationMode,ERRecurrenceType,ERRecurrenceInterval,ERRecurrenceDays,'
      + 'ERRecurrenceUntil,ERRegistrationOpen,ERRegistrationClose,ERMaxSeatsPerRegistration,'
      + 'ERTiming,EREnrollment,ERTrainingEnabled,ERCompleteBy,ERPlanParentId,ERGenerationKey,ERPlanSnapshot,ERTimezone,ERAllowUnregister&$expand=EROrganizer'
      + filter + '&$orderby=Title').then((rows: any[]): IEventItem[] => {
        return rows.map((row: any): IEventItem => {
          if (row.EROrganizer) {
            row.EROrganizer = this.normalizePerson(row.EROrganizer);
          }
          return row as IEventItem;
        });
      });
  }

  public getSessions(eventId?: number, includeClosed?: boolean, selectedSessionId?: number): Promise<ISessionItem[]> {
    var filters: string[] = [];
    if (eventId && eventId > 0) {
      filters.push('EREventId eq ' + String(eventId));
    }
    if (!includeClosed) {
      var upcoming = "ERStatus eq 'open' and EREnd ge datetime'" + new Date().toISOString() + "'";
      if (selectedSessionId > 0 && isFinite(selectedSessionId) && Math.floor(selectedSessionId) === selectedSessionId) {
        filters.push('((' + upcoming + ") or (Id eq " + selectedSessionId + " and ERStatus eq 'cancelled'))");
      } else {
        filters.push(upcoming);
      }
    }
    var filter = filters.length > 0 ? '&$filter=' + filters.join(' and ') : '';
    return this.getRows('sessions', '?$select=Id,Title,EREventId,ERStart,EREnd,ERCapacity,ERWaitlistCapacity,ERStatus,'
      + 'EROccurrenceKey' + filter + '&$orderby=ERStart').then((rows: any[]): ISessionItem[] => rows as ISessionItem[]);
  }

  public getAvailability(sessions: ISessionItem[]): Promise<IAvailability[]> {
    var work = sessions.map((session: ISessionItem): Promise<IAvailability> => {
      return Promise.all([
        this.getRows('slots', "?$select=Id&$filter=ERSessionId eq " + String(session.Id) + " and ERStatus eq 'claimed'"),
        this.getRows('attendees', "?$select=Id&$filter=ERSessionId eq " + String(session.Id) + " and ERStatus eq 'waitlisted'")
      ]).then((parts: any[][]): IAvailability => {
        return {
          sessionId: session.Id,
          capacity: Number(session.ERCapacity || 0),
          claimed: parts[0].length,
          available: Math.max(0, Number(session.ERCapacity || 0) - parts[0].length),
          waitlistCapacity: Number(session.ERWaitlistCapacity || 0),
          waitlisted: parts[1].length
        };
      });
    });
    return Promise.all(work);
  }

  public saveEvent(draft: IEventDraft): Promise<IEventItem> {
    if (!draft.title.trim()) {
      return Promise.reject(new Error('Event title is required.'));
    }
    if (draft.maxSeatsPerRegistration < 1) {
      return Promise.reject(new Error('Maximum seats per registration must be at least 1.'));
    }
    if (draft.locationType && eventLocationTypes.indexOf(draft.locationType) < 0) {
      return Promise.reject(new Error('Choose a valid Location Type.'));
    }
    if (draft.timing && ['scheduled', 'anytime'].indexOf(draft.timing) < 0
      || draft.enrollment && ['open', 'assigned'].indexOf(draft.enrollment) < 0) {
      return Promise.reject(new Error('Choose a valid timing and enrollment mode.'));
    }
    if (draft.timing === 'anytime' && (!draft.completeBy || !isFinite(new Date(draft.completeBy).getTime()))) {
      return Promise.reject(new Error('Anytime events require a valid Complete By deadline.'));
    }
    if (draft.enrollment === 'assigned' && !draft.trainingEnabled && draft.timing !== 'anytime') {
      return Promise.reject(new Error('Assigned Only enrollment requires completion tracking.'));
    }
    var payload: any = {
      Title: draft.title.trim(),
      ERDescription: draft.description || '',
      ERLocation: draft.location || '',
      ERLocationType: draft.locationType || 'To Be Determined',
      EROrganizerId: draft.organizerId,
      ERStatus: draft.status || 'draft',
      ERRegistrationMode: draft.registrationMode || 'perOccurrence',
      ERRecurrenceType: draft.recurrenceType || 'none',
      ERRecurrenceInterval: Math.max(1, Math.floor(Number(draft.recurrenceInterval || 1))),
      ERRecurrenceDays: (draft.recurrenceDays || []).join(','),
      ERRecurrenceUntil: draft.recurrenceUntil ? new Date(draft.recurrenceUntil).toISOString() : undefined,
      ERRegistrationOpen: draft.registrationOpen ? new Date(draft.registrationOpen).toISOString() : undefined,
      ERRegistrationClose: draft.registrationClose ? new Date(draft.registrationClose).toISOString() : undefined,
      ERMaxSeatsPerRegistration: Math.floor(draft.maxSeatsPerRegistration),
      ERTiming: draft.timing || 'scheduled',
      EREnrollment: draft.enrollment || 'open',
      ERTrainingEnabled: draft.timing === 'anytime' || draft.trainingEnabled === true,
      ERCompleteBy: draft.completeBy ? new Date(draft.completeBy).toISOString() : null,
      ERPlanParentId: draft.planParentId,
      ERGenerationKey: draft.generationKey,
      ERPlanSnapshot: draft.planSnapshot,
      ERTimezone: draft.timezone,
      ERAllowUnregister: draft.allowUnregister
    };
    var action = { key: 'event-' + Date.now() + '-' + Math.random().toString(36).slice(2),
      type: draft.status === 'cancelled' ? 'eventCancelled' : draft.status === 'open' ? 'eventPublishedOrChanged' : 'eventChanged',
      at: new Date().toISOString() };
    payload.ERActionIntents = JSON.stringify([action]);
    if (draft.id && draft.id > 0) {
      return this.trainingState<IEventItem>('events', draft.id).then((state): Promise<void> => {
        var existing = state.item;
        payload.ERActionIntents = JSON.stringify(JSON.parse(existing.ERActionIntents || '[]').concat([action]));
        return Promise.all([this.getSessions(draft.id, true), this.getRows('assignments', '?$select=Id&$filter=EREventId eq ' + draft.id + '&$top=1')])
          .then((parts): Promise<void> => {
            if ((existing.ERTiming || 'scheduled') !== payload.ERTiming && (parts[0].length || parts[1].length)) {
              throw new Error('Timing cannot change after sessions or assignments exist. Create a separate event.');
            }
            if (existing.ERTrainingEnabled && !payload.ERTrainingEnabled && parts[1].length) {
              throw new Error('Completion tracking cannot be disabled while assignment history exists.');
            }
            return this.updateItem('events', draft.id, payload, state.etag);
          });
      }).then((): Promise<IEventItem> => this.getItem<IEventItem>('events', draft.id));
    }
    return this.createItem<IEventItem>('events', payload);
  }

  public generateSessionsForEvent(event: IEventItem, draft: IEventDraft): Promise<{ created: number; existing: number }> {
    if (event.ERTiming === 'anytime') { return Promise.resolve({ created: 0, existing: 0 }); }
    var occurrences = eventOccurrences({ ...draft, recurrenceType: event.ERRecurrenceType,
      recurrenceInterval: event.ERRecurrenceInterval || 1 }, event.Id);
    return this.getSessions(event.Id, true).then((existing: ISessionItem[]): Promise<{ created: number; existing: number }> => {
      var keys: { [key: string]: boolean } = {};
      existing.forEach(function(session: ISessionItem): void { keys[session.EROccurrenceKey] = true; });
      var createRows = occurrences.filter(function(occurrence: any): boolean { return !keys[occurrence.key]; });
      var created = 0;
      return createRows.reduce((chain: Promise<void>, occurrence: any): Promise<void> => {
        return chain.then((): Promise<void> => {
          return this.createItem<ISessionItem>('sessions', {
            Title: event.Title + ' - ' + occurrence.start.toLocaleString(),
            EREventId: event.Id,
            ERStart: occurrence.start.toISOString(),
            EREnd: occurrence.end.toISOString(),
            ERCapacity: Math.max(0, Math.floor(Number(draft.capacity || 0))),
            ERWaitlistCapacity: Math.max(0, Math.floor(Number(draft.waitlistCapacity || 0))),
            ERStatus: 'open',
            EROccurrenceKey: occurrence.key
          }).then((session: ISessionItem): Promise<void> => {
            created += 1;
            return this.ensureSlots(session, Number(session.ERCapacity || draft.capacity || 0));
          });
        });
      }, Promise.resolve()).then((): { created: number; existing: number } => {
        return { created: created, existing: occurrences.length - created };
      });
    });
  }

  public reservePlannedAttendee(event: IEventItem, person: IUserInfo): Promise<IRegistrationResult> {
    return this.requireOrganizer().then((): Promise<IRegistrationResult> =>
      Promise.all([this.getCurrentUser(), this.getSessions(event.Id, true)]).then((parts): Promise<IRegistrationResult> => {
        if (!event.ERGenerationKey || !parts[1].length) { throw new Error('A generated overall occurrence is required.'); }
        return this.assertEligible([person]).then((): Promise<IRegistrationResult> => this.getAvailability([parts[1][0]])
          .then((availability): Promise<IRegistrationResult> => this.registerBooking({
            event: { ...event, ERStatus: 'open' }, session: parts[1][0], sessions: parts[1],
            registrant: parts[0], attendees: [person], scope: 'perOccurrence', waitlistOnly: availability[0].available < 1,
            notificationEmail: person.email
          })));
      }));
  }

  public publishPlannedEvent(event: IEventItem, exposed: boolean): Promise<void> {
    return this.requireOrganizer().then((): Promise<void> => this.trainingState<IEventItem>('events', event.Id).then((state): Promise<void> => {
      var actions = JSON.parse(state.item.ERActionIntents || '[]');
      actions.push({ key: 'publish-' + event.Id + '-' + state.etag, type: 'planGenerationCompleted', at: new Date().toISOString() });
      return this.updateItem('events', event.Id, { ERStatus: exposed ? 'open' : 'closed', ERActionIntents: JSON.stringify(actions) }, state.etag);
    }));
  }

  public resolveEventStart(local: string): Promise<{ instant: string; timezone: string }> {
    return this.getGlobalSettings().then((settings): { instant: string; timezone: string } => {
      var zone = resolvePlanningTimezone(settings.timezone, settings.timezone ? undefined : browserPlanningTimezone());
      return { instant: planningInstant(local, zone), timezone: zone };
    });
  }

  public getGlobalSettings(): Promise<IPlanningSettings> {
    return this.getRows('planningSettings', "?$select=ERJson&$filter=ERRecordKey eq 'calendar'").then((rows): IPlanningSettings => {
      if (rows.length > 1) { throw new Error('Duplicate global calendar settings. Ask an organizer to inspect the list.'); }
      var settings: IPlanningSettings = rows.length ? JSON.parse(rows[0].ERJson) : defaultPlanningSettings();
      validatePlanningSettings(settings);
      return settings;
    });
  }

  public reviewEventSchedule(value: IEventDraft): Promise<IEventScheduleReview> {
    return this.getGlobalSettings().then((settings): IEventScheduleReview => {
      var draft = { ...value };
      var configured = draft.timezone || settings.timezone;
      var zone = resolvePlanningTimezone(configured, configured ? undefined : browserPlanningTimezone());
      draft.timezone = zone;
      if (draft.timing !== 'anytime') {
        draft.firstStart = planningInstant(draft.firstStart, zone);
        draft.firstEnd = planningInstant(draft.firstEnd, zone);
        if (draft.recurrenceUntil) { draft.recurrenceUntil = planningInstant(draft.recurrenceUntil, zone); }
      }
      if (draft.registrationOpen) { draft.registrationOpen = planningInstant(draft.registrationOpen, zone); }
      if (draft.registrationClose) { draft.registrationClose = planningInstant(draft.registrationClose, zone); }
      if (draft.completeBy) { draft.completeBy = planningInstant(draft.completeBy, zone); }
      var occurrences = eventOccurrences(draft);
      return { draft: draft, warnings: eventCalendarWarnings(occurrences, settings, zone),
        signature: JSON.stringify({ draft: draft, settings: settings }) };
    });
  }

  public updateSessionCapacity(session: ISessionItem, capacity: number, waitlistCapacity: number): Promise<void> {
    return this.getRows('slots', "?$select=Id,ERSlotNumber,ERStatus&$filter=ERSessionId eq " + String(session.Id))
      .then((slots: ISlotItem[]): Promise<void> => {
        var claimed = slots.filter(function(slot: ISlotItem): boolean { return slot.ERStatus === 'claimed'; });
        validateCapacityDecrease(capacity, claimed.length);
        return this.updateItem('sessions', session.Id, {
          ERCapacity: capacity,
          ERWaitlistCapacity: Math.max(0, Math.floor(waitlistCapacity))
        }).then((): Promise<void> => {
          if (slots.length > capacity) {
            return this.trimAvailableSlots(slots, slots.length - capacity);
          }
          return this.ensureSlots(session, capacity);
        });
      });
  }

  public register(request: IRegistrationRequest): Promise<IRegistrationResult> {
    return Promise.all([this.getItem<IEventItem>('events', request.event.Id), this.getCurrentUser()])
      .then((parts: [IEventItem, IUserInfo]): Promise<IRegistrationResult> => {
        var event = parts[0];
        if (event.ERTiming === 'anytime') { throw new Error('Anytime events use assignments, not seat reservations.'); }
        if (parts[1].id !== request.registrant.id || request.scope !== event.ERRegistrationMode) {
          throw new Error('The registrant or enrollment mode changed. Refresh before registering.');
        }
        return this.assertEligible(request.attendees || []).then((): Promise<void> | void => {
          if (event.EREnrollment !== 'assigned') { return; }
          return request.attendees.reduce((chain: Promise<void>, person): Promise<void> => chain.then((): Promise<void> =>
            this.eventAssignments(event.Id, person.id).then(function(rows): void {
              if (rows.length !== 1 || ['withdrawn', 'waived'].indexOf(rows[0].ERProgress) >= 0) {
                throw new Error('Assigned Only enrollment requires an active assignment for every attendee.');
              }
            })), Promise.resolve());
        }).then((): Promise<ISessionItem[]> => this.getSessions(event.Id, false)).then((sessions): Promise<IRegistrationResult> => {
          var selected = sessions.filter((session): boolean => !!request.session && session.Id === request.session.Id)[0];
          return this.registerBooking({ ...request, event, registrant: parts[1], sessions, session: selected });
        });
      });
  }

  private registerBooking(request: IRegistrationRequest): Promise<IRegistrationResult> {
    var sessions = request.scope === 'series'
      ? request.sessions.filter(function(session: ISessionItem): boolean {
        return session.ERStatus === 'open' && new Date(session.EREnd).getTime() >= new Date().getTime();
      })
      : (request.session ? [request.session] : []);
    if (sessions.length === 0) {
      return Promise.reject(new Error('No applicable open session was selected.'));
    }
    var now = new Date().getTime();
    if (request.event.ERStatus !== 'open'
      || (request.event.ERRegistrationOpen && new Date(request.event.ERRegistrationOpen).getTime() > now)
      || (request.event.ERRegistrationClose && new Date(request.event.ERRegistrationClose).getTime() < now)) {
      return Promise.reject(new Error('Registration is not currently open for this event.'));
    }
    if (!request.attendees || request.attendees.length === 0) {
      return Promise.reject(new Error('Select at least one named attendee.'));
    }
    if (request.attendees.length > Number(request.event.ERMaxSeatsPerRegistration || 1)) {
      return Promise.reject(new Error('This event allows at most ' + String(request.event.ERMaxSeatsPerRegistration) + ' seats per registration.'));
    }
    return this.assertNoDuplicates(request.event.Id, sessions, request.attendees).then((): Promise<IRegistrationResult> => {
      var confirmation = this.confirmationNumber();
      return this.createItem<IRegistrationItem>('registrations', {
        Title: confirmation,
        EREventId: request.event.Id,
        ERSessionId: request.scope === 'perOccurrence' && request.session ? request.session.Id : undefined,
        ERRegistrantId: request.registrant.id,
        ERScope: request.scope,
        ERSeatCount: request.attendees.length,
        ERStatus: 'pending',
        ERConfirmationNumber: confirmation,
        ERCreatedAt: new Date().toISOString()
      }).then((registration: IRegistrationItem): Promise<IRegistrationResult> => {
        return this.createPendingAttendees(registration, request.event.Id, sessions, request.attendees)
          .then((attendees: IAttendeeItem[]): Promise<IRegistrationResult> => {
            if (request.waitlistOnly) {
              return this.canWaitlist(attendees).then((allowed: boolean): Promise<IRegistrationResult> => {
                if (!allowed) {
                  return this.deleteRegistrationArtifacts(registration.Id).then((): Promise<IRegistrationResult> => {
                    throw new Error('The waitlist does not have enough room. No registration was created. Refresh availability.');
                  });
                }
                return this.setAttendeeStatuses(attendees, 'waitlisted').then((): Promise<IRegistrationResult> => {
                  return this.updateItem('registrations', registration.Id, { ERStatus: 'waitlisted' }).then((): Promise<IRegistrationResult> => {
                    registration.ERStatus = 'waitlisted';
                    attendees.forEach(function(attendee: IAttendeeItem): void { attendee.ERStatus = 'waitlisted'; });
                    return this.createNotification('registrationWaitlisted', request.event.Id,
                      request.session ? request.session.Id : undefined, registration,
                      request.notificationEmail === undefined ? request.registrant.email : request.notificationEmail)
                      .then((): IRegistrationResult => ({ registration, attendees, status: 'waitlisted' }));
                  });
                });
              });
            }
            return this.claimAll(attendees, request.registrant.id).then(
              (claims: IClaimRecord[]): Promise<IRegistrationResult> => {
                return this.finalizeConfirmed(registration, attendees, claims,
                  request.notificationEmail === undefined ? request.registrant.email : request.notificationEmail);
              },
              (claimError: any): Promise<IRegistrationResult> => {
                return this.rollbackClaimsForRegistration(registration.Id).then((rollbackErrors: string[]): Promise<IRegistrationResult> => {
                  if (rollbackErrors.length > 0) {
                    throw new Error('Seat claim failed and rollback was incomplete: ' + rollbackErrors.join(' | ')
                      + '. Original error: ' + this.rest.errorMessage(claimError));
                  }
                  return this.deleteRegistrationArtifacts(registration.Id).then((): IRegistrationResult => {
                    throw new Error('A seat could not be reserved: ' + this.rest.errorMessage(claimError)
                      + ' No registration was created. Refresh availability and choose Add To Waitlist if offered.');
                  });
                });
              });
          }, (error: any): Promise<IRegistrationResult> => {
            return this.deleteRegistrationArtifacts(registration.Id).then((): Promise<IRegistrationResult> => {
              throw error;
            });
          });
      });
    });
  }

  public getRegistrations(userId?: number): Promise<IRegistrationItem[]> {
    var filter = userId && userId > 0 ? '&$filter=ERRegistrantId eq ' + String(userId) : '';
    return this.getRows('registrations', this.registrationQuery() + filter + '&$orderby=ERCreatedAt desc')
      .then((rows: IRegistrationItem[]): IRegistrationItem[] => rows.map((row): IRegistrationItem => this.normalizeRegistration(row)));
  }

  private registrationQuery(): string {
    return '?$select=Id,Title,EREventId,ERSessionId,ERRegistrantId,ERRegistrant/Id,'
      + 'ERRegistrant/Title,ERRegistrant/EMail,ERScope,ERSeatCount,ERStatus,ERConfirmationNumber,ERCreatedAt'
      + ',EREvent/Title&$expand=ERRegistrant,EREvent';
  }

  private normalizeRegistration(row: IRegistrationItem): IRegistrationItem {
    if (row.ERRegistrant) { row.ERRegistrant = this.normalizePerson(row.ERRegistrant); }
    return row;
  }

  public getRegistrationOverview(organizer: boolean = false): Promise<IRegistrationOverview> {
    if (organizer) {
      return this.requireOrganizer().then((): Promise<IRegistrationOverview> =>
        Promise.all([this.getRegistrations(), this.getAttendees()]).then((parts): IRegistrationOverview =>
          ({ registrations: parts[0], attendees: parts[1], sessions: [] })));
    }
    return this.getCurrentUser().then((user): Promise<IRegistrationOverview> => {
      if (!user.id || user.id <= 0) { throw new Error('Current user identity is unavailable; history was not loaded.'); }
      return Promise.all([this.getRegistrations(user.id), this.getAttendees(undefined, user.id)]).then((parts): Promise<IRegistrationOverview> => {
        var owned = parts[0];
        var named = parts[1];
        if (named.some((row): boolean => row.ERAttendeeId !== user.id)) {
          throw new Error('SharePoint returned another person in your attendee history.');
        }
        var registrations: { [id: string]: IRegistrationItem } = {};
        owned.forEach((row): void => {
          if (row.ERRegistrantId !== user.id) { throw new Error('Registration ownership changed. Refresh your history.'); }
          registrations[String(row.Id)] = row;
        });
        var missing: number[] = [];
        named.forEach((row): void => {
          if (!registrations[String(row.ERRegistrationId)] && missing.indexOf(row.ERRegistrationId) < 0) {
            missing.push(row.ERRegistrationId);
          }
        });
        return Promise.all(missing.map((id): Promise<IRegistrationItem> => {
          if (!isFinite(id) || id <= 0 || Math.floor(id) !== id) { throw new Error('Invalid attendee registration reference.'); }
          return this.getItem<IRegistrationItem>('registrations', id, this.registrationQuery()).then((row): IRegistrationItem => {
            if (row.Id !== id) { throw new Error('Registration identity changed. Refresh your history.'); }
            return this.normalizeRegistration(row);
          });
        })).then((extra): Promise<IRegistrationOverview> => {
          extra.forEach((row): void => { registrations[String(row.Id)] = row; });
          return Promise.all(owned.map((row): Promise<IAttendeeItem[]> => this.getAttendees(row.Id))).then((groups): Promise<IRegistrationOverview> => {
            var attendees: { [id: string]: IAttendeeItem } = {};
            named.forEach((row): void => { attendees[String(row.Id)] = row; });
            groups.forEach((group): void => group.forEach((row): void => { attendees[String(row.Id)] = row; }));
            var rows = Object.keys(attendees).map((id): IAttendeeItem => attendees[id]);
            var sessionIds: number[] = [];
            rows.forEach((row): void => { if (row.ERSessionId && sessionIds.indexOf(row.ERSessionId) < 0) { sessionIds.push(row.ERSessionId); } });
            Object.keys(registrations).forEach((id): void => {
              var sessionId = registrations[id].ERSessionId;
              if (sessionId && sessionIds.indexOf(sessionId) < 0) { sessionIds.push(sessionId); }
            });
            return Promise.all(sessionIds.map((id): Promise<ISessionItem> => this.getItem<ISessionItem>('sessions', id)))
              .then((sessions): IRegistrationOverview => ({
                registrations: Object.keys(registrations).map((id): IRegistrationItem => registrations[id])
                  .sort((a, b): number => b.Id - a.Id),
                attendees: rows, sessions
              }));
          });
        });
      });
    });
  }

  public getAttendees(registrationId?: number, personId?: number): Promise<IAttendeeItem[]> {
    var filters: string[] = [];
    if (registrationId && registrationId > 0) { filters.push('ERRegistrationId eq ' + String(registrationId)); }
    if (personId && personId > 0) { filters.push('ERAttendeeId eq ' + String(personId)); }
    var filter = filters.length ? '&$filter=' + encodeURIComponent(filters.join(' and ')) : '';
    return this.getRows('attendees', '?$select=Id,ERRegistrationId,EREventId,ERSessionId,ERAttendeeId,ERAttendee/Id,'
      + 'ERAttendee/Title,ERAttendee/EMail,ERAttendeeKey,ERStatus,ERSlotId&$expand=ERAttendee'
      + filter + '&$orderby=Id').then((rows: any[]): IAttendeeItem[] => {
        return rows.map((row: any): IAttendeeItem => {
          if (row.ERAttendee) {
            row.ERAttendee = this.normalizePerson(row.ERAttendee);
          }
          return row as IAttendeeItem;
        });
      });
  }

  public cancelRegistration(registration: IRegistrationItem, requestingUser: IUserInfo, organizer: boolean): Promise<void> {
    return this.cancelAttendees(registration.Id, requestingUser, organizer);
  }

  public removeAttendee(registration: IRegistrationItem, attendee: IAttendeeItem,
    requestingUser: IUserInfo, organizer: boolean): Promise<void> {
    return this.cancelAttendees(registration.Id, requestingUser, organizer, attendee.Id);
  }

  public unregisterNamedAttendee(registrationId: number, attendeeId: number): Promise<void> {
    return this.getCurrentUser().then((actor): Promise<void> => this.cancelAttendees(registrationId, actor, false, attendeeId, true));
  }
  public removeManagedAttendee(registrationId: number, attendeeId: number): Promise<void> {
    return this.getCurrentUser().then((actor): Promise<void> => this.cancelAttendees(registrationId, actor, true, attendeeId));
  }

  public cancelOwnedAttendee(registrationId: number, attendeeId: number, ownerGroupId: number): Promise<void> {
    return Promise.all([this.getCurrentUser(), this.registrationState(registrationId), this.isOrganizer(ownerGroupId)])
      .then((parts): Promise<void> => this.getItem<IEventItem>('events', parts[1].registration.EREventId).then((event): Promise<void> => {
        if (!parts[2] || event.EROrganizerId !== parts[0].id) { throw new Error('Assigned overall owner access is required.'); }
        return this.cancelAttendees(registrationId, parts[0], false, attendeeId, false, event.Id);
      }));
  }

  public reserveOwnedPlanAttendee(eventId: number, person: IUserInfo, ownerGroupId: number): Promise<IRegistrationResult> {
    return Promise.all([this.getCurrentUser(), this.getItem<IEventItem>('events', eventId), this.isOrganizer(ownerGroupId)])
      .then((parts): Promise<IRegistrationResult> => {
        if (!parts[2] || parts[1].EROrganizerId !== parts[0].id || !parts[1].ERGenerationKey || parts[1].ERPlanParentId) {
          throw new Error('Assigned overall owner access is required.');
        }
        return this.assertEligible([person]).then((): Promise<IRegistrationResult> => this.getSessions(eventId, true)
          .then((sessions): Promise<IRegistrationResult> => {
            if (!sessions.length) { throw new Error('The overall occurrence has no session.'); }
            return this.getAvailability([sessions[0]]).then((availability): Promise<IRegistrationResult> =>
              this.registerBooking({ event: { ...parts[1], ERStatus: 'open' }, session: sessions[0], sessions: sessions,
                registrant: parts[0], attendees: [person], scope: 'perOccurrence', waitlistOnly: availability[0].available < 1,
                notificationEmail: person.email }));
          }));
      });
  }

  private registrationState(id: number): Promise<{ registration: IRegistrationItem; etag: string }> {
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, 'registrations'))
      + "')/items(" + String(id) + ")?$select=Id,ERRegistrantId,EREventId,ERSessionId,ERScope,ERSeatCount,ERStatus,"
      + "ERConfirmationNumber,ERRegistrant/Id,ERRegistrant/Title,ERRegistrant/EMail&$expand=ERRegistrant")
      .then((result: IRestResult): { registration: IRegistrationItem; etag: string } => {
        var etag = result.response.headers.get('ETag');
        if (!etag) { throw new Error('SharePoint did not return a registration ETag; refresh before changing attendees.'); }
        var registration = this.rest.item(result.data) as IRegistrationItem;
        if (registration.ERRegistrant) { registration.ERRegistrant = this.normalizePerson(registration.ERRegistrant); }
        return { registration, etag };
      });
  }

  private cancelAttendees(registrationId: number, requestingUser: IUserInfo, organizer: boolean, attendeeId?: number,
    selfNamed?: boolean, ownerEventId?: number): Promise<void> {
    return this.registrationState(registrationId).then((state): Promise<void> => {
      var registration = state.registration;
      if (!organizer && !selfNamed && ownerEventId !== registration.EREventId && Number(registration.ERRegistrantId) !== Number(requestingUser.id)) {
        throw new Error('Participants can change only their own registrations.');
      }
      if (registration.ERStatus === 'cancelled') { return; }
      if (registration.ERStatus === 'pending') { throw new Error('This registration is still pending. Refresh before changing attendees.'); }
      return this.getAttendees(registration.Id).then((all: IAttendeeItem[]): Promise<void> => {
      var selected = attendeeId ? all.filter((row: IAttendeeItem): boolean => row.Id === attendeeId)[0] : undefined;
      if (selfNamed && (!selected || selected.ERAttendeeId !== requestingUser.id)) { throw new Error('You can unregister only your own named attendee seat.'); }
      if (attendeeId && !selected) { throw new Error('This attendee no longer belongs to the selected registration. Refresh and try again.'); }
      var attendees = all.filter((row: IAttendeeItem): boolean => row.ERStatus !== 'cancelled'
        && (!selected || row.ERAttendeeId === selected.ERAttendeeId));
      var sessionIds: { [key: string]: boolean } = {};
      attendees.forEach(function(attendee: IAttendeeItem): void {
        if (attendee.ERSessionId) {
          sessionIds[String(attendee.ERSessionId)] = true;
        }
      });
      var authorized = organizer ? this.requireOrganizer() : ownerEventId === registration.EREventId ? Promise.resolve()
        : this.getCurrentUser().then((actor): Promise<void> => {
        if (actor.id !== requestingUser.id) { throw new Error('The current user does not match the cancellation request.'); }
        return this.getItem<IEventItem>('events', registration.EREventId).then((event): Promise<void> => {
        if (event.ERGenerationKey && !event.ERAllowUnregister) { throw new Error('This plan does not allow attendee self-unregistration. Contact its owner or an organizer.'); }
        return attendees.reduce((chain: Promise<void>, attendee): Promise<void> => chain.then((): Promise<void> =>
          this.eventAssignments(registration.EREventId, attendee.ERAttendeeId).then(function(rows): void {
            if (rows.some(function(row): boolean { return row.ERRequired && ['withdrawn', 'waived'].indexOf(row.ERProgress) < 0; })) {
              throw new Error('An organizer must withdraw or waive the Required assignment before its attendee booking can be removed.');
            }
          })), Promise.resolve());
        });
      });
      return authorized.then((): Promise<string[]> => this.releaseAttendeeSlots(attendees)).then((errors: string[]): Promise<void> => {
        if (errors.length > 0) {
          throw new Error('Cancellation stopped because one or more slots could not be released safely: ' + errors.join(' | '));
        }
        return this.setAttendeeStatuses(attendees, 'cancelled').then((): Promise<void> => {
          return this.getAttendees(registration.Id).then((current: IAttendeeItem[]): Promise<void> => {
            var remaining: { [id: string]: boolean } = {};
            current.filter((row: IAttendeeItem): boolean => row.ERStatus !== 'cancelled')
              .forEach((row: IAttendeeItem): void => { remaining[String(row.ERAttendeeId)] = true; });
            var count = Object.keys(remaining).length;
            return this.updateItem('registrations', registration.Id,
              { ERStatus: count ? registration.ERStatus : 'cancelled', ERSeatCount: count }, state.etag)
              .then((): Promise<void> => {
                return count ? Promise.resolve() : this.createNotification('registrationCancelled', registration.EREventId,
                  registration.ERSessionId, registration,
                  registration.ERRegistrant ? registration.ERRegistrant.email : requestingUser.email);
              });
          })
              .then((): Promise<void> => {
                var ids = Object.keys(sessionIds).map(function(value: string): number { return Number(value); });
                return ids.reduce((chain: Promise<void>, sessionId: number): Promise<void> => {
                  return chain.then((): Promise<void> => this.promoteWaitlist(sessionId));
                }, Promise.resolve());
              });
        });
      });
      });
    });
  }

  public promoteWaitlist(sessionId: number): Promise<void> {
    return this.getRows('registrations', "?$select=Id&$filter=ERStatus eq 'waitlisted'&$orderby=ERCreatedAt asc")
      .then((rows: any[]): Promise<void> => {
        var ids = rows.map(function(row: any): number { return Number(row.Id); });
        return this.filterRegistrationsForSession(ids, sessionId, 0, []).then((eligible: number[]): Promise<void> => {
          return this.tryPromoteNext(eligible, 0);
        });
      });
  }

  private filterRegistrationsForSession(ids: number[], sessionId: number, index: number, eligible: number[]): Promise<number[]> {
    if (index >= ids.length) {
      return Promise.resolve(eligible);
    }
    return this.getAttendees(ids[index]).then((attendees: IAttendeeItem[]): Promise<number[]> => {
      if (attendees.some(function(attendee: IAttendeeItem): boolean {
        return attendee.ERStatus === 'waitlisted' && Number(attendee.ERSessionId) === Number(sessionId);
      })) {
        eligible.push(ids[index]);
      }
      return this.filterRegistrationsForSession(ids, sessionId, index + 1, eligible);
    });
  }

  private tryPromoteNext(ids: number[], index: number): Promise<void> {
    if (index >= ids.length) {
      return Promise.resolve();
    }
    return Promise.all([
      this.getItem<IRegistrationItem>('registrations', ids[index]),
      this.getAttendees(ids[index]),
      this.getSessions(undefined, true)
    ]).then((parts: any[]): Promise<void> => {
      var registration: IRegistrationItem = parts[0];
      var sessionEndById: { [key: string]: number } = {};
      (parts[2] as ISessionItem[]).forEach(function(session: ISessionItem): void {
        sessionEndById[String(session.Id)] = new Date(session.EREnd).getTime();
      });
      var currentTime = new Date().getTime();
      var attendees: IAttendeeItem[] = parts[1].filter(function(attendee: IAttendeeItem): boolean {
        return attendee.ERStatus === 'waitlisted' && !!attendee.ERSessionId
          && sessionEndById[String(attendee.ERSessionId)] >= currentTime;
      });
      if (attendees.length === 0) {
        return this.tryPromoteNext(ids, index + 1);
      }
      return this.claimAll(attendees, registration.ERRegistrantId).then(
        (claims: IClaimRecord[]): Promise<void> => {
          return this.finalizeConfirmed(registration, attendees, claims,
            registration.ERRegistrant ? registration.ERRegistrant.email : '', 'waitlistPromoted').then((): void => undefined);
        },
        (): Promise<void> => {
          return this.rollbackClaimsForRegistration(registration.Id).then((rollbackErrors: string[]): Promise<void> => {
            if (rollbackErrors.length > 0) {
              throw new Error('Waitlist promotion rollback failed: ' + rollbackErrors.join(' | '));
            }
            return this.tryPromoteNext(ids, index + 1);
          });
        });
    });
  }

  private provisionLists(index: number, result: ISetupResult): Promise<ISetupResult> {
    if (index >= listSchemas.length) {
      return Promise.resolve(result);
    }
    var schema = listSchemas[index];
    return this.ensureList(schema, result).then((): Promise<ISetupResult> => {
      return this.provisionLists(index + 1, result);
    }).catch((error: any): Promise<ISetupResult> => {
      result.errors.push(listTitle(this.prefix, schema.key) + ': ' + this.rest.errorMessage(error));
      return this.provisionLists(index + 1, result);
    });
  }

  private provisionFields(index: number, result: ISetupResult): Promise<ISetupResult> {
    if (index >= listSchemas.length) {
      return Promise.resolve(result);
    }
    var schema = listSchemas[index];
    return this.ensureFields(schema, 0, result).then((): Promise<ISetupResult> => {
      return this.provisionFields(index + 1, result);
    }).catch((error: any): Promise<ISetupResult> => {
      result.errors.push(listTitle(this.prefix, schema.key) + ' fields: ' + this.rest.errorMessage(error));
      return this.provisionFields(index + 1, result);
    });
  }

  private ensureList(schema: IListSchema, result: ISetupResult): Promise<void> {
    var title = listTitle(this.prefix, schema.key);
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(title) + "')?$select=Id,ListItemEntityTypeFullName")
      .then((found: IRestResult): void => {
        var list = this.rest.item(found.data);
        this.listIds[schema.key] = String(list.Id);
        this.entityTypes[schema.key] = String(list.ListItemEntityTypeFullName || '');
        result.validatedLists.push(title);
      }).catch((error: any): Promise<void> => {
        if (Number(error.status) !== 404) {
          throw error;
        }
        return this.rest.post('web/lists', {
          __metadata: { type: 'SP.List' },
          BaseTemplate: 100,
          Title: title,
          Description: schema.description,
          ContentTypesEnabled: false
        }).then((created: IRestResult): void => {
          var list = this.rest.item(created.data);
          this.listIds[schema.key] = String(list.Id);
          this.entityTypes[schema.key] = String(list.ListItemEntityTypeFullName || '');
          result.createdLists.push(title);
        });
      });
  }

  private ensureSessionsCalendarView(): Promise<void> {
    var viewsPath = "web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, 'sessions')) + "')/views";
    var viewPath = viewsPath + "/getByTitle('Registration Sessions Calendar')";
    var query = '<Where><DateRangesOverlap><FieldRef Name="ERStart" /><FieldRef Name="EREnd" />'
      + '<Value Type="DateTime"><Month /></Value></DateRangesOverlap></Where>';
    var viewData = '<FieldRef Name="Title" Type="CalendarMonthTitle" />'
      + '<FieldRef Name="Title" Type="CalendarWeekTitle" /><FieldRef Name="Title" Type="CalendarWeekLocation" />'
      + '<FieldRef Name="Title" Type="CalendarDayTitle" /><FieldRef Name="Title" Type="CalendarDayLocation" />';
    var created = false;
    return this.rest.get(viewsPath + '?$select=ViewType,ViewQuery,ViewData&$filter='
      + encodeURIComponent("Title eq 'Registration Sessions Calendar'") + '&$top=1')
      .then((found: IRestResult): Promise<IRestResult> | IRestResult => {
      var views = this.rest.rows(found.data);
      if (views.length > 0) {
        return { data: views[0], response: found.response };
      }
      created = true;
      return this.rest.post(viewsPath + '/add', {
        parameters: {
          __metadata: { type: 'SP.ViewCreationInformation' },
          Title: 'Registration Sessions Calendar',
          ViewTypeKind: 524288,
          ViewFields: { results: ['ERStart', 'EREnd', 'Title'] },
          Query: query,
          RowLimit: 0,
          PersonalView: false,
          SetAsDefaultView: false
        }
      });
    }).then((result: IRestResult): Promise<void> | void => {
      var view = this.rest.item(result.data);
      if (!created && (String(view.ViewType || '').toUpperCase() !== 'CALENDAR'
        || String(view.ViewQuery || '').replace(/\s+/g, '') !== query.replace(/\s+/g, ''))) {
        throw new Error('The Sessions view "Registration Sessions Calendar" is incompatible. '
          + 'Rename it before rerunning setup; existing views will not be replaced.');
      }
      if (!created && view.ViewData) {
        return;
      }
      // Complete a new view, or retry setup after its metadata update failed.
      return this.rest.post(viewPath, {
        __metadata: { type: 'SP.View' },
        ViewData: viewData
      }, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }).then((): void => { return; });
    });
  }

  private ensureFields(schema: IListSchema, index: number, result: ISetupResult): Promise<void> {
    if (index >= schema.fields.length) {
      return Promise.resolve();
    }
    var field = schema.fields[index];
    var title = listTitle(this.prefix, schema.key);
    return this.getFields(schema, [field])
      .then((fields: any[]): Promise<void> | void => {
        if (fields.length === 0) {
          return this.createField(schema, field).then((): void => {
            result.createdFields.push(title + '.' + field.internalName);
          });
        }
        this.validateField(field, fields[0]);
        return this.ensureLookupRelationship(schema, field);
      }).then((): Promise<void> => this.ensureFields(schema, index + 1, result));
  }

  private getFields(schema: IListSchema, fields: IFieldSchema[]): Promise<any[]> {
    var filter = fields.map((field: IFieldSchema): string => {
      return "InternalName eq '" + this.rest.escape(field.internalName) + "'";
    }).join(' or ');
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, schema.key))
      + "')/fields?$select=InternalName,TypeAsString,Required,Indexed,EnforceUniqueValues&$filter="
      + encodeURIComponent(filter) + '&$top=' + String(fields.length))
      .then((found: IRestResult): any[] => this.rest.rows(found.data));
  }

  private validateField(field: IFieldSchema, existing: any): void {
    if (existing.InternalName !== field.internalName) {
      throw new Error('Field ' + field.internalName + ' was returned with internal name ' + String(existing.InternalName)
        + '. Non-destructive setup will not rename it.');
    }
    if (String(existing.TypeAsString || '').toLowerCase() !== field.type.toLowerCase()) {
      throw new Error('Field ' + field.internalName + ' exists as ' + existing.TypeAsString
        + ', expected ' + field.type + '. Non-destructive setup will not replace it.');
    }
    if (field.required === true && existing.Required !== true) {
      throw new Error('Field ' + field.internalName + ' exists but is not required. Update it manually or use a new prefix.');
    }
    if (field.unique && (existing.Indexed !== true || existing.EnforceUniqueValues !== true)) {
      throw new Error('Field ' + field.internalName + ' must enforce unique, indexed values. Repair the field before using training features.');
    }
    if (field.indexed && existing.Indexed !== true) { throw new Error('Field ' + field.internalName + ' must be indexed before training features can be used.'); }
  }

  private lookupFieldPath(schema: IListSchema, field: IFieldSchema): string {
    return "web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, schema.key))
      + "')/fields/getByInternalNameOrTitle('" + this.rest.escape(field.internalName) + "')";
  }

  private getLookupState(schema: IListSchema, field: IFieldSchema): Promise<any> {
    return this.rest.get(this.lookupFieldPath(schema, field) + '?$select=Indexed,RelationshipDeleteBehavior')
      .then((result: IRestResult): any => this.rest.item(result.data));
  }

  private ensureLookupRelationship(schema: IListSchema, field: IFieldSchema): Promise<void> {
    if (!field.lookupListKey) {
      return Promise.resolve();
    }
    var path = this.lookupFieldPath(schema, field);
    var headers = { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' };
    return this.getLookupState(schema, field).then((lookup: any): Promise<void> | void => {
      var behavior = Number(lookup.RelationshipDeleteBehavior);
      if (behavior !== 0 && behavior !== 2) {
        throw new Error('Lookup ' + field.internalName + ' has incompatible delete behavior '
          + String(lookup.RelationshipDeleteBehavior) + '. Setup will not replace an existing relationship.');
      }
      if (lookup.Indexed === true && behavior === 2) {
        return;
      }
      // SharePoint requires a persisted index before enabling Restrict.
      var indexReady = lookup.Indexed === true ? Promise.resolve() : this.rest.post(path, {
        __metadata: { type: 'SP.FieldLookup' }, Indexed: true
      }, headers).then((): Promise<any> => this.getLookupState(schema, field)).then((indexed: any): void => {
        if (indexed.Indexed !== true) {
          throw new Error('Lookup ' + field.internalName + ' could not be indexed. Restrict was not enabled.');
        }
      });
      return indexReady.then((): Promise<void> | void => {
        if (behavior !== 2) {
          return this.rest.post(path, {
            __metadata: { type: 'SP.FieldLookup' }, RelationshipDeleteBehavior: 2
          }, headers).then((): void => undefined);
        }
      }).then((): Promise<any> => this.getLookupState(schema, field)).then((verified: any): void => {
        if (verified.Indexed !== true || Number(verified.RelationshipDeleteBehavior) !== 2) {
          throw new Error('Lookup ' + field.internalName + ' did not retain its index and Restrict relationship. Rerun setup.');
        }
      });
    });
  }

  private createField(schema: IListSchema, field: IFieldSchema): Promise<void> {
    var xml = field.schemaXml;
    if (field.lookupListKey) {
      var targetId = this.listIds[field.lookupListKey];
      if (!targetId) {
        return Promise.reject(new Error('Lookup target list "' + field.lookupListKey + '" has not been provisioned.'));
      }
      xml = xml.replace('{LIST_ID}', '{' + targetId.replace(/[{}]/g, '') + '}');
    }
    var title = listTitle(this.prefix, schema.key);
    return this.rest.post("web/lists/getByTitle('" + this.rest.escape(title) + "')/fields/CreateFieldAsXml", {
      parameters: {
        __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
        SchemaXml: xml,
        Options: 8 // AddFieldInternalNameHint: preserve the ER-prefixed internal name.
      }
    }).then((): Promise<any[]> => this.getFields(schema, [field])).then((fields: any[]): Promise<void> => {
      if (fields.length === 0) {
        throw new Error('SharePoint did not create ' + title + '.' + field.internalName
          + ' with its required internal name. Inspect the list columns and rerun setup; existing columns were not renamed or deleted.');
      }
      this.validateField(field, fields[0]);
      return this.ensureLookupRelationship(schema, field);
    });
  }

  private ensureSlots(session: ISessionItem, desiredCapacity: number): Promise<void> {
    return this.getRows('slots', '?$select=Id,ERSlotNumber,ERStatus&$filter=ERSessionId eq ' + String(session.Id)
      + '&$orderby=ERSlotNumber').then((slots: ISlotItem[]): Promise<void> => {
      var highest = 0;
      slots.forEach(function(slot: ISlotItem): void { highest = Math.max(highest, Number(slot.ERSlotNumber || 0)); });
      var additions: number[] = [];
      for (var number = highest + 1; number <= desiredCapacity; number += 1) {
        additions.push(number);
      }
      return additions.reduce((chain: Promise<void>, slotNumber: number): Promise<void> => {
        return chain.then((): Promise<void> => this.createItem<ISlotItem>('slots', {
          Title: session.Title + ' / Seat ' + String(slotNumber),
          EREventId: session.EREventId,
          ERSessionId: session.Id,
          ERSlotNumber: slotNumber,
          ERStatus: 'available'
        }).then((): void => undefined));
      }, Promise.resolve());
    });
  }

  private trimAvailableSlots(slots: ISlotItem[], removeCount: number): Promise<void> {
    var available = slots.filter(function(slot: ISlotItem): boolean {
      return slot.ERStatus === 'available';
    }).sort(function(left: ISlotItem, right: ISlotItem): number {
      return Number(right.ERSlotNumber || 0) - Number(left.ERSlotNumber || 0);
    }).slice(0, removeCount);
    if (available.length < removeCount) {
      return Promise.reject(new Error('Capacity cannot be reduced because too few slots are safely available to remove.'));
    }
    return available.reduce((chain: Promise<void>, slot: ISlotItem): Promise<void> => {
      return chain.then((): Promise<void> => {
        return this.getRawItem('slots', slot.Id).then((fresh: ISlotItem): Promise<void> => {
          if (fresh.ERStatus !== 'available') {
            throw new Error('Slot ' + String(fresh.Id) + ' was claimed while capacity was being changed. Retry the update.');
          }
          return this.deleteItem('slots', fresh.Id, fresh.etag);
        });
      });
    }, Promise.resolve());
  }

  private assertNoDuplicates(eventId: number, sessions: ISessionItem[], attendees: IUserInfo[]): Promise<void> {
    var keys = attendees.map((user: IUserInfo): string => this.attendeeKey(user));
    var duplicates: string[] = [];
    return sessions.reduce((chain: Promise<void>, session: ISessionItem): Promise<void> => {
      return chain.then((): Promise<void> => {
        return this.getRows('attendees', "?$select=ERAttendeeKey,ERStatus&$filter=EREventId eq " + String(eventId)
          + " and ERSessionId eq " + String(session.Id) + " and ERStatus ne 'cancelled'").then((rows: any[]): void => {
          rows.forEach(function(row: any): void {
            var key = String(row.ERAttendeeKey || '').toLowerCase();
            if (keys.indexOf(key) >= 0 && duplicates.indexOf(key) < 0) {
              duplicates.push(key);
            }
          });
        });
      });
    }, Promise.resolve()).then((): void => {
      if (duplicates.length > 0) {
        throw new Error('An active registration already exists for attendee(s): ' + duplicates.join(', ') + '.');
      }
    });
  }

  private createPendingAttendees(
    registration: IRegistrationItem,
    eventId: number,
    sessions: ISessionItem[],
    users: IUserInfo[]
  ): Promise<IAttendeeItem[]> {
    var rows: IAttendeeItem[] = [];
    return sessions.reduce((sessionChain: Promise<void>, session: ISessionItem): Promise<void> => {
      return sessionChain.then((): Promise<void> => {
        return users.reduce((userChain: Promise<void>, user: IUserInfo): Promise<void> => {
          return userChain.then((): Promise<void> => {
            return this.createItem<IAttendeeItem>('attendees', {
              Title: user.title,
              ERRegistrationId: registration.Id,
              EREventId: eventId,
              ERSessionId: session.Id,
              ERAttendeeId: user.id,
              ERAttendeeKey: this.attendeeKey(user),
              ERStatus: 'pending'
            }).then((created: IAttendeeItem): void => { rows.push(created); });
          });
        }, Promise.resolve());
      });
    }, Promise.resolve()).then((): IAttendeeItem[] => rows);
  }

  private claimAll(attendees: IAttendeeItem[], registrantId: number): Promise<IClaimRecord[]> {
    var claims: IClaimRecord[] = [];
    return attendees.reduce((chain: Promise<void>, attendee: IAttendeeItem): Promise<void> => {
      return chain.then((): Promise<void> => this.claimOne(attendee, registrantId).then((claim: IClaimRecord): void => {
        claims.push(claim);
      }));
    }, Promise.resolve()).then((): IClaimRecord[] => claims);
  }

  private claimOne(attendee: IAttendeeItem, registrantId: number): Promise<IClaimRecord> {
    return this.getRows('slots', "?$select=Id,EREventId,ERSessionId,ERSlotNumber,ERStatus&$filter=ERSessionId eq "
      + String(attendee.ERSessionId) + " and ERStatus eq 'available'&$orderby=ERSlotNumber&$top=30")
      .then((candidates: ISlotItem[]): Promise<IClaimRecord> => this.tryClaimCandidate(candidates, 0, attendee, registrantId));
  }

  private tryClaimCandidate(candidates: ISlotItem[], index: number, attendee: IAttendeeItem, registrantId: number): Promise<IClaimRecord> {
    if (index >= candidates.length) {
      return Promise.reject(new Error('No unclaimed capacity slot remains for session ' + String(attendee.ERSessionId) + '.'));
    }
    var candidate = candidates[index];
    return this.getRawItem('slots', candidate.Id).then((fresh: ISlotItem): Promise<IClaimRecord> => {
      if (fresh.ERStatus !== 'available' || !fresh.etag) {
        return this.tryClaimCandidate(candidates, index + 1, attendee, registrantId);
      }
      return this.updateItem('slots', fresh.Id, {
        ERStatus: 'claimed',
        ERClaimedById: attendee.ERAttendeeId || registrantId,
        ERRegistrationId: attendee.ERRegistrationId,
        ERAttendeeId: attendee.Id,
        ERAttendeeKey: attendee.ERAttendeeKey
      }, fresh.etag).then((): Promise<IClaimRecord> => {
        return this.updateItem('attendees', attendee.Id, { ERSlotId: fresh.Id }).then((): IClaimRecord => {
          attendee.ERSlotId = fresh.Id;
          return { slot: fresh, attendee: attendee };
        });
      }).catch((error: any): Promise<IClaimRecord> => {
        if (Number(error.status) === 412) {
          return this.tryClaimCandidate(candidates, index + 1, attendee, registrantId);
        }
        throw error;
      });
    });
  }

  private finalizeConfirmed(
    registration: IRegistrationItem,
    attendees: IAttendeeItem[],
    claims: IClaimRecord[],
    email: string,
    notificationType?: string
  ): Promise<IRegistrationResult> {
    return this.setAttendeeStatuses(attendees, 'confirmed').then((): Promise<IRegistrationResult> => {
      return this.updateItem('registrations', registration.Id, { ERStatus: 'confirmed' }).then((): Promise<IRegistrationResult> => {
        registration.ERStatus = 'confirmed';
        attendees.forEach(function(attendee: IAttendeeItem): void { attendee.ERStatus = 'confirmed'; });
        return this.createNotification(notificationType || 'registrationConfirmed', registration.EREventId,
          registration.ERSessionId, registration, email).then((): IRegistrationResult => {
            return { registration: registration, attendees: attendees, status: 'confirmed' };
          });
      });
    });
  }

  private canWaitlist(attendees: IAttendeeItem[]): Promise<boolean> {
    var bySession: { [key: string]: number } = {};
    attendees.forEach(function(attendee: IAttendeeItem): void {
      var key = String(attendee.ERSessionId);
      bySession[key] = (bySession[key] || 0) + 1;
    });
    var sessionIds = Object.keys(bySession);
    return Promise.all(sessionIds.map((id: string): Promise<boolean> => {
      return Promise.all([
        this.getItem<ISessionItem>('sessions', Number(id)),
        this.getRows('attendees', "?$select=Id&$filter=ERSessionId eq " + id
          + " and (ERStatus eq 'waitlisted' or ERStatus eq 'pending') and ERRegistrationId ne "
          + String(attendees[0].ERRegistrationId))
      ]).then((parts: any[]): boolean => {
        return Number(parts[0].ERWaitlistCapacity || 0) - parts[1].length >= bySession[id];
      });
    })).then((values: boolean[]): boolean => values.every(function(value: boolean): boolean { return value; }));
  }

  private rollbackClaimsForRegistration(registrationId: number): Promise<string[]> {
    return this.getRows('slots', "?$select=Id&$filter=ERRegistrationId eq " + String(registrationId)
      + " and ERStatus eq 'claimed'").then((slots: ISlotItem[]): Promise<string[]> => {
      var errors: string[] = [];
      return slots.reduce((chain: Promise<void>, slot: ISlotItem): Promise<void> => {
        return chain.then((): Promise<void> => {
          return this.getRawItem('slots', slot.Id).then((fresh: ISlotItem): Promise<void> => {
            return this.updateItem('slots', slot.Id, {
              ERStatus: 'available',
              ERClaimedById: null,
              ERRegistrationId: null,
              ERAttendeeId: null,
              ERAttendeeKey: ''
            }, fresh.etag);
          }).catch((error: any): void => {
            errors.push('slot ' + String(slot.Id) + ': ' + this.rest.errorMessage(error));
          });
        });
      }, Promise.resolve()).then((): string[] => errors);
    });
  }

  private releaseAttendeeSlots(attendees: IAttendeeItem[]): Promise<string[]> {
    var slotIds = attendees.filter(function(attendee: IAttendeeItem): boolean {
      return !!attendee.ERSlotId;
    }).map(function(attendee: IAttendeeItem): number { return Number(attendee.ERSlotId); });
    var errors: string[] = [];
    return slotIds.reduce((chain: Promise<void>, slotId: number): Promise<void> => {
      return chain.then((): Promise<void> => {
        return this.getRawItem('slots', slotId).then((slot: ISlotItem): Promise<void> => {
          var attendee = attendees.filter((row: IAttendeeItem): boolean => Number(row.ERSlotId) === slotId)[0];
          if (slot.ERStatus !== 'available' && (Number(slot.ERRegistrationId) !== Number(attendee.ERRegistrationId)
            || Number(slot.ERAttendeeId) !== Number(attendee.Id))) {
            throw new Error('Slot ownership changed. The other registration was not modified.');
          }
          if (slot.ERStatus === 'available') {
            return this.updateItem('attendees', attendee.Id, { ERSlotId: null });
          }
          return this.updateItem('slots', slotId, {
            ERStatus: 'available',
            ERClaimedById: null,
            ERRegistrationId: null,
            ERAttendeeId: null,
            ERAttendeeKey: ''
          }, slot.etag).then((): Promise<void> => this.updateItem('attendees',
            attendees.filter(function(attendee: IAttendeeItem): boolean {
              return Number(attendee.ERSlotId) === Number(slotId);
            })[0].Id, { ERSlotId: null }));
        }).catch((error: any): void => {
          errors.push('slot ' + String(slotId) + ': ' + this.rest.errorMessage(error));
        });
      });
    }, Promise.resolve()).then((): string[] => errors);
  }

  private setAttendeeStatuses(attendees: IAttendeeItem[], status: string): Promise<void> {
    return attendees.reduce((chain: Promise<void>, attendee: IAttendeeItem): Promise<void> => {
      return chain.then((): Promise<void> => this.updateItem('attendees', attendee.Id, { ERStatus: status }));
    }, Promise.resolve());
  }

  private createNotification(
    type: string,
    eventId: number,
    sessionId: number,
    registration: IRegistrationItem,
    recipientEmail: string
  ): Promise<void> {
    var payload = {
      registrationId: registration.Id,
      confirmationNumber: registration.ERConfirmationNumber,
      eventId: eventId,
      sessionId: sessionId,
      status: registration.ERStatus,
      occurredAt: new Date().toISOString()
    };
    return this.createItem<any>('notifications', {
      Title: type + ' - ' + registration.ERConfirmationNumber,
      EREventId: eventId || undefined,
      ERSessionId: sessionId || undefined,
      ERRegistrationId: registration.Id,
      ERNotificationType: type,
      ERRecipientEmails: recipientEmail || '',
      ERPayloadJson: JSON.stringify(payload),
      ERProcessed: false,
      ERErrorText: ''
    }).then((): void => undefined);
  }

  private deleteRegistrationArtifacts(registrationId: number): Promise<void> {
    return this.getAttendees(registrationId).then((attendees: IAttendeeItem[]): Promise<void> => {
      return attendees.reduce((chain: Promise<void>, attendee: IAttendeeItem): Promise<void> => {
        return chain.then((): Promise<void> => this.deleteItem('attendees', attendee.Id));
      }, Promise.resolve()).then((): Promise<void> => this.deleteItem('registrations', registrationId));
    });
  }

  private attendeeKey(user: IUserInfo): string {
    return String(user.email || user.loginName || user.id).trim().toLowerCase();
  }

  private normalizePerson(person: any): IUserInfo {
    return {
      id: Number(person.Id || person.id || 0),
      title: String(person.Title || person.title || ''),
      email: String(person.EMail || person.Email || person.email || ''),
      loginName: String(person.LoginName || person.loginName || '')
    };
  }

  private confirmationNumber(): string {
    var now = new Date();
    var random = Math.floor(Math.random() * 9000) + 1000;
    return 'ER-' + String(now.getUTCFullYear())
      + this.pad(now.getUTCMonth() + 1) + this.pad(now.getUTCDate())
      + '-' + String(now.getTime()).slice(-6) + '-' + String(random);
  }

  private pad(value: number): string {
    return value < 10 ? '0' + String(value) : String(value);
  }

  private getRows(key: string, query: string): Promise<any[]> {
    var read = (url: string): Promise<any[]> => this.rest.get(url).then((result: IRestResult): Promise<any[]> | any[] => {
      var rows = this.rest.rows(result.data);
      var next = result.data && (result.data['odata.nextLink'] || result.data['@odata.nextLink']
        || result.data.d && result.data.d.__next);
      return next ? read(next).then((remaining: any[]): any[] => rows.concat(remaining)) : rows;
    });
    return read("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items" + query);
  }

  private getItem<T>(key: string, id: number, query: string = ''): Promise<T> {
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items(" + String(id) + ")" + query)
      .then((result: IRestResult): T => this.rest.item(result.data) as T);
  }

  private getRawItem(key: string, id: number): Promise<ISlotItem> {
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items(" + String(id)
      + ")?$select=Id,EREventId,ERSessionId,ERSlotNumber,ERStatus,ERRegistrationId,ERAttendeeId,ERAttendeeKey")
      .then((result: IRestResult): ISlotItem => {
        var item = this.rest.item(result.data) as ISlotItem;
        item.etag = result.response.headers.get('ETag') || result.response.headers.get('etag') || '';
        if (!item.etag) {
          throw new Error('SharePoint did not return an ETag for slot ' + String(id) + '; the slot was not modified.');
        }
        return item;
      });
  }

  private createItem<T>(key: string, payload: any): Promise<T> {
    return this.getEntityType(key).then((entityType: string): Promise<T> => {
      var body: any = this.cleanPayload(payload);
      body.__metadata = { type: entityType };
      return this.rest.post("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items", body)
        .then((result: IRestResult): T => this.rest.item(result.data) as T);
    });
  }

  private updateItem(key: string, id: number, payload: any, etag?: string): Promise<void> {
    return this.getEntityType(key).then((entityType: string): Promise<void> => {
      var body: any = this.cleanPayload(payload);
      body.__metadata = { type: entityType };
      return this.rest.post("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items(" + String(id) + ")",
        body, { 'IF-MATCH': etag || '*', 'X-HTTP-Method': 'MERGE' }).then((): void => undefined);
    });
  }

  private deleteItem(key: string, id: number, etag?: string): Promise<void> {
    return this.rest.post("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key)) + "')/items(" + String(id) + ")",
      undefined, { 'IF-MATCH': etag || '*', 'X-HTTP-Method': 'DELETE' }).then((): void => undefined);
  }

  private getEntityType(key: string): Promise<string> {
    if (this.entityTypes[key]) {
      return Promise.resolve(this.entityTypes[key]);
    }
    return this.rest.get("web/lists/getByTitle('" + this.rest.escape(listTitle(this.prefix, key))
      + "')?$select=Id,ListItemEntityTypeFullName").then((result: IRestResult): string => {
        var list = this.rest.item(result.data);
        this.listIds[key] = String(list.Id);
        this.entityTypes[key] = String(list.ListItemEntityTypeFullName);
        return this.entityTypes[key];
      });
  }

  private cleanPayload(payload: any): any {
    var result: any = {};
    Object.keys(payload || {}).forEach(function(key: string): void {
      if (payload[key] !== undefined) {
        result[key] = payload[key];
      }
    });
    return result;
  }
}

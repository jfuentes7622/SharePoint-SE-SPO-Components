import * as React from 'react';
import { ItemOperation, IOperationResult, publishOperation } from '../../../../../scripts/control-operation-events';
import styles from './EventRegistration.module.scss';
import { IEventRegistrationProps } from './IEventRegistrationProps';
import {
  IAttendeeItem,
  IAvailability,
  IEventDraft,
  IEventItem,
  IRegistrationItem,
  IRegistrationResult,
  ISessionItem,
  IUserInfo, IAttendeePolicy, IEligibleAttendee, ITrainingAssignment, TrainingStatus
} from '../models';
import EventRegistrationService, { IEventScheduleReview } from '../services/EventRegistrationService';
import PlanningPanel from './PlanningPanel';
import RegistrationDialog from './RegistrationDialog';
import PersonPicker from './PersonPicker';
import { planningLocal } from '../helpers/planning';
import { getDisplayMode, getRegistrationPageUrl } from '../helpers/displayMode';
import { eventLocationTypes, listTitle } from '../services/schema';
import { assignmentFinal, assignmentOverdue, completionSummary, registrationHistory, filterReport,
  IReportFilter, IReportData, reportDateError } from '../helpers/reporting';

export interface IEventRegistrationState {
  loading: boolean;
  initialized: boolean;
  organizer: boolean;
  user?: IUserInfo;
  users: IUserInfo[];
  events: IEventItem[];
  sessions: ISessionItem[];
  availability: { [sessionId: string]: IAvailability };
  registrations: IRegistrationItem[];
  attendees: IAttendeeItem[];
  participantTab: string;
  organizerTab: string;
  search: string;
  selectedEventId: number;
  selectedSessionId: number;
  selectedAttendeeIds: number[];
  attendeeSearch: string;
  attendeeResults: IUserInfo[];
  attendeeSearchLoading: boolean;
  attendeeSearchError: string;
  removingAttendeeId?: number;
  removingEligibleAttendeeId?: number;
  message: string;
  error: string;
  lastResult?: IRegistrationResult;
  draft: IEventDraft;
  capacityEdits: { [sessionId: string]: string };
  waitlistEdits: { [sessionId: string]: string };
  policy?: IAttendeePolicy;
  policyMode: 'open' | 'restricted';
  eligible: IEligibleAttendee[];
  assignments: ITrainingAssignment[];
  ownerAssignments: ITrainingAssignment[];
  assignmentEventId: number;
  assignmentRequired: boolean;
  assignmentFilter: string;
  trainingNotes: { [id: string]: string };
  trainingEvidence: { [id: string]: string };
  trainingDates: { [id: string]: string };
  registrationView: string;
  trainingView: string;
  reportFilter: IReportFilter;
  loadedOn: string;
  settingsVisible: boolean;
  settingsBusy: boolean;
  settingsVersion: number;
  pendingSchedule?: IEventScheduleReview;
}

function emptyDraft(userId?: number): IEventDraft {
  var now = new Date();
  var later = new Date(now.getTime() + 3600000);
  var month = new Date(now.getTime() + 30 * 86400000);
  return {
    title: '',
    description: '',
    location: '',
    locationType: 'To Be Determined',
    organizerId: userId || 0,
    status: 'draft',
    registrationMode: 'perOccurrence',
    recurrenceType: 'none',
    recurrenceInterval: 1,
    recurrenceDays: [],
    recurrenceUntil: toInputValue(month),
    registrationOpen: toInputValue(now),
    registrationClose: toInputValue(month),
    maxSeatsPerRegistration: 1,
    firstStart: toInputValue(now),
    firstEnd: toInputValue(later),
    capacity: 20,
    waitlistCapacity: 5,
    timing: 'scheduled', enrollment: 'open', trainingEnabled: false, completeBy: ''
  };
}

function toInputValue(date: Date): string {
  var adjusted = new Date(date.getTime() - date.getTimezoneOffset() * 60000);
  return adjusted.toISOString().slice(0, 16);
}

export default class EventRegistration extends React.Component<IEventRegistrationProps, IEventRegistrationState> {
  private service: EventRegistrationService;
  private attendeeSearchTimer: number;
  private attendeeSearchSequence: number = 0;
  private unmounted: boolean = false;
  private root: HTMLDivElement;

  constructor(props: IEventRegistrationProps) {
    super(props);
    this.service = new EventRegistrationService(props.webUrl, props.spHttpClient, props.listPrefix,
      props.enableDiagnostics !== false, props.organizerGroupId);
    this.state = {
      loading: true,
      initialized: false,
      organizer: false,
      users: [],
      events: [],
      sessions: [],
      availability: {},
      registrations: [],
      attendees: [],
      participantTab: getDisplayMode(props.displayMode) === 'owner' ? 'owner' : 'browse',
      organizerTab: getDisplayMode(props.displayMode) === 'organizer' ? 'events' : 'setup',
      search: '',
      selectedEventId: props.initialEventId || 0,
      selectedSessionId: props.initialSessionId || 0,
      selectedAttendeeIds: [],
      attendeeSearch: '',
      attendeeResults: [],
      attendeeSearchLoading: false,
      attendeeSearchError: '',
      message: '',
      error: '',
      draft: emptyDraft(),
      capacityEdits: {},
      waitlistEdits: {},
      registrationView: 'current', trainingView: 'current', loadedOn: '',
      settingsVisible: false, settingsBusy: false, settingsVersion: 0,
      reportFilter: { eventId: 0, from: '', to: '', trainingStatus: 'all', registrationStatus: 'all' }, ownerAssignments: [],
      policyMode: 'open', eligible: [], assignments: [], assignmentEventId: 0,
      assignmentRequired: true, assignmentFilter: 'all', trainingNotes: {}, trainingEvidence: {}, trainingDates: {}
    };
  }

  public componentDidMount(): void {
    this.initialize();
  }

  public componentWillUnmount(): void {
    this.unmounted = true;
    this.attendeeSearchSequence += 1;
    window.clearTimeout(this.attendeeSearchTimer);
  }

  private searchAttendees(value: string, directory: boolean = false): void {
    window.clearTimeout(this.attendeeSearchTimer);
    var sequence = ++this.attendeeSearchSequence;
    var query = value.trim();
    this.setState({ attendeeSearch: value, attendeeResults: [], attendeeSearchError: '', attendeeSearchLoading: query.length >= 2 });
    if (query.length < 2) { return; }
    this.attendeeSearchTimer = window.setTimeout((): void => {
      (directory ? this.service.searchPeople(query) : this.service.searchAttendees(query)).then((users: IUserInfo[]): void => {
        if (this.unmounted || sequence !== this.attendeeSearchSequence) { return; }
        this.setState({ attendeeResults: users, attendeeSearchLoading: false });
      }).catch((error: any): void => {
        if (this.unmounted || sequence !== this.attendeeSearchSequence) { return; }
        console.error('[EventRegistration] Attendee search failed.', error);
        this.setState({ attendeeSearchLoading: false, attendeeSearchError: this.errorMessage(error) });
      });
    }, 300);
  }

  private selectAttendee(user: IUserInfo, max: number): void {
    if (user.id > 0 && this.state.selectedAttendeeIds.indexOf(user.id) >= 0) {
      this.setState({ attendeeSearchLoading: false, attendeeSearch: '', attendeeResults: [] });
      return;
    }
    if (this.state.selectedAttendeeIds.length >= max) {
      this.setState({ error: 'This ' + (this.props.singularTerm || 'event') + ' permits at most ' + String(max) + ' named attendees.' });
      return;
    }
    if (!user.id) {
      var sequence = ++this.attendeeSearchSequence;
      window.clearTimeout(this.attendeeSearchTimer);
      this.setState({ attendeeSearchLoading: true, attendeeSearchError: '' });
      this.service.resolvePerson(user).then((resolved: IUserInfo): void => {
        if (this.unmounted || sequence !== this.attendeeSearchSequence) { return; }
        this.selectAttendee(resolved, max);
      }).catch((error: any): void => {
        if (this.unmounted || sequence !== this.attendeeSearchSequence) { return; }
        console.error('[EventRegistration] Attendee resolution failed.', error);
        this.setState({ attendeeSearchLoading: false, attendeeSearchError: this.errorMessage(error) });
      });
      return;
    }
    this.attendeeSearchSequence += 1;
    window.clearTimeout(this.attendeeSearchTimer);
    this.setState({
      users: this.state.users.filter((existing: IUserInfo): boolean => existing.id !== user.id).concat([user]),
      selectedAttendeeIds: this.state.selectedAttendeeIds.concat([user.id]),
      attendeeSearch: '', attendeeResults: [], attendeeSearchLoading: false, attendeeSearchError: '', error: ''
    });
  }

  public componentDidUpdate(previousProps: IEventRegistrationProps, previousState?: IEventRegistrationState): void {
    var modeChanged = getDisplayMode(previousProps.displayMode) !== getDisplayMode(this.props.displayMode);
    if (previousProps.webUrl !== this.props.webUrl || previousProps.listPrefix !== this.props.listPrefix
      || modeChanged || previousProps.initialEventId !== this.props.initialEventId
      || previousProps.initialSessionId !== this.props.initialSessionId
      || (previousState && (previousState.selectedEventId !== this.state.selectedEventId
        || previousState.selectedSessionId !== this.state.selectedSessionId))) {
      this.searchAttendees('');
    }
    if (modeChanged) {
      this.setState({
        selectedEventId: this.props.initialEventId || 0,
        selectedSessionId: this.props.initialSessionId || 0,
        selectedAttendeeIds: [],
        participantTab: getDisplayMode(this.props.displayMode) === 'owner' ? 'owner' : 'browse',
        organizerTab: getDisplayMode(this.props.displayMode) === 'organizer' ? 'events' : 'setup'
      });
    }
    if (previousProps.listPrefix !== this.props.listPrefix || previousProps.enableDiagnostics !== this.props.enableDiagnostics
      || previousProps.organizerGroupId !== this.props.organizerGroupId || previousProps.webUrl !== this.props.webUrl
      || modeChanged) {
      this.service = new EventRegistrationService(this.props.webUrl, this.props.spHttpClient, this.props.listPrefix,
        this.props.enableDiagnostics !== false, this.props.organizerGroupId);
      this.initialize();
    }
    if (previousProps.initialEventId !== this.props.initialEventId || previousProps.initialSessionId !== this.props.initialSessionId) {
      this.setState({
        selectedEventId: this.props.initialEventId || 0,
        selectedSessionId: this.props.initialSessionId || 0,
        selectedAttendeeIds: [],
        participantTab: 'browse'
      });
    }
  }

  public render(): React.ReactElement<IEventRegistrationProps> {
    var mode = getDisplayMode(this.props.displayMode);
    return (
      <div className={styles.eventRegistration} ref={(root): void => { this.root = root; }}>
        <div className={styles.header}>
          <div>
            <h2>{this.props.title}</h2>
            {this.props.description && <p className={styles.description}>{this.props.description}</p>}
          </div>
          <span>{this.state.user ? 'Signed in as ' + this.state.user.title : ''}</span>
          <div className={styles.headerActions}>
          {this.state.initialized && this.canManage() && this.commandButton('Global Settings', 'Settings',
            (): void => this.setState({ settingsVisible: true }), this.state.loading || this.state.settingsBusy)}
          {this.state.initialized && this.commandButton('Refresh', 'Refresh', (): void => {
            this.searchAttendees('');
            this.setState({ loading: true, error: '', message: '', trainingNotes: {}, trainingEvidence: {}, trainingDates: {} });
            this.reload().catch((error: any): void => this.setState({ loading: false, error: this.errorMessage(error) }));
          }, this.state.loading)}
          </div>
        </div>
        {this.renderMessages()}
        {this.state.loading && <div className={styles.message} role="status">Loading…</div>}
        {!this.state.initialized && !this.state.loading && !this.state.error && this.renderNotSetup()}
        {!this.state.initialized && !this.state.loading && !!this.state.error
          && this.commandButton('Retry Loading', 'Refresh', this.initialize.bind(this))}
        {this.state.initialized && this.renderMainNavigation()}
        {this.state.initialized && mode !== 'owner' && this.state.participantTab !== 'owner'
          && this.state.participantTab !== 'plans' && this.state.participantTab !== 'records' && <div>
          {mode !== 'organizer' && this.renderParticipant()}
          {this.canManage() && this.renderOrganizer()}
        </div>}
        {this.state.initialized && this.state.user
          && (this.state.participantTab === 'records' || this.state.participantTab === 'plans' && this.canManage())
          && this.renderPlanning(false, this.canManage(), this.state.participantTab === 'records')}
        {this.state.initialized && this.state.user && (mode === 'owner' || this.state.participantTab === 'owner') && <div>
          {this.renderPlanning(false, false, true, true)}
          {this.renderAssignments(false, true)}
        </div>}
        {this.state.initialized && this.state.user && this.canManage() && this.state.settingsVisible &&
          <RegistrationDialog title="Global Settings" themeSource={this.root}
            help="Shared calendar settings for plans and regular events using this site and List Name Prefix. Existing schedules are not rewritten."
            onClose={(): void => this.setState({ settingsVisible: false })}>
            {this.renderPlanning(true, true)}
          </RegistrationDialog>}
        {this.state.pendingSchedule && <RegistrationDialog title="Schedule Warnings" themeSource={this.root}
          help="The schedule conflicts with Global Settings. Review all affected dates before saving. No event or sessions have been saved by this attempt."
          onClose={(): void => this.setState({ pendingSchedule: undefined })}>
          <p>{this.state.pendingSchedule.draft.title + ' | Timezone: ' + this.state.pendingSchedule.draft.timezone}</p>
          <ul>{this.state.pendingSchedule.warnings.map((warning): React.ReactNode => <li key={warning}>{warning}</li>)}</ul>
          <div className={styles.actions}>
            {this.commandButton('Continue Anyway', 'Accept', (): void => { this.saveEvent(this.state.pendingSchedule); }, this.state.loading)}
            {this.commandButton('Back To Editing', 'Edit', (): void => this.setState({ pendingSchedule: undefined }), this.state.loading, true)}
          </div>
        </RegistrationDialog>}
        {!this.state.loading && mode === 'organizer' && !this.state.organizer && (
          <div className={styles.message} role="alert">You do not have permission to manage events.
            Contact a site administrator or a member of the configured organizer group.</div>
        )}
      </div>
    );
  }

  private canManage(): boolean {
    var mode = getDisplayMode(this.props.displayMode);
    return this.state.organizer && (mode === 'combined' || mode === 'organizer');
  }

  private renderMainNavigation(): React.ReactNode {
    var mode = getDisplayMode(this.props.displayMode);
    if (mode === 'owner') {
      return <div className={styles.tabs} role="tablist" aria-label="Main Views">
        {this.tabButton('owner', 'My Owned Events', false)}
      </div>;
    }
    return <div className={styles.tabs} role="tablist" aria-label="Main Views">
      {mode === 'organizer' && this.tabButton('browse', 'Organizer', false)}
      {mode !== 'organizer' && this.tabButton('browse', mode === 'registration' ? 'Event details' : 'Browse events', false)}
      {mode !== 'organizer' && this.tabButton('mine', 'My Registrations', false)}
      {mode !== 'organizer' && this.tabButton('assignments', 'My Assignments', false)}
      {this.canManage() && this.tabButton('plans', 'Plans', false)}
      {this.state.user && (mode === 'combined' || mode === 'organizer') && this.tabButton('owner', 'My Owned Events', false)}
      {this.state.user && this.tabButton('records', 'My Assigned ' + (this.props.pluralTerm || 'Events') + ' / Transcripts', false)}
    </div>;
  }

  private renderPlanning(settingsOnly: boolean, organizer: boolean, recordsOnly?: boolean, ownerOnly?: boolean): React.ReactNode {
    return <PlanningPanel key={this.props.webUrl + ':' + this.props.listPrefix + ':' + this.props.ownerGroupId + ':' + this.props.organizerGroupId + ':' + organizer + ':' + recordsOnly + ':' + ownerOnly}
      webUrl={this.props.webUrl} client={this.props.spHttpClient} prefix={this.props.listPrefix}
      diagnostics={this.props.enableDiagnostics} organizerGroupId={this.props.organizerGroupId}
      ownerGroupId={this.props.ownerGroupId || 0} organizer={organizer} user={this.state.user}
      settingsOnly={settingsOnly} recordsOnly={recordsOnly} ownerOnly={ownerOnly} settingsVersion={this.state.settingsVersion}
      onCancel={settingsOnly ? (): void => this.setState({ settingsVisible: false }) : undefined}
      onSettingsSaved={(): void => { if (!this.unmounted) { this.setState({ settingsVersion: this.state.settingsVersion + 1 }); } }}
      onBusyChange={settingsOnly ? (busy): void => { if (!this.unmounted) { this.setState({ settingsBusy: busy }); } } : undefined}
      people={this.state.users} selectedPeople={this.state.users.filter((person): boolean => this.state.selectedAttendeeIds.indexOf(person.id) >= 0)}
      peoplePicker={this.renderAttendeePicker(10000, true)}
      personPicker={(label, id, change): React.ReactNode => this.personPicker(label, id, change)}
      singular={this.props.singularTerm || 'Event'} plural={this.props.pluralTerm || 'Events'}
      childSingular={this.props.childSingularTerm} childPlural={this.props.childPluralTerm}
      command={(label, icon, action, disabled, iconOnly): React.ReactNode =>
        this.commandButton(label, icon, action, disabled, false, false, iconOnly)} />;
  }

  private renderMessages(): React.ReactNode {
    return (
      <div>
        {this.state.error && <div className={styles.message + ' ' + styles.error} role="alert">{this.state.error}</div>}
        {this.state.message && <div className={styles.message + ' ' + styles.success} role="status">{this.state.message}</div>}
      </div>
    );
  }

  private renderNotSetup(): React.ReactNode {
    return (
      <div className={styles.panel}>
        <h3>Setup required</h3>
        <p>The configured Event Registration lists or required fields are missing. A Site Collection Administrator
          {this.props.organizerGroupId > 0 ? ' or configured organizer' : ''} must run setup.</p>
        {this.state.organizer && (getDisplayMode(this.props.displayMode) === 'combined'
          || getDisplayMode(this.props.displayMode) === 'organizer')
          && this.commandButton('Provision lists and fields', 'Settings', this.runSetup.bind(this))}
      </div>
    );
  }

  private renderParticipant(): React.ReactNode {
    return (
      <section aria-label="Participant registration">
        {this.state.participantTab === 'assignments' ? this.renderAssignments(false)
          : this.state.participantTab !== 'browse' ? this.renderMyRegistrations()
          : getDisplayMode(this.props.displayMode) === 'combined' ? this.renderBrowse()
          : getDisplayMode(this.props.displayMode) === 'registration' || this.state.selectedEventId > 0
            ? this.renderEventDetails() : this.renderCatalog()}
      </section>
    );
  }

  private registrationIsOpen(event: IEventItem): boolean {
    var now = new Date().getTime();
    return event.ERStatus === 'open'
      && (!event.ERRegistrationOpen || new Date(event.ERRegistrationOpen).getTime() <= now)
      && (!event.ERRegistrationClose || new Date(event.ERRegistrationClose).getTime() >= now);
  }

  private renderCatalog(): React.ReactNode {
    var search = this.state.search.toLowerCase().trim();
    var events = this.state.events.filter((event: IEventItem): boolean => {
      return event.ERStatus === 'open' && (event.ERTiming === 'anytime' || this.sessionsForEvent(event.Id).length > 0)
        && (event.Title + ' ' + (event.ERDescription || '') + ' ' + (event.ERLocation || '')
          + ' ' + (event.ERLocationType || 'To Be Determined')).toLowerCase().indexOf(search) >= 0;
    }).sort((left: IEventItem, right: IEventItem): number => {
      var leftSession = this.sessionsForEvent(left.Id)[0];
      var rightSession = this.sessionsForEvent(right.Id)[0];
      return new Date(left.ERTiming === 'anytime' ? left.ERCompleteBy : leftSession.ERStart).getTime()
        - new Date(right.ERTiming === 'anytime' ? right.ERCompleteBy : rightSession.ERStart).getTime();
    });
    return (
      <div>
        {this.textField('Search events', this.state.search, (value: string): void => this.setState({ search: value }))}
        <p role="status">{String(events.length) + ' upcoming ' + (this.props.pluralTerm || 'events')}</p>
        <div className={styles.grid}>
          {events.map((event: IEventItem): React.ReactNode => {
            var sessions = this.sessionsForEvent(event.Id);
            var next = sessions[0];
            var availability = next ? this.state.availability[String(next.Id)] : undefined;
            return (
              <article className={styles.card} key={event.Id}>
                <h3>{event.Title}</h3>
                <p>{event.ERDescription || ''}</p>
                {this.renderLocation(event)}
                {event.ERTiming === 'anytime' ? <div>Anytime · Complete By: {this.formatTrainingDate(event.ERCompleteBy)}</div>
                  : <div>Next session: {new Date(next.ERStart).toLocaleString()}</div>}
                <div className={styles.meta}>{String(sessions.length)} upcoming session(s)</div>
                {event.ERTiming !== 'anytime' && <div className={styles.meta}>{availability
                  ? 'Next session: ' + String(availability.available) + ' seats; '
                    + String(Math.max(0, availability.waitlistCapacity - availability.waitlisted)) + ' waitlist seats available'
                  : 'Availability loading'}</div>}
                <div className={styles.meta}>{this.registrationIsOpen(event) ? 'Registration open' : 'Registration not currently open'}</div>
                {this.commandButton('View / Register', 'Calendar', (): void => this.openEvent(event.Id))}
              </article>
            );
          })}
        </div>
        {events.length === 0 && <div className={styles.panel}>{'No upcoming ' + (this.props.pluralTerm || 'events') + ' match your search.'}</div>}
      </div>
    );
  }

  private openEvent(eventId: number): void {
    if (this.props.registrationPageUrl) {
      try {
        window.location.href = getRegistrationPageUrl(this.props.registrationPageUrl, window.location.href, eventId);
      } catch (error) {
        this.setState({ error: this.errorMessage(error) });
      }
      return;
    }
    this.setState({ selectedEventId: eventId, selectedSessionId: 0, selectedAttendeeIds: [], error: '' });
  }

  private renderEventDetails(): React.ReactNode {
    var noun = this.props.singularTerm || 'event';
    var event = this.state.events.filter((item: IEventItem): boolean => {
      return item.Id === this.state.selectedEventId && (item.ERStatus === 'open' || item.ERStatus === 'cancelled' || item.ERPlanParentId > 0);
    })[0];
    var sessions = event && event.ERStatus !== 'cancelled' ? this.sessionsForEvent(event.Id) : [];
    var canRegister = event && this.registrationIsOpen(event) && sessions.length > 0;
    var selectedSession = sessions.some((session: ISessionItem): boolean => session.Id === this.state.selectedSessionId);
    return (
      <div className={styles.panel}>
        {getDisplayMode(this.props.displayMode) === 'catalog' && this.commandButton('Back to events', 'Back', (): void => {
          this.setState({ selectedEventId: 0, selectedSessionId: 0, selectedAttendeeIds: [] });
        }, false, true)}
        {!event ? <p role="status">{this.state.selectedEventId > 0
          ? 'This ' + noun + ' is unavailable or has not been published.'
          : 'Select ' + (/^[aeiou]/i.test(noun) ? 'an ' : 'a ') + noun
            + ' from the catalog or configure a default ' + noun + ' ID for this page.'}</p> : (
          <article>
            <h3>{event.Title}</h3>
            {event.ERPlanParentId > 0 && <p>{'This ' + (this.props.childSingularTerm || 'Subject') + ' belongs to an overall cohort. Register through the overall occurrence; child participation is managed by its assigned owner.'}</p>}
            {event.ERStatus === 'cancelled' && <p role="status"><strong>Cancelled:</strong> {'This ' + noun + ' has been cancelled. Registration is not available.'}</p>}
            {this.state.selectedSessionId > 0 && this.state.sessions.some((session): boolean =>
              session.Id === this.state.selectedSessionId && session.ERStatus === 'cancelled')
              && <p role="status"><strong>Cancelled:</strong> The selected session has been cancelled. Other open sessions are shown below.</p>}
            <p className={styles.description}>{event.ERDescription || ''}</p>
            {this.renderLocation(event)}
            {event.ERTiming !== 'anytime' && <div className={styles.meta}>Registration: {event.ERRegistrationMode === 'series' ? 'entire series' : 'per occurrence'}
              {' · Maximum named attendees: ' + String(event.ERMaxSeatsPerRegistration || 1)}</div>}
            {event.ERRegistrationOpen && <div>Registration opens: {new Date(event.ERRegistrationOpen).toLocaleString()}</div>}
            {event.ERRegistrationClose && <div>Registration closes: {new Date(event.ERRegistrationClose).toLocaleString()}</div>}
            {event.ERStatus !== 'cancelled' && !event.ERPlanParentId && event.ERTrainingEnabled && this.renderTrainingEnrollment(event)}
            {!canRegister && event.ERTiming !== 'anytime' && <p role="status">{sessions.length === 0
              ? 'There are no upcoming sessions available for this ' + noun + '.'
              : 'Registration is not currently open for this ' + noun + '.'}</p>}
            {event.ERTiming !== 'anytime' && sessions.map((session: ISessionItem): React.ReactNode => this.renderSessionChoice(event, session, !canRegister))}
            {canRegister && event.ERRegistrationMode === 'series' && this.commandButton('Select series', 'Calendar', (): void => {
              this.setState({ selectedSessionId: sessions[0].Id, selectedAttendeeIds: [] });
            })}
            {canRegister && selectedSession && this.renderRegistrationForm(event)}
          </article>
        )}
      </div>
    );
  }

  private renderBrowse(): React.ReactNode {
    var openEvents = this.state.events.filter((event: IEventItem): boolean => this.registrationIsOpen(event));
    if (openEvents.length === 0) {
      return <div className={styles.panel}>{'There are no open ' + this.eventCaption('Events') + '.'}</div>;
    }
    return (
      <div>
        {openEvents.map((event: IEventItem): React.ReactNode => {
          var sessions = this.sessionsForEvent(event.Id);
          return (
            <article className={styles.card} key={event.Id}>
              <h3>{event.Title}</h3>
              <p>{event.ERDescription || ''}</p>
              {this.renderLocation(event)}
              <div className={styles.meta}>{
                event.ERTiming === 'anytime' ? 'Anytime' : 'Registration: ' + (event.ERRegistrationMode === 'series' ? 'entire series' : 'per occurrence')
              }</div>
              {event.ERTrainingEnabled && this.renderTrainingEnrollment(event)}
              {event.ERTiming !== 'anytime' && sessions.map((session: ISessionItem): React.ReactNode => this.renderSessionChoice(event, session))}
              {event.ERTiming !== 'anytime' && event.ERRegistrationMode === 'series' && sessions.length > 0 && (
                <div className={styles.actions}>
                  {this.commandButton('Select series', 'Calendar', (): void => {
                    this.setState({ selectedEventId: event.Id, selectedSessionId: sessions[0].Id, selectedAttendeeIds: [] });
                  })}
                </div>
              )}
              {event.ERTiming !== 'anytime' && this.state.selectedEventId === event.Id && this.renderRegistrationForm(event)}
            </article>
          );
        })}
      </div>
    );
  }

  private renderLocation(event: IEventItem): React.ReactNode {
    return (
      <div>
        <div><strong>Location Type:</strong> {event.ERLocationType || 'To Be Determined'}</div>
        <div><strong>Location Details:</strong> {event.ERLocation || 'Location not specified'}</div>
      </div>
    );
  }

  private renderSessionChoice(event: IEventItem, session: ISessionItem, registrationDisabled?: boolean): React.ReactNode {
    var availability = this.state.availability[String(session.Id)];
    return (
      <div className={styles.card} key={session.Id}>
        <strong>{new Date(session.ERStart).toLocaleString()}</strong>
        <span> – {new Date(session.EREnd).toLocaleString()}</span>
        <div className={styles.meta}>
          {availability
            ? String(availability.available) + ' confirmed seats available; '
              + String(Math.max(0, availability.waitlistCapacity - availability.waitlisted)) + ' waitlist seats available'
            : 'Availability loading'}
        </div>
        {event.ERRegistrationMode !== 'series' && !registrationDisabled
          && this.commandButton('Register for this session', 'AddFriend', (): void => {
          this.setState({ selectedEventId: event.Id, selectedSessionId: session.Id, selectedAttendeeIds: [] });
        })}
      </div>
    );
  }

  private renderRegistrationForm(event: IEventItem): React.ReactNode {
    var max = Number(event.ERMaxSeatsPerRegistration || 1);
    var sessions = this.sessionsForEvent(event.Id).filter((session: ISessionItem): boolean =>
      event.ERRegistrationMode === 'series' || session.Id === this.state.selectedSessionId);
    var ready = sessions.length > 0 && sessions.every((session: ISessionItem): boolean =>
      !!this.state.availability[String(session.Id)]);
    var available = ready ? Math.min.apply(Math, sessions.map((session: ISessionItem): number =>
      this.state.availability[String(session.Id)].available)) : 0;
    var waitlist = ready ? Math.min.apply(Math, sessions.map((session: ISessionItem): number => {
      var value = this.state.availability[String(session.Id)];
      return Math.max(0, value.waitlistCapacity - value.waitlisted);
    })) : 0;
    var count = this.state.selectedAttendeeIds.length;
    var waitlistOnly = count > available || available === 0;
    var existing = this.visibleRegistrations().filter((registration: IRegistrationItem): boolean =>
      Number(registration.EREventId) === Number(event.Id) && registration.ERStatus !== 'cancelled'
      && (event.ERRegistrationMode === 'series' || registration.ERScope === 'series'
        || Number(registration.ERSessionId) === this.state.selectedSessionId));
    var existingAttendees = this.state.attendees.filter((attendee: IAttendeeItem): boolean =>
      attendee.ERStatus !== 'cancelled' && existing.some((registration: IRegistrationItem): boolean =>
        registration.Id === Number(attendee.ERRegistrationId))
      && sessions.some((session: ISessionItem): boolean => session.Id === Number(attendee.ERSessionId)));
    var alreadyAssigned = (user: IUserInfo): boolean => existingAttendees.some((attendee: IAttendeeItem): boolean =>
      user.id > 0 && Number(attendee.ERAttendeeId) === user.id
      || !!user.email && attendee.ERAttendeeKey.toLowerCase() === user.email.toLowerCase()
      || !!user.loginName && attendee.ERAttendeeKey.toLowerCase() === user.loginName.toLowerCase());
    return (
      <div className={styles.panel}>
        <h4>Existing Attendees</h4>
        <p>{this.canManageRegistrations() ? 'Showing existing registrations for this selection.'
          : 'Showing attendees in registrations you created. Other attendees are visible only to authorized organizers.'}</p>
        {existing.length === 0 && <p>No existing registrations for this selection.</p>}
        {existing.map((registration: IRegistrationItem): React.ReactNode => <div key={registration.Id}>
          <div className={styles.meta}>Confirmation: {registration.ERConfirmationNumber}</div>
          {this.renderRegistrationAttendees(registration, event.ERRegistrationMode === 'series' ? undefined : this.state.selectedSessionId)}
        </div>)}
        <h4>New Named Attendees ({String(count)} Of {String(max)} Per Registration)</h4>
        <p role="status">{ready ? 'Confirmed Seats Available: ' + String(available)
          + ' · Waitlist Places Available: ' + String(waitlist) : 'Loading availability. Refresh if it does not appear.'}</p>
        {ready && available === 0 && <p>{waitlist > 0
          ? 'This session is full. You can add attendees to the waitlist; this does not reserve a confirmed seat.'
          : 'This session and its waitlist are full. A place must open before another attendee can be added.'}</p>}
        {this.renderAttendeePicker(max, !ready || available + waitlist === 0, alreadyAssigned)}
        <div className={styles.actions}>
          {this.commandButton(waitlistOnly ? 'Add To Waitlist' : event.ERRegistrationMode === 'series' ? 'Register for series' : 'Register',
            'Accept', (): void => this.submitRegistration(event, waitlistOnly),
            count === 0 || !ready || this.state.attendeeSearchLoading || count > (waitlistOnly ? waitlist : available))}
          {this.commandButton('Close', 'Cancel', (): void => this.setState({
            selectedEventId: getDisplayMode(this.props.displayMode) === 'combined' ? 0 : this.state.selectedEventId,
            selectedSessionId: 0,
            selectedAttendeeIds: []
          }), false, true)}
        </div>
      </div>
    );
  }

  private renderMyRegistrations(): React.ReactNode {
    var mine = this.state.registrations.filter((registration: IRegistrationItem): boolean => {
      return !!this.state.user && (Number(registration.ERRegistrantId) === Number(this.state.user.id)
        || this.state.attendees.some((row): boolean => row.ERRegistrationId === registration.Id && row.ERAttendeeId === this.state.user.id));
    });
    var past = (registration: IRegistrationItem): boolean =>
      registrationHistory(registration, this.state.attendees, this.state.sessions, this.state.user.id);
    var rows = mine.filter((registration): boolean => this.state.registrationView === 'history' ? past(registration) : !past(registration));
    return (
      <div className={styles.panel}>
        <h3>My Registrations</h3>
        <p>Current: {mine.filter((row): boolean => !past(row)).length} · History: {mine.filter(past).length}.
          Includes bookings made for you by another person. A past session does not confirm completion.</p>
        {this.selectField('Registration View', this.state.registrationView, [
          { value: 'current', text: 'Current' }, { value: 'history', text: 'History' }
        ], (value: string): void => this.setState({ registrationView: value }))}
        {rows.length === 0 && <p>No Registrations Found</p>}
        {rows.map((registration: IRegistrationItem): React.ReactNode => (
          <div className={styles.card} key={registration.Id}>
            <strong>{this.getRegistrationEventTitle(registration)}</strong>
            <div className={styles.meta}>Confirmation: {registration.ERConfirmationNumber}</div>
            <div className={styles.meta}>{registration.ERScope} · {registration.ERStatus} · {
              new Date(registration.ERCreatedAt).toLocaleString()
            }</div>
            <div className={styles.meta}>{this.state.sessions.filter((session): boolean =>
              session.Id === registration.ERSessionId || this.state.attendees.some((attendee): boolean =>
                attendee.ERRegistrationId === registration.Id && attendee.ERSessionId === session.Id))
              .map((session): string => session.Title + ': ' + new Date(session.ERStart).toLocaleString()
                + ' - ' + new Date(session.EREnd).toLocaleString() + ' (' + session.ERStatus + ')').join('; ') || 'Session Dates Unavailable'}</div>
            {this.renderRegistrationAttendees(registration, undefined, past(registration))}
            {!past(registration) && registration.ERStatus !== 'cancelled'
              && registration.ERRegistrantId === this.state.user.id && this.commandButton('Cancel Registration', 'Cancel',
              (): void => this.cancelRegistration(registration), false, false, true)}
            {registration.ERRegistrantId !== this.state.user.id && <p>Booked for you. Contact the booking owner or an organizer to change this registration.</p>}
          </div>
        ))}
      </div>
    );
  }

  private getRegistrationEventTitle(registration: IRegistrationItem): string {
    return this.getEventTitle(registration.EREventId, registration.EREvent && registration.EREvent.Title);
  }

  private getEventTitle(eventId: number, expandedTitle?: string): string {
    var event = this.state.events.filter((item: IEventItem): boolean =>
      Number(item.Id) === Number(eventId))[0];
    return expandedTitle || event && event.Title
      || this.eventCaption('Event') + ' unavailable (deleted or inaccessible)';
  }

  private canManageRegistrations(): boolean {
    var mode = getDisplayMode(this.props.displayMode);
    return this.state.organizer && (mode === 'combined' || mode === 'organizer');
  }

  private visibleRegistrations(): IRegistrationItem[] {
    return this.state.registrations.filter((registration: IRegistrationItem): boolean =>
      this.canManageRegistrations() || !!this.state.user && Number(registration.ERRegistrantId) === this.state.user.id);
  }

  private renderRegistrationAttendees(registration: IRegistrationItem, sessionId?: number, readOnly: boolean = false): React.ReactNode {
    var groups: { [key: string]: IAttendeeItem[] } = {};
    this.state.attendees.filter((row: IAttendeeItem): boolean =>
      Number(row.ERRegistrationId) === registration.Id && (!sessionId || Number(row.ERSessionId) === sessionId))
      .forEach((row: IAttendeeItem): void => {
        var key = String(row.ERAttendeeId) + ':' + row.ERStatus;
        (groups[key] || (groups[key] = [])).push(row);
      });
    var allowed = this.canManageRegistrations()
      || !!this.state.user && Number(registration.ERRegistrantId) === this.state.user.id;
    if (!allowed) {
      return <ul>{this.state.attendees.filter((row): boolean => row.ERRegistrationId === registration.Id
        && !!this.state.user && row.ERAttendeeId === this.state.user.id).map((row): React.ReactNode =>
          <li key={row.Id}>{'Your Attendance: ' + row.ERStatus}</li>)}</ul>;
    }
    return <ul>{Object.keys(groups).length === 0 && <li>No attendee details loaded. Refresh before making changes.</li>}
      {Object.keys(groups).map((key: string): React.ReactNode => {
        var attendee = groups[key][0];
        var name = attendee.ERAttendee ? attendee.ERAttendee.title : 'Person Unavailable';
        var scope = registration.ERScope === 'series' ? 'the entire series' : 'this session';
        var session = this.state.sessions.filter((row: ISessionItem): boolean => row.Id === Number(attendee.ERSessionId))[0];
        return <li key={key}>{name + ' · ' + attendee.ERStatus}
          {registration.ERScope === 'series' ? ' · Entire Series'
            : ' · ' + (session ? new Date(session.ERStart).toLocaleString() : 'Session Details Unavailable')}
          {!readOnly && allowed && attendee.ERStatus !== 'cancelled' && registration.ERStatus !== 'pending'
            && registration.ERStatus !== 'cancelled' && <span>
            {this.state.removingAttendeeId !== attendee.Id
              ? this.commandButton('Remove ' + name, 'Cancel', (): void => this.setState({ removingAttendeeId: attendee.Id }), false, true)
              : <span> Remove {name} from {scope}? Other attendees will keep their places.
                {this.commandButton('Confirm Removal', 'Delete', (): void => this.removeAttendee(registration, attendee), false, false, true)}
                {this.commandButton('Keep Attendee', 'Cancel', (): void => this.setState({ removingAttendeeId: undefined }), false, true)}
              </span>}
          </span>}
        </li>;
      })}</ul>;
  }

  private renderOrganizer(): React.ReactNode {
    return (
      <section aria-label="Organizer administration">
        <h2>Organizer</h2>
        <div className={styles.tabs} role="tablist" aria-label="Organizer views">
          {this.tabButton('events', 'Events', true)}
          {this.tabButton('sessions', 'Sessions', true)}
          {this.tabButton('registrations', 'Registrations / Attendees', true)}
          {this.tabButton('waitlist', 'Waitlist', true)}
          {this.tabButton('training', 'Assignments', true)}
          {this.tabButton('eligible', 'Eligible Attendees', true)}
          {this.tabButton('dashboard', 'Dashboard', true)}
          {this.tabButton('export', 'CSV Export', true)}
          {this.tabButton('setup', 'Settings / list setup', true)}
        </div>
        {this.state.organizerTab === 'setup' && this.renderSetup()}
        {this.state.organizerTab === 'events' && this.renderEventsAdmin()}
        {this.state.organizerTab === 'sessions' && this.renderSessionsAdmin()}
        {this.state.organizerTab === 'registrations' && this.renderRegistrationsAdmin(false)}
        {this.state.organizerTab === 'waitlist' && this.renderRegistrationsAdmin(true)}
        {this.state.organizerTab === 'export' && this.renderExport()}
        {this.state.organizerTab === 'training' && this.renderAssignments(true)}
        {this.state.organizerTab === 'eligible' && this.renderEligibleAttendees()}
        {this.state.organizerTab === 'dashboard' && this.renderDashboard()}
      </section>
    );
  }

  private renderSetup(): React.ReactNode {
    return (
      <div className={styles.panel}>
        <h3>Schema setup and validation</h3>
        <p>Creates only missing lists and fields. Existing field types are validated; incompatible schemas are reported
          and never replaced.</p>
        {this.commandButton('Validate / provision', 'Settings', this.runSetup.bind(this))}
        <h3>Shared Attendee Policy</h3>
        <p>Applies to every Event Registration page using this site and list prefix. Restricted selection uses only active
          eligible attendees. Deactivation preserves existing bookings, assignments and completion access.</p>
        {this.selectField('Attendee Selection', this.state.policyMode, [
          { value: 'open', text: 'Open Attendees' }, { value: 'restricted', text: 'Restricted Attendees' }
        ], (value: string): void => this.setState({ policyMode: value === 'restricted' ? 'restricted' : 'open' }))}
        {this.commandButton('Save Attendee Policy', 'Save', (): void => this.runTrainingAction(
          (): Promise<void> => this.service.saveAttendeePolicy(this.state.policy, this.state.policyMode)),
          this.state.loading || !this.state.policy)}
      </div>
    );
  }

  private renderEventsAdmin(): React.ReactNode {
    var draft = this.state.draft;
    return (
      <div className={styles.panel}>
        <h3>{this.eventCaption(draft.id ? 'Edit event' : 'Create event')}</h3>
        <div className={styles.grid}>
          {this.textField('Title', draft.title, (value: string): void => this.updateDraft('title', value))}
          {this.selectField('Location Type', draft.locationType || 'To Be Determined',
            eventLocationTypes.map(function(value: string): { value: string; text: string } {
              return { value: value, text: value };
            }), (value: string): void => this.updateDraft('locationType', value))}
          {this.textField('Location Details', draft.location, (value: string): void => this.updateDraft('location', value))}
          {this.personPicker('Organizer', draft.organizerId, (value): void => this.updateDraft('organizerId', value))}
          {this.selectField('Status', draft.status, [
            { value: 'draft', text: 'Draft' }, { value: 'open', text: 'Open' },
            { value: 'closed', text: 'Closed' }, { value: 'cancelled', text: 'Cancelled' }
          ], (value: string): void => this.updateDraft('status', value))}
          {this.selectField('Event Timing', draft.timing || 'scheduled', [
            { value: 'scheduled', text: 'Scheduled' }, { value: 'anytime', text: 'Anytime' }
          ], (value: string): void => {
            this.setState({ draft: { ...this.state.draft, timing: value === 'anytime' ? 'anytime' : 'scheduled',
              trainingEnabled: value === 'anytime' || this.state.draft.trainingEnabled } });
          })}
          <label className={styles.userOption}><input type="checkbox" checked={draft.trainingEnabled === true || draft.timing === 'anytime'}
            disabled={draft.timing === 'anytime'} onChange={(change: React.FormEvent<HTMLInputElement>): void =>
              this.setState({ draft: { ...this.state.draft, trainingEnabled: change.currentTarget.checked,
                enrollment: change.currentTarget.checked ? this.state.draft.enrollment : 'open' } })} /> Enable Completion Tracking</label>
          <p>Scheduled events use sessions. Anytime events use a Complete By deadline without reserving seats.
            Completion tracking records progress separately from registration.</p>
          {(draft.trainingEnabled || draft.timing === 'anytime') && this.selectField('Enrollment', draft.enrollment || 'open', [
            { value: 'open', text: 'Open Enrollment' }, { value: 'assigned', text: 'Assigned Only' }
          ], (value: string): void => this.updateDraft('enrollment', value))}
          {(draft.trainingEnabled || draft.timing === 'anytime') && this.dateField('Complete By', draft.completeBy,
            (value: string): void => this.updateDraft('completeBy', value))}
          {draft.timing !== 'anytime' && <div className={styles.sessionSettings} role="group" aria-label="Session Settings">
          <h4>Session Settings</h4>
          {this.selectField('Registration mode', draft.registrationMode, [
            { value: 'perOccurrence', text: 'Per occurrence' }, { value: 'series', text: 'Entire series' }
          ], (value: string): void => this.updateDraft('registrationMode', value))}
          {this.selectField('Recurrence', draft.recurrenceType, [
            { value: 'none', text: 'None' }, { value: 'daily', text: 'Daily' }, { value: 'weekly', text: 'Weekly' }
          ], (value: string): void => this.updateDraft('recurrenceType', value))}
          {this.numberField('Recurrence interval', draft.recurrenceInterval,
            (value: number): void => this.updateDraft('recurrenceInterval', value), 1)}
          {draft.recurrenceType === 'weekly' && <fieldset>
            <legend>Weekly Days</legend>
            {['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
              .map((day: string, index: number): React.ReactNode => <label className={styles.userOption} key={day}>
                <input type="checkbox" checked={draft.recurrenceDays.indexOf(String(index)) >= 0}
                  onChange={(change: React.FormEvent<HTMLInputElement>): void => {
                    var days = draft.recurrenceDays.filter((value: string): boolean => value !== String(index));
                    if (change.currentTarget.checked) { days.push(String(index)); }
                    this.updateDraft('recurrenceDays', days.sort());
                  }} /> {day}
              </label>)}
          </fieldset>}
          {this.dateField('Recurrence until', draft.recurrenceUntil,
            (value: string): void => this.updateDraft('recurrenceUntil', value))}
          {this.dateField('First session starts', draft.firstStart,
            (value: string): void => this.updateDraft('firstStart', value))}
          {this.dateField('First session ends', draft.firstEnd,
            (value: string): void => this.updateDraft('firstEnd', value))}
          <p>Times use the saved timezone, or Global Settings / browser timezone for a new schedule.
            {draft.timezone ? ' Saved Timezone: ' + draft.timezone : ''}</p>
          {this.numberField('Session capacity', draft.capacity,
            (value: number): void => this.updateDraft('capacity', value), 0)}
          {this.numberField('Waitlist capacity', draft.waitlistCapacity,
            (value: number): void => this.updateDraft('waitlistCapacity', value), 0)}
          {this.numberField('Maximum seats per registration', draft.maxSeatsPerRegistration,
            (value: number): void => this.updateDraft('maxSeatsPerRegistration', value), 1)}
          </div>}
          {this.dateField('Registration opens', draft.registrationOpen,
            (value: string): void => this.updateDraft('registrationOpen', value))}
          {this.dateField('Registration closes', draft.registrationClose,
            (value: string): void => this.updateDraft('registrationClose', value))}
        </div>
        <div className={styles.field}>
          <label>Description</label>
          <textarea aria-label={this.eventCaption('Event Description')} value={draft.description}
            onChange={(event: React.FormEvent<HTMLTextAreaElement>): void =>
              this.updateDraft('description', (event.target as HTMLTextAreaElement).value)} />
        </div>
        <div className={styles.actions}>
          {this.commandButton(draft.timing === 'anytime' ? 'Save Anytime Event' : 'Save event and generate sessions',
            'Save', (): void => { this.saveEvent(); }, this.state.loading)}
          {draft.id && this.commandButton('Clear form', 'Clear', (): void => this.setState({
            draft: emptyDraft(this.state.user ? this.state.user.id : 0)
          }), false, true)}
        </div>
        <h3>{this.eventCaption('Existing Events')}</h3>
        {this.state.events.map((event: IEventItem): React.ReactNode => (
          <div className={styles.card + ' ' + styles.existingEvent} key={event.Id}>
            <div><strong>{event.Title}</strong> <span className={styles.meta}>{event.ERStatus} · {
              event.ERTiming === 'anytime' ? 'Anytime' : event.ERRegistrationMode === 'series' ? 'Entire Series' : 'Per Occurrence'}</span></div>
            {this.commandButton('Edit', 'Edit', (): void => this.editEvent(event))}
          </div>
        ))}
      </div>
    );
  }

  private renderSessionsAdmin(): React.ReactNode {
    return (
      <div className={styles.panel}>
        <h3>Sessions and capacity</h3>
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead><tr><th>Session</th><th>Start</th><th>Capacity</th><th>Waitlist</th><th>Action</th></tr></thead>
            <tbody>
              {this.state.sessions.map((session: ISessionItem): React.ReactNode => (
                <tr key={session.Id}>
                  <td>{this.getEventTitle(session.EREventId)}</td>
                  <td>{new Date(session.ERStart).toLocaleString()}</td>
                  <td><input aria-label={'Capacity for ' + this.getEventTitle(session.EREventId)} type="number" min="0"
                    value={this.state.capacityEdits[String(session.Id)] !== undefined
                      ? this.state.capacityEdits[String(session.Id)] : String(session.ERCapacity)}
                    onChange={(event: React.FormEvent<HTMLInputElement>): void =>
                      this.setEdit('capacityEdits', session.Id, (event.target as HTMLInputElement).value)} /></td>
                  <td><input aria-label={'Waitlist capacity for ' + this.getEventTitle(session.EREventId)} type="number" min="0"
                    value={this.state.waitlistEdits[String(session.Id)] !== undefined
                      ? this.state.waitlistEdits[String(session.Id)] : String(session.ERWaitlistCapacity)}
                    onChange={(event: React.FormEvent<HTMLInputElement>): void =>
                      this.setEdit('waitlistEdits', session.Id, (event.target as HTMLInputElement).value)} /></td>
                  <td>{this.commandButton('Save capacity', 'Save', (): void => this.saveCapacity(session), false, true)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  private renderRegistrationsAdmin(waitlistOnly: boolean): React.ReactNode {
    var registrations = this.state.registrations.filter(function(registration: IRegistrationItem): boolean {
      return !waitlistOnly || registration.ERStatus === 'waitlisted';
    });
    return (
      <div className={styles.panel}>
        <h3>{waitlistOnly ? 'Waitlist (FIFO by Created Timestamp)' : 'Registrations and Named Attendees'}</h3>
        {registrations.length === 0 && <p>{waitlistOnly ? 'No Waitlisted Registrations Found' : 'No Registrations Found'}</p>}
        {registrations.map((registration: IRegistrationItem): React.ReactNode => (
          <div className={styles.card} key={registration.Id}>
            <strong>{this.getRegistrationEventTitle(registration)}</strong>
            <div className={styles.meta}>Confirmation: {registration.ERConfirmationNumber}</div>
            <div className={styles.meta}>{registration.ERStatus} · {registration.ERScope} · seats {registration.ERSeatCount}
              {' · ' + new Date(registration.ERCreatedAt).toLocaleString()}</div>
            {this.renderRegistrationAttendees(registration)}
            {registration.ERStatus !== 'cancelled' && this.commandButton('Cancel', 'Cancel',
              (): void => this.cancelRegistration(registration), false, false, true)}
          </div>
        ))}
      </div>
    );
  }

  private renderExport(): React.ReactNode {
    return (
      <div className={styles.panel}>
        <h3>CSV Export</h3>
        <p>Exports registration and named-attendee data currently loaded in this organizer view.</p>
        {this.commandButton('Download CSV', 'ExcelDocument', this.downloadCsv.bind(this))}
      </div>
    );
  }

  private renderAttendeePicker(max: number, disabled: boolean = false, alreadyAssigned?: (user: IUserInfo) => boolean,
    roster: boolean = false): React.ReactNode {
    var count = this.state.selectedAttendeeIds.length;
    return <div className={styles.attendeePicker}>
      <div className={styles.field}><label>Find a Person
        <input type="search" value={this.state.attendeeSearch}
          placeholder={!roster && this.state.policy && this.state.policy.mode === 'restricted'
            ? 'Search Eligible Attendees by Name or Email' : 'Search Your Organization by Name or Email'} maxLength={200}
          disabled={this.state.loading || disabled || !roster && count >= max}
          onChange={(change: React.FormEvent<HTMLInputElement>): void => this.searchAttendees(change.currentTarget.value, roster)} />
      </label>
        <p>{!roster && this.state.policy && this.state.policy.mode === 'restricted'
          ? 'Search active eligible attendees by name or email. ' : 'Search your organization by name or email using SharePoint People Picker. People need not have visited this site. Results depend on your configured identity providers. '}
          Enter at least two characters. {roster ? 'Select a result to add it to the roster.' : 'Select a result to add a person. Maximum: ' + String(max) + '.'}</p>
      </div>
      <div role="status" aria-live="polite">
        {this.state.attendeeSearchLoading && 'Searching...'}
        {!this.state.attendeeSearchLoading && !this.state.attendeeSearchError && this.state.attendeeSearch.trim().length >= 2
          && this.state.attendeeResults.length === 0 && (!roster && this.state.policy && this.state.policy.mode === 'restricted'
            ? 'No matching active eligible attendees found. Ask an organizer to check the roster.'
            : 'No matching people found. Try a full email or UPN. Search uses the configured SharePoint People Picker identity providers.')}
      </div>
      {this.state.attendeeSearchError && <div role="alert">{this.state.attendeeSearchError}</div>}
      <div className={styles.actions + ' ' + styles.peopleResults} role="group" aria-label="People Search Results">
        {this.state.attendeeResults.filter((user: IUserInfo): boolean =>
          roster || this.state.selectedAttendeeIds.indexOf(user.id) < 0).map((user: IUserInfo): React.ReactNode =>
          <span key={user.loginName || String(user.id)}>{this.commandButton(user.title + (user.email ? ' (' + user.email + ')' : '')
            + (alreadyAssigned && alreadyAssigned(user) ? ' — Already Registered' : ''), 'AddFriend',
            (): void => {
              if (roster) { this.runTrainingAction((): Promise<void> => this.service.addEligibleAttendee(user)); }
              else { this.selectAttendee(user, max); }
            }, this.state.loading || disabled || this.state.attendeeSearchLoading || !roster && count >= max
              || !!alreadyAssigned && alreadyAssigned(user), true)}</span>)}
      </div>
      {!roster && <div className={styles.actions + ' ' + styles.peopleResults} role="group" aria-label="Selected Attendees">
        {this.state.users.filter((user: IUserInfo): boolean =>
          this.state.selectedAttendeeIds.indexOf(user.id) >= 0).map((user: IUserInfo): React.ReactNode =>
          <span className={styles.selectedAttendee} key={user.id}>{user.title + (user.email ? ' (' + user.email + ')' : '')}
            {this.commandButton('Remove ' + user.title, 'Cancel', (): void => this.toggleAttendee(user.id, max), this.state.loading, true)}
          </span>)}
      </div>}
    </div>;
  }

  private personPicker(label: string, id: number, change: (value: number) => void): React.ReactNode {
    var person = this.state.users.filter((user): boolean => user.id === id)[0];
    if (!person) { person = this.state.events.map((event): IUserInfo => event.EROrganizer).filter((user): boolean => !!user && user.id === id)[0]; }
    return <PersonPicker label={label} value={id} person={person} service={this.service} disabled={this.state.loading}
      onChange={(selected): void => {
        this.setState({ users: this.state.users.filter((user): boolean => user.id !== selected.id).concat([selected]) });
        change(selected.id);
      }}
      command={(caption, icon, action, disabled): React.ReactNode => this.commandButton(caption, icon, action, disabled)} />;
  }

  private renderEligibleAttendees(): React.ReactNode {
    return <div className={styles.panel}>
      <h3>Eligible Attendees</h3>
      <p>This shared roster limits new attendee selection only when Restricted Attendees is enabled in Settings.
        Adding someone does not create an assignment. Deactivate an attendee before removing their roster entry.
        Neither action deletes their SharePoint account or completion history, cancels bookings, or blocks completion.</p>
      {this.renderAttendeePicker(1, false, undefined, true)}
      {this.state.eligible.length === 0 && <p>No eligible attendees have been added.</p>}
      {this.state.eligible.map((person): React.ReactNode => <div className={styles.card} key={person.Id}>
        <div className={styles.rosterEntry}>
          <div className={styles.rosterIdentity}>
            <strong>{person.ERPerson ? person.ERPerson.Title : 'Person ' + person.ERPersonId}</strong>
            <span>{person.ERActive ? 'Active' : 'Inactive'}</span>
          </div>
          <div className={styles.rosterActions}>
            {this.commandButton(person.ERActive ? 'Deactivate Attendee' : 'Activate Attendee', 'Contact',
              (): void => this.runTrainingAction((): Promise<void> =>
                this.service.setEligibleAttendee(person.Id, !person.ERActive, person.etag)),
              this.state.loading || !person.etag, true)}
            {this.commandButton('Remove Attendee', 'Delete', (): void =>
              this.setState({ removingEligibleAttendeeId: person.Id }),
              this.state.loading || !person.etag || person.ERActive !== false, true)}
          </div>
        </div>
        {this.state.removingEligibleAttendeeId === person.Id && person.ERActive === false
          && <div role="group" aria-label="Confirm Roster Removal">
            <p>Remove {person.ERPerson ? person.ERPerson.Title : 'Person ' + person.ERPersonId} from the eligible roster?
              Their SharePoint account, bookings, and completion history will remain unchanged.</p>
            <div className={styles.actions + ' ' + styles.peopleResults}>
              {this.commandButton('Confirm Removal', 'Delete', (): void => { this.removeEligibleAttendee(person); },
                this.state.loading || !person.etag, false, true)}
              {this.commandButton('Keep Attendee', 'Cancel', (): void =>
                this.setState({ removingEligibleAttendeeId: undefined }), this.state.loading, true)}
            </div>
          </div>}
      </div>)}
    </div>;
  }

  private removeEligibleAttendee(person: IEligibleAttendee): Promise<void> {
    this.setState({ loading: true, error: '', message: '' });
    return this.service.removeEligibleAttendee(person.Id, person.etag).then((): Promise<void> => {
      this.setState({ removingEligibleAttendeeId: undefined,
        message: 'Roster entry removed. The SharePoint account, bookings, and completion history are unchanged.' });
      return this.reload();
    }).catch((error: any): void => {
      console.error('[EventRegistration] Roster removal failed; refresh to inspect the current roster.', error);
      this.setState({ loading: false, message: '', removingEligibleAttendeeId: undefined,
        error: this.errorMessage(error) + ' Refresh to inspect the roster before retrying.' });
    });
  }

  private renderTrainingEnrollment(event: IEventItem): React.ReactNode {
    var assignment = this.state.assignments.filter((row): boolean =>
      row.EREventId === event.Id && !!this.state.user && row.ERPersonId === this.state.user.id)[0];
    return <div className={styles.panel}>
      <strong>{event.ERTiming === 'anytime' ? 'Anytime' : 'Scheduled Event'}</strong>
      {event.ERCompleteBy && <div>Complete By: {this.formatTrainingDate(event.ERCompleteBy)}</div>}
      <p>{event.ERTiming === 'anytime' ? 'Complete this event at any time and report completion under My Assignments. No seat booking is needed.'
        : 'Assignment enrollment and session booking are separate. Enrollment does not reserve a seat; booking does not create an assignment or confirm completion.'}</p>
      {assignment ? <p>Assignment: {assignment.ERRequired ? 'Required' : 'Optional'} - {this.trainingStatus(assignment.ERProgress)}.
        Review it under My Assignments.</p> : event.EREnrollment === 'assigned'
        ? <p>Assigned Only. An organizer must assign this event before you can enroll or book a session.</p>
        : this.commandButton('Enroll In Event', 'AddFriend', (): void => this.runTrainingAction(
          (): Promise<void> => this.service.assignTraining(event.Id, [this.state.user], false, true)),
          this.state.loading || !this.state.user || !this.registrationIsOpen(event))}
    </div>;
  }

  private formatTrainingDate(value?: string): string {
    return value ? new Date(value).toLocaleString() : 'Not Set';
  }

  private trainingStatus(status: TrainingStatus): string {
    var labels = { notStarted: 'Not Started', inProgress: 'In Progress', submitted: 'Submitted For Review',
      completed: 'Completed', withdrawn: 'Withdrawn', waived: 'Waived' };
    return labels[status] || String(status);
  }

  private trainingOverdue(row: ITrainingAssignment): boolean {
    return assignmentOverdue(row);
  }

  private completionText(rows: ITrainingAssignment[]): string {
    var summary = completionSummary(rows);
    return summary.completed + ' / ' + summary.applicable + ' ('
      + (summary.percent === undefined ? 'N/A' : summary.percent + '%') + ')';
  }

  private renderTrainingSummary(rows: ITrainingAssignment[]): React.ReactNode {
    var summary = completionSummary(rows);
    return <div>
      <h4>Completion Progress</h4>
      <dl className={styles.grid}>
        <div className={styles.card}><dt>Overall Completed</dt><dd>{this.completionText(rows)}</dd></div>
        <div className={styles.card}><dt>Required Completed</dt><dd>{this.completionText(rows.filter((row): boolean => row.ERRequired))}</dd></div>
        <div className={styles.card}><dt>Optional Completed</dt><dd>{this.completionText(rows.filter((row): boolean => !row.ERRequired))}</dd></div>
        <div className={styles.card}><dt>Current / History</dt><dd>{rows.filter((row): boolean => !assignmentFinal(row)).length}
          {' / ' + rows.filter(assignmentFinal).length}</dd></div>
        <div className={styles.card}><dt>Overdue / Awaiting Review</dt><dd>{rows.filter((row): boolean => this.trainingOverdue(row)).length}
          {' / ' + rows.filter((row): boolean => row.ERProgress === 'submitted').length}</dd></div>
      </dl>
      <p>Only organizer-confirmed Completed assignments count as complete. Waived: {summary.waived}; Withdrawn: {summary.withdrawn}
        {' (excluded from completion percentages). No applicable assignments: N/A. These percentages measure assignments, not lesson content.'}</p>
    </div>;
  }

  private dashboardMetrics(data: IReportData): Array<{ label: string; value: string }> {
    var people: number[] = [];
    data.attendees.forEach((row): void => { if (people.indexOf(row.ERAttendeeId) < 0) { people.push(row.ERAttendeeId); } });
    var capacity = data.sessions.reduce((sum, row): number => sum + row.ERCapacity, 0);
    var claimed = data.sessions.reduce((sum, row): number => sum + this.state.availability[String(row.Id)].claimed, 0);
    var metrics = [
      { label: 'Assignments', value: String(data.assignments.length) },
      { label: 'Required / Optional Assignments', value: data.assignments.filter((row): boolean => row.ERRequired).length
        + ' / ' + data.assignments.filter((row): boolean => !row.ERRequired).length },
      { label: 'Overall Completed', value: this.completionText(data.assignments) },
      { label: 'Required Completed', value: this.completionText(data.assignments.filter((row): boolean => row.ERRequired)) },
      { label: 'Optional Completed', value: this.completionText(data.assignments.filter((row): boolean => !row.ERRequired)) },
      { label: 'Overdue', value: String(data.assignments.filter((row): boolean => this.trainingOverdue(row)).length) },
      { label: 'Bookings', value: String(data.registrations.length) },
      { label: 'Distinct Named Attendees', value: String(people.length) },
      { label: 'Confirmed Seat Occurrences', value: String(data.attendees.filter((row): boolean => row.ERStatus === 'confirmed').length) },
      { label: 'Waitlisted Seat Occurrences', value: String(data.attendees.filter((row): boolean => row.ERStatus === 'waitlisted').length) },
      { label: 'Cancelled Bookings', value: String(data.registrations.filter((row): boolean => row.ERStatus === 'cancelled').length) },
      { label: 'Cancelled Seat Occurrences', value: String(data.attendees.filter((row): boolean => row.ERStatus === 'cancelled').length) },
      { label: 'Sessions / Capacity', value: data.sessions.length + ' / ' + capacity },
      { label: 'Session Occupancy (All Bookings)', value: claimed + ' / ' + capacity + ' ('
        + (capacity ? Math.round(claimed / capacity * 1000) / 10 + '%' : 'N/A') + ')' }
    ];
    (['notStarted', 'inProgress', 'submitted', 'completed', 'waived', 'withdrawn'] as TrainingStatus[]).forEach((status): void =>
      { metrics.push({ label: status === 'submitted' ? 'Awaiting Review' : this.trainingStatus(status),
        value: String(data.assignments.filter((row): boolean => row.ERProgress === status).length) }); });
    return metrics;
  }

  private dashboardRows(data: IReportData): string[][] {
    var rows = [['Record Type', 'ID', this.props.singularTerm || 'Event', 'Person Or Confirmation', 'Status Or Metric', 'Date', 'Requirement Or Value', 'Session ID']];
    this.dashboardMetrics(data).forEach((metric): void => { rows.push(['Summary', '', '', '', metric.label, '', metric.value, '']); });
    data.assignments.forEach((row): void => { rows.push(['Assignment', String(row.Id), row.EREvent ? row.EREvent.Title : this.getEventTitle(row.EREventId),
      row.ERPerson ? row.ERPerson.Title : String(row.ERPersonId), this.trainingStatus(row.ERProgress),
      row.EREvent && row.EREvent.ERCompleteBy || '', row.ERRequired ? 'Required' : 'Optional', '']); });
    data.registrations.forEach((row): void => { rows.push(['Registration', String(row.Id), this.getRegistrationEventTitle(row),
      row.ERConfirmationNumber, row.ERStatus, row.ERCreatedAt, String(row.ERSeatCount), row.ERSessionId ? String(row.ERSessionId) : '']); });
    data.attendees.forEach((row): void => { rows.push(['Attendance', String(row.Id), this.getEventTitle(row.EREventId),
      row.ERAttendee ? row.ERAttendee.title : String(row.ERAttendeeId), row.ERStatus, '', '', String(row.ERSessionId)]); });
    data.sessions.forEach((row): void => { rows.push(['Session', String(row.Id), this.getEventTitle(row.EREventId),
      row.Title, row.ERStatus, row.ERStart, String(row.ERCapacity), String(row.Id)]); });
    return rows;
  }

  private renderDashboard(): React.ReactNode {
    if (!this.canManageRegistrations()) { return <p role="alert">Organizer access is required.</p>; }
    var filter = this.state.reportFilter;
    var change = (patch: Partial<IReportFilter>): void => this.setState({ reportFilter: { ...filter, ...patch } });
    var error = reportDateError(filter);
    var data = error ? undefined : filterReport(this.state.assignments, this.state.registrations,
      this.state.attendees, this.state.sessions, filter);
    var rows = data ? this.dashboardRows(data) : [];
    return <div className={styles.panel}>
      <h3>Organizer Dashboard</h3>
      <p>Data As Of: {this.state.loadedOn ? new Date(this.state.loadedOn).toLocaleString() : 'Not Loaded'}.
        {this.state.error && ' The last operation failed. These are previously loaded figures; refresh before relying on them.'}</p>
      <div className={styles.grid}>
        {this.selectField('Event', String(filter.eventId), [{ value: '0', text: this.eventCaption('All Events') }].concat(
          this.state.events.map((row): { value: string; text: string } => ({ value: String(row.Id), text: row.Title }))),
          (value): void => change({ eventId: Number(value) }))}
        <div className={styles.field}><label>From Date<input type="date" value={filter.from}
          onChange={(event: React.FormEvent<HTMLInputElement>): void => change({ from: event.currentTarget.value })} /></label></div>
        <div className={styles.field}><label>To Date<input type="date" value={filter.to}
          onChange={(event: React.FormEvent<HTMLInputElement>): void => change({ to: event.currentTarget.value })} /></label></div>
        {this.selectField('Completion Status', filter.trainingStatus, [{ value: 'all', text: 'All Completion Statuses' },
          { value: 'overdue', text: 'Overdue' }].concat((['notStarted', 'inProgress', 'submitted', 'completed', 'waived', 'withdrawn'] as TrainingStatus[])
          .map((status): { value: string; text: string } => ({ value: status, text: this.trainingStatus(status) }))),
          (value): void => change({ trainingStatus: value }))}
        {this.selectField('Registration Status', filter.registrationStatus, ['all', 'pending', 'confirmed', 'waitlisted', 'cancelled']
          .map((status): { value: string; text: string } => ({ value: status, text: status === 'all' ? 'All Registration Statuses'
            : status.charAt(0).toUpperCase() + status.slice(1) })),
          (value): void => change({ registrationStatus: value }))}
      </div>
      <p>Dates are inclusive in your local time: assignments use Complete By, bookings use creation date, and sessions use start date.
        Undated records are excluded when a date range is set. Completion and registration status filters apply to their own record types.
        Seat occurrences match both filtered bookings and sessions; a series counts once as a booking but once per person per session as seats.
        Distinct named attendees include cancelled records in this selection. Session occupancy uses claimed slots across all bookings
        for the selected sessions, regardless of booking date/status filters. Neither reservations nor elapsed sessions prove completion.</p>
      <p>Completion rates use only organizer-confirmed Completed assignments. Waived and Withdrawn are excluded and shown separately;
        Submitted For Review is not Completed. No applicable assignments or capacity: N/A.</p>
      {error ? <p role="alert">{error}</p> : <div>
        <dl className={styles.grid}>{this.dashboardMetrics(data).map((metric): React.ReactNode =>
          <div className={styles.card} key={metric.label}><dt>{metric.label}</dt><dd>{metric.value}</dd></div>)}</dl>
        {this.commandButton('Download Dashboard CSV', 'ExcelDocument',
          (): void => this.downloadRows('event-dashboard', rows.concat([
            ['Filter', '', '', '', 'Event ID / From / To', '', filter.eventId + ' / ' + filter.from + ' / ' + filter.to, ''],
            ['Filter', '', '', '', 'Completion / Registration Status', '', filter.trainingStatus + ' / ' + filter.registrationStatus, ''],
            ['Filter', '', '', '', 'Data As Of', '', this.state.loadedOn, '']
          ])), this.state.loading)}
        <details><summary>Report Details</summary><div className={styles.tableWrap}>
          <table className={styles.table}><caption>Records Matching the Dashboard Filters</caption>
            <thead><tr>{rows[0].map((cell): React.ReactNode => <th key={cell} scope="col">{cell}</th>)}</tr></thead>
            <tbody>{rows.slice(1).filter((row): boolean => row[0] !== 'Summary').map((row, index): React.ReactNode =>
              <tr key={index}>{row.map((cell, column): React.ReactNode => <td key={column}>{cell}</td>)}</tr>)}</tbody>
          </table>
        </div></details>
      </div>}
    </div>;
  }

  private filteredAssignments(organizer: boolean, owner: boolean = false): ITrainingAssignment[] {
    return (owner ? this.state.ownerAssignments : this.state.assignments).filter((row): boolean => {
      if (owner && (!this.state.user || !row.EREvent || row.EREvent.EROrganizerId !== this.state.user.id || row.EREvent.ERTiming !== 'anytime')) { return false; }
      if (!organizer && !owner && (!this.state.user || row.ERPersonId !== this.state.user.id)) { return false; }
      if (!organizer && !owner && (this.state.trainingView === 'history' ? !assignmentFinal(row) : assignmentFinal(row))) { return false; }
      var filter = this.state.assignmentFilter;
      return filter === 'all' || filter === 'required' && row.ERRequired || filter === 'optional' && !row.ERRequired
        || filter === 'overdue' && this.trainingOverdue(row) || filter === row.ERProgress;
    });
  }

  private renderAssignments(organizer: boolean, owner: boolean = false): React.ReactNode {
    var rows = this.filteredAssignments(organizer, owner);
    return <div className={styles.panel}>
      <h3>{owner ? 'Anytime Completion Review' : organizer ? 'Assignments And Completion Review' : 'My Assignments'}</h3>
      {owner && <p>Review submitted completion for Anytime events you own. Assignment requirements, waivers and withdrawals remain organizer-managed.</p>}
      {!organizer && !owner && this.renderTrainingSummary(this.state.assignments.filter((row): boolean =>
        !!this.state.user && row.ERPersonId === this.state.user.id))}
      {!organizer && !owner && this.selectField('Assignment View', this.state.trainingView, [
        { value: 'current', text: 'Current' }, { value: 'history', text: 'History' }
      ], (value: string): void => this.setState({ trainingView: value }))}
      {organizer && <div>
        <p>Assignments do not reserve session seats. Choose attendees, set the initial requirement, then manage individual
          requirements below. Existing records are preserved; use a new event for another assignment cycle.</p>
        {!this.state.events.some((event): boolean => !!event.ERTrainingEnabled && ['draft', 'open'].indexOf(event.ERStatus) >= 0)
          && <p role="status">No Events With Completion Tracking Available. Under Events, edit or create an event, select
            Enable Completion Tracking, and save with Draft or Open status.</p>}
        {this.selectField('Event With Completion Tracking', String(this.state.assignmentEventId), [{ value: '0', text: 'Select An Event' }].concat(
          this.state.events.filter((event): boolean => !!event.ERTrainingEnabled && ['draft', 'open'].indexOf(event.ERStatus) >= 0)
            .map((event): { value: string; text: string } => ({ value: String(event.Id), text: event.Title }))),
          (value: string): void => this.setState({ assignmentEventId: Number(value) }))}
        <label><input type="checkbox" checked={this.state.assignmentRequired} disabled={this.state.loading}
          onChange={(change: React.FormEvent<HTMLInputElement>): void => this.setState({ assignmentRequired: change.currentTarget.checked })} />
          Required Assignments (Otherwise Optional)</label>
        {this.renderAttendeePicker(100)}
        {this.commandButton('Create Assignments', 'AddFriend', (): void => this.runTrainingAction((): Promise<void> =>
          this.service.assignTraining(this.state.assignmentEventId,
            this.state.users.filter((user): boolean => this.state.selectedAttendeeIds.indexOf(user.id) >= 0), this.state.assignmentRequired)),
          this.state.loading || !this.state.assignmentEventId || !this.state.selectedAttendeeIds.length)}
      </div>}
      {this.selectField('Assignment Filter', this.state.assignmentFilter, [
        { value: 'all', text: 'All Assignments' }, { value: 'required', text: 'Required' }, { value: 'optional', text: 'Optional' },
        { value: 'overdue', text: 'Overdue' }, { value: 'notStarted', text: 'Not Started' }, { value: 'inProgress', text: 'In Progress' },
        { value: 'submitted', text: 'Submitted For Review' }, { value: 'completed', text: 'Completed' },
        { value: 'waived', text: 'Waived' }, { value: 'withdrawn', text: 'Withdrawn' }
      ], (value: string): void => this.setState({ assignmentFilter: value }))}
      {organizer && this.commandButton('Download Assignment CSV', 'ExcelDocument', (): void => this.downloadTrainingCsv(rows), this.state.loading)}
      <p role="status">{rows.length} assignment(s) in this view.</p>
      {rows.map((row): React.ReactNode => {
        var terminal = ['completed', 'withdrawn', 'waived'].indexOf(row.ERProgress) >= 0;
        var own = !!this.state.user && row.ERPersonId === this.state.user.id;
        var notes = this.state.trainingNotes[String(row.Id)] !== undefined ? this.state.trainingNotes[String(row.Id)] : row.ERNotes || '';
        var evidence = this.state.trainingEvidence[String(row.Id)] !== undefined ? this.state.trainingEvidence[String(row.Id)] : row.EREvidenceUrl || '';
        return <article className={styles.card} key={row.Id}>
          <h4>{row.EREvent ? row.EREvent.Title : 'Unavailable ' + this.eventCaption('Event') + ' ' + row.EREventId}</h4>
          <div>{row.ERPerson ? row.ERPerson.Title : 'Person ' + row.ERPersonId} - {row.ERRequired ? 'Required' : 'Optional'}</div>
          <div>{this.trainingStatus(row.ERProgress)}{this.trainingOverdue(row) ? ' - Overdue' : ''}</div>
          <div>Complete By: {this.formatTrainingDate(row.EREvent && row.EREvent.ERCompleteBy)}</div>
          <div>Completed On: {this.formatTrainingDate(row.ERCompletedOn)}</div>
          <div>Confirmed On: {this.formatTrainingDate(row.ERConfirmedOn)}
            {row.ERConfirmedById ? ' - Confirmed By User ID: ' + row.ERConfirmedById : ''}</div>
          {row.EREvidenceUrl && /^https?:\/\/[^ \r\n]+$/i.test(row.EREvidenceUrl) && <a href={row.EREvidenceUrl} target="_blank" rel="noopener noreferrer">View Evidence</a>}
          {row.ERNotes && <p>{row.ERNotes}</p>}
          {!terminal && (own || organizer || owner) && <div>
            {this.textField('Notes / Reason (' + row.Id + ')', notes, (value: string): void => this.setEdit('trainingNotes', row.Id, value))}
            {this.textField('Evidence Link (' + row.Id + ')', evidence, (value: string): void => this.setEdit('trainingEvidence', row.Id, value))}
            {own && !owner && ['notStarted', 'inProgress'].indexOf(row.ERProgress) >= 0 && <div>
              {this.dateField('Actual Completion Date (' + row.Id + ')', this.state.trainingDates[String(row.Id)] || '',
                (value: string): void => this.setEdit('trainingDates', row.Id, value))}
              <p>Leave the completion date blank to use the current time. An organizer or authorized event owner must confirm submitted completion.</p>
              {row.ERProgress === 'notStarted' && this.commandButton('Start', 'Play',
                (): void => this.changeAssignment(row, 'inProgress'), this.state.loading)}
              {this.commandButton('Submit For Review', 'Send', (): void => this.changeAssignment(row, 'submitted'), this.state.loading)}
            </div>}
            {(organizer || owner) && <div className={styles.actions}>
              {organizer && this.commandButton(row.ERRequired ? 'Make Optional' : 'Make Required', 'Edit',
                (): void => this.changeAssignment(row, row.ERProgress, !row.ERRequired), this.state.loading)}
              {row.ERProgress === 'submitted' && this.commandButton('Confirm Completion', 'Accept',
                (): void => this.changeAssignment(row, 'completed', undefined, owner), this.state.loading)}
              {row.ERProgress === 'submitted' && this.commandButton('Return To In Progress', 'Back',
                (): void => this.changeAssignment(row, 'inProgress', undefined, owner), this.state.loading)}
              {organizer && this.commandButton('Waive Assignment', 'Accept', (): void => this.changeAssignment(row, 'waived'), this.state.loading)}
              {organizer && this.commandButton('Withdraw Assignment', 'Cancel', (): void => this.changeAssignment(row, 'withdrawn'), this.state.loading)}
            </div>}
            {!organizer && !owner && !row.ERRequired && this.commandButton('Withdraw Optional Assignment', 'Cancel',
              (): void => this.changeAssignment(row, 'withdrawn'), this.state.loading)}
            {!organizer && !owner && row.ERRequired && <p>Only an organizer can change or withdraw a Required assignment.</p>}
          </div>}
          <details><summary>Assignment History</summary><pre className={styles.history}>{row.ERHistory || 'No recorded transitions.'}</pre></details>
        </article>;
      })}
    </div>;
  }

  private changeAssignment(row: ITrainingAssignment, progress: TrainingStatus, required?: boolean, owner: boolean = false): void {
    this.runTrainingAction((): Promise<void> => this.service.updateAssignment(row.Id, row.etag, progress, {
      required,
      notes: this.state.trainingNotes[String(row.Id)] !== undefined ? this.state.trainingNotes[String(row.Id)] : row.ERNotes || '',
      evidence: this.state.trainingEvidence[String(row.Id)] !== undefined ? this.state.trainingEvidence[String(row.Id)] : row.EREvidenceUrl || '',
      completedOn: this.state.trainingDates[String(row.Id)]
    }, owner ? this.props.ownerGroupId || 0 : undefined));
  }

  private runTrainingAction(action: () => Promise<void>): void {
    this.setState({ loading: true, error: '', message: '' });
    action().then((): Promise<void> => {
      this.searchAttendees('');
      this.setState({ selectedAttendeeIds: [], trainingNotes: {}, trainingEvidence: {}, trainingDates: {},
        message: 'Changes saved. Assignment enrollment does not reserve seats.' });
      return this.reload();
    }).catch((error: any): void => {
      this.setState({ loading: false, message: '', error: this.errorMessage(error)
        + ' Refresh to inspect saved records before retrying; part of a multi-person action may already have succeeded.' });
    });
  }

  private downloadTrainingCsv(rows: ITrainingAssignment[]): void {
    var data = [['Assignment ID', this.props.singularTerm || 'Event', 'Person', 'Email', 'Requirement', 'Status', 'Overdue', 'Complete By',
      'Completed On', 'Confirmed On', 'Confirmed By User ID', 'Notes', 'Evidence Link', 'History']].concat(rows.map((row): string[] => [
        String(row.Id), row.EREvent ? row.EREvent.Title : String(row.EREventId), row.ERPerson ? row.ERPerson.Title : String(row.ERPersonId),
        row.ERPerson && row.ERPerson.EMail || '', row.ERRequired ? 'Required' : 'Optional', this.trainingStatus(row.ERProgress),
        this.trainingOverdue(row) ? 'Yes' : 'No', row.EREvent && row.EREvent.ERCompleteBy || '', row.ERCompletedOn || '',
        row.ERConfirmedOn || '', row.ERConfirmedById ? String(row.ERConfirmedById) : '', row.ERNotes || '', row.EREvidenceUrl || '', row.ERHistory || ''
      ]));
    this.downloadRows('assignments', data);
  }

  private downloadRows(name: string, data: string[][]): void {
    var csv = data.map(function(cells: string[]): string {
      return cells.map(function(value: string): string {
        var safe = /^[=+\-@\t\r\n]/.test(value) ? "'" + value : value;
        return '"' + safe.replace(/"/g, '""') + '"';
      }).join(',');
    }).join('\r\n');
    var url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    var anchor = document.createElement('a');
    anchor.href = url; anchor.download = name + '-' + new Date().toISOString().slice(0, 10) + '.csv';
    document.body.appendChild(anchor); anchor.click(); document.body.removeChild(anchor); URL.revokeObjectURL(url);
  }

  private initialize(): void {
    this.setState({ loading: true, initialized: false, error: '', message: '' });
    Promise.all([this.service.getCurrentUser(), this.service.isOrganizer(this.props.organizerGroupId)])
      .then((parts: any[]): Promise<void> => {
        var user = parts[0];
        this.setState({
          user: user,
          organizer: parts[1],
          draft: emptyDraft(user.id)
        });
        return this.service.hasRequiredSchema().then((configured: boolean): Promise<void> | void => {
          if (!configured) {
            this.setState({ loading: false });
            return;
          }
          if (this.props.onListsInitialized) { this.props.onListsInitialized(); }
          return this.reload(parts[1]);
        });
      }).catch((error: any): void => {
        this.setState({
          loading: false,
          initialized: false,
          error: this.errorMessage(error)
        });
      });
  }

  private reload(organizerOverride?: boolean): Promise<void> {
    var mode = getDisplayMode(this.props.displayMode);
    if (mode === 'owner') {
      return this.service.getAssignments(false, this.props.ownerGroupId || 0).then((assignments): void =>
        this.setState({ ownerAssignments: assignments, loading: false, initialized: true, loadedOn: new Date().toISOString() }));
    }
    var organizer = (organizerOverride === undefined ? this.state.organizer : organizerOverride)
      && (mode === 'combined' || mode === 'organizer');
    return Promise.all([
      this.service.getEvents(organizer),
      this.service.getSessions(undefined, organizer, this.props.initialSessionId),
      Promise.resolve(this.state.users.filter((user): boolean => this.state.selectedAttendeeIds.indexOf(user.id) >= 0)
        .concat(this.state.user ? [this.state.user] : [])),
      this.service.getRegistrationOverview(organizer),
      this.service.getAttendeePolicy(),
      this.service.getAssignments(organizer),
      organizer ? this.service.getEligibleAttendees(true) : Promise.resolve([]),
      this.state.participantTab === 'owner' ? this.service.getAssignments(false, this.props.ownerGroupId || 0) : Promise.resolve([])
    ]).then((parts: any[]): Promise<void> => {
      var sessions: ISessionItem[] = parts[1].slice();
      parts[3].sessions.forEach((session: ISessionItem): void => {
        if (!sessions.some((row): boolean => row.Id === session.Id)) { sessions.push(session); }
      });
      return this.service.getAvailability(parts[1]).then((availability: IAvailability[]): void => {
        var map: { [sessionId: string]: IAvailability } = {};
        availability.forEach(function(item: IAvailability): void { map[String(item.sessionId)] = item; });
        this.setState({
          loading: false,
          initialized: true,
          events: parts[0],
          sessions: sessions,
          users: parts[2],
          registrations: parts[3].registrations,
          attendees: parts[3].attendees,
          loadedOn: new Date().toISOString(),
          availability: map,
          policy: parts[4], policyMode: parts[4].mode, assignments: parts[5], eligible: parts[6], ownerAssignments: parts[7]
        });
      });
    });
  }

  private runSetup(): void {
    this.setState({ loading: true, error: '', message: '' });
    this.service.provision(this.props.organizerGroupId).then((result: any): Promise<void> => {
      if (this.props.onListsInitialized) { this.props.onListsInitialized(); }
      return this.reload().then((): void => {
        this.setState({
          message: 'Setup complete. Created ' + String(result.createdLists.length) + ' lists and '
            + String(result.createdFields.length) + ' fields; validated ' + String(result.validatedLists.length)
            + ' lists. Sessions calendar view is ready.'
        });
      });
    }).catch((error: any): void => {
      this.setState({ loading: false, message: '', error: this.errorMessage(error) });
    });
  }

  private submitRegistration(event: IEventItem, waitlistOnly: boolean = false): void {
    var session = this.state.sessions.filter((item: ISessionItem): boolean => item.Id === this.state.selectedSessionId)[0];
    var selectedUsers = this.state.users.filter((user: IUserInfo): boolean => this.state.selectedAttendeeIds.indexOf(user.id) >= 0);
    if (!this.state.user) {
      this.setState({ error: 'Current user information is unavailable.' });
      return;
    }
    this.setState({ loading: true, error: '', message: '' });
    this.service.register({
      event: event,
      session: session,
      sessions: this.sessionsForEvent(event.Id),
      registrant: this.state.user,
      attendees: selectedUsers,
      scope: event.ERRegistrationMode,
      waitlistOnly
    }).then((result: IRegistrationResult): Promise<void> => {
      this.props.onRegistrationSelected({
        id: result.registration.Id,
        status: result.status,
        confirmation: result.registration.ERConfirmationNumber
      });
      this.setState({
        lastResult: result,
        selectedEventId: getDisplayMode(this.props.displayMode) === 'combined' ? 0 : this.state.selectedEventId,
        selectedSessionId: 0,
        selectedAttendeeIds: [],
        message: 'Registration ' + result.registration.ERConfirmationNumber + ' is ' + result.status + '.'
      });
      return this.publishCompletedOperation('add', 'registrations', result.registration.Id, 'register', result.registration)
        .then((automation: IOperationResult): Promise<void> => {
          if (automation.errors.length === 0) {
            this.redirectIfRequested(result);
          }
          return this.reload().then((): void => this.showAutomationErrors(automation));
        });
    }).catch((error: any): void => {
      this.setState({ loading: false, error: this.errorMessage(error) });
    });
  }

  private removeAttendee(registration: IRegistrationItem, attendee: IAttendeeItem): void {
    if (!this.state.user) { this.setState({ error: 'Current user information is unavailable.' }); return; }
    this.setState({ loading: true, error: '', message: '' });
    this.service.removeAttendee(registration, attendee, this.state.user, this.canManageRegistrations())
      .then((): Promise<void> => this.reload())
      .then((): Promise<void> => {
        var updated = this.state.registrations.filter((row: IRegistrationItem): boolean => row.Id === registration.Id)[0];
        if (!updated) { throw new Error('The attendee was removed, but the updated registration could not be loaded.'); }
        this.setState({ removingAttendeeId: undefined, message: 'Attendee removed. Availability and the waitlist have been refreshed.' });
        return this.publishCompletedOperation('update', 'registrations', registration.Id, 'removeAttendee', updated)
          .then((result: IOperationResult): void => this.showAutomationErrors(result));
      }).catch((error: any): void => {
        console.error('[EventRegistration] Attendee removal failed; refresh to inspect the current registration.', error);
        this.setState({ loading: false, message: '', removingAttendeeId: undefined,
          error: this.errorMessage(error) + ' Refresh to inspect the current registration before retrying.' });
      });
  }

  private cancelRegistration(registration: IRegistrationItem): void {
    if (!this.state.user) {
      return;
    }
    this.setState({ loading: true, error: '', message: '' });
    this.service.cancelRegistration(registration, this.state.user, this.state.organizer).then((): Promise<void> => {
      this.props.onRegistrationSelected({
        id: registration.Id,
        status: 'cancelled',
        confirmation: registration.ERConfirmationNumber
      });
      this.setState({ message: 'Registration ' + registration.ERConfirmationNumber + ' was cancelled.' });
      return this.publishCompletedOperation('update', 'registrations', registration.Id, 'cancel',
        { ...registration, ERStatus: 'cancelled' })
        .then((automation: IOperationResult): Promise<void> =>
          this.reload().then((): void => this.showAutomationErrors(automation)));
    }).catch((error: any): void => this.setState({ loading: false, error: this.errorMessage(error) }));
  }

  private saveEvent(approved?: IEventScheduleReview): Promise<void> {
    if (this.state.loading) { return Promise.resolve(); }
    this.setState({ loading: true, error: '', message: '' });
    return this.service.reviewEventSchedule(this.state.draft).then((review): Promise<void> | void => {
      if (review.warnings.length && (!approved || approved.signature !== review.signature)) {
        this.setState({ loading: false, pendingSchedule: review }); return;
      }
      this.setState({ pendingSchedule: undefined });
      return this.saveReviewedEvent(review.draft);
    }).catch((error: any): void => this.setState({ loading: false, pendingSchedule: undefined, error: this.errorMessage(error) }));
  }

  private saveReviewedEvent(draft: IEventDraft): Promise<void> {
    var operation: ItemOperation = draft.id > 0 ? 'update' : 'add';
    return this.service.saveEvent(draft).then((event: IEventItem): Promise<any> => {
      return this.service.generateSessionsForEvent(event, draft).then((summary: any): any => {
        return { event: event, summary: summary };
      });
    }).then((result: any): Promise<void> => {
      this.setState({
        draft: emptyDraft(this.state.user ? this.state.user.id : 0),
        message: result.event.ERTiming === 'anytime'
          ? 'Saved ' + result.event.Title + '. Anytime events have no sessions or seat reservations.'
          : 'Saved ' + result.event.Title + '. Created ' + String(result.summary.created)
            + ' sessions; ' + String(result.summary.existing) + ' deterministic occurrences already existed.'
      });
      return this.publishCompletedOperation(operation, 'events', result.event.Id, 'saveEvent', result.event)
        .then((automation: IOperationResult): Promise<void> =>
          this.reload().then((): void => this.showAutomationErrors(automation)));
    });
  }

  private saveCapacity(session: ISessionItem): void {
    var capacity = Number(this.state.capacityEdits[String(session.Id)] !== undefined
      ? this.state.capacityEdits[String(session.Id)] : session.ERCapacity);
    var waitlist = Number(this.state.waitlistEdits[String(session.Id)] !== undefined
      ? this.state.waitlistEdits[String(session.Id)] : session.ERWaitlistCapacity);
    this.setState({ loading: true, error: '', message: '' });
    this.service.updateSessionCapacity(session, capacity, waitlist).then((): Promise<void> => {
      this.setState({ message: 'Capacity updated for ' + session.Title + '.' });
      return this.publishCompletedOperation('update', 'sessions', session.Id, 'saveCapacity', {
        ERCapacity: capacity, ERWaitlistCapacity: waitlist
      }).then((automation: IOperationResult): Promise<void> =>
        this.reload().then((): void => this.showAutomationErrors(automation)));
    }).catch((error: any): void => this.setState({ loading: false, error: this.errorMessage(error) }));
  }

  private publishCompletedOperation(operation: ItemOperation, key: string, itemId: number,
    action: string, values: any): Promise<IOperationResult> {
    return publishOperation(window, document, {
      operation: operation, itemId: itemId, action: action, values: values,
      siteUrl: this.props.webUrl, listName: listTitle(this.props.listPrefix, key),
      sourceControl: 'EventRegistration', sourceInstanceId: this.props.instanceId
    });
  }

  private showAutomationErrors(result: IOperationResult): void {
    if (result.errors.length > 0) {
      this.setState({ error: 'SharePoint operation succeeded, but automation failed: ' + result.errors.join(' ') });
    }
  }

  private editEvent(event: IEventItem): void {
    var session = this.sessionsForEvent(event.Id)[0];
    this.setState({
      draft: {
        id: event.Id,
        title: event.Title,
        description: event.ERDescription || '',
        location: event.ERLocation || '',
        locationType: event.ERLocationType || 'To Be Determined',
        organizerId: event.EROrganizerId || (this.state.user ? this.state.user.id : 0),
        status: event.ERStatus,
        registrationMode: event.ERRegistrationMode,
        recurrenceType: event.ERRecurrenceType,
        recurrenceInterval: event.ERRecurrenceInterval || 1,
        recurrenceDays: String(event.ERRecurrenceDays || '').split(',').filter(function(value: string): boolean { return !!value; }),
        recurrenceUntil: event.ERRecurrenceUntil ? event.ERTimezone ? planningLocal(new Date(event.ERRecurrenceUntil), event.ERTimezone) : toInputValue(new Date(event.ERRecurrenceUntil)) : '',
        registrationOpen: event.ERRegistrationOpen ? event.ERTimezone ? planningLocal(new Date(event.ERRegistrationOpen), event.ERTimezone) : toInputValue(new Date(event.ERRegistrationOpen)) : '',
        registrationClose: event.ERRegistrationClose ? event.ERTimezone ? planningLocal(new Date(event.ERRegistrationClose), event.ERTimezone) : toInputValue(new Date(event.ERRegistrationClose)) : '',
        maxSeatsPerRegistration: event.ERMaxSeatsPerRegistration || 1,
        firstStart: session ? event.ERTimezone ? planningLocal(new Date(session.ERStart), event.ERTimezone)
          : toInputValue(new Date(session.ERStart)) : toInputValue(new Date()),
        firstEnd: session ? event.ERTimezone ? planningLocal(new Date(session.EREnd), event.ERTimezone)
          : toInputValue(new Date(session.EREnd)) : toInputValue(new Date(Date.now() + 3600000)),
        capacity: session ? session.ERCapacity : 20,
        waitlistCapacity: session ? session.ERWaitlistCapacity : 5,
        timing: event.ERTiming || 'scheduled', enrollment: event.EREnrollment || 'open',
        trainingEnabled: event.ERTrainingEnabled === true,
        planParentId: event.ERPlanParentId, generationKey: event.ERGenerationKey, planSnapshot: event.ERPlanSnapshot,
        timezone: event.ERTimezone, allowUnregister: event.ERAllowUnregister,
        completeBy: event.ERCompleteBy ? event.ERTimezone ? planningLocal(new Date(event.ERCompleteBy), event.ERTimezone) : toInputValue(new Date(event.ERCompleteBy)) : ''
      }
    });
  }

  private toggleAttendee(id: number, max: number): void {
    var selected = this.state.selectedAttendeeIds.slice();
    var index = selected.indexOf(id);
    if (index >= 0) {
      selected.splice(index, 1);
    } else if (selected.length < max) {
      selected.push(id);
    } else {
      this.setState({ error: 'This ' + (this.props.singularTerm || 'event') + ' permits at most ' + String(max) + ' named attendees.' });
      return;
    }
    this.setState({ selectedAttendeeIds: selected, error: '' });
  }

  private sessionsForEvent(eventId: number): ISessionItem[] {
    return this.state.sessions.filter(function(session: ISessionItem): boolean {
      return Number(session.EREventId) === Number(eventId) && session.ERStatus === 'open'
        && new Date(session.EREnd).getTime() >= new Date().getTime();
    }).sort(function(left: ISessionItem, right: ISessionItem): number {
      return new Date(left.ERStart).getTime() - new Date(right.ERStart).getTime();
    });
  }

  private updateDraft(key: string, value: any): void {
    var draft: any = {};
    Object.keys(this.state.draft).forEach((name: string): void => { draft[name] = (this.state.draft as any)[name]; });
    draft[key] = value;
    this.setState({ draft: draft as IEventDraft });
  }

  private setEdit(field: string, sessionId: number, value: string): void {
    var map: any = {};
    var current: any = (this.state as any)[field];
    Object.keys(current).forEach(function(key: string): void { map[key] = current[key]; });
    map[String(sessionId)] = value;
    var update: any = {};
    update[field] = map;
    this.setState(update);
  }

  private tabButton(key: string, label: string, organizer: boolean): React.ReactNode {
    label = this.eventCaption(label);
    var selected = organizer ? this.state.organizerTab === key : this.state.participantTab === key;
    return (
      <button type="button" className={styles.tab} role="tab" aria-selected={selected}
        aria-label={label} title={label} onClick={(): void => {
          this.searchAttendees('');
          if (organizer) {
            this.setState({ organizerTab: key, selectedAttendeeIds: [] });
          } else {
            this.setState({ participantTab: key, selectedAttendeeIds: [], error: '' }, (): void => {
              if (key === 'owner') {
                this.setState({ loading: true });
                this.reload().catch((error: Error): void => this.setState({ loading: false, error: this.errorMessage(error) }));
              }
            });
          }
        }}>{label}</button>
    );
  }

  private commandButton(
    label: string,
    iconName: string,
    onClick: () => void,
    disabled?: boolean,
    secondary?: boolean,
    danger?: boolean,
    iconOnly?: boolean
  ): React.ReactNode {
    label = this.eventCaption(label);
    var className = styles.button;
    if (secondary) {
      className += ' ' + styles.secondary;
    }
    if (danger) {
      className += ' ' + styles.danger;
    }
    if (iconOnly || this.props.buttonDisplayMode === 'icon') {
      className += ' ' + styles.commandButtonIconOnly;
    }
    return (
      <button type="button" className={className} title={label} aria-label={label}
        disabled={disabled === true} onClick={onClick}>
        {this.renderCommandContent(iconName, label, iconOnly)}
      </button>
    );
  }

  private renderCommandContent(iconName: string, label: string, iconOnly?: boolean): React.ReactNode {
    if (!iconOnly && this.props.buttonDisplayMode === 'text') {
      return label;
    }
    return (
      <span className={styles.commandContent}>
        <i className={'ms-Icon ms-Icon--' + iconName} aria-hidden="true"></i>
        <span className={iconOnly || this.props.buttonDisplayMode === 'icon' ? styles.visuallyHidden : ''}>{label}</span>
      </span>
    );
  }

  private textField(label: string, value: string, onChange: (value: string) => void): React.ReactNode {
    label = this.eventCaption(label);
    return <div className={styles.field}><label>{label}</label><input aria-label={label} type="text" value={value || ''}
      onChange={(event: React.FormEvent<HTMLInputElement>): void => onChange((event.target as HTMLInputElement).value)} /></div>;
  }

  private numberField(label: string, value: number, onChange: (value: number) => void, min: number): React.ReactNode {
    return <div className={styles.field}><label>{label}</label><input aria-label={label} type="number" min={min}
      value={String(value)} onChange={(event: React.FormEvent<HTMLInputElement>): void =>
        onChange(Number((event.target as HTMLInputElement).value))} /></div>;
  }

  private dateField(label: string, value: string, onChange: (value: string) => void): React.ReactNode {
    return <div className={styles.field}><label>{label}</label><input aria-label={label} type="datetime-local"
      value={value || ''} onChange={(event: React.FormEvent<HTMLInputElement>): void =>
        onChange((event.target as HTMLInputElement).value)} /></div>;
  }

  private selectField(
    label: string,
    value: string,
    options: Array<{ value: string; text: string }>,
    onChange: (value: string) => void
  ): React.ReactNode {
    label = this.eventCaption(label);
    return (
      <div className={styles.field}><label>{label}</label>
        <select aria-label={label} value={value} onChange={(event: React.FormEvent<HTMLSelectElement>): void =>
          onChange((event.target as HTMLSelectElement).value)}>
          {options.map(function(option: any): React.ReactNode {
            return <option key={option.value} value={option.value}>{option.text}</option>;
          })}
        </select>
      </div>
    );
  }

  private downloadCsv(): void {
    var header = ['Registration ID', 'Confirmation', 'Registration Status', 'Scope', 'Created', 'Registrant',
      'Attendee', 'Attendee Email', 'Attendee Status', (this.props.singularTerm || 'Event') + ' ID', 'Session ID', 'Slot ID'];
    var rows: string[][] = [header];
    this.state.registrations.forEach((registration: IRegistrationItem): void => {
      var attendees = this.state.attendees.filter(function(attendee: IAttendeeItem): boolean {
        return Number(attendee.ERRegistrationId) === Number(registration.Id);
      });
      if (attendees.length === 0) {
        attendees = [{} as IAttendeeItem];
      }
      attendees.forEach(function(attendee: IAttendeeItem): void {
        rows.push([
          String(registration.Id), registration.ERConfirmationNumber, registration.ERStatus, registration.ERScope,
          registration.ERCreatedAt, registration.ERRegistrant ? registration.ERRegistrant.title : '',
          attendee.ERAttendee ? attendee.ERAttendee.title : attendee.ERAttendeeKey || '',
          attendee.ERAttendee ? attendee.ERAttendee.email : '', attendee.ERStatus || '',
          String(registration.EREventId || ''), String(attendee.ERSessionId || ''), String(attendee.ERSlotId || '')
        ]);
      });
    });
    var csv = rows.map(function(row: string[]): string {
      return row.map(function(value: string): string { return '"' + String(value || '').replace(/"/g, '""') + '"'; }).join(',');
    }).join('\r\n');
    var blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = (this.props.singularTerm || 'Event').replace(/[^A-Za-z0-9_-]/g, '-') + '-registration-' + new Date().toISOString().slice(0, 10) + '.csv';
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    URL.revokeObjectURL(url);
  }

  private redirectIfRequested(result: IRegistrationResult): void {
    if (!this.props.sourceUrl || typeof window === 'undefined') {
      return;
    }
    try {
      var target = new URL(this.props.sourceUrl, window.location.href);
      if (target.origin !== window.location.origin) {
        this.setState({ error: 'The source/return URL was ignored because it is not same-origin.' });
        return;
      }
      target.searchParams.set('registrationid', String(result.registration.Id));
      target.searchParams.set('status', result.status);
      window.location.href = target.href;
    } catch (error) {
      this.setState({ error: 'The source/return URL is invalid and was not used.' });
    }
  }

  private errorMessage(error: any): string {
    var message = error && (error.message || error.statusText) ? String(error.message || error.statusText) : String(error);
    console.error('[EventRegistration] ' + message);
    return message;
  }

  private eventCaption(label: string): string {
    if (!this.props.singularTerm && !this.props.pluralTerm) { return label; }
    var singular = this.props.singularTerm || 'Event'; var plural = this.props.pluralTerm || 'Events';
    var captions: { [key: string]: string } = {
      'Events': plural, 'Event': singular, 'Event details': singular + ' Details', 'Browse events': 'Browse ' + plural,
      'Back to events': 'Back To ' + plural, 'Edit event': 'Edit ' + singular, 'Create event': 'Create ' + singular,
      'Event Timing': singular + ' Timing', 'Event description': singular + ' Description',
      'Event Description': singular + ' Description', 'Existing Events': 'Existing ' + plural,
      'Save event and generate sessions': 'Save ' + singular + ' And Generate Sessions',
      'Event ID': singular + ' ID', 'Event title': singular + ' Title', 'All events': 'All ' + plural,
      'Event Filter': singular + ' Filter', 'Event filter': singular + ' Filter', 'Search events': 'Search ' + plural,
      'All Events': 'All ' + plural, 'Event With Completion Tracking': singular + ' With Completion Tracking'
    };
    return captions[label] || label;
  }
}

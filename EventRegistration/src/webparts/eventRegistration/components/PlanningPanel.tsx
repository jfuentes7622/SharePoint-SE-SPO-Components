import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import styles from './EventRegistration.module.scss';
import { IUserInfo, IEventItem } from '../models';
import PlanningService, { IPlanningRecord, IPlanningRun, IParticipation, attendanceStates, AttendanceState,
  INativeAccessReview } from '../services/PlanningService';
import { IEventPlan, IPlanSubject, IPlanningSettings, ISchedulePreview, IPlanningDecision,
  defaultPlanningSettings, previewPlan, addHolidayYear, planningCsv, parsePlanningCsv, browserPlanningTimezone } from '../helpers/planning';
import { IPlanImportReview, planImportColumns, reviewPlanImport, eventPlansCsvRows } from '../helpers/planImport';
import { planningTimezones } from '../helpers/timezones';

export interface IPlanningPanelProps {
  webUrl: string; client: SPHttpClient; prefix: string; diagnostics: boolean;
  organizerGroupId: number; ownerGroupId: number; organizer: boolean; user: IUserInfo;
  people: IUserInfo[]; selectedPeople: IUserInfo[];
  peoplePicker: React.ReactNode; singular: string; plural: string;
  personPicker: (label: string, id: number, change: (value: number) => void) => React.ReactNode;
  childSingular?: string; childPlural?: string;
  settingsOnly?: boolean; recordsOnly?: boolean; ownerOnly?: boolean; settingsVersion?: number;
  onSettingsSaved?: () => void; onBusyChange?: (busy: boolean) => void; onCancel?: () => void;
  command: (label: string, icon: string, action: () => void, disabled?: boolean, iconOnly?: boolean) => React.ReactNode;
}
export interface IPlanningPanelState {
  tab: string; loading: boolean; loaded: boolean; error: string; message: string;
  settings: IPlanningSettings; settingsRecord?: IPlanningRecord<IPlanningSettings>;
  plans: IEventPlan[]; runs: IPlanningRecord<IPlanningRun>[]; participation: IPlanningRecord<IParticipation>[];
  draft: IEventPlan; start: string; generationKey: string; ownerId: number; sameOwner: boolean;
  owners: { [key: string]: number }; childManagement: boolean; decision: IPlanningDecision;
  preview?: ISchedulePreview; reviewed: boolean; holidayYear: number;
  csv: string[][]; mapping: { [key: string]: string }; importReview?: IPlanImportReview;
  accessReview?: INativeAccessReview; transcriptRun: string; transcriptPerson: string;
  ownerRole: boolean; resumeKey: string;
  ownedEvents: IEventItem[]; recordEvent: string; ownerSection: string;
}
function newPlan(): IEventPlan {
  return { key: '', title: '', revision: 0, capacity: 20, waitlistCapacity: 5, exposed: false,
    allowUnregister: false, subjects: [{ key: 'subject-1', title: '', order: 1, days: 0, hours: 1, minutes: 0, location: '' }] };
}
export default class PlanningPanel extends React.Component<IPlanningPanelProps, IPlanningPanelState> {
  private service: PlanningService;
  private disposed: boolean = false;
  constructor(props: IPlanningPanelProps) {
    super(props);
    this.service = new PlanningService(props.webUrl, props.client, props.prefix, props.diagnostics, props.organizerGroupId, props.ownerGroupId);
    var settings = addHolidayYear(defaultPlanningSettings(), new Date().getFullYear());
    this.state = { tab: props.settingsOnly ? 'settings' : props.recordsOnly ? 'records' : props.organizer ? 'plans' : 'records', loading: false, loaded: false, error: '', message: '',
      settings: settings, plans: [], runs: [], participation: [], draft: newPlan(),
      start: new Date().toISOString().slice(0, 10) + 'T08:00', generationKey: '', ownerId: props.user.id,
      sameOwner: true, owners: {}, childManagement: false,
      decision: { continuation: 'stop', includeNonWorkingDays: false, includeExcludedDates: false },
      reviewed: false, holidayYear: new Date().getFullYear(), csv: [], mapping: {}, transcriptRun: '', transcriptPerson: '',
      ownerRole: false, resumeKey: '', ownedEvents: [], recordEvent: '', ownerSection: 'dashboard' };
  }
  public componentWillUnmount(): void { this.disposed = true; }
  public componentDidMount(): void { this.perform((): Promise<void> => this.load()); }
  public componentDidUpdate(previous: IPlanningPanelProps): void {
    if (previous.settingsVersion !== this.props.settingsVersion && !this.props.settingsOnly) {
      this.setState({ preview: undefined, reviewed: false });
      this.service.settings().then((settings): void => {
        if (!this.disposed) { this.setState({ settings: settings ? settings.value : defaultPlanningSettings(), preview: undefined, reviewed: false }); }
      }).catch((error: Error): void => {
        console.error('[EventRegistrationPlanning]', error);
        if (!this.disposed) { this.setState({ error: error.message }); }
      });
    }
  }
  private async load(): Promise<void> {
    if (this.props.settingsOnly) {
      var calendar = await this.service.settings();
      if (!this.disposed) { this.setState({ settings: calendar ? calendar.value : this.state.settings, settingsRecord: calendar, loaded: true }); }
      return;
    }
    var ownerRole = await this.service.isOwnerRole();
    if (this.props.ownerOnly) {
      var ownedEvents = await this.service.ownedEvents();
      if (!this.disposed) { this.setState({ ownedEvents: ownedEvents }); }
    }
    if (this.props.organizer && !this.props.recordsOnly) {
      var settings = await this.service.settings();
      var records = await this.service.records<IEventPlan>('plans');
      var latest: { [key: string]: IEventPlan } = Object.create(null);
      records.forEach((row): void => {
        if (!latest[row.value.key] || latest[row.value.key].revision < row.value.revision) { latest[row.value.key] = row.value; }
      });
      var runs = await this.service.records<IPlanningRun>('planRuns');
      var mapping = await this.service.mapping();
      if (!this.disposed) { this.setState({ plans: Object.keys(latest).sort().map((key): IEventPlan => latest[key]),
        runs: runs, settings: settings ? settings.value : this.state.settings, settingsRecord: settings, mapping: mapping }); }
    }
    var participation = await this.service.records<IParticipation>('participation');
    if (!this.disposed) { this.setState({ ownerRole: ownerRole, participation: participation, loaded: true }); }
  }
  private perform(action: () => Promise<void>, message?: string): void {
    if (this.state.loading) { return; }
    if (this.props.onBusyChange) { this.props.onBusyChange(true); }
    this.setState({ loading: true, error: '', message: '' });
    action().then((): void => {
      if (this.props.onBusyChange) { this.props.onBusyChange(false); }
      if (!this.disposed) { this.setState({ loading: false, message: message || '' }); }
    }).catch((error: Error): void => {
      if (this.props.onBusyChange) { this.props.onBusyChange(false); }
      console.error('[EventRegistrationPlanning]', error);
      if (!this.disposed) { this.setState({ loading: false, error: error.message }); }
    });
  }
  private get childSingular(): string { return (this.props.childSingular || '').trim() || 'Subject'; }
  private get childPlural(): string { return (this.props.childPlural || '').trim() || 'Subjects'; }
  private command(label: string, icon: string, action: () => void, disabled?: boolean, iconOnly?: boolean): React.ReactNode {
    return this.props.command(label, icon, action, this.state.loading || disabled, iconOnly);
  }
  private input(label: string, value: string | number, change: (value: string) => void, type: string = 'text', compact?: boolean): React.ReactNode {
    return <label className={styles.field}><span className={compact ? styles.visuallyHidden : ''}>{label}</span>
      <input aria-label={label} type={type} value={typeof value === 'number' && isNaN(value) ? '' : value}
      min={compact && type === 'number' ? 0 : undefined} step={compact && type === 'number' ? 1 : undefined}
      required={compact && type === 'number'}
      disabled={this.state.loading} onChange={(event: React.FormEvent<HTMLInputElement>): void => change(event.currentTarget.value)} /></label>;
  }
  private checkbox(label: string, value: boolean, change: (value: boolean) => void): React.ReactNode {
    return <label className={styles.userOption}><input type="checkbox" checked={value} disabled={this.state.loading}
      onChange={(event: React.FormEvent<HTMLInputElement>): void => change(event.currentTarget.checked)} />{label}</label>;
  }
  private select(label: string, value: string, choices: { value: string; label: string }[], change: (value: string) => void): React.ReactNode {
    return <label className={styles.field}>{label}<select aria-label={label} value={value} disabled={this.state.loading}
      onChange={(event: React.FormEvent<HTMLSelectElement>): void => change(event.currentTarget.value)}>
      {choices.map((item): React.ReactNode => <option key={item.value} value={item.value}>{item.label}</option>)}</select></label>;
  }
  private editPlan(update: Partial<IEventPlan>): void {
    this.setState({ draft: { ...this.state.draft, ...update }, preview: undefined, reviewed: false, importReview: undefined });
  }
  private editSettings(update: Partial<IPlanningSettings>): void {
    this.setState({ settings: { ...this.state.settings, ...update }, preview: undefined, reviewed: false });
  }
  private editSubject(index: number, update: Partial<IPlanSubject>): void {
    this.editPlan({ subjects: this.state.draft.subjects.map((subject, i): IPlanSubject => i === index ? { ...subject, ...update } : subject) });
  }
  private moveSubject(index: number, direction: number): void {
    var subjects = this.state.draft.subjects.slice();
    if (index + direction < 0 || index + direction >= subjects.length) { return; }
    var item = subjects.splice(index, 1)[0]; subjects.splice(index + direction, 0, item);
    this.editPlan({ subjects: subjects.map((subject, i): IPlanSubject => ({ ...subject, order: i + 1 })) });
  }
  private newGenerationKey(plan: IEventPlan): string {
    return plan.key.slice(0, 60) + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10);
  }
  public render(): React.ReactElement<IPlanningPanelProps> {
    var title = this.props.settingsOnly ? 'Shared Calendar Settings' : this.props.ownerOnly ? 'My Owned ' + this.props.plural
      : this.props.recordsOnly ? this.props.singular + ' Records And Transcripts' : this.props.singular + ' Planning';
    return <section className={styles.panel} aria-label={title}>
      {!this.props.settingsOnly && <h2>{title}</h2>}
      {!this.props.settingsOnly && <div className={styles.tabs}>
        {this.props.organizer && !this.props.recordsOnly && ['plans', 'import', 'generate', 'access'].map((tab): React.ReactNode =>
          <span key={tab}>{this.command(tab === 'access' ? 'Planning Storage Access'
            : tab === 'plans' ? 'Plans' : tab === 'import' ? 'CSV Import / Export' : 'Generate ' + this.props.plural,
          'Calendar', (): void => this.setState({ tab: tab, generationKey: tab === 'generate' && !this.state.generationKey
            && this.state.plans.some((plan): boolean => plan.key === this.state.draft.key)
              ? this.newGenerationKey(this.state.draft) : this.state.generationKey }))}</span>)}
        {this.command(this.props.recordsOnly ? 'Refresh Records' : 'Refresh Planning Data', 'Refresh',
          (): void => this.perform((): Promise<void> => this.load()))}
      </div>}
      {this.state.loading && <p role="status">Working...</p>}
      {this.state.error && <p className={styles.error + ' ' + styles.message} role="alert">{this.state.error}</p>}
      {this.state.message && <p className={styles.message} role="status">{this.state.message}</p>}
      {this.props.organizer && !this.props.settingsOnly && this.state.tab === 'plans' && this.renderPlans()}
      {this.props.organizer && this.props.settingsOnly && this.state.loaded && this.renderSettings()}
      {this.props.organizer && this.state.tab === 'access' && this.renderAccess()}
      {this.props.organizer && this.state.tab === 'import' && this.renderImport()}
      {this.props.organizer && this.state.tab === 'generate' && this.renderGeneration()}
      {this.state.tab === 'records' && (this.props.ownerOnly ? this.renderOwnerWorkspace() : this.renderRecords())}
    </section>;
  }
  private renderPlans(): React.ReactNode {
    var draft = this.state.draft;
    return <div>
      <p>{'Saved revisions and generated records are not changed by later catalogue updates. ' + this.childSingular + ' keys identify reusable records; list names are not presentation labels.'}</p>
      {this.command('New Plan', 'Add', (): void => this.setState({
        draft: newPlan(), generationKey: '', owners: {}, preview: undefined, reviewed: false, importReview: undefined
      }))}
      {this.select('Saved Plan', draft.key, [{ value: '', label: 'New Plan' }].concat(this.state.plans.map((plan): { value: string; label: string } =>
        ({ value: plan.key, label: plan.title + ' - Revision ' + plan.revision }))), (key): void => {
          var plan = this.state.plans.filter((item): boolean => item.key === key)[0];
          this.setState({ draft: plan ? JSON.parse(JSON.stringify(plan)) : newPlan(),
            generationKey: plan ? this.newGenerationKey(plan) : '', owners: {}, preview: undefined, reviewed: false });
        })}
      <div className={styles.grid}>
        {this.input('Plan Key', draft.key, (value): void => this.editPlan({ key: value }))}
        {this.input('Plan Title', draft.title, (value): void => this.editPlan({ title: value }))}
        {this.input('Overall Capacity', draft.capacity, (value): void => this.editPlan({ capacity: Number(value) }), 'number')}
        {this.input('Overall Waitlist Capacity', draft.waitlistCapacity, (value): void => this.editPlan({ waitlistCapacity: Number(value) }), 'number')}
        {this.checkbox('Expose For Self-Registration', draft.exposed, (value): void => this.editPlan({ exposed: value }))}
        {this.checkbox('Attendees Can Unregister', draft.allowUnregister, (value): void => this.editPlan({ allowUnregister: value }))}
      </div>
      <h3>{this.childPlural}</h3>
      <div className={styles.tableWrap} role="region" aria-label={this.childPlural} tabIndex={0}>
        <table className={styles.table + ' ' + styles.planTable}>
          <thead><tr>{['Key', 'Title', 'Days', 'Hours', 'Minutes', 'Location Details', 'Actions'].map((label): React.ReactNode =>
            <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{draft.subjects.map((subject, index): React.ReactNode => <tr key={index}>
            <td>{this.input('Key', subject.key, (value): void => this.editSubject(index, { key: value }), 'text', true)}</td>
            <td>{this.input('Title', subject.title, (value): void => this.editSubject(index, { title: value }), 'text', true)}</td>
            <td>{this.input('Days', subject.days, (value): void => this.editSubject(index, { days: value === '' ? NaN : Number(value) }), 'number', true)}</td>
            <td>{this.input('Hours', subject.hours, (value): void => this.editSubject(index, { hours: value === '' ? NaN : Number(value) }), 'number', true)}</td>
            <td>{this.input('Minutes', subject.minutes, (value): void => this.editSubject(index, { minutes: value === '' ? NaN : Number(value) }), 'number', true)}</td>
            <td>{this.input('Location Details', subject.location, (value): void => this.editSubject(index, { location: value }), 'text', true)}</td>
            <td><div className={styles.planRowActions}>
              {this.command('Move Up', 'Up', (): void => this.moveSubject(index, -1), index === 0, true)}
              {this.command('Move Down', 'Down', (): void => this.moveSubject(index, 1), index === draft.subjects.length - 1, true)}
              {this.command('Remove ' + this.childSingular, 'Delete', (): void => this.editPlan({
                subjects: draft.subjects.filter((_, i): boolean => i !== index).map((item, i): IPlanSubject => ({ ...item, order: i + 1 }))
              }), false, true)}
            </div></td>
          </tr>)}</tbody>
        </table>
      </div>
      <div className={styles.actions}>
        {this.command('Add ' + this.childSingular, 'Add', (): void => this.editPlan({ subjects: draft.subjects.concat([{
          key: 'subject-' + Date.now(), title: '', order: draft.subjects.length + 1, days: 0, hours: 1, minutes: 0, location: ''
        }]) }))}
        {this.command(draft.revision ? 'Save Plan Revision' : 'Create Plan', 'Save', (): void => this.perform(async (): Promise<void> => {
          var saved = await this.service.savePlan(draft, draft.revision); await this.load();
          this.setState({ draft: saved });
        }, 'Plan revision saved. Existing generated records were not changed.'))}
      </div>
      {this.renderPreview()}
    </div>;
  }
  private renderSettings(): React.ReactNode {
    var settings = this.state.settings;
    var weekdayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    var zones = planningTimezones.slice();
    if (settings.timezone && zones.indexOf(settings.timezone) < 0) { zones.push(settings.timezone); }
    zones.sort();
    var currentYear = new Date().getFullYear();
    var validYear = isFinite(this.state.holidayYear) && Math.floor(this.state.holidayYear) === this.state.holidayYear
      && this.state.holidayYear >= currentYear && this.state.holidayYear <= 9998;
    return <div className={styles.settingsEditor}>
      <p>Applies to plans and regular events sharing this site and List Name Prefix, not farm-wide.
        Regular event saves warn about excluded dates and non-working days before confirmation.
        Browser Timezone uses the detected browser timezone; the resolved zone is saved in each schedule.</p>
      <div className={styles.grid}>
        {this.select('Timezone', settings.timezone, [{ value: '', label: 'Browser Timezone' }].concat(
          zones.map((zone): { value: string; label: string } => ({ value: zone, label: zone.replace(/_/g, ' ') }))),
          (value): void => this.editSettings({ timezone: value }))}
        {this.input('Day Start', settings.start, (value): void => this.editSettings({ start: value }), 'time')}
        {this.input('Day End', settings.end, (value): void => this.editSettings({ end: value }), 'time')}
        {this.input('Hours Per Day', settings.hoursPerDay, (value): void => this.editSettings({ hoursPerDay: Number(value) }), 'number')}
      </div>
      <h4>Working Days</h4>
      {weekdayNames.map((day, index): React.ReactNode => <span key={day}>{this.checkbox(day, settings.weekdays.indexOf(index) >= 0,
        (checked): void => this.editSettings({ weekdays: checked ? settings.weekdays.concat([index])
          : settings.weekdays.filter((value): boolean => value !== index) }))}</span>)}
      <h4>Lunch And Breaks</h4>
      <div className={styles.tableWrap} role="region" aria-label="Lunch And Breaks" tabIndex={0}>
        <table className={styles.table + ' ' + styles.settingsTable}>
          <thead><tr>{['No.', 'Name', 'Start', 'End', 'Actions'].map((label): React.ReactNode =>
            <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{settings.breaks.map((item, index): React.ReactNode => <tr key={index}>
            <th scope="row">{index + 1}</th>
            <td>{this.input('Break Name ' + (index + 1), item.title, (value): void => this.editSettings({
              breaks: settings.breaks.map((row, i): typeof item => i === index ? { ...row, title: value } : row) }), 'text', true)}</td>
            <td>{this.input('Break Start ' + (index + 1), item.start, (value): void => this.editSettings({
              breaks: settings.breaks.map((row, i): typeof item => i === index ? { ...row, start: value } : row) }), 'time', true)}</td>
            <td>{this.input('Break End ' + (index + 1), item.end, (value): void => this.editSettings({
              breaks: settings.breaks.map((row, i): typeof item => i === index ? { ...row, end: value } : row) }), 'time', true)}</td>
            <td>{this.command('Remove Break', 'Delete', (): void => this.editSettings({
              breaks: settings.breaks.filter((_, i): boolean => i !== index) }))}</td>
          </tr>)}</tbody>
        </table>
      </div>
      {this.command('Add Break', 'Add', (): void => this.editSettings({ breaks: settings.breaks.concat([{ title: 'Break', start: '10:00', end: '10:15' }]) }))}
      <h4>Annual Excluded Dates</h4>
      <p>The preset uses observed U.S. federal holidays, including cross-year observed dates. Local closures and military family days can be added below. Initialized years are not regenerated over your edits.</p>
      <div className={styles.holidayYear}>
        <label className={styles.field}><span>Holiday Year</span>
          <input aria-label="Holiday Year" type="number" min={currentYear} max={9998} step={1} required
            aria-invalid={!validYear}
            value={isNaN(this.state.holidayYear) ? '' : this.state.holidayYear} disabled={this.state.loading}
            onChange={(event: React.FormEvent<HTMLInputElement>): void => this.setState({
              holidayYear: event.currentTarget.value === '' ? NaN : Number(event.currentTarget.value) })} />
        </label>
        {this.command('Add Federal Holiday Year', 'Calendar', (): void => this.perform(async (): Promise<void> => {
          this.setState({ settings: addHolidayYear(settings, this.state.holidayYear), preview: undefined, reviewed: false });
        }), !validYear)}
      </div>
      {!validYear && <p className={styles.error} role="alert">
        {'Enter a whole year from ' + currentYear + ' through 9998.'}</p>}
      <div className={styles.tableWrap} role="region" aria-label="Annual Excluded Dates" tabIndex={0}>
        <table className={styles.table + ' ' + styles.settingsTable}>
          <thead><tr>{['No.', 'Date', 'Name', 'Actions'].map((label): React.ReactNode =>
            <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{settings.exclusions.map((item, index): React.ReactNode => <tr key={index}>
            <th scope="row">{index + 1}</th>
            <td>{this.input('Excluded Date ' + (index + 1), item.date, (value): void => this.editSettings({
              exclusions: settings.exclusions.map((row, i): typeof item => i === index ? { ...row, date: value } : row) }), 'date', true)}</td>
            <td>{this.input('Exclusion Name ' + (index + 1), item.title, (value): void => this.editSettings({
              exclusions: settings.exclusions.map((row, i): typeof item => i === index ? { ...row, title: value } : row) }), 'text', true)}</td>
            <td>{this.command('Remove Excluded Date', 'Delete', (): void => this.editSettings({
              exclusions: settings.exclusions.filter((_, i): boolean => i !== index) }))}</td>
          </tr>)}</tbody>
        </table>
      </div>
      {this.command('Add Excluded Date', 'Add', (): void => this.editSettings({ exclusions: settings.exclusions.concat([{ date: '', title: '' }]) }))}
      <footer className={styles.settingsFooter}>
        {this.props.onCancel && this.props.command('Cancel', 'Cancel', this.props.onCancel)}
        {this.command('Save Global Settings', 'Save', (): void => this.perform(async (): Promise<void> => {
          await this.service.saveSettings(settings, this.state.settingsRecord);
          if (this.props.onSettingsSaved) { this.props.onSettingsSaved(); }
          if (!this.disposed) { await this.load(); }
        }, 'Global settings saved. Existing schedules were not changed.'))}
      </footer>
    </div>;
  }
  private renderAccess(): React.ReactNode {
    return <div>
      <h3>Planning Storage Access</h3>
      <p>Requires a configured Organizer SharePoint Group. Apply is restricted to Site Collection Administrators.
        The five new planning lists are restricted to organizers; individual participation records are shared only with the assigned owners and person.
        Owners receive native Contribute on their records; authorized native editors can change/delete permitted records outside this control.
        Existing Event Registration lists are not silently repermissioned.</p>
      {this.command('Review Planning Access', 'Permissions', (): void => this.perform(async (): Promise<void> => {
        this.setState({ accessReview: await this.service.reviewNativeAccess() });
      }))}
      {this.state.accessReview && <div>
        <p>Apply removes inherited/unrelated grants on these new planning lists, retains the applying administrator,
          and gives the configured organizer group Full Control on these lists only. Existing private child scopes block automatic replacement.</p>
        <ul>{this.state.accessReview.scopes.map((scope): React.ReactNode => <li key={scope.key}>
          {scope.title + ': ' + (scope.unique ? 'Unique Permissions' : 'Inherited Permissions')}
          {scope.grantLabels ? <ul>{scope.grantLabels.map((label): React.ReactNode => <li key={label}>{label}</li>)}</ul>
            : <p role="alert">Permission details are unavailable. Review access again.</p>}
        </li>)}</ul>
        {this.state.accessReview.blockedReason && <p role="alert" className={styles.error}>{this.state.accessReview.blockedReason}</p>}
        {this.command('Apply Reviewed Planning Access', 'Permissions', (): void => this.perform(async (): Promise<void> => {
          await this.service.applyNativeAccess(this.state.accessReview);
          this.setState({ accessReview: undefined }); await this.load();
        }, 'Native planning access applied and verified.'), !!this.state.accessReview.blockedReason)}
      </div>}
    </div>;
  }
  private renderPreview(): React.ReactNode {
    return <div>
      <h3>Schedule Preview</h3>
      {this.input('Overall Start / Preview Reference', this.state.start, (value): void =>
        this.setState({ start: value, preview: undefined, reviewed: false }), 'datetime-local')}
      {this.state.draft.subjects.map((subject): React.ReactNode => <div key={subject.key}>{
        this.input('Manual Start Override: ' + (subject.title || subject.key),
          this.state.decision.startOverrides && Object.prototype.hasOwnProperty.call(this.state.decision.startOverrides, subject.key)
            ? this.state.decision.startOverrides[subject.key] : '', (value): void => this.setState({
            decision: { ...this.state.decision, startOverrides: { ...this.state.decision.startOverrides, [subject.key]: value } },
            preview: undefined, reviewed: false
          }), 'datetime-local')
      }</div>)}
      {this.select('Day / Break Conflict Decision', this.state.decision.continuation, [
        { value: 'stop', label: 'Stop And Reconfigure' }, { value: 'continue', label: 'Allow Continuation Across Breaks / Working Days' },
        { value: 'overtime', label: 'Allow Same-Day Overtime And Scheduled Breaks' }
      ], (value): void => this.setState({ decision: { ...this.state.decision, continuation: value as IPlanningDecision['continuation'] },
        preview: undefined, reviewed: false }))}
      {this.checkbox('Include Non-Working Days / Weekends For This Occurrence', this.state.decision.includeNonWorkingDays,
        (value): void => this.setState({ decision: { ...this.state.decision, includeNonWorkingDays: value }, preview: undefined, reviewed: false }))}
      {this.checkbox('Include Named Excluded Dates For This Occurrence', this.state.decision.includeExcludedDates,
        (value): void => this.setState({ decision: { ...this.state.decision, includeExcludedDates: value }, preview: undefined, reviewed: false }))}
      {this.command('Calculate Schedule Preview', 'Calendar', (): void => this.perform(async (): Promise<void> => {
        var preview = previewPlan(this.state.draft, this.state.settings, this.state.start, this.state.decision,
          this.state.settings.timezone ? undefined : browserPlanningTimezone());
        this.setState({ preview: preview, reviewed: false });
      }))}
      {this.state.preview && <div>
        <p><strong>Scheduling Timezone:</strong> {this.state.preview.timezone}</p>
        <ul>{this.state.preview.warnings.map((warning, index): React.ReactNode => <li key={index}>{warning}</li>)}</ul>
        {this.state.preview.blocked && <p role="alert">Scheduling is blocked. Reconfigure or choose an explicit continuation/overtime decision.</p>}
        <ol>{this.state.preview.subjects.map((subject): React.ReactNode => <li key={subject.key}>
          {subject.title + ' - ' + subject.minutes + ' Instructional Minutes'}
          <ul>{subject.segments.map((segment, index): React.ReactNode => <li key={index}>{
            new Date(segment.start).toLocaleString('en-US', { timeZone: this.state.preview.timezone }) + ' - '
            + new Date(segment.end).toLocaleString('en-US', { timeZone: this.state.preview.timezone })
          }</li>)}</ul>
        </li>)}</ol>
        {!this.state.preview.blocked && this.checkbox('I Reviewed The Schedule And All Warnings', this.state.reviewed,
          (value): void => this.setState({ reviewed: value }))}
      </div>}
    </div>;
  }
  private renderGeneration(): React.ReactNode {
    return <div>
      <h3>Generate {this.props.plural} From A Saved Plan</h3>
      {this.select('Plan Revision', this.state.draft.key, [{ value: '', label: 'Choose A Saved Plan' }].concat(this.state.plans.map((plan): { value: string; label: string } =>
        ({ value: plan.key, label: plan.title + ' - Revision ' + plan.revision }))), (key): void => {
          var plan = this.state.plans.filter((item): boolean => item.key === key)[0];
          this.setState({ draft: plan ? JSON.parse(JSON.stringify(plan)) : newPlan(),
            generationKey: plan ? this.newGenerationKey(plan) : '',
            owners: {}, preview: undefined, reviewed: false });
        })}
      {this.input('Generation Key', this.state.generationKey, (value): void => this.setState({ generationKey: value }))}
      <p>A unique key is generated when you choose a plan. You may edit it before generation.
        Keep the same key for retries so matching records are reused rather than rewritten.</p>
      {this.ownerSelect('Overall Owner', this.state.ownerId, (value): void => this.setState({ ownerId: value }))}
      {this.checkbox(this.props.singular + ' Owner Same For All Sub ' + this.props.plural, this.state.sameOwner,
        (value): void => this.setState({ sameOwner: value }))}
      {!this.state.sameOwner && this.state.draft.subjects.map((subject): React.ReactNode => <div key={subject.key}>
        {this.ownerSelect(subject.title + ' Owner', Number(this.state.owners[subject.key]) || 0,
          (value): void => this.setState({ owners: { ...this.state.owners, [subject.key]: value } }))}</div>)}
      {this.checkbox('Sub Owners Can Manage ' + this.props.singular + ' Attendees', this.state.childManagement,
        (value): void => this.setState({ childManagement: value }))}
      <h4>Overall Cohort</h4>
      <p>The first confirmed seats fill overall capacity; additional people use the overall waitlist.
        New public registrations require Organizer Sync to provision private child records.</p>
      {this.props.peoplePicker}
      {this.renderPreview()}
      {this.command('Generate Reviewed ' + this.props.plural, 'Add', (): void => this.perform(async (): Promise<void> => {
        if (!this.state.reviewed || !this.state.preview || this.state.preview.blocked) { throw new Error('Review an unblocked schedule before generating.'); }
        var saved = this.state.plans.filter((plan): boolean => plan.key === this.state.draft.key)[0];
        if (!saved || JSON.stringify(saved) !== JSON.stringify(this.state.draft)) { throw new Error('Save this plan revision before generating.'); }
        var owners: { [key: string]: number } = {};
        saved.subjects.forEach((subject): void => { owners[subject.key] = this.state.sameOwner ? this.state.ownerId : this.state.owners[subject.key]; });
        await this.service.generate({ key: this.state.generationKey, plan: saved, settings: this.state.settings,
          preview: this.state.preview, start: this.state.start, decision: this.state.decision, parentId: 0, children: {},
          ownerId: this.state.ownerId, owners: owners, childManagement: this.state.childManagement,
          cohort: this.props.selectedPeople, state: 'generating', created: new Date().toISOString() });
        await this.load();
      }, 'Generation completed. Parent registrations, child participation and private access are ready.'), !this.state.reviewed)}
      <h4>Saved Generations</h4>
      {this.state.runs.map((record): React.ReactNode => <div className={styles.card} key={record.Id}>
        {record.key + ' - ' + record.value.state + ' - ' + record.value.plan.title}
        {this.command('Load Original Generation Snapshot', 'OpenFile', (): void => this.setState({
          draft: record.value.plan, settings: record.value.settings, start: record.value.start, generationKey: record.key,
          ownerId: record.value.ownerId, owners: record.value.owners, sameOwner: false, childManagement: record.value.childManagement,
          decision: record.value.decision, preview: record.value.preview, reviewed: false,
          message: 'Restore the original selected cohort before retrying: ' + record.value.cohort.map((person): string => person.title).join(', ')
        }))}
        {record.value.lease && <div>
          {this.checkbox('Other Generation Attempts Have Been Stopped: ' + record.key, this.state.resumeKey === record.key,
            (value): void => this.setState({ resumeKey: value ? record.key : '' }))}
          {this.command('Resume Interrupted Generation', 'Refresh', (): void => this.perform(async (): Promise<void> => {
            await this.service.unlockGeneration(record); await this.load();
          }, 'Lock released. Load the original snapshot, review it and retry generation.'), this.state.resumeKey !== record.key)}
        </div>}
      </div>)}
    </div>;
  }
  private ownerSelect(label: string, value: number, change: (value: number) => void): React.ReactNode {
    return this.props.personPicker(label, value, change);
  }
  private renderImport(): React.ReactNode {
    return <div>
      <h3>Mapped CSV Catalogue Updates</h3>
      <p>{'Stable Plan Key and ' + this.childSingular + ' Key identify records. Missing rows are retained; updates create new revisions.'}
        Quoted fields and embedded newlines are supported. Preview before applying.</p>
      <label className={styles.field}>CSV File<input type="file" accept=".csv,text/csv" disabled={this.state.loading}
        onChange={(event: React.FormEvent<HTMLInputElement>): void => {
          var file = event.currentTarget.files[0];
          if (!file) { return; }
          this.perform((): Promise<void> => new Promise<void>((resolve, reject): void => {
            var reader = new FileReader();
            reader.onerror = (): void => reject(new Error('The CSV file could not be read.'));
            reader.onload = (): void => {
              try {
                var csv = parsePlanningCsv(String(reader.result));
                var mapping = { ...this.state.mapping };
                planImportColumns.forEach((column): void => { if (!mapping[column] && csv[0].indexOf(column) >= 0) { mapping[column] = column; } });
                this.setState({ csv: csv, mapping: mapping, importReview: undefined }); resolve();
              } catch (error) { reject(error); }
            };
            reader.readAsText(file);
          }));
        }} /></label>
      {this.state.csv.length > 0 && <div className={styles.grid}>
        {planImportColumns.map((column): React.ReactNode => <div key={column}>{
          this.select(column.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/^\w/, (value): string => value.toUpperCase()),
            this.state.mapping[column] || '', [{ value: '', label: 'Not Mapped' }].concat(
            this.state.csv[0].map((header): { value: string; label: string } => ({ value: header, label: header }))),
            (value): void => this.setState({ mapping: { ...this.state.mapping, [column]: value }, importReview: undefined }))
        }</div>)}
      </div>}
      <div className={styles.actions}>
        {this.command('Preview CSV Changes', 'View', (): void => this.perform(async (): Promise<void> => {
          if (!this.state.csv.length) { throw new Error('Choose a CSV file first.'); }
          this.setState({ importReview: reviewPlanImport(this.state.csv, this.state.mapping, this.state.plans, this.state.settings) });
        }))}
        {this.command('Export Current Plans CSV', 'Download', (): void => this.download('Plans.csv', planningCsv(eventPlansCsvRows(this.state.plans))))}
      </div>
      {this.state.importReview && <div>
        <p>{this.state.importReview.plans.length + ' New/Changed Plan Revisions'}</p>
        <ul>{this.state.importReview.changes.concat(this.state.importReview.missing).map((text, index): React.ReactNode => <li key={index}>{text}</li>)}</ul>
        {this.command('Apply Reviewed CSV Revisions', 'Save', (): void => this.perform(async (): Promise<void> => {
          var review = this.state.importReview;
          for (var plan of review.plans) { await this.service.savePlan(plan, plan.revision); }
          await this.service.saveMapping(this.state.mapping);
          this.setState({ importReview: undefined }); await this.load();
        }, 'Reviewed plan revisions saved. Missing rows and historical records were retained.'))}
      </div>}
    </div>;
  }
  private authorizedRecords(): IPlanningRecord<IParticipation>[] {
    return this.state.participation.filter((record): boolean => this.props.ownerOnly
      ? this.state.ownerRole && record.value.ownerIds.indexOf(this.props.user.id) >= 0
      : this.props.organizer || record.value.person.id === this.props.user.id
        || this.state.ownerRole && record.value.ownerIds.indexOf(this.props.user.id) >= 0);
  }
  private filteredRecords(): IPlanningRecord<IParticipation>[] {
    return this.authorizedRecords().filter((record): boolean => (!this.state.transcriptRun || record.value.runKey === this.state.transcriptRun)
      && (!this.state.transcriptPerson || String(record.value.person.id) === this.state.transcriptPerson)
      && (!this.state.recordEvent || String(record.value.eventId) === this.state.recordEvent));
  }
  private ownerEventOptions(): { value: string; label: string }[] {
    var options = this.state.ownedEvents.map((event): { value: string; label: string } => ({ value: String(event.Id), label: event.Title }));
    this.authorizedRecords().forEach((record): void => {
      if (!options.some((option): boolean => option.value === String(record.value.eventId))) {
        options.push({ value: String(record.value.eventId), label: record.value.eventTitle });
      }
    });
    return options;
  }
  private recordSchedule(row: IParticipation): string {
    return row.scheduled.map((segment): string =>
      new Date(segment.start).toLocaleString() + ' - ' + new Date(segment.end).toLocaleString()).join('; ');
  }
  private membershipCaption(row: IParticipation): string {
    return { confirmed: 'Confirmed', waitlisted: 'Waitlisted', excluded: 'Excluded', withdrawn: 'Withdrawn',
      childOnly: 'Admitted To This Child Only', releasing: 'Seat Release Pending' }[row.membership];
  }
  private renderCorrectionHistory(row: IParticipation): React.ReactNode {
    return <details><summary>Correction History</summary><ul>{row.history.map((entry, index): React.ReactNode =>
      <li key={index}>{entry.at + ' | Actor ' + entry.actor + ' | ' + entry.action}</li>)}</ul></details>;
  }
  private renderOwnerWorkspace(): React.ReactNode {
    var rows = this.filteredRecords();
    var authorized = this.authorizedRecords();
    var runs: { value: string; label: string }[] = [];
    var people: { value: string; label: string }[] = [];
    authorized.forEach((record): void => {
      if (!runs.some((option): boolean => option.value === record.value.runKey)) {
        runs.push({ value: record.value.runKey, label: record.value.planTitle + (record.value.standalone ? '' : ' - ' + record.value.runKey) });
      }
      if (!people.some((option): boolean => option.value === String(record.value.person.id))) {
        people.push({ value: String(record.value.person.id), label: record.value.person.title });
      }
    });
    return <div>
      <nav className={styles.tabs + ' ' + styles.ownerNavigation} aria-label="Owner Sections">
        {[{ key: 'dashboard', title: 'Dashboard', icon: 'BarChartVertical' },
          { key: 'attendance', title: 'Attendance', icon: 'CheckMark' },
          { key: 'waitlist', title: 'Waitlist', icon: 'Clock' },
          { key: 'cohort', title: 'Cohort', icon: 'People' }].map((section): React.ReactNode =>
          <span key={section.key} aria-current={this.state.ownerSection === section.key ? 'page' : undefined}>
            {this.command(section.title, section.icon, (): void => this.setState({ ownerSection: section.key }))}
          </span>)}
      </nav>
      <div className={styles.grid}>
        {this.select(this.props.singular, this.state.recordEvent, [{ value: '', label: 'All Owned ' + this.props.plural }].concat(this.ownerEventOptions()),
          (value): void => this.setState({ recordEvent: value }))}
        {this.select('Overall Occurrence', this.state.transcriptRun, [{ value: '', label: 'All Authorized Occurrences' }].concat(runs),
          (value): void => this.setState({ transcriptRun: value }))}
        {this.select('Person', this.state.transcriptPerson, [{ value: '', label: 'All Authorized People' }].concat(people),
          (value): void => this.setState({ transcriptPerson: value }))}
      </div>
      <p>Only your assigned events and sub-events are included. Attendance and waitlists are saved roster snapshots.
        Refresh Records reloads those snapshots; an organizer must Sync Overall Rosters after booking or waitlist changes.
        Booking is not proof of attendance or completion.</p>
      {this.state.loaded && !rows.some((record): boolean => record.value.subjectKey !== 'parent') && <p role="status">
        No attendance records match this view. Clear filters if needed. If bookings exist, ask an organizer to Sync Overall Rosters
        and verify your Event Owner Group and native record permissions. Overall cohort rows do not carry attendance or completion.
        Anytime assignments use Anytime Completion Review below.
      </p>}
      {this.state.ownerSection === 'dashboard' && this.renderOwnerDashboard(rows)}
      {this.state.ownerSection === 'attendance' && this.renderOwnerAttendance(rows)}
      {this.state.ownerSection === 'waitlist' && this.renderOwnerWaitlist(rows)}
      {this.state.ownerSection === 'cohort' && this.renderOwnerCohort(rows)}
      <div className={styles.actions}>
        {this.command('Export Transcript CSV', 'Download', (): void => this.download('Transcript.csv', planningCsv(this.transcriptRows(rows))))}
        {this.command('Print / Save Transcript As PDF', 'Print', (): void => this.printTranscript(rows))}
      </div>
    </div>;
  }
  private renderOwnerDashboard(rows: IPlanningRecord<IParticipation>[]): React.ReactNode {
    var outcomes = rows.filter((record): boolean => record.value.subjectKey !== 'parent');
    var metrics = [
      { label: 'Confirmed Attendance Places', count: outcomes.filter((record): boolean => ['confirmed', 'childOnly'].indexOf(record.value.membership) >= 0).length },
      { label: 'Waitlisted Attendance Places', count: outcomes.filter((record): boolean => record.value.membership === 'waitlisted').length },
      { label: 'Attended', count: outcomes.filter((record): boolean => record.value.attendance === 'Attended').length },
      { label: 'No Show', count: outcomes.filter((record): boolean => record.value.attendance === 'No Show').length },
      { label: 'Not Recorded', count: outcomes.filter((record): boolean => record.value.attendance === 'Not Recorded').length },
      { label: 'Confirmed Completions', count: outcomes.filter((record): boolean => record.value.completed).length }
    ];
    var events = this.ownerEventOptions().filter((event): boolean => !this.state.recordEvent || event.value === this.state.recordEvent);
    return <div>
      <h3>My Events Dashboard</h3>
      <p>Counts follow all filters and cover synced person/session or person/sub-event records, including retained outcome history.
        Overall cohort rows are excluded from attendance totals to avoid counting the parent again.
        One person attending several sessions has one place per session. N/A means no synced attendance data in this view, not zero bookings.</p>
      <dl className={styles.grid}>{metrics.map((metric): React.ReactNode => <div className={styles.card} key={metric.label}>
        <dt>{metric.label}</dt><dd>{outcomes.length ? metric.count : 'N/A'}</dd>
      </div>)}</dl>
      <div className={styles.tableWrap} role="region" aria-label="Owned Events Dashboard" tabIndex={0}>
        <table className={styles.table}>
          <thead><tr>{[this.props.singular, 'Confirmed Places', 'Waitlisted Places', 'Attended', 'Completed', 'Roster Status'].map((label): React.ReactNode =>
            <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{events.map((event): React.ReactNode => {
            var records = rows.filter((record): boolean => String(record.value.eventId) === event.value);
            var attendance = records.filter((record): boolean => record.value.subjectKey !== 'parent');
            var metadata = this.state.ownedEvents.filter((item): boolean => String(item.Id) === event.value)[0];
            var anytime = metadata && metadata.ERTiming === 'anytime';
            return <tr key={event.value}>
              <th scope="row">{event.label}</th>
              <td>{records.length ? records.filter((record): boolean => ['confirmed', 'childOnly'].indexOf(record.value.membership) >= 0).length : 'N/A'}</td>
              <td>{records.length ? records.filter((record): boolean => record.value.membership === 'waitlisted').length : 'N/A'}</td>
              <td>{attendance.length ? attendance.filter((record): boolean => record.value.attendance === 'Attended').length : 'N/A'}</td>
              <td>{attendance.length ? attendance.filter((record): boolean => record.value.completed).length : 'N/A'}</td>
              <td>{anytime ? 'Anytime Completion Review Below' : records.length
                ? attendance.length ? 'Synced Attendance Snapshot' : 'Overall Cohort; Open Attendance For Sub-Events'
                : this.state.transcriptRun || this.state.transcriptPerson ? 'No Synced Records Match Filters' : 'Roster Sync Required / No Synced Records'}</td>
            </tr>;
          })}</tbody>
        </table>
      </div>
      {!events.length && this.state.loaded && <p>No owned events are available in this view.</p>}
    </div>;
  }
  private renderOwnerAttendance(rows: IPlanningRecord<IParticipation>[]): React.ReactNode {
    var attendance = rows.filter((record): boolean => record.value.subjectKey !== 'parent');
    return <div>
      <h3>Take Attendance And Record Completion</h3>
      <p>Choose an attendance status for each admitted person and Save Attendance / Completion on that row.
        To confirm completion, choose Attended, check Completed and enter a valid nonfuture Completion Date.
        Waitlisted people must be admitted first. Attendance changes do not release seats.</p>
      <div className={styles.tableWrap} role="region" aria-label="Attendance Grid" tabIndex={0}>
        <table className={styles.table + ' ' + styles.ownerAttendanceTable}>
          <thead><tr>{['Person', this.props.singular + ' / Session', 'Schedule', 'Membership', 'Attendance', 'Completed', 'Completion Date', 'Actions']
            .map((label): React.ReactNode => <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{attendance.map((record): React.ReactNode => {
            var row = record.value;
            var admitted = ['confirmed', 'childOnly'].indexOf(row.membership) >= 0;
            var canManageChild = !row.standalone && (row.childManagement || row.ownerIds[0] === this.props.user.id);
            return <tr key={record.Id}>
              <th scope="row">{row.person.title}</th><td>{row.eventTitle}</td><td>{this.recordSchedule(row)}</td>
              <td>{this.membershipCaption(row)}</td>
              <td>{admitted ? this.select('Attendance For ' + row.person.title + ' - ' + row.eventTitle, row.attendance,
                attendanceStates.map((status): { value: string; label: string } => ({ value: status, label: status })),
                (value): void => this.editParticipation(record.Id, { attendance: value as AttendanceState })) : row.attendance}</td>
              <td>{admitted ? this.checkbox('Completed', row.completed,
                (value): void => this.editParticipation(record.Id, { completed: value })) : row.completed ? 'Yes' : 'No'}</td>
              <td>{admitted ? this.input('Completion Date', row.completedOn.slice(0, 10),
                (value): void => this.editParticipation(record.Id, { completedOn: value }), 'date') : row.completedOn}</td>
              <td><div className={styles.actions}>
                {admitted && this.command('Save Attendance / Completion', 'Save', (): void => this.perform(async (): Promise<void> => {
                  await this.service.updateOutcome(record, row.attendance, row.completed, row.completedOn, false); await this.load();
                }, 'Attendance / completion saved. Notification intent is pending publication.'))}
                {!admitted && this.command('View Waitlist', 'Clock', (): void => this.setState({ ownerSection: 'waitlist' }))}
                {admitted && canManageChild && this.command('Exclude From This Child / Release Seat', 'Cancel',
                  (): void => this.perform(async (): Promise<void> => {
                    await this.service.updateOutcome(record, row.attendance, row.completed, row.completedOn, true); await this.load();
                  }, 'Excluded from this child only. Overall and sibling enrollment were not changed.'))}
                {row.membership === 'releasing' && this.command('Finish Child Seat Release', 'Refresh',
                  (): void => this.perform(async (): Promise<void> => { await this.service.finishChildRelease(record); await this.load(); }))}
              </div>{this.renderCorrectionHistory(row)}</td>
            </tr>;
          })}</tbody>
        </table>
      </div>
      {!attendance.length && this.state.loaded && <p>No synced attendance rows match this view.</p>}
    </div>;
  }
  private renderOwnerWaitlist(rows: IPlanningRecord<IParticipation>[]): React.ReactNode {
    var groups = [
      { title: 'Overall Waitlist', records: rows.filter((record): boolean => record.value.subjectKey === 'parent' && record.value.membership === 'waitlisted') },
      { title: this.childSingular + ' Waitlist', records: rows.filter((record): boolean => record.value.subjectKey !== 'parent' && !record.value.standalone && record.value.membership === 'waitlisted') },
      { title: 'Session Waitlist', records: rows.filter((record): boolean => !!record.value.standalone && record.value.membership === 'waitlisted') },
      { title: 'Excluded ' + this.childPlural, records: rows.filter((record): boolean => !record.value.standalone && record.value.subjectKey !== 'parent' && record.value.membership === 'excluded') }
    ];
    return <div><h3>Waitlist And Child Admission</h3>
      <p>Overall and standalone session waitlists retain automatic promotion when existing booking workflows release seats.
        No manual overall/session promotion or queue reordering is provided. Ask an organizer to sync after changes.
        Child-only admission requires an available child seat and child-management permission; it never enrolls siblings or the overall cohort.</p>
      {groups.map((group): React.ReactNode => <section key={group.title}>
        <h4>{group.title + ' (' + group.records.length + ' Synced Records)'}</h4>
        {!group.records.length ? <p>No synced records match this group.</p> : <div className={styles.tableWrap}>
          <table className={styles.table}><thead><tr><th scope="col">Person</th><th scope="col">{this.props.singular + ' / Session'}</th>
            <th scope="col">Schedule</th><th scope="col">Action</th></tr></thead>
            <tbody>{group.records.map((record): React.ReactNode => {
              var row = record.value;
              var child = !row.standalone && row.subjectKey !== 'parent';
              var canAdmit = child && (row.childManagement || row.ownerIds[0] === this.props.user.id);
              return <tr key={record.Id}><th scope="row">{row.person.title}</th><td>{row.eventTitle}</td><td>{this.recordSchedule(row)}</td>
                <td>{canAdmit ? this.command('Admit To This Child Only', 'Add', (): void => this.perform(async (): Promise<void> => {
                  await this.service.admitChild(record); await this.load();
                }, 'Admitted to this child only. Overall and sibling enrollment were not changed.'))
                  : child ? 'Child Management Is Not Enabled For This Owner' : 'Automatic Promotion'}</td></tr>;
            })}</tbody>
          </table>
        </div>}
      </section>)}
    </div>;
  }
  private renderOwnerCohort(rows: IPlanningRecord<IParticipation>[]): React.ReactNode {
    var overall = rows.filter((record): boolean => record.value.subjectKey === 'parent');
    return <div><h3>Overall Cohort</h3>
      <p>Cohort membership is separate from attendance and completion. Use Attendance for person-by-person outcomes, or Waitlist for admission.</p>
      {!!overall.length && <div><h4>Overall Cohort Additions</h4>{this.props.peoplePicker}
        <p>Select people, then add them using an overall record below. Existing capacity/waitlist rules apply.
          An organizer must sync new private child records after changes.</p></div>}
      {!overall.length && this.state.loaded && <p>No authorized overall cohort records match this view.
        A sub-event or standalone owner can use Attendance and Waitlist without managing an overall cohort.</p>}
      {overall.map((record): React.ReactNode => <article className={styles.card} key={record.Id}>
        <h4>{record.value.person.title + ' - ' + record.value.eventTitle}</h4><p>{this.membershipCaption(record.value)}</p>
        <div className={styles.actions}>
          {this.command('Add Selected People To This Overall ' + this.props.singular, 'AddFriend',
            (): void => this.perform(async (): Promise<void> => { await this.service.addOverallAttendees(record, this.props.selectedPeople); await this.load(); },
              'Overall bookings saved. An organizer must sync private child records.'))}
          {['confirmed', 'waitlisted'].indexOf(record.value.membership) >= 0 && this.command('Remove This Overall Attendee', 'Cancel',
            (): void => this.perform(async (): Promise<void> => { await this.service.removeOverallAttendee(record); await this.load(); },
              'Overall booking removed. An organizer must sync private child records; completion history is retained.'))}
        </div>
        {this.renderCorrectionHistory(record.value)}
      </article>)}
    </div>;
  }
  private renderRecords(): React.ReactNode {
    var rows = this.filteredRecords();
    var runKeys: string[] = []; var people: IUserInfo[] = [];
    var authorized = this.authorizedRecords();
    authorized.forEach((record): void => {
      if (runKeys.indexOf(record.value.runKey) < 0) { runKeys.push(record.value.runKey); }
      if (!people.some((person): boolean => person.id === record.value.person.id)) { people.push(record.value.person); }
    });
    var eventOptions: { value: string; label: string }[] = [];
    this.state.ownedEvents.forEach((event): void => { eventOptions.push({ value: String(event.Id), label: event.Title }); });
    authorized.forEach((record): void => {
      if (!eventOptions.some((option): boolean => option.value === String(record.value.eventId))) {
        eventOptions.push({ value: String(record.value.eventId), label: record.value.eventTitle });
      }
    });
    return <div>
      <h3>{this.props.ownerOnly ? 'Attendance And Participant Status' : 'Attendance And Transcripts'}</h3>
      <p>Booking, verified attendance and confirmed completion are separate. Child-only admission does not grant overall or sibling membership.
        Pending notification intents persist with outcome changes; organizers publish/reconcile them to Notification Events.</p>
      <div className={styles.grid}>
        {this.props.ownerOnly && this.select(this.props.singular, this.state.recordEvent,
          [{ value: '', label: 'All Owned ' + this.props.plural }].concat(eventOptions),
          (value): void => this.setState({ recordEvent: value }))}
        {this.select('Overall Occurrence', this.state.transcriptRun, [{ value: '', label: 'All Authorized Occurrences' }].concat(
          runKeys.map((key): { value: string; label: string } => ({ value: key, label: key }))), (value): void => this.setState({ transcriptRun: value }))}
        {this.select('Person', this.state.transcriptPerson, [{ value: '', label: 'All Authorized People' }].concat(
          people.map((person): { value: string; label: string } => ({ value: String(person.id), label: person.title }))),
          (value): void => this.setState({ transcriptPerson: value }))}
      </div>
      {this.props.ownerOnly && <div>
        <p>Only your assigned events and sub-events are shown. Event Owner Group membership and native SharePoint permissions are required.
          An organizer must sync rosters after new bookings before attendance records appear.</p>
        {this.state.ownedEvents.filter((event): boolean => !this.state.recordEvent || String(event.Id) === this.state.recordEvent)
          .map((event): React.ReactNode => <article className={styles.card} key={event.Id}>
            <h4>{event.Title}</h4><p>{event.ERStatus + ' | ' + (event.ERTiming === 'anytime' ? 'Anytime' : 'Scheduled')}</p>
          </article>)}
      </div>}
      <div className={styles.actions}>
        {this.command('Export Transcript CSV', 'Download', (): void => this.download('Transcript.csv', planningCsv(this.transcriptRows(rows))))}
        {this.command('Print / Save Transcript As PDF', 'Print', (): void => this.printTranscript(rows))}
        {this.props.organizer && this.command('Publish Pending Notifications', 'Flow', (): void => this.perform(async (): Promise<void> => {
          var count = await this.service.publishPendingActions(); await this.load();
          this.setState({ message: count + ' Durable Notification Actions Reconciled' });
        }))}
        {this.props.organizer && this.command('Sync Overall Rosters', 'Sync', (): void => this.perform(async (): Promise<void> => {
          var warnings = await this.service.syncOverallRosters(); await this.load();
          if (warnings.length) { throw new Error('Roster sync needs decisions: ' + warnings.join(' ')); }
        }, 'Overall rosters synchronized. Child-local exceptions and completion history were retained.'))}
      </div>
      {(this.props.organizer || this.state.ownerRole) && <div>
        <h4>Overall Cohort Additions</h4>
        {this.props.peoplePicker}
        <p>Use an overall record below to add the selected people. Native permissions still apply; an organizer must sync new private child records.</p>
      </div>}
      <p>{'Visible People: ' + rows.filter((record, index): boolean => rows.map((item): number => item.value.person.id).indexOf(record.value.person.id) === index).length
        + ' | Visible Person/' + this.childSingular + ' Records: ' + rows.filter((record): boolean => record.value.subjectKey !== 'parent').length
        + ' | Confirmed Completed ' + this.childPlural + ': ' + rows.filter((record): boolean => record.value.subjectKey !== 'parent' && record.value.completed).length}</p>
      {!rows.length && this.state.loaded && <p>No participation records match this authorized view.</p>}
      {rows.map((record): React.ReactNode => {
        var row = record.value;
        var canEdit = this.props.organizer || this.state.ownerRole && row.ownerIds.indexOf(this.props.user.id) >= 0;
        var canManageChild = !row.standalone && (this.props.organizer || row.childManagement || row.ownerIds[0] === this.props.user.id);
        return <article className={styles.card} key={record.Id}>
          <h4>{row.person.title + ' - ' + row.eventTitle}</h4>
          {this.props.ownerOnly && <p>{row.scheduled.map((segment): string =>
            new Date(segment.start).toLocaleString() + ' - ' + new Date(segment.end).toLocaleString()).join('; ')}</p>}
          <p>{row.planTitle + ' | Revision ' + row.revision + ' | ' + row.membership + ' | '
            + (row.subjectKey === 'parent' ? 'Overall Cohort Record; See ' + this.childSingular + ' Outcomes'
              : row.attendance + ' | ' + (row.completed ? 'Completed ' + row.completedOn : 'Not Completed'))}</p>
          <p>{row.pendingActions.length + ' Pending Notification Actions'}</p>
          {canEdit && row.subjectKey === 'parent' && <div className={styles.actions}>
            {this.command('Add Selected People To This Overall ' + this.props.singular, 'AddFriend',
              (): void => this.perform(async (): Promise<void> => { await this.service.addOverallAttendees(record, this.props.selectedPeople); },
                'Overall bookings saved. An organizer must sync private child records.'))}
            {['confirmed', 'waitlisted'].indexOf(row.membership) >= 0
              && this.command('Remove This Overall Attendee', 'Cancel', (): void => this.perform(async (): Promise<void> => {
                await this.service.removeOverallAttendee(record);
              }, 'Overall booking removed. An organizer must sync child membership; completion history is retained.'))}
          </div>}
          {row.subjectKey === 'parent' && row.person.id === this.props.user.id && row.allowUnregister
            && ['confirmed', 'waitlisted'].indexOf(row.membership) >= 0
            && this.command('Unregister From Overall ' + this.props.singular, 'Cancel', (): void => this.perform(async (): Promise<void> => {
              await this.service.unregister(record);
            }, 'Overall booking cancelled. An organizer must sync private child records; completed history will be retained.'))}
          {canEdit && row.membership === 'releasing' && this.command('Finish Child Seat Release', 'Refresh',
            (): void => this.perform(async (): Promise<void> => { await this.service.finishChildRelease(record); await this.load(); }))}
          {canEdit && row.subjectKey !== 'parent' && <div className={styles.grid}>
            {this.select('Attendance ' + record.Id, row.attendance,
              attendanceStates.map((status): { value: string; label: string } => ({ value: status, label: status })),
              (value): void => this.editParticipation(record.Id, { attendance: value as AttendanceState }))}
            {this.checkbox('Completed ' + record.Id, row.completed, (value): void => this.editParticipation(record.Id, { completed: value }))}
            {this.input('Completion Date ' + record.Id, row.completedOn.slice(0, 10),
              (value): void => this.editParticipation(record.Id, { completedOn: value }), 'date')}
            {this.command('Save Attendance / Completion', 'Save', (): void => this.perform(async (): Promise<void> => {
              await this.service.updateOutcome(record, row.attendance, row.completed, row.completedOn, false); await this.load();
            }, 'Outcome saved. Notification intent is durable and pending publication.'))}
            {canManageChild && ['confirmed', 'childOnly'].indexOf(row.membership) >= 0
              && this.command('Exclude From This Child / Release Seat', 'Cancel', (): void => this.perform(async (): Promise<void> => {
                await this.service.updateOutcome(record, row.attendance, row.completed, row.completedOn, true); await this.load();
              }, 'Excluded from this child only. Overall and sibling enrollment were not changed.'))}
            {canManageChild && ['waitlisted', 'excluded'].indexOf(row.membership) >= 0
              && this.command('Admit To This Child Only', 'Add', (): void => this.perform(async (): Promise<void> => {
                await this.service.admitChild(record); await this.load();
              }, 'Admitted to this child only. Overall and sibling enrollment were not changed.'))}
          </div>}
          {this.renderCorrectionHistory(row)}
        </article>;
      })}
    </div>;
  }
  private editParticipation(id: number, update: Partial<IParticipation>): void {
    this.setState({ participation: this.state.participation.map((record): IPlanningRecord<IParticipation> =>
      record.Id === id ? { ...record, value: { ...record.value, ...update } } : record) });
  }
  private transcriptRows(records: IPlanningRecord<IParticipation>[]): string[][] {
    return [['Overall Occurrence', 'Plan', 'Plan Revision', this.props.singular, 'Person', 'Person ID', 'Membership',
      'Attendance', 'Completed', 'Completion Date', 'Planned Instructional Minutes', 'Scheduled Segments UTC']].concat(records.map((record): string[] => {
        var row = record.value;
        return [row.runKey, row.planTitle, String(row.revision), row.eventTitle, row.person.title, String(row.person.id),
          row.membership, row.subjectKey === 'parent' ? 'See ' + this.childSingular + ' Outcomes' : row.attendance,
          row.subjectKey === 'parent' ? 'Not Applicable' : row.completed ? 'Yes' : 'No',
          row.completedOn, String(row.minutes), JSON.stringify(row.scheduled)];
      }));
  }
  private download(name: string, text: string): void {
    var url = URL.createObjectURL(new Blob([text], { type: 'text/csv;charset=utf-8' }));
    var link = document.createElement('a'); link.href = url; link.download = name;
    document.body.appendChild(link); link.click(); document.body.removeChild(link);
    window.setTimeout((): void => URL.revokeObjectURL(url), 1000);
  }
  private printTranscript(records: IPlanningRecord<IParticipation>[]): void {
    var popup = window.open('', '_blank');
    if (!popup) { this.setState({ error: 'Allow popups to open the printable transcript.' }); return; }
    popup.opener = undefined;
    var heading = popup.document.createElement('h1'); heading.textContent = this.props.singular + ' Transcript'; popup.document.body.appendChild(heading);
    var note = popup.document.createElement('p');
    note.textContent = 'Generated ' + new Date().toISOString() + '. Booking is not attendance or completion. Use Print / Save As PDF for a human-readable copy.';
    popup.document.body.appendChild(note);
    var printStyle = popup.document.createElement('style');
    printStyle.textContent = '@page { margin: 16mm; } body { font: 12pt Arial, sans-serif; } '
      + 'h1 { font-size: 20pt; } h2 { font-size: 14pt; } section { page-break-inside: avoid; border-top: 1px solid #888; margin-top: 16px; }';
    popup.document.head.appendChild(printStyle);
    records.forEach((record): void => {
      var row = record.value;
      var section = popup.document.createElement('section');
      var title = popup.document.createElement('h2'); title.textContent = row.person.title + ' - ' + row.eventTitle; section.appendChild(title);
      var context = popup.document.createElement('p');
      context.textContent = row.planTitle + ' | Revision ' + row.revision + ' | Occurrence ' + row.runKey + ' | Membership: ' + row.membership;
      section.appendChild(context);
      var outcome = popup.document.createElement('p');
      outcome.textContent = row.subjectKey === 'parent' ? 'Overall cohort record. Verified outcomes are listed under each ' + this.childSingular + '.'
        : 'Attendance: ' + row.attendance + ' | Completed: ' + (row.completed ? 'Yes, ' + row.completedOn : 'No')
          + ' | Planned Instructional Minutes: ' + row.minutes;
      section.appendChild(outcome);
      var schedule = popup.document.createElement('ul');
      row.scheduled.forEach((segment): void => {
        var item = popup.document.createElement('li');
        item.textContent = new Date(segment.start).toLocaleString('en-US', { timeZone: 'UTC' }) + ' - '
          + new Date(segment.end).toLocaleString('en-US', { timeZone: 'UTC' }) + ' (UTC)';
        schedule.appendChild(item);
      });
      section.appendChild(schedule); popup.document.body.appendChild(section);
    });
    popup.focus(); popup.print();
  }
}

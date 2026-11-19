import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerAccess, AccessPrincipal, AccessCandidate, ManagerAccessPlan, HostingPage } from '../managerAccess';
import { ManagerGroups, ManagerGroupsReview as GroupsReview, ManagerGroupsResult } from '../ManagerGroups';
import { ManagerGroupsReview } from './ManagerGroupsReview';

export interface IManagerAccessPaneProps {
  access: ManagerAccess; principals: AccessPrincipal[]; restrictPage: boolean; hostingPage?: HostingPage;
  disabled: boolean; connected: boolean; buttonDisplayMode: string;
  onChange: (principals: AccessPrincipal[], restrictPage: boolean) => void;
  run: (action: () => Promise<void>, refresh?: boolean) => Promise<void>;
  initialize: () => Promise<void>;
  storageOnly?: boolean;
  help?: string;
  groups?: ManagerGroups; groupMappings?: { [kind: string]: number };
  onGroupsInitialized?: (result: ManagerGroupsResult) => void;
}
export interface IAccessPaneState {
  query: string; results: AccessCandidate[]; searched: boolean; busy: boolean; error: string; status: string; reviewed: boolean; plan?: ManagerAccessPlan;
  groupReview?: GroupsReview; groupMappings?: { [kind: string]: number };
}

export class ManagerAccessPane extends React.Component<IManagerAccessPaneProps, IAccessPaneState> {
  private mounted: boolean = false;
  private reviewSettings: string;
  public constructor(props: IManagerAccessPaneProps) {
    super(props);
    this.state = { query: '', results: [], searched: false, busy: false, error: '', status: '', reviewed: false };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: IManagerAccessPaneProps): void {
    if (JSON.stringify(next.principals) !== JSON.stringify(this.props.principals) || next.restrictPage !== this.props.restrictPage) {
      this.setState({ plan: undefined, reviewed: false, status: '' });
    }
  }
  private async work(action: () => Promise<void>, refresh: boolean = false): Promise<void> {
    if (this.props.disabled || this.state.busy) { this.setState({ error: strings.SetupBlocked }); return; }
    this.setState({ busy: true, error: '', status: '' });
    try { await this.props.run(action, refresh); } catch (error) {
      console.error('[ManagerAccessPane]', error);
      if (this.mounted) { this.setState({ error: error.message || String(error), plan: undefined, reviewed: false }); }
    } finally { if (this.mounted) { this.setState({ busy: false }); } }
  }
  public preview(mode: 'initialize' | 'storage'): Promise<void> {
    return this.work(async () => {
      const settings = JSON.stringify([this.props.principals, this.props.restrictPage, this.props.hostingPage]);
      if (this.props.restrictPage && !this.props.hostingPage) { throw new Error(strings.AccessPageUnavailable); }
      const plan = await this.props.access.preview(mode, this.props.principals, this.props.restrictPage ? this.props.hostingPage : undefined);
      const groupReview = mode === 'initialize' && !plan.schemaRepairOnly && this.props.groups ?
        await this.props.groups.preview(this.state.groupMappings || this.props.groupMappings || {}) : undefined;
      if (settings !== JSON.stringify([this.props.principals, this.props.restrictPage, this.props.hostingPage])) { throw new Error(strings.AccessSettingsChanged); }
      this.reviewSettings = settings;
      if (this.mounted) { this.setState({ plan, groupReview, reviewed: false }); }
    });
  }
  private apply(): Promise<void> {
    let plan = this.state.plan;
    return this.work(async () => {
      if (!plan || !this.state.reviewed) { throw new Error(strings.AccessConfirmRequired); }
      if (this.reviewSettings !== JSON.stringify([this.props.principals, this.props.restrictPage, this.props.hostingPage])) { throw new Error(strings.AccessSettingsChanged); }
      if (plan.mode === 'initialize') {
        await this.props.access.beforeInitialization(plan);
        if (plan.schemaRepairOnly) {
          await this.props.initialize();
          if (this.mounted) {
            this.setState({ plan: undefined, groupReview: undefined, reviewed: false, status: strings.AccessSchemaRepaired });
          }
          return;
        }
        if (this.props.groups) {
          const groups = await this.props.groups.apply(this.state.groupReview);
          plan = await this.props.access.includeInitializedGroup(plan, groups.managers);
          await this.props.access.beforeInitialization(plan);
          await this.props.initialize();
          await this.props.access.apply(plan);
          if (this.props.onGroupsInitialized) { this.props.onGroupsInitialized(groups); }
          if (this.mounted) { this.setState({ plan: undefined, groupReview: undefined, reviewed: false, status: strings.AccessApplied }); }
          return;
        }
        await this.props.initialize();
      }
      await this.props.access.apply(plan);
      if (this.mounted) { this.setState({ plan: undefined, reviewed: false, status: strings.AccessApplied }); }
    }, true);
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false, accessibleLabel?: string): JSX.Element {
    const mode = this.props.buttonDisplayMode || 'text';
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={accessibleLabel || label} aria-label={accessibleLabel || label} disabled={disabled || this.props.disabled || this.state.busy} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private identity(title: string, loginName: string, kind: 'user' | 'group'): JSX.Element {
    return <div className="sim-access-identity">
      <strong className="sim-access-name" title={title}>{title}</strong>
      <span className="sim-access-kind">{kind === 'group' ? strings.AccessSiteGroup : strings.AccessAccount}</span>
      <details className="sim-access-identity-details"><summary>{strings.AccessDetails}</summary>
        <p>{title}</p>{loginName !== title && <p><code>{loginName}</code></p>}
      </details>
    </div>;
  }
  private proposedGrants(plan: ManagerAccessPlan, page: boolean): JSX.Element {
    const others = plan.principals.filter(value => value.id !== plan.administrator.id);
    return <div>
      <ul className="sim-access-grants">
        <li><span>{plan.administrator.title}</span><strong>{plan.roles.full.Name}</strong><small>{strings.AccessRetained}</small></li>
        {others.map(value => <li key={value.id}><span>{value.title}</span><strong>{(plan.fullPrincipalIds || []).indexOf(value.id) >= 0 ?
          plan.roles.full.Name : page ? plan.roles.read.Name : plan.roles.edit.Name}</strong></li>)}
        {this.state.groupReview && this.state.groupReview.groups.filter(group => group.kind === 'managers' &&
          (!group.group || !plan.principals.some(value => value.id === group.group.Id))).map(group =>
          <li key="automatic-managers"><span>{group.group ? group.group.Title : group.name}</span><strong>{page ? plan.roles.read.Name : plan.roles.edit.Name}</strong></li>)}
      </ul>
      {!others.length && <p>{strings.AccessNoOthers}</p>}
    </div>;
  }
  public render(): JSX.Element {
    const plan = this.state.plan;
    return <div className="sim-manager sim-access-pane">
      <p>{this.props.help || strings.AccessHelp}</p>
      <div role="alert">{this.state.error && <p className="sim-error">{this.state.error}</p>}</div>
      <p role="status">{this.state.status}</p>
      {this.state.groupReview && <ManagerGroupsReview review={this.state.groupReview} disabled={this.props.disabled || this.state.busy}
        onMapping={(kind, id) => {
          const groupMappings = { ...(this.state.groupMappings || this.props.groupMappings || {}) };
          if (id) { groupMappings[kind] = id; } else { delete groupMappings[kind]; }
          this.setState({ groupMappings, reviewed: false }, () => this.preview('initialize'));
        }} />}
      <details open={!this.props.groups}><summary>{strings.GroupsAdvancedPrincipals}</summary>
      <fieldset disabled={this.props.disabled || this.state.busy}>
        <legend>{strings.AccessPrincipals}</legend>
        <label className="sim-input">{strings.AccessSearch}<input type="search" value={this.state.query}
          maxLength={200} onChange={event => this.setState({ query: event.currentTarget.value })} /></label>
        {this.button(strings.AccessFind, 'Search', () => this.work(async () => {
          const results = await this.props.access.search(this.state.query);
          if (this.mounted) { this.setState({ results, searched: true, status: results.length ? '' : strings.AccessNoMatches }); }
        }))}
        <p>{strings.AccessSearchHelp}</p>
        <div className="sim-access-picker-group sim-access-matches" role="group" aria-label={strings.AccessResults}>
          <h4>{strings.AccessResults} ({this.state.results.length})</h4>
          {!this.state.results.length && <p>{this.state.searched ? strings.AccessNoMatches : strings.AccessSearchEmpty}</p>}
          <ul className="sim-access-results">{this.state.results.map((candidate, index) => {
            const selected = this.props.principals.some(principal => principal.kind === candidate.kind &&
              (candidate.id === principal.id || principal.loginName.toLowerCase() === candidate.key.toLowerCase()));
            return <li key={candidate.kind + ':' + candidate.key}>
              {this.identity(candidate.title, candidate.key, candidate.kind)}
              {this.button(selected ? strings.AccessAdded : strings.AccessAdd, 'Add', () => this.work(async () => {
                const value = await this.props.access.resolve(this.state.results[index]);
                if (this.props.principals.some(principal => principal.id === value.id)) { throw new Error(strings.AccessAlreadySelected); }
                this.props.onChange(this.props.principals.concat([value]), this.props.restrictPage);
              }), selected, (selected ? strings.AccessAdded : strings.AccessAdd) + ': ' + candidate.title)}
            </li>;
          })}</ul>
        </div>
        <div className="sim-access-picker-group sim-access-chosen" role="group" aria-label={strings.AccessSelected}>
          <h4>{strings.AccessSelected} ({this.props.principals.length})</h4>
          {!this.props.principals.length && <p>{strings.AccessSelectedEmpty}</p>}
          <ul className="sim-access-selected">{this.props.principals.map(principal => <li key={principal.kind + ':' + principal.id}>
            {this.identity(principal.title, principal.loginName, principal.kind)}
            {this.button(strings.AccessRemove, 'Delete', () => {
              this.props.onChange(this.props.principals.filter(value => value.id !== principal.id), this.props.restrictPage);
            }, false, strings.AccessRemove + ': ' + principal.title)}
          </li>)}</ul>
        </div>
        <p>{strings.AccessCallerHelp}</p>
        <label className="sim-check"><input type="checkbox" checked={this.props.restrictPage} aria-checked={this.props.restrictPage}
          disabled={!this.props.hostingPage && !this.props.restrictPage}
          onChange={event => this.props.onChange(this.props.principals, event.currentTarget.checked)} />{strings.AccessRestrictPage}</label>
        <p>{this.props.hostingPage ? strings.AccessPageHelp : strings.AccessPageUnavailable}</p>
        {!this.props.storageOnly && this.button(strings.Initialize, 'Settings', () => this.preview('initialize'))}
        {this.button(strings.AccessReview, 'Permissions', () => this.preview('storage'), !this.props.connected)}
      </fieldset></details>
      {plan && <section className="sim-access-review" aria-label={strings.AccessPreview}>
        <h3>{strings.AccessPreview}</h3>
        <p>{plan.schemaRepairOnly ? strings.AccessSchemaReviewHelp : strings.AccessReviewHelp}</p>
        {plan.schemaRepairOnly && <p className="sim-warning" role="status">{strings.AccessSchemaRepairOnly}</p>}
        {plan.schemaRepairOnly && <ul>{plan.scopes.filter(scope => !!scope.missingFields).map(scope =>
          <li key={scope.title}>{scope.title}: {scope.missingFields.join(', ')}</li>)}</ul>}
        {!plan.schemaRepairOnly && <div className="sim-access-proposed" role="group" aria-label={strings.AccessProposed}>
          <h4>{strings.AccessProposed}</h4>
          <h5>{strings.AccessStorage}</h5>
          <ul className="sim-access-targets">{plan.scopes.filter(scope => !scope.page).map(scope => <li key={scope.title}>{scope.title}</li>)}</ul>
          {!plan.fullPrincipalIds && this.proposedGrants(plan, false)}
          {plan.fullPrincipalIds && plan.scopes.filter(scope => !scope.page).map(scope => <div key={scope.title}>
            <h5>{scope.title}</h5><p>{plan.administrator.title}: {plan.roles.full.Name} ({strings.AccessRetained})</p>
            <ul>{plan.principals.filter(principal => principal.id !== plan.administrator.id).map(principal => <li key={principal.id}>{principal.title}: {
              principal.id === plan.administrator.id || plan.fullPrincipalIds.indexOf(principal.id) >= 0 ?
                plan.roles.full.Name : (scope.editRole || plan.roles.edit).Name}</li>)}</ul>
          </div>)}
          {plan.principals.some(value => value.id === plan.administrator.id) && <p className="sim-access-self-note">{strings.AccessSelfSelected}</p>}
          {plan.page && <div className="sim-access-page-proposal">
            <h5>{strings.AccessPage}</h5><p>{plan.page.url}</p>{this.proposedGrants(plan, true)}
          </div>}
          <p>{strings.AccessAdminsRetain}</p>
        </div>}
        {!plan.schemaRepairOnly && <p className="sim-warning">{strings.AccessChildCount}: {plan.scopes.reduce((total, scope) => total + scope.children.length, 0)}</p>}
        <details className="sim-access-current"><summary>{strings.AccessCurrent} ({plan.scopes.length})</summary>
          <p>{strings.AccessCurrentHelp}</p>
          {plan.scopes.map(scope => <details className="sim-access-current-scope" key={scope.title}>
            <summary>{scope.title}</summary>
            <p>{scope.id ? scope.unique ? strings.AccessUnique : strings.AccessInherited : strings.AccessNewStorage}</p>
            {!!scope.children.length && <p>{strings.AccessChildCount}: {scope.children.length}</p>}
            <ul>{scope.assignments.map(assignment => <li key={assignment.id}>
              {assignment.title}: {assignment.roles.map(role => role.title).join(', ')}
            </li>)}</ul>
          </details>)}
        </details>
        {!plan.schemaRepairOnly && <details className="sim-access-change-details"><summary>{strings.AccessChangeDetails}</summary><p>{strings.AccessWarning}</p></details>}
        <label className="sim-check"><input type="checkbox" checked={this.state.reviewed} aria-checked={this.state.reviewed} disabled={this.props.disabled || this.state.busy}
          onChange={event => this.setState({ reviewed: event.currentTarget.checked })} />{plan.schemaRepairOnly ? strings.AccessSchemaConfirm : strings.AccessConfirm}</label>
        {this.button(plan.schemaRepairOnly ? strings.AccessRepairFields : plan.mode === 'initialize' ? strings.AccessInitialize : strings.AccessApply, 'Lock', () => this.apply(),
          !this.state.reviewed || !!(this.state.groupReview && this.state.groupReview.blockers.length))}
      </section>}
    </div>;
  }
}

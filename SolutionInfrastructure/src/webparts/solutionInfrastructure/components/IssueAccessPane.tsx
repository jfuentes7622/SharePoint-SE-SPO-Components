import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { IssueStore, IssueSetupPlan } from '../IssueStore';
import { AccessPrincipal, HostingPage, ManagerAccess } from '../managerAccess';
import { ManagerAccessPane } from './ManagerAccessPane';
import { ManagerGroups, ManagerGroupsReview as GroupsReview, ManagerGroupsResult } from '../ManagerGroups';
import { ManagerGroupsReview } from './ManagerGroupsReview';
export interface IIssueAccessProps {
  store: IssueStore; operators: AccessPrincipal[]; reporters: AccessPrincipal[]; restrictPage: boolean; hostingPage?: HostingPage;
  disabled: boolean; buttonDisplayMode: string; onChange: (principals: AccessPrincipal[], restrictPage: boolean) => void;
  groups?: ManagerGroups; groupMappings?: { [kind: string]: number }; onGroupsInitialized?: (result: ManagerGroupsResult) => void;
}
export interface IIssueAccessState {
  busy: boolean; ready: boolean; error: string; status: string; setup?: IssueSetupPlan; acknowledged: boolean;
  groupReview?: GroupsReview; groupMappings?: { [kind: string]: number };
}
export class IssueAccessPane extends React.Component<IIssueAccessProps, IIssueAccessState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private access: ManagerAccess;
  public constructor(props: IIssueAccessProps) {
    super(props); this.state = { busy: false, ready: false, error: '', status: '', acknowledged: false };
    this.access = props.store.access(props.operators);
  }
  public componentDidMount(): void { this.mounted = true; this.run(async () => { await this.connect(); }); }
  public componentWillUnmount(): void { this.mounted = false; }
  private async connect(): Promise<void> {
    const ready = await this.props.store.connect(); if (this.mounted) { this.setState({ ready }); }
  }
  private async run(action: () => Promise<void>, refresh: boolean = false): Promise<void> {
    if (this.props.disabled || this.working) { throw new Error(strings.SetupBlocked); }
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    try { await action(); if (refresh) { await this.connect(); } } catch (error) {
      console.error('[IssueAccessPane]', error);
      if (this.mounted) { this.setState({ error: error.message || String(error), setup: undefined, acknowledged: false }); }
    } finally { this.working = false; if (this.mounted) { this.setState({ busy: false }); } }
  }
  private button(label: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')} title={label} aria-label={label}
      disabled={disabled || this.props.disabled || this.state.busy} onClick={action}>{mode === 'text' ? label :
        <span className="gc-command-content"><i className="ms-Icon ms-Icon--Permissions" aria-hidden="true" /><span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}</button>;
  }
  public render(): JSX.Element {
    return <div className="sim-manager sim-access-pane">
      <p>{strings.IssuesSecurityHelp}</p>
      <p>{strings.IssuesOperators}: {this.props.operators.map(principal => principal.title).join(', ') || strings.IssuesApplyingAdmin}</p>
      <div role="alert">{this.state.error && <p className="sim-error">{this.state.error}</p>}</div><p role="status">{this.state.status}</p>
      {this.button(strings.IssuesSetupReview, () => this.run(async () => {
        const setup = await this.props.store.previewSetup();
        const groupReview = this.props.groups ? await this.props.groups.preview(this.state.groupMappings || this.props.groupMappings || {}) : undefined;
        if (this.mounted) { this.setState({ setup, groupReview, acknowledged: false }); }
      }))}
      {this.state.groupReview && <ManagerGroupsReview review={this.state.groupReview} disabled={this.state.busy || this.props.disabled}
        onMapping={(kind, id) => {
          const groupMappings = { ...(this.state.groupMappings || this.props.groupMappings || {}) };
          if (id) { groupMappings[kind] = id; } else { delete groupMappings[kind]; }
          this.setState({ groupMappings, acknowledged: false }, () => this.run(async () => {
            const groupReview = await this.props.groups.preview(groupMappings);
            if (this.mounted) { this.setState({ groupReview }); }
          }));
        }} />}
      {this.state.setup && <section><h4>{strings.IssuesSetupReview}</h4><ul>{this.state.setup.descriptions.map(description => <li key={description}>{description}</li>)}</ul>
        <label className="sim-check"><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged} disabled={this.state.busy || this.props.disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.AccessConfirm}</label>
        {this.button(strings.IssuesSetupApply, () => this.run(async () => {
          if (!this.state.acknowledged || !this.state.setup) { throw new Error(strings.AccessConfirmRequired); }
          if (this.props.groups) { await this.props.store.verifySetup(this.state.setup); }
          const groups = this.props.groups ? await this.props.groups.apply(this.state.groupReview) : undefined;
          await this.props.store.initialize(this.state.setup);
          if (groups && this.props.onGroupsInitialized) { this.props.onGroupsInitialized(groups); }
          if (this.mounted) { this.setState({ setup: undefined, acknowledged: false, status: strings.IssuesSetupDone }); }
        }, true), !this.state.acknowledged || !!(this.state.groupReview && this.state.groupReview.blockers.length))}
      </section>}
      <ManagerAccessPane access={this.access} principals={this.props.reporters} restrictPage={this.props.restrictPage}
        hostingPage={this.props.hostingPage} disabled={this.props.disabled || this.state.busy} connected={this.state.ready}
        buttonDisplayMode={this.props.buttonDisplayMode} storageOnly={true} help={strings.IssuesGrantHelp}
        onChange={this.props.onChange} run={(action, refresh) => this.run(action, refresh)}
        initialize={() => Promise.reject(new Error('Review the separate issue storage setup first.'))} />
    </div>;
  }
}

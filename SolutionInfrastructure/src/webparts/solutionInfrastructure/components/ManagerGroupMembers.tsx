import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerGroups, ManagerGroupKind, ManagerGroupMember } from '../ManagerGroups';
import { AccessPrincipal, AccessCandidate } from '../managerAccess';
export interface IManagerGroupMembersProps {
  groups: ManagerGroups; kind: ManagerGroupKind; selected?: AccessPrincipal; disabled: boolean;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IManagerGroupMembersState {
  principal?: AccessPrincipal; members: ManagerGroupMember[]; results: AccessCandidate[]; query: string;
  busy: boolean; error: string; status: string; removeId?: number;
}
export class ManagerGroupMembers extends React.Component<IManagerGroupMembersProps, IManagerGroupMembersState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IManagerGroupMembersProps) {
    super(props); this.state = { members: [], results: [], query: '', busy: false, error: '', status: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.work(() => this.refresh()); }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentDidUpdate(previous: IManagerGroupMembersProps): void {
    if (previous.disabled && !this.props.disabled) { this.work(() => this.refresh()); }
  }
  private async refresh(): Promise<void> {
    const result = await this.props.groups.group(this.props.kind, this.props.selected);
    if (this.mounted) { this.setState({ principal: result ? result.principal : undefined, members: result ? result.members : [], removeId: undefined }); }
  }
  private async work(action: () => Promise<void>): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true;
    this.setState({ busy: true, error: '', status: '' });
    try { await action(); } catch (error) {
      console.error('[ManagerGroupMembers]', error);
      if (this.mounted) { this.setState({ error: error.message || String(error) }); }
    } finally { this.working = false; if (this.mounted) { this.setState({ busy: false }); } }
  }
  public render(): JSX.Element {
    const group = this.state.principal;
    const button = (label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element =>
      this.props.renderButton(label, icon, action, disabled || this.props.disabled || this.state.busy);
    return <section className="sim-access-picker-group">
      <h4>{this.props.kind === 'managers' ? strings.GroupsManagers : strings.GroupsReporters}</h4>
      <p>{strings.GroupsMembershipHelp}</p>
      <div role="alert">{this.state.error && <p className="sim-error">{this.state.error}</p>}</div><p role="status">{this.state.status}</p>
      {button(strings.GroupsRefresh, 'Refresh', () => this.work(() => this.refresh()))}
      {!group ? <p>{strings.GroupsInitializeFirst}</p> : <div>
        <p><strong>{group.title}</strong></p>
        <ul>{this.state.members.map(member => <li key={member.Id}>
          <span>{member.Title}</span>
          {button(strings.GroupsRemove + ': ' + member.Title, 'Remove', () => this.setState({ removeId: member.Id }))}
          {this.state.removeId === member.Id && <div>
            <p className="sim-warning">{strings.GroupsRemoveConfirm} {member.Title}</p>
            {button(strings.GroupsConfirmRemove, 'Delete', () => this.work(async () => {
              await this.props.groups.remove(group, member); await this.refresh();
              if (this.mounted) { this.setState({ status: strings.GroupsMembershipVerified }); }
            }))}
            {button(strings.ViewCancel, 'Cancel', () => this.setState({ removeId: undefined }))}
          </div>}
        </li>)}</ul>
        <label className="sim-input">{strings.GroupsSearch}<input type="search" value={this.state.query} maxLength={200}
          disabled={this.props.disabled || this.state.busy} onChange={event => this.setState({ query: event.currentTarget.value, results: [] })} /></label>
        {button(strings.AccessFind, 'Search', () => this.work(async () => {
          const results = await this.props.groups.search(this.state.query);
          if (this.mounted) { this.setState({ results, status: results.length ? '' : strings.AccessNoMatches }); }
        }))}
        <ul>{this.state.results.map(candidate => <li key={candidate.key}>{candidate.title}
          {button(strings.GroupsAdd + ': ' + candidate.title, 'Add', () => this.work(async () => {
            await this.props.groups.add(group, candidate); await this.refresh();
            if (this.mounted) { this.setState({ status: strings.GroupsMembershipVerified }); }
          }), this.state.members.some(member => member.Id === candidate.id || member.LoginName === candidate.key))}
        </li>)}</ul>
      </div>}
    </section>;
  }
}

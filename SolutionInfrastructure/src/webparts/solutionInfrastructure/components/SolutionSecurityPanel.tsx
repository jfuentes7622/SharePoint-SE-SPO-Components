import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, ResourceDefinition, newId } from '../engine';
import { SolutionSecurityDefinition, SolutionSecurityGroup, SolutionPermission, solutionPermissions, scopeSecurityProfile, securityGroupName } from '../solutionSecurity';
import { SolutionSecurityReview, solutionSecurityDifferences } from '../SolutionSecurityStore';
import './Manager.css';

export interface ISolutionSecurityPanelProps {
  groupMappings?: { [id: string]: number };
  solution: SolutionDefinition; review?: SolutionSecurityReview; disabled: boolean;
  destination?: JSX.Element; destinationKey?: string;
  reviewDisabled?: boolean; reviewUnavailableReason?: string;
  loadPrincipals?: () => Promise<{ Id: number; Title: string; PrincipalType: number }[]>;
  onPrivacyChange?: (resourceId: string, policy?: ResourceDefinition['itemPrivacy']) => void;
  onReviewInvalidated?: () => void;
  onChange: (security: SolutionSecurityDefinition) => void;
  onReview: (groupMappings: { [id: string]: number }, folderOwners?: { [id: string]: number }) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface ISolutionSecurityPanelState {
  groupMappings: { [id: string]: number }; folderOwners: { [id: string]: number };
  principals: { Id: number; Title: string; PrincipalType: number }[];
  principalsLoading: boolean; principalError: string;
}
export function SecurityPrivacyReview(props: { review: SolutionSecurityReview }): JSX.Element {
  const review = props.review;
  const readLabel = (value: string): string => value === 'own' ? strings.SecurityReadOwnItems : strings.SecurityReadAllItems;
  const writeLabel = (value: string): string => value === 'own' ? strings.SecurityWriteOwnItems :
    value === 'none' ? strings.SecurityWriteNoItems : strings.SecurityWriteAllItems;
  const permissionLabel = (value: string): string => strings['Security' + value] || value;
  const roleLabel = (id: number): string => {
    const role = review.roles.filter(value => !!value.native && value.native.Id === id)[0];
    return role ? role.native.Name : '#' + id;
  };
  return <div>
    {!!review.scopes.length && <section>
      <h4>{strings.SecurityGrantDifferences}</h4>
      <div className="sim-table-scroll"><table><thead><tr><th>{strings.SecurityScope}</th><th>{strings.SecurityGroup}</th>
        <th>{strings.SecurityCurrent}</th><th>{strings.SecurityDesired}</th><th>{strings.Status}</th></tr></thead>
        <tbody>{solutionSecurityDifferences(review).map((row, index) => <tr key={index}
          className={row.action === 'Add' || row.action === 'Update' || row.action === 'Remove' ? 'sim-warning' : undefined}>
          <td>{row.scope}</td><td>{row.principal}</td><td>{row.current || '-'}</td><td>{row.desired || '-'}</td>
          <td>{strings['SecurityDifference' + row.action]}</td>
        </tr>)}</tbody></table></div>
    </section>}
    {!!(review.itemPrivacy || []).length && <section>
      <h4>{strings.SecurityItemPrivacy}</h4>
      <div className="sim-table-scroll"><table><thead><tr><th>{strings.SecurityScope}</th>
        <th>{strings.SecurityPrivacyCurrent}</th><th>{strings.SecurityPrivacyDesired}</th></tr></thead>
        <tbody>{review.itemPrivacy.map(policy => <tr key={policy.resourceId}>
          <td>{policy.title}</td>
          <td>{policy.current ? readLabel(policy.current.read) + '; ' + writeLabel(policy.current.write) : strings.SecurityPrivacyNotVerified}</td>
          <td>{readLabel(policy.desired.read) + '; ' + writeLabel(policy.desired.write)}</td>
        </tr>)}</tbody>
      </table></div>
    </section>}
    {!!(review.folders || []).length && <section>
      <h4>{strings.SecurityPrivateFolderReview}</h4>
      {review.folders.map(folder => <details key={folder.definition.id} open={true}>
        <summary>{folder.definition.name}</summary>
        <p><code>{folder.url || strings.SecurityPendingResource}</code></p>
        <p>{folder.exists ? strings.SecurityExistingPrivateFolder : strings.SecurityCreatePrivateFolder}</p>
        <h4>{strings.SecurityCurrent}</h4>
        {!folder.evidenceComplete && <p className="sim-warning">{strings.SecurityPrivacyNotVerified}</p>}
        <ul>{folder.current.map(grant => <li key={grant.principalId}>
          {grant.title}: {grant.roleIds.map(roleLabel).join(', ')}
        </li>)}</ul>
        <h4>{strings.SecurityDesired}</h4>
        <ul><li>{review.administrator.title}: {strings.SecurityFullControl}</li>
          <li>{folder.owner ? folder.owner.Title : strings.SecuritySelectFolderOwner}: {permissionLabel(folder.definition.ownerPermission)}</li>
          {folder.definition.reviewerGroupIds.map(id => {
            const group = review.groups.filter(value => value.logicalId === id)[0];
            return <li key={id}>{group ? group.name : id}: {permissionLabel(folder.definition.reviewerPermission)}</li>;
          })}
        </ul>
        <ul className="sim-error">{folder.blockers.map((value, index) => <li key={index}>{value}</li>)}</ul>
        <ul className="sim-warning">{folder.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>
      </details>)}
    </section>}
  </div>;
}
export class SolutionSecurityPanel extends React.Component<ISolutionSecurityPanelProps, ISolutionSecurityPanelState> {
  private mounted: boolean = false;
  private request: number = 0;
  public constructor(props: ISolutionSecurityPanelProps) {
    super(props); this.state = { groupMappings: { ...(props.groupMappings || {}) }, folderOwners: {}, principals: [],
      principalsLoading: false, principalError: '' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; this.request++; }
  public componentWillReceiveProps(next: ISolutionSecurityPanelProps): void {
    if (next.solution.id !== this.props.solution.id || next.destinationKey !== this.props.destinationKey) {
      this.request++;
      this.setState({ groupMappings: { ...(next.groupMappings || {}) }, folderOwners: {}, principals: [],
        principalsLoading: false, principalError: '' });
    }
  }
  private invalidateReview(): void { if (this.props.onReviewInvalidated) { this.props.onReviewInvalidated(); } }
  private async loadPrincipals(): Promise<void> {
    if (this.props.disabled || this.props.reviewDisabled || this.state.principalsLoading || !this.props.loadPrincipals) { return; }
    const request = ++this.request;
    this.setState({ principalsLoading: true, principalError: '' });
    try {
      const principals = await this.props.loadPrincipals();
      if (this.mounted && request === this.request) {
        this.setState({ principals, principalsLoading: false });
      }
    } catch (error) {
      console.error('[SolutionSecurity] Destination people and groups could not be loaded.', error);
      if (this.mounted && request === this.request) {
        this.setState({ principalsLoading: false, principalError: strings.SecurityPrincipalLoadFailed + ' ' + (error.message || String(error)) });
      }
    }
  }
  private security(): SolutionSecurityDefinition {
    return this.props.solution.security || { groups: [], profiles: [], defaultProfileId: '', overrides: [] };
  }
  public stage(change: (security: SolutionSecurityDefinition) => void): void {
    if (this.props.disabled) { return; }
    const security: SolutionSecurityDefinition = JSON.parse(JSON.stringify(this.security()));
    change(security); this.props.onChange(security);
  }
  private button(label: string, icon: string, action: () => void): JSX.Element {
    return this.props.renderButton(label, icon, action, this.props.disabled);
  }
  private permissionLabel(permission: SolutionPermission): string {
    switch (permission) {
      case 'Read': return strings.SecurityRead;
      case 'ContributeNoDelete': return strings.SecurityContributeNoDelete;
      case 'Contribute': return strings.SecurityContribute;
      case 'FullControl': return strings.SecurityFullControl;
      default: return permission;
    }
  }
  private profileOptions(selected: string): JSX.Element[] {
    return this.security().profiles.map(profile => <option key={profile.id} value={profile.id} aria-selected={selected === profile.id}>{profile.name}</option>);
  }
  private deployedGroupName(group: SolutionSecurityGroup): string {
    const reviewed = this.props.review && this.props.review.groups.filter(value => value.logicalId === group.id)[0];
    return reviewed && reviewed.native ? reviewed.native.Title : securityGroupName(this.props.solution, group);
  }
  public render(): JSX.Element {
    const security = this.security(); const review = this.props.review;
    return <section className="sim-data sim-security" aria-label={strings.SecurityTitle}>
      <h2>{strings.SecurityTitle}</h2>
      {this.props.destination}
      <p>{strings.SecurityHelp}</p>
      <p className="sim-warning">{strings.SecurityLockdownWarning}</p>
      <p className="sim-warning">{strings.SecurityExceptionsWarning}</p>
      <p>{strings.SecurityStagingHelp}</p>
      <p>{strings.SecScopedGroupHelp}</p>
      <fieldset disabled={this.props.disabled}>
        <legend>{strings.SecurityGroups}</legend>
        {security.groups.map((group, index) => <div className="sim-data-row" key={group.id}>
          <label>{strings.SecurityGroupName}<input aria-label={strings.SecurityGroupName} value={group.name}
            onChange={event => this.stage(value => { value.groups[index].name = event.currentTarget.value; })} /></label>
          <label>{strings.SecurityDescription}<input aria-label={strings.SecurityDescription} value={group.description}
            onChange={event => this.stage(value => { value.groups[index].description = event.currentTarget.value; })} /></label>
          <p>{strings.SecScopedDeployedName}: <code>{this.deployedGroupName(group)}</code></p>
          {this.button(strings.SecurityRemoveGroup, 'Delete', () => this.stage(value => {
            value.groups.splice(index, 1); value.profiles.forEach(profile => { profile.grants = profile.grants.filter(grant => grant.groupId !== group.id); });
            (value.folders || []).forEach(folder => { folder.reviewerGroupIds = folder.reviewerGroupIds.filter(id => id !== group.id); });
          }))}
        </div>)}
        {this.button(strings.SecurityAddGroup, 'Group', () => this.stage(value => {
          value.groups.push({ id: newId(), name: strings.SecurityNewGroup, description: '' });
        }))}
      </fieldset>
      <fieldset disabled={this.props.disabled}>
        <legend>{strings.SecurityProfiles}</legend>
        {security.profiles.map((profile, index) => <div className="sim-data-row" key={profile.id}>
          <label>{strings.SecurityProfileName}<input aria-label={strings.SecurityProfileName} value={profile.name}
            onChange={event => this.stage(value => { value.profiles[index].name = event.currentTarget.value; })} /></label>
          <label>{strings.SecurityMode}<select aria-label={strings.SecurityMode} value={profile.mode}
            onChange={event => this.stage(value => { value.profiles[index].mode = event.currentTarget.value as SolutionSecurityDefinition['profiles'][0]['mode']; })}>
            <option value="lockdown" aria-selected={profile.mode === 'lockdown'}>{strings.SecurityLockdown}</option>
            <option value="additive" aria-selected={profile.mode === 'additive'}>{strings.SecurityAdditive}</option>
            <option value="managed" aria-selected={profile.mode === 'managed'}>{strings.SecurityManaged}</option>
          </select></label>
          <p>{strings.SecurityModeHelp}</p>
          <p className="sim-warning">{profile.mode === 'additive' ? strings.SecurityAdditiveWarning :
            profile.mode === 'managed' ? strings.SecurityManagedHelp : strings.SecurityLockdownWarning}</p>
          {profile.grants.map((grant, grantIndex) => <div key={grant.groupId + ':' + grantIndex} className="sim-toolbar">
            <label>{strings.SecurityGroup}<select aria-label={strings.SecurityGroup} value={grant.groupId}
              onChange={event => this.stage(value => { value.profiles[index].grants[grantIndex].groupId = event.currentTarget.value; })}>
              {security.groups.map(group => <option value={group.id} key={group.id} aria-selected={grant.groupId === group.id}>{this.deployedGroupName(group)}</option>)}
            </select></label>
            <label>{strings.SecurityPermission}<select aria-label={strings.SecurityPermission} value={grant.permission}
              onChange={event => this.stage(value => { value.profiles[index].grants[grantIndex].permission = event.currentTarget.value as SolutionPermission; })}>
              {solutionPermissions.map(permission => <option value={permission} key={permission} aria-selected={grant.permission === permission}>{this.permissionLabel(permission)}</option>)}
            </select></label>
            {grant.permission === 'FullControl' && <strong>{strings.SecurityAdministrativeWarning}</strong>}
            {this.button(strings.SecurityRemoveGrant, 'Delete', () => this.stage(value => { value.profiles[index].grants.splice(grantIndex, 1); }))}
          </div>)}
          {this.props.renderButton(strings.SecurityAddGrant, 'Add', () => this.stage(value => {
            const available = value.groups.filter(group => !value.profiles[index].grants.some(grant => grant.groupId === group.id))[0];
            if (available) { value.profiles[index].grants.push({ groupId: available.id, permission: 'Read' }); }
          }), this.props.disabled || profile.grants.length >= security.groups.length)}
          {!security.groups.length && <p role="status">{strings.SecurityGrantNeedsGroup}</p>}
          {!!security.groups.length && profile.grants.length >= security.groups.length &&
            <p role="status">{strings.SecurityGrantAllAssigned}</p>}
          {this.button(strings.SecurityRemoveProfile, 'Delete', () => this.stage(value => {
            value.profiles.splice(index, 1);
            if (value.defaultProfileId === profile.id) { value.defaultProfileId = ''; }
            value.overrides = value.overrides.filter(override => override.profileId !== profile.id);
          }))}
        </div>)}
        <div className="sim-toolbar">{this.button(strings.SecurityAddProfile, 'Add', () => this.stage(value => {
          value.profiles.push({ id: newId(), name: strings.SecurityNewProfile, mode: 'lockdown',
            grants: value.groups.length ? [{ groupId: value.groups[0].id, permission: 'Read' }] : [] });
        }))}</div>
        <label className="sim-security-default">{strings.SecurityDefaultProfile}<select aria-label={strings.SecurityDefaultProfile} value={security.defaultProfileId}
          onChange={event => this.stage(value => { value.defaultProfileId = event.currentTarget.value; })}>
          <option value="" aria-selected={!security.defaultProfileId}>{strings.SecurityNoDefault}</option>{this.profileOptions(security.defaultProfileId)}
        </select></label>
      </fieldset>
      <details open={true}>
        <summary>{strings.SecurityItemPrivacy}</summary>
      <fieldset disabled={this.props.disabled || !this.props.onPrivacyChange}>
        <legend>{strings.SecurityItemPrivacy}</legend>
        <p>{strings.SecurityItemPrivacyHelp}</p>
        <p className="sim-warning">{strings.SecurityItemPrivacyWarning}</p>
        {this.props.solution.resources.filter(resource => resource.kind === 'list').map(resource =>
          <div className="sim-subpanel" key={resource.id}>
            <h4>{resource.name}</h4>
            <label className="sim-input">{strings.SecurityItemRead}
              <select aria-label={strings.SecurityItemRead + ': ' + resource.name}
                value={resource.itemPrivacy ? resource.itemPrivacy.read : ''}
                onChange={event => {
                  const read = event.currentTarget.value;
                  this.props.onPrivacyChange(resource.id, read ? {
                    read: read === 'own' ? 'own' : 'all', write: resource.itemPrivacy ? resource.itemPrivacy.write : 'own'
                  } : undefined);
                }}>
                <option value="" aria-selected={!resource.itemPrivacy}>{strings.SecurityPrivacyUnchanged}</option>
                <option value="all" aria-selected={!!resource.itemPrivacy && resource.itemPrivacy.read === 'all'}>{strings.SecurityReadAllItems}</option>
                <option value="own" aria-selected={!!resource.itemPrivacy && resource.itemPrivacy.read === 'own'}>{strings.SecurityReadOwnItems}</option>
              </select>
            </label>
            {resource.itemPrivacy && <label className="sim-input">{strings.SecurityItemWrite}
              <select aria-label={strings.SecurityItemWrite + ': ' + resource.name} value={resource.itemPrivacy.write}
                onChange={event => {
                  const write = event.currentTarget.value;
                  this.props.onPrivacyChange(resource.id, { read: resource.itemPrivacy.read,
                    write: write === 'own' ? 'own' : write === 'none' ? 'none' : 'all' });
                }}>
                <option value="all" aria-selected={resource.itemPrivacy.write === 'all'}>{strings.SecurityWriteAllItems}</option>
                <option value="own" aria-selected={resource.itemPrivacy.write === 'own'}>{strings.SecurityWriteOwnItems}</option>
                <option value="none" aria-selected={resource.itemPrivacy.write === 'none'}>{strings.SecurityWriteNoItems}</option>
              </select>
            </label>}
          </div>)}
      </fieldset>
      </details>
      <details open={true}>
        <summary>{strings.SecurityPrivateFolders}</summary>
      <fieldset disabled={this.props.disabled}>
        <legend>{strings.SecurityPrivateFolders}</legend>
        <p>{strings.SecurityPrivateFoldersHelp}</p>
        <p className="sim-warning">{strings.SecurityPrivateFoldersWarning}</p>
        {(security.folders || []).map((folder, index) => <div className="sim-subpanel" key={folder.id}>
          <label className="sim-input">{strings.SecurityFolderLibrary}
            <select aria-label={strings.SecurityFolderLibrary + ': ' + (index + 1)} value={folder.resourceId}
              onChange={event => this.stage(value => { value.folders[index].resourceId = event.currentTarget.value; })}>
              {this.props.solution.resources.filter(resource => resource.kind === 'library').map(resource =>
                <option key={resource.id} value={resource.id} aria-selected={resource.id === folder.resourceId}>{resource.name}</option>)}
            </select>
          </label>
          <label className="sim-input">{strings.SecurityFolderName}
            <input aria-label={strings.SecurityFolderName + ': ' + (index + 1)} value={folder.name}
              onChange={event => this.stage(value => { value.folders[index].name = event.currentTarget.value; })} />
          </label>
          <label className="sim-input">{strings.SecurityFolderOwnerPermission}
            <select aria-label={strings.SecurityFolderOwnerPermission + ': ' + (index + 1)} value={folder.ownerPermission}
              onChange={event => this.stage(value => {
                const permission = event.currentTarget.value;
                value.folders[index].ownerPermission = permission === 'Read' ? 'Read' :
                  permission === 'Contribute' ? 'Contribute' : 'ContributeNoDelete';
              })}>
              {solutionPermissions.filter(permission => permission !== 'FullControl').map(permission =>
                <option key={permission} value={permission} aria-selected={permission === folder.ownerPermission}>{this.permissionLabel(permission)}</option>)}
            </select>
          </label>
          <h4>{strings.SecurityFolderReviewers}</h4>
          {security.groups.map(group => <label className="sim-check" key={group.id}>
            <input type="checkbox" checked={folder.reviewerGroupIds.indexOf(group.id) >= 0} aria-checked={folder.reviewerGroupIds.indexOf(group.id) >= 0}
              onChange={event => {
                const checked = event.currentTarget.checked;
                this.stage(value => {
                  const ids = value.folders[index].reviewerGroupIds.filter(id => id !== group.id);
                  if (checked) { ids.push(group.id); } value.folders[index].reviewerGroupIds = ids;
                });
              }} />{this.deployedGroupName(group)}
          </label>)}
          <label className="sim-input">{strings.SecurityFolderReviewerPermission}
            <select aria-label={strings.SecurityFolderReviewerPermission + ': ' + (index + 1)} value={folder.reviewerPermission}
              onChange={event => this.stage(value => {
                const permission = event.currentTarget.value;
                value.folders[index].reviewerPermission = permission === 'Contribute' ? 'Contribute' :
                  permission === 'ContributeNoDelete' ? 'ContributeNoDelete' : 'Read';
              })}>
              {solutionPermissions.filter(permission => permission !== 'FullControl').map(permission =>
                <option key={permission} value={permission} aria-selected={permission === folder.reviewerPermission}>{this.permissionLabel(permission)}</option>)}
            </select>
          </label>
          {this.button(strings.SecurityRemovePrivateFolder, 'Delete', () => this.stage(value => { value.folders.splice(index, 1); }))}
        </div>)}
        {this.props.renderButton(strings.SecurityAddPrivateFolder, 'Add', () => this.stage(value => {
          const library = this.props.solution.resources.filter(resource => resource.kind === 'library')[0];
          value.folders = value.folders || [];
          value.folders.push({ id: newId(), resourceId: library.id, name: strings.SecurityNewPrivateFolder,
            ownerPermission: 'ContributeNoDelete', reviewerGroupIds: [], reviewerPermission: 'Read' });
        }), this.props.disabled || !this.props.solution.resources.some(resource => resource.kind === 'library'))}
      </fieldset>
      </details>
      <h3>{strings.SecurityMatrix}</h3>
      <div className="sim-table-wrap"><table className="sim-responsive-table">
        <thead><tr><th>{strings.SecurityScope}</th><th>{strings.SecurityOverride}</th><th>{strings.SecurityMode}</th><th>{strings.SecurityGrants}</th></tr></thead>
        <tbody>{(['resource', 'page'] as ('resource' | 'page')[]).map(kind => {
          const objects: { id: string; title?: string; name?: string }[] = kind === 'resource' ? this.props.solution.resources : this.props.solution.pages;
          return objects.map(object => {
            const override = security.overrides.filter(value => value.kind === kind && value.objectId === object.id)[0];
            const profile = scopeSecurityProfile({ ...this.props.solution, security }, kind, object.id);
            const title = object.title || object.name || object.id;
            return <tr key={kind + ':' + object.id}><td data-label={strings.SecurityScope}>{kind}: {title || object.id}</td>
              <td data-label={strings.SecurityOverride}><select aria-label={strings.SecurityOverride + ': ' + (title || object.id)} disabled={this.props.disabled}
                value={override ? override.profileId : ''}
                onChange={event => {
                  const profileId = event.currentTarget.value;
                  this.stage(value => {
                    value.overrides = value.overrides.filter(item => item.kind !== kind || item.objectId !== object.id);
                    if (profileId) { value.overrides.push({ kind, objectId: object.id, profileId }); }
                  });
                }}>
                <option value="" aria-selected={!override}>{strings.SecurityUseDefault}</option>{this.profileOptions(override ? override.profileId : '')}
              </select></td><td data-label={strings.SecurityMode}>{profile ? profile.mode === 'lockdown' ? strings.SecurityLockdown :
                profile.mode === 'managed' ? strings.SecurityManaged : strings.SecurityAdditive : strings.SecurityUnmanaged}</td>
              <td data-label={strings.SecurityGrants}>{profile ? profile.grants.map(grant => {
                const group = security.groups.filter(value => value.id === grant.groupId)[0];
                return (group ? this.deployedGroupName(group) : grant.groupId) + ': ' + this.permissionLabel(grant.permission);
              }).join('; ') : strings.SecurityUnmanaged}</td></tr>;
          });
        })}</tbody>
      </table></div>
      <h3>{strings.SecurityDestinationReview}</h3>
      <p>{strings.SecurityMappingHelp}</p>
      {this.props.reviewUnavailableReason && <p className="sim-warning" role="status">{this.props.reviewUnavailableReason}</p>}
      {!!(security.folders || []).length && <div>
        <p>{strings.SecurityFolderOwnerHelp}</p>
        {this.props.renderButton(strings.SecurityLoadPrincipals, 'People', () => this.loadPrincipals(),
          this.props.disabled || this.props.reviewDisabled || this.state.principalsLoading)}
        {this.state.principalsLoading && <p role="status">{strings.Working}</p>}
        {this.state.principalError && <p className="sim-error" role="alert">{this.state.principalError}</p>}
        {(security.folders || []).map(folder => <label className="sim-input" key={folder.id}>
          {strings.SecurityFolderOwner + ': ' + folder.name}
          <select aria-label={strings.SecurityFolderOwner + ': ' + folder.name}
            disabled={this.props.disabled || this.props.reviewDisabled || this.state.principalsLoading}
            value={this.state.folderOwners[folder.id] || ''}
            onChange={event => {
              const folderOwners = { ...this.state.folderOwners }; const owner = Number(event.currentTarget.value);
              if (owner) { folderOwners[folder.id] = owner; } else { delete folderOwners[folder.id]; }
              this.setState({ folderOwners }); this.invalidateReview();
            }}>
            <option value="" aria-selected={!this.state.folderOwners[folder.id]}>{strings.SecuritySelectFolderOwner}</option>
            {this.state.principals.map(principal => <option key={principal.Id} value={principal.Id} aria-selected={principal.Id === this.state.folderOwners[folder.id]}>
              {principal.Title + ' (#' + principal.Id + ')'}
            </option>)}
          </select>
        </label>)}
      </div>}
      {review && review.groups.map(group => <div key={group.logicalId} className="sim-data-row">
        <strong>{group.name}</strong>
        <label>{strings.SecurityExistingGroup}<select aria-label={strings.SecurityExistingGroup + ': ' + group.name}
          disabled={this.props.disabled} value={this.state.groupMappings[group.logicalId] || ''}
          onChange={event => {
            const mappings = { ...this.state.groupMappings }; const id = Number(event.currentTarget.value);
            if (id) { mappings[group.logicalId] = id; } else { delete mappings[group.logicalId]; }
            this.setState({ groupMappings: mappings }); this.invalidateReview();
          }}>
          <option value="" aria-selected={!this.state.groupMappings[group.logicalId]}>{strings.SecurityAutomaticGroup}</option>
          {group.candidates.map(candidate => <option key={candidate.Id} value={candidate.Id}
            aria-selected={this.state.groupMappings[group.logicalId] === candidate.Id}>{candidate.Title} (#{candidate.Id})</option>)}
        </select></label>
        <p>{group.native ? group.native.Title + ' (#' + group.native.Id + ')' : group.create ? strings.SecurityGroupWillCreate : strings.SecurityMappingRequired}</p>
        {group.membershipUrl && <a href={group.membershipUrl} target="_blank" rel="noopener noreferrer">{strings.SecurityManageMembers}</a>}
      </div>)}
      {this.props.renderButton(strings.SecurityReview, 'Permissions', () => {
        if (!this.props.disabled && !this.props.reviewDisabled) {
          const mappings: { [id: string]: number } = {}, folderOwners: { [id: string]: number } = {};
          security.groups.forEach(group => { if (this.state.groupMappings[group.id]) { mappings[group.id] = this.state.groupMappings[group.id]; } });
          (security.folders || []).forEach(folder => { if (this.state.folderOwners[folder.id]) { folderOwners[folder.id] = this.state.folderOwners[folder.id]; } });
          this.props.onReview(mappings, folderOwners);
        }
      }, this.props.disabled || this.props.reviewDisabled || this.state.principalsLoading)}
      {review && <div aria-live="polite">
        {review.blockers.map((blocker, index) => <p className="sim-error" key={'b' + index}>{blocker}</p>)}
        {review.warnings.map((warning, index) => <p className="sim-warning" key={'w' + index}>{warning}</p>)}
        <SecurityPrivacyReview review={review} />
        {review.scopes.map(scope => <details key={scope.target.kind + ':' + scope.target.objectId}>
          <summary>{scope.target.title} — {scope.profile.name} ({scope.profile.mode})</summary>
          <p>{scope.target.path || strings.SecurityPendingResource}</p>
          <p>{scope.unique ? strings.SecurityUnique : strings.SecurityInherited}</p>
          <h4>{strings.SecurityCurrent}</h4>
          <ul>{scope.current.map(row => <li key={row.principalId}>{row.title} (#{row.principalId}): {row.roleIds.map(id => {
            const role = review.roles.filter(value => value.native && value.native.Id === id)[0];
            return role ? role.native.Name : '#' + id;
          }).join(', ')}</li>)}</ul>
          <h4>{strings.SecurityDesired}</h4>
          <ul><li>{review.administrator.title}: {strings.SecurityFullControl}</li>
            {scope.desired.map(grant => {
              const group = review.groups.filter(value => value.logicalId === grant.groupId)[0];
              return <li key={grant.groupId}>{group ? group.name : grant.groupId}: {this.permissionLabel(grant.permission)}</li>;
            })}</ul>
          <p>{strings.SecurityExceptionsWarning} ({scope.children.length})</p>
        </details>)}
      </div>}
    </section>;
  }
}

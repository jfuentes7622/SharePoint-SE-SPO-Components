import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { DeploymentEnvironment, deploymentEnvironments } from '../engine';
import { PowerPlatformEnvironment, powerPlatformClouds, powerPlatformEnvironmentId,
  normalizePowerPlatformDataverseUrl, validatePowerPlatformEnvironments } from '../powerPlatformTargets';
import { TargetManagementDialog, TargetManagementList, targetManagementButton } from './TargetManagement';

export interface IPowerPlatformEnvironmentsProps {
  store: SharePointStore; disabled: boolean; useSiteTheme?: boolean; buttonDisplayMode?: string;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IPowerPlatformEnvironmentsState {
  environments: PowerPlatformEnvironment[]; etag: string; busy: boolean; loaded: boolean; error: string; status: string;
  label: string; tenantId: string; environmentId: string; cloud: string; dataverseUrl: string; environment: string; acknowledged: boolean;
  editor?: 'add' | 'edit' | 'delete'; selected?: PowerPlatformEnvironment; reviewed?: PowerPlatformEnvironment;
}
export class PowerPlatformEnvironments extends React.Component<IPowerPlatformEnvironmentsProps, IPowerPlatformEnvironmentsState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private editorBody: HTMLDivElement;
  public constructor(props: IPowerPlatformEnvironmentsProps) {
    super(props);
    this.state = { environments: [], etag: '', busy: false, loaded: false, error: '', status: '', label: '', tenantId: '',
      environmentId: '', cloud: '', dataverseUrl: '', environment: '', acknowledged: false };
  }
  public componentDidMount(): void { this.mounted = true; this.run(() => this.reload()); }
  public componentWillUnmount(): void { this.mounted = false; }
  private async reload(): Promise<void> {
    const record = await this.props.store.powerPlatformEnvironments();
    if (this.mounted) { this.setState({ environments: record.value, etag: record.etag, loaded: true }); }
  }
  private run(action: () => Promise<void>): void {
    if (this.working) { return; }
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    action().then(() => {
      this.working = false; if (this.mounted) { this.setState({ busy: false }); }
    }, error => {
      this.working = false; console.error('[PowerPlatformEnvironments]', error);
      if (this.mounted) { this.setState({ busy: false, error: error.message || String(error) }); }
    });
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    return targetManagementButton(label, icon, action, this.props.disabled || this.state.busy || disabled, this.props.buttonDisplayMode);
  }
  private openEditor(editor: 'add' | 'edit' | 'delete', selected?: PowerPlatformEnvironment): void {
    this.setState({ editor, selected, reviewed: undefined, label: selected ? selected.label : '',
      tenantId: selected ? selected.tenantId : '', environmentId: selected ? selected.environmentId : '',
      cloud: selected ? selected.cloud : '', dataverseUrl: selected ? selected.dataverseUrl : '',
      environment: selected ? selected.environment : '', acknowledged: false, error: '', status: '' });
  }
  private closeEditor = (): void => {
    if (!this.working) { this.setState({ editor: undefined, selected: undefined, reviewed: undefined, error: '' }); }
  }
  private focusEditor = (): void => { if (this.editorBody) { this.editorBody.focus(); } };
  private review = (): void => {
    this.run(async () => {
      const state = this.state;
      const reviewed: PowerPlatformEnvironment = { id: '', label: state.label.trim(), tenantId: state.tenantId.trim(),
        environmentId: state.environmentId.trim(), cloud: state.cloud,
        dataverseUrl: normalizePowerPlatformDataverseUrl(state.dataverseUrl), environment: state.environment as DeploymentEnvironment };
      reviewed.id = powerPlatformEnvironmentId(reviewed);
      validatePowerPlatformEnvironments(state.environments.concat([reviewed]));
      if (this.mounted) { this.setState({ reviewed, acknowledged: false }, this.focusEditor); }
    });
  }
  private save = (): void => {
    this.run(async () => {
      const state = this.state;
      if (state.editor === 'edit') {
        await this.props.store.updatePowerPlatformEnvironment(state.selected, state.label.trim());
      } else {
        if (!state.reviewed || !state.acknowledged) { throw new Error(strings.GlobalReviewRequired); }
        await this.props.store.savePowerPlatformEnvironments(state.environments.concat([state.reviewed]), state.etag);
      }
      if (this.mounted) { this.setState({ editor: undefined, selected: undefined, reviewed: undefined, acknowledged: false,
        label: '', tenantId: '', environmentId: '', cloud: '', dataverseUrl: '', environment: '', status: strings.TargetManageSaved }); }
      await this.reload();
    });
  }
  private deleteEnvironment = (): void => {
    this.run(async () => {
      await this.props.store.deletePowerPlatformEnvironment(this.state.selected, true);
      if (this.mounted) { this.setState({ editor: undefined, selected: undefined, status: strings.TargetManageDeleted }); }
      await this.reload();
    });
  }
  private details(value: PowerPlatformEnvironment): JSX.Element {
    return <div><p>{value.environment} | {value.cloud} | <code>{value.dataverseUrl}</code></p>
      <p>{strings.PPTenant}: <code>{value.tenantId}</code></p>
      <p>{strings.PPEnvironmentId}: <code>{value.environmentId}</code></p>
      <p>{strings.PPIdentityUnverified}</p></div>;
  }
  public render(): JSX.Element {
    const state = this.state;
    const disabled = this.props.disabled || state.busy;
    const selected = state.selected || state.reviewed;
    return <div>
      {!state.editor && !!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      <TargetManagementList title={strings.PPEnvironments} help={strings.PPEnvironmentHelp} empty={strings.TargetManagePPEmpty}
        reloadLabel={strings.TargetManageReloadEnvironments} reloadDisabled={disabled} onReload={() => this.run(() => this.reload())}
        disabled={disabled || !state.loaded} addDisabled={state.environments.length >= 50} mode={this.props.buttonDisplayMode}
        items={state.environments.map(value => ({ id: value.id, label: value.label, details: this.details(value) }))}
        onAdd={() => this.openEditor('add')}
        onEdit={id => this.openEditor('edit', state.environments.filter(value => value.id === id)[0])}
        onDelete={id => this.openEditor('delete', state.environments.filter(value => value.id === id)[0])} />
      {state.editor && <TargetManagementDialog title={state.editor === 'delete' ? strings.TargetManageDeleteTitle :
        state.editor === 'edit' ? strings.TargetManageEditTitle :
          state.reviewed ? strings.TargetManagePPReviewTitle : strings.TargetManagePPAddTitle}
        help={state.editor === 'delete' ? strings.TargetManageDeleteHelp :
          state.editor === 'edit' ? strings.TargetManageIdentityHelp : strings.PPEnvironmentHelp}
        error={state.error} busy={disabled} useSiteTheme={this.props.useSiteTheme} mode={this.props.buttonDisplayMode} onClose={this.closeEditor}>
        <div ref={element => this.editorBody = element} tabIndex={-1}>
          {selected ? <div><h4>{selected.label}</h4>{this.details(selected)}
            {state.editor === 'edit' && <label className="sim-input">{strings.GlobalTargetLabel}<input maxLength={120} value={state.label}
              onChange={event => this.setState({ label: event.currentTarget.value })} /></label>}
            {state.editor === 'add' && <label className="sim-check"><input type="checkbox" checked={state.acknowledged}
              aria-checked={state.acknowledged} onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />
              {strings.PPRegisterAcknowledge}</label>}
            <div className="sim-toolbar">
              {state.editor === 'delete' ? this.button(strings.TargetManageConfirmDelete, 'Delete', this.deleteEnvironment) :
                this.button(state.editor === 'edit' ? strings.TargetManageSave : strings.TargetManagePPConfirm, 'Save', this.save,
                  state.editor === 'edit' ? !state.label.trim() : !state.acknowledged)}
              {state.editor === 'add' && this.button(strings.TargetManageBack, 'Edit', () => {
                this.setState({ reviewed: undefined, acknowledged: false, error: '' }, this.focusEditor);
              })}
            </div>
          </div> : <div>
            <div className="sim-grid">
              <label className="sim-input">{strings.GlobalTargetLabel}<input maxLength={120} value={state.label}
                onChange={event => this.setState({ label: event.currentTarget.value })} /></label>
              <label className="sim-input">{strings.PPTenant}<input value={state.tenantId}
                onChange={event => this.setState({ tenantId: event.currentTarget.value })} /></label>
              <label className="sim-input">{strings.PPEnvironmentId}<input value={state.environmentId}
                onChange={event => this.setState({ environmentId: event.currentTarget.value })} /></label>
              <label className="sim-input">{strings.PPDataverseUrl}<input value={state.dataverseUrl}
                onChange={event => this.setState({ dataverseUrl: event.currentTarget.value })} /></label>
              <label className="sim-input">{strings.PPCloud}<select value={state.cloud}
                onChange={event => this.setState({ cloud: event.currentTarget.value })}>
                <option value="" aria-selected={!state.cloud}>{strings.PPChoose}</option>{powerPlatformClouds.map(cloud =>
                  <option key={cloud} value={cloud} aria-selected={state.cloud === cloud}>{cloud}</option>)}
              </select></label>
              <label className="sim-input">{strings.GlobalEnvironment}<select value={state.environment}
                onChange={event => this.setState({ environment: event.currentTarget.value })}>
                <option value="" aria-selected={!state.environment}>{strings.PPChoose}</option>{deploymentEnvironments.map(environment =>
                  <option key={environment} value={environment} aria-selected={state.environment === environment}>{environment}</option>)}
              </select></label>
            </div>
            <div className="sim-toolbar">{this.button(strings.TargetManagePPReview, 'ReviewRequestSolid', this.review,
              !state.loaded || state.environments.length >= 50 || !state.label.trim() || !state.tenantId.trim() ||
              !state.environmentId.trim() || !state.cloud || !state.dataverseUrl.trim() || !state.environment)}</div>
          </div>}
        </div>
      </TargetManagementDialog>}
    </div>;
  }
}

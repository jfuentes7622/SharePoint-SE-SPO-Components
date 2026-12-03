import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { DeploymentEnvironment, deploymentEnvironments } from '../engine';
import { SharedDeploymentTarget, SharedTargetReview } from '../deploymentTargets';
import { ManagerModal } from './ManagerDialog';
import { PowerPlatformEnvironments } from './PowerPlatformEnvironments';
import { PowerPlatformWorkerSettings } from './PowerPlatformWorkerSettings';
import { ManagedColumnsPanel } from './ManagedColumnsPanel';
import { PortableSettingsPanel } from './PortableSettingsPanel';
import { ThemeManager } from './ThemeManager';
import { MakerStorageSettings } from './MakerStorageSettings';
import { TargetManagementDialog, TargetManagementList, targetManagementButton } from './TargetManagement';

export interface IGlobalSettingsDialogProps {
  store: SharePointStore;
  useSiteTheme?: boolean;
  buttonDisplayMode?: string;
  onClose: () => void;
}
export interface IGlobalSettingsDialogState {
  targets: SharedDeploymentTarget[];
  label: string; url: string; environment: string;
  sharedReview?: SharedTargetReview;
  busy: boolean; loaded: boolean; error: string; status: string;
  reviewHeight?: number;
  editor?: 'add' | 'edit' | 'delete';
  selected?: SharedDeploymentTarget;
  themeDirty?: boolean;
  managedDirty?: boolean;
  portableDirty?: boolean;
  managedRefresh?: boolean;
}
export class GlobalSettingsDialog extends React.Component<IGlobalSettingsDialogProps, IGlobalSettingsDialogState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private targetEditor: HTMLFieldSetElement;
  private dialogBody: HTMLDivElement;
  public constructor(props: IGlobalSettingsDialogProps) {
    super(props);
    this.state = { targets: [], label: '', url: '', environment: '',
      busy: false, loaded: false, error: '', status: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.perform(() => this.reload()); }
  public componentWillUnmount(): void { this.mounted = false; }
  private async reload(): Promise<void> {
    const targets = await this.props.store.sharedDeploymentTargets();
    if (this.mounted) { this.setState({ targets, loaded: true }); }
  }
  private perform(action: () => Promise<void>): Promise<void> {
    if (this.working) { return Promise.reject(new Error(strings.GlobalWorking)); }
    this.working = true;
    this.setState({ busy: true, error: '', status: '' });
    return action().then(() => {
      this.working = false;
      if (this.mounted) { this.setState({ busy: false }); }
    }, error => {
      this.working = false;
      console.error('[SolutionGlobalSettings] Operation failed.', error);
      if (this.mounted) { this.setState({ busy: false, error: error instanceof Error ? error.message : String(error) }); }
    });
  }
  private resetReview(): void {
    this.setState({ sharedReview: undefined, reviewHeight: undefined, error: '', status: '' });
  }
  private focusTargetEditor(): void {
    if (!this.targetEditor || !this.dialogBody) { return; }
    const scrollTop = this.dialogBody.scrollTop;
    this.targetEditor.focus();
    this.dialogBody.scrollTop = scrollTop;
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    return targetManagementButton(label, icon, action, this.state.busy || disabled, this.props.buttonDisplayMode);
  }
  private openEditor(editor: 'add' | 'edit' | 'delete', selected?: SharedDeploymentTarget): void {
    this.setState({ editor, selected, label: selected ? selected.label : '', url: selected ? selected.destination.url : '',
      environment: selected ? selected.environment : '', sharedReview: undefined, reviewHeight: undefined, error: '', status: '' });
  }
  private closeEditor = (): void => {
    if (!this.working) { this.setState({ editor: undefined, selected: undefined, sharedReview: undefined, error: '' }); }
  }
  private saveLabel = (): void => {
    this.perform(async () => {
      await this.props.store.updateSharedDeploymentTarget(this.state.selected, this.state.label.trim());
      if (this.mounted) { this.setState({ editor: undefined, selected: undefined, status: strings.TargetManageSaved }); }
      await this.reload();
    });
  }
  private deleteTarget = (): void => {
    this.perform(async () => {
      await this.props.store.deleteSharedDeploymentTarget(this.state.selected, true);
      if (this.mounted) { this.setState({ editor: undefined, selected: undefined, status: strings.TargetManageDeleted }); }
      await this.reload();
    });
  }
  private reviewNew = (): void => {
    const reviewHeight = this.targetEditor && this.targetEditor.getBoundingClientRect().height;
    this.resetReview();
    this.perform(async () => {
      const sharedReview = await this.props.store.reviewSharedDeploymentTarget(this.state.label, this.state.url,
        this.state.environment as DeploymentEnvironment);
      if (this.mounted) { this.setState({ sharedReview, reviewHeight }, () => this.focusTargetEditor()); }
    });
  }
  private confirm = (): void => {
    this.perform(async () => {
      if (!this.state.sharedReview) { throw new Error(strings.GlobalReviewRequired); }
      await this.props.store.addSharedDeploymentTarget(this.state.sharedReview, true);
      if (this.mounted) {
        this.setState({ sharedReview: undefined, reviewHeight: undefined, label: '', url: '', environment: '',
          editor: undefined, status: strings.GlobalCatalogAdded });
      }
      await this.reload();
    });
  }
  public render(): JSX.Element {
    const state = this.state;
    const target = state.sharedReview && state.sharedReview.target;
    return <ManagerModal title={strings.GlobalSettingsTitle} help={strings.GlobalSettingsHelp} className="sim-global-settings"
      useSiteTheme={this.props.useSiteTheme} onClose={() => {
        if (!state.busy && !state.themeDirty && !state.managedDirty && !state.portableDirty) { this.props.onClose(); }
      }}>
      <div className="sim-dialog-body" aria-busy={state.busy} ref={element => this.dialogBody = element}>
        <p><strong>{strings.GlobalStorageUrl}</strong> <code>{this.props.store.storageWebUrl}</code></p>
        {!state.editor && !!state.error && <p className="sim-error" role="alert">{state.error}</p>}
        {!!state.status && <p role="status">{state.status}</p>}
        {state.busy && <p role="status">{strings.GlobalWorking}</p>}
        {state.themeDirty && <p role="status">{strings.ThemeUnsaved}</p>}
        <MakerStorageSettings key={this.props.store.storageWebUrl} store={this.props.store} disabled={state.busy}
          execute={action => this.perform(action)} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <ThemeManager key={String(!!state.managedRefresh)} store={this.props.store} disabled={state.busy || !!state.portableDirty}
          execute={action => this.perform(action)}
          onDirtyChange={themeDirty => this.setState({ themeDirty })}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <ManagedColumnsPanel store={this.props.store} disabled={state.busy || !!state.portableDirty}
          useSiteTheme={this.props.useSiteTheme} refreshKey={state.managedRefresh}
          onDirtyChange={managedDirty => this.setState({ managedDirty })}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <PortableSettingsPanel store={this.props.store} disabled={state.busy || !!state.managedDirty || !!state.themeDirty}
          execute={action => this.perform(action)}
          onDirtyChange={portableDirty => this.setState({ portableDirty })}
          onApplied={() => this.setState({ managedRefresh: !this.state.managedRefresh })}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <PowerPlatformEnvironments store={this.props.store} disabled={state.busy}
          useSiteTheme={this.props.useSiteTheme} buttonDisplayMode={this.props.buttonDisplayMode}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <PowerPlatformWorkerSettings store={this.props.store} disabled={state.busy} useSiteTheme={this.props.useSiteTheme}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        <TargetManagementList title={strings.GlobalSharedTargets} help={strings.TargetManageSharedHelp} empty={strings.GlobalNoTargets}
          reloadLabel={strings.TargetManageReloadSharePoint} reloadDisabled={state.busy}
          onReload={() => { this.resetReview(); this.perform(() => this.reload()); }}
          disabled={state.busy || !state.loaded} addDisabled={state.targets.length >= 50} mode={this.props.buttonDisplayMode}
          items={state.targets.map(value => ({ id: value.id, label: value.label, details: <div>
            <p>{value.environment} | <code>{value.destination.url}</code></p>
            <p><code>{value.destination.siteId + ' / ' + value.destination.webId}</code></p>
          </div> }))}
          onAdd={() => this.openEditor('add')}
          onEdit={id => this.openEditor('edit', state.targets.filter(value => value.id === id)[0])}
          onDelete={id => this.openEditor('delete', state.targets.filter(value => value.id === id)[0])} />
        {state.editor && <TargetManagementDialog title={state.editor === 'delete' ? strings.TargetManageDeleteTitle :
          state.editor === 'edit' ? strings.TargetManageEditTitle : target ? strings.GlobalReviewedTarget : strings.GlobalAddTarget}
          help={state.editor === 'delete' ? strings.TargetManageDeleteHelp :
            state.editor === 'edit' ? strings.TargetManageIdentityHelp : strings.TargetManageSharedHelp}
          busy={state.busy} error={state.error} mode={this.props.buttonDisplayMode} useSiteTheme={this.props.useSiteTheme} onClose={this.closeEditor}>
          {state.editor !== 'add' ? <div>
            <p>{state.selected.label + ' | ' + state.selected.environment + ' | ' + state.selected.destination.url}</p>
            <p><code>{state.selected.destination.siteId + ' / ' + state.selected.destination.webId}</code></p>
            {state.editor === 'edit' ? <label className="sim-input">{strings.GlobalTargetLabel}
              <input value={state.label} maxLength={120} onChange={event => this.setState({ label: event.currentTarget.value })} />
            </label> : undefined}
            <div className="sim-toolbar">{state.editor === 'delete' ?
              this.button(strings.TargetManageConfirmDelete, 'Delete', this.deleteTarget) :
              this.button(strings.TargetManageSave, 'Save', this.saveLabel, !state.label.trim())}</div>
          </div> : <fieldset disabled={state.busy || !state.loaded || !target && state.targets.length >= 50}
          ref={element => this.targetEditor = element} tabIndex={-1} style={target ? { minHeight: state.reviewHeight } : undefined}>
          <legend>{target ? strings.GlobalReviewedTarget : strings.GlobalAddTarget}</legend>
          {target ? <div>
            <p>{target.label + ' | ' + target.environment + ' | ' + target.destination.url}</p>
            <p><code>{target.destination.siteId + ' / ' + target.destination.webId}</code></p>
            <p>{strings.GlobalCatalogOnly}</p>
            <div className="sim-toolbar">
              {this.button(strings.GlobalConfirmAdd, 'CheckMark', this.confirm)}
              {this.button(strings.GlobalEditTarget, 'Edit', () => {
                this.setState({ sharedReview: undefined, reviewHeight: undefined, error: '', status: '' }, () => this.focusTargetEditor());
              })}
            </div>
          </div> : undefined}
          {!target && <label className="sim-input">{strings.GlobalTargetLabel}<input value={state.label} maxLength={120} onChange={event => {
            this.resetReview(); this.setState({ label: event.currentTarget.value });
          }} /></label>}
          {!target && <label className="sim-input">{strings.GlobalTargetUrl}<input value={state.url} onChange={event => {
            this.resetReview(); this.setState({ url: event.currentTarget.value });
          }} /></label>}
          {!target && <label className="sim-input">{strings.GlobalEnvironment}<select value={state.environment} onChange={event => {
            this.resetReview(); this.setState({ environment: event.currentTarget.value });
          }}><option value="" aria-selected={!state.environment}>{strings.GlobalChooseEnvironment}</option>
            {deploymentEnvironments.map(value => <option key={value} value={value} aria-selected={value === state.environment}>{value}</option>)}</select></label>}
          {!target && this.button(strings.GlobalReviewAdd, 'ReviewRequestSolid', this.reviewNew, !state.label.trim() || !state.url.trim() || !state.environment)}
        </fieldset>}
        </TargetManagementDialog>}
        {state.targets.length >= 50 && <p>{strings.GlobalCatalogFull}</p>}
      </div>
      <footer className="sim-toolbar">{this.button(strings.GlobalClose, 'Cancel', this.props.onClose,
        !!state.themeDirty || !!state.managedDirty || !!state.portableDirty)}</footer>
    </ManagerModal>;
  }
}

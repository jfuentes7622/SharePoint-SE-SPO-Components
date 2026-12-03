import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { WorkerEndpoint } from '../powerPlatformWorker';
import { WorkerSetup } from '../PowerPlatformWorkerStore';
import { PowerPlatformEnvironment } from '../powerPlatformTargets';
import { ManagerModal } from './ManagerDialog';

export interface IWorkerSettingsProps {
  store: SharePointStore; disabled: boolean; useSiteTheme?: boolean;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IWorkerSettingsState {
  open: boolean; busy: boolean; error: string; status: string; etag: string;
  endpoints: WorkerEndpoint[]; environments: PowerPlatformEnvironment[]; environmentId: string;
  host: 'SE' | 'SPO'; workerLogin: string; publisherId: string; groupId: string; setup?: WorkerSetup;
}
export class PowerPlatformWorkerSettings extends React.Component<IWorkerSettingsProps, IWorkerSettingsState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IWorkerSettingsProps) {
    super(props);
    this.state = { open: false, busy: false, error: '', status: '', etag: '', endpoints: [], environments: [],
      environmentId: '', host: 'SPO', workerLogin: '', publisherId: '', groupId: '' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  private perform(action: () => Promise<void>): void {
    if (this.working) { return; }
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    action().then(() => { this.working = false; if (this.mounted) { this.setState({ busy: false }); } }, error => {
      this.working = false; console.error('[PowerPlatformWorkerSettings]', error);
      if (this.mounted) { this.setState({ busy: false, error: error.message || String(error), setup: undefined }); }
    });
  }
  private async reload(): Promise<void> {
    const records = await Promise.all([this.props.store.powerPlatformWorkers(), this.props.store.powerPlatformEnvironments()]);
    if (this.mounted) { this.setState({ endpoints: records[0].value as WorkerEndpoint[], environments: records[1].value as PowerPlatformEnvironment[],
      etag: records[0].etag }); }
  }
  private download(name: string, bytes: Uint8Array): void {
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/zip' })), link = document.createElement('a');
    link.href = url; link.download = name; document.body.appendChild(link); link.click(); document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
  public render(): JSX.Element {
    const state = this.state, button = this.props.renderButton, disabled = this.props.disabled || state.busy;
    return <section><h3>{strings.PPWSettings}</h3><p>{strings.PPWSettingsHelp}</p>
      {button(strings.PPWConfigure, 'Settings', () => {
        this.setState({ open: true }); this.perform(() => this.reload());
      }, disabled)}
      {state.open && <ManagerModal title={strings.PPWSettings} help={strings.PPWSettingsHelp}
        className="sim-worker-settings"
        useSiteTheme={this.props.useSiteTheme} onClose={() => {
          if (!this.working) { this.setState({ open: false, setup: undefined }); }
        }}>
        <div className="sim-dialog-body" aria-busy={state.busy}>
          {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
          {!!state.status && <p role="status">{state.status}</p>}
          {state.busy && <p role="status">{strings.GlobalWorking}</p>}
          <label className="sim-input">{strings.PPDestinationEnvironment}<select value={state.environmentId} disabled={disabled}
            onChange={event => {
              const environmentId = event.currentTarget.value, endpoint = state.endpoints.filter(value => value.environmentId === environmentId)[0];
              this.setState({ environmentId, host: endpoint ? endpoint.host : 'SPO', workerLogin: endpoint ? endpoint.workerLogin : '',
                publisherId: endpoint ? endpoint.publisherId : '', setup: undefined, status: '' });
            }}>
            <option value="" aria-selected={!state.environmentId}>{strings.PPChoose}</option>
            {state.environments.map(value => <option key={value.id} value={value.id} aria-selected={value.id === state.environmentId}>{value.label}</option>)}
          </select></label>
          <label className="sim-input">{strings.PPWHost}<select value={state.host} disabled={disabled}
            onChange={event => this.setState({ host: event.currentTarget.value as 'SE' | 'SPO', setup: undefined })}>
            <option value="SPO" aria-selected={state.host === 'SPO'}>{strings.PPWSPO}</option>
            <option value="SE" aria-selected={state.host === 'SE'}>{strings.PPWSE}</option>
          </select></label>
          <label className="sim-input">{strings.PPWAccount}<input value={state.workerLogin} disabled={disabled}
            onChange={event => this.setState({ workerLogin: event.currentTarget.value, setup: undefined })} /></label>
          <label className="sim-input">{strings.PPWGroup}<input value={state.groupId} disabled={disabled}
            onChange={event => this.setState({ groupId: event.currentTarget.value, setup: undefined })} /></label>
          <label className="sim-input">{strings.PPWPublisher}<input value={state.publisherId} disabled={disabled}
            onChange={event => this.setState({ publisherId: event.currentTarget.value, setup: undefined })} /></label>
          <p>{strings.PPWAccessHelp}</p>
          <div className="sim-toolbar">
            {button(strings.PPWReviewAccess, 'Permissions', () => this.perform(async () => {
              const setup = await this.props.store.reviewPowerPlatformWorkerStorage(state.workerLogin.trim(), Number(state.groupId));
              if (this.mounted) { this.setState({ setup }); }
            }), disabled || !state.workerLogin || !state.groupId)}
            {button(strings.PPWSaveWorker, 'Save', () => this.perform(async () => {
              await this.props.store.savePowerPlatformWorker({ environmentId: state.environmentId, host: state.host,
                workerLogin: state.workerLogin.trim(), publisherId: state.publisherId.trim() }, state.etag);
              await this.reload(); if (this.mounted) { this.setState({ status: strings.PPWSaved }); }
            }), disabled || !state.environmentId || !state.workerLogin || !state.publisherId)}
            {button(strings.PPWDownloadFlow, 'Download', () => this.perform(async () => {
              this.download('solution-manager-worker-legacy-' + state.environmentId + '.zip', await this.props.store.exportPowerPlatformWorker(state.environmentId));
              if (this.mounted) { this.setState({ status: strings.PPWInstallHelp }); }
            }), disabled || !state.endpoints.some(value => value.environmentId === state.environmentId))}
          </div>
          {state.setup && <section><h4>{strings.PPWAccessReview}</h4>
            <p>{strings.PPWAccessWarning}</p>
            <p>{strings.PPWAccount + ': ' + state.setup.workers.map(value => value.title).join(', ')}</p>
            <p>{strings.PPWGroup + ': ' + state.setup.requester.title}</p>
            <ul>{this.props.store.worker.names().map(name => <li key={name}>{name}</li>)}</ul>
            {button(strings.PPWApplyAccess, 'Permissions', () => this.perform(async () => {
              await this.props.store.worker.initialize(state.setup);
              if (this.mounted) { this.setState({ setup: undefined, status: strings.PPWAccessApplied }); }
            }), disabled)}
          </section>}
          <p>{strings.PPWInstallHelp}</p>
        </div>
      </ManagerModal>}
    </section>;
  }
}

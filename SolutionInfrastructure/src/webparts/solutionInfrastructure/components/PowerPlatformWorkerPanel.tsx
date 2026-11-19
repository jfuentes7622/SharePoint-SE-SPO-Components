import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution } from '../SharePointStore';
import { WorkerSubmission } from '../PowerPlatformWorkerStore';
import { WorkerRequest, WorkerResult, WorkerResource, WorkerOperation, WorkerEndpoint, newWorkerRequest } from '../powerPlatformWorker';
import { workerPolicyTemplate } from '../powerPlatformWorkerTemplate';
import { PowerPlatformConfiguration } from '../powerPlatformTargets';

export interface IWorkerPanelProps {
  store: SharePointStore; stored: StoredSolution; configuration?: PowerPlatformConfiguration; disabled: boolean;
  previousArtifactId: string; pairingId: string; activationAcknowledged: boolean;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  execute: (action: () => Promise<void>) => Promise<void>;
  onCapture: (bytes: Uint8Array, submission: WorkerSubmission) => Promise<void>;
  download: (name: string, bytes: Uint8Array) => void;
}
export interface IWorkerPanelState {
  loaded: boolean; ready: boolean; error: string; status: string;
  submissions: WorkerSubmission[]; results: { [itemId: string]: WorkerResult }; resources: WorkerResource[]; selected: string;
  preparationReviewed: boolean; deployment?: { request: WorkerRequest; packageEtag: string }; approvalReviewed: boolean;
  endpoints: WorkerEndpoint[];
}
export class PowerPlatformWorkerPanel extends React.Component<IWorkerPanelProps, IWorkerPanelState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IWorkerPanelProps) {
    super(props); this.state = { loaded: false, ready: false, error: '', status: '', submissions: [], results: {},
      resources: [], selected: '', preparationReviewed: false, approvalReviewed: false, endpoints: [] };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: IWorkerPanelProps): void {
    if (next.stored.definition.id !== this.props.stored.definition.id ||
      next.configuration && this.props.configuration && next.configuration.authoringEnvironmentId !== this.props.configuration.authoringEnvironmentId) {
      this.setState({ loaded: false, ready: false, submissions: [], results: {}, resources: [], selected: '', deployment: undefined, endpoints: [] });
    } else if (next.stored !== this.props.stored || next.pairingId !== this.props.pairingId ||
      next.previousArtifactId !== this.props.previousArtifactId || next.activationAcknowledged !== this.props.activationAcknowledged) {
      this.setState({ deployment: undefined, approvalReviewed: false });
    }
  }
  private run(action: () => Promise<void>): void {
    if (this.working) { return; }
    this.working = true;
    this.props.execute(async () => {
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) {
        console.error('[PowerPlatformWorkerPanel]', error);
        if (this.mounted) { this.setState({ error: error.message || String(error) }); }
        throw error;
      } finally { this.working = false; }
    });
  }
  private async reload(): Promise<void> {
    const ready = await this.props.store.worker.ready();
    const endpoints = ready ? (await this.props.store.powerPlatformWorkers()).value : [];
    if (!ready) {
      if (this.mounted) { this.setState({ loaded: true, ready: false, endpoints: [] }); }
      return;
    }
    const submissions = await this.props.store.worker.recent(this.props.stored.definition.id), results: { [itemId: string]: WorkerResult } = {};
    for (const submission of submissions) {
      const result = await this.props.store.worker.result(submission);
      if (result) { results[submission.itemId] = result; }
    }
    if (this.mounted) { this.setState({ loaded: true, ready: true, endpoints, submissions, results }); }
  }
  private async submit(operation: WorkerOperation, resource?: WorkerResource): Promise<void> {
    const request = newWorkerRequest(this.props.stored.definition.id, this.props.configuration.authoringEnvironmentId, operation);
    if (resource) { request.resource = resource; }
    if (operation === 'Capture' && this.props.previousArtifactId) { request.previousArtifactId = this.props.previousArtifactId; }
    await this.props.store.requestPowerPlatform(this.props.stored, request);
    await this.reload();
    if (this.mounted) { this.setState({ status: strings.PPWQueued, preparationReviewed: false }); }
  }
  private downloadJson(name: string, value: Object): void {
    const text = JSON.stringify(value, undefined, 2).replace(/[\u007f-\uffff]/g, character =>
      '\\u' + ('0000' + character.charCodeAt(0).toString(16)).slice(-4)), bytes = new Uint8Array(text.length);
    for (let index = 0; index < text.length; index++) { bytes[index] = text.charCodeAt(index); }
    this.props.download(name, bytes);
  }
  public render(): JSX.Element {
    const state = this.state, props = this.props, button = props.renderButton;
    const disabled = props.disabled || !state.ready || !props.configuration || props.configuration.setupRequired;
    const sourceDisabled = disabled || !state.endpoints.some(value => value.environmentId === props.configuration.authoringEnvironmentId);
    const pairing = props.configuration && props.configuration.pairings.filter(value => value.id === props.pairingId)[0];
    const destinationDisabled = disabled || !pairing || !state.endpoints.some(value => value.environmentId === pairing.environmentId);
    const selected = state.resources.filter(value => value.id === state.selected)[0];
    return <section><h3>{strings.PPWConnected}</h3><p>{strings.PPWDiscoveryHelp}</p>
      {!!state.error && <p role="alert" className="sim-error">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      <div className="sim-toolbar">
        {button(strings.PPWRefresh, 'Refresh', () => this.run(() => this.reload()), props.disabled)}
        {button(strings.PPWDiscoverFlows, 'Search', () => this.run(() => this.submit('DiscoverFlows')), sourceDisabled)}
        {button(strings.PPWDiscoverApps, 'Search', () => this.run(() => this.submit('DiscoverApps')), sourceDisabled)}
        {button(props.previousArtifactId ? strings.PPWRecapture : strings.PPWCapture, 'Download',
          () => this.run(() => this.submit('Capture')), sourceDisabled)}
        {button(strings.PPWPolicy, 'Download', () => this.run(async () => {
          const userId = await props.store.worker.currentUserId();
          this.downloadJson('worker-policy.json', workerPolicyTemplate(props.stored.definition.id, props.configuration.authoringEnvironmentId, userId));
          this.setState({ status: strings.PPWPolicyHelp });
        }), disabled)}
      </div>
      {state.loaded && sourceDisabled && <p className="sim-warning">{strings.PPWNotConfigured}</p>}
      {!!state.resources.length && <section>
        <label className="sim-input">{strings.PPWDiscovered}<select value={state.selected} disabled={disabled} onChange={event =>
          this.setState({ selected: event.currentTarget.value, preparationReviewed: false })}>
          <option value="" aria-selected={!state.selected}>{strings.PPChoose}</option>
          {state.resources.map(value => <option key={value.id} value={value.id} aria-selected={state.selected === value.id}>
            {strings['PPWKind' + value.kind] + ' | ' + value.name}</option>)}
        </select></label>
        <label className="sim-check"><input type="checkbox" checked={state.preparationReviewed} aria-checked={state.preparationReviewed} disabled={disabled}
          onChange={event => this.setState({ preparationReviewed: event.currentTarget.checked })} />{strings.PPWPreparationReview}</label>
        {button(strings.PPWPrepare, 'Add', () => this.run(() => this.submit('Prepare', selected)), sourceDisabled || !selected || !state.preparationReviewed)}
      </section>}
      <div className="sim-toolbar">
        {button(strings.PPWReviewDeployment, 'ReviewRequestMirroredSolid', () => this.run(async () => {
          const deployment = await props.store.preparePowerPlatformWorkerDeployment(props.stored, props.pairingId,
            props.previousArtifactId, props.activationAcknowledged);
          if (this.mounted) { this.setState({ deployment, approvalReviewed: false }); }
        }), destinationDisabled || !props.previousArtifactId || !props.pairingId || !props.stored.currentRelease || !props.activationAcknowledged)}
      </div>
      {state.deployment && <section><h4>{strings.PPWExactDeployment}</h4>
        <p>{state.deployment.request.deployment.environment.label + ' | ' + state.deployment.request.deployment.releaseId}</p>
        <p><code>{state.deployment.request.deployment.sha256}</code></p><p>{strings.PPWApprovalHelp}</p>
        {button(strings.PPWDownloadApproval, 'Download', () => this.run(async () => {
          const userId = await props.store.worker.currentUserId();
          this.downloadJson('worker-deployment-approval.json', workerPolicyTemplate(props.stored.definition.id,
            state.deployment.request.environmentId, userId, state.deployment.request, state.deployment.packageEtag));
        }), props.disabled)}
        <label className="sim-check"><input type="checkbox" checked={state.approvalReviewed} aria-checked={state.approvalReviewed} disabled={props.disabled}
          onChange={event => this.setState({ approvalReviewed: event.currentTarget.checked })} />{strings.PPWApprovalAcknowledge}</label>
        {button(strings.PPWSubmitDeployment, 'Upload', () => this.run(async () => {
          await props.store.submitPowerPlatformWorkerDeployment(props.stored, props.pairingId, state.deployment.request,
            state.deployment.packageEtag, props.activationAcknowledged);
          if (this.mounted) { this.setState({ deployment: undefined, approvalReviewed: false, status: strings.PPWQueued }); }
          await this.reload();
        }), props.disabled || !state.approvalReviewed || !props.activationAcknowledged)}
      </section>}
      {!!state.submissions.length && <section><h4>{strings.PPWRequests}</h4><p>{strings.PPWRequestHelp}</p>
        <div className="sim-table-scroll" role="region" tabIndex={0} aria-label={strings.PPWRequests}><table><thead><tr><th>{strings.PPWRequest}</th><th>{strings.Status}</th><th>{strings.PPWResult}</th></tr></thead><tbody>
          {state.submissions.map(submission => {
            const result = state.results[submission.itemId], pending = Date.parse(submission.request.expires) <= Date.now() ? strings.PPWExpired : strings.PPWPending;
            return <tr key={submission.itemId}><td>{strings['PPWOperation' + submission.request.operation] + ' | ' + submission.itemId}<p>{submission.request.created}</p></td>
              <td>{result ? result.status === 'Running' && Date.parse(submission.request.expires) <= Date.now() ?
                strings.PPWStalled : strings['PPWStatus' + result.status] : pending}</td><td>{result ? result.message : strings.PPWQueued}
                {result && result.status === 'Succeeded' && result.resources && button(strings.PPWShowInventory, 'View', () =>
                  this.setState({ resources: result.resources, selected: '', status: strings.PPWPartial }), props.disabled)}
                {result && result.status === 'Succeeded' && submission.request.operation === 'Capture' && button(strings.PPWReviewCapture, 'ReviewRequestMirroredSolid', () =>
                  this.run(async () => props.onCapture(await props.store.workerPowerPlatformContent(submission), submission)), props.disabled)}
              </td></tr>;
          })}
        </tbody></table></div>
      </section>}
    </section>;
  }
}

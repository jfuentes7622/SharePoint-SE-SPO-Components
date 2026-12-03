import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution } from '../SharePointStore';
import { clone, newId, SolutionDefinition, resourceTitle } from '../engine';
import { TargetContext } from '../deploymentTargets';
import { PowerPlatformArtifact, PowerPlatformContent, inspectPowerPlatformPackage, maxPowerPlatformBytes } from '../powerPlatform';
import { PowerPlatformEnvironment, PowerPlatformConfiguration, PowerPlatformSettings, PowerPlatformPairing,
  validatePowerPlatformConfiguration } from '../powerPlatformTargets';
import { powerPlatformDependencyKey } from '../powerPlatformDeployment';
import { PowerPlatformReceipt } from '../powerPlatformDeployment';
import { PowerPlatformWorkerPanel } from './PowerPlatformWorkerPanel';
import { WorkerSubmission } from '../PowerPlatformWorkerStore';
import { MakerStoragePanel } from './MakerStoragePanel';
import { MakerSolutionPanel } from './MakerSolutionPanel';
import { SectionTabs } from './SectionTabs';
import { ThemeManager } from './ThemeManager';

export interface IPowerPlatformPanelProps {
  store: SharePointStore; stored: StoredSolution; disabled: boolean; targets: TargetContext[];
  execute: (action: () => Promise<void>) => Promise<void>;
  onSaved: (stored: StoredSolution, status: string) => Promise<void>;
  onEditingChange: (dirty: boolean) => void;
  readBytes: (file: File, maximum: number) => Promise<Uint8Array>;
  readText: (file: File) => Promise<string>;
  download: (name: string, bytes: Uint8Array) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IPowerPlatformPanelState {
  environments: PowerPlatformEnvironment[]; configuration?: PowerPlatformConfiguration; etag: string;
  error: string; status: string; selected: string; pairingId: string; capture?: PowerPlatformContent; captureReviewed: boolean;
  sharePointId: string; environmentId: string; settings: string; resourceVariables: string;
  dirty: boolean; acknowledged: boolean; setupAcknowledged: boolean;
  pairingEditorDirty: boolean;
  receipt?: PowerPlatformReceipt; receiptReviewed: boolean;
  workerSubmission?: WorkerSubmission;
  themeDirty?: boolean;
}
export class PowerPlatformPanel extends React.Component<IPowerPlatformPanelProps, IPowerPlatformPanelState> {
  private upload: HTMLInputElement;
  private receiptUpload: HTMLInputElement;
  private mounted: boolean = false;
  public constructor(props: IPowerPlatformPanelProps) {
    super(props);
    this.state = { environments: [], etag: '', error: '', status: '', selected: '', pairingId: '', sharePointId: '', environmentId: '',
      settings: JSON.stringify({ EnvironmentVariables: [], ConnectionReferences: [] }, undefined, 2), resourceVariables: '[]',
      dirty: false, acknowledged: false, setupAcknowledged: false, captureReviewed: false, pairingEditorDirty: false, receiptReviewed: false };
  }
  public componentDidMount(): void { this.mounted = true; this.run(() => this.reload()); }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: IPowerPlatformPanelProps): void {
    if (next.stored !== this.props.stored) { this.setState({ capture: undefined, captureReviewed: false, acknowledged: false }); }
  }
  private async reload(): Promise<void> {
    const environments = await this.props.store.powerPlatformEnvironments();
    const configuration = await this.props.store.powerPlatformConfiguration(this.props.stored.definition.id);
    if (this.mounted) {
      this.setState({ environments: environments.value, configuration: configuration.value, etag: configuration.etag,
        dirty: false, acknowledged: false, setupAcknowledged: false, pairingEditorDirty: false, pairingId: '', sharePointId: '', environmentId: '' });
      this.props.onEditingChange(!!this.state.themeDirty);
    }
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) {
        console.error('[PowerPlatformPanel]', error);
        if (this.mounted) { this.setState({ error: error.message || String(error), acknowledged: false }); }
        throw error;
      }
    });
  }
  private edit(configuration: PowerPlatformConfiguration): void {
    this.setState({ configuration, dirty: true, acknowledged: false, setupAcknowledged: false });
    this.props.onEditingChange(true);
  }
  private async saveDefinition(definition: SolutionDefinition): Promise<void> {
    await this.props.onSaved(await this.props.store.save(definition, this.props.stored), strings.PPSaved);
  }
  private captureFile = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const file = event.currentTarget.files && event.currentTarget.files[0]; event.currentTarget.value = '';
    if (!file) { return; }
    this.run(async () => {
      const previous = (this.props.stored.definition.powerPlatform || []).filter(artifact => artifact.id === this.state.selected)[0];
      const capture = await inspectPowerPlatformPackage(await this.props.readBytes(file, maxPowerPlatformBytes), previous);
      if (this.mounted) {
        this.setState({ capture, captureReviewed: false, dirty: true, workerSubmission: undefined });
        this.props.onEditingChange(true);
      }
    });
  }
  private reviewDependency(artifact: PowerPlatformArtifact, dependencyId: string, checked: boolean): void {
    const configuration = clone(this.state.configuration);
    const pairing = configuration.pairings.filter(value => value.id === this.state.pairingId)[0];
    if (!pairing) { throw new Error(strings.PPSelectPairing); }
    const key = powerPlatformDependencyKey(artifact, dependencyId);
    pairing.reviewedDependencies = pairing.reviewedDependencies.filter(value => value !== key);
    if (checked) { pairing.reviewedDependencies.push(key); }
    this.edit(configuration);
  }
  public render(): JSX.Element {
    const state = this.state, stored = this.props.stored;
    const configuration = state.configuration;
    const disabled = this.props.disabled || !configuration;
    const configurationDisabled = disabled || !!state.capture || !!state.receipt;
    const artifacts = stored.definition.powerPlatform || [];
    const button = this.props.renderButton;
    return <section><h2>{strings.PowerPlatform}</h2><p>{strings.PPScopeHelp}</p>
      <p className="sim-warning">{strings.PPOperatorHelp}</p>
      {!!state.error && <p className="sim-error" role="alert" style={{ whiteSpace: 'pre-wrap' }}>{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      {!this.props.store.powerPlatformReady && <p className="sim-warning">{strings.PPStorageRequired}</p>}
      <SectionTabs label={strings.PPSections} disabled={this.props.disabled} sections={[
        { key: 'configurations', title: strings.PPConfigurationsTab, content:
          <div><MakerSolutionPanel key={stored.definition.id + ':' + this.props.store.webUrl} store={this.props.store} stored={stored}
            disabled={this.props.disabled || state.dirty} execute={this.props.execute} renderButton={button} />
          <details><summary>{strings.SharedMakerLegacy}</summary>
            <MakerStoragePanel key={'legacy:' + stored.definition.id + ':' + this.props.store.webUrl} store={this.props.store} stored={stored}
              disabled={this.props.disabled || state.dirty} execute={this.props.execute} renderButton={button} />
          </details></div> },
        { key: 'themes', title: strings.ThemeManagerTitle, content:
          <ThemeManager store={this.props.store} stored={stored} disabled={this.props.disabled}
            execute={action => this.run(action)} onDirtyChange={themeDirty => {
              this.setState({ themeDirty }); this.props.onEditingChange(this.state.dirty || themeDirty);
            }} renderButton={button} /> },
        { key: 'environments', title: strings.PPEnvironmentsTab, content: <div>
      {configuration && <div>
        {this.renderEnvironment(configuration, disabled, configurationDisabled)}
      </div>}
      </div> },
        { key: 'worker', title: strings.PPConnectedOperationsTab, content:
      <PowerPlatformWorkerPanel store={this.props.store} stored={stored} configuration={configuration}
        disabled={disabled || state.dirty} previousArtifactId={state.selected} pairingId={state.pairingId}
        activationAcknowledged={state.acknowledged} renderButton={button} execute={this.props.execute} download={this.props.download}
        onCapture={async (bytes, submission) => {
          const previousId = submission.request.previousArtifactId || '';
          const previous = artifacts.filter(value => value.id === previousId)[0];
          if (previousId && !previous) { throw new Error(strings.PPWStaleCapture); }
          const capture = await inspectPowerPlatformPackage(bytes, previous);
          if (this.mounted) {
            this.setState({ capture, captureReviewed: false, dirty: true, selected: previousId, workerSubmission: submission });
            this.props.onEditingChange(true);
          }
        }} /> },
        { key: 'packages', title: strings.PPPackagesTab, content: <div>
      {this.renderPackages(disabled, configurationDisabled)}
      </div> },
        { key: 'results', title: strings.PPResultsTab, content: <div>
      {this.renderResults(disabled)}
      </div> }
      ]} />
    </section>;
  }
  private renderEnvironment(configuration: PowerPlatformConfiguration, disabled: boolean, configurationDisabled: boolean): JSX.Element {
    const state = this.state, stored = this.props.stored, button = this.props.renderButton;
    const pairing = configuration.pairings.filter(value => value.id === state.pairingId)[0];
    return <div>
        <h3>{strings.PPEnvironmentSetup}</h3>
        <p role="status">{configuration.setupRequired ? strings.PPSetupRequired : strings.PPConfigurationRecorded}</p>
        <label className="sim-input">{strings.PPAuthoringEnvironment}<select value={configuration.authoringEnvironmentId} disabled={configurationDisabled}
          onChange={event => { const next = clone(configuration); next.authoringEnvironmentId = event.currentTarget.value; this.edit(next); }}>
          <option value="" aria-selected={!configuration.authoringEnvironmentId}>{strings.PPUnset}</option>{state.environments.filter(value => value.environment === 'Dev').map(value =>
            <option key={value.id} value={value.id} aria-selected={configuration.authoringEnvironmentId === value.id}>{value.label + ' | ' + value.cloud + ' | ' + value.environmentId}</option>)}
        </select></label>
        <p>{strings.PPAuthoringHelp}</p>
        <h4>{strings.PPPairings}</h4>
        <ul className="sim-pairings">{configuration.pairings.map(value => <li key={value.id}>
          <span className="sim-pairing-text">
          {(this.props.targets.filter(target => target.id === value.sharePointTargetId)[0] || { label: strings.PPUnavailable }).label}
          {' -> ' + (state.environments.filter(environment => environment.id === value.environmentId)[0] || { label: strings.PPUnavailable }).label}
          </span><div className="sim-toolbar sim-pairing-actions">
          {button(strings.PPEditPairing, 'Edit', () => this.setState({ pairingId: value.id,
            sharePointId: value.sharePointTargetId, environmentId: value.environmentId,
            settings: JSON.stringify(value.settings, undefined, 2), resourceVariables: JSON.stringify(value.resourceVariables, undefined, 2) }),
            configurationDisabled || state.pairingEditorDirty)}
          {button(strings.PPRemovePairing, 'Cancel', () => {
            const next = clone(configuration); next.pairings = next.pairings.filter(other => other.id !== value.id);
            this.edit(next); this.setState({ pairingId: '' });
          }, configurationDisabled)}
          </div>
        </li>)}</ul>
        {button(strings.PPNewPairing, 'Add', () => this.setState({ pairingId: '', sharePointId: '', environmentId: '',
          settings: JSON.stringify({ EnvironmentVariables: [], ConnectionReferences: [] }, undefined, 2), resourceVariables: '[]' }),
          configurationDisabled || state.pairingEditorDirty)}
        <div className="sim-grid">
          <label className="sim-input">{strings.PPSharePointTarget}<select value={state.sharePointId} disabled={configurationDisabled}
            onChange={event => {
              this.setState({ sharePointId: event.currentTarget.value, environmentId: '', pairingEditorDirty: true }); this.edit(clone(configuration));
            }}>
            <option value="" aria-selected={!state.sharePointId}>{strings.PPChoose}</option>{this.props.targets.map(value =>
              <option key={value.id} value={value.id} aria-selected={state.sharePointId === value.id}>{value.label + ' | ' + value.environment}</option>)}
          </select></label>
          <label className="sim-input">{strings.PPDestinationEnvironment}<select value={state.environmentId} disabled={configurationDisabled}
            onChange={event => {
              this.setState({ environmentId: event.currentTarget.value, pairingEditorDirty: true }); this.edit(clone(configuration));
            }}>
            <option value="" aria-selected={!state.environmentId}>{strings.PPChoose}</option>{state.environments.filter(value =>
              this.props.targets.some(target => target.id === state.sharePointId && target.environment === value.environment)).map(value =>
              <option key={value.id} value={value.id} aria-selected={state.environmentId === value.id}>{value.label + ' | ' + value.cloud}</option>)}
          </select></label>
        </div>
        <label className="sim-input">{strings.PPSettingsJson}<textarea rows={7} value={state.settings} disabled={configurationDisabled}
          onChange={event => { this.setState({ settings: event.currentTarget.value, pairingEditorDirty: true }); this.edit(clone(configuration)); }} /></label>
        <p>{strings.PPSettingsHelp}</p>
        <label className="sim-input">{strings.PPResourceVariables}<textarea rows={4} value={state.resourceVariables} disabled={configurationDisabled}
          onChange={event => { this.setState({ resourceVariables: event.currentTarget.value, pairingEditorDirty: true }); this.edit(clone(configuration)); }} /></label>
        <p>{strings.PPResourceVariablesHelp}</p>
        <ul>{stored.definition.resources.map(resource => <li key={resource.id}>{resourceTitle(stored.definition, resource)}: <code>{resource.id}</code></li>)}</ul>
        {button(strings.PPAddPairing, 'Add', () => this.run(async () => {
          const next = clone(configuration);
          const value: PowerPlatformPairing = { id: pairing ? pairing.id : newId(), sharePointTargetId: state.sharePointId, environmentId: state.environmentId,
            settings: JSON.parse(state.settings) as PowerPlatformSettings, resourceVariables: JSON.parse(state.resourceVariables), reviewedDependencies: [] };
          next.pairings = next.pairings.filter(other => other.id !== value.id);
          next.pairings.push(value);
          validatePowerPlatformConfiguration(next, stored.definition.id);
          this.edit(next); this.setState({ pairingId: value.id, pairingEditorDirty: false });
        }), configurationDisabled || !state.sharePointId || !state.environmentId)}
        <label className="sim-check"><input type="checkbox" checked={state.setupAcknowledged} aria-checked={state.setupAcknowledged} disabled={configurationDisabled}
          onChange={event => this.setState({ setupAcknowledged: event.currentTarget.checked })} />{strings.PPSetupAcknowledge}</label>
        <div className="sim-toolbar">
          {button(strings.PPSaveConfiguration, 'Save', () => this.run(async () => {
            const next = clone(configuration); next.setupRequired = false;
            await this.props.store.savePowerPlatformConfiguration(stored, next, state.etag);
            await this.props.onSaved(await this.props.store.load(stored.rowId), strings.PPSaved);
            await this.reload();
          }), disabled || !state.setupAcknowledged || !!state.capture || !!state.receipt || state.pairingEditorDirty)}
          {button(strings.PPDiscardConfiguration, 'Cancel', () => this.run(async () => {
            this.setState({ capture: undefined, captureReviewed: false, receipt: undefined, receiptReviewed: false }); await this.reload();
          }), disabled || !state.dirty)}
        </div>
      </div>;
  }
  private renderPackages(disabled: boolean, configurationDisabled: boolean): JSX.Element {
    const state = this.state, stored = this.props.stored, button = this.props.renderButton, configuration = state.configuration;
    const artifacts = stored.definition.powerPlatform || [];
    const artifact = artifacts.filter(value => value.id === state.selected)[0];
    const pairing = configuration && configuration.pairings.filter(value => value.id === state.pairingId)[0];
    return <div>
      <h3>{strings.PPCapturedPackages}</h3>
      <label className="sim-input">{strings.PPPackage}<select value={state.selected} disabled={disabled || state.dirty}
        onChange={event => this.setState({ selected: event.currentTarget.value, capture: undefined, captureReviewed: false, acknowledged: false })}>
        <option value="" aria-selected={!state.selected}>{strings.PPNewPackage}</option>{artifacts.map(value =>
          <option key={value.id} value={value.id} aria-selected={state.selected === value.id}>{value.name + ' | ' + value.version + ' | r' + value.revision}</option>)}
      </select></label>
      <input type="file" hidden={true} ref={element => this.upload = element} accept=".zip" aria-label={strings.PPCapturePackage}
        disabled={disabled || state.dirty} onChange={this.captureFile} />
      {button(artifact ? strings.PPRecapturePackage : strings.PPCapturePackage, 'Upload', () => this.upload.click(),
        disabled || state.dirty || !this.props.store.powerPlatformReady || !configuration || !configuration.authoringEnvironmentId)}
      {state.capture && <section><h4>{strings.PPCaptureReview}</h4>
        <p>{state.capture.artifact.name + ' | ' + state.capture.artifact.version + ' | r' + state.capture.artifact.revision}</p>
        <p>{state.capture.artifact.size + ' bytes | SHA256: ' + state.capture.artifact.sha256}</p>
        <ul>{state.capture.artifact.components.map(component => <li key={component.id}>{component.kind + ': ' + component.name}</li>)}</ul>
        {artifact && <p>{strings.PPCompareCapture + ': ' +
          artifact.components.filter(old => !state.capture.artifact.components.some(value => value.id === old.id)).length + ' / ' +
          state.capture.artifact.components.filter(value => !artifact.components.some(old => old.id === value.id)).length}</p>}
        <ul>{state.capture.artifact.dependencies.map(dependency => <li key={dependency.id}>
          {strings.PPNotVerified + ' | ' + dependency.kind + ': ' + dependency.reference + ' | ' + dependency.evidence}
        </li>)}</ul>
        <label className="sim-check"><input type="checkbox" checked={state.captureReviewed} aria-checked={state.captureReviewed} disabled={disabled}
          onChange={event => this.setState({ captureReviewed: event.currentTarget.checked })} />{strings.PPCaptureAcknowledge}</label>
        {button(strings.PPAcceptCapture, 'Save', () => this.run(async () => {
          const saved = state.workerSubmission ?
            await this.props.store.acceptPowerPlatformWorkerCapture(stored, state.workerSubmission, state.captureReviewed) :
            await this.props.store.capturePowerPlatform(stored, state.capture.bytes, artifact ? artifact.id : '');
          await this.props.onSaved(saved, strings.PPCaptureSaved);
          this.props.onEditingChange(!!this.state.themeDirty); this.setState({ dirty: false, capture: undefined, captureReviewed: false, workerSubmission: undefined }); await this.reload();
        }), disabled || !state.captureReviewed)}
      </section>}
      {artifact && <section>
        <p>{artifact.uniqueName + ' | ' + artifact.version + ' | SHA256: ' + artifact.sha256}</p>
        {artifact.source && <p>{strings.PPCapturedSource + ': ' + artifact.source.label + ' | ' + artifact.source.cloud + ' | ' +
          artifact.source.tenantId + ' | ' + artifact.source.environmentId}</p>}
        <ul>{artifact.components.map(component => <li key={component.id}>{component.kind + ': ' + component.name}</li>)}</ul>
        <div className="sim-toolbar">
          {button(strings.PPDownloadPackage, 'Download', () => this.run(async () =>
            this.props.download(artifact.uniqueName + '-' + artifact.version + '.zip', await this.props.store.powerPlatformContent(artifact))), disabled || state.dirty)}
          {button(strings.PPValidatePackage, 'CheckMark', () => this.run(async () => {
            const inspected = await inspectPowerPlatformPackage(await this.props.store.powerPlatformContent(artifact), artifact);
            if (inspected.artifact.sha256 !== artifact.sha256) { throw new Error(strings.PPIntegrityError); }
            this.setState({ status: strings.PPValidationComplete });
          }), disabled || state.dirty)}
          {button(strings.PPRemovePackage, 'Cancel', () => this.run(async () => {
            const next = clone(stored.definition); next.powerPlatform = artifacts.filter(value => value.id !== artifact.id);
            await this.saveDefinition(next); this.setState({ selected: '' });
          }), disabled || state.dirty)}
        </div>
        <h3>{strings.PPDependencies}</h3><p>{strings.PPDependencyHelp}</p>
        <label className="sim-input">{strings.PPDeploymentPairing}<select value={state.pairingId} disabled={configurationDisabled || state.pairingEditorDirty}
          onChange={event => {
            const selected = configuration.pairings.filter(value => value.id === event.currentTarget.value)[0];
            this.setState({ pairingId: event.currentTarget.value, acknowledged: false,
              sharePointId: selected ? selected.sharePointTargetId : '', environmentId: selected ? selected.environmentId : '',
              settings: JSON.stringify(selected ? selected.settings : { EnvironmentVariables: [], ConnectionReferences: [] }, undefined, 2),
              resourceVariables: JSON.stringify(selected ? selected.resourceVariables : [], undefined, 2) });
          }}>
          <option value="" aria-selected={!state.pairingId}>{strings.PPChoose}</option>{(configuration ? configuration.pairings : []).map(value =>
            <option key={value.id} value={value.id} aria-selected={state.pairingId === value.id}>
              {(this.props.targets.filter(target => target.id === value.sharePointTargetId)[0] || { label: strings.PPUnavailable }).label +
                ' -> ' + (state.environments.filter(environment => environment.id === value.environmentId)[0] || { label: strings.PPUnavailable }).label}
            </option>)}
        </select></label>
        <div className="sim-table-scroll"><table><thead><tr><th>{strings.PPReference}</th><th>{strings.PPHandling}</th>
          <th>{strings.PPResource}</th><th>{strings.PPReview}</th></tr></thead><tbody>
          {artifact.dependencies.map(dependency => <tr key={dependency.id}><td>{dependency.kind}: <code>{dependency.reference}</code>
            <p>{dependency.evidence}</p></td><td><select aria-label={strings.PPHandling + ': ' + dependency.reference} value={dependency.handling}
              disabled={disabled || state.dirty} onChange={event => {
                const next = clone(stored.definition);
                next.powerPlatform.filter(value => value.id === artifact.id)[0].dependencies.filter(value => value.id === dependency.id)[0].handling =
                  event.currentTarget.value as 'map' | 'external' | 'include' | 'exclude';
                this.run(() => this.saveDefinition(next));
              }}>{['map', 'external', 'include', 'exclude'].map(value =>
                <option key={value} value={value} aria-selected={dependency.handling === value}>{strings['PPHandling_' + value]}</option>)}
            </select></td><td><select aria-label={strings.PPResource + ': ' + dependency.reference} value={dependency.resourceId || ''}
              disabled={disabled || state.dirty || dependency.handling !== 'map'} onChange={event => {
                const next = clone(stored.definition);
                const change = next.powerPlatform.filter(value => value.id === artifact.id)[0].dependencies.filter(value => value.id === dependency.id)[0];
                if (event.currentTarget.value) { change.resourceId = event.currentTarget.value; } else { delete change.resourceId; }
                this.run(() => this.saveDefinition(next));
              }}><option value="" aria-selected={!dependency.resourceId}>{strings.PPUnset}</option>{stored.definition.resources.map(resource =>
                <option key={resource.id} value={resource.id} aria-selected={dependency.resourceId === resource.id}>{resourceTitle(stored.definition, resource)}</option>)}</select></td>
            <td><label className="sim-check"><input type="checkbox" disabled={configurationDisabled || !pairing}
              checked={!!pairing && pairing.reviewedDependencies.indexOf(powerPlatformDependencyKey(artifact, dependency.id)) >= 0}
              aria-checked={!!pairing && pairing.reviewedDependencies.indexOf(powerPlatformDependencyKey(artifact, dependency.id)) >= 0}
              onChange={event => this.reviewDependency(artifact, dependency.id, event.currentTarget.checked)} />{strings.PPOperatorReviewed}</label></td>
          </tr>)}
        </tbody></table></div>
        <p>{strings.PPDependencySaveHelp}</p>
        <label className="sim-check"><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled || state.dirty}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.PPActivationAcknowledge}</label>
        {button(strings.PPPrepareDeployment, 'Download', () => this.run(async () => {
          const bytes = await this.props.store.powerPlatformDeploymentBundle(stored, state.pairingId, artifact.id, state.acknowledged);
          this.props.download(artifact.uniqueName + '-deployment.zip', bytes);
          this.setState({ acknowledged: false });
        }), disabled || state.dirty || !pairing || !stored.currentRelease || !state.acknowledged)}
      </section>}
    </div>;
  }
  private renderResults(disabled: boolean): JSX.Element {
    const state = this.state, stored = this.props.stored, button = this.props.renderButton;
    return <div><h3>{strings.PPRecordResult}</h3><p>{strings.PPReceiptHelp}</p>
      <input type="file" hidden={true} ref={element => this.receiptUpload = element} accept=".json" aria-label={strings.PPReadReceipt}
        disabled={disabled || state.dirty} onChange={event => {
          const file = event.currentTarget.files && event.currentTarget.files[0]; event.currentTarget.value = '';
          if (file) { this.run(async () => {
            if (file.size > 64000) { throw new Error(strings.PPReceiptSizeExceeded); }
            const receipt: PowerPlatformReceipt = JSON.parse(await this.props.readText(file));
            if (!receipt || receipt.solutionId !== stored.definition.id || !/^[a-f0-9]{64}$/.test(receipt.fingerprint)) {
              throw new Error(strings.PPReceiptMismatch);
            }
            this.setState({ receipt, receiptReviewed: false, dirty: true }); this.props.onEditingChange(true);
          }); }
        }} />
      {button(strings.PPReadReceipt, 'Upload', () => this.receiptUpload.click(), disabled || state.dirty)}
      {state.receipt && <section><pre>{JSON.stringify(state.receipt, undefined, 2)}</pre>
        <label className="sim-check"><input type="checkbox" checked={state.receiptReviewed} aria-checked={state.receiptReviewed} disabled={disabled}
          onChange={event => this.setState({ receiptReviewed: event.currentTarget.checked })} />{strings.PPReceiptAcknowledge}</label>
        {button(strings.PPRecordResult, 'Save', () => this.run(async () => {
          await this.props.store.recordPowerPlatformResult(stored, state.receipt, state.receiptReviewed);
          this.setState({ receipt: undefined, receiptReviewed: false, dirty: false }); this.props.onEditingChange(!!this.state.themeDirty);
          await this.props.onSaved(await this.props.store.load(stored.rowId), strings.PPReceiptRecorded);
          await this.reload();
        }), disabled || !state.receiptReviewed)}
      </section>}
    </div>;
  }
}

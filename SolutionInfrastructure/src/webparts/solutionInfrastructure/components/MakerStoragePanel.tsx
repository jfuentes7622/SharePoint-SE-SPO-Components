import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution } from '../SharePointStore';
import { AccessCandidate, AccessPrincipal } from '../managerAccess';
import { MakerStorage, MakerStorageReview, MakerProjection, MakerConfigurationRecord } from '../MakerStorage';

export interface IMakerStoragePanelProps {
  store: SharePointStore; stored: StoredSolution; disabled: boolean;
  execute: (action: () => Promise<void>) => Promise<void>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IMakerStoragePanelState {
  query: string; candidates: AccessCandidate[]; principals: AccessPrincipal[];
  review?: MakerStorageReview; projection?: MakerProjection; acknowledged: boolean; metadataAcknowledged: boolean;
  ready: boolean; error: string; status: string; configurationId: string; resourceId: string; controlType: string;
  settings: string; record?: MakerConfigurationRecord;
}
export class MakerStoragePanel extends React.Component<IMakerStoragePanelProps, IMakerStoragePanelState> {
  private storage: MakerStorage;
  private mounted: boolean = false;
  private revision: number = 0;
  public constructor(props: IMakerStoragePanelProps) {
    super(props);
    this.storage = props.store.makerStorage(props.stored);
    this.state = { query: '', candidates: [], principals: [], acknowledged: false, metadataAcknowledged: false,
      ready: false, error: '', status: '', configurationId: 'grid-example', resourceId: '', controlType: 'Grid',
      settings: '{\n  "columns": []\n}' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; this.revision++; }
  public componentWillReceiveProps(next: IMakerStoragePanelProps): void {
    if (next.store !== this.props.store || next.stored !== this.props.stored) {
      this.revision++;
      this.storage = next.store.makerStorage(next.stored);
      this.setState({ review: undefined, projection: undefined, record: undefined, acknowledged: false,
        metadataAcknowledged: false, ready: false, candidates: [], principals: [], status: '', error: '' });
    }
  }
  private run(action: (storage: MakerStorage, current: () => boolean) => Promise<void>): void {
    const storage = this.storage, revision = this.revision;
    const current = (): boolean => this.mounted && this.revision === revision;
    this.props.execute(async () => {
      if (current()) { this.setState({ error: '', status: '' }); }
      try { await action(storage, current); } catch (error) {
        console.error('[MakerStoragePanel]', error);
        if (current()) { this.setState({ error: error.message || String(error), review: undefined, acknowledged: false }); }
        throw error;
      }
    });
  }
  public render(): JSX.Element {
    const state = this.state, button = this.props.renderButton, disabled = this.props.disabled;
    return <section><h3>{strings.MakerStorageTitle}</h3>
      <p>{strings.MakerStorageHelp}</p><p><strong>{strings.MakerDestination}: </strong>{this.props.store.webUrl}</p>
      <p>{strings.MakerConfigurations}: <code>{this.storage.configurationsTitle}</code><br />
        {strings.MakerMetadata}: <code>{this.storage.metadataTitle}</code></p>
      {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      <label className="sim-input">{strings.MakerSearch}<input value={state.query} disabled={disabled}
        onChange={event => this.setState({ query: event.currentTarget.value, candidates: [], review: undefined, acknowledged: false })} /></label>
      {button(strings.MakerFind, 'Search', () => this.run(async (storage, current) => {
        const candidates = await storage.search(this.state.query);
        if (current()) { this.setState({ candidates }); }
      }), disabled)}
      <ul>{state.candidates.map((candidate, index) => <li key={candidate.key + index}>{candidate.title + ' '}
        {button(strings.MakerSelect, 'Add', () => this.run(async (storage, current) => {
          const principal = await storage.resolve(candidate);
          if (current()) {
            this.setState({ principals: this.state.principals.filter(value => value.id !== principal.id).concat([principal]),
              review: undefined, acknowledged: false });
          }
        }), disabled || state.principals.some(value => value.loginName === candidate.key))}
      </li>)}</ul>
      <h4>{strings.MakerSelected}</h4>
      <ul>{state.principals.map(principal => <li key={principal.id}>{principal.title + ' '}
        {button(strings.MakerRemove, 'Cancel', () => this.setState({
          principals: state.principals.filter(value => value.id !== principal.id), review: undefined, acknowledged: false
        }), disabled)}</li>)}</ul>
      <div className="sim-toolbar">
        {button(strings.MakerReviewAccess, 'Permissions', () => this.run(async (storage, current) => {
          const review = await storage.review(state.principals);
          if (current()) { this.setState({ review, projection: undefined, acknowledged: false, metadataAcknowledged: false }); }
        }), disabled)}
        {button(strings.MakerReload, 'Refresh', () => this.run(async (storage, current) => {
          const status = await storage.status();
          if (current()) { this.setState({ ready: status.ready, status: status.ready ? strings.MakerReady : strings.MakerNotReady }); }
        }), disabled)}
      </div>
      {state.review && <div>
        <p className="sim-warning">{strings.MakerAccessWarning}</p>
        <p>{strings.MakerAdministrator}: {state.review.access.administrator.title}</p>
        <p>{strings.MakerPublishedSnapshot}: <code>{state.review.projection.releaseId}</code></p>
        <ul>{state.review.access.scopes.map(scope => <li key={scope.title}>
          <strong>{scope.title}</strong>{': ' + (scope.title === this.storage.metadataTitle ? strings.MakerReadOnly : strings.MakerContribute)}
          {'; ' + strings.MakerUniqueItems + ': ' + scope.children.length}
          <ul>{scope.assignments.map(grant => <li key={grant.id}>{grant.title + ': ' + grant.roles.map(role => role.title).join(', ')}</li>)}</ul>
        </li>)}</ul>
        <label className="sim-check"><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.MakerAccessAcknowledge}</label>
        {button(strings.MakerApplyAccess, 'CheckMark', () => this.run(async (storage, current) => {
          await storage.apply(state.review);
          if (current()) { this.setState({ ready: true, review: undefined, acknowledged: false, status: strings.MakerAccessApplied }); }
        }), disabled || !state.acknowledged)}
      </div>}
      <h4>{strings.MakerPublishMetadata}</h4><p>{strings.MakerMetadataHelp}</p>
      {button(strings.MakerReviewMetadata, 'View', () => this.run(async (storage, current) => {
        const projection = await storage.previewMetadata();
        if (current()) { this.setState({ projection, metadataAcknowledged: false }); }
      }), disabled || !state.ready)}
      {state.projection && <div>
        <p>{strings.MakerPublishedSnapshot}: <code>{state.projection.releaseId}</code></p>
        <p>{strings.MakerPolicyRevision}: {state.projection.policyRevision}</p>
        <ul>{state.projection.resources.map(resource => <li key={resource.resourceId}>
          {resource.name + ' | ' + resource.kind + ' | ' + resource.fields.length + ' ' + strings.MakerFields}
        </li>)}</ul>
        <details><summary>{strings.MakerMetadataPreview}</summary><pre style={{ maxHeight: 300, overflow: 'auto' }}>
          {JSON.stringify(state.projection, undefined, 2)}</pre></details>
        <label className="sim-check"><input type="checkbox" checked={state.metadataAcknowledged} aria-checked={state.metadataAcknowledged} disabled={disabled}
          onChange={event => this.setState({ metadataAcknowledged: event.currentTarget.checked })} />{strings.MakerMetadataAcknowledge}</label>
        {button(strings.MakerPublishMetadata, 'Upload', () => this.run(async (storage, current) => {
          await storage.publishMetadata(state.projection);
          if (current()) { this.setState({ metadataAcknowledged: false, status: strings.MakerMetadataPublished }); }
        }), disabled || !state.ready || !state.metadataAcknowledged)}
      </div>}
      <h4>{strings.MakerConfigurationTest}</h4><p>{strings.MakerConfigurationHelp}</p>
      <div className="sim-grid">
        <label className="sim-input">{strings.MakerConfigurationId}<input value={state.configurationId} disabled={disabled}
          onChange={event => this.setState({ configurationId: event.currentTarget.value, record: undefined })} /></label>
        <label className="sim-input">{strings.MakerResourceId}<input value={state.resourceId} disabled={disabled}
          onChange={event => this.setState({ resourceId: event.currentTarget.value })} /></label>
        <label className="sim-input">{strings.MakerControlType}<input value={state.controlType} disabled={disabled}
          onChange={event => this.setState({ controlType: event.currentTarget.value })} /></label>
      </div>
      <label className="sim-input">{strings.MakerSettingsJson}<textarea rows={7} value={state.settings} disabled={disabled}
        onChange={event => this.setState({ settings: event.currentTarget.value })} /></label>
      <div className="sim-toolbar">
        {button(strings.MakerLoadConfiguration, 'OpenFile', () => this.run(async (storage, current) => {
          const record = await storage.readConfiguration(state.configurationId);
          if (current()) {
            if (record) {
              this.setState({ record, resourceId: record.value.resourceId, controlType: record.value.controlType,
                settings: JSON.stringify(record.value.settings, undefined, 2), status: strings.MakerConfigurationLoaded });
            } else { this.setState({ record: undefined, status: strings.MakerConfigurationMissing }); }
          }
        }), disabled || !state.ready)}
        {button(strings.MakerSaveConfiguration, 'Save', () => this.run(async (storage, current) => {
          const publication = await storage.publication();
          if (!current()) { throw new Error('Maker storage context changed. Reload before saving configuration.'); }
          const record = await storage.saveConfiguration({
            configurationId: state.configurationId, resourceId: state.resourceId, controlType: state.controlType,
            schemaVersion: state.record ? state.record.value.schemaVersion : 1,
            metadataPublicationId: publication.publicationId, settings: JSON.parse(state.settings)
          }, state.record ? state.record.etag : '');
          if (current()) { this.setState({ record, status: strings.MakerConfigurationSaved }); }
        }), disabled || !state.ready || !state.configurationId || !state.resourceId)}
      </div>
    </section>;
  }
}

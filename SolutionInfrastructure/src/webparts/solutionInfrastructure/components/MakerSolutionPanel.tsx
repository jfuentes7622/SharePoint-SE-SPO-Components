import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution } from '../SharePointStore';
import { SharedMakerStorage, SharedMakerSolution, SharedMakerAccessReview, SharedMakerMigrationReview,
  SharedMakerMigrationReport, SharedMakerMigrationCutover } from '../SharedMakerStorage';
import { MakerProjection, MakerConfigurationRecord } from '../MakerStorage';
import { AccessCandidate, AccessPrincipal } from '../managerAccess';

export interface IMakerSolutionPanelProps {
  store: SharePointStore; stored: StoredSolution; disabled: boolean;
  execute: (action: () => Promise<void>) => Promise<void>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IMakerSolutionPanelState {
  root?: SharedMakerStorage; partition?: SharedMakerSolution; query: string; candidates: AccessCandidate[];
  makers: AccessPrincipal[]; readers: AccessPrincipal[]; review?: SharedMakerAccessReview; acknowledged: boolean;
  projection?: MakerProjection; metadataAcknowledged: boolean; configurationId: string; resourceId: string;
  controlType: string; settings: string; record?: MakerConfigurationRecord; error: string; status: string;
  migration?: SharedMakerMigrationReview; migrationReport?: SharedMakerMigrationReport; migrationAcknowledged?: boolean;
  migrationCutover?: SharedMakerMigrationCutover;
}
export class MakerSolutionPanel extends React.Component<IMakerSolutionPanelProps, IMakerSolutionPanelState> {
  private mounted: boolean = false;
  public constructor(props: IMakerSolutionPanelProps) {
    super(props);
    this.state = { query: '', candidates: [], makers: [], readers: [], acknowledged: false, metadataAcknowledged: false,
      configurationId: '', resourceId: '', controlType: 'Grid', settings: '{}', error: '', status: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.load().catch(error => this.fail(error)); }
  public componentWillUnmount(): void { this.mounted = false; }
  private fail(error: Error): void {
    console.error('[MakerSolutionPanel]', error);
    if (this.mounted) { this.setState({ error: error.message || String(error), review: undefined, acknowledged: false }); }
  }
  private async load(): Promise<void> {
    const root = await this.props.store.sharedMakerStorage(), partition = await this.props.store.sharedMakerSolution(this.props.stored);
    if (this.mounted) { this.setState({ root, partition, review: undefined, acknowledged: false, projection: undefined,
      metadataAcknowledged: false, record: undefined }); }
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) { this.fail(error); throw error; }
    });
  }
  private select(candidate: AccessCandidate, audience: 'makers' | 'readers'): void {
    this.run(async () => {
      const principal = await this.state.root.resolve(candidate);
      if (this.mounted) {
        const selected = this.state[audience].filter(value => value.id !== principal.id).concat([principal]);
        this.setState(current => ({ ...current, makers: audience === 'makers' ? selected : current.makers,
          readers: audience === 'readers' ? selected : current.readers, review: undefined, acknowledged: false }));
      }
    });
  }
  private register(): void {
    this.run(async () => {
      const state = this.state, publication = await state.partition.publication();
      const record = await state.partition.registerConfiguration({ resourceId: state.resourceId, controlType: state.controlType,
        metadataPublicationId: publication.publicationId, schemaVersion: state.record ? state.record.value.schemaVersion : 1,
        settings: JSON.parse(state.settings) });
      if (this.mounted) { this.setState({ record, configurationId: record.value.configurationId, status: strings.SharedMakerRegisteredControl }); }
    });
  }
  private downloadMigration(): void {
    const url = URL.createObjectURL(new Blob([JSON.stringify({ mappingReport: this.state.migrationReport,
      cutover: this.state.migrationCutover }, undefined, 2)], { type: 'application/json' }));
    try {
      const link = document.createElement('a'); link.href = url; link.download = 'maker-migration-' + this.state.migrationReport.migrationId + '.json';
      document.body.appendChild(link);
      try { link.click(); } finally { document.body.removeChild(link); }
    } finally { URL.revokeObjectURL(url); }
  }
  public render(): JSX.Element {
    const state = this.state, button = this.props.renderButton, disabled = this.props.disabled, unavailable = disabled || !state.partition;
    return <section><h3>{strings.SharedMakerSolutionTitle}</h3><p>{strings.SharedMakerSolutionHelp}</p>
      {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      {button(strings.MakerSettingsReload, 'Refresh', () => this.run(() => this.load()), disabled)}
      {state.partition && <div>
        <p>{strings.MakerDestination}: <code>{this.props.store.webUrl}</code></p>
        <p>{strings.SharedMakerWeb}: <code>{state.root.webUrl}</code></p>
        <p>{strings.SharedMakerScope}: <code>{state.partition.scopeKey}</code></p>
        <details><summary>{strings.SharedMakerMigrationTitle}</summary><p>{strings.SharedMakerMigrationHelp}</p>
          {button(strings.SharedMakerMigrationReview, 'View', () => this.run(async () => {
            const migration = await this.props.store.reviewLegacyMakerMigration(this.props.stored);
            if (this.mounted) { this.setState({ migration, migrationReport: undefined, migrationAcknowledged: false,
              migrationCutover: undefined }); }
          }), unavailable)}
          {state.migration && <div><pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.migration, undefined, 2)}</pre>
            <label className="sim-check"><input type="checkbox" checked={!!state.migrationAcknowledged}
              aria-checked={!!state.migrationAcknowledged} disabled={disabled}
              onChange={event => this.setState({ migrationAcknowledged: event.currentTarget.checked })} />{strings.SharedMakerMigrationAcknowledge}</label>
            {button(strings.SharedMakerMigrationCopy, 'Copy', () => this.run(async () => {
              const migrationReport = await this.props.store.copyLegacyMakerMigration(this.props.stored, state.migration);
              if (this.mounted) { this.setState({ migrationReport, migrationAcknowledged: false, status: strings.SharedMakerMigrationCopied }); }
            }), unavailable || !state.migration.ready || !state.migrationAcknowledged || !!state.migrationCutover)}
          </div>}
          {state.migrationReport && <div><pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.migrationReport, undefined, 2)}</pre>
            {button(strings.SharedMakerMigrationDownload, 'Download', () => this.run(async () => this.downloadMigration()), unavailable)}
            {button(strings.SharedMakerMigrationCutover, 'CheckMark', () => this.run(async () => {
              const migrationCutover = await this.props.store.acknowledgeLegacyMakerCutover(this.props.stored, state.migration, state.migrationReport, !!state.migrationAcknowledged);
              if (this.mounted) { this.setState({ migrationAcknowledged: false, migrationCutover,
                status: strings.SharedMakerMigrationComplete }); }
            }), unavailable || !state.migrationAcknowledged || !!state.migrationCutover)}
          </div>}
        </details>
        <label className="sim-input">{strings.SharedMakerSearch}<input value={state.query} disabled={disabled}
          onChange={event => this.setState({ query: event.currentTarget.value, candidates: [] })} /></label>
        {button(strings.SharedMakerFind, 'Search', () => this.run(async () => {
          const candidates = await state.root.search(state.query);
          if (this.mounted) { this.setState({ candidates }); }
        }), unavailable)}
        <ul>{state.candidates.map((candidate, index) => <li key={candidate.key + index}>{candidate.title + ' '}
          {button(strings.SharedMakerSelectMaker, 'Add', () => this.select(candidate, 'makers'), unavailable)}
          {button(strings.SharedMakerSelectReader, 'Add', () => this.select(candidate, 'readers'), unavailable)}
        </li>)}</ul>
        {(['makers', 'readers'] as ('makers' | 'readers')[]).map(audience => <div key={audience}>
          <h4>{audience === 'makers' ? strings.SharedMakerMakers : strings.SharedMakerReaders}</h4>
          <ul>{state[audience].map(principal => <li key={principal.id}>{principal.title + ' '}
            {button(strings.MakerRemove, 'Cancel', () => {
              const selected = state[audience].filter(value => value.id !== principal.id);
              this.setState(current => ({ ...current, makers: audience === 'makers' ? selected : current.makers,
                readers: audience === 'readers' ? selected : current.readers, review: undefined, acknowledged: false }));
            }, disabled)}</li>)}</ul></div>)}
        <p>{strings.SharedMakerAudienceHelp}</p>
        {button(strings.SharedMakerReviewAccess, 'Permissions', () => this.run(async () => {
          const review = await state.partition.reviewAccess(state.makers, state.readers);
          if (this.mounted) { this.setState({ review, acknowledged: false }); }
        }), unavailable)}
        {state.review && <div><pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.review, undefined, 2)}</pre>
          <label className="sim-check"><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged}
            disabled={disabled} onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.SharedMakerAcknowledge}</label>
          {button(strings.SharedMakerApplyAccess, 'Permissions', () => this.run(async () => {
            await state.partition.applyAccess(state.review);
            if (this.mounted) { this.setState({ review: undefined, acknowledged: false, status: strings.SharedMakerApplied }); }
          }), unavailable || !state.acknowledged)}
        </div>}
        <h4>{strings.MakerPublishMetadata}</h4>
        {button(strings.MakerReviewMetadata, 'View', () => this.run(async () => {
          const projection = await state.partition.previewMetadata();
          if (this.mounted) { this.setState({ projection, metadataAcknowledged: false }); }
        }), unavailable)}
        {state.projection && <div><pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.projection, undefined, 2)}</pre>
          <label className="sim-check"><input type="checkbox" checked={state.metadataAcknowledged} aria-checked={state.metadataAcknowledged}
            disabled={disabled} onChange={event => this.setState({ metadataAcknowledged: event.currentTarget.checked })} />{strings.MakerMetadataAcknowledge}</label>
          {button(strings.MakerPublishMetadata, 'Upload', () => this.run(async () => {
            await state.partition.publishMetadata(state.projection);
            if (this.mounted) { this.setState({ metadataAcknowledged: false, status: strings.MakerMetadataPublished }); }
          }), unavailable || !state.metadataAcknowledged)}
        </div>}
        <h4>{strings.SharedMakerControlTitle}</h4><p>{strings.SharedMakerControlHelp}</p>
        <label className="sim-input">{strings.MakerConfigurationId}<input value={state.configurationId} disabled={disabled}
          onChange={event => this.setState({ configurationId: event.currentTarget.value, record: undefined })} /></label>
        <label className="sim-input">{strings.MakerResourceId}<input value={state.resourceId} disabled={disabled}
          onChange={event => this.setState({ resourceId: event.currentTarget.value })} /></label>
        <label className="sim-input">{strings.MakerControlType}<input value={state.controlType} disabled={disabled}
          onChange={event => this.setState({ controlType: event.currentTarget.value })} /></label>
        <label className="sim-input">{strings.MakerSettingsJson}<textarea aria-label={strings.MakerSettingsJson} rows={7}
          value={state.settings} disabled={disabled} onChange={event => this.setState({ settings: event.currentTarget.value })} /></label>
        <div className="sim-toolbar">
          {button(state.record ? strings.SharedMakerCopyControl : strings.SharedMakerRegisterControl, 'Add', () => this.register(), unavailable || !state.resourceId || !state.controlType)}
          {button(strings.MakerLoadConfiguration, 'OpenFile', () => this.run(async () => {
            const record = await state.partition.readConfiguration(state.configurationId);
            if (this.mounted) {
              if (record) {
                this.setState({ record, resourceId: record.value.resourceId, controlType: record.value.controlType,
                  settings: JSON.stringify(record.value.settings, undefined, 2), status: strings.MakerConfigurationLoaded });
              } else { this.setState({ record: undefined, status: strings.MakerConfigurationMissing }); }
            }
          }), unavailable || !state.configurationId)}
          {button(strings.MakerSaveConfiguration, 'Save', () => this.run(async () => {
            const publication = await state.partition.publication();
            const record = await state.partition.saveConfiguration({ ...state.record.value, resourceId: state.resourceId,
              controlType: state.controlType, metadataPublicationId: publication.publicationId, settings: JSON.parse(state.settings) }, state.record.etag);
            if (this.mounted) { this.setState({ record, status: strings.MakerConfigurationSaved }); }
          }), unavailable || !state.record)}
        </div>
        {state.record && <p>{strings.SharedMakerBinding}: <code>{JSON.stringify({
          SolutionId: this.props.stored.definition.id, ScopeKey: state.partition.scopeKey,
          ConfigurationId: state.record.value.configurationId, ResourceId: state.record.value.resourceId, ID: state.record.itemId
        })}</code></p>}
      </div>}
    </section>;
  }
}

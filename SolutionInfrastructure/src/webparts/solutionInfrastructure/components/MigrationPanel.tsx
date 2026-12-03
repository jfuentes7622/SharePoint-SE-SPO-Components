import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, MigrationStage, MigrationMembershipReview, RunReport } from '../SharePointStore';
import { MigrationMapping, MigrationReview } from '../MigrationRestore';
import { SolutionPackage, exportPackage } from '../solutionPackage';

export interface MigrationPanelProps {
  store: SharePointStore; stored: StoredSolution; disabled: boolean; busy: boolean; dirty: boolean; buttonDisplayMode: string;
  execute(action: () => Promise<void>): Promise<void>;
  reload(): Promise<void>;
  download(name: string, bytes: Uint8Array): void;
  progress(report: RunReport): void;
  reviewIssues(value: SolutionPackage): void;
  destinationSelected?: boolean; captureStore?: SharePointStore; captureStored?: StoredSolution;
}
export interface MigrationPanelState {
  stages: MigrationStage[]; selected: string; mappingText: string; review?: MigrationReview;
  memberships?: MigrationMembershipReview; confirmation: string; message: string; inventory?: string; acknowledged: boolean;
  exportReady?: boolean; exportReviewed?: boolean; includeIssues?: boolean;
}
export class MigrationPanel extends React.Component<MigrationPanelProps, MigrationPanelState> {
  private captured: { name: string; bytes: Uint8Array; context: string };
  private contextKey: string;
  public constructor(props: MigrationPanelProps) {
    super(props);
    this.contextKey = this.migrationContext(props);
    this.state = { stages: [], selected: '', mappingText: '{}', confirmation: '', message: '', acknowledged: false };
  }
  private migrationContext(props: MigrationPanelProps): string {
    return JSON.stringify([props.store.storageWebUrl, props.store.webUrl, props.stored.definition.id, props.stored.draftEtag,
      props.stored.currentRelease, props.stored.targetContext, props.stored.targetEtag, props.stored.bindings, props.dirty]);
  }
  public componentWillReceiveProps(next: MigrationPanelProps): void {
    const key = this.migrationContext(next);
    if (key !== this.contextKey) {
      const active = !!this.captured || !!this.state.review || !!this.state.stages.length;
      this.contextKey = key; this.captured = undefined;
      this.setState({ stages: [], selected: '', mappingText: '{}', review: undefined, memberships: undefined,
        confirmation: '', acknowledged: false, inventory: undefined, exportReady: false, exportReviewed: false,
        message: active ? strings.MigrationContextChanged : '' });
    }
  }
  private assertContext(key: string): void {
    if (key !== this.contextKey || key !== this.migrationContext(this.props)) { throw new Error(strings.MigrationContextChanged); }
  }
  private stage(): MigrationStage {
    const stage = this.state.stages.filter(value => value.archiveHash === this.state.selected)[0];
    if (!stage) { throw new Error(strings.MigrationChooseArchive); }
    return stage;
  }
  private mappings(): MigrationMapping {
    const value = JSON.parse(this.state.mappingText);
    if (!value || Array.isArray(value) || typeof value !== 'object') { throw new Error(strings.MigrationMappingJson); }
    return value;
  }
  private button(label: string, icon: string, action: () => Promise<void>, disabled: boolean = false,
    readOnlyWhenDisabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode || 'text';
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.props.busy || this.props.disabled && !readOnlyWhenDisabled}
      onClick={() => this.props.execute(action)}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  public render(): JSX.Element {
    const confirmation = this.props.stored.definition.name + ' @ ' + this.props.store.webUrl;
    return <section aria-label={strings.MigrationTitle}>
      <h3>{strings.MigrationTitle}</h3>
      <p>{strings.MigrationCaptureHelp}</p>
      <p>{strings.MigrationLimitsHelp}</p>
      <label><input type="checkbox" checked={!!this.state.includeIssues} aria-checked={!!this.state.includeIssues} disabled={this.props.disabled}
        onChange={event => { this.captured = undefined; this.setState({ includeIssues: event.currentTarget.checked, exportReady: false, exportReviewed: false }); }} />
        {strings.MigrationIncludeIssues}</label>
      <div className="sim-toolbar">
        {this.button(strings.MigrationCapture, 'Download', async () => {
          const context = this.contextKey;
          this.captured = undefined; this.setState({ exportReady: false, exportReviewed: false });
          const value = await (this.props.captureStore || this.props.store).exportMigration(this.props.captureStored || this.props.stored, !!this.state.includeIssues);
          const bytes = await exportPackage(value);
          this.assertContext(context);
          this.captured = { name: value.solution.abbreviation + '-current-state-migration.zip', bytes, context };
          this.setState({ inventory: JSON.stringify(value.migration, undefined, 2),
            exportReady: true, message: strings.MigrationCaptureReady });
        })}
        {this.button(strings.MigrationRefresh, 'Refresh', async () => {
          const context = this.contextKey;
          const stages = await this.props.store.migrationStages(this.props.stored.definition.id);
          this.assertContext(context);
          this.setState({ stages, selected: stages.length ? stages[0].archiveHash : '', review: undefined, memberships: undefined,
            acknowledged: false, confirmation: '', message: stages.length ? strings.MigrationSelectHelp : strings.MigrationNoStages });
        }, false, true)}
      </div>
      {this.state.exportReady && <div>
        <label><input type="checkbox" checked={!!this.state.exportReviewed} aria-checked={!!this.state.exportReviewed} onChange={event => this.setState({ exportReviewed: event.currentTarget.checked })} />
          {strings.MigrationExportReviewed}</label>
        {this.button(strings.MigrationDownload, 'Download', async () => {
          if (!this.captured || !this.state.exportReviewed) { throw new Error(strings.MigrationReviewBeforeDownload); }
          this.assertContext(this.captured.context);
          this.props.download(this.captured.name, this.captured.bytes);
        }, !this.state.exportReviewed)}
      </div>}
      <p>{strings.MigrationSequence}</p>
      {!!this.state.stages.length && <div>
        <label className="sim-input">{strings.MigrationArchiveHash}<select value={this.state.selected} disabled={this.props.busy} onChange={event => this.setState({
          selected: event.currentTarget.value, review: undefined, memberships: undefined, acknowledged: false, confirmation: '' })}>
          {this.state.stages.map(stage => <option key={stage.archiveHash} value={stage.archiveHash} aria-selected={stage.archiveHash === this.state.selected}>{stage.capturedAt} - {stage.archiveHash}</option>)}
        </select></label>
        <div className="sim-toolbar">
          {this.button(strings.MigrationInspect, 'View', async () => {
            const context = this.contextKey;
            const inventory = await this.props.store.migrationInventory(this.props.stored, this.stage());
            this.assertContext(context);
            this.setState({ inventory: JSON.stringify(inventory.manifest, undefined, 2),
              mappingText: JSON.stringify(inventory.mappings, undefined, 2), review: undefined, memberships: undefined,
              acknowledged: false, message: strings.MigrationMapHelp });
          })}
          {this.button(strings.MigrationResolve, 'Contact', async () => {
            const context = this.contextKey;
            const mappings = this.mappings();
            for (const key of Object.keys(mappings)) { mappings[key] = await this.props.store.migrationPrincipal(mappings[key].id, mappings[key].kind); }
            this.assertContext(context);
            this.setState({ mappingText: JSON.stringify(mappings, undefined, 2), review: undefined, memberships: undefined, acknowledged: false });
          })}
          {this.button(strings.MigrationSaveMappings, 'Save', async () => {
            try {
              await this.props.store.saveMigrationMappings(this.props.stored, this.stage(), this.mappings());
              this.setState({ message: strings.MigrationMappingsSaved });
            } finally { await this.props.reload(); }
          })}
          {this.button(strings.MigrationLoadMappings, 'OpenFolderHorizontal', async () => {
            const context = this.contextKey;
            const mappings = await this.props.store.loadMigrationMappings(this.props.stored, this.stage());
            this.assertContext(context);
            this.setState({ mappingText: JSON.stringify(mappings, undefined, 2), review: undefined, memberships: undefined,
              acknowledged: false, confirmation: '', message: strings.MigrationMappingsLoaded });
          })}
          {this.button(strings.MigrationReviewMemberships, 'Group', async () => {
            const context = this.contextKey;
            const memberships = await this.props.store.reviewMigrationMemberships(this.props.stored, this.stage(), this.mappings());
            this.assertContext(context);
            this.setState({ memberships, review: undefined, acknowledged: false, confirmation: '' });
          })}
          {this.button(strings.MigrationReviewRestore, 'ReviewSolid', async () => {
            if (this.props.destinationSelected === false) { throw new Error(strings.ContentChooseDestination); }
            const context = this.contextKey;
            const review = await this.props.store.reviewMigration(this.props.stored, this.stage(), this.mappings());
            this.assertContext(context);
            this.setState({ review, memberships: undefined, acknowledged: false, confirmation: '', message: strings.MigrationRestoreReviewed });
          })}
          {this.button(strings.MigrationLoadRecovery, 'History', async () => {
            const context = this.contextKey;
            const recovery = await this.props.store.migrationRecovery(this.props.stored, this.stage());
            this.assertContext(context);
            if (!recovery) { throw new Error(strings.MigrationNoRecovery); }
            this.setState({ review: recovery.journal.review, mappingText: JSON.stringify(recovery.journal.review.mappings, undefined, 2),
              memberships: undefined, acknowledged: false, confirmation: '',
              message: strings.MigrationRetainedRun + ' ' + recovery.token + '. ' + strings.MigrationRecoveryHelp });
          }, false, true)}
          {this.button(strings.MigrationReviewIssues, 'Bug', async () => {
            const context = this.contextKey;
            const value = await this.props.store.migrationIssueContents(this.props.stored, this.stage());
            this.assertContext(context); this.props.reviewIssues(value);
          })}
        </div>
        <label className="sim-input">{strings.MigrationMappings}
          <textarea rows={10} value={this.state.mappingText} disabled={this.props.disabled}
            onChange={event => this.setState({ mappingText: event.currentTarget.value, review: undefined, memberships: undefined, acknowledged: false })} />
        </label>
      </div>}
      {this.state.inventory && <details><summary>{strings.MigrationInventory}</summary><pre>{this.state.inventory}</pre></details>}
      {(this.state.review || this.state.memberships) && <div>
        <p className="sim-warning">{strings.MigrationDestination} {this.props.store.webUrl}. {strings.MigrationArchive} {this.state.selected}.
          {' ' + strings.MigrationMarkerHelp}</p>
        <details open={true}><summary>{strings.MigrationExactChanges}</summary><pre>{JSON.stringify(this.state.review || this.state.memberships, undefined, 2)}</pre></details>
        <label><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} /> {strings.MigrationAcknowledgment}</label>
        <label className="sim-input">{strings.MigrationTypeExactly} {confirmation}<input value={this.state.confirmation}
          onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>
        <div className="sim-toolbar">
          {this.state.memberships && this.button(strings.MigrationApplyMemberships, 'Group', async () => {
            try {
              await this.props.store.applyMigrationMemberships(this.props.stored, this.stage(), this.state.memberships, this.state.confirmation);
              this.setState({ memberships: undefined, acknowledged: false, confirmation: '', message: strings.MigrationMembershipsDone });
            } finally { await this.props.reload(); }
          }, !this.state.acknowledged || this.state.confirmation !== confirmation)}
          {this.state.review && this.button(strings.MigrationRestore, 'Upload', async () => {
            try {
              await this.props.store.restoreMigrationContent(this.props.stored, this.stage(), this.state.review, this.state.confirmation, this.props.progress);
              this.setState({ review: undefined, acknowledged: false, confirmation: '', message: strings.MigrationRestoreDone });
            } finally { await this.props.reload(); }
          }, !this.state.acknowledged || this.state.confirmation !== confirmation || this.props.disabled && !this.props.stored.runId)}
        </div>
      </div>}
      <p role="status">{this.state.message}</p>
    </section>;
  }
}

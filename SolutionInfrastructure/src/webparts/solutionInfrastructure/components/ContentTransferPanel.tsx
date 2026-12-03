import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, DeploymentContentTransfer, MigrationStage, RunReport } from '../SharePointStore';
import { MigrationMapping, MigrationReview } from '../MigrationRestore';
import { exportPackage } from '../solutionPackage';

export interface ContentTransferPanelProps {
  store: SharePointStore; stored: StoredSolution; disabled: boolean; busy: boolean; buttonDisplayMode: string;
  execute(action: () => Promise<void>): Promise<void>;
  reload(): Promise<void>;
  download(name: string, bytes: Uint8Array): void;
  progress(report: RunReport): void;
  destinationSelected?: boolean;
}
export interface ContentTransferPanelState {
  stages: MigrationStage[]; selected: string; mappingText: string; review?: MigrationReview;
  inventory: string; acknowledged: boolean; confirmation: string; exportReviewed: boolean; message: string;
}
export class ContentTransferPanel extends React.Component<ContentTransferPanelProps, ContentTransferPanelState> {
  private transfer: DeploymentContentTransfer;
  private transferContext: string;
  public constructor(props: ContentTransferPanelProps) {
    super(props);
    this.transferContext = this.contextKey(props);
    this.state = { stages: [], selected: '', mappingText: '{}', inventory: '', acknowledged: false,
      confirmation: '', exportReviewed: false, message: '' };
  }
  private contextKey(props: ContentTransferPanelProps): string {
    return JSON.stringify([props.store.storageWebUrl, props.store.webUrl, props.stored.definition, props.stored.draftEtag,
      props.stored.currentRelease, props.stored.bindings, props.stored.targetContext, props.stored.targetEtag]);
  }
  public componentWillReceiveProps(next: ContentTransferPanelProps): void {
    const context = this.contextKey(next);
    if (context !== this.transferContext) {
      const active = !!this.transfer || !!this.state.review || !!this.state.stages.length;
      this.transferContext = context; this.transfer = undefined;
      this.setState({ stages: [], selected: '', mappingText: '{}', review: undefined, inventory: '', acknowledged: false,
        confirmation: '', exportReviewed: false, message: active ? strings.ContentContextChanged : '' });
    }
  }
  private assertContext(context: string): void {
    if (context !== this.transferContext || context !== this.contextKey(this.props)) { throw new Error(strings.ContentContextChanged); }
  }
  private setTransfer(transfer: DeploymentContentTransfer): void {
    const mappings: MigrationMapping = {};
    transfer.value.migration.principals.forEach(principal => {
      mappings[principal.key] = { id: 0, login: '', kind: principal.kind, name: principal.name };
    });
    this.transfer = transfer;
    this.setState({ mappingText: JSON.stringify(mappings, undefined, 2), inventory: JSON.stringify(transfer.value.migration, undefined, 2),
      review: undefined, acknowledged: false, confirmation: '', exportReviewed: false, message: strings.ContentCaptured });
  }
  private mappings(): MigrationMapping {
    const mappings = JSON.parse(this.state.mappingText);
    if (!mappings || Array.isArray(mappings) || typeof mappings !== 'object') { throw new Error(strings.MigrationMappingJson); }
    return mappings;
  }
  private stage(): MigrationStage {
    const stage = this.state.stages.filter(value => value.archiveHash === this.state.selected)[0];
    if (!stage) { throw new Error(strings.MigrationChooseArchive); }
    return stage;
  }
  private button(label: string, icon: string, action: () => Promise<void>, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode || 'text';
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.props.disabled || this.props.busy}
      onClick={() => this.props.execute(action)}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private async recover(transfer: DeploymentContentTransfer): Promise<void> {
    const context = this.transferContext;
    const recovery = await this.props.store.migrationRecovery(this.props.stored, transfer.stage);
    this.assertContext(context);
    if (!recovery) { throw new Error(strings.MigrationNoRecovery); }
    this.setTransfer(transfer);
    this.setState({ review: recovery.journal.review, mappingText: JSON.stringify(recovery.journal.review.mappings, undefined, 2),
      message: strings.ContentRecoveryHelp });
  }
  public render(): JSX.Element {
    const confirmation = this.props.stored.definition.name + ' @ ' + this.props.store.webUrl;
    return <section className="sim-data" aria-label={strings.ContentTitle}>
      <h3>{strings.ContentTitle}</h3>
      <p>{strings.ContentCopyFromSourceHelp}</p>
      <details><summary>{strings.ContentTechnicalDetails}</summary><p>{strings.ContentSecurityHelp}</p><p>{strings.MigrationLimitsHelp}</p></details>
      <p><strong>{strings.MigrationDestination} </strong><code>{this.props.destinationSelected === false ?
        strings.ContentChooseDestination : this.props.store.webUrl}</code></p>
      <h4>{strings.ContentCopyFromSource}</h4>
      <div className="sim-toolbar">
        {this.button(strings.ContentCapture, 'Copy', async () => {
          const context = this.transferContext;
          const transfer = await this.props.store.captureDeploymentContent(this.props.stored);
          this.assertContext(context); this.setTransfer(transfer);
        }, !!this.props.stored.runId)}
      </div>
      <h4>{strings.ContentImportedPackage}</h4><p>{strings.ContentImportHelp}</p>
      <div className="sim-toolbar">
        {this.button(strings.ContentRefreshImports, 'Refresh', async () => {
          const context = this.transferContext;
          const stages = await this.props.store.migrationStages(this.props.stored.definition.id, true);
          this.assertContext(context);
          this.transfer = undefined;
          this.setState({ stages, selected: stages.length ? stages[0].archiveHash : '', review: undefined, inventory: '',
            acknowledged: false, confirmation: '', message: stages.length ? strings.MigrationSelectHelp : strings.MigrationNoStages });
        })}
      </div>
      <h4>{strings.ContentRecoverCopy}</h4><p>{strings.ContentRecoverHelp}</p>
      <div className="sim-toolbar">
        {this.button(strings.ContentLoadLiveRecovery, 'History', async () => {
          const context = this.transferContext;
          const transfer = await this.props.store.liveDeploymentContentRecovery(this.props.stored);
          this.assertContext(context); await this.recover(transfer);
        }, this.props.destinationSelected === false)}
      </div>
      {!!this.state.stages.length && <div>
        <label className="sim-input">{strings.MigrationArchiveHash}<select value={this.state.selected} disabled={this.props.busy}
          onChange={event => {
            this.transfer = undefined;
            this.setState({ selected: event.currentTarget.value, review: undefined, inventory: '', acknowledged: false, confirmation: '', exportReviewed: false });
          }}>
          {this.state.stages.map(stage => <option key={stage.archiveHash} value={stage.archiveHash}
            aria-selected={stage.archiveHash === this.state.selected}>{stage.capturedAt} - {stage.archiveHash}</option>)}
        </select></label>
        <div className="sim-toolbar">
          {this.button(strings.ContentInspectImport, 'View', async () => {
            const context = this.transferContext;
            const transfer = await this.props.store.deploymentContentArchive(this.stage());
            this.assertContext(context); this.setTransfer(transfer);
          })}
          {this.button(strings.ContentLoadImportRecovery, 'History', async () => {
            await this.recover(await this.props.store.deploymentContentArchive(this.stage()));
          })}
        </div>
      </div>}
      {this.transfer && <div>
        <details><summary>{strings.MigrationInventory}</summary><pre>{this.state.inventory}</pre></details>
        <p>{strings.ContentMappingHelp}</p>
        <label className="sim-input">{strings.MigrationMappings}<textarea rows={7} value={this.state.mappingText} disabled={this.props.busy}
          onChange={event => this.setState({ mappingText: event.currentTarget.value, review: undefined, acknowledged: false, confirmation: '' })} /></label>
        <div className="sim-toolbar">
          {this.button(strings.MigrationResolve, 'People', async () => {
            const context = this.transferContext; const mappings = this.mappings();
            for (const key of Object.keys(mappings)) {
              mappings[key] = await this.props.store.migrationPrincipal(mappings[key].id, mappings[key].kind);
            }
            this.assertContext(context);
            this.setState({ mappingText: JSON.stringify(mappings, undefined, 2), review: undefined, acknowledged: false, confirmation: '' });
          }, !!this.props.stored.runId || this.props.destinationSelected === false)}
          {this.button(strings.ContentReview, 'CheckMark', async () => {
            const context = this.transferContext;
            const review = await this.props.store.reviewDeploymentContent(this.props.stored, this.transfer, this.mappings());
            this.assertContext(context);
            this.setState({ review, acknowledged: false, confirmation: '', message: strings.ContentReviewed });
          }, !!this.props.stored.runId || this.props.destinationSelected === false)}
        </div>
        <label><input type="checkbox" checked={this.state.exportReviewed} aria-checked={this.state.exportReviewed}
          disabled={this.props.busy} onChange={event => this.setState({ exportReviewed: event.currentTarget.checked })} />{strings.ContentExportAcknowledgment}</label>
        <div className="sim-toolbar">{this.button(strings.ContentExport, 'Download', async () => {
          const context = this.transferContext; const transfer = this.transfer;
          const bytes = await exportPackage(transfer.value);
          this.assertContext(context);
          this.props.download(transfer.value.solution.abbreviation + '-deployment-content.zip', bytes);
        }, !this.state.exportReviewed)}</div>
      </div>}
      {this.state.review && <div>
        <p className="sim-warning">{strings.MigrationMarkerHelp}</p>
        <details open={true}><summary>{strings.MigrationExactChanges}</summary><pre>{JSON.stringify(this.state.review, undefined, 2)}</pre></details>
        <label><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged}
          disabled={this.props.busy} onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ContentCopyAcknowledgment}</label>
        <label className="sim-input">{strings.MigrationTypeExactly} <code>{confirmation}</code>
          <input value={this.state.confirmation} disabled={this.props.busy}
            onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>
        <div className="sim-toolbar">{this.button(strings.ContentCopy, 'Upload', async () => {
          try {
            await this.props.store.copyDeploymentContent(this.props.stored, this.transfer, this.state.review, this.state.confirmation, this.props.progress);
            this.transfer = undefined;
            this.setState({ review: undefined, acknowledged: false, confirmation: '', inventory: '', message: strings.ContentCompleted });
          } finally { await this.props.reload(); }
        }, this.props.destinationSelected === false || !this.state.acknowledged || this.state.confirmation !== confirmation || !!this.state.review.blockers.length)}</div>
      </div>}
      <p role="status">{this.state.message}</p>
    </section>;
  }
}

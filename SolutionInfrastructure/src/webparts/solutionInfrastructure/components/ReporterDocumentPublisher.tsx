import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, SolutionDocument } from '../engine';
import { ReporterDocumentStore, ReporterDocumentSetup, ReporterDocumentAccessReview, ReporterDocumentPublishReview } from '../ReporterDocumentStore';
import { ReporterDocument, reporterDocumentRevision } from '../reporterDocuments';

export interface IReporterDocumentPublisherProps {
  store: ReporterDocumentStore; solutionId: string; contextKey: string; buttonDisplayMode: string; disabled: boolean;
  source: () => Promise<SolutionDefinition>;
  content: (solutionId: string, document: SolutionDocument) => Promise<Uint8Array>;
  execute: (action: () => Promise<void>) => Promise<void>;
  documentId?: string;
  releaseAvailable?: boolean; onOpenSettings?: () => void;
  onChanged?: () => void;
}
export interface IReporterDocumentPublisherState {
  busy: boolean; error: string; status: string; reviewed: boolean;
  setup?: ReporterDocumentSetup; access?: ReporterDocumentAccessReview; publication?: ReporterDocumentPublishReview;
  bytes?: Uint8Array; withdrawal?: { document: ReporterDocument; fingerprint: string };
  source?: SolutionDefinition; documentId: string; published?: ReporterDocument[];
  visibility: string;
}
export class ReporterDocumentPublisher extends React.Component<IReporterDocumentPublisherProps, IReporterDocumentPublisherState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IReporterDocumentPublisherProps) {
    super(props); this.state = { busy: false, error: '', status: '', reviewed: false, documentId: '', visibility: '' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: IReporterDocumentPublisherProps): void {
    if (next.contextKey !== this.props.contextKey || next.documentId !== this.props.documentId) {
      this.clearReview(); this.setState({ source: undefined, documentId: '', published: undefined, status: '', error: '', visibility: '' });
    }
  }
  private clearReview(): void {
    this.setState({ setup: undefined, access: undefined, publication: undefined, withdrawal: undefined, bytes: undefined, reviewed: false });
  }
  private async work(action: () => Promise<void>): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    let failure: Error;
    try {
      await this.props.execute(async () => { try { await action(); } catch (error) { failure = error; throw error; } });
    } catch (error) {
      failure = error;
    } finally {
      if (failure) {
        console.error('[ReporterDocumentPublisher]', failure);
        if (this.mounted) { this.clearReview(); this.setState({ error: failure.message || String(failure) }); }
      }
      this.working = false; if (this.mounted) { this.setState({ busy: false }); }
    }
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.props.disabled || this.state.busy} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private async load(): Promise<void> {
    const source = await this.props.source();
    if (source.id !== this.props.solutionId || !source.releaseId) { throw new Error(strings.ReporterDocumentsPublishedRequired); }
    const published = await this.props.store.reviewPublished();
    const documents = (source.documents || []).filter(value => !this.props.documentId || value.id === this.props.documentId);
    if (this.mounted) { this.setState({ source, published: published.filter(value => value.solutionId === this.props.solutionId &&
      (!this.props.documentId || value.documentId === this.props.documentId)),
      documentId: documents.length ? documents[0].id : '' }); }
  }
  private async loadVisibility(): Promise<ReporterDocument[]> {
    this.setState({ published: undefined });
    const contextKey = this.props.contextKey; const documentId = this.props.documentId;
    const published = (await this.props.store.reviewPublished()).filter(value =>
      value.solutionId === this.props.solutionId && value.documentId === documentId);
    if (!this.mounted || contextKey !== this.props.contextKey || documentId !== this.props.documentId) {
      throw new Error(strings.ReporterDocumentsChanged);
    }
    if (published.length > 1) { throw new Error(strings.ReporterDocumentsPartial); }
    this.setState({ published }); return published;
  }
  private async reviewVisibility(): Promise<void> {
    this.clearReview();
    const published = await this.loadVisibility();
    if (this.state.visibility === 'private') {
      if (!published.length) { this.setState({ status: strings.DocumentAlreadyPrivate }); return; }
      const fingerprint = await this.props.store.previewWithdraw(published[0]);
      this.setState({ withdrawal: { document: published[0], fingerprint } }); return;
    }
    if (this.state.visibility !== 'shared' || this.props.releaseAvailable === false) {
      throw new Error(strings.ReporterDocumentsPublishedRequired);
    }
    const source = await this.props.source();
    const document = (source.documents || []).filter(value => value.id === this.props.documentId)[0];
    if (source.id !== this.props.solutionId || !source.releaseId || !document) {
      throw new Error(strings.DocumentPublishBeforeSharing);
    }
    const bytes = await this.props.content(source.id, document);
    const publication = await this.props.store.previewPublish(reporterDocumentRevision(source.id, source.releaseId, document), bytes);
    this.setState({ publication, bytes });
  }
  private async confirm(): Promise<void> {
    if (!this.state.reviewed) { throw new Error(strings.ReporterDocumentsReviewRequired); }
    const store = this.props.store;
    if (this.state.setup) {
      await store.initialize(this.state.setup);
    } else if (this.state.access) {
      await store.applyAccess(this.state.access);
    } else if (this.state.publication) {
      const publication = this.state.publication; const bytes = this.state.bytes; const contextKey = this.props.contextKey;
      const source = await this.props.source();
      const document = (source.documents || []).filter(value => value.id === publication.revision.documentId)[0];
      if (this.props.contextKey !== contextKey || this.state.publication !== publication || !document ||
          source.id !== publication.revision.solutionId || source.releaseId !== publication.revision.releaseId ||
          JSON.stringify(reporterDocumentRevision(source.id, source.releaseId, document)) !== JSON.stringify(publication.revision)) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
      await store.publish(publication, bytes);
    } else if (this.state.withdrawal) {
      await store.withdraw(this.state.withdrawal.document, this.state.withdrawal.fingerprint);
    } else { throw new Error(strings.ReporterDocumentsReviewRequired); }
    this.clearReview(); this.setState({ status: '', published: undefined });
    if (this.props.documentId) {
      await this.loadVisibility(); this.setState({ status: strings.DocumentVisibilityRefreshed });
    } else { this.setState({ status: strings.ReporterDocumentsActionCompleted }); }
    if (this.props.onChanged) { this.props.onChanged(); }
  }
  public render(): JSX.Element {
    if (this.props.documentId) { return this.renderSharing(); }
    return <details><summary>{strings.ReporterDocumentsPublishTitle}</summary>{this.renderSharing()}</details>;
  }
  private renderSharing(): JSX.Element {
    const pending = !!(this.state.setup || this.state.access || this.state.publication || this.state.withdrawal);
    const documents = this.state.source ? (this.state.source.documents || []).filter(value =>
      !this.props.documentId || value.id === this.props.documentId) : [];
    return <section aria-label={strings.ReporterDocumentsPublishTitle} aria-busy={this.state.busy}>
      {!this.props.documentId && <p>{strings.ReporterDocumentsPublishHelp}</p>}
      {!!this.state.error && <div role="alert">
        <p className="sim-error">{this.state.error}</p>
        <p>{strings.ReporterDocumentsSharingErrorHelp}</p>
      </div>}
      <p role="status">{this.state.status}</p>
      {this.props.documentId && <div>
        <p>{strings.DocumentVisibilityHelp}</p>
        <p role="status">{strings.DocumentCurrentVisibility}: {' '}
          {this.state.published ? this.state.published.length ? strings.DocumentShared : strings.DocumentPrivate : strings.DocumentVisibilityUnchecked}</p>
        <label className="sim-input">{strings.DocumentVisibilityAction}
          <select value={this.state.visibility} disabled={pending || this.state.busy || this.props.disabled}
            onChange={event => { this.clearReview(); this.setState({ visibility: event.currentTarget.value, status: '' }); }}>
            <option value="" aria-selected={!this.state.visibility}>{strings.DocumentSelectVisibility}</option>
            <option value="private" aria-selected={this.state.visibility === 'private'}>{strings.DocumentMakePrivate}</option>
            <option value="shared" aria-selected={this.state.visibility === 'shared'}>{strings.DocumentShareReadOnly}</option>
          </select>
        </label>
        {this.props.releaseAvailable === false && <p className="sim-note">{strings.DocumentPublishBeforeSharing}</p>}
        <div className="sim-toolbar">
          {this.button(strings.DocumentCheckVisibility, 'Refresh', () => this.work(async () => { this.clearReview(); await this.loadVisibility(); }), pending)}
          {this.button(strings.DocumentReviewVisibility, 'Permissions', () => this.work(() => this.reviewVisibility()),
            pending || !this.state.visibility || this.state.visibility === 'shared' && this.props.releaseAvailable === false)}
        </div>
      </div>}
      <details><summary>{strings.DocumentSharingAdministration}</summary>
      <p>{strings.ReporterDocumentsStorageRecovery}</p>
      {this.props.onOpenSettings && this.button(strings.OpenSettings, 'Settings', this.props.onOpenSettings)}
      <div className="sim-toolbar">
        {this.button(strings.ReporterDocumentsReviewSetup, 'Settings', () => this.work(async () => {
          this.clearReview(); const setup = await this.props.store.previewSetup(); this.setState({ setup });
        }), pending)}
        {this.button(strings.ReporterDocumentsReviewAccess, 'Permissions', () => this.work(async () => {
          this.clearReview(); const access = await this.props.store.previewAccess(); this.setState({ access });
        }), pending)}
      </div>
      </details>
      {!this.props.documentId && <div className="sim-toolbar">
        {this.button(strings.ReporterDocumentsLoadPublished, 'Refresh', () => this.work(async () => { this.clearReview(); await this.load(); }), pending)}
      </div>}
      {this.state.source && <div>
        <p>{strings.CurrentRelease}: {this.state.source.releaseId}</p>
        <label className="sim-input">{strings.Documents}<select value={this.state.documentId} disabled={pending || this.state.busy || this.props.disabled}
          onChange={event => { this.clearReview(); this.setState({ documentId: event.currentTarget.value }); }}>
          {documents.map(document => <option key={document.id} value={document.id} aria-selected={document.id === this.state.documentId}>{document.name} ({document.revision})</option>)}
        </select></label>
        {this.button(strings.ReporterDocumentsReviewPublication, 'Upload', () => this.work(async () => {
          const source = await this.props.source();
          const document = (source.documents || []).filter(value => value.id === this.state.documentId)[0];
          if (!document || source.id !== this.props.solutionId) { throw new Error(strings.ReporterDocumentsChanged); }
          const bytes = await this.props.content(source.id, document);
          const publication = await this.props.store.previewPublish(reporterDocumentRevision(source.id, source.releaseId, document), bytes);
          this.setState({ publication, bytes });
        }), pending || !this.state.documentId)}
      </div>}
      {!this.props.documentId && this.state.published && <ul>{this.state.published.map(document => <li key={document.documentId}>
        {document.name} ({document.revision}) — {document.category}
        {this.button(strings.ReporterDocumentsReviewWithdrawal + ': ' + document.name, 'Undo', () => this.work(async () => {
          const fingerprint = await this.props.store.previewWithdraw(document); this.setState({ withdrawal: { document, fingerprint } });
        }), pending)}
      </li>)}</ul>}
      {pending && <div className="sim-warning">
        <h4>{strings.ReporterDocumentsActionReview}</h4>
        {this.state.setup && <div><p>{this.state.setup.libraryName}: {strings.ReporterDocumentsSetupReviewHelp}</p>
          {!!this.state.setup.legacyCount && <p role="alert">{strings.ReporterDocumentsLegacyWarning} ({this.state.setup.legacyCount})
            {' '}<a href={this.state.setup.legacyUrl} target="_blank" rel="noopener noreferrer">{strings.ReporterDocumentsLegacyReview}</a>
          </p>}
        </div>}
        {this.state.access && <div><p>{strings.ReporterDocumentsAccessReviewHelp}</p>
          <h4>{strings.AccessCurrent}</h4><ul>{this.state.access.existing.map(grant =>
            <li key={grant.principalId}>{grant.title}: {grant.roleIds.join(', ')}</li>)}</ul>
          <h4>{strings.AccessProposed}</h4><ul>{this.state.access.audience.map(grant =>
            <li key={grant.principalId}>{grant.title}: {grant.roleId}</li>)}</ul>
        </div>}
        {this.state.publication && <div>
          <p>{this.state.publication.revision.name} | {this.state.publication.revision.category} | {this.state.publication.revision.revision} | {this.state.publication.revision.size}</p>
          <p>{strings.CurrentRelease}: {this.state.publication.revision.releaseId}</p>
          <p>SHA256: {this.state.publication.revision.sha256}</p>
          <h4>{strings.AccessProposed}</h4>
          <ul>{(this.state.publication.audience || []).map(grant =>
            <li key={grant.principalId}>{grant.title}: {grant.roleId}</li>)}</ul>
          <p>{strings.ReporterDocumentsReplacing}: {this.state.publication.replacing.map(value => value.name + ' (' + value.revision + ')').join(', ') || strings.NoRelease}</p>
          <p>{strings.ReporterDocumentsPublicationReviewHelp}</p>
        </div>}
        {this.state.withdrawal && <p>{this.state.withdrawal.document.name}: {strings.ReporterDocumentsWithdrawalReviewHelp}</p>}
        <label className="sim-check"><input type="checkbox" checked={this.state.reviewed} aria-checked={this.state.reviewed} disabled={this.state.busy || this.props.disabled}
          onChange={event => this.setState({ reviewed: event.currentTarget.checked })} />{strings.ReporterDocumentsConfirmReview}</label>
        <div className="sim-toolbar">
          {this.button(strings.ReporterDocumentsConfirmAction, 'CheckMark', () => this.work(async () => this.confirm()), !this.state.reviewed)}
          {this.button(strings.ViewCancel, 'Cancel', () => this.clearReview())}
        </div>
      </div>}
    </section>;
  }
}

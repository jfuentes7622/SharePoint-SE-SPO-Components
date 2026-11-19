import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { IssueStore, IssueSaveError } from '../IssueStore';
import { IssueAttachment, attachmentManifest, validateAttachmentName, validateAttachmentSet } from '../issueEvidence';
import { IssueCatalog, IssueRecord, IssueComment, IssueInput, issueTypes, issueStatuses, issueSeverities, closedIssue } from '../issueModel';
import { AccessCandidate } from '../managerAccess';
import { Pager, historyPageSize } from './Pager';
import { ReporterDocumentsPanel } from './ReporterDocumentsPanel';
import { SolutionHelpButton } from './SolutionHelpButton';
import { ManagerModal } from './ManagerDialog';
import './Manager.css';

export interface IIssuesPanelProps { store: IssueStore; solutionId?: string; buttonDisplayMode: string; disabled?: boolean;
  reporterMode?: boolean; useSiteTheme?: boolean; runs?: { id: string; label: string }[]; }
export interface IIssuesPanelState {
  busy: boolean; ready: boolean; error: string; status: string; catalogs: IssueCatalog[]; solutionId: string;
  issues: IssueRecord[]; page: number; filter: string; issue?: IssueRecord; comments: IssueComment[]; comment: string;
  input?: IssueInput; query: string; candidates: AccessCandidate[]; assignee: string;
  evidence: IssueAttachment[]; pendingEvidence: { name: string; bytes: Uint8Array; resume: boolean }[];
  removeEvidence?: IssueAttachment; removeEvidenceReviewed: boolean; creationUncertain: boolean;
  documentsTab?: boolean; journalWarning: string; commentUncertain: boolean;
}
export class IssuesPanel extends React.Component<IIssuesPanelProps, IIssuesPanelState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private returnFocus: HTMLElement;
  public constructor(props: IIssuesPanelProps) {
    super(props);
    this.state = { busy: false, ready: false, error: '', status: '', catalogs: [], solutionId: props.solutionId || '', issues: [],
      page: 0, filter: props.reporterMode ? 'all' : 'open', comments: [], comment: '', query: '', candidates: [], assignee: '', evidence: [], pendingEvidence: [],
      removeEvidenceReviewed: false, creationUncertain: false, journalWarning: '', commentUncertain: false };
  }
  public componentDidMount(): void { this.mounted = true; this.refresh(); }
  public componentDidUpdate(previous: IIssuesPanelProps): void {
    if (previous.disabled && !this.props.disabled && !this.state.ready && !this.state.error) { this.refresh(); }
  }
  public componentWillUnmount(): void { this.mounted = false; }
  private async work(action: () => Promise<void>): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    try { await action(); } catch (error) {
      console.error('[SolutionIssues]', error);
      if (this.mounted) { this.setState({ error: error.message || String(error) }); }
    } finally { this.working = false; if (this.mounted) { this.setState({ busy: false }); } }
  }
  private catalog(): IssueCatalog { return this.state.catalogs.filter(value => value.solutionId === this.state.solutionId)[0]; }
  public refresh(): Promise<void> {
    return this.work(async () => {
      if (this.mounted) { this.setState({ ready: false }); }
      const ready = await this.props.store.connect();
      if (!ready) { this.setState({ ready: false, catalogs: [], issues: [], status: strings.IssuesNotInitialized }); return; }
      const catalogs = await this.props.store.catalogs();
      const catalog = catalogs.filter(value => value.solutionId === (this.props.solutionId || this.state.solutionId))[0] ||
        (!this.props.solutionId ? catalogs[0] : undefined);
      let journalWarning = this.props.store.journalStatus;
      if (catalog && this.props.store.journalReady) {
        try { journalWarning = (await this.props.store.retryJournal(catalog, this.props.reporterMode)).warning; } catch (error) {
          journalWarning = strings.JournalRecoveryFailed + ' ' + (error.message || String(error));
        }
      }
      const issues = catalog ? await this.props.store.issues(catalog, this.props.reporterMode) : [];
      if (this.mounted) { this.setState({ ready, catalogs, issues, solutionId: catalog ? catalog.solutionId : this.props.solutionId || '',
        page: 0, issue: undefined, input: undefined, comments: [], comment: '', evidence: [], pendingEvidence: [], removeEvidence: undefined,
        creationUncertain: false, commentUncertain: false, journalWarning, status: catalog ? '' : strings.IssuesCatalogMissing }); }
    });
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.state.busy || this.props.disabled} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private update(values: Partial<IssueInput>): void { this.setState({ input: { ...this.state.input, ...values } }); }
  private visible(): IssueRecord[] {
    return this.state.issues.filter(issue => (!this.props.reporterMode || issue.authorId === this.props.store.currentUserId) &&
      (this.state.filter === 'all' ||
      this.state.filter === 'open' && !closedIssue(issue.status) || this.state.filter === 'closed' && closedIssue(issue.status) ||
      this.state.filter === 'mine' && issue.authorId === this.props.store.currentUserId ||
      this.state.filter === 'assigned' && issue.assignedToId === this.props.store.currentUserId || this.state.filter === issue.type));
  }
  private edit(issue?: IssueRecord): void {
    this.returnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    const input: IssueInput = issue ? { title: issue.title, description: issue.description, type: issue.type, severity: issue.severity,
      status: issue.status, assignedToId: issue.assignedToId, foundIn: issue.foundIn, fixedIn: issue.fixedIn, related: issue.related, runId: issue.runId } :
      { title: '', description: '', type: 'Bug', severity: 'Medium', status: 'New', assignedToId: 0, foundIn: '', fixedIn: '', runId: '' };
    this.setState({ issue, input, comments: [], comment: '', candidates: [], query: '', assignee: issue ? issue.assignedTo : '',
      evidence: [], pendingEvidence: [], removeEvidence: undefined, removeEvidenceReviewed: false, creationUncertain: false, commentUncertain: false });
    if (issue) { this.work(async () => {
      const results = await Promise.all([this.props.store.comments(issue),
        this.props.store.attachmentsReady ? this.props.store.attachments(this.catalog(), issue) : Promise.resolve<IssueAttachment[]>([])]);
      if (this.mounted) { this.setState({ comments: results[0], evidence: results[1] }); }
    }); }
  }
  private stageFiles(event: React.FormEvent<HTMLInputElement>): void {
    const input = event.currentTarget; const files: File[] = [];
    for (let index = 0; input.files && index < input.files.length; index++) { files.push(input.files[index]); }
    input.value = '';
    if (!files.length) { return; }
    this.work(async () => {
      const pending = this.state.pendingEvidence.slice();
      if (files.length + pending.length + this.state.evidence.length > 20 ||
          files.reduce((total, file) => total + file.size, 0) + pending.reduce((total, file) => total + file.bytes.length, 0) +
          this.state.evidence.reduce((total, file) => total + file.size, 0) > 100000000) {
        throw new Error(strings.IssuesEvidenceLimits);
      }
      files.forEach(file => validateAttachmentName(file.name));
      for (const file of files) {
        if (file.size > 20000000) { throw new Error(strings.IssuesEvidenceLimits); }
        const bytes = await new Promise<Uint8Array>((resolve, reject) => {
          const reader = new FileReader(); reader.onload = () => {
            if (!(reader.result instanceof ArrayBuffer)) { reject(new Error(strings.IssuesEvidenceReadFailed)); return; }
            resolve(new Uint8Array(reader.result));
          };
          reader.onerror = () => reject(new Error(strings.IssuesEvidenceReadFailed)); reader.readAsArrayBuffer(file);
        });
        attachmentManifest(file.name, bytes); pending.push({ name: file.name, bytes, resume: false });
      }
      validateAttachmentSet(pending.map(file => attachmentManifest(file.name, file.bytes)));
      if (pending.some(file => this.state.evidence.some(existing => existing.name.toLowerCase() === file.name.toLowerCase()))) {
        throw new Error(strings.IssuesEvidenceCollision);
      }
      if (pending.length + this.state.evidence.length > 20 ||
          pending.reduce((total, file) => total + file.bytes.length, 0) + this.state.evidence.reduce((total, file) => total + file.size, 0) > 100000000) {
        throw new Error(strings.IssuesEvidenceLimits);
      }
      if (this.mounted) { this.setState({ pendingEvidence: pending }); }
    });
  }
  private async saveIssue(): Promise<void> {
    const catalog = this.catalog();
    let issue: IssueRecord;
    try { issue = await this.props.store.save(catalog, this.state.input, this.state.issue); } catch (error) {
      const failure: IssueSaveError = error;
      if (failure.savedItemId) {
        try {
          const saved = await this.props.store.issue(catalog, failure.savedItemId);
          if (this.mounted) { this.setState({ issue: saved, creationUncertain: false }); }
        } catch (readError) {
          console.error('[SolutionIssues] Saved issue could not be reloaded.', readError);
          if (this.mounted) { this.setState({ creationUncertain: true }); }
        }
      } else if (failure.creationUncertain && this.mounted) { this.setState({ creationUncertain: true }); }
      throw error;
    }
    const journalWarning = this.props.store.journalWarning;
    if (this.mounted) { this.setState({ issue, journalWarning }); }
    const pending = this.state.pendingEvidence.slice();
    for (const file of pending) {
      if (this.mounted) { this.setState({ pendingEvidence: this.state.pendingEvidence.map(value => value === file ? { ...value, resume: true } : value) }); }
      try { issue = await this.props.store.uploadAttachment(catalog, issue, file.name, file.bytes, file.resume); } catch (error) {
        try {
          const saved = await this.props.store.issue(catalog, issue.id);
          const evidence = await this.props.store.attachments(catalog, saved);
          if (this.mounted) { this.setState({ issue: saved, evidence }); }
        } catch (readError) {
          console.error('[SolutionIssues] Issue evidence refresh failed after upload failure.', readError);
          if (this.mounted) { this.setState({ creationUncertain: true }); }
        }
        throw new Error(strings.IssuesEvidencePartial.replace('{0}', String(issue.id)) + ' ' + file.name + ': ' + (error.message || String(error)));
      }
      if (this.mounted) { this.setState({ issue, pendingEvidence: this.state.pendingEvidence.filter(value => value.name !== file.name) }); }
    }
    const issues = await this.props.store.issues(catalog, this.props.reporterMode);
    if (this.mounted) { this.setState({ issues, input: undefined, issue: undefined, evidence: [], pendingEvidence: [], journalWarning, status: strings.IssuesSaved, page: 0 }); }
  }
  private retryJournal(): Promise<void> {
    return this.work(async () => {
      const catalog = this.catalog();
      const result = await this.props.store.retryJournal(catalog, this.props.reporterMode);
      const issues = await this.props.store.issues(catalog, this.props.reporterMode);
      const issue = this.state.issue ? issues.filter(value => value.id === this.state.issue.id && value.nativeGuid === this.state.issue.nativeGuid)[0] : undefined;
      if (this.mounted) { this.setState({ issues, issue, journalWarning: result.warning,
        status: result.warning ? '' : strings.JournalRecovered }); }
    });
  }
  private journalNotice(): JSX.Element {
    return <div>
      {this.state.journalWarning && <p className="sim-warning" role="alert">{this.state.journalWarning}</p>}
      <div className="sim-toolbar sim-journal-actions">
        {this.catalog() && this.props.store.journalReady && this.button(strings.JournalRetry, 'Sync', () => this.retryJournal())}
        {this.props.store.journalReady && <a href={this.props.store.nativeUrl(3)} target="_blank" rel="noopener noreferrer">{strings.JournalNative}</a>}
      </div>
    </div>;
  }
  private evidencePanel(editable: boolean): JSX.Element {
    const issue = this.state.issue;
    return <section><h4>{strings.IssuesEvidence}</h4><p>{strings.IssuesEvidenceHelp}</p><p>{strings.IssuesEvidenceLimits}</p>
      {!this.props.store.attachmentsReady && <p className="sim-warning">{strings.IssuesEvidenceUnavailable}</p>}
      <ul>{this.state.evidence.map(file => <li key={file.name}>{file.name} ({file.size} bytes)
        {this.button(strings.DownloadDocument + ': ' + file.name, 'Download', () => this.work(async () => {
          const content = await this.props.store.attachmentContent(this.catalog(), issue, file.name);
          const bytes = new Uint8Array(content.bytes.length); bytes.set(content.bytes);
          const url = URL.createObjectURL(new Blob([bytes.buffer], { type: 'application/octet-stream' }));
          const link = document.createElement('a'); link.href = url; link.download = file.name; document.body.appendChild(link); link.click(); document.body.removeChild(link);
          window.setTimeout(() => URL.revokeObjectURL(url), 1000);
        }))}
        {this.button(strings.IssuesEvidenceRemove + ': ' + file.name, 'Delete', () => this.setState({ removeEvidence: file, removeEvidenceReviewed: false }), !editable)}
      </li>)}</ul>
      {this.state.removeEvidence && <div className="sim-warning">
        <p>{strings.IssuesEvidenceRemoveWarning}: <strong>{this.state.removeEvidence.name}</strong></p>
        <label className="sim-check"><input type="checkbox" checked={this.state.removeEvidenceReviewed} aria-checked={this.state.removeEvidenceReviewed}
          disabled={this.state.busy} onChange={event => this.setState({ removeEvidenceReviewed: event.currentTarget.checked })} />{strings.IssuesEvidenceRemoveConfirm}</label>
        {this.button(strings.IssuesEvidenceRemove, 'Delete', () => this.work(async () => {
          if (!this.state.removeEvidenceReviewed) { throw new Error(strings.IssuesEvidenceRemoveConfirm); }
          const updated = await this.props.store.removeAttachment(this.catalog(), issue, this.state.removeEvidence);
          const evidence = await this.props.store.attachments(this.catalog(), updated);
          if (this.mounted) { this.setState({ issue: updated, evidence, removeEvidence: undefined, removeEvidenceReviewed: false }); }
        }), !this.state.removeEvidenceReviewed || !editable)}
        {this.button(strings.ViewCancel, 'Cancel', () => this.setState({ removeEvidence: undefined, removeEvidenceReviewed: false }))}
      </div>}
      <label className="sim-input">{strings.IssuesEvidenceSelect}<input type="file" multiple={true}
        accept=".docx,.xlsx,.pptx,.pdf,.txt,.png,.jpg,.jpeg" disabled={!editable || this.state.busy || !this.props.store.attachmentsReady || this.state.creationUncertain}
        onChange={event => this.stageFiles(event)} /></label>
      <ul>{this.state.pendingEvidence.map((file, index) => <li key={index}>
        <label className="sim-input">{strings.IssuesEvidenceFilename}<input value={file.name} maxLength={120} disabled={this.state.busy}
          onChange={event => this.setState({ pendingEvidence: this.state.pendingEvidence.map((value, position) => position === index ? { ...value, name: event.currentTarget.value, resume: false } : value) })} /></label>
        {file.bytes.length} bytes {file.resume && strings.IssuesEvidenceRetry}
        {this.button(strings.IssuesEvidenceUnstage, 'Cancel', () => this.setState({ pendingEvidence: this.state.pendingEvidence.filter((value, position) => position !== index) }))}
      </li>)}</ul>
      {this.state.creationUncertain && <p className="sim-warning">{strings.IssuesEvidenceUncertain}</p>}
    </section>;
  }
  private release(field: 'foundIn' | 'fixedIn', label: string): JSX.Element {
    const catalog = this.catalog(); const value = this.state.input[field];
    return <label className="sim-input">{label}<select value={value} onChange={event => this.update({ [field]: event.currentTarget.value })}>
      <option value="" aria-selected={!value}>{strings.IssuesUnspecified}</option>
      {value && !catalog.releases.some(release => release.id === value) && <option value={value} aria-selected={true}>{strings.IssuesSourceReference}: {value}</option>}
      {catalog.releases.map(release => <option key={release.id} value={release.id} aria-selected={release.id === value}>{release.label || release.sourceVersion || release.id}{release.sourceOnly ? ' (' + strings.IssuesSourceReference + ')' : ''}</option>)}
    </select></label>;
  }
  private editor(): JSX.Element {
    const input = this.state.input; const issue = this.state.issue; const catalog = this.catalog();
    const editable = issue ? this.props.store.canEdit && (this.props.store.canManage || issue.authorId === this.props.store.currentUserId) : this.props.store.canAdd;
    const operator = this.props.store.canManage && !this.props.reporterMode;
    const title = strings.IssuesForSolution.replace('{0}', catalog.name);
    return <ManagerModal title={title} help={strings.IssuesOwnEditHelp}
      className="sim-issue-dialog" useSiteTheme={this.props.useSiteTheme} returnFocus={this.returnFocus} onClose={() => this.closeEditor()}>
      {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
      <p role="status">{this.state.status}</p>
      {this.journalNotice()}
      <div className="sim-dialog-body"><section className="sim-subpanel" aria-label={strings.IssuesDetails}>
      {issue && <p>{issue.author}; {new Date(issue.created).toLocaleString()} | {strings.IssuesLastModified}: {new Date(issue.modified).toLocaleString()}</p>}
      {issue && issue.source && <details><summary>{strings.IssuesSourceReference}</summary><pre>{issue.source}</pre></details>}
      <fieldset disabled={!editable || this.state.busy || this.props.disabled}><legend>{strings.IssuesDetails}</legend>
        <div className="sim-grid">
          <label className="sim-input">{strings.IssuesTitle}<input value={input.title} maxLength={200} onChange={event => this.update({ title: event.currentTarget.value })} /></label>
          <label className="sim-input">{strings.IssuesDescription}<textarea value={input.description} maxLength={16000} onChange={event => this.update({ description: event.currentTarget.value })} /></label>
          <label className="sim-input">{strings.IssuesType}<select value={input.type}
            disabled={!operator && !!issue && issue.type === 'Task'}
            onChange={event => this.update({ type: event.currentTarget.value as IssueInput['type'] })}>
            {issueTypes.filter(type => (type !== 'Task' || operator || !!issue && issue.type === 'Task') &&
              (type !== 'Request' || this.props.store.requestTypeReady || input.type === 'Request'))
              .map(type => <option key={type} aria-selected={type === input.type}>{type}</option>)}</select></label>
          <label className="sim-input">{strings.IssuesSeverity}<select value={input.severity} onChange={event => this.update({ severity: event.currentTarget.value })}>
            {issueSeverities.map(severity => <option key={severity} aria-selected={severity === input.severity}>{severity}</option>)}</select></label>
          <label className="sim-input">{strings.IssuesStatus}<select value={input.status} onChange={event => this.update({ status: event.currentTarget.value as IssueInput['status'] })}>
            {issueStatuses.map(status => <option key={status} aria-selected={status === input.status}>{status}</option>)}</select></label>
          {this.release('foundIn', strings.IssuesFoundIn)}{this.release('fixedIn', strings.IssuesFixedIn)}
          {this.props.runs && this.props.store.canManage && <label className="sim-input">{strings.IssuesRelatedRun}<select value={input.runId}
            onChange={event => this.update({ runId: event.currentTarget.value })}>
            <option value="" aria-selected={!input.runId}>{strings.IssuesUnspecified}</option>
            {input.runId && !this.props.runs.some(run => run.id === input.runId) &&
              <option value={input.runId} aria-selected={true}>{strings.IssuesSourceReference}: {input.runId}</option>}
            {this.props.runs.map(run => <option key={run.id} value={run.id} aria-selected={run.id === input.runId}>{run.label}</option>)}
          </select></label>}
          {!!input.runId && <p>{strings.IssuesRelatedRun}: {input.runId}{issue && issue.source ? ' (' + strings.IssuesSourceReference + ')' : ''}</p>}
          <label className="sim-input">{strings.IssuesRelated}<select value={input.related ? input.related.kind + ':' + input.related.id : ''}
            onChange={event => this.update({ related: catalog.references.filter(reference => reference.kind + ':' + reference.id === event.currentTarget.value)[0] })}>
            <option value="" aria-selected={!input.related}>{strings.IssuesUnspecified}</option>
            {input.related && !catalog.references.some(reference => reference.kind === input.related.kind && reference.id === input.related.id) &&
              <option value={input.related.kind + ':' + input.related.id} aria-selected={true}>{strings.IssuesSourceReference}: {input.related.label}</option>}
            {catalog.references.map(reference => <option key={reference.kind + ':' + reference.id} value={reference.kind + ':' + reference.id}
              aria-selected={!!input.related && reference.kind === input.related.kind && reference.id === input.related.id}>{reference.kind}: {reference.label}</option>)}
          </select></label>
        </div>
        <p>{strings.IssuesAssignedTo}: {this.state.assignee || strings.IssuesUnassigned}</p>
        {operator && <div>
        <label className="sim-input">{strings.AccessSearch}<input type="search" maxLength={200} value={this.state.query} onChange={event => this.setState({ query: event.currentTarget.value })} /></label>
        <div className="sim-toolbar">{this.button(strings.AccessFind, 'Search', () => this.work(async () => {
          const candidates = await this.props.store.searchPeople(this.state.query); if (this.mounted) { this.setState({ candidates }); }
        }))}
        {this.button(strings.IssuesUnassign, 'Clear', () => { this.update({ assignedToId: 0 }); this.setState({ assignee: '', candidates: [] }); })}</div>
        <ul>{this.state.candidates.filter(candidate => candidate.kind === 'user').map(candidate => <li key={candidate.key}>{candidate.title} {
          this.button(strings.ResourcePickerSelect + ': ' + candidate.title, 'Contact', () => this.work(async () => {
            const person = await this.props.store.resolvePerson(candidate);
            if (this.mounted) { this.update({ assignedToId: person.id }); this.setState({ assignee: person.title, candidates: [] }); }
          }))}</li>)}</ul></div>}
        {this.button(strings.IssuesSave, 'Save', () => this.work(async () => {
          validateAttachmentSet(this.state.pendingEvidence.map(file => attachmentManifest(file.name, file.bytes)));
          if (this.state.pendingEvidence.some(file => !file.resume && this.state.evidence.some(existing => existing.name.toLowerCase() === file.name.toLowerCase()))) {
            throw new Error(strings.IssuesEvidenceCollision);
          }
          await this.saveIssue();
        }), !input.title.trim() || this.state.creationUncertain || !this.props.store.journalReady)}
      </fieldset>
      {this.evidencePanel(editable)}
      {issue && <section><h4>{strings.IssuesComments}</h4>
        {this.state.comments.map(comment => <article className="sim-subpanel" key={comment.key}>
          <p>{comment.author} | {new Date(comment.created).toLocaleString()}{comment.source && ' | ' + strings.IssuesSourceReference}</p>
          <p className="sim-issue-text">{comment.body}</p>
          {comment.source && <details><summary>{strings.IssuesSourceReference}</summary><pre>{comment.source}</pre></details>}
        </article>)}
        <label className="sim-input">{strings.IssuesAddComment}<textarea maxLength={16000} value={this.state.comment} disabled={!this.props.store.canComment || this.state.busy || this.state.commentUncertain}
          onChange={event => this.setState({ comment: event.currentTarget.value })} /></label>
        {this.button(strings.IssuesAddComment, 'Comment', () => this.work(async () => {
          try { await this.props.store.comment(catalog, issue, this.state.comment); } catch (error) {
            if ((error as IssueSaveError).creationUncertain && this.mounted) { this.setState({ commentUncertain: true }); }
            throw error;
          }
          if (this.mounted) { this.setState({ comment: '', journalWarning: this.props.store.journalWarning, status: strings.IssuesCommentAdded }); }
          const comments = await this.props.store.comments(issue); if (this.mounted) { this.setState({ comments }); }
        }), !this.props.store.canComment || !this.state.comment.trim() || this.state.commentUncertain || !this.props.store.journalReady)}
        {this.state.commentUncertain && <p className="sim-warning">{strings.IssuesCommentUncertain}</p>}
      </section>}
      {this.button(strings.IssuesClose, 'Cancel', () => this.closeEditor())}
    </section></div></ManagerModal>;
  }
  private closeEditor(): void {
    if (this.working || this.state.busy) { return; }
    this.setState({ input: undefined, issue: undefined, comments: [], comment: '',
      evidence: [], pendingEvidence: [], removeEvidence: undefined, removeEvidenceReviewed: false, creationUncertain: false, commentUncertain: false }, () => {
      if (this.returnFocus && document.documentElement.contains(this.returnFocus)) { this.returnFocus.focus(); }
    });
  }
  public render(): JSX.Element {
    const visible = this.visible(); const catalog = this.catalog();
    return <div className={'sim-manager sim-issues' + (this.props.useSiteTheme ? ' sim-site-theme' : '')} aria-busy={this.state.busy}>
      <h2>{catalog ? strings.IssuesForSolution.replace('{0}', catalog.name) : strings.Issues}</h2>
      {!this.props.solutionId && <SolutionHelpButton helpRole="reporter" buttonDisplayMode={this.props.buttonDisplayMode}
        useSiteTheme={this.props.useSiteTheme}
        disabled={this.state.busy || this.props.disabled} />}
      <div role="alert">{this.state.error && <p className="sim-error">{this.state.error}</p>}</div><p role="status">{this.state.status}</p>
      <div className="sim-toolbar">{this.button(strings.Refresh, 'Refresh', () => this.refresh())}</div>
      {!this.state.input && this.journalNotice()}
      {this.state.ready && <div>
        <div className="sim-grid">
          <label className="sim-input">{strings.SolutionName}<select value={this.state.solutionId} disabled={!!this.props.solutionId || this.state.busy}
            onChange={event => {
              const solutionId = event.currentTarget.value; const selected = this.state.catalogs.filter(value => value.solutionId === solutionId)[0];
              this.work(async () => {
                const recovery = await this.props.store.retryJournal(selected, this.props.reporterMode);
                const issues = await this.props.store.issues(selected, this.props.reporterMode); if (this.mounted) { this.setState({ solutionId, issues, page: 0, issue: undefined, input: undefined,
                evidence: [], pendingEvidence: [], removeEvidence: undefined, removeEvidenceReviewed: false, creationUncertain: false,
                commentUncertain: false, journalWarning: recovery.warning }); } });
            }}>{!catalog && <option value="" aria-selected={true}>{strings.IssuesCatalogMissing}</option>}{this.state.catalogs.map(value => <option key={value.solutionId} value={value.solutionId}
              aria-selected={value.solutionId === this.state.solutionId}>{value.name}</option>)}</select></label>
          <label className="sim-input">{strings.IssuesView}<select value={this.state.filter} onChange={event => this.setState({ filter: event.currentTarget.value, page: 0 })}>
            {[{ key: 'open', label: strings.IssuesOpen }, { key: 'mine', label: strings.IssuesMine }, { key: 'assigned', label: strings.IssuesAssigned },
              { key: 'closed', label: strings.IssuesClosed }, { key: 'all', label: strings.IssuesAll }].concat(issueTypes.map(type => ({ key: type, label: type })))
              .map(view => <option key={view.key} value={view.key} aria-selected={view.key === this.state.filter}>{view.label}</option>)}</select></label>
        </div>
        {this.props.reporterMode && <div className="sim-tabs" role="group" aria-label={strings.SolutionSections}>
          <button type="button" className="gc-command-button sim-tab" aria-pressed={!this.state.documentsTab}
            title={strings.IssuesMine} aria-label={strings.IssuesMine} disabled={this.state.busy}
            onClick={() => this.setState({ documentsTab: false })}>{strings.IssuesMine}</button>
          <button type="button" className="gc-command-button sim-tab" aria-pressed={!!this.state.documentsTab}
            title={strings.ReporterSolutionDocuments} aria-label={strings.ReporterSolutionDocuments} disabled={this.state.busy}
            onClick={() => this.setState({ documentsTab: true })}>{strings.ReporterSolutionDocuments}</button>
        </div>}
        {!this.state.documentsTab && <div>
        <div className="sim-toolbar">{this.button(strings.IssuesSubmit, 'Add', () => this.edit(), !catalog || !this.props.store.canAdd || !!this.state.input || !this.props.store.journalReady)}</div>
        {!catalog && <p className="sim-warning" role="status">{this.props.solutionId ? strings.IssuesManagerCatalogRequired : strings.IssuesCatalogMissing}</p>}
        {!this.props.store.canAdd && <p className="sim-warning" role="status">{strings.IssuesAddPermissionRequired}</p>}
        <p><a href={this.props.store.nativeUrl(1)} target="_blank" rel="noopener noreferrer">{strings.IssuesNativeViews}</a></p>
        <p>{strings.IssuesViewsHelp}</p>
        <div className="sim-table-wrap"><table><thead><tr><th>{strings.IssuesTitle}</th><th>{strings.IssuesType}</th><th>{strings.IssuesSeverity}</th><th>{strings.IssuesStatus}</th><th>{strings.IssuesAssignedTo}</th><th>{strings.IssuesLastModified}</th></tr></thead>
          <tbody>{visible.slice(this.state.page * historyPageSize, (this.state.page + 1) * historyPageSize).map(issue => <tr key={issue.key}>
            <td>{this.button(issue.title, 'Edit', () => this.edit(issue), !!this.state.input)}</td><td>{issue.type}</td><td>{issue.severity}</td><td>{issue.status}</td><td>{issue.assignedTo || strings.IssuesUnassigned}</td><td>{new Date(issue.modified).toLocaleString()}</td>
          </tr>)}</tbody></table></div>
        {!visible.length && <p>{strings.IssuesNoResults}</p>}
        <Pager page={this.state.page} count={visible.length} onChange={page => this.setState({ page })} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        </div>}
        {this.state.input && catalog && this.editor()}
        {this.props.reporterMode && this.state.documentsTab && catalog && <ReporterDocumentsPanel key={catalog.solutionId} store={this.props.store.reporterDocuments}
          solutionId={catalog.solutionId} buttonDisplayMode={this.props.buttonDisplayMode} />}
      </div>}
    </div>;
  }
}

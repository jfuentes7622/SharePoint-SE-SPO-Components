import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, RunReport, Difference, differences } from '../SharePointStore';
import { OperationsPackage, EnvironmentObservation, validateOperations, deploymentKinds } from '../operationsModel';
import { IssueConflict, IssueImportChoice } from '../IssueStore';
import { closedIssue } from '../issueModel';
import { IssueAttachmentContent, IssueAttachmentChoice, validateAttachmentImport } from '../issueEvidence';
import { importPackage, maxPackageBytes } from '../solutionPackage';
import { Pager, historyPageSize } from './Pager';
import { ManagerModal } from './ManagerDialog';
export interface IOperationsHubProps {
  view?: 'overview' | 'inspection' | 'evidence';
  store: SharePointStore; stored: StoredSolution; initial?: OperationsPackage; evidence?: IssueAttachmentContent[]; buttonDisplayMode: string; disabled: boolean;
  onProgress: (report: RunReport) => void; onComplete: () => Promise<void>; onClearImport: () => void;
}
export interface IOperationsHubState {
  busy: boolean; error: string; checked: string; runs: RunReport[]; releases: { id: string; created: string; label: string; notes: string }[];
  counts?: { open: number; closed: number; bugs: number; enhancements: number }; imported?: OperationsPackage;
  conflicts?: IssueConflict[]; choices: { [key: string]: string }; reviewed: boolean; confirmation: string; resumeId: string;
  observation?: EnvironmentObservation; diff?: Difference[]; page: number; releasePage: number;
  resumeChoices?: IssueImportChoice[];
  evidence: IssueAttachmentContent[];
  progressOpen: boolean;
  fileChoices: { [key: string]: { name: string; action: string; targetName: string }[] };
}
export class OperationsHub extends React.Component<IOperationsHubProps, IOperationsHubState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private generation: number = 0;
  private refreshPending: boolean = false;
  public constructor(props: IOperationsHubProps) {
    super(props); this.state = { busy: false, progressOpen: false, error: '', checked: '', runs: [], releases: [], imported: props.initial,
      choices: {}, reviewed: false, confirmation: '', resumeId: '', page: 0, releasePage: 0, evidence: props.evidence || [], fileChoices: {} };
  }
  public componentDidMount(): void { this.mounted = true; this.refresh(); }
  public componentDidUpdate(previous: IOperationsHubProps): void {
    if (previous.store !== this.props.store || previous.stored !== this.props.stored || previous.view !== this.props.view) {
      this.generation++;
      if (previous.store !== this.props.store || previous.stored !== this.props.stored) {
        this.setState({ runs: [], releases: [], counts: undefined, checked: '', observation: undefined, diff: undefined,
          imported: this.props.initial, evidence: this.props.evidence || [], conflicts: undefined, choices: {}, fileChoices: {},
          reviewed: false, confirmation: '', resumeId: '', resumeChoices: undefined, error: '', progressOpen: false });
      } else { this.setState({ error: '', progressOpen: false }); }
      if (this.working) { this.refreshPending = true; } else { this.refresh(); }
    } else if (previous.disabled && !this.props.disabled && !this.state.checked) { this.refresh(); }
  }
  public componentWillUnmount(): void { this.mounted = false; this.generation++; }
  private async work(action: (current: () => boolean) => Promise<void>, progress: boolean = false): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    const generation = this.generation;
    const current = (): boolean => this.mounted && generation === this.generation;
    this.working = true; this.setState({ busy: true, error: '', progressOpen: progress });
    try { await action(current); } catch (error) {
      console.error('[SolutionOperations]', error); if (current()) { this.setState({ error: error.message || String(error) }); }
    } finally {
      this.working = false;
      if (this.mounted) {
        this.setState({ busy: false, progressOpen: false });
        if (this.refreshPending) { this.refreshPending = false; this.refresh(); }
      }
    }
  }
  private refresh(): Promise<void> {
    if (this.props.view === 'inspection') { return Promise.resolve(); }
    const store = this.props.store, stored = this.props.stored, overview = !this.props.view || this.props.view === 'overview';
    return this.work(async current => {
      const summaries = await store.runs(stored.definition.id);
      if (!current()) { return; }
      const runs = await Promise.all(summaries.map(summary => store.readRun(summary.Title)));
      if (!current()) { return; }
      if (runs.some(run => run.solutionId !== stored.definition.id)) { throw new Error(strings.RunReportIdentity); }
      const releases = overview ? await Promise.all((await store.publishedReleases(stored)).map(async summary => {
        const definition = await store.publishedDefinition(stored, summary.id);
        return { id: summary.id, created: summary.created, label: definition.releaseLabel || summary.id, notes: definition.releaseNotes || '' };
      })) : [];
      if (!current()) { return; }
      let counts: IOperationsHubState['counts'];
      if (overview && await store.issues.connect()) {
        if (!current()) { return; }
        const catalog = (await store.issues.catalogs()).filter(value => value.solutionId === stored.definition.id)[0];
        if (catalog) {
          if (!current()) { return; }
          const issues = await store.issues.issues(catalog); const open = issues.filter(issue => !closedIssue(issue.status));
          counts = { open: open.length, closed: issues.length - open.length, bugs: open.filter(issue => issue.type === 'Bug').length,
            enhancements: open.filter(issue => issue.type === 'Enhancement').length };
        }
      }
      if (current()) { this.setState({ runs, releases, counts, checked: new Date().toISOString(), page: 0, releasePage: 0 }); }
    }, true);
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.state.busy || this.props.disabled} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}</button>;
  }
  private upload(event: React.FormEvent<HTMLInputElement>): void {
    const input = event.currentTarget; const file = input.files && input.files[0]; input.value = '';
    if (!file) { return; }
    const stored = this.props.stored;
    this.work(async current => {
      const zip = /\.zip$/i.test(file.name);
      if (file.size > (zip ? maxPackageBytes : 2000000)) { throw new Error('Operations metadata exceeds 2 MB or ZIP exceeds the package limit.'); }
      let imported: OperationsPackage; let evidence: IssueAttachmentContent[] = [];
      if (zip) {
        const bytes = await new Promise<Uint8Array>((resolve, reject) => {
          const reader = new FileReader(); reader.onload = () => {
            if (!(reader.result instanceof ArrayBuffer)) { reject(new Error('Invalid package file contents.')); return; }
            resolve(new Uint8Array(reader.result));
          };
          reader.onerror = () => reject(new Error('Could not read issue evidence package.')); reader.readAsArrayBuffer(file);
        });
        const contents = await importPackage(bytes); imported = contents.operations; evidence = contents.issueAttachments || [];
        if (!imported) { throw new Error('This ZIP does not contain operations metadata.'); }
      } else {
        const source = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader(); reader.onload = () => resolve(String(reader.result)); reader.onerror = () => reject(new Error('Could not read operations metadata.'));
          reader.readAsText(file);
        });
        imported = JSON.parse(source);
      }
      if (!current()) { return; }
      validateOperations(imported, stored.definition.id);
      if (this.state.resumeId) {
        if (!zip || JSON.stringify(imported.issues) !== JSON.stringify(this.state.imported.issues)) {
          throw new Error('Resume requires the original ZIP with the exact journaled issue metadata and file hashes. Cancel the current review to load a different transfer.');
        }
        this.setState({ evidence, reviewed: false });
      } else { this.setState({ imported, evidence, conflicts: undefined, choices: {}, fileChoices: {}, reviewed: false, resumeId: '',
        diff: imported.observation && this.state.observation ? differences(imported.observation.resources, this.state.observation.resources) : undefined }); }
    });
  }
  private selectedChoices(): IssueImportChoice[] {
    if (this.state.resumeId) { return this.state.resumeChoices; }
    return this.state.conflicts.map(conflict => ({ key: conflict.key, action: this.state.choices[conflict.key] as IssueImportChoice['action'],
      ...((conflict.incoming.attachments || []).length ? { attachments: (this.state.fileChoices[conflict.key] || []).map(value => ({
        ...value, action: value.action as IssueAttachmentChoice['action']
      })) } : {}),
      ...(conflict.existing ? { etag: conflict.existing.etag, nativeGuid: conflict.existing.nativeGuid } : {}) }));
  }
  private evidenceProblem(): string {
    if (!this.state.conflicts) { return ''; }
    for (const choice of this.selectedChoices()) {
      if (!choice.action || choice.action === 'keep') { continue; }
      const conflict = this.state.conflicts.filter(value => value.key === choice.key)[0];
      const incoming = conflict.incoming;
      try { validateAttachmentImport(choice.key, incoming.attachments || [], choice.attachments); } catch (error) { return error.message; }
      for (let index = 0; index < (incoming.attachments || []).length; index++) {
        const file = incoming.attachments[index]; const resolution = (choice.attachments || [])[index];
        if (!resolution || !resolution.action) { return strings.IssuesEvidenceResolve; }
        if (!this.state.resumeId && resolution.action !== 'keep' && (conflict.existingFiles || []).some(value =>
          value.name.toLowerCase() === resolution.targetName.toLowerCase())) { return strings.IssuesEvidenceCollision; }
        if (resolution.action !== 'keep' && !this.state.evidence.some(value => value.issueKey === choice.key &&
          value.attachment.name === file.name && value.attachment.size === file.size && value.attachment.sha256 === file.sha256)) {
          return strings.IssuesEvidenceLoadPackage;
        }
      }
    }
    return '';
  }
  private changeEvidence(key: string, index: number, action: string, targetName: string): void {
    this.setState({ fileChoices: { ...this.state.fileChoices, [key]: this.state.fileChoices[key].map((value, position) =>
      position === index ? { ...value, action, targetName } : value) }, reviewed: false });
  }
  public render(): JSX.Element {
    const stored = this.props.stored; const imported = this.state.imported; const counts = this.state.counts;
    const view = this.props.view || 'overview';
    const deployments = this.state.runs.filter(run => deploymentKinds.indexOf(run.operationKind) >= 0 && run.target === this.props.store.webUrl);
    const latest = deployments[0];
    return <section aria-busy={this.state.busy}>
      <h2>{view === 'inspection' ? strings.InventoryInspection : view === 'evidence' ? strings.InventoryEvidence : strings.OperationsHub}</h2>
      <p>{view === 'inspection' ? strings.OperationsDriftHelp : view === 'evidence' ? strings.OperationsSourceOnly : strings.OperationsHelp}</p>
      {this.state.error && <p role="alert" className="sim-error">{this.state.error}</p>}
      {this.state.progressOpen && <ManagerModal title={strings.VisualFixOperationsLoading} help={strings.VisualFixOperationsLoadingHelp}
        className="sim-operations-progress" onClose={() => this.setState({ progressOpen: false })}>
        <div role="status" aria-live="polite"><span className="sim-busy-spinner" aria-hidden="true" />
          <p>{strings.VisualFixOperationsLoading}</p></div>
      </ManagerModal>}
      {view !== 'inspection' && <div>
        <div className="sim-toolbar">{this.button(strings.Refresh, 'Refresh', () => this.refresh())}</div>
        <p>{strings.OperationsChecked}: {this.state.checked ? new Date(this.state.checked).toLocaleString() : strings.OperationsUnknown}. {strings.OperationsStale}</p>
      </div>}
      {view === 'overview' && <div>
      <dl className="sim-meta">
        <dt>{strings.IssuesOpen}</dt><dd>{counts ? counts.open : strings.OperationsUnknown}</dd>
        <dt>{strings.IssuesClosed}</dt><dd>{counts ? counts.closed : strings.OperationsUnknown}</dd>
        <dt>{strings.OperationsOpenBugs}</dt><dd>{counts ? counts.bugs : strings.OperationsUnknown}</dd>
        <dt>{strings.OperationsOpenEnhancements}</dt><dd>{counts ? counts.enhancements : strings.OperationsUnknown}</dd>
        <dt>{strings.CurrentRelease}</dt><dd>{stored.currentRelease || strings.NoRelease}</dd>
        <dt>{strings.OperationsLastDeployment}</dt><dd>{latest ? latest.operationKind + ': ' + latest.status + ' | ' + new Date(latest.started).toLocaleString() : strings.OperationsUnknown}</dd>
        <dt>{strings.OperationsLock}</dt><dd>{stored.runId || strings.OperationsNoLock}</dd>
      </dl>
      <details open={true}><summary>{strings.OperationsReleases}</summary>
        {this.state.releases.slice(this.state.releasePage * historyPageSize, (this.state.releasePage + 1) * historyPageSize).map(release => <article className="sim-subpanel" key={release.id}>
          <h3>{release.label}</h3><p>{new Date(release.created).toLocaleString()} | <code>{release.id}</code></p><p className="sim-issue-text">{release.notes || strings.OperationsNoNotes}</p>
          <p>{strings.OperationsDeploymentCount}: {deployments.filter(run => run.releaseId === release.id).length}</p>
        </article>)}
        <Pager page={this.state.releasePage} count={this.state.releases.length} onChange={releasePage => this.setState({ releasePage })} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
      </details>
      <details><summary>{strings.OperationsDeployments}</summary><p>{strings.OperationsJournalHelp}</p>
        {deployments.slice(this.state.page * historyPageSize, (this.state.page + 1) * historyPageSize).map(run => <article className="sim-subpanel" key={run.id}>
          <strong>{run.operationKind}: {run.status}</strong><p>{new Date(run.started).toLocaleString()} | {run.environment || strings.OperationsUnknown} | {run.target}</p>
          <p>{strings.CurrentRelease}: {run.releaseId}; {strings.VersionLabel}: {run.sourceVersion || strings.OperationsUnknown}</p>
          <p>{run.error}</p><details><summary>{strings.Operation}</summary><ul>{run.operations.map(operation => <li key={operation.key}>{operation.label}: {operation.status} {operation.error}</li>)}</ul></details>
        </article>)}
        <Pager page={this.state.page} count={deployments.length} onChange={page => this.setState({ page })} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
      </details>
      </div>}
      {view !== 'overview' && <label className="sim-input">{strings.OperationsUpload}<input type="file" accept=".json,.zip"
        disabled={this.state.busy || this.props.disabled} onChange={event => this.upload(event)} /></label>}
      {view === 'inspection' && <div>
      <h3>{strings.OperationsDrift}</h3>
      <p>{strings.OperationsInspection}: {this.state.observation ? new Date(this.state.observation.captured).toLocaleString() : strings.OperationsUnknown}</p>
      {this.button(strings.OperationsInspect, 'Search', () => {
        const store = this.props.store;
        this.work(async current => {
        const observation = await store.observation(stored);
        const diff = imported && imported.observation ? differences(imported.observation.resources, observation.resources) : undefined;
        if (current()) { this.setState({ observation, diff }); }
      }); })}
      {imported && imported.observation && <p>{strings.OperationsSource}: {imported.observation.source}; {imported.observation.environment}; {new Date(imported.observation.captured).toLocaleString()}</p>}
      {this.state.observation && <p>{strings.OperationsCoverage}: {this.state.observation.coverage}; {this.state.observation.environment}; {this.state.observation.source}</p>}
      {this.state.diff && <section>
        <h4>{this.state.diff.length ? strings.OperationsDriftDetected : strings.OperationsNoDrift}</h4>
        <div className="sim-table-wrap"><table><thead><tr><th>{strings.OperationsPath}</th><th>{strings.OperationsSource}</th><th>{strings.OperationsDestination}</th></tr></thead>
          <tbody>{this.state.diff.map((difference, index) => <tr key={index}><td>{difference.path}</td><td>{difference.before}</td><td>{difference.after}</td></tr>)}</tbody></table></div>
      </section>}
      </div>}
      {view === 'evidence' && <div>
      <h3>{strings.OperationsImported}</h3>
      {this.state.runs.filter(run => !!run.transferredOperations).map(run => <div key={run.id}>{this.button(strings.OperationsLoadArchive + ': ' + new Date(run.started).toLocaleString(), 'History', () =>
        this.setState({ imported: run.transferredOperations, evidence: [], conflicts: undefined, choices: {}, fileChoices: {}, reviewed: false, resumeId: '', diff: undefined }))}</div>)}
      {this.state.runs.filter(run => !!run.issueImport && run.status !== 'Succeeded').map(run => <div key={run.id}>{this.button(strings.OperationsResume + ': ' + new Date(run.started).toLocaleString(), 'Refresh', () => {
        const store = this.props.store;
        this.work(async current => {
        if (!await store.issues.connect()) { throw new Error(strings.IssuesNotInitialized); }
        if (!current()) { return; }
        const conflicts = await store.issues.conflicts(run.issueImport.transfer);
        if (!current()) { return; }
        const choices: { [key: string]: string } = {}; run.issueImport.choices.forEach(choice => choices[choice.key] = choice.action);
        this.setState({ imported: { formatVersion: 1, issues: run.issueImport.transfer }, conflicts,
          choices, reviewed: false, resumeId: run.id, resumeChoices: run.issueImport.choices });
      }); }, !!stored.runId)}</div>)}
      {imported && <section className="sim-subpanel"><h4>{strings.OperationsTransfer}</h4>
        {imported.observation && <p>{strings.OperationsSource}: {imported.observation.source}; {imported.observation.environment}; {new Date(imported.observation.captured).toLocaleString()}</p>}
        {!!imported.history && <details><summary>{strings.OperationsSourceHistory} ({imported.history.length})</summary>
          {imported.history.map(run => <p key={run.sourceRunId}>{run.kind}: {run.status}; {run.target}; {run.environment}; {run.started}; {run.releaseId}</p>)}</details>}
        <details><summary>{strings.Json}</summary><pre>{JSON.stringify(imported, undefined, 2)}</pre></details>
        {imported.issues && this.button(strings.OperationsReviewConflicts, 'Compare', () => {
          const store = this.props.store;
          this.work(async current => {
          if (!await store.issues.connect()) { throw new Error(strings.IssuesNotInitialized); }
          if (!current()) { return; }
          const conflicts = await store.issues.conflicts(imported.issues); const choices: { [key: string]: string } = {};
          const fileChoices: IOperationsHubState['fileChoices'] = {};
          conflicts.forEach(conflict => choices[conflict.key] = conflict.existing ? '' : 'create');
          conflicts.forEach(conflict => fileChoices[conflict.key] = (conflict.incoming.attachments || []).map(file => ({
            name: file.name, targetName: file.name, action: (conflict.attachments || []).some(value => value.name.toLowerCase() === file.name.toLowerCase()) ? '' : 'add'
          })));
          if (current()) { this.setState({ conflicts, choices, fileChoices, reviewed: false, resumeId: '' }); }
        }); }, !!stored.runId)}
        {this.state.conflicts && <div className="sim-table-wrap"><table><thead><tr><th>{strings.IssuesTitle}</th><th>{strings.OperationsResolution}</th></tr></thead>
          <tbody>{this.state.conflicts.map(conflict => <tr key={conflict.key}><td>{conflict.title}{conflict.existing ? ' (' + strings.OperationsConflict + ')' : ''}</td>
            <td><select aria-label={strings.OperationsResolution + ': ' + conflict.title} value={this.state.choices[conflict.key]} disabled={!!this.state.resumeId}
              onChange={event => this.setState({ choices: { ...this.state.choices, [conflict.key]: event.currentTarget.value }, reviewed: false })}>
              <option value="" aria-selected={!this.state.choices[conflict.key]}>{strings.OperationsChoose}</option>
              <option value="keep" aria-selected={this.state.choices[conflict.key] === 'keep'}>{strings.OperationsKeep}</option>
              {(!conflict.existing || !!this.state.resumeId && this.state.choices[conflict.key] === 'create') &&
                <option value="create" aria-selected={this.state.choices[conflict.key] === 'create'}>{strings.OperationsCreate}</option>}
              {!!conflict.existing && <option value="replace" aria-selected={this.state.choices[conflict.key] === 'replace'}>{strings.OperationsReplace}</option>}
            </select>
            {this.state.choices[conflict.key] !== 'keep' && (conflict.incoming.attachments || []).map((file, index) => {
              const choice = this.state.resumeId ? (this.state.resumeChoices.filter(value => value.key === conflict.key)[0].attachments || [])[index] :
                (this.state.fileChoices[conflict.key] || [])[index];
              return <div key={file.name} className="sim-subpanel"><p>{file.name} ({file.size} {strings.IssuesEvidenceBytes})</p>
                <label className="sim-input">{strings.IssuesEvidenceResolve}<select value={choice ? choice.action : ''}
                  disabled={!!this.state.resumeId || this.state.busy || this.props.disabled}
                  onChange={event => this.changeEvidence(conflict.key, index, event.currentTarget.value, file.name)}>
                  <option value="" aria-selected={!choice || !choice.action}>{strings.OperationsChoose}</option>
                  <option value="keep" aria-selected={!!choice && choice.action === 'keep'}>{strings.IssuesEvidenceKeep}</option>
                  {(!(conflict.attachments || []).some(value => value.name.toLowerCase() === file.name.toLowerCase()) || !!this.state.resumeId) &&
                    <option value="add" aria-selected={!!choice && choice.action === 'add'}>{strings.IssuesEvidenceAdd}</option>}
                  <option value="rename" aria-selected={!!choice && choice.action === 'rename'}>{strings.IssuesEvidenceRename}</option>
                </select></label>
                {choice && choice.action === 'rename' && <label className="sim-input">{strings.IssuesEvidenceFilename}<input value={choice.targetName}
                  disabled={!!this.state.resumeId || this.state.busy || this.props.disabled}
                  onChange={event => this.changeEvidence(conflict.key, index, 'rename', event.currentTarget.value)} /></label>}
              </div>;
            })}</td></tr>)}</tbody></table></div>}
        {!!this.evidenceProblem() && <p className="sim-warning" role="alert">{this.evidenceProblem()}</p>}
        {imported.issues && imported.issues.issues.some(issue => (issue.attachments || []).length > 0) && <p>{strings.IssuesEvidenceTransferHelp} {strings.IssuesEvidenceLoadPackage}</p>}
        <p className="sim-warning">{strings.OperationsSensitivity}</p>
        <label className="sim-check"><input type="checkbox" checked={this.state.reviewed} aria-checked={this.state.reviewed}
          disabled={this.state.busy || this.props.disabled} onChange={event => this.setState({ reviewed: event.currentTarget.checked })} />{strings.OperationsReviewed}</label>
        <label className="sim-input">{strings.PackageConfirmName} <strong>{stored.definition.name}</strong><input value={this.state.confirmation}
          onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>
        {this.button(strings.OperationsApplyIssues, 'Upload', () => this.work(async current => {
          if (!this.state.reviewed || !this.state.conflicts) { throw new Error(strings.OperationsReviewed); }
          const choices = this.selectedChoices();
          choices.forEach(choice => {
            if (choice.action !== 'keep') { validateAttachmentImport(choice.key, imported.issues.issues.filter(issue => issue.key === choice.key)[0].attachments || [], choice.attachments, this.state.evidence); }
          });
          await this.props.store.importIssues(stored, imported.issues, choices, this.state.confirmation, this.props.onProgress, this.state.resumeId || undefined, this.state.evidence);
          if (current()) { await this.props.onComplete(); }
          if (current()) { this.setState({ conflicts: undefined, choices: {}, reviewed: false, resumeId: '' }); }
        }), !imported.issues || !this.state.reviewed || !this.state.conflicts || this.state.conflicts.some(conflict => !this.state.choices[conflict.key]) ||
          !!this.evidenceProblem() || this.state.confirmation.trim() !== stored.definition.name.trim() || !!stored.runId)}
        {this.button(strings.OperationsArchive, 'Save', () => this.work(async current => {
          if (!this.state.reviewed || this.state.confirmation.trim() !== stored.definition.name.trim()) { throw new Error(strings.OperationsReviewed); }
          await this.props.store.archiveOperations(stored, imported);
          if (current()) { await this.props.onComplete(); }
        }), !this.state.reviewed || this.state.confirmation.trim() !== stored.definition.name.trim() || !!stored.runId)}
        {this.button(strings.ViewCancel, 'Cancel', () => {
          this.setState({ imported: undefined, evidence: [], fileChoices: {}, conflicts: undefined, reviewed: false, diff: undefined, resumeId: '' }); this.props.onClearImport();
        })}
      </section>}
      </div>}
    </section>;
  }
}

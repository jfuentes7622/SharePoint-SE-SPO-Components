import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, RunReport } from '../SharePointStore';
import { TargetContext, assertTargetContext } from '../deploymentTargets';
import { Plan, equal, solutionAssets } from '../engine';
import { DeferredResolution, unresolvedPlanBlockers } from '../deferredApply';
import { SolutionSecurityReview } from '../SolutionSecurityStore';
import { requiresSolutionSecurity } from '../solutionSecurity';
import { SecurityPrivacyReview } from './SolutionSecurityPanel';
import { ControlVersionFinding, evaluatePageControlVersions } from '../pageControlVersions';
import { PageControlVersionTable } from './PageControlVersionTable';
import { AssetDeploymentPlan } from '../solutionAssets';
import { AssetReviewSummary } from './AssetsPanel';

export interface ITargetBatchEntry {
  context: TargetContext; store?: SharePointStore; stored?: StoredSolution; plan?: Plan;
  resolutions?: DeferredResolution[]; security?: SolutionSecurityReview; mappings?: { [id: string]: number };
  acknowledged?: boolean; confirmation?: string; report?: RunReport; error?: string; applied?: boolean;
  controlVersions?: ControlVersionFinding[]; controlVersionError?: string;
  assets?: AssetDeploymentPlan; assetError?: string;
  folderOwners?: { [id: string]: number };
  principals?: { Id: number; Title: string; PrincipalType: number }[];
  principalsLoading?: boolean; principalError?: string;
}
export interface ITargetBatchProps {
  store: SharePointStore; stored: StoredSolution; targets: TargetContext[]; cleanup: boolean; disabled: boolean;
  execute: (action: () => Promise<void>) => Promise<void>;
  reload: () => Promise<void>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  progress: (message: string) => void;
}
export interface ITargetBatchState { selected: string[]; entries: ITargetBatchEntry[]; consumed: boolean; }
export class TargetBatchPanel extends React.Component<ITargetBatchProps, ITargetBatchState> {
  private working: boolean = false;
  private mounted: boolean = false;
  public constructor(props: ITargetBatchProps) {
    super(props); this.state = { selected: [], entries: [], consumed: false };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: ITargetBatchProps): void {
    if (next.cleanup !== this.props.cleanup || next.stored.rowId !== this.props.stored.rowId ||
        next.stored.currentRelease !== this.props.stored.currentRelease ||
        !this.state.consumed && next.stored.draftEtag !== this.props.stored.draftEtag || !equal(next.targets, this.props.targets)) {
      this.setState({ selected: this.state.selected.filter(id => next.targets.some(target => target.id === id)), entries: [], consumed: false });
    }
  }
  private update(entry: ITargetBatchEntry, change: Partial<ITargetBatchEntry>): void {
    if (this.mounted) { this.setState({ entries: this.state.entries.map(value => value.context.id === entry.context.id ? { ...value, ...change } : value) }); }
  }
  private expected(entry: ITargetBatchEntry): string { return entry.plan.solution.name + ' @ ' + entry.context.destination.url; }
  private ready(entry: ITargetBatchEntry): boolean {
    return !!entry.plan && !entry.error && !entry.applied && !unresolvedPlanBlockers(entry.plan, entry.resolutions || []).length &&
      (!requiresSolutionSecurity(entry.plan.solution) || !!entry.security && !entry.security.blockers.length) &&
      !!entry.acknowledged && entry.confirmation === this.expected(entry);
  }
  private completeSelection(): boolean {
    return !!this.state.selected.length && this.state.entries.length === this.state.selected.length &&
      this.state.selected.every(id => this.state.entries.some(entry => entry.context.id === id && this.ready(entry)));
  }
  private async compareSelected(): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true;
    try { await this.props.execute(async () => {
      const targets = this.state.selected.map(id => this.props.targets.filter(target => target.id === id)[0]);
      if (!targets.length || targets.some(target => !target)) { throw new Error(strings.TargetsBatchRequired); }
      const entries: ITargetBatchEntry[] = targets.map(context => ({ context }));
      this.setState({ entries, consumed: false });
      for (const entry of entries) {
        this.props.progress(strings.Compare + ': ' + entry.context.label + ' | ' + entry.context.destination.url);
        try {
          const store = await this.props.store.forTarget(entry.context);
          const stored = await store.load(this.props.stored.rowId);
          if (stored.currentRelease !== this.props.stored.currentRelease || stored.runId) { throw new Error(strings.TargetsBatchStale); }
          const plan = await store.compare(stored, this.props.cleanup);
          const resolutions = plan.issues.some(issue => issue.code === 'capture') ?
            await store.stageCapturedRegistrations(stored, plan, this.props.cleanup) : [];
          const security = requiresSolutionSecurity(plan.solution) && !unresolvedPlanBlockers(plan, resolutions).length ?
            await store.reviewSolutionSecurity(stored, plan, resolutions, stored.groupMappings || {}, this.props.cleanup) : undefined;
          entry.controlVersions = [];
          if (plan.solution.pages.some(page => page.componentIds.length > 0)) {
            try { entry.controlVersions = await store.checkPageControlVersions(plan.solution); } catch (error) {
              console.error('[SolutionTargets] Web-part version check could not be verified for ' + entry.context.destination.url, error);
              entry.controlVersionError = strings.CompareControlVersionsUnavailable;
              plan.solution.pages.forEach(page => { entry.controlVersions = entry.controlVersions.concat(evaluatePageControlVersions(page)); });
            }
          }
          if (solutionAssets(plan.solution).length) {
            try { entry.assets = await store.validateAssets(plan.solution); } catch (error) {
              console.error('[SolutionTargets] Asset checks could not be verified for ' + entry.context.destination.url, error);
              entry.assetError = strings.AssetCompareUnavailable + ' ' + (error.message || String(error));
            }
          }
          entry.store = store; entry.stored = stored; entry.plan = plan; entry.resolutions = resolutions; entry.security = security;
          entry.mappings = { ...(stored.groupMappings || {}) };
          this.update(entry, entry);
        } catch (error) {
          console.error('[SolutionTargets] Compare failed for ' + entry.context.destination.url, error);
          entry.error = error.message || String(error); this.update(entry, entry);
        }
      }
    }); } finally { this.working = false; }
  }
  private async applySelected(): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true;
    try { await this.props.execute(async () => {
      if (this.state.consumed || !this.completeSelection()) { throw new Error(strings.TargetsBatchRequired); }
      const entries = this.state.entries.slice();
      this.setState({ consumed: true });
      try {
        for (const entry of entries) {
          try {
            this.props.progress(strings.Apply + ': ' + entry.context.label + ' | ' + entry.context.destination.url);
            const targets = await this.props.store.deploymentTargets(this.props.stored.definition.id);
            const context = targets.filter(target => target.id === entry.context.id)[0];
            assertTargetContext(entry.context, context);
            const stored = await entry.store.load(entry.stored.rowId);
            if (stored.runId || stored.currentRelease !== entry.stored.currentRelease ||
                stored.draftEtag !== entry.stored.draftEtag || !equal(stored.definition, entry.stored.definition) ||
                !equal(stored.bindings, entry.stored.bindings) || !equal(stored.captures || [], entry.stored.captures || []) ||
                !equal(stored.groupMappings || {}, entry.stored.groupMappings || {})) {
              throw new Error(strings.TargetsBatchStale);
            }
            const plan = await entry.store.compare(stored, this.props.cleanup);
            if (plan.fingerprint !== entry.plan.fingerprint) { throw new Error(strings.TargetsBatchStale); }
            const progress = (report: RunReport): void => { entry.report = report; this.update(entry, { report }); };
            const noWork = !plan.operations.length && !entry.resolutions.length && !entry.security;
            if (!noWork) {
              const report = entry.resolutions.length || entry.security ?
                await entry.store.applyReviewedPlan(stored, entry.plan, entry.resolutions, this.props.cleanup, entry.plan.solution.name, progress, entry.security) :
                await entry.store.apply(stored, entry.plan, this.props.cleanup, entry.plan.solution.name, progress);
              entry.report = report;
              if (report.status !== 'Succeeded' || report.deferredApply && report.deferredApply.needsPublish) {
                throw new Error((report.error || report.status) + ' ' + strings.TargetsBatchStopped);
              }
            }
            entry.applied = true; this.update(entry, { applied: true, report: entry.report });
          } catch (error) {
            console.error('[SolutionTargets] Apply failed for ' + entry.context.destination.url, error);
            this.update(entry, { error: error.message || String(error) });
            throw new Error(entry.context.destination.url + ': ' + (error.message || String(error)) + ' ' + strings.TargetsBatchStopped);
          }
        }
      } finally { await this.props.reload(); }
    }); } finally { this.working = false; }
  }
  private reviewSecurity(entry: ITargetBatchEntry): Promise<void> {
    return this.props.execute(async () => {
      this.props.progress(strings.SecurityReview + ': ' + entry.context.label);
      const security = await entry.store.reviewSolutionSecurity(entry.stored, entry.plan, entry.resolutions, entry.mappings, this.props.cleanup, entry.folderOwners || {});
      this.update(entry, { security, acknowledged: false, confirmation: '' });
    });
  }
  private loadPrincipals(entry: ITargetBatchEntry): Promise<void> {
    return this.props.execute(async () => {
      this.update(entry, { principalsLoading: true, principalError: '' });
      try {
        const principals = await entry.store.securityPrincipals();
        this.update(entry, { principals, principalsLoading: false });
      } catch (error) {
        console.error('[SolutionTargets] Destination folder owners could not be loaded for ' + entry.context.destination.url, error);
        this.update(entry, { principalsLoading: false, principalError: strings.SecurityPrincipalLoadFailed + ' ' + (error.message || String(error)) });
      }
    });
  }
  public render(): JSX.Element {
    const disabled = this.props.disabled || this.working;
    return <section className="sim-target-batch">
      <h3>{strings.CompareMultipleDestinations}</h3><p>{strings.TargetsChoose}</p><p>{strings.TargetsBatchHelp}</p>
      <p className="sim-note">{strings.CompareScope}</p>
      <fieldset disabled={disabled}><legend>{strings.TargetsTitle}</legend>
        {this.props.targets.map(target => <label className="sim-check" key={target.id}>
          <input type="checkbox" checked={this.state.selected.indexOf(target.id) >= 0}
            aria-checked={this.state.selected.indexOf(target.id) >= 0} onChange={event => {
              const selected = this.state.selected.filter(id => id !== target.id);
              if (event.currentTarget.checked) { selected.push(target.id); }
              this.setState({ selected, entries: [], consumed: false });
            }} />{target.label} | {target.environment} | {target.destination.url}
        </label>)}
      </fieldset>
      <div className="sim-toolbar">
        {this.props.renderButton(strings.TargetsCompareSelected, 'CheckMark', () => this.compareSelected(), disabled || !this.state.selected.length)}
        {this.props.renderButton(strings.TargetsApplySelected, 'Play', () => this.applySelected(), disabled || this.state.consumed || !this.completeSelection())}
      </div>
      {this.state.entries.map(entry => <article key={entry.context.id} className="sim-target-batch">
        <h4>{entry.context.label} | {entry.context.environment} | {entry.context.destination.url}</h4>
        {entry.error && <p className="sim-error" role="alert">{entry.error}</p>}
        <p role="status">{entry.applied ? strings.TargetsBatchApplied : entry.report ? entry.report.status :
          this.state.consumed ? strings.TargetsBatchNotApplied : entry.plan ? strings.TargetsBatchCompared : strings.Working}</p>
        {entry.report && <p>{strings.RunIdentifier}: {entry.report.id}</p>}
        {entry.plan && <div>
          <p>{entry.plan.solution.name} | {entry.plan.solution.releaseId}</p>
          {entry.controlVersionError && <p className="sim-warning" role="status">{entry.controlVersionError}</p>}
          {!!(entry.controlVersions || []).length &&
            <PageControlVersionTable findings={entry.controlVersions} target={entry.context.destination.url} />}
          {entry.assetError && <p className="sim-warning" role="status">{entry.assetError}</p>}
          {entry.assets && <AssetReviewSummary plan={entry.assets} />}
          <ul>{entry.plan.warnings.map((warning, index) => <li key={index}>{warning}</li>)}</ul>
          <ul className="sim-error">{unresolvedPlanBlockers(entry.plan, entry.resolutions || []).map((blocker, index) => <li key={index}>{blocker}</li>)}</ul>
          <ul>{entry.plan.operations.map(operation => <li key={operation.key}>{operation.label}{operation.destructive ? ' (' + strings.Destructive + ')' : ''}</li>)}
            {(entry.resolutions || []).map(resolution => <li key={resolution.issue.key}>{resolution.action}: {resolution.issue.label}</li>)}</ul>
          {!entry.plan.operations.length && !(entry.resolutions || []).length && <p>{strings.TargetsBatchNoChanges}</p>}
          {requiresSolutionSecurity(entry.plan.solution) && <div>
            <h4>{strings.SecurityDestinationReview}</h4><p>{strings.SecurityMappingHelp}</p>
            {(entry.plan.solution.security ? entry.plan.solution.security.groups : []).map(group => <label className="sim-input" key={group.id}>
              {group.name} ({strings.SecurityExistingGroup})
              <input type="number" min={0} max={2147483647} step={1} aria-valuemin={0} aria-valuemax={2147483647}
                aria-valuenow={(entry.mappings || {})[group.id] || 0} value={(entry.mappings || {})[group.id] || 0}
                disabled={disabled || this.state.consumed} onChange={event => this.update(entry, {
                  mappings: { ...entry.mappings, [group.id]: Number(event.currentTarget.value) }, security: undefined, acknowledged: false, confirmation: ''
                })} />
            </label>)}
            {!!(entry.plan.solution.security && entry.plan.solution.security.folders || []).length && <div>
              <p>{strings.SecurityFolderOwnerHelp}</p>
              {this.props.renderButton(strings.SecurityLoadPrincipals, 'People', () => this.loadPrincipals(entry),
                disabled || this.state.consumed || entry.principalsLoading)}
              {entry.principalError && <p className="sim-error" role="alert">{entry.principalError}</p>}
              {(entry.plan.solution.security.folders || []).map(folder => <label className="sim-input" key={folder.id}>
                {strings.SecurityFolderOwner + ': ' + folder.name}
                <select aria-label={strings.SecurityFolderOwner + ': ' + entry.context.label + ': ' + folder.name}
                  disabled={disabled || this.state.consumed || entry.principalsLoading}
                  value={(entry.folderOwners || {})[folder.id] || ''}
                  onChange={event => {
                    const folderOwners = { ...entry.folderOwners }; const owner = Number(event.currentTarget.value);
                    if (owner) { folderOwners[folder.id] = owner; } else { delete folderOwners[folder.id]; }
                    this.update(entry, { folderOwners, security: undefined, acknowledged: false, confirmation: '' });
                  }}>
                  <option value="" aria-selected={!(entry.folderOwners || {})[folder.id]}>{strings.SecuritySelectFolderOwner}</option>
                  {(entry.principals || []).map(principal => <option key={principal.Id} value={principal.Id} aria-selected={principal.Id === (entry.folderOwners || {})[folder.id]}>
                    {principal.Title + ' (#' + principal.Id + ')'}
                  </option>)}
                </select>
              </label>)}
            </div>}
            {this.props.renderButton(strings.SecurityReview, 'Permissions', () => this.reviewSecurity(entry),
              disabled || this.state.consumed || !!unresolvedPlanBlockers(entry.plan, entry.resolutions || []).length)}
            {entry.security && <div>
              <p>{strings.SecurityDesired}: {entry.security.administrator.title} ({strings.SecurityFullControl})</p>
              <ul>{entry.security.groups.map(group => <li key={group.logicalId}>{group.name}: {group.native ? group.native.Title + ' (#' + group.native.Id + ')' : strings.SecurityGroupWillCreate}</li>)}</ul>
              <ul className="sim-error">{entry.security.blockers.map((text, index) => <li key={index}>{text}</li>)}</ul>
              <ul className="sim-warning">{entry.security.warnings.map((text, index) => <li key={index}>{text}</li>)}</ul>
              <SecurityPrivacyReview review={entry.security} />
              {entry.security.scopes.map(scope => <details key={scope.target.kind + ':' + scope.target.objectId}>
                <summary>{scope.target.title} | {scope.profile.mode}</summary><p>{scope.target.path || strings.SecurityPendingResource}</p>
                <p>{scope.unique ? strings.SecurityUnique : strings.SecurityInherited}</p>
                <h4>{strings.SecurityCurrent}</h4><ul>{scope.current.map(grant => <li key={grant.principalId}>{grant.title}: {grant.roleIds.join(', ')}</li>)}</ul>
                <h4>{strings.SecurityDesired}</h4><ul>{scope.desired.map(grant => <li key={grant.groupId}>{grant.groupId}: {strings['Security' + grant.permission]}</li>)}</ul>
                <p>{strings.SecurityExceptionsWarning} ({scope.children.length})</p>
              </details>)}
            </div>}
          </div>}
          <label className="sim-check"><input type="checkbox" checked={!!entry.acknowledged} aria-checked={!!entry.acknowledged}
            disabled={disabled || this.state.consumed} onChange={event => this.update(entry, { acknowledged: event.currentTarget.checked })} />
            {strings.TargetsBatchReview}</label>
          <label className="sim-input">{strings.MigrationTypeExactly} <strong>{this.expected(entry)}</strong>
            <input value={entry.confirmation || ''} disabled={disabled || this.state.consumed}
              onChange={event => this.update(entry, { confirmation: event.currentTarget.value })} /></label>
        </div>}
      </article>)}
    </section>;
  }
}

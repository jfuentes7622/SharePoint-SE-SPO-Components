import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { RegistryInventorySource, InventoryReport, InventoryRow, inventoryColumns, buildInventoryReport, inventoryCsv,
  InventoryComparisonStatus, inventoryComparisonStatuses, inventoryComparisonTotals } from '../solutionInventory';
import { ManagementStatus } from '../solutionManagement';
import { ManagerModal } from './ManagerDialog';
import './InventoryPanel.css';
import { InventoryTargetOption, InventoryTargetSelection } from '../solutionInventoryReader';

export interface IInventoryPanelProps {
  selectedSolutionId: string;
  initialScope?: 'selected' | 'all';
  /** Change whenever the registry, draft, target, mappings or known native state changes. */
  contextKey: string;
  /** Read-only adapter. Return per-solution failures, not an empty success for inaccessible records. */
  load: (scope: 'selected' | 'all', selectedSolutionId: string, includeLive: boolean,
    progress?: (stage: string, current?: string) => void, selections?: InventoryTargetSelection[]) => Promise<RegistryInventorySource>;
  discoverTargets?: (scope: 'selected' | 'all', selectedSolutionId: string) => Promise<InventoryTargetOption[]>;
  useSiteTheme?: boolean;
  buttonDisplayMode: string;
  disabled?: boolean;
  enableDiagnostics?: boolean;
  maxEvidenceAgeMs?: number;
  onReport?: (report: InventoryReport) => void;
}
export interface IInventoryPanelState {
  scope: 'selected' | 'all'; source?: RegistryInventorySource; loading: boolean; error: string;
  printView: boolean; now: string; requestedSolutionId: string;
  reportOpen?: boolean; progress?: string; progressSolution?: string; started?: number; includeLive?: boolean;
  targetOptions?: InventoryTargetOption[]; selectedTargets?: InventoryTargetSelection[]; discovering?: boolean;
  statusFilter?: string; technicalDetails?: boolean; progressDismissed?: boolean;
}
/** Registry inventory and read-only legacy Analyze. No provisioning or native write API is accepted. */
export class InventoryPanel extends React.Component<IInventoryPanelProps, IInventoryPanelState> {
  private mounted: boolean = false;
  private request: number = 0;
  private timer: number;
  private reportBody: HTMLDivElement;
  private returnFocus: HTMLElement;
  public constructor(props: IInventoryPanelProps) {
    super(props);
    this.state = { scope: props.initialScope || (props.selectedSolutionId ? 'selected' : 'all'), loading: false, error: '', printView: false,
      now: new Date().toISOString(), requestedSolutionId: '' };
  }
  public componentDidMount(): void {
    this.mounted = true;
    this.timer = window.setInterval(() => { if (this.mounted) { this.setState({ now: new Date().toISOString() }); } }, 1000);
  }
  public componentWillReceiveProps(next: IInventoryPanelProps): void {
    if (next.contextKey !== this.props.contextKey || next.selectedSolutionId !== this.props.selectedSolutionId) {
      this.request++;
      this.setState({ source: undefined, loading: false, error: strings.InventoryContextChanged, printView: false, reportOpen: false,
        targetOptions: undefined, selectedTargets: [], discovering: false });
    }
  }
  public componentWillUnmount(): void {
    this.mounted = false; this.request++; window.clearInterval(this.timer);
  }
  private report(source: RegistryInventorySource = this.state.source, now: string = this.state.now,
    solutionId: string = this.state.requestedSolutionId): InventoryReport {
    return source ? buildInventoryReport(source, solutionId, {
      now, maxAgeMs: this.props.maxEvidenceAgeMs === undefined ? 900000 : this.props.maxEvidenceAgeMs
    }, this.state.includeLive !== false) : undefined;
  }
  private async load(includeLive: boolean): Promise<void> {
    if (this.state.loading || this.state.discovering || this.props.disabled || this.state.scope === 'selected' && !this.props.selectedSolutionId) { return; }
    const request = ++this.request;
    const scope = this.state.scope;
    const selected = scope === 'selected' ? this.props.selectedSolutionId : '';
    this.returnFocus = document.activeElement as HTMLElement;
    this.setState({ loading: true, error: '', source: undefined, requestedSolutionId: selected, printView: false,
      reportOpen: false, started: Date.now(), progress: strings.InventoryProgressRegistry, progressSolution: '', includeLive,
      progressDismissed: false, statusFilter: '', technicalDetails: false });
    try {
      const loaded = await this.props.load(scope, selected, includeLive, (stage, current) => {
        if (this.mounted && request === this.request) {
          this.setState({ progress: strings['InventoryProgress' + stage] || strings.InventoryReading, progressSolution: current || '' });
        }
      }, this.props.discoverTargets ? (this.state.selectedTargets || []).map(value => ({ ...value })) : undefined);
      if (!this.mounted || request !== this.request) { return; }
      if (!loaded || !Array.isArray(loaded.solutions) || !Array.isArray(loaded.failures)) {
        throw new Error(strings.InventoryReaderInvalid);
      }
      const source = includeLive ? loaded : { ...loaded, solutions: loaded.solutions.map(solution => ({ ...solution, evidence: [] })) };
      const now = new Date().toISOString();
      this.setState({ source, now, loading: false, reportOpen: true });
      if (this.props.onReport) { this.props.onReport(this.report(source, now, selected)); }
    } catch (error) {
      console.error('[SolutionInventory]', error);
      if (this.mounted && request === this.request) {
        this.setState({ loading: false, source: undefined, error: error.message || String(error) });
      }
    }
  }
  private async discover(): Promise<void> {
    if (!this.props.discoverTargets || this.state.loading || this.state.discovering) { return; }
    const request = ++this.request;
    this.setState({ discovering: true, error: '', targetOptions: undefined, selectedTargets: [], source: undefined });
    try {
      const targetOptions = await this.props.discoverTargets(this.state.scope, this.state.scope === 'selected' ? this.props.selectedSolutionId : '');
      if (this.mounted && request === this.request) { this.setState({ targetOptions, discovering: false }); }
    } catch (error) {
      console.error('[SolutionInventory] Target discovery failed.', error);
      if (this.mounted && request === this.request) { this.setState({ discovering: false, error: error.message || String(error) }); }
    }
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode || 'text';
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled || this.state.loading || this.state.discovering || this.props.disabled} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private columnLabel(column: keyof InventoryRow): string {
    return strings['InventoryColumn' + column.charAt(0).toUpperCase() + column.slice(1)];
  }
  private statusLabel(status: ManagementStatus): string {
    return status === 'Managed' ? strings.InventoryManaged : status === 'Unmanaged' ? strings.InventoryUnmanaged :
      status === 'Mixed' ? strings.InventoryMixed : strings.InventoryUnclassified;
  }
  private outcomeLabel(outcome: string): string {
    return outcome === 'conforming' ? strings.InventoryConforming :
      outcome === 'nonconforming' ? strings.InventoryNonconforming : strings.InventoryNotVerified;
  }
  private evidenceLabel(state: string): string {
    if (this.state.includeLive === false) { return strings.InventoryEvidenceNotIncluded; }
    return state === 'current' ? strings.InventoryEvidenceCurrent :
      state === 'stale' ? strings.InventoryEvidenceStale : strings.InventoryEvidenceMissing;
  }
  private comparisonStatusLabel(status: InventoryComparisonStatus): string {
    return strings['InvSimple' + status.replace(/ /g, '')];
  }
  private download(): void {
    const report = this.report(this.state.source, new Date().toISOString());
    if (!report) { return; }
    try {
      const blob = new Blob([inventoryCsv(report)], { type: 'text/csv;charset=utf-8' });
      const legacy = navigator as Navigator & { msSaveBlob?: (value: Blob, name: string) => boolean };
      if (legacy.msSaveBlob) { legacy.msSaveBlob(blob, strings.InventoryCsvFileName); return; }
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement('a');
      anchor.href = url; anchor.download = strings.InventoryCsvFileName;
      document.body.appendChild(anchor); anchor.click(); document.body.removeChild(anchor);
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      console.error('[SolutionInventory]', error); this.setState({ error: strings.InventoryCsvFailed + ' ' + (error.message || String(error)) });
    }
  }
  private print(): void {
    try { printInventoryReport(this.reportBody, strings.InventoryHeading); } catch (error) {
      console.error('[SolutionInventory] Print failed.', error);
      this.setState({ error: error.message || String(error) });
    }
  }
  public render(): JSX.Element {
    const report = this.report();
    const columns = inventoryColumns.filter(column => !report || report.scope === 'all' || column !== 'solutionId' && column !== 'solutionName');
    const selectedSource = this.state.source && this.state.source.solutions.filter(value => value.definition.id === this.state.requestedSolutionId)[0];
    const selectedFailure = this.state.source && this.state.source.failures.filter(value => value.solutionId === this.state.requestedSolutionId)[0];
    const comparisons = report ? report.comparisons.filter(row => !this.state.statusFilter || row.status === this.state.statusFilter) : [];
    const totals = report ? inventoryComparisonTotals(report.comparisons) : {};
    return <section className={'si-inventory' + (this.state.printView ? ' si-inventory-print-view' : '')} aria-label={strings.InventoryAriaLabel}>
      <h3>{strings.InventoryHeading}</h3>
      <p>{strings.InventoryScopeNotice}</p>
      <div className="si-inventory-actions">
        <label>{strings.InventoryReportScope} <select value={this.state.scope} disabled={this.state.loading || this.props.disabled}
          onChange={event => {
            this.request++;
            this.setState({ scope: event.currentTarget.value as 'selected' | 'all', source: undefined, error: '', printView: false,
              targetOptions: undefined, selectedTargets: [], discovering: false });
          }}>
          <option value="selected" disabled={!this.props.selectedSolutionId} aria-selected={this.state.scope === 'selected'}>{strings.InventorySelectedSolution}</option>
          <option value="all" aria-selected={this.state.scope === 'all'}>{strings.InventoryAllSolutions}</option>
        </select></label>
        {this.button(strings.InventorySavedReport, 'BulletedList', () => this.load(false), this.state.scope === 'selected' && !this.props.selectedSolutionId)}
        {this.props.discoverTargets && this.button(strings.InventoryDiscoverTargets, 'Search', () => this.discover(), this.state.discovering)}
        {this.button(strings.InventoryAnalyze, 'Search', () => this.load(true),
          this.state.scope === 'selected' && !this.props.selectedSolutionId ||
          !!this.props.discoverTargets && (!(this.state.selectedTargets || []).length || this.state.discovering))}
      </div>
      {this.props.discoverTargets && <fieldset disabled={this.state.loading || this.state.discovering || this.props.disabled}>
        <legend>{strings.InventoryLiveTargetScope}</legend>
        <p>{strings.InventoryDiscoverTargetsHelp}</p>
        {this.state.discovering && <p role="status">{strings.InventoryDiscoveringTargets}</p>}
        {(this.state.targetOptions || []).map(option => <label className="si-inventory-target" key={option.solutionId + '/' + option.targetId}>
          <input type="checkbox" aria-checked={(this.state.selectedTargets || []).some(value =>
            value.solutionId === option.solutionId && value.targetId === option.targetId)} checked={(this.state.selectedTargets || []).some(value =>
            value.solutionId === option.solutionId && value.targetId === option.targetId)} onChange={event => {
              const selectedTargets = (this.state.selectedTargets || []).filter(value =>
                value.solutionId !== option.solutionId || value.targetId !== option.targetId);
              if (event.currentTarget.checked) { selectedTargets.push({ solutionId: option.solutionId, targetId: option.targetId }); }
              this.setState({ selectedTargets, source: undefined, reportOpen: false });
            }} /> {option.label} — {option.url} ({option.environment || strings.InventoryNotVerified})
        </label>)}
        {this.state.targetOptions && !this.state.targetOptions.length && <p>{strings.InventoryNoTargets}</p>}
      </fieldset>}
      {this.state.error && <p role="alert">{this.state.error}</p>}
      {this.state.loading && this.state.progressDismissed && <p role="status">{strings.InventoryReading} {this.state.progress}</p>}
      {this.state.loading && !this.state.progressDismissed && <ManagerModal title={this.state.includeLive ? strings.InventoryAnalyze : strings.InventorySavedReport}
        help={strings.InventoryReading} className="si-inventory-progress" useSiteTheme={this.props.useSiteTheme} returnFocus={this.returnFocus} onClose={() => {
          this.setState({ progressDismissed: true });
        }}>
        <div className="sim-dialog-body"><span className="sim-busy-spinner" aria-hidden="true" />
          <div role="status" aria-live="polite"><p>{this.state.progress}</p>
            {this.state.progressSolution && <p><strong>{this.state.progressSolution}</strong></p>}</div>
          <p>{strings.ProgressElapsed.replace('{0}', String(Math.max(0, Math.floor((Date.now() - this.state.started) / 1000))))}</p>
        </div>
      </ManagerModal>}
      {report && this.state.reportOpen && <ManagerModal title={this.state.includeLive ? strings.InventoryAnalyze : strings.InventorySavedReport}
        help={strings.InventoryScopeNotice} className="si-inventory-dialog" useSiteTheme={this.props.useSiteTheme} returnFocus={this.returnFocus}
        onClose={() => this.setState({ reportOpen: false })}>
        <div className="si-inventory-actions">
          {this.button(strings.InventoryDownloadCsv, 'Download', () => this.download())}
          {this.button(this.state.printView ? strings.InventoryStandardView : strings.InventoryPrintView, 'Print', () =>
            this.setState({ printView: !this.state.printView }))}
          {this.button(strings.InventoryPrintReport, 'Print', () => this.print())}
        </div>
        {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <div className={'sim-dialog-body si-inventory' + (this.state.printView ? ' si-inventory-print-view' : '')}
          role="region" aria-label={strings.InventoryTableCaption} tabIndex={0}
          ref={element => this.reportBody = element}>
        {report.scope === 'selected' && <div className="si-inventory-solution">
          <h3>{selectedSource ? selectedSource.definition.name : selectedFailure ? selectedFailure.name : strings.InventoryNotVerified}</h3>
          <p>{strings.InventoryColumnSolutionId}: <code>{this.state.requestedSolutionId}</code></p>
        </div>}
        <p>{strings.InventoryRegistry}: {report.registryUrl}<br />{strings.InventoryGenerated}: {report.generatedAt}<br />
          {strings.InventoryReportScope}: {report.scope === 'all' ? strings.InventoryAllAccessibleSolutions : strings.InventorySelectedSolution}<br />
          {strings.InventoryCompleteness}: {report.complete ? strings.InventoryCompleteNotice : strings.InventoryIncompleteNotice}<br />
          {report.liveVerification === 'not included' && strings.InventoryEvidenceNotIncluded}</p>
        <p>{strings.InventoryManagementNotice}</p>
        <h4>{strings.InvSimpleHeading}</h4>
        <p>{strings.InvSimpleHelp}</p>
        <div className="si-inventory-filters">
          <label>{strings.InvSimpleStatusFilter} <select value={this.state.statusFilter || ''} onChange={event =>
            this.setState({ statusFilter: event.currentTarget.value })}>
            <option value="" aria-selected={!this.state.statusFilter}>{strings.InvSimpleAllStatuses} ({report.comparisons.length})</option>
            {inventoryComparisonStatuses.map(status => <option key={status} value={status} aria-selected={this.state.statusFilter === status}>
              {this.comparisonStatusLabel(status)} ({totals[status]})</option>)}
          </select></label>
          <label><input type="checkbox" checked={!!this.state.technicalDetails} aria-checked={!!this.state.technicalDetails} onChange={event =>
            this.setState({ technicalDetails: event.currentTarget.checked })} /> {strings.InvSimpleTechnicalDetails}</label>
        </div>
        <ul className="si-inventory-totals" aria-label={strings.InvSimpleTotals}>
          {inventoryComparisonStatuses.map(status => <li key={status}>{this.comparisonStatusLabel(status)}: {totals[status]}</li>)}
        </ul>
        <p role="status" aria-live="polite">{strings.InvSimpleShowing.replace('{0}', String(comparisons.length))
          .replace('{1}', String(report.comparisons.length))}</p>
        <div className="si-inventory-scroll si-inventory-comparison" role="region" aria-label={strings.InvSimpleHeading} tabIndex={0}>
          <table>
            <caption>{strings.InvSimpleHeading}</caption>
            <thead><tr>
              {report.scope === 'all' && <th scope="col">{strings.InvSimpleSolution}</th>}
              <th scope="col">{strings.InvSimpleExpectedItem}</th><th scope="col">{strings.InvSimpleParent}</th>
              <th scope="col">{strings.InvSimpleType}</th><th scope="col">{strings.InvSimpleDestination}</th>
              <th scope="col">{strings.InvSimpleStatus}</th><th scope="col">{strings.InvSimpleReason}</th>
            </tr></thead>
            <tbody>{comparisons.map((row, index) => <tr key={index} className={
              row.status === 'Missing' || row.status === 'Different' ? 'si-inventory-alert-blocker' :
                row.status === 'Unable To Verify' ? 'si-inventory-alert-warning' : ''}>
              {report.scope === 'all' && <td>{row.solutionName}</td>}
              <td>{row.name}</td><td>{row.parent}</td><td>{row.kind}</td>
              <td>{row.destination || strings.InvSimpleNoDestination}{row.currentName && <div>{row.currentName}</div>}</td>
              <td><strong>{this.comparisonStatusLabel(row.status)}</strong></td><td>
                <div className="si-inventory-reason" tabIndex={0} aria-label={strings.InvSimpleReason}>{row.reason}</div>
                {this.state.technicalDetails && <dl className="si-inventory-row-details">
                  <dt>{strings.InventoryColumnLogicalId}</dt><dd>{row.logicalId}</dd>
                  <dt>{strings.InventoryColumnCurrentUrl}</dt><dd>{row.currentUrl}</dd>
                  <dt>{strings.InventoryLastObservation}</dt><dd>{row.observedAt}</dd>
                  <dt>{strings.InventoryColumnDetails}</dt><dd>{row.details}</dd>
                </dl>}
              </td>
            </tr>)}</tbody>
          </table>
        </div>
        {!comparisons.length && <p>{strings.InvSimpleNoRows}</p>}
        <h4>{strings.InvSimpleScope}</h4>
        <ul>{report.exclusions.map((exclusion, index) => <li key={index}>{exclusion}</li>)}</ul>
        {report.errors.length > 0 && <div role="alert"><h4>{strings.InventoryFailuresHeading}</h4>
          <ul>{report.errors.map((error, index) => <li key={index}>{error}</li>)}</ul></div>}
        {this.state.technicalDetails && <div className="si-inventory-technical">
        <h4>{strings.InvSimpleDetailedEvidence}</h4>
        {report.analyses.map(analysis => <div key={analysis.solutionId}>
          <h4>{report.scope === 'all' ? analysis.solutionId + ': ' : ''}<span className={analysis.status === 'Managed' ? 'si-inventory-managed' : 'si-inventory-unmanaged'}>
            {strings.InventoryManagement}: {this.statusLabel(analysis.status)}</span></h4>
          <p>{strings.InventoryVerification}: {this.outcomeLabel(analysis.outcome)}</p>
          {analysis.reasons.map((reason, index) => <p key={index}>{reason}</p>)}
          {analysis.targets.map(target => <p key={target.target.id}>{target.target.url} ({target.target.environment || strings.InventoryNotVerified}):
            {' '}{strings.InventoryManagement}: {this.statusLabel(target.status)}.
            {' '}{strings.InventoryVerification}: {this.outcomeLabel(target.outcome)}.
            {' '}{this.state.includeLive === false ? strings.InventoryEvidenceNotIncluded :
              strings.InventoryLastObservation + ': ' + (target.observedAt || strings.InventoryNotVerified) + ' (' + this.evidenceLabel(target.evidenceState) + ').'}
            {' '}{strings.InventoryNativeEditsNotice}</p>)}
        </div>)}
        <h4>{strings.InventoryPunchListHeading}</h4>
        <p>{strings.InventoryDesignNotice}</p>
        <div className="si-inventory-scroll" role="region" aria-label={strings.InventoryTableCaption} tabIndex={0}><table>
          <caption>{strings.InventoryTableCaption}</caption>
          <thead><tr>{columns.map(column => <th key={column} scope="col">{this.columnLabel(column)}</th>)}</tr></thead>
          <tbody>{report.rows.map((row, index) => <tr key={index} className={row.alert ? 'si-inventory-alert-' + row.alert : ''}>
            {columns.map(column => <td key={column}>{row[column]}</td>)}
          </tr>)}</tbody>
        </table></div>
        </div>}
        <div className="si-inventory-print-records">
          {report.rows.map((row, index) => <div className="si-inventory-print-record" key={index}>
            <h4>{row.section}: {row.originalName || row.currentName || row.logicalId || row.solutionName}</h4>
            <dl>{columns.filter(column => !!row[column]).map(column => <div key={column}>
              <dt>{this.columnLabel(column)}</dt><dd>{row[column]}</dd>
            </div>)}</dl>
          </div>)}
        </div>
      </div></ManagerModal>}
    </section>;
  }

}

export function printInventoryReport(content: HTMLElement, title: string): void {
    if (!content) { throw new Error(strings.InventoryReaderInvalid); }
    const frame = document.createElement('iframe');
    frame.title = title; frame.className = 'si-inventory-print-frame';
    document.body.appendChild(frame);
    try {
      const printDocument = frame.contentDocument;
      const printWindow = frame.contentWindow;
      if (!printDocument || !printWindow) { throw new Error(strings.InventoryPrintUnavailable); }
      printDocument.title = title;
      const style = printDocument.createElement('style');
      style.textContent = 'body{font:11pt "Segoe UI",sans-serif;color:#000;background:#fff;margin:12mm}' +
        '.si-inventory-scroll{display:none}.si-inventory-print-records{display:block}' +
        '.si-inventory-print-record{border-bottom:1px solid #999;padding:8px 0}' +
        'h4,dt{break-after:avoid;font-weight:bold}dd{margin:0 0 6px;white-space:pre-wrap;overflow-wrap:break-word}' +
        'p,li{overflow-wrap:break-word}';
      printDocument.head.appendChild(style);
      printDocument.body.appendChild(content.cloneNode(true));
      const cleanup = (): void => { if (frame.parentNode) { frame.parentNode.removeChild(frame); } };
      printWindow.addEventListener('afterprint', cleanup);
      printWindow.focus(); printWindow.print();
      window.setTimeout(cleanup, 60000);
    } catch (error) {
      if (frame.parentNode) { frame.parentNode.removeChild(frame); }
      throw error;
  }
}

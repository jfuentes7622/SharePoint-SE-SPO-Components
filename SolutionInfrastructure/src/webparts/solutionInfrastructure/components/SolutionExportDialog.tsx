import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerDialog } from './ManagerDialog';
import { IssueEvidenceReview } from '../IssueStore';

export interface ISolutionExportDialogProps {
  name: string; sources: { key: string; text: string }[]; error: string;
  onExport: (source: string, format: string, portable?: boolean) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  issuesAvailable?: boolean;
  onEvidenceReview?: (mode: 'all' | 'open') => Promise<IssueEvidenceReview[]>;
  onOperationsExport?: (source: string, format: string, issueMode: 'none' | 'all' | 'open', observation: boolean, history: boolean, evidence?: IssueEvidenceReview[], portable?: boolean) => void;
}
export interface ISolutionExportDialogState {
  source: string; format: string; reviewed: boolean; issueMode: 'none' | 'all' | 'open'; observation: boolean; history: boolean;
  includeEvidence: boolean; evidence?: IssueEvidenceReview[]; busy: boolean; error: string; portable: boolean;
}
export class SolutionExportDialog extends React.Component<ISolutionExportDialogProps, ISolutionExportDialogState> {
  private mounted: boolean = false;
  public constructor(props: ISolutionExportDialogProps) {
    super(props); this.state = { source: 'draft', format: 'zip', reviewed: false, issueMode: props.issuesAvailable ? 'all' : 'none',
      observation: false, history: true, includeEvidence: true, busy: false, error: '', portable: false };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  private async reviewEvidence(): Promise<void> {
    if (this.state.busy || this.state.issueMode === 'none' || !this.props.onEvidenceReview) { return; }
    this.setState({ busy: true, error: '', reviewed: false, evidence: undefined });
    try {
      const evidence = await this.props.onEvidenceReview(this.state.issueMode);
      if (this.mounted) { this.setState({ evidence }); }
    } catch (error) {
      console.error('[SolutionIssueEvidence] Export review failed.', error);
      if (this.mounted) { this.setState({ error: error.message || String(error) }); }
    } finally { if (this.mounted) { this.setState({ busy: false }); } }
  }
  public render(): JSX.Element {
    const evidenceRequired = this.state.format === 'zip' && this.state.issueMode !== 'none' && this.state.includeEvidence && !!this.props.onEvidenceReview;
    const blocked = !this.state.reviewed || this.state.busy || evidenceRequired && !this.state.evidence;
    return <ManagerDialog title={strings.ExportPackage} help={strings.PackageHelp} className="sim-solution-export" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
        <p><strong>{this.props.name}</strong></p>
        {!!this.props.error && <p className="sim-error" role="alert">{this.props.error}</p>}
        {!!this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <label className="sim-input">{strings.PackageSource}<select value={this.state.source} disabled={this.state.busy}
          onChange={event => this.setState({ source: event.currentTarget.value, reviewed: false })}>
          {this.props.sources.map(source => <option key={source.key} value={source.key} aria-selected={source.key === this.state.source}>{source.text}</option>)}
        </select></label>
        <label className="sim-input">{strings.TransferFormat}<select value={this.state.format} disabled={this.state.busy}
          onChange={event => this.setState({ format: event.currentTarget.value, reviewed: false })}>
          <option value="zip" aria-selected={this.state.format === 'zip'}>{strings.TransferZip}</option>
          <option value="json" aria-selected={this.state.format === 'json'}>{strings.TransferJson}</option>
        </select></label>
        {this.state.format === 'json' && <p className="sim-warning">{strings.TransferJsonHelp}</p>}
        {this.state.format === 'zip' && <div>
          <label className="sim-check"><input type="checkbox" checked={this.state.portable} aria-checked={this.state.portable} disabled={this.state.busy}
            onChange={event => this.setState({ portable: event.currentTarget.checked, reviewed: false })} />{strings.PackageIncludePortableSettings}</label>
          <p className="sim-note">{strings.PackagePortableSettingsHelp}</p>
        </div>}
        {this.props.onOperationsExport && this.state.format === 'zip' && <fieldset><legend>{strings.OperationsTransfer}</legend>
          <p className="sim-warning">{strings.OperationsSensitivity}</p>
          <label className="sim-input">{strings.Issues}<select value={this.state.issueMode} disabled={!this.props.issuesAvailable || this.state.busy}
            onChange={event => this.setState({ issueMode: event.currentTarget.value as ISolutionExportDialogState['issueMode'], reviewed: false, evidence: undefined })}>
            <option value="none" aria-selected={this.state.issueMode === 'none'}>{strings.OperationsNoIssues}</option>
            <option value="all" aria-selected={this.state.issueMode === 'all'}>{strings.IssuesAll}</option>
            <option value="open" aria-selected={this.state.issueMode === 'open'}>{strings.IssuesOpen}</option>
          </select></label>
          {!this.props.issuesAvailable && <p>{strings.IssuesNotInitialized}</p>}
          {this.props.onEvidenceReview && this.state.issueMode !== 'none' && <div>
            <label className="sim-check"><input type="checkbox" checked={this.state.includeEvidence} aria-checked={this.state.includeEvidence}
              disabled={this.state.busy} onChange={event => this.setState({ includeEvidence: event.currentTarget.checked, reviewed: false, evidence: undefined })} />{strings.IssuesEvidenceTransfer}</label>
            {this.state.includeEvidence && <div><p>{strings.IssuesEvidenceTransferHelp}</p>
              {this.props.renderButton(strings.IssuesEvidenceReview, 'DocumentSearch', () => this.reviewEvidence(), this.state.busy)}
              {this.state.evidence && <div><p>{this.state.evidence.length} {strings.IssuesEvidenceFiles}; {this.state.evidence.reduce((total, file) => total + file.size, 0)} {strings.IssuesEvidenceBytes}</p>
                {this.state.evidence.map(file => <p key={file.issueKey + ':' + file.name}>{file.title}: {file.name} ({file.size} {strings.IssuesEvidenceBytes})</p>)}</div>}
            </div>}
          </div>}
          <label className="sim-check"><input type="checkbox" checked={this.state.observation} aria-checked={this.state.observation}
            onChange={event => this.setState({ observation: event.currentTarget.checked, reviewed: false })} />{strings.OperationsObservationExport}</label>
          <label className="sim-check"><input type="checkbox" checked={this.state.history} aria-checked={this.state.history}
            onChange={event => this.setState({ history: event.currentTarget.checked, reviewed: false })} />{strings.OperationsHistoryExport}</label>
        </fieldset>}
        <label className="sim-check"><input type="checkbox" checked={this.state.reviewed} aria-checked={this.state.reviewed}
          disabled={this.state.busy || evidenceRequired && !this.state.evidence}
          onChange={event => this.setState({ reviewed: event.currentTarget.checked })} />{strings.ExportReview}</label>
      </div>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.TransferExport, 'Download', () => {
          if (!blocked && this.props.sources.some(source => source.key === this.state.source)) {
            if (this.props.onOperationsExport) {
              this.props.onOperationsExport(this.state.source, this.state.format, this.state.issueMode, this.state.observation, this.state.history,
                evidenceRequired ? this.state.evidence : undefined, this.state.format === 'zip' && this.state.portable);
            } else { this.props.onExport(this.state.source, this.state.format, this.state.format === 'zip' && this.state.portable); }
          }
        }, blocked)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ReporterDocumentStore } from '../ReporterDocumentStore';
import { ReporterDocument } from '../reporterDocuments';

export interface IReporterDocumentsPanelProps { store: ReporterDocumentStore; solutionId: string; buttonDisplayMode: string; }
export interface IReporterDocumentsPanelState { busy: boolean; documents: ReporterDocument[]; error: string; status: string; }
export class ReporterDocumentsPanel extends React.Component<IReporterDocumentsPanelProps, IReporterDocumentsPanelState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IReporterDocumentsPanelProps) {
    super(props); this.state = { busy: false, documents: [], error: '', status: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.refresh(); }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: IReporterDocumentsPanelProps): void {
    if (next.store !== this.props.store || next.solutionId !== this.props.solutionId) {
      this.setState({ documents: [], error: '', status: '' });
    }
  }
  public componentDidUpdate(previous: IReporterDocumentsPanelProps): void {
    if (previous.store !== this.props.store || previous.solutionId !== this.props.solutionId) { this.refresh(); }
  }
  private async work(action: () => Promise<void>): Promise<void> {
    if (this.working) { return; }
    const store = this.props.store; const solutionId = this.props.solutionId;
    this.working = true; this.setState({ busy: true, error: '', status: '' });
    try { await action(); } catch (error) {
      console.error('[ReporterDocuments]', error);
      if (this.mounted && store === this.props.store && solutionId === this.props.solutionId) { this.setState({ error: error.message || String(error) }); }
    } finally {
      this.working = false;
      if (this.mounted) {
        this.setState({ busy: false });
        if (store !== this.props.store || solutionId !== this.props.solutionId) { this.refresh(); }
      }
    }
  }
  public refresh(): Promise<void> {
    return this.work(async () => {
      const store = this.props.store; const solutionId = this.props.solutionId;
      this.setState({ documents: [] });
      if (!await store.connect()) {
        if (this.mounted && store === this.props.store && solutionId === this.props.solutionId) { this.setState({ status: strings.ReporterDocumentsSetupRequired }); }
        return;
      }
      const documents = await store.list(solutionId);
      if (this.mounted && store === this.props.store && solutionId === this.props.solutionId) {
        this.setState({ documents, status: documents.length ? '' : strings.ReporterDocumentsNone });
      }
    });
  }
  private button(label: string, icon: string, action: () => void): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={this.state.busy} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  public render(): JSX.Element {
    return <section className="sim-subpanel" aria-busy={this.state.busy} aria-label={strings.ReporterDocumentsTitle}>
      <h3>{strings.ReporterDocumentsTitle}</h3><p>{strings.ReporterDocumentsHelp}</p>
      <div role="alert">{this.state.error && <p className="sim-error">{this.state.error}</p>}</div>
      <p role="status">{this.state.status}</p>
      {this.button(strings.Refresh, 'Refresh', () => this.refresh())}
      <ul>{this.state.documents.map(value => <li key={value.documentId}>
        <strong>{value.name}</strong> {value.category} — {strings.ReporterDocumentsRevision.replace('{0}', String(value.revision))}
        {this.button(strings.DownloadDocument + ': ' + value.name, 'Download', () => this.work(async () => {
          const bytes = await this.props.store.download(value);
          const content = new Uint8Array(bytes.length); content.set(bytes);
          const url = URL.createObjectURL(new Blob([content.buffer], { type: 'application/octet-stream' }));
          const link = document.createElement('a'); link.href = url; link.download = value.name;
          document.body.appendChild(link);
          try { link.click(); } finally {
            document.body.removeChild(link); window.setTimeout(() => URL.revokeObjectURL(url), 1000);
          }
        }))}
      </li>)}</ul>
    </section>;
  }
}

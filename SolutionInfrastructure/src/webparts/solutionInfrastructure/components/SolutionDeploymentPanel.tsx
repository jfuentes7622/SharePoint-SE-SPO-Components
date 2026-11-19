import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, RunReport } from '../SharePointStore';
import { TargetContext } from '../deploymentTargets';
import { SolutionDeploymentReview, reviewSolutionDeployment, deploySolution } from '../solutionDeployment';
import { solutionNameMatches } from '../engine';

export interface ISolutionDeploymentPanelProps {
  store: SharePointStore; stored: StoredSolution; targets: TargetContext[]; defaultTargetId?: string;
  disabled: boolean; buttonDisplayMode: string; onBusy: (busy: boolean) => void;
}
export interface IState {
  selected: string[]; busy: boolean; error: string; review?: SolutionDeploymentReview; report?: RunReport;
  confirmation: string; acknowledged: boolean; updatePages: boolean; productionSamples: boolean; security: boolean;
}
export class SolutionDeploymentPanel extends React.Component<ISolutionDeploymentPanelProps, IState> {
  private mounted: boolean = false;
  public constructor(props: ISolutionDeploymentPanelProps) {
    super(props); this.state = { selected: [], busy: false, error: '', confirmation: '',
      acknowledged: false, updatePages: false, productionSamples: false, security: false };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  public componentWillReceiveProps(next: ISolutionDeploymentPanelProps): void {
    if (next.stored.definition.id !== this.props.stored.definition.id || next.stored.currentRelease !== this.props.stored.currentRelease ||
        next.defaultTargetId !== this.props.defaultTargetId || JSON.stringify(next.targets) !== JSON.stringify(this.props.targets)) {
      this.setState({ selected: [], review: undefined, report: undefined, confirmation: '',
        acknowledged: false, updatePages: false, productionSamples: false, security: false, error: '' });
    }
  }
  private async perform(action: () => Promise<void>): Promise<void> {
    this.setState({ busy: true, error: '' }); this.props.onBusy(true);
    try { await action(); } catch (error) {
      console.error('[SolutionDeploymentPanel] Deployment operation failed.', error);
      if (this.mounted) { this.setState({ error: error.message || String(error), review: undefined }); }
    } finally {
      if (this.mounted) { this.setState({ busy: false }); }
      this.props.onBusy(false);
    }
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={disabled} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  private check(label: string, key: 'acknowledged' | 'updatePages' | 'productionSamples' | 'security', disabled: boolean): JSX.Element {
    return <label className="sim-check"><input type="checkbox" checked={this.state[key]} aria-checked={this.state[key]} disabled={disabled}
      onChange={event => {
        const change: Pick<IState, 'acknowledged' | 'updatePages' | 'productionSamples' | 'security'> = {
          acknowledged: this.state.acknowledged, updatePages: this.state.updatePages,
          productionSamples: this.state.productionSamples, security: this.state.security
        };
        change[key] = event.currentTarget.checked; this.setState(change);
      }} />{label}</label>;
  }
  public render(): JSX.Element {
    const review = this.state.review;
    const disabled = this.props.disabled || this.state.busy;
    const targets = this.props.targets.filter(value => value.id !== this.props.defaultTargetId);
    const pageUpdates = !!review && review.targets.some(value => value.pages.pages.some(page => page.action === 'Update'));
    const security = !!review && review.targets.some(value => !!value.security);
    const samples = !!review && review.targets.some(value => value.context.environment === 'Production' &&
      (review.solution.dataSets || []).some(dataset => dataset.purpose === 'sample' && dataset.environments.indexOf('Production') >= 0 && dataset.rows.length > 0));
    const blocked = !review || review.targets.some(value => value.blockers.length > 0);
    return <section className="sim-solution-deployment">
      <h2>{strings.SolutionDeployTitle}</h2><p>{strings.SolutionDeployHelp}</p>
      <p className="sim-note">{strings.SolutionTransferHelp}</p>
      <p className="sim-warning">{strings.SolutionDeployDraftPages}</p>
      {this.state.error && <p role="alert" className="sim-error">{this.state.error}</p>}
      {!this.props.stored.currentRelease && <p className="sim-warning">{strings.SolutionDeployPublishFirst}</p>}
      <fieldset disabled={disabled}><legend>{strings.SolutionDeployTargets}</legend>
        <p>{strings.SolutionDeploySelectionHelp}</p>
        {!targets.length && <p>{strings.SolutionDeployNoTargets}</p>}
        {targets.map(target => <label key={target.id} className="sim-check">
          <input type="checkbox" checked={this.state.selected.indexOf(target.id) >= 0} aria-checked={this.state.selected.indexOf(target.id) >= 0}
            onChange={event => this.setState({
              selected: event.currentTarget.checked ? this.state.selected.concat(target.id) : this.state.selected.filter(id => id !== target.id),
              review: undefined, confirmation: '', acknowledged: false, updatePages: false, productionSamples: false, security: false
            })} />{target.label + ' | ' + target.environment + ' | ' + target.destination.url}
        </label>)}
      </fieldset>
      {this.button(strings.SolutionDeployReview, 'CheckMark', () => this.perform(async () => {
        const result = await reviewSolutionDeployment(this.props.store, this.props.stored, this.state.selected);
        if (this.mounted) { this.setState({ review: result, report: undefined, confirmation: '', acknowledged: false,
          updatePages: false, productionSamples: false, security: false }); }
      }), disabled || !this.state.selected.length || !this.props.stored.currentRelease)}
      {review && <div>
        <p><strong>{strings.SolutionDeploySnapshot}: </strong>{review.solution.name + ' | ' + review.solution.releaseId}</p>
        {review.targets.map(target => <section key={target.context.id}>
          <h3>{target.context.label + ' | ' + target.context.environment + ' | ' + target.context.destination.url}</h3>
          <ul>{target.blockers.map((message, index) => <li key={'b' + index} className="sim-error">{message}</li>)}
            {target.warnings.map((message, index) => <li key={'w' + index} className="sim-warning">{message}</li>)}</ul>
          <p>{strings.SolutionDeployIncluded + ': ' + (target.included.join(', ') || strings.NoRelease)}</p>
          <p>{strings.SolutionDeployExcluded + ': ' + (target.excluded.join(', ') || strings.NoRelease)}</p>
          <details><summary>{strings.SolutionDeployDetails}</summary>
            <h4>{strings.Resources}</h4><ul>{target.infrastructure.operations.map(operation => <li key={operation.key}>{operation.label}</li>)}</ul>
            <h4>{strings.Assets}</h4><ul>{target.assets.assets.map(asset => <li key={asset.document.id}>{asset.url}</li>)}</ul>
            <h4>{strings.Pages}</h4><ul>{target.pages.pages.map(page => <li key={page.id}>{page.action + ': ' + page.url}</li>)}</ul>
            <h4>{strings.Data}</h4><pre className="sim-asset-preview-source">{JSON.stringify(
              (review.solution.dataSets || []).filter(dataset => dataset.environments.indexOf(target.context.environment) >= 0), undefined, 2)}</pre>
            {target.security && <div><h4>{strings.SecurityTab}</h4><pre className="sim-asset-preview-source">{JSON.stringify(target.security, undefined, 2)}</pre></div>}
          </details>
        </section>)}
        {this.check(strings.SolutionDeployAcknowledge, 'acknowledged', disabled)}
        {pageUpdates && this.check(strings.SolutionDeployPageUpdates, 'updatePages', disabled)}
        {samples && this.check(strings.DataProductionApprove, 'productionSamples', disabled)}
        {security && this.check(strings.SolutionDeploySecurity, 'security', disabled)}
        <label className="sim-input">{strings.SolutionDeployConfirm + ': ' + review.solution.name}
          <input type="text" disabled={disabled} value={this.state.confirmation}
            onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>
      </div>}
      {!review && <p className="sim-note">{strings.SolutionDeployReviewFirst}</p>}
      {this.button(strings.SolutionDeployExecute, 'Upload', () => this.perform(async () => {
        const result = await deploySolution(this.props.store, this.props.stored, review, {
          confirmation: this.state.confirmation, acknowledged: this.state.acknowledged, updatePages: this.state.updatePages,
          productionSamples: this.state.productionSamples, security: this.state.security
        }, report => { if (this.mounted) { this.setState({ report }); } });
        if (this.mounted) { this.setState({ report: result, review: undefined, confirmation: '', acknowledged: false }); }
      }), disabled || blocked || !this.state.acknowledged || !review || !solutionNameMatches(this.state.confirmation, review.solution.name) ||
        pageUpdates && !this.state.updatePages || samples && !this.state.productionSamples || security && !this.state.security)}
      {this.state.report && <div role="status"><h3>{this.state.report.status}</h3>
        {this.state.report.error && <p className="sim-error">{this.state.report.error}</p>}
        <p>{this.state.report.id}</p>
        <ul>{this.state.report.operations.map(operation => <li key={operation.key}>{operation.status + ': ' + operation.label}
          {operation.error && <span className="sim-error">{' ' + operation.error}</span>}</li>)}</ul>
        {this.state.report.solutionDeployment && <details><summary>{strings.SolutionDeployJournals}</summary>
          {this.state.report.solutionDeployment.targets.map(target => <div key={target.context.id}>
            <h4>{target.context.label + ' | ' + target.context.destination.url}</h4>
            <ul>{target.phases.map(phase => <li key={phase.kind}>{phase.kind + ': ' + phase.status}
              {phase.runId && <code>{' ' + phase.runId}</code>}</li>)}</ul>
          </div>)}
        </details>}
      </div>}
    </section>;
  }
}

import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, solutionNameMatches } from '../engine';
import { ColumnRecreationReview } from '../columnResolution';
import { ManagerDialog } from './ManagerDialog';

export interface IColumnRecreationDialogProps {
  solution: SolutionDefinition; review?: ColumnRecreationReview; error: string;
  onReview: (allowDataLoss: boolean) => void;
  onCommit: (confirmation: string, writersPaused: boolean) => void;
  onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  deferred?: boolean;
}
export interface IColumnRecreationDialogState {
  confirmation: string; allowDataLoss: boolean; writersPaused: boolean; acknowledged: boolean;
}
export class ColumnRecreationDialog extends React.Component<IColumnRecreationDialogProps, IColumnRecreationDialogState> {
  public constructor(props: IColumnRecreationDialogProps) {
    super(props);
    this.state = { confirmation: '', allowDataLoss: false, writersPaused: false, acknowledged: false };
  }
  public componentWillReceiveProps(next: IColumnRecreationDialogProps): void {
    if (next.review && (!this.props.review || next.review.fingerprint !== this.props.review.fingerprint)) {
      this.setState({ acknowledged: false });
    }
  }
  public render(): JSX.Element {
    const review = this.props.review;
    const matches = !!review && review.recreation.allowDataLoss === this.state.allowDataLoss;
    const ready = matches && !review.blockers.length && this.state.writersPaused && this.state.acknowledged &&
      solutionNameMatches(this.state.confirmation, this.props.solution.name);
    return <ManagerDialog title={strings.ResolutionActionrecreate} help={strings.RecreateHelp}
      className="sim-resolution-dialog" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
        <p className="sim-note">{this.props.deferred ? strings.ResolutionStageHelp : strings.ResolutionResumeHelp}</p>
        {!!this.props.error && <p className="sim-error" role="alert">{this.props.error}</p>}
        {review && <section>
          <p>{strings.ResolutionPublishedColumn}: <code>{review.field.internalName}</code> ({review.field.type})</p>
          <p>{strings.ResolutionItemCount}: <strong>{review.itemCount}</strong></p>
          <p>{strings.RecreatePhysicalId}: <code>{review.recreation.targetGuid}</code></p>
          {!review.blockers.length && <p role="status">{strings.RecreateNoBlockers}</p>}
          {!!review.blockers.length && <ul className="sim-error" role="alert">{review.blockers.map((value, index) => <li key={index}>{value}</li>)}</ul>}
          <ul>{review.dependencies.map((value, index) => <li key={index}>{value}</li>)}</ul>
        </section>}
        <label className="sim-check"><input type="checkbox" checked={this.state.allowDataLoss}
          aria-checked={this.state.allowDataLoss} disabled={!review || !review.dataLossAvailable}
          onChange={event => this.setState({ allowDataLoss: event.currentTarget.checked, acknowledged: false })} />
          {strings.RecreateDiscardValues}</label>
        <p className="sim-note">{strings.RecreateEnvironmentHelp}</p>
        {this.props.renderButton(strings.RecreateReview, 'CheckMark', () => {
          this.setState({ acknowledged: false });
          this.props.onReview(this.state.allowDataLoss);
        })}
        {review && !matches && <p className="sim-warning" role="status">{strings.ResolutionReviewAgain}</p>}
        <label className="sim-check"><input type="checkbox" checked={this.state.writersPaused} aria-checked={this.state.writersPaused}
          onChange={event => this.setState({ writersPaused: event.currentTarget.checked, acknowledged: false })} />
          {strings.RecreateWritersPaused}</label>
        <label className="sim-input">{strings.RequiredSolutionName}: <strong>{this.props.solution.name}</strong>
          <span>{strings.SolutionNameMatchingHelp}</span><input value={this.state.confirmation}
            onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>
        <label className="sim-check"><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ResolutionAcknowledge}</label>
      </div>
      <footer className="sim-toolbar">
        {this.props.renderButton(this.props.deferred ? strings.ResolutionStage : strings.RecreateCommit, this.props.deferred ? 'CheckMark' : 'Delete',
          () => this.props.onCommit(this.state.confirmation, this.state.writersPaused), !ready)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

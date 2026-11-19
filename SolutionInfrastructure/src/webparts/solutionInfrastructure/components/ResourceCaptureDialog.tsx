import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ResourceCaptureReview } from '../resourceCapture';
import { ManagerDialog } from './ManagerDialog';

export interface IResourceCaptureDialogProps {
  review: ResourceCaptureReview; error: string; onAccept: () => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export class ResourceCaptureDialog extends React.Component<IResourceCaptureDialogProps, { acknowledged: boolean }> {
  public constructor(props: IResourceCaptureDialogProps) { super(props); this.state = { acknowledged: false }; }
  public render(): JSX.Element {
    const review = this.props.review;
    return <ManagerDialog title={strings.ResourceCaptureReview} help={strings.ResourceCaptureHelp}
      className="sim-resource-capture" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
        {!!this.props.error && <p className="sim-error" role="alert">{this.props.error}</p>}
        <ul>{review.registrations.map(registration => {
          const resource = review.definition.resources.filter(value => value.id === registration.resourceId)[0];
          return <li key={registration.resourceId}><strong>{resource.titleOverride || resource.name}</strong><br />
            <code>{resource.url}</code><br />{registration.original ? strings.ResourceRecapture : strings.ResourceCaptureRegister}</li>;
        })}</ul>
        {!!review.blockers.length && <div className="sim-error" role="alert"><ul>{review.blockers.map((value, index) => <li key={index}>{value}</li>)}</ul></div>}
        <p>{strings.ResourceCaptureScope}</p>
        <details><summary>{strings.ResourceCaptureTechnicalDetails}</summary>
          <p>{strings.ResourceCaptureLimitations}</p>
          <ul>{(review.systemColumns || []).map((entry, index) => <li key={index}>
            <strong>{entry.title}</strong>: {entry.columns.join(', ')}
          </li>)}</ul>
        </details>
        {!!review.warnings.length && <details open={true}><summary>{strings.Warnings}</summary>
          <ul className="sim-warning">{review.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>
        </details>}
        {!review.changes.length && <p>{strings.ResourceCaptureNoChanges}</p>}
        <table className="sim-responsive-table"><thead><tr><th>{strings.Operation}</th><th>{strings.ResourceCaptureBefore}</th><th>{strings.ResourceCaptureAfter}</th></tr></thead>
          <tbody>{review.changes.map((change, index) => <tr key={index}>
            <td data-label={strings.Operation}>{change.label}</td>
            <td data-label={strings.ResourceCaptureBefore}><pre className="sim-json">{change.before || strings.ResourceCaptureAbsent}</pre></td>
            <td data-label={strings.ResourceCaptureAfter}><pre className="sim-json">{change.after || strings.ResourceCaptureAbsent}</pre></td>
          </tr>)}</tbody></table>
        <label className="sim-check"><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ResourceCaptureAcknowledge}</label>
      </div>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.ResourceCaptureAccept, 'CheckMark', this.props.onAccept, !this.state.acknowledged || !!review.blockers.length)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

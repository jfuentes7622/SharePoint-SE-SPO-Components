import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerDialog } from './ManagerDialog';

export interface ISnapshotPublishedDialogProps {
  onCompare: () => void; onClose: () => void;
  renderButton: (label: string, icon: string, action: () => void) => JSX.Element;
}

export class SnapshotPublishedDialog extends React.Component<ISnapshotPublishedDialogProps, {}> {
  public render(): JSX.Element {
    return <ManagerDialog title={strings.SnapshotPublishedTitle} help={strings.SnapshotPublishedHelp}
      className="sim-snapshot-dialog" onClose={this.props.onClose}>
      <p>{strings.SnapshotNextStep}</p>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.SnapshotGoCompare, 'CheckMark', this.props.onCompare)}
        {this.props.renderButton(strings.SnapshotClose, 'Cancel', this.props.onClose)}
      </footer>
    </ManagerDialog>;
  }
}

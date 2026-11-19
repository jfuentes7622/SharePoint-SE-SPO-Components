import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ResourcePickerEntry } from '../SharePointStore';
import { ManagerDialog } from './ManagerDialog';
import { Pager, historyPageSize } from './Pager';

export interface IResourcePickerDialogProps {
  entries: ResourcePickerEntry[]; kind?: string; expectedUrl?: string; error: string;
  multiple?: boolean; onSelectMany?: (entries: ResourcePickerEntry[]) => void;
  onSelect: (entry: ResourcePickerEntry, alignUrl: boolean) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IResourcePickerDialogState { filter: string; kind: string; page: number; selected: string; alignUrl: boolean; selection: string[]; }
export class ResourcePickerDialog extends React.Component<IResourcePickerDialogProps, IResourcePickerDialogState> {
  public constructor(props: IResourcePickerDialogProps) {
    super(props); this.state = { filter: '', kind: props.kind || '', page: 0, selected: '', alignUrl: false, selection: [] };
  }
  public render(): JSX.Element {
    const filter = this.state.filter.trim().toLowerCase();
    const entries = this.props.entries.filter(entry => (!this.state.kind || entry.kind === this.state.kind) &&
      (!filter || (entry.title + ' ' + entry.url).toLowerCase().indexOf(filter) >= 0));
    const selected = entries.filter(entry => entry.id === this.state.selected)[0];
    const selection = this.props.entries.filter(entry => this.state.selection.indexOf(entry.id) >= 0 && !entry.owner);
    const differs = !!selected && !!this.props.expectedUrl && selected.url.toLowerCase() !== this.props.expectedUrl.toLowerCase();
    return <ManagerDialog title={this.props.multiple ? strings.ResourceCaptureRegister : strings.ResourcePickerTitle}
      help={this.props.multiple ? strings.ResourceCapturePickerHelp : strings.ResourcePickerHelp} className="sim-resource-picker" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
        {!!this.props.error && <p className="sim-error" role="alert">{this.props.error}</p>}
        <div className="sim-grid">
          <label className="sim-input">{strings.ResourcePickerFilter}<input value={this.state.filter}
            onChange={event => this.setState({ filter: event.currentTarget.value, page: 0, selected: '', alignUrl: false })} /></label>
          <label className="sim-input">{strings.ResourcePickerKind}<select value={this.state.kind} disabled={!!this.props.kind}
            onChange={event => this.setState({ kind: event.currentTarget.value, page: 0, selected: '', alignUrl: false })}>
            <option value="" aria-selected={!this.state.kind}>{strings.ResourcePickerAll}</option>
            <option value="list" aria-selected={this.state.kind === 'list'}>{strings.List}</option>
            <option value="library" aria-selected={this.state.kind === 'library'}>{strings.DocumentLibrary}</option>
          </select></label>
        </div>
        {!entries.length && <p>{strings.ResourcePickerEmpty}</p>}
        <table className="sim-responsive-table"><thead><tr><th>{strings.Resources}</th><th>{strings.ResourcePickerUrl}</th><th>{strings.Status}</th><th>{strings.Operation}</th></tr></thead>
          <tbody>{entries.slice(this.state.page * historyPageSize, (this.state.page + 1) * historyPageSize).map(entry => <tr key={entry.id}>
            <td data-label={strings.Resources}>{entry.title}<br />{entry.kind === 'list' ? strings.List : strings.DocumentLibrary}</td>
            <td data-label={strings.ResourcePickerUrl}><code>{entry.url}</code></td>
            <td data-label={strings.Status}>{entry.owner ? strings.ResourcePickerOwned + ': ' + entry.owner : strings.ResourcePickerAvailable}</td>
            <td data-label={strings.Operation}>{this.props.multiple ?
              <label className="sim-check"><input type="checkbox" disabled={!!entry.owner}
                checked={this.state.selection.indexOf(entry.id) >= 0} aria-checked={this.state.selection.indexOf(entry.id) >= 0}
                onChange={event => {
                  const checked = event.currentTarget.checked;
                  this.setState(previous => ({ selection: previous.selection.filter(id => id !== entry.id).concat(checked ? [entry.id] : []) }));
                }} />{strings.ResourcePickerSelect + ': ' + entry.title}</label> :
              this.props.renderButton(entry.id === this.state.selected ? strings.ResourcePickerSelected : strings.ResourcePickerSelect,
                'CheckMark', () => this.setState({ selected: entry.id, alignUrl: false }), !!entry.owner)}</td>
          </tr>)}</tbody></table>
        <Pager count={entries.length} page={this.state.page} onChange={page => this.setState({ page })}
          renderButton={this.props.renderButton} />
        {selected && <p><strong>{selected.title}</strong><br /><code>{selected.id}</code><br /><code>{selected.url}</code></p>}
        {differs && <div className="sim-warning"><p>{strings.ResourcePickerUrlReview}</p>
          <p><code>{this.props.expectedUrl}</code><br /><code>{selected.url}</code></p>
          <label className="sim-check"><input type="checkbox" checked={this.state.alignUrl} aria-checked={this.state.alignUrl}
            onChange={event => this.setState({ alignUrl: event.currentTarget.checked })} />{strings.ResourcePickerAlignUrl}</label>
        </div>}
      </div>
      <footer className="sim-toolbar">
        {this.props.multiple ? this.props.renderButton(strings.ResourceCaptureReview + ' (' + selection.length + ')', 'CheckMark',
          () => this.props.onSelectMany(selection), !selection.length) : this.props.renderButton(strings.ResourcePickerUse, 'CheckMark', () => {
          if (selected && !selected.owner && (!differs || this.state.alignUrl)) { this.props.onSelect(selected, this.state.alignUrl); }
        }, !selected || !!selected.owner || differs && !this.state.alignUrl)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerModal } from './ManagerDialog';
import { ExistingListDataReader, ExistingListChoice, ExistingListRecord, ExistingListPage, existingListImportSource } from '../existingListData';
import { DataImportSource } from '../dataEngine';

export interface ExistingListImportProps {
  library?: boolean;
  destination: string; initialSite: string;
  reader(site: string): ExistingListDataReader;
  onImport(source: DataImportSource, name: string): void;
  onClose(): void;
  renderButton(label: string, icon: string, action: () => void, disabled?: boolean): JSX.Element;
}
export interface ExistingListImportState {
  site: string; loadedSite: string; list: string; lists: ExistingListChoice[]; page?: ExistingListPage;
  selected: ExistingListRecord[]; busy: boolean; error: string;
}
export class ExistingListImportDialog extends React.Component<ExistingListImportProps, ExistingListImportState> {
  private sequence: number = 0;
  private mounted: boolean = false;
  public constructor(props: ExistingListImportProps) {
    super(props); this.state = { site: props.initialSite, loadedSite: '', list: '', lists: [], selected: [], busy: false, error: '' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; this.sequence++; }
  private async load(action: () => Promise<Partial<ExistingListImportState>>): Promise<void> {
    const sequence = ++this.sequence;
    this.setState({ busy: true, error: '' });
    try {
      const change = await action();
      if (this.mounted && sequence === this.sequence) { this.setState(previous => ({ ...previous, ...change })); }
    } catch (error) {
      console.error('[ExistingListImport]', error);
      if (this.mounted && sequence === this.sequence) { this.setState({ error: error.message || String(error) }); }
    } finally { if (this.mounted && sequence === this.sequence) { this.setState({ busy: false }); } }
  }
  private next(after: number): void {
    this.load(async () => ({ page: await this.props.reader(this.state.loadedSite).page(this.state.list, after) }));
  }
  public render(): JSX.Element {
    return <ManagerModal title={this.props.library ? strings.LibraryImportExisting : strings.DataImportExisting}
      help={this.props.library ? strings.LibraryImportExistingHelp : strings.DataImportExistingHelp} className="sim-data-import-dialog" onClose={this.props.onClose}>
      <div className="sim-dialog-body">
        <p><strong>{strings.DataImportDestination}: </strong>{this.props.destination}</p>
        <p className="sim-note">{this.props.library ? strings.LibraryImportExistingHelp : strings.DataImportExistingRestrictions}</p>
        {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <label className="sim-input">{strings.DataImportSite}<input value={this.state.site} disabled={this.state.busy}
          onChange={event => { this.sequence++; this.setState({ site: event.currentTarget.value, loadedSite: '', lists: [], list: '', page: undefined, selected: [], error: '' }); }} /></label>
        {this.props.renderButton(this.props.library ? strings.LibraryBrowse : strings.DataImportBrowseLists, 'Search', () => this.load(async () => {
          const site = this.state.site.trim();
          return { lists: await this.props.reader(site).lists(), loadedSite: site, list: '', page: undefined, selected: [] };
        }), this.state.busy || !this.state.site.trim())}
        <label className="sim-input">{this.props.library ? strings.LibrarySourceLibrary : strings.DataImportSourceList}<select value={this.state.list} disabled={this.state.busy}
          onChange={event => { this.sequence++; this.setState({ list: event.currentTarget.value, page: undefined, selected: [], error: '' }); }}>
          <option value="" aria-selected={!this.state.list}>{strings.DataImportChooseList}</option>
          {this.state.lists.map(list => <option key={list.Id} value={list.Id} aria-selected={this.state.list === list.Id}>{list.Title}</option>)}
        </select></label>
        {this.props.renderButton(strings.DataImportBrowseRows, 'View', () => this.next(0), this.state.busy || !this.state.list)}
        {this.state.page && <div>
          <p>{strings.DataImportSelectedCount}: {this.state.selected.length} / 1,000</p>
          <details><summary>{strings.DataImportExcludedColumns}</summary><p>{this.state.page.excluded.join(', ')}</p></details>
          <div className="sim-import-scroll"><table><thead><tr><th>{strings.DataImportSelectRow}</th><th>{strings.DataValues}</th></tr></thead>
            <tbody>{this.state.page.rows.map(row => <tr key={row.id}>
              <td><label><input type="checkbox" disabled={this.state.busy || this.state.selected.length >= 1000 && !this.state.selected.some(value => value.id === row.id)}
                checked={this.state.selected.some(value => value.id === row.id)}
                aria-checked={this.state.selected.some(value => value.id === row.id)} onChange={event => this.setState({
                  selected: event.currentTarget.checked ? this.state.selected.concat([row]) : this.state.selected.filter(value => value.id !== row.id)
                })} />{strings.DataImportSelectRow} {row.id}</label></td><td>{JSON.stringify(row.values)}</td>
            </tr>)}</tbody></table></div>
          {!this.state.page.rows.length && <p>{strings.DataNoRecords}</p>}
          {this.props.renderButton(strings.DataNextRecords, 'ChevronRight', () => this.next(this.state.page.rows[this.state.page.rows.length - 1].id),
            this.state.busy || this.state.page.rows.length !== 50)}
        </div>}
      </div>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.DataImportMapSelected, 'Forward', () => {
          try {
            this.props.onImport(existingListImportSource(this.state.selected), this.state.loadedSite + ' / ' +
              this.state.lists.filter(list => list.Id === this.state.list)[0].Title);
          } catch (error) { console.error('[ExistingListImport]', error); this.setState({ error: error.message || String(error) }); }
        }, this.state.busy || !this.state.selected.length)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onClose, this.state.busy)}
      </footer>
    </ManagerModal>;
  }
}

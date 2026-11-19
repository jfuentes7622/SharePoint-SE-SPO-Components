import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, DataSetDefinition, DataRow, dataFields } from '../engine';
import {
  DataImportSource, DataColumnMapping, DataImportDateOptions, DataChoiceIssue, DataChoiceResolution, autoDataMapping,
  dataImportChoiceIssues, reviewMappedDataImport
} from '../dataEngine';
import { ManagerDialog } from './ManagerDialog';

export interface IDataImportDialogProps {
  solution: SolutionDefinition; dataset: DataSetDefinition; source: DataImportSource; fileName: string; replace: boolean;
  onImport: (mappings: DataColumnMapping[], dates: DataImportDateOptions, choices: DataChoiceResolution[]) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IDataImportDialogState { mappings: DataColumnMapping[]; dates: DataImportDateOptions; choices: DataChoiceResolution[]; error: string; }

export class DataImportDialog extends React.Component<IDataImportDialogProps, IDataImportDialogState> {
  public constructor(props: IDataImportDialogProps) {
    super(props); this.state = { mappings: autoDataMapping(props.source, props.solution, props.dataset),
      dates: { order: 'auto', timezone: 'local' }, choices: [], error: '' };
  }
  private update(fieldId: string, changes: { mode?: DataColumnMapping['mode']; column?: string; value?: string }): void {
    this.setState({ mappings: this.state.mappings.map(mapping => mapping.fieldId === fieldId ? { ...mapping, ...changes } : mapping),
      choices: this.state.choices.filter(choice => choice.fieldId !== fieldId), error: '' });
  }
  private resolve(issue: DataChoiceIssue, selection: string): void {
    const choices = this.state.choices.filter(choice => choice.fieldId !== issue.fieldId || choice.value !== issue.value);
    if (selection !== 'unresolved') {
      choices.push({ fieldId: issue.fieldId, value: issue.value, mode: selection.indexOf('map:') === 0 ? 'map' : selection === 'add' ? 'add' : 'ignore',
        target: selection.indexOf('map:') === 0 ? selection.slice(4) : '' });
    }
    this.setState({ choices, error: '' });
  }
  private preview(): { rows: DataRow[]; error: string; issues: DataChoiceIssue[]; additions: { fieldId: string; value: string }[] } {
    let issues: DataChoiceIssue[] = [];
    try {
      if (!this.props.source.rows.length) { throw new Error(strings.DataImportEmpty); }
      issues = dataImportChoiceIssues(this.props.source, this.state.mappings, this.props.solution, this.props.dataset);
      const review = reviewMappedDataImport(this.props.source, this.state.mappings, this.props.solution, this.props.dataset,
        this.props.replace, this.state.dates, this.state.choices);
      return { rows: review.rows, error: '', issues, additions: review.additions };
    } catch (error) { return { rows: [], error: error.message, issues, additions: [] }; }
  }
  private commit(): void {
    try { this.props.onImport(this.state.mappings, this.state.dates, this.state.choices); } catch (error) {
      console.error('[DataImportDialog] ' + error.message); this.setState({ error: error.message });
    }
  }
  public render(): JSX.Element {
    const resource = this.props.solution.resources.filter(value => value.id === this.props.dataset.resourceId)[0];
    const fields = dataFields(resource).filter(field => field.type !== 'User');
    const unused = this.props.source.columns.filter(column => !this.state.mappings.some(mapping => mapping.mode === 'column' && mapping.column === column));
    const preview = this.preview();
    return <ManagerDialog title={strings.DataImportMapping} help={strings.DataImportMappingHelp} className="sim-data-import-dialog" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
      <p><strong>{this.props.solution.name} / {this.props.dataset.name}</strong> - {this.props.fileName} ({this.props.source.rows.length} {strings.DataRows})</p>
      <p className={this.props.replace ? 'sim-warning' : 'sim-note'}>{this.props.replace ? strings.DataImportReplaceHelp : strings.DataImportMergeHelp}</p>
      {!!(this.state.error || preview.error) && <p className="sim-error" role="alert">{this.state.error || preview.error}</p>}
      {fields.some(field => field.type === 'DateTime') && <details><summary>{strings.DataImportDateOptions}</summary>
        <div className="sim-grid">
          <label className="sim-input">{strings.DataImportDateOrder}<select value={this.state.dates.order} onChange={event => {
            const value = event.currentTarget.value;
            this.setState({ dates: { ...this.state.dates, order: value === 'mdy' ? 'mdy' : value === 'dmy' ? 'dmy' : 'auto' }, error: '' });
          }}>
            <option value="auto" aria-selected={this.state.dates.order === 'auto'}>{strings.DataImportDateAuto}</option>
            <option value="mdy" aria-selected={this.state.dates.order === 'mdy'}>{strings.DataImportDateMDY}</option>
            <option value="dmy" aria-selected={this.state.dates.order === 'dmy'}>{strings.DataImportDateDMY}</option>
          </select></label>
          <label className="sim-input">{strings.DataImportTimezone}<select value={this.state.dates.timezone} onChange={event =>
            this.setState({ dates: { ...this.state.dates, timezone: event.currentTarget.value === 'utc' ? 'utc' : 'local' }, error: '' })}>
            <option value="local" aria-selected={this.state.dates.timezone === 'local'}>{strings.DataImportLocal}</option>
            <option value="utc" aria-selected={this.state.dates.timezone === 'utc'}>UTC</option>
          </select></label>
        </div><p className="sim-note">{strings.DataImportDateHelp}</p>
      </details>}
      <details open={true}><summary>{strings.DataImportMapping}</summary>
      <div className="sim-import-scroll"><table><thead><tr><th>{strings.DataImportDestination}</th><th>{strings.DataImportSource}</th></tr></thead><tbody>
        {this.state.mappings.map(mapping => {
          const field = fields.filter(value => value.id === mapping.fieldId)[0];
          return <tr key={field.id}><td><strong>{field.title}</strong><br /><code>{field.internalName}</code> - {field.type}
            {field.id === this.props.dataset.keyFieldId ? ' - ' + strings.DataImportKey : field.required ? ' - ' + strings.DataImportRequired : ''}</td>
            <td><label className="sim-input">{field.title + ' - ' + strings.DataImportSource}
              <select value={mapping.mode === 'column' ? 'column:' + mapping.column : mapping.mode} onChange={event => {
                const value = event.currentTarget.value;
                this.update(field.id, value.indexOf('column:') === 0 ? { mode: 'column', column: value.slice(7) } :
                  { mode: value === 'static' ? 'static' : 'ignore', column: '' });
              }}>
                <option value="ignore" aria-selected={mapping.mode === 'ignore'}>{strings.DataImportIgnore}</option>
                <option value="static" aria-selected={mapping.mode === 'static'}>{strings.DataImportStatic}</option>
                {this.props.source.columns.map(column => <option key={column} value={'column:' + column}
                  aria-selected={mapping.mode === 'column' && mapping.column === column}>{column}</option>)}
              </select></label>
              {mapping.mode === 'static' && <label className="sim-input">{field.title + ' - ' + strings.DataImportStatic}
                <input type="text" value={mapping.value} onChange={event => this.update(field.id, { value: event.currentTarget.value })} /></label>}
            </td></tr>;
        })}
      </tbody></table></div>
      <p className="sim-note">{strings.DataImportStaticHelp}</p>
      <p><strong>{strings.DataImportUnused}: </strong>{unused.length ? unused.join(', ') : strings.DataImportNone}</p>
      </details>
      {!!preview.issues.length && <details open={true}><summary>{strings.DataImportResolveChoices} ({preview.issues.length})</summary>
        <p className="sim-note">{strings.DataImportChoicesHelp}</p>
        {preview.issues.map(issue => {
          const field = fields.filter(candidate => candidate.id === issue.fieldId)[0];
          const resolution = this.state.choices.filter(choice => choice.fieldId === issue.fieldId && choice.value === issue.value)[0];
          const selected = resolution ? resolution.mode === 'map' ? 'map:' + resolution.target : resolution.mode : 'unresolved';
          return <div className="sim-choice-resolution" key={JSON.stringify([issue.fieldId, issue.value])}>
            <p><strong>{field.title}</strong> (<code>{field.internalName}</code>) - {strings.DataImportIncomingChoice}: <code>{JSON.stringify(issue.value)}</code></p>
            <p title={issue.rows.join(', ')}>{strings.DataImportAffectedRows}: {issue.rows.length} ({issue.rows.slice(0, 10).join(', ')}{issue.rows.length > 10 ? ', ...' : ''})</p>
            <label className="sim-input">{field.title + ' - ' + JSON.stringify(issue.value) + ' - ' + strings.DataImportChoiceResolution}
              <select value={selected} onChange={event => this.resolve(issue, event.currentTarget.value)}>
                <option value="unresolved" aria-selected={selected === 'unresolved'}>{strings.DataImportChoiceChoose}</option>
                <option value="add" aria-selected={selected === 'add'}>{strings.DataImportChoiceAdd}</option>
                {!field.required && field.id !== this.props.dataset.keyFieldId &&
                  <option value="ignore" aria-selected={selected === 'ignore'}>{strings.DataImportChoiceIgnore}</option>}
                <optgroup label={strings.DataImportChoiceMap}>
                  {field.choices.map(choice => <option key={choice} value={'map:' + choice} aria-selected={selected === 'map:' + choice}>{choice}</option>)}
                </optgroup>
              </select>
            </label>
          </div>;
        })}
      </details>}
      {!!preview.additions.length && <div className="sim-warning"><strong>{strings.DataImportChoiceAdditions}</strong>
        <ul>{preview.additions.map(addition => <li key={JSON.stringify([addition.fieldId, addition.value])}>
          {fields.filter(field => field.id === addition.fieldId)[0].title}: <code>{JSON.stringify(addition.value)}</code>
        </li>)}</ul><p>{strings.DataImportChoicePublishHelp}</p>
      </div>}
      {!!preview.rows.length && <details><summary>{strings.DataImportPreview}</summary><div className="sim-import-scroll"><table><thead><tr>
        {fields.map(field => <th key={field.id}>{field.title}</th>)}
      </tr></thead><tbody>{preview.rows.slice(0, 5).map((row, index) => <tr key={index}>
        {fields.map(field => <td key={field.id}>{Object.prototype.hasOwnProperty.call(row.values, field.id) ? JSON.stringify(row.values[field.id]) : strings.DataImportOmitted}</td>)}
      </tr>)}</tbody></table></div></details>}
      </div>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.DataImportCommit, 'Upload', () => this.commit(), !!preview.error)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

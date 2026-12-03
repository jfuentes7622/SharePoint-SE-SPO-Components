import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, DataSetDefinition, DataRow, dataFields, maxDocumentTotalBytes } from '../engine';
import {
  DataImportSource, DataColumnMapping, DataImportDateOptions, DataChoiceIssue, DataChoiceResolution, autoDataMapping,
  dataImportChoiceIssues, reviewMappedDataImport, DataImportFile
} from '../dataEngine';
import { LibraryImportOptions, LibraryImportFilePlan, defaultLibraryImportOptions, libraryImportMode, planLibraryImport, libraryPreviewFiles, readLibraryZip } from '../libraryData';
import { ManagerDialog } from './ManagerDialog';
import { ImportExpressionEditor } from './ImportExpressionEditor';
import { compileExpression } from '../../../../../scripts/generated-values';

export interface IDataImportDialogProps {
  solution: SolutionDefinition; dataset: DataSetDefinition; source: DataImportSource; fileName: string; replace: boolean;
  onImport: (mappings: DataColumnMapping[], dates: DataImportDateOptions, choices: DataChoiceResolution[],
    library?: LibraryImportOptions, files?: DataImportFile[]) => void | Promise<void>; onCancel: () => void;
  readFile?: (file: File, maximum: number) => Promise<Uint8Array>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IDataImportDialogState {
  mappings: DataColumnMapping[]; dates: DataImportDateOptions; choices: DataChoiceResolution[]; error: string;
  library: LibraryImportOptions; perRowFileMode: boolean; files: DataImportFile[]; busy: boolean;
}

export class DataImportDialog extends React.Component<IDataImportDialogProps, IDataImportDialogState> {
  private disposed: boolean = false;
  public componentWillUnmount(): void { this.disposed = true; }
  public constructor(props: IDataImportDialogProps) {
    super(props); this.state = { mappings: autoDataMapping(props.source, props.solution, props.dataset),
      dates: { order: 'auto', timezone: 'local' }, choices: [], error: '',
      library: { ...defaultLibraryImportOptions(props.source), modeColumn: '' }, perRowFileMode: false,
      files: props.source.files || [], busy: false };
  }
  private update(fieldId: string, changes: { mode?: DataColumnMapping['mode']; column?: string; value?: string; expression?: string }): void {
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
        this.props.replace, this.state.dates, this.state.choices, this.isLibrary() ?
          libraryPreviewFiles(planLibraryImport(this.props.source, this.state.library, this.state.files)) : undefined);
      return { rows: review.rows, error: '', issues, additions: review.additions };
    } catch (error) { return { rows: [], error: error.message, issues, additions: [] }; }
  }
  private isLibrary(): boolean {
    return this.props.solution.resources.some(value => value.id === this.props.dataset.resourceId && value.kind === 'library');
  }
  private async commit(): Promise<void> {
    this.setState({ busy: true, error: '' });
    try { await this.props.onImport(this.state.mappings, this.state.dates, this.state.choices,
      this.isLibrary() ? this.state.library : undefined, this.state.files); } catch (error) {
      console.error('[DataImportDialog] ' + error.message);
      if (!this.disposed) { this.setState({ error: error.message }); }
    } finally { if (!this.disposed) { this.setState({ busy: false }); } }
  }
  private async selectFiles(selected: File[]): Promise<void> {
    this.setState({ busy: true, error: '' });
    try {
      const files = this.state.files.slice();
      for (const file of selected) {
        if (/\.zip$/i.test(file.name)) {
          files.push(...await readLibraryZip(await this.props.readFile(file, maxDocumentTotalBytes + 8000000)));
        } else {
          files.push({ path: file.name, size: file.size, read: () => this.props.readFile(file, 20000000) });
        }
      }
      if (files.length > 50 || files.reduce((total, file) => total + file.size, 0) > maxDocumentTotalBytes ||
        files.some((file, index) => files.slice(0, index).some(other => other.path.toLowerCase() === file.path.toLowerCase()))) {
        throw new Error(strings.LibraryFilesLimit);
      }
      if (!this.disposed) { this.setState({ files }); }
    } catch (error) {
      console.error('[DataImportDialog] Supplied library files failed.', error);
      if (!this.disposed) { this.setState({ error: error.message }); }
    } finally { if (!this.disposed) { this.setState({ busy: false }); } }
  }
  private renderLibraryFiles(): JSX.Element {
    let plans: LibraryImportFilePlan[] = []; let error = '';
    let modes: LibraryImportFilePlan['mode'][] = [];
    const usesDefault = !this.state.library.modeColumn || this.props.source.rows.some(row =>
      !Object.prototype.hasOwnProperty.call(row, this.state.library.modeColumn) || row[this.state.library.modeColumn] === '');
    try {
      modes = this.props.source.rows.map(row => libraryImportMode(row, this.state.library));
      plans = planLibraryImport(this.props.source, this.state.library, this.state.files);
    } catch (failure) { error = failure.message; }
    const upload = modes.indexOf('Upload') >= 0; const generate = modes.indexOf('Generate') >= 0;
    const metadata = modes.indexOf('Metadata') >= 0;
    const unused = this.state.files.filter(file => !plans.some(plan => plan.source === file));
    const settings: { key: 'pathColumn' | 'modeColumn' | 'sourceColumn'; label: string }[] = [
      { key: 'pathColumn', label: strings.LibraryDestinationPath }, { key: 'modeColumn', label: strings.LibraryFileModeColumn },
      { key: 'sourceColumn', label: strings.LibrarySourceFile }
    ];
    return <details open={true}><summary>{strings.LibraryFileMapping}</summary>
      <p className="sim-note">{strings.LibraryFileMappingHelp}</p>
      {this.state.perRowFileMode && <p className="sim-note">{strings.LibraryMixedModesHelp}</p>}
      {!this.state.perRowFileMode && defaultLibraryImportOptions(this.props.source).modeColumn &&
        <p className="sim-note">{strings.LibraryDetectedModeColumn}</p>}
      {upload && <p className="sim-note">{strings.LibraryUploadModeHelp}</p>}
      {generate && <p className="sim-note">{strings.LibraryGenerateModeHelp}</p>}
      {metadata && <p className="sim-warning">{strings.LibraryMetadataModeHelp}</p>}
      <label className="sim-input">{this.state.perRowFileMode ? strings.LibraryDefaultFileMode : strings.LibraryFileAction}
        <select value={this.state.library.defaultMode} disabled={!usesDefault}
          title={!usesDefault ? strings.LibraryMixedModesHelp : undefined} onChange={event => this.setState({
          library: { ...this.state.library, defaultMode: event.currentTarget.value as LibraryImportOptions['defaultMode'] }, error: ''
        })}>
          <option value="Upload" aria-selected={this.state.library.defaultMode === 'Upload'}>{strings.LibraryUseSuppliedFile}</option>
          <option value="Generate" aria-selected={this.state.library.defaultMode === 'Generate'}>{strings.LibraryGenerateFile}</option>
          <option value="Metadata" aria-selected={this.state.library.defaultMode === 'Metadata'}>{strings.LibraryMetadataOnly}</option>
        </select>
      </label>
      <label className="sim-check"><input type="checkbox" checked={this.state.perRowFileMode}
        aria-checked={this.state.perRowFileMode} onChange={event => this.setState({
          perRowFileMode: event.currentTarget.checked,
          library: { ...this.state.library, modeColumn: event.currentTarget.checked ? defaultLibraryImportOptions(this.props.source).modeColumn : '' },
          error: ''
        })} />{strings.LibraryPerRowActions}</label>
      {settings.map(setting => <label key={setting.key} className="sim-input">{setting.label}
        <select value={this.state.library[setting.key]}
          disabled={setting.key === 'modeColumn' && !this.state.perRowFileMode || setting.key === 'sourceColumn' && !upload}
          title={setting.key === 'modeColumn' && !this.state.perRowFileMode ? strings.LibraryPerRowActionsDisabled :
            setting.key === 'sourceColumn' && !upload ? strings.LibraryUploadControlsDisabled : undefined} onChange={event => {
          const library = { ...this.state.library }; library[setting.key] = event.currentTarget.value;
          this.setState({ library, error: '' });
        }}>
          <option value="" aria-selected={!this.state.library[setting.key]}>{strings.DataUnset}</option>
          {this.props.source.columns.map(column => <option key={column} value={column}
            aria-selected={this.state.library[setting.key] === column}>{column}</option>)}
        </select></label>)}
      <label className="sim-check"><input type="checkbox" checked={this.state.library.includeValues}
        disabled={!generate} title={!generate ? strings.LibraryGenerateControlsDisabled : undefined}
        aria-checked={this.state.library.includeValues} onChange={event => this.setState({
          library: { ...this.state.library, includeValues: event.currentTarget.checked }
        })} />{strings.LibraryIncludeValues}</label>
      {generate && <p className="sim-warning">{strings.LibraryGenerationHelp}</p>}
      {this.props.readFile && <label className="sim-input">{strings.LibrarySelectFiles}
        <input type="file" multiple={true} disabled={!upload}
          title={!upload ? strings.LibraryUploadControlsDisabled : undefined} onChange={event => {
          const selected: File[] = [];
          for (let index = 0; index < event.currentTarget.files.length; index++) { selected.push(event.currentTarget.files[index]); }
          event.currentTarget.value = ''; this.selectFiles(selected);
        }} />
      </label>}
      <p>{strings.LibrarySuppliedFiles}: {this.state.files.length}</p>
      {this.props.renderButton(strings.LibraryClearFiles, 'Cancel', () => this.setState({ files: [], error: '' }),
        this.state.busy || !upload || !this.state.files.length)}
      {!!this.state.files.length && <details><summary>{strings.LibrarySuppliedFiles}</summary>
        <ul>{this.state.files.map(file => <li key={file.path}>{file.path} ({file.size} bytes)</li>)}</ul>
      </details>}
      {!error && !!unused.length && <details><summary>{strings.LibraryUnusedFiles} ({unused.length})</summary>
        <ul>{unused.map(file => <li key={file.path}>{file.path}</li>)}</ul>
      </details>}
      {error && <p className="sim-error" role="alert">{error}</p>}
      {!!plans.length && <div className="sim-import-scroll"><table><thead><tr>
        <th>{strings.LibraryOriginalPath}</th><th>{strings.LibraryDestinationPath}</th><th>{strings.LibraryFileAction}</th>
      </tr></thead><tbody>{plans.map((plan, index) => <tr key={index}>
        <td>{plan.originalPath}</td><td>{plan.path}</td><td>{plan.mode}{plan.source ? ': ' + plan.source.path : ''}</td>
      </tr>)}</tbody></table></div>}
    </details>;
  }
  public render(): JSX.Element {
    const resource = this.props.solution.resources.filter(value => value.id === this.props.dataset.resourceId)[0];
    const fields = dataFields(resource).filter(field => field.type !== 'User');
    const used: string[] = [];
    this.state.mappings.forEach(mapping => {
      if (mapping.mode === 'column') { used.push(mapping.column); }
      if (mapping.mode === 'expression') {
        try { used.push(...compileExpression(this.props.source.columns, mapping.expression).references); } catch (error) { /* Editor shows syntax errors. */ }
      }
    });
    if (this.isLibrary()) { used.push(this.state.library.pathColumn, this.state.library.modeColumn, this.state.library.sourceColumn); }
    const unused = this.props.source.columns.filter(column => used.indexOf(column) < 0);
    const preview = this.preview();
    return <ManagerDialog title={strings.DataImportMapping} help={strings.DataImportMappingHelp} className="sim-data-import-dialog" onClose={this.props.onCancel}>
      <div className="sim-dialog-body">
      <fieldset disabled={this.state.busy} className="sim-dialog-fieldset">
      <p><strong>{this.props.solution.name} / {this.props.dataset.name}</strong> - {this.props.fileName} ({this.props.source.rows.length} {strings.DataRows})</p>
      <p className={this.props.replace ? 'sim-warning' : 'sim-note'}>{this.props.replace ? strings.DataImportReplaceHelp : strings.DataImportMergeHelp}</p>
      {!!(this.state.error || preview.error) && <p className="sim-error" role="alert">{this.state.error || preview.error}</p>}
      {this.isLibrary() && this.renderLibraryFiles()}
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
                  { mode: value === 'static' ? 'static' : value === 'expression' ? 'expression' : 'ignore', column: '' });
              }}>
                <option value="ignore" aria-selected={mapping.mode === 'ignore'}>{strings.DataImportIgnore}</option>
                <option value="static" aria-selected={mapping.mode === 'static'}>{strings.DataImportStatic}</option>
                <option value="expression" aria-selected={mapping.mode === 'expression'}>{strings.DataImportExpression}</option>
                {this.props.source.columns.map(column => <option key={column} value={'column:' + column}
                  aria-selected={mapping.mode === 'column' && mapping.column === column}>{column}</option>)}
              </select></label>
              {mapping.mode === 'static' && <label className="sim-input">{field.title + ' - ' + strings.DataImportStatic}
                <input type="text" value={mapping.value} onChange={event => this.update(field.id, { value: event.currentTarget.value })} /></label>}
              {mapping.mode === 'expression' && <ImportExpressionEditor label={field.title} source={this.props.source}
                expression={mapping.expression} onChange={expression => this.update(field.id, { expression })} renderButton={this.props.renderButton} />}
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
      </fieldset></div>
      <footer className="sim-toolbar">
        {this.props.renderButton(strings.DataImportCommit, 'Upload', () => this.commit(), !!preview.error || this.state.busy)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

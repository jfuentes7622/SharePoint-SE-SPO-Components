import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, DataSetDefinition, DataValue, FieldDefinition, dataFields, deploymentEnvironments, clone, newId } from '../engine';

export interface IDataDesignerProps {
  solution: SolutionDefinition; dataset: DataSetDefinition; disabled: boolean; exportAllowed: boolean;
  onChange: (dataset: DataSetDefinition) => void;
  onImport: (file: File, replace: boolean) => void; onExport: () => void;
  onImportExisting?: (replace: boolean) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IDataDesignerState { rowId: string; replace: boolean; }

export class DataDesigner extends React.Component<IDataDesignerProps, IDataDesignerState> {
  private upload: HTMLInputElement;
  public constructor(props: IDataDesignerProps) {
    super(props); this.state = { rowId: props.dataset.rows[0] && props.dataset.rows[0].id || '', replace: false };
  }
  public componentWillReceiveProps(props: IDataDesignerProps): void {
    if (props.dataset.id !== this.props.dataset.id || !props.dataset.rows.some(row => row.id === this.state.rowId)) {
      this.setState({ rowId: props.dataset.rows[0] && props.dataset.rows[0].id || '', replace: false });
    }
  }
  private update(action: (dataset: DataSetDefinition) => void): void {
    if (this.props.disabled) { return; }
    const dataset = clone(this.props.dataset); action(dataset); this.props.onChange(dataset);
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    return this.props.renderButton(label, icon, action, disabled || this.props.disabled);
  }
  private select(label: string, value: string, options: { key: string; text: string }[], change: (value: string) => void, disabled: boolean = false): JSX.Element {
    return <label className="sim-input">{label}<select value={value} disabled={disabled || this.props.disabled} onChange={event => change(event.currentTarget.value)}>
      {options.map(option => <option key={option.key} value={option.key} aria-selected={value === option.key}>{option.text}</option>)}
    </select></label>;
  }
  private value(field: FieldDefinition, value?: DataValue): void {
    this.update(dataset => {
      const row = dataset.rows.filter(candidate => candidate.id === this.state.rowId)[0];
      if (value === undefined) { delete row.values[field.id]; } else { row.values[field.id] = value; }
    });
  }
  private renderValue(field: FieldDefinition, value: DataValue): JSX.Element {
    const empty = value === undefined || typeof value === 'object' && !value;
    if (field.type === 'Boolean') {
      return this.select(field.title, empty ? '' : String(value), [{ key: '', text: strings.DataUnset }, { key: 'true', text: strings.ViewYes }, { key: 'false', text: strings.ViewNo }],
        selected => this.value(field, selected === '' ? undefined : selected === 'true'));
    }
    if (field.type === 'Choice') {
      return this.select(field.title, empty ? '' : String(value), [{ key: '', text: strings.DataUnset }].concat(field.choices.map(choice => ({ key: choice, text: choice }))),
        selected => this.value(field, selected === '' ? undefined : selected));
    }
    if (field.type === 'MultiChoice') {
      return <fieldset><legend>{field.title}</legend>{field.choices.map(choice => <label key={choice} className="sim-check">
        <input type="checkbox" disabled={this.props.disabled} checked={!empty && (value as string[]).indexOf(choice) >= 0} aria-checked={!empty && (value as string[]).indexOf(choice) >= 0}
          onChange={event => this.value(field, event.currentTarget.checked ? (empty ? [] : value as string[]).concat(choice) :
            (value as string[]).filter(candidate => candidate !== choice))} />{choice}</label>)}</fieldset>;
    }
    if (field.type === 'URL') {
      const link = !empty && typeof value === 'object' ? value as { url: string; description: string } : { url: '', description: '' };
      return <div><label className="sim-input">{field.title}<input type="text" disabled={this.props.disabled} value={link.url}
        onChange={event => this.value(field, event.currentTarget.value ? { ...link, url: event.currentTarget.value } : undefined)} /></label>
        <label className="sim-input">{field.title + ' - ' + strings.Description}<input type="text" disabled={this.props.disabled} value={link.description}
          onChange={event => this.value(field, { ...link, description: event.currentTarget.value })} /></label></div>;
    }
    const resource = this.props.solution.resources.filter(candidate => candidate.id === this.props.dataset.resourceId)[0];
    if (field.type === 'Lookup') {
      const target = (this.props.solution.dataSets || []).filter(candidate => candidate.id === this.props.dataset.lookupDataSets[field.id])[0];
      return this.select(field.title, empty ? '' : JSON.stringify(value), [{ key: '', text: strings.DataUnset }].concat(target ? target.rows.map(row => ({
        key: JSON.stringify(row.values[target.keyFieldId]), text: String(row.values[target.keyFieldId])
      })) : []), selected => this.value(field, selected === '' ? undefined : JSON.parse(selected)), !target);
    }
    const label = field.title + (field.type === 'DateTime' ? ' - ' + strings.DataDateFormat : '');
    if (field.type === 'Note') {
      return <label className="sim-input">{label}<textarea disabled={this.props.disabled} value={empty ? '' : String(value)}
        onChange={event => this.value(field, event.currentTarget.value)} /></label>;
    }
    if (field.type === 'Number' || field.type === 'Currency') {
      return <label className="sim-input">{label}<input aria-label={label} disabled={this.props.disabled} type="number" step="any" value={empty ? '' : String(value)}
        aria-valuemin={-Number.MAX_VALUE} aria-valuemax={Number.MAX_VALUE} aria-valuenow={empty ? undefined : Number(value)}
        onChange={event => {
          const text = event.currentTarget.value; const number = Number(text);
          this.value(field, text === '' ? undefined : isFinite(number) ? number : text);
        }} /><small>{field.internalName}</small></label>;
    }
    return <label className="sim-input">{label}<input aria-label={label} disabled={this.props.disabled} type="text" value={empty ? '' : String(value)}
      onChange={event => this.value(field, event.currentTarget.value)} /><small>{resource && field.internalName}</small></label>;
  }
  public render(): JSX.Element {
    const dataset = this.props.dataset;
    const resource = this.props.solution.resources.filter(value => value.id === dataset.resourceId)[0];
    const keys = resource ? resource.fields.filter(field => ['Text', 'Choice', 'Number'].indexOf(field.type) >= 0 && field.enforceUniqueValues) : [];
    const row = dataset.rows.filter(value => value.id === this.state.rowId)[0];
    return <div className="sim-data-designer">
      <label className="sim-input">{strings.DataSetName}<input disabled={this.props.disabled} type="text" value={dataset.name}
        onChange={event => this.update(value => value.name = event.currentTarget.value)} /></label>
      {this.select(strings.DataTarget, dataset.resourceId, this.props.solution.resources.map(value => ({ key: value.id, text: value.name })),
        selected => this.update(value => {
          value.resourceId = selected; value.keyFieldId = ''; value.lookupDataSets = {};
          if (this.props.solution.resources.some(candidate => candidate.id === selected && candidate.kind === 'library')) {
            value.purpose = 'sample'; value.environments = ['Dev', 'Test'];
          }
        }), dataset.rows.length > 0)}
      <p className="sim-note">{strings.DataTargetHelp}</p>
      {this.select(strings.DataPurpose, dataset.purpose, [{ key: 'reference', text: strings.DataReference }, { key: 'sample', text: strings.DataSample }],
        selected => this.update(value => { value.purpose = selected as 'reference' | 'sample'; if (selected === 'sample') { value.environments = ['Dev', 'Test']; } }))}
      <fieldset><legend>{strings.DataAudience}</legend>
        <label className="sim-check"><input type="checkbox" disabled={this.props.disabled} checked={dataset.environments.length === 3} aria-checked={dataset.environments.length === 3}
          onChange={event => this.update(value => value.environments = event.currentTarget.checked ? deploymentEnvironments.slice() : [])} />{strings.DataAllEnvironments}</label>
        {deploymentEnvironments.map(environment => <label key={environment} className="sim-check"><input type="checkbox" disabled={this.props.disabled}
          checked={dataset.environments.indexOf(environment) >= 0} aria-checked={dataset.environments.indexOf(environment) >= 0} onChange={event => this.update(value =>
            value.environments = event.currentTarget.checked ? value.environments.concat(environment) : value.environments.filter(candidate => candidate !== environment))} />{strings['Environment' + environment]}</label>)}
      </fieldset>
      {dataset.purpose === 'sample' && dataset.environments.indexOf('Production') >= 0 && <p className="sim-warning">{strings.DataProductionWarning}</p>}
      {this.select(strings.DataKey, dataset.keyFieldId, [{ key: '', text: strings.DataChooseKey }].concat(keys.map(field => ({ key: field.id, text: field.title }))),
        selected => this.update(value => value.keyFieldId = selected))}
      <p className="sim-note">{strings.DataKeyHelp}</p>
      {resource && resource.fields.filter(field => field.type === 'Lookup').map(field => <div key={field.id}>
        {this.select(field.title + ' - ' + strings.DataLookupDataset, dataset.lookupDataSets[field.id] || '',
          [{ key: '', text: strings.DataUnset }].concat((this.props.solution.dataSets || []).filter(value => value.id !== dataset.id && value.resourceId === field.lookupResourceId)
            .map(value => ({ key: value.id, text: value.name }))), selected => this.update(value => {
              if (selected) { value.lookupDataSets[field.id] = selected; } else { delete value.lookupDataSets[field.id]; }
            }))}
      </div>)}
      <h3>{strings.DataRows} ({dataset.rows.length})</h3><p className="sim-note">{strings.DataRowHelp}</p>
      <div className="sim-toolbar">
        {this.button(strings.DataAddRow, 'Add', () => {
          const id = newId(); this.update(value => value.rows.push({ id, values: {} })); this.setState({ rowId: id });
        }, !resource || resource.kind === 'library' || dataset.rows.length >= 1000)}
        {this.button(strings.DataRemoveRow, 'Delete', () => this.update(value => value.rows = value.rows.filter(candidate => candidate.id !== this.state.rowId)), !row)}
        {this.button(strings.DataImportRows, 'Upload', () => this.upload.click(), !dataset.keyFieldId)}
        {this.props.onImportExisting && this.button(resource && resource.kind === 'library' ? strings.LibraryImportExisting : strings.DataImportExisting, 'OpenFolderHorizontal',
          () => this.props.onImportExisting(this.state.replace), !dataset.keyFieldId)}
        {this.button(strings.DataExportRows, 'Download', () => this.props.onExport(), !dataset.rows.length || !this.props.exportAllowed)}
      </div>
      <label className="sim-check"><input type="checkbox" checked={this.state.replace} aria-checked={this.state.replace} disabled={this.props.disabled}
        onChange={event => this.setState({ replace: event.currentTarget.checked })} />{strings.DataReplaceRows}</label>
      <input type="file" hidden={true} aria-label={strings.DataImportRows} accept=".csv,.json" disabled={this.props.disabled} ref={element => this.upload = element}
        onChange={event => { const file = event.currentTarget.files && event.currentTarget.files[0]; event.currentTarget.value = ''; if (file) { this.props.onImport(file, this.state.replace); } }} />
      {this.select(strings.DataSelectedRow, this.state.rowId, [{ key: '', text: strings.DataSelectRow }].concat(dataset.rows.map((value, index) => ({
        key: value.id, text: String(index + 1) + '. ' + String(value.values[dataset.keyFieldId] === undefined ? strings.DataNewRow : value.values[dataset.keyFieldId])
      }))), selected => this.setState({ rowId: selected }))}
      {row && resource && <div className="sim-data-row">{dataFields(resource).filter(field => field.type !== 'User').map(field =>
        <div key={field.id}>{this.renderValue(field, row.values[field.id])}</div>)}</div>}
      {row && row.file && <p><strong>{strings.LibraryDestinationPath}: </strong>{row.file.path} - {row.file.mode === 'metadata' ?
        strings.LibraryMetadataOnly : strings.LibraryCreateMissing}</p>}
    </div>;
  }
}

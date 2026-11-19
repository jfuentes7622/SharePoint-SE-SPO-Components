import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { ManagedColumnPolicy, ManagedColumn, FieldDefinition, blankField, clone, newId, fieldTypes } from '../engine';
import { emptyManagedColumnPolicy, applicableManagedColumns } from '../managedColumns';

export interface ManagedColumnsPanelProps {
  store: SharePointStore; disabled: boolean; readOnly?: boolean; kind?: string; refreshKey?: boolean;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface ManagedColumnsPanelState {
  policy: ManagedColumnPolicy; etag: string; busy: boolean; loaded: boolean; error: string; status: string;
  reference: string; available: { field: FieldDefinition; fieldId: string }[]; selected: string[]; acknowledged: boolean;
}
export class ManagedColumnsPanel extends React.Component<ManagedColumnsPanelProps, ManagedColumnsPanelState> {
  private mounted: boolean = false;
  private request: number = 0;
  private savedIds: string[] = [];
  public constructor(props: ManagedColumnsPanelProps) {
    super(props);
    this.state = { policy: emptyManagedColumnPolicy(), etag: '', busy: false, loaded: false, error: '', status: '',
      reference: props.store.storageWebUrl, available: [], selected: [], acknowledged: false };
  }
  public componentDidMount(): void { this.mounted = true; this.run(() => this.reload()); }
  public componentWillUnmount(): void { this.mounted = false; this.request++; }
  public componentWillReceiveProps(next: ManagedColumnsPanelProps): void {
    if (this.props.store.storageWebUrl !== next.store.storageWebUrl || this.props.refreshKey !== next.refreshKey) {
      this.request++;
      this.setState({ loaded: false, available: [], selected: [], acknowledged: false });
      this.run(() => this.reload(next.store));
    }
  }
  private run(action: () => Promise<void>): void {
    const request = ++this.request;
    this.setState({ busy: true, error: '', status: '' });
    action().then(() => {
      if (this.mounted && request === this.request) { this.setState({ busy: false }); }
    }, error => {
      console.error('[SolutionManagedColumns] Operation failed.', error);
      if (this.mounted && request === this.request) { this.setState({ busy: false, error: error.message || String(error) }); }
    });
  }
  private async reload(store: SharePointStore = this.props.store): Promise<void> {
    const request = this.request;
    const record = await store.managedColumnPolicy();
    if (this.mounted && request === this.request) {
      this.savedIds = record.value.columns.map(column => column.field.id);
      this.setState({ policy: record.value, etag: record.etag, loaded: true, acknowledged: false });
    }
  }
  private change(index: number, action: (column: ManagedColumn) => void): void {
    const policy = clone(this.state.policy); action(policy.columns[index]);
    this.setState({ policy, acknowledged: false, status: '' });
  }
  public render(): JSX.Element {
    const state = this.state; const disabled = this.props.disabled || state.busy || !state.loaded;
    const button = (label: string, icon: string, action: () => void, extra: boolean = false): JSX.Element =>
      this.props.renderButton(label, icon, action, disabled || extra);
    const columns = this.props.readOnly ? applicableManagedColumns(state.policy, this.props.kind || 'both') : state.policy.columns;
    return <section className="sim-data" aria-label={strings.ManagedColumnsTitle}>
      <h3>{strings.ManagedColumnsTitle}</h3>
      <p>{strings.ManagedColumnsHelp}</p>
      {state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {state.status && <p role="status">{state.status}</p>}
      <p>{strings.ManagedPolicyRevision}: {state.policy.revision}</p>
      {this.props.renderButton(strings.ManagedReload, 'Refresh', () => this.run(() => this.reload()), this.props.disabled || state.busy)}
      {this.props.readOnly ? <div>
        <p>{strings.ManagedReadOnlyHelp}</p>
        {!columns.length && state.loaded && <p>{strings.ManagedNone}</p>}
        <ul>{columns.map(column => <li key={column.field.id}><strong>{column.field.title}</strong>
          {' (' + column.field.internalName + ', ' + column.field.type + ') - ' +
            (column.source === 'site' ? strings.ManagedSiteColumn : strings.ManagedLocalColumn)}
          {!!column.field.choices.length && ': ' + column.field.choices.join(', ')}
          {column.site && <code>{' ' + column.site.fieldId}</code>}
        </li>)}</ul>
      </div> : <div>
        <p className="sim-warning">{strings.ManagedPolicyWarning}</p>
        {state.policy.columns.map((column, index) => {
          const field = column.field; const immutable = this.savedIds.indexOf(field.id) >= 0;
          const site = column.source === 'site';
          return <fieldset key={field.id} disabled={disabled}>
            <legend>{field.title || strings.ManagedNewColumn}</legend>
            <label>{strings.ManagedInternalName}<input value={field.internalName} disabled={immutable || site}
              onChange={event => this.change(index, value => value.field.internalName = event.currentTarget.value)} /></label>
            <label>{strings.ManagedDisplayName}<input value={field.title} disabled={site}
              onChange={event => this.change(index, value => value.field.title = event.currentTarget.value)} /></label>
            <label>{strings.ManagedColumnType}<select value={field.type} disabled={immutable || site}
              onChange={event => this.change(index, value => {
                value.field.type = event.currentTarget.value as FieldDefinition['type'];
                value.field.choices = []; value.field.defaultValue = ''; value.field.indexed = false;
              })}>{fieldTypes.filter(type => type !== 'Lookup').map(type => <option key={type} value={type} aria-selected={field.type === type}>{type}</option>)}</select></label>
            <label>{strings.ManagedAppliesTo}<select value={column.appliesTo}
              onChange={event => this.change(index, value => value.appliesTo = event.currentTarget.value as ManagedColumn['appliesTo'])}>
              <option value="both" aria-selected={column.appliesTo === 'both'}>{strings.ManagedBoth}</option>
              <option value="list" aria-selected={column.appliesTo === 'list'}>{strings.List}</option>
              <option value="library" aria-selected={column.appliesTo === 'library'}>{strings.DocumentLibrary}</option>
            </select></label>
            <label>{strings.Description}<textarea value={field.description || ''} disabled={site}
              onChange={event => this.change(index, value => value.field.description = event.currentTarget.value)} /></label>
            {(field.type === 'Choice' || field.type === 'MultiChoice') && <label>{strings.ManagedChoices}<textarea
              value={field.choices.join('\n')} disabled={site}
              onChange={event => this.change(index, value => value.field.choices = event.currentTarget.value.split(/\r?\n/))} /></label>}
            <label>{strings.ManagedDefaultValue}<input value={field.defaultValue} disabled={site || field.type === 'User'}
              onChange={event => this.change(index, value => value.field.defaultValue = event.currentTarget.value)} /></label>
            <label><input type="checkbox" checked={field.required} aria-checked={field.required} disabled={site}
              onChange={event => this.change(index, value => value.field.required = event.currentTarget.checked)} />{strings.ManagedRequired}</label>
            <label><input type="checkbox" checked={field.indexed} aria-checked={field.indexed} disabled={site || ['Note', 'MultiChoice', 'URL'].indexOf(field.type) >= 0}
              onChange={event => this.change(index, value => value.field.indexed = event.currentTarget.checked)} />{strings.ManagedIndexed}</label>
            <label><input type="checkbox" checked={column.retired === true} aria-checked={column.retired === true}
              onChange={event => this.change(index, value => value.retired = event.currentTarget.checked)} />{strings.ManagedRetired}</label>
            <p>{site ? strings.ManagedSiteColumn + ': ' + column.site.webUrl + ' / ' + column.site.fieldId : strings.ManagedLocalColumn}</p>
            {!immutable && button(strings.ManagedDiscardNew, 'Delete', () => {
              const policy = clone(state.policy); policy.columns.splice(index, 1); this.setState({ policy, acknowledged: false });
            })}
          </fieldset>;
        })}
        <div className="sim-toolbar">{button(strings.ManagedAddColumn, 'Add', () => {
          const policy = clone(state.policy); const field = blankField();
          field.id = 'policy_' + newId(); field.internalName = ''; field.title = '';
          policy.columns.push({ field, appliesTo: 'both', source: 'local' }); this.setState({ policy, acknowledged: false });
        }, state.policy.columns.length >= 30)}</div>
        <label>{strings.ManagedReferenceWeb}<input value={state.reference} disabled={disabled}
          onChange={event => this.setState({ reference: event.currentTarget.value, available: [], selected: [] })} /></label>
        {button(strings.ManagedBrowseSiteColumns, 'Search', () => this.run(async () => {
          const request = this.request; const available = await this.props.store.managedSiteColumns(state.reference);
          if (this.mounted && request === this.request) { this.setState({ available, selected: [] }); }
        }))}
        {!!state.available.length && <fieldset disabled={disabled}><legend>{strings.ManagedSiteColumns}</legend>
          {state.available.map(value => <label key={value.fieldId}><input type="checkbox" checked={state.selected.indexOf(value.fieldId) >= 0}
            aria-checked={state.selected.indexOf(value.fieldId) >= 0}
            onChange={event => this.setState({ selected: event.currentTarget.checked ?
              state.selected.concat([value.fieldId]) : state.selected.filter(id => id !== value.fieldId) })} />
            {value.field.title + ' (' + value.field.internalName + ', ' + value.field.type + ') - ' + value.fieldId}</label>)}
          {button(strings.ManagedUseSiteColumns, 'Add', () => {
            const policy = clone(state.policy);
            state.available.filter(value => state.selected.indexOf(value.fieldId) >= 0).forEach(value => {
              const previous = policy.columns.filter(column => column.site && column.site.fieldId === value.fieldId &&
                column.site.webUrl === state.reference.replace(/\/$/, ''))[0];
              if (previous) { previous.field = { ...clone(value.field), id: previous.field.id }; } else {
                policy.columns.push({ field: clone(value.field), appliesTo: 'both', source: 'site',
                  site: { webUrl: state.reference.replace(/\/$/, ''), fieldId: value.fieldId } });
              }
            });
            this.setState({ policy, acknowledged: false, selected: [] });
          }, !state.selected.length)}
        </fieldset>}
        <label><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ManagedAcknowledge}</label>
        <div className="sim-toolbar">{button(strings.ManagedSavePolicy, 'Save', () => this.run(async () => {
          const request = this.request;
          await this.props.store.saveManagedColumnPolicy(state.policy, state.etag);
          if (this.mounted && request === this.request) {
            await this.reload(); this.setState({ status: strings.ManagedSaved });
          }
        }), !state.acknowledged)}</div>
      </div>}
    </section>;
  }
}

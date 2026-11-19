import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDefinition, PlanIssue, ColumnReplacement, newId, clone, solutionNameMatches, suggestedFieldName } from '../engine';
import { ColumnCopyReview, columnValueKey } from '../columnResolution';
import { ManagerDialog } from './ManagerDialog';
import { DeferredResolution } from '../deferredApply';

export type ResolutionAction = 'review' | 'keep' | 'registration' | 'missing' | 'adopt' | 'replace' | 'recreate';
export interface ICompareResolutionDialogProps {
  solution: SolutionDefinition; issue: PlanIssue; action: ResolutionAction; review?: ColumnCopyReview; error: string;
  onReview: (replacement: ColumnReplacement, name: string) => void;
  onCommit: (confirmation: string, review?: ColumnCopyReview) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  deferred?: boolean; staged?: DeferredResolution;
}
export interface ICompareResolutionDialogState {
  replacement: ColumnReplacement; name: string; confirmation: string; acknowledged: boolean; filter: string; page: number;
}

export class CompareResolutionDialog extends React.Component<ICompareResolutionDialogProps, ICompareResolutionDialogState> {
  public constructor(props: ICompareResolutionDialogProps) {
    super(props);
    const resource = props.solution.resources.filter(value => value.id === props.issue.resourceId)[0];
    const field = resource && resource.fields.filter(value => value.id === props.issue.objectId)[0];
    const pending = (props.solution.columnReplacements || []).filter(value => value.resourceId === props.issue.resourceId &&
      value.targetFieldId === props.issue.objectId)[0];
    this.state = { replacement: pending ? clone(pending) : props.staged && props.staged.copy ? clone(props.staged.copy.replacement) : { resourceId: props.issue.resourceId, sourceFieldId: props.issue.objectId,
      targetFieldId: newId(), mappings: [], dateOrder: 'auto', timezone: 'local' },
      name: pending ? field.internalName : props.staged && props.staged.copy ? props.staged.copy.field.internalName : suggestedFieldName((field ? field.internalName : 'column') + ' Replacement',
        resource ? resource.fields.map(value => value.internalName) : []),
      confirmation: '', acknowledged: false, filter: '', page: 0 };
  }
  private update(changes: { dateOrder?: ColumnReplacement['dateOrder']; timezone?: ColumnReplacement['timezone']; overwrite?: boolean }): void {
    this.setState({ replacement: { ...this.state.replacement, ...changes }, acknowledged: false });
  }
  private mapping(source: string, mode: string, value: string = ''): void {
    const mappings = this.state.replacement.mappings.filter(mapping => mapping.source !== source);
    if (mode !== 'auto') { mappings.push({ source, value, ...(mode === 'clear' ? { clear: true } : {}) }); }
    this.setState({ replacement: { ...this.state.replacement, mappings }, acknowledged: false });
  }
  private mappingEditor(source: string): JSX.Element {
    const mapping = this.state.replacement.mappings.filter(value => value.source === source)[0];
    const mode = mapping ? mapping.clear ? 'clear' : 'value' : 'auto';
    const field = this.props.review.field;
    return <div><label className="sim-input">{strings.ResolutionValueAction}<select value={mode}
      onChange={event => this.mapping(source, event.currentTarget.value)}>
      <option value="auto" aria-selected={mode === 'auto'}>{strings.ResolutionAutomatic}</option>
      <option value="value" aria-selected={mode === 'value'}>{strings.ResolutionMapValue}</option>
      {!field.required && !field.enforceUniqueValues && field.type !== 'Boolean' &&
        <option value="clear" aria-selected={mode === 'clear'}>{strings.ResolutionLeaveEmpty}</option>}
    </select></label>
      {mode === 'value' && <label className="sim-input">{strings.ResolutionMappedValue}
        {field.type === 'Choice' ? <select value={mapping.value} onChange={event => this.mapping(source, 'value', event.currentTarget.value)}>
          <option value="" aria-selected={!mapping.value}>{strings.ResolutionSelectChoice}</option>
          {field.choices.map(choice => <option key={choice} value={choice} aria-selected={mapping.value === choice}>{choice}</option>)}
        </select> : <input value={mapping.value} onChange={event => this.mapping(source, 'value', event.currentTarget.value)} />}
      </label>}
    </div>;
  }
  private renderCopyReview(): JSX.Element {
    const review = this.props.review;
    if (!review) { return undefined; }
    const matches = JSON.stringify(review.replacement) === JSON.stringify(this.state.replacement) && review.field.internalName === this.state.name;
    const sources: string[] = [];
    review.rows.forEach(row => { const key = columnValueKey(row.source); if (sources.indexOf(key) < 0) { sources.push(key); } });
    const filtered = sources.filter(value => value.toLowerCase().indexOf(this.state.filter.toLowerCase()) >= 0);
    const page = Math.min(this.state.page, Math.max(0, Math.ceil(filtered.length / 20) - 1));
    const start = page * 20;
    return <section><h3>{strings.ResolutionCopyReview}</h3>
      <p>{strings.ResolutionItemCount}: {review.rows.length}; {strings.ResolutionConversionErrors}: {review.rows.filter(row => !!row.error).length}</p>
      {!matches && <p className="sim-warning" role="status">{strings.ResolutionReviewAgain}</p>}
      {!!review.blockers.length && <ul className="sim-error" role="alert">{review.blockers.map((value, index) => <li key={index}>{value}</li>)}</ul>}
      <label className="sim-input">{strings.ResolutionValueFilter}<input value={this.state.filter}
        onChange={event => this.setState({ filter: event.currentTarget.value, page: 0 })} /></label>
      <p>{strings.ResolutionDistinctValues}: {filtered.length}; {strings.ResolutionShowing}: {filtered.length ? start + 1 : 0} - {Math.min(start + 20, filtered.length)}</p>
      <table><thead><tr><th>{strings.ResolutionSourceValue}</th><th>{strings.ResolutionPreview}</th><th>{strings.Resolution}</th></tr></thead><tbody>
        {filtered.slice(start, start + 20).map(value => {
          const rows = review.rows.filter(row => columnValueKey(row.source) === value);
          const errors = rows.filter(row => !!row.error);
          return <tr key={value}><td><pre>{value}</pre><p>{strings.ResolutionItemCount}: {rows.length}</p>
            <p>{strings.ResolutionItemIds}: {rows.slice(0, 8).map(row => row.itemId).join(', ')}{rows.length > 8 ? ', ...' : ''}</p></td>
            <td><pre>{columnValueKey(rows[0].value)}</pre>
              <p>{strings.ResolutionExistingReplacement}: {rows.slice(0, 5).map(row => columnValueKey(row.before)).join(', ') || strings.ResolutionNotCreated}</p>
              {!!errors.length && <p className="sim-error">{errors[0].error}</p>}</td><td>{this.mappingEditor(value)}</td></tr>;
        })}
      </tbody></table>
      <div className="sim-toolbar">
        {this.props.renderButton(strings.ResolutionPrevious, 'ChevronLeft', () => this.setState({ page: page - 1 }), page === 0)}
        {this.props.renderButton(strings.ResolutionNext, 'ChevronRight', () => this.setState({ page: page + 1 }), start + 20 >= filtered.length)}
      </div>
      <ul>{review.dependencies.map((value, index) => <li key={index}>{value}</li>)}</ul>
    </section>;
  }
  public render(): JSX.Element {
    const issue = this.props.issue; const action = this.props.action; const review = this.props.review;
    const resource = this.props.solution.resources.filter(value => value.id === issue.resourceId)[0];
    const field = resource && resource.fields.filter(value => value.id === issue.objectId)[0];
    const liveAction = action === 'replace' || action === 'registration' || action === 'missing' || action === 'adopt';
    const reviewed = review && JSON.stringify(review.replacement) === JSON.stringify(this.state.replacement) &&
      review.field.internalName === this.state.name && !review.blockers.length;
    const ready = this.state.acknowledged && (!liveAction || solutionNameMatches(this.state.confirmation, this.props.solution.name)) &&
      (action !== 'replace' || !!reviewed);
    const title = strings['ResolutionAction' + action];
    return <ManagerDialog title={title} help={strings.ResolutionHelp} className="sim-resolution-dialog" onClose={this.props.onCancel}>
      <div className="sim-resolution-body">
        <p className="sim-note">{this.props.deferred ? strings.ResolutionStageHelp : strings.ResolutionResumeHelp}</p>
        <h3>{issue.label}</h3><p>{issue.message}</p>
        {this.props.error && <p className="sim-error" role="alert">{this.props.error}</p>}
        <p>{strings.ResolutionItemCount}: {issue.itemCount === undefined ? strings.ResolutionUnknown : issue.itemCount}</p>
        <p>{strings.ResolutionDefinitionId}: <code>{issue.objectId}</code></p>
        {issue.actualField && <p>{strings.ResolutionSiteColumn}: <code>{issue.actualField.internalName}</code> ({issue.actualField.type});
          {strings.ResolutionColumnGuid}: <code>{issue.actualField.id}</code></p>}
        {field && <p>{strings.ResolutionPublishedColumn}: <code>{field.internalName}</code> ({field.type})</p>}
        {action === 'keep' && <p className="sim-note">{strings.ResolutionKeepHelp}</p>}
        {action === 'registration' && <p className="sim-warning">{strings.ResolutionRegistrationHelp}</p>}
        {action === 'missing' && <p className="sim-warning">{strings.ResolutionMissingHelp}</p>}
        {action === 'adopt' && <p className="sim-warning">{strings.ResolutionAdoptHelp}</p>}
        {action === 'replace' && <section><p className="sim-warning">{strings.ResolutionReplacementHelp}</p>
          <label className="sim-input">{strings.ResolutionReplacementName}<input value={this.state.name}
            disabled={!!(this.props.solution.columnReplacements || []).length}
            onChange={event => this.setState({ name: event.currentTarget.value, acknowledged: false })} /></label>
          {field && field.type === 'DateTime' && <div className="sim-grid">
            <label className="sim-input">{strings.DataImportDateOrder}<select value={this.state.replacement.dateOrder}
              onChange={event => this.update({ dateOrder: event.currentTarget.value as ColumnReplacement['dateOrder'] })}>
              {['auto', 'mdy', 'dmy'].map(value => <option key={value} value={value}
                aria-selected={this.state.replacement.dateOrder === value}>{strings[value === 'auto' ? 'DataImportDateAuto' : value === 'mdy' ? 'DataImportDateMDY' : 'DataImportDateDMY']}</option>)}
            </select></label>
            <label className="sim-input">{strings.DataImportTimezone}<select value={this.state.replacement.timezone}
              onChange={event => this.update({ timezone: event.currentTarget.value === 'utc' ? 'utc' : 'local' })}>
              <option value="local" aria-selected={this.state.replacement.timezone === 'local'}>{strings.DataImportLocal}</option>
              <option value="utc" aria-selected={this.state.replacement.timezone === 'utc'}>UTC</option>
            </select></label>
          </div>}
          {!!(this.props.solution.columnReplacements || []).length && <label className="sim-check"><input type="checkbox"
            checked={this.state.replacement.overwrite === true} aria-checked={this.state.replacement.overwrite === true}
            onChange={event => this.update({ overwrite: event.currentTarget.checked })} />
            {strings.ResolutionOverwriteHelp}</label>}
          {this.props.renderButton(strings.ResolutionReviewValues, 'CheckMark',
            () => this.props.onReview(clone(this.state.replacement), this.state.name))}
          {this.renderCopyReview()}
        </section>}
        {action !== 'review' && <div>
          {liveAction && <label className="sim-input">{strings.RequiredSolutionName}: <strong>{this.props.solution.name}</strong>
            <span>{strings.SolutionNameMatchingHelp}</span><input value={this.state.confirmation}
              onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>}
          <label className="sim-check"><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged}
            onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ResolutionAcknowledge}</label>
        </div>}
      </div>
      <footer className="sim-toolbar">
        {action !== 'review' && this.props.renderButton(this.props.deferred ? strings.ResolutionStage : action === 'replace' ? strings.ResolutionCopyAndSave : title, 'CheckMark',
          () => this.props.onCommit(this.state.confirmation, action === 'replace' ? review : undefined), !ready)}
        {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
      </footer>
    </ManagerDialog>;
  }
}

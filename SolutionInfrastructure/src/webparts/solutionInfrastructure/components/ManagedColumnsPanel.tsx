import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { ManagedColumnPolicy, ManagedColumn, FieldDefinition, blankField, clone, newId, fieldTypes } from '../engine';
import { WebIdentity } from '../deploymentTargets';
import { emptyManagedColumnPolicy, applicableManagedColumns, validateManagedColumnPolicy } from '../managedColumns';
import { ManagerModal } from './ManagerDialog';

export interface ManagedColumnsPanelProps {
  store: SharePointStore; disabled: boolean; readOnly?: boolean; kind?: string; refreshKey?: boolean; useSiteTheme?: boolean;
  onDirtyChange?: (dirty: boolean) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface ManagedColumnsPanelState {
  policy: ManagedColumnPolicy; etag: string; busy: boolean; loaded: boolean; error: string; status: string;
  reference: string; root?: WebIdentity; available: { field: FieldDefinition; fieldId: string }[];
  selected: string[]; search: string; acknowledged: boolean; dirty: boolean;
  dialog?: 'details' | 'browser' | 'create' | 'refresh'; draft?: ManagedColumn; editingId?: string;
  nativeReview?: { root: WebIdentity; field: FieldDefinition; nativeId: string };
  browserBusy: boolean; browserError: string;
}
export class ManagedColumnsPanel extends React.Component<ManagedColumnsPanelProps, ManagedColumnsPanelState> {
  private mounted: boolean = false;
  private request: number = 0;
  private browseRequest: number = 0;
  private browseTimer: number;
  private working: boolean = false;
  private savedIds: string[] = [];
  private storageUrl: string;
  public constructor(props: ManagedColumnsPanelProps) {
    super(props);
    this.storageUrl = props.store.storageWebUrl;
    this.state = { policy: emptyManagedColumnPolicy(), etag: '', busy: false, loaded: false, error: '', status: '',
      reference: props.store.storageWebUrl, available: [], selected: [], search: '', acknowledged: false,
      dirty: false, browserBusy: false, browserError: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.run(() => this.reload()); }
  public componentWillUnmount(): void { this.mounted = false; this.request++; this.cancelBrowse(); }
  public componentWillReceiveProps(next: ManagedColumnsPanelProps): void {
    if (this.props.store.storageWebUrl !== next.store.storageWebUrl || this.props.refreshKey !== next.refreshKey) {
      if (this.state.dirty || this.working) { return; }
      this.request++; this.cancelBrowse();
      this.setState({ loaded: false, dialog: undefined, available: [], selected: [], acknowledged: false });
      this.run(() => this.reload(next.store));
    }
  }
  private run(action: () => Promise<void>): void {
    if (this.working) { return; }
    const request = ++this.request; this.working = true;
    this.setState({ busy: true, error: '', status: '' });
    action().then(() => {
      this.working = false;
      if (this.mounted && request === this.request) { this.setState({ busy: false }); }
    }, error => {
      this.working = false;
      console.error('[SolutionManagedColumns] Operation failed.', error);
      if (this.mounted && request === this.request) {
        this.setState({ busy: false, error: error instanceof Error ? error.message : String(error) });
      }
    });
  }
  private dirty(dirty: boolean): void {
    if (this.props.onDirtyChange) { this.props.onDirtyChange(dirty); }
  }
  private async reload(store: SharePointStore = this.props.store): Promise<void> {
    const request = this.request;
    const record = await store.managedColumnPolicy();
    if (this.mounted && request === this.request) {
      this.storageUrl = store.storageWebUrl;
      this.savedIds = record.value.columns.map(column => column.field.id);
      this.setState({ policy: record.value, etag: record.etag, loaded: true, acknowledged: false, dirty: false });
      this.dirty(false);
    }
  }
  private stage(policy: ManagedColumnPolicy): void {
    validateManagedColumnPolicy(policy);
    this.setState({ policy, acknowledged: false, dirty: true, status: strings.ManagedUnsaved });
    this.dirty(true);
  }
  private newColumn(): ManagedColumn {
    const field = blankField();
    field.id = 'policy_' + newId(); field.internalName = ''; field.title = ''; field.enforceUniqueValues = false;
    return { field, appliesTo: 'both', source: 'local' };
  }
  private edit(column?: ManagedColumn, create: boolean = false): void {
    this.setState({ dialog: create ? 'create' : 'details', draft: clone(column || this.newColumn()),
      editingId: column && column.field.id, nativeReview: undefined, error: '' });
  }
  private change(action: (column: ManagedColumn) => void): void {
    const draft = clone(this.state.draft); action(draft);
    this.setState({ draft, nativeReview: undefined, error: '' });
  }
  private closeDialog = (): void => {
    if (this.working) { return; }
    this.cancelBrowse();
    this.setState({ dialog: undefined, draft: undefined, editingId: undefined, nativeReview: undefined,
      browserBusy: false, error: '' });
  }
  private back = (): void => {
    if (this.working) { return; }
    if (this.state.nativeReview) {
      this.setState({ nativeReview: undefined, error: '' });
    } else {
      this.cancelBrowse();
      this.setState({ dialog: 'browser', draft: undefined, editingId: undefined, error: '', browserBusy: false });
    }
  }
  private accept = (): void => {
    this.run(async () => {
      const policy = clone(this.state.policy);
      const index = policy.columns.map(column => column.field.id).indexOf(this.state.editingId);
      if (index >= 0) { policy.columns[index] = clone(this.state.draft); } else { policy.columns.push(clone(this.state.draft)); }
      this.stage(policy);
      if (this.mounted) { this.setState({ dialog: undefined, draft: undefined, editingId: undefined }); }
    });
  }
  private cancelBrowse(): void {
    this.browseRequest++;
    if (this.browseTimer !== undefined) { window.clearTimeout(this.browseTimer); this.browseTimer = undefined; }
  }
  private browse(reference: string): void {
    this.cancelBrowse();
    const request = this.browseRequest;
    this.setState({ reference, root: undefined, available: [], selected: [], browserBusy: true, browserError: '' });
    this.browseTimer = window.setTimeout(() => {
      this.browseTimer = undefined;
      this.props.store.managedSiteColumnScope(reference).then(async root => {
        const available = await this.props.store.managedSiteColumns(root.url);
        if (this.mounted && request === this.browseRequest) {
          this.setState({ root, available, browserBusy: false });
        }
      }).catch(error => {
        if (this.mounted && request === this.browseRequest) {
          this.setState({ browserBusy: false, browserError: error instanceof Error ? error.message : String(error) });
        }
      });
    }, 400);
  }
  private openBrowser = (): void => {
    this.setState({ dialog: 'browser', search: '', error: '' });
    this.browse(this.state.reference);
  }
  private addSelected = (): void => {
    this.run(async () => {
      if (!this.state.root || this.state.browserBusy) { throw new Error(strings.ManagedBrowseRequired); }
      const policy = clone(this.state.policy);
      this.state.available.filter(value => this.state.selected.indexOf(value.fieldId) >= 0).forEach(value => {
        if (!policy.columns.some(column => column.field.internalName.toLowerCase() === value.field.internalName.toLowerCase() ||
            column.site && column.site.fieldId.toLowerCase() === value.fieldId.toLowerCase())) {
          policy.columns.push({ field: clone(value.field), appliesTo: 'both', source: 'site',
            site: { webUrl: this.state.root.url, fieldId: value.fieldId } });
        }
      });
      this.stage(policy); this.closeBrowserAfterStage();
    });
  }
  private closeBrowserAfterStage(): void {
    this.cancelBrowse();
    if (this.mounted) { this.setState({ dialog: undefined, selected: [], browserBusy: false, draft: undefined, nativeReview: undefined }); }
  }
  private create = (): void => {
    this.run(async () => {
      const review = this.state.nativeReview;
      if (!review) { throw new Error(strings.ManagedNativeReviewRequired); }
      if (this.storageUrl !== this.props.store.storageWebUrl) { throw new Error(strings.ManagedStorageChanged); }
      const candidate = clone(this.state.policy); candidate.columns.push(clone(this.state.draft));
      validateManagedColumnPolicy(candidate);
      const created = await this.props.store.createManagedSiteColumn(review, true);
      if (!this.mounted) { return; }
      const policy = clone(this.state.policy);
      policy.columns.push({ field: created.field, appliesTo: this.state.draft.appliesTo, source: 'site',
        site: { fieldId: created.fieldId, webUrl: created.webUrl } });
      try { this.stage(policy); } catch (error) {
        throw new Error(strings.ManagedNativeStageFailed + ' ' + created.webUrl + ' / ' + created.fieldId + '. ' +
          (error instanceof Error ? error.message : String(error)));
      }
      this.closeBrowserAfterStage();
      this.setState({ status: strings.ManagedNativeCreated + ' ' + created.webUrl + ' / ' + created.fieldId });
    });
  }
  private save = (): void => {
    this.run(async () => {
      if (this.storageUrl !== this.props.store.storageWebUrl) { throw new Error(strings.ManagedStorageChanged); }
      const request = this.request; const policy = clone(this.state.policy);
      await this.props.store.saveManagedColumnPolicy(policy, this.state.etag);
      if (!this.mounted || request !== this.request) { return; }
      // A successful write establishes saved identities even if the following read fails.
      this.savedIds = policy.columns.map(column => column.field.id);
      policy.revision++;
      this.setState({ policy, loaded: false, dirty: false, acknowledged: false });
      this.dirty(false);
      await this.reload();
      if (this.mounted) { this.setState({ status: strings.ManagedSaved }); }
    });
  }
  private button(label: string, icon: string, action: () => void, extra: boolean = false): JSX.Element {
    return this.props.renderButton(label, icon, action, this.props.disabled || this.state.busy || extra);
  }
  private details(): JSX.Element {
    const column = this.state.draft; const field = column.field;
    const immutable = this.savedIds.indexOf(field.id) >= 0; const site = column.source === 'site';
    return <fieldset disabled={this.props.disabled || this.state.busy}>
      <legend>{site ? strings.ManagedSiteColumn : strings.ManagedLocalColumn}</legend>
      <label>{strings.ManagedInternalName}<input value={field.internalName} disabled={immutable || site}
        onChange={event => this.change(value => value.field.internalName = event.currentTarget.value)} /></label>
      <label>{strings.ManagedDisplayName}<input value={field.title} disabled={site}
        onChange={event => this.change(value => value.field.title = event.currentTarget.value)} /></label>
      <label>{strings.ManagedColumnType}<select value={field.type} disabled={immutable || site}
        onChange={event => this.change(value => {
          value.field.type = event.currentTarget.value as FieldDefinition['type'];
          value.field.choices = []; value.field.defaultValue = ''; value.field.indexed = false;
          value.field.enforceUniqueValues = false;
          value.field.dateTimeFormat = value.field.type === 'DateTime' ? 'dateTime' : undefined;
          value.field.noteTextMode = value.field.type === 'Note' ? 'plainText' : undefined;
          value.field.userSelectionMode = value.field.type === 'User' ? 'peopleOnly' : undefined;
        })}>{fieldTypes.filter(type => type !== 'Lookup').map(type =>
          <option key={type} value={type} aria-selected={field.type === type}>{type}</option>)}</select></label>
      <label>{strings.ManagedAppliesTo}<select value={column.appliesTo}
        onChange={event => this.change(value => value.appliesTo = event.currentTarget.value as ManagedColumn['appliesTo'])}>
        <option value="both" aria-selected={column.appliesTo === 'both'}>{strings.ManagedBoth}</option>
        <option value="list" aria-selected={column.appliesTo === 'list'}>{strings.List}</option>
        <option value="library" aria-selected={column.appliesTo === 'library'}>{strings.DocumentLibrary}</option>
      </select></label>
      <label>{strings.Description}<textarea value={field.description || ''} disabled={site}
        onChange={event => this.change(value => value.field.description = event.currentTarget.value)} /></label>
      {(field.type === 'Choice' || field.type === 'MultiChoice') && <label>{strings.ManagedChoices}<textarea
        value={field.choices.join('\n')} disabled={site}
        onChange={event => this.change(value => value.field.choices = event.currentTarget.value.split(/\r?\n/))} /></label>}
      <label>{strings.ManagedDefaultValue}<input value={field.defaultValue} disabled={site || field.type === 'User'}
        onChange={event => this.change(value => value.field.defaultValue = event.currentTarget.value)} /></label>
      <label><input type="checkbox" checked={field.required} aria-checked={field.required} disabled={site}
        onChange={event => this.change(value => value.field.required = event.currentTarget.checked)} />{strings.ManagedRequired}</label>
      <label><input type="checkbox" checked={field.indexed} aria-checked={field.indexed}
        disabled={site || ['Note', 'MultiChoice', 'URL'].indexOf(field.type) >= 0}
        onChange={event => this.change(value => {
          value.field.indexed = event.currentTarget.checked;
          if (!value.field.indexed) { value.field.enforceUniqueValues = false; }
        })} />{strings.ManagedIndexed}</label>
      {['Text', 'Number', 'Currency', 'DateTime', 'Choice', 'User'].indexOf(field.type) >= 0 && <label>
        <input type="checkbox" checked={field.enforceUniqueValues === true} aria-checked={field.enforceUniqueValues === true} disabled={site}
          onChange={event => this.change(value => {
            value.field.enforceUniqueValues = event.currentTarget.checked;
            if (value.field.enforceUniqueValues) { value.field.indexed = true; }
          })} />{strings.EnforceUniqueValues}</label>}
      {field.type === 'DateTime' && <label>{strings.DateFormat}<select value={field.dateTimeFormat || 'dateTime'} disabled={site}
        onChange={event => this.change(value => value.field.dateTimeFormat = event.currentTarget.value as FieldDefinition['dateTimeFormat'])}>
        <option value="dateOnly" aria-selected={field.dateTimeFormat === 'dateOnly'}>{strings.DateOnly}</option>
        <option value="dateTime" aria-selected={field.dateTimeFormat !== 'dateOnly'}>{strings.ManagedDateAndTime}</option>
      </select></label>}
      {field.type === 'User' && <label>{strings.PersonGroupSelection}<select value={field.userSelectionMode || 'peopleOnly'} disabled={site}
        onChange={event => this.change(value => value.field.userSelectionMode = event.currentTarget.value as FieldDefinition['userSelectionMode'])}>
        <option value="peopleOnly" aria-selected={field.userSelectionMode !== 'peopleAndGroups'}>{strings.PeopleOnly}</option>
        <option value="peopleAndGroups" aria-selected={field.userSelectionMode === 'peopleAndGroups'}>{strings.ManagedPeopleAndGroups}</option>
      </select></label>}
      {field.type === 'Note' && <label>{strings.NoteTextMode}<select value={field.noteTextMode || 'plainText'} disabled={site}
        onChange={event => this.change(value => value.field.noteTextMode = event.currentTarget.value as FieldDefinition['noteTextMode'])}>
        <option value="plainText" aria-selected={!field.noteTextMode || field.noteTextMode === 'plainText'}>{strings.PlainText}</option>
        <option value="richText" aria-selected={field.noteTextMode === 'richText'}>{strings.RichText}</option>
        <option value="enhancedRichText" aria-selected={field.noteTextMode === 'enhancedRichText'}>{strings.EnhancedRichText}</option>
      </select></label>}
      {immutable && <label><input type="checkbox" checked={column.retired === true} aria-checked={column.retired === true}
        onChange={event => this.change(value => value.retired = event.currentTarget.checked)} />{strings.ManagedRetired}</label>}
      {site && <p><code>{column.site.webUrl + ' / ' + column.site.fieldId}</code></p>}
    </fieldset>;
  }
  public render(): JSX.Element {
    const state = this.state; const storageChanged = this.storageUrl !== this.props.store.storageWebUrl;
    const disabled = this.props.disabled || state.busy || !state.loaded || storageChanged;
    const columns = this.props.readOnly ? applicableManagedColumns(state.policy, this.props.kind || 'both') : state.policy.columns;
    const search = state.search.toLowerCase();
    const available = state.available.filter(value =>
      (value.field.title + ' ' + value.field.internalName + ' ' + value.fieldId).toLowerCase().indexOf(search) >= 0);
    return <section className="sim-data" aria-label={strings.ManagedColumnsTitle}>
      <h3>{strings.ManagedColumnsTitle}</h3>
      <p>{this.props.readOnly ? strings.ManagedReadOnlyHelp : strings.ManagedColumnsHelp}</p>
      {!state.dialog && state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {storageChanged && <p className="sim-error" role="alert">{strings.ManagedStorageChanged}</p>}
      {state.status && <p role="status">{state.status}</p>}
      <p>{strings.ManagedPolicyRevision}: {state.policy.revision}</p>
      {this.button(strings.ManagedReload, 'Refresh', () => {
        if (state.dirty) { this.setState({ dialog: 'refresh' }); } else { this.run(() => this.reload()); }
      })}
      {!columns.length && state.loaded && <p>{this.props.readOnly ? strings.ManagedNone : strings.ManagedEmpty}</p>}
      <ul>{columns.map(column => <li key={column.field.id}>
        <strong>{column.field.title}</strong>{' (' + column.field.internalName + ', ' + column.field.type + ') — ' +
          (column.source === 'site' ? strings.ManagedSiteColumn : strings.ManagedLocalColumn)}
        <p>{column.appliesTo === 'both' ? strings.ManagedBoth : column.appliesTo === 'list' ? strings.List : strings.DocumentLibrary}
          {column.retired ? ' — ' + strings.ManagedRetired : ''}
          {column.site && <code>{' ' + column.site.webUrl + ' / ' + column.site.fieldId}</code>}</p>
        {!!column.field.choices.length && <p>{column.field.choices.join(', ')}</p>}
        {!this.props.readOnly && <div className="sim-toolbar">
          {this.button(strings.ManagedEditColumn, 'Edit', () => this.edit(column), disabled)}
          {this.button(this.savedIds.indexOf(column.field.id) < 0 ? strings.ManagedDiscardNew : strings.ManagedRetireColumn,
            this.savedIds.indexOf(column.field.id) < 0 ? 'Delete' : 'Archive', () => {
              const policy = clone(state.policy);
              if (this.savedIds.indexOf(column.field.id) < 0) {
                policy.columns = policy.columns.filter(value => value.field.id !== column.field.id);
              } else { policy.columns.filter(value => value.field.id === column.field.id)[0].retired = true; }
              this.stage(policy);
            }, disabled || column.retired === true)}
        </div>}
      </li>)}</ul>
      {!this.props.readOnly && <div>
        <div className="sim-toolbar">
          {this.button(strings.ManagedAddColumn, 'Add', () => this.edit(), disabled || columns.length >= 30)}
          {this.button(strings.ManagedBrowseSiteColumns, 'Search', this.openBrowser, disabled || columns.length >= 30)}
        </div>
        <div className="sim-toolbar">{this.button(strings.ManagedSavePolicy, 'Save', this.save,
          disabled || !state.acknowledged || !state.dirty)}</div>
        <p className="sim-warning">{strings.ManagedPolicyWarning}</p>
        <label><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ManagedAcknowledge}</label>
      </div>}
      {state.dialog && <ManagerModal key={state.dialog + (state.nativeReview ? '-confirmation' : '')}
        title={state.dialog === 'browser' ? state.browserBusy ? strings.ManagedLoadingTitle : strings.ManagedBrowseSiteColumns :
        state.dialog === 'refresh' ? strings.ManagedReload : state.dialog === 'create' ?
          state.nativeReview ? strings.ManagedNativeConfirmTitle : strings.ManagedCreateSiteColumn : strings.ManagedColumnDetails}
        className="sim-managed-columns-dialog" help={state.dialog === 'browser' ?
          state.browserBusy ? strings.ManagedLoadingHelp : strings.ManagedBrowserHelp : strings.ManagedStageHelp}
        useSiteTheme={this.props.useSiteTheme} onClose={this.closeDialog}>
        <div className="sim-dialog-body" aria-busy={state.busy}>
          {state.error && <p className="sim-error" role="alert">{state.error}</p>}
          {state.dialog === 'refresh' ? <div><p>{strings.ManagedRefreshWarning}</p>
            {this.button(strings.ManagedConfirmRefresh, 'Refresh', () => {
              this.setState({ dialog: undefined }); this.run(() => this.reload());
            })}</div> : state.dialog === 'browser' ? <div className={state.browserBusy ? 'sim-operations-progress' : ''}>
            <label>{strings.ManagedReferenceWeb}<input value={state.reference} disabled={this.props.disabled || state.busy}
              onChange={event => this.browse(event.currentTarget.value)} /></label>
            {state.root && <p>{strings.ManagedRootSiteUrl}: <code>{state.root.url}</code></p>}
            {state.browserBusy && <div role="status" aria-live="polite" aria-busy="true">
              <span className="sim-busy-spinner" aria-hidden="true" />
              <p>{strings.ManagedBrowsing}</p>
            </div>}
            {state.browserError && <p className="sim-error" role="alert">{state.browserError}</p>}
            {!state.browserBusy && <div><label>{strings.ManagedSearchColumns}<input value={state.search}
              onChange={event => this.setState({ search: event.currentTarget.value })} /></label>
            <div className="sim-toolbar">
              {this.button(strings.ManagedRefreshSiteColumns, 'Refresh', () => this.browse(state.reference), state.browserBusy)}
            </div>
            <fieldset disabled={disabled || state.browserBusy}><legend>{strings.ManagedSiteColumns}</legend>
              {available.map(value => <label key={value.fieldId}><input type="checkbox"
                checked={state.selected.indexOf(value.fieldId) >= 0} aria-checked={state.selected.indexOf(value.fieldId) >= 0}
                onChange={event => this.setState({ selected: event.currentTarget.checked ? state.selected.concat([value.fieldId]) :
                  state.selected.filter(id => id !== value.fieldId) })} />
                {value.field.title + ' (' + value.field.internalName + ', ' + value.field.type + ') — ' + value.fieldId}</label>)}
              {!available.length && !state.browserError && <p>{strings.ManagedNoMatches}</p>}
            </fieldset>
            <div className="sim-toolbar">
              {this.button(strings.ManagedUseSiteColumns, 'Add', this.addSelected, !state.selected.length || state.browserBusy || !state.root)}
              {this.button(strings.ManagedCreateSiteColumn, 'Add', () => this.edit(undefined, true), state.browserBusy || !state.root || columns.length >= 30)}
            </div></div>}
          </div> : state.dialog === 'create' && state.nativeReview ? <div>
            <p>{strings.ManagedNativeConfirmMessage.replace('{Column Name}', state.nativeReview.field.title)
              .replace('{Site URL}', state.nativeReview.root.url)}</p>
            <p><strong>{state.nativeReview.field.title}</strong> <code>{state.nativeReview.root.url + ' / ' + state.nativeReview.nativeId}</code></p>
            {this.button(strings.ManagedCreateSiteColumn, 'Add', this.create)}
          </div> : <div>
            {this.details()}
            {state.dialog === 'create' && <p>{strings.ManagedNativeImmediate}</p>}
            {this.button(state.dialog === 'create' ? strings.ManagedReviewSiteColumn : strings.ManagedStageColumn,
              'CheckMark', state.dialog === 'create' ? () => this.run(async () => {
                const candidate = clone(state.policy); candidate.columns.push(clone(state.draft));
                validateManagedColumnPolicy(candidate);
                const nativeReview = await this.props.store.reviewManagedSiteColumnCreation(state.root.url, state.draft.field);
                if (this.mounted) { this.setState({ nativeReview }); }
              }) : this.accept, !state.draft.field.title.trim() || !state.draft.field.internalName.trim())}
          </div>}
        </div>
        <footer className="sim-toolbar">
          {state.dialog === 'create' && this.button(strings.ManagedBack, 'Back', this.back)}
          {this.button(strings.ManagedCancel, 'Cancel', this.closeDialog)}
        </footer>
      </ManagerModal>}
    </section>;
  }
}

import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, PortableSettingsReview } from '../SharePointStore';
import { PortableSettings, PortableSettingsChoice, importPortableSettings, exportPortableSettings, maxPortableSettingsBytes } from '../portableSettings';

export interface IPortableSettingsPanelProps {
  store: SharePointStore; stored?: StoredSolution; disabled: boolean;
  execute: (action: () => Promise<void>) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
  onDirtyChange?: (dirty: boolean) => void; imported?: PortableSettings; onApplied?: () => void;
}
export interface IPortableSettingsPanelState {
  themes: boolean; columns: boolean; solutionTheme: boolean; value?: PortableSettings;
  review?: PortableSettingsReview; choices: PortableSettingsChoice[]; acknowledged: boolean;
  error: string; status: string;
}
export class PortableSettingsPanel extends React.Component<IPortableSettingsPanelProps, IPortableSettingsPanelState> {
  private input: HTMLInputElement;
  private mounted: boolean = false;
  private generation: number = 0;
  public constructor(props: IPortableSettingsPanelProps) {
    super(props);
    this.state = { themes: true, columns: true, solutionTheme: !!props.stored, choices: [], acknowledged: false, error: '', status: '' };
  }
  public componentDidMount(): void {
    this.mounted = true;
    if (this.props.imported) { this.loadPreview(this.props.imported).catch(error => this.failure(error)); }
  }
  public componentWillUnmount(): void { this.mounted = false; this.generation++; }
  public componentWillReceiveProps(next: IPortableSettingsPanelProps): void {
    if (next.imported !== this.props.imported || next.store !== this.props.store ||
        (next.stored && next.stored.definition.id) !== (this.props.stored && this.props.stored.definition.id)) {
      this.generation++;
      this.setState({ review: undefined, value: undefined, choices: [], acknowledged: false, error: '', status: '', solutionTheme: !!next.stored });
      if (next.onDirtyChange) { next.onDirtyChange(false); }
      if (next.imported) { this.loadPreview(next.imported, next).catch(error => this.failure(error)); }
    }
  }
  private failure(error: Error): void {
    console.error('[PortableSettingsPanel] Portable settings operation failed.', error);
    if (this.mounted) { this.setState({ error: error.message || String(error), acknowledged: false }); }
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) { this.failure(error); throw error; }
    });
  }
  private dirty(value: boolean): void { if (this.props.onDirtyChange) { this.props.onDirtyChange(value); } }
  private async loadPreview(value: PortableSettings, props: IPortableSettingsPanelProps = this.props): Promise<void> {
    const generation = ++this.generation;
    const review = await props.store.reviewPortableSettings(value, [], props.stored);
    if (this.mounted && generation === this.generation) {
      this.setState({ value, review, choices: [], acknowledged: false, error: '', status: '' }); this.dirty(true);
    }
  }
  private choose(key: string, action: string): void {
    this.generation++;
    const choices = this.state.choices.filter(choice => choice.key !== key);
    if (action === 'keep' || action === 'import') { choices.push({ key, action }); }
    this.setState({ choices, acknowledged: false, review: { ...this.state.review, plan: undefined }, error: '', status: '' });
    this.dirty(true);
  }
  private async read(file: File): Promise<void> {
    if (!file || file.size > maxPortableSettingsBytes) { throw new Error('Select a portable settings JSON file of at most 1 MB.'); }
    const text = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(new Error('Portable settings file could not be read.'));
      reader.readAsText(file);
    });
    await this.loadPreview(importPortableSettings(text, this.props.stored && this.props.stored.definition.id));
  }
  private async download(): Promise<void> {
    const value = await this.props.store.exportedPortableSettings(this.props.stored, this.state.themes, this.state.columns, this.state.solutionTheme);
    const url = URL.createObjectURL(new Blob([exportPortableSettings(value)], { type: 'application/json' }));
    try {
      const link = document.createElement('a'); link.href = url; link.download = 'portable-settings.json';
      document.body.appendChild(link);
      try { link.click(); } finally { document.body.removeChild(link); }
    } finally { URL.revokeObjectURL(url); }
  }
  public render(): React.ReactElement<IPortableSettingsPanelProps> {
    const state = this.state, disabled = this.props.disabled, button = this.props.renderButton;
    return <section aria-label={strings.PortableSettingsTitle}>
      <h3>{strings.PortableSettingsTitle}</h3>
      <p>{strings.PortableSettingsHelp}</p>
      {!this.props.imported && <div>
        <div className="sim-toolbar">
        <label className="sim-check"><input type="checkbox" checked={state.themes} aria-checked={state.themes} disabled={disabled}
          onChange={event => this.setState({ themes: event.currentTarget.checked })} />{strings.PortableSettingsIncludeThemes}</label>
        <label className="sim-check"><input type="checkbox" checked={state.columns} aria-checked={state.columns} disabled={disabled}
          onChange={event => this.setState({ columns: event.currentTarget.checked })} />{strings.PortableSettingsIncludeColumns}</label>
        {this.props.stored && <label className="sim-check"><input type="checkbox" checked={state.solutionTheme} aria-checked={state.solutionTheme} disabled={disabled}
          onChange={event => this.setState({ solutionTheme: event.currentTarget.checked })} />{strings.PortableSettingsIncludeSolutionTheme}</label>}
        </div>
        <div className="sim-toolbar">
        {button(strings.PortableSettingsExport, 'Download', () => this.run(() => this.download()),
          disabled || !state.themes && !state.columns && !state.solutionTheme)}
        {button(strings.PortableSettingsImport, 'Upload', () => this.input.click(), disabled)}
        </div>
        <input type="file" accept=".json,application/json" style={{ display: 'none' }} ref={element => this.input = element}
          onChange={event => { const file = event.currentTarget.files[0]; event.currentTarget.value = ''; if (file) { this.run(() => this.read(file)); } }} />
      </div>}
      {state.review && <div>
        <h4>{strings.PortableSettingsPreview}</h4>
        <p>Destination: {state.review.destination.url}. Existing saved entries are retained. Every row requires an explicit choice.</p>
        <table><thead><tr><th>Definition</th><th>Status</th><th>Review</th><th>Conflict Choice</th></tr></thead><tbody>
          {state.review.rows.map(row => <tr key={row.key}><td>{row.label}</td><td>{row.status}</td><td>{row.reason}</td><td>
            <select aria-label={'Conflict Choice For ' + row.label} disabled={disabled}
              value={(state.choices.filter(choice => choice.key === row.key)[0] || { action: '' }).action}
              onChange={event => this.choose(row.key, event.currentTarget.value)}>
              <option value="" aria-selected={!state.choices.some(choice => choice.key === row.key)}>{strings.PortableSettingsChoose}</option>
              <option value="keep" aria-selected={state.choices.some(choice => choice.key === row.key && choice.action === 'keep')}>{strings.PortableSettingsKeep}</option>
              <option value="import" aria-selected={state.choices.some(choice => choice.key === row.key && choice.action === 'import')}
                disabled={row.status === 'blocked'}>{strings.PortableSettingsImportDefinition}</option>
            </select></td></tr>)}
        </tbody></table>
        {button(strings.PortableSettingsReview, 'View', () => this.run(async () => {
          const generation = this.generation;
          const review = await this.props.store.reviewPortableSettings(state.value, state.choices, this.props.stored);
          if (this.mounted && generation === this.generation) { this.setState({ review, acknowledged: false }); }
        }), disabled || state.choices.length !== state.review.rows.length)}
        {state.review.plan && <div>
          <p>Changes: {[state.review.plan.changed.themes ? 'Global Themes' : '',
            state.review.plan.changed.managedColumns ? 'Managed Columns' : '',
            state.review.plan.changed.solutionTheme ? 'Solution Theme' : ''].filter(label => !!label).join(', ') || 'None'}.
            Saved revisions never decrease. No existing definitions are removed.</p>
          <label><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled}
            onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.PortableSettingsConfirm}</label>
          {button(strings.PortableSettingsApply, 'Upload', () => this.run(async () => {
            await this.props.store.importReviewedPortableSettings(state.review, state.acknowledged, this.props.stored);
            if (this.mounted) { this.setState({ review: undefined, value: undefined, choices: [], acknowledged: false, status: strings.PortableSettingsSuccess }); }
            this.dirty(false); if (this.props.onApplied) { this.props.onApplied(); }
          }), disabled || !state.acknowledged)}
        </div>}
        {button(strings.PortableSettingsDiscard, 'Cancel', () => {
          this.generation++; this.setState({ review: undefined, value: undefined, choices: [], acknowledged: false }); this.dirty(false);
        }, disabled)}
      </div>}
      {state.error && <p role="alert">{state.error}</p>}{state.status && <p role="status">{state.status}</p>}
    </section>;
  }
}

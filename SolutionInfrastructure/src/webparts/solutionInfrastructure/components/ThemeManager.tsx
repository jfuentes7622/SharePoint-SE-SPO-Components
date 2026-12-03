import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, ThemePublicationReview } from '../SharePointStore';
import { clone, newId } from '../engine';
import { ThemeCatalog, SolutionTheme, ThemeDefinition, initialSolutionTheme, resolveTheme,
  validateThemeTokens, importTheme, exportTheme } from '../themes';

export interface IThemeManagerProps {
  store: SharePointStore; stored?: StoredSolution; disabled: boolean;
  execute: (action: () => Promise<void>) => void;
  onDirtyChange: (dirty: boolean) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IThemeManagerState {
  catalog?: ThemeCatalog; solution?: SolutionTheme; etag: string; overrides: string;
  dirty: boolean; error: string; status: string; imported?: ThemeDefinition; acknowledged: boolean;
  publication?: ThemePublicationReview; publicationAcknowledged?: boolean;
}
export class ThemeManager extends React.Component<IThemeManagerProps, IThemeManagerState> {
  private mounted: boolean = false;
  private generation: number = 0;
  private readGeneration: number = 0;
  private input: HTMLInputElement;
  public constructor(props: IThemeManagerProps) {
    super(props);
    this.state = { etag: '', overrides: '{}', dirty: false, error: '', status: '', acknowledged: false };
  }
  public componentDidMount(): void { this.mounted = true; this.load(this.props); }
  public componentWillUnmount(): void { this.mounted = false; this.generation++; }
  public componentWillReceiveProps(next: IThemeManagerProps): void {
    if (next.store !== this.props.store || (next.stored && next.stored.definition.id) !== (this.props.stored && this.props.stored.definition.id)) {
      this.generation++;
      this.setState({ catalog: undefined, solution: undefined, dirty: false, etag: '', overrides: '{}', imported: undefined });
      this.load(next);
    }
  }
  private load(props: IThemeManagerProps): void {
    const generation = this.generation;
    this.reload(props).catch(error => {
      console.error('[ThemeManager] Theme load failed.', error);
      if (this.mounted && generation === this.generation) { this.setState({ error: error.message || String(error) }); }
    });
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      const generation = this.generation;
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) {
        console.error('[ThemeManager]', error);
        if (this.mounted && generation === this.generation) { this.setState({ error: error.message || String(error), acknowledged: false }); }
        throw error;
      }
    });
  }
  private async reload(props: IThemeManagerProps = this.props): Promise<void> {
    const generation = this.generation, read = ++this.readGeneration;
    const catalog = await props.store.themeCatalog();
    const solution = props.stored ? await props.store.solutionTheme(props.stored.definition.id) : undefined;
    if (this.mounted && generation === this.generation && read === this.readGeneration) {
      this.setState({ catalog: catalog.value, solution: solution && solution.value, etag: solution ? solution.etag : catalog.etag,
        overrides: solution ? JSON.stringify(solution.value.overrides, undefined, 2) : '{}', dirty: false, imported: undefined, acknowledged: false });
      props.onDirtyChange(false);
    }
  }
  private edit(update: Partial<IThemeManagerState>): void {
    this.readGeneration++;
    this.setState(current => ({ ...current, ...update, dirty: true, acknowledged: false, error: '', status: '',
      publication: undefined, publicationAcknowledged: false }));
    this.props.onDirtyChange(true);
  }
  private reimport(reset: boolean): void {
    this.run(async () => {
      const generation = this.generation, before = this.state.solution;
      const overrides = reset ? {} : JSON.parse(this.state.overrides);
      validateThemeTokens(overrides, true);
      const catalog = await this.props.store.themeCatalog();
      if (!this.mounted || generation !== this.generation) { return; }
      const next = initialSolutionTheme(before.solutionId, catalog.value);
      next.revision = before.revision; next.overrides = overrides;
      this.edit({ catalog: catalog.value, solution: next, overrides: JSON.stringify(overrides, undefined, 2) });
    });
  }
  private token(name: string, value: string | number): void {
    const catalog = clone(this.state.catalog);
    catalog.themes.filter(theme => theme.id === catalog.activeThemeId)[0].tokens[name] = value;
    this.edit({ catalog });
  }
  private download(theme: ThemeDefinition): void {
    const url = URL.createObjectURL(new Blob([exportTheme(theme)], { type: 'application/json' }));
    try {
      const link = document.createElement('a'); link.href = url; link.download = 'theme-' + theme.id + '.json';
      document.body.appendChild(link);
      try { link.click(); } finally { document.body.removeChild(link); }
    } finally { URL.revokeObjectURL(url); }
  }
  private preview(): JSX.Element {
    try {
      const value = { ...this.state.solution, overrides: JSON.parse(this.state.overrides) };
      return this.visualPreview(resolveTheme(value).tokens);
    } catch (error) {
      return <p className="sim-error" role="alert">{error.message || String(error)}</p>;
    }
  }
  private visualPreview(tokens: { [name: string]: string | number }): JSX.Element {
    try { validateThemeTokens(tokens); } catch (error) {
      return <p className="sim-error" role="alert">{error.message || String(error)}</p>;
    }
    return <div><div style={{ color: String(tokens.textColor), backgroundColor: String(tokens.backgroundColor),
      fontFamily: String(tokens.fontFamily), fontSize: Number(tokens.fontSize), padding: Number(tokens.padding),
      border: '1px solid ' + tokens.borderColor, borderRadius: Number(tokens.borderRadius) }}>
      <strong style={{ fontSize: Number(tokens.headingSize) }}>{strings.ThemePreviewHeading}</strong>
      <p>{strings.ThemePreviewText}</p>
      <span style={{ color: String(tokens.primaryColor) }}>{strings.ThemePreviewPrimary}</span>
    </div><pre>{JSON.stringify(tokens, undefined, 2)}</pre></div>;
  }
  public render(): JSX.Element {
    const state = this.state, button = this.props.renderButton, catalog = state.catalog;
    const disabled = this.props.disabled || !catalog;
    const theme = state.solution ? state.solution.base : catalog && catalog.themes.filter(value => value.id === catalog.activeThemeId)[0];
    return <section><h3>{this.props.stored ? strings.ThemeManagerTitle : strings.ThemesTitle}</h3>
      <p>{this.props.stored ? strings.ThemeSolutionHelp : strings.ThemeGlobalHelp}</p>
      {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      {state.dirty && <p role="status">{strings.ThemeUnsaved}</p>}
      {!catalog && button(strings.ThemeReload, 'Refresh', () => this.run(() => this.reload()), this.props.disabled)}
      {catalog && theme && <div>
        {!state.solution && <div className="sim-toolbar">
          <label className="sim-input">{strings.ThemeActive}<select value={catalog.activeThemeId} disabled={disabled}
            onChange={event => {
              const next = clone(catalog); next.activeThemeId = event.currentTarget.value; this.edit({ catalog: next });
            }}>{catalog.themes.map(value => <option key={value.id} value={value.id} aria-selected={value.id === catalog.activeThemeId}>{value.name}</option>)}</select></label>
          {button(strings.ThemeNew, 'Add', () => {
            const next = clone(catalog), value = clone(theme); value.id = newId(); value.name = strings.ThemeNewName; value.revision = 0;
            next.themes.push(value); next.activeThemeId = value.id; this.edit({ catalog: next });
          }, disabled || catalog.themes.length >= 50)}
        </div>}
        <p><strong>{strings.ThemeIdentity}: </strong><code>{theme.id}</code>{' | ' + strings.ThemeRevision + ': ' + theme.revision}</p>
        {!state.solution ? <div>
          <label className="sim-input">{strings.ThemeName}<input value={theme.name} maxLength={120} disabled={disabled}
            onChange={event => {
              const next = clone(catalog); next.themes.filter(value => value.id === theme.id)[0].name = event.currentTarget.value; this.edit({ catalog: next });
            }} /></label>
          <div className="sim-grid">{Object.keys(theme.tokens).map(name => <label key={name} className="sim-input">{strings['ThemeToken_' + name]}
            {typeof theme.tokens[name] === 'number' ? <input value={String(theme.tokens[name])} type="number" disabled={disabled}
              min={name === 'fontSize' || name === 'headingSize' ? 8 : name === 'controlHeight' ? 24 : 0}
              max={name === 'controlHeight' ? 96 : name === 'borderRadius' ? 32 : 64}
              aria-valuemin={name === 'fontSize' || name === 'headingSize' ? 8 : name === 'controlHeight' ? 24 : 0}
              aria-valuemax={name === 'controlHeight' ? 96 : name === 'borderRadius' ? 32 : 64}
              aria-valuenow={Number(theme.tokens[name])}
              onChange={event => this.token(name, Number(event.currentTarget.value))} /> :
              <input value={String(theme.tokens[name])} type="text" disabled={disabled}
                onChange={event => this.token(name, event.currentTarget.value)} />}</label>)}</div>
        </div> : <div>
          <p>{strings.ThemeOverridesHelp}</p>
          <label className="sim-input">{strings.ThemeOverrides}<textarea aria-label={strings.ThemeOverrides} value={state.overrides} rows={7} disabled={disabled}
            onChange={event => this.edit({ overrides: event.currentTarget.value })} /></label>
          {button(strings.ThemeReimportPreserve, 'Refresh', () => this.reimport(false), disabled)}
          {button(strings.ThemeReimportReset, 'Clear', () => this.reimport(true), disabled)}
        </div>}
        <details><summary>{strings.ThemeBasePreview}</summary>{this.visualPreview(theme.tokens)}</details>
        {state.solution && <details><summary>{strings.ThemeResolvedPreview}</summary>{this.preview()}</details>}
        <label className="sim-check"><input type="checkbox" checked={state.acknowledged} aria-checked={state.acknowledged} disabled={disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.ThemeAcknowledge}</label>
        <div className="sim-toolbar">
          {button(strings.ThemeSave, 'Save', () => this.run(async () => {
            if (state.solution) {
              const next = clone(state.solution); next.overrides = JSON.parse(state.overrides); resolveTheme(next);
              await this.props.store.saveSolutionTheme(this.props.stored, next, state.etag);
            } else { await this.props.store.saveThemeCatalog(catalog, state.etag); }
            await this.reload();
            if (this.mounted) { this.setState({ status: strings.ThemeSaved }); }
          }), disabled || !state.dirty && !!state.etag || !state.acknowledged)}
          {button(strings.ThemeDiscard, 'Cancel', () => this.run(() => this.reload()), disabled || !state.dirty)}
          {button(strings.ThemeExport, 'Download', () => this.run(async () => this.download(state.solution ?
            { ...theme, tokens: resolveTheme(state.solution).tokens } : theme)), disabled || state.dirty)}
          {!state.solution && button(strings.ThemeImport, 'Upload', () => this.input.click(), disabled || state.dirty)}
          {button(strings.ThemeReload, 'Refresh', () => this.run(() => this.reload()), disabled || state.dirty)}
          {state.solution && button(strings.ThemeReviewPublication, 'View', () => this.run(async () => {
            const publication = await this.props.store.reviewThemePublication(this.props.stored);
            if (this.mounted) { this.setState({ publication, publicationAcknowledged: false }); }
          }), disabled || state.dirty || !state.etag)}
        </div>
        {state.publication && <div><h4>{strings.ThemeRuntimeReview}</h4>
          <pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.publication, undefined, 2)}</pre>
          <label className="sim-check"><input type="checkbox" checked={!!state.publicationAcknowledged}
            aria-checked={!!state.publicationAcknowledged} disabled={disabled}
            onChange={event => this.setState({ publicationAcknowledged: event.currentTarget.checked })} />{strings.ThemeRuntimeAcknowledge}</label>
          {button(strings.ThemePublishRuntime, 'Upload', () => this.run(async () => {
            await this.props.store.publishReviewedTheme(this.props.stored, state.publication, !!state.publicationAcknowledged);
            if (this.mounted) { this.setState({ publication: undefined, publicationAcknowledged: false, status: strings.ThemeRuntimePublished }); }
          }), disabled || !state.publicationAcknowledged)}
        </div>}
      </div>}
      <input type="file" hidden={true} ref={element => this.input = element} accept=".json" aria-label={strings.ThemeImport}
        disabled={disabled || state.dirty} onChange={event => {
          const file = event.currentTarget.files && event.currentTarget.files[0]; event.currentTarget.value = '';
          if (!file) { return; }
          const generation = this.generation;
          this.run(async () => {
            if (file.size > 16000) { throw new Error(strings.ThemeImportLimit); }
            const text = await new Promise<string>((resolve, reject) => {
              const reader = new FileReader(); reader.onload = () => resolve(String(reader.result));
              reader.onerror = () => reject(new Error(strings.ThemeImportReadError)); reader.readAsText(file);
            });
            const imported = importTheme(text);
            if (this.mounted && generation === this.generation) { this.setState({ imported, acknowledged: false }); }
          });
        }} />
      {state.imported && <div><h4>{strings.ThemeImportPreview}</h4><pre>{exportTheme(state.imported)}</pre>
        {button(strings.ThemeImportCopy, 'Add', () => {
          const next = clone(catalog), imported = clone(state.imported); imported.id = newId(); imported.revision = 0;
          next.themes.push(imported); next.activeThemeId = imported.id; this.edit({ catalog: next, imported: undefined });
        }, disabled || catalog.themes.length >= 50)}
        {button(strings.ThemeImportReplace, 'Save', () => {
          const next = clone(catalog), before = next.themes.filter(value => value.id === state.imported.id)[0];
          const imported = clone(state.imported); imported.revision = before.revision;
          next.themes = next.themes.map(value => value.id === imported.id ? imported : value);
          next.activeThemeId = imported.id; this.edit({ catalog: next, imported: undefined });
        }, disabled || !catalog.themes.some(value => value.id === state.imported.id))}
        <p>{strings.ThemeImportSaveHelp}</p>
      </div>}
    </section>;
  }
}

import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, RunReport } from '../SharePointStore';
import { TargetContext, WebIdentity } from '../deploymentTargets';
import { SolutionPackage } from '../solutionPackage';
import { ContentTransferPanel } from './ContentTransferPanel';
import { MigrationPanel } from './MigrationPanel';

export interface ContentWorkspaceProps {
  store: SharePointStore; stored: StoredSolution; targets: TargetContext[]; disabled: boolean; busy: boolean; dirty: boolean; buttonDisplayMode: string;
  execute(action: () => Promise<void>): Promise<void>; reload(): Promise<void>;
  download(name: string, bytes: Uint8Array): void; progress(report: RunReport): void; reviewIssues(value: SolutionPackage): void;
}
export interface ContentWorkspaceState { mode: 'selected' | 'migration'; selected: string; store?: SharePointStore; stored?: StoredSolution; error: string; }
export function sameContentWeb(left: WebIdentity, right: WebIdentity): boolean {
  return left.siteId.toLowerCase() === right.siteId.toLowerCase() && left.webId.toLowerCase() === right.webId.toLowerCase() ||
    left.url.replace(/\/$/, '').toLowerCase() === right.url.replace(/\/$/, '').toLowerCase();
}
export class ContentTransferWorkspace extends React.Component<ContentWorkspaceProps, ContentWorkspaceState> {
  private sequence: number = 0;
  private mounted: boolean = false;
  public constructor(props: ContentWorkspaceProps) { super(props); this.state = { mode: 'selected', selected: '', error: '' }; }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; this.sequence++; }
  public componentWillReceiveProps(next: ContentWorkspaceProps): void {
    if (next.stored.definition.id !== this.props.stored.definition.id || next.stored.draftEtag !== this.props.stored.draftEtag ||
        next.stored.currentRelease !== this.props.stored.currentRelease || next.store.webUrl !== this.props.store.webUrl ||
        JSON.stringify(next.targets) !== JSON.stringify(this.props.targets)) {
      this.sequence++; this.setState({ selected: '', store: undefined, stored: undefined, error: '' });
    }
  }
  private async choose(id: string): Promise<void> {
    const request = ++this.sequence;
    this.setState({ selected: '', store: undefined, stored: undefined, error: '' });
    if (!id) { return; }
    await this.props.execute(async () => {
      try {
        const context = this.props.targets.filter(target => target.id === id)[0];
        if (!context) { throw new Error(strings.ContentChooseDestination); }
        if (this.state.mode === 'selected' && this.sources().some(source => sameContentWeb(source, context.destination))) {
          throw new Error(strings.ContentSameSource);
        }
        const store = await this.props.store.forTarget(context);
        const stored = await store.load(this.props.stored.rowId);
        if (stored.currentRelease !== this.props.stored.currentRelease || stored.draftEtag !== this.props.stored.draftEtag || stored.runId) {
          throw new Error(strings.TargetsBatchStale);
        }
        if (this.mounted && request === this.sequence) { this.setState({ selected: id, store, stored }); }
      } catch (error) {
        console.error('[ContentTransferWorkspace]', error);
        if (this.mounted && request === this.sequence) { this.setState({ error: error.message || String(error) }); }
        throw error;
      }
    });
  }
  private sources(): WebIdentity[] {
    return this.props.stored.definition.resources.filter(resource => resource.includeData && !!resource.contentSource)
      .map(resource => ({ url: resource.contentSource.webUrl, siteId: resource.contentSource.siteId, webId: resource.contentSource.webId }));
  }
  public render(): JSX.Element {
    const store = this.state.store || this.props.store;
    const stored = this.state.stored || this.props.stored;
    const sources = this.sources();
    const selected = !!this.state.selected;
    return <section><h2>{strings.ContentTransferWorkspace}</h2><p>{strings.ContentWorkspaceHelp}</p>
      <label className="sim-input">{strings.ContentTransferMode}<select value={this.state.mode} disabled={this.props.busy}
        onChange={event => { this.sequence++; this.setState({ mode: event.currentTarget.value === 'migration' ? 'migration' : 'selected',
          selected: '', store: undefined, stored: undefined, error: '' }); }}>
        <option value="selected" aria-selected={this.state.mode === 'selected'}>{strings.ContentSelectedMode}</option>
        <option value="migration" aria-selected={this.state.mode === 'migration'}>{strings.ContentMigrationMode}</option>
      </select></label>
      <p><strong>{strings.ContentSourceLabel}: </strong>{this.state.mode === 'selected' ?
        sources.map(source => source.url).filter((url, index, urls) => urls.indexOf(url) === index).join(', ') || strings.ContentNoSource :
        this.props.store.webUrl}</p>
      <label className="sim-input">{strings.ContentChooseDestination}<select value={this.state.selected} disabled={this.props.busy || this.props.disabled}
        onChange={event => this.choose(event.currentTarget.value)}>
        <option value="" aria-selected={!this.state.selected}>{strings.ContentChooseDestination}</option>
        {this.props.targets.map(target => {
          const same = this.state.mode === 'selected' && sources.some(source => sameContentWeb(source, target.destination));
          return <option key={target.id} value={target.id} disabled={same} aria-selected={this.state.selected === target.id}>
            {target.label} | {target.environment} | {target.destination.url}{same ? ' - ' + strings.ContentSameSource : ''}
          </option>;
        })}
      </select></label>
      {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
      {!selected && <p className="sim-note">{strings.ContentDestinationRequiredHelp}</p>}
      {this.state.mode === 'selected' ? <ContentTransferPanel key={'selected:' + this.state.selected} store={store} stored={stored}
        destinationSelected={selected} disabled={this.props.disabled} busy={this.props.busy} buttonDisplayMode={this.props.buttonDisplayMode}
        execute={this.props.execute} download={this.props.download} progress={this.props.progress}
        reload={async () => {
          if (this.state.store) { this.setState({ stored: await this.state.store.load(this.props.stored.rowId) }); }
          await this.props.reload();
        }} /> :
        <MigrationPanel key={'migration:' + this.state.selected} store={store} stored={stored} captureStore={this.props.store}
          captureStored={this.props.stored} destinationSelected={selected} disabled={this.props.disabled} busy={this.props.busy} dirty={this.props.dirty}
          buttonDisplayMode={this.props.buttonDisplayMode} execute={this.props.execute} download={this.props.download}
          progress={this.props.progress} reviewIssues={this.props.reviewIssues} reload={this.props.reload} />}
    </section>;
  }
}

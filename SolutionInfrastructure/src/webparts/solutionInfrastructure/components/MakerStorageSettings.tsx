import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore } from '../SharePointStore';
import { SharedMakerStorage } from '../SharedMakerStorage';
import { SharedMakerStoragePanel, SharedMakerStorageLabels } from './SharedMakerStoragePanel';

export interface IMakerStorageSettingsProps {
  store: SharePointStore; disabled: boolean; execute: (action: () => Promise<void>) => Promise<void>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IMakerStorageSettingsState {
  url: string; etag: string; registered: boolean; storage?: SharedMakerStorage; error: string; status: string;
}
export class MakerStorageSettings extends React.Component<IMakerStorageSettingsProps, IMakerStorageSettingsState> {
  private mounted: boolean = false;
  public constructor(props: IMakerStorageSettingsProps) {
    super(props);
    this.state = { url: props.store.storageWebUrl, etag: '', registered: false, error: '', status: '' };
  }
  public componentDidMount(): void {
    this.mounted = true;
    this.reload().catch(error => {
      console.error('[MakerStorageSettings] Load failed.', error);
      if (this.mounted) { this.setState({ error: error.message || String(error) }); }
    });
  }
  public componentWillUnmount(): void { this.mounted = false; }
  private async reload(): Promise<void> {
    const record = await this.props.store.sharedMakerSettings();
    const storage = record.value ? await this.props.store.sharedMakerStorage() : undefined;
    if (this.mounted) { this.setState({ etag: record.etag, registered: !!record.value,
      url: record.value ? record.value.storage.url : this.props.store.storageWebUrl, storage }); }
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      if (this.mounted) { this.setState({ error: '', status: '' }); }
      try { await action(); } catch (error) {
        console.error('[MakerStorageSettings]', error);
        if (this.mounted) { this.setState({ error: error.message || String(error) }); }
        throw error;
      }
    });
  }
  public render(): JSX.Element {
    const button = this.props.renderButton, state = this.state;
    const labels: SharedMakerStorageLabels = {
      title: strings.SharedMakerTitle, help: strings.SharedMakerHelp, destination: strings.SharedMakerWeb,
      check: strings.SharedMakerCheck, review: strings.SharedMakerReviewSetup, apply: strings.SharedMakerApplySetup,
      ready: strings.SharedMakerReady, missing: strings.SharedMakerMissing, acknowledge: strings.SharedMakerAcknowledge,
      reviewed: strings.SharedMakerReviewed, applied: strings.SharedMakerApplied
    };
    return <section className="sim-manager" style={{ padding: 0 }} aria-label={strings.MakerSettingsTitle}>
      <h3>{strings.MakerSettingsTitle}</h3><p>{strings.MakerSettingsHelp}</p>
      {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      <label className="sim-input">{strings.SharedMakerWeb}<input value={state.url}
        disabled={this.props.disabled || state.registered} onChange={event => this.setState({ url: event.currentTarget.value, storage: undefined })} /></label>
      <div className="sim-toolbar">
        {button(strings.MakerSettingsReviewLocation, 'Search', () => this.run(async () => {
          const storage = await this.props.store.sharedMakerCandidate(state.url);
          if (this.mounted) { this.setState({ storage }); }
        }), this.props.disabled || !state.url.trim())}
        {button(strings.MakerSettingsRegister, 'Save', () => this.run(async () => {
          await this.props.store.saveSharedMakerSettings(state.storage.webUrl, state.etag);
          await this.reload();
          if (this.mounted) { this.setState({ status: strings.MakerSettingsRegistered }); }
        }), this.props.disabled || !state.storage || state.registered)}
        {button(strings.MakerSettingsReload, 'Refresh', () => this.run(() => this.reload()), this.props.disabled)}
      </div>
      {state.storage && <SharedMakerStoragePanel storage={state.storage} disabled={this.props.disabled} labels={labels}
        execute={this.props.execute} renderButton={button} />}
    </section>;
  }
}

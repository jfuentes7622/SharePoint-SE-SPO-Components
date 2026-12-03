import * as React from 'react';
import { SharedMakerStorage, SharedMakerSetupReview } from '../SharedMakerStorage';

export interface SharedMakerStorageLabels {
  title: string; help: string; destination: string; check: string; review: string; apply: string;
  ready: string; missing: string; acknowledge: string; reviewed: string; applied: string;
}
export const sharedMakerStorageLabels: SharedMakerStorageLabels = {
  title: 'Shared Maker Storage',
  help: 'Create or repair the shared storage once. Root access is administrative only; review each solution and native destination audience separately.',
  destination: 'Maker Storage Web', check: 'Check Storage', review: 'Review Storage Setup',
  apply: 'Apply Reviewed Setup', ready: 'Shared Maker storage schema and administrative root access are verified.',
  missing: 'One or more shared Maker lists are missing.', acknowledge: 'I reviewed the exact storage and access changes.',
  reviewed: 'Reviewed Setup', applied: 'Reviewed shared Maker storage setup completed.'
};
export interface ISharedMakerStoragePanelProps {
  storage: SharedMakerStorage; disabled: boolean; enableDiagnostics?: boolean;
  labels?: SharedMakerStorageLabels;
  execute: (action: () => Promise<void>) => Promise<void>;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface ISharedMakerStoragePanelState {
  review?: SharedMakerSetupReview; acknowledged: boolean; status: string; error: string;
}
export class SharedMakerStoragePanel extends React.Component<ISharedMakerStoragePanelProps, ISharedMakerStoragePanelState> {
  private mounted: boolean = false;
  private revision: number = 0;
  public constructor(props: ISharedMakerStoragePanelProps) {
    super(props); this.state = { acknowledged: false, status: '', error: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.refresh(); }
  public componentWillUnmount(): void { this.mounted = false; this.revision++; }
  public componentWillReceiveProps(next: ISharedMakerStoragePanelProps): void {
    if (next.storage !== this.props.storage) {
      this.revision++; this.setState({ review: undefined, acknowledged: false, status: '', error: '' });
      this.refresh(next.storage, next.labels || sharedMakerStorageLabels);
    }
  }
  private refresh(storage: SharedMakerStorage = this.props.storage,
    labels: SharedMakerStorageLabels = this.props.labels || sharedMakerStorageLabels): void {
    const revision = this.revision;
    storage.status().then(status => {
      if (this.mounted && revision === this.revision) {
        this.setState({ status: status.ready ? labels.ready : labels.missing, error: '' });
      }
    }).catch(error => {
      console.error('[SharedMakerStoragePanel]', error);
      if (this.mounted && revision === this.revision) { this.setState({ error: error.message || String(error), status: '' }); }
    });
  }
  private run(action: (storage: SharedMakerStorage, current: () => boolean) => Promise<void>): void {
    const storage = this.props.storage, revision = this.revision;
    const current = (): boolean => this.mounted && revision === this.revision;
    this.props.execute(async () => {
      try {
        if (current()) { this.setState({ error: '', status: '' }); }
        await action(storage, current);
      } catch (error) {
        console.error('[SharedMakerStoragePanel]', error);
        if (current()) { this.setState({ error: error.message || String(error), review: undefined, acknowledged: false }); }
        throw error;
      }
    });
  }
  public render(): JSX.Element {
    const labels = this.props.labels || sharedMakerStorageLabels, button = this.props.renderButton, state = this.state;
    return <section><h3>{labels.title}</h3><p>{labels.help}</p>
      <p><strong>{labels.destination}: </strong>{this.props.storage.webUrl}</p>
      <ul>{[this.props.storage.configurationsTitle, this.props.storage.metadataTitle, this.props.storage.themesTitle]
        .map(title => <li key={title}><code>{title}</code></li>)}</ul>
      {!!state.error && <p className="sim-error" role="alert">{state.error}</p>}
      {!!state.status && <p role="status">{state.status}</p>}
      <div className="sim-toolbar">
        {button(labels.check, 'Refresh', () => this.refresh(), this.props.disabled)}
        {button(labels.review, 'Permissions', () => this.run(async (storage, current) => {
          const review = await storage.reviewSetup();
          if (current()) { this.setState({ review, acknowledged: false }); }
        }), this.props.disabled)}
      </div>
      {state.review && <div>
        <h4>{labels.reviewed}</h4>
        <pre style={{ maxHeight: 300, overflow: 'auto' }}>{JSON.stringify(state.review, undefined, 2)}</pre>
        <label className="sim-check"><input type="checkbox" checked={state.acknowledged}
          aria-checked={state.acknowledged} disabled={this.props.disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{labels.acknowledge}</label>
        {button(labels.apply, 'CheckMark', () => this.run(async (storage, current) => {
          await storage.applySetup(state.review);
          if (current()) { this.setState({ review: undefined, acknowledged: false, status: labels.applied }); }
        }), this.props.disabled || !state.acknowledged)}
      </div>}
    </section>;
  }
}

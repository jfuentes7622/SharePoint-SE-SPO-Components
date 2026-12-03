import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution, RunReport } from '../SharePointStore';
import { SolutionDocument, assetExtensions, maxDocumentBytes, solutionAssets } from '../engine';
import { AssetDeploymentPlan, solutionAssetFolder } from '../solutionAssets';
import { pageAssetTarget } from '../pagePortability';
import { canPreviewAsset } from './AssetPreview';
import { ManagerModal } from './ManagerDialog';

export interface IAssetsPanelProps {
  store: SharePointStore; stored?: StoredSolution; disabled: boolean; nativeReady: boolean;
  execute: (action: () => Promise<void>) => Promise<void>;
  onSaved: (stored: StoredSolution, status: string) => Promise<void>;
  onProgress: (report: RunReport) => void;
  readBytes: (file: File, maximum: number) => Promise<Uint8Array>;
  download: (name: string, bytes: Uint8Array) => void;
  onPreview: (document: SolutionDocument) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IAssetsPanelState { source: string; review?: AssetDeploymentPlan; acknowledged: boolean; error: string; }
export function AssetReviewSummary(props: { plan: AssetDeploymentPlan }): JSX.Element {
  const plan = props.plan;
  return <section aria-label={strings.AssetValidationTitle}><h3>{strings.AssetValidationTitle}</h3>
    <p>{strings.AssetChecksScope}</p>
    <p>{plan.target || strings.AssetDestinationUnselected} | {plan.solution.name} | {plan.solution.releaseId || strings.AssetDraftLabel}</p>
    <p><strong>{strings.AssetDestinationFolder}: </strong><code>{plan.folder}</code></p>
    {plan.folderObservation && <p className={plan.folderObservation.state === 'conflict' ? 'sim-error' : 'sim-note'}>
      {plan.folderObservation.reason}</p>}
    {!!plan.blockers.length && <ul className="sim-error">{plan.blockers.map((value, index) => <li key={index}>{value}</li>)}</ul>}
    {!!plan.warnings.length && <ul className="sim-warning">{plan.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>}
    {!plan.assets.length && <p role="status">{strings.VisualFixNoPublishedAssets}</p>}
    {!!plan.assets.length && !plan.blockers.length && plan.assets.every(asset => asset.exists) &&
      <p role="status">{strings.VisualFixAssetsPresent}</p>}
    {!!plan.assets.length && !plan.blockers.length && plan.assets.some(asset => !asset.exists) &&
      <p role="status">{strings.VisualFixAssetsPending}</p>}
    {!!plan.assets.length && <div className="sim-table-scroll"><table><thead><tr><th>{strings.DocumentName}</th>
      <th>{strings.AssetStoredContent}</th><th>{strings.AssetDestinationUrl}</th><th>{strings.AssetDeploymentStatus}</th></tr></thead>
      <tbody>{plan.assets.map(asset => <tr key={asset.document.id} className={asset.state === 'conflict' ? 'sim-asset-alert' :
        asset.state === 'not verified' || !asset.state && !asset.exists ? 'sim-asset-warning' : ''}>
        <td>{asset.document.name}</td><td>{asset.sourceState === 'saved' ? strings.AssetSavedVerified :
          asset.sourceState === 'pending' ? strings.AssetPendingVerified : strings.AssetSourceNotVerified}</td><td><code>{asset.url}</code></td>
        <td><strong>{asset.state === 'conflict' ? strings.AssetConflict :
          asset.state === 'verified' || !asset.state && asset.exists ? strings.AssetAlreadyPresent : strings.AssetNotVerified}</strong>
          <p>{asset.reason}</p></td>
      </tr>)}</tbody></table></div>}
  </section>;
}
export class AssetsPanel extends React.Component<IAssetsPanelProps, IAssetsPanelState> {
  private upload: HTMLInputElement;
  public constructor(props: IAssetsPanelProps) {
    super(props); this.state = { source: '', acknowledged: false, error: '' };
  }
  public componentWillReceiveProps(next: IAssetsPanelProps): void {
    if (next.store !== this.props.store || next.stored !== this.props.stored) {
      this.setState({ review: undefined, acknowledged: false, error: '' });
    }
  }
  private run(action: () => Promise<void>): void {
    this.props.execute(async () => {
      this.setState({ error: '' });
      try { await action(); } catch (error) {
        this.setState({ error: error.message || String(error), review: undefined, acknowledged: false }); throw error;
      }
    });
  }
  public render(): JSX.Element {
    const stored = this.props.stored;
    if (!stored) { return <section><h2>{strings.Assets}</h2><p>{strings.SaveBeforeDocuments}</p></section>; }
    const assets = solutionAssets(stored.definition);
    const disabled = this.props.disabled || !this.props.store.documentsReady;
    const nativeDisabled = disabled || !this.props.nativeReady || !this.props.store.environmentReady;
    const review = this.state.review;
    const draftAdditions = review ? assets.filter(asset => !review.assets.some(value =>
      value.document.id === asset.id && value.document.sha256 === asset.sha256)) : [];
    return <section><h2>{strings.Assets}</h2><p>{strings.AssetsHelp}</p>
      <p><strong>{strings.AssetDestinationFolder}: </strong><code>{solutionAssetFolder(stored.definition, this.props.store.webUrl)}</code></p>
      <p>{strings.AssetDestination}: {this.props.store.targetContext ? this.props.store.targetContext.label + ' | ' : ''}
        {this.props.store.webUrl} | {this.props.store.environment || strings.EnvironmentUnset}</p>
      {!this.props.nativeReady && <p className="sim-warning">{strings.AssetSelectDestination}</p>}
      {!this.props.store.environmentReady && <p className="sim-warning">{strings.AssetEnvironmentRequired}</p>}
      {this.props.disabled && <p className="sim-note">{strings.SaveBeforeDocuments}</p>}
      {!this.props.store.documentsReady && <p className="sim-warning">{strings.DocumentsSetup}</p>}
      {!stored.currentRelease && <p className="sim-note">{strings.VisualFixAssetsPublishFirst}</p>}
      {this.state.error && <p role="alert" className="sim-error">{this.state.error}</p>}
      <div className="sim-toolbar">{this.props.renderButton(strings.UploadAsset, 'Upload', () => this.upload.click(), nativeDisabled)}</div>
      <input type="file" hidden={true} aria-label={strings.UploadAsset} accept={assetExtensions.map(value => '.' + value).join(',')}
        disabled={nativeDisabled} ref={element => this.upload = element} onChange={event => {
          const file = event.currentTarget.files && event.currentTarget.files[0]; event.currentTarget.value = '';
          if (file) { this.run(async () => {
            const bytes = await this.props.readBytes(file, maxDocumentBytes);
            await this.props.onSaved(await this.props.store.uploadDocument(stored, file.name, bytes, 'Solution Asset', '', '', true), strings.AssetSaved);
          }); }
        }} />
      <div className="sim-grid"><label className="sim-input">{strings.AssetSourceUrl}<input type="text" value={this.state.source}
        disabled={nativeDisabled} onChange={event => this.setState({ source: event.currentTarget.value })} /></label></div>
      <div className="sim-toolbar">{this.props.renderButton(strings.CaptureAsset, 'Download', () => this.run(async () => {
        await this.props.onSaved(await this.props.store.captureAsset(stored, this.state.source), strings.AssetSaved);
        this.setState({ source: '' });
      }), nativeDisabled || !this.state.source.trim())}</div>
      {!assets.length && <p>{strings.NoAssets}</p>}
      {!!assets.length && <div className="sim-table-scroll"><table><thead><tr><th>{strings.DocumentName}</th>
        <th>{strings.AssetDestinationUrl}</th><th>{strings.DocumentDetails}</th><th>{strings.DocumentActions}</th></tr></thead>
        <tbody>{assets.map(asset => <tr key={asset.id}><td>
          {canPreviewAsset(asset) ? <button type="button" className="gc-command-button sim-asset-preview-link" title={strings.AssetPreviewTitle + ': ' + asset.name}
            aria-label={strings.AssetPreviewTitle + ': ' + asset.name} disabled={disabled} onClick={() => this.props.onPreview(asset)}>
            {asset.name}
          </button> : disabled ? asset.name : <a href={this.props.store.documentUrl(asset)} target="_blank" rel="noopener noreferrer"
            title={strings.AssetOpenInBrowser}>{asset.name}</a>}
        </td>
          <td><code>{pageAssetTarget(stored.definition, asset, this.props.store.webUrl)}</code></td>
          <td>{asset.description}<p>{asset.size} bytes | SHA256: <code>{asset.sha256}</code></p></td>
          <td><div className="sim-toolbar">
            {this.props.renderButton(strings.DownloadDocument, 'Download', () => this.run(async () =>
              this.props.download(asset.name, await this.props.store.documentContent(stored.definition.id, asset))), disabled)}
            {this.props.renderButton(strings.AssetRemove, 'Cancel', () => this.run(async () =>
              this.props.onSaved(await this.props.store.removeDocument(stored, asset.id), strings.DocumentRemoved)), disabled)}
          </div></td></tr>)}</tbody></table></div>}
      <p>{strings.AssetRemovalHelp}</p>
      <div className="sim-toolbar">{this.props.renderButton(strings.ReviewAssets, 'Search', () => this.run(async () => {
        const next = await this.props.store.reviewAssets(stored);
        this.setState({ review: next, acknowledged: false });
      }), nativeDisabled || !stored.currentRelease)}</div>
      {review && <ManagerModal title={strings.AssetDeploymentReview} help={strings.AssetChecksScope}
        className="sim-asset-review" onClose={() => this.setState({ review: undefined, acknowledged: false })}>
        <div className="sim-dialog-body">
        <AssetReviewSummary plan={review} />
        {!!draftAdditions.length && <p className="sim-note">{strings.VisualFixAssetsDraftOnly}: {draftAdditions.map(asset => asset.name).join(', ')}</p>}
        <label className="sim-check"><input type="checkbox" checked={this.state.acknowledged} aria-checked={this.state.acknowledged} disabled={disabled}
          onChange={event => this.setState({ acknowledged: event.currentTarget.checked })} />{strings.AssetAcknowledge}</label>
        <div className="sim-toolbar">{this.props.renderButton(strings.DeployAssets, 'Upload', () => this.run(async () => {
          await this.props.store.deployAssets(stored, review, review.solution.name, this.props.onProgress);
          await this.props.onSaved(await this.props.store.load(stored.rowId), strings.AssetsDeployed);
        }), nativeDisabled || !this.state.acknowledged || !!review.blockers.length || !review.assets.some(asset => !asset.exists))}</div>
        </div>
      </ManagerModal>}
    </section>;
  }
}

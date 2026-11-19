import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionDocument, documentExtension } from '../engine';
import { verifyDocumentContent } from '../solutionPackage';
import { decodeAssetText } from '../solutionAssets';
import { ManagerModal } from './ManagerDialog';

export interface IAssetPreviewProps {
  document: SolutionDocument; contextKey: string; useSiteTheme?: boolean; returnFocus?: HTMLElement;
  load: () => Promise<Uint8Array>; download: (name: string, bytes: Uint8Array) => void; onClose: () => void;
  buttonDisplayMode: string;
}
export interface IAssetPreviewState { loading: boolean; text?: string; image?: string; notice: string; error: string; }
const imageTypes: { [extension: string]: string } = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', ico: 'image/x-icon'
};
const sourceExtensions: string[] = ['txt', 'html', 'htm', 'css', 'json', 'xml', 'svg'];
export function canPreviewAsset(document: SolutionDocument): boolean {
  const extension = documentExtension(document.name);
  return !!imageTypes[extension] || sourceExtensions.indexOf(extension) >= 0;
}
export class AssetPreview extends React.Component<IAssetPreviewProps, IAssetPreviewState> {
  private mounted: boolean = false;
  private request: number = 0;
  private bytes: Uint8Array;
  private imageUrl: string;
  public constructor(props: IAssetPreviewProps) {
    super(props); this.state = { loading: true, notice: '', error: '' };
  }
  public componentDidMount(): void { this.mounted = true; this.load(); }
  public componentWillReceiveProps(next: IAssetPreviewProps): void {
    if (next.contextKey !== this.props.contextKey || next.document.contentId !== this.props.document.contentId ||
        next.document.sha256 !== this.props.document.sha256) { this.request++; this.bytes = undefined; this.releaseImage(); }
  }
  public componentDidUpdate(previous: IAssetPreviewProps): void {
    if (previous.contextKey !== this.props.contextKey || previous.document.contentId !== this.props.document.contentId ||
        previous.document.sha256 !== this.props.document.sha256) { this.load(); }
  }
  public componentWillUnmount(): void { this.mounted = false; this.request++; this.bytes = undefined; this.releaseImage(); }
  private releaseImage(): void {
    if (this.imageUrl) { URL.revokeObjectURL(this.imageUrl); this.imageUrl = undefined; }
  }
  private async load(): Promise<void> {
    const request = ++this.request; const document = this.props.document;
    this.bytes = undefined; this.releaseImage();
    this.setState({ loading: true, text: undefined, image: undefined, notice: '', error: '' });
    try {
      const bytes = await this.props.load();
      if (!this.mounted || request !== this.request) { return; }
      verifyDocumentContent(document, bytes); this.bytes = bytes;
      const extension = documentExtension(document.name);
      if (imageTypes[extension]) {
        this.imageUrl = URL.createObjectURL(new Blob([bytes], { type: imageTypes[extension] }));
        this.setState({ image: this.imageUrl });
      } else if (sourceExtensions.indexOf(extension) >= 0) {
        if (bytes.length > 1000000) {
          this.setState({ notice: strings.AssetPreviewTextLimit });
        } else {
          let text: string;
          try { text = decodeAssetText(bytes); } catch (error) { throw new Error(strings.AssetPreviewEncoding); }
          this.setState({ text });
        }
      } else { this.setState({ notice: strings.AssetPreviewUnsupported }); }
    } catch (error) {
      console.error('[AssetPreview] Preview could not be loaded.', error);
      if (this.mounted && request === this.request) { this.setState({ error: error.message || String(error) }); }
    } finally { if (this.mounted && request === this.request) { this.setState({ loading: false }); } }
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} onClick={action} disabled={disabled}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  public render(): JSX.Element {
    return <ManagerModal title={strings.AssetPreviewTitle + ': ' + this.props.document.name}
      help={strings.AssetPreviewHelp} className="sim-asset-preview" useSiteTheme={this.props.useSiteTheme}
      returnFocus={this.props.returnFocus} onClose={this.props.onClose}>
      <div className="sim-dialog-body" aria-busy={this.state.loading}>
        {this.state.loading && <p role="status">{strings.Working}</p>}
        {this.state.error && <p role="alert" className="sim-error">{this.state.error}</p>}
        {this.state.notice && <p role="status" className="sim-warning">{this.state.notice}</p>}
        {this.state.image && <img className="sim-asset-preview-image" src={this.state.image} alt={this.props.document.name}
          onError={() => {
            console.error('[AssetPreview] The browser could not display the verified image.');
            this.releaseImage(); this.setState({ image: undefined, error: strings.AssetPreviewImageError });
          }} />}
        {this.state.text !== undefined && <pre className="sim-asset-preview-source" tabIndex={0} aria-label={strings.AssetPreviewSource}>{this.state.text}</pre>}
      </div>
      <footer className="sim-toolbar">
        {this.button(strings.DownloadDocument, 'Download', () => this.props.download(this.props.document.name, this.bytes), this.state.loading || !this.bytes)}
        {this.button(strings.AssetPreviewClose, 'Cancel', this.props.onClose)}
      </footer>
    </ManagerModal>;
  }
}

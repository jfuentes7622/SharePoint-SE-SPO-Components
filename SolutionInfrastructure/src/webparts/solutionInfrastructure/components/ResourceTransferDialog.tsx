import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { dialogCloseButton } from './ManagerDialog';
import { SolutionDefinition, ResourceDefinition, clone, newId, resourceTitle, suggestedResourceCopyName, suggestedResourceUrl } from '../engine';

export interface IResourceTransferDialogProps {
  solution: SolutionDefinition; source: ResourceDefinition; conflict: boolean; disabled: boolean;
  warnings?: string[];
  systemColumns?: string[];
  onApply: (action: 'update' | 'copy', name?: string, url?: string) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IResourceTransferDialogState { copying: boolean; name: string; url: string; error: string; }

export class ResourceTransferDialog extends React.Component<IResourceTransferDialogProps, IResourceTransferDialogState> {
  private readonly id: string = 'sim-resource-transfer-' + newId();
  private dialog: HTMLDivElement;
  public constructor(props: IResourceTransferDialogProps) {
    super(props);
    const name = suggestedResourceCopyName(props.solution, props.source, strings.ResourceCopySuffix);
    this.state = { copying: !props.conflict, name, url: this.suggestedUrl(name), error: '' };
  }
  public componentDidMount(): void { this.dialog.focus(); }
  private suggestedUrl(name: string): string {
    const resource = clone(this.props.source); resource.name = name;
    delete resource.titleOverride;
    return suggestedResourceUrl(this.props.solution, resource);
  }
  private apply(action: 'update' | 'copy'): void {
    try {
      if (this.props.disabled) { throw new Error(strings.ResourceTransferLocked); }
      this.props.onApply(action, this.state.name, this.state.url);
    } catch (error) {
      console.error('[ResourceTransferDialog] ' + error.message);
      this.setState({ error: error.message });
    }
  }
  private button(label: string, icon: string, action: () => void): JSX.Element {
    return this.props.renderButton(label, icon, action, this.props.disabled);
  }
  private keyDown(event: React.KeyboardEvent<HTMLDivElement>): void {
    if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); this.props.onCancel(); return; }
    if (event.key !== 'Tab') { return; }
    const nodes = this.dialog.querySelectorAll('button:not([disabled]), input:not([disabled])');
    const controls: HTMLElement[] = [];
    for (let index = 0; index < nodes.length; index++) {
      const node = nodes[index] as HTMLElement;
      if (node.getClientRects().length) { controls.push(node); }
    }
    if (!controls.length) { event.preventDefault(); this.dialog.focus(); return; }
    const first = controls[0]; const last = controls[controls.length - 1];
    if (event.shiftKey && (document.activeElement === first || document.activeElement === this.dialog)) {
      event.preventDefault(); last.focus();
    } else if (!event.shiftKey && (document.activeElement === last || document.activeElement === this.dialog)) {
      event.preventDefault(); first.focus();
    }
  }
  public render(): JSX.Element {
    const preview = clone(this.props.source); preview.name = this.state.name;
    delete preview.titleOverride;
    const existing = this.props.solution.resources.filter(resource => resource.id === this.props.source.id)[0];
    return <div className="sim-view-backdrop">
      <div className="sim-view-dialog sim-resource-transfer" role="dialog" aria-modal="true" tabIndex={-1}
        aria-labelledby={this.id + '-title'} aria-describedby={this.id + '-help'}
        ref={dialog => this.dialog = dialog} onKeyDown={event => this.keyDown(event)}>
        <header className="sim-dialog-header"><h2 id={this.id + '-title'}>{this.state.copying ? strings.ResourceCreateCopy : strings.ResourceImportConflict}</h2>
          {dialogCloseButton(this.props.onCancel)}</header>
        <p id={this.id + '-help'}>{this.state.copying ? strings.ResourceCopyHelp : strings.ResourceConflictHelp}</p>
        {this.state.copying && <p className="sim-note">{strings.ResourceCopyLimitations}</p>}
        {!!(this.props.systemColumns || []).length && <details>
          <summary>{strings.ResourceCaptureTechnicalDetails}</summary>
          <p>{strings.ResourceSystemColumnsHelp}</p>
          <p>{this.props.systemColumns.join(', ')}</p>
        </details>}
        {!!(this.props.warnings || []).length && <ul className="sim-warning">
          {this.props.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>}
        {!this.state.copying && existing && <p><strong>{strings.ResourceExistingDefinition}: </strong>{resourceTitle(this.props.solution, existing)}</p>}
        {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        {this.state.copying && <div className="sim-view-settings">
          <label className="sim-input">{strings.ResourceCopyName}<input type="text" maxLength={100} value={this.state.name}
            disabled={this.props.disabled} onChange={event => {
              const name = event.currentTarget.value;
              this.setState({ name, url: this.state.url === this.suggestedUrl(this.state.name) ? this.suggestedUrl(name) : this.state.url, error: '' });
            }} /></label>
          <label className="sim-input">{strings.ResourceCopyUrl}<input type="text" maxLength={106} value={this.state.url}
            disabled={this.props.disabled} onChange={event => this.setState({ url: event.currentTarget.value, error: '' })} /></label>
          <p><strong>{strings.ResourceCopyPreview}: </strong>{resourceTitle(this.props.solution, preview)}</p>
        </div>}
        <footer className="sim-toolbar">
          {!this.state.copying && this.button(strings.ResourceUpdateExisting, 'Save', () => this.apply('update'))}
          {this.state.copying ? this.button(strings.ResourceCreateCopy, 'Copy', () => this.apply('copy')) :
            this.button(strings.ResourceCreateCopy, 'Copy', () => this.setState({ copying: true, error: '' }))}
          {this.props.conflict && this.state.copying && this.button(strings.ResourceBackToChoices, 'Back', () => this.setState({ copying: false, error: '' }))}
          {this.props.renderButton(strings.ViewCancel, 'Cancel', this.props.onCancel)}
        </footer>
      </div>
    </div>;
  }
}

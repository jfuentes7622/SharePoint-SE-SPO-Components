import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SharePointStore, StoredSolution } from '../SharePointStore';
import { ManagerModal } from './ManagerDialog';
import { ReporterDocumentPublisher } from './ReporterDocumentPublisher';

export interface IDocumentPropertiesEditorProps {
  store: SharePointStore; stored: StoredSolution; documentId: string; contextKey: string;
  buttonDisplayMode: string; disabled: boolean; useSiteTheme?: boolean;
  execute: (action: () => Promise<void>, title?: string) => Promise<void>;
  onSaved: (stored: StoredSolution) => void | Promise<void>; onClose: () => void;
  onOpenSettings?: () => void;
}
export function documentCategoryOptions(): { key: string; text: string }[] {
  return [
    { key: '', text: strings.DocumentCategoryNone },
    { key: 'Requirements', text: strings.DocumentCategoryRequirements },
    { key: 'Architecture and Design', text: strings.DocumentCategoryDesign },
    { key: 'Technical Specification', text: strings.DocumentCategorySpecification },
    { key: 'Configuration Guide', text: strings.DocumentCategoryConfiguration },
    { key: 'User Guide', text: strings.DocumentCategoryUserGuide },
    { key: 'Training', text: strings.DocumentCategoryTraining },
    { key: 'Meeting Notes', text: strings.DocumentCategoryMeetings },
    { key: 'Status Report', text: strings.DocumentCategoryStatus },
    { key: 'Lessons Learned', text: strings.DocumentCategoryLessons },
    { key: 'Other', text: strings.DocumentCategoryOther }
  ];
}
export interface IDocumentPropertiesEditorState { category: string; description: string; busy: boolean; error: string; }
export class DocumentPropertiesEditor extends React.Component<IDocumentPropertiesEditorProps, IDocumentPropertiesEditorState> {
  private mounted: boolean = false;
  private working: boolean = false;
  public constructor(props: IDocumentPropertiesEditorProps) {
    super(props);
    const document = (props.stored.definition.documents || []).filter(value => value.id === props.documentId)[0];
    this.state = { category: document ? document.category : '', description: document ? document.description : '', busy: false, error: '' };
  }
  public componentDidMount(): void { this.mounted = true; }
  public componentWillUnmount(): void { this.mounted = false; }
  private async save(): Promise<void> {
    if (this.working || this.props.disabled) { return; }
    this.working = true; this.setState({ busy: true, error: '' });
    const contextKey = this.props.contextKey;
    try {
      await this.props.execute(async () => {
        const saved = await this.props.store.updateDocumentProperties(this.props.stored, this.props.documentId,
          this.state.category, this.state.description);
        if (this.mounted && contextKey === this.props.contextKey) { await this.props.onSaved(saved); }
      }, strings.DocumentSavingProperties);
    } catch (error) {
      console.error('[DocumentPropertiesEditor]', error);
      if (this.mounted) { this.setState({ error: error.message || String(error) }); }
    } finally { this.working = false; if (this.mounted) { this.setState({ busy: false }); } }
  }
  private button(label: string, icon: string, action: () => void): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} disabled={this.props.disabled || this.state.busy} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>}
    </button>;
  }
  public render(): JSX.Element {
    const document = (this.props.stored.definition.documents || []).filter(value => value.id === this.props.documentId)[0];
    const disabled = this.props.disabled || this.state.busy;
    const categories = documentCategoryOptions();
    if (document && !categories.some(option => option.key === document.category)) {
      categories.push({ key: document.category, text: document.category });
    }
    const metadataDirty = !!document && (this.state.category !== document.category || this.state.description !== document.description);
    return <ManagerModal title={strings.DocumentEditProperties} help={strings.DocumentPropertiesHelp}
      className="sim-document-properties" useSiteTheme={this.props.useSiteTheme}
      onClose={() => { if (!this.working && !this.props.disabled) { this.props.onClose(); } }}>
      <div className="sim-dialog-body" aria-busy={this.state.busy}>
        <p><strong>{document ? document.name : ''}</strong></p>
        {!!this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <label className="sim-input">{strings.DocumentCategoryLabel}<select
          value={this.state.category} disabled={disabled} onChange={event => this.setState({ category: event.currentTarget.value })}>
          {categories.map(option => <option key={option.key} value={option.key} aria-selected={option.key === this.state.category}>{option.text}</option>)}
        </select></label>
        <label className="sim-input">{strings.Description}<textarea maxLength={1000} value={this.state.description} disabled={disabled}
          onChange={event => this.setState({ description: event.currentTarget.value })} /></label>
        <div className="sim-toolbar">
          {this.button(strings.DocumentPropertiesSave, 'Save', () => this.save())}
          {this.button(strings.ViewCancel, 'Cancel', this.props.onClose)}
        </div>
        <h3>{strings.DocumentVisibility}</h3>
        {metadataDirty && <p className="sim-warning" role="status">{strings.DocumentSaveBeforeVisibility}</p>}
        <ReporterDocumentPublisher store={this.props.store.issues.reporterDocuments} solutionId={this.props.stored.definition.id}
          contextKey={this.props.contextKey} documentId={this.props.documentId} buttonDisplayMode={this.props.buttonDisplayMode}
          disabled={disabled || metadataDirty} source={() => this.props.store.release(this.props.stored)}
          releaseAvailable={!!this.props.stored.currentRelease}
          onOpenSettings={this.props.onOpenSettings ? () => { this.props.onClose(); this.props.onOpenSettings(); } : undefined}
          content={(solutionId, revision) => this.props.store.documentContent(solutionId, revision)} execute={this.props.execute} />
      </div>
    </ManagerModal>;
  }
}

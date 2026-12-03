import * as React from 'react';
import * as ReactDOM from 'react-dom';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import {
  SolutionDefinition, ResourceDefinition, FieldDefinition, BuiltInColumnOverride, LiveField, Binding, ViewDefinition, Plan, blankSolution, blankResource, blankField,
  clone, equal, solutionNameMatches, fieldTypes, newId, parseSolution, parseResource, validateSolution, resourceTitle, resourceDataStructures, resourceExportDefinition, resourceExportFileName, suggestedResourceUrl, supportsTitleMetadata,
  suggestedFieldName, followsSuggestedFieldName, fieldInternalNameIssue, renameDraftFieldReferences, supportsUniqueValues, documentExtensions, maxDocumentBytes,
  DataSetDefinition, PageRegistration, dataFields, validateDataSets, copyResourceDefinition, PlanIssue, ColumnReplacement
} from '../engine';
import { SharePointStore, StoredSolution, HistoryEntry, RunReport, RunSummary, ResourcePickerEntry, Difference, PageBrowser, PageCreationPlan, ReleaseSummary, differences } from '../SharePointStore';
import { SolutionPackage, DocumentContent, exportPackage, importPackage, maxPackageBytes } from '../solutionPackage';
import { IssueEvidenceReview } from '../IssueStore';
import { IssueAttachmentContent } from '../issueEvidence';
import { PageDeploymentPlan, pageInventory, pageTarget } from '../pagePortability';
import { viewColumns, readViewQuery } from '../viewDesigner';
import { ViewDesigner } from './ViewDesigner';
import { DataDesigner } from './DataDesigner';
import { ResourceTransferDialog } from './ResourceTransferDialog';
import { SnapshotPublishedDialog } from './SnapshotPublishedDialog';
import { ManagerDialog, ManagerModal, dialogCloseButton } from './ManagerDialog';
import { exportRunReport, RunReportFormat } from '../runReportExport';
import { GlobalSettingsDialog } from './GlobalSettingsDialog';
import { SolutionHelpButton } from './SolutionHelpButton';
import { ReporterDocumentPublisher } from './ReporterDocumentPublisher';
import { DocumentPropertiesEditor, documentCategoryOptions } from './DocumentPropertiesEditor';
import { AssetsPanel, AssetReviewSummary } from './AssetsPanel';
import { PowerPlatformPanel } from './PowerPlatformPanel';
import { AssetPreview } from './AssetPreview';
import { AssetDeploymentPlan } from '../solutionAssets';
import { SolutionDocument, solutionAssets } from '../engine';
import { PageControlVersionTable } from './PageControlVersionTable';
import { ContentTransferWorkspace } from './ContentTransferWorkspace';
import { ManagedColumnsPanel } from './ManagedColumnsPanel';
import { InventoryPanel } from './InventoryPanel';
import { SolutionInventoryReader } from '../solutionInventoryReader';
import { DataImportDialog } from './DataImportDialog';
import { LibraryImportOptions, planLibraryImport, libraryPreviewFiles, materializeLibraryFiles, pruneSampleDocuments } from '../libraryData';
import { DataImportFile } from '../dataEngine';
import { ExistingListImportDialog } from './ExistingListImportDialog';
import { PortableSettingsPanel } from './PortableSettingsPanel';
import { PortableSettings } from '../portableSettings';
import { CompareResolutionDialog, ResolutionAction } from './CompareResolutionDialog';
import { CompareRow, ColumnCopyReview, ColumnRecreationReview, compareRows } from '../columnResolution';
import { pendingColumnResolution } from '../engine';
import { ColumnRecreationDialog } from './ColumnRecreationDialog';
import { ResourcePickerDialog } from './ResourcePickerDialog';
import { ResourceCaptureDialog } from './ResourceCaptureDialog';
import { CaptureRegistration, ResourceCaptureReview } from '../resourceCapture';
import { ManagerProgress } from '../SharePointStore';
import { SolutionExportDialog } from './SolutionExportDialog';
import { Pager, historyPageSize } from './Pager';
import { IssuesPanel } from './IssuesPanel';
import { OperationsHub } from './OperationsHub';
import { importIdentityChanges } from '../importReconciliation';
import { DeferredResolution, unresolvedPlanBlockers } from '../deferredApply';
import { SolutionSecurityReview } from '../SolutionSecurityStore';
import { SolutionSecurityPanel, SecurityPrivacyReview } from './SolutionSecurityPanel';
import { requiresSolutionSecurity } from '../solutionSecurity';
import { OperationsPackage, deploymentKinds } from '../operationsModel';
import { TargetContext, TargetReview, SharedDeploymentTarget, SharedTargetReview } from '../deploymentTargets';
import { DeploymentEnvironment } from '../engine';
import { TargetBatchPanel } from './TargetBatchPanel';
import { SolutionDeploymentPanel } from './SolutionDeploymentPanel';
import { ControlVersionFinding, evaluatePageControlVersions } from '../pageControlVersions';
import { DataDeploymentPlan, DataCandidate, DataImportSource, DataColumnMapping, DataImportDateOptions, DataChoiceResolution, parseDataImport, autoDataMapping, reviewMappedDataImport, mergeDataRows, dataFileRows, dataDeploymentRequiresName } from '../dataEngine';
import { DataCaptureReview } from '../dataCapture';
import './Manager.css';

export interface IManagerSetupState { busy: boolean; dirty: boolean; connected: boolean; locked: boolean; canRepairCreation: boolean; }
export interface IManagerProps {
  store: SharePointStore; enableDiagnostics: boolean; buttonDisplayMode: string;
  useSiteTheme?: boolean;
  minimumHeight?: string;
  onSetupStateChanged?: (state: IManagerSetupState) => void;
  onOpenSettings?: () => void;
  initialSolutionRowId?: number;
  initialTab?: ManagerTab;
  onTargetSelection?: (context: TargetContext, rowId: number, tab?: ManagerTab) => Promise<void>;
  onSolutionSelection?: (rowId: number) => Promise<void>;
}
export interface ISummary { Id: number; Title: string; SolutionId: string; }
export type ManagerTab = 'settings' | 'resources' | 'data' | 'documents' | 'assets' | 'pages' | 'security' | 'plan' | 'deployment' | 'history' | 'runs' | 'advanced' | 'issues' | 'operations' | 'inventory' | 'powerPlatform' | 'contentTransfer';
export interface IManagerTab { key: ManagerTab; label: string; icon: string; disabled: boolean; }
export type RunHistoryMetadata = Pick<RunReport, 'id' | 'releaseId' | 'started' | 'finished' | 'status' | 'source' | 'sourceVersion' | 'operationKind'>;
export interface IManagerState {
  powerPlatformEditing?: boolean;
  namingLocked?: boolean; namingCheckError?: string;
  captureSystemColumns?: string[];
  targetStore?: SharePointStore;
  targetInitialTab?: ManagerTab;
  targets?: TargetContext[];
  defaultTargetId?: string; targetRegistryEtag?: string;
  compareControlVersions?: ControlVersionFinding[]; compareControlVersionError?: string;
  compareAssets?: AssetDeploymentPlan; compareAssetError?: string;
  targetReview?: TargetReview;
  targetLabel?: string; targetUrl?: string; targetEnvironment?: DeploymentEnvironment;
  targetAcknowledged?: boolean;
  targetsOpen?: boolean;
  targetNeedsRefresh?: boolean; targetNotice?: string;
  sharedTargets?: SharedDeploymentTarget[]; sharedTargetId?: string; sharedCatalogReview?: SharedTargetReview;
  definitionCheck?: { solutionId: string; solutionName: string; definition: SolutionDefinition; summary: string; error: string; assets?: AssetDeploymentPlan };
  settingsOpen?: boolean; solutionSearch?: string; busyDismissed?: boolean;
  copyStructureOpen?: boolean; resourceSchemaOpen?: boolean;
  connected: boolean; busy: boolean; error: string; status: string;
  errorContext?: { solutionId: string; target: string; tab: ManagerTab };
  importedPortableSettings?: PortableSettings; portableImportStored?: StoredSolution; portableSettingsOpen?: boolean; portableSettingsDirty?: boolean;
  operationProgress?: ManagerProgress; operationTitle?: string; elapsed?: number;
  captures?: CaptureRegistration[]; resourceCapture?: ResourceCaptureReview;
  summaries: ISummary[]; stored?: StoredSolution; design?: SolutionDefinition;
  resourceId: string; fieldId: string; viewId: string; expandedResourceSettingsId: string;
  columnsCollapsed: boolean; viewsCollapsed: boolean;
  viewEditor?: ViewDefinition;
  tab: ManagerTab; focusedTab: ManagerTab; plan?: Plan; cleanup: boolean; confirmation: string; acknowledged: boolean; exportReviewed: boolean;
  resourceExportReview?: { solutionId: string; definition: ResourceDefinition };
  resourceTransfer?: { source: ResourceDefinition; base: SolutionDefinition; conflict: boolean };
  dataImport?: { source: DataImportSource; fileName: string; replace: boolean; base: SolutionDefinition; datasetId: string };
  existingListImport?: { base: SolutionDefinition; datasetId: string; replace: boolean };
  snapshotPublished?: boolean;
  resolution?: { issue: PlanIssue; action: ResolutionAction; review?: ColumnCopyReview; recreation?: ColumnRecreationReview };
  queuedResolutions?: DeferredResolution[];
  applyChildReport?: RunReport;
  securityReview?: SolutionSecurityReview;
  securityAcknowledged?: boolean;
  history: HistoryEntry[]; historical?: SolutionDefinition; diff: Difference[];
  selectedHistory?: HistoryEntry;
  historyPreviewOpen?: boolean;
  historyRestore?: { rowId: number; draftEtag: string; resourceId: string; entry: HistoryEntry; definition?: SolutionDefinition; resource?: ResourceDefinition };
  inventoryAll?: boolean;
  inventoryView?: 'inventory' | 'inspection' | 'evidence';
  historyPage: number; runPage: number; runDetails: { [id: string]: { metadata?: RunHistoryMetadata; error?: string } };
  resourcePicker?: { mode: 'capture' | 'adopt' | 'register'; resourceId: string; entries: ResourcePickerEntry[]; base: SolutionDefinition };
  solutionExport?: { solutionId: string; draftEtag: string; sources: { key: string; text: string }[]; issuesAvailable?: boolean };
  importedOperations?: OperationsPackage;
  importedEvidence?: IssueAttachmentContent[];
  historyResourceId: string; historicalResource?: ResourceDefinition;
  runs: RunSummary[]; report?: RunReport; historyReport?: RunReport; adoptionId: string;
  reportExportFormat?: RunReportFormat; historyReportExportReviewed?: boolean;
  pageBrowser?: PageBrowser; pageSelection: string[]; pageFilter: string;
  lockToken: string; stopped: boolean; json: string;
  discard: boolean; captureId: string; captureWarnings: string[]; selectedRowId: number;
  builtInFields?: LiveField[]; builtInResourceId: string;
  documentCategory: string; documentDescription: string; packageSource: string; releases: ReleaseSummary[];
  editingDocumentId?: string;
  previewAsset?: SolutionDocument;
  pendingPackage?: SolutionPackage; pendingPackageBytes?: Uint8Array; packageExisting?: StoredSolution; packageReviewed: boolean; packageConfirmation: string;
  pageUploads?: DocumentContent[]; pageValidation?: PageDeploymentPlan; pageReview?: PageDeploymentPlan;
  packagePageValidation?: PageDeploymentPlan; packageAssetValidation?: AssetDeploymentPlan; pageUpdatesApproved?: boolean; pageConfirmation?: string;
  dataSetId?: string; dataReview?: DataDeploymentPlan; dataConfirmation?: string; dataAcknowledged?: boolean; productionSamplesApproved?: boolean;
  dataCandidates?: DataCandidate[]; dataSelection?: number[];
  dataReviewOpen?: boolean; dataReviewContext?: string;
  dataExport?: { datasetId: string; base: SolutionDefinition; context: string; reviewed: boolean };
  dataCapture?: { review: DataCaptureReview; datasetId: string; base: SolutionDefinition; context: string };
  dataCaptureOpen?: boolean;
  pageCreation?: PageCreationPlan;
  pageSetupApproved?: string;
  newPageOpen?: boolean; pageEditId?: string; pageTitle?: string; pageFileName?: string; pageDescription?: string; pageCaptureSummary?: string;
}

export class Manager extends React.Component<IManagerProps, IManagerState> {
  private mounted: boolean = false;
  private working: boolean = false;
  private definitionCheckRequest: number = 0;
  private unload: (event: BeforeUnloadEvent) => string;
  private setupState: IManagerSetupState;
  private readonly tabId: string = 'sim-' + newId();
  private tabButtons: { [key: string]: HTMLButtonElement } = {};
  private resourceUpload: HTMLInputElement;
  private resourceSchemaInput: HTMLTextAreaElement;
  private documentUpload: HTMLInputElement;
  private packageUpload: HTMLInputElement;
  private replacingDocumentId: string = '';
  private duplicateResourceButton: HTMLButtonElement;
  private importResourceButton: HTMLButtonElement;
  private resourceReturnFocus: HTMLElement;
  private busyOverlay: HTMLDivElement;
  private busyReturnFocus: HTMLElement;
  private initialBusyReport: RunReport;
  private reportReturnFocus: HTMLElement;
  private reportRequest: number = 0;
  private busyTimer: number;
  private errorRegion: HTMLDivElement;
  private managerElement: HTMLDivElement;
  private progressButton: HTMLButtonElement;
  private snapshotDialogHost: HTMLDivElement;
  private dataImportHost: HTMLDivElement;
  private resolutionHost: HTMLDivElement;
  private resolutionReturnFocus: HTMLElement;
  private utilityHost: HTMLDivElement;
  private utilityReturnFocus: HTMLElement;
  private dataImportReturnFocus: HTMLElement;
  private snapshotReturnFocus: HTMLElement;
  private busyFocus = (event: FocusEvent): void => {
    if (this.activeBusyOverlay() && !this.busyOverlay.contains(event.target as Node)) { this.busyOverlay.focus(); }
  }
  private busyKeyDown = (event: KeyboardEvent): void => {
    if (this.activeBusyOverlay() && (event.key === 'Tab' || event.key === 'Escape')) {
      event.preventDefault(); event.stopPropagation();
      if (event.key === 'Escape') { this.dismissBusy(); } else {
        const close = this.busyOverlay.querySelector('button') as HTMLButtonElement;
        if (close) { close.focus(); }
      }
    }
  }

  public constructor(props: IManagerProps) {
    super(props);
    this.state = {
      connected: false, busy: false, error: '', status: '', summaries: [], resourceId: '', fieldId: '', viewId: '', expandedResourceSettingsId: '',
      columnsCollapsed: false, viewsCollapsed: false,
      tab: 'settings', focusedTab: 'settings', cleanup: false, confirmation: '', acknowledged: false, exportReviewed: false,
      history: [], historyPage: 0, runPage: 0, runDetails: {}, diff: [], runs: [], adoptionId: '', lockToken: '', stopped: false, json: '', pageSelection: [], pageFilter: '',
      discard: false, captureId: '', captureWarnings: [], selectedRowId: 0, historyResourceId: '', builtInResourceId: '',
      documentCategory: '', documentDescription: '', packageSource: 'draft', releases: [], packageReviewed: false, packageConfirmation: ''
    };
    this.unload = event => {
      if (this.working || this.dirty() || this.state.existingListImport || this.state.portableSettingsOpen || this.state.pendingPackage || this.state.viewEditor || this.state.resourceTransfer || this.state.dataImport || this.state.resolution || this.state.resourcePicker || this.state.solutionExport || this.state.resourceCapture || this.state.historyRestore || this.state.historyReport) {
        event.preventDefault();
        event.returnValue = 'Changes or provisioning are in progress.';
        return event.returnValue;
      }
      return undefined;
    };
  }

  public componentDidMount(): void {
    this.mounted = true;
    window.addEventListener('beforeunload', this.unload);
    this.perform(async () => {
      await this.refresh();
      if (this.props.initialSolutionRowId) {
        await this.setStored(await this.props.store.load(this.props.initialSolutionRowId), '');
      }
    }, this.props.initialSolutionRowId ? strings.LoadingSolution : strings.LoadingManager);
  }
  public componentWillUnmount(): void {
    this.mounted = false;
    if (this.busyTimer !== undefined) { window.clearInterval(this.busyTimer); this.busyTimer = undefined; }
    this.removeBusyOverlay(false);
    this.removeSnapshotDialog();
    this.removeDataImportDialog();
    this.removeResolutionDialog();
    this.removeUtilityDialog();
    window.removeEventListener('beforeunload', this.unload);
  }

  public componentDidUpdate(): void {
    if (this.state.dataReview && this.state.dataReviewContext !== this.dataContextKey()) {
      this.setState({ dataReview: undefined, dataReviewOpen: false, dataReviewContext: '', dataAcknowledged: false,
        dataConfirmation: '', productionSamplesApproved: false });
      return;
    }
    if (this.state.dataExport && (!equal(this.state.dataExport.base, this.state.design) || this.state.dataExport.context !== this.dataContextKey() ||
      this.state.dataExport.datasetId !== this.state.dataSetId)) {
      this.setState({ dataExport: undefined }); return;
    }
    if (this.state.dataCapture && (!equal(this.state.dataCapture.base, this.state.design) || this.state.dataCapture.context !== this.dataContextKey() ||
      this.state.dataCapture.datasetId !== this.state.dataSetId)) {
      this.setState({ dataCapture: undefined, dataCaptureOpen: false, dataSelection: [] }); return;
    }
    if (!this.state.busy && this.state.dataReview && this.dataReadiness().approvalReason &&
      (this.state.dataAcknowledged || this.state.dataConfirmation || this.state.productionSamplesApproved)) {
      this.setState({ dataAcknowledged: false, dataConfirmation: '', productionSamplesApproved: false }); return;
    }
    if (this.state.historyReport && (!this.state.design || this.state.historyReport.solutionId !== this.state.design.id || this.state.targetStore)) {
      this.closeRunReport();
      return;
    }
    if (this.state.definitionCheck && (!this.state.design || !equal(this.state.definitionCheck.definition, this.state.design))) {
      this.definitionCheckRequest++;
      this.setState({ definitionCheck: undefined, pageValidation: undefined });
      return;
    }
    if (this.state.targetStore) {
      this.removeBusyOverlay(false);
      this.removeUtilityDialog();
      return;
    }
    this.updateBusyOverlay();
    this.updateSnapshotDialog();
    this.updateDataImportDialog();
    this.updateResolutionDialog();
    this.updateUtilityDialog();
    [this.utilityHost, this.snapshotDialogHost, this.dataImportHost, this.resolutionHost].forEach(host => {
      if (host) { host.className = this.surfaceClass(host === this.snapshotDialogHost ? 'sim-snapshot-host' : 'sim-modal-host'); }
    });
    const setup: IManagerSetupState = {
      busy: this.working || this.state.busy, dirty: this.dirty() || !!this.state.dataExport || !!this.state.dataReviewOpen || !!this.state.dataCaptureOpen || !!this.state.existingListImport || !!this.state.portableSettingsOpen || !!this.state.historyReport || !!this.state.previewAsset || !!this.state.settingsOpen || !!this.state.targetsOpen || !!this.state.definitionCheck || !!this.state.copyStructureOpen || !!this.state.resourceSchemaOpen || !!this.state.pendingPackage || !!this.state.resourceTransfer || !!this.state.dataImport || !!this.state.resolution || !!this.state.resourcePicker || !!this.state.solutionExport || !!this.state.resourceCapture || !!this.state.historyRestore || !!this.state.historyPreviewOpen, connected: this.state.connected,
      locked: !!this.state.stored && !!this.state.stored.runId,
      canRepairCreation: !!this.state.selectedRowId && (!this.state.stored || this.state.stored.rowId !== this.state.selectedRowId)
    };
    if (!equal(this.setupState, setup)) {
      this.setupState = setup;
      if (this.props.onSetupStateChanged) { this.props.onSetupStateChanged(setup); }
    }
  }

  private activeBusyOverlay(): boolean {
    if (!this.busyOverlay) { return false; }
    const overlays = this.busyOverlay.ownerDocument.querySelectorAll('.sim-busy-overlay');
    return overlays[overlays.length - 1] === this.busyOverlay;
  }

  private updateUtilityDialog(): void {
    if (typeof document === 'undefined') { return; }
    if (!this.mounted || !this.state.resourcePicker && !this.state.solutionExport && !this.state.resourceCapture && !this.state.historyRestore && !this.state.historyPreviewOpen && !this.state.targetsOpen && !this.state.definitionCheck && !this.state.copyStructureOpen && !this.state.resourceSchemaOpen) { this.removeUtilityDialog(); return; }
    if (this.state.busy) { return; }
    if (!this.utilityHost) {
      this.utilityHost = document.createElement('div');
      document.body.appendChild(this.utilityHost);
    }
    this.utilityHost.className = this.surfaceClass('sim-modal-host');
    ReactDOM.render(this.renderUtilityDialog(), this.utilityHost);
  }
  private removeUtilityDialog(): void {
    if (!this.utilityHost) { return; }
    ReactDOM.unmountComponentAtNode(this.utilityHost);
    if (this.utilityHost.parentNode) { this.utilityHost.parentNode.removeChild(this.utilityHost); }
    this.utilityHost = undefined;
  }
  private closeUtilityDialog(): void {
    const focus = this.utilityReturnFocus; this.utilityReturnFocus = undefined;
    if (this.state.busy) { return; }
    this.definitionCheckRequest++;
    this.setState({ resourcePicker: undefined, solutionExport: undefined, resourceCapture: undefined, historyRestore: undefined, historyPreviewOpen: false, targetsOpen: false,
      copyStructureOpen: false, resourceSchemaOpen: false, definitionCheck: undefined, pageValidation: undefined }, () => {
      this.removeUtilityDialog();
      if (focus && document.documentElement.contains(focus) && !focus.hasAttribute('disabled')) { focus.focus(); }
    });
  }
  private renderUtilityDialog(): JSX.Element {
    if (this.state.definitionCheck && this.state.design &&
        this.state.definitionCheck.solutionId === this.state.design.id &&
        equal(this.state.definitionCheck.definition, this.state.design)) {
      const check = this.state.definitionCheck;
      return <ManagerDialog title={strings.DefinitionCheckTitle} help={strings.DefinitionCheckHelp} className="sim-definition-check"
        onClose={() => this.closeUtilityDialog()}>
        <div className="sim-dialog-body">
          <h3>{check.solutionName}</h3>
          <p className={check.error ? 'sim-error' : 'sim-note'} role={check.error ? 'alert' : 'status'}>{check.error || check.summary}</p>
          {this.renderPageValidation(this.state.pageValidation)}
          {check.assets && <AssetReviewSummary plan={check.assets} />}
        </div>
        <footer className="sim-toolbar">{this.button(strings.DialogClose, 'Cancel', () => this.closeUtilityDialog())}</footer>
      </ManagerDialog>;
    }
    if (this.state.resourceSchemaOpen) {
      return <ManagerDialog title={strings.ResourceSchemaTitle} help={strings.ResourceSchemaHelp} className="sim-resource-schema"
        onClose={() => this.closeUtilityDialog()}>
        <div className="sim-dialog-body"><label className="sim-input">{strings.ResourceSchemaJson}
          <textarea className="sim-json" readOnly={true} value={JSON.stringify(resourceDataStructures(this.state.design), undefined, 2)}
            ref={element => this.resourceSchemaInput = element} />
        </label></div>
        <footer className="sim-toolbar">
          {this.button(strings.ResourceSchemaSelect, 'Copy', () => this.resourceSchemaInput.select())}
          {this.button(strings.GlobalClose, 'Cancel', () => this.closeUtilityDialog())}
        </footer>
      </ManagerDialog>;
    }
    if (this.state.copyStructureOpen && !this.state.resourcePicker) {
      return <ManagerDialog title={strings.CaptureResource} help={strings.ResourceCopyHelp} className="sim-copy-structure"
        onClose={() => this.closeUtilityDialog()}>
        <div className="sim-dialog-body">
          {!!this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
          {this.pickerInput(strings.CaptureId, this.state.captureId, 'capture')}
        </div>
        <footer className="sim-toolbar">
          {this.button(strings.CaptureResource, 'Copy', () => this.captureStructure(), !this.editable() || !this.state.captureId.trim())}
          {this.button(strings.ViewCancel, 'Cancel', () => this.closeUtilityDialog())}
        </footer>
      </ManagerDialog>;
    }
    if (this.state.targetsOpen) {
      return <ManagerDialog title={strings.TargetsTitle} help={strings.TargetRegistrationHelp} className="sim-target-dialog"
        onClose={() => this.closeUtilityDialog()}>
        {!!this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <div className="sim-dialog-body">{this.renderTargets()}</div>
        <footer className="sim-toolbar">{this.button(strings.ViewCancel, 'Cancel', () => this.closeUtilityDialog())}</footer>
      </ManagerDialog>;
    }
    const restore = this.state.historyRestore;
    if (restore) {
      return <ManagerDialog key="history-restore" title={strings.HistoryRestoreTitle} help={strings.HistoryRestoreHelp}
        className="sim-history-restore" onClose={() => this.closeUtilityDialog()}>
        <p><strong>{this.state.design.name}</strong> | {restore.entry.label}
          {restore.resource && <span> | {restore.resource.titleOverride || restore.resource.name}</span>}</p>
        {!!this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <footer className="sim-toolbar">
          {this.button(strings.HistoryRestoreConfirm, 'Undo', () => this.confirmHistoryRestore())}
          {this.button(strings.ViewCancel, 'Cancel', () => this.closeUtilityDialog())}
        </footer>
      </ManagerDialog>;
    }
    if (this.state.historyPreviewOpen) { return this.renderHistoryPreview(); }
    const picker = this.state.resourcePicker;
    const exported = this.state.solutionExport;
    if (this.state.resourceCapture) {
      const review = this.state.resourceCapture;
      return <ResourceCaptureDialog key={review.fingerprint} review={review} error={this.state.error}
        onAccept={() => this.acceptCapture()} onCancel={() => this.closeUtilityDialog()}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
    }
    if (picker) {
      const resource = picker.base.resources.filter(value => value.id === picker.resourceId)[0];
      return <ResourcePickerDialog entries={picker.entries} kind={resource && resource.kind} multiple={picker.mode === 'register'}
        onSelectMany={entries => this.reviewCapture(entries)}
        expectedUrl={resource && new URL(this.props.store.webUrl).pathname.replace(/\/$/, '') + '/' + resource.url}
        error={this.state.error} onSelect={(entry, align) => this.selectPickedResource(entry, align)}
        onCancel={() => this.state.copyStructureOpen ? this.setState({ resourcePicker: undefined }) : this.closeUtilityDialog()}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
    }
    if (exported) {
      return <SolutionExportDialog name={this.state.design.name} sources={exported.sources} error={this.state.error}
        issuesAvailable={exported.issuesAvailable}
        onEvidenceReview={mode => this.props.store.issues.evidenceReview(this.state.stored.definition.id, mode)}
        onOperationsExport={(source, format, issueMode, observation, history, evidence, portable) => this.exportSelection(source, format, issueMode, observation, history, evidence, portable)}
        onExport={(source, format, portable) => this.exportSelection(source, format, 'none', false, false, undefined, portable)} onCancel={() => this.closeUtilityDialog()}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
    }
    return undefined;
  }
  private async openResourcePicker(mode: 'capture' | 'adopt' | 'register'): Promise<void> {
    if (!this.editable()) { return; }
    if (!this.state.copyStructureOpen) {
      this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    }
    await this.perform(async () => {
      const entries = await this.props.store.browseResources();
      this.setState({ resourcePicker: { mode, resourceId: mode === 'adopt' ? this.state.resourceId : '',
        entries, base: clone(this.state.design) }, error: '', status: '' });
    });
  }
  private reviewCapture(entries: ResourcePickerEntry[], resourceId?: string): Promise<void> {
    const design = clone(this.state.design); const bindings = this.state.stored ? this.state.stored.bindings : [];
    const picker = this.state.resourcePicker;
    return this.perform(async () => {
      if (picker && (!equal(picker.base, design) || entries.some(entry => !picker.entries.some(value => equal(value, entry)) || !!entry.owner))) {
        throw new Error(strings.ResourcePickerChanged);
      }
      const review = await this.props.store.reviewResourceCapture(design, bindings, entries.map(entry => entry.id), resourceId, this.state.captures || []);
      this.setState({ resourcePicker: undefined, resourceCapture: review, status: '' });
    }, strings.ResourceCaptureReview);
  }
  private recaptureResource(resourceId: string): Promise<void> {
    if (!this.editable()) { return Promise.resolve(); }
    const binding = this.state.stored && this.state.stored.bindings.filter(value => value.resourceId === resourceId)[0];
    const pending = (this.state.captures || []).filter(value => value.resourceId === resourceId)[0];
    if (!binding && !pending) { return this.perform(async () => { throw new Error(strings.ResourceCaptureNotRegistered); }); }
    this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    const resource = this.state.design.resources.filter(value => value.id === resourceId)[0];
    return this.reviewCapture([{ id: binding ? binding.listId : pending.listId, title: resource.name, kind: resource.kind, url: resource.url, owner: '' }], resourceId);
  }
  private acceptCapture(): Promise<void> {
    const review = this.state.resourceCapture;
    return this.perform(async () => {
      const design = await this.props.store.acceptResourceCapture(review, this.state.design, this.state.stored ? this.state.stored.bindings : []);
      const captures = (this.state.captures || []).filter(value => !review.registrations.some(next => next.resourceId === value.resourceId)).concat(review.registrations);
      this.setState({ design, captures, resourceId: review.registrations[0].resourceId, resourceCapture: undefined,
        plan: undefined, queuedResolutions: [], securityReview: undefined, acknowledged: false, confirmation: '', exportReviewed: false,
        status: strings.ResourceCaptureAccepted });
      this.closeUtilityDialog();
    });
  }
  private selectPickedResource(entry: ResourcePickerEntry, alignUrl: boolean): void {
    try {
      const picker = this.state.resourcePicker;
      if (!picker || !equal(picker.base, this.state.design) || !picker.entries.some(value => equal(value, entry)) || entry.owner) {
        throw new Error(strings.ResourcePickerChanged);
      }
      if (picker.mode === 'adopt') {
        if (this.isResourceBound(picker.resourceId)) { throw new Error(strings.ResourcePickerChanged); }
        const design = clone(this.state.design);
        const resource = design.resources.filter(value => value.id === picker.resourceId)[0];
        const root = new URL(this.props.store.webUrl).pathname.replace(/\/$/, '') + '/';
        if (!resource || resource.kind !== entry.kind || entry.url.toLowerCase().indexOf(root.toLowerCase()) !== 0) { throw new Error(strings.ResourcePickerChanged); }
        if (entry.url.toLowerCase() !== (root + resource.url).toLowerCase()) {
          if (!alignUrl) { throw new Error(strings.ResourcePickerUrlReview); }
          resource.url = entry.url.slice(root.length); validateSolution(design);
        }
        this.setState({ design, adoptionId: entry.id, plan: undefined, acknowledged: false, confirmation: '', exportReviewed: false, error: '',
          status: alignUrl ? strings.ResourcePickerUrlStaged : strings.ResourcePickerFilled });
      } else { this.setState({ captureId: entry.id, error: '', status: strings.ResourcePickerFilled }); }
      if (picker.mode === 'capture' && this.state.copyStructureOpen) { this.setState({ resourcePicker: undefined }); } else { this.closeUtilityDialog(); }
    } catch (error) { console.error('[SolutionManager] ' + error.message); this.setState({ error: error.message }); }
  }
  private pickerInput(label: string, value: string, mode: 'capture' | 'adopt'): JSX.Element {
    return <div className="sim-picker-input">
      {this.text(label, value, next => {
        if (mode === 'capture') { this.setState({ captureId: next }); } else { this.setState({ adoptionId: next }); }
      })}
      <button type="button" className={this.getCommandButtonClass('gc-compact-icon-button', 'icon')} title={strings.ResourcePickerBrowse}
        aria-label={strings.ResourcePickerBrowse} disabled={!this.editable()} onClick={() => this.openResourcePicker(mode)}>
        {this.renderCommandContent('Search', strings.ResourcePickerBrowse, 'icon')}
      </button>
    </div>;
  }
  private async openSolutionExport(): Promise<void> {
    if (!this.state.stored || this.dirty() || !this.editable()) { return; }
    this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    await this.perform(async () => {
      if (pendingColumnResolution(this.state.stored.definition)) { throw new Error(strings.ResolutionPendingDraft); }
      const releases = await this.refreshReleases();
      const sources = [{ key: 'draft', text: strings.PackageDraft + (this.state.stored.draftVersion ? ' - ' + this.state.stored.draftVersion : '') }]
        .concat(this.state.stored.currentRelease ? [{ key: 'current', text: strings.PackageCurrentRelease + ' - ' + this.state.stored.currentRelease }] : [])
        .concat(releases.filter(release => release.id !== this.state.stored.currentRelease)
          .map(release => ({ key: release.id, text: this.timestamp(release.created) + ' - ' + release.id })));
      const issuesAvailable = await this.props.store.issues.connect();
      this.setState({ solutionExport: { solutionId: this.state.stored.definition.id, draftEtag: this.state.stored.draftEtag, sources, issuesAvailable }, error: '', status: '' });
    });
  }
  private async exportSelection(source: string, format: string, issueMode: 'none' | 'all' | 'open' = 'none', observation: boolean = false,
    history: boolean = false, evidence?: IssueEvidenceReview[], portable: boolean = false): Promise<void> {
    let completed = false;
    await this.perform(async () => {
      const reviewed = this.state.solutionExport;
      if (!reviewed || !this.state.stored || this.dirty() || pendingColumnResolution(this.state.stored.definition) || reviewed.solutionId !== this.state.stored.definition.id ||
        reviewed.draftEtag !== this.state.stored.draftEtag || !reviewed.sources.some(value => value.key === source) ||
        format !== 'zip' && format !== 'json') { throw new Error(strings.SaveBeforePackage); }
      const definition = source === 'draft' ? this.state.stored.definition : source === 'current'
        ? await this.props.store.release(this.state.stored) : await this.props.store.publishedDefinition(this.state.stored, source);
      if (format === 'zip') {
        const contents = await this.props.store.packageContents(definition);
        if (portable) {
          contents.portableSettings = await this.props.store.exportedPortableSettings(
            this.state.stored, true, true, true, definition.releaseId || undefined);
        }
        if (issueMode !== 'none' || observation || history) {
          contents.operations = await this.props.store.exportedOperations(this.state.stored, issueMode, observation, history);
          if (evidence) {
            contents.issueAttachments = await this.props.store.issues.packageEvidence(contents.operations.issues, evidence);
          }
        }
        const bytes = await exportPackage(contents);
        this.downloadBytes(definition.abbreviation + '-' + (definition.releaseId || 'draft') + '.zip', bytes, 'application/zip');
      } else {
        if ((definition.powerPlatform || []).length) { throw new Error(strings.PPZipRequired); }
        validateSolution(definition); this.download(definition.abbreviation + '-' + (definition.releaseId || 'draft') + '.json', definition, true);
      }
      completed = true; this.setState({ status: format === 'zip' ? strings.PackageExported : strings.DefinitionExported });
    });
    if (completed) { this.closeUtilityDialog(); }
  }

  private updateSnapshotDialog(): void {
    if (typeof document === 'undefined') { return; }
    if (!this.mounted || !this.state.snapshotPublished) { this.removeSnapshotDialog(); return; }
    if (!this.snapshotDialogHost) {
      this.snapshotDialogHost = document.createElement('div');
      this.snapshotDialogHost.className = this.surfaceClass('sim-snapshot-host');
      document.body.appendChild(this.snapshotDialogHost);
    }
    ReactDOM.render(<SnapshotPublishedDialog onCompare={() => this.closeSnapshotDialog(true)} onClose={() => this.closeSnapshotDialog(false)}
      renderButton={(label, icon, action) => this.button(label, icon, action)} />, this.snapshotDialogHost);
  }

  private removeSnapshotDialog(): void {
    if (!this.snapshotDialogHost) { return; }
    ReactDOM.unmountComponentAtNode(this.snapshotDialogHost);
    if (this.snapshotDialogHost.parentNode) { this.snapshotDialogHost.parentNode.removeChild(this.snapshotDialogHost); }
    this.snapshotDialogHost = undefined;
  }

  private updateDataImportDialog(): void {
    if (typeof document === 'undefined') { return; }
    if (!this.mounted || !this.state.dataImport) { this.removeDataImportDialog(); return; }
    if (this.state.busy) { return; }
    if (!this.dataImportHost) {
      this.dataImportHost = document.createElement('div');
      this.dataImportHost.className = this.surfaceClass('sim-modal-host');
      document.body.appendChild(this.dataImportHost);
    }
    ReactDOM.render(this.renderDataImportDialog(), this.dataImportHost);
  }

  private removeDataImportDialog(): void {
    if (!this.dataImportHost) { return; }
    ReactDOM.unmountComponentAtNode(this.dataImportHost);
    if (this.dataImportHost.parentNode) { this.dataImportHost.parentNode.removeChild(this.dataImportHost); }
    this.dataImportHost = undefined;
  }

  private renderDataImportDialog(): JSX.Element {
    const pending = this.state.dataImport;
    if (!pending) { return undefined; }
    return <DataImportDialog solution={pending.base} dataset={pending.base.dataSets.filter(value => value.id === pending.datasetId)[0]}
      source={pending.source} fileName={pending.fileName} replace={pending.replace}
      readFile={(file, maximum) => this.readBytes(file, maximum)}
      onCancel={() => this.closeDataImport()} onImport={(mappings, dates, choices, library, files) => this.commitDataImport(mappings, dates, choices, library, files)}
      renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
  }

  private updateResolutionDialog(): void {
    if (typeof document === 'undefined') { return; }
    if (!this.mounted || !this.state.resolution) { this.removeResolutionDialog(); return; }
    if (this.state.busy) { return; }
    if (!this.resolutionHost) {
      this.resolutionHost = document.createElement('div'); this.resolutionHost.className = this.surfaceClass('sim-modal-host');
      document.body.appendChild(this.resolutionHost);
    }
    ReactDOM.render(this.renderResolutionDialog(), this.resolutionHost);
  }

  private removeResolutionDialog(): void {
    if (!this.resolutionHost) { return; }
    ReactDOM.unmountComponentAtNode(this.resolutionHost);
    if (this.resolutionHost.parentNode) { this.resolutionHost.parentNode.removeChild(this.resolutionHost); }
    this.resolutionHost = undefined;
  }

  private closeResolution(): void {
    const focus = this.resolutionReturnFocus; this.resolutionReturnFocus = undefined;
    this.setState({ resolution: undefined }, () => {
      if (focus && document.documentElement.contains(focus) && !focus.hasAttribute('disabled')) { focus.focus(); }
    });
  }

  private renderResolutionDialog(): JSX.Element {
    const pending = this.state.resolution;
    if (!pending) { return undefined; }
    if (pending.action === 'recreate') {
      return <ColumnRecreationDialog solution={this.state.stored.definition} review={pending.recreation} error={this.state.error}
        deferred={!(this.state.stored.definition.columnRecreations || []).length}
        onCancel={() => this.closeResolution()}
        onReview={allowDataLoss => this.perform(async () => {
          const preview = pending.issue.code === 'recreation' ? this.state.stored :
            await this.props.store.resolutionPreviewStored(this.state.stored, this.state.plan, pending.issue.key, this.state.cleanup);
          const recreation = await this.props.store.reviewColumnRecreation(preview, pending.issue.resourceId,
            pending.issue.objectId, allowDataLoss, pending.recreation && pending.recreation.recreation);
          this.setState({ resolution: { ...pending, recreation }, error: '', status: '' });
        })}
        onCommit={(confirmation, writersPaused) => this.perform(async () => {
          if (!pending.recreation) { throw new Error(strings.ResolutionReviewAgain); }
          if (!(this.state.stored.definition.columnRecreations || []).length) {
            await this.queueResolution(pending.issue, 'recreate', undefined, pending.recreation, writersPaused);
            return;
          }
          const updated = await this.props.store.recreateColumn(this.state.stored, pending.recreation, confirmation, writersPaused, report => {
            if (this.mounted) { this.setState(previous => ({ report, stored: { ...previous.stored, runId: report.id } })); }
          });
          await this.setStored(updated, strings.RecreateSaved);
        })}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
    }
    return <CompareResolutionDialog key={pending.issue.key + ':' + pending.action} solution={this.state.stored.definition}
      issue={pending.issue} action={pending.action} review={pending.review} error={this.state.error}
      deferred={!(this.state.stored.definition.columnReplacements || []).length}
      staged={(this.state.queuedResolutions || []).filter(value => value.issue.key === pending.issue.key)[0]}
      onCancel={() => this.closeResolution()} onCommit={(confirmation, review) => this.commitResolution(confirmation, review)}
      onReview={(replacement, name) => this.reviewColumnResolution(replacement, name)}
      renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
  }

  private openResolution(issue: PlanIssue, action: ResolutionAction): Promise<void> {
    if (!this.editable() || this.dirty()) { return this.perform(async () => { throw new Error(strings.ApplySaveRequired); }); }
    if (typeof document !== 'undefined') { this.resolutionReturnFocus = document.activeElement as HTMLElement; }
    return this.perform(async () => {
      const current = issue.kind === 'global' ? issue : await this.props.store.reviewPlanIssue(this.state.stored, this.state.plan, issue.key, this.state.cleanup);
      const staged = (this.state.queuedResolutions || []).filter(value => value.issue.key === current.key && value.action === action)[0];
      this.setState({ resolution: { issue: current, action, ...(staged ? { review: staged.copy, recreation: staged.recreation } : {}) },
        acknowledged: false, confirmation: '', error: '', status: '' });
    });
  }

  private reviewColumnResolution(replacement: ColumnReplacement, name: string): Promise<void> {
    return this.perform(async () => {
      const pending = this.state.resolution;
      if (!pending || pending.action !== 'replace') { throw new Error(strings.ResolutionReviewAgain); }
      const preview = pending.issue.code === 'replacement' ? this.state.stored :
        await this.props.store.resolutionPreviewStored(this.state.stored, this.state.plan, pending.issue.key, this.state.cleanup);
      const review = await this.props.store.reviewColumnCopy(preview, replacement, name);
      this.setState({ resolution: { ...pending, review }, error: '', status: '' });
    });
  }

  private commitResolution(confirmation: string, review?: ColumnCopyReview): Promise<void> {
    return this.perform(async () => {
      const pending = this.state.resolution; const stored = this.state.stored; const plan = this.state.plan;
      if (!pending || !plan) { throw new Error(strings.ResolutionReviewAgain); }
      const issue = pending.issue;
      if (pendingColumnResolution(stored.definition) && !(pending.action === 'replace' && issue.code === 'replacement')) {
        throw new Error(strings.ResolutionFinishPending);
      }
      if (pending.action !== 'review' && !(stored.definition.columnReplacements || []).length &&
          !(stored.definition.columnRecreations || []).length) {
        await this.queueResolution(issue, pending.action, review);
        return;
      }
      let updated: StoredSolution;
      if (pending.action === 'replace' && review && issue.code === 'replacement') {
        updated = await this.props.store.copyColumn(stored, review, confirmation, report => {
          if (this.mounted) { this.setState(previous => ({ report, stored: previous.stored ? { ...previous.stored, runId: report.id } : previous.stored })); }
        });
      } else { throw new Error(strings.ResolutionReviewAgain); }
      await this.setStored(updated, pending.action === 'replace' ? strings.ResolutionCopySaved : strings.ResolutionRecompare);
    });
  }

  private async queueResolution(issue: PlanIssue, action: DeferredResolution['action'], copy?: ColumnCopyReview,
    recreation?: ColumnRecreationReview, writersPaused: boolean = false): Promise<void> {
    const queued = await this.props.store.stagePlanResolution(this.state.stored, this.state.plan, issue.key, action, this.state.cleanup,
      copy, recreation, writersPaused);
    this.setState({ queuedResolutions: (this.state.queuedResolutions || []).filter(value =>
      value.issue.kind !== issue.kind || value.issue.resourceId !== issue.resourceId || value.issue.objectId !== issue.objectId).concat([queued]),
      securityReview: undefined, securityAcknowledged: false, acknowledged: false, confirmation: '', status: strings.ResolutionQueued });
    this.closeResolution();
  }

  private closeDataImport(): void {
    const focus = this.dataImportReturnFocus; this.dataImportReturnFocus = undefined;
    this.setState({ dataImport: undefined }, () => {
      if (focus && document.documentElement.contains(focus) && !focus.hasAttribute('disabled')) { focus.focus(); }
    });
  }

  private closeSnapshotDialog(compare: boolean): void {
    const focus = this.snapshotReturnFocus;
    this.snapshotReturnFocus = undefined;
    this.setState({ snapshotPublished: false, tab: compare ? 'plan' : this.state.tab, focusedTab: compare ? 'plan' : this.state.focusedTab }, () => {
      const target = compare ? this.tabButtons.plan : focus;
      if (target && document.documentElement.contains(target) && !target.hasAttribute('disabled')) { target.focus(); }
    });
  }

  private async publishSnapshot(): Promise<void> {
    const focus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    let published = false;
    await this.perform(async () => {
      await this.setStored(await this.props.store.publish(this.state.stored), strings.Published);
      published = true;
    });
    if (published && this.mounted) {
      this.snapshotReturnFocus = focus;
      this.setState({ snapshotPublished: true });
    }
  }

  private busyMessage(): string {
    const progress = this.state.operationProgress;
    if (progress && progress.phase !== 'preparing') {
      return (strings['Progress' + progress.phase] || strings.ProgressPreparing) +
        (progress.current ? ': ' + progress.current : '') +
        (progress.total !== undefined ? ' (' + progress.completed + '/' + progress.total + ')' : '');
    }
    const report = this.state.report;
    if (report && report !== this.initialBusyReport && report.status === 'Running' && report.operations.length) {
      const active = report.operations.filter(operation => operation.status === 'Executing')[0] ||
        report.operations.filter(operation => operation.status === 'Pending')[0];
      const completed = report.operations.filter(operation => operation.status === 'Succeeded' || operation.status === 'Skipped' || operation.status === 'Failed').length;
      return strings.BusyOperationProgress.replace('{0}', String(completed)).replace('{1}', String(report.operations.length)) +
        (active ? ': ' + active.label : '');
    }
    return this.state.status && this.state.status !== strings.Working ? this.state.status : progress ? strings.Progresspreparing : '';
  }

  private surfaceClass(extra: string = ''): string {
    return 'sim-manager ' + extra + (this.props.useSiteTheme ? ' sim-site-theme' : '');
  }

  private updateBusyOverlay(): void {
    if (typeof document === 'undefined') { return; }
    if (!this.mounted || !this.state.busy || this.state.busyDismissed) { this.removeBusyOverlay(true); return; }
    const opening = !this.busyOverlay;
    if (opening) {
      this.busyOverlay = document.createElement('div');
      this.busyOverlay.className = 'sim-manager sim-busy-overlay' + (this.props.useSiteTheme ? ' sim-site-theme' : '');
      this.busyOverlay.tabIndex = -1;
      this.busyOverlay.setAttribute('role', 'dialog');
      this.busyOverlay.setAttribute('aria-modal', 'true');
      this.busyOverlay.setAttribute('aria-labelledby', this.tabId + '-busy-title');
      this.busyOverlay.setAttribute('aria-describedby', this.tabId + '-busy-status');
      document.body.appendChild(this.busyOverlay);
      document.body.classList.add('sim-page-busy');
      document.addEventListener('focusin', this.busyFocus, true);
      document.addEventListener('keydown', this.busyKeyDown, true);
    }
    ReactDOM.render(<div className="sim-busy-card">
      <header className="sim-dialog-header"><h2 id={this.tabId + '-busy-title'}>{this.state.operationTitle || strings.Working}</h2>
        {dialogCloseButton(() => this.dismissBusy())}</header>
      <span className="sim-busy-spinner" aria-hidden="true" />
      <p id={this.tabId + '-busy-status'} role="status" aria-live="polite" aria-atomic="true">{this.busyMessage()}</p>
      <p>{strings.BusyHelp}</p>
      <p>{strings.ProgressElapsed.replace('{0}', String(this.state.elapsed || 0))}</p>
    </div>, this.busyOverlay);
    if (opening && this.activeBusyOverlay()) { this.busyOverlay.focus(); }
  }

  private dismissBusy(): void {
    this.setState({ busyDismissed: true }, () => { if (this.progressButton) { this.progressButton.focus(); } });
  }

  private removeBusyOverlay(restoreFocus: boolean): void {
    if (!this.busyOverlay) { return; }
    const doc = this.busyOverlay.ownerDocument;
    doc.removeEventListener('focusin', this.busyFocus, true);
    doc.removeEventListener('keydown', this.busyKeyDown, true);
    ReactDOM.unmountComponentAtNode(this.busyOverlay);
    if (this.busyOverlay.parentNode) { this.busyOverlay.parentNode.removeChild(this.busyOverlay); }
    this.busyOverlay = undefined;
    const overlays = doc.querySelectorAll('.sim-busy-overlay');
    if (!overlays.length) { doc.body.classList.remove('sim-page-busy'); }
    if (restoreFocus || overlays.length) {
      const target = overlays.length ? overlays[overlays.length - 1] as HTMLElement :
        this.state.error && this.errorRegion ? this.errorRegion :
        this.busyReturnFocus && doc.documentElement.contains(this.busyReturnFocus) && !this.busyReturnFocus.hasAttribute('disabled')
          ? this.busyReturnFocus : this.managerElement;
      if (target && typeof target.focus === 'function') { target.focus(); }
    }
    this.busyReturnFocus = undefined;
  }

  public initializeManager(): Promise<void> {
    return this.perform(async () => {
      if (this.dirty() || this.state.pendingPackage || this.state.stored && this.state.stored.runId) { throw new Error(strings.SetupBlocked); }
      await this.props.store.initialize();
      await this.refresh();
      this.setState({ status: strings.ManagerReady });
    });
  }

  public repairCreation(): Promise<void> {
    return this.perform(async () => {
      if (this.dirty() || !this.state.selectedRowId || this.state.stored && (this.state.stored.runId || this.state.stored.rowId === this.state.selectedRowId)) {
        throw new Error(strings.RepairCreationHelp);
      }
      await this.props.store.repairCreation(this.state.selectedRowId);
      this.setState({ selectedRowId: this.state.stored ? this.state.stored.rowId : 0 });
      await this.refresh();
    });
  }

  public configureEnvironment(): Promise<void> {
    return this.perform(async () => {
      if (this.dirty() || this.state.pendingPackage || this.state.stored && this.state.stored.runId) { throw new Error(strings.SetupBlocked); }
      await this.props.store.configureEnvironment(); await this.refresh(); this.setState({ dataReview: undefined, status: strings.EnvironmentConfirmed });
    });
  }

  public async runStorageSetup(action: () => Promise<void>, refresh: boolean = false): Promise<void> {
    if (this.working || this.state.busy || this.dirty() || this.state.pendingPackage || this.state.viewEditor || this.state.resourceTransfer || this.state.resourceCapture ||
      this.state.stored && this.state.stored.runId) { throw new Error(strings.SetupBlocked); }
    let failure: Error;
    await this.perform(async () => {
      try {
        await action();
        if (refresh) { await this.refresh(); this.setState({ status: strings.AccessApplied }); } else { this.setState({ status: '' }); }
      } catch (error) { failure = error; throw error; }
    });
    if (failure) { throw failure; }
  }

  private logDiagnostic(message: string): void {
    if (this.props.enableDiagnostics === false) { return; }
    console.log('[SolutionInfrastructure] ' + message);
  }

  private async perform(action: () => Promise<void>, operationTitle: string = strings.Working, progressOverride?: ManagerProgress, localFailure: boolean = false): Promise<void> {
    if (this.working) {
      console.error('[SolutionInfrastructure] ' + strings.OperationInProgress);
      if (this.mounted) { this.setState({ error: strings.OperationInProgress }); }
      return;
    }
    this.working = true;
    const errorContext = { solutionId: this.state.design && this.state.design.id || '', target: this.props.store.webUrl, tab: this.state.tab };
    const started = Date.now();
    const previousProgress = this.props.store.onProgress;
    this.props.store.onProgress = progress => {
      if (this.mounted && this.working) { this.setState({ operationProgress: progressOverride || progress }); }
    };
    this.initialBusyReport = this.state.report;
    // Disabling the fieldset can blur the initiating control before componentDidUpdate.
    if (typeof document !== 'undefined') { this.busyReturnFocus = document.activeElement as HTMLElement; }
    this.setState({ busy: true, busyDismissed: false, error: '', errorContext: undefined, status: strings.Working, operationProgress: progressOverride || { phase: 'preparing' },
      operationTitle, elapsed: 0 });
    if (typeof window !== 'undefined' && typeof window.setInterval === 'function') {
      this.busyTimer = window.setInterval(() => {
        if (this.mounted) { this.setState({ elapsed: Math.floor((Date.now() - started) / 1000) }); }
      }, 1000);
    }
    try {
      await action();
    } catch (error) {
      console.error('[SolutionInfrastructure] Operation failed.', error);
      if (this.mounted && !localFailure) { this.setState({ error: error.message || String(error), errorContext, status: '' }); }
    } finally {
      if (this.busyTimer !== undefined) { window.clearInterval(this.busyTimer); this.busyTimer = undefined; }
      this.props.store.onProgress = previousProgress;
      this.working = false;
      if (this.mounted) { this.setState(previous => ({ busy: false, operationProgress: undefined, status: previous.status === strings.Working ? '' : previous.status })); }
      const report = this.state.report;
      if (this.mounted && report && report !== this.initialBusyReport && report.finished &&
          report.solutionId === errorContext.solutionId && (report.target === errorContext.target ||
            (this.state.targets || []).some(target => target.destination.url === report.target))) { this.showRunReport(report); }
    }
  }

  private async refresh(): Promise<void> {
    const connected = await this.props.store.connect();
    const summaries = connected ? await this.props.store.listSolutions() : [];
    if (this.mounted) { this.setState({ connected, summaries, status: '' }); }
    if (connected && this.state.stored) {
      const naming = await this.readNamingState(this.state.stored);
      if (this.mounted) { this.setState(naming); }
    }
  }

  private async readNamingState(stored: StoredSolution): Promise<{ namingLocked: boolean; namingCheckError: string }> {
    try { return { namingLocked: await this.props.store.isNamingLocked(stored), namingCheckError: '' }; } catch (error) {
      console.error('[SolutionInfrastructure] Could not verify Name Decoration availability.', error);
      return { namingLocked: true, namingCheckError: strings.NamingCheckFailed };
    }
  }
  private namingLocked(): boolean { return !!this.state.stored && this.state.namingLocked !== false; }

  private dirty(): boolean {
    return !!this.state.powerPlatformEditing || !!this.state.design && (!this.state.stored || !equal(this.state.design, this.state.stored.definition) ||
      !equal(this.state.captures || [], this.state.stored.captures || []));
  }
  private editable(): boolean { return !this.state.busy && !this.state.dataExport && !this.state.previewAsset && !this.state.pendingPackage && !this.state.resourceTransfer && !this.state.snapshotPublished && !this.state.dataImport && !this.state.existingListImport && !this.state.portableSettingsOpen && !this.state.resolution && !this.state.resourcePicker && !this.state.solutionExport && !this.state.resourceCapture && !this.state.historyRestore && (!this.state.stored || !this.state.stored.runId); }
  private async setStored(stored: StoredSolution, status: string, selectDefaultTarget: boolean = true): Promise<void> {
    const targets = this.props.store.deploymentTargets ? await this.props.store.deploymentTargets(stored.definition.id) : [];
    const targetSettings = this.props.store.deploymentTargetSettings ?
      await this.props.store.deploymentTargetSettings(stored.definition.id) : { defaultTargetId: undefined, etag: '' };
    if (selectDefaultTarget && targets.length && this.props.initialTab !== 'security') {
      const defaultTarget = targets.filter(target => target.id === targetSettings.defaultTargetId)[0];
      if (targetSettings.defaultTargetId && !defaultTarget) { throw new Error(strings.TargetDefaultInvalid); }
      if (defaultTarget && defaultTarget.environment === 'Dev' &&
          (!this.props.store.targetContext || this.props.store.targetContext.id !== defaultTarget.id)) {
        await this.activateTarget(defaultTarget, stored.rowId); return;
      }
    }
    const naming = await this.readNamingState(stored);
    const summaries = await this.props.store.listSolutions();
    if (this.mounted) {
      const tab = this.state.tab === 'pages' && this.state.design && this.state.design.id === stored.definition.id ? 'pages' :
        !this.state.stored || this.state.stored.rowId !== stored.rowId ? this.props.initialTab || 'resources' : this.state.tab;
      this.setState({ stored, targets, powerPlatformEditing: false, defaultTargetId: targetSettings.defaultTargetId, targetRegistryEtag: targetSettings.etag,
        compareControlVersions: undefined, compareControlVersionError: '',
        compareAssets: undefined, compareAssetError: '',
        namingLocked: naming.namingLocked, namingCheckError: naming.namingCheckError,
        targetReview: undefined, targetAcknowledged: false,
        design: clone(stored.definition), captures: clone(stored.captures || []), resourceCapture: undefined, summaries,
        status: status || (selectDefaultTarget && targets.length && !targets.some(target =>
          target.id === targetSettings.defaultTargetId && target.environment === 'Dev') ?
          strings.TargetDefaultMissing : ''), plan: undefined, acknowledged: false,
        inventoryAll: false, historyPreviewOpen: false, editingDocumentId: undefined, previewAsset: undefined,
        confirmation: '', lockToken: stored.runId, stopped: false, exportReviewed: false, resourceExportReview: undefined, historical: undefined, historicalResource: undefined, selectedHistory: undefined, historyRestore: undefined, diff: [], json: '', discard: false, selectedRowId: stored.rowId,
        pageBrowser: undefined, pageSelection: [], pageFilter: '', tab, focusedTab: tab, builtInFields: undefined, builtInResourceId: '', expandedResourceSettingsId: '',
        pendingPackage: undefined, pendingPackageBytes: undefined, packageExisting: undefined, packageReviewed: false, packageConfirmation: '', resourceTransfer: undefined, snapshotPublished: false, dataImport: undefined, resolution: undefined, queuedResolutions: [], securityReview: undefined, applyChildReport: undefined, importedOperations: undefined, importedEvidence: undefined,
        history: [], historyPage: 0, runs: [], runPage: 0, runDetails: {}, historyReport: undefined, resourcePicker: undefined, solutionExport: undefined,
        releases: [], packageSource: 'draft', viewEditor: undefined, pageUploads: [], pageValidation: undefined,
        pageReview: undefined, pageCreation: undefined, pageSetupApproved: undefined, newPageOpen: false, pageEditId: undefined, pageTitle: '', pageFileName: '', pageDescription: '', pageCaptureSummary: '',
        packagePageValidation: undefined, pageUpdatesApproved: false, pageConfirmation: '',
        dataReview: undefined, dataSetId: '', dataCandidates: undefined, dataSelection: [], dataConfirmation: '', productionSamplesApproved: false });
      const binding = stored.definition.resources.some(resource => resource.id === this.state.resourceId) &&
        stored.bindings.filter(value => value.resourceId === this.state.resourceId)[0];
      if (binding) { await this.loadBuiltInColumns(binding); }
    }
  }
    private async activateTarget(context: TargetContext, rowId: number, tab?: ManagerTab): Promise<void> {
      if (this.dirty() || this.state.pendingPackage) {
        throw new Error(strings.TargetSaveBeforeSwitch);
      }
      if (this.props.onTargetSelection) {
        if (tab) { await this.props.onTargetSelection(context, rowId, tab); } else { await this.props.onTargetSelection(context, rowId); }
        return;
      }
      const targetStore = await this.props.store.forTarget(context);
      this.logDiagnostic('Selected deployment target ' + context.id + '. Previous reviews were invalidated.');
      if (this.mounted) {
        this.setState({ targetStore, targetInitialTab: tab, selectedRowId: rowId, plan: undefined, securityReview: undefined,
          compareControlVersions: undefined, compareControlVersionError: '',
          compareAssets: undefined, compareAssetError: '',
          pageReview: undefined, pageCreation: undefined, dataReview: undefined, targetReview: undefined,
          confirmation: '', pageConfirmation: '', dataConfirmation: '', targetAcknowledged: false,
          acknowledged: false, securityAcknowledged: false, queuedResolutions: [], resourceCapture: undefined,
          resolution: undefined, resourcePicker: undefined, historyRestore: undefined, pageValidation: undefined,
          packagePageValidation: undefined, exportReviewed: false });
      }
    }
    private async selectSolution(rowId: number): Promise<void> {
      if (this.props.onSolutionSelection) { await this.props.onSolutionSelection(rowId); return; }
      this.setState({ targetStore: undefined, design: undefined, stored: undefined, targets: [], targetNeedsRefresh: false, targetNotice: '', selectedRowId: rowId, inventoryAll: false, historyPreviewOpen: false }, async () => {
        if (rowId) { await this.perform(async () => this.setStored(await this.props.store.load(rowId), ''), strings.LoadingSolution); } else { this.createLocalSolution(); }
      });
    }
    private createLocalSolution(): void {
      if (!this.state.connected) { return; }
      if (this.props.onSolutionSelection) { this.perform(async () => this.props.onSolutionSelection(0)); return; }
      const design = blankSolution();
      design.management = { intent: 'managed' };
      design.security = {
        groups: [
          { id: 'owners', name: strings.SecurityStarterOwners, description: '' },
          { id: 'members', name: strings.SecurityStarterMembers, description: '' },
          { id: 'readers', name: strings.SecurityStarterReaders, description: '' }
        ],
        profiles: [{ id: 'default-access', name: strings.SecurityNewProfile, mode: 'lockdown', grants: [
          { groupId: 'owners', permission: 'FullControl' }, { groupId: 'members', permission: 'Contribute' },
          { groupId: 'readers', permission: 'Read' }
        ] }], defaultProfileId: 'default-access', overrides: []
      };
      this.setState({ design, stored: undefined, namingLocked: false, namingCheckError: '', targets: [], targetNeedsRefresh: false, targetNotice: '', plan: undefined, targetReview: undefined, resourceId: '', fieldId: '', viewId: '',
        inventoryAll: false, historyPreviewOpen: false,
        securityReview: undefined, securityAcknowledged: false, queuedResolutions: [], resourceCapture: undefined,
        resolution: undefined, dataReview: undefined, dataConfirmation: '', pageConfirmation: '', confirmation: '',
        acknowledged: false, pageUpdatesApproved: false, targetAcknowledged: false,
        historyRestore: undefined, historical: undefined, historicalResource: undefined, selectedHistory: undefined,
        report: undefined, historyReport: undefined, tab: 'settings', focusedTab: 'settings', expandedResourceSettingsId: '',
        error: '', status: strings.Dirty, history: [], exportReviewed: false, selectedRowId: 0, pageBrowser: undefined,
        pageSelection: [], pageFilter: '', historyPage: 0, runs: [], runPage: 0, runDetails: {}, historyResourceId: '',
        resourcePicker: undefined, solutionExport: undefined, packageSource: 'draft', releases: [], documentCategory: '',
        documentDescription: '', pageUploads: [], pageValidation: undefined, pageReview: undefined, pageCreation: undefined,
        newPageOpen: false, pageEditId: undefined, pageTitle: '', pageFileName: '', pageDescription: '' });
    }
    private async reloadTargets(): Promise<void> {
      const stored = await this.props.store.load(this.state.stored.rowId);
      if (stored.rowId !== this.state.stored.rowId || stored.definition.id !== this.state.stored.definition.id) {
        throw new Error(strings.TargetRefreshIdentityChanged);
      }
      const sharedTargets = await this.props.store.sharedDeploymentTargets();
      await this.setStored(stored, '', false);
      this.setState({ sharedTargets, sharedTargetId: '', targetReview: undefined, sharedCatalogReview: undefined,
        targetAcknowledged: false, targetNeedsRefresh: false });
    }
    private renderTargets(): JSX.Element {
      if (!this.state.stored || !this.props.store.deploymentTargets) { return undefined; }
      const context = this.props.store.targetContext;
      const targets = this.state.targets || [];
      const review = this.state.targetReview;
      const environment = this.state.targetEnvironment || (!targets.length ? this.props.store.environment : undefined);
      const blocked = this.state.busy || this.dirty() || !!this.state.pendingPackage;
      const disabled = blocked || !!this.state.targetNeedsRefresh;
      return <section className="sim-targets">
        <h3>{this.state.stored.definition.name}</h3>
        {this.state.targetNotice && <p className="sim-note" role="status">{this.state.targetNotice}</p>}
        {this.state.targetNeedsRefresh && <p className="sim-warning" role="alert">{strings.TargetRefreshRequired}</p>}
        {blocked && <p className="sim-warning" role="status">{this.state.busy ? strings.Working :
          this.dirty() ? strings.TargetSaveBeforeRegistration : strings.TargetPackageBeforeRegistration}</p>}
        <div className="sim-toolbar">
          {this.button(strings.GlobalReload, 'Refresh', () => this.perform(() => this.reloadTargets()), blocked)}
        </div>
        <p className="sim-target" role="status"><strong>{strings.TargetSelected}: </strong>
          {context ? context.label + ' | ' + context.destination.url + ' | ' + context.environment :
            targets.length ? strings.TargetChooseRegistered : strings.TargetLegacy}</p>
        {!!targets.length && !targets.some(target => target.id === this.state.defaultTargetId && target.environment === 'Dev') &&
          <p className="sim-warning" role="status">{strings.TargetDefaultMissing}</p>}
        <p className="sim-note">{strings.TargetDefaultHelp}</p>
        {!!targets.length && <label className="sim-input">{strings.TargetAuthoring}
          <select value={context && context.id === this.state.defaultTargetId && context.environment === 'Dev' ? context.id : ''} disabled={disabled}
            onChange={event => {
              const target = targets.filter(value => value.id === event.currentTarget.value)[0];
              if (target) { this.perform(async () => this.activateTarget(target, this.state.stored.rowId)); }
            }}>
            {(!context || context.id !== this.state.defaultTargetId || context.environment !== 'Dev') &&
              <option value="" aria-selected={true}>{strings.TargetChooseRegistered}</option>}
            {targets.filter(target => target.id === this.state.defaultTargetId && target.environment === 'Dev').map(target =>
              <option key={target.id} value={target.id} aria-selected={!!context && context.id === target.id}>{target.label + ' | ' + target.environment + ' | ' + target.destination.url}</option>)}
          </select>
        </label>}
        {this.state.stored.targetExecutionDraft && <p className="sim-warning">{strings.TargetExecutionDraft}</p>}
        <fieldset disabled={disabled}>
          <legend>{strings.SolutionAssignTarget}</legend>
          <p>{strings.SolutionAssignTargetHelp}</p>
          {!targets.length && <p>{strings.GlobalLegacyFirst}</p>}
          <label className="sim-input">{strings.GlobalChooseTarget}
            <select value={this.state.sharedTargetId || ''} onChange={event => this.setState({
              sharedTargetId: event.currentTarget.value, targetReview: undefined, targetAcknowledged: false
            })}>
              <option value="" aria-selected={!this.state.sharedTargetId}>{strings.GlobalChooseTarget}</option>
              {(this.state.sharedTargets || []).map(target => {
                const enabled = targets.some(value => value.destination.siteId === target.destination.siteId && value.destination.webId === target.destination.webId);
                return <option key={target.id} value={target.id} disabled={enabled} aria-selected={this.state.sharedTargetId === target.id}>
                  {target.label + ' | ' + target.environment + ' | ' + target.destination.url + (enabled ? ' (' + strings.SolutionTargetAssigned + ')' : '')}
                </option>;
              })}
            </select>
          </label>
          <div className="sim-toolbar">
            {this.button(strings.SolutionReviewTarget, 'Search', () => this.perform(async () => {
              const targetReview = await this.props.store.reviewSharedTargetForSolution(this.state.stored, this.state.sharedTargetId);
              this.setState({ targetReview, targetAcknowledged: false });
            }), disabled || !this.state.sharedTargetId)}
          </div>
        </fieldset>
        {!targets.length && <details>
          <summary>{strings.TargetUpgrade}</summary>
          <p>{strings.SolutionInitialTargetHelp}</p>
          <div className="sim-form-grid">
            <label className="sim-input">{strings.TargetLabel}<input value={this.state.targetLabel || ''} maxLength={120} disabled={disabled}
              onChange={event => this.setState({ targetLabel: event.currentTarget.value, targetReview: undefined })} /></label>
            <label className="sim-input">{strings.EnvironmentType}<select disabled={disabled} value={environment || ''}
              onChange={event => this.setState({ targetEnvironment: event.currentTarget.value as DeploymentEnvironment, targetReview: undefined })}>
              <option value="" aria-selected={!environment}>-</option>{['Dev', 'Test', 'Production'].map(value => <option key={value} value={value} aria-selected={environment === value}>{strings['Environment' + value]}</option>)}
            </select></label>
          </div>
          {this.button(strings.TargetReview, 'Search', () => this.perform(async () => {
            const targetReview = await this.props.store.reviewDeploymentTarget(this.state.stored, this.state.targetLabel || '',
              this.props.store.storageWebUrl || this.props.store.webUrl, environment);
            this.setState({ targetReview, targetAcknowledged: false });
          }), disabled)}
        </details>}
        {review && <fieldset disabled={disabled}>
          <legend>{strings.GlobalReviewedTarget}</legend>
          <p><strong>{review.context.label} | {review.context.destination.url} | {review.context.environment}</strong></p>
          <p>{strings.TargetNativeIdentity}: {review.context.destination.siteId} / {review.context.destination.webId}</p>
          <p>{strings.TargetPreservedState}: {review.bindings.length} / {review.captures.length} / {review.runId || '-'}</p>
          <ul>{review.bindings.map(binding => <li key={binding.resourceId}>{binding.resourceId} | {binding.listId} | {binding.url}</li>)}</ul>
          <ul>{review.definition.pages.map(page => <li key={page.id}>
            {page.title} | {page.serverRelativeUrl} → {pageTarget(page, review.context.destination.url)}
          </li>)}</ul>
          <p>{strings.GlobalEnableScope}</p>
          <label className="sim-check"><input type="checkbox" checked={!!this.state.targetAcknowledged} aria-checked={!!this.state.targetAcknowledged}
            onChange={event => this.setState({ targetAcknowledged: event.currentTarget.checked })} />{strings.TargetRegistrationAcknowledgment}</label>
          {this.button(strings.TargetRegister, 'CheckMark', () => this.perform(async () => {
            const selected = await this.props.store.registerDeploymentTarget(this.state.stored, review, this.state.targetAcknowledged);
            this.setState({ targetReview: undefined, targetAcknowledged: false, sharedTargetId: '', sharedCatalogReview: undefined,
              targetNeedsRefresh: true, targetNotice: strings.TargetRegisteredNotice.replace('{0}', selected.label) });
            await this.reloadTargets();
          }), disabled || !this.state.targetAcknowledged)}
        </fieldset>}
        <section className="sim-registered-targets" aria-label={strings.GlobalRegisteredTargets}>
          <h4>{strings.GlobalRegisteredTargets}</h4>
          <p>{strings.GlobalPublishHelp}</p>
          {!targets.length && <p>{strings.TargetNoneRegistered}</p>}
          <ul className="sim-target-list">{targets.map(target => {
            const published = (this.state.sharedTargets || []).some(value =>
              value.destination.siteId === target.destination.siteId && value.destination.webId === target.destination.webId);
            return <li key={target.id}>
            <div className="sim-target-details"><strong>{target.label}</strong>
              {target.id === this.state.defaultTargetId && <span className="sim-note">{strings.TargetDefaultBadge}</span>}
              <span>{target.environment + ' | ' + target.destination.url}</span>
              <span className="sim-note">{published ? strings.GlobalAlreadyPublished : strings.GlobalNotPublished}</span>
            </div>
            {this.button(strings.TargetSetDefault, 'FavoriteStar', () => this.perform(async () => {
              await this.props.store.setDefaultDeploymentTarget(this.state.stored, target.id, this.state.targetRegistryEtag);
              this.setState({ targetNeedsRefresh: true, targetNotice: strings.TargetDefaultSaved.replace('{0}', target.label),
                plan: undefined, queuedResolutions: [], securityReview: undefined, acknowledged: false, confirmation: '' });
              await this.reloadTargets();
              await this.activateTarget(target, this.state.stored.rowId);
            }), disabled || !!this.state.stored.runId || target.environment !== 'Dev' || target.id === this.state.defaultTargetId || !this.state.targetRegistryEtag)}
            {this.button(strings.GlobalReviewPublish, 'Upload', () => this.perform(async () => {
              const sharedCatalogReview = await this.props.store.importSharedDeploymentTarget(this.state.stored.definition.id, target.id);
              this.setState({ sharedCatalogReview });
            }), disabled || published)}
          </li>; })}</ul>
          {this.state.sharedCatalogReview && <fieldset disabled={disabled}><legend>{strings.GlobalReviewedTarget}</legend>
            <p>{this.state.sharedCatalogReview.target.label + ' | ' + this.state.sharedCatalogReview.target.destination.url}</p>
            <p>{strings.GlobalCatalogOnly}</p>
            {this.button(strings.GlobalConfirmAdd, 'CheckMark', () => this.perform(async () => {
              await this.props.store.addSharedDeploymentTarget(this.state.sharedCatalogReview, true);
              this.setState({ sharedCatalogReview: undefined, targetNeedsRefresh: true, targetNotice: strings.GlobalCatalogAdded });
              await this.reloadTargets();
            }), disabled)}
          </fieldset>}
        </section>
      </section>;
    }
  private change(mutator: (definition: SolutionDefinition) => void): void {
    if (!this.editable() || !this.state.design) { return; }
    const before = this.state.design;
    const design = clone(before);
    mutator(design);
    if (design.naming !== before.naming && this.namingLocked()) {
      console.error('[SolutionInfrastructure] ' + strings.NamingLockedHelp);
      this.setState({ error: strings.NamingLockedHelp }); return;
    }
    let renameError = '';
    design.resources.forEach(resource => {
      const previous = before.resources.filter(value => value.id === resource.id)[0];
      if (previous && !this.isResourceBound(resource.id) && resource.url === previous.url &&
          previous.url === suggestedResourceUrl(before, previous)) {
        resource.url = suggestedResourceUrl(design, resource);
      }
      resource.fields.forEach(field => {
        const previousField = previous && previous.fields.filter(value => value.id === field.id)[0];
        if (!previousField || this.isFieldBound(resource.id, field.id) || renameError) { return; }
        const followsSuggestion = followsSuggestedFieldName(previousField.title, previousField.internalName) ||
          previousField.internalName === 'NewField' && previousField.title === 'New field';
        if (field.title !== previousField.title && field.internalName === previousField.internalName && followsSuggestion) {
          field.internalName = suggestedFieldName(field.title, resource.fields.filter(value => value.id !== field.id).map(value => value.internalName));
        }
        const sharedPreviousName = previous && previous.fields.some(value =>
          value.id !== field.id && value.internalName.toLowerCase() === previousField.internalName.toLowerCase());
        if (field.internalName !== previousField.internalName && !sharedPreviousName) {
          renameError = renameDraftFieldReferences(design, resource, previousField.internalName, field.internalName);
        }
      });
    });
    if (renameError) {
      console.error('[SolutionInfrastructure] ' + renameError);
      this.setState({ error: renameError });
      return;
    }
    pruneSampleDocuments(design);
    this.setState({ design, pageUploads: (this.state.pageUploads || []).filter(upload => design.documents.some(document => document.id === upload.document.id)),
      plan: undefined, queuedResolutions: [], securityReview: undefined, securityAcknowledged: false, acknowledged: false, confirmation: '', exportReviewed: false, status: strings.Dirty, json: '',
      pageValidation: undefined, definitionCheck: undefined, pageReview: undefined, pageCreation: undefined, pageSetupApproved: undefined, pageCaptureSummary: '',
      pageUpdatesApproved: false, pageConfirmation: '',
      dataReview: undefined, dataCandidates: undefined, dataSelection: [], dataConfirmation: '', productionSamplesApproved: false });
  }
  private isResourceBound(resourceId: string): boolean {
    return !!this.state.stored && this.state.stored.bindings.some(binding => binding.resourceId === resourceId) ||
      (this.state.captures || []).some(capture => capture.resourceId === resourceId);
  }
  private isFieldBound(resourceId: string, fieldId: string): boolean {
    const pending = (this.state.captures || []).filter(value => value.resourceId === resourceId)[0];
    const binding = pending ? pending.binding : this.state.stored && this.state.stored.bindings.filter(value => value.resourceId === resourceId)[0];
    return !!binding && !!binding.fields[fieldId];
  }
  private async loadBuiltInColumns(binding: Binding): Promise<void> {
    const fields = await this.props.store.readBuiltInColumns(binding);
    if (this.mounted && this.state.resourceId === binding.resourceId && this.state.stored &&
        this.state.stored.bindings.some(value => value.resourceId === binding.resourceId && value.listId === binding.listId)) {
      this.setState({ builtInFields: fields, builtInResourceId: binding.resourceId });
    }
  }
  private async selectResource(resourceId: string): Promise<void> {
    this.setState({ resourceId, fieldId: '', viewId: '', builtInFields: undefined, builtInResourceId: '', expandedResourceSettingsId: '', resourceExportReview: undefined });
    const binding = this.state.stored && this.state.stored.bindings.filter(value => value.resourceId === resourceId)[0];
    if (binding) {
      await this.perform(async () => {
        await this.loadBuiltInColumns(binding);
        this.setState({ status: '' });
      });
    }
  }
  private changeTitleMetadata(property: 'title' | 'description', value?: string): void {
    this.changeResource(resource => {
      const field: BuiltInColumnOverride = (resource.builtInOverrides || [])[0] || { internalName: 'Title' };
      if (value === undefined) { delete field[property]; } else { field[property] = value; }
      resource.builtInOverrides = field.title !== undefined || field.description !== undefined ? [field] : [];
    });
  }
  private async useTitleDefaults(resourceId: string): Promise<void> {
    let defaults: BuiltInColumnOverride;
    await this.perform(async () => { defaults = await this.props.store.titleDefaults(); });
    if (defaults && this.state.resourceId === resourceId) {
      this.changeResource(resource => resource.builtInOverrides = [defaults]);
    }
  }
  private resource(): ResourceDefinition {
    return this.state.design && this.state.design.resources.filter(resource => resource.id === this.state.resourceId)[0];
  }
  private changeResource(mutator: (resource: ResourceDefinition) => void): void {
    this.change(design => {
      const resource = design.resources.filter(value => value.id === this.state.resourceId)[0];
      if (resource) { mutator(resource); }
    });
  }
  private changeField(mutator: (field: FieldDefinition) => void): void {
    this.changeResource(resource => {
      const field = resource.fields.filter(value => value.id === this.state.fieldId)[0];
      if (field) { mutator(field); }
    });
  }
  private getCommandButtonClass(className: string = '', mode: string = this.props.buttonDisplayMode): string {
    return className + ' gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '');
  }
  private renderCommandContent(iconName: string, label: string, mode: string = this.props.buttonDisplayMode): React.ReactNode {
    if (mode === 'text') { return label; }
    return <span className="gc-command-content"><i className={'ms-Icon ms-Icon--' + iconName} aria-hidden="true" />
      <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span></span>;
  }
  private button(label: string, icon: string, onClick: () => void, disabled: boolean = false): JSX.Element {
    return <button type="button" className={this.getCommandButtonClass()} title={label} aria-label={label}
      disabled={this.state.busy || disabled} onClick={onClick}>{this.renderCommandContent(icon, label)}</button>;
  }
  private removeButton(label: string, onClick: () => void): JSX.Element {
    return <button type="button" className={this.getCommandButtonClass('sim-remove gc-compact-icon-button', 'icon')} title={label} aria-label={label}
      disabled={!this.editable()} onClick={onClick}>{this.renderCommandContent('Cancel', label, 'icon')}</button>;
  }
  private text(label: string, value: string, onChange: (value: string) => void, multiline: boolean = false, disabled: boolean = false): JSX.Element {
    return <label className="sim-input">{label}{multiline
      ? <textarea value={value} disabled={!this.editable() || disabled} onChange={event => onChange(event.currentTarget.value)} />
      : <input type="text" value={value} disabled={!this.editable() || disabled} onChange={event => onChange(event.currentTarget.value)} />}</label>;
  }
  private check(label: string, checked: boolean, onChange: (value: boolean) => void, disabled: boolean = false): JSX.Element {
    return <label className="sim-check"><input type="checkbox" checked={checked} aria-checked={checked} disabled={this.state.busy || disabled}
      onChange={event => onChange(event.currentTarget.checked)} />{label}</label>;
  }
  private select(label: string, value: string, options: { key: string; text: string; disabled?: boolean }[], onChange: (value: string) => void, disabled: boolean = false): JSX.Element {
    return <label className="sim-input">{label}<select value={value} disabled={!this.editable() || disabled}
      onChange={event => onChange(event.currentTarget.value)}>{options.map(option => <option key={option.key} value={option.key} disabled={option.disabled} aria-selected={value === option.key}>{option.text}</option>)}</select></label>;
  }

  private resourceExportReviewed(): boolean {
    const resource = this.resource();
    const review = this.state.resourceExportReview;
    return !!resource && !!review && review.solutionId === this.state.design.id && equal(resource, review.definition);
  }
  private download(name: string, data: Object, resourceOnly: boolean = false, datasetId?: string): void {
    const pending = this.state.dataExport;
    const dataset = datasetId && this.state.design.dataSets.filter(value => value.id === datasetId)[0];
    const reviewed = datasetId ? !!pending && pending.reviewed && pending.datasetId === datasetId && this.state.dataSetId === datasetId &&
      pending.context === this.dataContextKey() && equal(pending.base, this.state.design) && !!dataset &&
      equal(data, JSON.parse(dataFileRows(this.state.design, dataset))) :
      resourceOnly ? this.resourceExportReviewed() && equal(data, resourceExportDefinition(this.state.design, this.resource())) : this.state.exportReviewed;
    if (!reviewed) { throw new Error(resourceOnly ? strings.ResourceExportHelp : strings.ExportReview); }
    const url = URL.createObjectURL(new Blob([JSON.stringify(data, undefined, 2)], { type: 'application/json;charset=utf-8' }));
    const anchor = document.createElement('a');
    anchor.href = url; anchor.download = name;
    document.body.appendChild(anchor); anchor.click(); document.body.removeChild(anchor);
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  private readUpload(event: React.FormEvent<HTMLInputElement>, resourceOnly: boolean): void {
    const input = event.currentTarget;
    const file = input.files && input.files[0];
    input.value = '';
    if (!file) { return; }
    this.perform(async () => {
      if (!resourceOnly && (this.dirty() || this.state.pendingPackage || this.state.stored &&
          (this.state.stored.runId || pendingColumnResolution(this.state.stored.definition)))) {
        throw new Error(strings.SaveBeforePackage);
      }
      if (file.size > (resourceOnly ? 1000000 : 5000000)) { throw new Error('JSON upload exceeds the size limit.'); }
      const content = await this.readTextFile(file);
      if (resourceOnly) {
        const resource = parseResource(content);
        if (this.state.resourceTransfer) { throw new Error(strings.ResourceTransferLocked); }
        this.resourceReturnFocus = this.importResourceButton;
        const conflict = this.state.design.resources.some(existing => existing.id === resource.id);
        const candidate = clone(resource); candidate.url = suggestedResourceUrl(this.state.design, candidate);
        const collision = this.state.design.resources.some(existing => existing.url.toLowerCase() === candidate.url.toLowerCase() ||
          resourceTitle(this.state.design, existing).toLowerCase() === resourceTitle(this.state.design, candidate).toLowerCase());
        if (conflict || collision) {
          this.setState({ resourceTransfer: { source: resource, base: clone(this.state.design), conflict }, status: '' });
        } else {
          this.applyResourceImport(resource);
        }
      } else {
        const design = parseSolution(content);
        const existing = this.state.summaries.filter(row => row.SolutionId === design.id)[0];
        const stored = existing ? await this.props.store.load(existing.Id) : undefined;
        if (stored && stored.runId) { throw new Error('This solution is locked. Recover it before importing a new draft.'); }
        design.releaseId = '';
        this.setState({ design, stored, resourceId: '', fieldId: '', viewId: '', plan: undefined, history: [], historyPage: 0, runs: [], runPage: 0, runDetails: {}, report: undefined, historyReport: undefined,
          exportReviewed: false, status: strings.Imported, lockToken: '', selectedRowId: stored ? stored.rowId : 0, pageBrowser: undefined, pageSelection: [], pageFilter: '',
          tab: 'settings', focusedTab: 'settings', expandedResourceSettingsId: '', packageSource: 'draft', releases: [],
          pageUploads: [], pageValidation: undefined, pageReview: undefined, pageCreation: undefined,
          newPageOpen: false, pageEditId: undefined, pageTitle: '', pageFileName: '', pageDescription: '' });
      }
    });
  }

  private openResourceCopy(): void {
    if (!this.editable() || !this.resource()) {
      console.error('[SolutionInfrastructure] ' + strings.ResourceTransferLocked);
      this.setState({ error: strings.ResourceTransferLocked }); return;
    }
    this.resourceReturnFocus = this.duplicateResourceButton;
    this.setState({ resourceTransfer: { source: clone(this.resource()), base: clone(this.state.design), conflict: false }, captureWarnings: [], captureSystemColumns: [], error: '' });
  }
  private openResourceTools(schema: boolean): void {
    this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    this.setState({ copyStructureOpen: !schema, resourceSchemaOpen: schema, error: '', captureWarnings: [], captureSystemColumns: [] });
  }
  private captureStructure(): Promise<void> {
    return this.perform(async () => {
      validateSolution(this.state.design);
      const result = await this.props.store.captureResource(this.state.design, this.state.captureId, this.state.stored ? this.state.stored.bindings : []);
      this.resourceReturnFocus = this.utilityReturnFocus;
      this.setState({ copyStructureOpen: false, resourceTransfer: { source: result.resource, base: clone(this.state.design), conflict: false },
        captureWarnings: result.warnings, captureSystemColumns: result.systemColumns || [], status: '', plan: undefined, exportReviewed: false });
    }, strings.ResourceCopyProgress);
  }
  private closeResourceTransfer(): void {
    this.setState({ resourceTransfer: undefined, captureWarnings: [], captureSystemColumns: [] }, () => { if (this.resourceReturnFocus) { this.resourceReturnFocus.focus(); } });
  }
  private applyResourceImport(definition: ResourceDefinition, copy: boolean = false): void {
    const resource = clone(definition);
    const design = clone(this.state.design);
    const index = design.resources.map(value => value.id).indexOf(resource.id);
    const existing = index >= 0 && design.resources[index];
    if (!copy) {
      if (existing && this.isResourceBound(resource.id)) {
        if (existing.kind !== resource.kind) { throw new Error('Lists and Libraries > ' + existing.name + ': Import cannot change the type of a provisioned list/library.'); }
        resource.url = existing.url;
      } else { resource.url = suggestedResourceUrl(design, resource); }
    }
    if (index >= 0) { design.resources[index] = resource; } else { design.resources.push(resource); }
    validateSolution(design);
    this.setState({ design, resourceId: resource.id, fieldId: '', viewId: '', plan: undefined, acknowledged: false,
      exportReviewed: false, resourceExportReview: undefined, resourceTransfer: undefined, captureWarnings: [], captureSystemColumns: [], status: copy ? strings.ResourceCopyCreated : strings.Imported, json: '',
      pageValidation: undefined, pageReview: undefined, pageUpdatesApproved: false, pageConfirmation: '',
      dataReview: undefined, dataCandidates: undefined, dataSelection: [], dataConfirmation: '', productionSamplesApproved: false,
      tab: 'resources', focusedTab: 'resources', expandedResourceSettingsId: '' },
      () => { if (this.resourceReturnFocus) { this.resourceReturnFocus.focus(); } });
  }
  private commitResourceTransfer(action: 'update' | 'copy', name?: string, url?: string): void {
    const transfer = this.state.resourceTransfer;
    if (!transfer || this.working || this.state.busy || this.state.pendingPackage || this.state.stored && this.state.stored.runId) {
      throw new Error(strings.ResourceTransferLocked);
    }
    if (!equal(transfer.base, this.state.design)) { throw new Error(strings.ResourceTransferChanged); }
    if (action === 'update') {
      if (!transfer.conflict) { throw new Error(strings.ResourceTransferChanged); }
      this.applyResourceImport(transfer.source);
    } else {
      this.applyResourceImport(copyResourceDefinition(this.state.design, transfer.source, name, url), true);
    }
  }

  private readTextFile(file: File): Promise<string> {
    return new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(new Error('Could not read the selected file.'));
      reader.onabort = () => reject(new Error('File upload was cancelled.'));
      reader.readAsText(file);
    });
  }

  private async save(): Promise<void> {
    if (this.state.powerPlatformEditing) { throw new Error(strings.PPSaveLocalFirst); }
    const stored = await this.props.store.save(this.state.design, this.state.stored, this.state.pageUploads || [], this.state.captures || []);
    await this.setStored(stored, strings.Saved);
  }

  private async readBytes(file: File, maximum: number): Promise<Uint8Array> {
    if (file.size > maximum) { throw new Error(strings.FileSizeExceeded); }
    return new Promise<Uint8Array>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        if (!(reader.result instanceof ArrayBuffer)) { reject(new Error(strings.FileReadFailed)); return; }
        resolve(new Uint8Array(reader.result));
      };
      reader.onerror = () => reject(new Error(strings.FileReadFailed));
      reader.onabort = () => reject(new Error(strings.FileReadFailed));
      reader.readAsArrayBuffer(file);
    });
  }

  private downloadBytes(name: string, bytes: Uint8Array, type: string = 'application/octet-stream'): void {
    const url = URL.createObjectURL(new Blob([bytes], { type }));
    const anchor = document.createElement('a');
    anchor.href = url; anchor.download = name; anchor.target = '_blank'; anchor.rel = 'noopener noreferrer';
    document.body.appendChild(anchor); anchor.click(); document.body.removeChild(anchor);
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  private readDocumentUpload(event: React.FormEvent<HTMLInputElement>): void {
    const input = event.currentTarget;
    const file = input.files && input.files[0];
    input.value = '';
    if (!file) { return; }
    const previousId = this.replacingDocumentId;
    this.perform(async () => {
      if (!this.state.stored || this.dirty() || this.state.pendingPackage || this.state.stored.runId) { throw new Error(strings.SaveBeforeDocuments); }
      const previous = (this.state.stored.definition.documents || []).filter(document => document.id === previousId)[0];
      const bytes = await this.readBytes(file, maxDocumentBytes);
      const stored = await this.props.store.uploadDocument(this.state.stored, file.name, bytes,
        previous ? previous.category : this.state.documentCategory, previous ? previous.description : this.state.documentDescription, previousId);
      await this.setStored(stored, strings.DocumentSaved);
    });
  }

  private readPackageUpload(event: React.FormEvent<HTMLInputElement>): void {
    const input = event.currentTarget;
    const file = input.files && input.files[0];
    if (file && /\.json$/i.test(file.name)) { this.readUpload(event, false); return; }
    input.value = '';
    if (!file) { return; }
    this.perform(async () => {
      if (this.dirty() || this.state.pendingPackage || this.state.stored &&
          (this.state.stored.runId || pendingColumnResolution(this.state.stored.definition))) { throw new Error(strings.SaveBeforePackage); }
      const pendingPackageBytes = await this.readBytes(file, maxPackageBytes);
      const value = await importPackage(pendingPackageBytes);
      const summaries = await this.props.store.listSolutions();
      const match = summaries.filter(row => row.SolutionId.toLowerCase() === value.solution.id.toLowerCase())[0];
      const existing = match ? await this.props.store.load(match.Id) : undefined;
      if (existing && (existing.runId || existing.definition.id !== value.solution.id)) { throw new Error(strings.PackageDestinationLocked); }
      const packagePageValidation = value.solution.pages.length ? await this.props.store.validatePages(value.solution, existing ? existing.bindings : [], value.contents) : undefined;
      const packageAssetValidation = solutionAssets(value.solution).length ? await this.props.store.validateAssets(value.solution, value.contents) : undefined;
      this.setState({ pendingPackage: value, pendingPackageBytes, packageExisting: existing, packageReviewed: false, packageConfirmation: '', packagePageValidation, packageAssetValidation,
        pageReview: undefined, pageValidation: undefined, pageUpdatesApproved: false, pageConfirmation: '', status: strings.PackageReviewHelp });
    });
  }

  private async refreshReleases(): Promise<ReleaseSummary[]> {
    const releases = this.state.stored ? await this.props.store.publishedReleases(this.state.stored) : [];
    this.setState({ releases, status: '' });
    return releases;
  }

  private renderPackageReview(): JSX.Element {
    const value = this.state.pendingPackage;
    if (!value) { return undefined; }
    const documents = value.solution.documents || [];
    return <section className="sim-package-review" aria-label={strings.PackageReview}>
      <h2>{strings.PackageReview}: {value.solution.name}</h2>
      {value.portableSettings && <p className="sim-note">{strings.PackagePortableImportNotice}</p>}
      <p className="sim-warning">{this.state.packageExisting ? strings.ImportLocalUpdate : strings.PPImportReset}</p>
      <details><summary>{strings.ImportIdentityReview}</summary>
        <p>{strings.ImportIdentityHelp}</p>
        <div className="sim-table-scroll"><table><thead><tr><th>{strings.DocumentName}</th><th>{strings.ImportIdentityType}</th><th>{strings.Status}</th></tr></thead>
          <tbody>{importIdentityChanges(value.solution, this.state.packageExisting && this.state.packageExisting.definition).map(item =>
            <tr key={item.kind + '/' + item.id}><td>{item.name}</td>
              <td>{strings['ImportIdentityKind' + item.kind.replace(/ /g, '')]}</td>
              <td>{strings['ImportIdentityState' + item.state]}</td></tr>)}</tbody>
        </table></div>
      </details>
      <p>{strings.PackageReviewHelp}</p><p>{this.props.store.webUrl} / {value.solution.id}</p>
      <p className="sim-warning">{this.state.packageExisting ? strings.PackageReplaceWarning : strings.PackageNewWarning}</p>
      <p>{value.solution.resources.length} {strings.Resources}; {documents.length} {strings.Documents}</p>
      {!!(value.solution.powerPlatform || []).length && <section><h3>{strings.PowerPlatform}</h3>
        <p className="sim-warning">{strings.PPImportInventoryHelp}</p>
        {!this.props.store.powerPlatformReady && <p className="sim-warning">{strings.PPStorageRequired}</p>}
        <ul>{value.solution.powerPlatform.map(artifact => <li key={artifact.id}>{artifact.name + ' | ' + artifact.version +
          ' | ' + strings.DocumentRevision + ' ' + artifact.revision + ' | SHA256: ' + artifact.sha256}
          <ul>{artifact.components.map(component => <li key={component.id}>{component.kind + ': ' + component.name}</li>)}</ul>
          <p>{artifact.dependencies.length + ' ' + strings.PPDependencies}</p>
        </li>)}</ul>
      </section>}
      {value.migration && <div className="sim-warning"><h3>{strings.MigrationStageOnly}</h3>
        <p>{strings.MigrationStageHelp}</p>
        <p>{value.migration.completeness}; {value.migration.resources.reduce((total, resource) => total + resource.rows.length, 0)} {strings.MigrationRows};
          {' ' + value.migration.files.length} {strings.MigrationFiles}. {strings.MigrationManifestHash} {value.migration.fingerprint}</p>
        <details><summary>{strings.MigrationPackageInventory}</summary><pre>{JSON.stringify(value.migration, undefined, 2)}</pre></details>
      </div>}
      {value.operations && <details><summary>{strings.OperationsTransfer}</summary><p className="sim-warning">{strings.OperationsSensitivity} {strings.OperationsSourceOnly}</p>
        <p>{strings.OperationsArchive}. {strings.OperationsReviewConflicts} {strings.OperationsApplyIssues}.</p>
        <pre>{JSON.stringify(value.operations, undefined, 2)}</pre>
      </details>}
      {!!(value.solution.dataSets || []).length && <div>
        <p className="sim-warning">{strings.DataPackageWarning}</p>
        <h3>{strings.DataSets} ({value.solution.dataSets.length})</h3>
        <ul>{value.solution.dataSets.map(dataset => <li key={dataset.id}>
          {dataset.name} - {dataset.purpose === 'reference' ? strings.DataReference : strings.DataSample} - {dataset.rows.length} {strings.DataRows}
          {' - ' + dataset.environments.map(environment => strings['Environment' + environment]).join(', ')}
        </li>)}</ul>
      </div>}
      {this.renderPageValidation(this.state.packagePageValidation)}
      {this.state.packageAssetValidation && <div><p className="sim-warning">{strings.AssetPackageFolderNotice}</p>
        {!this.props.store.environmentReady && <p className="sim-warning">{strings.AssetEnvironmentRequired}</p>}
        <AssetReviewSummary plan={this.state.packageAssetValidation} /></div>}
      <details><summary>{strings.Json}</summary><pre>{JSON.stringify(value.solution, undefined, 2)}</pre></details>
      <ul>{documents.map(document => <li key={document.id}>{document.name} - {document.size} bytes - {strings.DocumentRevision} {document.revision}
        {this.button(strings.DownloadDocument + ': ' + document.name, 'Download', () => this.perform(async () => {
          const content = value.contents.filter(item => item.document.id === document.id)[0];
          this.downloadBytes(document.name, content.bytes);
          this.setState({ status: '' });
        }))}
      </li>)}</ul>
      {!!documents.length && !this.props.store.documentsReady && <p className="sim-warning">{strings.DocumentsSetup}</p>}
      {this.check(strings.PackageReviewed, this.state.packageReviewed, checked => this.setState({ packageReviewed: checked }))}
      <label className="sim-input">{strings.PackageConfirmName}{this.requiredSolutionName(value.solution.name)}<input value={this.state.packageConfirmation} disabled={this.state.busy}
        onChange={event => this.setState({ packageConfirmation: event.currentTarget.value })} /></label>
      <div className="sim-toolbar">
        {this.button(strings.ConfirmPackageImport, 'Upload', () => this.perform(async () => {
          if (!this.state.packageReviewed || !solutionNameMatches(this.state.packageConfirmation, value.solution.name) || this.dirty()) { throw new Error(strings.PackageReviewHelp); }
          if (this.state.packageAssetValidation && (this.state.packageAssetValidation.blockers.length || !this.props.store.environmentReady)) {
            throw new Error(strings.AssetValidationBlocked);
          }
          const stored = await this.props.store.importSolutionPackage(value, this.state.packageExisting, this.state.pendingPackageBytes);
          if (value.operations) { await this.props.store.archiveOperations(stored, value.operations); }
          if (this.props.store.targetContext && !stored.targetContext && this.props.onSolutionSelection) {
            this.setState({ pendingPackage: undefined, pendingPackageBytes: undefined });
            if (value.portableSettings) {
              this.setState({ importedPortableSettings: value.portableSettings, portableImportStored: stored, portableSettingsOpen: true });
              return;
            }
            await this.props.onSolutionSelection(stored.rowId);
            return;
          }
          await this.setStored(stored, strings.PackageImported, !value.portableSettings);
          if (value.portableSettings) {
            this.setState({ importedPortableSettings: value.portableSettings, portableImportStored: undefined, portableSettingsOpen: true });
          }
          if (value.operations) {
            this.setState({ importedOperations: value.operations, importedEvidence: value.issueAttachments, tab: 'inventory', focusedTab: 'inventory', inventoryView: 'evidence' });
            this.setState({ stored: await this.props.store.load(stored.rowId) });
          } else { this.setState({ tab: 'documents', focusedTab: 'documents' }); }
          this.setState({ resourceId: '', fieldId: '', viewId: '' });
        }), !this.state.packageReviewed || !solutionNameMatches(this.state.packageConfirmation, value.solution.name) ||
          !!(value.solution.powerPlatform || []).length && !this.props.store.powerPlatformReady ||
          !!documents.length && !this.props.store.documentsReady || !!this.state.packageAssetValidation &&
          (!!this.state.packageAssetValidation.blockers.length || !this.props.store.environmentReady))}
        {this.button(strings.CancelPackageImport, 'Cancel', () => this.setState({ pendingPackage: undefined, pendingPackageBytes: undefined, packageExisting: undefined,
          packageReviewed: false, packageConfirmation: '', status: '' }))}
      </div>
    </section>;
  }

  private renderDocuments(): JSX.Element {
    const assetIds = solutionAssets(this.state.design).map(asset => asset.id);
    const documents = (this.state.design.documents || []).filter(document => !document.sample && assetIds.indexOf(document.id) < 0);
    const canChange = this.editable() && !!this.state.stored && !this.dirty() && this.props.store.documentsReady;
    return <section><h2>{strings.Documents}</h2><p>{strings.DocumentsHelp}</p>
      {!this.props.store.documentsReady && <div className="sim-warning"><p>{strings.DocumentsSetup}</p>
        {this.props.onOpenSettings && this.button(strings.OpenSettings, 'Settings', this.props.onOpenSettings)}
      </div>}
      {(!this.state.stored || this.dirty()) && <p className="sim-note">{strings.SaveBeforeDocuments}</p>}
      {!canChange && this.state.stored && !this.dirty() && this.props.store.documentsReady &&
        <p className="sim-note" role="status">{this.state.busy ? strings.OperationInProgress :
          this.state.stored.runId ? strings.DocumentsRunLocked : strings.DocumentsDialogLocked}</p>}
      <div className="sim-grid">
        {this.select(strings.DocumentCategory, this.state.documentCategory, documentCategoryOptions(), value => this.setState({ documentCategory: value }))}
        {this.text(strings.DocumentDescription, this.state.documentDescription, value => this.setState({ documentDescription: value }), true)}
      </div>
      <div className="sim-toolbar">{this.button(strings.UploadDocument, 'Upload', () => {
        this.replacingDocumentId = ''; this.documentUpload.click();
      }, !canChange)}</div>
      <input type="file" hidden={true} aria-label={strings.UploadDocument} accept={documentExtensions.map(extension => '.' + extension).join(',')}
        disabled={!canChange} ref={element => this.documentUpload = element} onChange={event => this.readDocumentUpload(event)} />
      {!documents.length && <p>{strings.NoDocuments}</p>}
      {!!documents.length && <table className="sim-documents sim-document-table"><thead><tr><th>{strings.DocumentName}</th><th>{strings.DocumentDetails}</th><th>{strings.DocumentActions}</th></tr></thead>
        <tbody>{documents.map(document => <tr key={document.id}>
          <td>{this.props.store.documentsReady ? <a href={this.props.store.documentUrl(document)} target="_blank" rel="noopener noreferrer"
            title={strings.DocumentOpen}>{document.name}</a> : document.name}</td>
          <td>{document.category}<p>{document.description}</p>{strings.DocumentRevision} {document.revision}<br />
            {document.uploaded}<br />{(document.size / 1000000).toFixed(2)} MB</td>
          <td><div className="sim-toolbar sim-document-actions">
            {this.button(strings.DownloadDocument, 'Download', () => this.perform(async () => {
              this.downloadBytes(document.name, await this.props.store.documentContent(this.state.design.id, document));
              this.setState({ status: '' });
            }), !this.props.store.documentsReady)}
            {this.button(strings.DocumentNewVersion, 'Upload', () => { this.replacingDocumentId = document.id; this.documentUpload.click(); }, !canChange)}
            {this.button(strings.DocumentEditProperties, 'Edit', () => this.setState({ editingDocumentId: document.id }), !canChange)}
            {this.button(strings.RemoveDocument, 'Cancel', () => this.perform(async () => {
              if (this.dirty() || this.state.pendingPackage) { throw new Error(strings.SaveBeforeDocuments); }
              await this.setStored(await this.props.store.removeDocument(this.state.stored, document.id), strings.DocumentRemoved);
            }), !canChange)}
          </div></td>
        </tr>)}</tbody></table>}
      {this.state.stored && <ReporterDocumentPublisher key={this.state.stored.definition.id} store={this.props.store.issues.reporterDocuments}
        solutionId={this.state.stored.definition.id} contextKey={this.state.stored.draftEtag + ':' + this.state.stored.currentRelease}
        buttonDisplayMode={this.props.buttonDisplayMode} disabled={!canChange}
        onOpenSettings={this.props.onOpenSettings}
        source={() => this.props.store.release(this.state.stored)}
        content={(solutionId, document) => this.props.store.documentContent(solutionId, document)}
        execute={action => this.perform(action, strings.Working, undefined, true)} />}
      {this.state.stored && this.state.editingDocumentId && <DocumentPropertiesEditor
        key={this.state.editingDocumentId + ':' + this.state.stored.draftEtag} store={this.props.store} stored={this.state.stored}
        documentId={this.state.editingDocumentId} contextKey={this.state.stored.draftEtag + ':' + this.state.stored.currentRelease}
        buttonDisplayMode={this.props.buttonDisplayMode} disabled={this.state.busy || !canChange} useSiteTheme={this.props.useSiteTheme}
        onOpenSettings={this.props.onOpenSettings}
        execute={async (action, title) => {
          let failure: Error;
          await this.perform(async () => { try { await action(); } catch (error) { failure = error; throw error; } },
            title || strings.Working, title ? { phase: 'documentProperties',
              current: this.state.stored.definition.documents.filter(value => value.id === this.state.editingDocumentId)[0].name } : undefined);
          if (failure) { throw failure; }
        }}
        onSaved={async stored => { await this.setStored(stored, strings.DocumentPropertiesSaved); this.setState({ editingDocumentId: undefined }); }}
        onClose={() => this.setState({ editingDocumentId: undefined })} />}
    </section>;
  }

  private renderToolbar(): JSX.Element {
    const saved = !!this.state.stored;
    const clean = saved && !this.dirty();
    const unlocked = this.editable();
    const pending = !!this.state.design && pendingColumnResolution(this.state.design);
    const editingPage = !!this.state.newPageOpen || !!this.state.pageEditId;
    return <div className="sim-toolbar">
      {this.button(strings.Save, 'Save', () => this.perform(async () => this.save()), !unlocked || editingPage || pending)}
      {this.button(strings.Validate, 'CheckMark', () => this.perform(() => this.checkDefinition()), !!this.state.pendingPackage || editingPage)}
      {this.button(strings.Publish, 'Upload', () => this.publishSnapshot(),
        !clean || !unlocked || editingPage || pending || this.state.design.pages.some(page => page.create && !page.snapshot))}
      {this.dirty() && <div>
        {this.check(strings.DiscardConfirm, this.state.discard, value => this.setState({ discard: value }))}
        {this.button(strings.Discard, 'Undo', () => {
          this.setState({ design: this.state.stored ? clone(this.state.stored.definition) : undefined, plan: undefined, json: '', discard: false,
            resourceId: '', fieldId: '', viewId: '', expandedResourceSettingsId: '', exportReviewed: false, status: '', error: '', pageBrowser: undefined, pageSelection: [], pageFilter: '',
            pageUploads: [], pageValidation: undefined, pageReview: undefined });
        }, !this.state.discard)}
      </div>}
    </div>;
  }

  private tabs(): IManagerTab[] {
    const unsaved = !this.state.stored;
    const authoring = (this.state.targets || []).filter(target => target.id === this.state.defaultTargetId && target.environment === 'Dev')[0];
    const authoringBlocked = !!(this.state.targets || []).length &&
      (!authoring || !this.props.store.targetContext || this.props.store.targetContext.id !== authoring.id);
    return [
      { key: 'settings', label: strings.SolutionSettings, icon: 'Settings', disabled: false },
      { key: 'resources', label: strings.Resources, icon: 'BulletedList', disabled: authoringBlocked },
      { key: 'data', label: strings.Data, icon: 'Database', disabled: authoringBlocked },
      { key: 'documents', label: strings.Documents, icon: 'FabricFolder', disabled: false },
      { key: 'pages', label: strings.Pages, icon: 'Page', disabled: authoringBlocked },
      { key: 'assets', label: strings.Assets, icon: 'Photo2', disabled: authoringBlocked },
      { key: 'powerPlatform', label: strings.PowerPlatform, icon: 'Flow', disabled: unsaved },
      { key: 'security', label: strings.SecurityTab, icon: 'Permissions', disabled: false },
      { key: 'plan', label: strings.CompareTab, icon: 'CheckMark', disabled: authoringBlocked },
      { key: 'history', label: strings.History, icon: 'History', disabled: unsaved },
      { key: 'runs', label: strings.Runs, icon: 'History', disabled: unsaved },
      { key: 'contentTransfer', label: strings.ContentTransferWorkspace, icon: 'Copy', disabled: unsaved },
      { key: 'issues', label: strings.Issues, icon: 'Comment', disabled: unsaved },
      { key: 'operations', label: strings.OperationsHub, icon: 'Health', disabled: unsaved },
      { key: 'inventory', label: strings.InventoryTab, icon: 'BulletedList', disabled: unsaved },
      { key: 'advanced', label: strings.Advanced, icon: 'Code', disabled: false }
    ];
  }

  private async selectTab(tab: ManagerTab, resourceId: string = ''): Promise<void> {
    if (this.state.powerPlatformEditing && tab !== 'powerPlatform') { this.setState({ error: strings.PPSaveLocalFirst }); return; }
    this.definitionCheckRequest++;
    this.setState({ definitionCheck: undefined, pageValidation: undefined });
    if (tab === 'history' || tab === 'runs' || tab === 'issues') {
      await this.perform(async () => {
        if (!this.state.stored) { throw new Error(strings.SaveBeforeHistory); }
        if (tab === 'history') {
          const history = await this.props.store.history(this.state.stored, resourceId);
          this.setState({ history: history.slice().sort((a, b) => b.id - a.id), historyPage: 0, tab, focusedTab: tab, status: '', historical: undefined, historicalResource: undefined, selectedHistory: undefined, historyRestore: undefined, diff: [], historyResourceId: resourceId });
        } else {
          const runs = await this.props.store.runs(this.state.design.id);
          const sorted = runs.slice().sort((a, b) => (Date.parse(b.Created) - Date.parse(a.Created) || 0) || b.Id - a.Id);
          const runDetails = await this.loadRunDetails(sorted.slice(0, historyPageSize));
          this.setState({ runs: sorted, runPage: 0, runDetails, tab, focusedTab: tab, status: '', historyReport: undefined });
        }
      });
    } else {
      this.setState({ tab, focusedTab: tab === 'deployment' ? this.state.focusedTab : tab });
    }
  }

  private renderTabs(): JSX.Element {
    const tabs = this.tabs();
    const enabled = tabs.filter(tab => !tab.disabled);
    return <div className="sim-tabs" role="tablist" aria-label={strings.SolutionSections}>
      {tabs.map(tab => <button key={tab.key} type="button" role="tab" id={this.tabId + '-tab-' + tab.key}
        aria-controls={this.tabId + '-panel-' + tab.key} aria-selected={this.state.tab === tab.key}
        tabIndex={this.state.focusedTab === tab.key ? 0 : -1} disabled={this.state.busy || tab.disabled}
        className={this.getCommandButtonClass('sim-tab')} title={tab.label} aria-label={tab.label}
        ref={button => this.tabButtons[tab.key] = button}
        onFocus={() => { if (this.state.focusedTab !== tab.key) { this.setState({ focusedTab: tab.key }); } }}
        onClick={() => { if (this.state.tab !== tab.key) { this.selectTab(tab.key); } }}
        onKeyDown={event => {
          const index = enabled.map(value => value.key).indexOf(tab.key);
          let next = index;
          if (event.key === 'ArrowRight') {
            next = (index + 1) % enabled.length;
          } else if (event.key === 'ArrowLeft') {
            next = (index + enabled.length - 1) % enabled.length;
          } else if (event.key === 'Home') {
            next = 0;
          } else if (event.key === 'End') {
            next = enabled.length - 1;
          } else {
            return;
          }
          event.preventDefault();
          this.tabButtons[enabled[next].key].focus();
        }}>{this.renderCommandContent(tab.icon, tab.label)}</button>)}
    </div>;
  }

  private renderTabContent(): JSX.Element {
    const currentTab = this.tabs().filter(tab => tab.key === this.state.tab)[0];
    if (currentTab && currentTab.disabled && ['resources', 'data', 'pages', 'assets', 'plan'].indexOf(currentTab.key) >= 0) {
      return <p className="sim-warning" role="alert">{strings.TargetDefaultMissing}</p>;
    }
    if (this.state.design && pendingColumnResolution(this.state.design) && ['plan', 'runs', 'history', 'issues', 'operations'].indexOf(this.state.tab) < 0) {
      return <section><p className="sim-warning">{strings.ResolutionPendingDraft}</p>
        {this.button(strings.SnapshotGoCompare, 'CheckMark', () => this.setState({ tab: 'plan', focusedTab: 'plan' }))}</section>;
    }
    switch (this.state.tab) {
      case 'settings': return this.renderSolution();
      case 'resources': return this.renderResources();
      case 'data': return this.renderData();
      case 'deployment': return <SolutionDeploymentPanel store={this.props.store} stored={this.state.stored}
        targets={this.state.targets || []} defaultTargetId={this.state.defaultTargetId}
        buttonDisplayMode={this.props.buttonDisplayMode} disabled={!this.editable() || this.dirty()}
        onBusy={busy => {
          if (busy) { this.setState({ busy: true }); } else {
            this.perform(async () => this.setStored(await this.props.store.load(this.state.stored.rowId), '', false));
          }
        }} />;
      case 'documents': return this.renderDocuments();
      case 'contentTransfer': return <ContentTransferWorkspace store={this.props.store} stored={this.state.stored}
        targets={this.state.targets || []} disabled={this.dirty() || !this.state.stored.currentRelease || !!this.state.pendingPackage}
        busy={this.state.busy} dirty={this.dirty()} buttonDisplayMode={this.props.buttonDisplayMode}
        execute={action => this.perform(action)} reload={async () => this.setStored(await this.props.store.load(this.state.stored.rowId), '', false)}
        download={(name, bytes) => this.downloadBytes(name, bytes, 'application/zip')}
        progress={report => this.setState({ report })}
        reviewIssues={value => this.setState({ importedOperations: value.operations, importedEvidence: value.issueAttachments,
          tab: 'operations', focusedTab: 'operations' })} />;
      case 'powerPlatform': return <PowerPlatformPanel key={this.state.design.id} store={this.props.store} stored={this.state.stored}
        disabled={!this.editable() || !equal(this.state.design, this.state.stored.definition)}
        targets={this.state.targets || []} execute={action => this.perform(action, strings.PowerPlatform)}
        onSaved={(stored, status) => this.setStored(stored, status, false)}
        onEditingChange={powerPlatformEditing => this.setState({ powerPlatformEditing })}
        readBytes={(file, maximum) => this.readBytes(file, maximum)} download={(name, bytes) => this.downloadBytes(name, bytes)}
        readText={file => this.readTextFile(file)}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
      case 'pages': return this.renderPages();
      case 'assets': return <AssetsPanel key={this.state.design.id + ':' + this.props.store.webUrl} store={this.props.store}
        stored={this.state.stored} disabled={!this.editable() || this.dirty() || !!this.state.pendingPackage}
        nativeReady={!(this.state.targets || []).length || !!this.props.store.targetContext}
        execute={action => this.perform(action, strings.Assets)}
        onSaved={(stored, status) => this.setStored(stored, status)}
        onProgress={report => this.setState({ report })}
        readBytes={(file, maximum) => this.readBytes(file, maximum)}
        download={(name, bytes) => this.downloadBytes(name, bytes)}
        onPreview={asset => {
          this.utilityReturnFocus = document.activeElement as HTMLElement;
          this.setState({ previewAsset: asset });
        }}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />;
      case 'security': return <SolutionSecurityPanel key={this.state.design.id} solution={this.state.design}
        destination={this.renderSecurityDestination()}
        destinationKey={this.props.store.targetContext ? this.props.store.targetContext.id : this.props.store.webUrl}
        reviewDisabled={!this.state.stored || this.dirty() || this.missingCompareDestination() || !this.state.stored.currentRelease}
        reviewUnavailableReason={this.missingCompareDestination() ? strings.CompareDestinationRequired :
          !this.state.stored || this.dirty() || !this.state.stored.currentRelease ? strings.SecurityPublishRequired : ''}
        loadPrincipals={() => this.props.store.securityPrincipals()}
        onReviewInvalidated={() => this.setState({ securityReview: undefined, securityAcknowledged: false, acknowledged: false, confirmation: '' })}
        onPrivacyChange={(resourceId, itemPrivacy) => {
          this.change(next => {
            const resource = next.resources.filter(value => value.id === resourceId)[0];
            if (itemPrivacy) { resource.itemPrivacy = itemPrivacy; } else { delete resource.itemPrivacy; }
          });
          this.setState({ securityReview: undefined, securityAcknowledged: false, acknowledged: false, confirmation: '' });
        }}
        groupMappings={this.state.stored && this.state.stored.groupMappings}
        review={this.state.securityReview} disabled={!this.editable()} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)}
        onChange={security => {
          this.change(next => next.security = security);
          this.setState({ securityReview: undefined, queuedResolutions: [], acknowledged: false, confirmation: '' });
        }}
        onReview={(mappings, folderOwners) => this.perform(async () => {
          if (!this.state.stored || this.dirty()) { throw new Error(strings.SecurityPublishRequired); }
          if (this.missingCompareDestination()) { throw new Error(strings.CompareDestinationRequired); }
          const plan = this.state.plan || await this.props.store.compare(this.state.stored, this.state.cleanup);
          const queued = this.state.queuedResolutions || [];
          const securityReview = await this.props.store.reviewSolutionSecurity(this.state.stored, plan, queued, mappings, this.state.cleanup, folderOwners);
          this.setState({ plan, securityReview, securityAcknowledged: false, acknowledged: false, confirmation: '', status: strings.SecurityReviewed });
        })} />;
      case 'plan': return this.renderCompare();
      case 'history': return this.renderHistory();
      case 'runs': return this.renderRuns();
      case 'operations': return <OperationsHub key={this.state.design.id} store={this.props.store} stored={this.state.stored}
        initial={this.state.importedOperations} evidence={this.state.importedEvidence} buttonDisplayMode={this.props.buttonDisplayMode} disabled={this.state.busy || this.dirty()}
        onClearImport={() => this.setState({ importedOperations: undefined, importedEvidence: undefined })}
        onProgress={report => this.setState(previous => ({ report, stored: { ...previous.stored, runId: report.id } }))}
        onComplete={async () => { this.setState({ stored: await this.props.store.load(this.state.stored.rowId), status: strings.OperationsCompleted }); }} />;
      case 'issues': return <section>
        <p>{strings.IssuesSyncHelp}</p>
        {this.button(strings.IssuesSyncCatalog, 'Sync', () => this.perform(async () => {
          if (!await this.props.store.issues.connect()) { throw new Error(strings.IssuesNotInitialized); }
          const stored = this.state.stored;
          const releases = await Promise.all((await this.props.store.publishedReleases(stored)).map(async summary => ({
            id: summary.id, label: (await this.props.store.publishedDefinition(stored, summary.id)).releaseLabel || summary.id,
            sourceVersion: summary.id === stored.currentRelease ? stored.currentReleaseVersion || '' : ''
          })));
          await this.props.store.issues.syncCatalog(stored.definition, releases);
          this.setState({ status: strings.IssuesCatalogSynced });
        }), this.dirty() || !this.editable())}
        <IssuesPanel key={this.state.design.id + this.state.status} store={this.props.store.issues} solutionId={this.state.design.id}
          useSiteTheme={this.props.useSiteTheme}
          buttonDisplayMode={this.props.buttonDisplayMode} disabled={this.state.busy}
          runs={this.state.runs.filter(run => {
            const detail = this.state.runDetails[run.Title];
            return detail && detail.metadata && deploymentKinds.indexOf(detail.metadata.operationKind) >= 0;
          }).map(run => ({ id: run.Title, label: (this.state.runDetails[run.Title].metadata.operationKind || '') + ' | ' + run.Status + ' | ' + this.timestamp(run.Created) }))} />
      </section>;
      case 'inventory': return <section>
        <div className="sim-toolbar" role="group" aria-label={strings.InventoryWorkspace}>
          {this.button(strings.InventoryWorkspace, 'BulletedList', () => this.setState({ inventoryView: 'inventory' }))}
          {this.button(strings.InventoryInspection, 'Search', () => this.setState({ inventoryView: 'inspection' }))}
          {this.button(strings.InventoryEvidence, 'History', () => this.setState({ inventoryView: 'evidence' }))}
        </div>
        {!this.state.inventoryView || this.state.inventoryView === 'inventory' ? this.renderInventory(false) :
          <OperationsHub key={this.state.design.id + '/' + this.state.inventoryView} view={this.state.inventoryView}
            store={this.props.store} stored={this.state.stored} initial={this.state.importedOperations} evidence={this.state.importedEvidence}
            buttonDisplayMode={this.props.buttonDisplayMode} disabled={this.state.busy || this.dirty()}
            onClearImport={() => this.setState({ importedOperations: undefined, importedEvidence: undefined })}
            onProgress={report => this.setState(previous => ({ report, stored: { ...previous.stored, runId: report.id } }))}
            onComplete={async () => { this.setState({ stored: await this.props.store.load(this.state.stored.rowId), status: strings.OperationsCompleted }); }} />}
      </section>;
      case 'advanced': return this.renderAdvanced();
    }
  }

  private renderResourceExportReview(): JSX.Element {
    return <div>
      {this.check(strings.ResourceExportReview, this.resourceExportReviewed(), value => this.setState({
        resourceExportReview: value ? { solutionId: this.state.design.id, definition: clone(this.resource()) } : undefined
      }))}
      <p className="sim-note">{strings.ResourceExportHelp}</p>
    </div>;
  }

  private renderAdvanced(): JSX.Element {
    return <div>
      <section><h2>{strings.Json}</h2>
        <p className="sim-note">{strings.TransferAdvancedHelp}</p>
        <label className="sim-input">{strings.Json}<textarea className="sim-json" value={this.state.json || JSON.stringify(this.state.design, undefined, 2)}
          disabled={!this.editable()} onChange={event => this.setState({ json: event.currentTarget.value })} /></label>
        {this.button(strings.LoadJson, 'CheckMark', () => this.perform(async () => {
          const next = parseSolution(this.state.json || JSON.stringify(this.state.design));
          if (this.state.stored && next.id !== this.state.stored.definition.id) { throw new Error('Cannot change a saved solution ID. Use file import for a different solution.'); }
          this.setState({ design: next, plan: undefined, acknowledged: false, status: strings.Imported, exportReviewed: false, json: '', pageBrowser: undefined, pageSelection: [] });
        }), !this.editable())}
      </section>
      {this.state.stored && !this.state.stored.runId && <details><summary>{strings.RepairOwnership}</summary>
        <p>{strings.RepairWarning}</p>{this.confirmation()}
        {this.button(strings.RepairOwnership, 'Repair', () => this.perform(async () => {
          await this.setStored(await this.props.store.repairOwnership(this.state.stored, this.state.confirmation), strings.Saved);
        }), this.dirty() || !solutionNameMatches(this.state.confirmation, this.state.design.name))}
      </details>}
    </div>;
  }

  private renderInventory(all: boolean): JSX.Element {
    return <InventoryPanel selectedSolutionId={this.state.stored && this.state.stored.definition.id || ''} initialScope={all ? 'all' : 'selected'}
      contextKey={JSON.stringify([this.props.store.webUrl, this.state.summaries, this.state.stored && this.state.stored.etag,
        this.state.stored && this.state.stored.draftEtag, this.state.design])}
      buttonDisplayMode={this.props.buttonDisplayMode} disabled={this.state.busy || this.dirty() || !this.state.connected}
      useSiteTheme={this.props.useSiteTheme}
      enableDiagnostics={this.props.enableDiagnostics}
      discoverTargets={(scope, solutionId) => new SolutionInventoryReader(this.props.store).discover(scope, solutionId)}
      load={(scope, solutionId, includeLive, progress, selections) =>
        new SolutionInventoryReader(this.props.store, progress).load(scope, solutionId, includeLive, selections)} />;
  }

  private renderSecurityDestination(): JSX.Element {
    const context = this.props.store.targetContext;
    return <div className="sim-security-destination">
      <p className="sim-target" role="status"><strong>{strings.CompareCurrentDestination}: </strong>
        {context ? context.label + ' | ' + context.destination.url + ' | ' + context.environment :
          this.missingCompareDestination() ? strings.TargetChooseRegistered : strings.TargetLegacy + ' | ' + this.props.store.webUrl}</p>
      {!!(this.state.targets || []).length && <label className="sim-input">{strings.TargetSelected}
        <select value={context ? context.id : ''}
          disabled={!this.editable() || this.dirty() || !!this.state.targetNeedsRefresh}
          onChange={event => {
            const selected = this.state.targets.filter(target => target.id === event.currentTarget.value)[0];
            if (selected) { this.perform(() => this.activateTarget(selected, this.state.stored.rowId, 'security')); }
          }}>
          {!context && <option value="" aria-selected={true}>{strings.TargetChooseRegistered}</option>}
          {this.state.targets.map(target => <option key={target.id} value={target.id} aria-selected={!!context && context.id === target.id}>
            {target.label + ' | ' + target.environment + ' | ' + target.destination.url}
          </option>)}
        </select>
      </label>}
      {this.dirty() && <p className="sim-warning" role="status">{strings.TargetSaveBeforeSwitch}</p>}
      {this.missingCompareDestination() && <p className="sim-warning" role="status">{strings.CompareDestinationRequired}</p>}
    </div>;
  }

  private renderCompare(): JSX.Element {
    const stored = this.state.stored;
    const context = this.props.store.targetContext;
    const missingDestination = this.missingCompareDestination();
    return <div><section><h2>{strings.CompareTab}</h2><p>{strings.CompareHelp}</p>
      <p className="sim-target" role="status"><strong>{strings.CompareCurrentDestination}: </strong>
        {context ? context.label + ' | ' + context.destination.url + ' | ' + context.environment :
          missingDestination ? strings.TargetChooseRegistered :
            strings.TargetLegacy + ' | ' + this.props.store.webUrl + ' | ' + (this.props.store.environment || '-')}</p>
      {missingDestination && <p className="sim-warning" role="alert">{strings.CompareDestinationRequired}</p>}
      {!!(this.state.targets || []).length && !this.state.defaultTargetId &&
        <p className="sim-note">{strings.TargetDefaultMissing}</p>}
      <p className="sim-note">{strings.CompareScope}</p>
      {this.check(strings.Cleanup, this.state.cleanup, value => this.setState({ cleanup: value, plan: undefined, acknowledged: false }), !this.editable())}
      <div className="sim-toolbar">{this.button(strings.Compare, 'CheckMark', () => this.perform(async () => {
        if (this.missingCompareDestination()) { throw new Error(strings.CompareDestinationRequired); }
        this.setState({ plan: undefined, queuedResolutions: [], securityReview: undefined, acknowledged: false, confirmation: '', report: undefined, applyChildReport: undefined,
          compareControlVersions: undefined, compareControlVersionError: '', compareAssets: undefined, compareAssetError: '' });
        const plan = await this.props.store.compare(stored, this.state.cleanup);
        const queuedResolutions = plan.issues.some(value => value.code === 'capture') ?
          await this.props.store.stageCapturedRegistrations(stored, plan, this.state.cleanup) : [];
        let compareControlVersions: ControlVersionFinding[] = [];
        let compareControlVersionError = '';
        if (plan.solution.pages.some(page => page.componentIds.length > 0)) {
          try { compareControlVersions = await this.props.store.checkPageControlVersions(plan.solution); } catch (error) {
            console.error('[SolutionTargets] Current destination web-part version check could not be verified.', error);
            compareControlVersionError = strings.CompareControlVersionsUnavailable;
            plan.solution.pages.forEach(page => { compareControlVersions = compareControlVersions.concat(evaluatePageControlVersions(page)); });
          }
        }
        let compareAssets: AssetDeploymentPlan; let compareAssetError = '';
        if (solutionAssets(plan.solution).length) {
          try { compareAssets = await this.props.store.validateAssets(plan.solution); } catch (error) {
            console.error('[SolutionInfrastructure] Compare asset checks could not be verified.', error);
            compareAssetError = strings.AssetCompareUnavailable + ' ' + (error.message || String(error));
          }
        }
        const securityReview = requiresSolutionSecurity(plan.solution) ?
          await this.props.store.reviewSolutionSecurity(stored, plan, queuedResolutions, stored.groupMappings || {}, this.state.cleanup) : undefined;
        this.setState({ plan, queuedResolutions, compareControlVersions, compareControlVersionError, compareAssets, compareAssetError, securityReview,
          status: '', acknowledged: false, report: undefined });
      }), !stored || missingDestination || this.dirty() || !this.editable() || !stored.currentRelease)}
      {this.button(strings.Apply, 'Play', () => this.applyPlan(), !this.canApplyPlan())}</div>
      <p>{strings.ApplyHelp}</p>
      {this.state.plan && this.state.plan.managedColumns && <p className="sim-note">
        {strings.ManagedPolicyRevision}: {this.state.plan.managedColumns.revision}. {strings.ManagedReadOnlyHelp}
      </p>}
      {this.state.plan && this.state.compareControlVersionError &&
        <p className="sim-warning" role="status">{this.state.compareControlVersionError}</p>}
      {this.state.plan && !!(this.state.compareControlVersions || []).length &&
        <PageControlVersionTable findings={this.state.compareControlVersions} target={this.props.store.webUrl} />}
      {this.state.plan && this.state.compareAssetError && <p className="sim-warning" role="status">{this.state.compareAssetError}</p>}
      {this.state.plan && this.state.compareAssets && <AssetReviewSummary plan={this.state.compareAssets} />}
    </section>
      {stored && !!(this.state.targets || []).length && <TargetBatchPanel store={this.props.store} stored={stored}
        targets={this.state.targets} cleanup={this.state.cleanup} disabled={this.state.busy || this.dirty() || !this.editable() || !stored.currentRelease}
        execute={action => this.perform(action)} progress={status => this.setState({ status, operationProgress: undefined })}
        reload={async () => this.setStored(await this.props.store.load(stored.rowId), '')}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />}
      {this.renderPlan()}{this.renderReportLink('Infrastructure')}</div>;
  }

  private canApplyPlan(): boolean {
    return !this.applyRequirements().length;
  }

  private missingCompareDestination(): boolean {
    const context = this.props.store.targetContext;
    const stored = this.state.stored;
    return !!(this.state.targets || []).length && (!context || !stored ||
      !equal(context, stored.targetContext) || !(this.state.targets || []).some(target => equal(target, context))) ||
      !!context && (!stored || !equal(context, stored.targetContext));
  }

  private applyRequirements(): string[] {
    const stored = this.state.stored; const plan = this.state.plan;
    const requirements: string[] = [];
    if (!stored) { return [strings.ApplySaveRequired]; }
    if (this.missingCompareDestination()) { requirements.push(strings.CompareDestinationRequired); }
    if (this.dirty()) { requirements.push(strings.ApplySaveRequired); }
    if (!this.editable()) { requirements.push(stored.runId ? strings.ApplyLockRequired : strings.ApplyOperationRequired); }
    if (!stored.currentRelease) { requirements.push(strings.ApplySnapshotRequired); }
    if (!plan) { requirements.push(strings.ApplyCompareRequired); return requirements; }
    if (!plan.fingerprint || plan.solution.id !== stored.definition.id ||
        plan.solution.releaseId !== stored.currentRelease || plan.target !== this.props.store.webUrl) {
      requirements.push(strings.ApplyCompareRequired);
    }
    const queued = this.state.queuedResolutions || [];
    if (requiresSolutionSecurity(plan.solution) && (!this.state.securityReview || this.state.securityReview.blockers.length)) { requirements.push(strings.SecurityReviewRequired); }
    if (requiresSolutionSecurity(plan.solution) && !this.state.securityAcknowledged) { requirements.push(strings.SecurityApprovalRequired); }
    if (queued.some(value => value.baseFingerprint !== plan.fingerprint) || unresolvedPlanBlockers(plan, queued).length) {
      requirements.push(strings.ApplyBlockersRequired);
    }
    if (!plan.operations.length && !queued.length && !this.state.securityReview) { requirements.push(strings.ApplyNoChanges); }
    if (!solutionNameMatches(this.state.confirmation, plan.solution.name)) { requirements.push(strings.ApplyNameRequired); }
    if (!this.state.acknowledged) { requirements.push(strings.ApplyReviewRequired); }
    return requirements;
  }

  private applyPlan(): Promise<void> {
    if (!this.canApplyPlan()) { return this.perform(async () => { throw new Error(strings.ApplyNotReady); }); }
    const stored = this.state.stored; const plan = this.state.plan;
    const resolutions = this.state.queuedResolutions || [];
    const securityReview = this.state.securityReview;
    const confirmation = this.state.confirmation;
    return this.perform(async () => {
      this.setState({ plan: undefined, acknowledged: false, confirmation: '' });
      const progress = (update: RunReport): void => {
        if (this.mounted) { this.setState(previous => ({
          report: update, stored: previous.stored ? { ...previous.stored, runId: update.id } : previous.stored
        })); }
      };
      const report = resolutions.length || securityReview ?
        await this.props.store.applyReviewedPlan(stored, plan, resolutions, this.state.cleanup, confirmation, progress, securityReview) :
        await this.props.store.apply(stored, plan, this.state.cleanup, confirmation, progress);
      await this.setStored(await this.props.store.load(stored.rowId), report.deferredApply && report.deferredApply.needsPublish ?
        strings.ResolutionPublishNeeded : strings.Applied);
    });
  }

  private renderSolution(): JSX.Element {
    const design = this.state.design;
    return <section>
      <h2>{strings.SolutionSettings}</h2>
      <p className="sim-note">{strings.DraftWarning}</p>
      {this.state.stored && this.button(strings.TargetsTitle, 'Globe', () => this.perform(async () => {
        this.utilityReturnFocus = typeof document === 'undefined' ? undefined : document.activeElement as HTMLElement;
        await this.reloadTargets();
        this.setState({ targetsOpen: true, sharedTargetId: '', targetReview: undefined, sharedCatalogReview: undefined,
          targetAcknowledged: false });
      }), this.dirty() || !this.editable())}
      <div className="sim-grid">
        {this.text(strings.SolutionName, design.name, value => this.change(next => next.name = value))}
        {this.text(strings.Abbreviation, design.abbreviation, value => this.change(next => next.abbreviation = value), false,
          this.namingLocked())}
        <div>{this.select(strings.Naming, design.naming, [{ key: 'prefix', text: strings.PrefixName }, { key: 'suffix', text: strings.SuffixName }],
          value => this.change(next => next.naming = value === 'suffix' ? 'suffix' : 'prefix'), this.namingLocked())}
          {this.namingLocked() && <p className="sim-note" role={this.state.namingCheckError ? 'alert' : 'status'}>
            {this.state.namingCheckError || strings.NamingLockedHelp}</p>}
        </div>
        {this.text(strings.Owner, design.owner, value => this.change(next => next.owner = value))}
        {this.select(strings.Lifecycle, design.lifecycle, ['Draft', 'Test', 'Production', 'Retired'].map(key => ({ key, text: key })),
          value => this.change(next => next.lifecycle = value as SolutionDefinition['lifecycle']))}
        {this.text(strings.Description, design.description, value => this.change(next => next.description = value), true)}
        {this.text(strings.Notes, design.notes, value => this.change(next => next.notes = value), true)}
        {this.text(strings.ReleaseLabel, design.releaseLabel || '', value => this.change(next => next.releaseLabel = value))}
        {this.text(strings.ReleaseNotes, design.releaseNotes || '', value => this.change(next => next.releaseNotes = value), true)}
        <p>{strings.ReleaseNotesHelp}</p>
        {this.text(strings.Prerequisites, design.prerequisites.join('\n'), value => this.change(next => next.prerequisites = value.split('\n').filter(line => !!line.trim())), true)}
      </div>
      <dl className="sim-meta"><dt>ID</dt><dd>{design.id}</dd><dt>{strings.CurrentRelease}</dt><dd>{this.state.stored && this.state.stored.currentRelease || strings.NoRelease}</dd>
        <dt>{strings.LastApplied}</dt><dd>{this.state.stored && this.state.stored.lastApplied || strings.NoRelease}</dd></dl>
      <details>
        <summary>{strings.ManagementReviewTitle}</summary>
        <p>{strings.ManagementReviewHelp}</p>
        {this.managementChoice(strings.ManagementDefinition, design.management && design.management.intent, (intent?: 'managed' | 'unmanaged') => this.change(next => {
          if (intent) { next.management = { intent }; } else { delete next.management; }
        }))}
        {design.resources.map(resource => <div key={resource.id}>
          {this.managementChoice(resourceTitle(design, resource), resource.management && resource.management.intent, (intent?: 'managed' | 'unmanaged') => this.change(next => {
            const selected = next.resources.filter(value => value.id === resource.id)[0];
            if (intent) { selected.management = { intent }; } else { delete selected.management; }
          }))}
        </div>)}
        {design.pages.map(page => <div key={page.id}>
          {this.managementChoice(page.title || page.serverRelativeUrl, page.management && page.management.intent, (intent?: 'managed' | 'unmanaged') => this.change(next => {
            const selected = next.pages.filter(value => value.id === page.id)[0];
            if (intent) { selected.management = { intent }; } else { delete selected.management; }
          }))}
        </div>)}
      </details>
    </section>;
  }

  private managementChoice(label: string, value: string, onChange: (intent?: 'managed' | 'unmanaged') => void): JSX.Element {
    return this.select(label, value || '', [
      { key: '', text: strings.InventoryUnclassified }, { key: 'managed', text: strings.ManagementManagedIntent }, { key: 'unmanaged', text: strings.InventoryUnmanaged }
    ], selected => onChange(selected === 'managed' ? 'managed' : selected === 'unmanaged' ? 'unmanaged' : undefined));
  }

  private renderBuiltInColumns(resource: ResourceDefinition): JSX.Element {
    const bound = this.isResourceBound(resource.id);
    const fields = this.state.builtInResourceId === resource.id && this.state.builtInFields;
    const title = fields && fields.filter(field => field.internalName === 'Title')[0];
    const ready = !bound || !!fields && supportsTitleMetadata(title);
    const override = (resource.builtInOverrides || [])[0];
    const manageTitle = !!override && override.title !== undefined;
    const manageDescription = !!override && override.description !== undefined;
    const currentTitle = title ? title.title : 'Title';
    const currentDescription = title ? title.description || '' : '';
    const columns = ['ID', 'Created', 'Modified', 'Author', 'Editor'].concat(resource.kind === 'library' ? ['FileLeafRef'] : []);
    return <details className="sim-subpanel" key={resource.id}>
      <summary><strong>{strings.BuiltInColumns}</strong></summary>
      <p>{strings.BuiltInHelp}</p>
      {bound && <div>
        {this.button(strings.RefreshBuiltIn, 'Refresh', () => this.perform(async () => {
          this.setState({ builtInFields: undefined, builtInResourceId: '' });
          await this.loadBuiltInColumns(this.state.stored.bindings.filter(value => value.resourceId === resource.id)[0]);
          this.setState({ status: '' });
        }), this.state.busy)}
        {!fields && <p>{strings.BuiltInReadRequired}</p>}
        {!!fields && !ready && <p className="sim-error">{strings.BuiltInUnsupported}</p>}
      </div>}
      <h4>Title <span className="sim-built-in-badge">{strings.BuiltIn}</span>
        {override && <span className="sim-built-in-badge">{strings.Customized}</span>}</h4>
      <p>{strings.BuiltInIdentity}</p>
      {bound && title && <p>{strings.CurrentTarget}: {title.title}; {strings.Description}: {title.description || strings.EmptyDescription}</p>}
      <div className="sim-grid">
        {this.check(strings.ManageBuiltInTitle, manageTitle,
          checked => this.changeTitleMetadata('title', checked ? currentTitle : undefined), !this.editable() || !ready)}
        {this.text(strings.BuiltInDisplayName, manageTitle ? override.title : bound && !fields ? '' : currentTitle,
          value => this.changeTitleMetadata('title', value), false, !ready || !manageTitle)}
        {this.check(strings.ManageBuiltInDescription, manageDescription,
          checked => this.changeTitleMetadata('description', checked ? currentDescription : undefined), !this.editable() || !ready)}
        {this.text(strings.BuiltInDescription, manageDescription ? override.description : currentDescription,
          value => this.changeTitleMetadata('description', value), true, !ready || !manageDescription)}
      </div>
      {this.button(strings.UseTitleDefaults, 'Refresh', () => this.useTitleDefaults(resource.id), !this.editable() || !ready)}
      <p>{strings.TitleDefaultsHelp}</p>
      <details><summary>{strings.ShowBuiltIn}</summary>
        <ul>{columns.map(name => {
          const actual = fields && fields.filter(field => field.internalName === name)[0];
          return <li key={name}>{actual ? actual.title : strings['BuiltIn' + name]} (<code>{name}</code>)
            <span className="sim-built-in-badge">{strings.SystemProtected}</span>
            {bound && !actual && <span> - {strings.BuiltInNotRead}</span>}
          </li>;
        })}</ul>
        <p>{strings.SystemColumnHelp}</p>
      </details>
    </details>;
  }

  private lookupFieldOptions(resourceId: string): { key: string; text: string }[] {
    const target = this.state.design.resources.filter(resource => resource.id === resourceId)[0];
    if (!target) { return []; }
    const title = (target.builtInOverrides || []).filter(field => field.internalName === 'Title')[0];
    const titleText = title && title.title !== undefined ? title.title : 'Title';
    return [{ key: 'ID', text: 'ID' }, { key: 'Title', text: titleText === 'Title' ? titleText : titleText + ' (Title)' }]
      .concat(target.fields.filter(field => ['Text', 'Number', 'DateTime'].indexOf(field.type) >= 0 && ['id', 'title'].indexOf(field.internalName.toLowerCase()) < 0 &&
        target.fields.filter(other => other.internalName.toLowerCase() === field.internalName.toLowerCase()).length === 1)
        .map(field => ({ key: field.internalName, text: field.title + ' (' + field.internalName + ')' })));
  }

  private fieldTypeLabel(type: FieldDefinition['type']): string {
    return type === 'User' ? strings.PersonOrGroup : type === 'Note' ? strings.MultilineText : type === 'DateTime' ? strings.DateAndTime : type;
  }

  private renderColumns(resource: ResourceDefinition): JSX.Element {
    const field = resource.fields.filter(value => value.id === this.state.fieldId)[0];
    const bound = !!field && this.isFieldBound(resource.id, field.id);
    const suggestedName = field && suggestedFieldName(field.title, resource.fields.filter(value => value.id !== field.id).map(value => value.internalName));
    const nameIssue = field && fieldInternalNameIssue(field.internalName);
    const duplicateName = !!field && resource.fields.some(value => value.id !== field.id && value.internalName.toLowerCase() === field.internalName.toLowerCase());
    const lookupFields = field ? this.lookupFieldOptions(field.lookupResourceId) : [];
    const unavailableLookupField = !!field && !!lookupFields.length && !!field.lookupField && !lookupFields.some(option => option.key === field.lookupField);
    const lookupOptions: { key: string; text: string; disabled?: boolean }[] = [
      { key: '', text: lookupFields.length ? strings.SelectLookupField : strings.SelectLookupTarget, disabled: true }
    ];
    if (unavailableLookupField) {
      lookupOptions.push({ key: field.lookupField, text: field.lookupField + ' (' + strings.UnavailableLookupField + ')', disabled: true });
    }
    lookupFields.forEach(option => lookupOptions.push(option));
    return <details className="sim-subpanel" key={'columns-' + resource.id} open={!this.state.columnsCollapsed}>
      <summary onClick={event => {
        event.preventDefault();
        this.setState({ columnsCollapsed: !this.state.columnsCollapsed });
      }}><strong>{strings.SolutionColumns}</strong></summary>
      <div className="sim-toolbar">{this.button(strings.AddField, 'Add', () => {
        const next = blankField();
        this.changeResource(value => {
          next.internalName = suggestedFieldName(next.title, value.fields.map(item => item.internalName));
          value.fields.push(next);
        });
        this.setState({ fieldId: next.id });
      }, !this.editable())}</div>
      <div className="sim-split sim-column-workspace">
        <ul className="sim-resource-list">{resource.fields.map(value => <li key={value.id} className="sim-item-row" aria-current={value.id === this.state.fieldId ? 'true' : undefined}>
          {this.button(value.title + ' (' + this.fieldTypeLabel(value.type) + ')', 'Column', () => this.setState({ fieldId: value.id }))}
          {this.removeButton(strings.RemoveField + ': ' + value.title + ' (' + value.internalName + ')', () => {
            this.changeResource(next => next.fields = next.fields.filter(item => item.id !== value.id));
            if (this.state.fieldId === value.id) { this.setState({ fieldId: '' }); }
          })}
        </li>)}</ul>
        {field ? <div className="sim-grid sim-column-editor">
          {this.text(strings.DisplayName, field.title, value => this.changeField(next => next.title = value))}
          {this.text(strings.ColumnDescription, field.description || '', value => this.changeField(next => next.description = value), true)}
          {this.text(strings.InternalName, field.internalName, value => this.changeField(next => next.internalName = value), false, bound)}
          {!bound && (nameIssue || duplicateName) && <p className="sim-warning" role="alert">
            {nameIssue === 'format' ? strings.InternalNameInvalid : nameIssue === 'reserved' ? strings.InternalNameReserved : strings.InternalNameDuplicate}
          </p>}
          {!bound && <div className="sim-note"><p>{strings.FieldNameHelp}</p>
            {field.internalName !== suggestedName && <div>
              <p>{strings.SuggestedInternalName}: <code>{suggestedName}</code></p>
              {this.button(strings.UseSuggestedInternalName, 'Refresh',
                () => this.changeField(next => next.internalName = suggestedName), !this.editable())}
            </div>}
          </div>}
          {this.select(strings.FieldType, field.type, fieldTypes.map(value => ({ key: value, text: this.fieldTypeLabel(value) })), value => this.changeField(next => {
            next.type = value as FieldDefinition['type'];
            next.lookupResourceId = ''; next.choices = []; next.defaultValue = '';
            delete next.dateTimeFormat; delete next.userSelectionMode; delete next.noteTextMode;
            if (next.type === 'DateTime') { next.dateTimeFormat = 'dateTime'; }
            if (next.type === 'User') { next.userSelectionMode = 'peopleOnly'; }
            if (next.type === 'Note') { next.noteTextMode = 'plainText'; }
            if (!supportsUniqueValues(next.type)) { next.enforceUniqueValues = false; }
            if (['Note', 'MultiChoice', 'URL'].indexOf(next.type) >= 0) { next.indexed = false; }
          }))}
          {bound && <p className="sim-note">{strings.ResolutionBoundTypeHelp}</p>}
          {field.type === 'DateTime' && <div>
            {this.select(strings.DateFormat, field.dateTimeFormat || '', [
              { key: '', text: strings.TypeSettingsUnmanaged }, { key: 'dateOnly', text: strings.DateOnly }, { key: 'dateTime', text: strings.DateAndTime }
            ], value => this.changeField(next => {
              if (value) { next.dateTimeFormat = value as FieldDefinition['dateTimeFormat']; } else { delete next.dateTimeFormat; }
            }))}
            <p className="sim-note">{strings.DateFormatHelp}</p>
          </div>}
          {field.type === 'User' && <div>
            {this.select(strings.PersonGroupSelection, field.userSelectionMode || '', [
              { key: '', text: strings.TypeSettingsUnmanaged }, { key: 'peopleOnly', text: strings.PeopleOnly },
              { key: 'peopleAndGroups', text: strings.PeopleAndGroups }
            ], value => this.changeField(next => {
              if (value) { next.userSelectionMode = value as FieldDefinition['userSelectionMode']; } else { delete next.userSelectionMode; }
            }))}
            <p className="sim-note">{strings.PersonGroupHelp}</p>
          </div>}
          {field.type === 'Note' && <div>
            {this.select(strings.NoteTextMode, field.noteTextMode || '', [
              { key: '', text: strings.TypeSettingsUnmanaged }, { key: 'plainText', text: strings.PlainText },
              { key: 'richText', text: strings.RichText }, { key: 'enhancedRichText', text: strings.EnhancedRichText }
            ], value => this.changeField(next => {
              if (value) { next.noteTextMode = value as FieldDefinition['noteTextMode']; } else { delete next.noteTextMode; }
            }))}
            <p className="sim-note">{strings.NoteTextModeHelp}</p>
          </div>}
          {this.check(strings.Required, field.required, value => this.changeField(next => next.required = value), !this.editable())}
          {this.check(strings.Indexed, field.indexed, value => this.changeField(next => next.indexed = next.enforceUniqueValues === true || value),
            !this.editable() || field.enforceUniqueValues === true)}
          {this.check(strings.EnforceUniqueValues, field.enforceUniqueValues === true, value => this.changeField(next => {
            next.enforceUniqueValues = value;
            if (value) { next.indexed = true; }
          }), !this.editable() || !supportsUniqueValues(field.type))}
          <p className="sim-note">{supportsUniqueValues(field.type) ? strings.UniqueValuesHelp : strings.UniqueValuesUnsupported}</p>
          {field.enforceUniqueValues === undefined && supportsUniqueValues(field.type) && <p className="sim-note">{strings.UniqueValuesUnmanaged}</p>}
          {this.text(strings.DefaultValue, field.defaultValue, value => this.changeField(next => next.defaultValue = value))}
          {(field.type === 'Choice' || field.type === 'MultiChoice') && this.text(strings.Choices, field.choices.join('\n'),
            value => this.changeField(next => next.choices = value.split('\n')), true)}
          {field.type === 'Lookup' && this.select(strings.LookupResource, field.lookupResourceId,
            [{ key: '', text: '-' }].concat(this.state.design.resources.map(value => ({ key: value.id, text: value.name }))),
            value => this.changeField(next => {
              next.lookupResourceId = value;
              if (!this.lookupFieldOptions(value).some(option => option.key === next.lookupField)) { next.lookupField = 'ID'; }
            }))}
          {field.type === 'Lookup' && this.select(strings.LookupField, lookupFields.length ? field.lookupField : '', lookupOptions,
            value => this.changeField(next => next.lookupField = value), !lookupFields.length)}
          {field.type === 'Lookup' && <p className="sim-note">{strings.LookupFieldHelp}</p>}
          {field.type === 'Lookup' && unavailableLookupField && <p className="sim-warning" role="alert">{strings.LookupFieldUnavailable}</p>}
        </div> : <p>{strings.SelectColumn}</p>}
      </div>
    </details>;
  }

  private renderViews(resource: ResourceDefinition): JSX.Element {
    const view = resource.views.filter(value => value.id === this.state.viewId)[0];
    const columns = viewColumns(resource);
    const query = view && readViewQuery(view.query, columns);
    return <details className="sim-subpanel" key={'views-' + resource.id} open={!this.state.viewsCollapsed}>
      <summary onClick={event => {
        event.preventDefault();
        this.setState({ viewsCollapsed: !this.state.viewsCollapsed });
      }}><strong>{strings.Views}</strong></summary>
      {this.button(strings.AddView, 'Add', () => {
        const next: ViewDefinition = { id: newId(), title: 'Solution view', fields: ['ID', 'Title'], rowLimit: 100, query: '' };
        this.setState({ viewEditor: next });
      }, !this.editable())}
      <div className="sim-split">
        <ul className="sim-resource-list">{resource.views.map(value => <li key={value.id} className="sim-item-row" aria-current={value.id === this.state.viewId ? 'true' : undefined}>
          {this.button(value.title, 'View', () => this.setState({ viewId: value.id }))}
          {this.removeButton(strings.RemoveView + ': ' + value.title, () => {
            this.changeResource(next => next.views = next.views.filter(item => item.id !== value.id));
            if (this.state.viewId === value.id) { this.setState({ viewId: '' }); }
          })}
        </li>)}</ul>
        {view ? <div className="sim-view-summary">
          <h3>{view.title}</h3>
          <dl><dt>{strings.Columns} ({view.fields.length})</dt><dd>{view.fields.map(name => {
            const column = columns.filter(value => value.name === name)[0]; return column ? column.title : name;
          }).join(', ')}</dd>
            <dt>{strings.ViewItemsPerPage}</dt><dd>{view.rowLimit}</dd>
            <dt>{strings.ViewQuerySummary}</dt><dd>{query.supported ?
              strings.ViewFilters + ': ' + query.design.filters.length + '; ' + strings.ViewSorting + ': ' + query.design.sorts.length +
                '; ' + strings.ViewGrouping + ': ' + query.design.groups.length : strings.ViewAdvancedQuery}</dd>
          </dl>
          {this.button(strings.ViewConfigure, 'Settings', () => this.setState({ viewEditor: clone(view) }), !this.editable())}
        </div> : <p>{strings.SelectView}</p>}
      </div>
      {this.state.viewEditor && <ViewDesigner key={this.state.viewEditor.id} resource={resource} view={this.state.viewEditor}
        disabled={!this.editable()} renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)}
        onCancel={() => this.setState({ viewEditor: undefined })}
        onSave={next => {
          if (!this.editable() || !this.resource() || this.resource().id !== resource.id) { throw new Error(strings.ViewEditorLocked); }
          this.changeResource(value => {
            const index = value.views.map(item => item.id).indexOf(next.id);
            if (index < 0) { value.views.push(clone(next)); } else { value.views[index] = clone(next); }
          });
          this.setState({ viewEditor: undefined, viewId: next.id });
        }} />}
    </details>;
  }

  private renderResourceSettings(resource: ResourceDefinition): JSX.Element {
    const bound = this.isResourceBound(resource.id);
    const suggestedUrl = suggestedResourceUrl(this.state.design, resource);
    return <details key={'resource-settings-' + resource.id} open={this.state.expandedResourceSettingsId === resource.id}>
      <summary onClick={event => {
        event.preventDefault();
        this.setState({ expandedResourceSettingsId: this.state.expandedResourceSettingsId === resource.id ? '' : resource.id });
      }}><strong>{strings.ResourceSettings}</strong></summary>
      <div className="sim-grid">
        {this.text(strings.ResourceName, resource.name, value => this.changeResource(next => next.name = value))}
        {this.check(strings.ResourcePreserveTitle, resource.titleOverride !== undefined, value => this.changeResource(next => {
          if (value) { next.titleOverride = resourceTitle(this.state.design, resource); } else { delete next.titleOverride; }
        }), !this.editable())}
        {resource.titleOverride !== undefined && this.text(strings.ResourceExistingTitle, resource.titleOverride, value => this.changeResource(next => next.titleOverride = value))}
        {this.text(strings.ResourceUrl, resource.url, value => this.changeResource(next => next.url = value), false, bound)}
        {this.select(strings.Kind, resource.kind, [{ key: 'list', text: strings.List }, { key: 'library', text: strings.DocumentLibrary }],
          value => this.changeResource(next => next.kind = value === 'library' ? 'library' : 'list'), bound)}
        {this.text(strings.Description, resource.description, value => this.changeResource(next => next.description = value), true)}
        {this.check(strings.Versioning, resource.versioning, value => this.changeResource(next => next.versioning = value), !this.editable())}
        {this.check(resource.kind === 'list' ? strings.ContentIncludeData : strings.ContentIncludeFiles, resource.includeData === true,
          value => this.changeResource(next => next.includeData = value), !this.editable() || !resource.contentSource)}
        {this.check(strings.ContentPreserveMetadata, resource.preserveMetadata === true,
          value => this.changeResource(next => next.preserveMetadata = value), !this.editable() || !resource.includeData)}
      </div>
      <p className="sim-note">{strings.ContentOptInHelp}</p>
      {resource.preserveMetadata && <p className="sim-note">{strings.ContentPreserveHelp}</p>}
      {resource.contentSource ? <p>{strings.ContentSource}: <code>{resource.contentSource.webUrl}</code> / <code>{resource.contentSource.listId}</code></p> :
        <p className="sim-warning">{strings.ContentAcquireRequired}</p>}
      {!bound && <div className="sim-note"><p>{strings.ResourceUrlHelp}</p>
        {resource.url !== suggestedUrl && <div>
          <p>{strings.SuggestedUrl}: <code>{suggestedUrl}</code></p>
          {this.button(strings.UseSuggestedUrl, 'Refresh', () => this.changeResource(next => next.url = suggestedUrl), !this.editable())}
        </div>}
      </div>}
    </details>;
  }

  private renderResources(): JSX.Element {
    const resource = this.resource();
    return <section>
      <h2>{strings.Resources}</h2>
      <p>{strings.ResourceCaptureWorkflowHelp}</p>
      <div className="sim-toolbar sim-resource-command-bar" role="group" aria-label={strings.Resources}>
        {this.button(strings.ResourceCaptureRegister, 'Add', () => this.openResourcePicker('register'), !this.editable())}
        {this.button(strings.ResourceRecapture, 'Refresh', () => this.recaptureResource(resource.id),
          !resource || !this.editable() || !this.isResourceBound(resource.id) && !(this.state.captures || []).some(value => value.resourceId === resource.id))}
        {this.button(strings.CaptureResource, 'Copy', () => this.openResourceTools(false), !this.editable())}
        {this.button(strings.ResourceHistory, 'History', () => this.selectTab('history', resource.id), !resource || !this.state.stored || this.dirty())}
        {this.button(strings.AddResource, 'Add', () => {
          const next = blankResource();
          next.management = { intent: 'managed' };
          next.url = suggestedResourceUrl(this.state.design, next);
          this.change(design => design.resources.push(next)); this.setState({ resourceId: next.id, fieldId: '', viewId: '', expandedResourceSettingsId: next.id });
        }, !this.editable())}
        {React.cloneElement(this.button(strings.ResourceDuplicateSelected, 'Copy', () => this.openResourceCopy(), !resource || !this.editable()),
          { ref: (button: HTMLButtonElement) => this.duplicateResourceButton = button })}
        {React.cloneElement(this.button(strings.ImportResource, 'Upload', () => this.resourceUpload.click(), !this.editable()),
          { ref: (button: HTMLButtonElement) => this.importResourceButton = button })}
        <input type="file" hidden={true} aria-label={strings.ImportResource} accept=".json,application/json" disabled={!this.editable()}
          ref={element => this.resourceUpload = element} onChange={event => this.readUpload(event, true)} />
        {this.button(strings.ExportResource, 'Download', () => this.perform(async () => {
          const definition = resourceExportDefinition(this.state.design, resource);
          this.download(resourceExportFileName(resource), definition, true); this.setState({ status: '' });
        }), !resource || !this.resourceExportReviewed())}
        {this.button(strings.Advanced, 'Code', () => this.openResourceTools(true), !this.state.design || this.state.busy)}
      </div>
      {!!(this.state.captures || []).length && <div className="sim-note"><p>{strings.ResourceCapturePending}</p>
        {(this.state.captures || []).map(capture => <div key={capture.resourceId}>
          <code>{capture.binding.url}</code>
          {this.button(strings.ResourceCaptureClear, 'Cancel', () => this.setState(previous => ({
            captures: previous.captures.filter(value => value.resourceId !== capture.resourceId), plan: undefined, queuedResolutions: [],
            securityReview: undefined, acknowledged: false, confirmation: ''
          })), !this.editable())}
        </div>)}
      </div>}
      {resource && this.renderResourceExportReview()}
      <div className="sim-split sim-resource-workspace">
        <ul className="sim-resource-list">{this.state.design.resources.map(value => <li key={value.id} className="sim-item-row" aria-current={value.id === this.state.resourceId ? 'true' : undefined}>
          {this.button(resourceTitle(this.state.design, value), value.kind === 'list' ? 'BulletedList' : 'FabricFolder',
            () => this.selectResource(value.id), this.state.busy)}
          {value.includeData && <span className="sim-note">{strings.ContentIncluded}</span>}
          {this.removeButton(strings.RemoveResource + ': ' + resourceTitle(this.state.design, value), () => {
            if (this.state.design.security && (this.state.design.security.folders || []).some(folder => folder.resourceId === value.id)) {
              this.setState({ error: strings.SecurityRemoveFoldersBeforeLibrary }); return;
            }
            this.change(design => design.resources = design.resources.filter(item => item.id !== value.id));
            if (this.state.resourceId === value.id) { this.setState({ resourceId: '', fieldId: '', viewId: '', expandedResourceSettingsId: '' }); }
          })}
        </li>)}</ul>
        {resource ? <div className="sim-editor sim-resource-editor">
          {this.renderResourceSettings(resource)}
          {!this.isResourceBound(resource.id) && <details key={'adopt-' + resource.id}><summary><strong>{strings.Adopt}</strong></summary><p>{strings.RecoveryWarning}</p>
            {this.pickerInput(strings.AdoptionId, this.state.adoptionId, 'adopt')}
            {this.confirmation()}
            {this.button(strings.Adopt, 'Link', () => this.perform(async () => {
              await this.setStored(await this.props.store.adopt(this.state.stored, resource.id, this.state.adoptionId, this.state.confirmation), strings.Saved);
            }), !this.state.stored || this.dirty() || !this.editable() || !solutionNameMatches(this.state.confirmation, this.state.design.name))}
          </details>}
          {this.state.stored && this.state.stored.bindings.some(value => value.resourceId === resource.id) &&
            <p className="sim-note">{strings.ResolutionOwnedResourceHelp}</p>}
          {this.renderBuiltInColumns(resource)}
          {this.renderColumns(resource)}
          {this.renderViews(resource)}
        </div> : <p>{strings.SelectResource}</p>}
      </div>
      <ManagedColumnsPanel store={this.props.store} disabled={this.state.busy} readOnly={true}
        kind={resource ? resource.kind : 'both'} refreshKey={this.state.settingsOpen}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
      {this.state.stored && <div><p>{strings.ContentSelectionShortcutHelp}</p>
        {this.button(strings.ContentOpenWorkspace, 'Copy', () => this.selectTab('contentTransfer'))}</div>}
    </section>;
  }

  private changeDataSet(dataset: DataSetDefinition): void {
    this.change(design => { design.dataSets = (design.dataSets || []).map(value => value.id === dataset.id ? dataset : value); });
  }
  private async importData(file: File, replace: boolean, dataset: DataSetDefinition): Promise<void> {
    if (this.state.stored && this.state.stored.runId || this.state.pendingPackage || this.state.dataImport || this.state.resourceTransfer || this.state.snapshotPublished) { throw new Error(strings.SetupBlocked); }
    if (file.size > 2000000 || !/\.(csv|json)$/i.test(file.name)) { throw new Error(strings.DataImportLimit); }
    const design = clone(this.state.design);
    const target = design.dataSets.filter(value => value.id === dataset.id)[0];
    if (!target) { throw new Error(strings.DataImportChanged); }
    const source = parseDataImport(await this.readTextFile(file), /\.csv$/i.test(file.name));
    if (!this.mounted || !equal(design, this.state.design)) { throw new Error(strings.DataImportChanged); }
    autoDataMapping(source, design, target);
    this.setState({ dataImport: { source, fileName: file.name, replace, base: design, datasetId: dataset.id }, status: '' });
  }
  private commitDataImport(mappings: DataColumnMapping[], dates?: DataImportDateOptions, choices: DataChoiceResolution[] = [],
    library?: LibraryImportOptions, files: DataImportFile[] = []): void | Promise<void> {
    const pending = this.state.dataImport;
    if (!pending || this.state.busy || this.state.pendingPackage || this.state.resourceTransfer || this.state.stored && this.state.stored.runId ||
      !equal(pending.base, this.state.design)) { throw new Error(strings.DataImportChanged); }
    if (!pending.source.rows.length) { throw new Error(strings.DataImportEmpty); }
    const target = pending.base.dataSets.filter(value => value.id === pending.datasetId)[0];
    if (pending.base.resources.some(value => value.id === target.resourceId && value.kind === 'library')) {
      return this.commitLibraryImport(mappings, dates, choices, library, files);
    }
    const review = reviewMappedDataImport(pending.source, mappings, pending.base, target, pending.replace, dates, choices);
    this.stageDataSet(review.solution.dataSets.filter(value => value.id === target.id)[0], review.solution); this.closeDataImport();
  }
  private async commitLibraryImport(mappings: DataColumnMapping[], dates: DataImportDateOptions, choices: DataChoiceResolution[],
    library: LibraryImportOptions, files: DataImportFile[]): Promise<void> {
    const pending = this.state.dataImport;
    const target = pending.base.dataSets.filter(value => value.id === pending.datasetId)[0];
    const plans = planLibraryImport(pending.source, library, files);
    const review = reviewMappedDataImport(pending.source, mappings, pending.base, target, pending.replace, dates, choices, libraryPreviewFiles(plans));
    pruneSampleDocuments(review.solution);
    const uploads = await materializeLibraryFiles(review.solution, review.rows, plans, library.includeValues, target.resourceId);
    const dataset = review.solution.dataSets.filter(value => value.id === target.id)[0];
    dataset.rows = pending.replace ? review.rows : mergeDataRows(target.rows, review.rows, target.keyFieldId);
    pruneSampleDocuments(review.solution); validateSolution(review.solution);
    if (!this.mounted || this.state.dataImport !== pending || !equal(pending.base, this.state.design) ||
      this.state.stored && this.state.stored.runId) { throw new Error(strings.DataImportChanged); }
    this.stageDataSet(dataset, review.solution, uploads); this.closeDataImport();
  }
  private stageDataSet(dataset: DataSetDefinition, definition: SolutionDefinition = this.state.design, uploads: DocumentContent[] = []): void {
    const design = clone(definition);
    design.dataSets = design.dataSets.map(value => value.id === dataset.id ? dataset : value);
    pruneSampleDocuments(design);
    validateDataSets(design);
    this.setState({ design, pageUploads: (this.state.pageUploads || []).concat(uploads).filter(upload =>
      design.documents.some(document => document.id === upload.document.id)),
      plan: undefined, dataReview: undefined, dataCandidates: undefined, dataSelection: [], dataConfirmation: '',
      productionSamplesApproved: false, pageReview: undefined, pageValidation: undefined, exportReviewed: false, json: '', status: strings.Dirty });
  }
  private dataContextKey(): string {
    const stored = this.state.stored;
    return JSON.stringify([this.state.design && this.state.design.id, this.props.store.webUrl, this.props.store.environment,
      this.props.store.targetContext, stored && stored.currentRelease, stored && stored.draftEtag, stored && stored.bindings]);
  }
  private async browseData(dataset: DataSetDefinition): Promise<void> {
    const base = clone(this.state.design);
    const context = this.dataContextKey();
    this.setState({ dataCapture: undefined, dataCaptureOpen: false, dataSelection: [] });
    const review = await this.props.store.reviewDataCapture(this.state.stored, base, dataset.id);
    if (!this.mounted || context !== this.dataContextKey() || !equal(base, this.state.design) || dataset.id !== this.state.dataSetId) {
      throw new Error(strings.DataCaptureStale);
    }
    this.setState({ dataCapture: { review, base, context, datasetId: dataset.id }, dataCaptureOpen: true, status: '' });
  }
  private async captureSelectedData(): Promise<void> {
    const pending = this.state.dataCapture;
    if (!pending || pending.context !== this.dataContextKey() || !equal(pending.base, this.state.design)) { throw new Error(strings.DataCaptureStale); }
    const selected = this.state.dataSelection || [];
    if (!selected.length || selected.length > 50 || selected.some(id => !pending.review.items.some(item => item.id === id))) {
      throw new Error(strings.DataCaptureSelectLimit);
    }
    const rows = await this.props.store.captureDataRows(this.state.stored, pending.base, pending.datasetId, selected);
    if (pending.context !== this.dataContextKey() || !equal(pending.base, this.state.design) || rows.length !== selected.length ||
      rows.some((row, index) => !equal(row.values, pending.review.items.filter(item => item.id === selected[index])[0].row.values))) {
      throw new Error(strings.DataCaptureStale);
    }
    const target = clone(pending.base.dataSets.filter(value => value.id === pending.datasetId)[0]);
    target.rows = mergeDataRows(target.rows, rows, target.keyFieldId);
    this.stageDataSet(target);
    this.setState({ dataCapture: undefined, dataCaptureOpen: false, dataSelection: [] });
  }
  private dataReadiness(): { review?: DataDeploymentPlan; reviewReason: string; approvalReason: string; deployReason: string; requiresName: boolean; unpublished: boolean } {
    const stored = this.state.stored;
    const unpublished = !!stored && !!stored.draftVersion && !!stored.currentReleaseVersion && stored.draftVersion !== stored.currentReleaseVersion;
    const reviewReason = !stored || this.dirty() ? strings.DataReadinessSave :
      !stored.currentRelease || unpublished ? strings.DataReadinessPublish :
      this.missingCompareDestination() ? strings.CompareDestinationRequired :
      !this.props.store.environmentReady ? strings.DataDeployEnvironmentRequired :
      !this.editable() ? strings.DataDeployNotReady : '';
    const candidate = this.state.dataReview;
    const review = candidate && this.state.dataReviewContext === this.dataContextKey() && candidate.solution.id === this.state.design.id &&
      candidate.target === this.props.store.webUrl && candidate.environment === this.props.store.environment ? candidate : undefined;
    const approvalReason = reviewReason || (!review ? strings.DataDeployReviewRequired : review.blockers.length ? strings.DataDeployBlocked :
      !review.operations.some(value => value.action === 'Create' || value.action === 'Update') ?
        review.operations.length ? strings.DataReadinessUnchanged : strings.DataDeployNoChanges : '');
    const requiresName = !!review && dataDeploymentRequiresName(review);
    const deployReason = approvalReason || ((requiresName ? !solutionNameMatches(this.state.dataConfirmation, review.solution.name) :
      !this.state.dataAcknowledged) ? requiresName ? strings.DataConfirmName : strings.DataConfirmReviewed :
      review.productionSamples && !this.state.productionSamplesApproved ? strings.DataProductionApprove : '');
    return { review, reviewReason, approvalReason, deployReason, requiresName, unpublished };
  }
  private async reviewPublishedData(): Promise<void> {
    const context = this.dataContextKey();
    this.setState({ dataReview: undefined, dataReviewContext: '', dataReviewOpen: false, dataConfirmation: '', dataAcknowledged: false, productionSamplesApproved: false });
    const dataReview = await this.props.store.reviewData(this.state.stored);
    if (!this.mounted || context !== this.dataContextKey()) { throw new Error(strings.DataDeployReviewRequired); }
    this.setState({ dataReview, dataReviewContext: context, dataReviewOpen: true, status: '' });
  }
  private deployReviewedData(): Promise<void> {
    const readiness = this.dataReadiness();
    return this.perform(async () => {
      if (!readiness.review || readiness.deployReason) { throw new Error(readiness.deployReason || strings.DataDeployReviewRequired); }
      this.setState({ dataReviewOpen: false });
      const report = await this.props.store.deployData(this.state.stored, readiness.review, !!this.state.productionSamplesApproved,
        readiness.requiresName ? this.state.dataConfirmation || '' : !!this.state.dataAcknowledged,
        progress => { if (this.mounted) { this.setState({ report: progress, stored: { ...this.state.stored, runId: progress.id } }); } });
      await this.setStored(await this.props.store.load(this.state.stored.rowId), strings.DataDeployed); this.setState({ report });
    });
  }
  private renderDatasetExportDialog(): JSX.Element {
    const pending = this.state.dataExport;
    if (!pending) { return undefined; }
    const dataset = this.state.design.dataSets.filter(value => value.id === pending.datasetId)[0];
    if (!dataset || !equal(pending.base, this.state.design) || pending.context !== this.dataContextKey() ||
      pending.datasetId !== this.state.dataSetId) { return undefined; }
    return <ManagerModal title={strings.DataExportTitle} help={strings.DataExportHelp} className="sim-solution-export"
      useSiteTheme={this.props.useSiteTheme} onClose={() => this.setState({ dataExport: undefined })}>
      <div className="sim-dialog-body"><h3>{dataset.name}</h3><p>{strings.DataRows}: {dataset.rows.length}</p>
        {this.check(strings.DataExportApprove, pending.reviewed, reviewed => this.setState({ dataExport: { ...pending, reviewed } }))}
      </div>
      <footer className="sim-toolbar">
        {this.button(strings.DataExportRows, 'Download', () => this.perform(async () => {
          validateDataSets(this.state.design);
          this.download('dataset-' + dataset.id + '.json', JSON.parse(dataFileRows(this.state.design, dataset)), false, dataset.id);
          this.setState({ dataExport: undefined, status: '' });
        }), !pending.reviewed)}
        {this.button(strings.ViewCancel, 'Cancel', () => this.setState({ dataExport: undefined }))}
      </footer>
    </ManagerModal>;
  }
  private renderDataReviewDialog(): JSX.Element {
    const readiness = this.dataReadiness();
    const review = readiness.review;
    if (!review || !this.state.dataReviewOpen) { return undefined; }
    return <ManagerModal title={strings.DataReview} help={strings.DataDeployHelp} className="sim-data-review-dialog"
      useSiteTheme={this.props.useSiteTheme} onClose={() => this.setState({ dataReviewOpen: false })}>
      <div className="sim-dialog-body">
        <p><strong>{review.solution.name}</strong> - {strings.EnvironmentType}: {strings['Environment' + review.environment]} - {review.target}</p>
        <p>{strings.DataPublishedSnapshot}: <code>{this.state.stored.currentRelease}</code></p>
        <p>{strings.DataExcluded}: {review.excluded.join(', ') || strings.NoRelease}</p>
        <details open={!!review.blockers.length}><summary>{strings.DataConflicts} ({review.blockers.length})</summary>{this.renderBlockers(review.blockers)}</details>
        {['Create', 'Update', 'Skip'].map(action => {
          const operations = review.operations.filter(value => value.action === action);
          return <details key={action} open={action !== 'Skip' && !!operations.length}>
            <summary>{strings['DataAction' + action]} ({operations.length})</summary>
            <table><thead><tr><th>{strings.DataSet}</th><th>{strings.Operation}</th><th>{strings.DataValues}</th></tr></thead>
              <tbody>{operations.map(operation => <tr key={operation.datasetId + ':' + operation.rowId}>
                <td>{operation.label}{operation.file && <p><strong>{strings.LibraryDestinationPath}: </strong>{operation.file.path}
                  {operation.file.sha256 && <span> - SHA256: <code>{operation.file.sha256}</code></span>}</p>}</td>
                <td>{strings['DataAction' + action]}</td><td><details><summary>{strings.DataValues}</summary>
                  <p>{strings.DataLookupReviewHelp}</p>
                  <table><thead><tr><th>{strings.DataColumn}</th><th>{strings.DataCurrentValues}</th><th>{strings.DataPackagedValues}</th></tr></thead><tbody>
                    {dataFields(review.solution.resources.filter(value => value.id === review.solution.dataSets.filter(candidate => candidate.id === operation.datasetId)[0].resourceId)[0])
                      .filter(field => Object.prototype.hasOwnProperty.call(operation.values, field.id)).map(field => <tr key={field.id}>
                        <td>{field.title}</td><td>{JSON.stringify(operation.before[field.id])}</td><td>{JSON.stringify(operation.values[field.id])}</td>
                      </tr>)}
                  </tbody></table>
                </details></td>
              </tr>)}</tbody></table>
          </details>;
        })}
        <p className="sim-note" role="status">{readiness.approvalReason || strings.DataReadinessApprove}</p>
        {review.productionSamples && this.check(strings.DataProductionApprove, !readiness.approvalReason && !!this.state.productionSamplesApproved,
          value => this.setState({ productionSamplesApproved: value }), !!readiness.approvalReason)}
        {readiness.requiresName ? <div><p className="sim-warning">{strings.DataOverwriteWarning}</p>
          <label className="sim-input">{strings.DataConfirmName}{this.requiredSolutionName(review.solution.name)}<input type="text"
            disabled={this.state.busy || !!readiness.approvalReason} value={this.state.dataConfirmation || ''}
            onChange={event => this.setState({ dataConfirmation: event.currentTarget.value })} /></label></div> :
          this.check(strings.DataConfirmReviewed, !readiness.approvalReason && !!this.state.dataAcknowledged,
            value => this.setState({ dataAcknowledged: value }), !!readiness.approvalReason)}
      </div>
      <footer className="sim-toolbar"><p role="status">{readiness.deployReason || strings.DataReadyToDeploy}</p>
        {this.button(strings.DataDeploy, 'Upload', () => this.deployReviewedData(), !!readiness.deployReason)}
        {this.button(strings.DialogClose, 'Cancel', () => this.setState({ dataReviewOpen: false }))}
      </footer>
    </ManagerModal>;
  }
  private renderDataCaptureDialog(): JSX.Element {
    const pending = this.state.dataCapture;
    if (!pending || !this.state.dataCaptureOpen) { return undefined; }
    const review = pending.review;
    const selected = this.state.dataSelection || [];
    return <ManagerModal title={strings.DataCapture} help={strings.DataCaptureHelp} className="sim-data-review-dialog"
      useSiteTheme={this.props.useSiteTheme} onClose={() => this.setState({ dataCaptureOpen: false })}>
      <div className="sim-dialog-body">
        <p>{strings.DataCaptureSite}: {review.site}<br />{strings.DataCaptureList}: {review.listTitle} - {review.listUrl}<br /><code>{review.listId}</code></p>
        <p>{strings.DataCaptureLiveCount}: {review.items.length} | {strings.DataCaptureReportedCount}: {review.reportedCount} | {strings.DataCaptureDatasetCount}: {review.datasetCount}</p>
        <p className="sim-note">{strings.DataCaptureScopeHelp}</p>
        {!!this.visibleError() && <p className="sim-error" role="alert">{this.visibleError()}</p>}
        {!review.items.length && <p role="status">{strings.DataCaptureEmpty}</p>}
        {['New', 'Changed', 'Unchanged'].map(status => {
          const items = review.items.filter(item => item.status === status);
          return <details key={status} open={status !== 'Unchanged' && !!items.length}><summary>{strings['DataCapture' + status]} ({items.length})</summary>
            {items.map(item => <label key={item.id} className="sim-check"><input type="checkbox" checked={selected.indexOf(item.id) >= 0}
              aria-checked={selected.indexOf(item.id) >= 0} disabled={this.state.busy || selected.length >= 50 && selected.indexOf(item.id) < 0}
              onChange={event => this.setState({ dataSelection: event.currentTarget.checked ? selected.concat(item.id) : selected.filter(id => id !== item.id) })} />
              {item.key} - {item.title}</label>)}
          </details>;
        })}
        <details><summary>{strings.DataCaptureDatasetOnly} ({review.datasetOnly.length})</summary>
          <p>{strings.DataCaptureDatasetOnlyHelp}</p>
          <ul>{review.datasetOnly.map(row => <li key={row.id}>{String(row.values[pending.base.dataSets.filter(value => value.id === pending.datasetId)[0].keyFieldId])}</li>)}</ul>
        </details>
      </div>
      <footer className="sim-toolbar"><p>{strings.DataImportSelectedCount}: {selected.length} / 50</p>
        {this.button(strings.DataCaptureSelected, 'Add', () => this.perform(() => this.captureSelectedData()), !selected.length || selected.length > 50 || !this.editable())}
        {this.button(strings.DataCloseCapture, 'Cancel', () => this.setState({ dataCaptureOpen: false }))}
      </footer>
    </ManagerModal>;
  }
  private renderData(): JSX.Element {
    const design = this.state.design;
    const datasets = design.dataSets || [];
    const dataset = datasets.filter(value => value.id === this.state.dataSetId)[0];
    const library = !!dataset && design.resources.some(value => value.id === dataset.resourceId && value.kind === 'library');
    const readiness = this.dataReadiness();
    const review = readiness.review;
    return <section className="sim-data"><h2>{strings.Data}</h2><p>{strings.DataHelp}</p>
      <p className="sim-note">{strings.DataPackageWarning}</p>
      <div className="sim-toolbar">
        {this.button(strings.DataAddSet, 'Add', () => {
          const resource = design.resources.filter(value => value.kind === 'list' || value.kind === 'library')[0];
          const key = resource.fields.filter(field => ['Text', 'Choice', 'Number'].indexOf(field.type) >= 0 && field.enforceUniqueValues)[0];
          const id = newId();
          this.change(value => {
            if (!value.dataSets) { value.dataSets = []; }
            value.dataSets.push({ id, name: strings.DataNewSet + ' ' + (datasets.length + 1), resourceId: resource.id, purpose: resource.kind === 'library' ? 'sample' : 'reference',
              environments: resource.kind === 'library' ? ['Dev', 'Test'] : ['Dev', 'Test', 'Production'], keyFieldId: key && key.id || '', lookupDataSets: {}, rows: [] });
          });
          this.setState({ dataSetId: id });
        }, !this.editable() || !design.resources.some(value => value.kind === 'list' || value.kind === 'library') || datasets.length >= 50)}
        {this.button(strings.DataRemoveSet, 'Delete', () => this.change(value => value.dataSets = datasets.filter(candidate => candidate.id !== dataset.id)), !dataset || !this.editable())}
      </div>
      {this.select(strings.DataSet, this.state.dataSetId || '', [{ key: '', text: strings.DataSelectSet }].concat(datasets.map(value => ({
        key: value.id, text: value.name + ' (' + value.rows.length + ')'
      }))), value => this.setState({ dataSetId: value, dataCandidates: undefined, dataSelection: [] }))}
      {dataset && <div>
        <DataDesigner solution={design} dataset={dataset} disabled={!this.editable()} exportAllowed={true} onChange={value => this.changeDataSet(value)}
          onImportExisting={replace => {
            this.dataImportReturnFocus = typeof document === 'undefined' ? undefined : document.activeElement as HTMLElement;
            this.setState({ existingListImport: { base: clone(design), datasetId: dataset.id, replace } });
          }}
          onImport={(file, replace) => {
            this.dataImportReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
            this.perform(async () => this.importData(file, replace, dataset));
          }}
          onExport={() => this.setState({ dataExport: { datasetId: dataset.id, base: clone(design), context: this.dataContextKey(), reviewed: false } })}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
        {!library && <div><h3>{strings.DataCapture}</h3><p className="sim-warning">{strings.DataCaptureHelp}</p>
        {this.button(strings.DataBrowse, 'OpenFolderHorizontal', () => this.perform(async () => this.browseData(dataset)), !this.state.stored || !this.editable())}
        {this.state.dataCapture && this.button(strings.DataCaptureShow, 'View', () => this.setState({ dataCaptureOpen: true }))}</div>}
      </div>}
      <h3>{strings.DataDeployment}</h3><p>{strings.DataDeployHelp}</p>
      {this.state.stored && this.state.stored.currentRelease && <p className="sim-note">
        {strings.DataPublishedSnapshot}: {this.state.stored.currentReleaseVersion || strings.RunMetadataUnavailable} -
        <code>{this.state.stored.currentRelease}</code></p>}
      {this.state.stored && this.state.stored.currentRelease && this.state.stored.draftVersion &&
        this.state.stored.currentReleaseVersion && this.state.stored.draftVersion !== this.state.stored.currentReleaseVersion &&
        <p className="sim-warning">{strings.DataUnpublishedChanges}</p>}
      <h3>{strings.DataReadinessTitle}</h3>
      <ol className="sim-readiness">
        <li>{strings.DataReadinessStepSave} - {this.state.stored && !this.dirty() ? strings.DataReadinessDone : strings.DataReadinessNext}</li>
        <li>{strings.DataReadinessStepPublish} - {this.state.stored && this.state.stored.currentRelease && !readiness.unpublished && !this.dirty() ? strings.DataReadinessDone : strings.DataReadinessNext}</li>
        <li>{strings.DataReadinessStepDestination} - {this.props.store.environmentReady && !this.missingCompareDestination() ? strings.DataReadinessDone : strings.DataReadinessNext}</li>
        <li>{strings.DataReadinessStepInfrastructure} - {review && !review.blockers.length ? strings.DataReadinessDone : strings.DataReadinessDuringReview}</li>
        <li>{strings.DataReadinessStepReview} - {review ? strings.DataReadinessDone : strings.DataReadinessNext}</li>
        <li>{strings.DataReadinessStepApprove}</li>
        <li>{strings.DataDeploy}</li>
      </ol>
      <p className="sim-note">{strings.DataReadinessSnapshotHelp}</p>
      <p className="sim-note" role="status">{readiness.reviewReason || (!datasets.length ? strings.DataReadinessNoDatasets : strings.DataReadinessReviewHelp)}</p>
      {this.button(strings.DataReview, 'CheckMark', () => this.perform(() => this.reviewPublishedData()), !!readiness.reviewReason || !datasets.length)}
      {review && this.button(strings.DataShowReview, 'View', () => this.setState({ dataReviewOpen: true }))}
      <p className="sim-note sim-deploy-guidance" role="status">{readiness.deployReason || strings.DataReadyToDeploy}</p>
      {this.button(strings.DataDeploy, 'Upload', () => this.deployReviewedData(), !!readiness.deployReason)}
      {this.renderReportLink('Data')}
    </section>;
  }

  private renderPageInventory(page: PageRegistration): JSX.Element {
    try {
      const controls = pageInventory(page, this.state.design);
      return <details><summary>{strings.PageInventory} ({controls.length})</summary><p>{strings.PageInventoryHelp}</p>
        {controls.map((control, index) => <details key={index} className="sim-control-inventory">
          <summary><strong>{control.title || strings.PageControl}</strong>
            <span className="sim-inventory-summary">{control.references.length} {strings.PageListReferences}</span></summary>
          {!control.references.length && <p>{strings.PageNoDiscoverableLists}</p>}
          {!!control.references.length && <table><thead><tr><th>{strings.PageConfiguredList}</th><th>{strings.PageSolutionTarget}</th><th>{strings.PageStatusInSolution}</th></tr></thead>
            <tbody>{control.references.map((reference, position) => <tr key={position}>
              <td>{reference.configured}</td><td>{reference.title || strings.PageNoSolutionTarget}</td><td>{strings['PageReference' + reference.status]}</td>
            </tr>)}</tbody></table>}
          <ul>{control.issues.map((issue, position) => <li key={position}>{issue}</li>)}</ul>
          <details><summary>{strings.PageTechnicalDetails}</summary>
            <p>{strings.PageComponentId}: <code>{control.id}</code><br />{strings.PageInstanceId}: <code>{control.instanceId || strings.PageUnknownInstance}</code>
              <br />{strings.PageDataVersion}: {control.dataVersion || '-'}</p>
            <ul>{control.references.map((reference, position) => <li key={position}>{reference.configured}
              <ul>{reference.evidence.map((evidence, evidenceIndex) => <li key={evidenceIndex}>{evidence.path}: <code>{evidence.value}</code></li>)}</ul>
            </li>)}</ul>
          </details>
        </details>)}
      </details>;
    } catch (error) {
      console.error('[SolutionInfrastructure] Cannot inspect page inventory.', error);
      return <p className="sim-error">{strings.PageInventoryFailed}: {error.message}</p>;
    }
  }
  private renderPages(): JSX.Element {
    const design = this.state.design;
    const ready = !!this.state.stored && !this.dirty() && this.editable() && !this.state.newPageOpen && !this.state.pageEditId;
    const planned = design.pages.filter(page => page.create && !page.snapshot);
    const eligible = design.pages.filter(page => this.canRecapturePage(page));
    const creation = this.state.pageCreation;
    return <section className="sim-registered-pages"><h2>{strings.Pages}</h2><p className="sim-note">{strings.PageScope}</p>
      <details><summary>{strings.PageLimitTitle}</summary><p>{strings.PageLimit}</p></details>
      <div className="sim-grid">
        {this.text(strings.PageFolder, design.pageFolder || design.abbreviation, value => this.change(next => {
          next.pageFolder = value;
          next.pages.filter(page => page.create && !page.snapshot).forEach(page =>
            page.serverRelativeUrl = new URL(page.sourceWeb).pathname.replace(/\/$/, '') + '/SitePages/' + value + '/' + page.serverRelativeUrl.slice(page.serverRelativeUrl.lastIndexOf('/') + 1));
        }), false, !!design.pageFolderLocked)}
        <p className="sim-note">{design.pageFolderLocked ? strings.PageFolderLocked : strings.PageFolderHelp}</p>
      </div>
      <div className="sim-toolbar">
        {this.button(strings.PageNew, 'Add', () => {
          if (this.state.newPageOpen) { this.closePageEditor(); } else { this.openPageEditor(); }
        }, !this.editable())}
        {this.button(strings.PageAddExisting, 'OpenFolderHorizontal', () => this.perform(async () => this.loadPageFolder('')), !this.editable())}
        {this.button(strings.PageRecaptureAll, 'Refresh', () => this.perform(async () => this.recaptureAll(false)), !this.editable() || !!this.state.newPageOpen || !!this.state.pageEditId || !eligible.length)}
        {this.button(strings.PageRecaptureValidate, 'CheckMark', () => this.perform(async () => this.recaptureAll(true)), !this.editable() || !!this.state.newPageOpen || !!this.state.pageEditId || !eligible.length)}
      </div>
      {this.state.newPageOpen && this.renderPageEditor()}
      {this.state.pageCaptureSummary && <p role="status">{this.state.pageCaptureSummary}</p>}
      {this.state.pageBrowser && this.renderPageBrowser()}
      <div className="sim-toolbar">
        {this.button(strings.PageReviewCreation, 'PageAdd', () => this.perform(async () => {
          const pageCreation = await this.props.store.reviewPageCreation(this.state.stored);
          this.setState({ pageCreation, pageSetupApproved: undefined, pageReview: undefined, status: '' });
        }), !ready || !planned.length)}
        {this.button(strings.PageReview, 'CheckMark', () => this.perform(async () => {
          const pageReview = await this.props.store.reviewPages(this.state.stored);
          this.setState({ pageReview, pageValidation: undefined, pageUpdatesApproved: false, pageConfirmation: '', status: pageReview.blockers.length ? strings.PageValidationBlocked : strings.PageReady });
        }), !this.state.design.pages.length || !this.state.stored || !this.state.stored.currentRelease || this.dirty() || !this.editable())}
      </div>
      {!!planned.length && <p className="sim-note">{strings.PageSaveFirst}</p>}
      {creation && equal(creation.solution, design) && <div className="sim-page-creation" role="region" aria-label={strings.PageReviewCreation}>
        <h3>{strings.PageReviewCreation}</h3>
        <p>{strings.PageCreationHelp}</p><p className="sim-target">{creation.folder}</p>
        {!!creation.blockers.length && <ul className="sim-error">{creation.blockers.map((issue, index) => <li key={index}>{issue}</li>)}</ul>}
        {!!creation.warnings.length && <ul className="sim-warning">{creation.warnings.map((issue, index) => <li key={index}>{issue}</li>)}</ul>}
        <ul>{creation.pages.map(page => <li key={page.id}>{page.url}
          {page.needsModernSetup && <div>
            <p>{strings.PageSetupHelp}</p>
            <ul className="sim-error">{page.setupBlockers.map((issue, index) => <li key={index}>{issue}</li>)}</ul>
            {this.check(strings.PageSetupApprove, this.state.pageSetupApproved === page.id,
              value => this.setState({ pageSetupApproved: value ? page.id : undefined }), !ready || !!page.setupBlockers.length)}
            {this.button(strings.PageSetupComplete, 'Repair', () => this.perform(async () => {
              const stored = this.state.stored;
              const report = await this.props.store.completeModernPageSetup(stored, creation, page.id, this.state.pageSetupApproved === page.id, progress => {
                if (this.mounted) { this.setState({ report: progress, stored: { ...this.state.stored, runId: progress.id } }); }
              });
              await this.setStored(await this.props.store.load(stored.rowId), strings.PageSetupCompleted);
              this.setState({ report });
            }), !ready || !!page.setupBlockers.length || this.state.pageSetupApproved !== page.id)}
          </div>}
        </li>)}</ul>
        {this.button(strings.PageCreateDrafts, 'PageAdd', () => this.perform(async () => {
          const stored = this.state.stored;
          const report = await this.props.store.createDraftPages(stored, creation, progress => {
            if (this.mounted) { this.setState({ report: progress, stored: { ...this.state.stored, runId: progress.id } }); }
          });
          await this.setStored(await this.props.store.load(stored.rowId), strings.PageCreated);
          this.setState({ report });
        }), !ready || !!creation.blockers.length)}
      </div>}
      {this.state.pageReview && <div>
        {this.renderPageValidation(this.state.pageReview)}
        {this.check(strings.PageApproveUpdates, !!this.state.pageUpdatesApproved, value => this.setState({ pageUpdatesApproved: value }))}
        <label className="sim-input">{strings.PageConfirmName}{this.requiredSolutionName(this.state.pageReview.solution.name)}<input type="text" value={this.state.pageConfirmation || ''} disabled={this.state.busy}
          onChange={event => this.setState({ pageConfirmation: event.currentTarget.value })} /></label>
        {this.button(strings.PageDeploy, 'Upload', () => this.perform(async () => {
          const report = await this.props.store.deployPages(this.state.stored, this.state.pageReview, !!this.state.pageUpdatesApproved,
            this.state.pageConfirmation || '', progress => {
              if (this.mounted) { this.setState({ report: progress, stored: { ...this.state.stored, runId: progress.id } }); }
            });
          await this.setStored(await this.props.store.load(this.state.stored.rowId), strings.PageDeployed);
          this.setState({ report });
        }), this.dirty() || !this.editable() || !!this.state.pageReview.blockers.length ||
          !solutionNameMatches(this.state.pageConfirmation, this.state.pageReview.solution.name) ||
          !this.state.pageUpdatesApproved && this.state.pageReview.pages.some(page => page.action === 'Update'))}
      </div>}
      {!design.pages.length && <p>{strings.PageEmpty}</p>}
      {!!design.pages.length && <table className="sim-pages-table"><thead><tr>
        <th>{strings.PageTitle}</th><th>{strings.Status}</th><th>{strings.PageLastCaptured}</th><th>{strings.PageControls}</th><th>{strings.PageLists}</th><th>{strings.Actions}</th>
      </tr></thead>{design.pages.map(page => this.renderPageRow(page))}</table>}
      {this.renderReportLink('Pages')}
    </section>;
  }

  private suggestedPageFileName(): string {
    return ((this.state.pageTitle || '').replace(/[^A-Za-z0-9_-]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 100) || 'Page') + '.aspx';
  }

  private closePageEditor(): void {
    this.setState({ newPageOpen: false, pageEditId: undefined, pageTitle: '', pageFileName: '', pageDescription: '' });
  }

  private openPageEditor(page?: PageRegistration): void {
    if (!this.editable() || page && (!page.create || page.snapshot ||
      page.sourceWeb.toLowerCase().replace(/\/$/, '') !== this.props.store.webUrl.toLowerCase())) {
      console.error('[SolutionInfrastructure] ' + strings.PageEditUnavailable);
      this.setState({ error: strings.PageEditUnavailable }); return;
    }
    this.setState({ newPageOpen: !page, pageEditId: page ? page.id : undefined, pageTitle: page ? page.title : '',
      pageFileName: page ? page.serverRelativeUrl.slice(page.serverRelativeUrl.lastIndexOf('/') + 1) : '',
      pageDescription: page ? page.description || '' : '', pageCreation: undefined });
  }

  private renderPageEditor(): JSX.Element {
    const editing = !!this.state.pageEditId;
    return <div className="sim-page-new" role="region" aria-label={editing ? strings.PageEditDefinition : strings.PageNew}>
      <h3>{editing ? strings.PageEditDefinition : strings.PageNew}</h3>
      <div className="sim-grid">
        {this.text(strings.PageTitle, this.state.pageTitle || '', value => this.setState({ pageTitle: value }))}
        {this.text(strings.PageFileName, this.state.pageFileName || this.suggestedPageFileName(), value => this.setState({ pageFileName: value }))}
        {this.text(strings.Description, this.state.pageDescription || '', value => this.setState({ pageDescription: value }), true)}
      </div>
      <p>{editing ? strings.PageEditHelp : strings.PageNewHelp}</p>
      {this.button(editing ? strings.PageUpdateDefinition : strings.PageAddDefinition, editing ? 'Save' : 'Add',
        () => this.perform(async () => this.savePageDefinition()), !this.editable() || !(this.state.pageTitle || '').trim())}
      {this.button(strings.PageCancelDefinition, 'Cancel', () => this.closePageEditor(), !this.editable())}
    </div>;
  }

  private async savePageDefinition(): Promise<void> {
    if (!this.state.design || this.state.pendingPackage || this.state.resourceTransfer || this.state.stored && this.state.stored.runId) {
      throw new Error(strings.PageEditUnavailable);
    }
    const design = clone(this.state.design);
    const existing = this.state.pageEditId && design.pages.filter(page => page.id === this.state.pageEditId)[0];
    if (this.state.pageEditId && (!existing || !existing.create || existing.snapshot ||
      existing.sourceWeb.toLowerCase().replace(/\/$/, '') !== this.props.store.webUrl.toLowerCase())) {
      throw new Error(strings.PageEditUnavailable);
    }
    design.pageFolder = design.pageFolder || design.abbreviation;
    const filename = this.state.pageFileName || this.suggestedPageFileName();
    const url = new URL(this.props.store.webUrl).pathname.replace(/\/$/, '') + '/SitePages/' + design.pageFolder + '/' + filename;
    if (existing) {
      existing.title = (this.state.pageTitle || '').trim(); existing.description = this.state.pageDescription || ''; existing.serverRelativeUrl = url;
    } else {
      design.pages.push({ id: newId(), title: (this.state.pageTitle || '').trim(), description: this.state.pageDescription || '',
        serverRelativeUrl: url, sourceWeb: this.props.store.webUrl, create: true, canvas: '', componentIds: [], management: { intent: 'managed' } });
    }
    validateSolution(design);
    this.setState({ design, newPageOpen: false, pageEditId: undefined, pageTitle: '', pageFileName: '', pageDescription: '', pageCreation: undefined,
      pageReview: undefined, pageValidation: undefined, plan: undefined, acknowledged: false, exportReviewed: false, json: '', status: strings.Dirty });
  }

  private renderPageRow(page: PageRegistration): JSX.Element {
    const planned = page.create && !page.snapshot;
    let controls = 0; const lists: string[] = []; let inventoryError = '';
    try {
      const inventory = pageInventory(page, this.state.design);
      controls = inventory.length;
      inventory.forEach(control => control.references.forEach(reference => {
        const key = reference.resourceId || reference.scope + ':' + reference.configured;
        if (lists.indexOf(key) < 0) { lists.push(key); }
      }));
    } catch (error) {
      console.error('[SolutionInfrastructure] Cannot summarize page inventory.', error);
      inventoryError = strings.PageInventoryFailed + ': ' + error.message;
    }
    const local = page.sourceWeb.toLowerCase().replace(/\/$/, '') === this.props.store.webUrl.toLowerCase();
    const reviewed = this.reviewedPage(page);
    const needsSetup = !!reviewed && !!reviewed.needsModernSetup;
    const reservedRetry = !!reviewed && !!reviewed.reuseReservation;
    const recapturable = this.canRecapturePage(page);
    const description = page.description || page.snapshot && String(page.snapshot.metadata.Description || '') || '';
    return <tbody key={page.id}><tr className="sim-page-summary">
      <td data-label={strings.PageTitle}><strong>{page.title}</strong>
        {description && <span className="sim-page-description" title={description}>{description}</span>}
        <span className="sim-page-path" title={page.serverRelativeUrl}>{page.serverRelativeUrl}</span></td>
      <td data-label={strings.Status}>{planned ? needsSetup ? strings.PageSetupNeeded : recapturable ? strings.PageRecoveryNeeded : reservedRetry ? strings.PageReservedRetry : strings.PageNotCreated : inventoryError || page.snapshot && page.snapshot.issues.length ? strings.PageBlockedShort :
        page.snapshot ? strings.PageCapturedShort : strings.PageNeedsCapture}</td>
      <td data-label={strings.PageLastCaptured}>{page.capturedAt ? new Date(page.capturedAt).toLocaleString() : strings.PageNotCaptured}</td>
      <td data-label={strings.PageControls}>{inventoryError ? '?' : controls}</td><td data-label={strings.PageLists}>{inventoryError ? '?' : lists.length}</td>
      <td data-label={strings.Actions}><div className="sim-toolbar">
        {(!planned || recapturable || needsSetup) && <a href={new URL(page.serverRelativeUrl, page.sourceWeb).href} target="_blank" rel="noopener noreferrer">{strings.PageOpen}</a>}
        {planned && this.button(strings.PageEditDefinition, 'Edit', () => this.openPageEditor(page), !this.editable() || !local || recapturable || needsSetup)}
        {this.button(strings.PageRefresh, 'Refresh', () => this.perform(async () => { await this.registerPageUrls([page.serverRelativeUrl]); }), !this.editable() || !!this.state.newPageOpen || !!this.state.pageEditId || !recapturable)}
        {this.button(strings.RemovePage, 'Delete', () => {
          this.change(design => design.pages = design.pages.filter(value => value.id !== page.id));
          if (this.state.pageEditId === page.id) { this.closePageEditor(); }
        }, !this.editable())}
      </div></td>
    </tr><tr className="sim-page-detail-row"><td colSpan={6}>
      {this.state.pageEditId === page.id && this.renderPageEditor()}
      <details><summary>{strings.PageDetails}</summary>
        {description && <p>{description}</p>}<p className="sim-target">{page.serverRelativeUrl}</p>
        <p>{planned ? needsSetup ? strings.PageSetupHelp : recapturable ? strings.PageRecoveryHelp : reservedRetry ? strings.PageReservedRetryHelp : strings.PageNewHelp : !local ? strings.PageForeign : strings.PageCaptureReminder}</p>
        {inventoryError && <p className="sim-error">{inventoryError}</p>}
        {page.snapshot && <details><summary>{strings.PageMetadata}</summary>
          <pre>{JSON.stringify(page.snapshot.metadata, undefined, 2)}</pre>
          <details><summary>{strings.PageArchive}</summary><pre>{page.snapshot.archive}</pre></details>
          <p>{page.snapshot.assets.length} {strings.PageAssets}</p>
          <ul>{page.snapshot.issues.map((issue, index) => <li key={index}>{issue}</li>)}</ul>
        </details>}
        {this.renderPageInventory(page)}
      </details>
    </td></tr></tbody>;
  }

  private reviewedPage(page: PageRegistration): PageCreationPlan['pages'][0] {
    const review = this.state.pageCreation;
    if (!review || review.target !== this.props.store.webUrl || !equal(review.solution, this.state.design)) { return undefined; }
    return review.pages.filter(value => value.id === page.id && value.url.toLowerCase() === page.serverRelativeUrl.toLowerCase())[0];
  }

  private canRecapturePage(page: PageRegistration): boolean {
    if (page.sourceWeb.toLowerCase().replace(/\/$/, '') !== this.props.store.webUrl.toLowerCase()) { return false; }
    if (!page.create || page.snapshot) { return true; }
    const reviewed = this.reviewedPage(page);
    return !!reviewed && !!reviewed.recoverable;
  }

  private async recaptureAll(validate: boolean): Promise<void> {
    const design = this.state.design;
    const urls = design.pages.filter(page => this.canRecapturePage(page)).map(page => page.serverRelativeUrl);
    if (!urls.length) { throw new Error(strings.PageNoRecapture); }
    const refreshed = await this.registerPageUrls(urls);
    this.setState({ pageCaptureSummary: strings.PageCaptureSummary.replace('{0}', String(urls.length)).replace('{1}', String(design.pages.length - urls.length)) });
    if (validate) {
      await this.checkDefinition(refreshed.design, refreshed.uploads);
    }
  }

  private async checkDefinition(definition: SolutionDefinition = this.state.design, uploads: DocumentContent[] = this.state.pageUploads || []): Promise<void> {
    const request = ++this.definitionCheckRequest;
    const snapshot = clone(definition);
    const initialDesign = this.state.design;
    const initialSnapshot = clone(initialDesign);
    const current = (): boolean => request === this.definitionCheckRequest && this.mounted &&
      (equal(this.state.design, snapshot) || this.state.design === initialDesign && equal(this.state.design, initialSnapshot));
    this.utilityReturnFocus = typeof document === 'undefined' ? undefined : document.activeElement as HTMLElement;
    const check = { solutionId: snapshot.id, solutionName: snapshot.name, definition: snapshot, summary: strings.ValidationOk, error: '' };
    this.setState({ definitionCheck: undefined, pageValidation: undefined, status: '' });
    try {
      validateSolution(snapshot);
      const pageValidation = snapshot.pages.length
        ? await this.props.store.validatePages(snapshot, this.state.stored ? this.state.stored.bindings : [], uploads) : undefined;
      const assets = solutionAssets(snapshot).length ? await this.props.store.validateAssets(snapshot, uploads) : undefined;
      if (current()) {
        this.setState({ definitionCheck: { ...check, assets, summary: pageValidation && pageValidation.blockers.length ?
          strings.PageValidationBlocked : assets && assets.blockers.length ? strings.AssetValidationBlocked : strings.ValidationOk },
          pageValidation });
      }
    } catch (error) {
      console.error('[SolutionInfrastructure] Definition check failed.', error);
      if (current()) {
        this.setState({ definitionCheck: { ...check, error: error.message || String(error) }, pageValidation: undefined });
      }
    }
  }

  private renderPageValidation(plan?: PageDeploymentPlan): JSX.Element {
    if (!plan) { return undefined; }
    return <section className="sim-page-validation" aria-label={strings.PageValidation}>
      <h3>{strings.PageValidation}</h3>
      <p className={plan.blockers.length ? 'sim-warning' : 'sim-note'}>{plan.blockers.length ? strings.PageValidationBlocked : strings.PageReady}</p>
      <ul>{plan.blockers.map((issue, index) => <li key={index}>{issue}</li>)}</ul>
      <ul>{plan.warnings.map((issue, index) => <li key={index}>{issue}</li>)}</ul>
      <PageControlVersionTable findings={plan.controlVersions} target={plan.target} />
      <table><thead><tr><th>{strings.PageControl}</th><th>{strings.VersionLabel}</th><th>{strings.Pages}</th><th>{strings.Status}</th></tr></thead>
        <tbody>{plan.controls.map(control => <tr key={control.id}>
          <td>{control.title}<br /><code>{control.id}</code><br />{strings.PageDataVersion}: {control.dataVersion || '-'}</td>
          <td>{control.version || '-'}</td><td>{control.pages.join(', ')}</td>
          <td>{strings['PageControl' + control.verification]}</td>
        </tr>)}</tbody></table>
      <ul>{plan.pages.map(page => <li key={page.id}>{page.action}: {page.url}</li>)}</ul>
    </section>;
  }

  private async loadPageFolder(url: string): Promise<void> {
    const pageBrowser = await this.props.store.browsePages(url);
    this.setState({ pageBrowser, pageFilter: '', status: '' });
  }

  private async registerSelectedPages(): Promise<void> {
    if (!this.state.design || this.state.stored && this.state.stored.runId || !this.state.pageSelection.length) {
      throw new Error(strings.SelectPagesHelp);
    }
    await this.registerPageUrls(this.state.pageSelection);
    this.setState({ pageBrowser: undefined, pageFilter: '' });
  }

  private async registerPageUrls(urls: string[]): Promise<{ design: SolutionDefinition; uploads: DocumentContent[] }> {
    if (!this.state.design || this.state.stored && this.state.stored.runId || this.state.newPageOpen || this.state.pageEditId) {
      throw new Error(strings.PageCaptureUnavailable);
    }
    const design = clone(this.state.design);
    const recaptured = design.pages.filter(page => page.sourceWeb.toLowerCase().replace(/\/$/, '') === this.props.store.webUrl.toLowerCase() &&
      urls.some(url => url.toLowerCase() === page.serverRelativeUrl.toLowerCase()));
    const oldAssets = recaptured.reduce((ids, page) => ids.concat(page.snapshot ? page.snapshot.assets.map(asset => asset.documentId) : []), [] as string[]);
    const retained = design.pages.filter(page => recaptured.indexOf(page) < 0)
      .reduce((ids, page) => ids.concat(page.snapshot ? page.snapshot.assets.map(asset => asset.documentId) : []), [] as string[]);
    const removed = oldAssets.filter(id => retained.indexOf(id) < 0);
    design.documents = (design.documents || []).filter(document => removed.indexOf(document.id) < 0 || document.category !== 'Page Asset');
    const pageUploads = (this.state.pageUploads || []).filter(upload => design.documents.some(document => document.id === upload.document.id));
    for (const url of urls) {
      this.setState({ status: strings.PageCaptureProgress.replace('{0}', String(urls.indexOf(url) + 1)).replace('{1}', String(urls.length)) + ': ' + url });
      let page: PageRegistration;
      try { page = await this.props.store.capturePage(url, design, pageUploads, this.state.stored ? this.state.stored.bindings : []); } catch (error) {
        throw new Error(strings.PageCaptureBatchFailed + ' ' + url + ': ' + error.message);
      }
      const existing = design.pages.filter(value => value.serverRelativeUrl.toLowerCase() === page.serverRelativeUrl.toLowerCase() &&
        value.sourceWeb.toLowerCase().replace(/\/$/, '') === page.sourceWeb.toLowerCase().replace(/\/$/, ''))[0];
      if (existing) {
        page.id = existing.id;
        if (existing.management) { page.management = clone(existing.management); } else { delete page.management; }
        if (existing.create) { page.create = true; }
        design.pages[design.pages.indexOf(existing)] = page;
      } else { page.management = { intent: 'unmanaged' }; design.pages.push(page); }
    }
    validateSolution(design);
    this.setState({ design, pageUploads, pageValidation: undefined, pageReview: undefined, pageCreation: undefined, pageCaptureSummary: '',
      status: strings.PageRegistered, plan: undefined, acknowledged: false, exportReviewed: false, pageSelection: [], json: '' });
    return { design, uploads: pageUploads };
  }

  private renderPageBrowser(): JSX.Element {
    const browser = this.state.pageBrowser;
    const filter = this.state.pageFilter.toLowerCase();
    const entries = browser.entries.filter(entry => entry.title.toLowerCase().indexOf(filter) >= 0 || entry.name.toLowerCase().indexOf(filter) >= 0);
    return <div className="sim-page-browser">
      <h3>{strings.BrowsePages}</h3>
      <p className="sim-target">{browser.folderUrl}</p>
      <div className="sim-toolbar">
        {this.button(strings.PagesRoot, 'Home', () => this.perform(async () => this.loadPageFolder(browser.rootUrl)), !this.editable() || !browser.parentUrl)}
        {this.button(strings.ParentFolder, 'Up', () => this.perform(async () => this.loadPageFolder(browser.parentUrl)), !this.editable() || !browser.parentUrl)}
        {this.button(strings.RefreshPages, 'Refresh', () => this.perform(async () => this.loadPageFolder(browser.folderUrl)), !this.editable())}
        {this.button(strings.CloseBrowser, 'Cancel', () => this.setState({ pageBrowser: undefined, pageSelection: [], pageFilter: '' }))}
      </div>
      {this.text(strings.PageFilter, this.state.pageFilter, value => this.setState({ pageFilter: value }))}
      <p>{strings.SelectPagesHelp}</p>
      {!entries.length && <p>{strings.NoPages}</p>}
      <ul className="sim-page-list">{entries.map(entry => <li key={entry.serverRelativeUrl}>
        {entry.isFolder
          ? this.button(strings.OpenFolder + ' ' + entry.name, 'FabricFolder', () => this.perform(async () => this.loadPageFolder(entry.serverRelativeUrl)), !this.editable())
          : <div>
            {this.check(strings.SelectPage + ' ' + entry.title, this.state.pageSelection.indexOf(entry.serverRelativeUrl) >= 0, checked => {
              const selected = this.state.pageSelection.filter(value => value !== entry.serverRelativeUrl);
              if (checked) { selected.push(entry.serverRelativeUrl); }
              this.setState({ pageSelection: selected });
            }, !this.editable())}
            <a href={entry.serverRelativeUrl} target="_blank" rel="noopener noreferrer">{entry.title}</a>
            <span className="sim-page-filename">{entry.name}</span>
          </div>}
      </li>)}</ul>
      <p>{strings.SelectedPages}: {this.state.pageSelection.length}</p>
      <div className="sim-toolbar">
        {this.button(strings.CapturePages, 'Add', () => this.perform(async () => this.registerSelectedPages()), !this.editable() || !this.state.pageSelection.length)}
        {this.button(strings.ClearPageSelection, 'Clear', () => this.setState({ pageSelection: [] }), !this.state.pageSelection.length)}
      </div>
    </div>;
  }

  private requiredSolutionName(name: string): JSX.Element {
    return <span className="sim-required-name">{strings.RequiredSolutionName}: <strong>{name.trim()}</strong>
      <span className="sim-confirmation-help">{strings.SolutionNameMatchingHelp}</span></span>;
  }

  private confirmation(label: string = strings.Confirm, name: string = this.state.stored ? this.state.stored.definition.name : this.state.design.name): JSX.Element {
    return <label className="sim-input">{label}{this.requiredSolutionName(name)}<input value={this.state.confirmation} disabled={this.state.busy}
      onChange={event => this.setState({ confirmation: event.currentTarget.value })} /></label>;
  }

  private renderBlockers(blockers: string[]): JSX.Element {
    return blockers.length ? <ul className="sim-error">{blockers.map((value, index) => <li key={index}>{value}</li>)}</ul> :
      <p className="sim-note">{strings.NoBlockers}</p>;
  }

  private renderPlan(): JSX.Element {
    const plan = this.state.plan;
    if (!plan) { return <p>{strings.NoPlan}</p>; }
    const noInfrastructureWork = !plan.operations.length && !plan.blockers.length && !(this.state.queuedResolutions || []).length &&
      !pendingColumnResolution(plan.solution);
    const securityPending = requiresSolutionSecurity(plan.solution) || !!this.state.securityReview;
    const syncStatus = noInfrastructureWork ? <div className="sim-sync-status" role="status" aria-live="polite">
      <h3>{securityPending ? strings.InfrastructureSynced : strings.InfrastructureSyncedNoWork}</h3>
      <p>{strings.InfrastructureSyncScope}</p>
      {securityPending && <p>{strings.InfrastructureSecuritySeparate}</p>}
    </div> : undefined;
    if (noInfrastructureWork && !requiresSolutionSecurity(plan.solution) && !this.state.securityReview) {
      return <section><h2>{strings.Plan}</h2>{syncStatus}
        <p>{plan.target} - {plan.solution.releaseId}</p>
        {!!plan.warnings.length && <details><summary>{strings.InfrastructureSyncDetails}</summary>
          <ul>{plan.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>
        </details>}
      </section>;
    }
    const requirements = this.applyRequirements();
    return <section><h2>{strings.Plan}</h2>
      {syncStatus}
      <p>{plan.target} - {plan.solution.releaseId}</p>
      <p className="sim-note">{plan.blockers.length ? strings.ResolutionRowsHelp : strings.NoBlockers}</p>
      {pendingColumnResolution(plan.solution) && <p className="sim-warning">{strings.ResolutionPendingDraft}</p>}
      <h3>{strings.Warnings}</h3><ul>{plan.warnings.map((value, index) => <li key={index}>{value}</li>)}</ul>
      {(plan.operations.some(operation => operation.destructive) || (this.state.queuedResolutions || []).some(value => value.action === 'recreate')) &&
        <p className="sim-warning">{strings.CleanupWarning}</p>}
      {(plan.operations.length > 0 || (this.state.queuedResolutions || []).length > 0) && <p className="sim-note">{strings.ApplyContinuationHelp}</p>}
      {!!compareRows(plan).length && <table className="sim-compare-table"><thead><tr><th>{strings.Operation}</th><th>{strings.Status}</th><th>{strings.Resolution}</th></tr></thead><tbody>
        {compareRows(plan).map(row => <tr key={row.key}>
          <td data-label={strings.Operation}>{row.label}{row.operations.length > 1 && <ul>{row.operations.map(op => <li key={op.key}>{op.label}</li>)}</ul>}</td>
          <td data-label={strings.Status}><strong>{row.issues.length && !unresolvedPlanBlockers(
            { ...plan, issues: row.issues, blockers: row.issues.map(issue => issue.message) }, this.state.queuedResolutions || []).length ?
            strings.ResolutionQueued : row.issues.length ? strings.ResolutionBlocked : row.operations.some(op => /^create/.test(op.action)) ? strings.ResolutionCreate :
            row.operations.some(op => /^delete/.test(op.action)) ? strings.ResolutionDelete : strings.ResolutionUpdate}</strong>
            {row.operations.some(op => op.destructive) && <p className="sim-warning">{strings.Destructive}</p>}
            {!!row.issues.length && <ul className="sim-row-issues">{row.issues.map(issue => <li key={issue.key}>{issue.message}</li>)}</ul>}</td>
          <td data-label={strings.Resolution}>{this.renderResolutionPicker(row)}</td>
        </tr>)}
      </tbody></table>}
      {requiresSolutionSecurity(plan.solution) && <section>
        <h3>{strings.SecurityDestinationReview}</h3>
        {!this.state.securityReview ? <p className="sim-warning">{strings.SecurityReviewRequired}</p> : <div>
          {this.renderBlockers(this.state.securityReview.blockers)}
          <ul>{this.state.securityReview.warnings.map((warning, index) => <li key={String(index)}>{warning}</li>)}</ul>
          <SecurityPrivacyReview review={this.state.securityReview} />
          <table className="sim-responsive-table"><thead><tr><th>{strings.SecurityScope}</th><th>{strings.SecurityMode}</th><th>{strings.SecurityDesired}</th></tr></thead><tbody>
            {this.state.securityReview.scopes.map(scope => <tr key={scope.target.kind + ':' + scope.target.objectId}>
              <td data-label={strings.SecurityScope}>{scope.target.title}</td>
              <td data-label={strings.SecurityMode}>{scope.profile.mode === 'lockdown' ? strings.SecurityLockdown :
                scope.profile.mode === 'managed' ? strings.SecurityManaged : strings.SecurityAdditive}</td>
              <td data-label={strings.SecurityDesired}><ul>{scope.desired.map(grant => <li key={grant.groupId}>
                {this.state.securityReview.groups.filter(group => group.logicalId === grant.groupId)[0].name}: {strings['Security' + grant.permission]}
              </li>)}</ul></td>
            </tr>)}
          </tbody></table>
          {this.check(strings.SecurityAcknowledge, this.state.securityAcknowledged === true, value =>
            this.setState({ securityAcknowledged: value, acknowledged: false }))}
        </div>}
      </section>}
      {this.confirmation(strings.Confirm, plan.solution.name)}
      {this.check(strings.Acknowledge, this.state.acknowledged, value => this.setState({ acknowledged: value }))}
      <div role="status" aria-live="polite">
        <p>{requirements.length ? strings.ApplyRequirements : strings.ApplyReady}</p>
        {!!requirements.length && <ul>{requirements.map((requirement, index) => <li key={index}>{requirement}</li>)}</ul>}
      </div>
      <div className="sim-toolbar">{this.button(strings.Apply, 'Play', () => this.applyPlan(), !!requirements.length)}</div>
    </section>;
  }

  private renderResolutionPicker(row: CompareRow): JSX.Element {
    const options: { key: string; label: string; issue?: PlanIssue; action?: ResolutionAction }[] = [];
    row.issues.forEach(issue => {
      const add = (action: ResolutionAction): void => {
        if (!options.some(option => option.action === action)) { options.push({ key: action, label: strings['ResolutionAction' + action], issue, action }); }
      };
      add('review');
      if (issue.code === 'capture') { options.push({ key: 'stageCapture', label: strings.ResolutionActioncapture, issue }); }
      if (pendingColumnResolution(this.state.stored.definition) && ['replacement', 'recreation'].indexOf(issue.code) < 0) { return; }
      if (issue.code === 'registration' && (issue.kind === 'view' || issue.actualField && !issue.actualField.protected &&
          this.state.plan.solution.resources.some(candidate => candidate.id === issue.resourceId && candidate.fields.some(field =>
            field.id === issue.objectId && field.internalName === issue.actualField.internalName && field.type === issue.actualField.type)))) { add('registration'); }
      if (issue.code === 'missing') { add('missing'); }
      if (issue.kind === 'resource' && issue.code === 'unowned') { add('adopt'); }
      const resource = this.state.plan.solution.resources.filter(value => value.id === issue.resourceId)[0];
      if (issue.kind === 'field' && issue.actualField && !issue.actualField.protected && resource &&
          resource.fields.some(field => field.id === issue.objectId) && issue.code !== 'replacement' && issue.code !== 'recreation') { add('keep'); }
      const binding = this.state.stored.bindings.filter(value => value.resourceId === issue.resourceId)[0];
      if (issue.kind === 'field' && ['shape', 'constraints', 'lookup', 'selection', 'formatting', 'replacement', 'registration'].indexOf(issue.code) >= 0 &&
          (issue.code === 'replacement' || binding && (binding.fields[issue.objectId] ||
            issue.code === 'registration' && issue.actualField && !issue.actualField.protected))) { add('replace'); }
      if (issue.kind === 'field' && (issue.code === 'recreation' ||
          ['shape', 'constraints', 'lookup', 'selection', 'formatting', 'registration'].indexOf(issue.code) >= 0 &&
          issue.actualField && !issue.actualField.protected && binding && (binding.fields[issue.objectId] || issue.code === 'registration') &&
          resource && resource.fields.some(field => field.id === issue.objectId && field.internalName === issue.actualField.internalName))) {
        add('recreate');
      }
    });
    if (row.issues.some(issue => issue.code === 'dependency')) { options.push({ key: 'retain', label: strings.ResolutionRetain }); }
    const editableIssue = row.issues.filter(issue => this.state.design.resources.some(resource => resource.id === issue.resourceId))[0];
    if (editableIssue) { options.push({ key: 'designer', label: strings.ResolutionEditDefinition, issue: editableIssue }); }
    const queued = (this.state.queuedResolutions || []).filter(value => value.baseFingerprint === this.state.plan.fingerprint &&
      row.issues.some(issue => issue.key === value.issue.key))[0];
    return <div><label className="sim-input"><span className="gc-visually-hidden">{strings.Resolution + ': ' + row.label}</span>
      <select value={queued ? 'queued' : ''} disabled={!options.length || !this.editable() || this.dirty()} onChange={event => {
        const option = options.filter(value => value.key === event.currentTarget.value)[0];
        if (!option) { return; }
        if (option.key === 'stageCapture') {
          this.perform(async () => this.queueResolution(option.issue, 'capture'));
        } else if (option.key === 'retain') { this.setState({ cleanup: false, plan: undefined, acknowledged: false, status: strings.ResolutionRecompare }); } else if (option.key === 'designer') {
          this.setState({ tab: 'resources', focusedTab: 'resources', resourceId: option.issue.resourceId,
            fieldId: option.issue.kind === 'field' ? option.issue.objectId : '', viewId: option.issue.kind === 'view' ? option.issue.objectId : '',
            columnsCollapsed: false, viewsCollapsed: false });
        } else { this.openResolution(option.issue, option.action); }
      }}>
        <option value="" aria-selected={!queued}>{options.length ? strings.ResolutionSelect : strings.ResolutionNotNeeded}</option>
        {queued && <option value="queued" aria-selected={true}>{strings.ResolutionQueued + ': ' + strings['ResolutionAction' + queued.action]}</option>}
        {options.map(option => <option key={option.key} value={option.key} aria-selected={false}>{option.label}</option>)}
      </select>
    </label>{queued && <div className="sim-toolbar">
      {this.button(strings.ResolutionChange, 'Edit', () => queued.action === 'capture' ?
        this.setState({ tab: 'resources', focusedTab: 'resources', resourceId: queued.issue.resourceId }) :
        this.openResolution(queued.issue, queued.action))}
      {this.button(strings.ResolutionClear, 'Cancel', () => this.setState({
        queuedResolutions: (this.state.queuedResolutions || []).filter(value => value.issue.key !== queued.issue.key),
        acknowledged: false, confirmation: '', securityReview: undefined, securityAcknowledged: false
      }))}
    </div>}</div>;
  }

  private downloadRunReport(report: RunReport, reviewed: boolean): void {
    if (!reviewed) { throw new Error(strings.RunReportExportReview); }
    const file = exportRunReport(report, this.state.reportExportFormat || 'html', {
      title: strings.DownloadReport, metadata: strings.RunReportMetadata, operations: strings.RunReportOperations,
      fullReport: strings.RunReportFull, recordType: strings.RunReportRecordType, key: strings.RunReportKey,
      operation: strings.Operation, status: strings.Status, error: strings.RunReportError,
      id: strings.RunIdentifier, solutionId: strings.RunReportSolutionId, releaseId: strings.RunReportReleaseId,
      target: strings.RunReportTarget, source: strings.RunReportSource, sourceVersion: strings.RunReportSourceVersion,
      componentVersion: strings.RunComponentVersion, operationKind: strings.Operation, environment: strings.EnvironmentType,
      started: strings.RunStarted, finished: strings.RunFinished, parentRunId: strings.ResolutionParentRun
    });
    const url = URL.createObjectURL(new Blob([file.content], { type: file.type }));
    const anchor = document.createElement('a');
    anchor.href = url; anchor.download = file.name;
    document.body.appendChild(anchor); anchor.click(); document.body.removeChild(anchor);
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  private showRunReport(report: RunReport): void {
    this.reportReturnFocus = typeof document === 'undefined' ? undefined : document.activeElement as HTMLElement;
    this.setState({ historyReport: clone(report), historyReportExportReviewed: false, reportExportFormat: 'html', applyChildReport: undefined });
  }
  private renderReportLink(kind: string): JSX.Element {
    const report = this.state.report;
    if (!report || !this.state.design || report.solutionId !== this.state.design.id || report.target !== this.props.store.webUrl ||
        (kind === 'Infrastructure' ? (report.operationKind || '').indexOf(kind) !== 0 : report.operationKind !== kind)) { return undefined; }
    return <div className="sim-toolbar"><p role="status">{strings['RunKind' + report.operationKind] || report.operationKind}: {this.runStatus(report.status)}</p>
      {this.button(strings.RunViewReport, 'History', () => this.showRunReport(report))}</div>;
  }
  private renderRunReportDialog(): JSX.Element {
    if (!this.state.historyReport) { return undefined; }
    return <ManagerModal title={strings.RunViewReport} help={strings.RunReportDialogHelp}
      className="sim-run-report" useSiteTheme={this.props.useSiteTheme} returnFocus={this.reportReturnFocus}
      onClose={() => this.closeRunReport()}>
      <div className="sim-dialog-body">{this.renderReport(this.state.historyReport, true, true)}</div>
    </ManagerModal>;
  }
  private visibleError(): string {
    const context = this.state.errorContext;
    return !context || context.tab === this.state.tab && context.target === this.props.store.webUrl &&
      context.solutionId === (this.state.design && this.state.design.id || '') ? this.state.error : '';
  }

  private renderReport(report: RunReport, showExportReview: boolean = true, historyDialog: boolean = false): JSX.Element {
    if (!report) { return undefined; }
    const reviewed = historyDialog ? !!this.state.historyReportExportReviewed : this.state.exportReviewed;
    return <section aria-live="polite"><h3>{report.id}: {this.runStatus(report.status)}</h3>
      <p>{this.runSource(report, report.releaseId)}{report.releaseId && report.source !== 'draft' && <span> - <code>{report.releaseId}</code></span>}</p>
      <p>{strings.RunStarted}: <time title={report.started}>{this.timestamp(report.started)}</time><br />
        {strings.RunFinished}: <time title={report.finished}>{this.timestamp(report.finished)}</time><br />
        {strings.RunComponentVersion}: {report.componentVersion || strings.RunMetadataUnavailable}<br />
        {strings.Operation}: {report.operationKind ? strings['RunKind' + report.operationKind] || report.operationKind : strings.RunMetadataUnavailable}</p>
      {report.environment && <p>{strings.EnvironmentType}: {strings['Environment' + report.environment]}</p>}
      {report.error && <p className="sim-error">{report.error}</p>}
      {report.parentRunId && <p>{strings.ResolutionParentRun}: <code>{report.parentRunId}</code></p>}
      {report.deferredApply && <div>
        {report.deferredApply.baseReleaseId && <p>{strings.ResolutionComparedRelease}: <code>{report.deferredApply.baseReleaseId}</code></p>}
        <p className="sim-note">{strings.ResolutionRecoveryHelp}</p>
        {report.deferredApply.needsPublish && <p className="sim-warning">{strings.ResolutionPublishNeeded}</p>}
        <details><summary>{strings.ResolutionChildRuns}</summary>
          <ul>{report.deferredApply.childRuns.map(id => <li key={id}>{this.button(id, 'History', () => this.perform(async () => {
            const child = await this.props.store.readRun(id);
            if (child.parentRunId !== report.id || child.solutionId !== report.solutionId || child.target !== report.target) {
              throw new Error(strings.ResolutionChildMismatch);
            }
            this.setState({ applyChildReport: child });
          }))}</li>)}</ul>
        </details>
        {this.state.applyChildReport && <div>{this.renderReport(this.state.applyChildReport, false, historyDialog)}
          {this.button(strings.ViewCancel, 'Cancel', () => this.setState({ applyChildReport: undefined }))}</div>}
      </div>}
      {report.solutionSecurity && report.solutionSecurity.result && <details>
        <summary>{strings.SecurityAppliedDetails}</summary>
        <ul>{report.solutionSecurity.result.operations.map((operation, index) => <li key={String(index)}>
          {operation.action}: {operation.path} - {operation.status}{operation.error ? ': ' + operation.error : ''}
        </li>)}</ul>
      </details>}
      {!!(report.warnings || []).length && <ul role="status">
        {report.warnings.map((warning, index) => <li key={String(index)}>{warning}</li>)}
      </ul>}
      <table><thead><tr><th>{strings.Operation}</th><th>{strings.Status}</th></tr></thead><tbody>
        {report.operations.map(op => <tr key={op.key}><td>{op.label}</td><td>{op.status}{op.error ? ': ' + op.error : ''}</td></tr>)}
      </tbody></table>
      {showExportReview && this.check(strings.RunReportExportReview, reviewed, value => {
        if (historyDialog) { this.setState({ historyReportExportReviewed: value }); } else { this.setState({ exportReviewed: value }); }
      })}
      <div className="sim-toolbar"><label>{strings.RunReportFormat} <select aria-label={strings.RunReportFormat}
        style={{ width: 'auto', minWidth: '80px' }} value={this.state.reportExportFormat || 'html'}
        onChange={event => this.setState({ reportExportFormat: event.currentTarget.value as RunReportFormat })}>
        <option value="csv" aria-selected={this.state.reportExportFormat === 'csv'}>CSV</option>
        <option value="json" aria-selected={this.state.reportExportFormat === 'json'}>JSON</option>
        <option value="html" aria-selected={(this.state.reportExportFormat || 'html') === 'html'}>HTML</option>
      </select></label>
        {this.button(strings.DownloadReport, 'Download', () => this.perform(async () => {
          this.downloadRunReport(report, historyDialog ? !!this.state.historyReportExportReviewed : this.state.exportReviewed);
          this.setState({ status: '' });
        }), !reviewed)}
      </div>
    </section>;
  }

  private async previewHistory(entry: HistoryEntry): Promise<void> {
    this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    await this.perform(async () => {
      if (!this.state.stored) { throw new Error(strings.SaveBeforeHistory); }
      if (this.state.historyResourceId) {
        const historicalResource = await this.props.store.historicalResource(this.state.stored, this.state.historyResourceId, entry.id);
        const current = this.state.design.resources.filter(resource => resource.id === this.state.historyResourceId)[0];
        this.setState({ historicalResource, historical: undefined, selectedHistory: entry, diff: differences(current, historicalResource),
          historyPreviewOpen: true, status: strings.HistoryPreviewLoaded });
      } else {
        const historical = await this.props.store.historical(this.state.stored, entry.id);
        this.setState({ historical, historicalResource: undefined, selectedHistory: entry, diff: differences(this.state.design, historical),
          historyPreviewOpen: true, status: strings.HistoryPreviewLoaded });
      }
    });
  }

  private reviewHistoryRestore(): void {
    if (!this.editable() || this.dirty() || !this.state.stored || !this.state.selectedHistory ||
        !this.state.historical && !this.state.historicalResource || pendingColumnResolution(this.state.stored.definition)) { return; }
    if (!this.state.historyPreviewOpen) {
      this.utilityReturnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    }
    this.setState({ error: '', historyPreviewOpen: false, historyRestore: {
      rowId: this.state.stored.rowId, draftEtag: this.state.stored.draftEtag, resourceId: this.state.historyResourceId,
      entry: clone(this.state.selectedHistory), definition: this.state.historical && clone(this.state.historical),
      resource: this.state.historicalResource && clone(this.state.historicalResource)
    } });
  }

  private async confirmHistoryRestore(): Promise<void> {
    let completed = false;
    await this.perform(async () => {
      const review = this.state.historyRestore;
      const stored = this.state.stored;
      if (!review || !stored || stored.rowId !== review.rowId || stored.draftEtag !== review.draftEtag ||
          stored.runId || this.dirty() || pendingColumnResolution(stored.definition)) { throw new Error(strings.HistoryRestoreStale); }
      const fresh = review.resourceId
        ? await this.props.store.historicalResource(stored, review.resourceId, review.entry.id)
        : await this.props.store.historical(stored, review.entry.id);
      if (!equal(fresh, review.resource || review.definition)) { throw new Error(strings.HistoryRestoreStale); }
      const restored = review.resource
        ? await this.props.store.restoreResource(stored, review.resource)
        : await this.props.store.restore(stored, review.definition);
      await this.setStored(restored, strings.Restored);
      completed = true;
    });
    if (completed) { this.closeUtilityDialog(); }
  }

  private renderHistoryInventory(): JSX.Element {
    const definition = this.state.historical;
    const resources = this.state.historicalResource ? [this.state.historicalResource] : definition ? definition.resources : [];
    return <div>
      <h3>{strings.HistoryInventory}</h3>
      <ul>{resources.map(resource => <li key={resource.id}>
        <strong>{resource.titleOverride || resource.name}</strong> | <code>{resource.url}</code>
        <p>{strings.Columns}: {resource.fields.length} | {strings.Views}: {resource.views.length}</p>
      </li>)}</ul>
      {definition && <div>
        <h4>{strings.Pages} ({definition.pages.length})</h4>
        <ul>{definition.pages.map(page => <li key={page.id}>{page.title} | <code>{page.serverRelativeUrl}</code></li>)}</ul>
        <h4>{strings.Documents} ({(definition.documents || []).length})</h4>
        <ul>{(definition.documents || []).map(document => <li key={document.id}>{document.name}</li>)}</ul>
        <p>{strings.Data}: {(definition.dataSets || []).length}</p>
      </div>}
    </div>;
  }

  private renderHistory(): JSX.Element {
    return <section><h2>{strings.History}</h2>
      {this.button(strings.RefreshHistory, 'Refresh', () => this.selectTab('history', this.state.historyResourceId))}
      <p>{strings.DraftWarning} {strings.CleanupWarning}</p>
      {!this.state.history.length && <p>{strings.NoHistory}</p>}
      <p className="sim-note">{strings.HistoryTimeHelp}</p>
      <table className="sim-history-table sim-responsive-table"><thead><tr><th>{strings.VersionLabel}</th><th>{strings.Author}</th><th>{strings.Created}</th><th>{strings.Operation}</th></tr></thead><tbody>
        {this.state.history.slice(this.state.historyPage * historyPageSize, (this.state.historyPage + 1) * historyPageSize).map(entry => <tr key={entry.id}
          aria-current={this.state.selectedHistory && this.state.selectedHistory.id === entry.id ? 'true' : undefined}>
          <td data-label={strings.VersionLabel}>{entry.label}</td><td data-label={strings.Author}>{entry.author}</td>
          <td data-label={strings.Created}><time title={entry.created}>{this.timestamp(entry.created)}</time></td><td data-label={strings.Operation}>
          {this.button(strings.PreviewVersion, 'CheckMark', () => this.previewHistory(entry))}
        </td></tr>)}</tbody></table>
      <Pager page={this.state.historyPage} count={this.state.history.length} onChange={page => this.setState({ historyPage: page })}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
    </section>;
  }

  private renderHistoryPreview(): JSX.Element {
    return <ManagerDialog key="history-preview" title={strings.HistorySelectedVersion + ': ' + this.state.selectedHistory.label}
      help={strings.HistoryCompareHelp} className="sim-history-preview" onClose={() => this.closeUtilityDialog()}>
      <div className="sim-dialog-body">
        {this.renderHistoryInventory()}
        {!this.state.diff.length && <p className="sim-sync-status" role="status">{strings.HistoryNoDifferences}</p>}
        {!!this.state.diff.length && <table><thead><tr><th>{strings.Path}</th><th>{strings.Before}</th><th>{strings.After}</th></tr></thead><tbody>
          {this.state.diff.map((difference, index) => <tr key={index}><td>{difference.path}</td><td><pre>{difference.before}</pre></td><td><pre>{difference.after}</pre></td></tr>)}
        </tbody></table>}
      </div>
      <footer className="sim-toolbar">
        {this.button(strings.HistoryRestoreTitle, 'Undo', () => this.reviewHistoryRestore(),
          !this.editable() || this.dirty() || !this.state.selectedHistory || pendingColumnResolution(this.state.stored.definition))}
        {this.button(strings.HistoryClosePreview, 'Cancel', () => this.closeUtilityDialog())}
      </footer>
    </ManagerDialog>;
  }

  private timestamp(value: string): string {
    if (!value) { return strings.RunMetadataUnavailable; }
    const time = new Date(value);
    if (!isFinite(time.getTime())) {
      console.error('[SolutionManager] Invalid history timestamp: ' + value); return strings.HistoryInvalidTime + ': ' + value;
    }
    return time.toLocaleString();
  }
  private runSource(report: Pick<RunReport, 'source' | 'sourceVersion'>, releaseId: string): string {
    const source = report && report.source || (releaseId ? 'snapshot' : 'draft');
    return (source === 'draft' ? strings.RunDraft : strings.RunSnapshot) + ' - ' +
      (report && report.sourceVersion ? strings.VersionLabel + ' ' + report.sourceVersion : strings.RunLegacyVersion);
  }
  private async loadRunDetails(runs: RunSummary[]): Promise<IManagerState['runDetails']> {
    const details: IManagerState['runDetails'] = {};
    await Promise.all(runs.map(async run => {
      try {
        const report = await this.props.store.readRun(run.Title);
        if (!report || report.id !== run.Title || report.solutionId !== this.state.design.id) { throw new Error(strings.RunReportIdentity); }
        details[run.Title] = { metadata: { id: report.id, releaseId: report.releaseId, started: report.started, finished: report.finished,
          status: report.status, source: report.source, sourceVersion: report.sourceVersion, operationKind: report.operationKind } };
      } catch (error) {
        console.error('[SolutionManager] Run ' + run.Title + ': ' + error.message);
        details[run.Title] = { error: strings.RunReportUnavailable + ': ' + error.message };
      }
    }));
    return details;
  }
  private async changeRunPage(page: number): Promise<void> {
    await this.perform(async () => {
      const selected = this.state.runs.slice(page * historyPageSize, (page + 1) * historyPageSize);
      const missing = selected.filter(run => !this.state.runDetails[run.Title] || !!this.state.runDetails[run.Title].error);
      const details = await this.loadRunDetails(missing);
      this.setState({ runPage: page, runDetails: { ...this.state.runDetails, ...details }, status: '' });
    });
  }
  private closeRunReport(): void {
    this.reportRequest++;
    this.setState({ historyReport: undefined, historyReportExportReviewed: false, applyChildReport: undefined });
  }

  private async openRunReport(id: string): Promise<void> {
    if (this.working) { return; }
    const request = ++this.reportRequest;
    const returnFocus = typeof document !== 'undefined' ? document.activeElement as HTMLElement : undefined;
    const solutionId = this.state.design && this.state.design.id;
    const store = this.props.store; const tab = this.state.tab; const rowId = this.state.selectedRowId;
    let selected: RunReport;
    await this.perform(async () => {
      const report = await store.readRun(id);
      if (!report || report.id !== id || report.solutionId !== solutionId ||
          !this.state.design || this.state.design.id !== solutionId) { throw new Error(strings.RunReportIdentity); }
      selected = report;
    });
    if (!selected || !this.mounted || request !== this.reportRequest || this.working || this.props.store !== store ||
        this.state.targetStore || !this.state.design || this.state.design.id !== solutionId ||
        this.state.tab !== tab || this.state.selectedRowId !== rowId) { return; }
    this.removeBusyOverlay(true);
    this.reportReturnFocus = returnFocus;
    this.setState({ historyReport: selected, historyReportExportReviewed: false, reportExportFormat: 'html',
      applyChildReport: undefined, status: '' });
  }

  private renderRuns(): JSX.Element {
    return <section><h2>{strings.Runs}</h2>
      {this.button(strings.RefreshRuns, 'Refresh', () => this.selectTab('runs'))}
      <p className="sim-note">{strings.HistoryTimeHelp} {strings.RunHistoryHelp}</p>
      {!this.state.runs.length && <p>{strings.NoRuns}</p>}
      <table className="sim-history-table sim-responsive-table"><thead><tr>
        <th>{strings.RunSnapshotVersion}</th><th>{strings.RunTime}</th><th>{strings.Status}</th><th>{strings.Operation}</th>
      </tr></thead><tbody>{this.state.runs.slice(this.state.runPage * historyPageSize, (this.state.runPage + 1) * historyPageSize).map(run => {
        const detail = this.state.runDetails[run.Title]; const report = detail && detail.metadata;
        return <tr key={run.Id}>
          <td data-label={strings.RunSnapshotVersion}>{this.runSource(report, run.ReleaseId)}
            {(report ? report.source !== 'draft' && report.releaseId : run.ReleaseId) && <p><code>{report ? report.releaseId : run.ReleaseId}</code></p>}
            {report && <p>{strings.Operation}: {report.operationKind ? strings['RunKind' + report.operationKind] || report.operationKind : strings.RunMetadataUnavailable}</p>}
          </td>
          <td data-label={strings.RunTime}>{report && report.started ? strings.RunStarted : strings.RunRecorded}: <time title={report && report.started || run.Created}>
            {this.timestamp(report && report.started || run.Created)}</time><br />
            {strings.RunFinished}: <time title={report && report.finished}>{this.timestamp(report && report.finished)}</time></td>
          <td data-label={strings.Status}>{this.runStatus(run.Status)}
            {report && report.status !== run.Status && <p className="sim-warning">{strings.RunJournalStatus}: {this.runStatus(report.status)}</p>}
            {detail && detail.error && <p className="sim-error" role="alert">{detail.error}</p>}</td>
          <td data-label={strings.Operation}>{this.button(strings.RunViewReport, 'History', () => this.openRunReport(run.Title))}
            <p><small>{strings.RunIdentifier}: <code>{run.Title}</code></small></p></td>
        </tr>;
      })}</tbody></table>
      <Pager page={this.state.runPage} count={this.state.runs.length} onChange={page => this.changeRunPage(page)}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />
      </section>;
  }

  private runStatus(status: string): string {
    return status === 'CompletedWithErrors' ? strings.ApplyCompletedWithErrors : status;
  }

  private renderRecovery(): JSX.Element {
    const stored = this.state.stored;
    if (!stored || !stored.runId) { return undefined; }
    const token = this.state.lockToken.trim();
    const nameMatches = solutionNameMatches(this.state.confirmation, stored.definition.name);
    const tokenMatches = token === stored.runId;
    const requirements: string[] = [];
    if (!nameMatches) { requirements.push(strings.RecoveryNameRequired); }
    if (!tokenMatches) { requirements.push(strings.RecoveryTokenRequired); }
    if (!this.state.stopped) { requirements.push(strings.RecoveryStoppedRequired); }
    return <section className="sim-warning"><h2>{strings.Recover}</h2>
      <p>{strings.RecoveryWarning}</p><p>{strings.LockToken}: <code>{stored.runId}</code></p>
      <label className="sim-input">{strings.LockToken}<input value={this.state.lockToken} disabled={this.state.busy}
        onChange={event => this.setState({ lockToken: event.currentTarget.value })} /></label>
      {this.confirmation(strings.RecoveryConfirm)}
      <p>{strings.RecoveryMatchingHelp}</p>
      {this.check(strings.StoppedSessions, this.state.stopped, value => this.setState({ stopped: value }))}
      {!!requirements.length && <ul role="status" aria-label={strings.RecoveryRequirements}>{requirements.map((requirement, index) => <li key={index}>{requirement}</li>)}</ul>}
      {this.button(strings.Recover, 'Unlock', () => this.perform(async () => {
        await this.setStored(await this.props.store.recoverLock(stored, token, this.state.confirmation.trim()), strings.LockRecovered);
      }), !!requirements.length)}
    </section>;
  }

  public render(): JSX.Element {
    if (this.state.targetStore) {
      return <Manager key={this.state.targetStore.targetContext.id} store={this.state.targetStore}
        useSiteTheme={this.props.useSiteTheme}
        minimumHeight={this.props.minimumHeight}
        enableDiagnostics={this.props.enableDiagnostics} buttonDisplayMode={this.props.buttonDisplayMode}
        initialSolutionRowId={this.state.selectedRowId} onSetupStateChanged={this.props.onSetupStateChanged}
        initialTab={this.state.targetInitialTab}
        onOpenSettings={this.props.onOpenSettings}
        onTargetSelection={(context, rowId, tab) => this.activateTarget(context, rowId, tab)}
        onSolutionSelection={rowId => this.selectSolution(rowId)} />;
    }
    const design = this.state.design;
    const suspended = this.state.busy || !!this.state.dataExport || !!this.state.dataReviewOpen || !!this.state.dataCaptureOpen || !!this.state.existingListImport || !!this.state.portableSettingsOpen || !!this.state.historyReport || !!this.state.resourceTransfer || !!this.state.snapshotPublished || !!this.state.dataImport ||
      !!this.state.resolution || !!this.state.resourcePicker || !!this.state.solutionExport || !!this.state.historyRestore || !!this.state.historyPreviewOpen || !!this.state.targetsOpen || !!this.state.settingsOpen || !!this.state.editingDocumentId || !!this.state.previewAsset || !!this.state.copyStructureOpen || !!this.state.resourceSchemaOpen || !!this.state.definitionCheck;
    const search = (this.state.solutionSearch || '').toLowerCase();
    return <div className={this.surfaceClass('sim-workspace')} style={{ minHeight: this.props.minimumHeight }}
      aria-busy={this.state.busy} tabIndex={-1} ref={element => this.managerElement = element}>
      {this.state.busy && this.state.busyDismissed && <div className="sim-operation-banner" role="status">
        <span>{this.busyMessage()} {strings.ProgressElapsed.replace('{0}', String(this.state.elapsed || 0))}</span>
        <button type="button" className="gc-command-button" title={strings.ShowProgress} aria-label={strings.ShowProgress}
          ref={button => this.progressButton = button} onClick={() => this.setState({ busyDismissed: false })}>{strings.ShowProgress}</button>
      </div>}
      <fieldset className="sim-resource-background" disabled={suspended} aria-hidden={suspended ? true : undefined}>
      <header className="sim-command-bar">
        <div className="sim-command-context">
          <h1>{strings.Title}</h1>
          <div className="sim-environment"><strong>{strings.EnvironmentType}: {this.props.store.environment ? strings['Environment' + this.props.store.environment] : strings.EnvironmentUnset}</strong>
            {this.props.store.environment && !this.props.store.environmentReady && ' - ' + strings.EnvironmentUnconfirmed}
            {this.props.store.targetContext && <span className="sim-command-destination">{this.props.store.targetContext.label}</span>}
          </div>
          <button type="button" className="gc-command-button gc-command-button-icon-only sim-settings-command"
            title={strings.GlobalSettings} aria-label={strings.GlobalSettings} disabled={this.dirty() || !!this.state.pendingPackage}
            onClick={() => {
              this.utilityReturnFocus = document.activeElement as HTMLElement;
              this.setState({ settingsOpen: true });
            }}>
            <svg viewBox="0 0 24 24" width="22" height="22" focusable="false" aria-hidden="true">
              <path d="M9 3h6l1 3 3 1 2 5-2 5-3 1-1 3H9l-1-3-3-1-2-5 2-5 3-1z" fill="none" stroke="currentColor" strokeWidth="1.6" />
              <circle cx="12" cy="12" r="3" fill="none" stroke="currentColor" strokeWidth="1.6" />
            </svg>
          </button>
          <SolutionHelpButton helpRole="manager" buttonDisplayMode="icon" disabled={suspended} useSiteTheme={this.props.useSiteTheme} />
        </div>
        <div className="sim-solution-context">
          <label className="sim-input">{strings.SearchSolutions}<input type="search" value={this.state.solutionSearch || ''}
            placeholder={strings.SearchSolutions} onChange={event => this.setState({ solutionSearch: event.currentTarget.value })} /></label>
        <label className="sim-input">{strings.SelectSolution}<select value={String(this.state.selectedRowId || '')}
          disabled={this.state.busy || this.dirty() || !!this.state.pendingPackage} onChange={event => {
            const rowId = Number(event.currentTarget.value);
            if (rowId) {
              if (this.props.onSolutionSelection) { this.perform(async () => this.props.onSolutionSelection(rowId)); return; }
              this.setState({ selectedRowId: rowId, inventoryAll: false });
              this.perform(async () => { await this.setStored(await this.props.store.load(rowId), ''); this.setState({ tab: 'resources', focusedTab: 'resources', resourceId: '', fieldId: '', viewId: '', report: undefined, historyReport: undefined }); });
            }
          }}><option value="" aria-selected={!this.state.selectedRowId}>-</option>{this.state.summaries.filter(row =>
            row.Id === this.state.selectedRowId || row.Title.toLowerCase().indexOf(search) >= 0).map(row =>
            <option key={row.Id} value={row.Id} aria-selected={row.Id === this.state.selectedRowId}>{row.Title}</option>)}</select></label>
        </div>
      <nav className="sim-toolbar sim-primary-toolbar" aria-label={strings.TopCommands}>
        {this.button(strings.Refresh, 'Refresh', () => this.perform(async () => {
          await this.refresh();
          if (this.state.stored) { await this.setStored(await this.props.store.load(this.state.stored.rowId), ''); }
        }), this.dirty() || !!this.state.pendingPackage)}
        {this.button(strings.NewSolution, 'Add', () => this.createLocalSolution(),
          !this.state.connected || this.dirty() || !!this.state.pendingPackage)}
        {this.button(strings.InventoryReports, 'BulletedList', () => this.setState({ inventoryAll: !this.state.inventoryAll }),
          !this.state.connected || this.dirty() || !!this.state.pendingPackage)}
        {this.state.connected && this.button(strings.ImportPackage, 'Upload', () => this.packageUpload.click(),
          this.dirty() || !this.editable() || this.state.stored && pendingColumnResolution(this.state.stored.definition))}
        {this.state.connected && this.button(strings.ExportPackage, 'Download', () => this.openSolutionExport(),
          !this.state.stored || this.dirty() || !this.editable() || pendingColumnResolution(this.state.stored.definition))}
        {this.button(strings.SolutionDeployTitle, 'Upload', () => {
          this.setState({ inventoryAll: false });
          this.selectTab('deployment');
        }, !this.state.connected || !this.state.stored || !!this.state.pendingPackage)}
        <input type="file" hidden={true} aria-label={strings.ImportPackage} accept=".zip,.json,application/zip,application/json"
          disabled={!this.state.connected || this.dirty() || !this.editable()} ref={element => this.packageUpload = element}
          onChange={event => this.readPackageUpload(event)} />
      </nav>
      </header>
      <div className="sim-content-scroll" role="region" aria-label={strings.WorkspaceContent} tabIndex={0}>
      <div role="alert" tabIndex={-1} ref={element => this.errorRegion = element}>{this.visibleError() && <p className="sim-error">{this.visibleError()}</p>}</div>
      <p role="status">{this.state.status}</p>
      {this.renderPackageReview()}
      {!this.state.connected && <div><p>{strings.NotInitialized}</p><p>{strings.SetupWarning}</p>
        {this.props.onOpenSettings && this.button(strings.OpenSettings, 'Settings', this.props.onOpenSettings)}
      </div>}
      {this.state.inventoryAll && <div>
        {design && this.button(strings.InventoryReturnToSolution, 'Back', () => this.setState({ inventoryAll: false }))}
        {this.renderInventory(true)}
      </div>}
      {design && !this.state.inventoryAll && <div>
        <h2 className="sim-solution-title">{design.name}</h2>
        {this.renderToolbar()}{this.renderRecovery()}
        {this.renderTabs()}
        {this.tabs().map(tab => <div key={tab.key} role="tabpanel" id={this.tabId + '-panel-' + tab.key}
          aria-labelledby={this.tabId + '-tab-' + tab.key} hidden={this.state.tab !== tab.key} tabIndex={0}>
          {this.state.tab === tab.key && this.renderTabContent()}
        </div>)}
        {this.state.tab === 'deployment' && <section role="region" aria-label={strings.SolutionDeployTitle} tabIndex={0}>
          {this.renderTabContent()}
        </section>}
      </div>}
      </div>
      </fieldset>
      {this.renderDatasetExportDialog()}
      {this.renderDataReviewDialog()}
      {this.renderDataCaptureDialog()}
      {this.renderRunReportDialog()}
      {this.state.portableSettingsOpen && this.state.importedPortableSettings && <ManagerModal
        title={strings.PackagePortableImportTitle} help={strings.PackagePortableImportNotice} className="sim-portable-settings-dialog"
        useSiteTheme={this.props.useSiteTheme} onClose={() => {
          const pending = this.state.portableImportStored;
          this.setState({ portableSettingsOpen: false, portableSettingsDirty: false, portableImportStored: undefined });
          if (pending && this.props.onSolutionSelection) {
            this.perform(async () => this.props.onSolutionSelection(pending.rowId));
          }
        }}>
        <div className="sim-dialog-body"><PortableSettingsPanel store={this.props.store}
          stored={this.state.portableImportStored || this.state.stored} imported={this.state.importedPortableSettings}
          disabled={this.state.busy} execute={action => this.perform(action)}
          onDirtyChange={portableSettingsDirty => this.setState({ portableSettingsDirty })}
          renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} /></div>
      </ManagerModal>}
      {this.state.existingListImport && <ExistingListImportDialog initialSite={this.props.store.webUrl}
        library={this.state.design.resources.some(resource => resource.kind === 'library' &&
          this.state.design.dataSets.some(dataset => dataset.id === this.state.existingListImport.datasetId && dataset.resourceId === resource.id))}
        destination={this.state.design.name + ' / ' + this.state.design.dataSets.filter(dataset => dataset.id === this.state.existingListImport.datasetId)[0].name}
        reader={site => this.props.store.existingListReader(site, this.state.design.resources.some(resource => resource.kind === 'library' &&
          this.state.design.dataSets.some(dataset => dataset.id === this.state.existingListImport.datasetId && dataset.resourceId === resource.id)))}
        onClose={() => {
          this.setState({ existingListImport: undefined }, () => {
            const focus = this.dataImportReturnFocus;
            if (focus && document.documentElement.contains(focus)) { focus.focus(); }
          });
        }}
        onImport={(source, name) => {
          const pending = this.state.existingListImport;
          if (!pending || !equal(pending.base, this.state.design)) { throw new Error(strings.DataImportChanged); }
          const target = pending.base.dataSets.filter(dataset => dataset.id === pending.datasetId)[0];
          autoDataMapping(source, pending.base, target);
          this.setState({ existingListImport: undefined, dataImport: { ...pending, source, fileName: name } });
        }}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />}
      {this.state.previewAsset && this.state.stored && <AssetPreview
        key={this.state.previewAsset.id + ':' + this.state.previewAsset.contentId}
        document={this.state.previewAsset} contextKey={this.props.store.webUrl + ':' + this.state.stored.definition.id + ':' + this.state.stored.draftEtag}
        useSiteTheme={this.props.useSiteTheme} buttonDisplayMode={this.props.buttonDisplayMode} returnFocus={this.utilityReturnFocus}
        load={() => this.props.store.documentContent(this.state.stored.definition.id, this.state.previewAsset)}
        download={(name, bytes) => this.downloadBytes(name, bytes)}
        onClose={() => this.setState({ previewAsset: undefined })} />}
      {this.state.settingsOpen && <GlobalSettingsDialog store={this.props.store} useSiteTheme={this.props.useSiteTheme}
        buttonDisplayMode={this.props.buttonDisplayMode}
        onClose={() => {
          const focus = this.utilityReturnFocus;
          this.setState({ settingsOpen: false }, () => { if (focus && document.documentElement.contains(focus)) { focus.focus(); } });
        }} />}
      {this.state.resourceTransfer && <ResourceTransferDialog solution={this.state.design} source={this.state.resourceTransfer.source}
        warnings={this.state.captureWarnings}
        systemColumns={this.state.captureSystemColumns}
        conflict={this.state.resourceTransfer.conflict} disabled={this.state.busy || !!this.state.pendingPackage || !!this.state.stored && !!this.state.stored.runId}
        onApply={(action, name, url) => this.commitResourceTransfer(action, name, url)} onCancel={() => this.closeResourceTransfer()}
        renderButton={(label, icon, action, disabled) => this.button(label, icon, action, disabled)} />}
    </div>;
  }
}

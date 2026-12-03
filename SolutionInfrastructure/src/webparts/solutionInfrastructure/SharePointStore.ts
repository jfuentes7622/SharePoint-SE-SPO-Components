import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import * as JSZip from 'jszip';
import { SPPermission } from '@microsoft/sp-page-context';
import {
  SolutionDefinition, ResourceDefinition, FieldDefinition, BuiltInColumnOverride, ViewDefinition, Binding, LiveResource, LiveField, LiveView,
  Operation, Plan, PageRegistration, PageSnapshot, clone, equal, solutionNameMatches, newId, blankResource, blankField, fieldTypes,
  parseSolution, parseResource, validateSolution, validateResource, makePlan, resourceTitle, fieldXml, titleFieldId, supportsTitleMetadata,
  SolutionDocument, validateDocument, documentExtension, readableAssetFileName, assetExtensions, solutionAssets, NoteTextMode, noteModeAttributes, validateViewCaml,
  DeploymentEnvironment, deploymentEnvironments, DataSetDefinition, DataRow, DataValue, dataFields, dataKey, validateDataSets, maxDocumentBytes,
  PlanIssue, ColumnReplacement, ColumnRecreation, pendingColumnResolution, inventoryReviewShape,
  ManagedColumnPolicy, ManagedColumn, managedColumnNativeId, isManagedColumnId
} from './engine';
import { emptyManagedColumnPolicy, validateManagedColumnPolicy, managedPolicyFingerprint, managedColumnDefinition,
  withoutManagedColumns } from './managedColumns';
import { sha256 } from 'js-sha256';
import { PortableSettings, PortableSettingsChoice, PortableSettingsRow, PortableSettingsDestination, PortableSettingsPlan,
  validatePortableSettings, previewPortableSettings, planPortableSettings, portableSettingsFingerprint, portableSolutionThemeFromSnapshot } from './portableSettings';
import { ControlVersionFinding, evaluatePageControlVersions } from './pageControlVersions';
import { AssetDeploymentPlan, solutionAssetFolder, inspectAssetReferences, assetReferenceWarnings } from './solutionAssets';
import { DocumentContent, SolutionPackage, verifyDocumentContent, verifyPackage, verifyPowerPlatformInventory,
  exportPackage, importPackage, maxPackageBytes } from './solutionPackage';
import { IssueAttachmentContent, validateAttachmentImport } from './issueEvidence';
import { PageDeploymentPlan, PageDestination, NativePageState, AvailablePageControl, PageMarkup, portablePageFields, pageMarkup, pageCatalog, pagePlatformAsset, pageInventory, pageTarget, pageAssetTarget, pageValues, pageFingerprint } from './pagePortability';
import { DataDeploymentPlan, DataOperation, DataCandidate, orderedDataSets, normalizedDataValue, mergeDataRows, dataDeploymentRequiresName } from './dataEngine';
import { DataCaptureReview, CapturedDataItem, reconcileCapturedData } from './dataCapture';
import { ExistingListDataReader } from './existingListData';
import { ManagerAccess, AccessRole, AccessTransport } from './managerAccess';
import { SolutionSecurityStore, SolutionSecurityReview, SolutionSecurityResult, SecurityTarget, SecurityPrincipal, SecurityFolderClaim, securityAssignmentsEqual, solutionSecurityNeedsApply } from './SolutionSecurityStore';
import { requiresSolutionSecurity } from './solutionSecurity';
import { CurrentWebInventoryInspection, currentWebDependencyChecks } from './solutionInventoryInspection';
import { ManagerGroups } from './ManagerGroups';
import { IssueStore } from './IssueStore';
import { storageFieldMatches, storageFieldProperties } from './storageFields';
import { MakerStorage } from './MakerStorage';
import { SharedMakerStorage, SharedMakerSolution, SharedMakerThemePublication, SharedMakerMigrationReview,
  SharedMakerMigrationReport, SharedMakerMigrationCutover } from './SharedMakerStorage';
import { ThemeCatalog, SolutionTheme, ResolvedTheme, defaultThemeCatalog, validateThemeCatalog,
  advanceThemeCatalog, initialSolutionTheme, validateSolutionTheme, resolveTheme, ThemeRelease, validateThemeRelease } from './themes';
import { IssueImportChoice } from './IssueStore';
import { IssueTransfer, validateIssueTransfer } from './issueModel';
import { EnvironmentObservation, observeEnvironment, OperationsPackage, validateOperations, deploymentKinds } from './operationsModel';
import { ColumnCopyReview, ColumnCopyRow, ColumnRecreationReview, keepSiteColumn, replacementDraft, replacementGuid, columnValueKey, convertedColumnValue } from './columnResolution';
import { ApplyLease, DeferredResolution, DeferredResolutionAction, DeferredApplyJournal, resolutionFingerprint, validateDeferredResolutions,
  unresolvedPlanBlockers, registrationBindings, assertResolutionInventory } from './deferredApply';
import { CaptureRegistration, ResourceCaptureReview, captureBindings, captureRegistration, captureChanges, mergeCapturedResource,
  captureDependencyBlockers, captureReviewFingerprint } from './resourceCapture';
import { TargetContext, DeploymentTarget, TargetRegistry, TargetReview, WebIdentity, canonicalTargetUrl, targetFingerprint,
  targetReviewFingerprint, validateTargetContext, validateTargetRegistry, assertTargetContext,
  SharedDeploymentTarget, SharedTargetCatalog, SharedTargetReview, sharedTargetReviewFingerprint, validateSharedTargetCatalog } from './deploymentTargets';
import { MigrationSource, MigrationSourceTransport } from './MigrationSource';
import { SolutionDeploymentJournal } from './solutionDeployment';
import { MigrationRow, deploymentContentFingerprint, migrationFingerprint } from './migrationModel';
import { preserveContentMetadata } from './contentMetadata';
import { PowerPlatformArtifact, PowerPlatformContent, inspectPowerPlatformPackage, verifyPowerPlatformContent } from './powerPlatform';
import { PowerPlatformWorkerStore, WorkerSubmission, WorkerSetup } from './PowerPlatformWorkerStore';
import { WorkerEndpoint, WorkerRequest, newWorkerRequest } from './powerPlatformWorker';
import { workerPackagingName } from './powerPlatformWorker';
import { exportWorkerFlow } from './powerPlatformWorkerTemplate';
import { PowerPlatformEnvironment, PowerPlatformConfiguration, PowerPlatformSettings, emptyPowerPlatformConfiguration,
  validatePowerPlatformConfiguration, validatePowerPlatformEnvironments } from './powerPlatformTargets';
import { resolvedPowerPlatformSettings } from './powerPlatformTargets';
import { PowerPlatformDeployment, powerPlatformDeploymentFingerprint, powerPlatformDeploymentBlockers,
  exportPowerPlatformDeployment, PowerPlatformReceipt, validatePowerPlatformReceipt } from './powerPlatformDeployment';
import { MigrationContainer, MigrationIdentity, MigrationMapping, MigrationReview, MigrationJournal, MigrationRestoreTransport,
  migrationMarkerId, migrationReviewFingerprint, migrationRowMarker, migrationRows, newMigrationJournal, restoreMigration } from './MigrationRestore';

export interface MigrationStage { formatVersion: number; solutionId: string; archiveHash: string; size: number; capturedAt: string; scope?: 'deploymentContent'; }
export interface DeploymentContentTransfer { stage: MigrationStage; value: SolutionPackage; live: boolean; }
export interface SharedMakerSettings { formatVersion: number; storage: WebIdentity; prefix: string; }
export interface PortableSettingsReview {
  value: PortableSettings; choices: PortableSettingsChoice[]; rows: PortableSettingsRow[]; plan?: PortableSettingsPlan;
  destination: WebIdentity; themeEtag: string; columnEtag: string; solutionThemeEtag: string;
  current: PortableSettingsDestination; solutionRowId?: number; solutionDraftEtag?: string; fingerprint: string;
}
export interface ThemePublicationReview {
  solutionId: string; rowId: number; releaseId: string; destination: WebIdentity;
  theme: ResolvedTheme; themeEtag: string; registryEtag: string; runtimeEtag: string; audience: Object[]; fingerprint: string;
}
export interface MigrationMembershipReview {
  archiveHash: string; target: string; mappings: MigrationMapping;
  groups: { id: number; name: string; before: number[]; desired: number[]; add: number[] }[]; fingerprint: string;
}
const packageSolutionConfig: { solution: { version: string } } = require('../../../config/package-solution.json');
interface Collection<T> { results: T[]; __next?: string; }
interface RestEnvelope<T> { d?: T; }
interface ProvisioningError extends Error { statusCode?: number; operationRejected?: boolean; }
interface PermissionMask { Low?: string | number; High?: string | number; }
interface PermissionResponse extends PermissionMask { EffectiveBasePermissions?: PermissionMask; }
interface ListRow {
  ReadSecurity?: number; WriteSecurity?: number;
  Id: string; Title: string; Description: string; BaseTemplate: number; EnableVersioning: boolean;
  ItemCount: number; RootFolder: { ServerRelativeUrl: string }; ListItemEntityTypeFullName: string;
  ContentTypesEnabled?: boolean; ForceCheckout?: boolean; EnableModeration?: boolean; EnableAttachments?: boolean;
}
interface FieldRow {
  Id: string; InternalName: string; Title: string; Description?: string; TypeAsString: string; Required: boolean; Indexed: boolean; EnforceUniqueValues?: boolean;
  EntityPropertyName?: string;
  Choices?: { results: string[] }; DefaultValue?: string; LookupList?: string; LookupField?: string;
  ReadOnlyField: boolean; Hidden: boolean; FromBaseType: boolean;
  DisplayFormat?: number; SelectionMode?: number; RichText?: boolean; RestrictedMode?: boolean; AppendOnly?: boolean;
  SchemaXml: string;
}
interface ViewRow { Id: string; Title: string; RowLimit: number; ViewQuery: string; DefaultView: boolean; }
interface ColumnContentType {
  StringId: string; Name: string; ReadOnly: boolean; Sealed: boolean;
  links: { Id: string; Name: string; Required: boolean; Hidden: boolean; ReadOnly: boolean }[];
}
interface FileRow { ETag: string; UIVersionLabel?: string; ServerRelativeUrl: string; ListItemAllFields: { Id: number }; }
interface PageItem {
  __metadata: { etag: string; type: string }; Title: string; CanvasContent1?: string; LayoutWebpartsContent?: string; PromotedState?: number;
  ClientSideApplicationId?: string; ContentTypeId?: string;
  [name: string]: Object | string | number | boolean;
}
interface DataItem {
  Id: number; __metadata: { etag: string; type: string };
  [name: string]: Object | string | number | boolean;
}
interface DataContext { path: string; listId: string; entityType: string; fields: FieldDefinition[]; live: FieldRow[]; key: FieldDefinition; libraryRoot?: string; }
interface DocumentFile {
  ETag: string; Length: string;
  ListItemAllFields: { Id: number; [name: string]: string | number };
}
export interface ReleaseSummary { id: string; created: string; }
interface SnapshotAudit { solutionId: string; releaseId: string; sourceVersion: string; draftEtag: string; published: string; componentVersion: string; }
export interface ResourcePickerEntry { id: string; title: string; kind: 'list' | 'library'; url: string; owner: string; }
interface RegistryRow {
  Id: number; Title: string; SolutionId: string; Abbreviation: string; Owner: string; Lifecycle: string;
  CurrentRelease: string; LastApplied: string; Bindings: string; RunId: string;
  __metadata: { etag: string };
}
interface VersionRow { ID: number; VersionLabel: string; Created: string; CreatedBy: { Title: string }; }
export interface StoredSolution {
  targetContext?: TargetContext;
  targetEtag?: string;
  centralDraftEtag?: string;
  groupMappings?: { [id: string]: number };
  targetExecutionDraft?: boolean;
  captures?: CaptureRegistration[];
  captureEtag?: string;
  rowId: number;
  etag: string;
  definition: SolutionDefinition;
  draftEtag: string;
  draftVersion?: string;
  currentReleaseVersion?: string;
  bindings: Binding[];
  currentRelease: string;
  lastApplied: string;
  runId: string;
  resourceEtags: { [filename: string]: string };
}
export interface HistoryEntry { id: number; label: string; created: string; author: string; }
export interface ManagerProgress { phase: string; current?: string; completed?: number; total?: number; }
export interface RunReport {
  themePublication?: { status: string; fingerprint: string; error: string };
  managedColumns?: { revision: number; fingerprint: string };
  powerPlatform?: { handoff: PowerPlatformDeployment; receipt?: PowerPlatformReceipt };
  solutionDeployment?: SolutionDeploymentJournal;
  targetContext?: TargetContext;
  targetRegistration?: { context: TargetContext; fingerprint: string; preservedRunId: string };
  id: string;
  solutionId: string;
  releaseId: string;
  target: string;
  started: string;
  finished: string;
  status: string;
  operations: { key: string; label: string; status: string; error: string }[];
  error: string;
  warnings?: string[];
  environment?: DeploymentEnvironment;
  columnCopy?: { resourceId: string; listId: string; sourceGuid: string; targetGuid: string; targetFieldId: string };
  columnRecreation?: { resourceId: string; listId: string; sourceGuid: string; targetGuid: string; fieldId: string; defaultContentTypeId?: string };
  recreationViewRestoreStarted?: boolean;
  source?: 'draft' | 'snapshot';
  sourceVersion?: string;
  componentVersion?: string;
  operationKind?: string;
  issueImport?: { transfer: IssueTransfer; choices: IssueImportChoice[]; fingerprint: string; resumedFrom?: string };
  deferredApply?: DeferredApplyJournal;
  solutionSecurity?: { fingerprint: string; result?: SolutionSecurityResult };
  parentRunId?: string;
  transferredOperations?: OperationsPackage;
}
export interface RunSummary { Id: number; Title: string; SolutionId: string; ReleaseId: string; Status: string; ReportUrl: string; Created?: string; TargetWeb?: string; }
export interface Difference { path: string; before: string; after: string; }
export interface PageBrowserEntry { name: string; title: string; serverRelativeUrl: string; isFolder: boolean; }
export interface PageBrowser { rootUrl: string; folderUrl: string; parentUrl: string; entries: PageBrowserEntry[]; }
export interface PageCreationPlan {
  targetScope?: string;
  target: string; folder: string; solution: SolutionDefinition;
  pages: { id: string; url: string; recoverable?: boolean; reuseReservation?: boolean; needsModernSetup?: boolean; setupBlockers?: string[]; setupEtag?: string; setupFingerprint?: string }[];
  blockers: string[]; warnings: string[]; writeDescription: boolean; fingerprint: string; native?: NativePageState;
  modernContentTypeId?: string;
}
interface OwnershipClaim { solutionId: string; resourceId: string; listId: string; }
interface PageOwnershipClaim { solutionId: string; pageId: string; url: string; }
interface CoordinationPayload {
  identity?: WebIdentity; environment?: DeploymentEnvironment; storage?: WebIdentity;
  registry?: string; targetId?: string; claim?: OwnershipClaim | PageOwnershipClaim | SecurityFolderClaim;
}

const modernPageApplicationId = 'b6917cb1-93a0-4b97-a84d-7cf49975d4ec';
const modernArticleContentTypeId = '0x0101009D1CB255DA76424F860D91F20E6C4118';
const contentTypeIdFieldId = '03e45e84-1992-4d42-9116-26f756012634';
const clientSidePageTemplateType = 3;
function ownsPageClaim(claim: PageOwnershipClaim, solutionId: string, pageId: string, url: string): boolean {
  return !!claim && claim.solutionId === solutionId && claim.pageId === pageId &&
    typeof claim.url === 'string' && claim.url.toLowerCase() === url.toLowerCase();
}
function isModernPage(item: PageItem): boolean {
  return !!item && typeof item.ClientSideApplicationId === 'string' && item.ClientSideApplicationId.toLowerCase() === modernPageApplicationId &&
    typeof item.ContentTypeId === 'string' && /^0x[0-9a-f]+$/i.test(item.ContentTypeId) &&
    item.ContentTypeId.toLowerCase().indexOf(modernArticleContentTypeId.toLowerCase()) === 0;
}
function odata(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(title: string): string { return "/web/lists/getByTitle('" + odata(title) + "')"; }
function byId(value: string): string {
  if (!/^[a-f0-9-]{36}$/i.test(value)) { throw new Error('Invalid SharePoint object ID.'); }
  return value;
}
function filePath(url: string): string { return "/web/getFileByServerRelativeUrl('" + odata(url) + "')"; }
function message(error: Error): string { return error.message || String(error); }
function liveField(field: FieldRow): LiveField {
  const context = 'field "' + field.InternalName + '" (' + field.Id + ')';
  const schema = field.SchemaXml ? fieldSchema(field.SchemaXml, context) : undefined;
  const source = schema && schema.getAttribute('SourceID');
  const format = field.DisplayFormat !== undefined ? String(field.DisplayFormat) : schema && schema.getAttribute('Format');
  const selection = field.SelectionMode !== undefined ? String(field.SelectionMode) : schema && schema.getAttribute('UserSelectionMode');
  return {
    ...(source ? { siteColumnSource: source } : {}),
    id: field.Id, internalName: field.InternalName, title: field.Title, description: field.Description || '', type: field.TypeAsString,
    required: field.Required, indexed: field.Indexed, enforceUniqueValues: field.EnforceUniqueValues, choices: field.Choices ? field.Choices.results : [],
    dateTimeFormat: field.TypeAsString === 'DateTime' ? format === '0' || format === 'DateOnly' ? 'dateOnly' :
      format === '1' || format === 'DateTime' ? 'dateTime' : undefined : undefined,
    userSelectionMode: field.TypeAsString === 'User' ? selection === '0' || selection === 'PeopleOnly' ? 'peopleOnly' :
      selection === '1' || selection === 'PeopleAndGroups' ? 'peopleAndGroups' : undefined : undefined,
    noteTextMode: field.TypeAsString === 'Note' ? liveNoteMode(field, schema) : undefined,
    defaultValue: field.DefaultValue || '', lookupList: field.LookupList || '', lookupField: field.LookupField || '',
    protected: field.Id.toLowerCase() === titleFieldId || field.ReadOnlyField || field.Hidden || field.FromBaseType,
    system: field.FromBaseType === true || source === 'http://schemas.microsoft.com/sharepoint/v3' ? true : source ? false : undefined,
    metadataWritable: field.ReadOnlyField === false && field.Hidden === false, references: fieldReferences(field.SchemaXml, context)
  };
}
function parseSchemaXml(xml: string, context: string = ''): Document {
  const fail = (reason: string): Error => new Error('SharePoint returned malformed field/view XML' + (context ? ' for ' + context : '') + ': ' + reason);
  const markup = xml.replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '');
  if (/<!|<\?/.test(markup)) { throw fail('Declarations, entities, processing instructions or incomplete CDATA are not allowed.'); }
  const document = new DOMParser().parseFromString('<Root>' + xml + '</Root>', 'text/xml');
  if (document.getElementsByTagName('parsererror').length) { throw fail('The XML is not well formed.'); }
  return document;
}
function fieldSchema(xml: string, context: string = ''): Element {
  const document = parseSchemaXml(xml, context);
  const children = document.documentElement.childNodes;
  const fields: Element[] = [];
  for (let index = 0; index < children.length; index++) {
    if (children[index].nodeType === 1) { fields.push(children[index] as Element); }
  }
  // Computed display patterns legitimately contain nested <Field> rendering expressions.
  if (fields.length !== 1 || fields[0].nodeName !== 'Field') {
    throw new Error('SharePoint returned an invalid field schema' + (context ? ' for ' + context : '') + '.');
  }
  return fields[0];
}
function schemaBoolean(schema: Element, name: string): boolean {
  const value = schema && schema.getAttribute(name);
  if (value === 'TRUE' || value === 'true' || value === '1') { return true; }
  if (value === 'FALSE' || value === 'false' || value === '0') { return false; }
  return undefined;
}
function liveNoteMode(field: FieldRow, schema: Element): NoteTextMode {
  const rich = typeof field.RichText === 'boolean' ? field.RichText : schemaBoolean(schema, 'RichText');
  if (rich === false) { return 'plainText'; }
  const mode = schema && schema.getAttribute('RichTextMode');
  const restricted = typeof field.RestrictedMode === 'boolean' ? field.RestrictedMode : schemaBoolean(schema, 'RestrictedMode');
  if (rich === true && mode === 'Compatible') { return 'richText'; }
  if (rich === true && mode === 'FullHtml' && restricted !== true) { return 'enhancedRichText'; }
  return undefined;
}
function fieldReferences(xml: string, context: string = ''): string[] {
  if (!xml) { return []; }
  const document = parseSchemaXml(xml, context);
  const references = document.getElementsByTagName('FieldRef');
  const names: string[] = [];
  for (let index = 0; index < references.length; index++) {
    const name = references[index].getAttribute('Name');
    if (name && names.indexOf(name) < 0) { names.push(name); }
  }
  return names;
}

export class SharePointStore {
  public readonly webUrl: string;
  public readonly storageWebUrl: string;
  public readonly targetContext: TargetContext;
  public readonly prefix: string;
  public readonly definitionsName: string;
  private readonly client: SPHttpClient;
  private readonly diagnostics: boolean;
  private libraryUrl: string;
  private registryType: string;
  private runsType: string;
  private documentsUrl: string;
  private documentsType: string;
  private powerPlatformUrl: string;
  public get powerPlatformReady(): boolean { return !!this.powerPlatformUrl; }
  public get documentsReady(): boolean { return !!this.documentsUrl; }
  public readonly environment: DeploymentEnvironment;
  public environmentReady: boolean = false;
  public readonly access: ManagerAccess;
  public readonly issues: IssueStore;
  public readonly security: SolutionSecurityStore;
  public readonly groups: ManagerGroups;
  public readonly worker: PowerPlatformWorkerStore;
  private makerTransport: AccessTransport;
  private makerStores: { [solutionId: string]: MakerStorage } = {};
  private sharedMakerStores: { [url: string]: SharedMakerStorage } = {};
  private applyLease: ApplyLease;
  private securityAdoptions: Binding[] = [];
  private captureReview: ResourceCaptureReview;
  private connectedToStorage: boolean = false;
  private targetPagePaths: { [id: string]: string } = {};
  private targetRegistrationReview: TargetReview;
  private sharedTargetReview: SharedTargetReview;
  public onProgress: (progress: ManagerProgress) => void;

  private progress(phase: string, current?: string, completed?: number, total?: number): void {
    if (this.onProgress) { this.onProgress({ phase, current, completed, total }); }
  }

  public constructor(client: SPHttpClient, webUrl: string, prefix: string, definitionsName: string, diagnostics: boolean, environment?: DeploymentEnvironment,
    targetContext?: TargetContext) {
    const url = new URL(webUrl);
    if (url.origin !== window.location.origin || url.search || url.hash || url.username || url.password || !/^https?:$/.test(url.protocol)) {
      throw new Error('Target web must be an HTTP(S) URL on the current origin without credentials, query or fragment.');
    }
    if (!/^[A-Za-z][A-Za-z0-9_]{0,15}$/.test(prefix)) { throw new Error('Manager prefix must be 1 to 16 letters, digits or underscores.'); }
    if (!/^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(definitionsName)) { throw new Error('Definitions library must have a simple URL-safe name (maximum 64 characters).'); }
    this.client = client;
    this.storageWebUrl = url.href.replace(/\/$/, '');
    this.targetContext = targetContext ? clone(targetContext) : undefined;
    if (this.targetContext) {
      validateTargetContext(this.targetContext);
      Object.freeze(this.targetContext.storage); Object.freeze(this.targetContext.destination); Object.freeze(this.targetContext);
    }
    this.webUrl = targetContext ? targetContext.destination.url : this.storageWebUrl;
    if (targetContext && (targetContext.storage.url !== this.storageWebUrl ||
        targetContext.registry !== prefix + '/' + definitionsName)) { throw new Error('Target belongs to another central Manager registry.'); }
    this.prefix = prefix;
    this.definitionsName = definitionsName;
    this.diagnostics = diagnostics;
    if (environment && deploymentEnvironments.indexOf(environment) < 0) { throw new Error('Invalid destination environment.'); }
    this.environment = targetContext ? targetContext.environment : environment || undefined;
    const accessTransport: AccessTransport = {
      request: <T>(path: string, method?: string, body?: string, etag?: string) => this.centralRequest<T>(path, method, body, etag),
      collection: <T>(path: string) => this.centralCollection<T>(path),
      manageLists: () => this.centralPreflight(),
      validateRole: (role: AccessRole, readOnly: boolean) => {
        const mask = role.BasePermissions;
        const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
        if (permissions.hasPermission(SPPermission.managePermissions) || readOnly &&
          [SPPermission.addListItems, SPPermission.editListItems, SPPermission.deleteListItems, SPPermission.manageLists, SPPermission.addAndCustomizePages]
            .some(permission => permissions.hasPermission(permission))) {
          throw new Error('The built-in permission level "' + role.Name + '" has elevated/customized rights. An administrator must review its permissions before using it for Manager access.');
        }
      },
      managePermissions: async (path: string) => {
        const response = await this.centralRequest<PermissionResponse>(path + '/effectiveBasePermissions');
        const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
        const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
        if (!permissions.hasPermission(SPPermission.managePermissions)) { throw new Error('Manage Permissions is required for ' + path + '. No access changes were authorized.'); }
      }
    };
    this.access = new ManagerAccess(accessTransport, this.storageWebUrl, this.prefix, this.definitionsName);
    this.worker = new PowerPlatformWorkerStore(accessTransport, this.access, this.storageWebUrl, this.prefix, this.definitionsName);
    this.groups = new ManagerGroups(accessTransport, this.access, this.storageWebUrl, this.prefix, this.definitionsName);
    const nativeTransport: AccessTransport = { ...accessTransport,
      request: <T>(path: string, method?: string, body?: string, etag?: string) => this.request<T>(path, method, body, etag),
      collection: <T>(path: string) => this.collection<T>(path),
      manageLists: () => this.preflight(),
      managePermissions: async (path: string) => {
        const response = await this.request<PermissionResponse>(path + '/effectiveBasePermissions');
        const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
        if (!new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) })
          .hasPermission(SPPermission.managePermissions)) { throw new Error('Manage Permissions is required at the deployment target.'); }
      } };
    this.makerTransport = nativeTransport;
    this.security = new SolutionSecurityStore(nativeTransport, this.webUrl,
      (solution, kind, objectId, bindings, allowMissing) => this.resolveSecurityTarget(solution, kind, objectId, bindings, allowMissing),
      this.targetContext ? targetFingerprint(this.targetContext) : '',
      { read: folderUrl => this.privateFolderClaim(folderUrl), write: claim => this.claimPrivateFolder(claim) });
    this.issues = new IssueStore(accessTransport, this.access, this.storageWebUrl, this.prefix, this.definitionsName, async (id, solutionId) => {
      const report = await this.readRun(id);
      if (report.solutionId !== solutionId || report.target !== this.webUrl || deploymentKinds.indexOf(report.operationKind) < 0) {
        throw new Error('Select a recorded deployment run for this solution and destination.');
      }
    }, {
      read: async (path, size) => {
        const response = await this.client.get(this.storageWebUrl + '/_api' + path, SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
        });
        if (!response.ok) {
          const error = new Error('SharePoint ' + response.status + ' reading issue evidence: ' + (await response.text()).slice(0, 1000) +
            ' [request ' + (response.headers.get('SPRequestGuid') || 'unavailable') + ']');
          console.error('[SolutionInfrastructure]', error); throw error;
        }
        const length = response.headers.get('Content-Length');
        if (length && Number(length) !== size) { throw new Error('Supporting file response size changed.'); }
        const bytes = new Uint8Array(await response.arrayBuffer());
        if (bytes.length !== size || bytes.length > 20000000) { throw new Error('Supporting file response exceeds its reviewed size.'); }
        return bytes;
      },
      write: async (path, data) => {
        const bytes = new Uint8Array(data.length); bytes.set(data);
        const response = await this.client.post(this.storageWebUrl + '/_api' + path, SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: bytes.buffer
        });
        if (!response.ok) {
          const error = new Error('SharePoint ' + response.status + ' uploading issue evidence: ' + (await response.text()).slice(0, 1000) +
            ' [request ' + (response.headers.get('SPRequestGuid') || 'unavailable') + ']');
          console.error('[SolutionInfrastructure]', error); throw error;
        }
      }
    });
  }

  private logDiagnostic(value: string): void {
    if (this.diagnostics === false) { return; }
    console.log('[SolutionInfrastructure] ' + value);
  }

  private async request<T>(path: string, method: string = 'GET', body?: string, etag?: string): Promise<T> {
    return this.transportRequest<T>(this.webUrl, path, method, body, etag);
  }
  private async centralRequest<T>(path: string, method?: string, body?: string, etag?: string): Promise<T> {
    if (!this.storageWebUrl || this.storageWebUrl === this.webUrl) { return this.request<T>(path, method, body, etag); }
    return this.transportRequest<T>(this.storageWebUrl, path, method, body, etag);
  }
  private async transportRequest<T>(webUrl: string, path: string, method: string = 'GET', body?: string, etag?: string): Promise<T> {
    if (path.charAt(0) !== '/' || path.indexOf('//') === 0) { throw new Error('REST transport requires a web-relative API path.'); }
    const headers: { [key: string]: string } = {
      Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Cache-Control': 'no-cache',
      'Content-Type': 'application/json;odata=verbose'
    };
    if (etag) { headers['IF-MATCH'] = etag; }
    if (method === 'MERGE' || method === 'DELETE' || method === 'PUT') { headers['X-HTTP-Method'] = method; }
    const response: SPHttpClientResponse = method === 'GET'
      ? await this.client.get(webUrl + '/_api' + path, SPHttpClient.configurations.v1, { headers })
      : await this.client.post(webUrl + '/_api' + path, SPHttpClient.configurations.v1, { headers, body });
    const content = await response.text();
    if (!response.ok) {
      const error: ProvisioningError = new Error('SharePoint ' + response.status + ' on ' + method + ' ' + path + ': ' + content.slice(0, 1500) +
        ' [request ' + (response.headers.get('SPRequestGuid') || 'unavailable') + ']');
      error.statusCode = response.status;
      console.error('[SolutionInfrastructure]', error);
      throw error;
    }
    if (!content) { return undefined; }
    const envelope: RestEnvelope<T> = JSON.parse(content);
    return envelope.d !== undefined ? envelope.d : JSON.parse(content);
  }

  private async collection<T>(path: string): Promise<T[]> {
    return this.transportCollection<T>(this.webUrl, path, false);
  }
  private async centralCollection<T>(path: string): Promise<T[]> {
    if (!this.storageWebUrl || this.storageWebUrl === this.webUrl) { return this.collection<T>(path); }
    return this.transportCollection<T>(this.storageWebUrl, path, true);
  }
  private async transportCollection<T>(webUrl: string, path: string, central: boolean, direct: boolean = false): Promise<T[]> {
    let rows: T[] = [];
    let next = path;
    while (next) {
      const data = direct ? await this.transportRequest<Collection<T>>(webUrl, next) :
        central ? await this.centralRequest<Collection<T>>(next) : await this.request<Collection<T>>(next);
      if (!data || !Array.isArray(data.results)) { throw new Error('Unexpected collection response from ' + next); }
      rows = rows.concat(data.results);
      if (data.__next) {
        if (data.__next.indexOf(webUrl + '/_api/') !== 0) { throw new Error('SharePoint returned an out-of-scope continuation URL.'); }
        next = data.__next.slice((webUrl + '/_api').length);
      } else { next = ''; }
    }
    return rows;
  }

  private async lists(): Promise<ListRow[]> {
    return this.collection<ListRow>('/web/lists?$select=Id,Title,Description,BaseTemplate,EnableVersioning,ReadSecurity,WriteSecurity,ItemCount,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl&$expand=RootFolder');
  }
  private async centralLists(): Promise<ListRow[]> {
    if (!this.targetContext || this.webUrl === this.storageWebUrl) { return this.lists(); }
    return this.centralCollection<ListRow>('/web/lists?$select=Id,Title,Description,BaseTemplate,EnableVersioning,ItemCount,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl&$expand=RootFolder');
  }

  public async connect(): Promise<boolean> {
    const lists = await this.centralLists();
    const registry = lists.filter(list => list.Title === this.prefix + 'Solutions')[0];
    const library = lists.filter(list => list.Title === this.definitionsName)[0];
    const runs = lists.filter(list => list.Title === this.prefix + 'Runs')[0];
    if (!registry && !library && !runs) { return false; }
    if (!registry || !library || !runs) { throw new Error('Manager initialization is incomplete. Use Initialize/repair to finish setup.'); }
    [registry, library, runs].forEach(list => {
      if (list.Description.indexOf(this.marker()) !== 0) { throw new Error('Storage name collision: ' + list.Title + ' is not owned by this manager.'); }
    });
    if (registry.BaseTemplate !== 100 || runs.BaseTemplate !== 100 || library.BaseTemplate !== 101 || !library.EnableVersioning) {
      throw new Error('Manager storage types/versioning do not match the required configuration.');
    }
    this.libraryUrl = library.RootFolder.ServerRelativeUrl;
    this.registryType = registry.ListItemEntityTypeFullName;
    this.runsType = runs.ListItemEntityTypeFullName;
    this.documentsUrl = '';
    const documents = lists.filter(list => list.Title === this.prefix + 'Documents' && list.Title !== this.definitionsName)[0];
    if (documents) {
      if (documents.Description.indexOf(this.marker()) !== 0 || documents.BaseTemplate !== 101 || !documents.EnableVersioning) {
        throw new Error('Documents storage is not owned by this manager or does not have the required library/versioning configuration.');
      }
      this.documentsUrl = documents.RootFolder.ServerRelativeUrl;
      this.documentsType = documents.ListItemEntityTypeFullName;
    }
    this.connectedToStorage = true;
    this.powerPlatformUrl = '';
    const platformLibrary = lists.filter(list => list.Title === this.prefix + 'PowerPlatformArtifacts')[0];
    if (platformLibrary) {
      if (platformLibrary.Description.indexOf(this.marker()) !== 0 || platformLibrary.BaseTemplate !== 101 || !platformLibrary.EnableVersioning) {
        throw new Error('Power Platform artifact storage ownership/type/versioning is invalid. No library was adopted.');
      }
      this.powerPlatformUrl = platformLibrary.RootFolder.ServerRelativeUrl;
    }
    if (this.targetContext) { await this.verifyTarget(); this.environmentReady = true; } else if (this.environment) { await this.checkEnvironment(false); }
    return true;
  }

  private async checkEnvironment(required: boolean): Promise<boolean> {
    if (this.targetContext) { await this.verifyTarget(); this.environmentReady = true; return true; }
    this.environmentReady = false;
    if (!this.environment) { if (required) { throw new Error('Select and confirm Environment Type in the web part properties before deploying data.'); } return false; }
    const name = 'manager-environment.json';
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files?$select=Name&$filter=Name eq '" + name + "'");
    if (!files.length) { if (required) { throw new Error('Confirm the destination environment in the web part properties before deploying data.'); } return false; }
    const record = await this.centralRequest<{ formatVersion: number; target: string; environment: DeploymentEnvironment }>(filePath(this.libraryUrl + '/' + name) + '/$value');
    if (!record || record.formatVersion !== 1 || typeof record.target !== 'string' || record.target.toLowerCase() !== this.webUrl.toLowerCase() ||
      record.environment !== this.environment) { throw new Error('Environment Type disagrees with this manager storage. Restore the confirmed environment; existing storage cannot be silently reclassified.'); }
    this.environmentReady = true; return true;
  }

  public async configureEnvironment(): Promise<void> {
    if (this.targetContext) { await this.verifyTarget(); this.environmentReady = true; return; }
    await this.preflight();
    if (!this.environment || !await this.connect()) { throw new Error('Initialize manager storage and select Environment Type first.'); }
    if (await this.checkEnvironment(false)) { return; }
    await this.writeFile(this.libraryUrl + '/manager-environment.json', { formatVersion: 1, target: this.webUrl, environment: this.environment },
      '', 'manager', 'Environment');
    await this.checkEnvironment(true);
  }

  private marker(): string { return '[SPS-SIM:1:' + this.prefix + ']'; }

  private async centralPreflight(): Promise<void> {
    if (!this.targetContext) { await this.preflight(); return; }
    const response = await this.centralRequest<PermissionResponse>('/web/effectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    if (!new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) })
      .hasPermission(SPPermission.manageLists)) { throw new Error('Manage Lists is required on the central Manager storage web.'); }
  }
  private async identity(url: string): Promise<WebIdentity> {
    const site = await this.transportRequest<{ Id: string }>(url, '/site?$select=Id');
    const web = await this.transportRequest<{ Id: string; Url: string }>(url, '/web?$select=Id,Url');
    if (!site || !web || canonicalTargetUrl(web.Url, window.location.origin) !== url) {
      throw new Error('The requested URL is not the canonical native SharePoint web URL.');
    }
    byId(site.Id); byId(web.Id);
    return { url, siteId: site.Id.toLowerCase(), webId: web.Id.toLowerCase() };
  }
  private targetRegistryUrl(solutionId: string): string {
    if (!/^[a-z0-9_-]{1,100}$/i.test(solutionId)) { throw new Error('Invalid solution identity.'); }
    return this.libraryUrl + '/targets-' + solutionId + '.json';
  }
  private async targetRegistry(solutionId: string): Promise<{ value?: TargetRegistry; etag: string }> {
    const url = this.targetRegistryUrl(solutionId);
    const name = url.slice(url.lastIndexOf('/') + 1);
    const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(this.libraryUrl) + "')/files?$select=Name,ETag&$filter=Name eq '" + odata(name) + "'");
    if (!files.length) { return { etag: '' }; }
    const value = await this.centralRequest<TargetRegistry>(filePath(url) + '/$value');
    const after = await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag');
    if (files.length !== 1 || files[0].ETag !== after.ETag) { throw new Error('Deployment targets changed while reading. Reload.'); }
    validateTargetRegistry(value, solutionId, await this.identity(this.storageWebUrl), this.prefix + '/' + this.definitionsName);
    return { value, etag: after.ETag };
  }
  public async deploymentTargets(solutionId: string): Promise<TargetContext[]> {
    const record = await this.targetRegistry(solutionId);
    return record.value ? record.value.targets.map(target => clone(target.context)) : [];
  }
  public async deploymentTargetSettings(solutionId: string): Promise<{ defaultTargetId?: string; etag: string }> {
    const record = await this.targetRegistry(solutionId);
    return { defaultTargetId: record.value && record.value.defaultTargetId, etag: record.etag };
  }
  public async setDefaultDeploymentTarget(stored: StoredSolution, targetId: string, expectedRegistryEtag: string): Promise<void> {
    await this.centralPreflight();
    const record = await this.targetRegistry(stored.definition.id);
    if (!record.value || !record.value.targets.some(target => target.context.id === targetId)) {
      throw new Error('The default deployment target must identify a registered destination. Reload targets.');
    }
    if (record.value.targets.filter(target => target.context.id === targetId)[0].context.environment !== 'Dev') {
      throw new Error('The default authoring workspace must be a Dev target. Test and Production remain separately selected deployment destinations.');
    }
    if (!expectedRegistryEtag || expectedRegistryEtag === '*' || record.etag !== expectedRegistryEtag) {
      throw new Error('Deployment targets changed. Reload targets before setting the default destination.');
    }
    if (record.value.targets.some(target => !!target.runId || !!target.executionDraft)) {
      throw new Error('Finish or recover retained destination operations before changing the default destination.');
    }
    const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
    if (row.SolutionId !== stored.definition.id || row.RunId || row.__metadata.etag !== stored.etag) {
      throw new Error('The solution is locked or changed. Reload before setting the default destination.');
    }
    const token = newId();
    await this.mergeRow(stored.rowId, stored.etag, { RunId: token });
    let saved = false;
    try {
      const current = await this.targetRegistry(stored.definition.id);
      if (current.etag !== expectedRegistryEtag) {
        throw new Error('Deployment targets changed while coordinating the default selection. Reload targets.');
      }
      const locked = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
      if (locked.RunId !== token || locked.SolutionId !== stored.definition.id) {
        throw new Error('The default-selection coordination lock was lost. Reload and inspect the solution lock.');
      }
      current.value.defaultTargetId = targetId;
      validateTargetRegistry(current.value, stored.definition.id, current.value.storage, current.value.registry);
      await this.writeFile(this.targetRegistryUrl(stored.definition.id), current.value, current.etag,
        stored.definition.id, 'DeploymentTargets');
      saved = true;
    } catch (error) {
      throw new Error('Default destination was not confirmed saved. Reload targets before retrying. ' + message(error));
    } finally {
      try {
        const locked = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
        if (locked.RunId !== token || locked.SolutionId !== stored.definition.id) {
          throw new Error('Coordination lock ownership changed; no lock was released.');
        }
        await this.mergeRow(stored.rowId, locked.__metadata.etag, { RunId: '' });
      } catch (error) {
        throw new Error((saved ? 'Default destination saved, but coordination cleanup failed. ' :
          'Default selection failed and coordination cleanup failed. ') + 'Reload and inspect lock ' + token + '. ' + message(error));
      }
    }
  }
  private async sharedTargetCatalog(): Promise<{ value: SharedTargetCatalog; etag: string }> {
    if (!this.libraryUrl) { throw new Error('Connect to existing Manager storage before managing shared targets.'); }
    const name = 'shared-deployment-targets.json';
    const storage = await this.identity(this.storageWebUrl);
    const registry = this.prefix + '/' + this.definitionsName;
    const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(this.libraryUrl) + "')/files?$select=Name,ETag&$filter=Name eq '" + name + "'");
    if (!files.length) { return { value: { formatVersion: 1, storage, registry, targets: [] }, etag: '' }; }
    const value = await this.centralRequest<SharedTargetCatalog>(filePath(this.libraryUrl + '/' + name) + '/$value');
    const after = await this.centralRequest<FileRow>(filePath(this.libraryUrl + '/' + name) + '?$select=ETag');
    if (files.length !== 1 || !after.ETag || files[0].ETag !== after.ETag) {
      throw new Error('Shared targets changed while reading. Reload and review again.');
    }
    validateSharedTargetCatalog(value, storage, registry);
    return { value, etag: after.ETag };
  }
  public async sharedDeploymentTargets(): Promise<SharedDeploymentTarget[]> {
    return clone((await this.sharedTargetCatalog()).value.targets);
  }
  public async themeCatalog(): Promise<{ value: ThemeCatalog; etag: string }> {
    const record = await this.platformRecord<ThemeCatalog>('themes.json');
    if (record.etag && !record.value) { throw new Error('Global themes could not be read. Reload before continuing.'); }
    const value = record.value === undefined ? defaultThemeCatalog() : record.value;
    validateThemeCatalog(value);
    return { value, etag: record.etag };
  }
  public async sharedMakerSettings(): Promise<{ value?: SharedMakerSettings; etag: string }> {
    const record = await this.platformRecord<SharedMakerSettings>('maker-storage.json');
    if (record.etag) {
      const value = record.value;
      if (!value || value.formatVersion !== 1 || value.prefix !== this.prefix || !value.storage ||
          canonicalTargetUrl(value.storage.url, window.location.origin) !== value.storage.url ||
          Object.keys(value).some(key => ['formatVersion', 'storage', 'prefix'].indexOf(key) < 0)) {
        throw new Error('Shared Maker storage registration is invalid. No redirection was performed.');
      }
      byId(value.storage.siteId); byId(value.storage.webId);
    }
    return record;
  }
  private async makerPermission(webUrl: string, path: string, lists: boolean): Promise<void> {
    const response = await this.transportRequest<PermissionResponse>(webUrl, path + '/effectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
    if (!permissions.hasPermission(lists ? SPPermission.manageLists : SPPermission.managePermissions)) {
      throw new Error((lists ? 'Manage Lists' : 'Manage Permissions') + ' is required on Maker storage: ' + webUrl + path);
    }
  }
  public async sharedMakerCandidate(url: string): Promise<SharedMakerStorage> {
    const webUrl = canonicalTargetUrl(url, window.location.origin);
    await this.identity(webUrl);
    if (!this.sharedMakerStores[webUrl]) {
      const transport: AccessTransport = { ...this.makerTransport,
        request: <T>(path: string, method?: string, body?: string, etag?: string) =>
          this.transportRequest<T>(webUrl, path, method, body, etag),
        collection: <T>(path: string) => this.transportCollection<T>(webUrl, path, false, true),
        manageLists: () => this.makerPermission(webUrl, '/web', true),
        managePermissions: path => this.makerPermission(webUrl, path, false) };
      this.sharedMakerStores[webUrl] = new SharedMakerStorage(transport, webUrl, this.prefix);
    }
    return this.sharedMakerStores[webUrl];
  }
  public async saveSharedMakerSettings(url: string, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    const current = await this.sharedMakerSettings(), webUrl = canonicalTargetUrl(url, window.location.origin);
    if (current.etag !== expectedEtag) { throw new Error('Maker storage registration changed. Reload before continuing.'); }
    const storage = await this.identity(webUrl);
    if (current.value && !equal(current.value.storage, storage)) {
      throw new Error('Moving an existing shared Maker registry requires a separately reviewed migration. Existing apps were not redirected.');
    }
    if (!(await (await this.sharedMakerCandidate(webUrl)).status()).ready) { throw new Error('Apply and verify reviewed shared Maker storage setup before registering its location.'); }
    const value: SharedMakerSettings = { formatVersion: 1, storage, prefix: this.prefix };
    await this.writeFile(this.libraryUrl + '/maker-storage.json', value, expectedEtag, '', 'MakerStorageRegistry');
    if (!equal((await this.sharedMakerSettings()).value, value)) { throw new Error('Maker storage registration readback failed.'); }
  }
  public async sharedMakerStorage(): Promise<SharedMakerStorage> {
    const record = await this.sharedMakerSettings();
    if (!record.value) { throw new Error('Configure shared Maker storage in Global Settings or web part properties first.'); }
    if (!equal(await this.identity(record.value.storage.url), record.value.storage)) { throw new Error('Maker storage native site/web identity changed.'); }
    return this.sharedMakerCandidate(record.value.storage.url);
  }
  public async sharedMakerSolution(stored: StoredSolution): Promise<SharedMakerSolution> {
    const solutionId = stored.definition.id;
    return (await this.sharedMakerStorage()).forSolution(solutionId, this.webUrl, async () => {
      const latest = await this.load(stored.rowId);
      if (latest.definition.id !== solutionId || latest.runId) { throw new Error('Solution identity changed or execution is active. Reload Maker metadata.'); }
      return { solution: await this.release(latest), bindings: latest.bindings, policy: (await this.managedColumnPolicy()).value };
    });
  }
  private async assertMakerMigrationContext(stored: StoredSolution, review?: SharedMakerMigrationReview): Promise<void> {
    await this.centralPreflight();
    const latest = await this.load(stored.rowId);
    if (latest.definition.id !== stored.definition.id || latest.runId ||
        review && (review.scope.solutionId !== stored.definition.id || review.scope.destinationWebUrl !== this.webUrl.toLowerCase())) {
      throw new Error('Legacy Maker migration solution/destination changed or an execution is active. Review again.');
    }
  }
  public async reviewLegacyMakerMigration(stored: StoredSolution): Promise<SharedMakerMigrationReview> {
    await this.assertMakerMigrationContext(stored);
    return (await this.sharedMakerStorage()).reviewLegacyMigration(this.makerStorage(stored),
      { solutionId: stored.definition.id, destinationWebUrl: this.webUrl }, this.makerTransport);
  }
  public async copyLegacyMakerMigration(stored: StoredSolution, review: SharedMakerMigrationReview): Promise<SharedMakerMigrationReport> {
    await this.assertMakerMigrationContext(stored, review);
    return (await this.sharedMakerStorage()).copyLegacyMigration(this.makerStorage(stored), review, this.makerTransport);
  }
  public async acknowledgeLegacyMakerCutover(stored: StoredSolution, review: SharedMakerMigrationReview,
    report: SharedMakerMigrationReport, acknowledged: boolean): Promise<SharedMakerMigrationCutover> {
    await this.assertMakerMigrationContext(stored, review);
    if (!acknowledged) { throw new Error('Acknowledge paused legacy writers, mapping verification and retained native history.'); }
    return (await this.sharedMakerStorage()).acknowledgeLegacyCutover(this.makerStorage(stored), review, report,
      { migrationId: review.migrationId, mappingFingerprint: report.mappingFingerprint, retainLegacyHistory: true }, this.makerTransport);
  }
  public async saveThemeCatalog(value: ThemeCatalog, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    const current = await this.themeCatalog();
    if (current.etag !== expectedEtag) { throw new Error('Global themes changed. Reload before saving.'); }
    const next = advanceThemeCatalog(value, current.value);
    await this.writeFile(this.libraryUrl + '/themes.json', next, current.etag, '', 'Themes');
    if (!equal((await this.themeCatalog()).value, next)) { throw new Error('Global theme readback did not match. Reload before retrying.'); }
  }
  public async exportedPortableSettings(stored?: StoredSolution, includeThemes: boolean = true,
    includeManagedColumns: boolean = true, includeSolutionTheme: boolean = !!stored, selectedReleaseId?: string): Promise<PortableSettings> {
    const value: PortableSettings = { formatVersion: 1 };
    if (includeThemes) { value.themes = clone((await this.themeCatalog()).value); }
    if (includeManagedColumns) { value.managedColumns = clone((await this.managedColumnPolicy()).value); }
    if (includeSolutionTheme) {
      if (!stored) { throw new Error('Select a saved solution to export its pinned theme baseline and overrides.'); }
      const current = await this.load(stored.rowId);
      if (current.definition.id !== stored.definition.id || current.draftEtag !== stored.draftEtag || current.runId) {
        throw new Error('Solution changed or is executing. Reload before exporting portable settings.');
      }
      if (selectedReleaseId) {
        const snapshot = await this.publishedTheme(stored.definition.id, selectedReleaseId);
        if (!snapshot) { throw new Error('The selected release has no saved theme snapshot. Its historical appearance cannot be reconstructed; omit portable solution theme explicitly or select a release with a saved snapshot.'); }
        value.solutionTheme = portableSolutionThemeFromSnapshot(snapshot, stored.definition.id);
      } else {
        value.solutionTheme = clone((await this.solutionTheme(stored.definition.id)).value);
      }
    }
    validatePortableSettings(value, stored && stored.definition.id);
    return value;
  }
  public async reviewPortableSettings(value: PortableSettings, choices: PortableSettingsChoice[] = [],
    stored?: StoredSolution): Promise<PortableSettingsReview> {
    validatePortableSettings(value, stored && stored.definition.id);
    if (value.solutionTheme && !stored) { throw new Error('Select the matching saved solution to review its portable theme.'); }
    const destination = await this.identity(this.storageWebUrl);
    const themes = await this.themeCatalog(), columns = await this.managedColumnPolicy();
    const latest = stored ? await this.load(stored.rowId) : undefined;
    if (latest && (latest.definition.id !== stored.definition.id || latest.runId || latest.draftEtag !== stored.draftEtag)) {
      throw new Error('Solution changed or is executing. Reload before reviewing portable settings.');
    }
    const theme = value.solutionTheme ? await this.solutionTheme(stored.definition.id) : undefined;
    const current: PortableSettingsDestination = { themes: clone(themes.value), managedColumns: clone(columns.value),
      ...(theme ? { solutionTheme: clone(theme.value) } : {}) };
    const rows = previewPortableSettings(value, current);
    const plan = choices.length || !rows.length ? planPortableSettings(value, current, choices) : undefined;
    if (!equal(destination, await this.identity(this.storageWebUrl))) { throw new Error('Portable settings destination identity changed during review.'); }
    const review = { value: clone(value), choices: clone(choices), rows, ...(plan ? { plan } : {}), destination,
      themeEtag: themes.etag, columnEtag: columns.etag, solutionThemeEtag: theme ? theme.etag : '', current,
      ...(latest ? { solutionRowId: latest.rowId, solutionDraftEtag: latest.draftEtag } : {}) };
    return { ...review, fingerprint: portableSettingsFingerprint(review) };
  }
  public async importReviewedPortableSettings(review: PortableSettingsReview, acknowledged: boolean,
    stored?: StoredSolution): Promise<void> {
    await this.centralPreflight();
    if (!acknowledged || !review || !review.plan || !equal(review, await this.reviewPortableSettings(review.value, review.choices, stored))) {
      throw new Error('Portable settings review changed or is not confirmed. Review every conflict and acknowledge the exact changes again.');
    }
    const written: string[] = [], plan = review.plan;
    try {
      if (plan.changed.themes) {
        await this.writeFile(this.libraryUrl + '/themes.json', plan.next.themes, review.themeEtag, '', 'Themes');
        written.push('Themes');
        if (!equal((await this.themeCatalog()).value, plan.next.themes)) { throw new Error('Global theme readback mismatch.'); }
      }
      if (plan.changed.managedColumns) {
        await this.writeFile(this.libraryUrl + '/managed-columns.json', plan.next.managedColumns, review.columnEtag, '', 'ManagedColumnPolicy');
        written.push('Managed Columns');
        if (!equal((await this.managedColumnPolicy()).value, plan.next.managedColumns)) { throw new Error('Managed-column readback mismatch.'); }
      }
      if (plan.changed.solutionTheme) {
        const id = plan.next.solutionTheme.solutionId;
        await this.writeFile(this.libraryUrl + '/theme-' + id + '.json', plan.next.solutionTheme, review.solutionThemeEtag, id, 'SolutionTheme');
        written.push('Solution Theme');
        if (!equal((await this.solutionTheme(id)).value, plan.next.solutionTheme)) { throw new Error('Solution theme readback mismatch.'); }
      }
    } catch (error) {
      console.error('[SolutionInfrastructure] Portable settings import stopped; inspect saved sections before reviewing again.', error);
      throw new Error(message(error) + ' Import may be partially saved. Completed writes: ' + (written.join(', ') || 'None') +
        '. Reload and review again; no native Site Columns, targets, storage, access or Power Platform bindings were created or changed.');
    }
  }
  public async solutionTheme(solutionId: string): Promise<{ value: SolutionTheme; etag: string }> {
    if (typeof solutionId !== 'string' || !/^[a-z0-9][a-z0-9_-]{0,63}$/i.test(solutionId)) { throw new Error('Invalid solution theme identity.'); }
    const record = await this.platformRecord<SolutionTheme>('theme-' + solutionId + '.json');
    if (record.etag && !record.value) { throw new Error('Solution theme could not be read.'); }
    const value = record.value === undefined ? initialSolutionTheme(solutionId, (await this.themeCatalog()).value) : record.value;
    validateSolutionTheme(value, solutionId);
    return { value, etag: record.etag };
  }
  public async saveSolutionTheme(stored: StoredSolution, value: SolutionTheme, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    validateSolutionTheme(value, stored.definition.id);
    const latest = await this.load(stored.rowId);
    if (latest.definition.id !== value.solutionId || latest.runId) { throw new Error('Solution changed or an execution is active. Reload its theme.'); }
    const current = await this.solutionTheme(value.solutionId);
    if (current.etag !== expectedEtag || current.value.revision !== value.revision) { throw new Error('Solution theme changed. Reload before saving.'); }
    const next = clone(value); next.revision++;
    validateSolutionTheme(next, value.solutionId);
    await this.writeFile(this.libraryUrl + '/theme-' + value.solutionId + '.json', next, expectedEtag, value.solutionId, 'SolutionTheme');
    if (!equal((await this.solutionTheme(value.solutionId)).value, next)) { throw new Error('Solution theme readback did not match. Reload before retrying.'); }
  }
  public async publishedTheme(solutionId: string, releaseId: string): Promise<ResolvedTheme> {
    if (![solutionId, releaseId].every(value => typeof value === 'string' && /^[a-z0-9][a-z0-9_-]{0,63}$/i.test(value))) { throw new Error('Invalid published theme identity.'); }
    const record = await this.platformRecord<ThemeRelease>('theme-release-' + solutionId + '-' + releaseId + '.json');
    if (!record.etag) { return undefined; }
    validateThemeRelease(record.value, solutionId, releaseId);
    return clone(record.value.theme);
  }
  private async themeForPublication(solutionId: string): Promise<{ value: SolutionTheme; etag: string }> {
    const record = await this.platformRecord<SolutionTheme>('theme-' + solutionId + '.json');
    if (!record.etag) { return undefined; }
    validateSolutionTheme(record.value, solutionId);
    return { value: record.value, etag: record.etag };
  }
  public async reviewThemePublication(stored: StoredSolution): Promise<ThemePublicationReview> {
    const latest = await this.load(stored.rowId);
    if (latest.definition.id !== stored.definition.id || latest.runId || !latest.currentRelease || latest.lastApplied !== latest.currentRelease) {
      throw new Error('Apply the current published infrastructure successfully before reviewing a theme-only update.');
    }
    const theme = await this.themeForPublication(latest.definition.id);
    if (!theme) { throw new Error('Save a solution theme before reviewing runtime publication.'); }
    const registry = await this.sharedMakerSettings(), storage = await this.sharedMakerStorage();
    const partition = storage.forSolution(latest.definition.id, this.webUrl);
    const row = await storage.row(storage.containers[2], partition.scope, 'current');
    const list = await storage.list(storage.containers[2]), folder = await storage.folder(storage.containers[2], partition.scopeKey);
    const audience = await storage.transport.collection<Object>("/web/lists(guid'" + list.Id + "')/items(" + folder.ListItemAllFields.Id +
      ')/roleassignments?$expand=Member,RoleDefinitionBindings');
    const value = { solutionId: latest.definition.id, rowId: latest.rowId, releaseId: latest.currentRelease,
      destination: await this.identity(this.webUrl), theme: resolveTheme(theme.value), themeEtag: theme.etag,
      registryEtag: registry.etag, runtimeEtag: row.item ? row.item.__metadata.etag : '', audience };
    return { ...value, fingerprint: sha256(JSON.stringify(value)) };
  }
  public async publishReviewedTheme(stored: StoredSolution, review: ThemePublicationReview, acknowledged: boolean): Promise<SharedMakerThemePublication> {
    await this.centralPreflight();
    if (!acknowledged || !review || !equal(review, await this.reviewThemePublication(stored))) {
      throw new Error('Runtime theme review changed. Review the exact solution, destination and theme again.');
    }
    const latest = await this.load(stored.rowId);
    if (latest.definition.id !== review.solutionId || latest.currentRelease !== review.releaseId || latest.runId) {
      throw new Error('Solution changed before theme publication. Review again.');
    }
    const token = newId();
    await this.acquire(latest, token);
    try {
      const current = await this.themeForPublication(review.solutionId), registry = await this.sharedMakerSettings();
      if (!current || current.etag !== review.themeEtag || !equal(resolveTheme(current.value), review.theme) ||
          registry.etag !== review.registryEtag || !equal(await this.identity(this.webUrl), review.destination)) {
        throw new Error('Theme, storage or destination changed after review.');
      }
      const storage = await this.sharedMakerStorage();
      const publication = await storage.forSolution(review.solutionId, review.destination.url).publishTheme(review.theme, review.releaseId, review.runtimeEtag);
      await this.releaseLock(stored.rowId, token);
      return publication;
    } catch (error) {
      console.error('[SolutionInfrastructure] Runtime theme publication failed; inspect the current theme and retained lock.', error);
      throw new Error(message(error) + ' Theme publication lock retained: ' + token +
        '. Inspect the runtime manifest before recovering the lock and reviewing again. No native Apply was replayed.');
    }
  }
  private async activateThemeAfterApply(stored: StoredSolution, report: RunReport): Promise<boolean> {
    try {
      const theme = await this.publishedTheme(stored.definition.id, report.releaseId);
      if (!theme) { return false; }
      report.themePublication = { status: 'Publishing', fingerprint: theme.fingerprint, error: '' };
      await (await this.sharedMakerStorage()).publishTheme({ solutionId: stored.definition.id, destinationWebUrl: this.webUrl }, theme, report.releaseId);
      report.themePublication.status = 'Succeeded';
    } catch (error) {
      console.error('[SolutionInfrastructure] Infrastructure verified but runtime theme publication failed.', error);
      report.themePublication = { status: 'Failed', fingerprint: report.themePublication ? report.themePublication.fingerprint : '', error: message(error) };
      report.status = 'CompletedWithErrors';
      report.error = 'Native infrastructure succeeded; runtime theme publication failed. Do not replay native work. Use the separate reviewed Publish Theme action: ' + message(error);
      report.warnings = (report.warnings || []).concat([report.error]);
    }
    return true;
  }
  public async managedColumnPolicy(): Promise<{ value: ManagedColumnPolicy; etag: string }> {
    const record = await this.platformRecord<ManagedColumnPolicy>('managed-columns.json');
    if (record.etag && record.value === undefined) { throw new Error('Managed column policy could not be read. Reload before continuing.'); }
    const value = record.value === undefined ? emptyManagedColumnPolicy() : record.value;
    validateManagedColumnPolicy(value);
    if (record.etag && value.revision < 1) { throw new Error('The saved managed column policy has an invalid revision.'); }
    return { value, etag: record.etag };
  }
  public async saveManagedColumnPolicy(value: ManagedColumnPolicy, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    validateManagedColumnPolicy(value);
    const current = await this.managedColumnPolicy();
    if (current.etag !== expectedEtag || value.revision !== current.value.revision) {
      throw new Error('Managed column policy changed. Reload before saving.');
    }
    for (const before of current.value.columns) {
      const after = value.columns.filter(column => column.field.id === before.field.id)[0];
      if (!after || after.field.internalName !== before.field.internalName || after.field.type !== before.field.type ||
          after.source !== before.source || !equal(after.site, before.site)) {
        throw new Error('Managed column identities and types cannot be removed or changed. Retire the existing entry and define a new column.');
      }
    }
    const next = clone(value); next.revision++;
    validateManagedColumnPolicy(next);
    await this.writeFile(this.libraryUrl + '/managed-columns.json', next, current.etag, '', 'ManagedColumnPolicy');
  }
  public async managedSiteColumns(referenceWeb: string): Promise<{ field: FieldDefinition; fieldId: string }[]> {
    const identity = await this.managedSiteColumnScope(referenceWeb);
    const url = identity.url;
    const rows = await this.transportCollection<FieldRow>(url, '/web/fields', false, true);
    if (!equal(identity, await this.identity(url))) { throw new Error('Reference web identity changed while reading site columns.'); }
    const result: { field: FieldDefinition; fieldId: string }[] = [];
    rows.forEach(row => {
      const native = liveField(row);
      if (native.protected || native.system !== false || fieldTypes.indexOf(native.type as FieldDefinition['type']) < 0 || native.type === 'Lookup') { return; }
      const field = blankField();
      field.id = 'policy_' + newId(); field.internalName = native.internalName; field.title = native.title; field.description = native.description;
      field.type = native.type as FieldDefinition['type']; field.required = native.required; field.indexed = native.indexed;
      field.choices = native.choices; field.defaultValue = native.defaultValue;
      field.enforceUniqueValues = native.enforceUniqueValues;
      field.dateTimeFormat = native.dateTimeFormat;
      field.userSelectionMode = native.userSelectionMode;
      field.noteTextMode = native.noteTextMode;
      const resource = blankResource(); resource.fields = [field]; resource.views = []; validateResource(resource);
      result.push({ field, fieldId: byId(native.id).toLowerCase() });
    });
    return result.sort((a, b) => a.field.title.localeCompare(b.field.title));
  }
  public async managedSiteColumnScope(referenceWeb: string): Promise<WebIdentity> {
    const url = canonicalTargetUrl(referenceWeb, new URL(this.storageWebUrl).origin);
    if (new URL(url).origin !== new URL(this.storageWebUrl).origin) { throw new Error('Choose a same-origin reference site for site columns.'); }
    const reference = await this.identity(url);
    const root = await this.transportRequest<{ Url: string }>(url, '/site/rootweb?$select=Url');
    const identity = await this.identity(canonicalTargetUrl(root && root.Url, new URL(this.storageWebUrl).origin));
    if (identity.siteId !== reference.siteId || !equal(reference, await this.identity(url))) {
      throw new Error('Reference site identity changed while resolving the site collection root.');
    }
    return identity;
  }
  private async managedSiteColumnPermissions(root: WebIdentity): Promise<void> {
    await this.centralPreflight();
    const response = await this.transportRequest<PermissionResponse>(root.url, '/web/effectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
    if (!permissions.hasPermission(SPPermission.manageLists) || !permissions.hasPermission(SPPermission.manageWeb)) {
      throw new Error('Manage Lists and Manage Web are required at the site collection root to create site columns. SharePoint authorization remains authoritative.');
    }
  }
  public async reviewManagedSiteColumnCreation(referenceWeb: string, field: FieldDefinition):
    Promise<{ root: WebIdentity; field: FieldDefinition; nativeId: string }> {
    validateManagedColumnPolicy({ formatVersion: 1, revision: 0, columns: [{ field, source: 'local', appliesTo: 'both' }] });
    field = clone(field);
    if (field.enforceUniqueValues === undefined) { field.enforceUniqueValues = false; }
    if (field.type === 'DateTime' && field.dateTimeFormat === undefined) { field.dateTimeFormat = 'dateTime'; }
    if (field.type === 'User' && field.userSelectionMode === undefined) { field.userSelectionMode = 'peopleOnly'; }
    if (field.type === 'Note' && field.noteTextMode === undefined) { field.noteTextMode = 'plainText'; }
    const root = await this.managedSiteColumnScope(referenceWeb);
    await this.managedSiteColumnPermissions(root);
    const nativeId = managedColumnNativeId({ field, source: 'local', appliesTo: 'both' });
    const rows = await this.transportCollection<FieldRow>(root.url, '/web/fields', false, true);
    if (rows.some(row => byId(row.Id).toLowerCase() === nativeId ||
        row.InternalName.toLowerCase() === field.internalName.toLowerCase() || row.Title.toLowerCase() === field.title.toLowerCase())) {
      throw new Error('A native site column already uses this GUID, internal name or display name. Refresh Site Columns and select it, or choose a different new identity.');
    }
    if (!equal(root, await this.identity(root.url))) { throw new Error('Site collection root changed while reviewing native creation.'); }
    return { root, field: clone(field), nativeId };
  }
  public async createManagedSiteColumn(review: { root: WebIdentity; field: FieldDefinition; nativeId: string }, confirmed: boolean):
    Promise<{ field: FieldDefinition; fieldId: string; webUrl: string }> {
    if (confirmed !== true) { throw new Error('Confirm the immediate native SharePoint site-column creation.'); }
    const current = await this.reviewManagedSiteColumnCreation(review.root.url, review.field);
    if (!equal(current, review)) { throw new Error('Site-column creation identity changed. Review again before creating.'); }
    const column: ManagedColumn = { field: review.field, source: 'site', appliesTo: 'both',
      site: { fieldId: review.nativeId, webUrl: review.root.url } };
    try {
      const created = await this.transportRequest<FieldRow>(review.root.url, '/web/fields/createFieldAsXml', 'POST', JSON.stringify({
        parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
          SchemaXml: this.managedSiteSchema(column), Options: 0 }
      }));
      if (byId(created.Id).toLowerCase() !== review.nativeId) { throw new Error('SharePoint returned a different native GUID.'); }
      await this.managedSiteField(column, review.root);
      if (!equal(review.root, await this.identity(review.root.url))) { throw new Error('Site collection root identity changed after creation.'); }
      return { field: clone(review.field), fieldId: review.nativeId, webUrl: review.root.url };
    } catch (error) {
      throw new Error(message(error) + ' The native column may already exist at ' + review.root.url + ' (GUID ' + review.nativeId +
        '). No rollback or retry was attempted. Refresh Site Columns to reconcile it before creating again.');
    }
  }
  private managedSiteSchema(column: ManagedColumn): string {
    validateManagedColumnPolicy({ formatVersion: 1, revision: 0, columns: [column] });
    if (column.source === 'site' && (column.field.enforceUniqueValues === undefined ||
        column.field.type === 'DateTime' && column.field.dateTimeFormat === undefined ||
        column.field.type === 'User' && column.field.userSelectionMode === undefined ||
        column.field.type === 'Note' && column.field.noteTextMode === undefined)) {
      throw new Error('The supported site-column definition is incomplete. Refresh and select a fully verified native definition before provisioning.');
    }
    return fieldXml(column.field).replace('<Field ', '<Field ID="{' + managedColumnNativeId(column) + '}" ');
  }
  private async assertManagedPolicy(policy?: ManagedColumnPolicy): Promise<void> {
    const current = (await this.managedColumnPolicy()).value;
    if (managedPolicyFingerprint(current) !== managedPolicyFingerprint(policy || emptyManagedColumnPolicy())) {
      throw new Error('Managed column policy changed after review. Compare again before applying.');
    }
  }
  private async managedSiteField(column: ManagedColumn, root?: WebIdentity, allowMissing: boolean = false): Promise<FieldRow> {
    const scope = root || await this.managedSiteColumnScope(this.webUrl);
    const rows = await this.transportCollection<FieldRow>(scope.url, '/web/fields', false, true);
    const fields = rows.filter(candidate => byId(candidate.Id).toLowerCase() === column.site.fieldId.toLowerCase());
    if (rows.some(candidate => candidate.InternalName.toLowerCase() === column.field.internalName.toLowerCase() &&
        byId(candidate.Id).toLowerCase() !== column.site.fieldId.toLowerCase())) {
      throw new Error('A different native site-column GUID occupies the required internal name: ' + column.field.internalName);
    }
    if (!fields.length && allowMissing) { return undefined; }
    if (fields.length !== 1) { throw new Error('Required site column is missing at the destination: ' + column.field.title); }
    const row = fields[0]; const native = liveField(row);
    const schema = fieldSchema(row.SchemaXml);
    if (byId(row.Id).toLowerCase() !== column.site.fieldId.toLowerCase() || native.protected || native.system !== false ||
        native.internalName !== column.field.internalName || native.type !== column.field.type ||
        !schema.getAttribute('SourceID') || !schema.getAttribute('ID') ||
        byId(schema.getAttribute('ID').replace(/[{}]/g, '')).toLowerCase() !== column.site.fieldId.toLowerCase()) {
      throw new Error('Required site column identity, source or type conflicts with the policy: ' + column.field.title);
    }
    const field = clone(column.field);
    if (native.title !== field.title || (native.description || '') !== (field.description || '') || native.required !== field.required ||
        native.indexed !== field.indexed || !equal(native.choices, field.choices) || native.defaultValue !== field.defaultValue ||
        field.enforceUniqueValues !== undefined && native.enforceUniqueValues !== field.enforceUniqueValues ||
        field.dateTimeFormat !== undefined && native.dateTimeFormat !== field.dateTimeFormat ||
        field.userSelectionMode !== undefined && native.userSelectionMode !== field.userSelectionMode ||
        field.noteTextMode !== undefined && native.noteTextMode !== field.noteTextMode) {
      throw new Error('Required destination site column settings differ from the policy: ' + field.title + '. Shared site columns are not modified.');
    }
    if (!equal(scope, await this.identity(scope.url))) { throw new Error('Site collection root changed while verifying the managed site column.'); }
    return row;
  }
  public async updateSharedDeploymentTarget(target: SharedDeploymentTarget, label: string): Promise<void> {
    await this.centralPreflight();
    const catalog = await this.sharedTargetCatalog();
    const current = catalog.value.targets.filter(value => value.id === target.id)[0];
    if (!equal(current, target)) { throw new Error('Shared target changed. Reload before editing.'); }
    if (!label.trim() || label.trim().length > 120) { throw new Error('Provide a target label of 1-120 characters.'); }
    current.label = label.trim();
    validateSharedTargetCatalog(catalog.value, catalog.value.storage, catalog.value.registry);
    await this.writeFile(this.libraryUrl + '/shared-deployment-targets.json', catalog.value, catalog.etag, '', 'SharedDeploymentTargets');
  }
  public async deleteSharedDeploymentTarget(target: SharedDeploymentTarget, confirmed: boolean): Promise<void> {
    if (confirmed !== true) { throw new Error('Confirm deletion of the shared target.'); }
    await this.centralPreflight();
    const catalog = await this.sharedTargetCatalog();
    if (!catalog.value.targets.some(value => equal(value, target))) { throw new Error('Shared target changed. Reload before deleting.'); }
    for (const solution of await this.listSolutions()) {
      const targets = await this.deploymentTargets(solution.SolutionId);
      if (targets.some(value => equal(value.destination, target.destination))) {
        throw new Error('This target is used by solution "' + solution.Title + '". Deletion is blocked to preserve its destination bindings.');
      }
    }
    catalog.value.targets = catalog.value.targets.filter(value => value.id !== target.id);
    await this.writeFile(this.libraryUrl + '/shared-deployment-targets.json', catalog.value, catalog.etag, '', 'SharedDeploymentTargets');
  }
  private async verifySharedDestination(target: SharedDeploymentTarget): Promise<void> {
    if (!equal(await this.identity(target.destination.url), target.destination)) {
      throw new Error('Shared destination native identity changed. Review again.');
    }
    const destination = new SharePointStore(this.client, target.destination.url, this.prefix, this.definitionsName,
      this.diagnostics, target.environment);
    await destination.preflight();
    const lists = await destination.lists();
    const coordination = lists.filter(list => list.Title === 'SPSManagerCoordination')[0];
    if (coordination) {
      if (coordination.BaseTemplate !== 100 || coordination.Description.indexOf('[SPS-SIM:coordination:1]') !== 0) {
        throw new Error('An unrelated list occupies the destination coordination name.');
      }
      const observed = await destination.coordinationRecord('$environment');
      if (!observed || !equal(observed.value, { identity: target.destination, environment: target.environment })) {
        throw new Error('Shared destination environment conflicts with its existing coordination identity.');
      }
    }
    const libraries = lists.filter(list => list.BaseTemplate === 101 && /^\[SPS-SIM:1:/.test(list.Description || ''));
    for (const library of libraries) {
      const files = await destination.collection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" +
        odata(library.RootFolder.ServerRelativeUrl) + "')/files?$select=Name&$filter=Name eq 'manager-environment.json'");
      if (files.length) {
        const record = await destination.request<{ formatVersion: number; target: string; environment: DeploymentEnvironment }>(
          filePath(library.RootFolder.ServerRelativeUrl + '/manager-environment.json') + '/$value');
        if (files.length !== 1 || !record || record.formatVersion !== 1 ||
            typeof record.target !== 'string' || record.target.toLowerCase() !== target.destination.url.toLowerCase() ||
            record.environment !== target.environment) { throw new Error('The existing destination environment cannot be reclassified.'); }
      }
    }
  }
  public async reviewSharedDeploymentTarget(label: string, url: string, environment: DeploymentEnvironment): Promise<SharedTargetReview> {
    await this.centralPreflight();
    const catalog = await this.sharedTargetCatalog();
    if (typeof label !== 'string' || !label.trim() || label.trim().length > 120 || deploymentEnvironments.indexOf(environment) < 0) {
      throw new Error('Provide a shared target label, URL and explicit environment.');
    }
    const destination = await this.identity(canonicalTargetUrl(url, window.location.origin));
    const target: SharedDeploymentTarget = { id: sha256(JSON.stringify([catalog.value.storage, catalog.value.registry,
      destination.siteId, destination.webId])).slice(0, 32), label: label.trim(), environment, destination };
    const proposed = clone(catalog.value); proposed.targets.push(target);
    validateSharedTargetCatalog(proposed, catalog.value.storage, catalog.value.registry);
    await this.verifySharedDestination(target);
    const review: SharedTargetReview = { target, storage: catalog.value.storage, registry: catalog.value.registry,
      catalogEtag: catalog.etag, fingerprint: '' };
    review.fingerprint = sharedTargetReviewFingerprint(review);
    this.sharedTargetReview = clone(review);
    return review;
  }
  public async addSharedDeploymentTarget(review: SharedTargetReview, confirmed: boolean): Promise<void> {
    if (!review || !equal(this.sharedTargetReview, review) || review.fingerprint !== sharedTargetReviewFingerprint(review) ||
        confirmed !== true) {
      throw new Error('Confirm the reviewed shared target before adding it to the catalog.');
    }
    await this.centralPreflight();
    const catalog = await this.sharedTargetCatalog();
    if (catalog.etag !== review.catalogEtag || !equal(catalog.value.storage, review.storage) || catalog.value.registry !== review.registry) {
      throw new Error('Shared catalog changed after review. Reload and review again.');
    }
    await this.verifySharedDestination(review.target);
    catalog.value.targets.push(clone(review.target));
    validateSharedTargetCatalog(catalog.value, review.storage, review.registry);
    await this.writeFile(this.libraryUrl + '/shared-deployment-targets.json', catalog.value, catalog.etag, '', 'SharedDeploymentTargets');
    this.sharedTargetReview = undefined;
  }
  public async importSharedDeploymentTarget(solutionId: string, targetId: string): Promise<SharedTargetReview> {
    const targets = await this.deploymentTargets(solutionId);
    const target = targets.filter(value => value.id === targetId)[0];
    if (!target) { throw new Error('The existing solution target is no longer registered.'); }
    const review = await this.reviewSharedDeploymentTarget(target.label, target.destination.url, target.environment);
    if (!equal(review.target.destination, target.destination)) { throw new Error('Registered destination identity changed.'); }
    return review;
  }
  public async reviewSharedTargetForSolution(stored: StoredSolution, targetId: string): Promise<TargetReview> {
    const target = (await this.sharedDeploymentTargets()).filter(value => value.id === targetId)[0];
    if (!target) { throw new Error('Select an existing shared deployment target.'); }
    await this.verifySharedDestination(target);
    const review = await this.reviewDeploymentTarget(stored, target.label, target.destination.url, target.environment);
    if (!equal(review.context.destination, target.destination)) { throw new Error('Shared destination identity changed during review.'); }
    return review;
  }
  public async forTarget(context: TargetContext): Promise<SharePointStore> {
    const record = await this.targetRegistry(context.solutionId);
    const target = record.value && record.value.targets.filter(value => value.context.id === context.id)[0];
    if (!target) { throw new Error('The deployment target is not registered in this central Manager.'); }
    assertTargetContext(target.context, context);
    const store = new SharePointStore(this.client, this.storageWebUrl, this.prefix, this.definitionsName,
      this.diagnostics, context.environment, context);
    if (!await store.connect()) { throw new Error('Central Manager storage is unavailable.'); }
    return store;
  }
  public async forInventoryTarget(context: TargetContext): Promise<SharePointStore> {
    // Connecting a registered store verifies existing metadata using reads only.
    return this.forTarget(context);
  }
  private async selectedTarget(): Promise<{ target: DeploymentTarget; registry: TargetRegistry; etag: string }> {
    if (!this.targetContext) { throw new Error('Select one verified deployment target first.'); }
    const record = await this.targetRegistry(this.targetContext.solutionId);
    const target = record.value && record.value.targets.filter(value => value.context.id === this.targetContext.id)[0];
    if (!target) { throw new Error('The selected target no longer exists.'); }
    assertTargetContext(this.targetContext, target.context);
    this.validateBindings(target.bindings); this.validateCaptures(target.captures);
    this.targetPagePaths = clone(target.pagePaths);
    return { target, registry: record.value, etag: record.etag };
  }
  private async updateTarget(change: (target: DeploymentTarget) => void): Promise<string> {
    const selected = await this.selectedTarget();
    change(selected.target);
    return this.writeFile(this.targetRegistryUrl(this.targetContext.solutionId), selected.registry, selected.etag,
      this.targetContext.solutionId, 'DeploymentTargets');
  }
  private async verifyTarget(): Promise<void> {
    const selected = await this.selectedTarget();
    if (!equal(await this.identity(this.webUrl), selected.target.context.destination)) {
      throw new Error('The deployment web/site identity changed. No target operation is authorized.');
    }
    const list = await this.request<ListRow>(this.coordinationPath() + '?$select=Description,BaseTemplate');
    const fields = await this.collection<FieldRow>(this.coordinationPath() + '/fields');
    const title = fields.filter(field => field.InternalName === 'Title')[0];
    const payload = fields.filter(field => field.InternalName === 'Payload')[0];
    if (!list || list.BaseTemplate !== 100 || list.Description.indexOf('[SPS-SIM:coordination:1]') !== 0 ||
        !title || title.TypeAsString !== 'Text' || title.EnforceUniqueValues !== true ||
        !payload || payload.TypeAsString !== 'Note' || payload.ReadOnlyField) {
      throw new Error('Destination coordination ownership, schema or unique-key protection changed.');
    }
    const environment = await this.coordinationRecord('$environment');
    if (!environment || !equal(environment.value, { identity: this.targetContext.destination, environment: this.environment })) {
      throw new Error('The destination environment/coordination record changed. Review the target again.');
    }
  }
  private coordinationPath(): string { return listPath('SPSManagerCoordination'); }
  private async coordinationRecord(key: string): Promise<{ id: number; etag: string; value: CoordinationPayload }> {
    const rows = await this.collection<{ Id: number; Payload: string; __metadata: { etag: string } }>(
      this.coordinationPath() + "/items?$filter=Title eq '" + odata(key) + "'");
    if (rows.length > 1) { throw new Error('Destination coordination keys are not unique.'); }
    return rows.length ? { id: rows[0].Id, etag: rows[0].__metadata.etag, value: JSON.parse(rows[0].Payload) } : undefined;
  }
  private async writeCoordination(key: string, value: Object): Promise<void> {
    const existing = await this.coordinationRecord(key);
    if (existing) {
      if (!equal(existing.value, value)) { throw new Error('Destination environment/resource is already owned by another Manager registry or solution.'); }
      return;
    }
    const list = await this.request<ListRow>(this.coordinationPath() + '?$select=ListItemEntityTypeFullName');
    await this.request(this.coordinationPath() + '/items', 'POST', JSON.stringify({
      __metadata: { type: list.ListItemEntityTypeFullName }, Title: key, Payload: JSON.stringify(value)
    }));
    const written = await this.coordinationRecord(key);
    if (!written || !equal(written.value, value)) { throw new Error('Destination coordination could not be verified. Inspect the partial registration before retry.'); }
  }
  private async setupCoordination(): Promise<void> {
    const marker = '[SPS-SIM:coordination:1]';
    const found = (await this.lists()).filter(list => list.Title === 'SPSManagerCoordination')[0];
    if (!found) {
      await this.request('/web/lists', 'POST', JSON.stringify({ __metadata: { type: 'SP.List' },
        Title: 'SPSManagerCoordination', Description: marker + ' Cross-registry destination ownership only',
        BaseTemplate: 100, Hidden: true, OnQuickLaunch: false }));
    } else if (found.BaseTemplate !== 100 || found.Description.indexOf(marker) !== 0) {
      throw new Error('The destination coordination list name is occupied by unrelated content.');
    }
    const fields = await this.collection<FieldRow>(this.coordinationPath() + '/fields');
    const payload = fields.filter(field => field.InternalName === 'Payload')[0];
    if (payload && (payload.TypeAsString !== 'Note' || payload.ReadOnlyField)) {
      throw new Error('Destination coordination payload schema does not match the reviewed setup.');
    }
    if (!fields.some(field => field.InternalName === 'Payload')) {
      await this.request(this.coordinationPath() + '/fields/createFieldAsXml', 'POST', JSON.stringify({
        parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
          SchemaXml: '<Field Type="Note" Name="Payload" StaticName="Payload" DisplayName="Payload" RichText="FALSE" />', Options: 8 } }));
    }
    await this.request(this.coordinationPath() + "/fields/getByInternalNameOrTitle('Title')", 'MERGE',
      JSON.stringify({ __metadata: { type: 'SP.FieldText' }, Indexed: true, EnforceUniqueValues: true }), '*');
    await this.writeCoordination('$environment', { identity: this.targetContext.destination, environment: this.environment });
  }
  public async reviewDeploymentTarget(stored: StoredSolution, label: string, url: string, environment: DeploymentEnvironment): Promise<TargetReview> {
    await this.centralPreflight();
    const registry = await this.targetRegistry(stored.definition.id);
    const legacy = !registry.value;
    if (!legacy && pendingColumnResolution(stored.definition)) {
      throw new Error('Complete and explicitly save the current target pending column operation before registering another destination.');
    }
    if (legacy && canonicalTargetUrl(url, window.location.origin) !== this.storageWebUrl) {
      throw new Error('First register the existing central web through the reviewed legacy upgrade, preserving its bindings and interrupted runs.');
    }
    if (deploymentEnvironments.indexOf(environment) < 0 || !label.trim() || label.trim().length > 120) {
      throw new Error('Provide a target label and confirmed Dev/Test/Production designation.');
    }
    if (legacy && (!this.environmentReady || environment !== this.environment)) {
      throw new Error('Confirm the existing web environment before reviewing its legacy upgrade.');
    }
    const destination = await this.identity(canonicalTargetUrl(url, window.location.origin));
    if (registry.value && registry.value.targets.some(target => target.context.destination.siteId === destination.siteId &&
        target.context.destination.webId === destination.webId)) { throw new Error('This native destination is already registered for the solution.'); }
    const context: TargetContext = { id: sha256(JSON.stringify([this.storageWebUrl, this.prefix, this.definitionsName,
      stored.definition.id, destination.siteId, destination.webId])).slice(0, 32), solutionId: stored.definition.id, label: label.trim(), environment,
      storage: await this.identity(this.storageWebUrl), destination, registry: this.prefix + '/' + this.definitionsName };
    const destinationStore = new SharePointStore(this.client, this.storageWebUrl, this.prefix, this.definitionsName,
      this.diagnostics, environment, context);
    const response = await destinationStore.request<PermissionResponse>('/web/effectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    if (!new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) })
      .hasPermission(SPPermission.manageLists)) { throw new Error('Manage Lists is required on the reviewed destination.'); }
    const destinationLists = await destinationStore.lists();
    const coordination = destinationLists.filter(list => list.Title === 'SPSManagerCoordination')[0];
    if (!coordination && destinationLists.some(list => /^\[SPS-SIM:1:/.test(list.Description || '') &&
        (!equal(destination, context.storage) || list.Description.indexOf(this.marker()) !== 0))) {
      throw new Error('The destination contains another legacy Manager registry without cross-registry coordination. Upgrade it from its owning registry before registering this destination.');
    }
    if (coordination) {
      if (coordination.BaseTemplate !== 100 || coordination.Description.indexOf('[SPS-SIM:coordination:1]') !== 0) {
        throw new Error('An unrelated list occupies the destination coordination name.');
      }
      const observed = await destinationStore.coordinationRecord('$environment');
      if (observed && !equal(observed.value, { identity: destination, environment })) {
        throw new Error('The confirmed native destination environment differs. It cannot be silently reclassified.');
      }
    }
    const review: TargetReview = { context, fingerprint: '', legacy, registryEtag: stored.etag,
      draftEtag: stored.draftEtag, bindings: legacy ? clone(stored.bindings) : [],
      captures: legacy ? clone(stored.captures || []) : [], runId: legacy ? stored.runId : '',
      lastApplied: legacy ? stored.lastApplied : '', definition: clone(stored.definition) };
    review.fingerprint = targetReviewFingerprint(review);
    this.targetRegistrationReview = clone(review);
    return review;
  }
  public async registerDeploymentTarget(stored: StoredSolution, review: TargetReview, writersPaused: boolean = false): Promise<TargetContext> {
    if (!writersPaused || !equal(this.targetRegistrationReview, review) ||
        review.fingerprint !== targetReviewFingerprint(review) || review.context.solutionId !== stored.definition.id) {
      throw new Error('Confirm the destination review and paused writers before registering a target.');
    }
    validateTargetContext(review.context);
    if (!equal(await this.identity(this.storageWebUrl), review.context.storage)) { throw new Error('Central native storage identity changed after review.'); }
    const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
    const draft = await this.readDefinition(this.draftUrl(stored.definition.id));
    if (row.__metadata.etag !== review.registryEtag || draft.etag !== review.draftEtag || !equal(draft.definition, review.definition)) {
      throw new Error('The solution, lock or legacy deployment state changed. Review target registration again.');
    }
    const registry = await this.targetRegistry(stored.definition.id);
    if (review.legacy !== !registry.value || !review.legacy && row.RunId) { throw new Error('Finish the current operation before adding a deployment target.'); }
    const destinationStore = new SharePointStore(this.client, this.storageWebUrl, this.prefix, this.definitionsName,
      this.diagnostics, review.context.environment, review.context);
    if (!equal(await destinationStore.identity(destinationStore.webUrl), review.context.destination)) { throw new Error('Destination identity changed after review.'); }
    const permission = await destinationStore.request<PermissionResponse>('/web/effectiveBasePermissions');
    const mask = permission && permission.EffectiveBasePermissions !== undefined ? permission.EffectiveBasePermissions : permission;
    if (!new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) })
      .hasPermission(SPPermission.manageLists)) { throw new Error('Manage Lists is required on the destination.'); }
    const token = newId();
    const ownsLock = !row.RunId;
    if (ownsLock) { await this.acquire(stored, token, true); }
    const locked = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
    if (locked.RunId !== (ownsLock ? token : row.RunId)) { throw new Error('The solution lock changed before target registration.'); }
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'TargetRegistration'),
      id: token, solutionId: stored.definition.id, releaseId: '', target: this.webUrl,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      targetRegistration: { context: clone(review.context), fingerprint: review.fingerprint, preservedRunId: review.runId },
      operations: [{ key: 'coordination', label: 'Verify/create minimum coordination for ' + review.context.label + ' | ' +
        review.context.destination.url + ' | ' + review.context.environment + ' and preserve ownership', status: 'Pending', error: '' },
        { key: 'registration', label: 'Persist isolated target state in the central registry', status: 'Pending', error: '' }] };
    let reportEtag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      reportEtag = await this.writeFile(this.reportUrl(token), report, reportEtag, report.solutionId, 'Run');
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
    };
    try {
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: '',
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      })); runId = run.Id;
      report.operations[0].status = 'Executing'; await persist();
      await destinationStore.setupCoordination();
      if (review.legacy) { await this.registerLegacyOwnership(destinationStore, review); }
      report.operations[0].status = 'Succeeded'; report.operations[1].status = 'Executing'; await persist();
      const beforeSave = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
      if (beforeSave.__metadata.etag !== locked.__metadata.etag || beforeSave.RunId !== locked.RunId) {
        throw new Error('The original solution changed during target setup. Native coordination may remain; review the retained journal before retry.');
      }
      const activeRegistry = await this.targetRegistry(stored.definition.id);
      const value: TargetRegistry = activeRegistry.value || { formatVersion: 1, solutionId: stored.definition.id,
        storage: review.context.storage, registry: review.context.registry, targets: [] };
      const pagePaths: { [id: string]: string } = {};
      review.definition.pages.forEach(page => { pagePaths[page.id] = pageTarget(page, review.context.destination.url); });
      value.targets.push({ context: clone(review.context), bindings: clone(review.bindings), captures: clone(review.captures),
        runId: review.legacy ? locked.RunId : '', lastApplied: review.lastApplied, groupMappings: {}, pagePaths, legacy: review.legacy,
        lastSuccessful: review.lastApplied ? { Infrastructure: review.lastApplied } : {} });
      validateTargetRegistry(value, stored.definition.id, review.context.storage, review.context.registry);
      await this.writeFile(this.targetRegistryUrl(stored.definition.id), value, activeRegistry.etag, stored.definition.id, 'DeploymentTargets');
      const after = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
      if (after.__metadata.etag !== locked.__metadata.etag) {
        throw new Error('Registration was saved but the solution changed concurrently. Reload and inspect preserved state before execution.');
      }
      report.operations[1].status = 'Succeeded'; report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      if (ownsLock) {
        if (review.legacy) {
          destinationStore.libraryUrl = this.libraryUrl; destinationStore.registryType = this.registryType;
          await destinationStore.releaseLock(stored.rowId, token);
        } else { await this.releaseLock(stored.rowId, token); }
      }
      this.targetRegistrationReview = undefined;
      return clone(review.context);
    } catch (error) {
      report.status = 'Failed'; report.finished = new Date().toISOString(); report.error = message(error);
      report.operations.forEach(operation => {
        if (operation.status === 'Executing') { operation.status = 'Uncertain'; operation.error = report.error; } else if (operation.status === 'Pending') { operation.status = 'Skipped'; }
      });
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Target-registration journal could not be saved.', journalError);
      }
      throw new Error('Target registration is incomplete; destination coordination may already exist. Inspect central journal ' +
        token + ' and preserved lock ' + (ownsLock ? token : row.RunId) + '. ' + report.error);
    }
  }
  private async registerLegacyOwnership(destinationStore: SharePointStore, review: TargetReview): Promise<void> {
    for (const binding of review.bindings) {
      const claim = await this.existingClaim(binding.listId);
      if (!claim || claim.solutionId !== review.context.solutionId || claim.resourceId !== binding.resourceId) {
        throw new Error('Legacy ownership is incomplete. Repair verified ownership in single-target mode before upgrading.');
      }
      await destinationStore.writeCoordination('list:' + byId(binding.listId).toLowerCase(), destinationStore.coordinationOwner(claim));
    }
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(this.libraryUrl) + "')/files?$select=Name");
    for (const file of files.filter(candidate => /^page-ownership-.*\.json$/.test(candidate.Name))) {
      const claim = await this.centralRequest<PageOwnershipClaim>(filePath(this.libraryUrl + '/' + file.Name) + '/$value');
      if (claim.solutionId === review.context.solutionId) {
        await destinationStore.writeCoordination('page:' + pageFingerprint(claim.url.toLowerCase()), destinationStore.coordinationOwner(claim));
      }
    }
    for (const file of files.filter(candidate => /^private-folder-ownership-[a-f0-9]{64}\.json$/.test(candidate.Name))) {
      const claim = await this.centralRequest<SecurityFolderClaim>(filePath(this.libraryUrl + '/' + file.Name) + '/$value');
      if (claim.solutionId === review.context.solutionId) {
        if (typeof claim.url !== 'string' || claim.url.charAt(0) !== '/' || /[?#%\\]/.test(claim.url) ||
            typeof claim.folderId !== 'string' || !claim.folderId || typeof claim.resourceId !== 'string' || !claim.resourceId ||
            !claim.owner || typeof claim.owner.Id !== 'number' || claim.owner.Id <= 0 ||
            Math.floor(claim.owner.Id) !== claim.owner.Id || [1, 4, 8].indexOf(claim.owner.PrincipalType) < 0 ||
            typeof claim.owner.Title !== 'string' || !claim.owner.Title ||
            !claim.nativePath || !/^\/web\/lists\(guid'[a-f0-9-]{36}'\)\/items\([1-9][0-9]*\)$/i.test(claim.nativePath)) {
          throw new Error('Legacy private folder ownership is incomplete. Investigate its native identity before upgrading destinations.');
        }
        const key = sha256(this.webUrl.toLowerCase() + ':' + claim.url.toLowerCase());
        if (file.Name !== 'private-folder-ownership-' + key + '.json') { throw new Error('Legacy private folder ownership URL identity changed.'); }
        await destinationStore.writeCoordination('private-folder:' + key, destinationStore.coordinationOwner(claim));
      }
    }
    for (const file of files.filter(candidate => /^ownership-[a-f0-9-]+\.json$/i.test(candidate.Name))) {
      const claim = await this.centralRequest<OwnershipClaim>(filePath(this.libraryUrl + '/' + file.Name) + '/$value');
      if (claim.solutionId === review.context.solutionId) {
        byId(claim.listId);
        await destinationStore.writeCoordination('list:' + claim.listId.toLowerCase(), destinationStore.coordinationOwner(claim));
      }
    }
  }

  private permissionWord(value: string | number): number {
    const validType = typeof value === 'number' || typeof value === 'string' && /^-?\d+$/.test(value);
    const parsed = Number(value);
    if (!validType || !isFinite(parsed) || Math.floor(parsed) !== parsed || parsed < -2147483648 || parsed > 4294967295) {
      throw new Error('Unable to read effective permissions from SharePoint for ' + this.webUrl + '. Expected valid Low and High permission mask values.');
    }
    return parsed;
  }

  private async preflight(): Promise<void> {
    if (this.targetContext) { await this.verifyTarget(); await this.centralPreflight(); }
    this.progress('permissions');
    const response = await this.request<PermissionResponse>('/web/effectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
    const canManageLists = permissions.hasPermission(SPPermission.manageLists);
    this.logDiagnostic('Permission preflight for ' + this.webUrl + ': Manage Lists=' + canManageLists + '.');
    if (!canManageLists) {
      throw new Error('The current user needs Manage Lists permission on the target web. No elevation is performed. Target: ' + this.webUrl);
    }
  }

  public async initialize(): Promise<void> {
    await this.centralPreflight();
    if (this.definitionsName.toLowerCase() === (this.prefix + 'Documents').toLowerCase()) {
      throw new Error('The definitions library name conflicts with the dedicated Documents library. Existing storage must be migrated by an administrator before enabling documents.');
    }
    if (this.definitionsName.toLowerCase() === (this.prefix + 'PowerPlatformArtifacts').toLowerCase()) {
      throw new Error('Definitions and Power Platform artifact libraries must have distinct names.');
    }
    const containers = [
      { title: this.prefix + 'PowerPlatformArtifacts', template: 101, fields: [] },
      { title: this.prefix + 'Solutions', template: 100, fields: [
        ['SolutionId', 'Text'], ['Abbreviation', 'Text'], ['Owner', 'Text'], ['Lifecycle', 'Text'],
        ['CurrentRelease', 'Text'], ['LastApplied', 'Text'], ['Bindings', 'Note'], ['RunId', 'Text']
      ] },
      { title: this.definitionsName, template: 101, fields: [
        ['SolutionId', 'Text'], ['ResourceId', 'Text'], ['ResourceType', 'Text'], ['ReleaseId', 'Text'], ['SchemaFormat', 'Number']
      ] },
      { title: this.prefix + 'Runs', template: 100, fields: [
        ['SolutionId', 'Text'], ['ReleaseId', 'Text'], ['Status', 'Text'], ['TargetWeb', 'Text'], ['ReportUrl', 'Text']
      ] },
      { title: this.prefix + 'Documents', template: 101, fields: [
        ['SolutionId', 'Text'], ['DocumentId', 'Text'], ['ContentId', 'Text'], ['Sha256', 'Text'], ['OriginalName', 'Text'],
        ['ReporterPublication', 'Note']
      ] }
    ];
    for (const container of containers) {
      const found = (await this.centralLists()).filter(list => list.Title === container.title)[0];
      if (found && (found.Description.indexOf(this.marker()) !== 0 || found.BaseTemplate !== container.template)) {
        throw new Error('Cannot adopt unrelated storage container ' + container.title);
      }
      if (!found) {
        await this.centralRequest(listPath(container.title).replace(/\/getByTitle.*$/, ''), 'POST', JSON.stringify({
          __metadata: { type: 'SP.List' }, Title: container.title, Description: this.marker() + ' Solution Infrastructure storage',
          BaseTemplate: container.template, ContentTypesEnabled: false, EnableVersioning: true, OnQuickLaunch: false
        }));
      }
      const path = listPath(container.title);
      await this.centralRequest(path, 'MERGE', JSON.stringify({ __metadata: { type: 'SP.List' }, EnableVersioning: true, OnQuickLaunch: false }), '*');
      const existing = await this.centralCollection<FieldRow>(path + '/fields');
      for (const pair of container.fields) {
        const matches = existing.filter(value => storageFieldMatches(value, pair[0]));
        if (matches.length > 1) { throw new Error('Ambiguous storage field: ' + container.title + '/' + pair[0]); }
        const field = matches[0];
        if (field && field.TypeAsString !== pair[1]) { throw new Error('Storage field type mismatch: ' + container.title + '/' + pair[0]); }
        if (!field) {
          await this.centralRequest(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
            parameters: {
              __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
              SchemaXml: '<Field Type="' + pair[1] + '" Name="' + pair[0] + '" StaticName="' + pair[0] + '" DisplayName="' + pair[0] + '"' +
                (pair[1] === 'Note' ? ' RichText="FALSE" AppendOnly="FALSE"' : '') + ' />',
              Options: 8
            }
          }));
        }
      }
      if (container.title === this.prefix + 'Documents') {
        const repaired = await this.centralCollection<FieldRow>(path + '/fields');
        storageFieldProperties(repaired, container.fields.map(pair => pair[0]), true);
        const publication = repaired.filter(field => storageFieldMatches(field, 'ReporterPublication'))[0];
        if (publication.RichText !== false || publication.AppendOnly !== false) {
          throw new Error('Documents storage ReporterPublication must be writable plain-text multiline storage without append-only history. ' +
            'Existing content and permissions were preserved; ask an administrator to inspect this field before retrying Initialize/repair.');
        }
      }
      if (container.fields.some(pair => pair[0] === 'SolutionId')) {
        await this.centralRequest(path + "/fields/getByInternalNameOrTitle('SolutionId')", 'MERGE', JSON.stringify({
          __metadata: { type: 'SP.FieldText' }, Indexed: true, EnforceUniqueValues: container.template === 100 && container.title === this.prefix + 'Solutions'
        }), '*');
      }
    }
    if (!await this.connect()) { throw new Error('Initialization did not create all required storage.'); }
    this.logDiagnostic('Manager storage initialized at ' + this.webUrl);
  }

  private registryPath(rowId?: number): string {
    return listPath(this.prefix + 'Solutions') + '/items' + (rowId ? '(' + rowId + ')' : '');
  }
  private draftUrl(solutionId: string): string { return this.libraryUrl + '/' + solutionId + '-draft.json'; }
  private resourceDraftUrl(solutionId: string, resourceId: string): string {
    const name = 'resource-' + solutionId + '-' + resourceId + '-draft.json';
    if (name.length > 128) { throw new Error('Combined solution/resource IDs are too long for a portable resource filename (128 characters maximum).'); }
    return this.libraryUrl + '/' + name;
  }
  private releaseUrl(solutionId: string, releaseId: string): string { return this.libraryUrl + '/' + solutionId + '-release-' + releaseId + '.json'; }
  private reportUrl(runId: string): string { return this.libraryUrl + '/run-' + runId + '.json'; }
  private captureUrl(solutionId: string): string {
    return this.libraryUrl + '/capture-' + solutionId + (this.targetContext ? '-' + this.targetContext.id : '') + '.json';
  }
  private validateCaptures(captures: CaptureRegistration[]): void {
    if (!Array.isArray(captures) || captures.length > 50) { throw new Error('Invalid environment-local capture registrations.'); }
    captures.forEach((capture, index) => {
      if (!capture || capture.target !== this.webUrl || typeof capture.sourceFingerprint !== 'string' ||
          !/^[a-f0-9]{64}$/.test(capture.sourceFingerprint) || !capture.binding ||
          capture.resourceId !== capture.binding.resourceId || capture.listId !== capture.binding.listId ||
          captures.slice(0, index).some(value => value.resourceId === capture.resourceId || value.listId.toLowerCase() === capture.listId.toLowerCase())) {
        throw new Error('Invalid or conflicting environment-local capture identity.');
      }
      this.validateBindings([capture.binding]);
      if (capture.original) {
        this.validateBindings([capture.original]);
        if (capture.original.resourceId !== capture.resourceId || capture.original.listId.toLowerCase() !== capture.listId.toLowerCase()) {
          throw new Error('Recapture cannot replace the native list/library identity of an existing resource.');
        }
      }
    });
  }
  private async writeCaptures(stored: Pick<StoredSolution, 'definition' | 'captureEtag' | 'captures'>, captures: CaptureRegistration[]): Promise<void> {
    this.validateCaptures(captures);
    if (this.targetContext) {
      await this.updateTarget(target => { target.captures = clone(captures); });
      stored.captures = clone(captures);
      return;
    }
    if (!captures.length && !stored.captureEtag) { return; }
    stored.captureEtag = await this.writeFile(this.captureUrl(stored.definition.id),
      { solutionId: stored.definition.id, target: this.webUrl, captures }, stored.captureEtag || '',
      stored.definition.id, 'CaptureRegistrations');
    stored.captures = clone(captures);
  }
  private auditName(solutionId: string, releaseId: string): string { return 'audit-' + solutionId + '-' + releaseId + '.json'; }
  private runMetadata(stored: StoredSolution, source: 'draft' | 'snapshot', operationKind: string):
    { source: 'draft' | 'snapshot'; sourceVersion: string; componentVersion: string; operationKind: string; environment?: DeploymentEnvironment; targetContext?: TargetContext } {
    return { source, sourceVersion: source === 'draft' ? stored.draftVersion : stored.currentReleaseVersion,
      componentVersion: packageSolutionConfig.solution.version, operationKind,
      ...(this.targetContext ? { targetContext: clone(this.targetContext) } : {}),
      ...(this.environmentReady && this.environment ? { environment: this.environment } : {}) };
  }

  private async writeFile(url: string, data: Object, etag: string, solutionId: string, resourceType: string, releaseId: string = '', resourceId: string = ''): Promise<string> {
    const body = JSON.stringify(data, undefined, 2);
    if (body.length > 5000000) { throw new Error('Definition/report exceeds the 5 MB storage limit.'); }
    if (etag) {
      await this.centralRequest(filePath(url) + '/$value', 'PUT', body, etag);
    } else {
      const filename = url.slice(url.lastIndexOf('/') + 1);
      await this.centralRequest("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files/add(url='" + odata(filename) + "',overwrite=false)", 'POST', body);
    }
    const file = await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag,ListItemAllFields/Id&$expand=ListItemAllFields');
    const library = await this.centralRequest<ListRow>(listPath(this.definitionsName) + '?$select=ListItemEntityTypeFullName');
    await this.centralRequest(listPath(this.definitionsName) + '/items(' + file.ListItemAllFields.Id + ')', 'MERGE', JSON.stringify({
      __metadata: { type: library.ListItemEntityTypeFullName }, SolutionId: solutionId, ResourceId: resourceId || solutionId,
      ResourceType: resourceType, ReleaseId: releaseId, SchemaFormat: 1
    }), '*');
    const savedEtag = (await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag')).ETag;
    const report = data as RunReport;
    if (this.targetContext && resourceType === 'Run' && report.status === 'Succeeded' && !!report.releaseId &&
        deploymentKinds.indexOf(report.operationKind) >= 0) {
      await this.updateTarget(target => {
        target.lastSuccessful = target.lastSuccessful || {};
        target.lastSuccessful[report.operationKind] = report.releaseId;
      });
    }
    return savedEtag;
  }

  private async readDefinition(url: string): Promise<{ definition: SolutionDefinition; etag: string; version?: string }> {
    const before = await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag,UIVersionLabel');
    const definition = parseSolution(JSON.stringify(await this.centralRequest<SolutionDefinition>(filePath(url) + '/$value')));
    const after = await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag,UIVersionLabel');
    if (before.ETag !== after.ETag) { throw new Error('Definition changed while reading. Reload before continuing.'); }
    if (after.UIVersionLabel !== undefined && (typeof after.UIVersionLabel !== 'string' || !/^\d+\.\d+$/.test(after.UIVersionLabel))) {
      throw new Error('SharePoint returned an invalid native design version. Reload and inspect definition-library versioning.');
    }
    return { definition, etag: after.ETag, version: after.UIVersionLabel };
  }
  private async readDraft(solutionId: string): Promise<{ definition: SolutionDefinition; etag: string; version?: string }> {
    const draft = await this.readDefinition(this.draftUrl(solutionId));
    if (!this.targetContext) { return draft; }
    const selected = await this.selectedTarget();
    if (selected.target.executionDraft) {
      if (selected.target.baseDraftEtag !== draft.etag) { throw new Error('Shared draft changed during a retained target operation. Inspect recovery before continuing.'); }
      draft.definition = clone(selected.target.executionDraft);
    }
    return draft;
  }
  private async writeExecutionDraft(stored: StoredSolution, definition: SolutionDefinition, token: string): Promise<string> {
    if (!this.targetContext) { return this.writeFile(this.draftUrl(definition.id), definition, stored.draftEtag, definition.id, 'Draft'); }
    await this.lockedRow(stored.rowId, token);
    await this.updateTarget(target => {
      target.executionDraft = clone(definition); target.baseDraftEtag = stored.centralDraftEtag || stored.draftEtag;
      definition.pages.forEach(page => { target.pagePaths[page.id] = this.destinationPage(page); });
    });
    return stored.draftEtag;
  }

  public async listSolutions(): Promise<{ Id: number; Title: string; SolutionId: string }[]> {
    return this.centralCollection<{ Id: number; Title: string; SolutionId: string }>(this.registryPath() + '?$select=Id,Title,SolutionId&$orderby=Title');
  }

  public async load(rowId: number): Promise<StoredSolution> {
    const row = await this.centralRequest<RegistryRow>(this.registryPath(rowId));
    const draft = await this.readDefinition(this.draftUrl(row.SolutionId));
    if (draft.definition.id !== row.SolutionId) { throw new Error('Registry and definition solution IDs disagree.'); }
    const selected = this.targetContext ? await this.selectedTarget() : undefined;
    if (selected && row.SolutionId !== this.targetContext.solutionId) { throw new Error('Select a target for this solution, not another solution.'); }
    const bindings: Binding[] = selected ? clone(selected.target.bindings) : JSON.parse(row.Bindings || '[]');
    this.validateBindings(bindings);
    const resourceEtags: { [filename: string]: string } = {};
    const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files?$select=Name,ETag");
    files.filter(file => file.Name.indexOf('resource-' + row.SolutionId + '-') === 0).forEach(file => resourceEtags[file.Name] = file.ETag);
    const captureFile = files.filter(file => file.Name === 'capture-' + row.SolutionId + '.json')[0];
    let captures: CaptureRegistration[] = [];
    if (selected) { captures = clone(selected.target.captures); } else if (captureFile) {
      const value = await this.centralRequest<{ solutionId: string; target: string; captures: CaptureRegistration[] }>(filePath(this.captureUrl(row.SolutionId)) + '/$value');
      const after = await this.centralRequest<FileRow>(filePath(this.captureUrl(row.SolutionId)) + '?$select=ETag');
      if (!value || value.solutionId !== row.SolutionId || value.target !== this.webUrl || after.ETag !== captureFile.ETag) {
        throw new Error('Environment-local capture registrations changed or have the wrong identity. Reload and inspect Manager storage.');
      }
      this.validateCaptures(value.captures); captures = value.captures;
    }
    let currentReleaseVersion: string;
    const auditName = this.auditName(row.SolutionId, row.CurrentRelease);
    if (row.CurrentRelease && files.some(file => file.Name === auditName)) {
      const audit = await this.centralRequest<SnapshotAudit>(filePath(this.libraryUrl + '/' + auditName) + '/$value');
      if (audit.solutionId !== row.SolutionId || audit.releaseId !== row.CurrentRelease ||
        typeof audit.sourceVersion !== 'string' || !/^\d+\.\d+$/.test(audit.sourceVersion)) {
        throw new Error('Snapshot audit identity/version is invalid. Inspect Manager storage before continuing.');
      }
      currentReleaseVersion = audit.sourceVersion;
    }
    if (selected && selected.target.executionDraft && selected.target.baseDraftEtag !== draft.etag) {
      throw new Error('The shared design changed while this target has a retained execution draft. Inspect its run history before continuing.');
    }
    return { rowId, etag: row.__metadata.etag,
      definition: selected && selected.target.executionDraft ? clone(selected.target.executionDraft) : draft.definition, draftEtag: draft.etag,
      ...(selected ? { targetContext: clone(this.targetContext), targetEtag: selected.etag, centralDraftEtag: draft.etag,
        groupMappings: clone(selected.target.groupMappings), targetExecutionDraft: !!selected.target.executionDraft } : {}),
      draftVersion: draft.version, currentReleaseVersion,
      bindings, captures, captureEtag: selected ? undefined : captureFile && captureFile.ETag,
      currentRelease: row.CurrentRelease || '', lastApplied: selected ? selected.target.lastApplied : row.LastApplied || '',
      runId: row.RunId || '', resourceEtags };
  }

  private validateBindings(bindings: Binding[]): void {
    this.validateBindingSize(bindings);
    bindings.forEach(binding => {
      byId(binding.listId);
      if (!binding.resourceId || !binding.fields || !binding.views) { throw new Error('Invalid resource ownership record.'); }
      Object.keys(binding.fields).forEach(key => byId(binding.fields[key].id));
      Object.keys(binding.views).forEach(key => byId(binding.views[key].id));
    });
    bindings.forEach((binding, index) => {
      const conflict = bindings.slice(0, index).filter(other =>
        other.resourceId === binding.resourceId || other.listId.toLowerCase() === binding.listId.toLowerCase())[0];
      if (conflict) {
        throw new Error('Duplicate resource ownership records: resource IDs "' + String(conflict.resourceId).slice(0, 120) +
          '" and "' + String(binding.resourceId).slice(0, 120) + '" conflict (list/library GUIDs ' + conflict.listId + ' and ' + binding.listId +
          '). Refresh the solution and inspect its ownership registry and run history. Do not delete lists or ownership files to bypass this check.');
      }
    });
  }

  private validateBindingSize(bindings: Binding[]): void {
    if (!Array.isArray(bindings)) { throw new Error('Invalid ownership registry.'); }
    if (JSON.stringify(bindings).length > 60000) {
      throw new Error('The ownership registry exceeds its 60,000-character storage limit. Reduce the solution scope before applying; no ownership records have been discarded.');
    }
  }

  private async mergeRow(rowId: number, etag: string, properties: Object): Promise<void> {
    await this.centralRequest(this.registryPath(rowId), 'MERGE', JSON.stringify({
      __metadata: { type: this.registryType }, ...properties
    }), etag);
  }

  private async acquire(stored: StoredSolution, token: string, resolvingColumn: boolean = false): Promise<void> {
    await this.assertStoredTarget(stored);
    if (this.targetContext) {
      const registry = await this.targetRegistry(stored.definition.id);
      const pending = registry.value.targets.filter(target => target.context.id !== this.targetContext.id &&
        target.executionDraft && pendingColumnResolution(target.executionDraft))[0];
      if (pending) {
        throw new Error('Complete the retained column operation on ' + pending.context.label + ' (' +
          pending.context.destination.url + ') before modifying this solution from another target.');
      }
    }
    if (pendingColumnResolution(stored.definition) && !resolvingColumn) { throw new Error('Complete the pending column replacement or recreation before starting another operation.'); }
    const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
    if (row.RunId || row.__metadata.etag !== stored.etag) { throw new Error('Solution is locked or changed by another editor. Reload first.'); }
    if (this.targetContext) {
      await this.writeFile(this.libraryUrl + '/lease-' + token + '.json',
        { token, solutionId: stored.definition.id, targetContext: clone(this.targetContext) }, '',
        stored.definition.id, 'TargetLease');
    }
    await this.mergeRow(stored.rowId, stored.etag, { RunId: token });
    if (this.targetContext) {
      await this.updateTarget(target => { target.runId = token; });
    }
  }
  private async enterApplyOperation(stored: StoredSolution, token: string, lease?: ApplyLease, resolvingColumn: boolean = false): Promise<void> {
    if (!lease) { await this.acquire(stored, token, resolvingColumn); return; }
    if (lease !== this.applyLease || token !== lease.token || !equal(stored.definition, lease.expectedDefinition) ||
        (this.targetContext ? lease.targetFingerprint !== targetFingerprint(this.targetContext) : !!lease.targetFingerprint)) {
      throw new Error('The nested operation no longer matches the approved Apply execution state.');
    }
    await this.lockedRow(stored.rowId, token);
  }

  private async lockedRow(rowId: number, token: string): Promise<RegistryRow> {
    const row = await this.centralRequest<RegistryRow>(this.registryPath(rowId));
    if (row.RunId !== token) { throw new Error('Execution lock was lost. Stop and inspect the run history.'); }
    if (!this.targetContext && this.connectedToStorage && (await this.deploymentTargets(row.SolutionId)).length) {
      throw new Error('Select the owning destination before inspecting or releasing its retained lock.');
    }
    if (this.targetContext && (await this.selectedTarget()).target.runId !== token) {
      const owner = await this.centralRequest<{ token: string; solutionId: string; targetContext: TargetContext }>(
        filePath(this.libraryUrl + '/lease-' + token + '.json') + '/$value');
      if (!owner || owner.token !== token || owner.solutionId !== row.SolutionId) {
        throw new Error('Immutable lock ownership is unavailable; this may be another deployment target. No lock was released.');
      }
      assertTargetContext(this.targetContext, owner.targetContext);
    }
    return row;
  }

  private async releaseLock(rowId: number, token: string, properties: Object = {}): Promise<void> {
    const row = await this.lockedRow(rowId, token);
    if (this.targetContext) {
      const values = properties as { LastApplied?: string };
      const centralProperties = { ...properties }; delete (centralProperties as { LastApplied?: string }).LastApplied;
      await this.mergeRow(rowId, row.__metadata.etag, { ...centralProperties, RunId: '' });
      await this.updateTarget(target => {
        target.runId = '';
        if (values.LastApplied !== undefined) { target.lastApplied = values.LastApplied; }
      });
      return;
    }
    await this.mergeRow(rowId, row.__metadata.etag, { ...properties, RunId: '' });
  }

  private async assertStoredTarget(stored: StoredSolution): Promise<void> {
    if (this.targetContext) {
      assertTargetContext(this.targetContext, stored.targetContext);
      const selected = await this.selectedTarget();
      if (stored.targetEtag !== selected.etag) { throw new Error('Target mappings or recovery state changed. Reload and review again.'); }
    } else if (stored.targetContext || this.connectedToStorage && (await this.deploymentTargets(stored.definition.id)).length) {
      throw new Error('Select one registered destination before modifying this solution.');
    }
  }

  private async bindingsForRow(row: { SolutionId: string; Bindings: string }): Promise<Binding[]> {
    if (this.targetContext) {
      const registry = await this.targetRegistry(row.SolutionId);
      if (registry.value) {
        const target = registry.value.targets.filter(value => equal(value.context.destination, this.targetContext.destination))[0];
        const targetBindings = target ? clone(target.bindings) : [];
        this.validateBindings(targetBindings);
        return targetBindings;
      }
      if (this.webUrl !== this.storageWebUrl) { return []; }
    }
    const bindings: Binding[] = JSON.parse(row.Bindings || '[]'); this.validateBindings(bindings);
    return bindings;
  }

  public async isNamingLocked(stored: StoredSolution): Promise<boolean> {
    const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
    if (row.SolutionId !== stored.definition.id) { throw new Error('Cannot verify naming for a different solution. Reload the selected solution.'); }
    if (row.RunId) { return true; }
    const registry = await this.targetRegistry(stored.definition.id);
    if (registry.value && registry.value.targets.some(target => !!target.runId || !!target.executionDraft)) { return true; }
    if (!registry.value && (typeof row.Bindings !== 'string' || !row.Bindings.trim())) {
      throw new Error('The saved list/library registrations could not be verified. Naming remains locked.');
    }
    const legacy: Binding[] = registry.value ? [] : JSON.parse(row.Bindings || '[]');
    this.validateBindings(legacy);
    const scopes: { url: string; bindings: Binding[]; context?: TargetContext }[] = registry.value ? registry.value.targets.map(target => ({
      url: target.context.destination.url, bindings: target.bindings, context: target.context
    })) : [{ url: this.storageWebUrl, bindings: legacy }];
    const hasAssets = solutionAssets(stored.definition).length > 0;
    for (const scope of scopes) {
      this.validateBindings(scope.bindings);
      if (!scope.bindings.length && !hasAssets) { continue; }
      if (scope.context && !equal(await this.identity(scope.url), scope.context.destination)) {
        throw new Error('A destination identity changed. Naming remains locked until the deployment targets are reviewed.');
      }
      if (hasAssets) {
        const folder = solutionAssetFolder(stored.definition, scope.url);
        const root = folder.slice(0, folder.lastIndexOf('/'));
        const folders = await this.transportRequest<Collection<{ ServerRelativeUrl: string }>>(scope.url,
          "/web/getFolderByServerRelativeUrl('" + odata(root) + "')/folders?$select=ServerRelativeUrl");
        if (!folders || !Array.isArray(folders.results) || folders.__next) {
          throw new Error('Solution asset folder availability could not be verified. Naming remains locked.');
        }
        if (folders.results.some(value => value.ServerRelativeUrl.toLowerCase() === folder.toLowerCase())) { return true; }
      }
      for (let offset = 0; offset < scope.bindings.length; offset += 20) {
        const batch = scope.bindings.slice(offset, offset + 20);
        const filter = batch.map(binding => "Id eq guid'" + byId(binding.listId) + "'").join(' or ');
        const lists = await this.transportRequest<Collection<{ Id: string }>>(scope.url, '/web/lists?$select=Id&$filter=' + filter + '&$top=1');
        if (!lists || !Array.isArray(lists.results) || lists.results.some(list =>
          !batch.some(binding => byId(binding.listId).toLowerCase() === byId(list.Id).toLowerCase())) || !lists.results.length && lists.__next) {
          throw new Error('The destination did not return verifiable list identities. Naming remains locked.');
        }
        if (lists.results.length) { return true; }
      }
      // List enumeration may be security-trimmed; missing entries alone do not prove deletion.
      const user = await this.transportRequest<{ IsSiteAdmin: boolean }>(scope.url, '/web/currentuser?$select=IsSiteAdmin');
      if (!user || user.IsSiteAdmin !== true) {
        throw new Error('Ask a site collection administrator to refresh this solution and verify deletion of its previously registered lists, libraries and associated assets folder.');
      }
    }
    return false;
  }

  public async save(definition: SolutionDefinition, stored?: StoredSolution, uploads: DocumentContent[] = [], captures?: CaptureRegistration[],
    platformUploads: PowerPlatformContent[] = [], resetOnImport: boolean = false, preserveLocalOnImport: boolean = false): Promise<StoredSolution> {
    if (this.targetContext && definition.id !== this.targetContext.solutionId) {
      throw new Error('Create or select the central solution before configuring its deployment target. A target-bound session cannot write another solution.');
    }
    this.progress('save', definition.name);
    const pendingCaptures = captures === undefined ? stored && stored.captures || [] : captures;
    this.validateCaptures(pendingCaptures);
    if (pendingCaptures.some(value => !definition.resources.some(resource => resource.id === value.resourceId))) {
      throw new Error('Clear capture registrations for removed resources before saving.');
    }
    validateSolution(definition);
    platformUploads.forEach((upload, index) => {
      if (!(definition.powerPlatform || []).some(artifact => equal(artifact, upload.artifact)) ||
        platformUploads.slice(0, index).some(other => other.artifact.id === upload.artifact.id)) {
        throw new Error('Power Platform uploads must exactly match distinct artifact associations.');
      }
      verifyPowerPlatformContent(upload);
    });
    for (const upload of platformUploads) { await verifyPowerPlatformInventory(upload); }
    for (const artifact of definition.powerPlatform || []) {
      if (!platformUploads.some(content => content.artifact.id === artifact.id)) { await this.powerPlatformContent(artifact); }
    }
    if (stored && (definition.naming !== stored.definition.naming ||
        definition.abbreviation !== stored.definition.abbreviation) && await this.isNamingLocked(stored)) {
      throw new Error('Solution naming cannot change while its deployed lists, libraries or associated asset folder remain. Remove them from every deployment target, then refresh to verify.');
    }
    if (pendingColumnResolution(definition) || stored && pendingColumnResolution(stored.definition)) {
      throw new Error('Complete the saved column replacement through its reviewed Compare / Apply resolution before saving, restoring or importing another design.');
    }
    if (stored && stored.definition.pageFolderLocked &&
      (definition.pageFolder !== stored.definition.pageFolder || definition.pageFolderLocked !== true)) {
      throw new Error('The solution page folder is fixed after creation. Restore or import without changing its folder.');
    }
    if (uploads.length > (definition.documents || []).length || uploads.some((upload, index) => uploads.some((other, otherIndex) =>
        index !== otherIndex && other.document.id === upload.document.id))) { throw new Error('Invalid document upload set.'); }
    uploads.forEach(upload => {
      const expected = (definition.documents || []).filter(document => document.id === upload.document.id)[0];
      if (!expected || !equal(expected, upload.document)) { throw new Error('Document upload does not match the solution manifest.'); }
      verifyDocumentContent(upload.document, upload.bytes);
    });
    if (uploads.length) { await this.documentProperties(true); }
    if (!stored || !equal(definition.documents, stored.definition.documents)) {
      for (const document of definition.documents || []) {
        const previous = stored && (stored.definition.documents || []).filter(value => value.id === document.id)[0];
        if (!uploads.some(upload => upload.document.id === document.id) && (!previous || !equal(previous, document))) {
          await this.documentMetadata(definition.id, document);
        }
      }
    }
    definition.resources.forEach(resource => this.resourceDraftUrl(definition.id, resource.id));
    const draft = clone(definition);
    draft.releaseId = '';
    const assets = solutionAssets(draft);
    const previousAssets = stored ? solutionAssets(stored.definition) : [];
    const prepareAssetFolder = assets.some(asset => !previousAssets.some(previous => previous.id === asset.id) ||
      uploads.some(upload => upload.document.id === asset.id));
    if (prepareAssetFolder) {
      if (stored) { await this.assertStoredTarget(stored); }
      await this.preflight(); await this.checkEnvironment(true);
    }
    const mirrors = async (): Promise<void> => {
      for (const resource of draft.resources) {
        const url = this.resourceDraftUrl(draft.id, resource.id);
        const filename = url.slice(url.lastIndexOf('/') + 1);
        const previous = stored && stored.definition.resources.filter(value => value.id === resource.id)[0];
        if (previous && equal(previous, resource) && stored.resourceEtags && stored.resourceEtags[filename]) { continue; }
        await this.writeFile(url, resource, stored && stored.resourceEtags ? stored.resourceEtags[filename] : '', draft.id, 'ResourceDraft', '', resource.id);
      }
    };
    if (!stored) {
      const row = await this.centralRequest<RegistryRow>(this.registryPath(), 'POST', JSON.stringify({
        __metadata: { type: this.registryType }, Title: draft.name, SolutionId: draft.id, Abbreviation: draft.abbreviation,
        Owner: draft.owner, Lifecycle: draft.lifecycle, Bindings: '[]', RunId: 'initializing'
      }));
      try {
        if (prepareAssetFolder) { await this.ensureSolutionAssetFolder(draft); }
        for (const upload of uploads) { await this.writeDocument(draft.id, upload); }
        for (const upload of platformUploads) { await this.writePowerPlatformContent(upload); }
        await this.writeFile(this.draftUrl(draft.id), draft, '', draft.id, 'Draft');
        await mirrors();
        await this.writeCaptures({ definition: draft }, pendingCaptures);
        if (resetOnImport) { return await this.resetImportedConfiguration(await this.load(row.Id), 'initializing'); }
        const created = await this.centralRequest<RegistryRow>(this.registryPath(row.Id));
        await this.mergeRow(row.Id, created.__metadata.etag, { RunId: '' });
      } catch (error) {
        console.error('[SolutionInfrastructure] Draft creation failed; registry row ' + row.Id + ' requires inspection.', error);
        throw error;
      }
      return this.load(row.Id);
    }
    if (definition.id !== stored.definition.id) { throw new Error('A saved solution ID cannot be changed. Import as a separate solution instead.'); }
    const token = newId();
    await this.acquire(stored, token);
    try {
      if (resetOnImport) {
        const registry = await this.targetRegistry(draft.id);
        if (registry.value && registry.value.targets.some(target => target.runId && target.runId !== token || !!target.executionDraft)) {
          throw new Error('Recover all retained destination work before importing another design.');
        }
      }
      if (prepareAssetFolder) { await this.ensureSolutionAssetFolder(draft); }
      for (const upload of uploads) { await this.writeDocument(draft.id, upload); }
      for (const upload of platformUploads) { await this.writePowerPlatformContent(upload); }
      await mirrors();
      await this.writeFile(this.draftUrl(draft.id), draft, stored.centralDraftEtag || stored.draftEtag, draft.id, 'Draft');
      if (this.targetContext) {
        await this.updateTarget(target => {
          delete target.executionDraft; delete target.baseDraftEtag;
          draft.pages.forEach(page => {
            if (!target.pagePaths[page.id] || page.sourceWeb === this.webUrl) { target.pagePaths[page.id] = pageTarget(page, this.webUrl); }
          });
        });
      }
      await this.writeCaptures(stored, pendingCaptures);
      if (resetOnImport) {
        const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
        if (row.RunId !== token) { throw new Error('Import lock ownership changed. Inspect recovery before continuing.'); }
        await this.mergeRow(stored.rowId, row.__metadata.etag, { Title: draft.name, Abbreviation: draft.abbreviation, Owner: draft.owner, Lifecycle: draft.lifecycle });
        return await this.resetImportedConfiguration(stored, token, preserveLocalOnImport);
      }
      await this.releaseLock(stored.rowId, token, { Title: draft.name, Abbreviation: draft.abbreviation, Owner: draft.owner, Lifecycle: draft.lifecycle });
    } catch (error) {
      console.error('[SolutionInfrastructure] Save failed; recover lock ' + token + ' after inspecting the draft.', error);
      throw error;
    }
    return this.load(stored.rowId);
  }

  public makerStorage(stored: StoredSolution): MakerStorage {
    const solutionId = stored.definition.id;
    if (!this.makerStores[solutionId]) {
      this.makerStores[solutionId] = new MakerStorage(this.makerTransport, this.webUrl, this.prefix, solutionId, async () => {
        const latest = await this.load(stored.rowId);
        if (latest.definition.id !== solutionId || latest.runId) { throw new Error('Solution identity changed or an execution is active. Reload before reviewing Maker metadata.'); }
        return { solution: await this.release(latest), bindings: latest.bindings, policy: (await this.managedColumnPolicy()).value };
      });
    }
    return this.makerStores[solutionId];
  }

  public async publish(stored: StoredSolution): Promise<StoredSolution> {
    if (this.targetContext && (await this.selectedTarget()).target.executionDraft) {
      throw new Error('This target has an execution draft. Save Draft explicitly to promote its reviewed logical design to central storage before publishing.');
    }
    if (pendingColumnResolution(stored.definition)) { throw new Error('Review/resume the pending column replacement or recreation in Compare / Apply before publishing a snapshot.'); }
    if (stored.definition.pages.some(page => page.create && !page.snapshot)) {
      throw new Error('Create and capture planned pages before publishing the solution.');
    }
    const latestDraft = await this.readDefinition(this.draftUrl(stored.definition.id));
    if (latestDraft.etag !== stored.draftEtag || !equal(latestDraft.definition, stored.definition)) { throw new Error('Draft changed since it was loaded. Reload before publishing.'); }
    if (!latestDraft.version || !/^\d+\.\d+$/.test(latestDraft.version)) {
      throw new Error('SharePoint did not return the saved design version. No snapshot was published; verify definition-library versioning and reload.');
    }
    for (const document of stored.definition.documents || []) { await this.documentContent(stored.definition.id, document); }
    for (const artifact of stored.definition.powerPlatform || []) { await this.powerPlatformContent(artifact); }
    const theme = await this.themeForPublication(stored.definition.id);
    const token = newId();
    await this.acquire(stored, token);
    const release = clone(stored.definition);
    release.releaseId = newId();
    try {
      if (theme) {
        const fresh = await this.themeForPublication(release.id);
        if (!fresh || fresh.etag !== theme.etag || !equal(fresh.value, theme.value)) {
          throw new Error('Solution theme changed during publication. Inspect the publication lock and review again.');
        }
        const pinned: ThemeRelease = { formatVersion: 1, solutionId: release.id, releaseId: release.releaseId, theme: resolveTheme(theme.value) };
        await this.writeFile(this.libraryUrl + '/theme-release-' + release.id + '-' + release.releaseId + '.json',
          pinned, '', release.id, 'ThemeRelease', release.releaseId);
        if (!equal(await this.publishedTheme(release.id, release.releaseId), pinned.theme)) { throw new Error('Published theme readback did not match.'); }
      }
      for (const resource of release.resources) {
        await this.writeFile(this.libraryUrl + '/' + release.releaseId + '-' + resource.id + '.json', resource, '', release.id, 'ResourceRelease', release.releaseId, resource.id);
      }
      await this.writeFile(this.releaseUrl(release.id, release.releaseId), release, '', release.id, 'Release', release.releaseId);
      const audit: SnapshotAudit = { solutionId: release.id, releaseId: release.releaseId, sourceVersion: latestDraft.version,
        draftEtag: latestDraft.etag, published: new Date().toISOString(), componentVersion: packageSolutionConfig.solution.version };
      await this.writeFile(this.libraryUrl + '/' + this.auditName(release.id, release.releaseId), audit, '', release.id, 'ReleaseAudit', release.releaseId);
      await this.releaseLock(stored.rowId, token, { CurrentRelease: release.releaseId });
    } catch (error) {
      console.error('[SolutionInfrastructure] Publication failed; inspect lock ' + token, error);
      throw error;
    }
    return this.load(stored.rowId);
  }

  public async release(stored: StoredSolution): Promise<SolutionDefinition> {
    if ((stored.definition.columnRecreations || []).length) { throw new Error('Complete the pending column recreation before using a published snapshot.'); }
    if (!stored.currentRelease) { throw new Error('Publish a release before comparing or applying.'); }
    const result = await this.readDefinition(this.releaseUrl(stored.definition.id, stored.currentRelease));
    if (result.definition.id !== stored.definition.id || result.definition.releaseId !== stored.currentRelease) { throw new Error('Release identity mismatch.'); }
    return result.definition;
  }

  private documentPath(document: SolutionDocument): string {
    validateDocument(document);
    if (!this.documentsReady) { throw new Error('Initialize / repair manager storage in web part properties to enable the Documents library.'); }
    return this.documentsUrl + '/' + document.id + '-' + document.contentId + '.' + documentExtension(document.name);
  }

  public documentUrl(document: SolutionDocument): string {
    const path = this.documentPath(document);
    return new URL(this.webUrl).origin + path.split('/').map(segment => encodeURIComponent(segment)).join('/') + '?web=1';
  }

  private async documentProperties(writing: boolean): Promise<{ [name: string]: string }> {
    if (!this.documentsUrl) { throw new Error('Initialize/repair manager storage before using documents.'); }
    const names = ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName'];
    const fields = await this.centralCollection<FieldRow>(listPath(this.prefix + 'Documents') +
      '/fields?$select=InternalName,EntityPropertyName,TypeAsString,ReadOnlyField');
    return storageFieldProperties(fields, names, writing);
  }

  private async documentMetadata(solutionId: string, document: SolutionDocument): Promise<DocumentFile> {
    const properties = await this.documentProperties(false);
    const file = await this.centralRequest<DocumentFile>(filePath(this.documentPath(document)) +
      '?$select=ETag,Length,ListItemAllFields/Id,' +
      ['SolutionId', 'DocumentId', 'ContentId', 'Sha256'].map(name => 'ListItemAllFields/' + properties[name]).join(',') + '&$expand=ListItemAllFields');
    const item = file && file.ListItemAllFields;
    if (!item || item[properties.SolutionId] !== solutionId || item[properties.DocumentId] !== document.id || item[properties.ContentId] !== document.contentId ||
        item[properties.Sha256] !== document.sha256 || Number(file.Length) !== document.size) {
      throw new Error('Document ownership, size or content revision mismatch: ' + document.name + '. Use a complete solution package to transfer associated documents.');
    }
    return file;
  }

  public async documentContent(solutionId: string, document: SolutionDocument): Promise<Uint8Array> {
    await this.documentMetadata(solutionId, document);
    const path = filePath(this.documentPath(document)) + '/$value';
    const response = await this.client.get((this.storageWebUrl || this.webUrl) + '/_api' + path, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
    });
    if (!response.ok) {
      throw new Error('SharePoint ' + response.status + ' reading document ' + document.name + ': ' + (await response.text()).slice(0, 1000) +
        ' [request ' + (response.headers.get('SPRequestGuid') || 'unavailable') + ']');
    }
    const length = response.headers.get('Content-Length');
    if (length && Number(length) !== document.size) { throw new Error('Document response size changed: ' + document.name); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    verifyDocumentContent(document, bytes);
    return bytes;
  }

  private async writeDocument(solutionId: string, upload: DocumentContent): Promise<void> {
    const document = upload.document;
    verifyDocumentContent(document, upload.bytes);
    const url = this.documentPath(document);
    const properties = await this.documentProperties(true);
    const name = url.slice(url.lastIndexOf('/') + 1);
    const folder = "/web/getFolderByServerRelativeUrl('" + odata(this.documentsUrl) + "')/files";
    const existing = await this.centralCollection<{ Name: string }>(folder + "?$select=Name&$filter=Name eq '" + odata(name) + "'");
    if (existing.length) {
      await this.documentContent(solutionId, document);
      return;
    }
    const bytes = new Uint8Array(upload.bytes.length);
    bytes.set(upload.bytes);
    const response = await this.client.post((this.storageWebUrl || this.webUrl) + '/_api' + folder + "/add(url='" + odata(name) + "',overwrite=false)", SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: bytes.buffer
    });
    if (!response.ok) {
      throw new Error('SharePoint ' + response.status + ' uploading ' + document.name + ': ' + (await response.text()).slice(0, 1000) +
        ' [request ' + (response.headers.get('SPRequestGuid') || 'unavailable') + ']');
    }
    const file = await this.centralRequest<FileRow>(filePath(url) + '?$select=ListItemAllFields/Id&$expand=ListItemAllFields');
    const metadata: { [name: string]: Object | string } = { __metadata: { type: this.documentsType } };
    metadata[properties.SolutionId] = solutionId; metadata[properties.DocumentId] = document.id;
    metadata[properties.ContentId] = document.contentId; metadata[properties.Sha256] = document.sha256;
    metadata[properties.OriginalName] = document.name;
    await this.centralRequest(listPath(this.prefix + 'Documents') + '/items(' + file.ListItemAllFields.Id + ')', 'MERGE', JSON.stringify(metadata), '*');
    await this.documentContent(solutionId, document);
  }

  public async uploadDocument(stored: StoredSolution, name: string, bytes: Uint8Array, category: string, description: string, previousId: string = '',
    asset: boolean = false, sourceUrl?: string): Promise<StoredSolution> {
    if (!stored) { throw new Error('Save the solution before uploading documents.'); }
    const definition = clone(stored.definition);
    const documents = definition.documents || [];
    const previous = documents.filter(value => value.id === previousId)[0];
    if (previousId && !previous) { throw new Error('The document to replace no longer exists in this draft.'); }
    const document: SolutionDocument = {
      id: previous ? previous.id : newId(), name, category, description, contentId: newId(),
      revision: previous ? previous.revision + 1 : 1, uploaded: new Date().toISOString(), size: bytes.length, sha256: sha256(bytes)
    };
    if (asset || previous && previous.asset) { document.asset = true; }
    if (document.asset && (!previous || previous.assetFileName !== undefined)) { document.assetFileName = readableAssetFileName(document); }
    if (sourceUrl || previous && previous.sourceUrl) { document.sourceUrl = sourceUrl || previous.sourceUrl; }
    definition.documents = previous ? documents.map(value => value.id === previousId ? document : value) : documents.concat([document]);
    validateSolution(definition);
    return this.save(definition, stored, [{ document, bytes }]);
  }

  public async captureAsset(stored: StoredSolution, source: string): Promise<StoredSolution> {
    await this.assertStoredTarget(stored);
    const url = new URL(source, this.webUrl + '/');
    const path = decodeURIComponent(url.pathname);
    const root = new URL(this.webUrl).pathname.replace(/\/$/, '') + '/SiteAssets/';
    if (url.origin !== new URL(this.webUrl).origin || url.username || url.password || url.search || url.hash ||
        path.toLowerCase().indexOf(root.toLowerCase()) !== 0 || /[\\%\u0000-\u001f]|\/\.\.?(\/|$)/.test(path) ||
        assetExtensions.indexOf(documentExtension(path)) < 0) {
      throw new Error('Select a permitted asset file inside the current destination SiteAssets library, without query strings or fragments.');
    }
    const metadata = await this.request<{ Length: string }>(filePath(path) + '?$select=Length');
    const size = Number(metadata.Length);
    if (!isFinite(size) || size < 0 || size > 20000000) { throw new Error('Assets must not exceed 20 MB.'); }
    const bytes = await this.pageFileBytes(path, size);
    return this.uploadDocument(stored, path.slice(path.lastIndexOf('/') + 1), bytes, 'Solution Asset', '', '', true, url.href);
  }

  public async reviewAssets(stored: StoredSolution): Promise<AssetDeploymentPlan> {
    await this.assertStoredTarget(stored); await this.preflight(); await this.checkEnvironment(true);
    return this.validateAssets(await this.release(stored));
  }

  public async validateAssets(solution: SolutionDefinition, uploads: DocumentContent[] = []): Promise<AssetDeploymentPlan> {
    validateSolution(solution);
    if (this.targetContext) {
      if (solution.id !== this.targetContext.solutionId) { throw new Error('Select this solution before checking assets at its registered destination.'); }
      await this.verifyTarget();
    }
    const plan: AssetDeploymentPlan = { target: this.webUrl, solution: clone(solution), folder: solutionAssetFolder(solution, this.webUrl),
      assets: [], references: [], blockers: [], warnings: [
        'Asset content is not executed or automatically rewritten. Review dependency URLs before deployment. Farm blocked-file and script policies still apply.'
      ], fingerprint: '' };
    if (this.targetContext) { plan.targetScope = targetFingerprint(this.targetContext); }
    const assets = solutionAssets(solution);
    if (assets.length) {
      let files: { FileRef: string }[];
      const selected = !!this.targetContext || !this.connectedToStorage || !(await this.deploymentTargets(solution.id)).length;
      if (!selected) {
        plan.target = '';
        plan.blockers.push('Select a registered destination to verify solution assets. Central storage is not a fallback destination.');
      } else {
        try {
          const folder = await this.solutionAssetFolderState(solution);
          plan.folderObservation = { url: folder.url, state: folder.issues.length ? 'conflict' :
            folder.exists && folder.claimed ? 'verified' : 'not verified',
            reason: folder.issues.join(' ') || (folder.exists && folder.claimed ?
              'Destination folder ownership and solution naming are verified.' : 'The solution folder is absent or not visible; deployment will create or verify it.') };
          plan.blockers.push(...folder.issues);
          if (!folder.issues.length) {
            files = folder.exists ? await this.collection<{ FileRef: string }>("/web/lists(guid'" + byId(folder.libraryId) +
              "')/items?$select=FileRef&$filter=FileDirRef eq '" + odata(plan.folder) + "'") : [];
          }
        } catch (error) {
          console.error('[SolutionInfrastructure] Asset destination could not be verified.', error);
          plan.blockers.push('Asset destination Not Verified: ' + message(error));
        }
      }
      if (!plan.folderObservation) {
        plan.folderObservation = { url: plan.folder, state: 'not verified', reason: plan.blockers.join(' ') };
      }
      if (plan.folderObservation.state === 'not verified') { plan.warnings.push(plan.folderObservation.reason); }
      for (const document of assets) {
        let sourceState: 'saved' | 'pending' | 'not verified' = 'not verified';
        try {
          const pending = uploads.filter(upload => upload.document.id === document.id);
          if (pending.length > 1) { throw new Error('Duplicate pending asset content.'); }
          const bytes = pending.length ? pending[0].bytes : await this.documentContent(solution.id, document);
          verifyDocumentContent(document, bytes);
          sourceState = pending.length ? 'pending' : 'saved';
          plan.references.push(inspectAssetReferences(document, bytes));
        } catch (error) {
          console.error('[SolutionInfrastructure] Asset source bytes could not be verified.', error);
          plan.blockers.push(document.name + ': source asset Not Verified: ' + message(error));
          plan.references.push({ documentId: document.id, references: [], complete: false, errors: [message(error)] });
        }
        const url = pageAssetTarget(solution, document, this.webUrl);
        const found = files && files.filter(value => value.FileRef.toLowerCase() === url.toLowerCase());
        const asset: AssetDeploymentPlan['assets'][0] = { document: clone(document), url, exists: !!found && found.length === 1, sourceState,
          state: 'not verified', reason: 'Destination file is absent or inaccessible. Deploy asset files separately after review.' };
        if (!files && plan.blockers.length) { asset.reason = plan.blockers.join(' '); }
        if (found && found.length > 1) {
          asset.state = 'conflict'; asset.reason = 'Multiple destination file identities were returned: ' + url;
          plan.blockers.push(asset.reason);
        } else if (asset.exists) {
          try {
            if (sha256(await this.pageFileBytes(url, document.size)) !== document.sha256) {
              asset.state = 'conflict'; asset.reason = 'Destination asset differs from the reviewed immutable content: ' + url;
              plan.blockers.push(asset.reason);
            } else { asset.state = 'verified'; asset.reason = 'Destination bytes match the saved asset SHA256.'; }
          } catch (error) {
            console.error('[SolutionInfrastructure] Destination asset bytes could not be verified.', error);
            asset.reason = 'Destination asset Not Verified: ' + url + ': ' + message(error);
            plan.blockers.push(asset.reason);
          }
        }
        plan.assets.push(asset);
      }
    }
    plan.warnings.push(...assetReferenceWarnings(solution, this.webUrl, plan.references));
    plan.fingerprint = pageFingerprint({ ...plan, fingerprint: '' });
    return plan;
  }

  public async deployAssets(stored: StoredSolution, approved: AssetDeploymentPlan, confirmation: string,
    onProgress: (report: RunReport) => void): Promise<RunReport> {
    if (!solutionNameMatches(confirmation, approved.solution.name) || approved.solution.id !== stored.definition.id ||
        approved.solution.releaseId !== stored.currentRelease || approved.target !== this.webUrl) {
      throw new Error('Asset deployment requires the reviewed release, destination and exact solution name.');
    }
    const current = await this.reviewAssets(stored);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length || !current.assets.some(asset => !asset.exists)) {
      throw new Error('Assets or destination changed, no files require deployment, or blockers remain. Review assets again.');
    }
    const token = newId();
    await this.acquire(stored, token);
    const report: RunReport = { ...this.runMetadata(stored, 'snapshot', 'Assets'), id: token, solutionId: stored.definition.id,
      releaseId: current.solution.releaseId, target: this.webUrl, started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: current.assets.filter(asset => !asset.exists).map(asset => ({
        key: asset.document.id, label: 'Deploy asset ' + asset.url, status: 'Pending', error: ''
      })) };
    let etag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      etag = await this.writeFile(this.reportUrl(token), report, etag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      onProgress(clone(report));
    };
    try {
      const locked = await this.reviewAssets(stored);
      if (locked.fingerprint !== current.fingerprint || locked.blockers.length) { throw new Error('Asset review changed while acquiring the solution lock.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      }));
      runId = run.Id; await persist();
      for (const operation of report.operations) {
        await this.lockedRow(stored.rowId, token);
        const asset = current.assets.filter(value => value.document.id === operation.key)[0];
        operation.status = 'Executing'; await persist();
        await this.deployAssetFiles(current.solution, [asset.document]);
        operation.status = 'Succeeded'; await persist();
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString();
      await persist(); await this.releaseLock(stored.rowId, token); return report;
    } catch (error) {
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      const executing = report.operations.filter(operation => operation.status === 'Executing')[0];
      if (executing) { executing.status = 'Uncertain'; executing.error = report.error; }
      console.error('[SolutionInfrastructure] Asset deployment failed; run lock retained for inspection.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Asset failure journal could not be saved.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }

  public async removeDocument(stored: StoredSolution, documentId: string): Promise<StoredSolution> {
    if (!stored || !(stored.definition.documents || []).some(document => document.id === documentId)) { throw new Error('Select an associated document before removing it.'); }
    const definition = clone(stored.definition);
    definition.documents = definition.documents.filter(document => document.id !== documentId);
    return this.save(definition, stored);
  }

  public async updateDocumentProperties(stored: StoredSolution, documentId: string, category: string, description: string): Promise<StoredSolution> {
    if (!stored) { throw new Error('Save the solution before editing document properties.'); }
    const definition = clone(stored.definition);
    const document = (definition.documents || []).filter(value => value.id === documentId)[0];
    if (!document) { throw new Error('The selected document no longer exists in this draft.'); }
    document.category = category; document.description = description;
    validateDocument(document); validateSolution(definition);
    // Sharing metadata belongs to the reviewed published snapshot, not the mutable draft.
    return this.save(definition, stored);
  }

  private async platformRecord<T>(name: string): Promise<{ value?: T; etag: string }> {
    if (!this.libraryUrl || !/^[a-z0-9_-]+\.json$/i.test(name)) { throw new Error('Connect to Manager storage before reading shared settings.'); }
    const url = this.libraryUrl + '/' + name;
    const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(this.libraryUrl) + "')/files?$select=Name,ETag&$filter=Name eq '" + odata(name) + "'");
    if (!files.length) { return { etag: '' }; }
    const value = await this.centralRequest<T>(filePath(url) + '/$value');
    const after = await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag');
    if (files.length !== 1 || !after.ETag || after.ETag !== files[0].ETag) { throw new Error('Shared Manager settings changed while reading. Reload.'); }
    return { value, etag: after.ETag };
  }
  public async powerPlatformEnvironments(): Promise<{ value: PowerPlatformEnvironment[]; etag: string }> {
    const record = await this.platformRecord<{ formatVersion: number; environments: PowerPlatformEnvironment[] }>('power-platform-environments.json');
    if (!record.value) { return { value: [], etag: record.etag }; }
    if (record.value.formatVersion !== 1 || Object.keys(record.value).sort().join(',') !== 'environments,formatVersion') {
      throw new Error('Invalid local Power Platform environment catalog.');
    }
    validatePowerPlatformEnvironments(record.value.environments);
    return { value: record.value.environments, etag: record.etag };
  }
  public async powerPlatformWorkers(): Promise<{ value: WorkerEndpoint[]; etag: string }> {
    const record = await this.platformRecord<{ formatVersion: number; endpoints: WorkerEndpoint[] }>('power-platform-workers.json');
    if (!record.value) { return { value: [], etag: record.etag }; }
    if (record.value.formatVersion !== 1 || !Array.isArray(record.value.endpoints) || record.value.endpoints.length > 50 ||
      Object.keys(record.value).sort().join(',') !== 'endpoints,formatVersion') { throw new Error('Invalid local worker configuration.'); }
    record.value.endpoints.forEach((value, index) => {
      if (!value || Object.keys(value).sort().join(',') !== 'environmentId,host,publisherId,workerLogin' ||
        !/^[a-f0-9]{32}$/.test(value.environmentId) || ['SPO', 'SE'].indexOf(value.host) < 0 ||
        typeof value.workerLogin !== 'string' || !value.workerLogin || value.workerLogin.length > 300 || /[\x00-\x1f]/.test(value.workerLogin) ||
        !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value.publisherId) ||
        record.value.endpoints.slice(0, index).some(other => other.environmentId === value.environmentId)) {
        throw new Error('Worker registrations require distinct registered environments, host mode, worker login and native publisher GUID.');
      }
    });
    return { value: record.value.endpoints, etag: record.etag };
  }
  public async savePowerPlatformWorker(endpoint: WorkerEndpoint, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    const current = await this.powerPlatformWorkers(), environments = await this.powerPlatformEnvironments();
    if (current.etag !== expectedEtag || !environments.value.some(value => value.id === endpoint.environmentId)) {
      throw new Error('Worker settings changed or the environment is no longer registered. Reload.');
    }
    const endpoints = current.value.filter(value => value.environmentId !== endpoint.environmentId).concat([endpoint]);
    if (['SPO', 'SE'].indexOf(endpoint.host) < 0 || !endpoint.workerLogin || /[\x00-\x1f]/.test(endpoint.workerLogin) ||
      endpoint.workerLogin.length > 300 || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(endpoint.publisherId)) {
      throw new Error('Choose SE or SPO, an existing worker connection account and a native Dataverse publisher GUID.');
    }
    await this.writeFile(this.libraryUrl + '/power-platform-workers.json', { formatVersion: 1, endpoints },
      expectedEtag, '', 'PowerPlatformWorkers');
  }
  public async reviewPowerPlatformWorkerStorage(workerLogin: string, groupId: number): Promise<WorkerSetup> {
    return this.worker.reviewSetup(workerLogin, groupId, (await this.powerPlatformWorkers()).value.map(value => value.workerLogin));
  }
  public async requestPowerPlatform(stored: StoredSolution, request: WorkerRequest): Promise<WorkerSubmission> {
    const current = await this.load(stored.rowId);
    if (current.runId || !equal(current.definition, stored.definition) || current.draftEtag !== stored.draftEtag ||
      request.solutionId !== stored.definition.id) { throw new Error('The saved solution changed or is busy. Reload before submitting a request.'); }
    const workers = await this.powerPlatformWorkers();
    if (!workers.value.some(value => value.environmentId === request.environmentId)) { throw new Error('Configure a worker for this environment in Global Settings.'); }
    const configuration = (await this.powerPlatformConfiguration(stored.definition.id)).value;
    if (request.operation !== 'Deploy' && (configuration.setupRequired || request.environmentId !== configuration.authoringEnvironmentId)) {
      throw new Error('Complete local authoring environment setup before discovery or capture.');
    }
    if (request.operation === 'Deploy') { throw new Error('Use the exact published-revision deployment command.'); }
    if (request.operation === 'Capture' && request.previousArtifactId &&
      !(stored.definition.powerPlatform || []).some(value => value.id === request.previousArtifactId)) { throw new Error('Recapture artifact no longer exists.'); }
    return this.worker.submit(request);
  }
  public async exportPowerPlatformWorker(environmentId: string): Promise<Uint8Array> {
    const environment = (await this.powerPlatformEnvironments()).value.filter(value => value.id === environmentId)[0];
    const endpoint = (await this.powerPlatformWorkers()).value.filter(value => value.environmentId === environmentId)[0];
    if (!environment || !endpoint || !this.powerPlatformUrl) { throw new Error('Save the worker registration and initialize Manager artifact storage first.'); }
    return exportWorkerFlow({ ...await this.worker.locations(), webUrl: this.storageWebUrl, prefix: this.prefix,
      environment, publisherId: endpoint.publisherId, artifacts: this.powerPlatformUrl });
  }
  public async workerPowerPlatformContent(submission: WorkerSubmission): Promise<Uint8Array> {
    const result = await this.worker.result(submission);
    if (!result || result.status !== 'Succeeded' || submission.request.operation !== 'Capture') { throw new Error('A completed capture result is required.'); }
    const locations = await this.worker.locations();
    const path = filePath(locations.staging + '/' + submission.request.id + '.zip');
    const before = await this.centralRequest<{ ETag: string; Length: string }>(path + '?$select=ETag,Length');
    if (before.ETag !== result.packageEtag || Number(before.Length) !== result.packageSize) { throw new Error('Worker staging revision changed.'); }
    const response = await this.client.get(this.storageWebUrl + '/_api' + path + '/$value', SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
    });
    if (!response.ok) { throw new Error('Unable to read the worker package (SharePoint ' + response.status + ').'); }
    const length = response.headers.get('Content-Length');
    if (length && Number(length) !== result.packageSize) { throw new Error('Worker package response length changed.'); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    const after = await this.centralRequest<{ ETag: string }>(path + '?$select=ETag');
    if (bytes.length !== result.packageSize || after.ETag !== before.ETag) { throw new Error('Worker package changed while reading.'); }
    const inspected = await inspectPowerPlatformPackage(bytes);
    if (inspected.artifact.uniqueName !== workerPackagingName(submission.request.solutionId)) {
      throw new Error('Worker capture is not the dedicated packaging solution for this Manager solution.');
    }
    return bytes;
  }
  public async acceptPowerPlatformWorkerCapture(stored: StoredSolution, submission: WorkerSubmission, reviewed: boolean): Promise<StoredSolution> {
    if (!reviewed || submission.request.solutionId !== stored.definition.id) { throw new Error('Review the captured package for this solution.'); }
    const configuration = (await this.powerPlatformConfiguration(stored.definition.id)).value;
    if (configuration.authoringEnvironmentId !== submission.request.environmentId) { throw new Error('The authoring environment changed. Recapture from the selected environment.'); }
    const bytes = await this.workerPowerPlatformContent(submission);
    if ((stored.definition.powerPlatform || []).some(value => value.sha256 === sha256(bytes))) {
      throw new Error('These exact package bytes are already captured. No duplicate revision was created.');
    }
    return this.capturePowerPlatform(stored, bytes, submission.request.previousArtifactId || '');
  }
  public async preparePowerPlatformWorkerDeployment(stored: StoredSolution, pairingId: string, artifactId: string, acknowledged: boolean):
    Promise<{ request: WorkerRequest; packageEtag: string }> {
    const bundle = await this.powerPlatformDeploymentBundle(stored, pairingId, artifactId, acknowledged);
    const zip = await JSZip.loadAsync(bundle);
    const payload: { deployment: PowerPlatformDeployment; settings: PowerPlatformSettings } = {
      deployment: JSON.parse(await zip.file('deployment.json').async('string')),
      settings: JSON.parse(await zip.file('deployment-settings.json').async('string')) };
    const authoring = (await this.powerPlatformConfiguration(stored.definition.id)).value.authoringEnvironmentId;
    const environments = (await this.powerPlatformEnvironments()).value;
    const source = environments.filter(value => value.id === authoring)[0];
    if (!source || source.tenantId.toLowerCase() !== payload.deployment.environment.tenantId.toLowerCase() ||
      source.cloud !== payload.deployment.environment.cloud) {
      throw new Error('Worker deployment is limited to the configured authoring tenant and cloud. Use manual transport across tenants/networks.');
    }
    if (!(await this.powerPlatformWorkers()).value.some(value => value.environmentId === payload.deployment.environment.id)) {
      throw new Error('Configure a destination worker before requesting deployment.');
    }
    const artifact = stored.definition.powerPlatform.filter(value => value.id === artifactId)[0];
    const request = newWorkerRequest(stored.definition.id, payload.deployment.environment.id, 'Deploy');
    request.deployment = payload.deployment; request.settings = payload.settings; request.contentId = artifact.contentId;
    const metadata = await this.centralRequest<{ ETag: string }>(filePath(this.powerPlatformPath(artifact)) + '?$select=ETag');
    await this.powerPlatformContent(artifact);
    const after = await this.centralRequest<{ ETag: string }>(filePath(this.powerPlatformPath(artifact)) + '?$select=ETag');
    if (!metadata.ETag || after.ETag !== metadata.ETag) {
      throw new Error('The deployment artifact revision changed while verifying its approved bytes.');
    }
    return { request, packageEtag: metadata.ETag };
  }
  public async submitPowerPlatformWorkerDeployment(stored: StoredSolution, pairingId: string, reviewed: WorkerRequest,
    packageEtag: string, acknowledged: boolean): Promise<WorkerSubmission> {
    const latest = await this.preparePowerPlatformWorkerDeployment(stored, pairingId, reviewed.deployment.artifactId, acknowledged);
    if (!equal(latest.request.deployment, reviewed.deployment) || !equal(latest.request.settings, reviewed.settings) ||
      latest.request.contentId !== reviewed.contentId || latest.packageEtag !== packageEtag) {
      throw new Error('The reviewed deployment changed. Obtain a new exact-revision approval.');
    }
    return this.worker.submit(reviewed);
  }
  public async savePowerPlatformEnvironments(environments: PowerPlatformEnvironment[], etag: string): Promise<void> {
    await this.centralPreflight();
    validatePowerPlatformEnvironments(environments);
    const current = await this.powerPlatformEnvironments();
    if (current.etag !== etag || current.value.some(old => !environments.some(value => equal(value, old)))) {
      throw new Error('The environment catalog changed, or an existing identity was removed/reclassified. Reload; existing registrations are preserved.');
    }
    await this.writeFile(this.libraryUrl + '/power-platform-environments.json', { formatVersion: 1, environments },
      etag, '', 'PowerPlatformEnvironments');
  }
  public async updatePowerPlatformEnvironment(environment: PowerPlatformEnvironment, label: string): Promise<void> {
    await this.centralPreflight();
    const catalog = await this.powerPlatformEnvironments();
    const current = catalog.value.filter(value => value.id === environment.id)[0];
    if (!equal(current, environment)) { throw new Error('Power Platform environment changed. Reload before editing.'); }
    current.label = label.trim();
    validatePowerPlatformEnvironments(catalog.value);
    await this.writeFile(this.libraryUrl + '/power-platform-environments.json', { formatVersion: 1, environments: catalog.value },
      catalog.etag, '', 'PowerPlatformEnvironments');
  }
  public async deletePowerPlatformEnvironment(environment: PowerPlatformEnvironment, confirmed: boolean): Promise<void> {
    if (confirmed !== true) { throw new Error('Confirm deletion of the Power Platform environment.'); }
    await this.centralPreflight();
    const catalog = await this.powerPlatformEnvironments();
    if (!catalog.value.some(value => equal(value, environment))) { throw new Error('Power Platform environment changed. Reload before deleting.'); }
    for (const solution of await this.listSolutions()) {
      const configuration = (await this.powerPlatformConfiguration(solution.SolutionId)).value;
      if (configuration.authoringEnvironmentId === environment.id || configuration.pairings.some(pairing => pairing.environmentId === environment.id)) {
        throw new Error('This environment is used by solution "' + solution.Title + '". Remove its authoring selection or deployment pairing before deleting it.');
      }
    }
    await this.writeFile(this.libraryUrl + '/power-platform-environments.json',
      { formatVersion: 1, environments: catalog.value.filter(value => value.id !== environment.id) }, catalog.etag, '', 'PowerPlatformEnvironments');
  }
  public async powerPlatformConfiguration(solutionId: string): Promise<{ value: PowerPlatformConfiguration; etag: string }> {
    if (!/^[a-z0-9_-]{1,100}$/i.test(solutionId)) { throw new Error('Invalid solution identity.'); }
    const record = await this.platformRecord<PowerPlatformConfiguration>('power-platform-' + solutionId + '.json');
    const value = record.value || emptyPowerPlatformConfiguration(solutionId);
    validatePowerPlatformConfiguration(value, solutionId);
    return { value, etag: record.etag };
  }
  public async savePowerPlatformConfiguration(stored: StoredSolution, value: PowerPlatformConfiguration, expectedEtag: string): Promise<void> {
    await this.centralPreflight();
    validatePowerPlatformConfiguration(value, stored.definition.id);
    const environments = (await this.powerPlatformEnvironments()).value;
    const targets = await this.deploymentTargets(stored.definition.id);
    if (value.authoringEnvironmentId && !environments.some(environment => environment.id === value.authoringEnvironmentId && environment.environment === 'Dev')) {
      throw new Error('Choose a registered Dev Power Platform authoring environment.');
    }
    value.pairings.forEach(pairing => {
      const target = targets.filter(context => context.id === pairing.sharePointTargetId)[0];
      const environment = environments.filter(context => context.id === pairing.environmentId)[0];
      if (!target || !environment || target.environment !== environment.environment ||
        pairing.resourceVariables.some(mapping => !stored.definition.resources.some(resource => resource.id === mapping.resourceId))) {
        throw new Error('Pair registered SharePoint and Power Platform destinations of the same environment type and map only solution resources.');
      }
    });
    const token = newId(); await this.acquire(stored, token);
    try {
      const current = await this.powerPlatformConfiguration(stored.definition.id);
      if (current.etag !== expectedEtag) { throw new Error('Power Platform configuration changed. Reload before saving.'); }
      await this.writeFile(this.libraryUrl + '/power-platform-' + stored.definition.id + '.json', value, expectedEtag,
        stored.definition.id, 'PowerPlatformConfiguration');
      await this.releaseLock(stored.rowId, token);
    } catch (error) { console.error('[SolutionInfrastructure] Power Platform configuration save failed; inspect lock ' + token, error); throw error; }
  }
  private powerPlatformPath(artifact: PowerPlatformArtifact): string {
    if (!this.powerPlatformUrl || !/^pp-[a-f0-9]{32}$/.test(artifact.id) || !/^pp-[a-f0-9]{32}$/.test(artifact.contentId)) {
      throw new Error('Initialize / Repair Manager storage to enable the dedicated Power Platform artifact library.');
    }
    return this.powerPlatformUrl + '/' + artifact.id + '-' + artifact.contentId + '.zip';
  }
  public async powerPlatformContent(artifact: PowerPlatformArtifact): Promise<Uint8Array> {
    const path = filePath(this.powerPlatformPath(artifact));
    const before = await this.centralRequest<{ ETag: string; Length: string }>(path + '?$select=ETag,Length');
    if (Number(before.Length) !== artifact.size) { throw new Error('Power Platform artifact length changed.'); }
    const response = await this.client.get(this.storageWebUrl + '/_api' + path + '/$value', SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
    });
    if (!response.ok) { throw new Error('Power Platform artifact read failed with SharePoint ' + response.status + '.'); }
    const length = response.headers.get('Content-Length');
    if (length && Number(length) !== artifact.size) { throw new Error('Power Platform response length changed.'); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    await verifyPowerPlatformInventory({ artifact, bytes });
    const after = await this.centralRequest<{ ETag: string }>(path + '?$select=ETag');
    if (!before.ETag || before.ETag !== after.ETag) { throw new Error('Power Platform artifact changed while reading.'); }
    return bytes;
  }
  private async writePowerPlatformContent(content: PowerPlatformContent): Promise<void> {
    verifyPowerPlatformContent(content);
    const url = this.powerPlatformPath(content.artifact);
    const name = url.slice(url.lastIndexOf('/') + 1);
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(this.powerPlatformUrl) + "')/files?$select=Name&$filter=Name eq '" + name + "'");
    if (files.length) { await this.powerPlatformContent(content.artifact); return; }
    const body = new Uint8Array(content.bytes.length); body.set(content.bytes);
    const response = await this.client.post(this.storageWebUrl + "/_api/web/getFolderByServerRelativeUrl('" +
      odata(this.powerPlatformUrl) + "')/files/add(url='" + name + "',overwrite=false)", SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: body.buffer
      });
    if (!response.ok) { throw new Error('Power Platform artifact upload failed or is uncertain (SharePoint ' + response.status + '). No overwrite was attempted.'); }
    await this.powerPlatformContent(content.artifact);
  }
  public async capturePowerPlatform(stored: StoredSolution, bytes: Uint8Array, previousId: string = ''): Promise<StoredSolution> {
    const configuration = (await this.powerPlatformConfiguration(stored.definition.id)).value;
    const environments = (await this.powerPlatformEnvironments()).value;
    if (!environments.some(environment => environment.id === configuration.authoringEnvironmentId && environment.environment === 'Dev')) {
      throw new Error('Set a local Dev Power Platform authoring environment before capture or recapture.');
    }
    const previous = (stored.definition.powerPlatform || []).filter(artifact => artifact.id === previousId)[0];
    if (previousId && !previous) { throw new Error('The selected artifact no longer exists. Reload.'); }
    const content = await inspectPowerPlatformPackage(bytes, previous);
    const authoring = environments.filter(environment => environment.id === configuration.authoringEnvironmentId)[0];
    content.artifact.source = { label: authoring.label, tenantId: authoring.tenantId, environmentId: authoring.environmentId, cloud: authoring.cloud };
    const definition = clone(stored.definition);
    definition.powerPlatform = (definition.powerPlatform || []).filter(artifact => artifact.id !== previousId).concat([content.artifact]);
    return this.save(definition, stored, [], undefined, [content]);
  }
  public async powerPlatformDeploymentBundle(stored: StoredSolution, pairingId: string, artifactId: string,
    acknowledged: boolean): Promise<Uint8Array> {
    if (!acknowledged) { throw new Error('Review destination dependencies and acknowledge that native import can activate or restart flows.'); }
    const latest = await this.load(stored.rowId);
    const solution = await this.release(latest);
    const draft = clone(latest.definition); draft.releaseId = '';
    const published = clone(solution); published.releaseId = '';
    if (latest.runId || !equal(draft, published) || !equal(latest.definition, stored.definition)) {
      throw new Error('Publish the saved unchanged definition before preparing a deployment handoff.');
    }
    const configuration = (await this.powerPlatformConfiguration(solution.id)).value;
    const pairing = configuration.pairings.filter(value => value.id === pairingId)[0];
    if (configuration.setupRequired || !pairing) { throw new Error('Complete environment setup and explicitly select a deployment pairing.'); }
    const environment = (await this.powerPlatformEnvironments()).value.filter(value => value.id === pairing.environmentId)[0];
    const target = (await this.deploymentTargets(solution.id)).filter(value => value.id === pairing.sharePointTargetId)[0];
    const artifact = (solution.powerPlatform || []).filter(value => value.id === artifactId)[0];
    if (!environment || !target || !artifact || environment.environment !== target.environment) { throw new Error('Deployment identity or environment pairing is no longer valid.'); }
    const destination = await this.forTarget(target);
    const native = await destination.load(stored.rowId);
    const infrastructure = await destination.compare(native, false);
    const data = await destination.reviewData(native);
    if (native.runId || infrastructure.blockers.length || infrastructure.operations.length || data.blockers.length ||
      data.operations.some(operation => operation.action !== 'Skip')) {
      throw new Error('Deploy and verify the SharePoint infrastructure and required data before preparing Power Platform deployment.');
    }
    const settings = resolvedPowerPlatformSettings(pairing, solution, native.bindings, target.destination.url);
    const blockers = powerPlatformDeploymentBlockers(artifact, pairing, settings, native.bindings, target.destination.url);
    if (blockers.length) { throw new Error(blockers.join('\n')); }
    const deployment: PowerPlatformDeployment = { formatVersion: 1, solutionId: solution.id, releaseId: solution.releaseId,
      artifactId: artifact.id, sha256: artifact.sha256, settingsSha256: sha256(JSON.stringify(settings, undefined, 2)),
      packageFile: 'solution.zip', settingsFile: 'deployment-settings.json', environment, sharePoint: target, fingerprint: '' };
    deployment.fingerprint = powerPlatformDeploymentFingerprint(deployment);
    const bytes = await exportPowerPlatformDeployment(deployment, await this.powerPlatformContent(artifact), settings);
    const configurationAfter = (await this.powerPlatformConfiguration(solution.id)).value;
    if (!equal(configurationAfter, configuration) || (await this.load(stored.rowId)).currentRelease !== solution.releaseId) {
      throw new Error('The deployment configuration or release changed. Prepare the handoff again.');
    }
    await this.writeFile(this.libraryUrl + '/power-platform-handoff-' + deployment.fingerprint + '.json', deployment,
      (await this.platformRecord<Object>('power-platform-handoff-' + deployment.fingerprint + '.json')).etag,
      solution.id, 'PowerPlatformHandoff', solution.releaseId);
    return bytes;
  }
  public async recordPowerPlatformResult(stored: StoredSolution, receipt: PowerPlatformReceipt, acknowledged: boolean): Promise<void> {
    if (!acknowledged || !receipt || !/^[a-f0-9]{64}$/.test(receipt.fingerprint) || JSON.stringify(receipt).length > 64000) {
      throw new Error('Review the bounded operator receipt and its sensitive-content risk before recording it.');
    }
    const record = await this.platformRecord<PowerPlatformDeployment>('power-platform-handoff-' + receipt.fingerprint + '.json');
    if (!record.value || record.value.solutionId !== stored.definition.id ||
      powerPlatformDeploymentFingerprint(record.value) !== receipt.fingerprint) { throw new Error('No matching local handoff exists for this solution.'); }
    validatePowerPlatformReceipt(receipt, record.value);
    const id = sha256(receipt.fingerprint + ':' + receipt.runId).slice(0, 32);
    if ((await this.platformRecord<RunReport>('run-' + id + '.json')).value) {
      throw new Error('This operator receipt has already been recorded. Review Run History; no duplicate result was created.');
    }
    const token = newId(); await this.acquire(stored, token);
    try {
      const previous = await this.platformRecord<RunReport>('run-' + id + '.json');
      if (previous.value) {
        await this.releaseLock(stored.rowId, token);
        throw new Error('This operator receipt has already been recorded. Review Run History; no duplicate result was created.');
      }
      const report: RunReport = { id, solutionId: stored.definition.id, releaseId: receipt.releaseId,
        target: record.value.sharePoint.destination.url, targetContext: clone(record.value.sharePoint),
        environment: record.value.sharePoint.environment, source: 'snapshot', sourceVersion: receipt.releaseId,
        operationKind: 'PowerPlatformImport', started: receipt.started, finished: receipt.finished,
        status: 'OperatorReported' + receipt.status, error: receipt.error,
        warnings: ['This is operator-provided evidence, not authenticated cloud telemetry or proof of runtime verification. Independently verify the destination tenant, environment, connections, ownership, sharing and flow/app behavior.'],
        operations: [{ key: receipt.artifactId, label: record.value.environment.label + ' | ' + record.value.environment.environmentId,
          status: receipt.status, error: receipt.error }], powerPlatform: { handoff: record.value, receipt } };
      await this.writeFile(this.reportUrl(id), report, '', stored.definition.id, 'Run', receipt.releaseId);
      await this.centralRequest(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: id, SolutionId: stored.definition.id, ReleaseId: receipt.releaseId,
        Status: report.status, TargetWeb: report.target, ReportUrl: this.reportUrl(id)
      }));
      await this.releaseLock(stored.rowId, token);
    } catch (error) {
      console.error('[SolutionInfrastructure] Operator result recording failed; inspect retained lock ' + token, error); throw error;
    }
  }
  public async packageContents(definition: SolutionDefinition): Promise<SolutionPackage> {
    const solution = clone(definition);
    validateSolution(solution);
    const contents: DocumentContent[] = [];
    for (const document of solution.documents || []) { contents.push({ document, bytes: await this.documentContent(solution.id, document) }); }
    const powerPlatformContents: PowerPlatformContent[] = [];
    for (const artifact of solution.powerPlatform || []) {
      powerPlatformContents.push({ artifact, bytes: await this.powerPlatformContent(artifact) });
    }
    return { solution, contents, ...(powerPlatformContents.length ? { powerPlatformContents } : {}) };
  }
  public migrationSource(): MigrationSourceTransport {
    const verify = async (): Promise<void> => { if (this.targetContext) { await this.verifyTarget(); } };
    return {
      webUrl: this.webUrl,
      request: async <T>(path: string): Promise<T> => { await verify(); return this.request<T>(path); },
      collection: async <T>(path: string): Promise<T[]> => { await verify(); return this.collection<T>(path); },
      readFile: async (url: string, size: number, etag: string): Promise<Uint8Array> => {
        await verify();
        const root = decodeURIComponent(new URL(this.webUrl).pathname).replace(/\/$/, '') + '/';
        if (typeof url !== 'string' || url.indexOf(root) !== 0 || /[?#\\%]|\/\.\.?(\/|$)|\/\//.test(url) ||
            typeof etag !== 'string' || !etag || !isFinite(size) || size < 0 || Math.floor(size) !== size || size > 20000000) {
          throw new Error('Migration files require a reviewed target-local path, exact ETag and size within the 20 MB file limit.');
        }
        const metadata = async (): Promise<void> => {
          const current = await this.request<{ ETag: string; Length: string }>(filePath(url) + '?$select=ETag,Length');
          if (current.ETag !== etag || typeof current.Length !== 'string' || !/^\d+$/.test(current.Length) ||
              Number(current.Length) !== size) { throw new Error('Migration source file changed after inventory. Review the export again.'); }
        };
        await metadata();
        const response = await this.client.get(this.webUrl + '/_api' + filePath(url) + '/$value', SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache', 'IF-MATCH': etag }
        });
        if (!response.ok) { throw new Error('Migration source file read failed with SharePoint ' + response.status + '.'); }
        const length = response.headers.get('Content-Length');
        if (length && Number(length) !== size) { throw new Error('Migration source response length changed.'); }
        const bytes = new Uint8Array(await response.arrayBuffer());
        if (bytes.length !== size) { throw new Error('Migration source bytes do not match the reviewed file size.'); }
        await metadata();
        return bytes;
      }
    };
  }

  public async importSolutionPackage(value: SolutionPackage, existing?: StoredSolution, archiveBytes?: Uint8Array): Promise<StoredSolution> {
    verifyPackage(value);
    if (existing) {
      const current = await this.load(existing.rowId);
      if (current.definition.id !== value.solution.id || current.definition.id !== existing.definition.id ||
          current.etag !== existing.etag || current.draftEtag !== existing.draftEtag) {
        throw new Error('The local solution changed or does not match this update. Reload and review the import again.');
      }
      const registry = await this.targetRegistry(existing.definition.id);
      for (const target of registry.value ? registry.value.targets : []) {
        if (!equal(await this.identity(target.context.destination.url), target.context.destination)) {
          throw new Error('An existing destination identity changed. Resolve its registration before importing an update.');
        }
      }
    }
    const definition = clone(value.solution);
    (definition.powerPlatform || []).forEach(artifact => artifact.dependencies.forEach(dependency => { dependency.verified = false; }));
    const platformUploads = (value.powerPlatformContents || []).map(content => ({
      artifact: definition.powerPlatform.filter(artifact => artifact.id === content.artifact.id)[0], bytes: content.bytes
    }));
    if (value.migration) {
      verifyPackage(value);
      if (value.migration.completeness !== 'complete') { throw new Error('Partial migration archives cannot enter the strict complete restoration workflow.'); }
      const bytes = archiveBytes || await exportPackage(value);
      const archived = await importPackage(bytes);
      if (!archived.migration || archived.migration.fingerprint !== value.migration.fingerprint ||
        !equal(archived.solution, value.solution) || !equal(archived.operations, value.operations)) {
        throw new Error('The selected archive bytes do not match the reviewed solution/manifest/operations.');
      }
      const archiveHash = sha256(bytes);
      const name = 'migration-archive-' + archiveHash + '.zip';
      const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
        "')/files?$select=Name&$filter=Name eq '" + name + "'");
      if (!files.length) { await this.migrationUpload(this.storageWebUrl, this.libraryUrl, name, bytes); }
      const stage: MigrationStage = { formatVersion: 1, solutionId: value.solution.id, archiveHash, size: bytes.length,
        capturedAt: value.migration.source.capturedAt, ...(value.migration.scope ? { scope: value.migration.scope } : {}) };
      await this.readMigrationArchive(stage);
      const stageUrl = this.libraryUrl + '/' + this.migrationStagePrefix(value.solution.id) + archiveHash + '.json';
      const staged = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
        "')/files?$select=Name&$filter=Name eq '" + odata(stageUrl.slice(stageUrl.lastIndexOf('/') + 1)) + "'");
      if (!staged.length) { await this.writeFile(stageUrl, stage, '', value.solution.id, 'MigrationStage'); }
      definition.releaseId = '';
      return this.save(definition, existing, value.contents,
        existing ? (existing.captures || []).filter(capture => definition.resources.some(resource => resource.id === capture.resourceId)) : [],
        platformUploads, true, !!existing);
    }
    verifyPackage(value);
    definition.releaseId = '';
    return this.save(definition, existing, value.contents,
      existing ? (existing.captures || []).filter(capture => definition.resources.some(resource => resource.id === capture.resourceId)) : [],
      platformUploads, true, !!existing);
  }

  private async resetImportedConfiguration(stored: StoredSolution, ownedToken?: string, preserveLocal: boolean = false): Promise<StoredSolution> {
    const token = ownedToken || newId();
    if (!ownedToken) { await this.acquire(stored, token); }
    try {
      const record = await this.targetRegistry(stored.definition.id);
      if (record.value && record.value.targets.some(target => target.runId && target.runId !== token || !!target.executionDraft)) {
        throw new Error('Recover all retained destination work before resetting imported solution targets.');
      }
      if (preserveLocal) {
        const updatedRow = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
        if (updatedRow.RunId !== token) { throw new Error('Import update lock ownership changed. Inspect recovery before continuing.'); }
        await this.mergeRow(stored.rowId, updatedRow.__metadata.etag, { RunId: '', CurrentRelease: '' });
        return this.load(stored.rowId);
      }
      const configuration = await this.powerPlatformConfiguration(stored.definition.id);
      await this.writeFile(this.libraryUrl + '/power-platform-' + stored.definition.id + '.json',
        emptyPowerPlatformConfiguration(stored.definition.id), configuration.etag, stored.definition.id, 'PowerPlatformConfiguration');
      if (record.value) {
        const cleared = clone(record.value); cleared.targets = []; delete cleared.defaultTargetId;
        await this.writeFile(this.targetRegistryUrl(stored.definition.id), cleared, record.etag, stored.definition.id, 'DeploymentTargets');
      }
      const captures = await this.platformRecord<Object>('capture-' + stored.definition.id + '.json');
      if (captures.value) {
        await this.writeFile(this.captureUrl(stored.definition.id), { solutionId: stored.definition.id, target: this.storageWebUrl, captures: [] },
          captures.etag, stored.definition.id, 'CaptureRegistrations');
      }
      const row = await this.centralRequest<RegistryRow>(this.registryPath(stored.rowId));
      if (row.RunId !== token) { throw new Error('Import reset lock ownership changed. Inspect recovery before continuing.'); }
      await this.mergeRow(stored.rowId, row.__metadata.etag, { RunId: '', Bindings: '[]', CurrentRelease: '', LastApplied: '' });
      const central = new SharePointStore(this.client, this.storageWebUrl, this.prefix, this.definitionsName, this.diagnostics);
      await central.connect();
      return central.load(stored.rowId);
    } catch (error) {
      console.error('[SolutionInfrastructure] Import settings reset failed; inspect retained lock ' + token + '. No deployment is authorized.', error);
      throw error;
    }
  }

  private migrationTarget(): string {
    if (!this.targetContext) { throw new Error('Migration requires an explicitly registered, verified deployment target.'); }
    return targetFingerprint(this.targetContext);
  }
  private async migrationUpload(webUrl: string, folder: string, name: string, bytes: Uint8Array): Promise<void> {
    const body = new Uint8Array(bytes.length); body.set(bytes);
    const response = await this.client.post(webUrl + '/_api/web/getFolderByServerRelativeUrl(\'' + odata(folder) +
      "')/files/add(url='" + odata(name) + "',overwrite=false)", SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: body.buffer
      });
    if (!response.ok) { throw new Error('Migration upload failed or is uncertain (SharePoint ' + response.status + '). No overwrite/retry was attempted.'); }
  }
  private migrationStagePrefix(solutionId: string): string { return 'migration-stage-' + sha256(solutionId).slice(0, 32) + '-'; }
  public async migrationStages(solutionId: string, contentOnly: boolean = false): Promise<MigrationStage[]> {
    if (!/^[a-zA-Z0-9][a-zA-Z0-9_-]{0,79}$/.test(solutionId)) { throw new Error('Invalid solution identity.'); }
    const prefix = this.migrationStagePrefix(solutionId);
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
      "')/files?$select=Name&$filter=startswith(Name,'" + prefix + "')");
    const result: MigrationStage[] = [];
    for (const file of files) {
      if (!new RegExp('^' + prefix + '[a-f0-9]{64}\\.json$').test(file.Name)) { throw new Error('Invalid staged migration filename.'); }
      const stage = await this.centralRequest<MigrationStage>(filePath(this.libraryUrl + '/' + file.Name) + '/$value');
      if (!stage || stage.formatVersion !== 1 || stage.solutionId !== solutionId ||
        file.Name !== prefix + stage.archiveHash + '.json' || !isFinite(stage.size) || stage.size < 22 || stage.size > maxPackageBytes ||
        Math.floor(stage.size) !== stage.size) { throw new Error('Staged migration identity or size is invalid.'); }
      if ((stage.scope === 'deploymentContent') === contentOnly) { result.push(stage); }
    }
    return result.sort((left, right) => right.capturedAt.localeCompare(left.capturedAt));
  }
  private async readMigrationArchive(stage: MigrationStage): Promise<SolutionPackage> {
    if (!stage || !/^[a-f0-9]{64}$/.test(stage.archiveHash) || !isFinite(stage.size) ||
      stage.size < 22 || stage.size > maxPackageBytes) { throw new Error('Invalid staged migration archive.'); }
    const url = this.libraryUrl + '/migration-archive-' + stage.archiveHash + '.zip';
    const response = await this.client.get(this.storageWebUrl + '/_api' + filePath(url) + '/$value', SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' } });
    const length = response.headers.get('Content-Length');
    if (!response.ok || length && Number(length) !== stage.size) { throw new Error('Staged archive is missing or changed.'); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    if (bytes.length !== stage.size || sha256(bytes) !== stage.archiveHash) { throw new Error('Staged archive hash/size mismatch.'); }
    const value = await importPackage(bytes);
    if (!value.migration || value.solution.id !== stage.solutionId || value.migration.completeness !== 'complete' || value.migration.scope !== stage.scope) {
      throw new Error('The staged archive is not the selected complete migration.');
    }
    return value;
  }
  public async captureDeploymentContent(stored: StoredSolution, capturedAt?: string): Promise<DeploymentContentTransfer> {
    this.migrationTarget(); await this.assertStoredTarget(stored); await this.preflight();
    const solution = await this.release(stored);
    const draft = clone(stored.definition); draft.releaseId = '';
    const published = clone(solution); published.releaseId = '';
    if (!equal(draft, published)) { throw new Error('Save and publish the current content selection before capture.'); }
    const resources = solution.resources.filter(resource => resource.includeData === true);
    if (!resources.length || resources.some(resource => !resource.contentSource)) {
      throw new Error('Select at least one acquired list/library for deployment content.');
    }
    const source = resources[0].contentSource;
    if (resources.some(resource => resource.contentSource.webUrl !== source.webUrl ||
      resource.contentSource.siteId !== source.siteId || resource.contentSource.webId !== source.webId)) {
      throw new Error('A deployment-content transfer must use one acquired source web. Split resources from different source webs into separate solutions.');
    }
    if (resources.some(resource => resource.fields.some(field => field.type === 'Lookup' &&
      !resources.some(target => target.id === field.lookupResourceId)))) {
      throw new Error('Mark every lookup dependency for deployment content. Dependencies are never included silently.');
    }
    const targets = await this.deploymentTargets(solution.id);
    const context = targets.filter(target => equal(target.destination, {
      url: source.webUrl, siteId: source.siteId, webId: source.webId
    }))[0];
    if (!context) { throw new Error('Register the acquired source as a same-origin solution deployment target before live copy/export. Offline imports never fetch source URLs.'); }
    const sourceStore = await this.forTarget(context);
    const bindings: Binding[] = resources.map(resource => ({ resourceId: resource.id, listId: resource.contentSource.listId,
      url: resource.url, fields: clone(resource.contentSource.fields), views: {} }));
    const before = await this.load(stored.rowId);
    const contents = await this.packageContents(solution);
    const reader = new MigrationSource(sourceStore.migrationSource(),
      async () => { throw new Error('Deployment content does not capture pages.'); }, async () => []);
    const value = await reader.capture(contents, bindings, true);
    if (value.migration.source.siteId.toLowerCase() !== source.siteId.toLowerCase() ||
      value.migration.source.webId.toLowerCase() !== source.webId.toLowerCase()) { throw new Error('Acquired source web identity changed.'); }
    if (capturedAt) {
      value.migration.source.capturedAt = capturedAt;
      value.migration.fingerprint = migrationFingerprint(value.migration);
    }
    verifyPackage(value);
    await this.assertStoredTarget(stored);
    const current = await this.load(stored.rowId);
    if (current.draftEtag !== before.draftEtag || current.currentRelease !== before.currentRelease || current.targetEtag !== before.targetEtag ||
      current.runId !== before.runId) {
      throw new Error('The saved selection, release or destination changed during content capture.');
    }
    return { value, live: true, stage: { formatVersion: 1, scope: 'deploymentContent', solutionId: solution.id,
      archiveHash: deploymentContentFingerprint(value.migration), size: 0, capturedAt: value.migration.source.capturedAt } };
  }
  public async deploymentContentArchive(stage: MigrationStage): Promise<DeploymentContentTransfer> {
    const value = await this.readMigrationArchive(stage);
    if (value.migration.scope !== 'deploymentContent') { throw new Error('Choose a Deployment Content archive.'); }
    return { stage, value, live: false };
  }
  private liveContentFile(solutionId: string): string {
    return 'deployment-content-live-' + sha256(solutionId + ':' + this.migrationTarget()) + '.json';
  }
  public async liveDeploymentContentRecovery(stored: StoredSolution): Promise<DeploymentContentTransfer> {
    await this.assertStoredTarget(stored);
    const record = await this.platformRecord<{ stage: MigrationStage }>(this.liveContentFile(stored.definition.id));
    if (!record.value || !record.value.stage || record.value.stage.scope !== 'deploymentContent' ||
      record.value.stage.solutionId !== stored.definition.id) { throw new Error('No live content-copy recovery is recorded for this destination.'); }
    const transfer = await this.captureDeploymentContent(stored, record.value.stage.capturedAt);
    if (transfer.stage.archiveHash !== record.value.stage.archiveHash) {
      throw new Error('Live source content changed since the retained copy. Recovery is blocked; inspect the retained journal and destination. No create was retried.');
    }
    return transfer;
  }
  private async deploymentContentValue(transfer: DeploymentContentTransfer): Promise<SolutionPackage> {
    if (!transfer.live) { return (await this.deploymentContentArchive(transfer.stage)).value; }
    verifyPackage(transfer.value);
    if (transfer.value.migration.scope !== 'deploymentContent' || transfer.stage.scope !== 'deploymentContent' ||
      transfer.stage.solutionId !== transfer.value.solution.id || transfer.stage.archiveHash !== deploymentContentFingerprint(transfer.value.migration) ||
      transfer.stage.capturedAt !== transfer.value.migration.source.capturedAt) { throw new Error('Live content review identity changed. Capture again.'); }
    return transfer.value;
  }
  public async reviewDeploymentContent(stored: StoredSolution, transfer: DeploymentContentTransfer, mappings: MigrationMapping): Promise<MigrationReview> {
    await this.assertStoredTarget(stored);
    return this.reviewMigrationValue(stored, transfer.stage, mappings, await this.deploymentContentValue(transfer));
  }
  public async copyDeploymentContent(stored: StoredSolution, transfer: DeploymentContentTransfer, approved: MigrationReview,
    confirmation: string, onProgress: (report: RunReport) => void): Promise<void> {
    this.validateMigrationApproval(stored, transfer.stage, approved, confirmation);
    await this.assertStoredTarget(stored);
    let value = await this.deploymentContentValue(transfer);
    const verify = async (currentStored: StoredSolution = stored): Promise<void> => {
      const current = await this.captureDeploymentContent(currentStored, transfer.stage.capturedAt);
      if (current.stage.archiveHash !== transfer.stage.archiveHash) {
        throw new Error('Source content changed after review. No changed source payload was accepted; inspect any retained destination work.');
      }
      value = current.value;
    };
    if (transfer.live) { await verify(); }
    await this.restoreMigrationValue(stored, transfer.stage, approved, confirmation, onProgress, value, transfer.live ? verify : undefined);
  }
  public async exportMigration(stored: StoredSolution, includeIssues: boolean = false): Promise<SolutionPackage> {
    this.migrationTarget(); await this.assertStoredTarget(stored); await this.preflight();
    const before = await this.load(stored.rowId);
    if (before.draftEtag !== stored.draftEtag || before.runId) { throw new Error('Save/reload the unlocked source before complete capture.'); }
    const schema = makePlan(stored.definition, this.webUrl,
      await this.solutionInventory(stored.definition, stored.bindings, stored.captures), stored.bindings, false);
    if (schema.blockers.length || schema.operations.length) {
      throw new Error('The saved source schema is not the verified live schema. Recapture/register and review/apply it before complete migration export.');
    }
    const source = new MigrationSource(this.migrationSource(),
      (page, solution, uploads, bindings) => this.capturePage(page.serverRelativeUrl, solution, uploads, bindings),
      async solution => {
        const plan = await this.validatePages(solution, stored.bindings);
        return plan.blockers;
      });
    const contents = await this.packageContents(stored.definition);
    let issueFingerprint = '';
    let evidenceFingerprint = '';
    if (includeIssues) {
      if (!await this.issues.connect()) { throw new Error('Tracker must be initialized before selected issue/comment/evidence migration.'); }
      const evidence = await this.issues.evidenceReview(stored.definition.id, 'all');
      evidenceFingerprint = sha256(JSON.stringify(evidence));
      contents.operations = await this.exportedOperations(stored, 'all', false, false);
      issueFingerprint = sha256(JSON.stringify(contents.operations.issues));
      contents.issueAttachments = await this.issues.packageEvidence(contents.operations.issues, evidence);
    }
    const result = await source.capture(contents, stored.bindings);
    if (includeIssues && sha256(JSON.stringify((await this.exportedOperations(stored, 'all', false, false)).issues)) !== issueFingerprint) {
      throw new Error('Selected issues/comments changed during capture. No complete migration ZIP was emitted.');
    }
    if (includeIssues && sha256(JSON.stringify(await this.issues.evidenceReview(stored.definition.id, 'all'))) !== evidenceFingerprint) {
      throw new Error('Selected issue evidence changed during capture. No complete migration ZIP was emitted.');
    }
    const after = await this.load(stored.rowId);
    if (after.draftEtag !== before.draftEtag || after.targetEtag !== before.targetEtag || after.runId) {
      throw new Error('Source definition, bindings or target changed during capture. No complete archive was emitted.');
    }
    return result;
  }
  public async migrationPrincipal(id: number, kind: 'user' | 'group'): Promise<MigrationIdentity> {
    this.migrationTarget(); await this.verifyTarget();
    if (!isFinite(id) || id < 1 || Math.floor(id) !== id || ['user', 'group'].indexOf(kind) < 0) { throw new Error('Select an existing destination principal ID and kind.'); }
    const principal = await this.request<{ Id: number; Title: string; LoginName: string; PrincipalType: number }>(
      (kind === 'group' ? '/web/sitegroups/getbyid(' : '/web/getuserbyid(') + id + ')?$select=Id,Title,LoginName,PrincipalType');
    if (!principal || principal.Id !== id || principal.PrincipalType !== (kind === 'group' ? 8 : 1) ||
      typeof principal.Title !== 'string' || typeof principal.LoginName !== 'string') { throw new Error('Destination principal identity could not be verified. No identity was ensured or granted access.'); }
    return { id, kind, login: principal.LoginName, name: principal.Title };
  }
  public async migrationInventory(stored: StoredSolution, stage: MigrationStage): Promise<{ manifest: Object; mappings: MigrationMapping }> {
    if (stored.definition.id !== stage.solutionId) { throw new Error('Migration archive belongs to another solution.'); }
    const value = await this.readMigrationArchive(stage); const mappings: MigrationMapping = {};
    value.migration.principals.forEach(principal => { mappings[principal.key] = { id: 0, kind: principal.kind, login: '', name: principal.name }; });
    return { manifest: value.migration, mappings };
  }
  public async migrationIssueContents(stored: StoredSolution, stage: MigrationStage): Promise<SolutionPackage> {
    if (stored.definition.id !== stage.solutionId) { throw new Error('Migration archive belongs to another solution.'); }
    const value = await this.readMigrationArchive(stage);
    if (!value.operations || !value.operations.issues) { throw new Error('No issue/comment/evidence selection is present in this archive.'); }
    return value;
  }
  private migrationMappingUrl(solutionId: string, archiveHash: string): string {
    return this.libraryUrl + '/migration-mapping-' + sha256(solutionId + ':' + this.migrationTarget() + ':' + archiveHash) + '.json';
  }
  public async saveMigrationMappings(stored: StoredSolution, stage: MigrationStage, mappings: MigrationMapping): Promise<void> {
    await this.assertStoredTarget(stored); const value = await this.readMigrationArchive(stage);
    if (stored.definition.id !== stage.solutionId) { throw new Error('Migration archive belongs to another solution.'); }
    await this.migrationMappings(value, mappings);
    const url = this.migrationMappingUrl(stage.solutionId, stage.archiveHash);
    const filename = url.slice(url.lastIndexOf('/') + 1);
    const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
      "')/files?$select=Name,ETag&$filter=Name eq '" + filename + "'");
    const token = newId(); await this.acquire(stored, token);
    try {
      await this.writeFile(url, { archiveHash: stage.archiveHash, target: this.migrationTarget(), mappings: clone(mappings) },
        files.length ? files[0].ETag : '', stage.solutionId, 'MigrationMapping');
      const saved = await this.centralRequest<{ archiveHash: string; target: string; mappings: MigrationMapping }>(filePath(url) + '/$value');
      if (!saved || saved.archiveHash !== stage.archiveHash || saved.target !== this.migrationTarget() || !equal(saved.mappings, mappings)) {
        throw new Error('Migration mapping persistence could not be verified.');
      }
      await this.releaseLock(stored.rowId, token);
    } catch (error) {
      throw new Error(message(error) + ' Mapping-save lock retained: ' + token + '. No destination content or permissions were changed.');
    }
  }
  public async loadMigrationMappings(stored: StoredSolution, stage: MigrationStage): Promise<MigrationMapping> {
    await this.assertStoredTarget(stored);
    const value = await this.readMigrationArchive(stage);
    if (stored.definition.id !== stage.solutionId) { throw new Error('Migration archive belongs to another solution.'); }
    const saved = await this.centralRequest<{ archiveHash: string; target: string; mappings: MigrationMapping }>(
      filePath(this.migrationMappingUrl(stage.solutionId, stage.archiveHash)) + '/$value');
    if (!saved || saved.archiveHash !== stage.archiveHash || saved.target !== this.migrationTarget()) {
      throw new Error('Saved migration mappings belong to a changed archive/target. Reviews were not restored.');
    }
    await this.migrationMappings(value, saved.mappings);
    return clone(saved.mappings);
  }
  private async migrationMappings(value: SolutionPackage, mappings: MigrationMapping): Promise<void> {
    if (!mappings || Object.keys(mappings).length !== value.migration.principals.length) { throw new Error('Explicitly map every observed source principal; source identities are never automatically granted access.'); }
    const used: number[] = [];
    for (const principal of value.migration.principals) {
      const mapped = mappings[principal.key];
      if (!mapped || mapped.kind !== principal.kind || !equal(mapped, await this.migrationPrincipal(mapped.id, mapped.kind)) ||
        used.indexOf(mapped.id) >= 0) { throw new Error('Missing, duplicate, changed or incompatible destination principal mapping: ' + principal.name); }
      used.push(mapped.id);
    }
  }
  public async reviewMigrationMemberships(stored: StoredSolution, stage: MigrationStage, mappings: MigrationMapping): Promise<MigrationMembershipReview> {
    await this.assertStoredTarget(stored); await this.preflight();
    const value = await this.readMigrationArchive(stage);
    if (stage.solutionId !== stored.definition.id) { throw new Error('Migration belongs to another solution.'); }
    await this.migrationMappings(value, mappings);
    const review: MigrationMembershipReview = { archiveHash: stage.archiveHash, target: this.migrationTarget(), mappings: clone(mappings), groups: [], fingerprint: '' };
    for (const source of value.migration.principals.filter(principal => principal.kind === 'group')) {
      const mapped = mappings[source.key];
      const permissions = await this.request<PermissionResponse>('/web/effectiveBasePermissions');
      const mask = permissions.EffectiveBasePermissions || permissions;
      if (!new SPPermission({ Low: this.permissionWord(mask.Low), High: this.permissionWord(mask.High) }).hasPermission(SPPermission.managePermissions)) {
        throw new Error('Manage Permissions at the destination is required to review migration memberships.');
      }
      const before = (await this.collection<{ Id: number }>('/web/sitegroups/getbyid(' + mapped.id + ')/users?$select=Id')).map(member => member.Id).sort((a, b) => a - b);
      const desired = source.members.map(key => mappings[key].id).sort((a, b) => a - b);
      if (before.some(id => desired.indexOf(id) < 0)) { throw new Error('Destination group has additional members: ' + mapped.name + '. Migration never removes memberships. Choose an empty/exact reviewed group.'); }
      review.groups.push({ id: mapped.id, name: mapped.name, before, desired, add: desired.filter(id => before.indexOf(id) < 0) });
    }
    review.fingerprint = sha256(JSON.stringify(review)); return review;
  }
  public async applyMigrationMemberships(stored: StoredSolution, stage: MigrationStage, approved: MigrationMembershipReview,
    confirmation: string): Promise<void> {
    const current = await this.reviewMigrationMemberships(stored, stage, approved.mappings);
    if (current.fingerprint !== approved.fingerprint || confirmation !== stored.definition.name + ' @ ' + this.webUrl) {
      throw new Error('Membership changes require the exact separately reviewed destination, archive and confirmation.');
    }
    const token = newId(); await this.acquire(stored, token);
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'Migration memberships'), id: token,
      solutionId: stored.definition.id, releaseId: '', target: this.webUrl, started: new Date().toISOString(), finished: '',
      status: 'Running', error: '', operations: current.groups.reduce((result, group) => result.concat(group.add.map(id =>
        ({ key: group.id + ':' + id, label: 'Add destination user ' + id + ' to ' + group.name, status: 'Pending', error: '' }))), []),
      warnings: ['Archive SHA256: ' + stage.archiveHash, 'Separately approved membership mapping: ' + JSON.stringify(current)] };
    let etag = '';
    let runId = 0;
    const persist = async (): Promise<void> => {
      etag = await this.writeFile(this.reportUrl(token), report, etag, report.solutionId, 'Run');
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
    };
    try {
      if ((await this.reviewMigrationMemberships(await this.migrationLockedStored(stored, token), stage, approved.mappings)).fingerprint !== current.fingerprint) {
        throw new Error('Membership review changed while acquiring the lock.');
      }
      await persist();
      runId = await this.migrationRunIndex(report);
      for (const group of current.groups) {
        for (const id of group.add) {
          await this.lockedRow(stored.rowId, token); await this.verifyTarget();
          const member = Object.keys(current.mappings).map(key => current.mappings[key]).filter(principal => principal.id === id && principal.kind === 'user')[0];
          const operation = report.operations.filter(step => step.key === group.id + ':' + id)[0];
          const live = (await this.collection<{ Id: number }>('/web/sitegroups/getbyid(' + group.id + ')/users?$select=Id')).map(principal => principal.Id);
          if (live.some(existing => group.before.indexOf(existing) < 0 && !group.add.some(added => added === existing &&
            report.operations.some(step => step.key === group.id + ':' + added && step.status === 'Succeeded')))) { throw new Error('Destination group changed after review.'); }
          operation.status = 'Executing'; await persist();
          await this.request('/web/sitegroups/getbyid(' + group.id + ')/users', 'POST', JSON.stringify({
            __metadata: { type: 'SP.User' }, LoginName: member.login
          }));
          const members = await this.collection<{ Id: number }>('/web/sitegroups/getbyid(' + group.id + ')/users?$select=Id');
          if (!members.some(candidate => candidate.Id === id)) { throw new Error('Destination membership could not be verified.'); }
          operation.status = 'Succeeded'; await persist();
        }
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist(); await this.releaseLock(stored.rowId, token);
    } catch (error) {
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      report.operations.filter(step => step.status === 'Executing').forEach(step => { step.status = 'Uncertain'; step.error = report.error; });
      try { await persist(); } catch (journalError) { console.error('[SolutionInfrastructure] Migration membership journal could not be saved.', journalError); }
      throw new Error(report.error + ' Membership run lock retained: ' + token + '. Inspect membership before explicit lock recovery and review again.');
    }
  }
  private async migrationSecurity(stored: StoredSolution, stage: MigrationStage, value: SolutionPackage, mappings: MigrationMapping): Promise<string> {
    if (value.migration.scope === 'deploymentContent') {
      const desired = await this.release(stored);
      const review = await this.security.review(desired, stored.bindings, stored.groupMappings || {});
      if (solutionSecurityNeedsApply(review)) {
        throw new Error('Compare and apply the solution-defined destination security before copying content. ' + review.blockers.join('; '));
      }
      const destinationStates: Object[] = [review.fingerprint];
      for (const resource of value.migration.resources) {
        const target = await this.resolveSecurityTarget(desired, 'resource', resource.resourceId, stored.bindings, false);
        destinationStates.push({ target, inheritance: await this.request(target.path + '?$select=HasUniqueRoleAssignments'),
          assignments: await this.collection(target.path + '/roleassignments?$expand=Member,RoleDefinitionBindings') });
      }
      return sha256(JSON.stringify(destinationStates));
    }
    const membership = await this.reviewMigrationMemberships(stored, stage, mappings);
    if (membership.groups.some(group => group.add.length > 0)) { throw new Error('Destination group memberships differ. Review/apply memberships separately before reviewing content restore.'); }
    const states: Object[] = [membership];
    for (const source of value.migration.security) {
      const parts = source.scope.split(':');
      const target = await this.resolveSecurityTarget(value.solution, parts[0] === 'page' ? 'page' : 'resource', parts[1], stored.bindings, false);
      const inheritance = await this.request<{ HasUniqueRoleAssignments: boolean }>(target.path + '?$select=HasUniqueRoleAssignments');
      const assignments = await this.collection<{ Member: { Id: number }; RoleDefinitionBindings: { results: { BasePermissions: { Low: string; High: string } }[] } }>(
        target.path + '/roleassignments?$expand=Member,RoleDefinitionBindings');
      const normalize = (entries: { id: number; masks: string[] }[]): string => JSON.stringify(entries.map(entry =>
        ({ id: entry.id, masks: entry.masks.slice().sort() })).sort((left, right) => left.id - right.id));
      const actual = normalize(assignments.map(assignment => ({ id: assignment.Member.Id,
        masks: assignment.RoleDefinitionBindings.results.map(role => String(role.BasePermissions.Low) + ':' + String(role.BasePermissions.High)) })));
      const desired = normalize(source.grants.map(grant => ({ id: mappings[grant.principal].id,
        masks: grant.roles.map(role => role.low + ':' + role.high) })));
      if (inheritance.HasUniqueRoleAssignments !== source.unique || actual !== desired) {
        throw new Error(source.scope + ': destination inheritance/ACL differs from the explicit source-to-destination mapping. Use the existing separately reviewed Security/Apply workflow (or administrator review), then re-review migration. Migration content restore never changes ACLs.');
      }
      states.push({ scope: source.scope, target, inheritance, actual });
    }
    return sha256(JSON.stringify(states));
  }
  private migrationJournalUrl(solutionId: string, archiveHash: string): string {
    return this.libraryUrl + '/migration-restore-' + sha256(solutionId + ':' + this.targetContext.id + ':' + archiveHash) + '.json';
  }
  private async migrationRunIndex(report: RunReport): Promise<number> {
    const path = listPath(this.prefix + 'Runs') + '/items';
    const rows = await this.centralCollection<RunSummary>(path + "?$filter=Title eq '" + report.id + "'&$top=2");
    if (rows.length > 1 || rows.some(row => row.SolutionId !== report.solutionId || row.TargetWeb !== report.target ||
      row.ReleaseId !== report.releaseId || row.ReportUrl !== this.reportUrl(report.id))) {
      throw new Error('Migration run index identity is ambiguous or belongs to another destination.');
    }
    if (rows.length) { return rows[0].Id; }
    return (await this.centralRequest<{ Id: number }>(path, 'POST', JSON.stringify({
      __metadata: { type: this.runsType }, Title: report.id, SolutionId: report.solutionId, ReleaseId: report.releaseId,
      Status: report.status, TargetWeb: report.target, ReportUrl: this.reportUrl(report.id)
    }))).Id;
  }
  private async migrationLockedStored(stored: StoredSolution, token: string): Promise<StoredSolution> {
    await this.lockedRow(stored.rowId, token);
    const current = await this.load(stored.rowId);
    if (!equal(current.definition, stored.definition) || !equal(current.bindings, stored.bindings) ||
      current.currentRelease !== stored.currentRelease || current.draftEtag !== stored.draftEtag) {
      throw new Error('Migration design, release or bindings changed while acquiring/holding the solution lock.');
    }
    return current;
  }
  public async reviewMigration(stored: StoredSolution, stage: MigrationStage, mappings: MigrationMapping): Promise<MigrationReview> {
    await this.assertStoredTarget(stored);
    const value = await this.readMigrationArchive(stage);
    if (value.migration.scope) { throw new Error('Review selected deployment content through Copy Content, not strict Current-State Migration.'); }
    return this.reviewMigrationValue(stored, stage, mappings, value);
  }
  private async reviewMigrationValue(stored: StoredSolution, stage: MigrationStage, mappings: MigrationMapping, value: SolutionPackage): Promise<MigrationReview> {
    await this.assertStoredTarget(stored); await this.preflight(); await this.checkEnvironment(true);
    verifyPackage(value);
    const contentOnly = value.migration.scope === 'deploymentContent';
    if (contentOnly && (value.migration.source.webUrl === this.webUrl ||
      value.migration.source.webId.toLowerCase() === this.targetContext.destination.webId.toLowerCase() &&
      value.migration.source.siteId.toLowerCase() === this.targetContext.destination.siteId.toLowerCase())) {
      throw new Error('Content source and destination must be different native webs.');
    }
    if (stage.solutionId !== stored.definition.id) { throw new Error('Staged archive belongs to another solution.'); }
    const solution = await this.release(stored);
    const source = clone(value.solution); source.releaseId = '';
    const destination = clone(solution); destination.releaseId = '';
    if (!equal(source, destination)) { throw new Error('Publish the exact staged definition before restoration. Destination bindings/page paths stay environment-local.'); }
    const plan = await this.compare(stored, false);
    if (plan.blockers.length || plan.operations.length) { throw new Error('Apply/verify the published infrastructure first, with cleanup disabled.'); }
    await this.migrationMappings(value, mappings); migrationRows(value.migration);
    const review: MigrationReview = { archiveHash: stage.archiveHash, manifest: value.migration.fingerprint, definition: sha256(JSON.stringify(solution)),
      target: this.migrationTarget(), releaseId: solution.releaseId, mappings: clone(mappings), containers: [], urlMappings: [], security: '', blockers: [], fingerprint: '' };
    for (const resource of value.migration.resources) {
      const binding = stored.bindings.filter(candidate => candidate.resourceId === resource.resourceId)[0];
      await this.assertClaim(solution.id, binding);
      const path = this.listByBinding(binding);
      const native = await this.request<ListRow>(path + '?$select=Id,ItemCount,BaseTemplate,RootFolder/ServerRelativeUrl,ListItemEntityTypeFullName,ContentTypesEnabled,ForceCheckout,EnableModeration,EnableAttachments&$expand=RootFolder');
      if (native.ContentTypesEnabled || native.ForceCheckout || native.EnableModeration ||
        native.EnableAttachments === false && value.migration.files.some(file => file.resourceId === resource.resourceId && file.kind === 'attachment')) {
        throw new Error('Destination content types, required checkout, moderation or disabled attachments block the supported current-state restore.');
      }
      if (native.ItemCount !== 0 || (await this.collection<{ Id: number }>(path + '/items?$select=Id&$top=1')).length) {
        throw new Error('Migration requires empty owned destination containers: ' + resource.resourceId + '. Existing content is never merged, overwritten or deleted.');
      }
      const fields = await this.collection<FieldRow>(path + '/fields');
      if (dataFields(solution.resources.filter(candidate => candidate.id === resource.resourceId)[0]).some(field =>
        field.internalName === 'SIMMigrationKey')) { throw new Error('SIMMigrationKey is reserved migration identity metadata, not a portable business field.'); }
      const markerId = migrationMarkerId(solution.id, resource.resourceId);
      const marker = fields.filter(field => field.InternalName === 'SIMMigrationKey')[0];
      if (marker) { this.verifyMigrationMarker(marker, markerId, solution.id, resource.resourceId); }
      for (const field of dataFields(solution.resources.filter(candidate => candidate.id === resource.resourceId)[0])) {
        const actual = fields.filter(candidate => candidate.InternalName === field.internalName)[0];
        if (!actual || actual.TypeAsString !== field.type || actual.ReadOnlyField || actual.Hidden || actual.EntityPropertyName !== field.internalName ||
          field.id !== '$title' && (!binding.fields[field.id] || actual.Id.toLowerCase() !== binding.fields[field.id].id.toLowerCase())) {
          throw new Error('Destination metadata is not the exact writable bound field: ' + field.internalName);
        }
        if (field.type === 'Lookup' && (actual.LookupList || '').replace(/[{}]/g, '').toLowerCase() !==
          stored.bindings.filter(candidate => candidate.resourceId === field.lookupResourceId)[0].listId.toLowerCase()) {
          throw new Error('Destination lookup target is not the reviewed logical resource.');
        }
      }
      const designNames = dataFields(solution.resources.filter(candidate => candidate.id === resource.resourceId)[0]).map(field => field.internalName);
      if (fields.some(field => field.Required && !field.ReadOnlyField && !field.Hidden && !field.DefaultValue &&
        designNames.indexOf(field.InternalName) < 0 && ['FileLeafRef', 'ContentType'].indexOf(field.InternalName) < 0)) {
        throw new Error('Destination has required metadata outside the migration schema.');
      }
      review.containers.push({ resourceId: resource.resourceId, listId: native.Id, root: native.RootFolder.ServerRelativeUrl,
        entityType: native.ListItemEntityTypeFullName, markerId, markerExists: !!marker, fingerprint: this.migrationSchema(native, fields) });
      review.urlMappings.push({ source: resource.sourceRoot, destination: native.RootFolder.ServerRelativeUrl });
      review.urlMappings.push({ source: new URL(value.migration.source.webUrl).origin + resource.sourceRoot,
        destination: new URL(this.webUrl).origin + native.RootFolder.ServerRelativeUrl });
    }
    solution.pages.forEach(page => {
      review.urlMappings.push({ source: page.serverRelativeUrl, destination: this.destinationPage(page) });
      review.urlMappings.push({ source: new URL(value.migration.source.webUrl).origin + page.serverRelativeUrl,
        destination: new URL(this.webUrl).origin + this.destinationPage(page) });
    });
    const sourcePath = new URL(value.migration.source.webUrl).pathname.replace(/\/$/, '') + '/';
    value.migration.resources.forEach(resource => resource.rows.forEach(row => Object.keys(row.values).forEach(id => {
      const field = dataFields(solution.resources.filter(candidate => candidate.id === resource.resourceId)[0]).filter(candidate => candidate.id === id)[0];
      const raw = row.values[id];
      const url = raw as { url?: string };
      if (field.type === 'URL' && url && url.url) {
        const parsed = new URL(url.url, value.migration.source.webUrl);
        const local = parsed.origin === new URL(value.migration.source.webUrl).origin &&
          parsed.pathname.indexOf(sourcePath) === 0;
        if (local && (parsed.search || parsed.hash || !review.urlMappings.some(mapping => url.url === mapping.source ||
          url.url.indexOf(mapping.source + '/') === 0))) {
          throw new Error('A source-local URL field cannot be safely relocated (unmapped path, item-ID query or fragment): ' + field.internalName);
        }
      } else if (typeof raw === 'string' && (raw.indexOf(value.migration.source.webUrl) >= 0 || raw.indexOf(sourcePath) >= 0)) {
        throw new Error('A text/HTML field embeds a source-local reference requiring explicit supported relocation: ' + field.internalName);
      }
    })));
    if (!contentOnly) {
      const pages = await this.reviewPages(stored);
      if (pages.blockers.length || pages.pages.some(page => page.action !== 'Unchanged')) {
        throw new Error('Restore/verify the refreshed captured pages and assets through the existing separately reviewed Pages workflow before content restore.');
      }
    }
    review.security = await this.migrationSecurity(stored, stage, value, mappings);
    review.fingerprint = migrationReviewFingerprint(review); return review;
  }
  private verifyMigrationMarker(field: FieldRow, id: string, solutionId: string, resourceId: string): void {
    if (field.Id.toLowerCase() !== id.toLowerCase() || field.InternalName !== 'SIMMigrationKey' || field.TypeAsString !== 'Text' ||
      field.ReadOnlyField || field.Hidden || field.Indexed !== true || field.EnforceUniqueValues !== true ||
      field.Description !== 'SolutionInfrastructure migration identity ' + solutionId + ':' + resourceId) {
      throw new Error('Migration marker field/claim differs from its reviewed immutable identity. No marker was adopted.');
    }
  }
    private migrationSchema(native: ListRow, fields: FieldRow[]): string {
      return sha256(JSON.stringify({ id: native.Id, root: native.RootFolder.ServerRelativeUrl, entityType: native.ListItemEntityTypeFullName,
        template: native.BaseTemplate, contentTypes: native.ContentTypesEnabled, checkout: native.ForceCheckout,
        moderation: native.EnableModeration, attachments: native.EnableAttachments,
        fields: fields.filter(field => field.InternalName !== 'SIMMigrationKey').map(field => ({
          id: field.Id, name: field.InternalName, type: field.TypeAsString, property: field.EntityPropertyName,
          required: field.Required, hidden: field.Hidden, readonly: field.ReadOnlyField, schema: field.SchemaXml
        })).sort((left, right) => left.id.localeCompare(right.id)) }));
    }
    public async migrationRecovery(stored: StoredSolution, stage: MigrationStage): Promise<{ token: string; journal: MigrationJournal }> {
      this.migrationTarget(); await this.assertStoredTarget(stored);
      const url = this.migrationJournalUrl(stored.definition.id, stage.archiveHash);
      const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
        "')/files?$select=Name&$filter=Name eq '" + odata(url.slice(url.lastIndexOf('/') + 1)) + "'");
      if (!files.length) { return undefined; }
      const record = await this.centralRequest<{ token: string; journal: MigrationJournal }>(filePath(url) + '/$value');
      if (!record || !/^[a-f0-9]{32}$/.test(record.token) || !record.journal ||
        record.journal.review.target !== this.migrationTarget() || record.journal.archiveHash !== stage.archiveHash ||
        record.journal.review.fingerprint !== migrationReviewFingerprint(record.journal.review)) { throw new Error('Migration recovery record has an invalid target/archive/review identity.'); }
      return record;
    }
    private validateMigrationApproval(stored: StoredSolution, stage: MigrationStage, approved: MigrationReview, confirmation: string): void {
      if (confirmation !== stored.definition.name + ' @ ' + this.webUrl || approved.target !== this.migrationTarget() ||
        approved.archiveHash !== stage.archiveHash || approved.fingerprint !== migrationReviewFingerprint(approved)) {
        throw new Error('Restore requires the exact solution @ destination URL, archive hash and reviewed marker/container/principal identities.');
      }
    }
    public async restoreMigrationContent(stored: StoredSolution, stage: MigrationStage, approved: MigrationReview,
      confirmation: string, onProgress: (report: RunReport) => void): Promise<void> {
      this.validateMigrationApproval(stored, stage, approved, confirmation);
      await this.assertStoredTarget(stored);
      const value = await this.readMigrationArchive(stage);
      if (value.migration.scope) { throw new Error('Restore deployment content through Copy Content, not strict Current-State Migration.'); }
      return this.restoreMigrationValue(stored, stage, approved, confirmation, onProgress, value);
    }
    private async restoreMigrationValue(stored: StoredSolution, stage: MigrationStage, approved: MigrationReview,
      confirmation: string, onProgress: (report: RunReport) => void, value: SolutionPackage, verifySource?: (current: StoredSolution) => Promise<void>): Promise<void> {
      this.validateMigrationApproval(stored, stage, approved, confirmation);
      await this.assertStoredTarget(stored); await this.preflight();
      verifyPackage(value);
      const contentOnly = value.migration.scope === 'deploymentContent';
      const solution = await this.release(stored);
      if (sha256(JSON.stringify(solution)) !== approved.definition || approved.releaseId !== stored.currentRelease) {
        throw new Error('Published migration definition/release changed. No restoration was started.');
      }
      let record = await this.migrationRecovery(stored, stage);
      let journal: MigrationJournal;
      let token: string;
      if (record) {
        if (record.journal.review.fingerprint !== approved.fingerprint || record.journal.completed && stored.runId !== record.token) {
          throw new Error(record.journal.completed ? 'This archive is already restored to this target. It will not be replayed.' : 'Resume requires the original durable reviewed mappings.');
        }
        token = record.token; journal = record.journal;
        await this.lockedRow(stored.rowId, token);
      } else {
        const current = await this.reviewMigrationValue(stored, stage, approved.mappings, value);
        if (current.fingerprint !== approved.fingerprint) { throw new Error('Migration destination changed after review. Review again.'); }
        token = newId(); await this.acquire(stored, token);
        journal = newMigrationJournal(current, value.migration); record = { token, journal };
      }
      const report: RunReport = { ...this.runMetadata(stored, 'snapshot', 'Migration content'), id: token,
        solutionId: stored.definition.id, releaseId: solution.releaseId, target: this.webUrl, started: new Date().toISOString(),
        finished: '', status: 'Running', error: '', operations: [], warnings: [
          'Archive SHA256: ' + stage.archiveHash, 'Manifest: ' + approved.manifest,
          'Content restore does not change ACLs. Pages/assets and security must be separately deployed and verified.',
          'Recovery: reopen Documents > Current-state migration, select this archive, load retained review, and resume. Do not release this lock to retry uncertain creates.'
        ] };
      const journalUrl = this.migrationJournalUrl(solution.id, stage.archiveHash);
      const getEtag = async (url: string): Promise<string> => {
        const files = await this.centralCollection<{ Name: string; ETag: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
          "')/files?$select=Name,ETag&$filter=Name eq '" + odata(url.slice(url.lastIndexOf('/') + 1)) + "'");
        return files.length ? files[0].ETag : '';
      };
      let journalEtag = await getEtag(journalUrl); let reportEtag = await getEtag(this.reportUrl(token)); let runId = 0;
      const persist = async (): Promise<void> => {
        report.operations = journal.steps.map(step => ({ key: step.key, label: step.key, status: step.status, error: '' }));
        journalEtag = await this.writeFile(journalUrl, { token, journal }, journalEtag, solution.id, 'MigrationRestore', solution.releaseId);
        reportEtag = await this.writeFile(this.reportUrl(token), report, reportEtag, solution.id, 'Run', solution.releaseId);
        if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
          JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
        onProgress(clone(report));
      };
      try {
        await this.lockedRow(stored.rowId, token); await this.verifyTarget();
        const lockedStored = await this.migrationLockedStored(stored, token);
        await this.migrationMappings(value, approved.mappings);
        if (await this.migrationSecurity(lockedStored, stage, value, approved.mappings) !== approved.security) { throw new Error('Destination ACLs/memberships changed after review.'); }
        if (!contentOnly) {
          const pages = await this.reviewPages(lockedStored);
          if (pages.blockers.length || pages.pages.some(page => page.action !== 'Unchanged')) { throw new Error('Reviewed pages/assets changed.'); }
        }
        for (const container of approved.containers) {
          const binding = stored.bindings.filter(candidate => candidate.resourceId === container.resourceId)[0];
          await this.assertClaim(solution.id, binding);
          const native = await this.request<ListRow>(this.listByBinding(binding) +
            '?$select=Id,ItemCount,BaseTemplate,RootFolder/ServerRelativeUrl,ListItemEntityTypeFullName,ContentTypesEnabled,ForceCheckout,EnableModeration,EnableAttachments&$expand=RootFolder');
          const fields = await this.collection<FieldRow>(this.listByBinding(binding) + '/fields');
          if (native.Id !== container.listId || this.migrationSchema(native, fields) !== container.fingerprint) {
            throw new Error('Destination container/schema changed after migration review.');
          }
          const existing = await this.collection<{ Id: number; SIMMigrationKey?: string }>(this.listByBinding(binding) + '/items?$select=Id' +
            (fields.some(field => field.InternalName === 'SIMMigrationKey') ? ',SIMMigrationKey' : '') + '&$top=5001');
          const allowed = value.migration.resources.filter(resource => resource.resourceId === container.resourceId)[0].rows.map(row =>
            migrationRowMarker(stage.archiveHash, container.resourceId, row.sourceId));
          if (existing.length > 5000 || existing.some(item => !item.SIMMigrationKey || allowed.indexOf(item.SIMMigrationKey) < 0)) {
            throw new Error('Destination contains unmarked/foreign content. No collision was adopted, overwritten or deleted.');
          }
        }
        await persist();
        if (verifySource) {
          const liveUrl = this.libraryUrl + '/' + this.liveContentFile(solution.id);
          await this.writeFile(liveUrl, { stage }, await getEtag(liveUrl), solution.id, 'DeploymentContentSource', solution.releaseId);
        }
        runId = await this.migrationRunIndex(report);
        const transport = this.migrationRestoreTransport(lockedStored, value, token, persist, stage.archiveHash);
        await restoreMigration(solution, value.migration, journal, transport);
        if (await this.migrationSecurity(await this.migrationLockedStored(stored, token), stage, value, approved.mappings) !== approved.security) {
          throw new Error('Destination security changed during restore. Content is retained; complete certification is blocked.');
        }
        for (const container of approved.containers) {
          const rows = value.migration.resources.filter(resource => resource.resourceId === container.resourceId)[0].rows;
          const native = await this.request<{ ItemCount: number }>("/web/lists(guid'" + byId(container.listId) + "')?$select=ItemCount");
          if (native.ItemCount !== rows.length) { throw new Error('Destination row count differs after restore. Complete certification is blocked.'); }
          for (const row of rows.filter(candidate => candidate.kind === 'item')) {
            const step = journal.steps.filter(candidate => candidate.key === 'row:' + container.resourceId + ':' + row.sourceId)[0];
            const attachments = await this.collection<{ FileName: string }>("/web/lists(guid'" + byId(container.listId) +
              "')/items(" + step.itemId + ')/AttachmentFiles?$select=FileName');
            const expected = value.migration.files.filter(file => file.resourceId === container.resourceId &&
              file.sourceItemId === row.sourceId && file.kind === 'attachment').map(file => file.path).sort();
            if (!equal(attachments.map(file => file.FileName).sort(), expected)) { throw new Error('Unexpected or missing destination attachments. Complete certification is blocked.'); }
          }
        }
        if (verifySource) { await verifySource(await this.migrationLockedStored(stored, token)); }
        (journal.audit || []).forEach(result => {
          report.warnings.push('Metadata Preservation ' + result.key + ': ' + JSON.stringify(result));
        });
        report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist(); await this.releaseLock(stored.rowId, token);
      } catch (error) {
        journal.completed = false; report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
        try { await persist(); } catch (journalError) { console.error('[SolutionInfrastructure] Migration failure journal could not be saved.', journalError); }
        throw new Error(report.error + ' Migration run lock retained: ' + token + '. Resume the durable review; uncertain creates are never blindly retried.');
      }
    }
    private migrationRestoreTransport(stored: StoredSolution, value: SolutionPackage, token: string,
      persist: () => Promise<void>, archiveHash: string): MigrationRestoreTransport {
      const path = (container: MigrationContainer): string => "/web/lists(guid'" + byId(container.listId) + "')";
      const claim = async (container: MigrationContainer): Promise<void> => {
        const binding = stored.bindings.filter(candidate => candidate.resourceId === container.resourceId && candidate.listId === container.listId)[0];
        await this.assertClaim(stored.definition.id, binding);
      };
      const rowUrl = (container: MigrationContainer, row: MigrationRow): string => container.root + '/' + row.path;
      const read = async (container: MigrationContainer, row: MigrationRow, marker: string): Promise<DataItem> => {
        const response = await this.request<Collection<DataItem>>(path(container) + "/items?$select=*,FileRef,FSObjType,HasUniqueRoleAssignments&$filter=SIMMigrationKey eq '" + marker + "'&$top=2");
        if (!response || !Array.isArray(response.results) || response.__next || response.results.length > 1) { throw new Error('Migration identity is ambiguous.'); }
        const item = response.results[0];
        if (item && (!item.__metadata || !item.__metadata.etag || typeof item.Id !== 'number' || item.Id < 1 ||
          item.SIMMigrationKey !== marker || item.HasUniqueRoleAssignments !== false || item.FSObjType !== (row.kind === 'folder' ? 1 : 0) ||
          row.kind !== 'item' && item.FileRef !== rowUrl(container, row))) { throw new Error('Migration row identity does not match the reviewed marker/path.'); }
        return item;
      };
      const verifyValues = (item: DataItem, values: { [field: string]: Object }): boolean => Object.keys(values).every(name => {
        const expected = values[name]; const actual = item[name];
        const desired = expected as { results?: string[]; Url?: string; Description?: string };
        const current = actual as { results?: string[]; Url?: string; Description?: string };
        if (desired && desired.results) { return !!current && Array.isArray(current.results) && equal(current.results.slice().sort(), desired.results.slice().sort()); }
        if (desired && desired.Url) { return !!current && current.Url === desired.Url && (current.Description || '') === desired.Description; }
        return equal(actual, expected) || typeof expected === 'string' && /^\d{4}-\d\d-\d\dT/.test(expected) &&
          typeof actual === 'string' && Date.parse(actual) === Date.parse(expected);
      });
      const binary = (id: string): Uint8Array => value.migrationFiles.filter(file => file.fileId === id)[0].bytes;
      const verifyFile = async (url: string, size: number, hash: string): Promise<boolean> => {
        const files = await this.collection<{ Name: string; ServerRelativeUrl: string }>("/web/getFolderByServerRelativeUrl('" +
          odata(url.slice(0, url.lastIndexOf('/'))) + "')/files?$select=Name,ServerRelativeUrl");
        if (!files.some(file => file.ServerRelativeUrl === url)) { return false; }
        return sha256(await this.pageFileBytes(url, size)) === hash;
      };
      return {
        save: async () => persist(),
        guard: async () => { await this.lockedRow(stored.rowId, token); await this.assertStoredTarget(stored); await this.verifyTarget(); },
        audit: async (container, row, itemId, verifyOnly) => {
          await claim(container);
          const itemPath = path(container) + '/items(' + itemId + ')';
          const current = await read(container, row, migrationRowMarker(archiveHash, container.resourceId, row.sourceId));
          if (!current || current.Id !== itemId) { throw new Error('Preservation target identity changed.'); }
          return preserveContentMetadata(row.audit, container.resourceId + ':' + row.sourceId, itemId, verifyOnly, {
            user: async login => {
              const user = await this.request<{ Id: number; LoginName: string; PrincipalType: number }>(
                "/web/siteusers/getByLoginName(@login)?@login='" + odata(login) + "'&$select=Id,LoginName,PrincipalType");
              if (!user || user.PrincipalType !== 1 || !user.Id || typeof user.LoginName !== 'string') { throw new Error('Existing destination user could not be verified.'); }
              return user.LoginName;
            },
            write: async formValues => {
              await this.lockedRow(stored.rowId, token); await this.verifyTarget(); await claim(container);
              const response = await this.request<{ results?: { FieldName: string; HasException: boolean; ErrorMessage?: string }[];
                ValidateUpdateListItem?: { results: { FieldName: string; HasException: boolean; ErrorMessage?: string }[] } }>(
                itemPath + '/ValidateUpdateListItem', 'POST', JSON.stringify({ formValues, bNewDocumentUpdate: true }));
              return response && (response.results || response.ValidateUpdateListItem && response.ValidateUpdateListItem.results);
            },
            read: async warn => {
              const item = await this.request<{ Created: string; Modified: string; AuthorId: number; EditorId: number }>(
                itemPath + '?$select=Created,Modified,AuthorId,EditorId');
              const actual: { [field: string]: string } = { Created: item.Created, Modified: item.Modified };
              for (const person of [{ field: 'Author', id: item.AuthorId }, { field: 'Editor', id: item.EditorId }]) {
                try {
                  const user = await this.request<{ LoginName: string }>('/web/getuserbyid(' + person.id + ')?$select=LoginName');
                  if (!user || typeof user.LoginName !== 'string' || !user.LoginName) { throw new Error('Destination metadata account is unverifiable.'); }
                  actual[person.field] = user.LoginName;
                } catch (error) {
                  console.error('[SolutionInfrastructure] Optional metadata account reread failed.', error);
                  warn(person.field + ': destination identity could not be reread; other metadata verification continued.');
                }
              }
              return actual;
            }
          });
        },
        marker: async (container, verifyOnly) => {
          await claim(container);
          const fields = await this.collection<FieldRow>(path(container) + '/fields');
          let marker = fields.filter(field => field.InternalName === 'SIMMigrationKey')[0];
          if (!marker) {
            if (verifyOnly) { throw new Error('Uncertain migration marker creation. No create was retried.'); }
            await this.request(path(container) + '/fields/createFieldAsXml', 'POST', JSON.stringify({
              parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: 8,
                SchemaXml: '<Field ID="{' + container.markerId + '}" Type="Text" Name="SIMMigrationKey" StaticName="SIMMigrationKey" ' +
                  'DisplayName="SIMMigrationKey" Indexed="TRUE" EnforceUniqueValues="TRUE" Description="SolutionInfrastructure migration identity ' +
                  stored.definition.id + ':' + container.resourceId + '" />' }
            }));
            marker = (await this.collection<FieldRow>(path(container) + '/fields')).filter(field => field.InternalName === 'SIMMigrationKey')[0];
          }
          if (!marker) { throw new Error('Migration marker was not created.'); }
          this.verifyMigrationMarker(marker, container.markerId, stored.definition.id, container.resourceId);
        },
        find: async (container, row, marker) => {
          const existing = await read(container, row, marker);
          if (row.kind !== 'item') {
            const collisions = await this.collection<{ Id: number }>(path(container) + "/items?$select=Id&$filter=FileRef eq '" + odata(rowUrl(container, row)) + "'");
            if (collisions.length) { return collisions[0].Id; }
          }
          return existing ? existing.Id : 0;
        },
        create: async (container, row, marker, values) => {
          await claim(container);
          const native = await this.request<ListRow>(path(container) +
            '?$select=Id,ItemCount,BaseTemplate,RootFolder/ServerRelativeUrl,ListItemEntityTypeFullName,ContentTypesEnabled,ForceCheckout,EnableModeration,EnableAttachments&$expand=RootFolder');
          if (this.migrationSchema(native, await this.collection<FieldRow>(path(container) + '/fields')) !== container.fingerprint) {
            throw new Error('Destination schema changed before a migration create. No row/file was written.');
          }
          const body = { __metadata: { type: container.entityType }, ...values, SIMMigrationKey: marker };
          if (row.kind === 'item') { await this.request(path(container) + '/items', 'POST', JSON.stringify(body)); return; }
          const url = rowUrl(container, row);
          if (row.kind === 'folder') {
            await this.request('/web/folders', 'POST', JSON.stringify({ __metadata: { type: 'SP.Folder' }, ServerRelativeUrl: url }));
          } else {
            const file = value.migration.files.filter(candidate => candidate.resourceId === container.resourceId &&
              candidate.sourceItemId === row.sourceId && candidate.kind === 'file')[0];
            await this.migrationUpload(this.webUrl, url.slice(0, url.lastIndexOf('/')), url.slice(url.lastIndexOf('/') + 1), binary(file.id));
          }
          const item = await this.request<DataItem>((row.kind === 'folder' ?
            "/web/getFolderByServerRelativeUrl('" + odata(url) + "')" : filePath(url)) + '/ListItemAllFields');
          await this.request(path(container) + '/items(' + item.Id + ')', 'MERGE', JSON.stringify(body), item.__metadata.etag);
        },
        verify: async (container, row, marker, values) => {
          const item = await read(container, row, marker);
          if (!item || !verifyValues(item, values)) { return 0; }
          if (row.kind === 'file') {
            const file = value.migration.files.filter(candidate => candidate.resourceId === container.resourceId &&
              candidate.sourceItemId === row.sourceId && candidate.kind === 'file')[0];
            if (!await verifyFile(rowUrl(container, row), file.size, file.sha256)) { return 0; }
          }
          return item.Id;
        },
        attachment: async (container, itemId, fileId, verifyOnly) => {
          await claim(container);
          const file = value.migration.files.filter(candidate => candidate.id === fileId)[0];
          const attachmentPath = path(container) + '/items(' + itemId + ')/AttachmentFiles';
          const attachments = await this.collection<{ FileName: string; ServerRelativeUrl: string }>(attachmentPath + '?$select=FileName,ServerRelativeUrl');
          const existing = attachments.filter(attachment => attachment.FileName.toLowerCase() === file.path.toLowerCase())[0];
          if (existing) { return sha256(await this.pageFileBytes(existing.ServerRelativeUrl, file.size)) === file.sha256; }
          if (verifyOnly) { return false; }
          const bytes = binary(fileId); const body = new Uint8Array(bytes.length); body.set(bytes);
          const response = await this.client.post(this.webUrl + '/_api' + attachmentPath + "/add(FileName='" + odata(file.path) + "')",
            SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: body.buffer });
          if (!response.ok) { throw new Error('Migration attachment write failed or is uncertain. No retry was attempted.'); }
          return true;
        }
      };
    }

  public async publishedReleases(stored: StoredSolution): Promise<ReleaseSummary[]> {
    const prefix = stored.definition.id + '-release-';
    const files = await this.centralCollection<{ Name: string; TimeCreated: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
      "')/files?$select=Name,TimeCreated&$filter=startswith(Name,'" + odata(prefix) + "')");
    return files.filter(file => file.Name.indexOf(prefix) === 0 && /^[a-f0-9]{32}\.json$/.test(file.Name.slice(prefix.length)))
      .map(file => ({ id: file.Name.slice(prefix.length, -5), created: file.TimeCreated }))
      .sort((a, b) => Date.parse(b.created) - Date.parse(a.created) || b.id.localeCompare(a.id));
  }

  public async publishedDefinition(stored: StoredSolution, releaseId: string): Promise<SolutionDefinition> {
    if (!/^[a-f0-9]{32}$/.test(releaseId)) { throw new Error('Invalid published release ID.'); }
    const result = await this.readDefinition(this.releaseUrl(stored.definition.id, releaseId));
    if (result.definition.id !== stored.definition.id || result.definition.releaseId !== releaseId) { throw new Error('Published release identity mismatch.'); }
    return result.definition;
  }

  public async history(stored: StoredSolution, resourceId: string = ''): Promise<HistoryEntry[]> {
    const url = resourceId ? this.resourceDraftUrl(stored.definition.id, resourceId) : this.draftUrl(stored.definition.id);
    const rows = await this.centralCollection<VersionRow>(filePath(url) + '/versions?$expand=CreatedBy');
    return rows.map(row => ({ id: row.ID, label: row.VersionLabel, created: row.Created, author: row.CreatedBy.Title }))
      .sort((a, b) => b.id - a.id);
  }

  public async historical(stored: StoredSolution, versionId: number): Promise<SolutionDefinition> {
    if (!isFinite(versionId) || Math.floor(versionId) !== versionId || versionId < 1) { throw new Error('Invalid version ID.'); }
    const value = await this.centralRequest<SolutionDefinition>(filePath(this.draftUrl(stored.definition.id)) + '/versions(' + versionId + ')/$value');
    const definition = parseSolution(JSON.stringify(value));
    if (definition.id !== stored.definition.id) { throw new Error('Historical solution identity mismatch.'); }
    return definition;
  }

  public async restore(stored: StoredSolution, definition: SolutionDefinition): Promise<StoredSolution> {
    const restored = clone(definition);
    restored.releaseId = '';
    restored.notes = 'Restored prior design. ' + restored.notes;
    if (stored.definition.pageFolderLocked) {
      restored.pageFolder = stored.definition.pageFolder;
      restored.pageFolderLocked = true;
      restored.pages.filter(page => page.create).forEach(page => {
        page.serverRelativeUrl = new URL(page.sourceWeb).pathname.replace(/\/$/, '') + '/SitePages/' + restored.pageFolder + '/' +
          page.serverRelativeUrl.slice(page.serverRelativeUrl.lastIndexOf('/') + 1);
      });
      restored.notes += ' Existing solution page folder retained.';
    }
    return this.save(restored, stored);
  }

  public async historicalResource(stored: StoredSolution, resourceId: string, versionId: number): Promise<ResourceDefinition> {
    if (!isFinite(versionId) || Math.floor(versionId) !== versionId || versionId < 1) { throw new Error('Invalid version ID.'); }
    const url = this.resourceDraftUrl(stored.definition.id, resourceId);
    const result = await this.centralRequest<ResourceDefinition>(filePath(url) + '/versions(' + versionId + ')/$value');
    const resource = parseResource(JSON.stringify(result));
    if (resource.id !== resourceId) { throw new Error('Historical resource identity mismatch.'); }
    return resource;
  }

  public async restoreResource(stored: StoredSolution, resource: ResourceDefinition): Promise<StoredSolution> {
    validateResource(resource);
    const design = clone(stored.definition);
    const index = design.resources.map(value => value.id).indexOf(resource.id);
    if (index < 0) { throw new Error('Restore the containing solution first if this resource has been removed.'); }
    design.resources[index] = clone(resource);
    design.notes = 'Restored resource design: ' + resource.name;
    return this.save(design, stored);
  }

  public async browseResources(): Promise<ResourcePickerEntry[]> {
    const lists = await this.lists();
    const rows = await this.centralCollection<RegistryRow>(this.registryPath() + '?$select=Id,Title,SolutionId,Bindings');
    const owners: { [id: string]: string } = {};
    for (const row of rows) {
      const bindings = await this.bindingsForRow(row);
      bindings.forEach(binding => owners[byId(binding.listId).toLowerCase()] = row.Title + ' / ' + binding.resourceId);
    }
    const root = new URL(this.webUrl).pathname.replace(/\/$/, '') + '/';
    const result: ResourcePickerEntry[] = [];
    lists.forEach(list => {
      if ((list.BaseTemplate !== 100 && list.BaseTemplate !== 101) || list.Description.indexOf('[SPS-SIM:') === 0 ||
        list.RootFolder.ServerRelativeUrl.toLowerCase().indexOf(root.toLowerCase()) !== 0) { return; }
      const resource = blankResource(); resource.kind = list.BaseTemplate === 100 ? 'list' : 'library';
      resource.url = list.RootFolder.ServerRelativeUrl.slice(root.length);
      try { validateResource(resource); } catch (error) {
        this.logDiagnostic('Picker excludes incompatible target ' + list.Title + ': ' + message(error)); return;
      }
      result.push({ id: byId(list.Id), title: list.Title, kind: resource.kind, url: list.RootFolder.ServerRelativeUrl,
        owner: owners[byId(list.Id).toLowerCase()] || '' });
    });
    return result.sort((a, b) => a.title.localeCompare(b.title) || a.id.localeCompare(b.id));
  }

  public solutionInventory(solution: SolutionDefinition, bindings: Binding[], captures: CaptureRegistration[] = [], cleanup: boolean = false): Promise<LiveResource[]> {
    return this.inventory(undefined, { solution, bindings, captures, cleanup });
  }

  public async inventory(listIds?: string[], scope?: {
    solution: SolutionDefinition; bindings: Binding[]; captures: CaptureRegistration[]; cleanup: boolean;
  }): Promise<LiveResource[]> {
    this.progress('inventoryMetadata');
    const result: LiveResource[] = [];
    const ids = listIds && listIds.map(id => byId(id).toLowerCase());
    if (ids && (!ids.length || ids.some((id, index) => ids.indexOf(id) !== index))) {
      throw new Error('Select distinct lists or libraries before reading their columns and views.');
    }
    const available = await this.lists();
    const lists = ids ? ids.map(id => {
      const selected = available.filter(list => byId(list.Id).toLowerCase() === id)[0];
      if (!selected) { throw new Error('A selected list or library is no longer available. Refresh the selection and try again.'); }
      return selected;
    }) : available;
    const root = new URL(this.webUrl).pathname.replace(/\/$/, '');
    const relevant = (list: ListRow): boolean => !scope ||
      scope.bindings.some(binding => binding.listId.toLowerCase() === list.Id.toLowerCase()) ||
      scope.captures.some(capture => capture.listId.toLowerCase() === list.Id.toLowerCase()) ||
      scope.solution.resources.some(resource => resourceTitle(scope.solution, resource).toLowerCase() === list.Title.toLowerCase() ||
        (root + '/' + resource.url).toLowerCase() === list.RootFolder.ServerRelativeUrl.toLowerCase());
    const detailedLists = lists.filter(relevant);
    const dependencyLists = scope && scope.cleanup ? lists.filter(list => !relevant(list)) : [];
    let detailedCount = 0;
    let dependencyCount = 0;
    for (const list of lists) {
      try {
        const storageTemplate = list.Title === this.prefix + 'Solutions' || list.Title === this.prefix + 'Runs' ? 100 :
          list.Title === this.definitionsName || list.Title === this.prefix + 'Documents' ? 101 : 0;
        const path = "/web/lists(guid'" + byId(list.Id) + "')";
        const detailed = relevant(list);
        if (detailed) { this.progress('fields', list.Title, detailedCount, detailedLists.length); } else if (scope.cleanup) {
          this.progress('lookupDependencies', list.Title, dependencyCount++, dependencyLists.length);
        }
        // Cleanup still needs incoming lookup dependencies from every list, not its unrelated XML/views.
        const fields = detailed ? await this.collection<FieldRow>(path + '/fields') : scope.cleanup ?
          await this.collection<FieldRow>(path + "/fields?$select=Id,InternalName,Title,TypeAsString,LookupList,LookupField&$filter=TypeAsString eq 'Lookup'") : [];
        const views: LiveView[] = [];
        if (detailed && (list.BaseTemplate === 100 || list.BaseTemplate === 101)) {
          const rows = await this.collection<ViewRow>(path + '/views?$select=Id,Title,RowLimit,ViewQuery,DefaultView');
          for (const view of rows) {
            this.progress('views', list.Title + ' / ' + view.Title, detailedCount, detailedLists.length);
            const fieldCollection = await this.request<{ Items: { results: string[] } }>(path + "/views(guid'" + byId(view.Id) + "')/viewFields");
            if (!fieldCollection.Items || !Array.isArray(fieldCollection.Items.results)) { throw new Error('View field response is unsupported on this farm: ' + list.Title + '/' + view.Title); }
            views.push({ id: view.Id, title: view.Title, rowLimit: view.RowLimit, query: view.ViewQuery || '', defaultView: view.DefaultView, fields: fieldCollection.Items.results,
              references: fieldReferences(view.ViewQuery, 'view "' + view.Title + '" (' + view.Id + ')') });
          }
        }
        result.push({
          id: list.Id, title: list.Title, url: list.RootFolder.ServerRelativeUrl, description: list.Description || '',
          kind: list.BaseTemplate === 100 ? 'list' : list.BaseTemplate === 101 ? 'library' : 'unsupported',
          versioning: list.EnableVersioning, itemCount: list.ItemCount,
          ...(list.BaseTemplate === 100 && [1, 2].indexOf(list.ReadSecurity) >= 0 && [1, 2, 4].indexOf(list.WriteSecurity) >= 0 ?
            { itemPrivacy: { read: list.ReadSecurity === 1 ? 'all' as 'all' : 'own' as 'own',
              write: list.WriteSecurity === 1 ? 'all' as 'all' : list.WriteSecurity === 2 ? 'own' as 'own' : 'none' as 'none' } } : {}),
          ...(storageTemplate > 0 && storageTemplate === list.BaseTemplate &&
            (list.Description || '').indexOf(this.marker()) === 0 ? { managerStorage: true } : {}),
          fields: fields.map(liveField), views
        });
        if (detailed) { detailedCount++; }
      } catch (error) {
        throw new Error('Cannot inspect list/library "' + list.Title + '" (' + list.Id + '): ' + message(error));
      }
    }
    this.progress('inventory', undefined, detailedCount, detailedLists.length);
    return result.sort((a, b) => a.id.localeCompare(b.id));
  }

  /** Read-only current-registry compliance evidence; never initializes, claims, locks or applies. */
  public async inspectCurrentWebSolution(stored: StoredSolution, inventory: LiveResource[]): Promise<CurrentWebInventoryInspection> {
    const observedAt = new Date().toISOString();
    const definition = clone(stored.definition);
    const bindings = clone(stored.bindings);
    const base = (value: StoredSolution): Object => ({
      definition: value.definition, bindings: value.bindings, etag: value.etag, draftEtag: value.draftEtag,
      captureEtag: value.captureEtag || '', captures: value.captures || [], currentRelease: value.currentRelease,
      ...(value.targetContext ? { targetContext: value.targetContext, targetEtag: value.targetEtag } : {})
    });
    const empty: CurrentWebInventoryInspection = {
      solutionId: definition.id, targetUrl: this.webUrl, observedAt,
      registryEtag: stored.etag, draftEtag: stored.draftEtag, captureEtag: stored.captureEtag || '',
      siteId: '', webId: '', pages: [], pageObservations: [], groupMappings: {}, claims: [], claimsComplete: false,
      dependencies: [], nativeStateChanged: false, errors: [], exclusions: [
        this.targetContext ? 'Ownership includes this native destination coordination registry; unrelated legacy registries and tenant-wide discovery are not certified.' :
          'Ownership exclusivity is checked within this configured Manager registry, not across unrelated registries or the tenant.',
        'Site-collection administrators are native administrator exceptions; other direct user grants are not assumed intentional.',
        'Custom/SPFx control code, external consumers and free-text operator prerequisites require supported/manual dependency evidence.',
        'Two matching observations detect intervening drift but do not provide a farm-wide transaction or continuous monitoring.'
      ]
    };
    try {
      if (this.targetContext) { assertTargetContext(this.targetContext, stored.targetContext); await this.verifyTarget(); }
      if (!equal(base(stored), base(await this.load(stored.rowId)))) {
        empty.nativeStateChanged = true; empty.errors.push('Saved design or mappings changed before inspection. Reload and analyze again.'); return empty;
      }
      const readTransport: AccessTransport = {
        request: <T>(path: string, method?: string, body?: string, etag?: string): Promise<T> => {
          if (method || body !== undefined || etag !== undefined) { throw new Error('Inventory security transport rejects every write request.'); }
          return this.request<T>(path);
        },
        collection: <T>(path: string) => this.collection<T>(path),
        manageLists: async () => { throw new Error('Inventory never authorizes provisioning.'); },
        managePermissions: async (path: string) => {
          const response = await this.request<PermissionResponse>(path + '/effectiveBasePermissions');
          const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
          if (!new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) })
            .hasPermission(SPPermission.managePermissions)) { throw new Error('Manage Permissions is required to inspect complete ACL evidence: ' + path); }
        },
        validateRole: (role: AccessRole, readOnly: boolean) => {
          const mask = role.BasePermissions;
          const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
          if (permissions.hasPermission(SPPermission.managePermissions) || readOnly &&
              [SPPermission.addListItems, SPPermission.editListItems, SPPermission.deleteListItems, SPPermission.manageLists, SPPermission.addAndCustomizePages]
                .some(permission => permissions.hasPermission(permission))) { throw new Error('Customized/elevated permission level requires manual review: ' + role.Name); }
        }
      };
      // Separate instance: Analyze must not invalidate an active deployment security review.
      const reader = new SolutionSecurityStore(readTransport, this.webUrl,
        (solution, kind, objectId, mapped) => this.resolveSecurityTarget(solution, kind, objectId, mapped, false),
        this.targetContext ? targetFingerprint(this.targetContext) : '',
        { read: url => this.privateFolderClaim(url), write: async () => { throw new Error('Analyze never writes folder ownership.'); } });
      const read = async (live: LiveResource[]): Promise<{ evidence: CurrentWebInventoryInspection; fingerprint: string }> => {
        const evidence = clone(empty);
        const nativePages: PageRegistration[] = [];
        const pageTokens: Object[] = [];
        const settings: Object[] = [];
        const web = await this.request<{ Id: string; Url: string }>('/web?$select=Id,Url');
        const site = await this.request<{ Id: string }>('/site?$select=Id');
        const guid = (value: string): boolean => typeof value === 'string' &&
          /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(value);
        if (!web || !site || !guid(web.Id) || !guid(site.Id) ||
            typeof web.Url !== 'string' || web.Url.replace(/\/$/, '').toLowerCase() !== this.webUrl.toLowerCase()) {
          throw new Error('Native site/web identity does not match the configured current web.');
        }
        evidence.siteId = site.Id; evidence.webId = web.Id;
        const registrations = await this.centralCollection<{ Id: number; SolutionId: string; Bindings: string }>(
          this.registryPath() + '?$select=Id,SolutionId,Bindings');
        const registeredBindings = await Promise.all(registrations.map(async row => {
          const mapped = await this.bindingsForRow(row);
          if (!row.SolutionId || typeof row.Id !== 'number') { throw new Error('Cannot verify registry-wide exclusive binding identities.'); }
          return { row, bindings: mapped };
        }));
        evidence.claimsComplete = true;
        for (const resource of definition.resources) {
          try {
            const mapped = bindings.filter(candidate => candidate.resourceId === resource.id);
            if (mapped.length !== 1) { throw new Error('Resource does not have one committed binding: ' + resource.id); }
            const binding = mapped[0];
            const claim = await this.existingClaim(binding.listId);
            evidence.claims.push({ kind: 'resource', objectId: claim ? claim.resourceId : resource.id, nativeId: binding.listId,
              url: binding.url, registered: true, ownerSolutionId: claim ? claim.solutionId : '' });
            if (claim && (!guid(claim.listId) || claim.listId.toLowerCase() !== binding.listId.toLowerCase())) {
              throw new Error('Native list identity and stored ownership claim disagree: ' + resource.id);
            }
            registeredBindings.filter(value => value.row.Id !== stored.rowId).forEach(value => value.bindings.filter(other =>
              other.listId.toLowerCase() === binding.listId.toLowerCase()).forEach(other => evidence.claims.push({
                kind: 'resource', objectId: other.resourceId, nativeId: binding.listId, url: other.url,
                registered: true, ownerSolutionId: value.row.SolutionId
              })));
            const path = "/web/lists(guid'" + byId(binding.listId) + "')";
            const state = await this.request<{ Id: string; ReadSecurity: number; WriteSecurity: number }>(path + '?$select=Id,ReadSecurity,WriteSecurity');
            if (!state || !guid(state.Id) || state.Id.toLowerCase() !== binding.listId.toLowerCase()) { throw new Error('Native list identity changed: ' + resource.id); }
            settings.push(state);
            if (state.ReadSecurity !== 1 || state.WriteSecurity !== 1) {
              evidence.errors.push('Unsupported or unresolved item-level ReadSecurity/WriteSecurity settings: ' + resource.id);
            }
          } catch (error) { evidence.claimsComplete = false; evidence.errors.push(message(error)); }
        }
        let catalog: AvailablePageControl[] = [];
        for (const page of definition.pages) {
          try {
            const scope = await this.resolveSecurityTarget(definition, 'page', page.id, bindings, false);
            const url = this.destinationPage(page);
            const file = await this.request<{ UniqueId: string; ETag: string; ServerRelativeUrl: string }>(
              filePath(url) + '?$select=UniqueId,ETag,ServerRelativeUrl');
            if (!file || !guid(file.UniqueId) || !file.ETag || file.ServerRelativeUrl !== url) { throw new Error('Native file identity is unresolved: ' + url); }
            const item = await this.readPageItem(url);
            this.verifyModernPage(item, url);
            if (typeof item.CanvasContent1 !== 'string') { throw new Error('Native page canvas is not inspectable: ' + url); }
            const markup = pageMarkup(item.CanvasContent1, typeof item.LayoutWebpartsContent === 'string' ? item.LayoutWebpartsContent : '');
            const claim = await this.pageClaim(url);
            evidence.pages.push({ pageId: page.id, nativeId: file.UniqueId, url, securityPath: scope.path });
            evidence.pageObservations.push({ id: page.id, title: item.Title, serverRelativeUrl: url,
              componentIds: markup.controls.map(control => control.id.toLowerCase()) });
            evidence.claims.push({ kind: 'page', objectId: claim ? claim.pageId : page.id, nativeId: file.UniqueId,
              url: claim ? claim.url : url, registered: true, ownerSolutionId: claim ? claim.solutionId : '' });
            nativePages.push({ ...page, sourceWeb: this.webUrl, serverRelativeUrl: url, canvas: markup.canvas,
              snapshot: { version: 1, layout: markup.layout, metadata: {}, fieldTypes: {}, archive: '',
                sourceWebId: web.Id, sourceSiteId: site.Id, assets: [], issues: markup.issues,
                resources: bindings.filter(binding => live.some(value => value.id.toLowerCase() === binding.listId.toLowerCase())).map(binding => ({
                  resourceId: binding.resourceId, listId: binding.listId, url: binding.url,
                  views: Object.keys(binding.views).reduce((views, id) => { views[id] = binding.views[id].id; return views; }, {} as { [id: string]: string })
                })) } });
            pageTokens.push({ file, scope: scope.path, canvas: item.CanvasContent1, layout: item.LayoutWebpartsContent || '',
              title: item.Title, contentType: item.ContentTypeId, application: item.ClientSideApplicationId });
          } catch (error) { evidence.claimsComplete = false; evidence.errors.push('Page ' + page.id + ': ' + message(error)); }
        }
        if (definition.pages.some(page => page.componentIds.length > 0) ||
            evidence.pageObservations.some(page => !!page.componentIds && page.componentIds.length > 0)) {
          try { catalog = pageCatalog(await this.request<Object>('/web/GetClientSideWebParts')); } catch (error) {
            catalog = undefined; evidence.errors.push('Cannot verify installed page controls: ' + message(error));
          }
        }
        try {
          const review = await reader.review(definition, bindings, stored.groupMappings || {});
          evidence.security = { review, principalKinds: {}, retainedAdministratorIds: [], descendantsComplete: review.blockers.length === 0 };
          review.groups.forEach(group => { if (group.native && !group.create) { evidence.groupMappings[group.logicalId] = group.native.Id; } });
          for (const scope of review.scopes) {
            try {
              if (!scope.target.path || scope.target.missing) { throw new Error('Security scope has no verified native identity.'); }
              const assignments = await this.collection<{ PrincipalId: number; Member: { Id: number; Title: string; PrincipalType: number };
                RoleDefinitionBindings: { results: AccessRole[] } }>(scope.target.path +
                '/roleassignments?$expand=Member,RoleDefinitionBindings');
              const compared = assignments.map(row => ({ principalId: row.PrincipalId, title: row.Member.Title,
                roleIds: row.RoleDefinitionBindings.results.map(role => role.Id) }));
              if (!securityAssignmentsEqual(compared, scope.current)) { throw new Error('Native ACL drifted while classifying its principals.'); }
              for (const assignment of assignments) {
                const principal = assignment.Member;
                if (!principal || principal.Id !== assignment.PrincipalId) { throw new Error('ACL principal identity is unresolved.'); }
                if (principal.PrincipalType === 8 || principal.PrincipalType === 4) { evidence.security.principalKinds[String(principal.Id)] = 'group'; } else if (principal.PrincipalType === 1) {
                  const user = await this.request<{ Id: number; PrincipalType: number; IsSiteAdmin: boolean }>(
                    '/web/siteusers/getbyid(' + principal.Id + ')?$select=Id,PrincipalType,IsSiteAdmin');
                  if (!user || user.Id !== principal.Id || user.PrincipalType !== 1 || typeof user.IsSiteAdmin !== 'boolean') {
                    throw new Error('Native administrator status is unresolved: ' + principal.Title);
                  }
                  evidence.security.principalKinds[String(principal.Id)] = user.IsSiteAdmin ? 'administrator' : 'user';
                  if (user.IsSiteAdmin && evidence.security.retainedAdministratorIds.indexOf(principal.Id) < 0) {
                    evidence.security.retainedAdministratorIds.push(principal.Id);
                  }
                } else { throw new Error('Unsupported ACL principal type: ' + principal.Title + ' (' + principal.PrincipalType + ')'); }
              }
            } catch (error) { evidence.errors.push('Security ' + scope.target.objectId + ': ' + message(error)); evidence.security.descendantsComplete = false; }
          }
        } catch (error) {
          console.error('[SolutionInfrastructure] Security evidence could not be verified; asset checks will continue.', error);
          evidence.errors.push('Security evidence Not Verified: ' + message(error));
        }
        evidence.livePages = nativePages;
        evidence.controlCatalog = catalog;
        const assetPlan = await this.validateAssets(definition);
        evidence.assetFolder = assetPlan.folderObservation;
        evidence.assetReferences = assetPlan.references;
        evidence.assetObservations = assetPlan.assets.map(asset => ({
          documentId: asset.document.id, url: asset.url, state: asset.state || 'not verified', reason: asset.reason || 'Asset bytes Not Verified.'
        }));
        evidence.dependencies = currentWebDependencyChecks(definition, bindings, live, nativePages, catalog, this.webUrl);
        return { evidence, fingerprint: pageFingerprint({ siteId: site.Id, webId: web.Id, settings,
          registrations: registeredBindings, claims: evidence.claims, pages: pageTokens, catalog,
          security: evidence.security, resources: inventoryReviewShape(live.filter(value => bindings.some(binding =>
            binding.listId.toLowerCase() === value.id.toLowerCase()))), assets: evidence.assetObservations,
          assetFolder: evidence.assetFolder, assetReferences: evidence.assetReferences, dependencies: evidence.dependencies, errors: evidence.errors }) };
      };
      const before = await read(inventory);
      const after = await read(await this.solutionInventory(definition, bindings, stored.captures));
      const latest = await this.load(stored.rowId);
      const result = before.evidence;
      if (before.fingerprint !== after.fingerprint || !equal(base(stored), base(latest))) {
        result.nativeStateChanged = true;
        result.errors.push('Native evidence, ownership, security, saved design or mappings changed during inspection. Analyze again.');
      }
      if (this.targetContext) {
        const remaining = (await this.deploymentTargets(definition.id)).filter(target => target.id !== this.targetContext.id);
        if (remaining.length) {
          result.errors.push('This current-destination analysis cannot certify solution-wide Managed status. Separately inspect every other registered target: ' +
            remaining.map(target => target.label + ' (' + target.destination.url + ')').join('; '));
        }
      }
      return result;
    } catch (error) { empty.errors.push(message(error)); return empty; }
  }

  public async observation(stored: StoredSolution): Promise<EnvironmentObservation> {
    const definition = stored.currentRelease ? await this.release(stored) : stored.definition;
    return observeEnvironment(definition, stored.bindings,
      await this.solutionInventory(definition, stored.bindings, stored.captures), this.webUrl, this.environment);
  }

  public async exportedOperations(stored: StoredSolution, issueMode: 'none' | 'all' | 'open', observation: boolean, history: boolean): Promise<OperationsPackage> {
    const result: OperationsPackage = { formatVersion: 1 };
    if (issueMode !== 'none') {
      if (!await this.issues.connect()) { throw new Error('Tracker is not initialized. Exclude issues explicitly or initialize it before export.'); }
      result.issues = await this.issues.export(stored.definition.id, issueMode);
    }
    if (observation) { result.observation = await this.observation(stored); }
    if (history) {
      const runs = await this.runs(stored.definition.id); const reports = await Promise.all(runs.map(run => this.readRun(run.Title)));
      result.history = reports.filter(report => deploymentKinds.indexOf(report.operationKind) >= 0).map(report => ({
        sourceRunId: report.id, releaseId: report.releaseId, target: report.target, environment: report.environment || 'Unconfigured',
        started: report.started, finished: report.finished, status: report.status, kind: report.operationKind
      }));
    }
    validateOperations(result, stored.definition.id); return result;
  }

  public async archiveOperations(stored: StoredSolution, operations: OperationsPackage): Promise<void> {
    if (this.targetContext && !stored.targetContext) {
      const central = new SharePointStore(this.client, this.storageWebUrl, this.prefix, this.definitionsName, this.diagnostics);
      await central.connect();
      return central.archiveOperations(stored, operations);
    }
    validateOperations(operations, stored.definition.id);
    const token = newId(); await this.acquire(stored, token);
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'OperationsImport'), id: token, solutionId: stored.definition.id,
      releaseId: '', target: this.webUrl, started: new Date().toISOString(), finished: new Date().toISOString(), status: 'Succeeded', error: '',
      transferredOperations: clone(operations), operations: [{ key: 'archive', label: 'Archive imported source metadata only; no destination deployment or issue mutation', status: 'Succeeded', error: '' }] };
    try {
      await this.writeFile(this.reportUrl(token), report, '', report.solutionId, 'Run');
      await this.centralRequest(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({ __metadata: { type: this.runsType },
        Title: token, SolutionId: report.solutionId, ReleaseId: '', Status: 'Succeeded', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token) }));
      await this.releaseLock(stored.rowId, token);
    } catch (error) {
      console.error('[SolutionInfrastructure] Source metadata archive failed; lock retained: ' + token, error);
      throw new Error('Definition import may already be saved. Source metadata archive failed; inspect lock ' + token + ': ' + message(error));
    }
  }

  public async importIssues(stored: StoredSolution, transfer: IssueTransfer, choices: IssueImportChoice[], confirmation: string,
    onProgress: (report: RunReport) => void, resumeId?: string, evidence: IssueAttachmentContent[] = []): Promise<RunReport> {
    if (!solutionNameMatches(confirmation, stored.definition.name)) { throw new Error('Confirm the solution name before importing issue records.'); }
    validateIssueTransfer(transfer, stored.definition.id);
    if (!await this.issues.connect() || !this.issues.canManage) { throw new Error('Initialize and secure tracker operator access before issue import.'); }
    if (choices.length !== transfer.issues.length || choices.some((choice, index) => !choice || choice.key !== transfer.issues[index].key ||
        ['keep', 'create', 'replace'].indexOf(choice.action) < 0)) { throw new Error('Resolve every issue import row explicitly.'); }
    choices.forEach((choice, index) => {
      if (choice.action !== 'keep') { validateAttachmentImport(choice.key, transfer.issues[index].attachments || [], choice.attachments, evidence); }
    });
    const fingerprint = sha256(JSON.stringify({ transfer, choices }));
    if (resumeId) {
      const previous = await this.readRun(resumeId);
      if (!previous.issueImport || previous.operationKind !== 'IssueImport' || previous.solutionId !== transfer.solutionId ||
        previous.target !== this.webUrl || previous.issueImport.fingerprint !== fingerprint ||
        sha256(JSON.stringify({ transfer: previous.issueImport.transfer, choices: previous.issueImport.choices })) !== fingerprint) {
        throw new Error('Import journal/target does not match this exact transfer and reviewed choices.');
      }
    } else {
      const conflicts = await this.issues.conflicts(transfer);
      if (conflicts.some((conflict, index) => choices[index].action === 'create' && !!conflict.existing ||
        choices[index].action === 'replace' && (!conflict.existing || conflict.existing.etag !== choices[index].etag ||
          conflict.existing.nativeGuid !== choices[index].nativeGuid))) { throw new Error('Issues changed after review. Refresh conflict resolution before importing.'); }
    }
    const token = newId();
    await this.acquire(stored, token);
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'IssueImport'), id: token, solutionId: transfer.solutionId, releaseId: '',
      target: this.webUrl, started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      issueImport: { transfer: clone(transfer), choices: clone(choices), fingerprint, ...(resumeId ? { resumedFrom: resumeId } : {}) },
      operations: choices.map(choice => ({ key: choice.key, label: choice.action + ': ' + transfer.issues.filter(issue => issue.key === choice.key)[0].title, status: 'Pending', error: '' })) };
    let etag = ''; let runId: number;
    const persist = async (): Promise<void> => {
      etag = await this.writeFile(this.reportUrl(token), report, etag, report.solutionId, 'Run');
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE', JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      onProgress(clone(report));
    };
    try {
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: '', Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      })); runId = run.Id;
      await persist();
      for (let index = 0; index < choices.length; index++) {
        await this.lockedRow(stored.rowId, token);
        report.operations[index].status = 'Executing'; await persist();
        await this.issues.importRecord(transfer, choices[index], fingerprint, !!resumeId, evidence);
        report.operations[index].status = 'Succeeded'; await persist();
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      await this.releaseLock(stored.rowId, token); return report;
    } catch (error) {
      report.status = 'Failed'; report.finished = new Date().toISOString(); report.error = message(error);
      report.operations.filter(operation => operation.status === 'Executing').forEach(operation => { operation.status = 'Uncertain'; operation.error = report.error; });
      console.error('[SolutionInfrastructure] Issue import stopped; lock retained: ' + token, error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Issue import failure journal could not be saved.', journalError);
        report.error += ' Failure journal unavailable: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token + '. Inspect/recover the lock, then resume this exact journal from Operations.');
    }
  }

  public async readBuiltInColumns(binding: Binding): Promise<LiveField[]> {
    const fields = await this.collection<FieldRow>(this.listByBinding(binding) + '/fields');
    return fields.filter(field => ['Title', 'ID', 'Created', 'Modified', 'Author', 'Editor', 'FileLeafRef'].indexOf(field.InternalName) >= 0).map(liveField);
  }

  public async titleDefaults(): Promise<BuiltInColumnOverride> {
    const field = liveField(await this.request<FieldRow>("/web/availablefields(guid'" + titleFieldId + "')"));
    if (!supportsTitleMetadata(field)) { throw new Error('The target web does not expose supported Title defaults. No draft changes were made.'); }
    const result: BuiltInColumnOverride = { internalName: 'Title', title: field.title, description: field.description };
    const resource = blankResource();
    resource.builtInOverrides = [result];
    validateResource(resource);
    return result;
  }

  public async compare(stored: StoredSolution, cleanup: boolean): Promise<Plan> {
    if (this.targetContext) {
      assertTargetContext(this.targetContext, stored.targetContext);
      await this.selectedTarget();
    } else if (stored.targetContext || this.connectedToStorage && (await this.deploymentTargets(stored.definition.id)).length) {
      throw new Error('Select a registered current destination before comparing. The central storage web is not a fallback destination.');
    }
    await this.preflight();
    if (stored.captureEtag) {
      const current = await this.centralRequest<FileRow>(filePath(this.captureUrl(stored.definition.id)) + '?$select=ETag');
      if (current.ETag !== stored.captureEtag) { throw new Error('Capture registrations changed. Reload and compare again.'); }
    }
    this.progress('snapshot', stored.definition.name);
    const release = pendingColumnResolution(stored.definition) ? clone(stored.definition) : await this.release(stored);
    const policy = (await this.managedColumnPolicy()).value;
    const effective = managedColumnDefinition(release, policy);
    const state = await this.inventory(undefined, { solution: effective, bindings: stored.bindings, captures: stored.captures || [], cleanup });
    this.progress('planning', stored.definition.name);
    return this.capturedPlan(stored, effective, state, cleanup, policy);
  }
  private async reviewManagedSitePlan(plan: Plan, state: LiveResource[], bindings: Binding[]): Promise<Plan> {
    const policy = plan.managedColumns || emptyManagedColumnPolicy();
    const effective = plan.solution;
    const observed: Object[] = [];
    for (const column of policy.columns.filter(value => !value.retired && value.source === 'site' &&
      effective.resources.some(resource => value.appliesTo === 'both' || value.appliesTo === resource.kind))) {
      try {
        const root = await this.managedSiteColumnScope(this.webUrl);
        const site = await this.managedSiteField(column, root, true);
        if (!site) {
          this.managedSiteSchema(column);
          await this.managedSiteColumnPermissions(root);
          plan.operations.unshift({ key: 'site:' + column.field.id, action: 'createManagedSiteField',
            resourceId: '', objectId: column.field.id, label: 'Create Site Column: ' + column.field.title + ' at ' + root.url,
            destructive: false });
          plan.warnings.push('Reviewed native site-column creation at ' + root.url + ': ' + column.field.title + ' (' +
            column.site.fieldId + '). Creation precedes list/library attachment; shared native fields are never overwritten or rolled back.');
        }
        const source = site && fieldSchema(site.SchemaXml).getAttribute('SourceID');
        for (const resource of effective.resources.filter(value => column.appliesTo === 'both' || column.appliesTo === value.kind)) {
          const binding = bindings.filter(value => value.resourceId === resource.id)[0];
          const actual = binding && state.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
          const field = actual && actual.fields.filter(value => value.id.toLowerCase() === managedColumnNativeId(column))[0];
          if (field && (!source || field.siteColumnSource !== source)) {
            throw new Error('Required list column is not linked to the destination site-column source: ' + resource.name + '/' + column.field.title);
          }
        }
        if (!equal(root, await this.identity(root.url))) { throw new Error('Destination site collection root changed during Compare.'); }
        observed.push({ root, fieldId: column.site.fieldId, schema: site ? site.SchemaXml : '' });
      } catch (error) {
        console.error('[SolutionInfrastructure] Required managed site column failed preflight.', error);
        const reason = message(error); plan.blockers.push(reason);
        plan.issues.push({ key: 'policy:' + column.field.id, resourceId: '', objectId: column.field.id, kind: 'global',
          code: 'managedSiteColumn', label: column.field.title, message: reason });
      }
    }
    if (observed.length || plan.issues.some(issue => issue.code === 'managedSiteColumn')) {
      plan.fingerprint = sha256(JSON.stringify({ plan: plan.fingerprint, blockers: plan.blockers, siteColumns: observed,
        nativeOperations: plan.operations.filter(operation => operation.action === 'createManagedSiteField') }));
    }
    return plan;
  }
  private async capturedPlan(stored: StoredSolution, definition: SolutionDefinition, state: LiveResource[], cleanup: boolean, policy?: ManagedColumnPolicy): Promise<Plan> {
    const captures = stored.captures || [];
    this.validateCaptures(captures);
    const bindings = captureBindings(stored.bindings, captures, state, this.webUrl);
    const plan = makePlan(definition, this.webUrl, state, bindings, cleanup, policy);
    captures.forEach(capture => {
      const resource = definition.resources.filter(value => value.id === capture.resourceId)[0];
      if (!resource) { throw new Error('A captured registration no longer belongs to the compared snapshot. Publish the saved design and compare again.'); }
      const reason = resource.name + ': Captured native identity is staged for registration only; no list/library is copied.';
      plan.issues.push({ key: 'capture:' + capture.resourceId, resourceId: capture.resourceId, objectId: '', kind: 'resource',
        code: 'capture', label: resource.name, message: reason, actualId: capture.listId });
      plan.blockers.push(reason);
    });
    if (captures.length) { plan.fingerprint = JSON.stringify({ plan: plan.fingerprint, captures }); }
    if (this.targetContext) { plan.fingerprint = sha256(JSON.stringify({ plan: plan.fingerprint, target: this.targetContext })); }
    return this.reviewManagedSitePlan(plan, state, bindings);
  }

  public async reviewPlanIssue(stored: StoredSolution, approved: Plan, key: string, cleanup: boolean): Promise<PlanIssue> {
    const current = await this.compare(stored, cleanup);
    const draft = await this.readDraft(stored.definition.id);
    if (draft.etag !== stored.draftEtag || !equal(draft.definition, stored.definition) || current.fingerprint !== approved.fingerprint) {
      throw new Error('The draft, snapshot, registration or site changed. Reload and compare again before resolving.');
    }
    const snapshot = withoutManagedColumns(current.solution); snapshot.releaseId = '';
    const saved = clone(stored.definition); saved.releaseId = '';
    if (!equal(snapshot, saved)) { throw new Error('The saved draft differs from the compared snapshot. Publish Snapshot and compare again before resolving an issue.'); }
    const issue = (current.issues || []).filter(value => value.key === key)[0];
    if (!issue) { throw new Error('This issue is no longer present. Compare again.'); }
    if ((stored.definition.columnRecreations || []).length && issue.code !== 'recreation') { throw new Error('Complete the pending column recreation before resolving other issues.'); }
    return issue;
  }

  public async keepSiteDefinition(stored: StoredSolution, approved: Plan, key: string, cleanup: boolean): Promise<SolutionDefinition> {
    const issue = await this.reviewPlanIssue(stored, approved, key, cleanup);
    if (issue.kind !== 'field' || !issue.actualField) { throw new Error('Select a custom-column issue with readable site metadata.'); }
    return keepSiteColumn(stored.definition, issue.resourceId, issue.objectId, issue.actualField, stored.bindings);
  }

  public async resolutionPreviewStored(stored: StoredSolution, approved: Plan, key: string, cleanup: boolean): Promise<StoredSolution> {
    const issue = await this.reviewPlanIssue(stored, approved, key, cleanup);
    return issue.code === 'registration' ? { ...stored, bindings: registrationBindings(stored.bindings, stored.definition, issue, true) } : stored;
  }

  private async resolveSecurityTarget(solution: SolutionDefinition, kind: 'resource' | 'page', objectId: string,
    bindings: Binding[], allowMissing: boolean): Promise<SecurityTarget> {
    if (kind === 'resource') {
      const resource = solution.resources.filter(value => value.id === objectId)[0];
      if (!resource) { throw new Error('Security target is not part of this solution.'); }
      const binding = bindings.filter(value => value.resourceId === objectId)[0];
      if (!binding) {
        if (allowMissing) { return { kind, objectId, title: resource.name, path: '', missing: true }; }
        throw new Error('Create/register this solution resource before applying its security: ' + resource.name);
      }
      const claim = await this.existingClaim(binding.listId);
      const reviewedAdoption = allowMissing && !claim && this.securityAdoptions.some(value =>
        value.resourceId === objectId && value.listId.toLowerCase() === binding.listId.toLowerCase());
      if (!reviewedAdoption) { await this.assertClaim(solution.id, binding); }
      const resourcePath = "/web/lists(guid'" + byId(binding.listId) + "')";
      const list = await this.request<ListRow>(resourcePath + '?$select=Id,Title,Description,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder');
      if (!list || list.Id.toLowerCase() !== binding.listId.toLowerCase() || !list.RootFolder ||
          list.RootFolder.ServerRelativeUrl.toLowerCase() !== decodeURIComponent(new URL(resource.url, this.webUrl + '/').pathname).toLowerCase() ||
          list.BaseTemplate !== (resource.kind === 'library' ? 101 : 100) || list.Description.indexOf('[SPS-SIM:') === 0) {
        throw new Error('Solution resource identity or type changed; no security changes are authorized: ' + resource.name);
      }
      return { kind, objectId, title: resource.name, path: resourcePath };
    }
    const page = solution.pages.filter(value => value.id === objectId)[0];
    if (!page) { throw new Error('Security page is not registered in this solution.'); }
    const url = this.destinationPage(page);
    const library = (await this.lists()).filter(value => value.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
    if (!library || library.BaseTemplate !== 119) { throw new Error('Page security requires a verified SitePages library.'); }
    const path = "/web/lists(guid'" + byId(library.Id) + "')";
    const items = await this.collection<{ Id: number; FileRef: string }>(path + "/items?$select=Id,FileRef&$filter=FileRef eq '" + odata(url) + "'");
    if (items.length !== 1 || !items[0] || typeof items[0].Id !== 'number' || !isFinite(items[0].Id) ||
        Math.floor(items[0].Id) !== items[0].Id || items[0].Id <= 0 || items[0].FileRef !== url) {
      throw new Error('Create/deploy and verify this registered page before reviewing its security: ' + page.title);
    }
    const item = await this.readPageItem(url);
    this.verifyModernPage(item, url);
    if (item.Id !== items[0].Id || item.FileRef !== url) { throw new Error('Registered page identity changed during security review.'); }
    return { kind, objectId, title: page.title, path: path + '/items(' + items[0].Id + ')' };
  }

  private async reviewedSecurityBindings(stored: StoredSolution, resolutions: DeferredResolution[]): Promise<Binding[]> {
    let bindings = clone(stored.bindings); const adoptions: Binding[] = [];
    for (const resolution of resolutions.filter(value => value.action === 'adopt')) {
      bindings = await this.adoptionBindings({ ...stored, bindings }, resolution.issue.resourceId, resolution.issue.actualId);
      adoptions.push(bindings.filter(value => value.resourceId === resolution.issue.resourceId)[0]);
    }
    for (const resolution of resolutions.filter(value => value.action === 'capture')) {
      bindings = captureBindings(bindings, [resolution.capture], await this.inventory([resolution.capture.listId]), this.webUrl);
      await this.verifyCaptureOwnership(stored.definition.id, resolution.capture);
      if (!resolution.capture.original) { adoptions.push(resolution.capture.binding); }
    }
    this.securityAdoptions = adoptions;
    return bindings;
  }

  public async reviewSolutionSecurity(stored: StoredSolution, plan: Plan, resolutions: DeferredResolution[],
    groupMappings: { [id: string]: number }, cleanup: boolean, folderOwners: { [id: string]: number } = {}): Promise<SolutionSecurityReview> {
    if (this.targetContext) { assertTargetContext(this.targetContext, stored.targetContext); await this.verifyTarget(); }
    validateDeferredResolutions(plan, resolutions);
    const current = await this.compare(stored, cleanup);
    if (current.fingerprint !== plan.fingerprint) { throw new Error('Compare changed. Review the plan again before reviewing solution security.'); }
    const saved = clone(stored.definition); saved.releaseId = '';
    const published = withoutManagedColumns(plan.solution); published.releaseId = '';
    if (!equal(saved, published)) { throw new Error('Publish the current saved design before reviewing its security deployment.'); }
    return this.security.review(withoutManagedColumns(plan.solution), await this.reviewedSecurityBindings(stored, resolutions),
      { ...(stored.groupMappings || {}), ...groupMappings }, folderOwners);
  }

  public async securityPrincipals(): Promise<SecurityPrincipal[]> {
    if (this.targetContext) { await this.verifyTarget(); }
    const user = await this.request<SecurityPrincipal>('/web/currentuser');
    if (!user || typeof user.Id !== 'number' || !isFinite(user.Id) || user.Id <= 0 || Math.floor(user.Id) !== user.Id ||
        typeof user.Title !== 'string' || user.PrincipalType !== 1) { throw new Error('Unresolved destination-local administrator identity.'); }
    const rows = (await this.collection<SecurityPrincipal>('/web/siteusers?$select=Id,Title,PrincipalType'))
      .concat(await this.collection<SecurityPrincipal>('/web/sitegroups?$select=Id,Title,PrincipalType'))
      .filter(row => row && row.PrincipalType !== 2);
    if (rows.some((row, index) => !row || !isFinite(row.Id) || row.Id <= 0 || Math.floor(row.Id) !== row.Id ||
        typeof row.Title !== 'string' || !row.Title || [1, 4, 8].indexOf(row.PrincipalType) < 0 ||
        rows.some((other, before) => before < index && other.Id === row.Id))) {
      throw new Error('Invalid or ambiguous destination-local principal identity.');
    }
    const fresh = await this.request<SecurityPrincipal>('/web/currentuser');
    if (!equal(user, fresh)) { throw new Error('Destination-local identity changed while reading principals.'); }
    if (this.targetContext) { await this.verifyTarget(); }
    return rows.map(row => ({ Id: row.Id, Title: row.Title, PrincipalType: row.PrincipalType }));
  }

  public async stagePlanResolution(stored: StoredSolution, approved: Plan, key: string, action: DeferredResolutionAction, cleanup: boolean,
    copy?: ColumnCopyReview, recreation?: ColumnRecreationReview, writersPaused: boolean = false): Promise<DeferredResolution> {
    const issue = await this.reviewPlanIssue(stored, approved, key, cleanup);
    const preview = issue.code === 'registration' ? { ...stored, bindings: registrationBindings(stored.bindings, stored.definition, issue, true) } : stored;
    const result: DeferredResolution = { issue, action, baseFingerprint: approved.fingerprint, fingerprint: '' };
    if (action === 'capture') {
      const capture = (stored.captures || []).filter(value => value.resourceId === issue.resourceId)[0];
      if (issue.code !== 'capture' || !capture || capture.listId !== issue.actualId) { throw new Error('Capture registration no longer matches this reviewed plan.'); }
      captureBindings(stored.bindings, [capture], await this.inventory([capture.listId]), this.webUrl);
      await this.verifyCaptureOwnership(stored.definition.id, capture);
      result.capture = clone(capture);
    } else if (action === 'keep') {
      if (issue.kind !== 'field' || !issue.actualField || issue.actualField.protected) { throw new Error('Only readable writable custom columns permit keeping the site definition.'); }
      keepSiteColumn(stored.definition, issue.resourceId, issue.objectId, issue.actualField, preview.bindings);
    } else if (action === 'registration') {
      const bindings = registrationBindings(stored.bindings, stored.definition, issue);
      await this.assertClaim(stored.definition.id, bindings.filter(value => value.resourceId === issue.resourceId)[0]);
      await this.validateRegistrationOutcome(approved, bindings, issue, cleanup);
    } else if (action === 'missing') {
      if (issue.code !== 'missing' || !stored.bindings.some(value => value.resourceId === issue.resourceId)) { throw new Error('Only a verified missing registration may be staged for repair.'); }
      const bindings = clone(stored.bindings); const binding = bindings.filter(value => value.resourceId === issue.resourceId)[0];
      if (issue.kind === 'resource') { bindings.splice(bindings.indexOf(binding), 1); } else if (issue.kind === 'field') {
        delete binding.fields[issue.objectId];
      } else if (issue.kind === 'view') { delete binding.views[issue.objectId]; } else { throw new Error('Unsupported missing registration.'); }
      await this.validateRegistrationOutcome(approved, bindings, issue, cleanup);
    } else if (action === 'adopt') {
      if (issue.kind !== 'resource' || issue.code !== 'unowned' || !issue.actualId) { throw new Error('Only an unowned existing resource may be explicitly adopted.'); }
      await this.adoptionBindings(stored, issue.resourceId, issue.actualId);
    } else if (action === 'replace') {
      if (!copy || issue.kind !== 'field' || copy.replacement.resourceId !== issue.resourceId || copy.replacement.sourceFieldId !== issue.objectId) {
        throw new Error('Review the selected column replacement before staging it.');
      }
      const current = await this.reviewColumnCopy(preview, copy.replacement, copy.field.internalName);
      if (current.fingerprint !== copy.fingerprint || current.blockers.length) { throw new Error('The replacement preview changed. Review its values and dependencies again.'); }
      result.copy = current;
    } else if (action === 'recreate') {
      if (!recreation || !writersPaused || issue.kind !== 'field' || recreation.recreation.resourceId !== issue.resourceId ||
          recreation.recreation.fieldId !== issue.objectId) { throw new Error('Review the selected recreation and acknowledge paused writers before staging it.'); }
      const current = await this.reviewColumnRecreation(preview, issue.resourceId, issue.objectId, recreation.recreation.allowDataLoss, recreation.recreation);
      if (current.fingerprint !== recreation.fingerprint || current.blockers.length) { throw new Error('The recreation preview changed. Review its dependencies and data-loss approval again.'); }
      result.recreation = current; result.writersPaused = writersPaused;
    } else { throw new Error('Unsupported staged resolution.'); }
    result.fingerprint = resolutionFingerprint(result);
    return result;
  }

  public async stageCapturedRegistrations(stored: StoredSolution, approved: Plan, cleanup: boolean): Promise<DeferredResolution[]> {
    const issues = approved.issues.filter(issue => issue.code === 'capture');
    if (!issues.length) { return []; }
    await this.reviewPlanIssue(stored, approved, issues[0].key, cleanup);
    await this.verifyCaptureSetOwnership(stored.definition.id, stored.captures || []);
    const resolutions = issues.map(issue => {
      const capture = (stored.captures || []).filter(value => value.resourceId === issue.resourceId)[0];
      if (!capture || capture.listId !== issue.actualId) { throw new Error('Captured registration does not match this Compare.'); }
      const resolution: DeferredResolution = { issue, action: 'capture', baseFingerprint: approved.fingerprint, fingerprint: '' };
      resolution.capture = clone(capture);
      resolution.fingerprint = resolutionFingerprint(resolution); return resolution;
    });
    validateDeferredResolutions(approved, resolutions);
    return resolutions;
  }

  private async validateRegistrationOutcome(plan: Plan, bindings: Binding[], issue: PlanIssue, cleanup: boolean): Promise<void> {
    const preview = makePlan(plan.solution, this.webUrl,
      await this.inventory(undefined, { solution: plan.solution, bindings, captures: [], cleanup }), bindings, cleanup);
    const remaining = preview.issues.filter(value => value.resourceId === issue.resourceId && value.objectId === issue.objectId && value.kind === issue.kind);
    if (remaining.length) {
      throw new Error('Registration repair alone cannot resolve this column/resource: ' + remaining.map(value => value.message).join(' ') +
        ' Review replacement/recreation, keep the site definition, or edit and publish the design before staging.');
    }
  }

  public async repairIssueRegistration(stored: StoredSolution, approved: Plan, key: string, cleanup: boolean, confirmation: string): Promise<StoredSolution> {
    if (!solutionNameMatches(confirmation, stored.definition.name)) { throw new Error('Type the required solution name to authorize registration repair.'); }
    const issue = await this.reviewPlanIssue(stored, approved, key, cleanup);
    if (issue.code !== 'registration' || ['field', 'view'].indexOf(issue.kind) < 0) { throw new Error('This issue does not permit registration repair.'); }
    const bindings = clone(stored.bindings);
    const binding = bindings.filter(value => value.resourceId === issue.resourceId)[0];
    const resource = stored.definition.resources.filter(value => value.id === issue.resourceId)[0];
    if (!binding || !resource) { throw new Error('Repair requires an already registered, solution-owned list/library.'); }
    await this.assertClaim(stored.definition.id, binding);
    const objects = issue.kind === 'field' ? binding.fields : binding.views;
    const actualId = issue.kind === 'field' ? issue.actualField && issue.actualField.id : issue.actualId;
    const field = resource.fields.filter(value => value.id === issue.objectId)[0];
    const view = resource.views.filter(value => value.id === issue.objectId)[0];
    if (!actualId || objects[issue.objectId] || issue.kind === 'view' && !view || issue.kind === 'field' &&
        (!field || issue.actualField.protected || field.internalName !== issue.actualField.internalName || field.type !== issue.actualField.type)) {
      throw new Error('Column registration requires an exact internal-name/type match and a writable column. Keep the site definition or edit the draft first.');
    }
    Object.keys(objects).filter(id => objects[id].id.toLowerCase() === actualId.toLowerCase()).forEach(id => {
      if (issue.kind === 'field' ? resource.fields.some(value => value.id === id) : resource.views.some(value => value.id === id)) {
        throw new Error('This object is registered to another current definition ID. Review those definitions; duplicate registration is not allowed.');
      }
      delete objects[id];
    });
    objects[issue.objectId] = { id: actualId, name: issue.kind === 'field' ? issue.actualField.internalName : view.title };
    const token = newId(); await this.acquire(stored, token);
    try {
      const current = await this.reviewPlanIssue(stored, approved, key, cleanup);
      if (current.actualId !== issue.actualId || !equal(current.actualField, issue.actualField)) { throw new Error('Registration target changed during authorization.'); }
      await this.assertClaim(stored.definition.id, binding);
      await this.checkpoint(stored, token, bindings); await this.releaseLock(stored.rowId, token);
    } catch (error) {
      console.error('[SolutionInfrastructure] Registration repair failed; lock retained.', error);
      throw new Error(message(error) + ' Run lock retained: ' + token);
    }
    return this.load(stored.rowId);
  }

  public async reviewColumnCopy(stored: StoredSolution, replacement: ColumnReplacement, name: string): Promise<ColumnCopyReview> {
    if (stored.runId) { throw new Error('Inspect and explicitly recover the retained run lock before reviewing a replacement again.'); }
    return this.columnCopyReview(stored, replacement, name);
  }

  public async repairMissingIssue(stored: StoredSolution, approved: Plan, key: string, cleanup: boolean, confirmation: string): Promise<StoredSolution> {
    if (!solutionNameMatches(confirmation, stored.definition.name)) { throw new Error('Type the required solution name to repair a missing registration.'); }
    const issue = await this.reviewPlanIssue(stored, approved, key, cleanup);
    if (issue.code !== 'missing') { throw new Error('Only a verified missing-object registration may be removed.'); }
    const bindings = clone(stored.bindings);
    const binding = bindings.filter(value => value.resourceId === issue.resourceId)[0];
    if (!binding) { throw new Error('The missing registration changed. Compare again.'); }
    const token = newId(); await this.acquire(stored, token);
    try {
      await this.reviewPlanIssue(stored, approved, key, cleanup);
      if (issue.kind === 'resource') {
        const existing = await this.existingClaim(binding.listId);
        if (existing) { await this.unclaim(stored.definition.id, binding); }
        bindings.splice(bindings.indexOf(binding), 1);
      } else {
        await this.assertClaim(stored.definition.id, binding);
        if (issue.kind === 'field') { delete binding.fields[issue.objectId]; } else if (issue.kind === 'view') { delete binding.views[issue.objectId]; } else { throw new Error('Unsupported missing registration.'); }
      }
      await this.checkpoint(stored, token, bindings); await this.releaseLock(stored.rowId, token);
    } catch (error) {
      console.error('[SolutionInfrastructure] Missing-object repair failed; lock retained.', error);
      throw new Error(message(error) + ' Run lock retained: ' + token);
    }
    return this.load(stored.rowId);
  }

  private async columnCopyReview(stored: StoredSolution, replacement: ColumnReplacement, name: string, lease?: ApplyLease): Promise<ColumnCopyReview> {
    if ((stored.definition.columnRecreations || []).length) { throw new Error('Complete the pending column recreation before copying another column.'); }
    await this.preflight(); await this.checkEnvironment(true);
    const draft = await this.readDraft(stored.definition.id);
    if (draft.etag !== stored.draftEtag || !equal(draft.definition, stored.definition)) { throw new Error('The saved draft changed. Reload before reviewing a column copy.'); }
    const pending = (stored.definition.columnReplacements || [])[0];
    if (pending && (pending.resourceId !== replacement.resourceId || pending.sourceFieldId !== replacement.sourceFieldId ||
        pending.targetFieldId !== replacement.targetFieldId)) { throw new Error('Complete the pending column replacement first.'); }
    const inventory = await this.solutionInventory(stored.definition, stored.bindings, stored.captures, true);
    const binding = stored.bindings.filter(value => value.resourceId === replacement.resourceId)[0];
    const sourceBinding = binding && binding.fields[replacement.sourceFieldId];
    const actual = binding && inventory.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
    const source = actual && sourceBinding && actual.fields.filter(value => value.id.toLowerCase() === sourceBinding.id.toLowerCase())[0];
    if (!actual || !source || source.protected) { throw new Error('The replacement source must be a writable column registered in this solution-owned list/library. Repair its registration first.'); }
    await this.assertClaim(stored.definition.id, binding);
    let solution: SolutionDefinition;
    if (pending) {
      solution = clone(stored.definition); solution.columnReplacements = [clone(replacement)];
    } else {
      const published = clone(await this.release(stored)); published.releaseId = '';
      const saved = clone(stored.definition); saved.releaseId = '';
      if (!equal(published, saved) && !(lease && lease === this.applyLease && equal(stored.definition, lease.expectedDefinition))) {
        throw new Error('Publish the saved draft and compare again before starting a replacement.');
      }
      if (actual.fields.some(value => value.internalName.toLowerCase() === name.toLowerCase() ||
          value.id.toLowerCase() === replacementGuid(replacement.targetFieldId))) { throw new Error('The replacement name or identity already exists. Choose a new name and review again.'); }
      solution = replacementDraft(stored.definition, replacement, name, source, stored.bindings);
    }
    validateSolution(solution);
    const resource = solution.resources.filter(value => value.id === replacement.resourceId)[0];
    const field = resource.fields.filter(value => value.id === replacement.targetFieldId)[0];
    if (field.internalName !== name) { throw new Error('A pending replacement cannot be renamed. Resume its reserved column.'); }
    const guid = replacementGuid(field.id);
    const destination = actual.fields.filter(value => value.internalName.toLowerCase() === name.toLowerCase() || value.id.toLowerCase() === guid)[0];
    if (destination && (!pending || destination.id.toLowerCase() !== guid || destination.internalName !== name ||
        destination.type !== field.type || destination.protected)) { throw new Error('The reserved replacement column has a conflicting identity/type or is not writable. No values were copied.'); }
    const targetBinding = binding.fields[field.id];
    if (targetBinding && (!destination || targetBinding.id.toLowerCase() !== guid)) { throw new Error('The replacement registration no longer matches its reserved column. Inspect the run before continuing.'); }
    if (Object.keys(binding.fields).some(id => id !== field.id && binding.fields[id].id.toLowerCase() === guid)) {
      throw new Error('The replacement GUID is registered to another column definition. Duplicate ownership is not allowed.');
    }
    if (destination && !targetBinding) {
      if (!pending.reservation) { throw new Error('An existing unregistered replacement has no saved run reservation. Inspect its ownership before continuing.'); }
      const report = await this.centralRequest<RunReport>(filePath(this.reportUrl(pending.reservation)) + '/$value');
      if (!report || report.solutionId !== solution.id || !report.columnCopy || report.columnCopy.listId !== actual.id ||
          report.columnCopy.sourceGuid !== source.id || report.columnCopy.targetGuid !== guid || report.columnCopy.targetFieldId !== field.id) {
        throw new Error('The existing replacement does not match the saved run reservation. No column was adopted.');
      }
      await this.assertRunTarget(report);
    }
    const blockers: string[] = [];
    if (field.type === 'User' && (source.type !== 'User' || field.userSelectionMode !== source.userSelectionMode) ||
        source.type === 'User' && field.type !== 'User') {
      blockers.push('People/group identities may only be copied between User columns with identical selection settings. Keep the site definition or select a compatible destination type.');
    }
    if (field.type === 'Lookup' || source.type === 'Lookup') {
      const target = stored.bindings.filter(value => value.resourceId === field.lookupResourceId)[0];
      if (source.type !== 'Lookup' || field.type !== 'Lookup' || !target ||
          source.lookupList.replace(/[{}]/g, '').toLowerCase() !== target.listId.toLowerCase()) {
        blockers.push('Lookup IDs may only be copied within the same verified target list. Cross-list lookup conversion requires an explicit key-based data mapping, not guessed item IDs.');
      }
    }
    const sourceField = { ...resource.fields.filter(value => value.id === replacement.sourceFieldId)[0],
      type: source.type as FieldDefinition['type'], internalName: source.internalName };
    const property = (value: FieldDefinition): string => value.internalName + (value.type === 'Lookup' || value.type === 'User' ? 'Id' : '');
    const items = await this.collection<DataItem>(this.listByBinding(binding) + '/items?$select=Id,' + property(sourceField) +
      (destination ? ',' + property(field) : '') + '&$orderby=Id&$top=200');
    if (items.length !== actual.itemCount) { blockers.push('The item count changed or the item inventory is incomplete. Review again before copying.'); }
    const rows: ColumnCopyRow[] = [];
    const keys: string[] = [];
    for (const item of items) {
      if (!item.__metadata || !item.__metadata.etag || typeof item.Id !== 'number' || item.Id <= 0 ||
          Math.floor(item.Id) !== item.Id || rows.some(candidate => candidate.itemId === item.Id)) { throw new Error('SharePoint returned an unverifiable replacement source item or ETag.'); }
      const value = this.dataValue({ ...item, [source.internalName]: item[property(sourceField)] }, sourceField);
      const row: ColumnCopyRow = { itemId: item.Id, etag: item.__metadata.etag, source: value, error: '',
        ...(destination ? { before: this.dataValue({ ...item, [field.internalName]: item[property(field)] }, field) } : {}) };
      if (value === undefined) { throw new Error('The source column value was not returned for item ' + item.Id + '.'); }
      try {
        const mapping = replacement.mappings.filter(candidate => candidate.source === columnValueKey(value))[0];
        row.value = convertedColumnValue(mapping ? mapping.clear ? JSON.parse('null') : mapping.value : value, field,
          { order: replacement.dateOrder, timezone: replacement.timezone }, !!mapping);
        const key = normalizedDataValue(row.value, field).toLowerCase();
        if (field.enforceUniqueValues && keys.indexOf(key) >= 0) { throw new Error('The conversion produces duplicate destination values; resolve the collisions before copying.'); }
        keys.push(key);
        if (destination && !replacement.overwrite && !(typeof row.before === 'object' && !row.before) && row.before !== '' &&
            normalizedDataValue(row.before, field) !== normalizedDataValue(row.value, field)) {
          throw new Error('The replacement already contains a different value. Inspect it instead of overwriting it.');
        }
      } catch (error) { row.error = message(error); }
      rows.push(row);
    }
    replacement.mappings.forEach(mapping => {
      if (!rows.some(row => columnValueKey(row.source) === mapping.source)) { blockers.push('A reviewed value mapping is stale. Remove it and review the current source values.'); }
    });
    if (rows.some(row => !!row.error)) { blockers.push('Resolve every conversion/collision issue in the value-mapping review before copying.'); }
    const dependencies: string[] = [];
    actual.views.filter(view => view.fields.concat(view.references || []).indexOf(source.internalName) >= 0)
      .forEach(view => dependencies.push('Existing view retained until a later approved infrastructure apply: ' + view.title));
    inventory.forEach(list => list.fields.filter(value => value.type === 'Lookup' &&
      value.lookupList.replace(/[{}]/g, '').toLowerCase() === actual.id.toLowerCase() && value.lookupField === source.internalName)
      .forEach(value => dependencies.push('Incoming lookup still uses the original column: ' + list.title + '/' + value.title)));
    actual.fields.filter(value => (value.references || []).indexOf(source.internalName) >= 0)
      .forEach(value => dependencies.push('Formula still uses the original column: ' + value.title));
    dependencies.push('Review page/web-part settings, forms, workflows and external consumers manually. They are not automatically rewritten. Original values and references remain available.');
    const review: ColumnCopyReview = { target: this.webUrl, solution, replacement: clone(replacement), source: clone(source), field: clone(field),
      listId: actual.id, sourceGuid: source.id, targetGuid: guid, rows, blockers, dependencies, fingerprint: '',
      ...(destination ? { destination: clone(destination) } : {}) };
    if (this.targetContext) { review.targetScope = targetFingerprint(this.targetContext); }
    review.fingerprint = sha256(JSON.stringify({ review, bindings: stored.bindings, draftEtag: stored.draftEtag,
      inventory: inventoryReviewShape(inventory), environment: this.environment }));
    return review;
  }

  public async reviewColumnRecreation(stored: StoredSolution, resourceId: string, fieldId: string, allowDataLoss: boolean,
    previous?: ColumnRecreation): Promise<ColumnRecreationReview> {
    await this.preflight();
    const draft = await this.readDraft(stored.definition.id);
    if (draft.etag !== stored.draftEtag || !equal(draft.definition, stored.definition)) { throw new Error('The draft changed. Reload and compare again.'); }
    if ((stored.definition.columnReplacements || []).length) { throw new Error('Complete the pending data-preserving replacement first.'); }
    const pending = (stored.definition.columnRecreations || [])[0];
    if (pending && (pending.resourceId !== resourceId || pending.fieldId !== fieldId)) { throw new Error('Complete the pending recreation first.'); }
    if (!pending) {
      const snapshot = clone(await this.release(stored)); snapshot.releaseId = '';
      const saved = clone(stored.definition); saved.releaseId = '';
      if (!equal(snapshot, saved)) { throw new Error('Publish the saved draft and compare again before recreating a column.'); }
    }
    const inventory = await this.solutionInventory(stored.definition, stored.bindings, stored.captures, true);
    const resource = stored.definition.resources.filter(value => value.id === resourceId)[0];
    const field = resource && resource.fields.filter(value => value.id === fieldId)[0];
    const binding = stored.bindings.filter(value => value.resourceId === resourceId)[0];
    const registered = binding && binding.fields[fieldId];
    const actual = binding && inventory.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
    if (!actual || !field || !registered || registered.name !== field.internalName) { throw new Error('Recreation requires the original internal name and a registered, solution-owned column.'); }
    await this.assertClaim(stored.definition.id, binding);
    const recreation: ColumnRecreation = pending ? clone(pending) : {
      resourceId, fieldId, sourceGuid: byId(registered.id).toLowerCase(),
      targetGuid: previous ? previous.targetGuid : replacementGuid(newId()), viewIds: [], allowDataLoss: false
    };
    recreation.allowDataLoss = allowDataLoss;
    if (registered.id.toLowerCase() !== recreation.sourceGuid && registered.id.toLowerCase() !== recreation.targetGuid) { throw new Error('The column registration changed. Inspect its pending run.'); }
    const source = actual.fields.filter(value => value.id.toLowerCase() === recreation.sourceGuid)[0];
    const destination = actual.fields.filter(value => value.id.toLowerCase() === recreation.targetGuid)[0];
    if (!pending && (!source || source.protected || destination)) { throw new Error('The source is missing/protected or the reserved destination already exists. No column was deleted.'); }
    if (source && (source.protected || source.internalName !== field.internalName) ||
        destination && (source || destination.protected || destination.internalName !== field.internalName || destination.type !== field.type) ||
        actual.fields.some(value => value.internalName.toLowerCase() === field.internalName.toLowerCase() &&
          value.id.toLowerCase() !== recreation.sourceGuid && value.id.toLowerCase() !== recreation.targetGuid)) {
      throw new Error('A conflicting column identity/name/type was found. Never adopt or delete it automatically.');
    }
    let restoringViews = false;
    if (pending) {
      if (!pending.reservation) { throw new Error('The pending recreation has no durable reservation. Inspect its run.'); }
      const report = await this.readRun(pending.reservation);
      const identity = { resourceId, listId: actual.id, sourceGuid: recreation.sourceGuid, targetGuid: recreation.targetGuid, fieldId,
        ...(recreation.defaultContentTypeId ? { defaultContentTypeId: recreation.defaultContentTypeId } : {}) };
      if (report.solutionId !== stored.definition.id || report.operationKind !== 'ColumnRecreation' ||
          report.target !== this.webUrl || !equal(report.columnRecreation, identity)) {
        throw new Error('The saved recreation reservation does not match its run journal.');
      }
      restoringViews = report.recreationViewRestoreStarted === true ||
        report.operations.some(op => op.key === 'recreate:2' && ['Executing', 'Uncertain'].indexOf(op.status) >= 0);
    }
    const path = this.listByBinding(binding);
    const items = await this.collection<DataItem>(path + '/items?$select=Id&$orderby=Id');
    if (items.length !== actual.itemCount || items.some(item => !item.__metadata || !item.__metadata.etag)) { throw new Error('The current item count/ETags cannot be verified. Review again.'); }
    const blockers: string[] = []; const dependencies: string[] = [];
    if (field.type === 'Lookup') {
      const lookup = stored.bindings.filter(value => value.resourceId === field.lookupResourceId)[0];
      const target = lookup && inventory.filter(value => value.id.toLowerCase() === lookup.listId.toLowerCase())[0];
      if (!target || !target.fields.some(value => value.internalName === field.lookupField)) {
        blockers.push('The destination lookup list/field cannot be verified. Apply its infrastructure first.');
      } else { await this.assertClaim(stored.definition.id, lookup); }
    }
    const dataLossAvailable = items.length > 0 && (this.environment === 'Dev' || this.environment === 'Test') && await this.checkEnvironment(false);
    if (items.length && (!dataLossAvailable || !allowDataLoss)) { blockers.push('Existing items require a confirmed Dev/Test environment and explicit approval to discard every value in this column.'); }
    if (items.length && (field.required || field.enforceUniqueValues)) { blockers.push('Recreating a populated column requires an optional, non-unique target. Save/publish those settings or use data-preserving replacement with validated values.'); }
    actual.fields.filter(value => (value.references || []).some(name => name.toLowerCase() === field.internalName.toLowerCase()))
      .forEach(value => blockers.push('Formula dependency must be resolved before deletion: ' + value.title));
    inventory.forEach(list => list.fields.filter(value => /Lookup/.test(value.type) &&
      value.lookupList.replace(/[{}]/g, '').toLowerCase() === actual.id.toLowerCase() &&
      value.lookupField.toLowerCase() === field.internalName.toLowerCase())
      .forEach(value => blockers.push('Incoming lookup must be resolved before deletion: ' + list.title + '/' + value.title)));
    const contentTypes = await this.collection<ColumnContentType>(path + '/contenttypes?$select=StringId,Name,ReadOnly,Sealed');
    for (const contentType of contentTypes) {
      if (!/^0x[0-9a-f]+$/i.test(contentType.StringId)) { throw new Error('Unable to verify a content type identity.'); }
      contentType.links = await this.collection<ColumnContentType['links'][0]>(path + "/contenttypes('" + contentType.StringId + "')/fieldlinks?$select=Id,Name,Required,Hidden,ReadOnly");
    }
    const linked = contentTypes.filter(contentType => contentType.links.some(link =>
      byId(link.Id).toLowerCase() === recreation.sourceGuid || byId(link.Id).toLowerCase() === recreation.targetGuid ||
      link.Name.toLowerCase() === field.internalName.toLowerCase()));
    if (linked.length || recreation.defaultContentTypeId) {
      const folder = await this.request<{ ContentTypeOrder: { results: { StringValue: string }[] };
        UniqueContentTypeOrder?: { results: { StringValue: string }[] } }>(path + '/rootfolder?$select=ContentTypeOrder,UniqueContentTypeOrder');
      const order = folder && (folder.UniqueContentTypeOrder || folder.ContentTypeOrder);
      const defaultId = order && order.results && order.results[0] && order.results[0].StringValue;
      if (!defaultId || !contentTypes.some(value => value.StringId.toLowerCase() === defaultId.toLowerCase())) {
        throw new Error('The list/library default content type cannot be verified. No automatic field-link restoration is authorized.');
      }
      if (pending && recreation.defaultContentTypeId && recreation.defaultContentTypeId.toLowerCase() !== defaultId.toLowerCase()) {
        blockers.push('The default content type changed after reservation. Restore its reviewed selection before resuming.');
      }
      linked.forEach(contentType => {
        const links = contentType.links.filter(link => link.Name.toLowerCase() === field.internalName.toLowerCase() ||
          byId(link.Id).toLowerCase() === recreation.sourceGuid || byId(link.Id).toLowerCase() === recreation.targetGuid);
        const selectedLink = links[0];
        const expectedId = source ? recreation.sourceGuid : recreation.targetGuid;
        const expectedRequired = source ? source.required : field.required;
        if (contentType.StringId.toLowerCase() !== defaultId.toLowerCase() || contentType.ReadOnly !== false || contentType.Sealed !== false ||
            links.length !== 1 || byId(selectedLink.Id).toLowerCase() !== expectedId || selectedLink.Name !== field.internalName ||
            selectedLink.Hidden !== false || selectedLink.ReadOnly !== false || selectedLink.Required !== expectedRequired ||
            pending && !recreation.defaultContentTypeId) {
          blockers.push('Unsupported/custom content-type field link must be resolved before recreation: ' + contentType.Name);
        } else if (!pending) { recreation.defaultContentTypeId = defaultId; }
      });
      if (recreation.defaultContentTypeId) {
        if (destination && !linked.some(value => value.StringId.toLowerCase() === recreation.defaultContentTypeId.toLowerCase())) {
          blockers.push('The reserved column exists without its reviewed default content-type link. Repair that link explicitly before resuming.');
        }
        dependencies.push('Restore the normal default content-type link: ' + defaultId +
          '. Default-form column order may change (recreated column appended); review form ordering manually.');
      }
    }
    actual.views.filter(view => view.query.toLowerCase().replace(/[{}-]/g, '').indexOf(recreation.sourceGuid.replace(/-/g, '')) >= 0)
      .forEach(view => blockers.push('Physical-GUID CAML reference must be resolved before recreation: ' + view.title));
    const relatedViews = actual.views.filter(view => view.fields.concat(view.references || []).some(name => name.toLowerCase() === field.internalName.toLowerCase()));
    relatedViews.forEach(view => {
      const logicalId = Object.keys(binding.views).filter(id => binding.views[id].id.toLowerCase() === view.id.toLowerCase())[0];
      if (!logicalId || !resource.views.some(value => value.id === logicalId)) { blockers.push('Unmanaged view must be resolved before recreation: ' + view.title); } else if (!pending) {
        recreation.viewIds.push(logicalId);
      } else if (recreation.viewIds.indexOf(logicalId) < 0) { blockers.push('A new view dependency appeared after reservation: ' + view.title); }
    });
    recreation.viewIds.forEach(id => {
      const expected = resource.views.filter(value => value.id === id)[0];
      const managed = binding.views[id];
      const view = managed && actual.views.filter(value => value.id.toLowerCase() === managed.id.toLowerCase())[0];
      if (!expected || !view) { blockers.push('A reviewed managed view is missing. Inspect its registration.'); return; }
      this.validateCaml(expected);
      const withoutSource = expected.fields.filter(name => name !== field.internalName);
      const partialRestore = !source && !!destination && restoringViews &&
        equal(view.fields, expected.fields.slice(0, view.fields.length));
      if (view.title !== expected.title || view.rowLimit !== expected.rowLimit ||
          !equal(view.fields, expected.fields) && (source || !equal(view.fields, withoutSource)) && !partialRestore ||
          view.query !== expected.query && (source || view.query !== '')) {
        blockers.push('Managed view differs from the reviewed snapshot: ' + view.title + '. Align its definition before recreation.');
      }
      dependencies.push('Restore reviewed solution-owned view: ' + expected.title);
    });
    dependencies.push('The physical column GUID changes. Pause all writers and review forms, workflows, pages, personal views and external GUID references manually. These consumers are not rewritten.');
    const solution = clone(stored.definition); solution.columnRecreations = [clone(recreation)];
    validateSolution(solution);
    const review: ColumnRecreationReview = { target: this.webUrl, solution, recreation, field: clone(field), listId: actual.id,
      itemCount: items.length, dataLossAvailable, restoringViews, blockers, dependencies, fingerprint: '' };
    if (this.targetContext) { review.targetScope = targetFingerprint(this.targetContext); }
    review.fingerprint = sha256(JSON.stringify({ review, draftEtag: stored.draftEtag, bindings: stored.bindings,
      inventory: inventoryReviewShape(inventory), items, contentTypes, environment: this.environment }));
    return review;
  }

  public async recreateColumn(stored: StoredSolution, approved: ColumnRecreationReview, confirmation: string, writersPaused: boolean,
    onProgress: (report: RunReport) => void | Promise<void>, lease?: ApplyLease): Promise<StoredSolution> {
    if (!writersPaused || !solutionNameMatches(confirmation, stored.definition.name) || approved.target !== this.webUrl) {
      throw new Error('Pause other writers, acknowledge data loss and authorize the exact reviewed solution before recreating a column.');
    }
    const review = async (saved: StoredSolution): Promise<ColumnRecreationReview> => this.reviewColumnRecreation(saved,
      approved.recreation.resourceId, approved.recreation.fieldId, approved.recreation.allowDataLoss, approved.recreation);
    const current = await review(stored);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length) { throw new Error('The recreation review changed or has blockers. Review again; no column was deleted.'); }
    if (JSON.stringify(current.solution).length > 5000000) { throw new Error('The pending recreation draft exceeds the 5 MB limit.'); }
    const token = lease ? lease.token : newId(); const childId = lease ? newId() : token; const bindings = clone(stored.bindings);
    const binding = bindings.filter(value => value.resourceId === current.recreation.resourceId)[0];
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'ColumnRecreation'), ...(lease ? { parentRunId: token } : {}),
      id: childId, solutionId: stored.definition.id,
      releaseId: stored.currentRelease, target: this.webUrl, started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      warnings: ['Reviewed item count: ' + current.itemCount + '; discard existing column values approved: ' +
        current.recreation.allowDataLoss + '; destination environment: ' + (this.environment || 'unconfigured')].concat(current.dependencies),
      recreationViewRestoreStarted: current.restoringViews,
      columnRecreation: { resourceId: current.recreation.resourceId, listId: current.listId,
        sourceGuid: current.recreation.sourceGuid, targetGuid: current.recreation.targetGuid, fieldId: current.field.id,
        ...(current.recreation.defaultContentTypeId ? { defaultContentTypeId: current.recreation.defaultContentTypeId } : {}) },
      operations: ['Delete selected column (discard its values)', 'Create exact reserved column with original internal name',
        'Configure column, restore reviewed views and save draft'].map((label, index) => ({ key: 'recreate:' + index, label, status: 'Pending', error: '' })) };
    await this.enterApplyOperation(stored, token, lease, true); await onProgress(clone(report));
    let reportEtag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      reportEtag = await this.writeFile(this.reportUrl(report.id), report, reportEtag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE', JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      await onProgress(clone(report));
    };
    try {
      const locked = await review(stored);
      if (locked.fingerprint !== current.fingerprint || locked.blockers.length) { throw new Error('Recreation changed while acquiring the lock.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: report.id, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(report.id)
      })); runId = run.Id; await persist();
      current.solution.columnRecreations[0].reservation = report.id;
      await this.writeReplacementDraft(stored, current.solution, token);
      const pendingStored = await this.load(stored.rowId);
      const pendingReview = await review(pendingStored);
      if (pendingReview.blockers.length || pendingReview.itemCount !== current.itemCount) {
        throw new Error('Items or dependencies changed before deletion. Review/resume the pending recreation. ' + pendingReview.blockers.join(' '));
      }
      await this.lockedRow(stored.rowId, token); await this.assertClaim(report.solutionId, binding);
      const path = this.listByBinding(binding);
      let fields = await this.collection<FieldRow>(path + '/fields');
      report.operations[0].status = 'Executing'; await persist();
      if (fields.some(value => value.Id.toLowerCase() === current.recreation.sourceGuid)) {
        // Recheck item/schema ETags after journaling, immediately before irreversible deletion.
        const fresh = await review(pendingStored);
        if (fresh.fingerprint !== pendingReview.fingerprint || fresh.blockers.length) { throw new Error('The site changed immediately before deletion. Review again.'); }
        await this.request(path + "/fields(guid'" + current.recreation.sourceGuid + "')", 'DELETE', undefined, '*');
      }
      fields = await this.collection<FieldRow>(path + '/fields');
      if (fields.some(value => value.Id.toLowerCase() === current.recreation.sourceGuid)) { throw new Error('Column deletion could not be verified.'); }
      report.operations[0].status = 'Succeeded'; await persist();
      report.operations[1].status = 'Executing'; await persist();
      let destination = fields.filter(value => value.Id.toLowerCase() === current.recreation.targetGuid)[0];
      if (!destination) {
        if (fields.some(value => value.InternalName.toLowerCase() === current.field.internalName.toLowerCase())) { throw new Error('A foreign same-name column appeared. It will not be adopted or deleted.'); }
        const staged = clone(current.field);
        const lookup = bindings.filter(value => value.resourceId === staged.lookupResourceId)[0];
        // Internal-name hint plus the reviewed default link (9), or explicitly no content-type link (10).
        destination = await this.request<FieldRow>(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: current.recreation.defaultContentTypeId ? 9 : 10,
            SchemaXml: fieldXml(staged, lookup ? lookup.listId : '').replace('<Field ', '<Field ID="{' + current.recreation.targetGuid + '}" ') }
        }));
      }
      if (!destination || destination.Id.toLowerCase() !== current.recreation.targetGuid ||
          destination.InternalName !== current.field.internalName || destination.TypeAsString !== current.field.type || liveField(destination).protected) {
        throw new Error('SharePoint did not create the exact reserved identity/name/type. Inspect the retained run.');
      }
      binding.fields[current.field.id] = { id: destination.Id, name: destination.InternalName };
      await this.checkpoint(stored, token, bindings);
      report.operations[1].status = 'Succeeded'; await persist();
      report.operations[2].status = 'Executing'; report.recreationViewRestoreStarted = true; await persist();
      const resumed = await this.load(stored.rowId);
      const beforeConfigure = await review(resumed);
      if (beforeConfigure.blockers.length || beforeConfigure.itemCount !== current.itemCount) {
        throw new Error('The site changed after recreation. Inspect/resume the pending run. ' + beforeConfigure.blockers.join(' '));
      }
      await this.lockedRow(stored.rowId, token); await this.assertClaim(report.solutionId, binding);
      await this.executeOperation({ key: 'recreate:configure', action: 'updateField', resourceId: current.recreation.resourceId,
        objectId: current.field.id, label: 'Configure recreated column', destructive: false }, current.solution, bindings);
      for (const id of current.recreation.viewIds) {
        await this.lockedRow(stored.rowId, token);
        await this.executeOperation({ key: 'recreate:view:' + id, action: 'updateView', resourceId: current.recreation.resourceId,
          objectId: id, label: 'Restore reviewed managed view', destructive: false }, current.solution, bindings);
      }
      const finished = clone(current.solution); delete finished.columnRecreations; finished.releaseId = '';
      const inventory = await this.solutionInventory(finished, bindings);
      const verified = makePlan(finished, this.webUrl, inventory, bindings, false);
      const affected = [current.field.id].concat(current.recreation.viewIds);
      if (verified.operations.some(op => op.resourceId === current.recreation.resourceId && affected.indexOf(op.objectId) >= 0) ||
          (verified.issues || []).some(issue => issue.resourceId === current.recreation.resourceId && affected.indexOf(issue.objectId) >= 0) ||
          inventory.filter(value => value.id.toLowerCase() === current.listId.toLowerCase())[0].itemCount !== current.itemCount) {
        throw new Error('Final schema/views/item count could not be verified. Resume the pending recreation.');
      }
      await this.writeReplacementDraft(resumed, finished, token);
      report.operations[2].status = 'Succeeded'; report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      if (!lease) { await this.releaseLock(stored.rowId, token); }
      return this.load(stored.rowId);
    } catch (error) {
      report.status = 'Failed'; report.finished = new Date().toISOString(); report.error = message(error);
      report.operations.forEach(op => {
        if (op.status === 'Executing') { op.status = 'Uncertain'; op.error = report.error; } else if (op.status === 'Pending') {
          op.status = 'Skipped'; op.error = 'Stopped after a destructive recreation failure.';
        }
      });
      console.error('[SolutionInfrastructure] Column recreation failed; column values may have been discarded. Run lock retained.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Recreation failure journal could not be saved.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }

  private async writeReplacementDraft(stored: StoredSolution, solution: SolutionDefinition, token: string): Promise<void> {
    validateSolution(solution);
    await this.lockedRow(stored.rowId, token);
    if (this.targetContext) { await this.writeExecutionDraft(stored, solution, token); return; }
    for (const resource of solution.resources) {
      const previous = stored.definition.resources.filter(value => value.id === resource.id)[0];
      if (equal(previous, resource)) { continue; }
      const url = this.resourceDraftUrl(solution.id, resource.id);
      await this.writeFile(url, resource, stored.resourceEtags[url.slice(url.lastIndexOf('/') + 1)] || '', solution.id, 'ResourceDraft', '', resource.id);
    }
    await this.writeFile(this.draftUrl(solution.id), solution, stored.draftEtag, solution.id, 'Draft');
  }

  public async copyColumn(stored: StoredSolution, approved: ColumnCopyReview, confirmation: string, onProgress: (report: RunReport) => void | Promise<void>,
    lease?: ApplyLease): Promise<StoredSolution> {
    if (!solutionNameMatches(confirmation, stored.definition.name) || approved.target !== this.webUrl) { throw new Error('Authorize the reviewed target and required solution name before copying a column.'); }
    const current = lease ? await this.columnCopyReview(stored, approved.replacement, approved.field.internalName, lease) :
      await this.reviewColumnCopy(stored, approved.replacement, approved.field.internalName);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length) { throw new Error('The source, draft, destination or reviewed mappings changed. Review the replacement again.'); }
    if (JSON.stringify(current.solution).length > 5000000) { throw new Error('The replacement draft exceeds the 5 MB storage limit. No changes were made.'); }
    const projected = clone(stored.bindings);
    projected.filter(value => value.resourceId === current.replacement.resourceId)[0].fields[current.field.id] = { id: current.targetGuid, name: current.field.internalName };
    this.validateBindings(projected);
    const token = lease ? lease.token : newId(); const childId = lease ? newId() : token;
    const report: RunReport = { ...this.runMetadata(stored, 'draft', 'ColumnReplacement'), ...(lease ? { parentRunId: token } : {}),
      id: childId, solutionId: stored.definition.id, releaseId: stored.currentRelease, target: this.webUrl,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '', warnings: current.dependencies.slice(),
      columnCopy: { resourceId: current.replacement.resourceId, listId: current.listId, sourceGuid: current.sourceGuid, targetGuid: current.targetGuid, targetFieldId: current.field.id },
      operations: [{ key: 'column:create', label: 'Reserve/create replacement ' + current.field.internalName + '; original column ' + current.source.internalName + ' retained', status: 'Pending', error: '' }]
        .concat(current.rows.map(row => ({ key: 'column:item:' + row.itemId, label: 'Copy column value for item ' + row.itemId, status: 'Pending', error: '' })))
        .concat([{ key: 'column:finalize', label: 'Verify copied values, configure constraints, retain original values and save replacement draft', status: 'Pending', error: '' }]) };
    if (JSON.stringify(report).length > 4800000) { throw new Error('The replacement run journal would exceed its 5 MB limit. Split this work into smaller reviewed solutions before continuing; no values were changed.'); }
    await this.enterApplyOperation(stored, token, lease, true); await onProgress(clone(report));
    let reportEtag = ''; let runId = 0;
    const bindings = clone(stored.bindings);
    const binding = bindings.filter(value => value.resourceId === current.replacement.resourceId)[0];
    const persist = async (): Promise<void> => {
      reportEtag = await this.writeFile(this.reportUrl(report.id), report, reportEtag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE', JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      await onProgress(clone(report));
    };
    try {
      const locked = await this.columnCopyReview(stored, approved.replacement, approved.field.internalName, lease);
      if (locked.fingerprint !== current.fingerprint || locked.blockers.length) { throw new Error('The column review changed while acquiring the solution lock.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: report.id, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(report.id)
      })); runId = run.Id; await persist();
      report.operations[0].status = 'Executing'; await persist();
      current.solution.columnReplacements[0].reservation = report.id;
      await this.writeReplacementDraft(stored, current.solution, token);
      const path = this.listByBinding(binding);
      await this.assertClaim(report.solutionId, binding);
      const fields = await this.collection<FieldRow>(path + '/fields');
      let destination = fields.filter(value => value.Id.toLowerCase() === current.targetGuid)[0];
      if (!destination) {
        if (fields.some(value => value.InternalName.toLowerCase() === current.field.internalName.toLowerCase())) { throw new Error('The replacement name was taken after review.'); }
        const staged = { ...current.field, required: false, enforceUniqueValues: false, defaultValue: '' };
        const lookup = bindings.filter(value => value.resourceId === staged.lookupResourceId)[0];
        destination = await this.request<FieldRow>(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: 8,
            SchemaXml: fieldXml(staged, lookup ? lookup.listId : '').replace('<Field ', '<Field ID="{' + current.targetGuid + '}" ') }
        }));
      }
      if (!destination || destination.Id.toLowerCase() !== current.targetGuid || destination.InternalName !== current.field.internalName ||
          destination.TypeAsString !== current.field.type) { throw new Error('SharePoint did not create the exact reserved replacement identity/name/type. Inspect the retained run.'); }
      const destinationState = liveField(await this.request<FieldRow>(path + "/fields(guid'" + current.targetGuid + "')"));
      binding.fields[current.field.id] = { id: destination.Id, name: destination.InternalName };
      await this.checkpoint(stored, token, bindings);
      report.operations[0].status = 'Succeeded'; await persist();
      const list = await this.request<ListRow>(path + '?$select=ListItemEntityTypeFullName');
      if (!list.ListItemEntityTypeFullName) { throw new Error('The destination item entity type could not be verified.'); }
      for (let index = 0; index < current.rows.length; index++) {
        await this.lockedRow(stored.rowId, token); await this.checkEnvironment(true); await this.assertClaim(report.solutionId, binding);
        const row = current.rows[index]; const operation = report.operations[index + 1];
        operation.status = 'Executing'; await persist();
        const item = await this.request<DataItem>(path + '/items(' + row.itemId + ')');
        const sourceField = { ...current.field, type: current.source.type as FieldDefinition['type'], internalName: current.source.internalName };
        if (!item.__metadata || item.__metadata.etag !== row.etag || columnValueKey(this.dataValue(item, sourceField)) !== columnValueKey(row.source)) {
          throw new Error('Source item ' + row.itemId + ' changed after review. Review again; its original value was not changed by this run.');
        }
        const before = this.dataValue(item, current.field);
        if (row.before !== undefined && normalizedDataValue(before, current.field) !== normalizedDataValue(row.before, current.field)) {
          throw new Error('Replacement value for item ' + row.itemId + ' changed after review.');
        }
        if (normalizedDataValue(before, current.field) !== normalizedDataValue(row.value, current.field)) {
          if (row.before !== undefined && !current.replacement.overwrite && before !== '' && !(typeof before === 'object' && !before)) { throw new Error('The reviewed replacement value is not empty. Explicit overwrite approval is required.'); }
          const value = row.value;
          const body: { [name: string]: Object | DataValue } = { __metadata: { type: list.ListItemEntityTypeFullName } };
          if (current.field.type === 'MultiChoice') { body[current.field.internalName] = { __metadata: { type: 'Collection(Edm.String)' }, results: value }; } else if (current.field.type === 'URL' && value) {
            const link = value as { url: string; description: string };
            body[current.field.internalName] = { __metadata: { type: 'SP.FieldUrlValue' }, Url: link.url, Description: link.description };
          } else { body[current.field.internalName + (current.field.type === 'Lookup' || current.field.type === 'User' ? 'Id' : '')] = value; }
          await this.request(path + '/items(' + row.itemId + ')', 'MERGE', JSON.stringify(body), item.__metadata.etag);
        }
        const verified = await this.request<DataItem>(path + '/items(' + row.itemId + ')');
        if (normalizedDataValue(this.dataValue(verified, current.field), current.field) !== normalizedDataValue(row.value, current.field) ||
            columnValueKey(this.dataValue(verified, sourceField)) !== columnValueKey(row.source)) { throw new Error('Copied item ' + row.itemId + ' failed content verification.'); }
        operation.status = 'Succeeded'; await persist();
      }
      report.operations[report.operations.length - 1].status = 'Executing'; await persist();
      const pendingStored = await this.load(stored.rowId);
      const finalReview = await this.columnCopyReview(pendingStored, current.solution.columnReplacements[0], current.field.internalName);
      const verifiedCopy = (review: ColumnCopyReview): boolean => !review.blockers.length && review.rows.length === current.rows.length &&
          !review.rows.some((row, index) => row.itemId !== current.rows[index].itemId ||
            columnValueKey(row.source) !== columnValueKey(current.rows[index].source) ||
            normalizedDataValue(row.before, current.field) !== normalizedDataValue(current.rows[index].value, current.field));
      if (!verifiedCopy(finalReview) || !equal(finalReview.source, current.source) || !equal(finalReview.destination, destinationState)) {
        throw new Error('Source inventory or copied values changed during the run. Review/resume the saved pending replacement.');
      }
      await this.lockedRow(stored.rowId, token);
      for (const id of [current.field.id, current.replacement.sourceFieldId]) {
        await this.executeOperation({ key: 'column:configure:' + id, action: 'updateField', resourceId: current.replacement.resourceId,
          objectId: id, label: 'Configure reviewed column constraints', destructive: false }, current.solution, bindings);
      }
      const finished = clone(current.solution); delete finished.columnReplacements; finished.releaseId = '';
      const configured = await this.columnCopyReview(pendingStored, current.solution.columnReplacements[0], current.field.internalName);
      const verifiedPlan = makePlan(finished, this.webUrl, await this.solutionInventory(finished, bindings), bindings, false);
      const affected = [current.field.id, current.replacement.sourceFieldId];
      if (!verifiedCopy(configured) || verifiedPlan.operations.some(operation => operation.resourceId === current.replacement.resourceId &&
          affected.indexOf(operation.objectId) >= 0) || (verifiedPlan.issues || []).some(issue =>
          issue.resourceId === current.replacement.resourceId && affected.indexOf(issue.objectId) >= 0)) {
        throw new Error('Final column settings or copied values could not be verified. Inspect and resume the pending replacement before publishing.');
      }
      await this.writeReplacementDraft(pendingStored, finished, token);
      report.operations[report.operations.length - 1].status = 'Succeeded';
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      if (!lease) { await this.releaseLock(stored.rowId, token); }
      return this.load(stored.rowId);
    } catch (error) {
      report.status = 'Failed'; report.finished = new Date().toISOString(); report.error = message(error);
      report.operations.forEach(operation => {
        if (operation.status === 'Executing') { operation.status = 'Uncertain'; operation.error = report.error; } else if (operation.status === 'Pending') { operation.status = 'Skipped'; operation.error = 'Stopped after a column-copy failure.'; }
      });
      console.error('[SolutionInfrastructure] Column replacement failed; original values and run lock retained.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Column replacement failure journal could not be saved.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }

  private validateCaml(view: ViewDefinition): void {
    validateViewCaml(view);
  }

  private async checkpoint(stored: StoredSolution, token: string, bindings: Binding[]): Promise<void> {
    this.validateBindings(bindings);
    const row = await this.lockedRow(stored.rowId, token);
    if (this.targetContext) { await this.updateTarget(target => { target.bindings = clone(bindings); }); return; }
    await this.mergeRow(stored.rowId, row.__metadata.etag, { Bindings: JSON.stringify(bindings) });
  }

  private async existingClaim(listId: string): Promise<OwnershipClaim> {
    if (this.targetContext) {
      const record = await this.coordinationRecord('list:' + byId(listId).toLowerCase());
      if (record) {
        this.assertCoordinationOwner(record.value);
        return record.value.claim as OwnershipClaim;
      }
      return undefined;
    }
    const name = 'ownership-' + byId(listId).toLowerCase() + '.json';
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files?$select=Name&$filter=Name eq '" + odata(name) + "'");
    return files.length ? this.centralRequest<OwnershipClaim>(filePath(this.libraryUrl + '/' + name) + '/$value') : undefined;
  }
  private coordinationOwner(claim: Object): Object {
    return { storage: this.targetContext.storage, registry: this.targetContext.registry, targetId: this.targetContext.id, claim };
  }
  private async privateFolderClaim(url: string): Promise<SecurityFolderClaim> {
    const key = sha256(this.webUrl.toLowerCase() + ':' + url.toLowerCase());
    if (this.targetContext) {
      const record = await this.coordinationRecord('private-folder:' + key);
      if (!record) { return undefined; }
      this.assertCoordinationOwner(record.value);
      return record.value.claim as SecurityFolderClaim;
    }
    const name = 'private-folder-ownership-' + key + '.json';
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) +
      "')/files?$select=Name&$filter=Name eq '" + odata(name) + "'");
    if (files.length > 1) { throw new Error('Ambiguous private folder ownership evidence.'); }
    return files.length ? this.centralRequest<SecurityFolderClaim>(filePath(this.libraryUrl + '/' + name) + '/$value') : undefined;
  }
  private async claimPrivateFolder(claim: SecurityFolderClaim): Promise<void> {
    const existing = await this.privateFolderClaim(claim.url);
    if (existing && equal(existing, claim)) { return; }
    const reservation = clone(claim); delete reservation.nativePath;
    const binding = existing && !existing.nativePath && !!claim.nativePath && equal(existing, reservation) &&
      /^\/web\/lists\(guid'[a-f0-9-]{36}'\)\/items\([1-9][0-9]*\)$/i.test(claim.nativePath);
    if (existing && !binding) { throw new Error('Private folder owner/path already claimed; automatic owner changes are prohibited.'); }
    const key = sha256(this.webUrl.toLowerCase() + ':' + claim.url.toLowerCase());
    if (this.targetContext) {
      await this.verifyTarget();
      if (binding) {
        const record = await this.coordinationRecord('private-folder:' + key);
        if (!record) { throw new Error('Private folder reservation disappeared.'); }
        this.assertCoordinationOwner(record.value);
        if (!equal(record.value.claim, existing)) { throw new Error('Private folder reservation changed before native identity binding.'); }
        const list = await this.request<ListRow>(this.coordinationPath() + '?$select=ListItemEntityTypeFullName');
        await this.request(this.coordinationPath() + '/items(' + record.id + ')', 'MERGE', JSON.stringify({
          __metadata: { type: list.ListItemEntityTypeFullName }, Payload: JSON.stringify(this.coordinationOwner(claim))
        }), record.etag);
      } else {
        await this.writeCoordination('private-folder:' + key, this.coordinationOwner(claim));
      }
    } else {
      const url = this.libraryUrl + '/private-folder-ownership-' + key + '.json';
      const etag = binding ? (await this.centralRequest<FileRow>(filePath(url) + '?$select=ETag')).ETag : '';
      if (binding && (!etag || !equal(await this.privateFolderClaim(claim.url), existing))) {
        throw new Error('Private folder reservation changed before native identity binding.');
      }
      await this.writeFile(url, claim, etag, claim.solutionId, 'Ownership', '', claim.folderId);
    }
    if (!equal(await this.privateFolderClaim(claim.url), claim)) { throw new Error('Private folder ownership persistence could not be verified.'); }
  }
  private assertCoordinationOwner(value: CoordinationPayload): void {
    if (!value || !equal(value.storage, this.targetContext.storage) || value.registry !== this.targetContext.registry ||
        value.targetId !== this.targetContext.id || !value.claim) {
      throw new Error('This native resource is claimed by another central Manager registry or deployment target.');
    }
  }

  private async claim(solutionId: string, resourceId: string, listId: string): Promise<void> {
    const existing = await this.existingClaim(listId);
    if (existing) {
      if (existing.solutionId !== solutionId || existing.resourceId !== resourceId || existing.listId.toLowerCase() !== listId.toLowerCase()) {
        throw new Error('This list/library is already claimed by another solution/resource.');
      }
      if (this.targetContext) { await this.writeCoordination('list:' + byId(listId).toLowerCase(),
        this.coordinationOwner({ solutionId, resourceId, listId })); }
      return;
    }
    if (this.targetContext) { await this.writeCoordination('list:' + byId(listId).toLowerCase(),
      this.coordinationOwner({ solutionId, resourceId, listId })); return; }
    await this.writeFile(this.libraryUrl + '/ownership-' + byId(listId).toLowerCase() + '.json',
      { solutionId, resourceId, listId }, '', solutionId, 'Ownership', '', resourceId);
  }

  private async assertClaim(solutionId: string, binding: Binding): Promise<void> {
    if (!binding) { throw new Error('Operation requires a registered resource binding.'); }
    const existing = await this.existingClaim(binding.listId);
    if (!existing || existing.solutionId !== solutionId || existing.resourceId !== binding.resourceId || existing.listId.toLowerCase() !== binding.listId.toLowerCase()) {
      throw new Error('Resource ownership claim is missing or belongs to another solution. Re-adopt verified resources before executing.');
    }
  }

  private async unclaim(solutionId: string, binding: Binding): Promise<void> {
    const existing = await this.existingClaim(binding.listId);
    if (!existing) { throw new Error('Ownership claim is missing; inspect registry integrity before recovery.'); }
    if (existing.solutionId !== solutionId || existing.resourceId !== binding.resourceId) { throw new Error('Ownership claim mismatch.'); }
    if (this.targetContext) {
      const record = await this.coordinationRecord('list:' + byId(binding.listId).toLowerCase());
      if (!record) { throw new Error('Destination ownership must be verified before releasing a claim.'); }
      this.assertCoordinationOwner(record.value);
      await this.request(this.coordinationPath() + '/items(' + record.id + ')', 'DELETE', undefined, record.etag);
      return;
    }
    const path = filePath(this.libraryUrl + '/ownership-' + byId(binding.listId).toLowerCase() + '.json');
    const file = await this.centralRequest<FileRow>(path + '?$select=ETag');
    await this.centralRequest(path, 'DELETE', undefined, file.ETag);
  }

  private listByBinding(binding: Binding): string {
    if (!binding) { throw new Error('Operation requires a registered resource binding.'); }
    return "/web/lists(guid'" + byId(binding.listId) + "')";
  }

  private async provisioningRequest<T>(path: string, method: string, body?: string, etag?: string): Promise<T> {
    try { return await this.request<T>(path, method, body, etag); } catch (error) {
      const failure: ProvisioningError = error;
      // Only a resource mutation's explicit bad-request response may be isolated.
      if (failure && failure.statusCode === 400) { failure.operationRejected = true; }
      throw error;
    }
  }

  private async executeOperation(op: Operation, solution: SolutionDefinition, bindings: Binding[], policy?: ManagedColumnPolicy): Promise<void> {
    if (op.action === 'createManagedSiteField') {
      const column = policy && policy.columns.filter(value => !value.retired && value.source === 'site' && value.field.id === op.objectId)[0];
      if (!column) { throw new Error('Native site-column creation requires the reviewed managed definition.'); }
      const root = await this.managedSiteColumnScope(this.webUrl);
      await this.managedSiteColumnPermissions(root);
      if (await this.managedSiteField(column, root, true)) { return; }
      try {
        const created = await this.transportRequest<FieldRow>(root.url, '/web/fields/createFieldAsXml', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
            SchemaXml: this.managedSiteSchema(column), Options: 0 }
        }));
        if (byId(created.Id).toLowerCase() !== managedColumnNativeId(column)) { throw new Error('Native site-column creation returned a different GUID.'); }
        await this.managedSiteField(column, root);
        if (!equal(root, await this.identity(root.url))) { throw new Error('Destination root changed after native creation.'); }
      } catch (error) {
        throw new Error(message(error) + ' Native site-column creation may have succeeded. Inspect GUID ' + column.site.fieldId +
          ' at ' + root.url + ', recover the retained run lock and Compare again. No rollback, local fallback or blind replay was attempted.');
      }
      return;
    }
    const resource = solution.resources.filter(value => value.id === op.resourceId)[0];
    let binding = bindings.filter(value => value.resourceId === op.resourceId)[0];
    if (op.action === 'createResource') {
      const list = await this.provisioningRequest<ListRow>('/web/lists/add', 'POST', JSON.stringify({
        parameters: {
          __metadata: { type: 'SP.ListCreationInformation' }, Title: resourceTitle(solution, resource), Description: resource.description,
          TemplateType: resource.kind === 'library' ? 101 : 100, Url: resource.url
        }
      }));
      binding = { resourceId: resource.id, listId: list.Id, url: resource.url, fields: {}, views: {} };
      await this.claim(solution.id, resource.id, list.Id);
      bindings.push(binding);
      return;
    }
    await this.assertClaim(solution.id, binding);
    const path = this.listByBinding(binding);
    if (op.action === 'updateResource') {
      await this.provisioningRequest(path, 'MERGE', JSON.stringify({
        __metadata: { type: 'SP.List' }, Title: resourceTitle(solution, resource), Description: resource.description, EnableVersioning: resource.versioning
      }), '*');
    } else if (op.action === 'updateBuiltInField') {
      validateResource(resource);
      const override = (resource.builtInOverrides || []).filter(value => value.internalName === op.objectId)[0];
      if (op.objectId !== 'Title' || !override) { throw new Error('Only explicit built-in Title metadata overrides may be applied.'); }
      const fieldPath = path + "/fields(guid'" + titleFieldId + "')";
      const field = liveField(await this.request<FieldRow>(fieldPath));
      if (!supportsTitleMetadata(field)) { throw new Error('The target Title field identity/type or metadata permissions changed. Compare again.'); }
      await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify({
        __metadata: { type: 'SP.FieldText' },
        ...(override.title !== undefined ? { Title: override.title } : {}),
        ...(override.description !== undefined ? { Description: override.description } : {})
      }), '*');
    } else if (op.action === 'createField' || op.action === 'registerField' || op.action === 'updateField') {
      const field = resource.fields.filter(value => value.id === op.objectId)[0];
      const column = policy && policy.columns.filter(value => !value.retired && value.field.id === op.objectId)[0];
      if (isManagedColumnId(op.objectId) && !column) { throw new Error('Managed columns require their reviewed central policy.'); }
      if (op.action === 'registerField') {
        const row = await this.request<FieldRow>(path + "/fields(guid'" + managedColumnNativeId(column) + "')");
        const site = column.source === 'site' ? await this.managedSiteField(column) : undefined;
        if (row.InternalName !== field.internalName || row.TypeAsString !== field.type || liveField(row).protected) {
          throw new Error('Managed column identity changed before registration.');
        }
        if (site && fieldSchema(row.SchemaXml).getAttribute('SourceID') !== fieldSchema(site.SchemaXml).getAttribute('SourceID')) {
          throw new Error('The destination list column is not linked to the required site column source.');
        }
        binding.fields[field.id] = { id: row.Id, name: row.InternalName };
        return;
      }
      if (op.action === 'createField') {
        const target = bindings.filter(value => value.resourceId === field.lookupResourceId)[0];
        const site = column && column.source === 'site' ? await this.managedSiteField(column) : undefined;
        const schemaXml = site ? site.SchemaXml : column ? fieldXml(field).replace('<Field ',
          '<Field ID="{' + managedColumnNativeId(column) + '}" ') : fieldXml(field, target ? target.listId : '');
        const created = await this.provisioningRequest<FieldRow>(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: schemaXml, Options: 8 }
        }));
        if (column) {
          const verified = await this.request<FieldRow>(path + "/fields(guid'" + managedColumnNativeId(column) + "')");
          if (byId(created.Id).toLowerCase() !== managedColumnNativeId(column) ||
              byId(verified.Id).toLowerCase() !== managedColumnNativeId(column) || verified.InternalName !== field.internalName ||
              verified.TypeAsString !== field.type || site &&
              fieldSchema(verified.SchemaXml).getAttribute('SourceID') !== fieldSchema(site.SchemaXml).getAttribute('SourceID')) {
            throw new Error('Managed column creation could not be verified against its exact native identity and site-column source.');
          }
        }
        binding.fields[field.id] = { id: created.Id, name: created.InternalName };
      } else {
        if (column && column.source === 'site') { throw new Error('Shared site-column settings cannot be overridden through managed-column Apply.'); }
        const fieldPath = path + "/fields(guid'" + byId(binding.fields[field.id].id) + "')";
        const metadata = { type: 'SP.Field' + (field.type === 'Text' ? 'Text' : field.type === 'Note' ? 'MultiLineText' : field.type === 'Lookup' ? 'Lookup' : field.type === 'User' ? 'User' : field.type === 'URL' ? 'Url' : field.type) };
        const current = field.enforceUniqueValues !== undefined || field.noteTextMode !== undefined ? await this.request<FieldRow>(fieldPath) : undefined;
        if (field.enforceUniqueValues !== undefined) {
          if (!current || typeof current.Indexed !== 'boolean' || typeof current.EnforceUniqueValues !== 'boolean') {
            throw new Error('Unable to read the current column indexing and uniqueness settings.');
          }
          if (field.enforceUniqueValues && !current.Indexed) {
            await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify({ __metadata: metadata, Indexed: true }), '*');
          } else if (!field.enforceUniqueValues && current.EnforceUniqueValues && !field.indexed) {
            await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify({ __metadata: metadata, EnforceUniqueValues: false }), '*');
          }
        }
        if (field.noteTextMode !== undefined) {
          if (!current || !current.SchemaXml) { throw new Error('Unable to read the current multiline text schema. No formatting settings were changed.'); }
          const schema = fieldSchema(current.SchemaXml);
          const attributes = noteModeAttributes(field.noteTextMode);
          Object.keys(attributes).forEach(name => schema.setAttribute(name, attributes[name]));
          await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify({
            __metadata: metadata, SchemaXml: new XMLSerializer().serializeToString(schema)
          }), '*');
        }
        const body = {
          __metadata: metadata,
          Title: field.title, Required: field.required, Indexed: field.indexed, DefaultValue: field.defaultValue,
          ...(field.description !== undefined ? { Description: field.description } : {}),
          ...(field.enforceUniqueValues !== undefined ? { EnforceUniqueValues: field.enforceUniqueValues } : {}),
          ...(field.dateTimeFormat !== undefined ? { DisplayFormat: field.dateTimeFormat === 'dateOnly' ? 0 : 1 } : {}),
          ...(field.userSelectionMode !== undefined ? { SelectionMode: field.userSelectionMode === 'peopleOnly' ? 0 : 1 } : {})
        };
        if (field.type === 'Choice' || field.type === 'MultiChoice') {
          await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify({ ...body, __metadata: { type: field.type === 'MultiChoice' ? 'SP.FieldMultiChoice' : 'SP.FieldChoice' }, Choices: { results: field.choices } }), '*');
        } else { await this.provisioningRequest(fieldPath, 'MERGE', JSON.stringify(body), '*'); }
      }
    } else if (op.action === 'createView' || op.action === 'updateView') {
      const view = resource.views.filter(value => value.id === op.objectId)[0];
      this.validateCaml(view);
      if (op.action === 'createView') {
        const created = await this.provisioningRequest<ViewRow>(path + '/views/add', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.ViewCreationInformation' }, Title: view.title, ViewFields: { results: view.fields },
            Query: view.query, RowLimit: view.rowLimit, Paged: true, SetAsDefaultView: false, PersonalView: false }
        }));
        binding.views[view.id] = { id: created.Id, name: view.title };
      } else {
        const viewPath = path + "/views(guid'" + byId(binding.views[view.id].id) + "')";
        await this.provisioningRequest(viewPath, 'MERGE', JSON.stringify({ __metadata: { type: 'SP.View' }, Title: view.title, ViewQuery: view.query, RowLimit: view.rowLimit, Paged: true }), '*');
        await this.provisioningRequest(viewPath + '/viewFields/removeAllViewFields', 'POST');
        for (const name of view.fields) { await this.provisioningRequest(viewPath + "/viewFields/addViewField('" + odata(name) + "')", 'POST'); }
      }
    } else if (op.action === 'deleteView') {
      await this.provisioningRequest(path + "/views(guid'" + byId(binding.views[op.objectId].id) + "')", 'DELETE', undefined, '*');
      delete binding.views[op.objectId];
    } else if (op.action === 'deleteField') {
      await this.provisioningRequest(path + "/fields(guid'" + byId(binding.fields[op.objectId].id) + "')", 'DELETE', undefined, '*');
      delete binding.fields[op.objectId];
    } else if (op.action === 'deleteResource') {
      await this.provisioningRequest(path + '/recycle', 'POST');
      await this.unclaim(solution.id, binding);
      bindings.splice(bindings.indexOf(binding), 1);
    } else { throw new Error('Unsupported provisioning operation.'); }
  }

  public async applyReviewedPlan(stored: StoredSolution, approved: Plan, resolutions: DeferredResolution[], cleanup: boolean,
    confirmation: string, onProgress: (report: RunReport) => void, securityReview?: SolutionSecurityReview): Promise<RunReport> {
    if (!solutionNameMatches(confirmation, approved.solution.name) || approved.target !== this.webUrl ||
        approved.solution.id !== stored.definition.id || pendingColumnResolution(stored.definition) || this.applyLease) {
      throw new Error('Authorize this Compare and finish any already-started column operation before applying staged changes.');
    }
    const publishedDefinition = withoutManagedColumns(approved.solution); publishedDefinition.releaseId = '';
    const savedDefinition = clone(stored.definition); savedDefinition.releaseId = '';
    if (!equal(publishedDefinition, savedDefinition)) { throw new Error('Publish the saved draft and compare again before combined Apply. Unpublished changes are not implicitly approved.'); }
    validateDeferredResolutions(approved, resolutions);
    const current = await this.compare(stored, cleanup);
    if (current.fingerprint !== approved.fingerprint || unresolvedPlanBlockers(current, resolutions).length) {
      throw new Error('The Compare changed or still has unresolved blockers. Review every affected row before any writes.');
    }
    const captured = resolutions.some(value => value.action === 'capture') ? await this.stageCapturedRegistrations(stored, approved, cleanup) : [];
    for (const resolution of resolutions) {
      if (resolution.action === 'capture') {
        if (!captured.some(value => equal(value, resolution))) { throw new Error('Staged capture registration was changed after review.'); }
      } else {
        await this.stagePlanResolution(stored, approved, resolution.issue.key, resolution.action, cleanup,
          resolution.copy, resolution.recreation, resolution.writersPaused);
      }
    }
    if (requiresSolutionSecurity(approved.solution) && !securityReview) { throw new Error('Review destination solution security before Apply; no security is implicitly approved.'); }
    if (securityReview) {
      await this.security.verifyBeforeInfrastructure(securityReview, withoutManagedColumns(approved.solution), await this.reviewedSecurityBindings(stored, resolutions));
    }
    let expectedInventory = await this.solutionInventory(stored.definition, stored.bindings, stored.captures, cleanup);
    if ((await this.capturedPlan(stored, approved.solution, expectedInventory, cleanup, approved.managedColumns)).fingerprint !== approved.fingerprint) {
      throw new Error('The site changed during resolution preflight; no Apply operation was started.');
    }
    const token = newId();
    const report: RunReport = { ...this.runMetadata(stored, 'snapshot', 'Infrastructure'), id: token,
      ...(approved.managedColumns ? { managedColumns: { revision: approved.managedColumns.revision,
        fingerprint: managedPolicyFingerprint(approved.managedColumns) } } : {}),
      solutionId: stored.definition.id, releaseId: stored.currentRelease, target: this.webUrl,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '', warnings: [],
      deferredApply: { baseFingerprint: approved.fingerprint, baseReleaseId: stored.currentRelease,
        choices: resolutions.map(resolution => ({ issueKey: resolution.issue.key, label: resolution.issue.label,
          action: resolution.action, fingerprint: resolution.fingerprint })), childRuns: [], needsPublish: false },
      operations: resolutions.map(resolution => ({ key: 'resolution:' + resolution.issue.key,
        label: resolution.action + ': ' + resolution.issue.label, status: 'Pending', error: '' }))
        .concat([{ key: 'infrastructure', label: 'Apply remaining reviewed infrastructure changes', status: 'Pending', error: '' }]) };
    if (securityReview) {
      report.solutionSecurity = { fingerprint: sha256(securityReview.fingerprint) };
      report.operations.push({ key: 'security', label: 'Apply explicitly reviewed solution security', status: 'Pending', error: '' });
    }
    await this.acquire(stored, token);
    const lease: ApplyLease = { token, expectedDefinition: clone(stored.definition),
      ...(this.targetContext ? { targetFingerprint: targetFingerprint(this.targetContext) } : {}) };
    this.applyLease = lease;
    let working = stored; let reportEtag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      reportEtag = await this.writeFile(this.reportUrl(token), report, reportEtag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status, ReleaseId: report.releaseId }), '*'); }
      onProgress(clone(report));
    };
    const childProgress = async (child: RunReport): Promise<void> => {
      const active = child.operations.filter(value => value.status === 'Executing')[0];
      if (active) { this.progress('apply', active.label, child.operations.filter(value => value.status === 'Succeeded').length, child.operations.length); }
      if (report.deferredApply.childRuns.indexOf(child.id) < 0) { report.deferredApply.childRuns.push(child.id); }
      report.warnings = report.warnings.concat((child.warnings || []).filter(warning => report.warnings.indexOf(warning) < 0));
      await persist();
    };
    const acceptWorking = async (): Promise<void> => {
      working = await this.load(stored.rowId); lease.expectedDefinition = clone(working.definition);
    };
    try {
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      })); runId = run.Id; await persist();
      const locked = await this.compare(stored, cleanup);
      if (locked.fingerprint !== approved.fingerprint) { throw new Error('The reviewed site changed while acquiring the Apply lock.'); }
      if (securityReview) {
        await this.security.verifyBeforeInfrastructure(securityReview, withoutManagedColumns(approved.solution), await this.reviewedSecurityBindings(stored, resolutions));
      }
      const rank = (resolution: DeferredResolution): number => resolution.action === 'capture' || resolution.action === 'adopt' || resolution.action === 'missing' ||
        resolution.action === 'registration' ? 0 : resolution.action === 'recreate' ? 1 : resolution.action === 'replace' ? 2 : 3;
      const ordered = resolutions.slice().sort((left, right) => rank(left) - rank(right));
      for (const resolution of ordered) {
        await this.lockedRow(stored.rowId, token);
        assertResolutionInventory(expectedInventory, await this.solutionInventory(working.definition, working.bindings, working.captures, cleanup));
        const operation = report.operations.filter(value => value.key === 'resolution:' + resolution.issue.key)[0];
        operation.status = 'Executing'; await persist();
        const issue = resolution.issue;
        if (issue.actualField) {
          const binding = working.bindings.filter(value => value.resourceId === issue.resourceId)[0];
          const actual = binding && (await this.inventory([binding.listId])).filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
          const field = actual && actual.fields.filter(value => value.id.toLowerCase() === issue.actualField.id.toLowerCase())[0];
          if (!field || !equal(field, issue.actualField)) { throw new Error('The staged source column changed: ' + issue.label + '. No unreviewed source is used.'); }
        }
        if (issue.code === 'registration') {
          const bindings = registrationBindings(working.bindings, working.definition, issue, resolution.action !== 'registration');
          await this.assertClaim(working.definition.id, bindings.filter(value => value.resourceId === issue.resourceId)[0]);
          await this.checkpoint(working, token, bindings); await acceptWorking();
        }
        if (resolution.action === 'capture') {
          if (!(working.captures || []).some(value => equal(value, resolution.capture))) { throw new Error('Staged capture registration changed before execution.'); }
          await this.verifyCaptureOwnership(working.definition.id, resolution.capture);
          const bindings = captureBindings(working.bindings, [resolution.capture], await this.inventory([resolution.capture.listId]), this.webUrl);
          this.progress('registration', issue.label);
          await this.claim(working.definition.id, issue.resourceId, resolution.capture.listId);
          await this.checkpoint(working, token, bindings);
          await this.writeCaptures(working, working.captures.filter(value => value.resourceId !== issue.resourceId));
        } else if (resolution.action === 'adopt') {
          await this.adopt(working, issue.resourceId, issue.actualId, confirmation, lease);
        } else if (resolution.action === 'missing') {
          const bindings = clone(working.bindings);
          const binding = bindings.filter(value => value.resourceId === issue.resourceId)[0];
          if (!binding) { throw new Error('The missing registration changed before execution.'); }
          if (issue.kind === 'resource') { bindings.splice(bindings.indexOf(binding), 1); } else {
            await this.assertClaim(working.definition.id, binding);
            delete (issue.kind === 'field' ? binding.fields : binding.views)[issue.objectId];
          }
          await this.checkpoint(working, token, bindings);
        } else if (resolution.action === 'recreate') {
          const fresh = await this.reviewColumnRecreation(working, issue.resourceId, issue.objectId,
            resolution.recreation.recreation.allowDataLoss, resolution.recreation.recreation);
          if (fresh.blockers.length || fresh.itemCount !== resolution.recreation.itemCount ||
              !equal(fresh.field, resolution.recreation.field) || !equal(fresh.recreation, resolution.recreation.recreation)) {
            throw new Error('The staged recreation dependencies/count changed: ' + issue.label);
          }
          await this.recreateColumn(working, fresh, confirmation, resolution.writersPaused, childProgress, lease);
        } else if (resolution.action === 'replace') {
          const fresh = await this.columnCopyReview(working, resolution.copy.replacement, resolution.copy.field.internalName, lease);
          const values = (review: ColumnCopyReview): Object => review.rows.map(row =>
            ({ itemId: row.itemId, source: row.source, before: row.before, value: row.value, error: row.error }));
          if (fresh.blockers.length || !equal(fresh.source, resolution.copy.source) ||
              !equal(fresh.field, resolution.copy.field) || !equal(values(fresh), values(resolution.copy))) {
            throw new Error('The staged copy source, values or conversion changed: ' + issue.label);
          }
          await this.copyColumn(working, fresh, confirmation, childProgress, lease);
        } else if (resolution.action === 'keep') {
          const definition = keepSiteColumn(working.definition, issue.resourceId, issue.objectId, issue.actualField, working.bindings);
          await this.writeReplacementDraft(working, definition, token);
        }
        const afterInventory = await this.solutionInventory(working.definition, working.bindings, working.captures, cleanup);
        assertResolutionInventory(expectedInventory, afterInventory, resolution); expectedInventory = afterInventory;
        await acceptWorking(); operation.status = 'Succeeded'; await persist();
      }
      const infrastructure = report.operations.filter(value => value.key === 'infrastructure')[0];
      infrastructure.status = 'Executing'; await persist();
      const beforeInfrastructure = await this.solutionInventory(working.definition, working.bindings, working.captures, cleanup);
      assertResolutionInventory(expectedInventory, beforeInfrastructure);
      await this.assertManagedPolicy(approved.managedColumns);
      const effective = managedColumnDefinition(working.definition, approved.managedColumns || emptyManagedColumnPolicy());
      const remainingState = await this.inventory(undefined, { solution: effective, bindings: working.bindings, captures: [], cleanup });
      const remaining = await this.reviewManagedSitePlan(makePlan(effective, this.webUrl,
        remainingState, working.bindings, cleanup, approved.managedColumns), remainingState, working.bindings);
      if (remaining.blockers.length) { throw new Error('The staged resolutions leave unresolved configuration blockers: ' + remaining.blockers.join(' ')); }
      await this.apply(working, remaining, cleanup, confirmation, childProgress, lease);
      await acceptWorking(); infrastructure.status = 'Succeeded';
      if (securityReview) {
        const operation = report.operations.filter(value => value.key === 'security')[0];
        operation.status = 'Executing'; await persist();
        await this.security.executeAfterInfrastructure(securityReview, working.definition, working.bindings, async label => {
          await this.lockedRow(stored.rowId, token);
          operation.label = label; report.solutionSecurity.result = clone(this.security.lastResult); await persist();
        });
        report.solutionSecurity.result = clone(this.security.lastResult); operation.status = 'Succeeded';
        if (this.targetContext) { await this.updateTarget(target => {
          target.groupMappings = clone(this.security.lastResult.groups);
        }); }
      }
      const before = withoutManagedColumns(approved.solution); before.releaseId = '';
      const after = clone(working.definition); after.releaseId = '';
      report.deferredApply.needsPublish = !equal(before, after);
      if (report.deferredApply.needsPublish) {
        const metadata = this.runMetadata(working, 'draft', 'Infrastructure');
        report.source = metadata.source; report.sourceVersion = metadata.sourceVersion; report.releaseId = '';
        report.warnings.push('Reviewed resolutions changed the saved draft. Publish a new snapshot to record that resulting design; the old snapshot is not marked fully applied.');
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      if (!report.deferredApply.needsPublish && await this.activateThemeAfterApply(stored, report)) { await persist(); }
      await this.releaseLock(stored.rowId, token, report.deferredApply.needsPublish ? {} : { LastApplied: stored.currentRelease });
      return report;
    } catch (error) {
      if (securityReview && this.security.lastResult) { report.solutionSecurity.result = clone(this.security.lastResult); }
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      report.operations.forEach(operation => {
        if (operation.status === 'Executing') { operation.status = 'Uncertain'; operation.error = report.error; } else if (operation.status === 'Pending') {
          operation.status = 'Skipped'; operation.error = 'Withheld after an uncertain reviewed-plan failure.';
        }
      });
      console.error('[SolutionInfrastructure] Combined Apply failed; lock and child journals retained.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Combined Apply failure journal could not be saved.', journalError);
        report.error += ' Failure journal unavailable: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token + '. Inspect the child journals, recover the lock and resume any already-started column operation before comparing remaining changes.');
    } finally { this.applyLease = undefined; }
  }

  public async apply(stored: StoredSolution, approved: Plan, cleanup: boolean, confirmation: string,
    onProgress: (report: RunReport) => void | Promise<void>, lease?: ApplyLease): Promise<RunReport> {
    if (!lease && requiresSolutionSecurity(approved.solution)) { throw new Error('Solution security must be reviewed and executed through Apply Approved Plan.'); }
    if (!solutionNameMatches(confirmation, approved.solution.name)) { throw new Error('Type the exact solution name to authorize execution. Leading and trailing whitespace is ignored; case and internal spacing must match.'); }
    if (approved.target !== this.webUrl || approved.solution.id !== stored.definition.id) { throw new Error('Plan target/solution mismatch.'); }
    approved.solution.resources.forEach(resource => resource.views.forEach(view => this.validateCaml(view)));
    await this.assertManagedPolicy(approved.managedColumns);
    const effective = lease ? managedColumnDefinition(stored.definition, approved.managedColumns || emptyManagedColumnPolicy()) : undefined;
    const leaseState = lease ? await this.inventory(undefined, { solution: effective, bindings: stored.bindings, captures: [], cleanup }) : [];
    const current = lease ? await this.reviewManagedSitePlan(makePlan(effective, this.webUrl,
      leaseState, stored.bindings, cleanup, approved.managedColumns), leaseState, stored.bindings) : await this.compare(stored, cleanup);
    if (current.fingerprint !== approved.fingerprint) { throw new Error('Site or release changed after preview. Compare again.'); }
    if (current.blockers.length) { throw new Error('Resolve every blocker before applying.'); }
    this.validateBindings(stored.bindings);
    const projectedBindings = clone(stored.bindings);
    current.solution.resources.forEach(resource => {
      let binding = projectedBindings.filter(value => value.resourceId === resource.id)[0];
      if (!binding) { binding = { resourceId: resource.id, listId: '00000000-0000-0000-0000-000000000000', url: resource.url, fields: {}, views: {} }; projectedBindings.push(binding); }
      resource.fields.forEach(field => binding.fields[field.id] = { id: '00000000-0000-0000-0000-000000000000', name: field.internalName });
      resource.views.forEach(view => binding.views[view.id] = { id: '00000000-0000-0000-0000-000000000000', name: view.title });
    });
    // Projected GUIDs estimate storage size; they are not ownership identities.
    this.validateBindingSize(projectedBindings);
    const token = lease ? lease.token : newId(); const childId = lease ? newId() : token;
    await this.enterApplyOperation(stored, token, lease);
    const report: RunReport = {
      ...this.runMetadata(stored, lease ? 'draft' : 'snapshot', lease ? 'InfrastructureStep' : 'Infrastructure'),
      ...(lease ? { parentRunId: token } : {}),
      id: childId, solutionId: stored.definition.id, releaseId: current.solution.releaseId, target: this.webUrl,
      ...(current.managedColumns ? { managedColumns: { revision: current.managedColumns.revision,
        fingerprint: managedPolicyFingerprint(current.managedColumns) } } : {}),
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: current.operations.map(op => ({ key: op.key, label: op.label, status: 'Pending', error: '' }))
    };
    const bindings = clone(stored.bindings);
    const unavailable: { resourceId: string; reason: string }[] = [];
    const blockResource = (op: Operation): void => {
      unavailable.push({ resourceId: op.resourceId, reason: 'Skipped because this resource failed: ' + op.label });
      let changed = true;
      while (changed) {
        changed = false;
        current.solution.resources.forEach(resource => {
          if (unavailable.some(value => value.resourceId === resource.id)) { return; }
          const dependency = resource.fields.filter(field => field.type === 'Lookup' &&
            unavailable.some(value => value.resourceId === field.lookupResourceId))[0];
          if (dependency) {
            unavailable.push({ resourceId: resource.id, reason: 'Skipped because lookup ' + resource.name + '/' + dependency.title +
              ' depends on an unavailable resource (' + dependency.lookupResourceId + ').' });
            changed = true;
          }
        });
      }
    };
    let reportEtag = '';
    let runId = 0;
    const persist = async (): Promise<void> => {
      reportEtag = await this.writeFile(this.reportUrl(report.id), report, reportEtag, report.solutionId, 'Run', report.releaseId);
      if (runId) {
        await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE', JSON.stringify({
          __metadata: { type: this.runsType }, Status: report.status
        }), '*');
      }
      await onProgress(clone(report));
    };
    try {
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: report.id, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(report.id)
      }));
      runId = run.Id;
      await persist();
      for (let index = 0; index < current.operations.length; index++) {
        await this.lockedRow(stored.rowId, token);
        await this.assertManagedPolicy(current.managedColumns);
        const operation = current.operations[index]; const progress = report.operations[index];
        const blocked = unavailable.filter(value => value.resourceId === operation.resourceId)[0];
        if (unavailable.length && operation.destructive || blocked) {
          progress.status = 'Skipped';
          progress.error = operation.destructive ? 'Destructive cleanup was withheld because an earlier operation failed.' : blocked.reason;
          await persist();
          continue;
        }
        progress.status = 'Executing';
        this.progress('apply', operation.label, index, current.operations.length);
        await persist();
        try { await this.executeOperation(operation, current.solution, bindings, current.managedColumns); } catch (error) {
          const failure: ProvisioningError = error;
          if (!failure || !failure.operationRejected) { throw error; }
          progress.error = message(error);
          console.error('[SolutionInfrastructure] Resource operation rejected; independent resources may continue.', error);
          await this.checkpoint(stored, token, bindings);
          progress.status = 'Failed';
          blockResource(operation);
          await persist();
          continue;
        }
        await this.checkpoint(stored, token, bindings);
        progress.status = 'Succeeded';
        await persist();
      }
      if (unavailable.length) {
        report.status = 'CompletedWithErrors';
        report.error = 'Infrastructure apply completed with errors: ' + report.operations.filter(op => op.status === 'Failed').length +
          ' failed, ' + report.operations.filter(op => op.status === 'Skipped').length + ' skipped, ' +
          report.operations.filter(op => op.status === 'Succeeded').length + ' succeeded. Successful changes remain; no rollback was attempted. ' +
          'Destructive cleanup was withheld after the first failure. The snapshot was not marked fully applied. ' +
          'Inspect the operation errors, explicitly recover the lock and compare again.';
        report.finished = new Date().toISOString();
        await persist();
      } else {
        await this.assertManagedPolicy(current.managedColumns);
        for (const column of (current.managedColumns || emptyManagedColumnPolicy()).columns.filter(value =>
          !value.retired && value.source === 'site' && current.solution.resources.some(resource =>
            value.appliesTo === 'both' || value.appliesTo === resource.kind))) {
          await this.managedSiteField(column);
        }
        const verification = makePlan(current.solution, this.webUrl,
          await this.inventory(undefined, { solution: current.solution, bindings, captures: [], cleanup }), bindings, cleanup, current.managedColumns);
        if (verification.blockers.length || verification.operations.length) { throw new Error('Post-apply verification found differences. Inspect the site and compare again.'); }
        report.status = 'Succeeded';
        report.finished = new Date().toISOString();
        await persist();
        if (!lease) {
          if (await this.activateThemeAfterApply(stored, report)) { await persist(); }
          await this.releaseLock(stored.rowId, token, { LastApplied: current.solution.releaseId });
        }
        return report;
      }
    } catch (error) {
      report.status = 'Failed';
      report.error = message(error);
      report.finished = new Date().toISOString();
      const executing = report.operations.filter(op => op.status === 'Executing')[0];
      if (executing) { executing.status = 'Uncertain'; executing.error = (executing.error ? executing.error + ' ' : '') + report.error; }
      report.operations.filter(op => op.status === 'Pending').forEach(op => {
        op.status = 'Skipped'; op.error = 'Run stopped after a critical or uncertain failure: ' + report.error;
      });
      console.error('[SolutionInfrastructure] Run ' + token + ' failed. Lock retained for explicit recovery.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Failed to persist failure report. Download the visible report before leaving.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError);
        onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
    throw new Error(report.error + ' Run lock retained: ' + token);
  }

  public async runs(solutionId: string): Promise<RunSummary[]> {
    const filter = this.targetContext ? " and TargetWeb eq '" + odata(this.webUrl) + "'" : '';
    const rows = await this.centralCollection<RunSummary>(listPath(this.prefix + 'Runs') + "/items?$filter=SolutionId eq '" + odata(solutionId) + "'" + filter + '&$orderby=Id desc&$top=100');
    return rows.sort((a, b) => (Date.parse(b.Created) - Date.parse(a.Created) || 0) || b.Id - a.Id);
  }

  public async writeSolutionDeploymentJournal(report: RunReport, etag: string): Promise<string> {
    if (!report || report.operationKind !== 'SolutionDeployment' || !/^[a-f0-9]{32}$/.test(report.id) ||
        !report.solutionDeployment || report.target !== this.webUrl || !report.releaseId) {
      throw new Error('Invalid whole-solution deployment journal identity.');
    }
    if (this.targetContext) { assertTargetContext(this.targetContext, report.targetContext); }
    const next = await this.writeFile(this.reportUrl(report.id), report, etag, report.solutionId, 'Run', report.releaseId);
    const path = listPath(this.prefix + 'Runs') + '/items';
    const rows = await this.centralCollection<RunSummary>(path + "?$filter=Title eq '" + report.id + "'&$top=2");
    if (rows.length > 1 || rows.some(row => row.SolutionId !== report.solutionId ||
        row.ReleaseId !== report.releaseId || row.TargetWeb !== report.target || row.ReportUrl !== this.reportUrl(report.id))) {
      throw new Error('Whole-solution deployment journal index identity changed.');
    }
    const body = JSON.stringify({ __metadata: { type: this.runsType }, Title: report.id, SolutionId: report.solutionId,
      ReleaseId: report.releaseId, Status: report.status, TargetWeb: report.target, ReportUrl: this.reportUrl(report.id) });
    await this.centralRequest(path + (rows.length ? '(' + rows[0].Id + ')' : ''), rows.length ? 'MERGE' : 'POST',
      body, rows.length ? '*' : undefined);
    return next;
  }
  public async readRun(runId: string): Promise<RunReport> {
    if (!/^[a-f0-9]{32}$/.test(runId)) { throw new Error('Invalid run ID.'); }
    const report = await this.centralRequest<RunReport>(filePath(this.reportUrl(runId)) + '/$value');
    if (!report || report.id !== runId || typeof report.solutionId !== 'string' || typeof report.releaseId !== 'string' ||
      typeof report.target !== 'string' || typeof report.started !== 'string' || typeof report.finished !== 'string' ||
      typeof report.status !== 'string' || typeof report.error !== 'string' || !Array.isArray(report.operations) ||
      report.operations.some(op => !op || typeof op.key !== 'string' || typeof op.label !== 'string' ||
        typeof op.status !== 'string' || typeof op.error !== 'string') ||
      report.source !== undefined && report.source !== 'draft' && report.source !== 'snapshot' ||
      report.sourceVersion !== undefined && (typeof report.sourceVersion !== 'string' || !/^\d+\.\d+$/.test(report.sourceVersion)) ||
      report.componentVersion !== undefined && (typeof report.componentVersion !== 'string' || !/^\d+\.\d+\.\d+(\.\d+)?$/.test(report.componentVersion)) ||
      report.operationKind !== undefined && typeof report.operationKind !== 'string') {
      throw new Error('Run report identity/content is invalid. Inspect the recorded report; no execution state was changed.');
    }
    await this.assertRunTarget(report);
    if (report.parentRunId !== undefined && (typeof report.parentRunId !== 'string' || !/^[a-f0-9]{32}$/.test(report.parentRunId) || report.parentRunId === report.id)) {
      throw new Error('Recorded parent Apply identity is invalid.');
    }
    if (report.deferredApply) {
      const reviewed = report.deferredApply;
      if (typeof reviewed.baseFingerprint !== 'string' || !reviewed.baseFingerprint || typeof reviewed.needsPublish !== 'boolean' ||
          reviewed.baseReleaseId !== undefined && (typeof reviewed.baseReleaseId !== 'string' || reviewed.baseReleaseId.length > 100) ||
          !Array.isArray(reviewed.choices) || !Array.isArray(reviewed.childRuns) || reviewed.choices.length > 200 ||
          reviewed.childRuns.some((id, index) => typeof id !== 'string' || !/^[a-f0-9]{32}$/.test(id) ||
            id === report.id || reviewed.childRuns.indexOf(id) !== index) ||
          reviewed.choices.some(choice => !choice || typeof choice.issueKey !== 'string' || typeof choice.label !== 'string' ||
            ['keep', 'registration', 'missing', 'adopt', 'replace', 'recreate', 'capture'].indexOf(choice.action) < 0 ||
            typeof choice.fingerprint !== 'string' || !/^[a-f0-9]{64}$/.test(choice.fingerprint))) {
        throw new Error('Recorded staged choices or child journals are invalid.');
      }
    }
    if (report.solutionSecurity && (typeof report.solutionSecurity.fingerprint !== 'string' ||
        !/^[a-f0-9]{64}$/.test(report.solutionSecurity.fingerprint) || report.solutionSecurity.result &&
        (!Array.isArray(report.solutionSecurity.result.operations) || report.solutionSecurity.result.operations.some(operation =>
          !operation || typeof operation.path !== 'string' || typeof operation.action !== 'string' ||
          ['planned', 'verified', 'failed'].indexOf(operation.status) < 0 || operation.error !== undefined && typeof operation.error !== 'string')))) {
      throw new Error('Recorded solution security verification details are invalid.');
    }
    if (report.transferredOperations) { validateOperations(report.transferredOperations, report.solutionId); }
    if (report.issueImport) {
      validateIssueTransfer(report.issueImport.transfer, report.solutionId);
      if (!Array.isArray(report.issueImport.choices) || report.issueImport.choices.length !== report.issueImport.transfer.issues.length ||
        report.issueImport.choices.some((choice, index) => !choice || choice.key !== report.issueImport.transfer.issues[index].key ||
          ['keep', 'create', 'replace'].indexOf(choice.action) < 0) ||
        sha256(JSON.stringify({ transfer: report.issueImport.transfer, choices: report.issueImport.choices })) !== report.issueImport.fingerprint) {
        throw new Error('Recorded issue import payload/choices/fingerprint are invalid.');
      }
      report.issueImport.choices.forEach((choice, index) => {
        if (choice.action !== 'keep') { validateAttachmentImport(choice.key, report.issueImport.transfer.issues[index].attachments || [], choice.attachments); }
      });
    }
    return report;
  }

  private async assertRunTarget(report: RunReport): Promise<void> {
    if (!this.targetContext) { return; }
    if (report.targetContext) { assertTargetContext(this.targetContext, report.targetContext); } else if (!(await this.selectedTarget()).target.legacy || report.target !== this.webUrl) {
      throw new Error('Legacy run recovery is restricted to the reviewed original destination.');
    }
    if (report.solutionId !== this.targetContext.solutionId || report.target !== this.webUrl) {
      throw new Error('This run belongs to another solution or deployment target.');
    }
  }

  public async recoverLock(stored: StoredSolution, token: string, confirmation: string): Promise<StoredSolution> {
    if (this.targetContext) { assertTargetContext(this.targetContext, stored.targetContext); }
    if (!solutionNameMatches(confirmation, stored.definition.name) || typeof token !== 'string' ||
      !token.trim() || token.trim() !== stored.runId) { throw new Error('Recovery requires the solution name and current lock token. Case and internal spacing must match; outer whitespace is ignored.'); }
    const currentToken = token.trim();
    await this.releaseLock(stored.rowId, currentToken);
    this.logDiagnostic('Explicitly released interrupted lock ' + currentToken + '. Recompare and inspect uncertain operations before continuing.');
    return this.load(stored.rowId);
  }

  public async repairCreation(rowId: number): Promise<void> {
    const row = await this.centralRequest<RegistryRow>(this.registryPath(rowId));
    if (row.RunId !== 'initializing' || row.Bindings !== '[]') { throw new Error('Only an interrupted, empty initial registry row can be repaired here.'); }
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files?$select=Name");
    const filename = row.SolutionId + '-draft.json';
    if (files.some(file => file.Name === filename)) {
      const draft = await this.readDefinition(this.draftUrl(row.SolutionId));
      if (draft.definition.id !== row.SolutionId) { throw new Error('Incomplete draft identity mismatch. Export it for manual inspection.'); }
      await this.mergeRow(rowId, row.__metadata.etag, { RunId: '' });
    } else {
      await this.centralRequest(this.registryPath(rowId), 'DELETE', undefined, row.__metadata.etag);
    }
    this.logDiagnostic('Repaired interrupted initial registry row ' + rowId);
  }

  private async adoptionBindings(stored: StoredSolution, resourceId: string, listId: string): Promise<Binding[]> {
    const resource = stored.definition.resources.filter(value => value.id === resourceId)[0];
    if (!resource) { throw new Error('Select a resource definition before adopting.'); }
    const live = (await this.inventory([listId])).filter(value => value.id.toLowerCase() === byId(listId).toLowerCase())[0];
    if (!live || live.kind !== resource.kind) { throw new Error('The existing list/library type does not match the definition.'); }
    if (live.description.indexOf('[SPS-SIM:') === 0) { throw new Error('Manager storage cannot be adopted as a solution resource.'); }
    const expectedUrl = new URL(this.webUrl).pathname.replace(/\/$/, '') + '/' + resource.url;
    if (live.url.toLowerCase() !== expectedUrl.toLowerCase()) { throw new Error('Adoption requires the same URL as the resource definition.'); }
    const allSolutions = await this.listSolutions();
    for (const other of allSolutions) {
      const row = await this.centralRequest<RegistryRow>(this.registryPath(other.Id));
      const otherBindings = await this.bindingsForRow(row);
      if (otherBindings.some(owned => owned.listId.toLowerCase() === live.id.toLowerCase() && (other.Id !== stored.rowId || owned.resourceId !== resourceId))) {
        throw new Error('This list/library is already owned by another solution/resource.');
      }
    }
    const bindings = clone(stored.bindings);
    let binding = bindings.filter(value => value.resourceId === resourceId)[0];
    if (!binding) { binding = { resourceId, listId: live.id, url: resource.url, fields: {}, views: {} }; bindings.push(binding); }
    if (binding.listId !== live.id) { throw new Error('Cannot replace an existing binding.'); }
    resource.fields.forEach(field => {
      const actual = live.fields.filter(value => value.internalName === field.internalName)[0];
      if (actual) {
        if (actual.protected || actual.type !== field.type) { throw new Error('Cannot adopt incompatible/system field ' + field.internalName); }
        binding.fields[field.id] = { id: actual.id, name: actual.internalName };
      }
    });
    resource.views.forEach(view => {
      const actual = live.views.filter(value => value.title === view.title)[0];
      if (actual) { binding.views[view.id] = { id: actual.id, name: actual.title }; }
    });
    this.validateBindings(bindings);
    return bindings;
  }

  public async adopt(stored: StoredSolution, resourceId: string, listId: string, confirmation: string, lease?: ApplyLease): Promise<StoredSolution> {
    if (!solutionNameMatches(confirmation, stored.definition.name)) { throw new Error('Type the exact solution name to authorize adoption. Leading and trailing whitespace is ignored; case and internal spacing must match.'); }
    const bindings = await this.adoptionBindings(stored, resourceId, listId);
    const token = lease ? lease.token : newId();
    await this.enterApplyOperation(stored, token, lease);
    await this.claim(stored.definition.id, resourceId, listId);
    await this.checkpoint(stored, token, bindings);
    if (!lease) { await this.releaseLock(stored.rowId, token); }
    return this.load(stored.rowId);
  }

  public async repairOwnership(stored: StoredSolution, confirmation: string): Promise<StoredSolution> {
    if (!solutionNameMatches(confirmation, stored.definition.name)) { throw new Error('Type the exact solution name to reconcile missing ownership records. Leading and trailing whitespace is ignored; case and internal spacing must match.'); }
    const live = await this.solutionInventory(stored.definition, stored.bindings, stored.captures);
    const bindings = clone(stored.bindings);
    const token = newId();
    await this.acquire(stored, token);
    for (const binding of bindings.slice()) {
      const actual = live.filter(value => value.id === binding.listId)[0];
      if (!actual) {
        const existing = await this.existingClaim(binding.listId);
        if (existing) { await this.unclaim(stored.definition.id, binding); }
        bindings.splice(bindings.indexOf(binding), 1);
      } else {
        Object.keys(binding.fields).forEach(key => {
          if (!actual.fields.some(field => field.id === binding.fields[key].id)) { delete binding.fields[key]; }
        });
        Object.keys(binding.views).forEach(key => {
          if (!actual.views.some(view => view.id === binding.views[key].id)) { delete binding.views[key]; }
        });
      }
    }
    await this.checkpoint(stored, token, bindings);
    await this.releaseLock(stored.rowId, token);
    return this.load(stored.rowId);
  }

  public async captureResource(solution: SolutionDefinition, listId: string, bindings: Binding[]): Promise<{ resource: ResourceDefinition; warnings: string[]; systemColumns: string[] }> {
    const live = (await this.inventory([listId])).filter(value => value.id.toLowerCase() === byId(listId).toLowerCase())[0];
    return this.captureLiveResource(solution, live, bindings, false, (await this.managedColumnPolicy()).value);
  }
  private captureLiveResource(solution: SolutionDefinition, live: LiveResource, bindings: Binding[], inPlace: boolean = false, policy?: ManagedColumnPolicy):
    { resource: ResourceDefinition; warnings: string[]; systemColumns: string[] } {
    if (!live || (live.kind !== 'list' && live.kind !== 'library') || live.description.indexOf('[SPS-SIM:') === 0) {
      throw new Error('Select an ordinary list/library, not manager storage or a special template.');
    }
    const webPath = new URL(this.webUrl).pathname.replace(/\/$/, '') + '/';
    const resource = blankResource();
    resource.management = { intent: inPlace ? 'unmanaged' : 'managed' };
    resource.kind = live.kind;
    resource.name = live.title.replace(new RegExp('^' + solution.abbreviation + ' '), '').replace(new RegExp(' ' + solution.abbreviation + '$'), '');
    if (inPlace) { resource.name = resource.name.slice(0, 100); resource.titleOverride = live.title; }
    resource.url = live.url.slice(webPath.length);
    resource.description = live.description;
    resource.versioning = live.versioning;
    const warnings: string[] = [];
    if (live.kind === 'list') {
      if (live.itemPrivacy) {
        resource.itemPrivacy = clone(live.itemPrivacy);
        warnings.push('Captured list item privacy applies only after explicit native security review. Own means Created By; Manage Lists bypasses this setting and imported Author identities require review.');
      } else {
        warnings.push('List ReadSecurity/WriteSecurity evidence was unavailable or unsupported; item privacy is left unchanged, not certified.');
      }
    }
    const protectedColumns = live.fields.filter(field => field.protected && field.internalName !== 'Title').map(field => field.internalName);
    live.fields.filter(field => field.protected && field.system === false && field.internalName !== 'Title').forEach(field =>
      warnings.push('Custom column "' + field.title + '" (' + field.internalName + ') is hidden or read-only and cannot be included as an editable column.'));
    const title = live.fields.filter(value => value.internalName === 'Title')[0];
    if (supportsTitleMetadata(title)) {
      resource.builtInOverrides = [{ internalName: 'Title', title: title.title, description: title.description || '' }];
    } else if (title) { warnings.push('Excluded unsupported built-in Title metadata. Its identity/type or metadata permissions are not supported.'); }
    live.fields.filter(value => !value.protected).forEach(actual => {
      if (policy && policy.columns.some(column => managedColumnNativeId(column) === actual.id.toLowerCase())) {
        warnings.push('Centrally managed column is retained through policy, not copied into ordinary solution columns: ' + actual.internalName);
        return;
      }
      if (fieldTypes.indexOf(actual.type as FieldDefinition['type']) < 0 || ['ID', 'Title'].indexOf(actual.internalName) >= 0) {
        warnings.push('Excluded unsupported column: ' + actual.internalName + ' (' + actual.type + ')');
        return;
      }
      const field = blankField();
      field.internalName = actual.internalName; field.title = actual.title; field.description = actual.description || ''; field.type = actual.type as FieldDefinition['type'];
      field.required = actual.required; field.indexed = actual.indexed; field.choices = actual.choices.slice(); field.defaultValue = actual.defaultValue;
      field.enforceUniqueValues = actual.enforceUniqueValues;
      if (actual.enforceUniqueValues === undefined) { warnings.push('Uniqueness metadata was unavailable for column ' + actual.internalName + '; its uniqueness setting is not managed by the captured definition.'); }
      field.dateTimeFormat = actual.dateTimeFormat;
      field.userSelectionMode = actual.userSelectionMode;
      field.noteTextMode = actual.noteTextMode;
      if (field.type === 'DateTime' && field.dateTimeFormat === undefined || field.type === 'User' && field.userSelectionMode === undefined ||
          field.type === 'Note' && field.noteTextMode === undefined) {
        warnings.push('Type-specific settings were unavailable or unsupported for column ' + actual.internalName + '; they are not managed by the captured definition.');
      }
      if (field.type === 'Lookup') {
        const target = bindings.filter(binding => binding.listId.toLowerCase() === actual.lookupList.replace(/[{}]/g, '').toLowerCase())[0];
        if (!target || !solution.resources.some(value => value.id === target.resourceId)) {
          warnings.push('Excluded lookup ' + field.internalName + ': adopt its target into the solution first.'); return;
        }
        field.lookupResourceId = target.resourceId; field.lookupField = actual.lookupField; field.defaultValue = '';
      }
      if (field.type === 'User') { field.defaultValue = ''; }
      try {
        validateResource({ ...resource, fields: [field] });
        resource.fields.push(field);
      } catch (error) {
        warnings.push('Excluded column ' + field.internalName + ': ' + message(error));
      }
    });
    for (const view of live.views) {
      const definition: ViewDefinition = { id: newId(), title: view.title, fields: view.fields.slice(),
        rowLimit: inPlace ? view.rowLimit : Math.min(view.rowLimit, 500), query: view.query };
      try {
        validateResource({ ...resource, views: [definition] });
        this.validateCaml(definition);
        resource.views.push(definition);
      } catch (error) {
        warnings.push('Excluded view ' + view.title + ': ' + message(error));
      }
    }
    validateResource(resource);
    return { resource, warnings, systemColumns: protectedColumns };
  }

  private async verifyCaptureOwnership(solutionId: string, capture: CaptureRegistration): Promise<void> {
    await this.verifyCaptureSetOwnership(solutionId, [capture]);
  }
  private async verifyCaptureSetOwnership(solutionId: string, captures: CaptureRegistration[]): Promise<void> {
    this.progress('ownership');
    for (const capture of captures) {
      const claim = await this.existingClaim(capture.listId);
      if (claim && (claim.solutionId !== solutionId || claim.resourceId !== capture.resourceId ||
          claim.listId.toLowerCase() !== capture.listId.toLowerCase())) { throw new Error('Captured list/library is claimed by another solution/resource.'); }
    }
    for (const summary of await this.listSolutions()) {
      const row = await this.centralRequest<RegistryRow>(this.registryPath(summary.Id));
      const bindings = await this.bindingsForRow(row);
      if (bindings.some(binding => captures.some(capture => binding.listId.toLowerCase() === capture.listId.toLowerCase() &&
          (row.SolutionId !== solutionId || binding.resourceId !== capture.resourceId)))) {
        throw new Error('Captured list/library is registered to another solution/resource.');
      }
    }
  }
  public async reviewResourceCapture(definition: SolutionDefinition, bindings: Binding[], listIds: string[], resourceId?: string,
    pending: CaptureRegistration[] = []): Promise<ResourceCaptureReview> {
    validateSolution(definition); this.validateBindings(bindings); await this.preflight();
    if (pendingColumnResolution(definition) || !Array.isArray(listIds) || !listIds.length || listIds.length > 50 ||
        listIds.some((id, index) => listIds.slice(0, index).some(previous => previous.toLowerCase() === id.toLowerCase()))) {
      throw new Error('Select distinct supported lists/libraries and finish pending column operations before capture.');
    }
    listIds.forEach(id => byId(id));
    this.validateCaptures(pending);
    const inventory = await this.inventory(listIds); const design = clone(definition); const temporary = clone(bindings);
    const policy = (await this.managedColumnPolicy()).value;
    const sourceIdentity = await this.identity(this.webUrl);
    pending.filter(capture => definition.resources.some(value => value.id === capture.resourceId) &&
      !temporary.some(value => value.resourceId === capture.resourceId)).forEach(capture => temporary.push(clone(capture.binding)));
    const originals: { [id: string]: ResourceDefinition } = {};
    const sources: { [id: string]: LiveResource } = {};
    listIds.forEach(listId => {
      const live = inventory.filter(value => value.id.toLowerCase() === listId.toLowerCase())[0];
      if (!live || live.managerStorage || live.description.indexOf('[SPS-SIM:') === 0 || ['list', 'library'].indexOf(live.kind) < 0) {
        throw new Error('Capture requires an ordinary solution list/library, not Manager storage or a special template.');
      }
      const existing = resourceId && definition.resources.filter(value => value.id === resourceId)[0];
      const previousBinding = existing && bindings.filter(value => value.resourceId === existing.id)[0];
      const pendingBinding = existing && pending.filter(value => value.resourceId === existing.id && value.target === this.webUrl)[0];
      const identity = previousBinding || pendingBinding && pendingBinding.binding;
      if (resourceId && (!existing || listIds.length !== 1 || !identity || identity.listId.toLowerCase() !== live.id.toLowerCase())) {
        throw new Error('Recapture must use the selected resource’s existing native binding.');
      }
      if (!existing && (bindings.some(value => value.listId.toLowerCase() === live.id.toLowerCase()) ||
          design.resources.some(value => (new URL(value.url, this.webUrl + '/').pathname).toLowerCase() === live.url.toLowerCase()))) {
        throw new Error('This list/library is already in the draft. Use Recapture From Site on its existing resource.');
      }
      const skeleton = blankResource(); skeleton.kind = live.kind as ResourceDefinition['kind'];
      skeleton.id = existing ? existing.id : skeleton.id;
      skeleton.name = live.title.slice(0, 100); skeleton.titleOverride = live.title;
      skeleton.url = live.url.slice(new URL(this.webUrl).pathname.replace(/\/$/, '').length + 1);
      skeleton.description = live.description; skeleton.versioning = live.versioning;
      validateResource(skeleton);
      if (existing) { originals[skeleton.id] = existing; } else { design.resources.push(skeleton); }
      sources[skeleton.id] = live;
      if (!temporary.some(value => value.resourceId === skeleton.id)) {
        temporary.push({ resourceId: skeleton.id, listId: live.id, url: skeleton.url, fields: {}, views: {} });
      }
    });
    const review: ResourceCaptureReview = { base: clone(definition), bindings: clone(bindings), definition: design,
      registrations: [], systemColumns: [], warnings: [], blockers: [], changes: [], fingerprint: '' };
    Object.keys(sources).forEach(id => {
      const live = sources[id]; this.progress('capture', live.title, review.registrations.length, listIds.length);
      const original = originals[id]; const previousBinding = bindings.filter(value => value.resourceId === id)[0];
      const captured = this.captureLiveResource(design, live, temporary, true, policy);
      captured.resource.id = id;
      const resource = mergeCapturedResource(original, captured.resource, live, previousBinding);
      if (original) {
        original.fields.filter(field => !resource.fields.some(value => value.id === field.id)).forEach(field => {
          const native = previousBinding && previousBinding.fields[field.id] ||
            live.fields.filter(value => value.internalName === field.internalName).map(value => ({ id: value.id }))[0];
          if (live.fields.some(value => native && value.id.toLowerCase() === native.id.toLowerCase() || value.internalName === field.internalName)) {
            review.blockers.push('Unsupported live column cannot be silently removed from the managed definition: ' + original.name + '/' + field.internalName);
          }
        });
        original.views.filter(view => !resource.views.some(value => value.id === view.id)).forEach(view => {
          const native = previousBinding && previousBinding.views[view.id] ||
            live.views.filter(value => value.title === view.title).map(value => ({ id: value.id }))[0];
          if (live.views.some(value => native && value.id.toLowerCase() === native.id.toLowerCase() || value.title === view.title)) {
            review.blockers.push('Unsupported live view cannot be silently removed from the managed definition: ' + original.name + '/' + view.title);
          }
        });
        if (original.fields.some(field => !resource.fields.some(value => value.id === field.id))) {
          review.warnings.push('Review page control settings that reference removed columns. Arbitrary web-part properties are not automatically rewritten.');
        }
      }
      design.resources[design.resources.map(value => value.id).indexOf(id)] = resource;
      review.warnings = review.warnings.concat(captured.warnings.map(warning => live.title + ': ' + warning));
      if (captured.systemColumns.length) { review.systemColumns.push({ title: live.title, columns: captured.systemColumns }); }
      const registration = captureRegistration(resource, live, this.webUrl, previousBinding);
      if (!resource.contentSource || resource.contentSource.webUrl === this.webUrl) {
        resource.contentSource = { webUrl: this.webUrl, siteId: sourceIdentity.siteId, webId: sourceIdentity.webId,
          listId: live.id, fields: clone(registration.binding.fields) };
      }
      review.changes = review.changes.concat(captureChanges(original, resource));
      if (!equal(previousBinding, registration.binding)) {
        review.changes.push({ label: live.title + ' / Native Registrations',
          before: previousBinding ? JSON.stringify(previousBinding) : '', after: JSON.stringify(registration.binding) });
      }
      review.registrations.push(registration);
    });
    review.blockers = review.blockers.concat(captureDependencyBlockers(definition, design));
    await this.verifyCaptureSetOwnership(definition.id, review.registrations);
    if (this.targetContext) { review.targetScope = targetFingerprint(this.targetContext); }
    review.fingerprint = captureReviewFingerprint(review); this.captureReview = review;
    return review;
  }
  public async acceptResourceCapture(review: ResourceCaptureReview, definition: SolutionDefinition, bindings: Binding[]): Promise<SolutionDefinition> {
    if (review !== this.captureReview || review.fingerprint !== captureReviewFingerprint(review) || review.blockers.length ||
        !equal(review.base, definition) || !equal(review.bindings, bindings)) { throw new Error('Capture review changed or has unresolved dependencies. Review again before accepting draft changes.'); }
    await this.preflight();
    const identity = await this.identity(this.webUrl);
    if (review.definition.resources.some(resource => review.registrations.some(registration => registration.resourceId === resource.id) &&
      resource.contentSource && resource.contentSource.webUrl === this.webUrl &&
      (resource.contentSource.siteId !== identity.siteId || resource.contentSource.webId !== identity.webId))) {
      throw new Error('The acquired source site/web identity changed after review. Recapture before accepting.');
    }
    captureBindings(bindings, review.registrations, await this.inventory(review.registrations.map(capture => capture.listId)), this.webUrl);
    await this.verifyCaptureSetOwnership(definition.id, review.registrations);
    this.captureReview = undefined;
    return clone(review.definition);
  }

  private pagesRoot(): string {
    return decodeURIComponent(new URL(this.webUrl).pathname).replace(/\/$/, '') + '/SitePages';
  }
  private destinationPage(page: PageRegistration): string {
    const mapped = this.targetContext && this.targetPagePaths[page.id];
    if (!mapped) { return pageTarget(page, this.webUrl); }
    if (mapped.indexOf(this.pagesRoot() + '/') !== 0 ||
        !/^[A-Za-z0-9 _.-]+(?:\/[A-Za-z0-9 _.-]+)*\.aspx$/i.test(mapped.slice(this.pagesRoot().length + 1)) ||
        /\/\.\.?(\/|$)/.test(mapped)) { throw new Error('Registered destination page mapping is unsafe or outside the selected native web.'); }
    return mapped;
  }

  private pageFolder(folderUrl: string): string {
    const root = this.pagesRoot().toLowerCase();
    const path = folderUrl.toLowerCase();
    if ((path !== root && path.indexOf(root + '/') !== 0) || /[?#\\%\u0000-\u001f]|\/\.\.?(\/|$)|\/\//.test(folderUrl)) {
      throw new Error('Page navigation must stay within the target web\'s SitePages library using decoded server-relative paths.');
    }
    return folderUrl;
  }

  public async browsePages(folderUrl: string = ''): Promise<PageBrowser> {
    const rootUrl = this.pagesRoot();
    const current = this.pageFolder(folderUrl || rootUrl);
    const path = "/web/getFolderByServerRelativeUrl('" + odata(current) + "')";
    const folders = await this.collection<{ Name: string; ServerRelativeUrl: string }>(path + '/folders?$select=Name,ServerRelativeUrl');
    const files = await this.collection<{ Name: string; ServerRelativeUrl: string; ListItemAllFields?: { Title?: string } }>(
      path + '/files?$select=Name,ServerRelativeUrl,ListItemAllFields/Title&$expand=ListItemAllFields');
    const entries: PageBrowserEntry[] = folders.filter(folder => folder.Name.toLowerCase() !== 'forms').map(folder => ({
      name: folder.Name, title: folder.Name, serverRelativeUrl: folder.ServerRelativeUrl, isFolder: true
    })).concat(files.filter(file => /\.aspx$/i.test(file.Name)).map(file => ({
      name: file.Name, title: file.ListItemAllFields && file.ListItemAllFields.Title || file.Name,
      serverRelativeUrl: file.ServerRelativeUrl, isFolder: false
    })));
    entries.forEach(entry => {
      const url = entry.serverRelativeUrl;
      if (typeof url !== 'string' || url.toLowerCase().indexOf(current.toLowerCase() + '/') !== 0 ||
          url.slice(current.length + 1).indexOf('/') >= 0 || /[?#\\%\u0000-\u001f]/.test(url)) {
        throw new Error('SharePoint returned an out-of-scope page browser entry.');
      }
      if (entry.isFolder) { this.pageFolder(url); }
    });
    entries.sort((a, b) => Number(b.isFolder) - Number(a.isFolder) || a.title.localeCompare(b.title));
    return { rootUrl, folderUrl: current, parentUrl: current.toLowerCase() === rootUrl.toLowerCase() ? '' : current.slice(0, current.lastIndexOf('/')), entries };
  }

  private async pageLayout(item: PageItem): Promise<string> {
    const layout = item.PageLayoutType;
    if (typeof layout === 'string' && layout.trim()) { return layout.trim(); }
    const id = item.Id === undefined ? item.ID : item.Id;
    if (typeof id !== 'number' || id <= 0 || id % 1 !== 0) { throw new Error('The page item ID is unavailable for native layout verification.'); }
    const native = await this.request<{ PageLayoutType?: string }>('/sitepages/pages(' + id + ')?$select=PageLayoutType');
    if (!native || typeof native.PageLayoutType !== 'string' || !native.PageLayoutType.trim()) {
      throw new Error('SharePoint did not return the native PageLayoutType.');
    }
    return native.PageLayoutType.trim();
  }

  private async pageNativeValues(values: PageDestination['values'], fields: FieldRow[], issues: string[], title: string, item?: PageItem): Promise<NativePageState> {
    const state: NativePageState = {};
    for (const name of ['PageLayoutType', 'PromotedState']) {
      const desired = values[name];
      if (desired === undefined) { continue; }
      if (name === 'PageLayoutType' ? ['Article', 'Home'].indexOf(String(desired)) < 0 : desired !== 0 && desired !== 1) {
        issues.push(title + ': unsupported ' + name + ' value: ' + String(desired)); continue;
      }
      const field = fields.filter(value => value.InternalName === name)[0];
      const types = name === 'PageLayoutType' ? ['Text', 'Choice'] : ['Number', 'Integer'];
      if (field && field.ReadOnlyField === false && types.indexOf(field.TypeAsString) >= 0) {
        if (field.Choices && field.Choices.results.indexOf(String(desired)) < 0) { issues.push(title + ': destination metadata choice is unavailable: ' + name); }
        continue;
      }
      delete values[name];
      try {
        const actual = item ? name === 'PageLayoutType' ? await this.pageLayout(item) : item.PromotedState : name === 'PageLayoutType' ? 'Article' : 0;
        if (desired !== actual) {
          issues.push(title + ': SharePoint-managed ' + name + ' cannot be changed by this adapter (requested ' + String(desired) +
            ', ' + (item ? 'destination' : 'new-page template') + ' ' + String(actual) + ').');
        } else if (name === 'PageLayoutType') { state.PageLayoutType = String(desired); } else { state.PromotedState = Number(desired); }
      } catch (error) {
        console.error('[SolutionInfrastructure] Cannot verify native page metadata.', error);
        issues.push(title + ': cannot verify SharePoint-managed ' + name + ': ' + message(error));
      }
    }
    return state;
  }

  private async verifyNativePage(item: PageItem, state: NativePageState, url: string): Promise<void> {
    if (state.PageLayoutType !== undefined && await this.pageLayout(item) !== state.PageLayoutType ||
        state.PromotedState !== undefined && item.PromotedState !== state.PromotedState) {
      throw new Error('SharePoint-managed page layout/promotion differs from the reviewed state: ' + url);
    }
  }

  private verifyModernPage(item: PageItem, url: string): void {
    if (!isModernPage(item)) {
      throw new Error('Not a verified modern Site Page (ClientSideApplicationId/ContentTypeId): ' + url +
        ' (application: ' + (item && typeof item.ClientSideApplicationId === 'string' && /^[a-f0-9-]{36}$/i.test(item.ClientSideApplicationId)
          ? item.ClientSideApplicationId : 'missing or invalid') +
        '; content type: ' + (item && typeof item.ContentTypeId === 'string' && /^0x[0-9a-f]{1,2048}$/i.test(item.ContentTypeId)
          ? item.ContentTypeId : 'missing or invalid') + ')' +
        '. Check-in and recapture cannot complete missing modern setup. Review New Pages for an owned failed creation; classic pages are not captured or overwritten.');
    }
  }

  private async readPageItem(url: string, fields?: FieldRow[]): Promise<PageItem> {
    const schema = fields || await this.collection<FieldRow>(filePath(url) + '/listItemAllFields/ParentList/fields');
    const layout = schema.some(field => field.InternalName === 'PageLayoutType') ? ',PageLayoutType' : '';
    return this.request<PageItem>(filePath(url) + '/listItemAllFields?$select=*,ClientSideApplicationId,ContentTypeId' + layout);
  }

  private async modernPageContentType(path: string, fields: FieldRow[], issues: string[]): Promise<string> {
    for (const name of ['ClientSideApplicationId', 'ContentTypeId']) {
      const field = fields.filter(value => value.InternalName === name)[0];
      const systemContentType = name === 'ContentTypeId' && field && typeof field.Id === 'string' && field.Id.toLowerCase() === contentTypeIdFieldId;
      if (!field || typeof field.ReadOnlyField !== 'boolean' || field.ReadOnlyField && !systemContentType ||
        field.TypeAsString !== (name === 'ClientSideApplicationId' ? 'Guid' : 'ContentTypeId')) {
        issues.push('Required modern-page identity field is unavailable or incompatible: ' + name);
      }
    }
    const types = await this.collection<{ Id: { StringValue: string }; Hidden: boolean; Parent?: { Id: { StringValue: string } } }>(
      path + '/contenttypes?$select=Id,Hidden,Parent/Id&$expand=Parent');
    const candidates = types.filter(value => value.Hidden === false && value.Id && typeof value.Id.StringValue === 'string' &&
      /^0x[0-9a-f]+$/i.test(value.Id.StringValue) &&
      value.Id.StringValue.toLowerCase().indexOf(modernArticleContentTypeId.toLowerCase()) === 0 &&
      (value.Id.StringValue.toLowerCase() === modernArticleContentTypeId.toLowerCase() ||
        value.Parent && value.Parent.Id && typeof value.Parent.Id.StringValue === 'string' &&
        value.Parent.Id.StringValue.toLowerCase() === modernArticleContentTypeId.toLowerCase())).map(value => value.Id.StringValue);
    if (candidates.length !== 1) {
      issues.push('A unique modern Site Page content type must be verified by its ID and parent lineage. Repost, HTML and classic types are not substitutes; missing or ambiguous parent metadata blocks creation.');
      return undefined;
    }
    return candidates[0];
  }

  private pageSetupContent(item: PageItem): PageDestination['values'] {
    const values: PageDestination['values'] = {};
    ['Title', 'Description', 'CanvasContent1', 'LayoutWebpartsContent', 'WikiField', 'PublishingPageContent', 'PromotedState']
      .forEach(name => values[name] = item[name]);
    return values;
  }

  private async pageSetupState(solution: SolutionDefinition, page: PageRegistration, url: string, fields: FieldRow[] = []): Promise<{ blockers: string[]; etag: string; fingerprint: string }> {
    const blockers: string[] = [];
    const claim = await this.pageClaim(url);
    if (!ownsPageClaim(claim, solution.id, page.id, url)) {
      throw new Error('Modern setup requires the existing ownership record for this solution, page ID and URL.');
    }
    const item = await this.readPageItem(url, fields.length ? fields : undefined);
    if (!item.__metadata || !item.__metadata.etag || !item.__metadata.type) { blockers.push('The page item type and ETag could not be verified.'); }
    const application = item.ClientSideApplicationId;
    if (application && application !== '00000000-0000-0000-0000-000000000000' &&
      (typeof application !== 'string' || application.toLowerCase() !== modernPageApplicationId)) {
      blockers.push('The page belongs to another client-side application; it cannot be repaired.');
    }
    if (typeof item.ContentTypeId !== 'string' || !/^0x[0-9a-f]+$/i.test(item.ContentTypeId) ||
      !/^0x010108/i.test(item.ContentTypeId) && item.ContentTypeId.toLowerCase().indexOf(modernArticleContentTypeId.toLowerCase()) !== 0) {
      blockers.push('The original Wiki/Site Page content type could not be verified.');
    }
    const layout = await this.pageLayout(item);
    if (item.Title !== page.title || layout !== 'Article' || item.PromotedState !== 0) {
      blockers.push('The page title, Article layout or unpublished promotion differs from the planned blank page.');
    }
    for (const name of ['CanvasContent1', 'LayoutWebpartsContent', 'WikiField', 'PublishingPageContent']) {
      const value = item[name];
      if (value !== undefined && !(typeof value === 'object' && !value) && value !== '') { blockers.push('Existing page content prevents modern setup: ' + name); }
      if ((name === 'CanvasContent1' || name === 'LayoutWebpartsContent' || fields.some(field => field.InternalName === name)) && value === undefined) {
        blockers.push('The blank page content could not be verified: ' + name);
      }
    }
    const file = await this.request<{ CheckOutType: number; Level: number; CustomizedPageStatus: number; CheckedOutByUser?: { Id: number } }>(
      filePath(url) + '?$select=CheckOutType,Level,CustomizedPageStatus,CheckedOutByUser/Id&$expand=CheckedOutByUser');
    if (file.CustomizedPageStatus !== 1) { blockers.push('The original uncustomized page template could not be verified. Customized or unknown templates are not converted.'); }
    if (file.CheckOutType === 2) {
      if (file.Level !== 2) { blockers.push('The existing page must be a minor draft, not a published page.'); }
    } else if (file.CheckOutType === 0 || file.CheckOutType === 1) {
      const user = await this.request<{ Id: number }>('/web/currentuser?$select=Id');
      if (!user || typeof user.Id !== 'number' || user.Id <= 0 || !file.CheckedOutByUser || file.CheckedOutByUser.Id !== user.Id ||
        [2, 255].indexOf(file.Level) < 0) { blockers.push('The outstanding draft checkout must belong to the current user.'); }
    } else { blockers.push('The page checkout could not be verified.'); }
    const parts = await this.collection<{ Id: string }>(filePath(url) + '/getLimitedWebPartManager(scope=1)/webparts?$select=Id');
    if (parts.length) { blockers.push('Classic web parts are present. Modern setup will not hide or replace classic content.'); }
    return { blockers, etag: item.__metadata && item.__metadata.etag,
      fingerprint: pageFingerprint({ content: this.pageContentFingerprint(item, this.pageSetupContent(item)),
        layout, application, contentType: item.ContentTypeId, template: file.CustomizedPageStatus, parts }) };
  }

  public async capturePage(serverRelativeUrl: string, solution?: SolutionDefinition, uploads: DocumentContent[] = [], bindings: Binding[] = []): Promise<PageRegistration> {
    this.pageFolder(serverRelativeUrl.slice(0, serverRelativeUrl.lastIndexOf('/')));
    if (!/\.aspx$/i.test(serverRelativeUrl) || /[?#\\%\u0000-\u001f]/.test(serverRelativeUrl)) {
      throw new Error('Select an .aspx page within the target web\'s SitePages library.');
    }
    const libraries = await this.lists();
    const pages = libraries.filter(list => list.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
    if (!pages || pages.BaseTemplate !== 119) { throw new Error('The modern SitePages library could not be verified.'); }
    const fields = await this.collection<FieldRow>("/web/lists(guid'" + byId(pages.Id) + "')/fields");
    const item = await this.readPageItem(serverRelativeUrl, fields);
    const registered = solution && solution.pages.filter(value => value.create &&
      value.sourceWeb.toLowerCase().replace(/\/$/, '') === this.webUrl.toLowerCase() &&
      value.serverRelativeUrl.toLowerCase() === serverRelativeUrl.toLowerCase())[0];
    const emptyCanvas = typeof item.CanvasContent1 === 'object' && !item.CanvasContent1;
    let layout: string;
    if (typeof item.CanvasContent1 !== 'string') {
      if (!emptyCanvas || !registered) { throw new Error('This page does not expose a supported canvas snapshot. It was not registered.'); }
      layout = await this.pageLayout(item);
      if (['Article', 'Home'].indexOf(layout) < 0) { throw new Error('An empty canvas requires a verified modern Article/Home solution page.'); }
    }
    this.verifyModernPage(item, serverRelativeUrl);
    if (registered && !registered.snapshot) {
      const claim = await this.pageClaim(serverRelativeUrl);
      if (!ownsPageClaim(claim, solution.id, registered.id, serverRelativeUrl)) {
        throw new Error('Cannot recover this planned page: its ownership record must match this solution, page ID and URL. No page was changed.');
      }
      const file = await this.request<{ CheckOutType: number; Level: number }>(filePath(serverRelativeUrl) + '?$select=CheckOutType,Level');
      if (file.CheckOutType !== 2 || file.Level !== 2) {
        throw new Error('Inspect the existing page and save/check it in as a minor draft before recapturing. Manager does not check in or publish pages during recovery.');
      }
    }
    const markup = pageMarkup(emptyCanvas ? '' : item.CanvasContent1, item.LayoutWebpartsContent || '');
    const components = markup.controls.map(control => control.id.toLowerCase()).filter((value, index, values) => values.indexOf(value) === index);
    const web = await this.request<{ Id: string }>('/web?$select=Id');
    const site = await this.request<{ Id: string }>('/site?$select=Id');
    const snapshot: PageSnapshot = {
      version: 1, layout: markup.layout, metadata: {}, fieldTypes: {},
      archive: JSON.stringify({ ...item, CanvasContent1: markup.canvas, LayoutWebpartsContent: markup.layout }),
      sourceWebId: web.Id, sourceSiteId: site.Id, resources: [], assets: [], issues: markup.issues
    };
    if (components.length) {
      let catalog: AvailablePageControl[];
      try { catalog = pageCatalog(await this.request<Object>('/web/GetClientSideWebParts')); } catch (error) {
        console.error('[SolutionInfrastructure] Could not capture source web-part manifest versions.', error);
        snapshot.issues.push('Source web-part versions could not be verified. Restore catalog access and recapture this page.');
      }
      snapshot.controls = components.map(id => {
        const installed = catalog && catalog.filter(control => control.id.toLowerCase() === id)[0];
        const instances = markup.controls.filter(control => control.id.toLowerCase() === id && !!control.instanceId).map(control => control.instanceId);
        return { id, title: installed ? installed.title : id, version: installed ? installed.version : '',
          instanceIds: instances.filter((value, index) => instances.indexOf(value) === index) };
      });
    } else { snapshot.controls = []; }
    try {
      layout = layout || await this.pageLayout(item);
      if (['Article', 'Home'].indexOf(layout) < 0) { snapshot.issues.push('Unsupported modern page layout: ' + layout + '. Only Article/Home pages are supported.'); }
    } catch (error) {
      console.error('[SolutionInfrastructure] Cannot read source page layout.', error);
      snapshot.issues.push('Page layout could not be verified: ' + message(error) + '. Recapture after restoring access to native page metadata.');
    }
    const portable = portablePageFields;
    const system = ['CanvasContent1', 'LayoutWebpartsContent', 'ClientSideApplicationId', 'PromotedState', 'FirstPublishedDate',
      'Authors', 'AuthorByline', 'OData__AuthorByline', 'OData__OriginalSourceUrl', 'OriginalSourceUrl'];
    fields.forEach(field => {
      const name = field.InternalName;
      const value = item[name];
      if (value === undefined || typeof value === 'object' && !value || field.ReadOnlyField !== false || system.indexOf(name) >= 0 ||
          portable.indexOf(name) < 0 && (field.Hidden || field.FromBaseType)) { return; }
      if (['Text', 'Note', 'Choice', 'Number', 'Integer', 'Currency', 'Boolean', 'DateTime', 'URL'].indexOf(field.TypeAsString) < 0) {
        snapshot.issues.push('Unsupported page metadata field: ' + name + ' (' + field.TypeAsString + ').');
      } else {
        if (field.TypeAsString === 'URL') {
          const link = value as { Url: string; Description: string };
          if (!link || typeof link.Url !== 'string') { snapshot.issues.push('Unsupported page URL field value: ' + name); return; }
          snapshot.metadata[name] = { Url: link.Url, Description: link.Description || '' };
        } else if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
          snapshot.metadata[name] = value;
        } else { snapshot.issues.push('Unsupported page metadata value: ' + name); return; }
        snapshot.fieldTypes[name] = field.TypeAsString;
      }
    });
    if (layout) { snapshot.metadata.PageLayoutType = layout; snapshot.fieldTypes.PageLayoutType = 'Text'; }
    if (item.PromotedState !== undefined) {
      if (typeof item.PromotedState !== 'number' || [0, 1, 2].indexOf(item.PromotedState) < 0) {
        snapshot.issues.push('Unsupported native page promotion value: ' + String(item.PromotedState));
      } else {
        snapshot.metadata.PromotedState = item.PromotedState === 2 ? 1 : item.PromotedState;
        const promotion = fields.filter(field => field.InternalName === 'PromotedState')[0];
        snapshot.fieldTypes.PromotedState = promotion && promotion.TypeAsString === 'Integer' ? 'Integer' : 'Number';
      }
    }
    ['Authors', 'AuthorByline', 'OData__AuthorByline', 'OriginalSourceUrl', 'OData__OriginalSourceUrl'].forEach(name => {
      if (item[name]) { snapshot.issues.push('Page metadata ' + name + ' needs a supported identity/reference adapter before deployment.'); }
    });
    bindings.forEach(binding => {
      const list = libraries.filter(value => value.Id.toLowerCase() === binding.listId.toLowerCase())[0];
      if (list && solution && solution.resources.some(value => value.id === binding.resourceId)) {
        const views: { [id: string]: string } = {};
        Object.keys(binding.views).forEach(id => views[id] = binding.views[id].id);
        snapshot.resources.push({ resourceId: binding.resourceId, listId: binding.listId, url: list.RootFolder.ServerRelativeUrl, views });
      }
    });
    const emptyDescription = item.Description === undefined || item.Description === '' || typeof item.Description === 'object' && !item.Description;
    const description = (!this.pageDescriptionWritable(fields) || emptyDescription) && registered && registered.description !== undefined ?
      registered.description : item.Description;
    const page: PageRegistration = { id: newId(), title: item.Title || serverRelativeUrl, serverRelativeUrl,
      management: registered ? registered.management && clone(registered.management) : { intent: 'unmanaged' },
      description: typeof description === 'string' ? description : '', capturedAt: new Date().toISOString(),
      componentIds: components, canvas: markup.canvas, sourceWeb: this.webUrl, snapshot };
    const references = markup.references.concat(Object.keys(snapshot.metadata).map(name => {
      const value = snapshot.metadata[name];
      return typeof value === 'string' ? value : typeof value === 'object' ? value.Url : '';
    }));
    for (const reference of references) {
      if (!reference || !/^(?:https?:\/\/|\/)/i.test(reference)) { continue; }
      const url = new URL(reference, this.webUrl + '/');
      if (pagePlatformAsset(url, new URL(this.webUrl))) { continue; }
      if (!/\.(?:png|jpe?g|gif|svg|webp|ico|html?|css|json|xml|pdf|docx|xlsx|pptx|txt)$/i.test(url.pathname)) { continue; }
      const path = decodeURIComponent(url.pathname);
      if (snapshot.assets.some(asset => asset.sourceUrl.toLowerCase() === path.toLowerCase())) { continue; }
      if (url.origin !== new URL(this.webUrl).origin || path.toLowerCase().indexOf(new URL(this.webUrl).pathname.replace(/\/$/, '').toLowerCase() + '/') !== 0 ||
          /[?#\\%\u0000-\u001f]|\/\.\.?(\/|$)/.test(path) || assetExtensions.indexOf(documentExtension(path)) < 0 ||
          !libraries.some(library => path.toLowerCase().indexOf(library.RootFolder.ServerRelativeUrl.toLowerCase() + '/') === 0)) {
        snapshot.issues.push('Unsupported or external page asset: ' + reference); continue;
      }
      if (!solution) { throw new Error('Capture page assets with a solution draft and its pending upload set.'); }
      const file = await this.request<{ Length: string }>(filePath(path) + '?$select=Length');
      const size = Number(file.Length);
      if (!isFinite(size) || size < 0 || size > 20000000) { throw new Error('Page asset exceeds the 20 MB file limit: ' + path); }
      const bytes = await this.pageFileBytes(path, size);
      const digest = sha256(bytes);
      const previous = (solution.documents || []).filter(candidate => candidate.category === 'Page Asset' &&
        candidate.sha256 === digest && documentExtension(candidate.name) === documentExtension(path))[0];
      if (previous) { snapshot.assets.push({ sourceUrl: path, documentId: previous.id }); continue; }
      if ((solution.documents || []).length >= 50 || (solution.documents || []).reduce((total, candidate) => total + candidate.size, 0) + size > 100000000) {
        throw new Error('Captured page assets share the 50-file/100 MB solution document limit.');
      }
      const id = newId();
      const document: SolutionDocument = {
        id, name: id.slice(0, 12) + '-' + path.slice(path.lastIndexOf('/') + 1).slice(-100), category: 'Page Asset', asset: true,
        description: 'Captured page asset: ' + path, sourceUrl: url.origin + url.pathname,
        contentId: newId(), revision: 1, uploaded: new Date().toISOString(), size, sha256: digest
      };
      document.assetFileName = readableAssetFileName(document);
      validateDocument(document);
      solution.documents = solution.documents || [];
      solution.documents.push(document); uploads.push({ document, bytes });
      snapshot.assets.push({ sourceUrl: path, documentId: document.id });
    }
    return page;
  }

  private async pageFileBytes(path: string, expected: number): Promise<Uint8Array> {
    const response = await this.client.get(this.webUrl + '/_api' + filePath(path) + '/$value', SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
    });
    if (!response.ok) { throw new Error('SharePoint ' + response.status + ' reading page asset ' + path + ': ' + (await response.text()).slice(0, 500)); }
    const length = response.headers.get('Content-Length');
    if (length && Number(length) !== expected) { throw new Error('Page asset response size changed: ' + path); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    if (bytes.length !== expected) { throw new Error('Page asset size changed: ' + path); }
    return bytes;
  }

  private async pageClaim(url: string): Promise<PageOwnershipClaim> {
    if (this.targetContext) {
      const record = await this.coordinationRecord('page:' + pageFingerprint(url.toLowerCase()));
      if (record) { this.assertCoordinationOwner(record.value); return record.value.claim as PageOwnershipClaim; }
      return undefined;
    }
    const name = 'page-ownership-' + pageFingerprint(url.toLowerCase()) + '.json';
    const files = await this.centralCollection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.libraryUrl) + "')/files?$select=Name&$filter=Name eq '" + odata(name) + "'");
    return files.length ? this.centralRequest<PageOwnershipClaim>(filePath(this.libraryUrl + '/' + name) + '/$value') : undefined;
  }

  private pageContentFingerprint(item: { [name: string]: Object | string | number | boolean }, values: { [name: string]: Object | string | number | boolean }): string {
    const content: { [name: string]: Object | string | number | boolean } = {};
    Object.keys(values).sort().forEach(name => {
      const value = item[name];
      const link = value as { Url?: string; Description?: string };
      content[name] = value && typeof value === 'object' && typeof link.Url === 'string'
        ? { Url: link.Url, Description: link.Description || '' } : value === undefined || typeof value === 'object' && !value ? '' : value;
    });
    return pageFingerprint(content);
  }

  private async verifyPageReferences(page: PageRegistration, solution: SolutionDefinition, libraries: ListRow[],
    webId: string, siteId: string, issues: string[]): Promise<{ [path: string]: string }> {
    const verified: { [path: string]: string } = {};
    const source = page.sourceWeb.replace(/\/$/, '').toLowerCase();
    if (!page.snapshot || source !== this.webUrl.toLowerCase() || page.snapshot.sourceWebId.toLowerCase() !== webId.toLowerCase() ||
        page.snapshot.sourceSiteId.toLowerCase() !== siteId.toLowerCase()) { return verified; }
    const views: { [listId: string]: { Id: string }[] } = {};
    const parent = (path: string): string => path.slice(0, path.lastIndexOf('.'));
    const guid = (value: string): string => /^[{]?[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}[}]?$/i.test(value) ?
      value.replace(/[{}]/g, '').toLowerCase() : '';
    const controls = pageInventory(page, solution);
    for (let index = 0; index < controls.length; index++) {
      const evidence = controls[index].references.filter(reference => reference.scope === source)
        .reduce((all, reference) => all.concat(reference.evidence), [] as { path: string; value: string }[]);
      const lists: { list: ListRow; path: string }[] = [];
      evidence.filter(entry => /(?:list|library)(?:id|guid|name|title)?$/i.test(entry.path)).forEach(entry => {
        const matches = libraries.filter(list => list.Id.toLowerCase() === guid(entry.value) ||
          typeof list.Title === 'string' && list.Title.toLowerCase() === entry.value.trim().toLowerCase());
        if (matches.length === 1) {
          lists.push({ list: matches[0], path: parent(entry.path) });
          if (guid(entry.value)) { verified['controls.' + index + '.' + entry.path] = guid(entry.value); }
        }
      });
      for (const entry of evidence.filter(value => /view(?:id|guid)$/i.test(value.path) && !!guid(value.value))) {
        const candidates = lists.filter(candidate => candidate.path === parent(entry.path))
          .filter((candidate, position, all) => all.map(value => value.list.Id).indexOf(candidate.list.Id) === position);
        if (candidates.length !== 1) { continue; }
        const list = candidates[0].list;
        if (!views[list.Id]) {
          try { views[list.Id] = await this.collection<{ Id: string }>("/web/lists(guid'" + byId(list.Id) + "')/views?$select=Id"); } catch (error) {
            console.error('[SolutionInfrastructure] Cannot verify same-web page views.', error);
            issues.push(page.title + ': cannot verify views for ' + (list.Title || list.Id) + ': ' + message(error));
            continue;
          }
        }
        if (views[list.Id].some(view => typeof view.Id === 'string' && view.Id.toLowerCase() === guid(entry.value))) {
          verified['controls.' + index + '.' + entry.path] = guid(entry.value);
        }
      }
    }
    return verified;
  }

  public async checkPageControlVersions(solution: SolutionDefinition): Promise<ControlVersionFinding[]> {
    validateSolution(solution);
    if (!solution.pages.some(page => page.componentIds.length > 0)) { return []; }
    let catalog: AvailablePageControl[];
    try { catalog = pageCatalog(await this.request<Object>('/web/GetClientSideWebParts')); } catch (error) {
      console.error('[SolutionInfrastructure] Could not verify destination web-part versions.', error);
    }
    return solution.pages.reduce<ControlVersionFinding[]>((result, page) => result.concat(evaluatePageControlVersions(page, catalog)), []);
  }

  public async validatePages(solution: SolutionDefinition, bindings: Binding[] = [], uploads: DocumentContent[] = []): Promise<PageDeploymentPlan> {
    validateSolution(solution);
    const plan: PageDeploymentPlan = { target: this.webUrl, solution: clone(solution), controls: [], pages: [], blockers: [], warnings: [], fingerprint: '' };
    if (this.targetContext) { plan.targetScope = targetFingerprint(this.targetContext); }
    if (!solution.pages.length) { plan.fingerprint = pageFingerprint(plan); return plan; }
    plan.warnings.push('Pages are deployed as drafts. Source item metadata is archived; audit history, permissions and source identities are not migrated. Rendering and page-writing APIs require acceptance on the target SE farm.');
    let catalog: AvailablePageControl[] = [];
    let catalogVerified = false;
    try {
      catalog = pageCatalog(await this.request<Object>('/web/GetClientSideWebParts'));
      catalogVerified = true;
    } catch (error) {
      console.error('[SolutionInfrastructure] Cannot verify destination web parts.', error);
      plan.blockers.push('Unable to verify destination controls: ' + message(error));
    }
    plan.controlVersions = solution.pages.reduce<ControlVersionFinding[]>((result, page) =>
      result.concat(evaluatePageControlVersions(page, catalogVerified ? catalog : undefined)), []);
    plan.controlVersions.filter(finding => finding.status !== 'matched' && finding.status !== 'missing').forEach(finding =>
      plan.warnings.push(finding.message));
    solution.pages.forEach(page => {
      let markup: PageMarkup;
      try { markup = pageMarkup(page.canvas, page.snapshot ? page.snapshot.layout : ''); } catch (error) {
        console.error('[SolutionInfrastructure] Cannot inspect page descriptors.', error);
        plan.blockers.push(page.title + ': cannot verify page controls: ' + message(error)); return;
      }
      const actual = markup.controls.map(control => control.id.toLowerCase());
      const captured = page.componentIds.filter(id => markup.excludedComponentIds.indexOf(id.toLowerCase()) < 0);
      if (captured.some(id => actual.indexOf(id.toLowerCase()) < 0) || actual.some(id => !captured.some(value => value.toLowerCase() === id))) {
        plan.blockers.push(page.title + ': component inventory does not match the captured canvas/layout.');
      }
      markup.controls.forEach(control => {
        let entry = plan.controls.filter(value => value.id === control.id.toLowerCase())[0];
        const installed = catalog.filter(value => value.id === control.id.toLowerCase())[0];
        if (!entry) {
          entry = { id: control.id.toLowerCase(), title: control.title || installed && installed.title || control.id,
            dataVersion: control.dataVersion || '', available: !!installed, verification: !catalogVerified ? 'Unverified' : installed ? 'Available' : 'Missing',
            version: installed ? installed.version : '', pages: [] };
          plan.controls.push(entry);
        }
        const label = page.title + ' (' + page.serverRelativeUrl + ')';
        if (entry.pages.indexOf(label) < 0) { entry.pages.push(label); }
        if (control.dataVersion && entry.dataVersion.split(', ').indexOf(control.dataVersion) < 0) {
          entry.dataVersion = entry.dataVersion ? entry.dataVersion + ', ' + control.dataVersion : control.dataVersion;
        }
        if (catalogVerified && !installed) { plan.blockers.push(page.title + ': control is not available on the destination: ' + entry.title + ' (' + entry.id + ').'); }
      });
    });
    try {
      const web = await this.request<{ Id: string }>('/web?$select=Id');
      const site = await this.request<{ Id: string }>('/site?$select=Id');
      const libraries = await this.lists();
      const library = libraries.filter(value => value.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
      if (!library || library.BaseTemplate !== 119) { throw new Error('A supported modern SitePages library (template 119) is required.'); }
      const path = "/web/lists(guid'" + byId(library.Id) + "')";
      const config = await this.request<{ EnableVersioning: boolean; EnableMinorVersions: boolean }>(path + '?$select=EnableVersioning,EnableMinorVersions');
      if (!config.EnableVersioning || !config.EnableMinorVersions) { throw new Error('SitePages must support versioning and minor drafts before pages can be deployed safely.'); }
      const fields = await this.collection<FieldRow>(path + '/fields');
      const modernContentTypeId = await this.modernPageContentType(path, fields, plan.blockers);
      if (solution.pages.some(page => page.create)) {
        plan.blockers.push(...(await this.solutionPageFolder(solution)).issues);
      }
      for (const page of solution.pages) {
        if (page.create && !page.snapshot) {
          plan.blockers.push(page.title + ': create and capture this planned page before publishing/deploying its contents.');
          continue;
        }
        if (page.snapshot) { this.verifyModernPage(JSON.parse(page.snapshot.archive) as PageItem, page.title + ' (captured source)'); }
        const url = this.destinationPage(page);
        if (plan.pages.some(value => value.url.toLowerCase() === url.toLowerCase())) { plan.blockers.push('Multiple pages target the same URL: ' + url); }
        const existing = await this.collection<{ Id: number }>(path + "/items?$select=Id&$filter=FileRef eq '" + odata(url) + "'");
        const item = existing.length ? await this.readPageItem(url, fields) : undefined;
        if (item) { this.verifyModernPage(item, url); }
        const references = await this.verifyPageReferences(page, solution, libraries, web.Id, site.Id, plan.blockers);
        const values = pageValues(page, solution, bindings, this.webUrl, web.Id, site.Id, plan.blockers, references);
        if (!item) { values.ClientSideApplicationId = modernPageApplicationId; values.ContentTypeId = modernContentTypeId; }
        const native = await this.pageNativeValues(values, fields, plan.blockers, page.title, item);
        if (page.snapshot) {
          plan.blockers.push(...page.snapshot.issues.map(issue => page.title + ': ' + issue));
          Object.keys(page.snapshot.metadata).forEach(name => {
            if (name === 'PageLayoutType' || name === 'PromotedState') { return; }
            const field = fields.filter(value => value.InternalName === name)[0];
            if (!field || field.ReadOnlyField !== false || typeof field.Hidden !== 'boolean' || field.TypeAsString !== page.snapshot.fieldTypes[name] ||
                field.Hidden && portablePageFields.indexOf(name) < 0) {
              plan.blockers.push(page.title + ': destination metadata field is missing, incompatible or not writable: ' + name);
            }
            if (name === 'PromotedState' && page.snapshot.metadata[name] !== 0 && page.snapshot.metadata[name] !== 1) {
              plan.blockers.push(page.title + ': only unpublished article/news draft promotion values are supported.');
            }
            if (name === 'PageLayoutType' && ['Article', 'Home'].indexOf(String(page.snapshot.metadata[name])) < 0) {
              plan.blockers.push(page.title + ': unsupported modern page layout type.');
            }
            if (field && field.TypeAsString === 'Choice' && field.Choices && field.Choices.results.indexOf(String(page.snapshot.metadata[name])) < 0) {
              plan.blockers.push(page.title + ': destination metadata choice is unavailable: ' + name);
            }
          });
          fields.filter(field => field.Required && !field.ReadOnlyField && !field.FromBaseType && !field.DefaultValue &&
            values[field.InternalName] === undefined).forEach(field => plan.blockers.push(page.title + ': required destination metadata is missing: ' + field.InternalName));
          for (const asset of page.snapshot.assets) {
            const document = (solution.documents || []).filter(value => value.id === asset.documentId)[0];
            if (documentExtension(document.name) !== documentExtension(asset.sourceUrl)) {
              plan.blockers.push(page.title + ': pinned asset file type changed; restore a matching revision or recapture: ' + asset.sourceUrl);
            }
            try {
              const pending = uploads.filter(value => value.document.id === document.id)[0];
              if (pending) {
                if (!equal(pending.document, document)) { throw new Error('Pending page asset metadata does not match the definition.'); }
                verifyDocumentContent(document, pending.bytes);
              } else { await this.documentContent(solution.id, document); }
            } catch (error) {
              console.error('[SolutionInfrastructure] Page asset preflight failed.', error);
              plan.blockers.push(page.title + ': asset content cannot be verified: ' + document.name + ': ' + message(error));
            }
          }
        }
        const claim = await this.pageClaim(url);
        if (claim && !ownsPageClaim(claim, solution.id, page.id, url)) { plan.blockers.push(page.title + ': page is owned by a different solution/page.'); }
        let etag = '';
        let action = 'Create';
        if (existing.length) {
          const file = await this.request<{ CheckOutType: number }>(filePath(url) + '?$select=CheckOutType');
          if (file.CheckOutType !== 2) { plan.blockers.push(page.title + ': destination is checked out. Check in or discard that checkout before deployment.'); }
          etag = item.__metadata.etag;
          action = this.pageContentFingerprint(item, values) === this.pageContentFingerprint(values, values) ? 'Unchanged' : 'Update';
          if (action === 'Update') { plan.warnings.push(page.title + ': existing page requires explicit update approval: ' + url); }
        }
        if (page.snapshot && page.snapshot.assets.length) {
          const root = new URL(this.webUrl).pathname.replace(/\/$/, '') + '/SiteAssets';
          const assets = libraries.filter(value => [101, 851].indexOf(value.BaseTemplate) >= 0 &&
            value.RootFolder.ServerRelativeUrl.toLowerCase() === root.toLowerCase())[0];
          if (!assets) {
            plan.blockers.push(page.title + ': a SiteAssets document library is required for captured assets.');
          } else {
            for (const asset of page.snapshot.assets) {
              const document = solution.documents.filter(value => value.id === asset.documentId)[0];
              const assetUrl = pageAssetTarget(solution, document, this.webUrl);
              const files = await this.collection<{ Id: number }>("/web/lists(guid'" + byId(assets.Id) + "')/items?$select=Id&$filter=FileRef eq '" + odata(assetUrl) + "'");
              if (!files.length) { if (action === 'Unchanged') { action = 'Repair Assets'; } } else if (
                sha256(await this.pageFileBytes(assetUrl, document.size)) !== document.sha256) {
                plan.blockers.push('Destination asset content does not match its immutable filename: ' + assetUrl);
              }
            }
          }
        }
        plan.pages.push({ id: page.id, url, exists: !!existing.length, etag, action, values, native });
      }
    } catch (error) {
      console.error('[SolutionInfrastructure] Page destination preflight failed.', error);
      plan.blockers.push('Unable to verify page destination: ' + message(error));
    }
    plan.controls.sort((a, b) => a.id.localeCompare(b.id));
    plan.blockers = plan.blockers.filter((value, index, values) => values.indexOf(value) === index);
    plan.fingerprint = pageFingerprint(plan);
    return plan;
  }

  private async dataContext(solution: SolutionDefinition, dataset: DataSetDefinition, bindings: Binding[]): Promise<DataContext> {
    const resource = solution.resources.filter(value => value.id === dataset.resourceId)[0];
    if (!resource) { throw new Error('Data requires a managed solution list or library.'); }
    const binding = bindings.filter(value => value.resourceId === resource.id)[0];
    await this.assertClaim(solution.id, binding);
    const path = this.listByBinding(binding);
    const list = await this.request<ListRow>(path + '?$select=Id,BaseTemplate,ListItemEntityTypeFullName');
    if (list.BaseTemplate !== (resource.kind === 'library' ? 101 : 100) || !list.ListItemEntityTypeFullName) {
      throw new Error('Data deployment requires a matching generic list or document library.');
    }
    let libraryRoot: string;
    if (resource.kind === 'library') {
      const library = await this.request<{ ForceCheckout: boolean; EnableModeration: boolean; ContentTypesEnabled: boolean;
        RootFolder: { ServerRelativeUrl: string } }>(path +
        '?$select=ForceCheckout,EnableModeration,ContentTypesEnabled,RootFolder/ServerRelativeUrl&$expand=RootFolder');
      libraryRoot = library.RootFolder && library.RootFolder.ServerRelativeUrl;
      if (!libraryRoot || library.ForceCheckout !== false || library.EnableModeration !== false || library.ContentTypesEnabled !== false) {
        throw new Error('Library sample data requires a verified root, no required checkout, no moderation and no custom content-type selection.');
      }
    }
    const live = await this.collection<FieldRow>(path + '/fields');
    const fields = dataFields(resource).filter(field => field.type !== 'User');
    const key = fields.filter(field => field.id === dataset.keyFieldId)[0];
    const keyLive = key && live.filter(field => field.InternalName === key.internalName)[0];
    if (!keyLive || keyLive.EnforceUniqueValues !== true || keyLive.Indexed !== true) { throw new Error('The destination matching key must enforce unique values and be indexed: ' + dataset.name); }
    fields.filter(field => field.id === dataset.keyFieldId || dataset.rows.some(row => Object.prototype.hasOwnProperty.call(row.values, field.id))).forEach(field => {
      const actual = live.filter(value => value.InternalName === field.internalName)[0];
      if (!actual || actual.TypeAsString !== field.type || actual.ReadOnlyField || actual.Hidden ||
        field.id !== '$title' && (!binding.fields[field.id] || actual.Id.toLowerCase() !== binding.fields[field.id].id.toLowerCase())) {
        throw new Error('Destination data column is missing, unbound, incompatible or not writable: ' + field.title);
      }
      if (field.type === 'Choice' || field.type === 'MultiChoice') {
        const desired: string[] = [];
        dataset.rows.forEach(row => {
          const value = row.values[field.id];
          const selections = field.type === 'MultiChoice' && Array.isArray(value) ? value : typeof value === 'string' && value !== '' ? [value] : [];
          selections.forEach(choice => { if (desired.indexOf(choice) < 0) { desired.push(choice); } });
        });
        if (desired.length) {
          if (!actual.Choices || !Array.isArray(actual.Choices.results) || actual.Choices.results.some(choice => typeof choice !== 'string')) {
            throw new Error('Unable to verify destination choices for ' + field.title + '. Refresh column metadata before reviewing data.');
          }
          const missing = desired.filter(choice => actual.Choices.results.indexOf(choice) < 0);
          if (missing.length) {
            throw new Error('Destination choices are unavailable for ' + field.title + ': ' + missing.slice(0, 5).map(choice => JSON.stringify(choice)).join(', ') +
              (missing.length > 5 ? ', ...' : '') + '. Compare and apply the published column changes before deploying this data.');
          }
        }
      }
      if (field.type === 'Lookup') {
        const target = bindings.filter(value => value.resourceId === field.lookupResourceId)[0];
        if (!target || (actual.LookupList || '').replace(/[{}]/g, '').toLowerCase() !== target.listId.toLowerCase()) {
          throw new Error('Destination lookup target differs from the solution: ' + field.title);
        }
      }
    });
    return { path, listId: binding.listId, entityType: list.ListItemEntityTypeFullName, fields, live, key, libraryRoot };
  }

  private dataSelect(context: DataContext): string {
    return ['Id'].concat(context.libraryRoot ? ['FileRef', 'FSObjType'] : [])
      .concat(context.fields.map(field => field.internalName + (field.type === 'Lookup' ? 'Id' : ''))).join(',');
  }
  private async libraryPathItem(context: DataContext, path: string): Promise<DataItem> {
    const response = await this.request<Collection<DataItem>>(context.path + '/items?$select=' + this.dataSelect(context) +
      "&$top=2&$filter=FileRef eq '" + odata(path) + "'");
    if (!response || !Array.isArray(response.results) || response.results.length > 1 || response.__next) {
      throw new Error('Document path is duplicated or could not be verified: ' + path);
    }
    const item = response.results[0];
    const fileRef = item && item.FileRef;
    if (item && (!item.__metadata || !item.__metadata.etag || typeof item.Id !== 'number' || item.Id <= 0 ||
      typeof fileRef !== 'string' || fileRef.toLowerCase() !== path.toLowerCase() || item.FSObjType !== 0)) {
      throw new Error('Destination path is not a verifiable document: ' + path);
    }
    return item;
  }
  private async libraryDataItem(context: DataContext, row: DataRow, dataset: DataSetDefinition): Promise<DataItem> {
    const path = context.libraryRoot + '/' + row.file.path;
    const match = await this.dataMatch(context, row.values[dataset.keyFieldId]);
    if (match) {
      const fileRef = match.FileRef;
      if (typeof fileRef !== 'string' || fileRef.toLowerCase() !== path.toLowerCase() || match.FSObjType !== 0) {
        throw new Error('The matching key belongs to a different document path; files are never moved or renamed during data deployment.');
      }
      return match;
    }
    const item = await this.libraryPathItem(context, path);
    if (item) {
      const key = item[context.key.internalName] as DataValue;
      if (row.file.mode !== 'metadata' || key !== undefined && key !== '' && !(typeof key === 'object' && !key)) {
        throw new Error('The destination filename already exists without the matching key. Use Metadata Only for an unkeyed file or choose another filename.');
      }
    }
    return item;
  }
  private async libraryFileState(path: string, readBytes: boolean): Promise<{ etag: string; sha256: string }> {
    const info = await this.request<{ Length: string; ETag: string }>(filePath(path) + '?$select=Length,ETag');
    if (!info || !info.ETag || !/^\d+$/.test(info.Length)) { throw new Error('Document size/ETag could not be verified: ' + path); }
    if (!readBytes) { return { etag: info.ETag, sha256: '' }; }
    const bytes = await this.readLibraryFile(path, Number(info.Length));
    const current = await this.request<{ Length: string; ETag: string }>(filePath(path) + '?$select=Length,ETag');
    if (current.ETag !== info.ETag || current.Length !== info.Length) { throw new Error('Document changed while reading: ' + path); }
    return { etag: info.ETag, sha256: sha256(bytes) };
  }
  private async readLibraryFile(path: string, size: number): Promise<Uint8Array> {
    if (!isFinite(size) || size < 0 || size > maxDocumentBytes || Math.floor(size) !== size) { throw new Error('Library file exceeds the 20 MB sample-file limit.'); }
    const response = await this.client.get(this.webUrl + '/_api' + filePath(path) + '/$value', SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/octet-stream', 'OData-Version': '', 'Cache-Control': 'no-cache' }
    });
    if (!response.ok) { throw new Error('SharePoint ' + response.status + ' reading library file: ' + path); }
    const length = response.headers.get('Content-Length');
    if (length && Number(length) !== size) { throw new Error('Library file size changed before download.'); }
    const bytes = new Uint8Array(await response.arrayBuffer());
    if (bytes.length !== size) { throw new Error('Library file size changed during download.'); }
    return bytes;
  }
  private async reviewLibraryFile(solution: SolutionDefinition, row: DataRow, item: DataItem, context: DataContext): Promise<DataOperation['file']> {
    const path = context.libraryRoot + '/' + row.file.path;
    if (row.file.mode === 'metadata' && !item) { throw new Error('Metadata Only requires an existing destination document: ' + path); }
    const document = row.file.mode === 'create' ? solution.documents.filter(value => value.id === row.file.documentId)[0] : undefined;
    if (document) { await this.documentContent(solution.id, document); }
    const current = item ? await this.libraryFileState(path, !!document) : { etag: '', sha256: document && document.sha256 || '' };
    if (document && current.sha256 !== document.sha256) {
      throw new Error('Existing file content differs. File replacement is not supported; choose Metadata Only to retain it or use another filename: ' + path);
    }
    return { path, ...current };
  }
  private async dataMatch(context: DataContext, key: DataValue): Promise<DataItem> {
    dataKey(key);
    const literal = typeof key === 'number' ? String(key) : "'" + String(key).replace(/'/g, "''") + "'";
    const response = await this.request<Collection<DataItem>>(context.path + '/items?$select=' + this.dataSelect(context) +
      '&$top=2&$filter=' + encodeURIComponent(context.key.internalName + ' eq ' + literal));
    if (!response || !Array.isArray(response.results) || response.results.length > 1 || response.__next) {
      throw new Error('Matching key is duplicated or could not be verified: ' + String(key));
    }
    const item = response.results[0];
    if (item && (!item.__metadata || !item.__metadata.etag || typeof item.Id !== 'number' || item.Id <= 0 ||
      dataKey(item[context.key.internalName] as DataValue) !== dataKey(key))) { throw new Error('SharePoint returned an unverifiable matching record.'); }
    return item;
  }
  private dataValue(item: DataItem, field: FieldDefinition): DataValue {
    const value = item[field.internalName + (field.type === 'Lookup' || field.type === 'User' ? 'Id' : '')];
    if (field.type === 'MultiChoice' && value !== undefined && !(typeof value === 'object' && !value)) {
      const choices = (value as { results: string[] }).results;
      if (!Array.isArray(choices) || choices.some(choice => typeof choice !== 'string')) { throw new Error('Unexpected multichoice data returned for ' + field.title); }
      return choices;
    }
    if (field.type === 'URL' && value) {
      const link = value as { Url: string; Description: string };
      if (typeof link.Url !== 'string' || link.Description !== undefined && typeof link.Description !== 'string') { throw new Error('Unexpected URL data returned for ' + field.title); }
      return { url: link.Url, description: link.Description || '' };
    }
    return value as DataValue;
  }
  private async dataDesired(solution: SolutionDefinition, dataset: DataSetDefinition, row: DataRow, context: DataContext,
    contexts: { [id: string]: DataContext }, requireLookups: boolean): Promise<{ [id: string]: DataValue }> {
    const values = clone(row.values);
    for (const field of context.fields.filter(value => value.type === 'Lookup' && Object.prototype.hasOwnProperty.call(values, value.id))) {
      const key = values[field.id];
      if (typeof key === 'object' && !key) { continue; }
      const target = solution.dataSets.filter(value => value.id === dataset.lookupDataSets[field.id])[0];
      const item = await this.dataMatch(contexts[target.id], key);
      if (requireLookups && !item) { throw new Error('Deploy the referenced lookup key first: ' + target.name + ' / ' + String(key)); }
      values[field.id] = item ? item.Id : -1;
    }
    return values;
  }
  private dataChanges(context: DataContext, desired: { [id: string]: DataValue }, existing: DataItem): boolean {
    return Object.keys(desired).some(id => {
      const field = context.fields.filter(value => value.id === id)[0];
      return !existing || normalizedDataValue(this.dataValue(existing, field), field) !== normalizedDataValue(desired[id], field);
    });
  }
  private dataRequired(context: DataContext, values: { [id: string]: DataValue }, existing: DataItem): void {
    context.live.filter(field => field.Required && !field.ReadOnlyField && !field.Hidden &&
      !(context.libraryRoot && field.InternalName === 'FileLeafRef')).forEach(field => {
      const defined = context.fields.filter(candidate => candidate.internalName === field.InternalName)[0];
      const value = defined && values[defined.id];
      if (value === undefined && (existing || !!field.DefaultValue)) { return; }
      if (value === undefined || value === '' || typeof value === 'object' && (!value || Array.isArray(value) && !value.length)) {
        throw new Error('A value is required for ' + field.Title + ' before creating/updating this row.');
      }
    });
  }
  public async reviewData(stored: StoredSolution): Promise<DataDeploymentPlan> {
    await this.preflight(); await this.checkEnvironment(true);
    const solution = await this.release(stored);
    const datasets = orderedDataSets(solution, this.environment);
    const plan: DataDeploymentPlan = {
      target: this.webUrl, environment: this.environment, solution, operations: [], excluded: [], blockers: [],
      productionSamples: datasets.some(value => value.purpose === 'sample' && value.rows.length > 0) && this.environment === 'Production', fingerprint: ''
    };
    plan.excluded = (solution.dataSets || []).filter(value => value.environments.indexOf(this.environment) < 0).map(value => value.name);
    const infrastructure = await this.compare(stored, false);
    if (infrastructure.blockers.length || infrastructure.operations.length) { plan.blockers.push('Apply and verify the published list/library infrastructure before deploying data.'); }
    const contexts: { [id: string]: DataContext } = {};
    for (const dataset of datasets) {
      try { contexts[dataset.id] = await this.dataContext(solution, dataset, stored.bindings); } catch (error) { console.error('[SolutionInfrastructure] Data preflight failed.', error); plan.blockers.push(dataset.name + ': ' + message(error)); }
    }
    const matched: string[] = [];
    for (const dataset of datasets) {
      const context = contexts[dataset.id];
      if (!context || Object.keys(dataset.lookupDataSets).some(id => !contexts[dataset.lookupDataSets[id]])) { continue; }
      for (const row of dataset.rows) {
        const label = dataset.name + ' / ' + String(row.values[dataset.keyFieldId]);
        try {
          const item = context.libraryRoot ? await this.libraryDataItem(context, row, dataset) : await this.dataMatch(context, row.values[dataset.keyFieldId]);
          const desired = await this.dataDesired(solution, dataset, row, context, contexts, false);
          this.dataRequired(context, desired, item);
          const file = context.libraryRoot ? await this.reviewLibraryFile(solution, row, item, context) : undefined;
          if (file && item && row.file.mode === 'create' && this.dataChanges(context, desired, item)) {
            throw new Error('Create Missing never changes existing document metadata. Reimport this row as Metadata Only to explicitly review those updates.');
          }
          const before: { [id: string]: DataValue } = {};
          Object.keys(desired).forEach(id => { before[id] = item ? this.dataValue(item, context.fields.filter(value => value.id === id)[0]) : undefined; });
          if (item) {
            const identity = context.listId.toLowerCase() + ':' + item.Id;
            if (matched.indexOf(identity) >= 0) { throw new Error('More than one dataset row matches the same destination item.'); }
            matched.push(identity);
          }
          plan.operations.push({ datasetId: dataset.id, rowId: row.id, key: dataKey(row.values[dataset.keyFieldId]), label,
            listId: context.listId, itemId: item ? item.Id : 0, etag: item ? item.__metadata.etag : '', values: clone(row.values), before,
            ...(file ? { file } : {}), action: !item ? 'Create' : this.dataChanges(context, desired, item) ? 'Update' : 'Skip' });
        } catch (error) { console.error('[SolutionInfrastructure] Data row conflict.', error); plan.blockers.push(label + ': ' + message(error)); }
      }
    }
    if (this.targetContext) { plan.targetScope = targetFingerprint(this.targetContext); }
    plan.fingerprint = sha256(JSON.stringify(plan)); return plan;
  }

  public existingListReader(sourceWeb: string, library: boolean = false): ExistingListDataReader {
    const url = canonicalTargetUrl(sourceWeb, window.location.origin);
    const source = new SharePointStore(this.client, url, this.prefix, this.definitionsName, this.diagnostics);
    return new ExistingListDataReader({
      request: <T>(path: string) => source.request<T>(path),
      collection: <T>(path: string) => source.collection<T>(path),
      file: async (listId, itemId, etag, path, size) => {
        const check = async (): Promise<void> => {
          const item = await source.request<DataItem>("/web/lists(guid'" + byId(listId) + "')/items(" + itemId + ')?$select=Id,FileRef,File/Length&$expand=File');
          const file = item.File as { Length: string };
          if (!item.__metadata || item.__metadata.etag !== etag || item.FileRef !== path || !file || Number(file.Length) !== size) {
            throw new Error('Source document or metadata changed after selection. Browse and select it again.');
          }
        };
        await check(); const bytes = await source.readLibraryFile(path, size); await check(); return bytes;
      }
    }, library);
  }

  public async browseDataItems(stored: StoredSolution, solution: SolutionDefinition, datasetId: string, afterId: number = 0): Promise<DataCandidate[]> {
    validateSolution(solution);
    if (solution.id !== stored.definition.id || !isFinite(afterId) || afterId < 0 || Math.floor(afterId) !== afterId) { throw new Error('Invalid data capture scope.'); }
    const dataset = (solution.dataSets || []).filter(value => value.id === datasetId)[0];
    if (!dataset) { throw new Error('Select a dataset first.'); }
    const context = await this.dataContext(solution, dataset, stored.bindings);
    const response = await this.request<Collection<DataItem>>(context.path + '/items?$select=Id,Title,' + context.key.internalName +
      '&$filter=Id gt ' + afterId + '&$orderby=Id&$top=50');
    if (!response || !Array.isArray(response.results) || response.results.length > 50) { throw new Error('Unexpected data browser response.'); }
    return response.results.map(item => {
      if (typeof item.Id !== 'number' || item.Id <= afterId || Math.floor(item.Id) !== item.Id) { throw new Error('Unexpected capture item ID.'); }
      return { id: item.Id, title: String(item.Title || ''), key: String(item[context.key.internalName]) };
    });
  }
  public async captureDataRows(stored: StoredSolution, solution: SolutionDefinition, datasetId: string, selected: number[]): Promise<DataRow[]> {
    validateSolution(solution);
    if (solution.id !== stored.definition.id || !selected.length || selected.length > 50 ||
      selected.some((id, index) => !isFinite(id) || id <= 0 || Math.floor(id) !== id || selected.indexOf(id) !== index)) { throw new Error('Explicitly select 1 to 50 distinct records to capture.'); }
    const dataset = solution.dataSets.filter(value => value.id === datasetId)[0];
    if (!dataset) { throw new Error('Select a dataset first.'); }
    const context = await this.dataContext(solution, dataset, stored.bindings);
    const rows: DataRow[] = [];
    for (const id of selected) {
      const item = await this.request<DataItem>(context.path + '/items(' + id + ')?$select=' + this.dataSelect(context));
      rows.push(await this.captureDataItem(stored, solution, dataset, context, item, {}, {}));
    }
    const check = clone(solution); check.dataSets.filter(value => value.id === dataset.id)[0].rows = mergeDataRows(dataset.rows, rows, dataset.keyFieldId); validateDataSets(check);
    return rows;
  }

  private async captureDataItem(stored: StoredSolution, solution: SolutionDefinition, dataset: DataSetDefinition,
    context: DataContext, item: DataItem, contexts: { [id: string]: DataContext }, lookups: { [id: string]: DataValue }): Promise<DataRow> {
    const values: { [fieldId: string]: DataValue } = {};
    for (const field of context.fields) {
      let value = this.dataValue(item, field);
      if (value === undefined) { continue; }
      if (field.type === 'Lookup' && value) {
        const target = solution.dataSets.filter(candidate => candidate.id === dataset.lookupDataSets[field.id])[0];
        if (!target) { throw new Error('Configure the lookup dataset for ' + field.title + ' before capturing.'); }
        if (!Object.prototype.hasOwnProperty.call(contexts, target.id)) {
          Object.defineProperty(contexts, target.id, { value: await this.dataContext(solution, target, stored.bindings), enumerable: true });
        }
        const targetContext = contexts[target.id];
        if (typeof value !== 'number' || value <= 0 || Math.floor(value) !== value) { throw new Error('Unsupported source lookup value.'); }
        const cacheKey = target.id + ':' + value;
        if (!Object.prototype.hasOwnProperty.call(lookups, cacheKey)) {
          const referenced = await this.request<DataItem>(targetContext.path + '/items(' + value + ')?$select=' + targetContext.key.internalName);
          lookups[cacheKey] = referenced[targetContext.key.internalName] as DataValue;
        }
        value = lookups[cacheKey];
      }
      values[field.id] = value;
    }
    return { id: newId(), values };
  }

  public async reviewDataCapture(stored: StoredSolution, solution: SolutionDefinition, datasetId: string): Promise<DataCaptureReview> {
    validateSolution(solution);
    if (!stored || solution.id !== stored.definition.id) { throw new Error('Invalid data capture scope.'); }
    const dataset = (solution.dataSets || []).filter(value => value.id === datasetId)[0];
    if (!dataset) { throw new Error('Select a dataset first.'); }
    const context = await this.dataContext(solution, dataset, stored.bindings);
    const list = await this.request<ListRow>(context.path + '?$select=Id,Title,ItemCount,RootFolder/ServerRelativeUrl&$expand=RootFolder');
    if (!list || typeof list.Title !== 'string' || !list.RootFolder || typeof list.RootFolder.ServerRelativeUrl !== 'string' ||
      typeof list.ItemCount !== 'number' || !isFinite(list.ItemCount) || list.ItemCount < 0 || Math.floor(list.ItemCount) !== list.ItemCount) {
      throw new Error('Unable to verify the bound list identity and item count. Refresh before capturing records.');
    }
    const items: CapturedDataItem[] = [];
    const contexts: { [id: string]: DataContext } = {};
    const lookups: { [id: string]: DataValue } = {};
    let afterId = 0;
    let hasRecords = true;
    while (hasRecords) {
      this.progress('captureRecords', list.Title, items.length, list.ItemCount);
      const response = await this.request<Collection<DataItem>>(context.path + '/items?$select=' + this.dataSelect(context) +
        '&$filter=Id gt ' + afterId + '&$orderby=Id&$top=50');
      if (!response || !Array.isArray(response.results) || response.results.length > 50) { throw new Error('Unexpected data capture response; no draft records were changed.'); }
      hasRecords = response.results.length > 0;
      if (!hasRecords) {
        if (response.__next) { throw new Error('SharePoint returned an empty capture page with more results. Refresh and check list permissions.'); }
        break;
      }
      for (const item of response.results) {
        if (typeof item.Id !== 'number' || item.Id <= afterId || Math.floor(item.Id) !== item.Id) { throw new Error('The live record page was not ordered by distinct item IDs.'); }
        if (items.length >= 10000) { throw new Error('Capture comparison is limited to 10,000 readable records. Use Existing List import to select a smaller set; no partial comparison was accepted.'); }
        afterId = item.Id;
        items.push({ id: item.Id, title: String(item.Title || ''), row: await this.captureDataItem(stored, solution, dataset, context, item, contexts, lookups) });
      }
    }
    if (!items.length && list.ItemCount > 0) {
      throw new Error('The bound list "' + list.Title + '" at ' + this.webUrl + ' reports ' + list.ItemCount +
        ' items, but SharePoint returned no readable records. Check item-level permissions and the solution list binding; this is not an empty-list result.');
    }
    return { site: this.webUrl, listId: context.listId, listTitle: list.Title, listUrl: list.RootFolder.ServerRelativeUrl,
      reportedCount: list.ItemCount, datasetCount: dataset.rows.length, ...reconcileCapturedData(items, dataset, context.fields) };
  }

  private async executeDataRow(solution: SolutionDefinition, operation: DataOperation, bindings: Binding[], contexts: { [id: string]: DataContext }): Promise<void> {
    const dataset = solution.dataSets.filter(value => value.id === operation.datasetId)[0];
    const row = dataset.rows.filter(value => value.id === operation.rowId)[0];
    const context = contexts[dataset.id];
    await this.assertClaim(solution.id, bindings.filter(value => value.resourceId === dataset.resourceId)[0]);
    let item = context.libraryRoot ? await this.libraryDataItem(context, row, dataset) : await this.dataMatch(context, row.values[dataset.keyFieldId]);
    if ((item ? item.Id : 0) !== operation.itemId || (item ? item.__metadata.etag : '') !== operation.etag) { throw new Error('Destination row changed after review: ' + operation.label); }
    const values = await this.dataDesired(solution, dataset, row, context, contexts, true);
    this.dataRequired(context, values, item);
    if (context.libraryRoot) {
      const file = await this.reviewLibraryFile(solution, row, item, context);
      if (!equal(file, operation.file)) { throw new Error('Document bytes or ETag changed after review: ' + row.file.path); }
      if (!item) {
        const folder = file.path.slice(0, file.path.lastIndexOf('/'));
        const document = solution.documents.filter(value => value.id === row.file.documentId)[0];
        const bytes = await this.documentContent(solution.id, document);
        await this.ensurePageFolder(folder, context.libraryRoot);
        await this.migrationUpload(this.webUrl, folder, file.path.slice(file.path.lastIndexOf('/') + 1), bytes);
        item = await this.libraryPathItem(context, file.path);
        if (!item) { throw new Error('Uploaded sample file could not be verified; execution lock retained.'); }
      }
    }
    const body: { [name: string]: Object | string | number | boolean } = { __metadata: { type: context.entityType } };
    Object.keys(values).forEach(id => {
      const field = context.fields.filter(candidate => candidate.id === id)[0];
      const value = values[id];
      if (field.type === 'MultiChoice') { body[field.internalName] = { __metadata: { type: 'Collection(Edm.String)' }, results: value || [] }; } else if (field.type === 'URL' && value) {
        const url = value as { url: string; description: string };
        body[field.internalName] = { __metadata: { type: 'SP.FieldUrlValue' }, Url: url.url, Description: url.description };
      } else { body[field.internalName + (field.type === 'Lookup' ? 'Id' : '')] = value; }
    });
    if (item) { await this.request(context.path + '/items(' + item.Id + ')', 'MERGE', JSON.stringify(body), item.__metadata.etag); } else { await this.request(context.path + '/items', 'POST', JSON.stringify(body)); }
    const actual = await this.dataMatch(context, row.values[dataset.keyFieldId]);
    if (!actual || this.dataChanges(context, values, actual)) { throw new Error('Data write could not be verified: ' + operation.label); }
    if (context.libraryRoot) { await this.reviewLibraryFile(solution, row, actual, context); }
  }
  public async deployData(stored: StoredSolution, approved: DataDeploymentPlan, productionSamplesApproved: boolean, confirmation: string | boolean,
    onProgress: (report: RunReport) => void): Promise<RunReport> {
    const confirmed = typeof confirmation === 'string' ? solutionNameMatches(confirmation, approved.solution.name) :
      confirmation === true && !dataDeploymentRequiresName(approved);
    if (approved.target !== this.webUrl || approved.environment !== this.environment || approved.solution.id !== stored.definition.id ||
      approved.solution.releaseId !== stored.currentRelease || !confirmed) { throw new Error('Data deployment requires the reviewed release, environment, target and explicit confirmation. Changes that overwrite existing values require the exact solution name. Leading and trailing whitespace is ignored; case and internal spacing must match.'); }
    const current = await this.reviewData(stored);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length) { throw new Error('Data or environment changed. Review data again and resolve all conflicts.'); }
    if (current.productionSamples && !productionSamplesApproved) { throw new Error('Deploying sample data to Production requires separate explicit approval.'); }
    const token = newId(); await this.acquire(stored, token);
    const report: RunReport = {
      ...this.runMetadata(stored, 'snapshot', 'Data'),
      id: token, solutionId: current.solution.id, releaseId: current.solution.releaseId, target: this.webUrl, environment: this.environment,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: current.operations.filter(value => value.action !== 'Skip').map(value => ({
        key: value.datasetId + ':' + value.rowId, label: value.action + ' data ' + value.label, status: 'Pending', error: ''
      }))
    };
    let etag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      etag = await this.writeFile(this.reportUrl(token), report, etag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE', JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      onProgress(clone(report));
    };
    try {
      const locked = await this.reviewData(stored);
      if (locked.fingerprint !== current.fingerprint || locked.blockers.length) { throw new Error('Data preflight changed while acquiring the solution lock.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      })); runId = run.Id; await persist();
      const contexts: { [id: string]: DataContext } = {};
      for (const dataset of orderedDataSets(current.solution, this.environment)) { contexts[dataset.id] = await this.dataContext(current.solution, dataset, stored.bindings); }
      for (const operation of report.operations) {
        await this.lockedRow(stored.rowId, token); await this.checkEnvironment(true);
        const reviewed = current.operations.filter(value => operation.key === value.datasetId + ':' + value.rowId)[0];
        const dataset = current.solution.dataSets.filter(value => value.id === reviewed.datasetId)[0];
        contexts[dataset.id] = await this.dataContext(current.solution, dataset, stored.bindings);
        operation.status = 'Executing'; await persist();
        await this.executeDataRow(current.solution, reviewed, stored.bindings, contexts);
        operation.status = 'Succeeded'; await persist();
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist(); await this.releaseLock(stored.rowId, token); return report;
    } catch (error) {
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      const executing = report.operations.filter(value => value.status === 'Executing')[0];
      if (executing) { executing.status = 'Uncertain'; executing.error = report.error; }
      console.error('[SolutionInfrastructure] Data run failed; execution lock retained for inspection.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Failed to save data failure journal.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }

  public async reviewPages(stored: StoredSolution): Promise<PageDeploymentPlan> {
    await this.preflight();
    const solution = await this.release(stored);
    const plan = await this.validatePages(solution, stored.bindings);
    if (solution.pages.some(page => page.snapshot && page.snapshot.assets.length > 0)) {
      plan.blockers.push(...(await this.solutionAssetFolderState(solution)).issues);
    }
    const infrastructure = await this.compare(stored, false);
    if (infrastructure.blockers.length || infrastructure.operations.length) { plan.blockers.push('Apply and verify the published list/library infrastructure before deploying pages.'); }
    plan.fingerprint = pageFingerprint({ ...plan, fingerprint: '' });
    return plan;
  }

  private pageDescriptionWritable(fields: FieldRow[]): boolean {
    const field = fields.filter(value => value.InternalName === 'Description')[0];
    return !!field && field.ReadOnlyField === false && ['Text', 'Note'].indexOf(field.TypeAsString) >= 0;
  }

  public async reviewPageCreation(stored: StoredSolution): Promise<PageCreationPlan> {
    await this.preflight();
    const current = await this.readDraft(stored.definition.id);
    if (current.etag !== stored.draftEtag || !equal(current.definition, stored.definition) || stored.runId) {
      throw new Error('The saved draft changed or is locked. Reload before creating pages.');
    }
    const solution = current.definition;
    validateSolution(solution);
    if (!solution.pageFolder) { throw new Error('Save a solution page folder and new page definitions first.'); }
    const folder = this.pagesRoot() + '/' + solution.pageFolder;
    const plan: PageCreationPlan = { target: this.webUrl, folder, solution: clone(solution), pages: [],
      blockers: [], warnings: [], writeDescription: false, fingerprint: '' };
    const libraries = await this.lists();
    const library = libraries.filter(value => value.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
    if (!library || library.BaseTemplate !== 119) { throw new Error('A modern SitePages library is required.'); }
    const path = "/web/lists(guid'" + byId(library.Id) + "')";
    const config = await this.request<{ EnableVersioning: boolean; EnableMinorVersions: boolean; EffectiveBasePermissions: PermissionMask }>(
      path + '?$select=EnableVersioning,EnableMinorVersions,EffectiveBasePermissions');
    if (!config.EnableVersioning || !config.EnableMinorVersions) { plan.blockers.push('SitePages must support versioning and minor drafts.'); }
    const response = await this.request<PermissionResponse>(path + '/EffectiveBasePermissions');
    const mask = response && response.EffectiveBasePermissions !== undefined ? response.EffectiveBasePermissions : response;
    const permissions = new SPPermission({ Low: this.permissionWord(mask && mask.Low), High: this.permissionWord(mask && mask.High) });
    if (!permissions.hasPermission(SPPermission.addListItems) || !permissions.hasPermission(SPPermission.editListItems)) {
      plan.blockers.push('Creating draft pages requires Add Items and Edit Items on SitePages.');
    }
    const fields = await this.collection<FieldRow>(path + '/fields');
    const identityIssues: string[] = [];
    plan.modernContentTypeId = await this.modernPageContentType(path, fields, identityIssues);
    plan.blockers.push(...identityIssues);
    ['Title', 'CanvasContent1', 'LayoutWebpartsContent'].forEach(name => {
      const field = fields.filter(value => value.InternalName === name)[0];
      if (!field || field.ReadOnlyField !== false) { plan.blockers.push('Required writable page field is unavailable: ' + name); }
    });
    plan.writeDescription = this.pageDescriptionWritable(fields);
    if (!plan.writeDescription) {
      plan.warnings.push('This SitePages library has no compatible writable Description field. Page descriptions are kept in the solution only; SharePoint descriptions will not be changed.');
    }
    plan.native = await this.pageNativeValues({ PageLayoutType: 'Article', PromotedState: 0 }, fields, plan.blockers, 'New pages');
    fields.filter(field => field.Required && !field.ReadOnlyField && !field.FromBaseType && !field.DefaultValue &&
      ['Title', 'PageLayoutType', 'CanvasContent1', 'LayoutWebpartsContent', 'PromotedState']
        .concat(plan.writeDescription ? ['Description'] : []).indexOf(field.InternalName) < 0)
      .forEach(field => plan.blockers.push('Required custom page field has no value: ' + field.InternalName));
    const folderIssues = (await this.solutionPageFolder(solution)).issues;
    plan.blockers.push(...folderIssues);
    for (const page of solution.pages.filter(value => value.create && !value.snapshot)) {
      const url = this.destinationPage(page);
      if (url.slice(0, url.lastIndexOf('/')) !== folder) { plan.blockers.push(page.title + ': page must be inside the solution folder.'); }
      const existing = await this.collection<{ Id: number }>(path + "/items?$select=Id&$filter=FileRef eq '" + odata(url) + "'");
      const claim = await this.pageClaim(url);
      const matchingClaim = ownsPageClaim(claim, solution.id, page.id, url);
      const owned = existing.length === 1 && matchingClaim;
      const reuseReservation = existing.length === 0 && matchingClaim;
      const item = owned ? await this.readPageItem(url, fields) : undefined;
      const recoverable = !!item && isModernPage(item);
      const needsModernSetup = owned && !recoverable;
      let setup: { blockers: string[]; etag: string; fingerprint: string };
      if (needsModernSetup) {
        try {
          setup = await this.pageSetupState(solution, page, url, fields);
          setup.blockers.push(...identityIssues, ...folderIssues);
          if (!config.EnableVersioning || !config.EnableMinorVersions || !permissions.hasPermission(SPPermission.editListItems)) {
            setup.blockers.push('Minor versioning and Edit Items permission are required for modern setup.');
          }
        } catch (error) {
          console.error('[SolutionInfrastructure] Cannot verify safe modern page setup.', error);
          setup = { blockers: ['Cannot verify safe modern setup: ' + message(error)], etag: '', fingerprint: '' };
        }
      }
      if (reuseReservation) {
        plan.warnings.push(page.title + ': the page is absent but its matching ownership reservation remains. Create Draft Pages will reuse that reservation to create a new blank minor draft, not restore the deleted file or its history. No reservation is deleted and no existing page will be overwritten.');
      } else if (existing.length || claim) {
        plan.blockers.push(page.title + (needsModernSetup
          ? ': modern-page setup is incomplete. Review the Complete Modern Setup action below; checking in or recapturing cannot initialize a classic page.'
          : recoverable
          ? ': an earlier run created this solution-owned page. Use Open Page to inspect it and save/check it in as a minor draft, then Recapture Page and Save Draft. Never recreate it as a blank page.'
          : ': target already exists or is reserved, but an existing page owned by this solution and page ID could not be verified. Inspect the earlier run and ownership records; do not overwrite or adopt the target.'));
      }
      plan.pages.push({ id: page.id, url, recoverable, reuseReservation, needsModernSetup, setupBlockers: setup && setup.blockers,
        setupEtag: setup && setup.etag, setupFingerprint: setup && setup.fingerprint });
    }
    if (!plan.pages.length) { plan.blockers.push('There are no uncreated page definitions.'); }
    if (this.targetContext) { plan.targetScope = targetFingerprint(this.targetContext); }
    plan.fingerprint = pageFingerprint({ plan, draftEtag: current.etag });
    return plan;
  }

  public async createDraftPages(stored: StoredSolution, approved: PageCreationPlan, onProgress: (report: RunReport) => void): Promise<RunReport> {
    return this.runPageCreation(stored, approved, onProgress);
  }

  public async completeModernPageSetup(stored: StoredSolution, approved: PageCreationPlan, pageId: string, confirmed: boolean,
    onProgress: (report: RunReport) => void): Promise<RunReport> {
    if (!confirmed || !pageId) { throw new Error('Completing modern setup requires explicit confirmation for the reviewed page.'); }
    return this.runPageCreation(stored, approved, onProgress, pageId);
  }

  private async runPageCreation(stored: StoredSolution, approved: PageCreationPlan, onProgress: (report: RunReport) => void, setupPageId?: string): Promise<RunReport> {
    if (approved.target !== this.webUrl || approved.solution.id !== stored.definition.id) {
      throw new Error('Page creation requires the reviewed target and solution.');
    }
    const current = await this.reviewPageCreation(stored);
    const setupPage = setupPageId ? current.pages.filter(page => page.id === setupPageId)[0] : undefined;
    if (current.fingerprint !== approved.fingerprint || (setupPageId
      ? !setupPage || !setupPage.needsModernSetup || !current.modernContentTypeId || !!setupPage.setupBlockers.length
      : !!current.blockers.length)) { throw new Error('Page creation/setup review changed or is blocked. Review again.'); }
    const token = newId();
    await this.acquire(stored, token);
    const definition = clone(current.solution);
    let draftEtag = stored.draftEtag;
    const report: RunReport = { ...this.runMetadata(stored, 'draft', setupPageId ? 'PageSetup' : 'PageCreation'), id: token, solutionId: definition.id, releaseId: '', target: this.webUrl,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: (setupPageId ? [setupPage] : current.pages).map(page => ({
        key: page.id, label: (setupPageId ? 'Complete modern draft setup ' : page.reuseReservation ? 'Recreate missing owned draft page ' : 'Create draft page ') + page.url,
        status: 'Pending', error: '' })) };
    let journalEtag = ''; let runId = 0;
    const persist = async (): Promise<void> => {
      journalEtag = await this.writeFile(this.reportUrl(token), report, journalEtag, definition.id, 'Run');
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      onProgress(clone(report));
    };
    try {
      await this.lockedRow(stored.rowId, token);
      const fresh = await this.readDraft(definition.id);
      if (fresh.etag !== stored.draftEtag || !equal(fresh.definition, definition)) { throw new Error('Saved page definitions changed before creation.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: definition.id, ReleaseId: '',
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      })); runId = run.Id; await persist();
      await this.ensureSolutionPageFolder(definition);
      definition.pageFolderLocked = true;
      draftEtag = await this.writeExecutionDraft({ ...stored, draftEtag }, definition, token);
      for (const operation of report.operations) {
        await this.lockedRow(stored.rowId, token);
        const destination = current.pages.filter(candidate => candidate.id === operation.key)[0];
        const page = definition.pages.filter(value => value.id === operation.key)[0];
        const uploads: DocumentContent[] = [];
        operation.status = 'Executing'; await persist();
        const libraries = await this.lists();
        const library = libraries.filter(value => value.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
        if (!setupPageId) {
          if (!library) { throw new Error('The SitePages library could not be verified before page creation.'); }
          const existing = await this.collection<{ Id: number }>("/web/lists(guid'" + byId(library.Id) + "')/items?$select=Id&$filter=FileRef eq '" + odata(destination.url) + "'");
          const claim = await this.pageClaim(destination.url);
          if (existing.length || !!claim !== !!destination.reuseReservation ||
            claim && !ownsPageClaim(claim, definition.id, page.id, destination.url)) {
            throw new Error('The target page appeared or its reservation changed after review: ' + destination.url);
          }
        }
        let values: PageDestination['values'] = { ClientSideApplicationId: modernPageApplicationId, ContentTypeId: current.modernContentTypeId };
        if (!setupPageId) {
          values = { ...values, Title: page.title, PageLayoutType: 'Article', CanvasContent1: '', LayoutWebpartsContent: '', PromotedState: 0 };
          if (current.writeDescription) { values.Description = page.description || ''; }
          Object.keys(current.native || {}).forEach(name => delete values[name]);
        }
        const warnings = await this.executePage(definition, { id: page.id, url: destination.url, exists: !!setupPageId,
          etag: setupPageId ? destination.setupEtag : '', action: setupPageId ? 'Complete Modern Setup' : 'Create', values,
          native: setupPageId ? { PageLayoutType: 'Article', PromotedState: 0 } : current.native,
          setupFingerprint: destination.setupFingerprint, reuseReservation: destination.reuseReservation });
        if (warnings.length) { report.warnings = (report.warnings || []).concat(warnings); }
        const captured = await this.capturePage(destination.url, definition, uploads, stored.bindings);
        captured.id = page.id; captured.create = true;
        definition.pages[definition.pages.indexOf(page)] = captured;
        validateSolution(definition);
        for (const upload of uploads) { await this.writeDocument(definition.id, upload); }
        draftEtag = await this.writeExecutionDraft({ ...stored, draftEtag }, definition, token);
        operation.status = 'Succeeded'; await persist();
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString(); await persist();
      await this.releaseLock(stored.rowId, token);
      return report;
    } catch (error) {
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      const active = report.operations.filter(operation => operation.status === 'Executing')[0];
      if (active) { active.status = 'Uncertain'; active.error = report.error; }
      console.error('[SolutionInfrastructure] Draft page creation failed; lock retained for inspection.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Could not persist page creation failure.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }

  private async solutionPageFolder(solution: SolutionDefinition): Promise<{ url: string; claimed: boolean; issues: string[] }> {
    if (!solution.pageFolder) { throw new Error('Solution-owned pages require a solution folder.'); }
    const url = this.pagesRoot() + '/' + solution.pageFolder;
    const claim = await this.pageClaim(url);
    const issues: string[] = [];
    if (claim && (claim.solutionId !== solution.id || claim.pageId !== '$folder' || claim.url !== url)) {
      issues.push('The solution folder is owned by another solution.');
    }
    const folders = await this.collection<{ ServerRelativeUrl: string }>("/web/getFolderByServerRelativeUrl('" + odata(this.pagesRoot()) + "')/folders?$select=ServerRelativeUrl");
    if (folders.some(folder => folder.ServerRelativeUrl.toLowerCase() === url.toLowerCase()) && !claim) {
      issues.push('The folder already exists without Manager ownership. Choose another folder; existing pages can be added separately.');
    }
    return { url, claimed: !!claim, issues };
  }

  private async ensureSolutionPageFolder(solution: SolutionDefinition): Promise<void> {
    const folder = await this.solutionPageFolder(solution);
    if (folder.issues.length) { throw new Error(folder.issues.join(' ')); }
    if (!folder.claimed) {
      if (this.targetContext) {
        await this.writeCoordination('page:' + pageFingerprint(folder.url.toLowerCase()),
          this.coordinationOwner({ solutionId: solution.id, pageId: '$folder', url: folder.url }));
      } else {
        await this.writeFile(this.libraryUrl + '/page-ownership-' + pageFingerprint(folder.url.toLowerCase()) + '.json',
          { solutionId: solution.id, pageId: '$folder', url: folder.url }, '', solution.id, 'PageOwnership');
      }
      await this.request("/web/folders/add(url='" + odata(folder.url) + "')", 'POST');
    } else { await this.ensurePageFolder(folder.url, this.pagesRoot()); }
  }

  private async ensurePageFolder(path: string, root: string): Promise<void> {
    if (path === root) { return; }
    if (path.indexOf(root + '/') !== 0) { throw new Error('Page folder must remain inside its target library.'); }
    const parent = path.slice(0, path.lastIndexOf('/'));
    await this.ensurePageFolder(parent, root);
    const folders = await this.collection<{ ServerRelativeUrl: string }>("/web/getFolderByServerRelativeUrl('" + odata(parent) + "')/folders?$select=ServerRelativeUrl");
    if (!folders.some(folder => folder.ServerRelativeUrl.toLowerCase() === path.toLowerCase())) {
      await this.request("/web/folders/add(url='" + odata(path) + "')", 'POST');
    }
  }

  private async deployPageAssets(solution: SolutionDefinition, page: PageRegistration): Promise<void> {
    await this.deployAssetFiles(solution, page.snapshot.assets.map(asset =>
      solution.documents.filter(value => value.id === asset.documentId)[0]));
  }

  private async solutionAssetFolderState(solution: SolutionDefinition): Promise<{ url: string; claimed: boolean; exists: boolean; libraryId: string; issues: string[] }> {
    const url = solutionAssetFolder(solution, this.webUrl);
    const root = url.slice(0, url.lastIndexOf('/'));
    const libraries = await this.lists();
    const library = libraries.filter(value => [101, 851].indexOf(value.BaseTemplate) >= 0 &&
      value.RootFolder.ServerRelativeUrl.toLowerCase() === root.toLowerCase())[0];
    if (!library) {
      throw new Error('A SiteAssets document library is required at this destination.');
    }
    const claim = await this.pageClaim(url);
    const folders = await this.collection<{ ServerRelativeUrl: string }>("/web/getFolderByServerRelativeUrl('" +
      odata(root) + "')/folders?$select=ServerRelativeUrl");
    const issues: string[] = [];
    if (claim && !ownsPageClaim(claim, solution.id, '$assets', url)) {
      issues.push('The solution assets folder is reserved by another solution: ' + url);
    }
    const exists = folders.some(folder => folder.ServerRelativeUrl.toLowerCase() === url.toLowerCase());
    if (!claim && exists) {
      issues.push('The assets folder already exists without verified solution ownership: ' + url + '. Existing folders are not adopted automatically.');
    }
    return { url, claimed: !!claim, exists, libraryId: library.Id, issues };
  }

  private async ensureSolutionAssetFolder(solution: SolutionDefinition): Promise<void> {
    const folder = await this.solutionAssetFolderState(solution);
    if (folder.issues.length) { throw new Error(folder.issues.join(' ')); }
    if (!folder.claimed) {
      const claim: PageOwnershipClaim = { solutionId: solution.id, pageId: '$assets', url: folder.url };
      if (this.targetContext) {
        await this.writeCoordination('page:' + pageFingerprint(folder.url.toLowerCase()), this.coordinationOwner(claim));
      } else {
        await this.writeFile(this.libraryUrl + '/page-ownership-' + pageFingerprint(folder.url.toLowerCase()) + '.json',
          claim, '', solution.id, 'PageOwnership');
      }
    }
    await this.ensurePageFolder(folder.url, folder.url.slice(0, folder.url.lastIndexOf('/')));
  }

  private async deployAssetFiles(solution: SolutionDefinition, documents: SolutionDocument[]): Promise<void> {
    if (documents.length) { await this.ensureSolutionAssetFolder(solution); }
    for (const document of documents) {
      const bytes = await this.documentContent(solution.id, document);
      const url = pageAssetTarget(solution, document, this.webUrl);
      const parent = url.slice(0, url.lastIndexOf('/'));
      const files = await this.collection<{ Name: string }>("/web/getFolderByServerRelativeUrl('" + odata(parent) + "')/files?$select=Name");
      if (files.some(file => file.Name === url.slice(url.lastIndexOf('/') + 1))) {
        if (sha256(await this.pageFileBytes(url, document.size)) !== document.sha256) { throw new Error('Existing page asset content does not match its immutable filename: ' + url); }
      } else {
        const response = await this.client.post(this.webUrl + '/_api/web/getFolderByServerRelativeUrl(\'' + odata(parent) +
          "')/files/add(url='" + odata(url.slice(url.lastIndexOf('/') + 1)) + "',overwrite=false)", SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/json;odata=verbose', 'OData-Version': '', 'Content-Type': 'application/octet-stream' }, body: bytes.buffer
        });
        if (!response.ok) { throw new Error('SharePoint ' + response.status + ' writing page asset ' + url + ': ' + (await response.text()).slice(0, 500)); }
        if (sha256(await this.pageFileBytes(url, document.size)) !== document.sha256) { throw new Error('Page asset verification failed: ' + url); }
      }
    }
  }

  private async executePage(solution: SolutionDefinition, destination: PageDestination): Promise<string[]> {
    const page = solution.pages.filter(value => value.id === destination.id)[0];
    const setup = destination.action === 'Complete Modern Setup';
    if (setup) {
      const reviewed = await this.pageSetupState(solution, page, destination.url);
      if (reviewed.blockers.length || reviewed.etag !== destination.etag || reviewed.fingerprint !== destination.setupFingerprint) {
        throw new Error('The reviewed blank page changed or safe modern setup could not be verified.');
      }
    }
    if (page.create) { await this.ensureSolutionPageFolder(solution); }
    if (page.snapshot) { await this.deployPageAssets(solution, page); } else if (!page.create) {
      throw new Error('Only a planned solution page can be created without a captured snapshot.');
    }
    const url = destination.url;
    const claim = await this.pageClaim(url);
    if (destination.reuseReservation && !ownsPageClaim(claim, solution.id, page.id, url)) {
      throw new Error('The reviewed page ownership reservation changed before creation.');
    }
    if (!claim) {
      if (this.targetContext) {
        await this.writeCoordination('page:' + pageFingerprint(url.toLowerCase()), this.coordinationOwner({ solutionId: solution.id, pageId: page.id, url }));
      } else {
        await this.writeFile(this.libraryUrl + '/page-ownership-' + pageFingerprint(url.toLowerCase()) + '.json',
          { solutionId: solution.id, pageId: page.id, url }, '', solution.id, 'PageOwnership', solution.releaseId);
      }
    } else if (!ownsPageClaim(claim, solution.id, page.id, url)) { throw new Error('Page ownership changed after review.'); }
    if (destination.action === 'Repair Assets') { return []; }
    const file = filePath(url);
    if (!destination.exists) {
      await this.ensurePageFolder(url.slice(0, url.lastIndexOf('/')), this.pagesRoot());
      const libraries = await this.lists();
      const library = libraries.filter(value => value.BaseTemplate === 119 &&
        value.RootFolder.ServerRelativeUrl.toLowerCase() === this.pagesRoot().toLowerCase())[0];
      if (!library || (await this.collection<{ Id: number }>("/web/lists(guid'" + byId(library.Id) + "')/items?$select=Id&$filter=FileRef eq '" + odata(url) + "'")).length) {
        throw new Error('The target page appeared or SitePages could not be verified before template creation: ' + url);
      }
      await this.request("/web/getFolderByServerRelativeUrl('" + odata(this.pagesRoot()) + "')/files/AddTemplateFile(urlOfFile='" + odata(url) + "',templateFileType=" + clientSidePageTemplateType + ')', 'POST');
    }
    const fields = await this.collection<FieldRow>(file + '/listItemAllFields/ParentList/fields');
    const before = await this.readPageItem(url, fields);
    if (destination.exists && !setup) { this.verifyModernPage(before, url); }
    if (destination.native) { await this.verifyNativePage(before, destination.native, url); }
    if (destination.exists && before.__metadata.etag !== destination.etag) { throw new Error('Destination page changed after review: ' + url); }
    const checkout = await this.request<{ CheckOutType: number; CheckedOutByUser?: { Id: number } }>(
      file + '?$select=CheckOutType,CheckedOutByUser/Id&$expand=CheckedOutByUser');
    if (checkout.CheckOutType === 2) { await this.request(file + '/CheckOut()', 'POST'); } else if (destination.exists && !setup) {
      throw new Error('Destination page acquired a checkout after review: ' + url);
    } else {
      const currentUser = await this.request<{ Id: number }>('/web/currentuser?$select=Id');
      if (!checkout.CheckedOutByUser || checkout.CheckedOutByUser.Id !== currentUser.Id || typeof currentUser.Id !== 'number' || currentUser.Id <= 0) {
        throw new Error('Cannot verify ownership of the new page checkout: ' + url);
      }
    }
    const checkedOut = await this.readPageItem(url, fields);
    if (setup) {
      const fresh = await this.pageSetupState(solution, page, url);
      if (fresh.blockers.length || fresh.fingerprint !== destination.setupFingerprint) { throw new Error('Page content changed before completing modern setup.'); }
    }
    if (destination.native) { await this.verifyNativePage(checkedOut, destination.native, url); }
    if (this.pageContentFingerprint(before, destination.values) !== this.pageContentFingerprint(checkedOut, destination.values)) {
      throw new Error('Destination page content changed while acquiring its checkout: ' + url);
    }
    await this.request(file + '/listItemAllFields', 'MERGE', JSON.stringify({
      __metadata: { type: checkedOut.__metadata.type }, ...destination.values
    }), checkedOut.__metadata.etag);
    const written = await this.readPageItem(url, fields);
    this.verifyModernPage(written, url);
    if (setup && this.pageContentFingerprint(checkedOut, this.pageSetupContent(checkedOut)) !==
      this.pageContentFingerprint(written, this.pageSetupContent(checkedOut))) {
      throw new Error('Page content changed while completing modern setup. Inspect the retained checkout; it was not checked in.');
    }
    if (destination.native) { await this.verifyNativePage(written, destination.native, url); }
    const warnings: string[] = [];
    const mismatches = Object.keys(destination.values).filter(name => {
      const field = { [name]: destination.values[name] };
      return this.pageContentFingerprint(written, field) !== this.pageContentFingerprint(destination.values, field);
    });
    const blankAuthoringPage = page.create && !page.snapshot && !destination.exists &&
      destination.values.CanvasContent1 === '' && destination.values.LayoutWebpartsContent === '';
    const emptyDescription = written.Description === undefined || written.Description === '' || typeof written.Description === 'object' && !written.Description;
    if (blankAuthoringPage && emptyDescription && mismatches.indexOf('Description') >= 0) {
      mismatches.splice(mismatches.indexOf('Description'), 1);
      warnings.push(url + ': SharePoint left the optional Description empty. The page description is retained in the solution; no replacement column was created.');
    }
    if (mismatches.length) {
      throw new Error('Page content verification failed before check-in: ' + url + ' (fields: ' + mismatches.join(', ') + ').');
    }
    await this.request(file + "/CheckIn(comment='Solution%20Infrastructure%20draft',checkintype=0)", 'POST');
    const state = await this.request<{ Level: number }>(file + '?$select=Level');
    if (state.Level !== 2) { throw new Error('Page was not saved as a minor draft. Inspect its version and publishing policies: ' + url); }
    this.verifyModernPage(await this.readPageItem(url, fields), url);
    return warnings;
  }

  public async deployPages(stored: StoredSolution, approved: PageDeploymentPlan, allowUpdates: boolean, confirmation: string,
    onProgress: (report: RunReport) => void): Promise<RunReport> {
    if (!solutionNameMatches(confirmation, approved.solution.name) || approved.target !== this.webUrl || approved.solution.id !== stored.definition.id ||
        approved.solution.releaseId !== stored.currentRelease) { throw new Error('Page execution requires the reviewed release, target and exact solution name.'); }
    const current = await this.reviewPages(stored);
    if (current.fingerprint !== approved.fingerprint || current.blockers.length) { throw new Error('Page dependencies, release or destination changed. Review pages again and resolve every blocker.'); }
    if (!allowUpdates && current.pages.some(page => page.action === 'Update')) { throw new Error('Updating existing pages requires explicit review and approval.'); }
    const token = newId();
    await this.acquire(stored, token);
    const report: RunReport = {
      ...this.runMetadata(stored, 'snapshot', 'Pages'),
      id: token, solutionId: stored.definition.id, releaseId: current.solution.releaseId, target: this.webUrl,
      started: new Date().toISOString(), finished: '', status: 'Running', error: '',
      operations: current.pages.filter(page => page.action !== 'Unchanged').map(page => ({
        key: 'page:' + page.id, label: page.action + ' draft page ' + page.url + ' and its assets', status: 'Pending', error: ''
      }))
    };
    let etag = '';
    let runId = 0;
    const persist = async (): Promise<void> => {
      etag = await this.writeFile(this.reportUrl(token), report, etag, report.solutionId, 'Run', report.releaseId);
      if (runId) { await this.centralRequest(listPath(this.prefix + 'Runs') + '/items(' + runId + ')', 'MERGE',
        JSON.stringify({ __metadata: { type: this.runsType }, Status: report.status }), '*'); }
      onProgress(clone(report));
    };
    try {
      const locked = await this.reviewPages(stored);
      if (locked.fingerprint !== current.fingerprint || locked.blockers.length) { throw new Error('Page preflight changed while acquiring the solution lock.'); }
      const run = await this.centralRequest<{ Id: number }>(listPath(this.prefix + 'Runs') + '/items', 'POST', JSON.stringify({
        __metadata: { type: this.runsType }, Title: token, SolutionId: report.solutionId, ReleaseId: report.releaseId,
        Status: 'Running', TargetWeb: this.webUrl, ReportUrl: this.reportUrl(token)
      }));
      runId = run.Id;
      await persist();
      for (const operation of report.operations) {
        await this.lockedRow(stored.rowId, token);
        const fresh = await this.validatePages(current.solution, stored.bindings);
        const destination = current.pages.filter(page => operation.key === 'page:' + page.id)[0];
        const actual = fresh.pages.filter(page => page.id === destination.id)[0];
        if (fresh.blockers.length || !actual || actual.etag !== destination.etag || actual.exists !== destination.exists) {
          throw new Error('Page dependencies or destination changed before execution. Review again: ' + destination.url);
        }
        operation.status = 'Executing'; await persist();
        await this.executePage(current.solution, destination);
        operation.status = 'Succeeded'; await persist();
      }
      report.status = 'Succeeded'; report.finished = new Date().toISOString();
      await persist(); await this.releaseLock(stored.rowId, token);
      return report;
    } catch (error) {
      report.status = 'Failed'; report.error = message(error); report.finished = new Date().toISOString();
      const operation = report.operations.filter(value => value.status === 'Executing')[0];
      if (operation) { operation.status = 'Uncertain'; operation.error = report.error; }
      console.error('[SolutionInfrastructure] Page run failed; execution lock and any page checkout are retained for inspection.', error);
      try { await persist(); } catch (journalError) {
        console.error('[SolutionInfrastructure] Failed to save page failure journal.', journalError);
        report.error += ' Failure journal could not be saved: ' + message(journalError); onProgress(clone(report));
      }
      throw new Error(report.error + ' Run lock retained: ' + token);
    }
  }
}

export function differences(before: Object, after: Object, path: string = ''): Difference[] {
  if (equal(before, after)) { return []; }
  if (!before || !after || typeof before !== 'object' || typeof after !== 'object') {
    return [{ path: path || '(root)', before: JSON.stringify(before), after: JSON.stringify(after) }];
  }
  const left = before as { [key: string]: Object };
  const right = after as { [key: string]: Object };
  const names = Object.keys(left).concat(Object.keys(right).filter(key => !Object.prototype.hasOwnProperty.call(left, key)));
  let result: Difference[] = [];
  names.forEach(key => result = result.concat(differences(left[key], right[key], path ? path + '.' + key : key)));
  return result;
}

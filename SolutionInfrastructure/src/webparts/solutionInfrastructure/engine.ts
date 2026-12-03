import { SolutionSecurityDefinition, validateSolutionSecurity } from './solutionSecurity';
import { PowerPlatformArtifact, validatePowerPlatform } from './powerPlatform';

export type FieldType = 'Text' | 'Note' | 'Number' | 'Currency' | 'DateTime' | 'Boolean' | 'Choice' | 'MultiChoice' | 'User' | 'URL' | 'Lookup';
export type DateTimeFormat = 'dateOnly' | 'dateTime';
export type UserSelectionMode = 'peopleOnly' | 'peopleAndGroups';
export type NoteTextMode = 'plainText' | 'richText' | 'enhancedRichText';

export interface ManagementMetadata {
  intent: 'managed' | 'unmanaged';
}

export interface FieldDefinition {
  id: string;
  internalName: string;
  title: string;
  description?: string;
  type: FieldType;
  required: boolean;
  indexed: boolean;
  enforceUniqueValues?: boolean;
  dateTimeFormat?: DateTimeFormat;
  userSelectionMode?: UserSelectionMode;
  noteTextMode?: NoteTextMode;
  choices: string[];
  defaultValue: string;
  lookupResourceId: string;
  lookupField: string;
}

export interface ManagedColumn {
  field: FieldDefinition;
  appliesTo: 'list' | 'library' | 'both';
  source: 'local' | 'site';
  site?: { webUrl: string; fieldId: string };
  retired?: boolean;
}
export interface ManagedColumnPolicy { formatVersion: number; revision: number; columns: ManagedColumn[]; }
export function isManagedColumnId(value: string): boolean { return /^policy_[a-f0-9]{32}$/.test(value); }

export interface BuiltInColumnOverride {
  internalName: 'Title';
  title?: string;
  description?: string;
}

export interface ViewDefinition {
  id: string;
  title: string;
  fields: string[];
  rowLimit: number;
  query: string;
}

export function validateViewCaml(view: ViewDefinition): void {
  const document = new DOMParser().parseFromString('<Query>' + view.query + '</Query>', 'text/xml');
  if (document.getElementsByTagName('parsererror').length || /<!|<\?/.test(view.query)) { throw new Error('Invalid CAML in view ' + view.title); }
  const allowed = ['Query', 'Where', 'OrderBy', 'GroupBy', 'FieldRef', 'Value', 'Values', 'And', 'Or', 'Eq', 'Neq', 'Gt', 'Geq', 'Lt', 'Leq', 'Contains', 'BeginsWith', 'IsNull', 'IsNotNull', 'In', 'Today', 'Now', 'UserID', 'Membership', 'Includes', 'NotIncludes', 'DateRangesOverlap'];
  const elements = document.getElementsByTagName('*');
  for (let index = 0; index < elements.length; index++) {
    if (allowed.indexOf(elements[index].tagName) < 0) { throw new Error('Unsupported CAML element in view ' + view.title + ': ' + elements[index].tagName); }
  }
}

export interface ResourceDefinition {
  includeData?: boolean;
  preserveMetadata?: boolean;
  contentSource?: ResourceContentSource;
  itemPrivacy?: { read: 'all' | 'own'; write: 'all' | 'own' | 'none' };
  management?: ManagementMetadata;
  id: string;
  kind: 'list' | 'library';
  name: string;
  url: string;
  titleOverride?: string;
  description: string;
  versioning: boolean;
  fields: FieldDefinition[];
  builtInOverrides?: BuiltInColumnOverride[];
  views: ViewDefinition[];
}
export interface ResourceContentSource {
  webUrl: string; siteId: string; webId: string; listId: string;
  fields: { [logicalId: string]: ManagedObject };
}

export interface PageRegistration {
  management?: ManagementMetadata;
  id: string;
  title: string;
  serverRelativeUrl: string;
  componentIds: string[];
  canvas: string;
  sourceWeb: string;
  snapshot?: PageSnapshot;
  description?: string;
  create?: boolean;
  capturedAt?: string;
}

export interface PageAsset { sourceUrl: string; documentId: string; }
export interface CapturedPageControl { id: string; title: string; version: string; instanceIds: string[]; }
export interface PageSourceResource { resourceId: string; listId: string; url: string; views: { [id: string]: string }; }
export interface PageSnapshot {
  version: number;
  controls?: CapturedPageControl[];
  layout: string;
  metadata: { [name: string]: string | number | boolean | { Url: string; Description: string } };
  fieldTypes: { [name: string]: string };
  archive: string;
  sourceWebId: string;
  sourceSiteId: string;
  resources: PageSourceResource[];
  assets: PageAsset[];
  issues: string[];
}

export interface SolutionDefinition {
  powerPlatform?: PowerPlatformArtifact[];
  management?: ManagementMetadata;
  formatVersion: number;
  id: string;
  name: string;
  abbreviation: string;
  naming: 'prefix' | 'suffix';
  description: string;
  owner: string;
  lifecycle: 'Draft' | 'Test' | 'Production' | 'Retired';
  releaseId: string;
  notes: string;
  security?: SolutionSecurityDefinition;
  releaseLabel?: string;
  releaseNotes?: string;
  resources: ResourceDefinition[];
  columnReplacements?: ColumnReplacement[];
  columnRecreations?: ColumnRecreation[];
  pages: PageRegistration[];
  prerequisites: string[];
  documents?: SolutionDocument[];
  dataSets?: DataSetDefinition[];
  pageFolder?: string;
  pageFolderLocked?: boolean;
}

export type DeploymentEnvironment = 'Dev' | 'Test' | 'Production';
export type DataValue = string | number | boolean | string[] | { url: string; description: string };
export interface DataRowFile { path: string; mode: 'create' | 'metadata'; documentId?: string; }
export interface DataRow { id: string; values: { [fieldId: string]: DataValue }; file?: DataRowFile; }
export interface DataSetDefinition {
  id: string; name: string; resourceId: string; purpose: 'reference' | 'sample';
  environments: DeploymentEnvironment[]; keyFieldId: string; lookupDataSets: { [fieldId: string]: string }; rows: DataRow[];
}
export const deploymentEnvironments: DeploymentEnvironment[] = ['Dev', 'Test', 'Production'];
export function validateLibraryDataPath(path: string): void {
  assert(typeof path === 'string' && path.length > 0 && path.length <= 300 && path.split('/').every(part =>
    !!part && part.length <= 128 && part === part.trim() && !/[\\:*?"<>|%#\u0000-\u001f\u007f]/.test(part) &&
    !/^[.]|[.]$/.test(part) && !/^(_vti_|forms$)/i.test(part)), 'Use a safe library-relative filename/path (128 characters per segment, 300 total); absolute paths and traversal are not supported.');
}
export function dataKey(value: DataValue): string {
  assert(typeof value === 'string' && !!value.trim() && value === value.trim() ||
    typeof value === 'number' && isFinite(value) && Math.floor(value) === value && Math.abs(value) <= 9007199254740991, 'Data keys must be nonempty trimmed text or safe integers.');
  return typeof value === 'string' ? 'text:' + value.toLowerCase() : 'number:' + value;
}
export function dataFields(resource: ResourceDefinition): FieldDefinition[] {
  const title: FieldDefinition = {
    id: '$title', internalName: 'Title', title: (resource.builtInOverrides || [])[0] && resource.builtInOverrides[0].title || 'Title',
    type: 'Text', required: false, indexed: false, choices: [], defaultValue: '', lookupResourceId: '', lookupField: ''
  };
  return [title].concat(resource.fields);
}
export function validateDataSets(solution: SolutionDefinition): void {
  validateAt('Data', () => validateSolutionDataSets(solution));
}

function validateSolutionDataSets(solution: SolutionDefinition): void {
  if (solution.dataSets === undefined) { return; }
  assert(Array.isArray(solution.dataSets) && solution.dataSets.length <= 50, 'A solution supports at most 50 datasets.');
  unique(solution.dataSets.map(value => value.id), 'Dataset IDs');
  unique(solution.dataSets.map(value => value.name), 'Dataset names');
  assert(solution.dataSets.reduce((total, value) => total + (Array.isArray(value.rows) ? value.rows.length : 0), 0) <= 5000, 'A solution supports at most 5,000 packaged rows.');
  solution.dataSets.forEach((dataset, datasetIndex) => validateAt('Data > Dataset ' + validationLabel(dataset && dataset.name, '#' + (datasetIndex + 1)), () => {
    keys(dataset, ['id', 'name', 'resourceId', 'purpose', 'environments', 'keyFieldId', 'lookupDataSets', 'rows'], 'Dataset');
    id(dataset.id, 'Dataset ID'); text(dataset.name, 'Dataset name', 100, true);
    const resource = solution.resources.filter(value => value.id === dataset.resourceId)[0];
    assert(!!resource && (resource.kind === 'list' || resource.kind === 'library'), 'Datasets must target a solution list or document library.');
    assert(dataset.purpose === 'reference' || dataset.purpose === 'sample', 'Dataset purpose must be reference or sample.');
    assert(Array.isArray(dataset.environments) && dataset.environments.length > 0 &&
      dataset.environments.every(value => deploymentEnvironments.indexOf(value) >= 0), 'Select at least one valid dataset environment.');
    unique(dataset.environments, 'Dataset environments');
    const keyField = resource.fields.filter(field => field.id === dataset.keyFieldId)[0];
    assert(!!keyField && ['Text', 'Choice', 'Number'].indexOf(keyField.type) >= 0 && keyField.enforceUniqueValues === true,
      'Dataset ' + dataset.name + ' needs a Text, Choice or Number key column with Enforce Unique Values enabled.');
    assert(!solution.dataSets.some(other => other.resourceId === dataset.resourceId && other.keyFieldId !== dataset.keyFieldId),
      'All datasets for the same list must use the same matching key column.');
    keys(dataset.lookupDataSets, resource.fields.filter(field => field.type === 'Lookup').map(field => field.id), 'Dataset lookup mappings');
    Object.keys(dataset.lookupDataSets).forEach(fieldId => validateAt('Data > List ' + validationLabel(resource.name, resource.id) +
      ' > Dataset ' + validationLabel(dataset.name, dataset.id) + ' > Lookup Column ' + validationLabel(fieldId, 'Unknown'), () => {
      const field = resource.fields.filter(value => value.id === fieldId)[0];
      const target = solution.dataSets.filter(value => value.id === dataset.lookupDataSets[fieldId])[0];
      assert(!!target && target.resourceId === field.lookupResourceId && target.id !== dataset.id, 'Lookup datasets must reference the correct solution list and cannot reference themselves.');
      assert(dataset.environments.every(environment => target.environments.indexOf(environment) >= 0), 'Lookup datasets must include every environment used by their dependent dataset.');
    }));
    assert(Array.isArray(dataset.rows) && dataset.rows.length <= 1000, 'Each dataset supports at most 1,000 rows.');
    unique(dataset.rows.map(row => row.id), 'Dataset row IDs');
    const fields = dataFields(resource);
    dataset.rows.forEach((row, rowIndex) => validateAt('Data > List ' + validationLabel(resource.name, resource.id) +
      ' > Dataset ' + validationLabel(dataset.name, dataset.id) + ' > Row ' + (rowIndex + 1) + ' (' + validationLabel(row && row.id, 'Unknown ID') + ')', () => {
      keys(row, ['id', 'values', 'file'], 'Dataset row'); id(row.id, 'Dataset row ID');
      if (resource.kind === 'library') {
        assert(!!row.file, 'Library rows require a reviewed file or Metadata Only mapping.');
        keys(row.file, ['path', 'mode', 'documentId'], 'Library row file');
        validateLibraryDataPath(row.file.path);
        assert(row.file.mode === 'create' || row.file.mode === 'metadata', 'Choose Create Missing or Metadata Only for each library row.');
        if (row.file.mode === 'create') {
          const document = (solution.documents || []).filter(value => value.id === row.file.documentId)[0];
          assert(!!document && document.sample === true && !document.asset &&
            documentExtension(document.name) === documentExtension(row.file.path), 'Library sample files must reference pinned sample content of the same type.');
        } else { assert(row.file.documentId === undefined, 'Metadata Only rows cannot reference replacement file content.'); }
      } else { assert(row.file === undefined, 'List rows cannot contain document files.'); }
      keys(row.values, fields.map(field => field.id), 'Dataset row values');
      dataKey(row.values[dataset.keyFieldId]);
      Object.keys(row.values).forEach(fieldId => {
        const field = fields.filter(candidate => candidate.id === fieldId)[0];
        validateAt('Data > List ' + validationLabel(resource.name, resource.id) + ' > Dataset ' + validationLabel(dataset.name, dataset.id) +
          ' > Row ' + (rowIndex + 1) + ' > Column ' + validationLabel(field.title, field.internalName) + ' (' + field.internalName + ')', () => {
        const value = row.values[fieldId];
        assert(field.type !== 'User', 'User/group values are site-local and are not supported in portable datasets.');
        if (typeof value === 'object' && !value) {
          assert(!field.required && field.id !== dataset.keyFieldId, 'Required/key data values cannot be cleared.');
          assert(field.type !== 'Boolean', 'Boolean values must be true or false; omit a value to preserve it.'); return;
        }
        if (['Text', 'Note', 'Choice', 'DateTime'].indexOf(field.type) >= 0) {
          text(value as string, 'Data ' + field.title, field.type === 'Note' ? 100000 : field.type === 'DateTime' ? 50 : 255, field.required);
          if (field.type === 'Choice' && value !== '') { assert(field.choices.indexOf(value as string) >= 0, 'Unknown choice for ' + field.title); }
          if (field.type === 'DateTime') { assert(isFinite(Date.parse(value as string)) && /^\d{4}-\d\d-\d\dT.*(?:Z|[+-]\d\d:\d\d)$/.test(value as string), 'Data dates require ISO timestamps with an explicit UTC offset.'); }
        } else if (field.type === 'Number' || field.type === 'Currency') {
          assert(typeof value === 'number' && isFinite(value), 'Data ' + field.title + ' must be a finite number.');
        } else if (field.type === 'Boolean') { assert(typeof value === 'boolean', 'Data ' + field.title + ' must be true or false.'); } else if (field.type === 'MultiChoice') {
          assert(Array.isArray(value) && value.length <= 100 && value.every(choice => typeof choice === 'string' && field.choices.indexOf(choice) >= 0), 'Invalid multichoice data for ' + field.title);
          assert(!field.required || (value as string[]).length > 0, 'Required multichoice data cannot be empty.');
          unique(value as string[], 'Data choices');
        } else if (field.type === 'URL') {
          keys(value as Object, ['url', 'description'], 'Data URL');
          const link = value as { url: string; description: string };
          text(link.url, 'Data URL', 2000, true); text(link.description, 'Data URL description', 255);
          assert(/^(?:https?:\/\/|\/(?!\/))/i.test(link.url), 'Data URLs require HTTP(S) or server-relative paths.');
        } else if (field.type === 'Lookup') {
          const target = solution.dataSets.filter(candidate => candidate.id === dataset.lookupDataSets[field.id])[0];
          assert(!!target && target.rows.some(candidate => dataKey(candidate.values[target.keyFieldId]) === dataKey(value)), 'Lookup data must match a packaged key in its configured lookup dataset.');
        }
        });
      });
    }));
    unique(dataset.rows.map(row => dataKey(row.values[dataset.keyFieldId])), 'Dataset matching keys');
    if (resource.kind === 'library') { unique(dataset.rows.map(row => row.file.path.toLowerCase()), 'Library destination paths'); }
    solution.dataSets.filter(other => other.id !== dataset.id && other.resourceId === dataset.resourceId &&
      other.environments.some(environment => dataset.environments.indexOf(environment) >= 0)).forEach(other => {
        assert(!dataset.rows.some(row => other.rows.some(candidate => dataKey(candidate.values[other.keyFieldId]) === dataKey(row.values[dataset.keyFieldId]))),
          'Datasets for the same list cannot declare the same key in overlapping environments.');
        if (resource.kind === 'library') {
          assert(!dataset.rows.some(row => other.rows.some(candidate => candidate.file && candidate.file.path.toLowerCase() === row.file.path.toLowerCase())),
            'Library datasets cannot declare the same destination path in overlapping environments.');
        }
      });
  }));
  const visited: string[] = []; const active: string[] = [];
  const visit = (dataset: DataSetDefinition): void => {
    if (visited.indexOf(dataset.id) >= 0) { return; }
    assert(active.indexOf(dataset.id) < 0, 'Dataset lookup dependencies contain a cycle.');
    active.push(dataset.id);
    Object.keys(dataset.lookupDataSets).forEach(key => visit(solution.dataSets.filter(value => value.id === dataset.lookupDataSets[key])[0]));
    active.pop(); visited.push(dataset.id);
  };
  solution.dataSets.forEach(visit);
}

export interface SolutionDocument {
  sample?: boolean;
  asset?: boolean;
  assetFileName?: string;
  sourceUrl?: string;
  id: string;
  name: string;
  category: string;
  description: string;
  contentId: string;
  revision: number;
  uploaded: string;
  size: number;
  sha256: string;
}

export const documentExtensions: string[] = ['docx', 'xlsx', 'pptx', 'pdf', 'txt', 'png', 'jpg', 'jpeg'];
export const assetExtensions: string[] = documentExtensions.concat(['gif', 'webp', 'svg', 'ico', 'html', 'htm', 'css', 'json', 'xml']);
export const maxDocumentBytes: number = 20000000;
export const maxDocumentTotalBytes: number = 100000000;
export const maxDocuments: number = 50;

export function documentExtension(name: string): string {
  return name.slice(name.lastIndexOf('.') + 1).toLowerCase();
}
export function readableAssetFileName(document: { name: string; sha256: string }): string {
  const stem = document.name.slice(0, document.name.lastIndexOf('.')).replace(/[^A-Za-z0-9_-]+/g, '-')
    .replace(/^[-_]+|[-_]+$/g, '').slice(0, 40).replace(/[-_]+$/g, '') || 'Asset';
  return stem + '-' + document.sha256 + '.' + documentExtension(document.name);
}

export function validateDocument(document: SolutionDocument): void {
  validateAt('Documents > Document ' + validationLabel(document && document.name, 'Unnamed'), () => validateSolutionDocument(document));
}

function validateSolutionDocument(document: SolutionDocument): void {
  keys(document, ['id', 'name', 'category', 'description', 'contentId', 'revision', 'uploaded', 'size', 'sha256', 'asset', 'sourceUrl', 'assetFileName', 'sample'], 'Document');
  assert(document.sample === undefined || document.sample === true && !document.asset, 'Sample data content cannot also be a solution asset.');
  assert(document.asset === undefined || typeof document.asset === 'boolean', 'Invalid asset designation.');
  assert(typeof document.id === 'string' && /^[a-f0-9]{32}$/.test(document.id), 'Document ID must be 32 lowercase hexadecimal characters.');
  assert(typeof document.contentId === 'string' && /^[a-f0-9]{32}$/.test(document.contentId), 'Document content ID must be 32 lowercase hexadecimal characters.');
  text(document.name, 'Document filename', 128, true);
  assert(document.name === document.name.trim() && !/[/\\:*?"<>|]/.test(document.name) &&
    (document.asset ? assetExtensions : documentExtensions).indexOf(documentExtension(document.name)) >= 0, 'Unsupported document or asset filename/type.');
  if (document.sourceUrl !== undefined) {
    text(document.sourceUrl, 'Asset source URL', 2000, true);
    assert(document.asset === true && /^(?:https?:\/\/|\/(?!\/))/i.test(document.sourceUrl), 'Asset source URLs require a designated asset and an HTTP(S) or server-relative path.');
    const source = new URL(document.sourceUrl, 'https://asset.invalid');
    assert(!source.username && !source.password && !source.search && !source.hash, 'Asset source URLs must not contain credentials, query strings or fragments.');
  }
  text(document.category, 'Document category', 100);
  text(document.description, 'Document description', 1000);
  assert(typeof document.revision === 'number' && Math.floor(document.revision) === document.revision && document.revision >= 1 && document.revision <= 1000000, 'Invalid document revision.');
  assert(typeof document.uploaded === 'string' && /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/.test(document.uploaded) &&
    isFinite(Date.parse(document.uploaded)) && new Date(document.uploaded).toISOString() === document.uploaded, 'Document upload timestamp must be ISO UTC text.');
  assert(typeof document.size === 'number' && Math.floor(document.size) === document.size && document.size >= 0 && document.size <= maxDocumentBytes, 'Documents must not exceed 20 MB.');
  assert(typeof document.sha256 === 'string' && /^[a-f0-9]{64}$/.test(document.sha256), 'Document SHA256 is required.');
  if (document.assetFileName !== undefined) {
    assert(document.asset === true && document.assetFileName === readableAssetFileName(document),
      'Asset filename must match its readable name, content hash and extension.');
  }
}

export function solutionAssets(solution: SolutionDefinition): SolutionDocument[] {
  return (solution.documents || []).filter(document => document.asset === true || document.category === 'Page Asset' ||
    solution.pages.some(page => !!page.snapshot && page.snapshot.assets.some(asset => asset.documentId === document.id)));
}

export interface ColumnValueMapping { source: string; value: string; clear?: boolean; }
export interface ColumnReplacement {
  resourceId: string; sourceFieldId: string; targetFieldId: string;
  mappings: ColumnValueMapping[]; dateOrder: 'auto' | 'mdy' | 'dmy'; timezone: 'local' | 'utc';
  overwrite?: boolean; reservation?: string;
}
export interface ColumnRecreation {
  resourceId: string; fieldId: string; sourceGuid: string; targetGuid: string;
  viewIds: string[]; allowDataLoss: boolean; reservation?: string; defaultContentTypeId?: string;
}
export function pendingColumnResolution(solution: SolutionDefinition): boolean {
  return !!((solution.columnReplacements || []).length || (solution.columnRecreations || []).length);
}
export interface ManagedObject { id: string; name: string; }
export interface Binding {
  resourceId: string;
  listId: string;
  url: string;
  fields: { [logicalId: string]: ManagedObject };
  views: { [logicalId: string]: ManagedObject };
}
export interface LiveField {
  siteColumnSource?: string;
  id: string;
  internalName: string;
  title: string;
  description?: string;
  type: string;
  required: boolean;
  indexed: boolean;
  enforceUniqueValues?: boolean;
  dateTimeFormat?: DateTimeFormat;
  userSelectionMode?: UserSelectionMode;
  noteTextMode?: NoteTextMode;
  choices: string[];
  defaultValue: string;
  lookupList: string;
  lookupField: string;
  protected: boolean;
  system?: boolean;
  metadataWritable?: boolean;
  references?: string[];
}
export interface LiveView {
  id: string;
  title: string;
  fields: string[];
  rowLimit: number;
  query: string;
  defaultView: boolean;
  references?: string[];
}
export interface LiveResource {
  itemPrivacy?: { read: 'all' | 'own'; write: 'all' | 'own' | 'none' };
  id: string;
  url: string;
  title: string;
  description: string;
  kind: string;
  versioning: boolean;
  itemCount: number;
  managerStorage?: boolean;
  fields: LiveField[];
  views: LiveView[];
}
export interface Operation {
  key: string;
  action: 'createManagedSiteField' | 'createResource' | 'updateResource' | 'updateBuiltInField' | 'createField' | 'registerField' | 'updateField' | 'deleteField' | 'createView' | 'updateView' | 'deleteView' | 'deleteResource';
  resourceId: string;
  objectId: string;
  label: string;
  destructive: boolean;
}
export interface Plan {
  managedColumns?: ManagedColumnPolicy;
  target: string;
  solution: SolutionDefinition;
  operations: Operation[];
  blockers: string[];
  warnings: string[];
  fingerprint: string;
  issues?: PlanIssue[];
}
export interface PlanIssue {
  key: string; resourceId: string; objectId: string; kind: 'resource' | 'field' | 'view' | 'builtIn' | 'global';
  code: string; label: string; message: string; itemCount?: number; actualField?: LiveField; actualId?: string;
}

export const fieldTypes: FieldType[] = ['Text', 'Note', 'Number', 'Currency', 'DateTime', 'Boolean', 'Choice', 'MultiChoice', 'User', 'URL', 'Lookup'];
export const titleFieldId: string = 'fa564e0f-0c70-4ab9-b863-0177e6ddd247';

export function supportsUniqueValues(type: string): boolean {
  return ['Text', 'Number', 'Currency', 'DateTime', 'Choice', 'User', 'Lookup'].indexOf(type) >= 0;
}

export function supportsTitleMetadata(field: LiveField): boolean {
  return !!field && typeof field.id === 'string' && field.id.toLowerCase() === titleFieldId && field.internalName === 'Title' &&
    field.type === 'Text' && field.metadataWritable === true;
}

export function newId(): string {
  const bytes = new Uint8Array(16);
  if (!window.crypto || !window.crypto.getRandomValues) { throw new Error('A secure browser context is required.'); }
  window.crypto.getRandomValues(bytes);
  return Array.prototype.map.call(bytes, (b: number) => ('0' + b.toString(16)).slice(-2)).join('');
}

export function blankSolution(): SolutionDefinition {
  return {
    formatVersion: 1, id: newId(), name: 'New solution', abbreviation: 'SOL', naming: 'prefix',
    description: '', owner: '', lifecycle: 'Draft', releaseId: '', notes: '',
    resources: [], pages: [], prerequisites: [], documents: []
  };
}

export function blankResource(): ResourceDefinition {
  return { id: newId(), kind: 'list', name: 'Requests', url: 'Lists/SOLRequests', description: '', versioning: true, fields: [], builtInOverrides: [], views: [] };
}

export function blankField(): FieldDefinition {
  return { id: newId(), internalName: suggestedFieldName('New field'), title: 'New field', description: '', type: 'Text', required: false, indexed: false, enforceUniqueValues: false,
    choices: [], defaultValue: '', lookupResourceId: '', lookupField: 'ID' };
}

export function resourceTitle(solution: SolutionDefinition, resource: Pick<ResourceDefinition, 'name' | 'titleOverride'>): string {
  if (resource.titleOverride !== undefined) { return resource.titleOverride; }
  return solution.naming === 'prefix' ? solution.abbreviation + ' ' + resource.name : resource.name + ' ' + solution.abbreviation;
}

export interface ResourceDataStructure {
  id: string; kind: 'list' | 'library'; title: string; url: string;
  fields: FieldDefinition[]; builtInOverrides: BuiltInColumnOverride[];
}
export function resourceDataStructures(solution: SolutionDefinition): { formatVersion: number; resources: ResourceDataStructure[] } {
  return {
    formatVersion: 1,
    resources: solution.resources.map(resource => ({
      id: resource.id, kind: resource.kind, title: resourceTitle(solution, resource), url: resource.url,
      fields: resource.fields.map(field => ({
        id: field.id, internalName: field.internalName, title: field.title, description: field.description,
        type: field.type, required: field.required, indexed: field.indexed, enforceUniqueValues: field.enforceUniqueValues,
        dateTimeFormat: field.dateTimeFormat, userSelectionMode: field.userSelectionMode, noteTextMode: field.noteTextMode,
        choices: field.choices.slice(), defaultValue: field.defaultValue,
        lookupResourceId: field.lookupResourceId, lookupField: field.lookupField
      })),
      builtInOverrides: (resource.builtInOverrides || []).map(field => ({
        internalName: field.internalName, title: field.title, description: field.description
      }))
    }))
  };
}

const protectedResourceUrls: string[] = ['sitepages', 'siteassets', 'style library', '_catalogs', 'documents'];

export function resourceExportDefinition(solution: SolutionDefinition, resource: ResourceDefinition): ResourceDefinition {
  validateResource(resource);
  const definition = clone(resource);
  const folder = definition.url.indexOf('Lists/') === 0 ? 'Lists/' : '';
  let name = definition.url.slice(folder.length);
  const marker = solution.abbreviation;
  if (marker && solution.naming === 'prefix' && name.slice(0, marker.length).toLowerCase() === marker.toLowerCase()) {
    name = name.slice(marker.length);
  } else if (marker && solution.naming === 'suffix' && name.slice(-marker.length).toLowerCase() === marker.toLowerCase()) {
    name = name.slice(0, -marker.length);
  }
  if (!/^[A-Za-z]/.test(name) || !folder && protectedResourceUrls.indexOf(name.toLowerCase()) >= 0) {
    name = definition.kind + '_' + name;
  }
  definition.url = folder + name.slice(0, 100);
  validateResource(definition);
  return definition;
}

export function resourceExportFileName(resource: ResourceDefinition): string {
  let name = resource.name.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '-').replace(/\s+/g, ' ')
    .replace(/^[. ]+|[. ]+$/g, '');
  if (!name) { name = resource.kind + '-definition'; }
  if (/^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(name)) { name = resource.kind + '-' + name; }
  return name.slice(0, 120).replace(/[\uD800-\uDBFF]$/, '').replace(/[. ]+$/g, '') + '.json';
}

export function suggestedResourceUrl(solution: SolutionDefinition, resource: Pick<ResourceDefinition, 'name' | 'titleOverride' | 'kind'>): string {
  return (resource.kind === 'list' ? 'Lists/' : '') + resourceTitle(solution, resource).replace(/\s+/g, '');
}

export function suggestedResourceCopyName(solution: SolutionDefinition, resource: ResourceDefinition, copyLabel: string): string {
  const candidate = clone(resource);
  delete candidate.titleOverride;
  let number = 1;
  do {
    const suffix = ' ' + copyLabel + (number === 1 ? '' : ' ' + number);
    candidate.name = resource.name.trim().slice(0, 100 - suffix.length).trim() + suffix;
    number++;
  } while (solution.resources.some(existing => resourceTitle(solution, existing).toLowerCase() === resourceTitle(solution, candidate).toLowerCase() ||
    existing.url.toLowerCase() === suggestedResourceUrl(solution, candidate).toLowerCase()));
  return candidate.name.trim();
}

export function copyResourceDefinition(solution: SolutionDefinition, source: ResourceDefinition, name: string, url: string): ResourceDefinition {
  validateResource(source);
  const copy = clone(source);
  delete copy.titleOverride;
  copy.management = { intent: 'managed' };
  copy.id = newId(); copy.name = name.trim(); copy.url = url.trim();
  copy.fields.forEach(field => {
    const sourceFieldId = field.id;
    field.id = newId();
    if (copy.contentSource && copy.contentSource.fields[sourceFieldId]) {
      copy.contentSource.fields[field.id] = copy.contentSource.fields[sourceFieldId];
      delete copy.contentSource.fields[sourceFieldId];
    }
    if (field.type === 'Lookup' && field.lookupResourceId === source.id) { field.lookupResourceId = copy.id; }
  });
  copy.views.forEach(view => { view.id = newId(); });
  validateResource(copy);
  validateAt(resourceLocation(copy), () => {
    assert(solution.resources.length < 50, 'Solutions support at most 50 resources.');
    assert(!solution.resources.some(existing => resourceTitle(solution, existing).toLowerCase() === resourceTitle(solution, copy).toLowerCase()),
      'A resource with that name already exists. Choose a different copy name.');
    assert(!solution.resources.some(existing => existing.url.toLowerCase() === copy.url.toLowerCase()),
      'A resource with that URL already exists. Choose a different copy URL.');
  });
  return copy;
}

export function fieldInternalNameIssue(name: string): 'format' | 'reserved' | '' {
  if (typeof name !== 'string' || !/^[A-Za-z][A-Za-z0-9_]{0,31}$/.test(name)) { return 'format'; }
  return ['id', 'guid', 'contenttype', 'contenttypeid', 'attachments', 'created', 'modified', 'author', 'editor',
    'fileref', 'fileleafref', 'fsobjtype', 'title'].indexOf(name.toLowerCase()) >= 0 ? 'reserved' : '';
}

export function suggestedFieldName(displayName: string, existingNames: string[] = []): string {
  let base = displayName.replace(/([a-z0-9])([A-Z])/g, '$1 $2').replace(/([A-Z])([A-Z][a-z])/g, '$1 $2')
    .replace(/[^A-Za-z0-9]+/g, ' ').trim().split(/\s+/).map((word, index) => {
      const lower = word.toLowerCase();
      return index ? lower.charAt(0).toUpperCase() + lower.slice(1) : lower;
    }).join('');
  if (!base) { base = 'column'; }
  if (!/^[A-Za-z]/.test(base) || fieldInternalNameIssue(base) === 'reserved') {
    base = 'column' + base.charAt(0).toUpperCase() + base.slice(1);
  }
  base = base.slice(0, 32);
  const used = existingNames.map(name => name.toLowerCase());
  let candidate = base;
  for (let suffix = 2; used.indexOf(candidate.toLowerCase()) >= 0; suffix++) {
    const tail = String(suffix);
    candidate = base.slice(0, 32 - tail.length) + tail;
  }
  return candidate;
}

export function followsSuggestedFieldName(displayName: string, internalName: string): boolean {
  const base = suggestedFieldName(displayName);
  if (internalName === base) { return true; }
  for (let index = 1; index < internalName.length; index++) {
    const tail = internalName.slice(index);
    if (/^[1-9][0-9]*$/.test(tail) && Number(tail) >= 2 && internalName === base.slice(0, 32 - tail.length) + tail) { return true; }
  }
  return false;
}

export function renameDraftFieldReferences(solution: SolutionDefinition, resource: ResourceDefinition, before: string, after: string): string {
  const queries: string[] = [];
  let referenced = resource.views.some(view => view.fields.indexOf(before) >= 0) ||
    solution.resources.some(value => value.fields.some(field =>
      field.type === 'Lookup' && field.lookupResourceId === resource.id && field.lookupField === before));
  for (const view of resource.views) {
    let query = view.query;
    if (query.trim()) {
      if (/<!|<\?/.test(query)) { return 'Fix unsupported CAML declarations in view "' + view.title + '" before renaming the column.'; }
      const document = new DOMParser().parseFromString('<Query>' + query + '</Query>', 'text/xml');
      if (document.getElementsByTagName('parsererror').length) {
        return 'Fix invalid CAML in view "' + view.title + '" before renaming the column.';
      }
      const references = document.getElementsByTagName('FieldRef');
      let changed = false;
      for (let index = 0; index < references.length; index++) {
        if (references[index].getAttribute('Name') === before) {
          references[index].setAttribute('Name', after); changed = true; referenced = true;
        }
      }
      if (changed) {
        const serializer = new XMLSerializer();
        query = '';
        for (let index = 0; index < document.documentElement.childNodes.length; index++) {
          query += serializer.serializeToString(document.documentElement.childNodes[index]);
        }
      }
    }
    queries.push(query);
  }
  if (referenced && resource.fields.filter(field => field.internalName.toLowerCase() === after.toLowerCase()).length > 1) {
    return 'Choose a unique internal name before renaming a column used by views or lookups. References were not changed.';
  }
  resource.views.forEach((view, index) => {
    view.fields = view.fields.map(name => name === before ? after : name);
    view.query = queries[index];
  });
  solution.resources.forEach(value => value.fields.forEach(field => {
    if (field.type === 'Lookup' && field.lookupResourceId === resource.id && field.lookupField === before) { field.lookupField = after; }
  }));
  return '';
}

function assert(condition: boolean, message: string): void {
  if (!condition) { throw new Error(message); }
}

function validateAt(location: string, action: () => void): void {
  try {
    action();
  } catch (error) {
    if (error.name === 'SolutionValidationError') { throw error; }
    const failure = new Error(location + ': ' + (error.message || String(error)));
    failure.name = 'SolutionValidationError';
    throw failure;
  }
}

function validationLabel(value: string, fallback: string): string {
  return typeof value === 'string' && value.trim() ? '"' + value.slice(0, 100) + '"' : fallback;
}

function resourceLocation(resource: ResourceDefinition): string {
  return 'Lists and Libraries > ' + (resource && resource.kind === 'library' ? 'Library ' : 'List ') +
    validationLabel(resource && resource.name, 'Unnamed');
}

function columnLocation(resource: ResourceDefinition, field: FieldDefinition, index: number): string {
  return resourceLocation(resource) + ' > Solution Columns > Column ' +
    validationLabel(field && field.title, validationLabel(field && field.internalName, '#' + (index + 1))) +
    (field && field.internalName ? ' (' + validationLabel(field.internalName, '') + ')' : '');
}

function keys(value: Object, allowed: string[], label: string): void {
  assert(!!value && typeof value === 'object' && !Array.isArray(value), label + ' must be an object.');
  Object.keys(value).forEach(key => assert(allowed.indexOf(key) >= 0, label + ': unsupported property "' + key + '".'));
}

export function validateManagementMetadata(value: ManagementMetadata): void {
  keys(value, ['intent'], 'Management metadata');
  assert(value.intent === 'managed' || value.intent === 'unmanaged', 'Management intent must be managed or unmanaged.');
}

function text(value: string, label: string, max: number, required: boolean = false): void {
  assert(typeof value === 'string' && value.length <= max && !/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value) && (!required || !!value.trim()), label + ' must be text without control characters (maximum ' + max + ' characters).');
}

function id(value: string, label: string): void {
  assert(typeof value === 'string' && /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,79}$/.test(value), label + ' must be a stable alphanumeric ID.');
  assert(!Object.prototype.hasOwnProperty.call(Object.prototype, value), label + ' cannot use a reserved object-property name.');
}

function unique(values: string[], label: string): void {
  const seen: string[] = [];
  values.forEach(value => {
    assert(typeof value === 'string', label + ' must contain text.');
    assert(seen.indexOf(value.toLowerCase()) < 0, label + ' contains duplicate "' + value + '".');
    seen.push(value.toLowerCase());
  });
}

export function validateResource(resource: ResourceDefinition): void {
  validateAt(resourceLocation(resource), () => validateResourceDefinition(resource));
}

function validateResourceDefinition(resource: ResourceDefinition): void {
  keys(resource, ['id', 'kind', 'name', 'url', 'titleOverride', 'description', 'versioning', 'fields', 'builtInOverrides', 'views', 'management', 'itemPrivacy', 'includeData', 'preserveMetadata', 'contentSource'], 'Resource');
  if (resource.includeData !== undefined) { assert(typeof resource.includeData === 'boolean', 'Include Data must be boolean.'); }
  if (resource.preserveMetadata !== undefined) { assert(typeof resource.preserveMetadata === 'boolean', 'Preserve Metadata must be boolean.'); }
  if (resource.contentSource !== undefined) {
    const source = resource.contentSource;
    keys(source, ['webUrl', 'siteId', 'webId', 'listId', 'fields'], 'Content source');
    text(source.webUrl, 'Content source web', 500, true);
    const url = new URL(source.webUrl);
    assert(/^https?:$/.test(url.protocol) && !url.search && !url.hash && !url.username && !url.password &&
      source.webUrl === url.href.replace(/\/$/, ''), 'Content source requires a canonical HTTP(S) web URL without credentials.');
    [source.siteId, source.webId, source.listId].forEach(value => assert(typeof value === 'string' &&
      /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value), 'Invalid content source identity.'));
    assert(!!source.fields && typeof source.fields === 'object' && !Array.isArray(source.fields) &&
      Object.keys(source.fields).length <= 100, 'Content source columns require a bounded identity mapping.');
    Object.keys(source.fields).forEach(fieldId => {
      id(fieldId, 'Content source logical column');
      const field = source.fields[fieldId];
      keys(field, ['id', 'name'], 'Content source column');
      assert(typeof field.id === 'string' && /^[a-f0-9-]{36}$/i.test(field.id) &&
        typeof field.name === 'string' && /^[A-Za-z_][A-Za-z0-9_]{0,255}$/.test(field.name), 'Invalid content source column identity/name.');
    });
  }
  assert(resource.includeData !== true || !!resource.contentSource, 'Acquire/recapture the resource at its content source before including data.');
  if (resource.itemPrivacy !== undefined) {
    keys(resource.itemPrivacy, ['read', 'write'], 'List item privacy');
    assert(resource.kind === 'list' && ['all', 'own'].indexOf(resource.itemPrivacy.read) >= 0 &&
      ['all', 'own', 'none'].indexOf(resource.itemPrivacy.write) >= 0, 'Item privacy requires a list and a supported read/write policy.');
  }
  if (resource.management !== undefined) { validateManagementMetadata(resource.management); }
  id(resource.id, 'Resource ID');
  assert(resource.kind === 'list' || resource.kind === 'library', 'Resource kind must be list or library.');
  text(resource.name, 'Resource name', 100, true);
  if (resource.titleOverride !== undefined) { text(resource.titleOverride, 'Existing display name', 255, true); }
  text(resource.description, 'Resource description', 1000);
  assert(typeof resource.url === 'string' && /^(Lists\/)?[A-Za-z][A-Za-z0-9_-]{0,99}$/.test(resource.url), 'Resource URL must be a site-relative name, optionally below Lists/.');
  assert(protectedResourceUrls.indexOf(resource.url.toLowerCase()) < 0, 'Use a dedicated solution URL, not a built-in library.');
  assert(typeof resource.versioning === 'boolean', 'Versioning must be boolean.');
  assert(Array.isArray(resource.fields) && resource.fields.length <= 100, 'Resources support at most 100 fields.');
  assert(Array.isArray(resource.views) && resource.views.length <= 30, 'Resources support at most 30 views.');
  if (resource.builtInOverrides !== undefined) {
    assert(Array.isArray(resource.builtInOverrides) && resource.builtInOverrides.length <= 1, 'Only the built-in Title column supports metadata overrides.');
    resource.builtInOverrides.forEach(field => validateAt(resourceLocation(resource) + ' > Built-In Columns > Column ' +
      validationLabel(field && field.internalName, 'Title'), () => {
      keys(field, ['internalName', 'title', 'description'], 'Built-in override');
      assert(field.internalName === 'Title', 'Only built-in Title metadata can be overridden.');
      assert(field.title !== undefined || field.description !== undefined, 'A built-in override needs a display name or description.');
      if (field.title !== undefined) { text(field.title, 'Built-in display name', 100, true); }
      if (field.description !== undefined) { text(field.description, 'Built-in description', 1000); }
    }));
  }
  resource.fields.forEach((field, index) => validateAt(columnLocation(resource, field, index), () => {
    keys(field, ['id', 'internalName', 'title', 'description', 'type', 'required', 'indexed', 'enforceUniqueValues',
      'dateTimeFormat', 'userSelectionMode', 'noteTextMode', 'choices', 'defaultValue', 'lookupResourceId', 'lookupField'], 'Field');
    id(field.id, 'Field ID');
    const nativeManagedName = isManagedColumnId(field.id) && typeof field.internalName === 'string' &&
      /^_[A-Za-z0-9_]{1,31}$/.test(field.internalName);
    assert(nativeManagedName || fieldInternalNameIssue(field.internalName) !== 'format', 'Field internal names must start with a letter and contain at most 32 letters, digits or underscores.');
    assert(fieldInternalNameIssue(field.internalName) !== 'reserved', 'Built-in field "' + field.internalName + '" cannot be managed.');
    text(field.title, 'Field title', 100, true);
    if (field.description !== undefined) { text(field.description, 'Field description', 1000); }
    assert(fieldTypes.indexOf(field.type) >= 0, 'Unsupported field type.');
    if (field.dateTimeFormat !== undefined) {
      assert(field.type === 'DateTime' && ['dateOnly', 'dateTime'].indexOf(field.dateTimeFormat) >= 0, 'Date format is only supported for DateTime columns: dateOnly or dateTime.');
    }
    if (field.userSelectionMode !== undefined) {
      assert(field.type === 'User' && ['peopleOnly', 'peopleAndGroups'].indexOf(field.userSelectionMode) >= 0, 'Person/group selection is only supported for User columns: peopleOnly or peopleAndGroups.');
    }
    if (field.noteTextMode !== undefined) {
      assert(field.type === 'Note' && ['plainText', 'richText', 'enhancedRichText'].indexOf(field.noteTextMode) >= 0, 'Text mode is only supported for Note columns: plainText, richText or enhancedRichText.');
    }
    assert(typeof field.required === 'boolean' && typeof field.indexed === 'boolean', 'Required and indexed must be boolean.');
    assert(!field.indexed || ['Note', 'MultiChoice', 'URL'].indexOf(field.type) < 0, 'This field type cannot be indexed.');
    if (field.enforceUniqueValues !== undefined) {
      assert(typeof field.enforceUniqueValues === 'boolean', 'Enforce unique values must be boolean.');
      assert(!field.enforceUniqueValues || supportsUniqueValues(field.type), 'This field type cannot enforce unique values.');
      assert(!field.enforceUniqueValues || field.indexed, 'Unique-value columns must be indexed.');
    }
    text(field.defaultValue, 'Default value', 255);
    text(field.lookupResourceId, 'Lookup resource ID', 80);
    text(field.lookupField, 'Lookup field', 32);
    assert(Array.isArray(field.choices) && field.choices.length <= 100, 'Choices must be an array of at most 100 strings.');
    field.choices.forEach(choice => text(choice, 'Choice', 255, true));
    unique(field.choices, 'Choices');
    if (field.type === 'Choice' || field.type === 'MultiChoice') {
      assert(field.choices.length > 0, 'Choice fields require choices.');
      assert(!field.defaultValue || field.choices.indexOf(field.defaultValue) >= 0, 'Default must be one of the choices.');
    } else { assert(field.choices.length === 0, 'Only Choice and MultiChoice fields may define choices.'); }
    if (field.type === 'Lookup') {
      id(field.lookupResourceId, 'Lookup resource ID');
      assert(/^[A-Za-z][A-Za-z0-9_]{0,31}$/.test(field.lookupField), 'Lookup display field is required.');
      assert(!field.defaultValue, 'Lookup defaults require environment-specific item IDs and are not portable.');
    } else { assert(!field.lookupResourceId, 'Only lookup fields may reference another resource.'); }
    if (field.type === 'User') { assert(!field.defaultValue, 'User defaults are not portable.'); }
    if (field.type === 'Number' || field.type === 'Currency') {
      assert(!field.defaultValue || (!!field.defaultValue.trim() && isFinite(Number(field.defaultValue))), 'Numeric defaults must be finite numbers.');
    }
    if (field.type === 'Boolean') { assert(!field.defaultValue || /^[01]$/.test(field.defaultValue), 'Boolean defaults must be 0 or 1.'); }
  }));
  unique(resource.fields.map(field => field.id), 'Field IDs');
  unique(resource.fields.map(field => field.internalName), 'Internal names');
  resource.views.forEach(view => validateViewDefinition(view, resource));
  unique(resource.views.map(view => view.id), 'View IDs');
  unique(resource.views.map(view => view.title), 'View titles');
}

export function validateViewDefinition(view: ViewDefinition, resource: ResourceDefinition): void {
  validateAt(resourceLocation(resource) + ' > Views > View ' + validationLabel(view && view.title, 'Unnamed'),
    () => validateResourceView(view, resource));
}

function validateResourceView(view: ViewDefinition, resource: ResourceDefinition): void {
    keys(view, ['id', 'title', 'fields', 'rowLimit', 'query'], 'View');
    id(view.id, 'View ID');
    text(view.title, 'View title', 100, true);
    assert(Array.isArray(view.fields) && view.fields.length > 0 && view.fields.length <= 50, 'Views need 1 to 50 fields.');
    unique(view.fields, 'View fields');
    const builtIn = ['ID', 'Title', 'Created', 'Modified', 'Author', 'Editor', 'LinkTitle', 'Edit'];
    if (resource.kind === 'library') { builtIn.push('FileLeafRef', 'LinkFilename', 'DocIcon'); }
    view.fields.forEach(name => assert(builtIn.indexOf(name) >= 0 || resource.fields.some(field => field.internalName === name), 'Unknown view field ' + name + '.'));
    assert(typeof view.rowLimit === 'number' && view.rowLimit >= 1 && view.rowLimit <= 500 && Math.floor(view.rowLimit) === view.rowLimit, 'View row limit must be 1 to 500.');
    text(view.query, 'View CAML', 10000);
    assert(!/<!|<\?/.test(view.query), 'CAML declarations and entities are not permitted.');

  unique(resource.views.filter(other => other.id !== view.id).map(other => other.title).concat([view.title]), 'View titles');
}

export function validateSolution(solution: SolutionDefinition): void {
  validateAt('Solution Settings', () => validateSolutionDefinition(solution));
}

function validateSolutionDefinition(solution: SolutionDefinition): void {
  keys(solution, ['formatVersion', 'id', 'name', 'abbreviation', 'naming', 'description', 'owner', 'lifecycle', 'releaseId', 'notes', 'security', 'releaseLabel', 'releaseNotes', 'resources', 'pages', 'prerequisites', 'documents', 'dataSets', 'pageFolder', 'pageFolderLocked', 'columnReplacements', 'columnRecreations', 'management', 'powerPlatform'], 'Solution');
  if (solution.management !== undefined) { validateManagementMetadata(solution.management); }
  if (solution.releaseLabel !== undefined) { text(solution.releaseLabel, 'Snapshot release label', 100); }
  if (solution.releaseNotes !== undefined) { text(solution.releaseNotes, 'Snapshot release notes', 16000); }
  assert(solution.formatVersion === 1, 'Unsupported schema format. This manager supports formatVersion 1.');
  id(solution.id, 'Solution ID');
  text(solution.name, 'Solution name', 100, true);
  assert(typeof solution.abbreviation === 'string' && /^[A-Za-z][A-Za-z0-9_-]{0,15}$/.test(solution.abbreviation), 'Abbreviation must be 1 to 16 letters, digits, underscores or hyphens.');
  if (solution.pageFolder !== undefined) {
    validateAt('Pages > Solution Folder', () => assert(typeof solution.pageFolder === 'string' &&
      /^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(solution.pageFolder) && solution.pageFolder.toLowerCase() !== 'forms',
      'Use 1 to 64 letters, digits, underscores or hyphens, starting with a letter; Forms is reserved.'));
  }
  if (solution.pageFolderLocked !== undefined) {
    assert(typeof solution.pageFolderLocked === 'boolean' && (!solution.pageFolderLocked || !!solution.pageFolder), 'Invalid solution page folder lock.');
  }
  assert(solution.naming === 'prefix' || solution.naming === 'suffix', 'Naming must be prefix or suffix.');
  text(solution.description, 'Description', 1000);
  text(solution.owner, 'Owner', 255);
  text(solution.notes, 'Change notes', 4000);
  text(solution.releaseId, 'Release ID', 80);
  if (solution.releaseId) { id(solution.releaseId, 'Release ID'); }
  assert(['Draft', 'Test', 'Production', 'Retired'].indexOf(solution.lifecycle) >= 0, 'Invalid lifecycle.');
  validateAt('Lists and Libraries', () => assert(Array.isArray(solution.resources) && solution.resources.length <= 50, 'Solutions support at most 50 resources.'));
  if (solution.powerPlatform !== undefined) {
    validateAt('Power Platform', () => validatePowerPlatform(solution.powerPlatform, solution.resources.map(resource => resource.id)));
  }
  if (solution.documents !== undefined) {
    validateAt('Documents', () => {
    assert(Array.isArray(solution.documents) && solution.documents.length <= maxDocuments, 'Solutions support at most 50 associated documents.');
    solution.documents.forEach(validateDocument);
    unique(solution.documents.map(document => document.id), 'Document IDs');
    unique(solution.documents.map(document => document.name), 'Document filenames');
    assert(solution.documents.reduce((total, document) => total + document.size, 0) <= maxDocumentTotalBytes, 'Total document content must not exceed 100 MB.');
    });
  }
  solution.resources.forEach(validateResource);
  if (solution.columnReplacements !== undefined) {
    assert(Array.isArray(solution.columnReplacements) && solution.columnReplacements.length <= 1, 'Complete the pending column replacement before starting another.');
    solution.columnReplacements.forEach(replacement => {
      keys(replacement, ['resourceId', 'sourceFieldId', 'targetFieldId', 'mappings', 'dateOrder', 'timezone', 'overwrite', 'reservation'], 'Column replacement');
      const resource = solution.resources.filter(value => value.id === replacement.resourceId)[0];
      assert(!!resource && replacement.sourceFieldId !== replacement.targetFieldId &&
        resource.fields.some(field => field.id === replacement.sourceFieldId) &&
        resource.fields.some(field => field.id === replacement.targetFieldId) && /^[a-f0-9]{32}$/.test(replacement.targetFieldId), 'Invalid replacement column identities.');
      assert(['auto', 'mdy', 'dmy'].indexOf(replacement.dateOrder) >= 0 && ['local', 'utc'].indexOf(replacement.timezone) >= 0, 'Invalid replacement date interpretation.');
      assert(replacement.overwrite === undefined || typeof replacement.overwrite === 'boolean', 'Invalid replacement overwrite approval.');
      assert(replacement.reservation === undefined || /^[a-f0-9]{32}$/.test(replacement.reservation), 'Invalid replacement reservation.');
      assert(Array.isArray(replacement.mappings), 'Replacement value mappings must be an array.');
      replacement.mappings.forEach(mapping => {
        keys(mapping, ['source', 'value', 'clear'], 'Replacement value mapping');
        text(mapping.source, 'Replacement source token', 200000, true); text(mapping.value, 'Replacement mapped value', 100000);
        assert(mapping.clear === undefined || typeof mapping.clear === 'boolean', 'Invalid replacement clear-value decision.');
      });
      assert(replacement.mappings.every((mapping, index) => !replacement.mappings.slice(0, index).some(other => other.source === mapping.source)), 'Duplicate replacement value mappings.');
    });
  }
  if (solution.columnRecreations !== undefined) {
    assert(Array.isArray(solution.columnRecreations) && solution.columnRecreations.length <= 1 &&
      !(solution.columnRecreations.length && (solution.columnReplacements || []).length), 'Complete the pending column resolution before starting another.');
    solution.columnRecreations.forEach(recreation => {
      keys(recreation, ['resourceId', 'fieldId', 'sourceGuid', 'targetGuid', 'viewIds', 'allowDataLoss', 'reservation', 'defaultContentTypeId'], 'Column recreation');
      const resource = solution.resources.filter(value => value.id === recreation.resourceId)[0];
      assert(!!resource && resource.fields.some(field => field.id === recreation.fieldId), 'Invalid recreation column identity.');
      const guid = /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/;
      assert(guid.test(recreation.sourceGuid) && guid.test(recreation.targetGuid) && recreation.sourceGuid !== recreation.targetGuid, 'Invalid recreation physical identities.');
      assert(typeof recreation.allowDataLoss === 'boolean', 'Invalid recreation data-loss approval.');
      assert(recreation.reservation === undefined || /^[a-f0-9]{32}$/.test(recreation.reservation), 'Invalid recreation reservation.');
      assert(recreation.defaultContentTypeId === undefined || /^0x[0-9a-f]{2,510}$/i.test(recreation.defaultContentTypeId), 'Invalid recreation default content type.');
      assert(Array.isArray(recreation.viewIds) && recreation.viewIds.every(viewId => resource.views.some(view => view.id === viewId)), 'Invalid recreation view identities.');
      unique(recreation.viewIds, 'Recreation view IDs');
    });
  }
  validateDataSets(solution);
  validateAt('Security', () => validateSolutionSecurity(solution));
  validateAt('Lists and Libraries', () => {
    unique(solution.resources.map(resource => resource.id), 'Resource IDs');
    unique(solution.resources.map(resource => resource.url), 'Resource URLs');
    unique(solution.resources.map(resource => resourceTitle(solution, resource)), 'Resource titles');
  });
  solution.resources.forEach(resource => resource.fields.filter(field => field.type === 'Lookup').forEach(field => {
    validateAt(columnLocation(resource, field, resource.fields.indexOf(field)), () => {
      const target = solution.resources.filter(candidate => candidate.id === field.lookupResourceId)[0];
      assert(!!target, 'Lookup target must be included in this solution.');
      assert(field.lookupField === 'ID' || field.lookupField === 'Title' || target.fields.some(candidate => candidate.internalName === field.lookupField && candidate.type !== 'Lookup'), 'Lookup display field must exist and cannot itself be a lookup.');
    });
  }));
  assert(Array.isArray(solution.prerequisites) && solution.prerequisites.length <= 50, 'Prerequisites must be an array.');
  solution.prerequisites.forEach(value => text(value, 'Prerequisite', 500, true));
  validateAt('Pages', () => assert(Array.isArray(solution.pages) && solution.pages.length <= 50, 'Solutions support at most 50 pages.'));
  solution.pages.forEach((page, index) => validateAt('Pages > Page ' + validationLabel(page && page.title, '#' + (index + 1)), () => {
    keys(page, ['id', 'title', 'serverRelativeUrl', 'componentIds', 'canvas', 'sourceWeb', 'snapshot', 'description', 'create', 'capturedAt', 'management'], 'Page');
    if (page.management !== undefined) { validateManagementMetadata(page.management); }
    id(page.id, 'Page ID');
    text(page.title, 'Page title', 255, true);
    text(page.serverRelativeUrl, 'Page URL', 500, true);
    assert(/^\/[^?#]*\.aspx$/i.test(page.serverRelativeUrl) && page.serverRelativeUrl.indexOf('..') < 0 && page.serverRelativeUrl.indexOf('\\') < 0, 'Page URL must be a server-relative .aspx URL.');
    text(page.sourceWeb, 'Page source web', 500, true);
    const source = new URL(page.sourceWeb);
    assert(/^https?:$/.test(source.protocol) && !source.username && !source.password && !source.search && !source.hash, 'Page source web must be an absolute HTTP(S) web URL without credentials, query or fragment.');
    if (page.description !== undefined) { text(page.description, 'Page description', 1000); }
    if (page.capturedAt !== undefined) {
      assert(typeof page.capturedAt === 'string' && /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/.test(page.capturedAt) &&
        !isNaN(Date.parse(page.capturedAt)), 'Invalid page capture time.');
    }
    if (page.create !== undefined) {
      assert(typeof page.create === 'boolean', 'Invalid page creation setting.');
      if (page.create) {
        assert(!!solution.pageFolder, 'New solution pages require a solution folder.');
        const root = source.pathname.replace(/\/$/, '') + '/SitePages/' + solution.pageFolder + '/';
        assert(page.serverRelativeUrl.toLowerCase().indexOf(root.toLowerCase()) === 0 &&
          /^[A-Za-z0-9][A-Za-z0-9_-]{0,99}\.aspx$/i.test(page.serverRelativeUrl.slice(root.length)),
          'New pages must use a simple .aspx filename inside the solution folder.');
        if (!page.snapshot) { assert(page.canvas === '' && Array.isArray(page.componentIds) && page.componentIds.length === 0, 'Uncreated pages cannot contain captured controls.'); }
      }
    }
    text(page.canvas, 'Page canvas snapshot', 1000000);
    assert(Array.isArray(page.componentIds) && page.componentIds.length <= 100, 'Page component IDs must be an array.');
    page.componentIds.forEach(value => assert(typeof value === 'string' && /^[a-f0-9-]{36}$/i.test(value), 'Invalid component ID.'));
    if (page.snapshot !== undefined) { validatePageSnapshot(page, solution); }
  }));
  validateAt('Pages', () => unique(solution.pages.map(page => page.id), 'Page IDs'));
  validateAt('Pages', () => unique(solution.pages.map(page => page.sourceWeb.toLowerCase().replace(/\/$/, '') + page.serverRelativeUrl.toLowerCase()), 'Page URLs'));
}

function validatePageSnapshot(page: PageRegistration, solution: SolutionDefinition): void {
  const snapshot = page.snapshot;
  keys(snapshot, ['version', 'layout', 'metadata', 'fieldTypes', 'archive', 'sourceWebId', 'sourceSiteId', 'resources', 'assets', 'issues', 'controls'], 'Page snapshot');
  assert(snapshot.version === 1, 'Unsupported page snapshot version.');
  if (snapshot.controls !== undefined) {
    assert(Array.isArray(snapshot.controls) && snapshot.controls.length <= 200, 'Invalid captured web-part versions.');
    unique(snapshot.controls.map(control => control.id.toLowerCase()), 'Captured web-part IDs');
    snapshot.controls.forEach(control => {
      keys(control, ['id', 'title', 'version', 'instanceIds'], 'Captured web part');
      assert(typeof control.id === 'string' && /^[a-f0-9-]{36}$/i.test(control.id) &&
        page.componentIds.some(componentId => componentId.toLowerCase() === control.id.toLowerCase()), 'Captured web part does not match the page component inventory.');
      text(control.title, 'Captured web-part title', 1000); text(control.version, 'Captured web-part manifest version', 100);
      assert(Array.isArray(control.instanceIds) && control.instanceIds.length <= 200 &&
        control.instanceIds.every(instanceId => typeof instanceId === 'string' && instanceId.length > 0 && instanceId.length <= 128 &&
          !/[\u0000-\u001f]/.test(instanceId)), 'Invalid captured web-part instances.');
    });
  }
  text(snapshot.layout, 'Page layout snapshot', 1000000);
  text(snapshot.archive, 'Page metadata archive', 2000000, true);
  const archive = JSON.parse(snapshot.archive);
  assert(archive && typeof archive === 'object' && !Array.isArray(archive), 'Invalid page metadata archive.');
  [snapshot.sourceWebId, snapshot.sourceSiteId].forEach(value => assert(typeof value === 'string' && /^[a-f0-9-]{36}$/i.test(value), 'Invalid source page site/web ID.'));
  assert(snapshot.metadata && typeof snapshot.metadata === 'object' && !Array.isArray(snapshot.metadata), 'Invalid portable page metadata.');
  keys(snapshot.fieldTypes, Object.keys(snapshot.metadata), 'Page metadata types');
  const portable = ['Text', 'Note', 'Choice', 'Number', 'Integer', 'Currency', 'Boolean', 'DateTime', 'URL'];
  Object.keys(snapshot.metadata).forEach(name => validateAt('Pages > Page ' + validationLabel(page.title, 'Unnamed') +
    ' > Metadata > Column ' + validationLabel(name, 'Unnamed'), () => {
    assert(/^[A-Za-z_][A-Za-z0-9_]{0,127}$/.test(name) && ['__proto__', 'prototype', 'constructor'].indexOf(name) < 0, 'Invalid page metadata field.');
    assert(portable.indexOf(snapshot.fieldTypes[name]) >= 0, 'Unsupported portable page metadata type.');
    const value = snapshot.metadata[name];
    if (snapshot.fieldTypes[name] === 'URL') {
      keys(value as Object, ['Url', 'Description'], 'Page URL field');
      text((value as { Url: string }).Url, 'Page metadata URL', 2000, true);
      text((value as { Description: string }).Description, 'Page metadata URL description', 2000);
      assert(/^(?:https?:\/\/|\/(?!\/))/i.test((value as { Url: string }).Url), 'Page URL metadata must use HTTP(S) or server-relative paths.');
    } else {
      assert(typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number' && isFinite(value), 'Invalid portable page metadata value.');
      if (typeof value === 'string') { text(value, 'Page metadata value', 100000); }
      const type = snapshot.fieldTypes[name];
      assert(['Text', 'Note', 'Choice', 'DateTime'].indexOf(type) < 0 || typeof value === 'string', 'Page text/date metadata requires string values.');
      assert(['Number', 'Integer', 'Currency'].indexOf(type) < 0 || typeof value === 'number', 'Page numeric metadata requires numeric values.');
      assert(type !== 'Integer' || typeof value === 'number' && value % 1 === 0, 'Page integer metadata requires whole-number values.');
      assert(type !== 'Boolean' || typeof value === 'boolean', 'Page Boolean metadata requires Boolean values.');
      assert(type !== 'DateTime' || isFinite(Date.parse(String(value))), 'Page date metadata is invalid.');
    }
  }));
  assert(Object.keys(snapshot.metadata).length <= 100, 'Too many portable page fields.');
  assert(Array.isArray(snapshot.resources) && snapshot.resources.length <= 50, 'Invalid page resource references.');
  snapshot.resources.forEach(resource => {
    keys(resource, ['resourceId', 'listId', 'url', 'views'], 'Page resource reference');
    assert(solution.resources.some(value => value.id === resource.resourceId), 'Page references a resource outside this solution.');
    assert(/^[a-f0-9-]{36}$/i.test(resource.listId), 'Invalid source page list ID.');
    text(resource.url, 'Source resource URL', 500, true);
    assert(resource.url.indexOf(new URL(page.sourceWeb).pathname.replace(/\/$/, '') + '/') === 0 &&
      !/[?#\\%\u0000-\u001f]|\/\.\.?(\/|$)/.test(resource.url), 'Source page resource paths must stay inside the source web.');
    keys(resource.views, solution.resources.filter(value => value.id === resource.resourceId)[0].views.map(value => value.id), 'Page view references');
    Object.keys(resource.views).forEach(key => assert(/^[a-f0-9-]{36}$/i.test(resource.views[key]), 'Invalid source page view ID.'));
  });
  assert(Array.isArray(snapshot.assets) && snapshot.assets.length <= maxDocuments, 'Invalid page asset references.');
  snapshot.assets.forEach(asset => {
    keys(asset, ['sourceUrl', 'documentId'], 'Page asset');
    text(asset.sourceUrl, 'Page asset URL', 2000, true);
    const root = new URL(page.sourceWeb).pathname.replace(/\/$/, '') + '/';
    assert(asset.sourceUrl.indexOf(root) === 0 && !/[?#\\%\u0000-\u001f]|\/\.\.?(\/|$)/.test(asset.sourceUrl), 'Page assets must use safe decoded paths inside their source web.');
    assert((solution.documents || []).some(document => document.id === asset.documentId), 'Page asset content is missing from the solution document manifest.');
  });
  unique(snapshot.assets.map(asset => asset.sourceUrl.toLowerCase()), 'Page asset URLs');
  assert(Array.isArray(snapshot.issues) && snapshot.issues.length <= 100, 'Invalid page capture issues.');
  snapshot.issues.forEach(issue => text(issue, 'Page capture issue', 2000, true));
}

export function parseSolution(json: string): SolutionDefinition {
  assert(typeof json === 'string' && json.length <= 5000000, 'Import is limited to 5 MB of JSON.');
  const solution: SolutionDefinition = JSON.parse(json);
  validateSolution(solution);
  return solution;
}

export function parseResource(json: string): ResourceDefinition {
  assert(json.length <= 1000000, 'Resource import is limited to 1 MB.');
  const resource: ResourceDefinition = JSON.parse(json);
  validateResource(resource);
  return resource;
}

export function clone<T>(value: T): T { return JSON.parse(JSON.stringify(value)); }
export function equal(a: Object, b: Object): boolean { return JSON.stringify(a) === JSON.stringify(b); }
export function solutionNameMatches(confirmation: string, name: string): boolean {
  return typeof confirmation === 'string' && typeof name === 'string' && !!name.trim() && confirmation.trim() === name.trim();
}
export function xml(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}
export function fieldXml(field: FieldDefinition, lookupListId: string = ''): string {
  if (field.type === 'Lookup' && !/^[a-f0-9-]{36}$/i.test(lookupListId)) { throw new Error('Lookup target must be created before its field.'); }
  const noteAttributes = field.type === 'Note' ? noteModeAttributes(field.noteTextMode || 'plainText') : {};
  return '<Field Type="' + field.type + '" Name="' + xml(field.internalName) + '" StaticName="' + xml(field.internalName) +
    '" DisplayName="' + xml(field.title) + '"' + (field.description !== undefined ? ' Description="' + xml(field.description) + '"' : '') +
    ' Required="' + (field.required ? 'TRUE' : 'FALSE') + '" Indexed="' + (field.indexed ? 'TRUE' : 'FALSE') + '"' +
    (field.enforceUniqueValues !== undefined ? ' EnforceUniqueValues="' + (field.enforceUniqueValues ? 'TRUE' : 'FALSE') + '"' : '') +
    (field.type === 'Lookup' ? ' List="{' + lookupListId + '}" ShowField="' + xml(field.lookupField) + '"' : '') +
    (field.dateTimeFormat !== undefined ? ' Format="' + (field.dateTimeFormat === 'dateOnly' ? 'DateOnly' : 'DateTime') + '"' : '') +
    (field.userSelectionMode !== undefined ? ' UserSelectionMode="' + (field.userSelectionMode === 'peopleOnly' ? 'PeopleOnly' : 'PeopleAndGroups') + '"' : '') +
    Object.keys(noteAttributes).map(name => ' ' + name + '="' + noteAttributes[name] + '"').join('') +
    (field.type === 'Note' ? ' AppendOnly="FALSE"' : '') + '>' +
    (field.choices.length ? '<CHOICES>' + field.choices.map(choice => '<CHOICE>' + xml(choice) + '</CHOICE>').join('') + '</CHOICES>' : '') +
    (field.defaultValue ? '<Default>' + xml(field.defaultValue) + '</Default>' : '') + '</Field>';
}

export function noteModeAttributes(mode: NoteTextMode): { [name: string]: string } {
  return { RichText: mode === 'plainText' ? 'FALSE' : 'TRUE',
    RichTextMode: mode === 'enhancedRichText' ? 'FullHtml' : 'Compatible',
    RestrictedMode: mode === 'enhancedRichText' ? 'FALSE' : 'TRUE' };
}

function fieldOptionsLabel(field: FieldDefinition): string {
  return (field.dateTimeFormat !== undefined ? '; date format: ' + (field.dateTimeFormat === 'dateOnly' ? 'date only' : 'date and time') : '') +
    (field.userSelectionMode !== undefined ? '; selection: ' + (field.userSelectionMode === 'peopleOnly' ? 'people only' : 'people and groups') : '') +
    (field.noteTextMode !== undefined ? '; text mode: ' + (field.noteTextMode === 'plainText' ? 'plain text' :
      field.noteTextMode === 'richText' ? 'rich text' : 'enhanced rich text') : '');
}

function fieldShape(field: FieldDefinition | LiveField, managed: FieldDefinition): Object {
  return { title: field.title, required: field.required, indexed: field.indexed, choices: field.choices, defaultValue: field.defaultValue || '',
    ...(managed.description !== undefined ? { description: field.description || '' } : {}),
    ...(managed.enforceUniqueValues !== undefined ? { enforceUniqueValues: field.enforceUniqueValues } : {}),
    ...(managed.dateTimeFormat !== undefined ? { dateTimeFormat: field.dateTimeFormat } : {}),
    ...(managed.userSelectionMode !== undefined ? { userSelectionMode: field.userSelectionMode } : {}),
    ...(managed.noteTextMode !== undefined ? { noteTextMode: field.noteTextMode } : {}) };
}
export function normalizeCaml(query: string): string {
  if (!query.trim()) { return ''; }
  if (/<!|<\?/.test(query.replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, ''))) { throw new Error('CAML declarations and entities are not permitted.'); }
  const document = new DOMParser().parseFromString('<Query>' + query + '</Query>', 'text/xml');
  if (document.getElementsByTagName('parsererror').length) { throw new Error('Invalid CAML query.'); }
  const visit = (element: Element): string => {
    const attributes: string[] = [];
    for (let index = 0; index < element.attributes.length; index++) {
      const attribute = element.attributes[index];
      attributes.push(attribute.name + '=' + JSON.stringify(attribute.value));
    }
    attributes.sort();
    const children: string[] = [];
    let contentText = '';
    const flush = (): void => {
      if (contentText && (element.tagName === 'Value' || !!contentText.trim())) { children.push(JSON.stringify(contentText)); }
      contentText = '';
    };
    for (let index = 0; index < element.childNodes.length; index++) {
      const child = element.childNodes[index];
      if (child.nodeType === 1) { flush(); children.push(visit(child as Element)); } else if (child.nodeType === 3 || child.nodeType === 4) { contentText += child.nodeValue; }
    }
    flush();
    return element.tagName + '(' + attributes.join(',') + ')[' + children.join(',') + ']';
  };
  return visit(document.documentElement);
}
function viewShape(view: ViewDefinition | LiveView): Object {
  return { title: view.title, fields: view.fields, rowLimit: view.rowLimit, query: normalizeCaml(view.query) };
}
function normalizeUrl(value: string): string { return value.replace(/\/+$/, '').toLowerCase(); }

export function inventoryReviewShape(inventory: LiveResource[]): Object[] {
  return inventory.map(resource => {
    const shape = clone(resource);
    // Journal writes change private storage counts, not the reviewed solution infrastructure.
    if (shape.managerStorage) { delete shape.itemCount; }
    return shape;
  });
}

export function makePlan(solution: SolutionDefinition, target: string, live: LiveResource[], bindings: Binding[], cleanup: boolean,
  policy?: ManagedColumnPolicy): Plan {
  validateSolution(solution);
  const plan: Plan = { target, solution: clone(solution), operations: [], blockers: [], warnings: [], fingerprint: '', issues: [] };
  const block = (resourceId: string, objectId: string, kind: PlanIssue['kind'], code: string, label: string,
    reason: string, actual?: LiveResource, field?: LiveField, actualId?: string): void => {
    const message = label + ': ' + reason;
    plan.blockers.push(message);
    plan.issues.push({ key: kind + ':' + resourceId + ':' + objectId + ':' + code + ':' + plan.issues.length, resourceId, objectId,
      kind, code, label, message, ...(actual ? { itemCount: actual.itemCount } : {}),
      ...(field ? { actualField: clone(field) } : {}), ...(actualId ? { actualId } : {}) });
  };
  const add = (action: Operation['action'], resourceId: string, objectId: string, label: string, destructive: boolean = false): void => {
    plan.operations.push({ key: action + ':' + resourceId + ':' + objectId, action, resourceId, objectId, label, destructive });
  };
  const current = (resourceId: string): LiveResource => {
    const binding = bindings.filter(value => value.resourceId === resourceId)[0];
    return binding && live.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
  };
  const targetPath = (resource: ResourceDefinition): string => {
    const webPath = target.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
    return normalizeUrl(webPath + '/' + resource.url);
  };
  solution.resources.forEach(resource => {
    const binding = bindings.filter(value => value.resourceId === resource.id)[0];
    const actual = current(resource.id);
    const collision = live.filter(value => normalizeUrl(value.url) === targetPath(resource))[0];
    if (!binding) {
      if (collision) { block(resource.id, '', 'resource', 'unowned', resource.name, 'Existing URL is not owned. Review adoption of this external list/library.', collision, undefined, collision.id); } else {
        add('createResource', resource.id, '', 'Create ' + resource.kind + ': ' + resourceTitle(solution, resource));
        add('updateResource', resource.id, '', 'Configure settings: ' + resource.name);
      }
    } else if (!actual) {
      block(resource.id, '', 'resource', 'missing', resource.name, 'Owned list is missing. Review and repair its missing registration before continuing.');
    } else {
      if (normalizeUrl(actual.url) !== targetPath(resource)) { block(resource.id, '', 'resource', 'url', resource.name, 'Resource URL changes are not supported. Restore the registered URL in the definition or define a separate resource.', actual); }
      if (actual.kind !== resource.kind) { block(resource.id, '', 'resource', 'kind', resource.name, 'List/library conversion is not supported. Keep the existing kind or define a separate resource.', actual); }
      if (actual.title !== resourceTitle(solution, resource) || actual.description !== resource.description || actual.versioning !== resource.versioning) {
        add('updateResource', resource.id, '', 'Update settings: ' + resource.name);
      }
    }
  });
  const fields: Operation[] = [];
  solution.resources.forEach(resource => {
    const binding = bindings.filter(value => value.resourceId === resource.id)[0];
    const actual = current(resource.id);
    (resource.builtInOverrides || []).forEach(field => {
      const existing = actual && actual.fields.filter(value => value.internalName === 'Title')[0];
      if (actual && !supportsTitleMetadata(existing)) {
        block(resource.id, 'Title', 'builtIn', 'protected', resource.name + '/Title', 'Built-in metadata is missing, read-only, hidden or has an unsupported identity/type.', actual, existing);
        return;
      }
      const changes: string[] = [];
      if (field.title !== undefined && (!existing || field.title !== existing.title)) {
        changes.push('display name: ' + (existing ? JSON.stringify(existing.title) : '(template default)') + ' -> ' + JSON.stringify(field.title));
      }
      if (field.description !== undefined && (!existing || field.description !== (existing.description || ''))) {
        changes.push('description: ' + (existing ? JSON.stringify(existing.description || '') : '(template default)') + ' -> ' + JSON.stringify(field.description));
      }
      if (changes.length) { add('updateBuiltInField', resource.id, 'Title', 'Update built-in metadata: ' + resource.name + '/Title; ' + changes.join('; ')); }
    });
    resource.fields.forEach(field => {
      const policyColumn = policy && policy.columns.filter(column => !column.retired && column.field.id === field.id)[0];
      const managed = binding && binding.fields[field.id];
      const existing = actual && actual.fields.filter(value => managed ? value.id.toLowerCase() === managed.id.toLowerCase() : value.internalName.toLowerCase() === field.internalName.toLowerCase())[0];
      const label = resource.name + '/' + field.title;
      const issue = (code: string, reason: string): void => block(resource.id, field.id, 'field', code, label, reason, actual, existing);
      if ((solution.columnRecreations || []).some(value => value.resourceId === resource.id && value.fieldId === field.id)) {
        issue('recreation', 'An in-place recreation is pending. Review/resume it before publishing or applying infrastructure.');
        return;
      }
      if ((solution.columnReplacements || []).some(value => value.resourceId === resource.id && value.targetFieldId === field.id)) {
        issue('replacement', 'A reviewed replacement is pending. Review/resume the column copy before publishing or applying infrastructure.');
        return;
      }
      if (!existing) {
        if (managed && !policyColumn) { issue('missing', 'Managed field is missing. Review and repair the missing registration before recreating it.'); } else {
          add('createField', resource.id, field.id, 'Create column: ' + resource.name + '/' + field.title +
            (field.enforceUniqueValues !== undefined ? '; enforce unique values: ' + field.enforceUniqueValues : '') + fieldOptionsLabel(field));
          if (field.required && actual && actual.itemCount > 0) { issue('newConstraint', 'Adding a required field to populated content needs a reviewed backfill. Create it as optional first, populate values, then review a constrained replacement.'); }
          if (field.enforceUniqueValues && actual && actual.itemCount > 0) { issue('newConstraint', 'Enabling unique values on populated content needs validated values. Create it without uniqueness first, populate values, then review a constrained replacement.'); }
        }
      } else if (!managed && policyColumn && existing.id.toLowerCase() === managedColumnNativeId(policyColumn) &&
          existing.internalName === field.internalName && existing.type === field.type && !existing.protected &&
          equal(fieldShape(field, field), fieldShape(existing, field))) {
        add('registerField', resource.id, field.id, 'Register managed column: ' + label);
      } else if (!managed) {
        issue('registration', 'Missing logical-column registration in this solution-owned list; this is not list adoption. Site: ' +
          existing.internalName + ' (' + existing.type + '); published: ' + field.internalName + ' (' + field.type + '). ' +
          (existing.protected ? 'This system/read-only column cannot be managed; edit the definition.' :
          existing.internalName === field.internalName && existing.type === field.type ?
            'Stage registration repair, or review another column resolution.' :
            'Registration alone cannot resolve the name/type mismatch. Keep the site definition, review a data-preserving replacement, or review recreation when the internal names match.'));
      } else if (policyColumn && existing.id.toLowerCase() !== managedColumnNativeId(policyColumn)) {
        issue('identity', 'The native managed-column identity differs from the policy. No adoption or replacement is automatic.');
      } else if (existing.protected) {
        issue('protected', 'System/read-only field cannot be managed. Remove this custom-column definition; do not delete the system column.');
      } else if (existing.internalName !== field.internalName || existing.type !== field.type) {
        issue('shape', 'Site: ' + existing.internalName + ' (' + existing.type + '); published: ' + field.internalName + ' (' + field.type +
          '). Keep the site definition, review a data-preserving replacement, or explicitly recreate the column in place and discard its values.');
      } else {
        if (field.dateTimeFormat !== undefined && existing.dateTimeFormat === undefined ||
            field.userSelectionMode !== undefined && existing.userSelectionMode === undefined ||
            field.noteTextMode !== undefined && existing.noteTextMode === undefined) {
          issue('metadata', 'Unable to read the current type-specific column settings. Check field metadata before applying.');
        }
        if ((field.enforceUniqueValues !== undefined || (!field.indexed && existing.indexed)) && typeof existing.enforceUniqueValues !== 'boolean') {
          issue('metadata', 'Unable to read the current uniqueness setting. Compare again after checking field metadata.');
        }
        if (!field.indexed && existing.enforceUniqueValues && field.enforceUniqueValues !== false) {
          issue('index', 'Explicitly disable unique values before removing its index.');
        }
        if (field.type === 'Lookup') {
          const targetBinding = bindings.filter(value => value.resourceId === field.lookupResourceId)[0];
          if (!targetBinding || existing.lookupList.replace(/[{}]/g, '').toLowerCase() !== targetBinding.listId.toLowerCase() || existing.lookupField !== field.lookupField) {
            issue('lookup', 'The existing lookup target/display field differs. Keep the site definition or review a replacement; lookup item IDs cannot be copied to a different target list.');
          }
        }
        if (!equal(fieldShape(field, field), fieldShape(existing, field))) {
          if (policyColumn && policyColumn.source === 'site') {
            issue('sitePolicy', 'The list column differs from the required site column. Resolve the shared definition or list inheritance explicitly; no local override is applied.');
            return;
          }
          if (actual.itemCount > 0 && ((!existing.required && field.required) || existing.choices.some(choice => field.choices.indexOf(choice) < 0) ||
              (!existing.enforceUniqueValues && field.enforceUniqueValues === true))) {
            issue('constraints', 'Required/unique settings or removed choices affect populated content. Keep the site definition or review a replacement and resolve every affected value.');
          }
          if (actual.itemCount > 0 && field.userSelectionMode === 'peopleOnly' && existing.userSelectionMode === 'peopleAndGroups') {
            issue('selection', 'Removing group selection affects populated content. Keep the site definition or review a replacement; people/group IDs require compatible selection settings.');
          }
          if (actual.itemCount > 0 && field.noteTextMode !== undefined && field.noteTextMode !== existing.noteTextMode) {
            issue('formatting', 'Changing multiline text mode affects populated content. Review a replacement and its literal content/formatting before changing references.');
          }
          if (actual.itemCount > 0 && field.dateTimeFormat === 'dateOnly' && existing.dateTimeFormat === 'dateTime') {
            plan.warnings.push(resource.name + '/' + field.title + ': date-only display hides existing time components; stored timestamps are not migrated.');
          }
          add('updateField', resource.id, field.id, 'Update column: ' + resource.name + '/' + field.title +
            (field.enforceUniqueValues !== undefined ? '; enforce unique values: ' + field.enforceUniqueValues : '') + fieldOptionsLabel(field));
        }
      }
    });
    resource.views.forEach(view => {
      const managed = binding && binding.views[view.id];
      const existing = actual && actual.views.filter(value => managed ? value.id === managed.id : value.title.toLowerCase() === view.title.toLowerCase())[0];
      if (managed && !existing) { block(resource.id, view.id, 'view', 'missing', resource.name + '/' + view.title, 'Managed view is missing. Review and repair its missing registration.', actual); } else if (existing && !managed) {
        block(resource.id, view.id, 'view', 'registration', resource.name + '/' + view.title, 'This view has no matching registration in the solution-owned list. Review Repair Registration.', actual, undefined, existing.id);
      } else if (!existing) { add('createView', resource.id, view.id, 'Create view: ' + resource.name + '/' + view.title); } else if (!equal(viewShape(view), viewShape(existing))) { add('updateView', resource.id, view.id, 'Update view: ' + resource.name + '/' + view.title); }
    });
    if (binding && actual) {
      Object.keys(binding.views).filter(key => !resource.views.some(view => view.id === key)).forEach(key => {
        const view = actual.views.filter(value => value.id === binding.views[key].id)[0];
        if (view) {
          if (!cleanup || view.defaultView) { plan.warnings.push('Retained view: ' + resource.name + '/' + view.title + (view.defaultView ? ' (default view)' : '')); } else { add('deleteView', resource.id, key, 'Delete view: ' + resource.name + '/' + view.title, true); }
        }
      });
      Object.keys(binding.fields).filter(key => !resource.fields.some(field => field.id === key)).forEach(key => {
        const field = actual.fields.filter(value => value.id === binding.fields[key].id)[0];
        if (field) {
          if (!cleanup || field.protected || isManagedColumnId(key)) { plan.warnings.push('Retained column: ' + resource.name + '/' + field.title); } else {
            const used = live.some(list => list.fields.some(value => value.type === 'Lookup' && value.lookupList.replace(/[{}]/g, '').toLowerCase() === actual.id.toLowerCase() && value.lookupField === field.internalName)) ||
              actual.fields.some(value => (value.references || []).indexOf(field.internalName) >= 0);
            const usedByView = actual.views.some(view => (view.fields.concat(view.references || [])).indexOf(field.internalName) >= 0 && !plan.operations.some(op => op.action === 'deleteView' && binding.views[op.objectId] && binding.views[op.objectId].id === view.id));
            if (used || usedByView) { block(resource.id, key, 'field', 'dependency', resource.name + '/' + field.title, 'A lookup, formula or existing view depends on this column. Retain it by turning cleanup off, or review and remove dependencies first.', actual, field); }
            fields.push({ key: 'deleteField:' + resource.id + ':' + key, action: 'deleteField', resourceId: resource.id, objectId: key, label: 'Delete column and values: ' + resource.name + '/' + field.title, destructive: true });
          }
        }
      });
    }
  });
  bindings.filter(binding => !solution.resources.some(resource => resource.id === binding.resourceId)).forEach(binding => {
    const actual = current(binding.resourceId);
    if (!actual) { plan.warnings.push('Missing retired resource binding: ' + binding.resourceId); } else if (!cleanup) { plan.warnings.push('Retained resource: ' + actual.title); } else {
      const dependent = live.some(list => list.id !== actual.id && list.fields.some(field => field.type === 'Lookup' && field.lookupList.replace(/[{}]/g, '').toLowerCase() === actual.id.toLowerCase()));
      if (dependent) { block(binding.resourceId, '', 'resource', 'dependency', actual.title, 'Incoming lookups prevent deletion. Retain this resource by turning cleanup off, or remove those dependencies first.', actual); }
      add('deleteResource', binding.resourceId, '', 'Recycle entire ' + actual.kind + ' and content: ' + actual.title, true);
    }
  });
  plan.operations = plan.operations.concat(fields);
  const order = ['createResource', 'updateResource', 'updateBuiltInField', 'createField', 'registerField', 'updateField', 'createView', 'updateView', 'deleteView', 'deleteField', 'deleteResource'];
  plan.operations.sort((a, b) => {
    const delta = order.indexOf(a.action) - order.indexOf(b.action);
    if (delta) { return delta; }
    if (a.action === 'createField') {
      const type = (op: Operation): boolean => solution.resources.filter(r => r.id === op.resourceId)[0].fields.filter(f => f.id === op.objectId)[0].type === 'Lookup';
      return Number(type(a)) - Number(type(b));
    }
    return 0;
  });
  if (solution.pages.length) { plan.warnings.push('Deploy captured page contents separately after infrastructure apply. Page dependency validation and explicit page review are required. Blank authoring pages use a separate reviewed creation action.'); }
  solution.prerequisites.forEach(value => plan.warnings.push('Operator prerequisite: ' + value));
  if (policy && policy.revision) {
    plan.managedColumns = clone(policy);
    plan.issues.forEach(issue => {
      if (isManagedColumnId(issue.objectId)) { issue.kind = 'global'; issue.message += ' Resolve this centrally; local column replacement/deletion is not allowed.'; }
    });
  }
  plan.fingerprint = JSON.stringify({ target, solution, live: inventoryReviewShape(live), bindings, cleanup, operations: plan.operations,
    blockers: plan.blockers, ...(plan.managedColumns ? { managedColumns: plan.managedColumns } : {}) });
  return plan;
}

export function managedColumnNativeId(column: ManagedColumn): string {
  if (column.source === 'site') { return column.site.fieldId.toLowerCase(); }
  const nativeId = column.field.id.slice('policy_'.length);
  return nativeId.slice(0, 8) + '-' + nativeId.slice(8, 12) + '-' + nativeId.slice(12, 16) + '-' + nativeId.slice(16, 20) + '-' + nativeId.slice(20);
}

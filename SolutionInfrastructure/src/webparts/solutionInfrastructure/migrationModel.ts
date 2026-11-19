import { SolutionDefinition, DataValue, dataFields, maxDocumentBytes, maxDocumentTotalBytes } from './engine';
import { sha256 } from 'js-sha256';

export type MigrationValue = DataValue | { clear: boolean } | { lookup: { resourceId: string; sourceId: number } } | { principals: string[] };
export interface MigrationRow {
  audit?: MigrationAudit;
  sourceId: number; etag: string; kind: 'item' | 'file' | 'folder'; path: string; values: { [fieldId: string]: MigrationValue };
}
export interface MigrationAudit {
  created?: string; modified?: string; author?: string; editor?: string; warnings: string[];
}
export interface MigrationResource {
  resourceId: string; sourceListId: string; sourceRoot: string; schema: string; itemCount: number; rows: MigrationRow[];
}
export interface MigrationFile {
  id: string; resourceId: string; sourceItemId: number; kind: 'attachment' | 'file'; path: string; sourceUrl: string;
  etag: string; size: number; sha256: string;
}
export interface MigrationPrincipal {
  key: string; kind: 'user' | 'group'; name: string; login: string; members: string[];
}
export interface MigrationGrant { principal: string; roles: { name: string; low: string; high: string }[]; }
export interface MigrationSecurity { scope: string; unique: boolean; grants: MigrationGrant[]; }
export interface MigrationManifest {
  scope?: 'deploymentContent';
  formatVersion: number; solutionId: string; source: { webUrl: string; siteId: string; webId: string; capturedAt: string };
  completeness: 'complete' | 'partial'; omissions: string[]; limitations: string[];
  resources: MigrationResource[]; files: MigrationFile[]; principals: MigrationPrincipal[]; security: MigrationSecurity[];
  pageIds: string[]; dependencies: string[]; fingerprint: string;
}
export interface MigrationFileContent { fileId: string; bytes: Uint8Array; }
export const maxMigrationFiles: number = 500;
export const maxMigrationRows: number = 5000;
export function migrationJsonBytes(value: Object): number {
  const json = JSON.stringify(value); let size = 0;
  for (let index = 0; index < json.length; index++) {
    const code = json.charCodeAt(index);
    if (code < 0x80) { size++; } else if (code < 0x800) { size += 2; } else if (code >= 0xd800 && code <= 0xdbff &&
      index + 1 < json.length && json.charCodeAt(index + 1) >= 0xdc00 && json.charCodeAt(index + 1) <= 0xdfff) {
      size += 4; index++;
    } else { size += 3; }
  }
  return size;
}
export const migrationLimitations: string[] = [
  'Current supported content only; native version history, audit identities and recycle bins are not restored.',
  'Workflows, external services and SPFx package installation require separate deployment.',
  'Source users, groups and permissions are observations; destination mappings and grants require separate review.'
];
function requireValue(condition: boolean, message: string): void { if (!condition) { throw new Error('Migration: ' + message); } }
function keys(value: Object, allowed: string[], label: string): void {
  requireValue(!!value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every(key => allowed.indexOf(key) >= 0), label + ' has unsupported properties.');
}
function text(value: string, maximum: number, label: string, empty: boolean = false): void {
  requireValue(typeof value === 'string' && value.length <= maximum && (empty || !!value.trim()) &&
    !/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value), 'Invalid ' + label + '.');
}
function positive(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && value <= 2147483647 && Math.floor(value) === value; }
function guid(value: string): boolean { return typeof value === 'string' && /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value); }
function unique(values: string[], label: string): void {
  requireValue(values.every((value, index) => values.indexOf(value) === index), 'Duplicate ' + label + '.');
}
export function migrationPath(value: string, empty: boolean = false): string {
  text(value, 400, 'relative content path', empty);
  requireValue(!value && empty || value.charAt(0) !== '/' && !/[\\?#%:\u0000-\u001f]/.test(value) &&
    value.split('/').every(part => !!part && part !== '.' && part !== '..' && part === part.trim() && !/[<>*"|]/.test(part)),
  'Content paths must be decoded, safe paths relative to their managed container.');
  return value;
}
export function migrationSourcePath(value: string, webUrl: string): string {
  text(value, 2048, 'source path');
  const root = decodeURIComponent(new URL(webUrl).pathname).replace(/\/$/, '');
  requireValue(value.charAt(0) === '/' && value.indexOf('//') < 0 && !/[\\?#%\u0000-\u001f]/.test(value) &&
    value.toLowerCase().indexOf((root + '/').toLowerCase()) === 0 &&
    value.split('/').every(part => part !== '.' && part !== '..'), 'Source content escaped its verified source web.');
  return value;
}
function mask(value: string): void {
  requireValue(typeof value === 'string' && /^\d+$/.test(value) && Number(value) <= 4294967295, 'Invalid observed permission mask.');
}
function valueFor(value: MigrationValue, type: string, manifest: MigrationManifest): void {
  requireValue(value !== undefined, 'A captured field value is missing.');
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    if ('clear' in value) {
      keys(value, ['clear'], 'Cleared value'); requireValue((value as { clear: boolean }).clear === true, 'Invalid cleared value.'); return;
    }
    if ('lookup' in value) {
      const lookup = (value as { lookup: { resourceId: string; sourceId: number } }).lookup;
      keys(value, ['lookup'], 'Lookup value'); keys(lookup, ['resourceId', 'sourceId'], 'Lookup reference');
      requireValue(type === 'Lookup' && positive(lookup.sourceId) && manifest.resources.some(resource =>
        resource.resourceId === lookup.resourceId && resource.rows.some(row => row.sourceId === lookup.sourceId)),
      'A lookup reference does not resolve to a packaged row.'); return;
    }
    if ('principals' in value) {
      const principals = (value as { principals: string[] }).principals;
      keys(value, ['principals'], 'Principal value');
      requireValue(type === 'User' && Array.isArray(principals) && principals.length === 1 &&
        principals.every(key => manifest.principals.some(principal => principal.key === key)), 'Unresolved user/group value.'); return;
    }
    keys(value, ['url', 'description'], 'URL value');
    requireValue(type === 'URL', 'Unexpected object field value.');
    const urlValue = value as { url: string; description: string };
    text(urlValue.url, 2048, 'URL value'); text(urlValue.description, 255, 'URL description', true);
    requireValue(/^(https?:\/\/|\/(?!\/))/i.test(urlValue.url), 'Unsupported URL value.'); return;
  }
  if (type === 'MultiChoice') { requireValue(Array.isArray(value) && value.length <= 100 &&
    value.every(choice => typeof choice === 'string' && choice.length <= 255), 'Invalid multi-choice value.'); return; }
  if (type === 'Number' || type === 'Currency') { requireValue(typeof value === 'number' && isFinite(value), 'Invalid numeric value.'); return; }
  if (type === 'Boolean') { requireValue(typeof value === 'boolean', 'Invalid Boolean value.'); return; }
  requireValue(['Text', 'Note', 'Choice', 'DateTime'].indexOf(type) >= 0, 'Unsupported field value type: ' + type);
  text(value as string, type === 'Note' ? 100000 : type === 'DateTime' ? 50 : 255, 'text value', true);
  if (type === 'DateTime' && value !== '') { requireValue(typeof value === 'string' && isFinite(Date.parse(value)) &&
    /^\d{4}-\d\d-\d\dT.*(?:Z|[+-]\d\d:\d\d)$/.test(value), 'Dates require ISO timestamps and UTC offsets.'); }
}
export function migrationFingerprint(value: MigrationManifest): string {
  const copy = JSON.parse(JSON.stringify(value)); delete copy.fingerprint; return sha256(JSON.stringify(copy));
}
export function deploymentContentFingerprint(value: MigrationManifest): string {
  const copy: MigrationManifest = JSON.parse(JSON.stringify(value));
  copy.source.capturedAt = '2000-01-01T00:00:00.000Z';
  return migrationFingerprint(copy);
}
export function validateMigration(value: MigrationManifest, solution: SolutionDefinition, contents: MigrationFileContent[]): void {
  keys(value, ['formatVersion', 'solutionId', 'source', 'completeness', 'omissions', 'limitations', 'resources', 'files',
    'principals', 'security', 'pageIds', 'dependencies', 'fingerprint', 'scope'], 'Manifest');
  requireValue(value.scope === undefined || value.scope === 'deploymentContent', 'Unknown content scope.');
  const contentOnly = value.scope === 'deploymentContent';
  requireValue(value.formatVersion === 1 && value.solutionId === solution.id, 'Manifest format or solution identity mismatch.');
  keys(value.source, ['webUrl', 'siteId', 'webId', 'capturedAt'], 'Source');
  const url = new URL(value.source.webUrl);
  requireValue(/^https?:$/.test(url.protocol) && !url.search && !url.hash && !url.username && !url.password &&
    value.source.webUrl === url.href.replace(/\/$/, '') && guid(value.source.siteId) && guid(value.source.webId) &&
    typeof value.source.capturedAt === 'string' && /^\d{4}-\d\d-\d\dT/.test(value.source.capturedAt) &&
    isFinite(Date.parse(value.source.capturedAt)), 'Invalid source identity or capture time.');
  requireValue(['complete', 'partial'].indexOf(value.completeness) >= 0 && Array.isArray(value.omissions) &&
    value.omissions.length <= 1000 && Array.isArray(value.dependencies) && value.dependencies.length <= 1000 &&
    Array.isArray(value.limitations) && migrationLimitations.every(limitation => value.limitations.indexOf(limitation) >= 0),
  'Completeness, dependencies or explicit limitations are missing.');
  value.omissions.concat(value.dependencies, value.limitations).forEach(item => text(item, 2000, 'capture finding'));
  requireValue(value.completeness !== 'complete' || !value.omissions.length && !value.dependencies.length,
    'A complete package cannot contain omissions or unresolved dependencies.');
  requireValue(value.completeness !== 'partial' || value.omissions.length > 0 || value.dependencies.length > 0,
    'A partial package must enumerate its omissions or unresolved dependencies.');
  requireValue(Array.isArray(value.resources) && value.resources.length <= 50 && Array.isArray(value.files) &&
    value.files.length <= maxMigrationFiles && Array.isArray(value.principals) && value.principals.length <= 5000 &&
    Array.isArray(value.security) && value.security.length <= 151 && Array.isArray(value.pageIds), 'Invalid capture collection limits.');
  unique(value.resources.map(resource => resource.resourceId), 'resource identity');
  unique(value.resources.map(resource => resource.sourceListId.toLowerCase()), 'source list identity');
  unique(value.pageIds, 'page identity');
  requireValue(value.pageIds.every(id => solution.pages.some(page => page.id === id)), 'Unknown captured page.');
  if (value.completeness === 'complete') {
    const selected = solution.resources.filter(resource => resource.includeData === true);
    requireValue(contentOnly ? selected.length > 0 && value.resources.length === selected.length &&
      selected.every(resource => value.resources.some(captured => captured.resourceId === resource.id)) && value.pageIds.length === 0 :
      value.resources.length === solution.resources.length && value.pageIds.length === solution.pages.length,
      'Complete packages must cover every managed resource and page.');
  }
  requireValue(!contentOnly || value.completeness === 'complete' && value.security.length === 0 &&
    value.principals.every(principal => principal.members.length === 0), 'Deployment content excludes source ACLs and memberships.');
  value.principals.forEach(principal => {
    keys(principal, ['key', 'kind', 'name', 'login', 'members'], 'Observed principal');
    text(principal.key, 100, 'principal key'); text(principal.name, 255, 'principal name'); text(principal.login, 500, 'principal login', principal.kind === 'group');
    requireValue(['user', 'group'].indexOf(principal.kind) >= 0 && Array.isArray(principal.members) && principal.members.length <= 5000 &&
      new RegExp('^' + principal.kind + ':[1-9][0-9]{0,9}$').test(principal.key) && positive(Number(principal.key.split(':')[1])) &&
      (principal.kind === 'group' || !principal.members.length) &&
      principal.members.every(key => value.principals.some(member => member.key === key && member.kind === 'user')), 'Unresolved observed membership.');
    unique(principal.members, 'group membership');
  });
  unique(value.principals.map(principal => principal.key), 'principal identity');
  let rows = 0;
  value.resources.forEach(resource => {
    keys(resource, ['resourceId', 'sourceListId', 'sourceRoot', 'schema', 'itemCount', 'rows'], 'Resource content');
    const design = solution.resources.filter(candidate => candidate.id === resource.resourceId)[0];
    requireValue(!!design && guid(resource.sourceListId) && /^[a-f0-9]{64}$/.test(resource.schema) &&
      Array.isArray(resource.rows) && resource.rows.length <= maxMigrationRows &&
      resource.itemCount === resource.rows.length, 'Resource content count, schema or identity mismatch.');
      if (contentOnly) {
        requireValue(design.includeData === true && !!design.contentSource &&
          design.contentSource.webUrl === value.source.webUrl && design.contentSource.siteId.toLowerCase() === value.source.siteId.toLowerCase() &&
          design.contentSource.webId.toLowerCase() === value.source.webId.toLowerCase() &&
          design.contentSource.listId.toLowerCase() === resource.sourceListId.toLowerCase(),
        'Deployment content does not match the acquired source identity.');
        requireValue(design.fields.filter(field => field.type === 'Lookup').every(field =>
          value.resources.some(target => target.resourceId === field.lookupResourceId)), 'Select every lookup dependency before copying deployment content.');
      }
    migrationSourcePath(resource.sourceRoot, value.source.webUrl);
    unique(resource.rows.map(row => String(row.sourceId)), 'source row identity');
    unique(resource.rows.filter(row => row.kind !== 'item').map(row => row.path.toLowerCase()), 'library path');
    rows += resource.rows.length; const fields = dataFields(design);
    resource.rows.forEach(row => {
      keys(row, ['sourceId', 'etag', 'kind', 'path', 'values', 'audit'], 'Captured row');
      requireValue(!contentOnly || !design.preserveMetadata || !!row.audit, 'Requested metadata preservation must include a result or explicit source warnings for every row.');
      if (row.audit !== undefined) {
        requireValue(contentOnly && design.preserveMetadata === true, 'Audit preservation requires an opted-in deployment-content resource.');
        keys(row.audit, ['created', 'modified', 'author', 'editor', 'warnings'], 'Preservation metadata');
        (['created', 'modified'] as ('created' | 'modified')[]).forEach(key => {
          const date = row.audit[key];
          requireValue(date === undefined || typeof date === 'string' && /^\d{4}-\d\d-\d\dT.*(?:Z|[+-]\d\d:\d\d)$/.test(date) &&
            isFinite(Date.parse(date)), 'Invalid preservation timestamp.');
        });
        (['author', 'editor'] as ('author' | 'editor')[]).forEach(key => { if (row.audit[key] !== undefined) { text(row.audit[key], 500, 'preservation login'); } });
        requireValue(Array.isArray(row.audit.warnings) && row.audit.warnings.length <= 10, 'Invalid preservation warnings.');
        row.audit.warnings.forEach(warning => text(warning, 1000, 'preservation warning'));
      }
      requireValue(positive(row.sourceId) && ['item', 'file', 'folder'].indexOf(row.kind) >= 0 &&
        (design.kind === 'list' ? row.kind === 'item' : row.kind !== 'item'), 'Invalid source row identity or kind.');
      text(row.etag, 200, 'row ETag'); migrationPath(row.path, row.kind === 'item');
      requireValue(row.kind !== 'item' || row.path === '', 'List items cannot contain destination paths.');
      if (row.kind !== 'item' && row.path.indexOf('/') >= 0) {
        requireValue(resource.rows.some(parent => parent.kind === 'folder' &&
          parent.path === row.path.slice(0, row.path.lastIndexOf('/'))), 'A library entry is missing its parent folder metadata.');
      }
      keys(row.values, fields.map(field => field.id), 'Captured field values');
      requireValue(row.kind === 'folder' || Object.keys(row.values).length === fields.length, 'Incomplete captured field values.');
      Object.keys(row.values).forEach(id => {
        const field = fields.filter(candidate => candidate.id === id)[0]; valueFor(row.values[id], field.type, value);
        const selected = row.values[id];
        if (field.type === 'Choice' && typeof selected === 'string') {
          requireValue(selected === '' || field.choices.indexOf(selected) >= 0, 'Captured choice is missing from the saved schema.');
        }
        if (field.type === 'MultiChoice' && Array.isArray(selected)) {
          requireValue(selected.every(choice => field.choices.indexOf(choice) >= 0), 'Captured multi-choice is missing from the saved schema.');
        }
        const lookup = row.values[id] as { lookup?: { resourceId: string } };
        requireValue(!lookup || !lookup.lookup || lookup.lookup.resourceId === field.lookupResourceId, 'Lookup targets the wrong logical resource.');
      });
    });
  });
  requireValue(rows <= maxMigrationRows, 'Current-state capture exceeds 5,000 rows.');
  requireValue(value.principals.reduce((total, principal) => total + principal.members.length, 0) <= 5000 &&
    value.security.reduce((total, scope) => total + scope.grants.length, 0) <= 5000, 'Security observations exceed the 5,000 membership/grant budget.');
  value.files.forEach(file => {
    keys(file, ['id', 'resourceId', 'sourceItemId', 'kind', 'path', 'sourceUrl', 'etag', 'size', 'sha256'], 'Captured file');
    requireValue(typeof file.id === 'string' && /^[a-f0-9]{32}$/.test(file.id) && /^[a-f0-9]{64}$/.test(file.sha256) &&
      typeof file.size === 'number' && isFinite(file.size) && Math.floor(file.size) === file.size && file.size >= 0 && file.size <= maxDocumentBytes,
    'Invalid captured file identity, size or hash.');
    migrationPath(file.path); migrationSourcePath(file.sourceUrl, value.source.webUrl); text(file.etag, 200, 'file ETag');
    const resource = value.resources.filter(candidate => candidate.resourceId === file.resourceId)[0];
    const row = resource && resource.rows.filter(candidate => candidate.sourceId === file.sourceItemId)[0];
    requireValue(!!row && (file.kind === 'attachment' && row.kind === 'item' && file.path.indexOf('/') < 0 ||
      file.kind === 'file' && row.kind === 'file' && file.path === row.path), 'File does not match its captured row.');
    requireValue(file.sourceUrl === resource.sourceRoot +
      (file.kind === 'attachment' ? '/Attachments/' + file.sourceItemId : '') + '/' + file.path, 'File escaped its captured container/item.');
  });
  unique(value.files.map(file => file.id), 'file identity');
  unique(value.files.map(file => file.resourceId + ':' + file.sourceItemId + ':' + file.path.toLowerCase()), 'file association');
  value.resources.forEach(resource => resource.rows.filter(row => row.kind === 'file').forEach(row =>
    requireValue(value.files.filter(file => file.kind === 'file' && file.resourceId === resource.resourceId &&
      file.sourceItemId === row.sourceId).length === 1, 'A library file has missing or duplicate content.')));
  const scopes = solution.resources.map(resource => 'resource:' + resource.id).concat(solution.pages.map(page => 'page:' + page.id));
  value.security.forEach(scope => {
    keys(scope, ['scope', 'unique', 'grants'], 'Observed security');
    requireValue(scopes.indexOf(scope.scope) >= 0 && typeof scope.unique === 'boolean' && Array.isArray(scope.grants) &&
      scope.grants.length <= 5000, 'Invalid security scope.');
    unique(scope.grants.map(grant => grant.principal), 'scope principal');
    scope.grants.forEach(grant => {
      keys(grant, ['principal', 'roles'], 'Observed grant');
      requireValue(value.principals.some(principal => principal.key === grant.principal) && Array.isArray(grant.roles) &&
        grant.roles.length > 0 && grant.roles.length <= 100, 'Unresolved security principal or permission.');
      grant.roles.forEach(role => { keys(role, ['name', 'low', 'high'], 'Observed role'); text(role.name, 255, 'permission name'); mask(role.low); mask(role.high); });
    });
  });
  unique(value.security.map(scope => scope.scope), 'security scope');
  requireValue(contentOnly || value.completeness !== 'complete' || value.security.length === scopes.length, 'Complete packages must include security observations for every scope.');
  requireValue(Array.isArray(contents) && contents.length === value.files.length, 'Migration binary content count mismatch.');
  value.files.forEach(file => {
    const matches = contents.filter(content => content.fileId === file.id);
    requireValue(matches.length === 1 && matches[0].bytes instanceof Uint8Array && matches[0].bytes.length === file.size &&
      sha256(matches[0].bytes) === file.sha256, 'Missing or changed migration bytes: ' + file.path);
  });
  requireValue(contents.reduce((total, content) => total + content.bytes.length, 0) <= maxDocumentTotalBytes, 'Migration exceeds 100 MB binary contents.');
  requireValue(migrationJsonBytes(value) <= 5000000, 'Migration metadata exceeds the 5 MB manifest budget.');
  requireValue(value.fingerprint === migrationFingerprint(value), 'Manifest fingerprint mismatch.');
}

import { sha256 } from 'js-sha256';
import { clone, equal, newId } from './engine';
import { AccessTransport, AccessPrincipal, AccessCandidate, AccessRole, ManagerAccess, ManagerAccessPlan } from './managerAccess';
import { validateSolutionSecurityRole, validatePrivateFolderLimitedAccessRole } from './SolutionSecurityStore';
import { MakerSource, MakerProjection, MakerConfiguration, MakerConfigurationRecord, MakerPublication, MakerResourceMetadata, MakerStorage, makerProjection } from './MakerStorage';
import { ResolvedTheme, ThemeRelease, validateResolvedTheme, validateThemeRelease } from './themes';
import { storageFieldMatches } from './storageFields';

export interface SharedMakerScope { solutionId: string; destinationWebUrl: string; }
export interface SharedMakerSetupReview { access?: ManagerAccessPlan; preservedRoots?: Object[]; }
export interface SharedMakerAccessReview {
  scope: SharedMakerScope; scopeKey: string; makers: AccessPrincipal[]; readers: AccessPrincipal[];
  roots: Object[]; partitions: { title: string; folderId: number; access?: ManagerAccessPlan }[];
}
export interface SharedMakerPublication {
  formatVersion: number; solutionId: string; scopeKey: string; webUrl: string; publicationId: string;
  releaseId: string; fingerprint: string; resourceCount: number; resourceItemIds: number[];
}
export interface SharedMakerThemePublication {
  formatVersion: number; solutionId: string; scopeKey: string; releaseId: string; publicationId: string; theme: ResolvedTheme;
}
export interface SharedMakerLegacySource {
  webUrl: string; solutionId: string; configurationsTitle: string; configurationsListId: string; metadataTitle: string; metadataListId: string;
}
export interface SharedMakerLegacyConfiguration {
  itemId: number; etag: string; value: MakerConfiguration; settingsJson: string; configurationId: string;
}
export interface SharedMakerLegacyMetadata {
  itemId: number; etag: string; key: string; recordType: string; publicationId: string; releaseId: string; resourceId: string; payloadJson: string;
}
export interface SharedMakerLegacySnapshot {
  source: SharedMakerLegacySource; configurations: SharedMakerLegacyConfiguration[];
  metadata: SharedMakerLegacyMetadata[]; publication: MakerPublication;
}
export interface SharedMakerMigrationReview {
  formatVersion: number; ready: boolean; blockers: string[]; preserved: boolean; migrationId: string;
  scope: SharedMakerScope; source: SharedMakerLegacySource; sourceDigest: string; snapshot: SharedMakerLegacySnapshot;
  targetManifest: { itemId: number; etag: string; fingerprint: string };
  targetAccess: { itemId: number; etag: string; fingerprint: string };
  history: { sourceRetained: boolean; reconstructed: boolean; requiredForCutover: boolean; blockers: string[] };
}
export interface SharedMakerMigrationMapping {
  sourceItemId: number; sourceEtag: string; sourceKey: string; targetItemId: number; targetEtag: string; targetKey: string;
  valueFingerprint: string; legacyConfigurationId?: string; configurationId?: string;
}
export interface SharedMakerMigrationReport {
  formatVersion: number; migrationId: string; sourceDigest: string; scope: SharedMakerScope; source: SharedMakerLegacySource;
  configurations: SharedMakerMigrationMapping[]; metadata: SharedMakerMigrationMapping[];
  manifest: { sourceItemId: number; sourceEtag: string; targetItemId: number; publication: SharedMakerPublication };
  mappingFingerprint: string; cutoverAcknowledged: boolean; legacyPreserved: boolean; automaticRedirect: boolean;
}
export interface SharedMakerMigrationAcknowledgment { migrationId: string; mappingFingerprint: string; retainLegacyHistory: boolean; }
export interface SharedMakerMigrationCutover {
  migrationId: string; mappingFingerprint: string; acknowledged: boolean; legacyPreserved: boolean; automaticRedirect: boolean;
  manifest: { sourceItemId: number; targetItemId: number; targetEtag: string; publicationId: string };
}
export interface Field { name: string; type: string; unique?: boolean; indexed?: boolean; }
export interface NativeList {
  Id: string; Title: string; Description: string; BaseTemplate: number; EnableVersioning: boolean;
  ReadSecurity: number; WriteSecurity: number; EnableFolderCreation: boolean; HasUniqueRoleAssignments: boolean;
  ListItemEntityTypeFullName: string; RootFolder: { ServerRelativeUrl: string };
}
export interface NativeItem {
  Id: number; __metadata: { etag: string }; HasUniqueRoleAssignments: boolean; FileDirRef: string;
  [name: string]: Object;
}
interface NativeField {
  InternalName: string; EntityPropertyName: string; TypeAsString: string; ReadOnlyField: boolean;
  RichText: boolean; AppendOnly: boolean; Indexed: boolean; EnforceUniqueValues: boolean;
}
interface NativeFieldResult { HasException: boolean; }
export interface NativeFolder { Name: string; ServerRelativeUrl: string; ListItemAllFields: { Id: number }; }
interface NativeGrant { PrincipalId: number; RoleDefinitionBindings: { results: AccessRole[] }; }
export interface Container { title: string; fields: Field[]; }
export interface Row { item?: NativeItem; list: NativeList; properties: { [name: string]: string }; }
const maxJson = 55000;
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(title: string): string { return "/web/lists/getByTitle('" + quote(title) + "')"; }
function nativePath(list: NativeList): string {
  if (!/^[a-f0-9-]{36}$/i.test(list.Id)) { throw new Error('Invalid shared Maker native list ID.'); }
  return "/web/lists(guid'" + list.Id + "')";
}
function integer(value: number): void {
  if (typeof value !== 'number' || !isFinite(value) || value <= 0 || Math.floor(value) !== value) {
    throw new Error('Invalid shared Maker native item ID or schema version.');
  }
}
function identity(value: string): void {
  if (typeof value !== 'string' || !/^[a-z0-9][a-z0-9_-]{0,63}$/i.test(value) ||
      /^(?:__proto__|prototype|constructor)$/i.test(value)) { throw new Error('Invalid shared Maker identity.'); }
}
function configurationGuid(value: string): void {
  if (typeof value !== 'string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(value)) {
    throw new Error('Configuration ID must be a canonical lowercase GUID registered by Manager.');
  }
}
function newConfigurationGuid(): string {
  const raw = newId();
  return raw.slice(0, 8) + '-' + raw.slice(8, 12) + '-4' + raw.slice(13, 16) + '-' +
    '89ab'.charAt(parseInt(raw.charAt(16), 16) % 4) + raw.slice(17, 20) + '-' + raw.slice(20);
}
function exactEtag(value: string): void {
  if (typeof value !== 'string' || !value || value === '*' || /[\r\n]/.test(value)) {
    throw new Error('Reload to obtain the exact native ETag.');
  }
}
function nativeValueMatches(actual: Object, expected: Object): boolean {
  return String(actual) === String(expected) || expected === '' && typeof actual === 'object' && !actual;
}
function json(value: Object): string {
  const text = JSON.stringify(value);
  if (!text || text.length > maxJson || /"(?:__proto__|prototype|constructor)"\s*:/.test(text)) {
    throw new Error('Shared Maker JSON is unsafe or exceeds 55,000 characters; nothing was truncated.');
  }
  return text;
}
function scopeValue(value: SharedMakerScope): SharedMakerScope {
  identity(value && value.solutionId);
  if (typeof value.destinationWebUrl !== 'string' || !/^https?:\/\/[^?#]+$/i.test(value.destinationWebUrl) ||
      /[\x00-\x20]/.test(value.destinationWebUrl)) { throw new Error('Select a native destination web URL.'); }
  return { solutionId: value.solutionId, destinationWebUrl: value.destinationWebUrl.replace(/\/+$/, '').toLowerCase() };
}
export function sharedMakerScopeKey(value: SharedMakerScope): string { return sha256(JSON.stringify(scopeValue(value))); }

export class SharedMakerStorage {
  public readonly configurationsTitle: string;
  public readonly metadataTitle: string;
  public readonly themesTitle: string;
  public readonly containers: Container[];
  private marker: string;
  private setupAccess: ManagerAccess;
  private setupReview: SharedMakerSetupReview;
  public constructor(public readonly transport: AccessTransport, public readonly webUrl: string, prefix: string) {
    if (typeof prefix !== 'string' || !/^[a-z][a-z0-9_]{0,39}$/i.test(prefix)) { throw new Error('Choose a readable Maker storage prefix.'); }
    this.configurationsTitle = prefix + 'MakerConfigurations'; this.metadataTitle = prefix + 'MakerMetadata';
    this.themesTitle = prefix + 'MakerThemes'; this.marker = '[SPS-SIM-SHARED-MAKER:1:' + prefix + ']';
    const text = (name: string, indexed: boolean = false, unique: boolean = false): Field => ({ name, type: 'Text', indexed: indexed || unique, unique });
    const common = [text('LookupKey', true, true), text('SolutionId', true), text('ScopeKey', true), text('RecordType', true),
      text('PublicationId', true), text('ReleaseId'), { name: 'PayloadJson', type: 'Note' }];
    this.containers = [
      { title: this.configurationsTitle, fields: common.concat([text('ConfigurationId', true, true), text('ResourceId', true),
        text('ControlType'), text('MetadataPublicationId'), text('LegacyConfigurationId'), { name: 'SchemaVersion', type: 'Number' }]) },
      { title: this.metadataTitle, fields: common.concat([text('ResourceId', true)]) },
      { title: this.themesTitle, fields: common.slice() }
    ];
  }
  public forSolution(solutionId: string, destinationWebUrl: string, source?: () => Promise<MakerSource>): SharedMakerSolution {
    return createSolutionPartition(this, scopeValue({ solutionId, destinationWebUrl }), source);
  }
  public async publishTheme(scope: SharedMakerScope, theme: ResolvedTheme, releaseId: string,
    expectedCurrentEtag?: string): Promise<SharedMakerThemePublication> {
    return this.forSolution(scope.solutionId, scope.destinationWebUrl).publishTheme(theme, releaseId, expectedCurrentEtag);
  }
  public search(query: string): Promise<AccessCandidate[]> { return new ManagerAccess(this.transport, this.webUrl, '', '').search(query); }
  public resolve(candidate: AccessCandidate): Promise<AccessPrincipal> { return new ManagerAccess(this.transport, this.webUrl, '', '').resolve(candidate); }
  public async list(container: Container, required: boolean = true): Promise<NativeList> {
    const rows = await this.transport.collection<NativeList>('/web/lists?$select=Id,Title,Description,BaseTemplate,EnableVersioning,' +
      'ReadSecurity,WriteSecurity,EnableFolderCreation,HasUniqueRoleAssignments,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl' +
      "&$expand=RootFolder&$filter=Title eq '" + quote(container.title) + "'");
    if (!rows.length && !required) { return undefined; }
    const row = rows[0];
    if (rows.length !== 1 || !row.Description || row.Description.indexOf(this.marker + ' ') !== 0 || row.BaseTemplate !== 100 ||
        !row.EnableVersioning || !row.EnableFolderCreation || row.ReadSecurity !== 1 || row.WriteSecurity !== 1 ||
        !row.ListItemEntityTypeFullName || !row.RootFolder || !row.RootFolder.ServerRelativeUrl) {
      throw new Error('Shared Maker storage ownership, versioning, folders or item security drift: ' + container.title);
    }
    nativePath(row); return row;
  }
  public async properties(container: Container, allowMissing: boolean = false): Promise<{ [name: string]: string }> {
    const fields = await this.transport.collection<NativeField>(listPath(container.title) + '/fields');
    const result: { [name: string]: string } = {};
    for (const definition of container.fields) {
      const matches = fields.filter(candidate => storageFieldMatches(candidate, definition.name)), field = matches[0];
      if (!field && allowMissing) { continue; }
      if (matches.length !== 1 || field.TypeAsString !== definition.type || field.ReadOnlyField !== false ||
          definition.type === 'Note' && (field.RichText !== false || field.AppendOnly !== false) ||
          definition.indexed && field.Indexed !== true || definition.unique && field.EnforceUniqueValues !== true ||
          !/^[a-z_][a-z0-9_]{0,127}$/i.test(field.EntityPropertyName) ||
          /^(?:__metadata|__proto__|constructor|prototype|id)$/i.test(field.EntityPropertyName) ||
          Object.keys(result).some(key => result[key].toLowerCase() === field.EntityPropertyName.toLowerCase())) {
        throw new Error('Shared Maker field schema drift: ' + container.title + '/' + definition.name);
      }
      result[definition.name] = field.EntityPropertyName;
    }
    return result;
  }
  public async rootState(container: Container): Promise<Object> {
    const list = await this.list(container);
    const owner = list.Description.match(/ Shared Maker Storage; Administrator ID=([1-9][0-9]*)$/);
    if (!owner) { throw new Error('Shared Maker root administrative ownership must be reviewed and initialized.'); }
    const grants = await this.transport.collection<NativeGrant>(nativePath(list) + '/roleassignments?$expand=RoleDefinitionBindings');
    if (!list.HasUniqueRoleAssignments || !grants.length) { throw new Error('Review administrative shared Maker root access first.'); }
    let administrators = 0;
    grants.forEach(grant => {
      integer(grant.PrincipalId);
      if (!grant.RoleDefinitionBindings || !Array.isArray(grant.RoleDefinitionBindings.results) || !grant.RoleDefinitionBindings.results.length) {
        throw new Error('Unverifiable shared Maker root ACL.');
      }
      grant.RoleDefinitionBindings.results.forEach(role => {
        if (role.RoleTypeKind === 1) { validatePrivateFolderLimitedAccessRole(role); } else {
          validateSolutionSecurityRole(role, 'FullControl');
          if (grant.PrincipalId !== Number(owner[1])) { throw new Error('Shared Maker root has an unreviewed administrative grant.'); }
          administrators++;
        }
      });
    });
    if (!administrators) { throw new Error('Shared Maker roots require an administrative owner.'); }
    return { id: list.Id, grants };
  }
  public async status(): Promise<{ configurations: string; metadata: string; themes: string; ready: boolean }> {
    let ready = true;
    for (const container of this.containers) {
      if (!await this.list(container, false)) { ready = false; continue; }
      await this.properties(container); await this.rootState(container);
    }
    return { configurations: this.configurationsTitle, metadata: this.metadataTitle, themes: this.themesTitle, ready };
  }
  public async reviewSetup(): Promise<SharedMakerSetupReview> {
    this.setupReview = undefined;
    let populated = false;
    for (const container of this.containers) {
      if (await this.list(container, false)) {
        await this.properties(container, true);
        const children = await this.transport.collection<{ Id: number }>(listPath(container.title) + '/items?$select=Id&$top=1');
        if (children.length) { populated = true; }
      }
    }
    if (populated) {
      const preservedRoots: Object[] = [];
      await this.transport.manageLists();
      for (const container of this.containers) {
        const list = await this.list(container);
        await this.transport.managePermissions(nativePath(list));
        preservedRoots.push({ root: await this.rootState(container), fields: await this.properties(container, true) });
      }
      this.setupReview = { preservedRoots }; return clone(this.setupReview);
    }
    const roles = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const contributors = roles.filter(role => role.RoleTypeKind === 3);
    if (contributors.length !== 1) { throw new Error('A unique built-in Contribute role is required.'); }
    validateSolutionSecurityRole(contributors[0], 'Contribute');
    const full = roles.filter(role => role.RoleTypeKind === 5);
    if (full.length !== 1) { throw new Error('A unique native Full Control role is required.'); }
    validateSolutionSecurityRole(full[0], 'FullControl');
    this.setupAccess = new ManagerAccess({ ...this.transport,
      validateRole: (role, readOnly) => validateSolutionSecurityRole(role, readOnly ? 'Read' : 'Contribute') }, this.webUrl, '', '', {
      marker: this.marker, editRoleName: contributors[0].Name, fullPrincipals: [],
      containers: this.containers.map(container => ({ title: container.title, template: 100, roleType: 3,
        readSecurity: 1, writeSecurity: 1, versioning: true }))
    });
    this.setupReview = { access: await this.setupAccess.preview('initialize', []) };
    return clone(this.setupReview);
  }
  public async applySetup(review: SharedMakerSetupReview): Promise<void> {
    if (!this.setupReview || !equal(review, this.setupReview)) { throw new Error('Review shared Maker setup again.'); }
    this.setupReview = undefined;
    if (review.access) { await this.setupAccess.beforeInitialization(review.access); } else {
      const preservedRoots: Object[] = [];
      await this.transport.manageLists();
      for (const container of this.containers) {
        const list = await this.list(container); await this.transport.managePermissions(nativePath(list));
        preservedRoots.push({ root: await this.rootState(container), fields: await this.properties(container, true) });
      }
      if (!equal(preservedRoots, review.preservedRoots)) { throw new Error('Shared Maker roots changed after repair review.'); }
    }
    for (const container of this.containers) {
      if (!await this.list(container, false)) {
        await this.transport.request('/web/lists', 'POST', JSON.stringify({ __metadata: { type: 'SP.List' },
          Title: container.title, Description: this.marker + ' Shared Maker Storage', BaseTemplate: 100,
          EnableVersioning: true, EnableFolderCreation: true, OnQuickLaunch: false }));
      }
      if (review.access) {
        await this.transport.request(listPath(container.title), 'MERGE', JSON.stringify({ __metadata: { type: 'SP.List' },
          Description: this.marker + ' Shared Maker Storage; Administrator ID=' + review.access.administrator.id }), '*');
      }
      const fields = await this.properties(container, true);
      for (const field of container.fields.filter(value => !fields[value.name])) {
        const title = field.name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/\bId\b/g, 'ID').replace(/\bJson\b/g, 'JSON');
        await this.transport.request(listPath(container.title) + '/fields/createFieldAsXml', 'POST', JSON.stringify({
          parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: 8,
            SchemaXml: '<Field Type="' + field.type + '" Name="' + field.name + '" StaticName="' + field.name + '" DisplayName="' + title + '"' +
              (field.type === 'Note' ? ' RichText="FALSE" AppendOnly="FALSE"' : '') +
              (field.indexed ? ' Indexed="TRUE"' : '') + (field.unique ? ' EnforceUniqueValues="TRUE"' : '') + ' />' }
        }));
      }
      await this.properties(container);
    }
    if (review.access) { await this.setupAccess.apply(review.access); }
    await this.status();
  }
  public async folder(container: Container, scopeKey: string): Promise<NativeFolder> {
    const rows = await this.transport.collection<NativeFolder>(listPath(container.title) +
      "/rootFolder/folders?$select=Name,ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields&$filter=Name eq '" + quote(scopeKey) + "'");
    if (rows.length > 1) { throw new Error('Ambiguous shared Maker partition.'); }
    const folder = rows[0];
    if (folder) {
      integer(folder.ListItemAllFields && folder.ListItemAllFields.Id);
      const list = await this.list(container);
      if (folder.Name !== scopeKey || folder.ServerRelativeUrl !== list.RootFolder.ServerRelativeUrl + '/' + scopeKey) {
        throw new Error('Shared Maker partition path drift.');
      }
    }
    return folder;
  }
  public async row(container: Container, scope: SharedMakerScope, key: string): Promise<Row> {
    const properties = await this.properties(container), list = await this.list(container), scopeKey = sharedMakerScopeKey(scope);
    const filter = container.title === this.configurationsTitle && key.indexOf('configuration:') === 0 ?
      properties.ConfigurationId + " eq '" + quote(key.slice('configuration:'.length)) + "' and " +
        properties.ScopeKey + " eq '" + scopeKey + "'" :
      properties.LookupKey + " eq '" + quote(scopeKey + ':' + key) + "'";
    const items = await this.transport.collection<NativeItem>(listPath(container.title) + '/items?$filter=' +
      filter + '&$top=2');
    if (items.length > 1) { throw new Error('Duplicate shared Maker lookup key.'); }
    const item = items[0];
    if (item) {
      integer(item.Id); exactEtag(item.__metadata && item.__metadata.etag);
      if (item[properties.LookupKey] !== scopeKey + ':' + key || item[properties.SolutionId] !== scope.solutionId || item[properties.ScopeKey] !== scopeKey ||
          item.FileDirRef !== list.RootFolder.ServerRelativeUrl + '/' + scopeKey || item.HasUniqueRoleAssignments !== false) {
        throw new Error('Shared Maker row crossed a solution partition or has unique permissions.');
      }
    }
    return { item, properties, list };
  }
  public async write(container: Container, scope: SharedMakerScope, key: string, values: Object, before?: Row, appendOnly: boolean = false): Promise<Row> {
    const row = before || await this.row(container, scope, key), fields = row.properties;
    if (appendOnly && row.item) { throw new Error('An immutable Maker publication row already exists. Review before retrying.'); }
    const data: { [name: string]: Object } = { ...values, SolutionId: scope.solutionId, ScopeKey: sharedMakerScopeKey(scope), LookupKey: sharedMakerScopeKey(scope) + ':' + key };
    if (Object.keys(data).some(name => !fields[name])) { throw new Error('Unsupported shared Maker write field.'); }
    if (row.item) {
      exactEtag(row.item.__metadata.etag);
      const body: { [name: string]: Object } = { __metadata: { type: row.list.ListItemEntityTypeFullName } };
      Object.keys(data).forEach(name => body[fields[name]] = data[name]);
      await this.transport.request(listPath(container.title) + '/items(' + row.item.Id + ')', 'MERGE', JSON.stringify(body), row.item.__metadata.etag);
    } else {
      const folder = await this.folder(container, sharedMakerScopeKey(scope));
      if (!folder) { throw new Error('Review and apply solution-specific Maker partition access first.'); }
      const nativeFields = await this.transport.collection<NativeField>(listPath(container.title) + '/fields');
      const result = await this.transport.request<{
        AddValidateUpdateItemUsingPath?: { results: NativeFieldResult[] }; results?: NativeFieldResult[];
      }>(
        listPath(container.title) + '/AddValidateUpdateItemUsingPath', 'POST', JSON.stringify({
          listItemCreateInfo: { FolderPath: { DecodedUrl: folder.ServerRelativeUrl }, UnderlyingObjectType: 0 },
          formValues: Object.keys(data).map(name => ({
            FieldName: nativeFields.filter(candidate => storageFieldMatches(candidate, name))[0].InternalName,
            FieldValue: String(data[name])
          })),
          bNewDocumentUpdate: false
        }));
      const outcomes = result && (result.results || result.AddValidateUpdateItemUsingPath && result.AddValidateUpdateItemUsingPath.results);
      if (!Array.isArray(outcomes) || !outcomes.length || outcomes.some(value => value.HasException !== false)) {
        throw new Error('Native folder item creation could not be verified. No manifest activation was attempted.');
      }
    }
    const saved = await this.row(container, scope, key);
    if (!saved.item || row.item && saved.item.Id !== row.item.Id ||
        Object.keys(data).some(name => !nativeValueMatches(saved.item[fields[name]], data[name]))) {
      throw new Error('Shared Maker native readback failed; reload before retrying.');
    }
    return saved;
  }
  public async reviewLegacyMigration(legacy: MakerStorage, scope?: SharedMakerScope,
    sourceTransport?: AccessTransport): Promise<SharedMakerMigrationReview> {
    const destination = scopeValue(scope || { solutionId: legacy.solutionId, destinationWebUrl: legacy.webUrl });
    const snapshot = await legacySnapshot(this, legacy, destination, sourceTransport);
    await this.forSolution(destination.solutionId, destination.destinationWebUrl).checkMigrationAccess();
    const targetManifest = migrationManifestToken(await this.row(this.containers[1], destination, 'current'));
    const targetAccess = migrationManifestToken(await this.row(this.containers[1], destination, 'access'));
    const sourceDigest = sha256(JSON.stringify(snapshot));
    const migrationId = sha256(JSON.stringify({ sourceDigest, destination, targetManifest, targetAccess })).slice(0, 32);
    const review: SharedMakerMigrationReview = { formatVersion: 1, ready: true, blockers: [], preserved: true,
      migrationId, scope: destination, source: snapshot.source, sourceDigest, snapshot, targetManifest, targetAccess,
      history: { sourceRetained: true, reconstructed: false, requiredForCutover: false,
        blockers: ['Native historical revisions are not reconstructed. The unchanged legacy lists and native version history remain the history source.'] } };
    for (const configuration of snapshot.configurations) {
      const fields = await this.properties(this.containers[0]);
      const global = await this.transport.collection<NativeItem>(listPath(this.configurationsTitle) + '/items?$filter=' +
        fields.ConfigurationId + " eq '" + configuration.configurationId + "'&$top=2");
      if (global.length > 1 || global.some(value => value[fields.ScopeKey] !== sharedMakerScopeKey(destination))) {
        review.blockers.push('Configuration GUID is already owned by another native destination partition: ' + configuration.configurationId);
      }
      const row = await this.row(this.containers[0], destination, 'configuration:' + configuration.configurationId);
      if (row.item && !migrationValuesMatch(row, migrationConfigurationValues(configuration))) {
        review.blockers.push('Configuration GUID conflicts with an existing destination instance: ' + configuration.configurationId);
      }
    }
    for (const metadata of snapshot.metadata.filter(value => value.recordType === 'resource')) {
      const row = await this.row(this.containers[1], destination, metadata.key);
      if (row.item && !migrationValuesMatch(row, migrationMetadataValues(metadata))) {
        review.blockers.push('Immutable metadata conflicts with the destination: ' + metadata.key);
      }
    }
    review.ready = review.blockers.length === 0;
    return clone(review);
  }
  public async copyLegacyMigration(legacy: MakerStorage, review: SharedMakerMigrationReview,
    sourceTransport?: AccessTransport): Promise<SharedMakerMigrationReport> {
    await validateMigrationReview(this, legacy, review, sourceTransport);
    const container = this.containers[1], prefix = 'migration:' + review.migrationId;
    const completed = await this.row(container, review.scope, prefix + ':copied');
    const intent = await this.row(container, review.scope, prefix + ':activation');
    const current = await this.row(container, review.scope, 'current');
    if (!equal(migrationManifestToken(current), review.targetManifest)) {
      const summary: { publication: SharedMakerPublication } = completed.item && JSON.parse(String(completed.item[completed.properties.PayloadJson]));
      if (!intent.item || !summary || !current.item || !equal(JSON.parse(String(current.item[current.properties.PayloadJson])), summary.publication)) {
        throw new Error('Destination metadata manifest changed after migration review. No copy or cutover was attempted.');
      }
    }
    await migrationJournal(this, review, prefix + ':plan', 'migration-plan', {
      formatVersion: 1, migrationId: review.migrationId, sourceDigest: review.sourceDigest, source: review.source,
      scope: review.scope, targetManifest: review.targetManifest,
      targetAccess: review.targetAccess,
      configurationCount: review.snapshot.configurations.length, metadataCount: review.snapshot.metadata.length
    });
    const configurations: SharedMakerMigrationMapping[] = [], metadata: SharedMakerMigrationMapping[] = [];
    for (const source of review.snapshot.metadata.filter(value => value.recordType === 'resource')) {
      metadata.push(await copyMigrationRow(this, review, container, prefix + ':metadata:' + source.itemId,
        source.key, migrationMetadataValues(source), { sourceItemId: source.itemId, sourceEtag: source.etag, sourceKey: source.key }));
    }
    for (const source of review.snapshot.configurations) {
      await migrationJournal(this, review, 'migration-owner:' + source.configurationId, 'migration-owner', {
        source: review.source, sourceItemId: source.itemId, legacyConfigurationId: source.value.configurationId,
        configurationId: source.configurationId
      });
      configurations.push(await copyMigrationRow(this, review, this.containers[0], prefix + ':configuration:' + source.itemId,
        'configuration:' + source.configurationId, migrationConfigurationValues(source), {
          sourceItemId: source.itemId, sourceEtag: source.etag, sourceKey: source.value.configurationId,
          legacyConfigurationId: source.value.configurationId, configurationId: source.configurationId
        }));
    }
    const sourceManifest = review.snapshot.metadata.filter(value => value.recordType === 'manifest')[0];
    const publication: SharedMakerPublication = { formatVersion: 1, solutionId: review.scope.solutionId,
      scopeKey: sharedMakerScopeKey(review.scope), webUrl: review.scope.destinationWebUrl,
      publicationId: review.snapshot.publication.publicationId, releaseId: review.snapshot.publication.releaseId,
      fingerprint: review.snapshot.publication.fingerprint, resourceCount: review.snapshot.publication.resourceCount,
      resourceItemIds: review.snapshot.publication.resourceItemIds.map(id => {
        const mapping = metadata.filter(value => value.sourceItemId === id);
        if (mapping.length !== 1) { throw new Error('A current legacy metadata native item ID has no unique verified mapping.'); }
        return mapping[0].targetItemId;
      }) };
    const manifest = { sourceItemId: sourceManifest.itemId, sourceEtag: sourceManifest.etag,
      targetItemId: review.targetManifest.itemId, publication };
    const mappingFingerprint = sha256(JSON.stringify({ configurations, metadata, manifest }));
    await validateMigrationReview(this, legacy, review, sourceTransport);
    await migrationJournal(this, review, prefix + ':copied', 'migration-copied', { mappingFingerprint, publication });
    return { formatVersion: 1, migrationId: review.migrationId, sourceDigest: review.sourceDigest, scope: clone(review.scope),
      source: clone(review.source), configurations, metadata, manifest, mappingFingerprint,
      cutoverAcknowledged: false, legacyPreserved: true, automaticRedirect: false };
  }
  public async acknowledgeLegacyCutover(legacy: MakerStorage, review: SharedMakerMigrationReview, report: SharedMakerMigrationReport,
    acknowledgment: SharedMakerMigrationAcknowledgment, sourceTransport?: AccessTransport): Promise<SharedMakerMigrationCutover> {
    if (!acknowledgment || acknowledgment.migrationId !== review.migrationId ||
        acknowledgment.mappingFingerprint !== report.mappingFingerprint || acknowledgment.retainLegacyHistory !== true) {
      throw new Error('Explicitly acknowledge the verified mapping report and retention of legacy native history before cutover.');
    }
    const container = this.containers[1], prefix = 'migration:' + review.migrationId;
    const completed = await this.row(container, review.scope, prefix + ':copied');
    if (!completed.item) { throw new Error('Copy and verify the reviewed legacy migration before acknowledging cutover.'); }
    const verified = await this.copyLegacyMigration(legacy, review, sourceTransport);
    if (!equal(verified, report)) { throw new Error('Migration mappings changed. Review the verified mapping report again.'); }
    const prior = await this.row(container, review.scope, prefix + ':acknowledged');
    let current = await this.row(container, review.scope, 'current');
    if (prior.item) {
      const saved: SharedMakerMigrationCutover = JSON.parse(String(prior.item[prior.properties.PayloadJson]));
      if (!current.item || current.item.Id !== saved.manifest.targetItemId || current.item.__metadata.etag !== saved.manifest.targetEtag ||
          !equal(JSON.parse(String(current.item[current.properties.PayloadJson])), report.manifest.publication)) {
        throw new Error('The acknowledged destination manifest changed. Legacy history remains unchanged; do not replay cutover.');
      }
      return saved;
    }
    const intentKey = prefix + ':activation', intent = await this.row(container, review.scope, intentKey);
    if (intent.item) {
      await migrationJournal(this, review, intentKey, 'migration-activation', {
        mappingFingerprint: report.mappingFingerprint, targetManifest: review.targetManifest,
        publicationFingerprint: sha256(json(report.manifest.publication))
      });
    }
    const alreadyActivated = !!intent.item && !!current.item &&
      equal(JSON.parse(String(current.item[current.properties.PayloadJson])), report.manifest.publication);
    if (!alreadyActivated) {
      if (!equal(migrationManifestToken(current), review.targetManifest)) {
        throw new Error('Destination manifest changed after review. Cutover was not applied.');
      }
      await migrationJournal(this, review, intentKey, 'migration-activation', {
        mappingFingerprint: report.mappingFingerprint, targetManifest: review.targetManifest,
        publicationFingerprint: sha256(json(report.manifest.publication))
      });
      current = await this.write(container, review.scope, 'current', { RecordType: 'manifest',
        PublicationId: report.manifest.publication.publicationId, ReleaseId: report.manifest.publication.releaseId,
        ResourceId: '', PayloadJson: json(report.manifest.publication) }, current);
    }
    const publication = await this.forSolution(review.scope.solutionId, review.scope.destinationWebUrl).publication();
    if (!equal(publication, report.manifest.publication)) { throw new Error('Migration cutover manifest readback failed. Do not redirect legacy consumers.'); }
    const cutover: SharedMakerMigrationCutover = { migrationId: review.migrationId, mappingFingerprint: report.mappingFingerprint,
      acknowledged: true, legacyPreserved: true, automaticRedirect: false,
      manifest: { sourceItemId: report.manifest.sourceItemId, targetItemId: current.item.Id,
        targetEtag: current.item.__metadata.etag, publicationId: publication.publicationId } };
    await migrationJournal(this, review, prefix + ':acknowledged', 'migration-acknowledged', cutover);
    return cutover;
  }
}

export class SharedMakerSolution {
  public readonly scopeKey: string;
  private reviewed: SharedMakerAccessReview;
  private planners: ManagerAccess[] = [];
  public constructor(private storage: SharedMakerStorage, public readonly scope: SharedMakerScope, private source?: () => Promise<MakerSource>) {
    this.scopeKey = sharedMakerScopeKey(scope);
  }
  public async checkMigrationAccess(): Promise<void> {
    await this.storage.transport.manageLists();
    await this.assertPartition(this.storage.containers[0], false);
    await this.assertPartition(this.storage.containers[1], true);
  }
  private async planner(container: Container, folder: NativeFolder, makers: AccessPrincipal[], readers: AccessPrincipal[]): Promise<ManagerAccess> {
    const roles = await this.storage.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const contribute = roles.filter(role => role.RoleTypeKind === 3);
    if (contribute.length !== 1) { throw new Error('A unique built-in Contribute role is required.'); }
    const full = roles.filter(role => role.RoleTypeKind === 5), limited = roles.filter(role => role.RoleTypeKind === 1);
    if (full.length !== 1 || limited.length !== 1) { throw new Error('Native administrative roles are ambiguous.'); }
    validateSolutionSecurityRole(full[0], 'FullControl'); validatePrivateFolderLimitedAccessRole(limited[0]);
    const list = await this.storage.list(container);
    const owner = list.Description.match(/ Shared Maker Storage; Administrator ID=([1-9][0-9]*)$/);
    if (!owner) { throw new Error('Shared Maker root administrative ownership changed.'); }
    const ownerId = Number(owner[1]);
    const ownerRows = await this.storage.transport.request<{
      Id: number; LoginName: string; Title: string; PrincipalType: number;
    }>('/web/siteusers/getbyid(' + ownerId + ')');
    if (!ownerRows || ownerRows.Id !== ownerId || ownerRows.PrincipalType !== 1 || !ownerRows.LoginName || !ownerRows.Title) {
      throw new Error('Shared Maker root administrator identity is unavailable.');
    }
    const administrator: AccessPrincipal = { id: ownerId, loginName: ownerRows.LoginName, title: ownerRows.Title,
      kind: 'user', webUrl: this.storage.webUrl };
    return new ManagerAccess({ ...this.storage.transport,
      validateRole: (role, readOnly) => validateSolutionSecurityRole(role, readOnly ? 'Read' : 'Contribute') },
      this.storage.webUrl, '', '', { containers: [], editRoleName: contribute[0].Name, fullPrincipals: [administrator],
        nativeScope: { path: folder ? nativePath(list) + '/items(' + folder.ListItemAllFields.Id + ')' : '', title: container.title,
          readOnly: container.title !== this.storage.configurationsTitle,
          readPrincipalIds: container.title === this.storage.configurationsTitle ?
            readers.filter(value => !makers.some(other => other.id === value.id)).map(value => value.id).sort((a, b) => a - b) : [] } });
  }
  public async reviewAccess(makers: AccessPrincipal[], readers: AccessPrincipal[]): Promise<SharedMakerAccessReview> {
    this.reviewed = undefined; this.planners = [];
    const roots: Object[] = [], partitions: SharedMakerAccessReview['partitions'] = [];
    for (const container of this.storage.containers) {
      await this.storage.properties(container); roots.push(await this.storage.rootState(container));
      const folder = await this.storage.folder(container, this.scopeKey);
      if (!folder) {
        await this.storage.transport.manageLists();
        await this.storage.transport.managePermissions(nativePath(await this.storage.list(container)));
      }
      const planner = await this.planner(container, folder, makers, readers);
      this.planners.push(planner);
      const audience = makers.concat(readers.filter(value => !makers.some(other => other.id === value.id)));
      partitions.push({ title: container.title, folderId: folder ? folder.ListItemAllFields.Id : 0,
        access: await planner.preview('storage', audience) });
    }
    // Resolve selected identities even when a partition does not yet exist.
    for (const principal of makers.concat(readers)) {
      if (principal.webUrl !== this.storage.webUrl) { throw new Error('Select principals in the native Maker storage web.'); }
      const resolved = await this.storage.resolve({ key: principal.loginName, title: principal.title, kind: principal.kind, id: principal.id });
      if (resolved.id !== principal.id || !equal(resolved, principal)) { throw new Error('Selected Maker principal identity changed.'); }
    }
    if (makers.length > 50 || readers.length > 50 ||
        makers.some((value, index) => makers.some((other, before) => before < index && value.id === other.id)) ||
        readers.some((value, index) => readers.some((other, before) => before < index && value.id === other.id))) {
      throw new Error('Select at most 50 distinct native principals per partition audience.');
    }
    this.reviewed = clone({ scope: this.scope, scopeKey: this.scopeKey, makers, readers, roots, partitions });
    return clone(this.reviewed);
  }
  public async applyAccess(review: SharedMakerAccessReview): Promise<void> {
    if (!this.reviewed || !equal(this.reviewed, review)) { throw new Error('Review solution-specific Maker access again.'); }
    this.reviewed = undefined;
    const fresh = await this.reviewAccess(review.makers, review.readers);
    this.reviewed = undefined;
    if (!equal(fresh, review)) { throw new Error('Native Maker partitions or ACLs changed after review.'); }
    const policy: { title: string; grants: { id: number; roles: number[] }[] }[] = [];
    for (let index = 0; index < this.storage.containers.length; index++) {
      const container = this.storage.containers[index];
      let folder = await this.storage.folder(container, this.scopeKey), planner = this.planners[index];
      let plan = review.partitions[index].access;
      if (!folder) {
        await this.storage.transport.manageLists();
        await this.storage.transport.request(listPath(container.title) + "/rootFolder/folders/add(url='" + this.scopeKey + "')", 'POST');
        folder = await this.storage.folder(container, this.scopeKey);
        if (!folder) { throw new Error('Native partition creation failed; completed partitions remain in place. Review before retrying.'); }
        planner = await this.planner(container, folder, review.makers, review.readers);
        const audience = review.makers.concat(review.readers.filter(value => !review.makers.some(other => other.id === value.id)));
        plan = await planner.preview('storage', audience);
        const reviewedPlan = review.partitions[index].access;
        if (plan.scopes[0].unique || !equal(plan.administrator, reviewedPlan.administrator) ||
            !equal(plan.roles, reviewedPlan.roles) || !equal(plan.principals, reviewedPlan.principals) ||
            !equal(plan.scopes[0].nativeReadRole, reviewedPlan.scopes[0].nativeReadRole) ||
            !equal(plan.scopes[0].readPrincipalIds, reviewedPlan.scopes[0].readPrincipalIds)) {
          throw new Error('A new Maker partition acquired unreviewed permissions or identities. Review again before granting access.');
        }
      }
      await planner.apply(plan);
      policy.push({ title: container.title, grants: [{ id: plan.administrator.id, roles: [plan.roles.full.Id] }]
        .concat(plan.principals.filter(value => value.id !== plan.administrator.id)
          .map(value => ({ id: value.id, roles: [(plan.fullPrincipalIds || []).indexOf(value.id) >= 0 ?
            plan.roles.full.Id : (plan.scopes[0].readPrincipalIds || []).indexOf(value.id) >= 0 ?
              plan.scopes[0].nativeReadRole.Id : plan.roles.read.Id] }))).sort((a, b) => a.id - b.id) });
    }
    await this.storage.write(this.storage.containers[1], this.scope, 'access', { RecordType: 'access', PayloadJson: json(policy) });
  }
  private async assertPartition(container: Container, readOnly: boolean): Promise<void> {
    await this.storage.rootState(container); await this.storage.properties(container);
    const folder = await this.storage.folder(container, this.scopeKey);
    if (!folder) { throw new Error('Review solution-specific shared Maker access first.'); }
    const list = await this.storage.list(container), path = nativePath(list) + '/items(' + folder.ListItemAllFields.Id + ')';
    const state = await this.storage.transport.request<{ HasUniqueRoleAssignments: boolean }>(path + '?$select=HasUniqueRoleAssignments');
    const grants = await this.storage.transport.collection<NativeGrant>(path + '/roleassignments?$expand=RoleDefinitionBindings');
    if (!state.HasUniqueRoleAssignments || !grants.length) { throw new Error('Maker partition must have reviewed unique native access.'); }
    grants.forEach(grant => {
      integer(grant.PrincipalId);
      if (!grant.RoleDefinitionBindings || !Array.isArray(grant.RoleDefinitionBindings.results) || !grant.RoleDefinitionBindings.results.length) {
        throw new Error('Unverifiable native partition ACL.');
      }
      grant.RoleDefinitionBindings.results.forEach(role => {
        if (role.RoleTypeKind !== 5 && role.RoleTypeKind !== 2 && (readOnly || role.RoleTypeKind !== 3)) {
          throw new Error('The Maker partition requires native Read or Contribute, not a substituted role.');
        }
        validateSolutionSecurityRole(role, role.RoleTypeKind === 5 ? 'FullControl' : role.RoleTypeKind === 2 ? 'Read' : 'Contribute');
      });
    });
    const policyRow = await this.storage.row(this.storage.containers[1], this.scope, 'access');
    if (!policyRow.item || policyRow.item[policyRow.properties.RecordType] !== 'access') {
      throw new Error('Review and apply the exact native Maker partition audiences first.');
    }
    const policy: { title: string; grants: { id: number; roles: number[] }[] }[] =
      JSON.parse(String(policyRow.item[policyRow.properties.PayloadJson]));
    const expected = policy.filter(value => value.title === container.title);
    const actual = grants.map(value => ({ id: value.PrincipalId, roles: value.RoleDefinitionBindings.results.map(role => role.Id).sort() }))
      .sort((a, b) => a.id - b.id);
    if (expected.length !== 1 || !equal(expected[0].grants, actual)) { throw new Error('Native Maker ACL differs from the exact reviewed audience.'); }
    const fields = await this.storage.properties(container);
    const children = await this.storage.transport.collection<NativeItem>(listPath(container.title) + '/items?$select=Id,FileDirRef,HasUniqueRoleAssignments&$filter=' +
      fields.ScopeKey + " eq '" + this.scopeKey + "'");
    children.forEach(item => {
      integer(item.Id);
      if (item.HasUniqueRoleAssignments !== false || item.FileDirRef !== folder.ServerRelativeUrl) {
        throw new Error('Maker partition has a uniquely secured or misplaced record.');
      }
    });
  }
  public async previewMetadata(): Promise<MakerProjection> {
    if (!this.source) { throw new Error('A published solution source is required for Maker metadata.'); }
    const source = await this.source();
    if (source.solution.id !== this.scope.solutionId) { throw new Error('Maker metadata source belongs to another solution.'); }
    return makerProjection(source, this.scope.destinationWebUrl);
  }
  public async publication(): Promise<SharedMakerPublication> {
    const container = this.storage.containers[1], row = await this.storage.row(container, this.scope, 'current');
    if (!row.item) { throw new Error('Publish shared Maker metadata first.'); }
    const value: SharedMakerPublication = JSON.parse(String(row.item[row.properties.PayloadJson]));
    identity(value.publicationId); identity(value.releaseId);
    if (value.formatVersion !== 1 || value.solutionId !== this.scope.solutionId || value.scopeKey !== this.scopeKey ||
        value.webUrl !== this.scope.destinationWebUrl || row.item[row.properties.RecordType] !== 'manifest' ||
        row.item[row.properties.PublicationId] !== value.publicationId || row.item[row.properties.ReleaseId] !== value.releaseId ||
        !/^[a-f0-9]{64}$/.test(value.fingerprint) || !Array.isArray(value.resourceItemIds) ||
        value.resourceCount !== value.resourceItemIds.length ||
        value.resourceItemIds.some((id, index) => value.resourceItemIds.indexOf(id) !== index)) { throw new Error('Invalid scoped Maker metadata manifest.'); }
    value.resourceItemIds.forEach(integer); return value;
  }
  public async publishMetadata(expected: MakerProjection): Promise<SharedMakerPublication> {
    const container = this.storage.containers[1];
    await this.storage.transport.manageLists(); await this.assertPartition(container, true);
    const current = await this.previewMetadata();
    if (!equal(current, expected)) { throw new Error('Maker metadata review is stale.'); }
    const manifest = await this.storage.row(container, this.scope, 'current'), publicationId = newId(), resourceItemIds: number[] = [];
    for (const resource of current.resources) {
      const row = await this.storage.write(container, this.scope, publicationId + ':' + resource.resourceId, {
        RecordType: 'resource', PublicationId: publicationId, ReleaseId: current.releaseId, ResourceId: resource.resourceId, PayloadJson: json(resource)
      }, undefined, true);
      resourceItemIds.push(row.item.Id);
    }
    if (!equal(current, await this.previewMetadata())) { throw new Error('Maker source changed; appended rows remain inactive.'); }
    const publication: SharedMakerPublication = { formatVersion: 1, solutionId: this.scope.solutionId, scopeKey: this.scopeKey,
      webUrl: this.scope.destinationWebUrl, publicationId, releaseId: current.releaseId, fingerprint: current.fingerprint,
      resourceCount: resourceItemIds.length, resourceItemIds };
    await this.storage.write(container, this.scope, 'current', { RecordType: 'manifest', PublicationId: publicationId,
      ReleaseId: current.releaseId, ResourceId: '', PayloadJson: json(publication) }, manifest);
    if (!equal(publication, await this.publication())) { throw new Error('Maker manifest activation readback failed.'); }
    return publication;
  }
  private validateConfiguration(value: MakerConfiguration): void {
    configurationGuid(value && value.configurationId); identity(value.resourceId); identity(value.controlType);
    identity(value.metadataPublicationId); integer(value.schemaVersion);
    if (value.schemaVersion > 2147483647 || !value.settings || typeof value.settings !== 'object' || Array.isArray(value.settings)) {
      throw new Error('Invalid Maker configuration schema or settings.');
    }
    json(value.settings);
  }
  public async readConfiguration(configurationId: string): Promise<MakerConfigurationRecord> {
    configurationGuid(configurationId);
    const row = await this.storage.row(this.storage.containers[0], this.scope, 'configuration:' + configurationId);
    if (!row.item) { return undefined; }
    const fields = row.properties, item = row.item;
    const text = (name: string): string => {
      const fieldValue = item[fields[name]];
      if (typeof fieldValue !== 'string') { throw new Error('Invalid shared Maker configuration field: ' + name); }
      return fieldValue;
    };
    if (typeof item[fields.SchemaVersion] !== 'number') { throw new Error('Invalid shared Maker schema version.'); }
    const value: MakerConfiguration = { configurationId: text('ConfigurationId'), resourceId: text('ResourceId'),
      controlType: text('ControlType'), metadataPublicationId: text('MetadataPublicationId'),
      schemaVersion: Number(item[fields.SchemaVersion]), settings: JSON.parse(text('PayloadJson')) };
    this.validateConfiguration(value);
    if (value.configurationId !== configurationId || item[fields.RecordType] !== 'configuration') {
      throw new Error('Configuration identity drift.');
    }
    return { value, itemId: item.Id, etag: item.__metadata.etag };
  }
  public async registerConfiguration(value: {
    resourceId: string; controlType: string; schemaVersion: number; metadataPublicationId: string; settings: Object;
  }, configurationId?: string): Promise<MakerConfigurationRecord> {
    await this.storage.transport.manageLists();
    await this.assertPartition(this.storage.containers[0], false);
    return this.persistConfiguration({ ...clone(value), configurationId: configurationId || newConfigurationGuid() }, undefined, true);
  }
  public async saveConfiguration(value: MakerConfiguration, expectedEtag: string): Promise<MakerConfigurationRecord> {
    exactEtag(expectedEtag); return this.persistConfiguration(clone(value), expectedEtag, false);
  }
  private async persistConfiguration(value: MakerConfiguration, expectedEtag: string, registration: boolean): Promise<MakerConfigurationRecord> {
    this.validateConfiguration(value);
    value = { configurationId: value.configurationId, resourceId: value.resourceId, controlType: value.controlType,
      metadataPublicationId: value.metadataPublicationId, schemaVersion: value.schemaVersion, settings: clone(value.settings) };
    const publication = await this.publication();
    if (publication.publicationId !== value.metadataPublicationId) { throw new Error('Maker metadata changed; reload before saving.'); }
    const metadata = await this.storage.row(this.storage.containers[1], this.scope, publication.publicationId + ':' + value.resourceId);
    if (!metadata.item || metadata.item[metadata.properties.RecordType] !== 'resource' ||
        metadata.item[metadata.properties.ResourceId] !== value.resourceId || publication.resourceItemIds.indexOf(metadata.item.Id) < 0) {
      throw new Error('Select a resource in the scoped current Maker metadata.');
    }
    const container = this.storage.containers[0], key = 'configuration:' + value.configurationId;
    const before = await this.storage.row(container, this.scope, key);
    if (registration && before.item) {
      const registered = await this.readConfiguration(value.configurationId);
      if (equal(registered.value, value)) { return registered; }
      throw new Error('This configuration GUID is already registered to another instance or value.');
    }
    if (registration ? !!before.item : !before.item || before.item.__metadata.etag !== expectedEtag) {
      throw new Error('Configuration changed or is not registered. Reload; no overwrite was attempted.');
    }
    if (before.item && (before.item[before.properties.ResourceId] !== value.resourceId ||
        before.item[before.properties.ControlType] !== value.controlType)) {
      throw new Error('A registered instance cannot change its logical resource or control identity.');
    }
    await this.storage.write(container, this.scope, key, { RecordType: 'configuration', ConfigurationId: value.configurationId,
      ResourceId: value.resourceId, ControlType: value.controlType, SchemaVersion: value.schemaVersion,
      MetadataPublicationId: value.metadataPublicationId, PayloadJson: json(value.settings) }, before);
    const saved = await this.readConfiguration(value.configurationId);
    if (!saved || !equal(saved.value, value)) { throw new Error('Configuration native readback failed.'); }
    return saved;
  }
  public async publishTheme(theme: ResolvedTheme, releaseId: string, expectedCurrentEtag?: string): Promise<SharedMakerThemePublication> {
    identity(releaseId); validateResolvedTheme(theme, this.scope.solutionId);
    await this.storage.transport.manageLists(); await this.assertPartition(this.storage.containers[2], true);
    const container = this.storage.containers[2], before = await this.storage.row(container, this.scope, 'current');
    if (expectedCurrentEtag !== undefined && expectedCurrentEtag !== (before.item ? before.item.__metadata.etag : '')) {
      throw new Error('Runtime theme changed after review. Review again before publishing; no snapshot was appended.');
    }
    const publication: SharedMakerThemePublication = { formatVersion: 1, solutionId: this.scope.solutionId, scopeKey: this.scopeKey,
      releaseId, publicationId: newId(), theme: clone(theme) };
    const release: ThemeRelease = { formatVersion: 1, solutionId: this.scope.solutionId, releaseId, theme: clone(theme) };
    validateThemeRelease(release, this.scope.solutionId, releaseId);
    await this.storage.write(container, this.scope, publication.publicationId, { RecordType: 'theme',
      PublicationId: publication.publicationId, ReleaseId: releaseId, PayloadJson: json(release) }, undefined, true);
    await this.storage.write(container, this.scope, 'current', { RecordType: 'manifest',
      PublicationId: publication.publicationId, ReleaseId: releaseId, PayloadJson: json(publication) }, before);
    const verified = await this.runtimeTheme(releaseId);
    if (!equal(verified, publication)) { throw new Error('Runtime theme activation readback failed.'); }
    return verified;
  }
  public async runtimeTheme(releaseId?: string): Promise<SharedMakerThemePublication> {
    if (releaseId) { identity(releaseId); }
    const container = this.storage.containers[2], row = await this.storage.row(container, this.scope, 'current');
    if (!row.item) { throw new Error('No runtime theme has been explicitly published for this destination.'); }
    const publication: SharedMakerThemePublication = JSON.parse(String(row.item[row.properties.PayloadJson]));
    identity(publication.publicationId); identity(publication.releaseId);
    validateResolvedTheme(publication.theme, this.scope.solutionId);
    if (publication.formatVersion !== 1 || publication.solutionId !== this.scope.solutionId || publication.scopeKey !== this.scopeKey ||
        releaseId && publication.releaseId !== releaseId || row.item[row.properties.RecordType] !== 'manifest' ||
        row.item[row.properties.PublicationId] !== publication.publicationId || row.item[row.properties.ReleaseId] !== publication.releaseId) {
      throw new Error('Runtime theme manifest identity or release does not match.');
    }
    const snapshot = await this.storage.row(container, this.scope, publication.publicationId);
    const release: ThemeRelease = snapshot.item && JSON.parse(String(snapshot.item[snapshot.properties.PayloadJson]));
    validateThemeRelease(release, this.scope.solutionId, publication.releaseId);
    if (!snapshot.item || snapshot.item[snapshot.properties.RecordType] !== 'theme' ||
        snapshot.item[snapshot.properties.PublicationId] !== publication.publicationId ||
        snapshot.item[snapshot.properties.ReleaseId] !== publication.releaseId ||
        !equal(release.theme, publication.theme)) {
      throw new Error('Runtime theme snapshot readback failed.');
    }
    return publication;
  }
}
function createSolutionPartition(storage: SharedMakerStorage, scope: SharedMakerScope,
  source?: () => Promise<MakerSource>): SharedMakerSolution {
  return new SharedMakerSolution(storage, scope, source);
}
function migrationManifestToken(row: Row): { itemId: number; etag: string; fingerprint: string } {
  return row.item ? { itemId: row.item.Id, etag: row.item.__metadata.etag,
    fingerprint: sha256(String(row.item[row.properties.PayloadJson])) } : { itemId: 0, etag: '', fingerprint: '' };
}
function migrationValuesMatch(row: Row, values: { [name: string]: Object }): boolean {
  return !!row.item && Object.keys(values).every(name => nativeValueMatches(row.item[row.properties[name]], values[name]));
}
function migrationConfigurationValues(source: SharedMakerLegacyConfiguration): { [name: string]: Object } {
  return { RecordType: 'configuration', ConfigurationId: source.configurationId, LegacyConfigurationId: source.value.configurationId,
    ResourceId: source.value.resourceId, ControlType: source.value.controlType, SchemaVersion: source.value.schemaVersion,
    MetadataPublicationId: source.value.metadataPublicationId, PayloadJson: source.settingsJson };
}
function migrationMetadataValues(source: SharedMakerLegacyMetadata): { [name: string]: Object } {
  return { RecordType: 'resource', PublicationId: source.publicationId, ReleaseId: source.releaseId,
    ResourceId: source.resourceId, PayloadJson: source.payloadJson };
}
function migrationKeys(value: Object, allowed: string[], label: string): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => allowed.indexOf(key) < 0)) {
    throw new Error('Legacy migration refused non-whitelisted ' + label + '.');
  }
}
function legacyResource(source: SharedMakerLegacyMetadata): void {
  const resource: MakerResourceMetadata = JSON.parse(source.payloadJson);
  migrationKeys(resource, ['resourceId', 'name', 'kind', 'url', 'listId', 'fields', 'views'], 'resource metadata');
  if (resource.resourceId !== source.resourceId || typeof resource.name !== 'string' || typeof resource.url !== 'string' ||
      ['list', 'library'].indexOf(resource.kind) < 0 || !Array.isArray(resource.fields) || !Array.isArray(resource.views) ||
      resource.listId !== undefined && !/^[a-f0-9-]{36}$/i.test(resource.listId)) {
    throw new Error('Legacy resource metadata identity or shape is invalid.');
  }
  resource.fields.forEach(field => {
    migrationKeys(field, ['id', 'internalName', 'title', 'type', 'description', 'required', 'indexed',
      'choices', 'defaultValue', 'lookupResourceId', 'lookupField', 'dateTimeFormat', 'userSelectionMode', 'noteTextMode',
      'enforceUniqueValues', 'readOnly'], 'resource field');
    const values = field as { [name: string]: Object };
    if (typeof values.internalName !== 'string' || typeof values.title !== 'string' || typeof values.type !== 'string' ||
        typeof values.readOnly !== 'boolean' || Object.keys(values).some(key => key === 'choices' ?
          !Array.isArray(values[key]) || (values[key] as Object[]).some(choice => typeof choice !== 'string') :
          ['string', 'boolean', 'number'].indexOf(typeof values[key]) < 0)) { throw new Error('Legacy field metadata contains unsupported nested values.'); }
  });
  resource.views.forEach(view => {
    migrationKeys(view, ['id', 'title', 'fields'], 'resource view');
    if (typeof view.id !== 'string' || typeof view.title !== 'string' || !Array.isArray(view.fields) ||
        view.fields.some(field => typeof field !== 'string')) { throw new Error('Invalid legacy metadata view.'); }
  });
  json(resource);
}
async function legacyProperties(transport: AccessTransport, title: string, definitions: Field[]): Promise<{ [name: string]: string }> {
  const fields = await transport.collection<NativeField>(listPath(title) + '/fields'), properties: { [name: string]: string } = {};
  for (const definition of definitions) {
    const matches = fields.filter(candidate => storageFieldMatches(candidate, definition.name)), field = matches[0];
    if (matches.length !== 1 || field.TypeAsString !== definition.type || field.ReadOnlyField !== false ||
        definition.type === 'Note' && (field.RichText !== false || field.AppendOnly !== false) ||
        definition.indexed && field.Indexed !== true || definition.unique && field.EnforceUniqueValues !== true ||
        !/^[a-z_][a-z0-9_]{0,127}$/i.test(field.EntityPropertyName) ||
        /^(?:__metadata|__proto__|constructor|prototype|id)$/i.test(field.EntityPropertyName) ||
        Object.keys(properties).some(key => properties[key].toLowerCase() === field.EntityPropertyName.toLowerCase())) {
      throw new Error('Legacy migration source field schema drift: ' + title + '/' + definition.name);
    }
    properties[definition.name] = field.EntityPropertyName;
  }
  return properties;
}
async function legacySnapshot(storage: SharedMakerStorage, legacy: MakerStorage, scope: SharedMakerScope,
  sourceTransport?: AccessTransport): Promise<SharedMakerLegacySnapshot> {
  const normalize = (url: string): string => url.replace(/\/+$/, '').toLowerCase();
  const transport = sourceTransport || (normalize(legacy.webUrl) === normalize(storage.webUrl) ? storage.transport : undefined);
  if (!transport) { throw new Error('Provide the native legacy storage web transport explicitly for a cross-web migration.'); }
  if (scope.solutionId !== legacy.solutionId || scope.destinationWebUrl !== normalize(legacy.webUrl)) {
    throw new Error('Legacy migration must retain its solution and native business destination; only the Maker storage web may change.');
  }
  await transport.manageLists();
  const web = await transport.request<{ Url: string }>('/web?$select=Url');
  if (!web || normalize(web.Url) !== normalize(legacy.webUrl)) { throw new Error('Legacy migration transport targets a different native web.'); }
  const status = await legacy.status();
  if (!status.ready) { throw new Error('Legacy storage must be complete and verified before migration. No source was changed.'); }
  const text = (name: string, indexed: boolean = false, unique: boolean = false): Field => ({ name, type: 'Text', indexed: indexed || unique, unique });
  const definitions = [
    { title: legacy.configurationsTitle, fields: [text('ConfigurationId', true, true), text('ResourceId', true), text('ControlType'),
      text('MetadataPublicationId'), { name: 'SchemaVersion', type: 'Number' }, { name: 'SettingsJson', type: 'Note' }] },
    { title: legacy.metadataTitle, fields: [text('MetadataKey', true, true), text('PublicationId', true), text('ResourceId', true),
      text('ReleaseId'), text('RecordType', true), { name: 'PayloadJson', type: 'Note' }] }
  ];
  const lists: NativeList[] = [], rows: NativeItem[][] = [], maps: { [name: string]: string }[] = [];
  for (const definition of definitions) {
    const matches = await transport.collection<NativeList>('/web/lists?$select=Id,Title,Description,BaseTemplate,EnableVersioning,ReadSecurity,WriteSecurity' +
      "&$filter=Title eq '" + quote(definition.title) + "'");
    const list = matches[0];
    if (matches.length !== 1 || !list.Description || list.Description.indexOf('[SPS-SIM-MAKER:1:') !== 0 ||
        list.Description.indexOf(':' + legacy.solutionId + '] ') < 0 || list.BaseTemplate !== 100 || !list.EnableVersioning ||
        list.ReadSecurity !== 1 || list.WriteSecurity !== 1) { throw new Error('Legacy migration source ownership or native versioning drift.'); }
    nativePath(list); await transport.managePermissions(nativePath(list));
    const properties = await legacyProperties(transport, definition.title, definition.fields);
    const items = await transport.collection<NativeItem>(listPath(definition.title) +
      '/items?$select=Id,HasUniqueRoleAssignments,' + Object.keys(properties).map(name => properties[name]).join(',') + '&$top=200');
    items.forEach(item => {
      integer(item.Id); exactEtag(item.__metadata && item.__metadata.etag);
      if (item.HasUniqueRoleAssignments !== false || items.some(other => other !== item && other.Id === item.Id)) {
        throw new Error('Legacy migration source contains uniquely secured or duplicate native rows. Review native access first.');
      }
    });
    lists.push(list); rows.push(items.sort((left, right) => left.Id - right.Id)); maps.push(properties);
  }
  const source: SharedMakerLegacySource = { webUrl: legacy.webUrl, solutionId: legacy.solutionId,
    configurationsTitle: legacy.configurationsTitle, configurationsListId: lists[0].Id,
    metadataTitle: legacy.metadataTitle, metadataListId: lists[1].Id };
  const fieldText = (item: NativeItem, properties: { [name: string]: string }, name: string, allowEmpty: boolean = false): string => {
    const value = item[properties[name]];
    if (allowEmpty && typeof value === 'object' && !value) { return ''; }
    if (typeof value !== 'string') { throw new Error('Legacy migration source has an invalid ' + name + '.'); }
    return value;
  };
  const metadata: SharedMakerLegacyMetadata[] = rows[1].map(item => {
    const properties = maps[1];
    const value = { itemId: item.Id, etag: item.__metadata.etag, key: fieldText(item, properties, 'MetadataKey'),
      recordType: fieldText(item, properties, 'RecordType'), publicationId: fieldText(item, properties, 'PublicationId'),
      releaseId: fieldText(item, properties, 'ReleaseId'), resourceId: fieldText(item, properties, 'ResourceId', true),
      payloadJson: fieldText(item, properties, 'PayloadJson') };
    identity(value.publicationId); identity(value.releaseId); json(JSON.parse(value.payloadJson));
    if (value.recordType === 'resource') {
      identity(value.resourceId);
      if (value.key !== value.publicationId + ':' + value.resourceId) { throw new Error('Legacy metadata lookup key does not match its immutable identities.'); }
      legacyResource(value);
    } else if (value.recordType !== 'manifest' || value.key !== 'current' || value.resourceId !== '') {
      throw new Error('Legacy metadata contains an unsupported or ambiguous record.');
    }
    return value;
  });
  if (metadata.some((value, index) => metadata.some((other, before) => before < index && value.key === other.key))) {
    throw new Error('Duplicate legacy metadata lookup key.');
  }
  const publication = await legacy.publication(), manifests = metadata.filter(value => value.recordType === 'manifest');
  if (manifests.length !== 1 || !equal(JSON.parse(manifests[0].payloadJson), publication) ||
      manifests[0].publicationId !== publication.publicationId || manifests[0].releaseId !== publication.releaseId) {
    throw new Error('Legacy current manifest changed or is ambiguous during review.');
  }
  publication.resourceItemIds.forEach(itemId => {
    if (metadata.filter(value => value.itemId === itemId && value.recordType === 'resource' &&
        value.publicationId === publication.publicationId && value.releaseId === publication.releaseId).length !== 1) {
      throw new Error('Legacy current manifest contains an unmapped native metadata item ID.');
    }
  });
  const configurations: SharedMakerLegacyConfiguration[] = [];
  for (const item of rows[0]) {
    const properties = maps[0], legacyId = fieldText(item, properties, 'ConfigurationId');
    identity(legacyId);
    const record = await legacy.readConfiguration(legacyId);
    const raw: MakerConfiguration = { configurationId: legacyId, resourceId: fieldText(item, properties, 'ResourceId'),
      controlType: fieldText(item, properties, 'ControlType'), metadataPublicationId: fieldText(item, properties, 'MetadataPublicationId'),
      schemaVersion: Number(item[properties.SchemaVersion]), settings: JSON.parse(fieldText(item, properties, 'SettingsJson')) };
    if (typeof item[properties.SchemaVersion] !== 'number' || !record || record.itemId !== item.Id ||
        record.etag !== item.__metadata.etag || !equal(record.value, raw)) {
      throw new Error('A legacy configuration changed during exact-ETag review.');
    }
    json(raw.settings);
    if (metadata.filter(value => value.recordType === 'resource' && value.publicationId === raw.metadataPublicationId &&
        value.resourceId === raw.resourceId).length !== 1) { throw new Error('A legacy configuration references missing or ambiguous immutable metadata.'); }
    const hash = sha256(JSON.stringify({ source, scope, legacyId }));
    const configurationId = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(legacyId) ? legacyId.toLowerCase() :
      hash.slice(0, 8) + '-' + hash.slice(8, 12) + '-4' + hash.slice(13, 16) + '-' +
        '89ab'.charAt(parseInt(hash.charAt(16), 16) % 4) + hash.slice(17, 20) + '-' + hash.slice(20, 32);
    configurationGuid(configurationId);
    if (configurations.some(value => value.value.configurationId === legacyId || value.configurationId === configurationId)) {
      throw new Error('Duplicate legacy configuration or canonical destination GUID.');
    }
    configurations.push({ itemId: item.Id, etag: item.__metadata.etag, value: record.value,
      settingsJson: fieldText(item, properties, 'SettingsJson'), configurationId });
  }
  return { source, configurations, metadata, publication };
}
async function validateMigrationReview(storage: SharedMakerStorage, legacy: MakerStorage, review: SharedMakerMigrationReview,
  sourceTransport?: AccessTransport): Promise<void> {
  if (!review || review.formatVersion !== 1 || !review.ready || review.blockers.length || !review.preserved ||
      !equal(scopeValue(review.scope), review.scope) || !/^[a-f0-9]{32}$/.test(review.migrationId) ||
      review.sourceDigest !== sha256(JSON.stringify(review.snapshot)) || !equal(review.source, review.snapshot.source) ||
      review.migrationId !== sha256(JSON.stringify({ sourceDigest: review.sourceDigest, destination: review.scope,
        targetManifest: review.targetManifest, targetAccess: review.targetAccess })).slice(0, 32)) {
    throw new Error('Review the exact legacy migration again before copying or cutover.');
  }
  const current = await legacySnapshot(storage, legacy, review.scope, sourceTransport);
  if (!equal(current, review.snapshot)) { throw new Error('Legacy source IDs, contents or exact ETags changed after review. No cutover is permitted.'); }
  await storage.forSolution(review.scope.solutionId, review.scope.destinationWebUrl).checkMigrationAccess();
  const access = migrationManifestToken(await storage.row(storage.containers[1], review.scope, 'access'));
  if (!equal(access, review.targetAccess)) { throw new Error('Destination native audiences changed after migration review. Review access and migration again.'); }
}
async function migrationJournal(storage: SharedMakerStorage, review: SharedMakerMigrationReview, key: string, type: string, value: Object): Promise<Row> {
  const container = storage.containers[1], row = await storage.row(container, review.scope, key);
  const values = { RecordType: type, PublicationId: review.snapshot.publication.publicationId,
    ReleaseId: review.snapshot.publication.releaseId, ResourceId: '', PayloadJson: json(value) };
  if (row.item) {
    if (!migrationValuesMatch(row, values)) { throw new Error('Immutable migration journal conflicts with the reviewed source or mapping.'); }
    return row;
  }
  return storage.write(container, review.scope, key, values, row, true);
}
async function copyMigrationRow(storage: SharedMakerStorage, review: SharedMakerMigrationReview, container: Container,
  journalKey: string, targetKey: string, values: { [name: string]: Object },
  source: { sourceItemId: number; sourceEtag: string; sourceKey: string; legacyConfigurationId?: string; configurationId?: string }
): Promise<SharedMakerMigrationMapping> {
  const ledger = await storage.row(storage.containers[1], review.scope, journalKey);
  let target = await storage.row(container, review.scope, targetKey);
  if (target.item && !migrationValuesMatch(target, values)) { throw new Error('A migration target row changed or conflicts; no overwrite was attempted.'); }
  if (ledger.item) {
    const existingMapping: SharedMakerMigrationMapping = JSON.parse(String(ledger.item[ledger.properties.PayloadJson]));
    const expected = { ...source, targetItemId: existingMapping.targetItemId, targetEtag: existingMapping.targetEtag, targetKey,
      valueFingerprint: sha256(JSON.stringify(values)) };
    if (!target.item || target.item.Id !== existingMapping.targetItemId || target.item.__metadata.etag !== existingMapping.targetEtag ||
        !equal(existingMapping, expected)) { throw new Error('A copied migration row changed its native ID, exact ETag or reviewed mapping.'); }
    await migrationJournal(storage, review, journalKey, 'migration-mapping', existingMapping);
    return existingMapping;
  }
  if (!target.item) { target = await storage.write(container, review.scope, targetKey, values, target, true); }
  const mapping: SharedMakerMigrationMapping = { ...source, targetItemId: target.item.Id,
    targetEtag: target.item.__metadata.etag, targetKey, valueFingerprint: sha256(JSON.stringify(values)) };
  await migrationJournal(storage, review, journalKey, 'migration-mapping', mapping);
  return mapping;
}

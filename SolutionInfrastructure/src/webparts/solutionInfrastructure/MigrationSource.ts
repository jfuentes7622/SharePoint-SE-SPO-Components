import { sha256 } from 'js-sha256';
import { Binding, SolutionDefinition, FieldDefinition, PageRegistration, clone, dataFields, documentExtensions, maxDocumentTotalBytes } from './engine';
import { SolutionPackage, DocumentContent, verifyPackage } from './solutionPackage';
import { MigrationManifest, MigrationPrincipal, MigrationResource, MigrationRow, MigrationValue, MigrationFileContent,
  MigrationSecurity, MigrationGrant, MigrationAudit, migrationPath, migrationSourcePath, migrationFingerprint, migrationJsonBytes, migrationLimitations,
  maxMigrationRows, maxMigrationFiles, validateMigration } from './migrationModel';
import { migrationMarkerId, migrationRows } from './MigrationRestore';

export interface MigrationSourceTransport {
  webUrl: string;
  request<T>(path: string): Promise<T>;
  collection<T>(path: string): Promise<T[]>;
  readFile(url: string, size: number, etag: string): Promise<Uint8Array>;
}
interface NativeField {
  Id: string; InternalName: string; EntityPropertyName: string; TypeAsString: string;
  ReadOnlyField: boolean; Hidden: boolean; FromBaseType: boolean; SchemaXml: string;
  Description?: string; Indexed?: boolean; EnforceUniqueValues?: boolean;
}
interface NativeList { Id: string; ItemCount: number; BaseTemplate: number; LastItemModifiedDate: string; RootFolder: { ServerRelativeUrl: string };
  ContentTypesEnabled?: boolean; ForceCheckout?: boolean; EnableModeration?: boolean; }
interface NativeRow {
  Id: number; FSObjType: number; FileRef?: string; HasUniqueRoleAssignments: boolean; __metadata: { etag: string };
  [key: string]: Object | string | number | boolean;
}
interface NativeFile { ETag: string; Length: string; ServerRelativeUrl: string; }
interface NativePrincipal { Id: number; Title: string; LoginName: string; PrincipalType: number; }
interface NativeAssignment { Member: NativePrincipal; RoleDefinitionBindings: { results: { Name: string; BasePermissions: { Low: string; High: string } }[] }; }
interface Collection<T> { results: T[]; __next?: string; }
interface Observation { path: string; collection: boolean; limit: number; fingerprint: string; }
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(id: string): string {
  if (!/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(id)) { throw new Error('Migration requires a verified native list identity.'); }
  return "/web/lists(guid'" + id + "')";
}
function filePath(url: string): string { return "/web/getFileByServerRelativeUrl('" + quote(url) + "')"; }
function sorted<T>(values: T[]): T[] {
  return values.slice().sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right)));
}
function digest(value: Object): string { return sha256(JSON.stringify(value)); }
function positive(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && value <= 2147483647 && Math.floor(value) === value; }
function fail(scope: string, reason: string): never { throw new Error('Current-state migration blocked at ' + scope + ': ' + reason); }

export class MigrationSource {
  private observations: Observation[] = [];
  private manifest: MigrationManifest;
  private binaries: MigrationFileContent[];
  private binaryBytes: number;
  private capturedRows: number;
  private metadataBytes: number;
  private memberships: number;
  private grants: number;
  private active: boolean = false;
  private contentOnly: boolean = false;
  private auditUsers: { [id: string]: NativePrincipal } = {};
  public constructor(private transport: MigrationSourceTransport,
    private capturePage: (page: PageRegistration, solution: SolutionDefinition, uploads: DocumentContent[], bindings: Binding[]) => Promise<PageRegistration>,
    private verifyDependencies: (solution: SolutionDefinition) => Promise<string[]>) {}
  private async collection<T>(path: string, limit: number): Promise<T[]> {
    let rows: T[] = []; let next = path.replace(/\$top=\d+/, '$top=100'); const visited: string[] = []; let size = 0;
    while (next) {
      if (visited.indexOf(next) >= 0) { fail(path, 'SharePoint returned a cyclic continuation.'); }
      visited.push(next);
      const page = await this.transport.request<Collection<T>>(next);
      if (!page || !Array.isArray(page.results) || page.results.length > limit - rows.length) {
        fail(path, 'Collection is malformed or exceeds the measured capture limit of ' + limit + '. No rows were truncated.');
      }
      size += migrationJsonBytes(page.results);
      if (size > 5000000) { fail(path, 'Measured collection metadata exceeds the 5 MB capture budget.'); }
      rows = rows.concat(page.results);
      if (page.__next) {
        const base = this.transport.webUrl + '/_api';
        if (typeof page.__next !== 'string' || page.__next.indexOf(base + '/') !== 0) { fail(path, 'Continuation escaped the source web.'); }
        next = page.__next.slice(base.length);
      } else { next = ''; }
    }
    return rows;
  }
  private async observe<T>(path: string, collection: boolean = false, limit: number = 5000): Promise<T> {
    const value = collection ? sorted(await this.collection<Object>(path, limit)) : await this.transport.request<Object>(path);
    this.observations.push({ path, collection, limit, fingerprint: digest(value) });
    return value as T;
  }
  private reserveMetadata(value: Object): void {
    this.metadataBytes += migrationJsonBytes(value);
    if (this.metadataBytes > 4500000) { fail('metadata', 'Captured row/security metadata exceeds its 4.5 MB budget, reserving space for the manifest and identities.'); }
  }
  private async principal(native: NativePrincipal): Promise<string> {
    if (!native || !positive(native.Id) || typeof native.Title !== 'string' ||
      [1, 8].indexOf(native.PrincipalType) < 0 || native.PrincipalType === 1 && typeof native.LoginName !== 'string') {
      fail('security', 'A principal is unresolved or is an unsupported directory/security-group type. Map it explicitly before complete migration.');
    }
    const key = (native.PrincipalType === 8 ? 'group:' : 'user:') + native.Id;
    const previous = this.manifest.principals.filter(value => value.key === key)[0];
    if (previous) { return key; }
    if (this.manifest.principals.length >= 5000) { fail('security', 'More than 5,000 observed principals.'); }
    const principal: MigrationPrincipal = { key, kind: native.PrincipalType === 8 ? 'group' : 'user',
      name: native.Title, login: native.LoginName || '', members: [] };
    this.manifest.principals.push(principal);
    if (native.PrincipalType === 8 && !this.contentOnly) {
      const members = await this.observe<NativePrincipal[]>('/web/sitegroups/getbyid(' + native.Id +
        ')/users?$select=Id,Title,LoginName,PrincipalType&$top=5000', true);
      for (const member of members) {
        this.memberships++;
        if (this.memberships > 5000) { fail('security', 'More than 5,000 group membership observations.'); }
        if (member.PrincipalType !== 1) { fail(native.Title, 'A nested/directory-group membership requires an explicit destination mapping.'); }
        principal.members.push(await this.principal(member));
      }
      this.reserveMetadata(principal);
      principal.members.sort();
    }
    return key;
  }
  private async security(scope: string, path: string): Promise<void> {
    const native = await this.observe<{ HasUniqueRoleAssignments: boolean }>(path + '?$select=HasUniqueRoleAssignments');
    if (!native || typeof native.HasUniqueRoleAssignments !== 'boolean') { fail(scope, 'Security inheritance could not be verified.'); }
    const assignments = await this.observe<NativeAssignment[]>(path + '/roleassignments?$expand=Member,RoleDefinitionBindings&$top=5000', true);
    const grants: MigrationGrant[] = [];
    for (const assignment of assignments) {
      this.grants++;
      if (this.grants > 5000) { fail(scope, 'More than 5,000 ACL grant observations.'); }
      if (!assignment.RoleDefinitionBindings || !Array.isArray(assignment.RoleDefinitionBindings.results) ||
        !assignment.RoleDefinitionBindings.results.length) { fail(scope, 'An ACL has no verifiable native permission levels.'); }
      grants.push({ principal: await this.principal(assignment.Member), roles: assignment.RoleDefinitionBindings.results.map(role => {
        if (!role.BasePermissions) { fail(scope, 'Native permission mask is missing.'); }
        return { name: role.Name, low: String(role.BasePermissions.Low), high: String(role.BasePermissions.High) };
      }).sort((left, right) => left.name.localeCompare(right.name)) });
    }
    const observation: MigrationSecurity = { scope, unique: native.HasUniqueRoleAssignments,
      grants: grants.sort((left, right) => left.principal.localeCompare(right.principal)) };
    this.manifest.security.push(observation);
    this.reserveMetadata(observation);
  }
  private async fieldValue(field: FieldDefinition, raw: Object | string | number | boolean, bindings: Binding[]): Promise<MigrationValue> {
    if (raw === undefined) { fail(field.internalName, 'SharePoint omitted a selected field.'); }
    if (typeof raw === 'object' && !raw) {
      if (field.required || field.type === 'Boolean') { fail(field.internalName, 'A required/Boolean value cannot be empty.'); }
      return { clear: true };
    }
    if (field.type === 'Lookup') {
      if (!positive(raw as number)) { fail(field.internalName, 'Only single-value, solution-local lookups are supported.'); }
      if (!bindings.some(binding => binding.resourceId === field.lookupResourceId)) { fail(field.internalName, 'The lookup target has no selected-target binding.'); }
      return { lookup: { resourceId: field.lookupResourceId, sourceId: raw as number } };
    }
    if (field.type === 'User') {
      if (!positive(raw as number)) { fail(field.internalName, 'Only single-value user fields are supported.'); }
      const native = await this.observe<NativePrincipal>('/web/getuserbyid(' + raw + ')?$select=Id,Title,LoginName,PrincipalType');
      return { principals: [await this.principal(native)] };
    }
    if (field.type === 'URL') {
      const value = raw as { Url?: string; Description?: string };
      if (!value || typeof value.Url !== 'string' || typeof value.Description !== 'string') { fail(field.internalName, 'Unresolved URL value.'); }
      return { url: value.Url, description: value.Description };
    }
    if (field.type === 'MultiChoice') {
      const value = raw as { results?: string[] };
      if (!value || !Array.isArray(value.results)) { fail(field.internalName, 'Invalid multi-choice envelope.'); }
      return value.results;
    }
    if (typeof raw !== 'string' && typeof raw !== 'number' && typeof raw !== 'boolean') { fail(field.internalName, 'Unsupported native field value.'); }
    return raw as string | number | boolean;
  }
  private async file(resourceId: string, sourceItemId: number, kind: 'attachment' | 'file', path: string, url: string): Promise<void> {
    migrationPath(path);
    migrationSourcePath(url, this.transport.webUrl);
    const resource = this.manifest.resources.filter(value => value.resourceId === resourceId)[0];
    if (!resource || url !== resource.sourceRoot + (kind === 'attachment' ? '/Attachments/' + sourceItemId : '') + '/' + path) {
      fail(path, 'File escaped its registered resource/item.');
    }
    const extension = path.slice(path.lastIndexOf('.') + 1).toLowerCase();
    if (documentExtensions.indexOf(extension) < 0) { fail(path, 'This file type is outside the supported document/file migration allowlist.'); }
    if (this.manifest.files.length >= maxMigrationFiles) { fail(path, 'More than 500 migration files.'); }
    const native = await this.observe<NativeFile>(filePath(url) + '?$select=ETag,Length,ServerRelativeUrl');
    if (!native || native.ServerRelativeUrl !== url || typeof native.ETag !== 'string' || typeof native.Length !== 'string' ||
      !/^\d+$/.test(native.Length)) { fail(path, 'File identity, length or ETag could not be verified.'); }
    const size = Number(native.Length);
    if (size > 20000000 || size + this.binaryBytes > maxDocumentTotalBytes) {
      fail(path, 'Measured binary size exceeds 20 MB per file or the 100 MB combined package budget; no content was dropped.');
    }
    const bytes = await this.transport.readFile(url, size, native.ETag);
    if (!(bytes instanceof Uint8Array) || bytes.length !== size) { fail(path, 'File response did not match its observed length.'); }
    const hash = sha256(bytes); const id = sha256(resourceId + ':' + sourceItemId + ':' + kind + ':' + path).slice(0, 32);
    this.manifest.files.push({ id, resourceId, sourceItemId, kind, path, sourceUrl: url, etag: native.ETag, size, sha256: hash });
    this.binaries.push({ fileId: id, bytes }); this.binaryBytes += size;
  }
  private async resource(solution: SolutionDefinition, resourceId: string, bindings: Binding[]): Promise<void> {
    const design = solution.resources.filter(value => value.id === resourceId)[0];
    const bound = bindings.filter(value => value.resourceId === resourceId);
    if (bound.length !== 1) { fail(design.name, 'Exactly one registered selected-target binding is required.'); }
    const path = listPath(bound[0].listId);
    const native = await this.observe<NativeList>(path + '?$select=Id,ItemCount,BaseTemplate,LastItemModifiedDate,RootFolder/ServerRelativeUrl,ContentTypesEnabled,ForceCheckout,EnableModeration&$expand=RootFolder');
    if (!native || typeof native.Id !== 'string' || native.Id.toLowerCase() !== bound[0].listId.toLowerCase() ||
      native.BaseTemplate !== (design.kind === 'list' ? 100 : 101) || !native.RootFolder ||
      !isFinite(native.ItemCount) || native.ItemCount < 0 || native.ItemCount > maxMigrationRows - this.capturedRows) {
      fail(design.name, 'Native type/identity is unsupported or the measured row count exceeds the 5,000-row package budget.');
    }
    if (native.ContentTypesEnabled || native.ForceCheckout || native.EnableModeration) {
      fail(design.name, 'Custom content-type selection, required checkout and moderation/publishing are outside current-state migration support.');
    }
    const fields = await this.observe<NativeField[]>(path +
      '/fields?$select=Id,InternalName,EntityPropertyName,TypeAsString,ReadOnlyField,Hidden,FromBaseType,SchemaXml,Description,Indexed,EnforceUniqueValues&$top=5000', true);
    migrationSourcePath(native.RootFolder.ServerRelativeUrl, this.transport.webUrl);
    const schema = dataFields(design);
    if (schema.some(field => field.internalName === 'SIMMigrationKey')) {
      fail(design.name, 'SIMMigrationKey is reserved coordination metadata and cannot also be a portable business field.');
    }
    const marker = fields.filter(field => field.InternalName === 'SIMMigrationKey')[0];
    if (marker && (marker.Id.toLowerCase() !== migrationMarkerId(solution.id, resourceId) || marker.TypeAsString !== 'Text' ||
      marker.ReadOnlyField || marker.Hidden || marker.Indexed !== true || marker.EnforceUniqueValues !== true ||
      marker.Description !== 'SolutionInfrastructure migration identity ' + solution.id + ':' + resourceId)) {
      fail(design.name, 'The migration identity field has an unverified claim. It cannot be silently excluded from capture.');
    }
    const unexpected = fields.filter(field => field !== marker && !field.ReadOnlyField && !field.Hidden && !field.FromBaseType &&
      !schema.some(expected => expected.internalName === field.InternalName));
    if (unexpected.length) { fail(design.name, 'Writable fields are not in the solution definition: ' + unexpected.map(field => field.InternalName).join(', ') + '. Recapture/review the schema first.'); }
    const selected = schema.map(field => {
      const actual = fields.filter(value => value.InternalName === field.internalName);
      if (actual.length !== 1 || actual[0].TypeAsString !== field.type || actual[0].ReadOnlyField ||
        !/^[A-Za-z_][A-Za-z0-9_]*$/.test(actual[0].EntityPropertyName)) { fail(design.name + '/' + field.internalName, 'Missing, changed or unsupported writable field.'); }
      if ((field.type === 'Lookup' || field.type === 'User') && /\bMult\s*=\s*['"]TRUE['"]/i.test(actual[0].SchemaXml)) {
        fail(design.name + '/' + field.internalName, 'Multi-value lookups/users require a separately supported mapping.');
      }
      return { definition: field, property: actual[0].EntityPropertyName + (field.type === 'Lookup' || field.type === 'User' ? 'Id' : '') };
    });
    if (this.contentOnly && schema.some(field => field.id !== '$title' && (!bound[0].fields[field.id] ||
      !fields.some(nativeField => nativeField.InternalName === field.internalName &&
        nativeField.Id.toLowerCase() === bound[0].fields[field.id].id.toLowerCase())))) {
      fail(design.name, 'Acquired source column identities changed. Recapture at the source before copying content.');
    }
    const preserve = this.contentOnly && design.preserveMetadata === true;
    const columns = ['Id', 'FSObjType', 'FileRef', 'HasUniqueRoleAssignments'].concat(selected.map(field => field.property))
      .concat(preserve ? ['Created', 'Modified', 'AuthorId', 'EditorId'] : []);
    const rows = await this.observe<NativeRow[]>(path + '/items?$select=' + columns.join(',') + '&$orderby=Id&$top=5000', true, maxMigrationRows - this.capturedRows);
    if (rows.length !== native.ItemCount) { fail(design.name, 'Native ItemCount differs from enumerated items. Check permissions, folders or concurrent edits.'); }
    const captured: MigrationResource = { resourceId, sourceListId: native.Id, sourceRoot: native.RootFolder.ServerRelativeUrl,
      schema: digest(fields), itemCount: rows.length, rows: [] };
    this.manifest.resources.push(captured); this.capturedRows += rows.length;
    for (const row of rows) {
      if (!positive(row.Id) || !row.__metadata || typeof row.__metadata.etag !== 'string' ||
        typeof row.HasUniqueRoleAssignments !== 'boolean' || row.HasUniqueRoleAssignments) {
        fail(design.name, 'An item has missing identity/ETag, unreadable security or unique child permissions. Explicit child security mapping is required.');
      }
      if (design.kind === 'list' && row.FSObjType !== 0 || design.kind === 'library' && [0, 1].indexOf(row.FSObjType) < 0) {
        fail(design.name, 'List folders or unsupported file-system objects are not supported.');
      }
      const kind = design.kind === 'list' ? 'item' : row.FSObjType === 1 ? 'folder' : 'file';
      const root = captured.sourceRoot + '/';
      if (kind !== 'item' && (typeof row.FileRef !== 'string' || row.FileRef.indexOf(root) !== 0)) { fail(design.name, 'Library entry escaped its managed root.'); }
      const item: MigrationRow = { sourceId: row.Id, etag: row.__metadata.etag, kind,
        path: kind === 'item' ? '' : row.FileRef.slice(root.length), values: {} };
      for (const field of selected) { item.values[field.definition.id] = await this.fieldValue(field.definition, row[field.property], bindings); }
      if (preserve) { item.audit = await this.audit(row); }
      this.reserveMetadata(item); captured.rows.push(item);
      if (kind === 'file') { await this.file(resourceId, row.Id, 'file', item.path, row.FileRef); }
      if (kind === 'item') {
        const attachments = await this.observe<{ FileName: string; ServerRelativeUrl: string }[]>(path + '/items(' + row.Id + ')/AttachmentFiles?$select=FileName,ServerRelativeUrl&$top=500', true, maxMigrationFiles);
        for (const attachment of attachments) { await this.file(resourceId, row.Id, 'attachment', attachment.FileName, attachment.ServerRelativeUrl); }
      }
    }
    if (!this.contentOnly) { await this.security('resource:' + resourceId, path); }
  }
  private async audit(row: NativeRow): Promise<MigrationAudit> {
    const result: MigrationAudit = { warnings: [] };
    for (const pair of [{ source: 'Created', target: 'created' }, { source: 'Modified', target: 'modified' }]) {
      const value = row[pair.source];
      if (typeof value === 'string' && isFinite(Date.parse(value)) && /^\d{4}-\d\d-\d\dT.*(?:Z|[+-]\d\d:\d\d)$/.test(value)) {
        result[pair.target as 'created' | 'modified'] = value;
      } else { result.warnings.push(pair.source + ' could not be read; destination metadata will be used.'); }
    }
    for (const pair of [{ source: 'AuthorId', target: 'author' }, { source: 'EditorId', target: 'editor' }]) {
      try {
        if (!positive(row[pair.source] as number)) { throw new Error('Source user identity is unavailable.'); }
        const key = String(row[pair.source]);
        const user = this.auditUsers[key] ||
          await this.observe<NativePrincipal>('/web/getuserbyid(' + row[pair.source] + ')?$select=Id,Title,LoginName,PrincipalType');
        if (!user || user.PrincipalType !== 1 || typeof user.LoginName !== 'string' || !user.LoginName) { throw new Error('Source user login is unavailable.'); }
        this.auditUsers[key] = user;
        result[pair.target as 'author' | 'editor'] = user.LoginName;
      } catch (error) {
        console.error('[SolutionInfrastructure] Optional source metadata preservation could not read ' + pair.source, error);
        result.warnings.push(pair.source + ' could not be read; the destination operator will be used.');
      }
    }
    return result;
  }
  private async verifyStable(): Promise<void> {
    for (const observation of this.observations) {
      const current = observation.collection ? sorted(await this.collection<Object>(observation.path, observation.limit)) :
        await this.transport.request<Object>(observation.path);
      if (digest(current) !== observation.fingerprint) { fail(observation.path, 'Source changed during capture. Export again after coordinating writers; no complete snapshot was emitted.'); }
    }
  }
  public async capture(value: SolutionPackage, bindings: Binding[], contentOnly: boolean = false): Promise<SolutionPackage> {
    if (this.active) { fail('export', 'A source capture is already in progress.'); }
    this.active = true;
    this.contentOnly = contentOnly;
    try {
      verifyPackage(value);
      if (value.migration) { fail('export', 'Choose the saved solution/source target, not a previously captured migration archive.'); }
      const result = { ...value, solution: clone(value.solution), contents: value.contents.slice() };
      if (!contentOnly && result.solution.prerequisites.length) {
        fail('dependencies', 'Free-text prerequisites cannot be automatically certified. Resolve and document their portable replacements before a complete capture.');
      }
      const dependencies = contentOnly ? [] : await this.verifyDependencies(result.solution);
      if (!Array.isArray(dependencies) || dependencies.length) {
        fail('dependencies', 'Required controls or external dependencies are unresolved: ' + (dependencies || []).join('; '));
      }
      this.observations = []; this.binaries = []; this.capturedRows = 0; this.metadataBytes = 0; this.memberships = 0; this.grants = 0;
      this.auditUsers = {};
      this.binaryBytes = value.contents.reduce((total, content) => total + content.bytes.length, 0) +
        (value.issueAttachments || []).reduce((total, content) => total + content.bytes.length, 0);
      const identity = await this.observe<{ Id: string }>('/web?$select=Id');
      const site = await this.observe<{ Id: string }>('/site?$select=Id');
      this.manifest = { formatVersion: 1, solutionId: value.solution.id,
        ...(contentOnly ? { scope: 'deploymentContent' as 'deploymentContent' } : {}),
        source: { webUrl: this.transport.webUrl, siteId: site.Id, webId: identity.Id, capturedAt: new Date().toISOString() },
        completeness: 'complete', omissions: [], limitations: migrationLimitations.slice(),
        resources: [], files: [], principals: [], security: [], pageIds: [], dependencies: [], fingerprint: '' };
      const resources = result.solution.resources.filter(resource => !contentOnly || resource.includeData === true);
      if (contentOnly && !resources.length) { fail('selection', 'Mark at least one acquired resource for deployment content.'); }
      for (const resource of resources) { await this.resource(result.solution, resource.id, bindings); }
      for (let index = 0; !contentOnly && index < result.solution.pages.length; index++) {
        const previous = result.solution.pages[index];
        migrationSourcePath(previous.serverRelativeUrl, this.transport.webUrl);
        await this.observe<NativeFile>(filePath(previous.serverRelativeUrl) + '?$select=ETag,Length,ServerRelativeUrl');
        const uploads: DocumentContent[] = [];
        const page = await this.capturePage(previous, result.solution, uploads, bindings);
        if (!page.snapshot || page.snapshot.issues.length) { fail(previous.title, 'Page capture has unresolved portability/dependency findings.'); }
        page.id = previous.id; result.solution.pages[index] = page;
        uploads.forEach(content => {
          if (!result.contents.some(existing => existing.document.id === content.document.id)) {
            result.contents.push(content); result.solution.documents = (result.solution.documents || []).concat([content.document]);
            this.binaryBytes += content.bytes.length;
          }
        });
        if (this.binaryBytes > maxDocumentTotalBytes) { fail(previous.title, 'Page assets exceed the 100 MB combined binary budget.'); }
        const native = await this.observe<{ Id: number; ParentList: { Id: string } }>(filePath(previous.serverRelativeUrl) +
          '/ListItemAllFields?$select=Id,ParentList/Id&$expand=ParentList');
        if (!native || !positive(native.Id) || !native.ParentList) { fail(previous.title, 'Native page list-item identity is unavailable.'); }
        await this.security('page:' + page.id, listPath(native.ParentList.Id) + '/items(' + native.Id + ')');
        this.manifest.pageIds.push(page.id);
      }
      const remainingDependencies = contentOnly ? [] : await this.verifyDependencies(result.solution);
      if (!Array.isArray(remainingDependencies) || remainingDependencies.length) {
        fail('dependencies', 'Required dependencies changed during capture. Review and export again.');
      }
      migrationRows(this.manifest);
      const sourceRoot = new URL(this.transport.webUrl).pathname.replace(/\/$/, '') + '/';
      const mappedRoots = this.manifest.resources.map(resource => resource.sourceRoot).concat(result.solution.pages.map(page => page.serverRelativeUrl));
      this.manifest.resources.forEach(resource => resource.rows.forEach(row => Object.keys(row.values).forEach(id => {
        const field = dataFields(result.solution.resources.filter(candidate => candidate.id === resource.resourceId)[0]).filter(candidate => candidate.id === id)[0];
        const raw = row.values[id]; const link = raw as { url?: string };
        if (field.type === 'URL' && link && link.url) {
          const parsed = new URL(link.url, this.transport.webUrl);
          if (parsed.origin === new URL(this.transport.webUrl).origin && parsed.pathname.indexOf(sourceRoot) === 0 &&
            (parsed.search || parsed.hash || !mappedRoots.some(root => parsed.pathname === root || parsed.pathname.indexOf(root + '/') === 0))) {
            fail(field.internalName, 'Source-local URL contains an unmapped path or native item-ID query/fragment requiring separately supported relocation.');
          }
        } else if (typeof raw === 'string' && (raw.indexOf(this.transport.webUrl) >= 0 || raw.indexOf(sourceRoot) >= 0)) {
          fail(field.internalName, 'Text/HTML embeds a source-local reference requiring separately supported relocation.');
        }
      })));
      await this.verifyStable();
      this.manifest.fingerprint = migrationFingerprint(this.manifest);
      validateMigration(this.manifest, result.solution, this.binaries);
      const captured: SolutionPackage = { ...result, migration: this.manifest, migrationFiles: this.binaries };
      verifyPackage(captured);
      return captured;
    } finally { this.active = false; }
  }
}

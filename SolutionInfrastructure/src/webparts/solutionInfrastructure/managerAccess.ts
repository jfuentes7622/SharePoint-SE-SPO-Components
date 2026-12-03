import { parseReporterPublication, privateDocumentFilename } from './reporterDocuments';
import { StorageField, storageFieldMatches, storageFieldProperties } from './storageFields';

export interface AccessPrincipal {
  id: number; loginName: string; title: string; kind: 'user' | 'group'; webUrl: string;
}
export interface AccessCandidate { key: string; title: string; kind: 'user' | 'group'; id?: number; }
export interface HostingPage { webUrl: string; listId: string; itemId: number; url: string; }
interface PrincipalRow { Id: number; LoginName: string; Title: string; PrincipalType: number; }
export interface AccessRole {
  Id: number; Name: string; RoleTypeKind: number;
  BasePermissions: { Low: string | number; High: string | number };
}
interface AssignmentRow { PrincipalId: number; Member: { Title: string }; RoleDefinitionBindings: { results: AccessRole[] }; }
export interface AccessAssignment { id: number; title: string; roles: { id: number; title: string }[]; }
interface StorageList { Id: string; Title: string; Description: string; BaseTemplate: number; HasUniqueRoleAssignments: boolean; ReadSecurity?: number; WriteSecurity?: number; EnableVersioning?: boolean; }
interface SharedDocumentItem {
  [name: string]: string | { Length: string | number } | { etag: string };
  FileLeafRef: string; File: { Length: string | number }; __metadata: { etag: string };
}
interface PublicationItem { [name: string]: string | { etag: string }; __metadata: { etag: string }; }
export interface AccessScope {
  title: string; path: string; id: string; page: boolean; unique: boolean; children: number[]; assignments: AccessAssignment[];
  editRole?: AccessRole;
  readPrincipalIds?: number[];
  nativeReadRole?: AccessRole;
  documentProperties?: { [name: string]: string };
  missingFields?: string[];
  sharedDocuments?: { itemId: number; etag: string; publication: string; assignments: AccessAssignment[]; reporters: number[]; readRole: number }[];
}
export interface ManagerAccessPlan {
  mode: 'initialize' | 'storage'; principals: AccessPrincipal[]; administrator: AccessPrincipal;
  roles: { full: AccessRole; edit: AccessRole; read?: AccessRole; limited: AccessRole }; scopes: AccessScope[]; page?: HostingPage;
  fullPrincipalIds?: number[];
  schemaRepairOnly?: boolean;
}
export interface AccessStorageOptions {
  containers: { title: string; template: number; roleName?: string; roleType?: number; readSecurity?: number; writeSecurity?: number; versioning?: boolean }[];
  editRoleName: string; fullPrincipals: AccessPrincipal[];
  marker?: string;
  nativeScope?: { path: string; title: string; readOnly: boolean; readPrincipalIds?: number[] };
}
export interface AccessTransport {
  request<T>(path: string, method?: string, body?: string, etag?: string): Promise<T>;
  collection<T>(path: string): Promise<T[]>;
  managePermissions(path: string): Promise<void>;
  manageLists(): Promise<void>;
  validateRole(role: AccessRole, readOnly: boolean): void;
}
function copy<T>(value: T): T { return JSON.parse(JSON.stringify(value)); }
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function integer(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && Math.floor(value) === value; }
function guid(value: string): string {
  if (!/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value)) { throw new Error('Invalid storage/page list ID.'); }
  return value;
}
function same(left: Object, right: Object): boolean { return JSON.stringify(left) === JSON.stringify(right); }

export class ManagerAccess {
  private approved: ManagerAccessPlan;
  public constructor(private transport: AccessTransport, public readonly webUrl: string, private prefix: string, private definitionsName: string,
    private options?: AccessStorageOptions) {}

  private principal(row: PrincipalRow, kind: 'user' | 'group'): AccessPrincipal {
    if (!row || !integer(row.Id) || !row.LoginName || !row.Title ||
      (kind === 'group' ? row.PrincipalType !== 8 : row.PrincipalType !== 1 && row.PrincipalType !== 4)) {
      throw new Error('SharePoint returned an unsupported or unresolved user/group.');
    }
    return { id: row.Id, loginName: row.LoginName, title: row.Title, kind, webUrl: this.webUrl };
  }

  public async search(query: string): Promise<AccessCandidate[]> {
    if (typeof query !== 'string' || query.length > 200 || /[\x00-\x1f]/.test(query)) { throw new Error('Enter a search of at most 200 characters.'); }
    const filter = query.trim() ? "&$filter=substringof('" + quote(query.trim()) + "',Title)" : '';
    const groups = await this.transport.request<{ results: PrincipalRow[] }>('/web/sitegroups?$select=Id,Title,LoginName,PrincipalType&$top=25' + filter);
    const users = await this.transport.request<{ results: PrincipalRow[] }>('/web/siteusers?$select=Id,Title,LoginName,PrincipalType&$top=25' + filter);
    if (!groups || !Array.isArray(groups.results) || !users || !Array.isArray(users.results)) { throw new Error('Unexpected site users/groups response.'); }
    const result: AccessCandidate[] = groups.results.map(row => {
      const value = this.principal(row, 'group'); return { key: value.loginName, title: value.title, kind: value.kind, id: value.id };
    });
    users.results.filter(row => row.PrincipalType === 1 || row.PrincipalType === 4).forEach(row => {
      const value = this.principal(row, 'user'); result.push({ key: value.loginName, title: value.title, kind: value.kind, id: value.id });
    });
    if (query.trim().length >= 2) {
      const response = await this.transport.request<{ ClientPeoplePickerSearchUser: string }>(
        '/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser', 'POST', JSON.stringify({
          queryParams: { __metadata: { type: 'SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters' },
            AllowEmailAddresses: true, AllowMultipleEntities: true, AllUrlZones: false, MaximumEntitySuggestions: 25,
            PrincipalSource: 15, PrincipalType: 5, QueryString: query.trim() }
        }));
      if (!response || typeof response.ClientPeoplePickerSearchUser !== 'string') { throw new Error('Unexpected SharePoint people search response.'); }
      const matches: { Key: string; DisplayText: string; EntityType: string; IsResolved: boolean }[] = JSON.parse(response.ClientPeoplePickerSearchUser);
      if (!Array.isArray(matches)) { throw new Error('Unexpected SharePoint people search results.'); }
      matches.filter(row => row.IsResolved && (row.EntityType === 'User' || row.EntityType === 'SecGroup')).forEach(row => {
        if (!row.Key || !row.DisplayText) { throw new Error('SharePoint returned an invalid people search result.'); }
        result.push({ key: row.Key, title: row.DisplayText, kind: 'user' });
      });
    }
    return result.filter((value, index) => !result.some((other, before) => before < index && other.kind === value.kind && other.key.toLowerCase() === value.key.toLowerCase()));
  }

  public async resolve(candidate: AccessCandidate): Promise<AccessPrincipal> {
    if (!candidate || typeof candidate.key !== 'string' || !candidate.key || candidate.key.length > 1000 ||
      /[\x00-\x1f]/.test(candidate.key) || ['user', 'group'].indexOf(candidate.kind) < 0) { throw new Error('Select a valid SharePoint user/group.'); }
    let row: PrincipalRow;
    if (candidate.kind === 'group') {
      if (!integer(candidate.id)) { throw new Error('Select a site group returned by this site.'); }
      row = await this.transport.request<PrincipalRow>('/web/sitegroups/getbyid(' + candidate.id + ')');
    } else {
      row = await this.transport.request<PrincipalRow>('/web/ensureuser', 'POST', JSON.stringify({ logonName: candidate.key }));
    }
    const principal = this.principal(row, candidate.kind);
    if (principal.loginName.toLowerCase() !== candidate.key.toLowerCase()) { throw new Error('The selected principal resolved to a different account. Search and select it again.'); }
    return principal;
  }

  private async principals(values: AccessPrincipal[]): Promise<AccessPrincipal[]> {
    if (!Array.isArray(values) || values.length > 50) { throw new Error('Select at most 50 users/groups.'); }
    const result: AccessPrincipal[] = [];
    for (const value of values) {
      if (!value || value.webUrl !== this.webUrl || !integer(value.id) || ['user', 'group'].indexOf(value.kind) < 0 ||
        typeof value.loginName !== 'string' || !value.loginName) { throw new Error('A selected principal belongs to another target or is invalid. Search and select it again.'); }
      const row = await this.transport.request<PrincipalRow>('/web/' + (value.kind === 'group' ? 'sitegroups' : 'siteusers') + '/getbyid(' + value.id + ')');
      const actual = this.principal(row, value.kind);
      if (actual.loginName.toLowerCase() !== value.loginName.toLowerCase() || result.some(other => other.id === actual.id)) {
        throw new Error('A selected principal changed identity or is duplicated. Search and select it again.');
      }
      result.push(actual);
    }
    return result.sort((left, right) => left.id - right.id);
  }

  private async assignments(path: string): Promise<AccessAssignment[]> {
    const rows = await this.transport.collection<AssignmentRow>(path +
      '/roleassignments?$select=PrincipalId,Member/Title,RoleDefinitionBindings/Id,RoleDefinitionBindings/Name&$expand=Member,RoleDefinitionBindings');
    return rows.map(row => {
      if (!integer(row.PrincipalId) || !row.Member || !row.Member.Title || !row.RoleDefinitionBindings || !Array.isArray(row.RoleDefinitionBindings.results)) {
        throw new Error('Unable to inspect existing permissions for ' + path + '.');
      }
      const roles = row.RoleDefinitionBindings.results.map(role => {
        if (!integer(role.Id) || !role.Name) { throw new Error('Invalid role assignment returned by SharePoint.'); }
        return { id: role.Id, title: role.Name };
      }).sort((left, right) => left.id - right.id);
      return { id: row.PrincipalId, title: row.Member.Title, roles };
    }).sort((left, right) => left.id - right.id);
  }

  private async uniqueChildren(path: string): Promise<number[]> {
    const rows = await this.transport.collection<{ Id: number; HasUniqueRoleAssignments: boolean }>(path + '/items?$select=Id,HasUniqueRoleAssignments&$top=200');
    rows.forEach(row => {
      if (!integer(row.Id) || typeof row.HasUniqueRoleAssignments !== 'boolean') { throw new Error('Unable to inspect child permissions for ' + path + '.'); }
    });
    return rows.filter(row => row.HasUniqueRoleAssignments).map(row => row.Id).sort((left, right) => left - right);
  }

  private async scope(title: string, path: string, id: string, unique: boolean, page: boolean): Promise<AccessScope> {
    if (typeof unique !== 'boolean') { throw new Error('Unable to inspect permission inheritance for ' + title + '.'); }
    await this.transport.managePermissions(path);
    const children = page ? [] : await this.uniqueChildren(path);
    for (const child of children) { await this.transport.managePermissions(path + '/items(' + child + ')'); }
    return { title, path, id, page, unique, children, assignments: await this.assignments(path) };
  }

  private async build(mode: 'initialize' | 'storage', selected: AccessPrincipal[], page?: HostingPage): Promise<ManagerAccessPlan> {
    if (mode !== 'initialize' && mode !== 'storage') { throw new Error('Invalid Manager access action.'); }
    const full = this.options ? await this.principals(this.options.fullPrincipals) : [];
    const principals = await this.principals(selected.concat(full.filter(value => !selected.some(other => other.id === value.id))));
    const administrator = this.principal(await this.transport.request<PrincipalRow>('/web/currentuser'), 'user');
    const definitions = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const role = (type: number): AccessRole => {
      const matches = definitions.filter(value => value.RoleTypeKind === type && integer(value.Id) && !!value.Name);
      if (matches.length !== 1) { throw new Error('Required built-in SharePoint permission level is unavailable (role type ' + type + ').'); }
      return matches[0];
    };
    const namedRole = (name: string): AccessRole => {
      const matches = definitions.filter(value => value.Name === name && integer(value.Id));
      if (matches.length !== 1) { throw new Error('Initialize the reviewed tracker permission levels before applying access: ' + name); }
      return matches[0];
    };
    const roles = { full: role(5), edit: this.options ? namedRole(this.options.editRoleName) : role(6), read: page ? role(2) : undefined, limited: role(1) };
    this.transport.validateRole(roles.edit, false);
    if (page) { this.transport.validateRole(roles.read, true); }
    if (this.options && this.options.nativeScope) {
      const native = this.options.nativeScope;
      if (mode !== 'storage' || page || native.path && !/^\/web\/lists\(guid'[a-f0-9-]{36}'\)\/items\([1-9][0-9]*\)$/i.test(native.path)) {
        throw new Error('Invalid native partition access scope.');
      }
      roles.read = native.readOnly ? role(2) : roles.edit;
      this.transport.validateRole(roles.read, native.readOnly);
      const readPrincipalIds = native.readPrincipalIds || [];
      if (readPrincipalIds.some((id, index) => !integer(id) || readPrincipalIds.indexOf(id) !== index ||
          !principals.some(value => value.id === id))) { throw new Error('Invalid read-only native partition audience.'); }
      const nativeReadRole = role(2); this.transport.validateRole(nativeReadRole, true);
      if (!native.path) {
        return { mode, principals, administrator, roles, scopes: [
          { title: native.title, path: '', id: '', page: true, unique: false, children: [], assignments: [], readPrincipalIds, nativeReadRole }
        ], fullPrincipalIds: full.map(value => value.id) };
      }
      const state = await this.transport.request<{ HasUniqueRoleAssignments: boolean }>(native.path + '?$select=HasUniqueRoleAssignments');
      const scope = await this.scope(native.title, native.path, native.path, state.HasUniqueRoleAssignments, true);
      scope.readPrincipalIds = readPrincipalIds; scope.nativeReadRole = nativeReadRole;
      return { mode, principals, administrator, roles, scopes: [scope], fullPrincipalIds: full.map(value => value.id) };
    }
    const containers: AccessStorageOptions['containers'] = this.options ? this.options.containers : [{ title: this.prefix + 'Solutions', template: 100 }, { title: this.definitionsName, template: 101 },
      { title: this.prefix + 'Runs', template: 100 }, { title: this.prefix + 'Documents', template: 101 }];
    if (containers.some((value, index) => containers.some((other, before) => before < index && other.title.toLowerCase() === value.title.toLowerCase()))) {
      throw new Error('Manager storage names must be distinct.');
    }
    const lists = await this.transport.collection<StorageList>('/web/lists?$select=Id,Title,Description,BaseTemplate,HasUniqueRoleAssignments' +
      (this.options ? ',ReadSecurity,WriteSecurity,EnableVersioning' : ''));
    if (!this.options && (mode === 'initialize' ||
      lists.some(value => value.Title.toLowerCase() === (this.prefix + 'PowerPlatformArtifacts').toLowerCase()))) {
      containers.push({ title: this.prefix + 'PowerPlatformArtifacts', template: 101 });
    }
    const scopes: AccessScope[] = [];
    let schemaRepairOnly = false;
    if (mode === 'initialize') { await this.transport.manageLists(); await this.transport.managePermissions('/web'); }
    for (const container of containers) {
      const matches = lists.filter(value => value.Title.toLowerCase() === container.title.toLowerCase());
      if (matches.length > 1) { throw new Error('Ambiguous storage name: ' + container.title); }
      const list = matches[0];
      if (!list) {
        if (mode !== 'initialize') { throw new Error('Initialize/repair all Manager storage containers before applying access. Missing: ' + container.title); }
        scopes.push({ title: container.title, path: '', id: '', page: false, unique: false, children: [], assignments: [] });
      } else {
        if (typeof list.Description !== 'string' || list.Description.indexOf(this.options && this.options.marker || '[SPS-SIM:1:' + this.prefix + ']') !== 0 || list.BaseTemplate !== container.template) {
          throw new Error('Refusing to change permissions on unrelated storage: ' + container.title);
        }
        if (container.readSecurity !== undefined && list.ReadSecurity !== container.readSecurity ||
            container.writeSecurity !== undefined && list.WriteSecurity !== container.writeSecurity ||
            container.versioning !== undefined && list.EnableVersioning !== container.versioning) {
          throw new Error('Tracker security/versioning changed. Review repair before granting access: ' + container.title);
        }
        const scope = await this.scope(container.title, "/web/lists(guid'" + guid(list.Id) + "')", list.Id, list.HasUniqueRoleAssignments, false);
        if (!this.options && container.title === this.prefix + 'Documents' && scope.children.length) {
          const read = role(2); this.transport.validateRole(read, true);
          const names = ['ReporterPublication', 'SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName'];
          const fields = await this.transport.collection<StorageField>(scope.path + '/fields');
          const present = names.filter(name => fields.some(field => storageFieldMatches(field, name)));
          if (mode === 'initialize' && present.length !== names.length) {
            scope.documentProperties = storageFieldProperties(fields, present, true);
            scope.missingFields = names.filter(name => present.indexOf(name) < 0);
            schemaRepairOnly = true;
            scopes.push(scope);
            continue;
          }
          const properties = storageFieldProperties(fields, names, true);
          scope.documentProperties = properties;
          scope.sharedDocuments = [];
          for (const child of scope.children) {
            const path = scope.path + '/items(' + child + ')';
            const item = await this.transport.request<SharedDocumentItem>(
              path + '?$select=' + names.map(name => properties[name]).join(',') + ',FileLeafRef,File/Length&$expand=File');
            const publicationValue = item && item[properties.ReporterPublication];
            if (typeof publicationValue !== 'string') { throw new Error('Document sharing metadata is missing. Inspect Manager document storage.'); }
            const publication = parseReporterPublication(publicationValue);
            const revision = publication.revision;
            if (publication.state !== 'shared' || !item.__metadata || !item.__metadata.etag || !item.File ||
                item[properties.SolutionId] !== revision.solutionId || item[properties.DocumentId] !== revision.documentId || item[properties.ContentId] !== revision.contentId ||
                item[properties.Sha256] !== revision.sha256 || item[properties.OriginalName] !== revision.name || Number(item.File.Length) !== revision.size ||
                item.FileLeafRef !== privateDocumentFilename(revision) || publication.audience.some(value => value.roleId !== read.Id)) {
              throw new Error('Document sharing is incomplete or invalid. Review the Documents item permissions before changing Manager access.');
            }
            const assignments = await this.assignments(path);
            const expected = scope.assignments.filter(value => value.roles.some(binding => binding.id !== roles.limited.Id))
              .map(value => ({ id: value.id, roles: value.roles.filter(binding => binding.id !== roles.limited.Id).map(binding => binding.id) }));
            publication.audience.forEach(value => {
              if (!expected.some(grant => grant.id === value.principalId)) { expected.push({ id: value.principalId, roles: [read.Id] }); }
            });
            if (assignments.length !== expected.length || expected.some(value => !assignments.some(grant => grant.id === value.id &&
                same(grant.roles.map(binding => binding.id), value.roles)))) {
              throw new Error('Shared document permissions drifted. Review the Documents item before changing Manager access.');
            }
            scope.sharedDocuments.push({ itemId: child, etag: item.__metadata.etag, publication: publicationValue, assignments,
              reporters: publication.audience.map(value => value.principalId), readRole: read.Id });
          }
        }
        if (this.options) {
          scope.editRole = container.roleName ? namedRole(container.roleName) : container.roleType ? role(container.roleType) : roles.edit;
          this.transport.validateRole(scope.editRole, container.roleType === 2);
        }
        scopes.push(scope);
      }
    }
    if (page) {
      if (page.webUrl.toLowerCase().replace(/\/$/, '') !== this.webUrl.toLowerCase() || !integer(page.itemId) ||
        typeof page.url !== 'string' || !/\.aspx$/i.test(page.url) || /[?#\\]/.test(page.url) || /(^|\/)\.\.?($|\/)/.test(page.url)) {
        throw new Error('Automatic page lockdown requires a verified hosting page in the same web as Manager storage. Otherwise secure the page manually.');
      }
      const path = "/web/lists(guid'" + guid(page.listId) + "')/items(" + page.itemId + ')';
      const item = await this.transport.request<{ Id: number; FileRef: string; FileSystemObjectType: number; HasUniqueRoleAssignments: boolean }>(
        path + '?$select=Id,FileRef,FileSystemObjectType,HasUniqueRoleAssignments');
      if (!item || item.Id !== page.itemId || typeof item.FileRef !== 'string' || item.FileRef.toLowerCase() !== page.url.toLowerCase() || item.FileSystemObjectType !== 0) {
        throw new Error('The hosting-page identity could not be verified. No page permissions were changed.');
      }
      scopes.push(await this.scope(page.url, path, String(page.itemId), item.HasUniqueRoleAssignments, true));
    }
    return { mode, principals, administrator, roles, scopes, page: page ? copy(page) : undefined,
      ...(schemaRepairOnly ? { schemaRepairOnly: true } : {}),
      ...(this.options ? { fullPrincipalIds: full.map(value => value.id) } : {}) };
  }

  public async preview(mode: 'initialize' | 'storage', selected: AccessPrincipal[], page?: HostingPage): Promise<ManagerAccessPlan> {
    this.approved = undefined;
    const plan = await this.build(mode, selected, page);
    this.approved = copy(plan);
    return copy(plan);
  }

  private issued(plan: ManagerAccessPlan): void {
    if (!this.approved || !same(plan, this.approved)) {
      this.approved = undefined;
      throw new Error('Access review is missing or changed. Preview the permissions again.');
    }
  }

  public async beforeInitialization(plan: ManagerAccessPlan): Promise<void> {
    this.issued(plan);
    try {
      if (plan.mode !== 'initialize' || !same(plan, await this.build(plan.mode, plan.principals, plan.page))) {
        throw new Error('Storage access changed after review. Preview again before initialization.');
      }

    } catch (error) { this.approved = undefined; throw error; }
  }

  public async includeInitializedGroup(plan: ManagerAccessPlan, group: AccessPrincipal): Promise<ManagerAccessPlan> {
    this.issued(plan);
    if (plan.mode !== 'initialize' || !group || group.kind !== 'group') { throw new Error('Automatic groups require a reviewed initialization plan.'); }
    const principals = plan.principals.filter(value => value.id !== group.id).concat([group]);
    const fresh = await this.build(plan.mode, principals, plan.page);
    const scopes = (value: ManagerAccessPlan): Object => ({ mode: value.mode, administrator: value.administrator,
      roles: value.roles, scopes: value.scopes, page: value.page, fullPrincipalIds: value.fullPrincipalIds });
    if (!same(scopes(plan), scopes(fresh))) { this.approved = undefined; throw new Error('Storage/page permissions changed during group setup. Review again before granting access.'); }
    this.approved = copy(fresh); return copy(fresh);
  }

  private async verify(scope: AccessScope, plan: ManagerAccessPlan): Promise<void> {
    const expected = [{ id: plan.administrator.id, role: plan.roles.full.Id }].concat(plan.principals.filter(value => value.id !== plan.administrator.id)
      .map(value => ({ id: value.id, role: this.principalRole(scope, plan, value.id) }))).sort((left, right) => left.id - right.id);
    const actual = (await this.assignments(scope.path)).map(value => scope.sharedDocuments ?
      { ...value, roles: value.roles.filter(role => role.id !== plan.roles.limited.Id) } : value).filter(value => value.roles.length > 0);
    if (actual.length !== expected.length || actual.some((value, index) => value.id !== expected[index].id ||
      value.roles.length !== 1 || value.roles[0].id !== expected[index].role)) { throw new Error('Permission verification failed for ' + scope.title + '.'); }
    const result = await this.transport.request<{ HasUniqueRoleAssignments: boolean }>(scope.path + '?$select=HasUniqueRoleAssignments');
    if (!result || result.HasUniqueRoleAssignments !== true || !scope.page &&
        !same(await this.uniqueChildren(scope.path), (scope.sharedDocuments || []).map(value => value.itemId))) {
      throw new Error('Permission inheritance verification failed for ' + scope.title + '.');
    }
  }

  private principalRole(scope: AccessScope, plan: ManagerAccessPlan, id: number): number {
    return id === plan.administrator.id || (plan.fullPrincipalIds || []).indexOf(id) >= 0 ? plan.roles.full.Id :
      scope.nativeReadRole && (scope.readPrincipalIds || []).indexOf(id) >= 0 ? scope.nativeReadRole.Id :
      scope.page ? plan.roles.read.Id : (scope.editRole || plan.roles.edit).Id;
  }
  private async reconcileDocument(scope: AccessScope, child: number, plan: ManagerAccessPlan): Promise<void> {
    const shared = (scope.sharedDocuments || []).filter(value => value.itemId === child)[0];
    const path = scope.path + '/items(' + child + ')';
    if (!shared) { await this.transport.request(path + '/resetroleinheritance', 'POST'); return; }
    const item = await this.documentPublication(path, scope.documentProperties.ReporterPublication);
    if (item.etag !== shared.etag || item.publication !== shared.publication ||
        !same(await this.assignments(path), shared.assignments)) { throw new Error('Shared document changed after access review.'); }
    const desired = [{ id: plan.administrator.id, role: plan.roles.full.Id }].concat(plan.principals
      .filter(value => value.id !== plan.administrator.id).map(value => ({ id: value.id, role: this.principalRole(scope, plan, value.id) })));
    shared.reporters.forEach(id => { if (!desired.some(value => value.id === id)) { desired.push({ id, role: shared.readRole }); } });
    for (const grant of desired) {
      if (!shared.assignments.some(value => value.id === grant.id && value.roles.some(role => role.id === grant.role))) {
        await this.transport.request(path + '/roleassignments/addroleassignment(principalid=' + grant.id + ',roledefid=' + grant.role + ')', 'POST');
      }
    }
    const beforeRemoval = await this.documentPublication(path, scope.documentProperties.ReporterPublication);
    if (beforeRemoval.etag !== shared.etag ||
        beforeRemoval.publication !== shared.publication) { throw new Error('Shared document changed during access reconciliation.'); }
    for (const grant of await this.assignments(path)) {
      for (const role of grant.roles.filter(value => !desired.some(value2 => value2.id === grant.id && value2.role === value.id))) {
        await this.transport.request(path + '/roleassignments/removeroleassignment(principalid=' + grant.id + ',roledefid=' + role.id + ')', 'POST');
      }
    }
    const actual = await this.assignments(path);
    if (actual.length !== desired.length || desired.some(value => !actual.some(grant => grant.id === value.id &&
        grant.roles.length === 1 && grant.roles[0].id === value.role))) { throw new Error('Shared document permission reconciliation failed.'); }
    const saved = await this.documentPublication(path, scope.documentProperties.ReporterPublication);
    if (saved.etag !== shared.etag || saved.publication !== shared.publication) {
      throw new Error('Shared document changed during access reconciliation.');
    }
  }
  private async documentPublication(path: string, property: string): Promise<{ publication: string; etag: string }> {
    const item = await this.transport.request<PublicationItem>(path + '?$select=' + property);
    const value = item && item[property];
    if (typeof value !== 'string' || !item.__metadata || !item.__metadata.etag) {
      throw new Error('Shared document metadata changed. Review Manager storage access again.');
    }
    return { publication: value, etag: item.__metadata.etag };
  }

  public async apply(plan: ManagerAccessPlan): Promise<void> {
    this.issued(plan);
    this.approved = undefined;
    if (plan.schemaRepairOnly) { throw new Error('Repair the reviewed missing storage fields, then preview access again. No permissions were changed.'); }
    const fresh = await this.build(plan.mode, plan.principals, plan.page);
    if (!same(plan.administrator, fresh.administrator) || !same(plan.roles, fresh.roles) || !same(plan.principals, fresh.principals) ||
      !same(plan.fullPrincipalIds, fresh.fullPrincipalIds) ||
      plan.scopes.length !== fresh.scopes.length || plan.scopes.some((scope, index) => scope.id ? !same(scope, fresh.scopes[index]) :
        plan.mode !== 'initialize' || !fresh.scopes[index].id || fresh.scopes[index].unique)) {
      throw new Error('Storage/page permissions changed after review. Preview again before applying.');
    }
    const completed: string[] = [];
    let active = '';
    try {
      for (const scope of fresh.scopes) {
        active = scope.title;
        if (!scope.path) { throw new Error('Storage initialization has not created ' + scope.title + '.'); }
        if (!scope.page) {
          await this.transport.request(scope.path, 'MERGE', JSON.stringify({ __metadata: { type: 'SP.List' }, OnQuickLaunch: false }), '*');
        }
        await this.transport.request(scope.path + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)', 'POST');
        let assignments = await this.assignments(scope.path);
        if (!assignments.some(value => value.id === fresh.administrator.id && value.roles.some(role => role.id === fresh.roles.full.Id))) {
          await this.transport.request(scope.path + '/roleassignments/addroleassignment(principalid=' + fresh.administrator.id + ',roledefid=' + fresh.roles.full.Id + ')', 'POST');
          assignments = await this.assignments(scope.path);
        }
        if (!assignments.some(value => value.id === fresh.administrator.id && value.roles.some(role => role.id === fresh.roles.full.Id))) {
          throw new Error('The applying administrator Full Control grant could not be verified; existing grants were not removed.');
        }
        for (const assignment of assignments) {
          if (assignment.id !== fresh.administrator.id && !assignment.roles.some(role => role.id === fresh.roles.limited.Id)) {
            await this.transport.request(scope.path + '/roleassignments/getbyprincipalid(' + assignment.id + ')', 'DELETE', undefined, '*');
          } else {
            for (const role of assignment.roles.filter(value => value.id !== fresh.roles.limited.Id &&
              (assignment.id !== fresh.administrator.id || value.id !== fresh.roles.full.Id))) {
              await this.transport.request(scope.path + '/roleassignments/removeroleassignment(principalid=' + assignment.id + ',roledefid=' + role.id + ')', 'POST');
            }
          }
        }
        for (const principal of fresh.principals.filter(value => value.id !== fresh.administrator.id)) {
          await this.transport.request(scope.path + '/roleassignments/addroleassignment(principalid=' + principal.id +
            ',roledefid=' + this.principalRole(scope, fresh, principal.id) + ')', 'POST');
        }
        for (const child of scope.children) { await this.reconcileDocument(scope, child, fresh); }
        for (const assignment of await this.assignments(scope.path)) {
          const desired = assignment.id === fresh.administrator.id || fresh.principals.some(value => value.id === assignment.id) ?
            this.principalRole(scope, fresh, assignment.id) : 0;
          if (!desired) {
            if (!scope.sharedDocuments || assignment.roles.some(role => role.id !== fresh.roles.limited.Id)) {
              await this.transport.request(scope.path + '/roleassignments/getbyprincipalid(' + assignment.id + ')', 'DELETE', undefined, '*');
            }
          } else {
            for (const role of assignment.roles.filter(value => value.id !== desired &&
                (!scope.sharedDocuments || value.id !== fresh.roles.limited.Id))) {
              await this.transport.request(scope.path + '/roleassignments/removeroleassignment(principalid=' + assignment.id + ',roledefid=' + role.id + ')', 'POST');
            }
          }
        }
        await this.verify(scope, fresh);
        completed.push(scope.title);
      }
    } catch (error) {
      throw new Error('Access changes stopped at ' + active + '. Verified completed: ' + (completed.join(', ') || 'none') +
        '. Other scopes may be unchanged; the active scope may be partially updated. Re-preview before retrying. ' + (error.message || String(error)));
    }
  }
}

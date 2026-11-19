import { SolutionDefinition, Binding, validateResource } from './engine';
import { AccessTransport, AccessRole } from './managerAccess';
import { SolutionPermission, SolutionSecurityProfile, SolutionPrivateFolder, validateSolutionSecurity, securityGroupName, scopeSecurityProfile, requiresSolutionSecurity } from './solutionSecurity';

export interface SecurityTarget {
  kind: 'resource' | 'page'; objectId: string; title: string; path: string; missing?: boolean;
}
export interface SecurityAssignment { principalId: number; title: string; roleIds: number[]; }
export interface SecurityPrincipal { Id: number; Title: string; PrincipalType: number; }
export interface SecurityFolderClaim { solutionId: string; folderId: string; resourceId: string; url: string; owner: SecurityPrincipal; nativePath?: string; }
export interface SecurityFolderReview {
  definition: SolutionPrivateFolder; url: string; owner?: SecurityPrincipal; exists: boolean;
  current: SecurityAssignment[]; target: SecurityTarget; unique: boolean; children: number[]; descendantCount: number; claim?: SecurityFolderClaim;
  evidenceComplete: boolean; blockers: string[]; warnings: string[];
}
export interface SecurityItemPrivacyReview {
  resourceId: string; title: string; target: SecurityTarget;
  current?: { read: 'all' | 'own'; write: 'all' | 'own' | 'none' };
  desired: { read: 'all' | 'own'; write: 'all' | 'own' | 'none' };
}
export interface SecurityNativeGroup { Id: number; Title: string; Description: string; PrincipalType: number; }
export interface SecurityNativeRole extends AccessRole { Description?: string; }
export interface SecurityGroupReview {
  logicalId: string; name: string; marker: string; description: string; native?: SecurityNativeGroup; create: boolean;
  candidates: SecurityNativeGroup[]; membershipUrl?: string;
}
export interface SecurityRoleReview {
  permission: SolutionPermission; name: string; native?: SecurityNativeRole; low: number; high: number; create: boolean;
}
export interface SecurityScopeReview {
  target: SecurityTarget; profile: SolutionSecurityProfile; unique: boolean; children: number[];
  current: SecurityAssignment[]; desired: { groupId: string; permission: SolutionPermission }[];
}
export interface SolutionSecurityReview {
  limitedAccessRole?: SecurityNativeRole;
  folderOwners: { [id: string]: number }; folders: SecurityFolderReview[]; itemPrivacy: SecurityItemPrivacyReview[];
  fingerprint: string; definition: string; webUrl: string; administrator: { id: number; title: string };
  groupMappings: { [id: string]: number }; groups: SecurityGroupReview[]; roles: SecurityRoleReview[];
  scopes: SecurityScopeReview[]; blockers: string[]; warnings: string[];
}
export interface SolutionSecurityOperation { path: string; action: string; status: 'planned' | 'verified' | 'failed'; reconciled?: boolean; error?: string; }
export interface SolutionSecurityResult {
  fingerprint: string; groups: { [id: string]: number }; roles: { [permission: string]: number };
  operations: SolutionSecurityOperation[]; scopes: { target: SecurityTarget; assignments: SecurityAssignment[]; verified: boolean }[];
}
function copy<T>(value: T): T { return JSON.parse(JSON.stringify(value)); }
function positive(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && Math.floor(value) === value; }
function managedGroup(description: string, marker: string): boolean { return description === marker || description.indexOf(marker + '\n') === 0; }
function canonical(value: Object): string {
  if (Array.isArray(value)) { return '[' + value.map(canonical).join(',') + ']'; }
  if (value && typeof value === 'object') {
    const object = value as { [key: string]: Object };
    return '{' + Object.keys(object).filter(key => object[key] !== undefined).sort().map(key => JSON.stringify(key) + ':' + canonical(object[key])).join(',') + '}';
  }
  return JSON.stringify(value);
}
export function solutionSecurityFingerprint(value: SolutionSecurityReview): string {
  const snapshot = copy(value); delete snapshot.fingerprint; return canonical(snapshot);
}
export function validateSolutionSecurityFingerprint(value: SolutionSecurityReview): void {
  if (!value || value.fingerprint !== solutionSecurityFingerprint(value)) { throw new Error('Security review was changed. Review security again.'); }
}
export function securityAssignmentsEqual(left: SecurityAssignment[], right: SecurityAssignment[]): boolean {
  const normalized = (values: SecurityAssignment[]): string => canonical(values.map(value =>
    ({ principalId: value.principalId, roleIds: value.roleIds.slice().sort((a, b) => a - b) })).sort((a, b) => a.principalId - b.principalId));
  return normalized(left) === normalized(right);
}
export interface SecurityGrantDifference {
  scope: string; principal: string; current: string; desired: string; action: 'Add' | 'Update' | 'Remove' | 'Preserve' | 'Unchanged';
}
export function solutionSecurityDifferences(review: SolutionSecurityReview): SecurityGrantDifference[] {
  const result: SecurityGrantDifference[] = [];
  const roleNames = (ids: number[]): string => ids.map(id => {
    const role = review.roles.filter(value => value.native && value.native.Id === id)[0];
    return role ? role.native.Name : '#' + id;
  }).join(', ');
  review.scopes.forEach(scope => {
    const managedIds: number[] = [];
    scope.desired.forEach(grant => {
      const group = review.groups.filter(value => value.logicalId === grant.groupId)[0];
      const role = review.roles.filter(value => value.permission === grant.permission)[0];
      const current = group && group.native && scope.current.filter(value => value.principalId === group.native.Id)[0];
      if (group && group.native) { managedIds.push(group.native.Id); }
      const matches = !!current && !!role && !!role.native && current.roleIds.indexOf(role.native.Id) >= 0 &&
        (scope.profile.mode === 'additive' || current.roleIds.every(id => id === role.native.Id ||
          review.limitedAccessRole && id === review.limitedAccessRole.Id));
      result.push({ scope: scope.target.title, principal: group ? group.name : grant.groupId,
        current: current ? roleNames(current.roleIds) : '', desired: role ? role.name : grant.permission,
        action: matches ? 'Unchanged' : current ? 'Update' : 'Add' });
    });
    scope.current.filter(row => managedIds.indexOf(row.principalId) < 0 && row.principalId !== review.administrator.id).forEach(row =>
      result.push({ scope: scope.target.title, principal: row.title, current: roleNames(row.roleIds),
        desired: scope.profile.mode === 'lockdown' ? '' : roleNames(row.roleIds),
        action: scope.profile.mode === 'lockdown' ? 'Remove' : 'Preserve' }));
  });
  return result;
}
export function solutionSecurityNeedsApply(review: SolutionSecurityReview): boolean {
  return review.blockers.length > 0 || review.groups.some(group => group.create) || review.roles.some(role => role.create) ||
    review.scopes.some(scope => scope.target.missing || !scope.unique) ||
    solutionSecurityDifferences(review).some(row => row.action !== 'Unchanged' && row.action !== 'Preserve') ||
    review.itemPrivacy.some(policy => !policy.current || policy.current.read !== policy.desired.read || policy.current.write !== policy.desired.write) ||
    review.folders.some(folder => !folder.exists || !folder.evidenceComplete || folder.blockers.length > 0);
}
function word(value: string | number): number {
  const result = typeof value === 'number' ? value : typeof value === 'string' && /^\d+$/.test(value) ? Number(value) : NaN;
  if (!isFinite(result) || Math.floor(result) !== result || result < 0 || result > 4294967295) { throw new Error('Invalid native role permission mask.'); }
  return result;
}
function mask(role: AccessRole): { low: number; high: number } {
  if (!role || !positive(role.Id) || typeof role.Name !== 'string' || !role.BasePermissions) { throw new Error('Invalid native permission level.'); }
  return { low: word(role.BasePermissions.Low), high: word(role.BasePermissions.High) };
}
function nativeRole(role: SecurityNativeRole): SecurityNativeRole {
  const value = mask(role);
  return { Id: role.Id, Name: role.Name, RoleTypeKind: role.RoleTypeKind, Description: role.Description,
    BasePermissions: { Low: String(value.low), High: String(value.high) } };
}
// These are SharePoint BasePermissions bits, not destination role IDs.
export function validateSolutionSecurityRole(role: AccessRole, permission: SolutionPermission): void {
  const value = mask(role);
  if (permission === 'FullControl') {
    if (role.RoleTypeKind !== 5 || value.low !== 4294967295 || value.high !== 2147483647) { throw new Error('Full Control is customized or incomplete. Native administrator review is required.'); }
    return;
  }
  const forbiddenLow = 16 | 2048 | 262144 | 8388608 | 16777216 | 33554432 | 1073741824;
  const forbiddenHigh = 64 | 65536;
  if (value.low & forbiddenLow || value.high & forbiddenHigh || !(value.low & 1) ||
      permission === 'Read' && (value.low & (2 | 4 | 8 | 128)) ||
      permission !== 'Read' && (value.low & 6) !== 6 ||
      permission === 'ContributeNoDelete' && (value.low & (8 | 128)) ||
      permission === 'Contribute' && !(value.low & 8)) {
    throw new Error('Unsafe or incomplete native permission level for ' + permission + ': ' + role.Name + '.');
  }
}
export function validatePrivateFolderLimitedAccessRole(role: AccessRole): void {
  const value = mask(role);
  if (role.RoleTypeKind !== 1 || value.low !== 134287360 || (value.high & ~432) !== 0 || (value.high & 48) !== 48) {
    throw new Error('Limited Access is customized or incomplete; private-folder ancestor access requires native administrator review.');
  }
}
function safeTarget(target: SecurityTarget, kind: 'resource' | 'page', objectId: string): void {
  if (!target || target.kind !== kind || target.objectId !== objectId || typeof target.title !== 'string' ||
      !target.path && !(kind === 'resource' && target.missing) ||
      target.path && !(kind === 'resource' ?
        /^\/web\/lists\(guid'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'\)$/i :
        /^\/web\/lists\(guid'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'\)\/items\([1-9][0-9]*\)$/i).test(target.path)) {
    throw new Error('Security requires a verified GUID-based resource or registered individual page scope.');
  }
}

export class SolutionSecurityStore {
  private issued: SolutionSecurityReview;
  private preflight: string;
  public lastResult: SolutionSecurityResult;
  public constructor(private transport: AccessTransport, public readonly webUrl: string,
    private resolveTarget: (solution: SolutionDefinition, kind: 'resource' | 'page', objectId: string, bindings: Binding[], allowMissing: boolean) => Promise<SecurityTarget>,
    private targetScope: string = '',
    private folderClaims?: { read: (url: string) => Promise<SecurityFolderClaim>; write: (claim: SecurityFolderClaim) => Promise<void> }) {
    if (!/^https?:\/\/[^?#]+$/i.test(webUrl)) { throw new Error('Invalid destination security web URL.'); }
  }
  private definition(solution: SolutionDefinition): string {
    return canonical({ ...(this.targetScope ? { targetScope: this.targetScope } : {}),
      id: solution.id, abbreviation: solution.abbreviation, naming: solution.naming, security: solution.security,
      resources: solution.resources.map(resource => ({ id: resource.id, kind: resource.kind, name: resource.name,
        url: resource.url, description: resource.description, versioning: resource.versioning, itemPrivacy: resource.itemPrivacy })), pages: solution.pages });
  }
  private group(row: SecurityNativeGroup): SecurityNativeGroup {
    if (!row || !positive(row.Id) || row.PrincipalType !== 8 || typeof row.Title !== 'string' || typeof row.Description !== 'string') {
      throw new Error('Unresolved native site group identity.');
    }
    return { Id: row.Id, Title: row.Title, Description: row.Description, PrincipalType: row.PrincipalType };
  }
  private async assignments(path: string): Promise<SecurityAssignment[]> {
    const rows = await this.transport.collection<{ PrincipalId: number; Member: { Title: string }; RoleDefinitionBindings: { results: AccessRole[] } }>(
      path + '/roleassignments?$expand=Member,RoleDefinitionBindings');
    const result = rows.map(row => {
      if (!positive(row.PrincipalId) || !row.Member || typeof row.Member.Title !== 'string' ||
          !row.RoleDefinitionBindings || !Array.isArray(row.RoleDefinitionBindings.results) || !row.RoleDefinitionBindings.results.length) {
        throw new Error('Invalid native ACL response for ' + path);
      }
      const roleIds = row.RoleDefinitionBindings.results.map(role => {
        if (!positive(role.Id)) { throw new Error('Unresolved ACL role ID.'); } return role.Id;
      }).sort((a, b) => a - b);
      if (roleIds.some((id, index) => roleIds.indexOf(id) !== index)) { throw new Error('Duplicate ACL role binding.'); }
      return { principalId: row.PrincipalId, title: row.Member.Title, roleIds };
    }).sort((a, b) => a.principalId - b.principalId);
    if (result.some((row, index) => result.some((other, before) => before < index && row.principalId === other.principalId))) {
      throw new Error('Duplicate native ACL principal.');
    }
    return result;
  }
  private async scope(target: SecurityTarget, profile: SolutionSecurityProfile): Promise<SecurityScopeReview> {
    if (!target.path) { return { target, profile: copy(profile), unique: false, children: [], current: [], desired: copy(profile.grants) }; }
    await this.transport.managePermissions(target.path);
    const state = await this.transport.request<{ HasUniqueRoleAssignments: boolean }>(target.path + '?$select=HasUniqueRoleAssignments');
    if (!state || typeof state.HasUniqueRoleAssignments !== 'boolean') { throw new Error('Unresolved inheritance state: ' + target.title); }
    const children = target.kind === 'resource' ? await this.transport.collection<{ Id: number; HasUniqueRoleAssignments: boolean }>(
      target.path + '/items?$select=Id,HasUniqueRoleAssignments&$top=200') : [];
    if (children.some(row => !positive(row.Id) || typeof row.HasUniqueRoleAssignments !== 'boolean')) { throw new Error('Unresolved unique child identity.'); }
    return { target: copy(target), profile: copy(profile), unique: state.HasUniqueRoleAssignments,
      children: children.filter(row => row.HasUniqueRoleAssignments).map(row => row.Id).sort((a, b) => a - b),
      current: await this.assignments(target.path), desired: copy(profile.grants) };
  }
  private async privacy(path: string): Promise<{ read: 'all' | 'own'; write: 'all' | 'own' | 'none' }> {
    const row = await this.transport.request<{ ReadSecurity: number; WriteSecurity: number; BaseType: number }>(
      path + '?$select=ReadSecurity,WriteSecurity,BaseType');
    if (!row || row.BaseType !== 0 || [1, 2].indexOf(row.ReadSecurity) < 0 || [1, 2, 4].indexOf(row.WriteSecurity) < 0) {
      throw new Error('Unreadable or unsupported native list item privacy evidence.');
    }
    return { read: row.ReadSecurity === 1 ? 'all' : 'own', write: row.WriteSecurity === 1 ? 'all' : row.WriteSecurity === 2 ? 'own' : 'none' };
  }
  private principal(value: SecurityPrincipal): SecurityPrincipal {
    if (!value || !positive(value.Id) || typeof value.Title !== 'string' || !value.Title ||
        [1, 4, 8].indexOf(value.PrincipalType) < 0) { throw new Error('Unresolved destination-local owner identity.'); }
    return { Id: value.Id, Title: value.Title, PrincipalType: value.PrincipalType };
  }
  private async owner(id: number): Promise<SecurityPrincipal> {
    const matches = (await this.transport.collection<SecurityPrincipal>('/web/siteusers?$select=Id,Title,PrincipalType'))
      .concat(await this.transport.collection<SecurityPrincipal>('/web/sitegroups?$select=Id,Title,PrincipalType'))
      .filter(row => row.Id === id).map(row => this.principal(row));
    if (matches.length !== 1) { throw new Error('Missing or ambiguous destination-local folder owner identity.'); }
    return matches[0];
  }
  private folderPath(url: string): string {
    return "/web/getfolderbyserverrelativeurl('" + url.replace(/'/g, "''") + "')";
  }
  private async folder(solution: SolutionDefinition, definition: SolutionPrivateFolder, target: SecurityTarget, ownerId?: number): Promise<SecurityFolderReview> {
    const result: SecurityFolderReview = { definition: copy(definition), url: '', exists: false,
      target: copy(target), current: [], unique: false, children: [], descendantCount: 0, evidenceComplete: false, blockers: [],
      warnings: [definition.name + ': explicitly approve private-folder permissions separately. Native administrators remain exceptions. No member folders, group expansion, content upload or child-scope clearing is performed.'] };
    if (ownerId) { result.owner = await this.owner(ownerId); }
    if (!target.path) { return result; }
    await this.transport.managePermissions(target.path);
    const root = await this.transport.request<{ RootFolder: { ServerRelativeUrl: string }; BaseType: number }>(
      target.path + '?$select=RootFolder/ServerRelativeUrl,BaseType&$expand=RootFolder');
    if (!root || root.BaseType !== 1 || !root.RootFolder || typeof root.RootFolder.ServerRelativeUrl !== 'string' ||
        !/^\/[^?#%\\']*$/.test(root.RootFolder.ServerRelativeUrl)) { throw new Error('Unresolved native library root for private folder.'); }
    result.url = root.RootFolder.ServerRelativeUrl.replace(/\/$/, '') + '/' + definition.name;
    result.claim = this.folderClaims ? await this.folderClaims.read(result.url) : undefined;
    if (result.claim && (result.claim.solutionId !== solution.id || result.claim.folderId !== definition.id ||
        result.claim.resourceId !== definition.resourceId || result.claim.url !== result.url)) {
      throw new Error('Private folder ownership collision: ' + result.url);
    }
    if (!result.owner && result.claim) { result.owner = await this.owner(result.claim.owner.Id); }
    let row: { ServerRelativeUrl: string; ListItemAllFields: { Id: number; HasUniqueRoleAssignments: boolean } };
    try {
      row = await this.transport.request<typeof row>(this.folderPath(result.url) +
        '?$select=ServerRelativeUrl,ListItemAllFields/Id,ListItemAllFields/HasUniqueRoleAssignments&$expand=ListItemAllFields');
    } catch (error) { if (error.statusCode === 404) { result.evidenceComplete = true; return result; } throw error; }
    if (!row || row.ServerRelativeUrl !== result.url || !row.ListItemAllFields || !positive(row.ListItemAllFields.Id) ||
        typeof row.ListItemAllFields.HasUniqueRoleAssignments !== 'boolean') { throw new Error('Unreadable native folder identity or ACL inheritance.'); }
    result.exists = true; result.unique = row.ListItemAllFields.HasUniqueRoleAssignments;
    result.target = { ...target, path: target.path + '/items(' + row.ListItemAllFields.Id + ')' };
    if (result.claim && result.claim.nativePath && result.claim.nativePath !== result.target.path) {
      throw new Error('Native private folder identity drift: the claimed folder was replaced.');
    }
    result.current = await this.assignments(result.target.path);
    const descendants = await this.transport.collection<{ Id: number; FileRef: string; HasUniqueRoleAssignments: boolean }>(
      target.path + "/items?$select=Id,FileRef,HasUniqueRoleAssignments&$filter=startswith(FileRef,'" +
      result.url.replace(/'/g, "''") + "/')&$top=200");
    if (descendants.some((child, index) => !positive(child.Id) || typeof child.FileRef !== 'string' ||
        child.FileRef.indexOf(result.url + '/') !== 0 || typeof child.HasUniqueRoleAssignments !== 'boolean' ||
        descendants.some((other, before) => before < index && (other.Id === child.Id ||
          other.FileRef.toLowerCase() === child.FileRef.toLowerCase())))) {
      throw new Error('Unreadable private folder descendant evidence.');
    }
    result.children = descendants.filter(child => child.HasUniqueRoleAssignments).map(child => child.Id).sort((a, b) => a - b);
    result.descendantCount = descendants.length;
    result.evidenceComplete = true;
    return result;
  }
  private folderExpected(folder: SecurityFolderReview, review: SolutionSecurityReview, executing: boolean): SecurityAssignment[] {
    const role = (permission: SolutionPermission): number => executing ? this.lastResult.roles[permission] :
      (review.roles.filter(row => row.permission === permission && !!row.native)[0] || { native: { Id: 0 } }).native.Id;
    const result: SecurityAssignment[] = [];
    const add = (principalId: number, title: string, roleId: number): boolean => {
      if (!positive(principalId) || !positive(roleId)) { return false; }
      let row = result.filter(value => value.principalId === principalId)[0];
      if (!row) { row = { principalId, title, roleIds: [] }; result.push(row); }
      if (row.roleIds.indexOf(roleId) < 0) { row.roleIds.push(roleId); } return true;
    };
    if (!folder.owner || !add(review.administrator.id, review.administrator.title, role('FullControl')) ||
        !add(folder.owner.Id, folder.owner.Title, role(folder.definition.ownerPermission))) { return undefined; }
    for (const id of folder.definition.reviewerGroupIds) {
      const group = review.groups.filter(value => value.logicalId === id)[0];
      const nativeId = executing ? this.lastResult.groups[id] : group && group.native && group.native.Id;
      if (!add(nativeId, id, role(folder.definition.reviewerPermission))) { return undefined; }
    }
    return result;
  }
  private async roles(solution: SolutionDefinition): Promise<SecurityRoleReview[]> {
    if (!solution.security) { return []; }
    const rows = (await this.transport.collection<SecurityNativeRole>('/web/roledefinitions')).map(nativeRole);
    if (rows.some((role, index) => rows.some((other, before) => before < index && other.Id === role.Id))) {
      throw new Error('Duplicate native role identity.');
    }
    const builtin = (permission: SolutionPermission, kind: number): SecurityRoleReview => {
      const matches = rows.filter(row => row.RoleTypeKind === kind);
      if (matches.length !== 1) { throw new Error('Missing or ambiguous native permission level: ' + permission); }
      const native = copy(matches[0]); validateSolutionSecurityRole(native, permission);
      if (permission !== 'FullControl') { this.transport.validateRole(native, permission === 'Read'); }
      const value = mask(native); return { permission, native, name: native.Name, low: value.low, high: value.high, create: false };
    };
    const wanted: SolutionPermission[] = ['FullControl'];
    solution.security.profiles.forEach(profile => profile.grants.forEach(grant => {
      if (wanted.indexOf(grant.permission) < 0) { wanted.push(grant.permission); }
    }));
    (solution.security.folders || []).forEach(folder => {
      [folder.ownerPermission, folder.reviewerPermission].forEach(permission => {
        if (wanted.indexOf(permission) < 0) { wanted.push(permission); }
      });
    });
    const result = wanted.filter(permission => permission !== 'ContributeNoDelete').map(permission =>
      builtin(permission, permission === 'FullControl' ? 5 : permission === 'Read' ? 2 : 3));
    if (wanted.indexOf('ContributeNoDelete') >= 0) {
      const contribute = builtin('Contribute', 3);
      const name = 'SPS-SIM ' + solution.id + ' ContributeNoDelete';
      const matches = rows.filter(row => row.Name.toLowerCase() === name.toLowerCase());
      const low = (contribute.low & ~(8 | 128)) >>> 0; const high = contribute.high;
      if (matches.length > 1) { throw new Error('Ambiguous managed ContributeNoDelete permission level.'); }
      const native = matches[0] ? copy(matches[0]) : undefined;
      if (native) {
        validateSolutionSecurityRole(native, 'ContributeNoDelete'); this.transport.validateRole(native, false);
        if (native.Name !== name || native.RoleTypeKind !== 0 || mask(native).low !== low || mask(native).high !== high ||
            native.Description !== '[SPS-SIM-SECURITY-ROLE:1:' + solution.id + ']') {
          throw new Error('ContributeNoDelete name collision or permission drift. Review native roles.');
        }
      }
      result.push({ permission: 'ContributeNoDelete', name, native, low, high, create: !native });
      // The source Contribute mask is reviewed even when no scope grants Contribute.
      if (!result.some(role => role.permission === 'Contribute')) { result.push(contribute); }
    }
    return result.sort((a, b) => a.permission.localeCompare(b.permission));
  }
  private async build(solution: SolutionDefinition, bindings: Binding[], mappings: { [id: string]: number }, allowMissing: boolean,
    folderOwners: { [id: string]: number } = {}): Promise<SolutionSecurityReview> {
    validateSolutionSecurity(solution);
    solution.resources.filter(resource => resource.itemPrivacy !== undefined).forEach(resource => validateResource(resource));
    const review: SolutionSecurityReview = { fingerprint: '', definition: this.definition(solution), webUrl: this.webUrl,
      administrator: { id: 0, title: '' }, groupMappings: copy(mappings), folderOwners: copy(folderOwners), folders: [], itemPrivacy: [],
      groups: [], roles: [], scopes: [], blockers: [], warnings: [] };
    if (!requiresSolutionSecurity(solution)) { review.fingerprint = solutionSecurityFingerprint(review); return review; }
    if (Object.keys(mappings).some(id => !solution.security || !solution.security.groups.some(group => group.id === id) || !positive(mappings[id]))) {
      throw new Error('Group mappings must reference defined logical groups and positive local site-group IDs.');
    }
    const user = await this.transport.request<{ Id: number; Title: string; PrincipalType: number }>('/web/currentuser');
    if (!user || !positive(user.Id) || typeof user.Title !== 'string' || user.PrincipalType !== 1) { throw new Error('Unresolved applying administrator identity.'); }
    review.administrator = { id: user.Id, title: user.Title };
    const nativeGroups = solution.security ? (await this.transport.collection<SecurityNativeGroup>('/web/sitegroups?$select=Id,Title,Description,PrincipalType')).map(row => this.group(row)) : [];
    if (nativeGroups.some((group, index) => nativeGroups.some((other, before) => before < index && other.Id === group.Id))) {
      throw new Error('Duplicate native site-group identity.');
    }
    for (const logical of solution.security ? solution.security.groups : []) {
      const name = securityGroupName(solution, logical);
      const marker = '[SPS-SIM-SECURITY:1:' + solution.id + ':' + logical.id + ']';
      const candidates = nativeGroups.filter(row => row.Title.toLowerCase() === name.toLowerCase());
      const owned = nativeGroups.filter(row => managedGroup(row.Description, marker));
      const native = mappings[logical.id] ? nativeGroups.filter(row => row.Id === mappings[logical.id])[0] :
        owned.length === 1 ? owned[0] : undefined;
      if (!mappings[logical.id] && owned.length > 1) {
        review.blockers.push('Multiple site groups have the exact solution ownership marker; explicit existing-group mapping required: ' + logical.name);
      }
      if (mappings[logical.id] && !native) { review.blockers.push('Mapped site group no longer exists: ' + logical.name); }
      if (!mappings[logical.id] && candidates.length && !native) {
        review.blockers.push('Explicit existing-group mapping required for name collision: ' + name);
      }
      if (native && review.groups.some(group => group.native && group.native.Id === native.Id)) {
        review.blockers.push('Each logical group must map to a distinct native group.');
      }
      if (native && native.Title !== name) {
        review.warnings.push('Retain existing site group "' + native.Title + '" for "' + logical.name +
          '". New managed-group name would be "' + name + '"; no automatic rename or membership changes.');
      }
      review.groups.push({ logicalId: logical.id, name: native ? native.Title : name, marker, description: marker + (logical.description ? '\n' + logical.description : ''),
        native: native ? copy(native) : undefined,
        create: !native && !owned.length && !candidates.length && !mappings[logical.id], candidates: copy(nativeGroups),
        membershipUrl: native ? this.webUrl.replace(/\/$/, '') + '/_layouts/15/people.aspx?MembershipGroupId=' + native.Id : undefined });
    }
    review.roles = await this.roles(solution);
    if (solution.security && (solution.security.folders || []).length && solution.security.profiles.length) {
      const limited = (await this.transport.collection<SecurityNativeRole>('/web/roledefinitions')).filter(role => role.RoleTypeKind === 1);
      if (limited.length !== 1) { throw new Error('Private-folder ancestor Limited Access identity is missing or ambiguous.'); }
      validatePrivateFolderLimitedAccessRole(limited[0]); review.limitedAccessRole = nativeRole(limited[0]);
    }
    for (const resource of solution.resources.filter(value => !!value.itemPrivacy)) {
      if (resource.kind !== 'list' || ['all', 'own'].indexOf(resource.itemPrivacy.read) < 0 ||
          ['all', 'own', 'none'].indexOf(resource.itemPrivacy.write) < 0) { throw new Error('Item privacy is supported only on lists with a valid policy.'); }
      const target = await this.resolveTarget(solution, 'resource', resource.id, bindings, allowMissing); safeTarget(target, 'resource', resource.id);
      let current: { read: 'all' | 'own'; write: 'all' | 'own' | 'none' };
      if (target.path) { await this.transport.managePermissions(target.path); current = await this.privacy(target.path); }
      review.itemPrivacy.push({ resourceId: resource.id, title: target.title, target, current, desired: copy(resource.itemPrivacy) });
      review.warnings.push(target.title + ': Own means Created By. Manage Lists bypasses item privacy; imported Author identities must be verified.');
    }
    const folders = solution.security && solution.security.folders || [];
    if (Object.keys(folderOwners).some(id => !folders.some(folder => folder.id === id) || !positive(folderOwners[id]))) {
      throw new Error('Folder owners must reference configured folder IDs and positive destination-local principal IDs.');
    }
    for (const definition of folders) {
      const target = await this.resolveTarget(solution, 'resource', definition.resourceId, bindings, allowMissing);
      safeTarget(target, 'resource', definition.resourceId);
      let folder: SecurityFolderReview;
      try { folder = await this.folder(solution, definition, target, folderOwners[definition.id]); } catch (error) {
        folder = { definition: copy(definition), url: '', exists: false, current: [], target: copy(target), unique: false,
          children: [], descendantCount: 0, evidenceComplete: false, blockers: [error.message || String(error)], warnings: [] };
        review.folders.push(folder); review.blockers = review.blockers.concat(folder.blockers); continue;
      }
      review.folders.push(folder);
      review.warnings = review.warnings.concat(folder.warnings);
      if (!folder.owner) { folder.blockers.push(definition.name + ': select an explicit destination-local owner.'); }
      if (!this.folderClaims) { folder.blockers.push(definition.name + ': destination-local folder ownership storage is unavailable.'); }
      if (folder.exists && !folder.claim) { folder.blockers.push(definition.name + ': existing unowned folders are never adopted.'); }
      if (folder.exists && folder.claim && !folder.claim.nativePath) {
        folder.blockers.push(definition.name + ': incomplete folder ownership reservation requires manual investigation.');
      }
      if (!folder.exists && folder.claim && folder.claim.nativePath) {
        folder.blockers.push(definition.name + ': claimed native folder is missing; automatic replacement is prohibited.');
      }
      if (folder.claim && (!folder.owner || canonical(folder.claim.owner) !== canonical(folder.owner))) {
        folder.blockers.push(definition.name + ': owner change or native owner identity drift requires manual investigation.');
      }
      if (folder.exists && (!folder.unique || folder.children.length)) {
        folder.blockers.push(definition.name + ': private folder requires unique permissions and no unique descendant exceptions.');
      }
      if (folder.exists && folder.claim && folder.owner) {
        const expected = this.folderExpected(folder, review, false);
        if (!expected || !securityAssignmentsEqual(folder.current, expected)) {
          folder.blockers.push(definition.name + ': existing folder ACL differs from the exact reviewed owner/reviewers/administrator ACL.');
        }
      }
      review.blockers = review.blockers.concat(folder.blockers);
    }
    if (review.groups.some(group => group.create) || review.roles.some(role => role.create)) { await this.transport.managePermissions('/web'); }
    for (const kind of ['resource', 'page'] as ('resource' | 'page')[]) {
      const objects = kind === 'resource' ? solution.resources : solution.pages;
      for (const object of objects) {
        const profile = scopeSecurityProfile(solution, kind, object.id); if (!profile) { continue; }
        const target = await this.resolveTarget(solution, kind, object.id, bindings, allowMissing); safeTarget(target, kind, object.id);
        if (target.path && review.scopes.some(scope => scope.target.path.toLowerCase() === target.path.toLowerCase())) {
          review.blockers.push('Two logical scopes resolve to the same native permission target: ' + target.title);
        }
        review.scopes.push(await this.scope(target, profile));
      }
    }
    review.warnings.push('Members and owners remain destination-local. No site-web grants, group deletion or shared Pages-library lockdown are performed.');
    review.warnings.push('Existing unique child permissions remain exceptions; unique children are never reset.');
    review.scopes.forEach(scope => {
      if (scope.profile.mode === 'additive') { review.warnings.push(scope.target.title + ': additive access preserves existing grants and cannot guarantee lockdown.'); }
      if (scope.profile.mode === 'managed') { review.warnings.push(scope.target.title + ': managed grants replaces permissions only for groups explicitly granted by this profile; other principals and group memberships are preserved.'); }
      if (scope.children.length) { review.warnings.push(scope.target.title + ': ' + scope.children.length + ' unique child permission exceptions remain.'); }
      if (scope.target.missing) { review.warnings.push(scope.target.title + ': new resource must be provisioned with inherited permissions before security execution.'); }
      if (scope.desired.some(grant => grant.permission === 'FullControl')) { review.warnings.push(scope.target.title + ': administrative Full Control requires explicit approval of this review.'); }
    });
    review.fingerprint = solutionSecurityFingerprint(review); return review;
  }
  public async review(solution: SolutionDefinition, bindings: Binding[], groupMappings: { [id: string]: number } = {},
    folderOwners: { [id: string]: number } = {}): Promise<SolutionSecurityReview> {
    this.issued = undefined; this.preflight = undefined; this.lastResult = undefined;
    let result: SolutionSecurityReview;
    try { result = await this.build(solution, bindings, groupMappings, true, folderOwners); } catch (error) {
      result = { fingerprint: '', definition: this.definition(solution), webUrl: this.webUrl, administrator: { id: 0, title: '' },
        groupMappings: copy(groupMappings), folderOwners: copy(folderOwners), folders: [], itemPrivacy: [], groups: [], roles: [], scopes: [], blockers: [error.message || String(error)], warnings: [] };
      result.fingerprint = solutionSecurityFingerprint(result);
    }
    this.issued = copy(result); return copy(result);
  }
  private check(review: SolutionSecurityReview, solution: SolutionDefinition): void {
    validateSolutionSecurityFingerprint(review);
    if (!this.issued || this.issued.fingerprint !== review.fingerprint || review.definition !== this.definition(solution) ||
        review.webUrl !== this.webUrl || review.blockers.length) { throw new Error('Security review is missing, blocked or stale. Review again before applying.'); }
  }
  public async verifyBeforeInfrastructure(review: SolutionSecurityReview, solution: SolutionDefinition, bindings: Binding[]): Promise<void> {
    this.preflight = undefined; this.check(review, solution);
    const fresh = await this.build(solution, bindings, review.groupMappings, true, review.folderOwners);
    if (fresh.fingerprint !== review.fingerprint) { throw new Error('Native security changed after review. No security writes were made; review again.'); }
    this.preflight = review.fingerprint;
  }
  private async currentScope(scope: SecurityScopeReview, solution: SolutionDefinition, bindings: Binding[]): Promise<SecurityScopeReview> {
    const target = await this.resolveTarget(solution, scope.target.kind, scope.target.objectId, bindings, false);
    safeTarget(target, scope.target.kind, scope.target.objectId);
    const fresh = await this.scope(target, scope.profile);
    if (scope.target.missing) {
      if (!target.path || target.missing || fresh.unique || fresh.children.length) {
        throw new Error('New resource has unexpected unique permissions: ' + target.title + '. Review again.');
      }
    } else if (canonical(scope) !== canonical(fresh)) { throw new Error('ACL or target identity changed after review: ' + target.title); }
    return fresh;
  }
  private async mutate(path: string, action: string, body: string, verify: () => Promise<boolean>, progress: (label: string) => Promise<void>,
    guard?: () => Promise<void>, method: string = 'POST'): Promise<void> {
    const operation: SolutionSecurityOperation = { path, action, status: 'planned' }; this.lastResult.operations.push(operation);
    try { await progress(action); if (guard) { await guard(); } } catch (error) {
      operation.status = 'failed'; operation.error = error.message || String(error); throw error;
    }
    let failure: Error;
    try { await this.transport.request(path, method, body); } catch (error) { failure = error; }
    let correct = false;
    try { correct = await verify(); } catch (error) { failure = failure || error; }
    if (!correct) {
      operation.status = 'failed'; operation.error = failure ? failure.message || String(failure) : 'Exact native post-write verification failed.';
      throw new Error(action + ': ' + operation.error);
    }
    operation.status = 'verified'; if (failure) { operation.reconciled = true; }
    await progress(action + ' — verified');
  }
  private expected(scope: SecurityScopeReview, review: SolutionSecurityReview): SecurityAssignment[] {
    const managedIds = scope.desired.map(grant => this.lastResult.groups[grant.groupId]);
    const result: SecurityAssignment[] = scope.profile.mode === 'additive' ? copy(scope.current) :
      scope.profile.mode === 'managed' ? copy(scope.current.filter(row => managedIds.indexOf(row.principalId) < 0)) : [];
    const add = (principalId: number, roleId: number, title: string): void => {
      let row = result.filter(value => value.principalId === principalId)[0];
      if (!row) { row = { principalId, title, roleIds: [] }; result.push(row); }
      if (row.roleIds.indexOf(roleId) < 0) { row.roleIds.push(roleId); }
    };
    add(review.administrator.id, this.lastResult.roles.FullControl, review.administrator.title);
    scope.desired.forEach(grant => add(this.lastResult.groups[grant.groupId], this.lastResult.roles[grant.permission], grant.groupId));
    if (review.limitedAccessRole) {
      scope.current.forEach(row => {
        if (row.roleIds.indexOf(review.limitedAccessRole.Id) >= 0 && this.privateAncestorPrincipal(scope.target, row.principalId, review)) {
          add(row.principalId, review.limitedAccessRole.Id, row.title);
        }
      });
    }
    return result;
  }
  private privateAncestorPrincipal(target: SecurityTarget, principalId: number, review: SolutionSecurityReview): boolean {
    return target.kind === 'resource' && review.folders.some(folder => folder.definition.resourceId === target.objectId &&
      (!!folder.owner && folder.owner.Id === principalId ||
        folder.definition.reviewerGroupIds.some(id => this.lastResult.groups[id] === principalId)));
  }
  private withoutPrivateLimitedAccess(target: SecurityTarget, assignments: SecurityAssignment[], review: SolutionSecurityReview): SecurityAssignment[] {
    if (!review.limitedAccessRole) { return assignments; }
    return assignments.map(row => ({ ...row, roleIds: row.roleIds.filter(roleId => roleId !== review.limitedAccessRole.Id ||
      !this.privateAncestorPrincipal(target, row.principalId, review)) })).filter(row => row.roleIds.length);
  }
  private async executeFolder(initial: SecurityFolderReview, review: SolutionSecurityReview, solution: SolutionDefinition, bindings: Binding[],
    progress: (label: string) => Promise<void>): Promise<void> {
    let state = copy(initial);
    const read = async (): Promise<SecurityFolderReview> => {
      const target = await this.resolveTarget(solution, 'resource', state.definition.resourceId, bindings, false);
      safeTarget(target, 'resource', state.definition.resourceId);
      return this.folder(solution, state.definition, target, state.owner.Id);
    };
    const guard = async (): Promise<void> => {
      await this.assertNativeIdentities(review);
      if (canonical(await read()) !== canonical(state)) { throw new Error('Private folder identity, claim or ACL drift before write.'); }
    };
    const expected = this.folderExpected(state, review, true);
    if (!expected || !this.folderClaims) { throw new Error('Private folder owner, reviewers, roles or ownership storage unresolved.'); }
    await guard();
    if (!state.exists) {
      const claim: SecurityFolderClaim = { solutionId: solution.id, resourceId: state.definition.resourceId,
        folderId: state.definition.id, url: state.url, owner: copy(state.owner) };
      await progress('Reserve destination-local private folder ownership: ' + state.definition.name);
      await guard();
      await this.folderClaims.write(claim);
      state.claim = claim;
      await guard();
      const slash = state.url.lastIndexOf('/');
      await this.mutate(this.folderPath(state.url.slice(0, slash)) + "/folders/add(url='" + state.definition.name + "')",
        'Create empty private folder: ' + state.definition.name, undefined, async () => {
          const created = await read();
          if (!created.exists || created.unique || created.descendantCount !== 0 || canonical(created.claim) !== canonical(claim)) { return false; }
          state = created; return true;
        }, progress, guard);
      await this.mutate(state.target.path + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)',
        'Isolate empty private folder for applying administrator only', undefined, async () => {
          const isolated = await read();
          const administrator: SecurityAssignment[] = [{ principalId: review.administrator.id,
            title: review.administrator.title, roleIds: [this.lastResult.roles.FullControl] }];
          if (!isolated.unique || isolated.descendantCount !== 0 || !securityAssignmentsEqual(isolated.current, administrator)) { return false; }
          state = isolated; return true;
        }, progress, guard);
      await progress('Bind private folder ownership to verified native item identity');
      await guard();
      const bound = { ...claim, nativePath: state.target.path };
      await this.folderClaims.write(bound);
      state.claim = bound;
      await guard();
      for (const assignment of expected) {
        for (const roleId of assignment.roleIds) {
          if (state.current.some(row => row.principalId === assignment.principalId && row.roleIds.indexOf(roleId) >= 0)) { continue; }
          const next = copy(state.current);
          let entry = next.filter(row => row.principalId === assignment.principalId)[0];
          if (!entry) { entry = { principalId: assignment.principalId, title: assignment.title, roleIds: [] }; next.push(entry); }
          entry.roleIds.push(roleId);
          await this.mutate(state.target.path + '/roleassignments/addroleassignment(principalid=' + assignment.principalId + ',roledefid=' + roleId + ')',
            'Grant explicit private folder access: ' + assignment.title, undefined, async () => {
              const now = await read();
              if (!now.unique || now.descendantCount !== 0 || !securityAssignmentsEqual(now.current, next)) { return false; }
              state = now; return true;
            }, progress, guard);
        }
      }
    }
    await guard();
    if (!state.unique || state.children.length || !securityAssignmentsEqual(state.current, expected)) {
      throw new Error('Exact private folder ACL/descendant verification failed.');
    }
    this.lastResult.scopes.push({ target: copy(state.target), assignments: copy(state.current), verified: true });
    await progress('Private folder owner, reviewers and administrator ACL verified: ' + state.definition.name);
  }
  public async executeAfterInfrastructure(review: SolutionSecurityReview, solution: SolutionDefinition, bindings: Binding[],
    onProgress: (label: string) => Promise<void>): Promise<void> {
    this.check(review, solution);
    if (this.preflight !== review.fingerprint) { throw new Error('Security requires freshness preflight under the main Apply lock.'); }
    this.preflight = undefined;
    this.lastResult = { fingerprint: review.fingerprint, groups: {}, roles: {}, operations: [], scopes: [] };
    try {
      if (!requiresSolutionSecurity(solution)) { return; }
      // Recheck metadata/permissions and every existing ACL before the first native write.
      const fresh = await this.build(solution, bindings, review.groupMappings, true, review.folderOwners);
      if (canonical(fresh.groups) !== canonical(review.groups) || canonical(fresh.roles) !== canonical(review.roles) ||
          canonical(fresh.administrator) !== canonical(review.administrator) || canonical(fresh.limitedAccessRole) !== canonical(review.limitedAccessRole) ||
          fresh.blockers.length) {
        throw new Error('Native groups, roles or operator changed while infrastructure was running.');
      }
      const scopes: SecurityScopeReview[] = [];
      for (const scope of review.scopes) { scopes.push(await this.currentScope(scope, solution, bindings)); }
      for (const privacy of review.itemPrivacy) {
        const now = fresh.itemPrivacy.filter(row => row.resourceId === privacy.resourceId)[0];
        if (!now || !now.target.path || privacy.target.path && canonical(now) !== canonical(privacy)) {
          throw new Error('List privacy or destination identity changed after review.');
        }
      }
      for (const folder of review.folders) {
        const now = fresh.folders.filter(row => row.definition.id === folder.definition.id)[0];
        if (!now || !now.url || folder.url && canonical(now) !== canonical(folder) || !now.owner) {
          throw new Error('Folder identity, ownership, ACL or descendants changed after review.');
        }
      }
      const guardPrivacyTargets = async (): Promise<void> => {
        for (const privacy of fresh.itemPrivacy) {
          const target = await this.resolveTarget(solution, 'resource', privacy.resourceId, bindings, false);
          safeTarget(target, 'resource', privacy.resourceId);
          if (canonical(target) !== canonical(privacy.target) || canonical(await this.privacy(target.path)) !== canonical(privacy.current)) {
            throw new Error('List privacy drift before native security write.');
          }
        }
        for (const folder of fresh.folders) {
          const target = await this.resolveTarget(solution, 'resource', folder.definition.resourceId, bindings, false);
          safeTarget(target, 'resource', folder.definition.resourceId);
          if (canonical(await this.folder(solution, folder.definition, target, folder.owner.Id)) !== canonical(folder)) {
            throw new Error('Folder identity, claim or ACL drift before native security write.');
          }
        }
      };
      for (const group of review.groups) {
        if (group.native) { this.lastResult.groups[group.logicalId] = group.native.Id; continue; }
        if (!group.create) { throw new Error('Unresolved group mapping: ' + group.name); }
        const before = await this.transport.collection<SecurityNativeGroup>('/web/sitegroups?$select=Id,Title,Description,PrincipalType');
        if (before.some(row => row.Title.toLowerCase() === group.name.toLowerCase())) { throw new Error('Site group name collision appeared after review: ' + group.name); }
        await this.mutate('/web/sitegroups', 'Create site group ' + group.name, JSON.stringify({
          __metadata: { type: 'SP.Group' }, Title: group.name, Description: group.description
        }), async () => {
          const matches = (await this.transport.collection<SecurityNativeGroup>('/web/sitegroups?$select=Id,Title,Description,PrincipalType'))
            .filter(row => row.Title === group.name && row.Description === group.description);
          if (matches.length !== 1) { return false; }
          this.lastResult.groups[group.logicalId] = this.group(matches[0]).Id; return true;
        }, onProgress, async () => {
          await guardPrivacyTargets();
          await this.transport.managePermissions('/web');
          const groups = await this.transport.collection<SecurityNativeGroup>('/web/sitegroups?$select=Id,Title,Description,PrincipalType');
          if (groups.some(row => row.Title.toLowerCase() === group.name.toLowerCase())) { throw new Error('Site group name collision appeared before creation.'); }
        });
      }
      for (const role of review.roles) {
        if (role.native) { this.lastResult.roles[role.permission] = role.native.Id; continue; }
        const marker = '[SPS-SIM-SECURITY-ROLE:1:' + solution.id + ']';
        const before = await this.transport.collection<AccessRole>('/web/roledefinitions');
        if (before.some(row => row.Name.toLowerCase() === role.name.toLowerCase())) { throw new Error('Permission level name collision appeared after review.'); }
        await this.mutate('/web/roledefinitions', 'Create ContributeNoDelete permission level', JSON.stringify({
          __metadata: { type: 'SP.RoleDefinition' }, Name: role.name, Description: marker,
          BasePermissions: { __metadata: { type: 'SP.BasePermissions' }, Low: String(role.low), High: String(role.high) }
        }), async () => {
          const matches = (await this.transport.collection<SecurityNativeRole>('/web/roledefinitions')).filter(row => row.Name === role.name);
          if (matches.length !== 1 || matches[0].Description !== marker || matches[0].RoleTypeKind !== 0) { return false; }
          validateSolutionSecurityRole(matches[0], role.permission);
          if (mask(matches[0]).low !== role.low || mask(matches[0]).high !== role.high) { return false; }
          this.lastResult.roles[role.permission] = matches[0].Id; return true;
        }, onProgress, async () => {
          await guardPrivacyTargets();
          await this.transport.managePermissions('/web');
          const roles = (await this.transport.collection<SecurityNativeRole>('/web/roledefinitions')).map(nativeRole);
          if (roles.some(row => row.Name.toLowerCase() === role.name.toLowerCase())) { throw new Error('Permission level name collision appeared before creation.'); }
          for (const reviewedRole of review.roles.filter(value => value.native)) {
            if (!roles.some(row => canonical(row) === canonical(reviewedRole.native))) { throw new Error('Reviewed source role changed before role creation.'); }
          }
        });
      }
      for (const scope of scopes) {
        const path = scope.target.path;
        // Creation of groups/roles can take time. Never overwrite intervening ACL drift.
        const now = await this.scope(scope.target, scope.profile);
        if (canonical(scope) !== canonical(now)) { throw new Error('ACL drift before security execution: ' + scope.target.title); }
        await this.assertNativeIdentities(review);
        const expected = this.expected(scope, review);
        let current = copy(scope.current);
        let expectedUnique = scope.unique;
        const guard = async (): Promise<void> => {
          await guardPrivacyTargets();
          await this.assertNativeIdentities(review);
          const target = await this.resolveTarget(solution, scope.target.kind, scope.target.objectId, bindings, false);
          safeTarget(target, scope.target.kind, scope.target.objectId);
          if (canonical(target) !== canonical(scope.target)) { throw new Error('Target identity drift before native write.'); }
          const state = await this.scope(target, scope.profile);
          if (state.unique !== expectedUnique || canonical(state.children) !== canonical(scope.children) ||
              !securityAssignmentsEqual(state.current, current)) { throw new Error('ACL drift before native write: ' + scope.target.title); }
        };
        if (!scope.unique) {
          await this.mutate(path + '/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)', 'Preserve children; isolate ' + scope.target.title, undefined,
            async () => {
              const state = await this.transport.request<{ HasUniqueRoleAssignments: boolean }>(path + '?$select=HasUniqueRoleAssignments');
              return state.HasUniqueRoleAssignments === true && securityAssignmentsEqual(await this.assignments(path), scope.current);
            }, onProgress, guard);
          expectedUnique = true;
        }
        current = await this.assignments(path);
        for (const row of expected) {
          for (const roleId of row.roleIds) {
            if (current.some(value => value.principalId === row.principalId && value.roleIds.indexOf(roleId) >= 0)) { continue; }
            const next = copy(current);
            let entry = next.filter(value => value.principalId === row.principalId)[0];
            if (!entry) { entry = { principalId: row.principalId, title: row.title, roleIds: [] }; next.push(entry); }
            entry.roleIds.push(roleId);
            await this.mutate(path + '/roleassignments/addroleassignment(principalid=' + row.principalId + ',roledefid=' + roleId + ')',
              'Grant ' + row.title + ' on ' + scope.target.title, undefined,
              async () => securityAssignmentsEqual(await this.assignments(path), next), onProgress, guard);
            current = next;
          }
        }
        if (scope.profile.mode === 'lockdown' || scope.profile.mode === 'managed') {
          for (const row of copy(current)) {
            for (const roleId of row.roleIds) {
              if (expected.some(value => value.principalId === row.principalId && value.roleIds.indexOf(roleId) >= 0)) { continue; }
              const next = copy(current);
              const entry = next.filter(value => value.principalId === row.principalId)[0]; entry.roleIds = entry.roleIds.filter(id => id !== roleId);
              const remaining = next.filter(value => value.roleIds.length);
              await this.mutate(path + '/roleassignments/removeroleassignment(principalid=' + row.principalId + ',roledefid=' + roleId + ')',
                'Remove replaced grant on ' + scope.target.title, undefined,
                async () => securityAssignmentsEqual(await this.assignments(path), remaining), onProgress, guard);
              current = remaining;
            }
          }
        }
        const actual = await this.scope(scope.target, scope.profile);
        if (!actual.unique || canonical(actual.children) !== canonical(scope.children) || !securityAssignmentsEqual(actual.current, expected)) {
          throw new Error('Exact ACL/inheritance/unique-child verification failed: ' + scope.target.title);
        }
        await this.assertNativeIdentities(review);
        this.lastResult.scopes.push({ target: copy(scope.target), assignments: actual.current, verified: true });
        await onProgress('Security verified: ' + scope.target.title);
      }
      for (const privacy of fresh.itemPrivacy) {
        let current = copy(privacy.current);
        const guard = async (): Promise<void> => {
          await guardPrivacyTargets();
          await this.assertNativeIdentities(review);
          const target = await this.resolveTarget(solution, 'resource', privacy.resourceId, bindings, false);
          safeTarget(target, 'resource', privacy.resourceId);
          await this.transport.managePermissions(target.path);
          if (canonical(target) !== canonical(privacy.target) || canonical(await this.privacy(target.path)) !== canonical(current)) {
            throw new Error('Native list privacy changed before write.');
          }
        };
        if (canonical(current) === canonical(privacy.desired)) { await guard(); continue; }
        await this.mutate(privacy.target.path, 'Apply reviewed list item privacy: ' + privacy.title, JSON.stringify({
          __metadata: { type: 'SP.List' }, ReadSecurity: privacy.desired.read === 'all' ? 1 : 2,
          WriteSecurity: privacy.desired.write === 'all' ? 1 : privacy.desired.write === 'own' ? 2 : 4
        }), async () => canonical(await this.privacy(privacy.target.path)) === canonical(privacy.desired), onProgress, guard, 'MERGE');
        current = copy(privacy.desired);
        privacy.current = copy(privacy.desired);
      }
      for (const reviewed of fresh.folders) {
        await this.executeFolder(reviewed, review, solution, bindings, onProgress);
      }
      for (const scope of scopes) {
        const now = await this.scope(scope.target, scope.profile);
        const knownChildren = scope.children.slice();
        this.lastResult.scopes.filter(value => value.target.kind === 'resource' &&
          value.target.objectId === scope.target.objectId && value.target.path.indexOf(scope.target.path + '/items(') === 0)
          .forEach(value => {
            const childId = Number(value.target.path.match(/\/items\(([1-9][0-9]*)\)$/)[1]);
            if (knownChildren.indexOf(childId) < 0) { knownChildren.push(childId); }
          });
        if (!now.unique || canonical(now.children) !== canonical(knownChildren.sort((a, b) => a - b)) ||
            !securityAssignmentsEqual(this.withoutPrivateLimitedAccess(scope.target, now.current, review),
              this.withoutPrivateLimitedAccess(scope.target, this.expected(scope, review), review))) {
          throw new Error('Ancestor ACL or unreviewed unique descendants changed during private folder execution.');
        }
        const result = this.lastResult.scopes.filter(value => value.target.path === scope.target.path)[0];
        if (result) { result.assignments = now.current; }
      }
      await this.assertNativeIdentities(review);
      for (const privacy of fresh.itemPrivacy) {
        if (canonical(await this.privacy(privacy.target.path)) !== canonical(privacy.desired)) {
          throw new Error('List privacy drift during final native verification.');
        }
      }
    } catch (error) { error.securityResult = copy(this.lastResult); throw error; }
    finally { this.issued = undefined; }
  }
  private async assertNativeIdentities(review: SolutionSecurityReview): Promise<void> {
    const user = await this.transport.request<SecurityPrincipal>('/web/currentuser');
    if (!user || user.Id !== review.administrator.id || user.Title !== review.administrator.title || user.PrincipalType !== 1) {
      throw new Error('Applying administrator identity changed.');
    }
    for (const folder of review.folders) {
      if (!folder.owner || canonical(await this.owner(folder.owner.Id)) !== canonical(folder.owner)) {
        throw new Error('Native folder owner identity changed.');
      }
      if (review.limitedAccessRole) {
        const native = nativeRole(await this.transport.request<SecurityNativeRole>('/web/roledefinitions/getbyid(' + review.limitedAccessRole.Id + ')'));
        validatePrivateFolderLimitedAccessRole(native);
        if (canonical(native) !== canonical(review.limitedAccessRole)) { throw new Error('Native Limited Access role changed during private folder execution.'); }
      }
    }
    for (const group of review.groups) {
      const native = this.group(await this.transport.request<SecurityNativeGroup>('/web/sitegroups/getbyid(' + this.lastResult.groups[group.logicalId] + ')'));
      if (group.native ? canonical(native) !== canonical(group.native) : native.Title !== group.name || native.Description !== group.description) {
        throw new Error('Native group identity changed during execution: ' + group.name);
      }
    }
    for (const role of review.roles) {
      const native = nativeRole(await this.transport.request<SecurityNativeRole>('/web/roledefinitions/getbyid(' + this.lastResult.roles[role.permission] + ')'));
      validateSolutionSecurityRole(native, role.permission);
      if (role.native ? canonical(native) !== canonical(role.native) : native.Name !== role.name ||
          mask(native).low !== role.low || mask(native).high !== role.high ||
          native.Description !== '[SPS-SIM-SECURITY-ROLE:1:' + JSON.parse(review.definition).id + ']') {
        throw new Error('Native permission level identity changed during execution.');
      }
    }
  }
  public async apply(review: SolutionSecurityReview, solution: SolutionDefinition, bindings: Binding[],
    onProgress: (label: string) => Promise<void>): Promise<void> {
    await this.verifyBeforeInfrastructure(review, solution, bindings);
    await this.executeAfterInfrastructure(review, solution, bindings, onProgress);
  }
}

import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SPPermission } from '@microsoft/sp-page-context';
import { sha256 } from 'js-sha256';
import { AccessTransport, AccessRole } from './managerAccess';
import { IssueFileTransport } from './issueEvidence';
import { storageFieldMatches, storageFieldProperties } from './storageFields';
import { SolutionDefinition, validateSolution } from './engine';
import { ReporterDocument, ReporterDocumentRevision, ReporterPublication, privateDocumentFilename, parseReporterPublication, reporterDocumentRevision, validateReporterRevision, verifyReporterBytes } from './reporterDocuments';

interface Library {
  Id: string; Title: string; Description: string; BaseTemplate: number; HasUniqueRoleAssignments: boolean;
  EnableVersioning: boolean; EnableMinorVersions: boolean; EnableModeration: boolean;
  ListItemEntityTypeFullName: string; RootFolder: { ServerRelativeUrl: string };
}
interface Grant { PrincipalId: number; Member: { Title: string }; RoleDefinitionBindings: { results: AccessRole[] }; }
export interface Audience { principalId: number; title: string; roleId: number; }
interface TrackerAudienceList {
  Id: string; Title: string; Description: string; BaseTemplate: number; HasUniqueRoleAssignments: boolean; ReadSecurity: number; WriteSecurity: number;
}
interface FileRow {
  [name: string]: string | number | boolean | { Length: string | number; ETag: string; ServerRelativeUrl: string } | { etag: string };
  Id: number; FileLeafRef: string; FileRef: string; FSObjType: number; HasUniqueRoleAssignments: boolean; ReporterPublication?: string;
  SolutionId: string; DocumentId: string; ContentId: string; Sha256: string; OriginalName: string;
  File: { Length: string | number; ETag: string; ServerRelativeUrl: string }; __metadata: { etag: string };
}
interface NativeFileVersion { ID: number; Size: string | number; }
export interface ReporterDocumentSetup { fingerprint: string; exists: boolean; libraryName: string; legacyCount: number; legacyUrl: string; }
export interface ReporterDocumentAccessReview {
  fingerprint: string; libraryName: string; existing: { principalId: number; title: string; roleIds: number[] }[]; audience: Audience[];
}
export interface ReporterDocumentPublishReview {
  fingerprint: string; revision: ReporterDocumentRevision; replacing: ReporterDocument[]; published: string; audience: Audience[];
  source: { itemId: number; etag: string; fileEtag: string };
}
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(title: string): string { return "/web/lists/getByTitle('" + quote(title) + "')"; }
function filePath(url: string): string { return "/web/getFileByServerRelativeUrl('" + quote(url) + "')"; }
function copy<T>(value: T): T { return JSON.parse(JSON.stringify(value)); }
function integer(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && Math.floor(value) === value; }
function mask(role: AccessRole): SPPermission {
  const words = role && role.BasePermissions;
  if (!words || [words.Low, words.High].some(value => value === undefined || !isFinite(Number(value)) ||
      Math.floor(Number(value)) !== Number(value) || Number(value) < -2147483648 || Number(value) > 4294967295)) {
    throw new Error(strings.ReporterDocumentsSecurityInvalid);
  }
  return new SPPermission({ Low: Number(words.Low), High: Number(words.High) });
}

export class ReporterDocumentStore {
  private setupApproval: string;
  private accessApproval: string;
  private publishApproval: string;
  private publishSecurity: string;
  private publishRows: string;
  private withdrawalApproval: string;
  private withdrawalSecurity: string;
  private legacyApproval: string;
  public constructor(private transport: AccessTransport, public readonly webUrl: string, private prefix: string,
    private definitionsName: string, private files?: IssueFileTransport) {}
  public libraryName(): string { return this.prefix + 'Documents'; }
  private path(): string { return listPath(this.libraryName()); }
  private marker(): string { return '[SPS-SIM:1:' + this.prefix + ']'; }
  private async libraries(): Promise<Library[]> {
    return this.transport.collection<Library>('/web/lists?$select=Id,Title,Description,BaseTemplate,HasUniqueRoleAssignments,EnableVersioning,' +
      'EnableMinorVersions,EnableModeration,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=Title eq \'' + quote(this.libraryName()) + '\'');
  }
  private validateLibrary(library: Library, secured: boolean): void {
    const root = library && library.RootFolder && library.RootFolder.ServerRelativeUrl;
    const webPath = new URL(this.webUrl).pathname.replace(/\/$/, '');
    if (!library || library.Title !== this.libraryName() || library.BaseTemplate !== 101 || typeof library.Description !== 'string' ||
        library.Description.indexOf(this.marker()) !== 0 ||
        typeof root !== 'string' || root.indexOf(webPath + '/') !== 0 || /[?#%\\]/.test(root) || /(^|\/)\.\.?($|\/)/.test(root) ||
        !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(library.Id) || !library.ListItemEntityTypeFullName ||
        secured && (!library.HasUniqueRoleAssignments || !library.EnableVersioning || library.EnableMinorVersions || library.EnableModeration)) {
      throw new Error(strings.ReporterDocumentsStorageInvalid + ' ' + this.libraryName() + ': ' +
        (!library ? 'library details are missing.' :
          'manager ownership=' + (typeof library.Description === 'string' && library.Description.indexOf(this.marker()) === 0) +
          '; document library=' + (library.BaseTemplate === 101) + '; root=' + root +
          '; unique permissions=' + library.HasUniqueRoleAssignments + '; versioning=' + library.EnableVersioning +
          '; minor versions=' + library.EnableMinorVersions + '; content approval=' + library.EnableModeration +
          '; native item type=' + library.ListItemEntityTypeFullName + '.') + ' ' + strings.ReporterDocumentsStorageRecovery);
    }
  }
  private async library(): Promise<Library & { properties: { [name: string]: string } }> {
    const values = await this.libraries();
    if (values.length !== 1) { throw new Error(strings.ReporterDocumentsSetupRequired); }
    this.validateLibrary(values[0], true);
    const fields = await this.transport.collection<{ InternalName: string; EntityPropertyName: string; TypeAsString: string; RichText: boolean; ReadOnlyField: boolean }>(this.path() + '/fields');
    const names = ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName', 'ReporterPublication'];
    const properties = storageFieldProperties(fields, names, true);
    const field = fields.filter(value => storageFieldMatches(value, 'ReporterPublication'))[0];
    if (field.RichText !== false) {
      throw new Error(strings.ReporterDocumentsStorageInvalid + ' ReporterPublication must be a plain-text multiline field. ' +
        strings.ReporterDocumentsStorageRecovery);
    }
    if (Object.keys(properties).some(name =>
      ['file', 'fileref', 'fileleafref', 'fsobjtype', 'hasuniqueroleassignments'].indexOf(properties[name].toLowerCase()) >= 0)) {
      throw new Error(strings.ReporterDocumentsStorageInvalid + ' Document metadata conflicts with native file properties.');
    }
    return { ...values[0], properties };
  }
  public async connect(): Promise<boolean> {
    if (!(await this.libraries()).length) { return false; }
    await this.library(); return true;
  }
  private async grants(path: string): Promise<Grant[]> {
    const grants = await this.transport.collection<Grant>(path +
      '/roleassignments?$select=PrincipalId,Member/Title,RoleDefinitionBindings/Id,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind,RoleDefinitionBindings/BasePermissions&$expand=Member,RoleDefinitionBindings');
    if (!grants.length || grants.some((grant, index) => !integer(grant.PrincipalId) ||
        grants.some((other, before) => before < index && other.PrincipalId === grant.PrincipalId) || !grant.Member || !grant.Member.Title ||
        !grant.RoleDefinitionBindings || !Array.isArray(grant.RoleDefinitionBindings.results) || !grant.RoleDefinitionBindings.results.length ||
        grant.RoleDefinitionBindings.results.some(role => !integer(role.Id)))) {
      throw new Error(strings.ReporterDocumentsSecurityInvalid);
    }
    grants.forEach(grant => grant.RoleDefinitionBindings.results.forEach(role => mask(role)));
    return grants.sort((left, right) => left.PrincipalId - right.PrincipalId).map(grant => ({
      ...grant, RoleDefinitionBindings: { results: grant.RoleDefinitionBindings.results.slice().sort((left, right) => left.Id - right.Id) }
    }));
  }
  private async roles(): Promise<{ read: AccessRole; full: AccessRole }> {
    const roles = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const read = roles.filter(role => role.RoleTypeKind === 2); const full = roles.filter(role => role.RoleTypeKind === 5);
    if (read.length !== 1 || full.length !== 1) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
    this.transport.validateRole(read[0], true);
    const allowed = [SPPermission.viewListItems, SPPermission.openItems, SPPermission.viewVersions, SPPermission.viewFormPages,
      SPPermission.open, SPPermission.viewPages, SPPermission.layoutsPage, SPPermission.browserUserInfo,
      SPPermission.useClientIntegration, SPPermission.useRemoteAPIs, SPPermission.createAlerts, SPPermission.editMyUserInfo];
    let low = 0; let high = 0;
    allowed.forEach(permission => { low |= permission.value.Low; high |= permission.value.High; });
    if (!mask(read[0]).hasPermission(SPPermission.viewListItems) ||
        (Number(read[0].BasePermissions.Low) & ~low) !== 0 || (Number(read[0].BasePermissions.High) & ~high) !== 0 ||
        [SPPermission.addListItems, SPPermission.editListItems, SPPermission.deleteListItems, SPPermission.manageLists, SPPermission.managePermissions]
          .some(permission => mask(read[0]).hasPermission(permission)) ||
        !mask(full[0]).hasPermission(SPPermission.managePermissions) || !mask(full[0]).hasPermission(SPPermission.manageLists)) {
      throw new Error(strings.ReporterDocumentsSecurityInvalid);
    }
    return { read: read[0], full: full[0] };
  }
  private async administrator(): Promise<number> {
    const user = await this.transport.request<{ Id: number }>('/web/currentuser');
    if (!user || !integer(user.Id)) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
    return user.Id;
  }
  public async previewSetup(): Promise<ReporterDocumentSetup> {
    this.setupApproval = undefined;
    await this.transport.manageLists(); await this.transport.managePermissions('/web');
    if (this.definitionsName.toLowerCase() === this.libraryName().toLowerCase()) {
      throw new Error(strings.ReporterDocumentsStorageInvalid);
    }
    const libraries = await this.libraries();
    if (libraries.length > 1) { throw new Error(strings.ReporterDocumentsStorageInvalid); }
    if (libraries.length) { this.validateLibrary(libraries[0], false); await this.transport.managePermissions(this.path()); }
    const legacy = await this.transport.collection<{ Id: string; ItemCount: number; RootFolder: { ServerRelativeUrl: string } }>(
      '/web/lists?$select=Id,ItemCount,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=Title eq \'' + quote(this.prefix + 'ReporterDocuments') + '\'');
    if (legacy.length > 1 || legacy.some(value => typeof value.ItemCount !== 'number' || !isFinite(value.ItemCount) ||
        value.ItemCount < 0 || Math.floor(value.ItemCount) !== value.ItemCount ||
        !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value.Id) ||
        !value.RootFolder || typeof value.RootFolder.ServerRelativeUrl !== 'string')) { throw new Error(strings.ReporterDocumentsStorageInvalid); }
    const state = { libraries, legacy, roles: await this.roles(), administrator: await this.administrator() };
    const result = { fingerprint: sha256(JSON.stringify(state)), exists: !!libraries.length, libraryName: this.libraryName(),
      legacyCount: legacy.length ? legacy[0].ItemCount : 0,
      legacyUrl: legacy.length ? this.webUrl + '/_layouts/15/listedit.aspx?List=' + encodeURIComponent(legacy[0].Id) : '' };
    this.setupApproval = JSON.stringify(result); return result;
  }
  public async initialize(review: ReporterDocumentSetup): Promise<void> {
    if (!this.setupApproval || JSON.stringify(review) !== this.setupApproval) { throw new Error(strings.ReporterDocumentsReviewRequired); }
    const fresh = await this.previewSetup();
    this.setupApproval = undefined;
    if (JSON.stringify(fresh) !== JSON.stringify(review)) { throw new Error(strings.ReporterDocumentsChanged); }
    // Schema repair belongs to the reviewed Manager storage initialization. Never create a public library.
    await this.library(); await this.security();
    this.legacyApproval = review.fingerprint;
  }
  private async rawRows(): Promise<FileRow[]> {
    const library = await this.library();
    const names = Object.keys(library.properties);
    const rows = await this.transport.collection<FileRow>(this.path() +
      '/items?$select=Id,FileLeafRef,FileRef,FSObjType,HasUniqueRoleAssignments,' +
      names.map(name => library.properties[name]).join(',') + ',File/Length,File/ETag,File/ServerRelativeUrl&$expand=File&$orderby=Id');
    if (rows.some(row => !integer(row.Id) || row.FSObjType !== 0 || typeof row.HasUniqueRoleAssignments !== 'boolean' || !row.File ||
        !row.File.ETag || !row.__metadata || !row.__metadata.etag)) { throw new Error(strings.ReporterDocumentsStorageInvalid); }
    return rows.map(row => {
      const result = { ...row };
      names.forEach(name => {
        const value = row[library.properties[name]];
        if (name === 'ReporterPublication' && (value === undefined || value === '' || !value && typeof value === 'object')) {
          result[name] = '';
        } else if (typeof value !== 'string') {
          throw new Error(strings.ReporterDocumentsStorageInvalid + ' Document item ' + row.Id + ' has invalid metadata: ' + name + '.');
        } else { result[name] = value; }
      });
      return result;
    });
  }
  private async security(pendingItem?: number, verifyHistory: boolean = true): Promise<{ fingerprint: string; audience: Audience[]; existing: Grant[] }> {
    const library = await this.library(); await this.transport.managePermissions(this.path());
    const roles = await this.roles(); const administrator = await this.administrator();
    const names = [this.prefix + 'IssueSolutions', this.prefix + 'Issues', this.prefix + 'IssueComments'];
    const trackers = await this.transport.collection<TrackerAudienceList>('/web/lists?$select=Id,Title,Description,BaseTemplate,HasUniqueRoleAssignments,ReadSecurity,WriteSecurity&$filter=' +
        names.map(name => "Title eq '" + quote(name) + "'").join(' or '));
    if (trackers.length !== 3 || names.some(name => !trackers.some(list => list.Title === name)) ||
        trackers.some(list => list.BaseTemplate !== 100 || !list.HasUniqueRoleAssignments || list.ReadSecurity !== 1 ||
          list.WriteSecurity !== (list.Title === names[1] ? 2 : 1) ||
          typeof list.Description !== 'string' || list.Description.indexOf('[SPS-SIM:1:' + this.prefix + '] Issue tracker') !== 0)) {
      throw new Error(strings.ReporterDocumentsTrackerRequired);
    }
    const trackerGrants: Grant[][] = [];
    for (const name of names) {
      const children = await this.transport.collection<{ Id: number; HasUniqueRoleAssignments: boolean }>(
        listPath(name) + '/items?$select=Id,HasUniqueRoleAssignments');
      if (children.some(child => child.HasUniqueRoleAssignments !== false)) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
      trackerGrants.push(await this.grants(listPath(name)));
    }
    const audience: Audience[] = trackerGrants[0].filter(grant => trackerGrants.every(scope =>
      scope.some(other => other.PrincipalId === grant.PrincipalId &&
        other.RoleDefinitionBindings.results.some(role => mask(role).hasPermission(SPPermission.viewListItems)))))
      .map(grant => ({ principalId: grant.PrincipalId, title: grant.Member.Title,
        roleId: trackerGrants.every(scope => scope.some(other => other.PrincipalId === grant.PrincipalId &&
          other.RoleDefinitionBindings.results.some(role => mask(role).hasPermission(SPPermission.manageLists) &&
            mask(role).hasPermission(SPPermission.managePermissions)))) ? roles.full.Id : roles.read.Id }));
    if (!audience.length) { throw new Error(strings.ReporterDocumentsTrackerRequired); }
    if (!audience.some(value => value.principalId === administrator)) {
      // Retain the applying administrator; never infer operator rights from a UI mode.
      for (const name of names) { await this.transport.managePermissions(listPath(name)); }
      audience.push({ principalId: administrator, title: String(administrator), roleId: roles.full.Id });
    } else if (audience.filter(value => value.principalId === administrator)[0].roleId !== roles.full.Id) {
      throw new Error(strings.ReporterDocumentsSecurityInvalid);
    }
    const existing = await this.grants(this.path()); const rows = await this.rawRows();
    // Limited Access is generated by SharePoint for item readers; it is not library Read.
    if (existing.some(grant => grant.RoleDefinitionBindings.results.some(role =>
        role.RoleTypeKind !== 1 && (!mask(role).hasPermission(SPPermission.managePermissions) &&
          !mask(role).hasPermission(SPPermission.editListItems))))) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
    for (const row of rows.filter(value => value.HasUniqueRoleAssignments)) {
      if (!row.ReporterPublication) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
      const publication = parseReporterPublication(row.ReporterPublication);
      this.decode(row, library);
      if (row.Id === pendingItem && publication.state === 'pending') { continue; }
      if (publication.state !== 'shared') { throw new Error(strings.ReporterDocumentsPartial); }
      await this.validateItemGrants(row, publication, existing);
      if (verifyHistory) {
        if (!this.files) { throw new Error(strings.ReporterDocumentsTransportRequired); }
        verifyReporterBytes(publication.revision, await this.files.read(filePath(row.FileRef) + '/$value', publication.revision.size));
        await this.verifyNativeHistory(publication.revision, row.FileRef);
      }
    }
    audience.sort((left, right) => left.principalId - right.principalId);
    return { fingerprint: sha256(JSON.stringify({ library, roles, administrator, trackers, trackerGrants, existing,
      children: rows.map(row => ({ id: row.Id, unique: row.HasUniqueRoleAssignments })) })), audience, existing };
  }
  public async previewAccess(): Promise<ReporterDocumentAccessReview> {
    this.accessApproval = undefined;
    const state = await this.security();
    const result = { fingerprint: state.fingerprint, libraryName: this.libraryName(), audience: state.audience,
      existing: state.existing.map(grant => ({ principalId: grant.PrincipalId, title: grant.Member.Title,
        roleIds: grant.RoleDefinitionBindings.results.map(role => role.Id) })) };
    this.accessApproval = JSON.stringify(result); return copy(result);
  }
  public async applyAccess(review: ReporterDocumentAccessReview): Promise<void> {
    if (!this.accessApproval || JSON.stringify(review) !== this.accessApproval) { throw new Error(strings.ReporterDocumentsReviewRequired); }
    const fresh = await this.previewAccess(); this.accessApproval = undefined;
    if (JSON.stringify(fresh) !== JSON.stringify(review)) { throw new Error(strings.ReporterDocumentsChanged); }
    // Audience is applied only to explicitly reviewed document items, never to the library.
    await this.requireAudience();
  }
  private async requireAudience(verifyHistory: boolean = true): Promise<string> {
    const state = await this.security(undefined, verifyHistory);
    return state.fingerprint;
  }
  private async validateItemGrants(row: FileRow, publication: ReporterPublication, existing: Grant[]): Promise<void> {
    const expected = existing.filter(grant => grant.RoleDefinitionBindings.results.some(role => role.RoleTypeKind !== 1))
      .map(grant => ({ id: grant.PrincipalId, roles: grant.RoleDefinitionBindings.results.filter(role => role.RoleTypeKind !== 1).map(role => role.Id) }));
    const roles = await this.roles();
    publication.audience.forEach(grant => {
      if (grant.roleId !== roles.read.Id) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
      if (!expected.some(value => value.id === grant.principalId)) { expected.push({ id: grant.principalId, roles: [grant.roleId] }); }
    });
    const actual = await this.grants(this.path() + '/items(' + row.Id + ')');
    if (actual.length !== expected.length || expected.some(value => !actual.some(grant => grant.PrincipalId === value.id &&
        JSON.stringify(grant.RoleDefinitionBindings.results.map(role => role.Id)) === JSON.stringify(value.roles.sort((a, b) => a - b))))) {
      throw new Error(strings.ReporterDocumentsSecurityInvalid);
    }
  }
  private decode(row: FileRow, library: Library): ReporterDocument {
    const data = parseReporterPublication(row.ReporterPublication);
    const root = library.RootFolder.ServerRelativeUrl;
    if (row.FileLeafRef !== privateDocumentFilename(data.revision) || row.FileRef !== root + '/' + row.FileLeafRef ||
        row.SolutionId !== data.revision.solutionId || row.DocumentId !== data.revision.documentId || row.ContentId !== data.revision.contentId ||
        row.Sha256 !== data.revision.sha256 || row.OriginalName !== data.revision.name ||
        row.File.ServerRelativeUrl !== row.FileRef || Number(row.File.Length) !== data.revision.size) { throw new Error(strings.ReporterDocumentsInvalid); }
    return { ...data.revision, itemId: row.Id, etag: row.__metadata.etag, fileEtag: row.File.ETag,
      serverRelativeUrl: row.FileRef, published: data.published };
  }
  private async documents(verifyHistory: boolean = true): Promise<ReporterDocument[]> {
    const library = await this.library();
    const rows = (await this.rawRows()).filter(row => !!row.ReporterPublication &&
      parseReporterPublication(row.ReporterPublication).state === 'shared' && row.HasUniqueRoleAssignments);
    const documents = rows.map(row => this.decode(row, library));
    if (verifyHistory && rows.length) {
      if (!this.files) { throw new Error(strings.ReporterDocumentsTransportRequired); }
      for (const document of documents) {
        verifyReporterBytes(document, await this.files.read(filePath(document.serverRelativeUrl) + '/$value', document.size));
        await this.verifyNativeHistory(document, document.serverRelativeUrl);
      }
      const current = await this.rawRows();
      if (rows.some(row => JSON.stringify(current.filter(value => value.Id === row.Id)[0]) !== JSON.stringify(row))) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
    }
    return documents;
  }
  private async nativeVersions(path: string, revision: ReporterDocumentRevision): Promise<NativeFileVersion[]> {
    const versions = await this.transport.collection<NativeFileVersion>(path + '/versions?$select=ID,Size&$orderby=ID');
    if (!Array.isArray(versions) || versions.some((version, index) => !version || !integer(version.ID) ||
        versions.some((other, before) => before < index && other.ID === version.ID) ||
        typeof version.Size !== 'number' && (typeof version.Size !== 'string' || !/^\d+$/.test(version.Size)) ||
        !isFinite(Number(version.Size)) || Number(version.Size) !== revision.size)) {
      throw new Error(strings.ReporterDocumentsHistoryInvalid);
    }
    return versions.map(version => ({ ID: version.ID, Size: Number(version.Size) })).sort((left, right) => left.ID - right.ID);
  }
  private async verifyNativeHistory(revision: ReporterDocumentRevision, url: string): Promise<void> {
    if (!this.files) { throw new Error(strings.ReporterDocumentsTransportRequired); }
    const path = filePath(url);
    try {
      const before = await this.nativeVersions(path, revision);
      for (const version of before) {
        verifyReporterBytes(revision, await this.files.read(path + '/versions(' + version.ID + ')/$value', revision.size));
      }
      if (JSON.stringify(await this.nativeVersions(path, revision)) !== JSON.stringify(before)) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
    } catch (error) {
      throw new Error(strings.ReporterDocumentsHistoryInvalid + ' ' + (error.message || String(error)));
    }
  }
  public async list(solutionId: string): Promise<ReporterDocument[]> {
    if (!/^[a-f0-9]{32}$/.test(solutionId)) { throw new Error(strings.ReporterDocumentsInvalid); }
    const rows = (await this.documents()).filter(value => value.solutionId === solutionId);
    if (rows.some((value, index) => rows.some((other, before) => before < index && other.documentId === value.documentId))) {
      throw new Error(strings.ReporterDocumentsPartial);
    }
    return rows;
  }
  public async reviewPublished(): Promise<ReporterDocument[]> {
    await this.transport.managePermissions(this.path()); return this.documents();
  }
  public async download(document: ReporterDocument): Promise<Uint8Array> {
    if (!this.files) { throw new Error(strings.ReporterDocumentsTransportRequired); }
    const before = (await this.documents()).filter(value => value.itemId === document.itemId)[0];
    if (!before || JSON.stringify(before) !== JSON.stringify(document)) { throw new Error(strings.ReporterDocumentsChanged); }
    const bytes = await this.files.read(filePath(before.serverRelativeUrl) + '/$value', before.size);
    verifyReporterBytes(before, bytes);
    const after = (await this.documents()).filter(value => value.itemId === before.itemId)[0];
    if (JSON.stringify(after) !== JSON.stringify(before)) { throw new Error(strings.ReporterDocumentsChanged); }
    return bytes;
  }
  public async previewPublish(revision: ReporterDocumentRevision, bytes: Uint8Array): Promise<ReporterDocumentPublishReview> {
    this.publishApproval = undefined; verifyReporterBytes(revision, bytes);
    if (!this.files) { throw new Error(strings.ReporterDocumentsTransportRequired); }
    const setup = await this.previewSetup();
    if (setup.legacyCount && this.legacyApproval !== setup.fingerprint) { throw new Error(strings.ReporterDocumentsLegacyWarning); }
    await this.verifySnapshot(revision);
    const state = await this.security(); const security = state.fingerprint;
    const audience = await this.itemAudience(state);
    const sourceRow = await this.sourceRow(revision);
    const source = { itemId: sourceRow.Id, etag: sourceRow.__metadata.etag, fileEtag: sourceRow.File.ETag };
    const documents = await this.documents(); const replacing = documents.filter(value =>
      value.solutionId === revision.solutionId && value.documentId === revision.documentId);
    const result = { fingerprint: sha256(JSON.stringify({ revision, security, replacing, audience, source })), revision: copy(revision),
      replacing, audience, source, published: new Date().toISOString() };
    this.publishSecurity = security; this.publishRows = JSON.stringify(documents);
    this.publishApproval = JSON.stringify(result); return copy(result);
  }
  private async itemAudience(state: { audience: Audience[]; existing: Grant[] }): Promise<Audience[]> {
    const read = (await this.roles()).read;
    const audience = state.audience.filter(value => !state.existing.some(grant =>
      grant.PrincipalId === value.principalId && grant.RoleDefinitionBindings.results.some(role => role.RoleTypeKind !== 1)))
      .map(value => ({ ...value, roleId: read.Id }));
    if (!audience.length) { throw new Error(strings.ReporterDocumentsTrackerRequired); }
    return audience;
  }
  private async verifySnapshot(revision: ReporterDocumentRevision): Promise<void> {
    validateReporterRevision(revision);
    const libraries = await this.transport.collection<Library>('/web/lists?$select=Id,Title,Description,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=Title eq \'' +
      quote(this.definitionsName) + '\'');
    const library = libraries[0];
    if (libraries.length !== 1 || !library || library.BaseTemplate !== 101 || typeof library.Description !== 'string' ||
        library.Description.indexOf(this.marker()) !== 0 || !library.RootFolder ||
        library.RootFolder.ServerRelativeUrl.indexOf(new URL(this.webUrl).pathname.replace(/\/$/, '') + '/') !== 0 ||
        /[?#%\\]/.test(library.RootFolder.ServerRelativeUrl) || /(^|\/)\.\.?($|\/)/.test(library.RootFolder.ServerRelativeUrl) ||
        !/^[a-f0-9]{32}$/.test(revision.releaseId)) { throw new Error(strings.ReporterDocumentsPublishedRequired); }
    const snapshot = await this.transport.request<SolutionDefinition>(filePath(library.RootFolder.ServerRelativeUrl + '/' +
      revision.solutionId + '-release-' + revision.releaseId + '.json') + '/$value');
    validateSolution(snapshot);
    const document = (snapshot.documents || []).filter(value => value.id === revision.documentId)[0];
    if (snapshot.id !== revision.solutionId || snapshot.releaseId !== revision.releaseId || !document ||
        JSON.stringify(reporterDocumentRevision(snapshot.id, snapshot.releaseId, document)) !== JSON.stringify(revision)) {
      throw new Error(strings.ReporterDocumentsChanged);
    }
  }
  private async sourceRow(revision: ReporterDocumentRevision): Promise<FileRow> {
    const library = await this.library();
    const rows = (await this.rawRows()).filter(value => value.FileLeafRef === privateDocumentFilename(revision));
    const row = rows[0];
    if (rows.length !== 1 || row.FileRef !== library.RootFolder.ServerRelativeUrl + '/' + privateDocumentFilename(revision) ||
        row.File.ServerRelativeUrl !== row.FileRef || row.SolutionId !== revision.solutionId || row.DocumentId !== revision.documentId ||
        row.ContentId !== revision.contentId || row.Sha256 !== revision.sha256 || row.OriginalName !== revision.name ||
        Number(row.File.Length) !== revision.size) { throw new Error(strings.ReporterDocumentsInvalid); }
    verifyReporterBytes(revision, await this.files.read(filePath(row.FileRef) + '/$value', revision.size));
    await this.verifyNativeHistory(revision, row.FileRef);
    const current = (await this.rawRows()).filter(value => value.Id === row.Id)[0];
    if (JSON.stringify(current) !== JSON.stringify(row)) { throw new Error(strings.ReporterDocumentsChanged); }
    return row;
  }
  private async metadata(row: FileRow, publication?: ReporterPublication): Promise<FileRow> {
    const current = (await this.rawRows()).filter(value => value.Id === row.Id)[0];
    if (JSON.stringify(current) !== JSON.stringify(row)) { throw new Error(strings.ReporterDocumentsChanged); }
    const library = await this.library();
    const body: { [name: string]: string | { type: string } } = { __metadata: { type: library.ListItemEntityTypeFullName } };
    body[library.properties.ReporterPublication] = publication ? JSON.stringify(publication) : '';
    await this.transport.request(this.path() + '/items(' + row.Id + ')', 'MERGE', JSON.stringify(body), row.__metadata.etag);
    const saved = (await this.rawRows()).filter(value => value.Id === row.Id)[0];
    if (!saved || (saved.ReporterPublication || '') !== (publication ? JSON.stringify(publication) : '')) { throw new Error(strings.ReporterDocumentsPartial); }
    return saved;
  }
  public async publish(review: ReporterDocumentPublishReview, bytes: Uint8Array): Promise<ReporterDocument> {
    if (!this.publishApproval || JSON.stringify(review) !== this.publishApproval) { throw new Error(strings.ReporterDocumentsReviewRequired); }
    this.publishApproval = undefined; verifyReporterBytes(review.revision, bytes);
    if (await this.requireAudience() !== this.publishSecurity || JSON.stringify(await this.documents()) !== this.publishRows) {
      throw new Error(strings.ReporterDocumentsChanged);
    }
    let activeItem: number; const activePublications: string[] = [];
    try {
      await this.verifySnapshot(review.revision);
      let row = await this.sourceRow(review.revision);
      if (row.Id !== review.source.itemId || row.__metadata.etag !== review.source.etag || row.File.ETag !== review.source.fileEtag) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
      await this.transport.managePermissions(this.path() + '/items(' + row.Id + ')');
      const state = await this.security();
      const audience = await this.itemAudience(state);
      if (JSON.stringify(audience) !== JSON.stringify(review.audience)) { throw new Error(strings.ReporterDocumentsChanged); }
      for (const previous of review.replacing) { await this.revokeDocument(previous); }
      row = await this.sourceRow(review.revision);
      if (row.HasUniqueRoleAssignments) { throw new Error(strings.ReporterDocumentsSecurityInvalid); }
      const publication: ReporterPublication = { revision: copy(review.revision), published: review.published, state: 'pending', audience };
      activePublications.push(JSON.stringify(publication));
      row = await this.metadata(row, publication);
      const pendingMetadata = row.ReporterPublication; const pendingEtag = row.__metadata.etag; const pendingFileEtag = row.File.ETag;
      activeItem = row.Id;
      await this.transport.request(this.path() + '/items(' + row.Id + ')/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)', 'POST');
      const itemPath = this.path() + '/items(' + row.Id + ')';
      for (const grant of await this.grants(itemPath)) {
        for (const role of grant.RoleDefinitionBindings.results.filter(value => value.RoleTypeKind === 1)) {
          await this.transport.request(itemPath + '/roleassignments/removeroleassignment(principalid=' + grant.PrincipalId + ',roledefid=' + role.Id + ')', 'POST');
        }
      }
      await this.verifySnapshot(review.revision);
      row = await this.sourceRow(review.revision);
      if (row.ReporterPublication !== pendingMetadata || row.__metadata.etag !== pendingEtag || row.File.ETag !== pendingFileEtag) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
      const currentSecurity = await this.security(row.Id);
      const base = (grants: Grant[]): string => JSON.stringify(grants.filter(grant =>
        grant.RoleDefinitionBindings.results.some(role => role.RoleTypeKind !== 1)).map(grant => ({
          id: grant.PrincipalId, roles: grant.RoleDefinitionBindings.results.filter(role => role.RoleTypeKind !== 1).map(role => role.Id)
        })));
      if (JSON.stringify(currentSecurity.audience) !== JSON.stringify(state.audience) || base(currentSecurity.existing) !== base(state.existing)) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
      for (const desired of audience) {
        const beforeGrant = await this.sourceRow(review.revision);
        if (beforeGrant.ReporterPublication !== pendingMetadata || beforeGrant.__metadata.etag !== pendingEtag ||
            beforeGrant.File.ETag !== pendingFileEtag) { throw new Error(strings.ReporterDocumentsChanged); }
        await this.transport.request(itemPath + '/roleassignments/addroleassignment(principalid=' + desired.principalId + ',roledefid=' + desired.roleId + ')', 'POST');
      }
      row = await this.sourceRow(review.revision);
      if (row.ReporterPublication !== pendingMetadata || row.__metadata.etag !== pendingEtag || row.File.ETag !== pendingFileEtag) {
        throw new Error(strings.ReporterDocumentsChanged);
      }
      await this.validateItemGrants(row, publication, await this.grants(this.path()));
      publication.state = 'shared';
      activePublications.push(JSON.stringify(publication));
      row = await this.metadata(row, publication);
      const saved = this.decode(row, await this.library());
      await this.download(saved);
      const remaining = await this.list(review.revision.solutionId);
      const published = remaining.filter(value => value.itemId === saved.itemId)[0];
      if (!published || remaining.filter(value => value.documentId === published.documentId).length !== 1) {
        throw new Error(strings.ReporterDocumentsPartial);
      }
      await this.security(); return published;
    } catch (error) {
      console.error('[ReporterDocuments]', error);
      if (activeItem) {
        try {
          let current = (await this.rawRows()).filter(value => value.Id === activeItem)[0];
          if (!current || activePublications.indexOf(current.ReporterPublication) < 0) { throw new Error(strings.ReporterDocumentsChanged); }
          await this.transport.request(this.path() + '/items(' + activeItem + ')/resetroleinheritance', 'POST');
          current = (await this.rawRows()).filter(value => value.Id === activeItem)[0];
          if (!current || current.HasUniqueRoleAssignments) { throw new Error(strings.ReporterDocumentsPartial); }
          await this.metadata(current);
        } catch (cleanupError) {
          console.error('[ReporterDocuments] Private-scope recovery requires administrator review.', cleanupError);
          throw new Error(strings.ReporterDocumentsPartial + ' ' + (error.message || String(error)) + ' ' + (cleanupError.message || String(cleanupError)));
        }
      }
      throw new Error(strings.ReporterDocumentsPartial + ' ' + (error.message || String(error)));
    }
  }
  private async revokeDocument(document: ReporterDocument): Promise<void> {
    const current = (await this.documents(false)).filter(value => value.itemId === document.itemId)[0];
    if (JSON.stringify(current) !== JSON.stringify(document)) { throw new Error(strings.ReporterDocumentsChanged); }
    const path = this.path() + '/items(' + document.itemId + ')';
    await this.transport.managePermissions(path);
    await this.transport.request(path + '/resetroleinheritance', 'POST');
    const row = (await this.rawRows()).filter(value => value.Id === document.itemId)[0];
    if (!row || row.HasUniqueRoleAssignments) { throw new Error(strings.ReporterDocumentsPartial); }
    await this.metadata(row);
  }
  public async previewWithdraw(document: ReporterDocument): Promise<string> {
    this.withdrawalApproval = undefined; this.withdrawalSecurity = await this.requireAudience(false);
    const current = (await this.documents(false)).filter(value => value.itemId === document.itemId)[0];
    if (JSON.stringify(current) !== JSON.stringify(document)) { throw new Error(strings.ReporterDocumentsChanged); }
    this.withdrawalApproval = JSON.stringify(document); return sha256(this.withdrawalApproval + this.withdrawalSecurity);
  }
  public async withdraw(document: ReporterDocument, fingerprint: string): Promise<void> {
    if (!this.withdrawalApproval || JSON.stringify(document) !== this.withdrawalApproval || fingerprint !== sha256(this.withdrawalApproval + this.withdrawalSecurity)) {
      throw new Error(strings.ReporterDocumentsReviewRequired);
    }
    this.withdrawalApproval = undefined;
    if (await this.requireAudience(false) !== this.withdrawalSecurity) { throw new Error(strings.ReporterDocumentsChanged); }
    await this.revokeDocument(document);
  }
}

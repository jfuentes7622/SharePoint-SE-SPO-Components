import { SPPermission } from '@microsoft/sp-page-context';
import { ReporterDocumentStore } from './ReporterDocumentStore';
import { sha256 } from 'js-sha256';
import { AccessTransport, ManagerAccess, AccessPrincipal, AccessRole, AccessCandidate, AccessStorageOptions } from './managerAccess';
import { SolutionDefinition, clone } from './engine';
import { IssueAttachment, IssueAttachmentManifest, IssueAttachmentContent, IssueFileTransport, IssueAttachmentChoice,
  validateAttachmentName, attachmentManifest, verifyAttachment, validateAttachmentImport, maxIssueAttachmentFiles, maxIssueAttachmentBytes, maxPackageAttachmentFiles } from './issueEvidence';
import { IssueCatalog, IssueRecord, IssueInput, IssueComment, IssueTransfer, IssueRelease, IssueReference,
  issueTypes, issueStatuses, issueSeverities, validateIssue, validateComment, issueKey, publicIssueCatalog, portableIssue, validateIssueTransfer } from './issueModel';
import { IssueEvent, JournalEvent, JournalRecovery, pendingIssueEvents, serializeIssueEvents, issueMutationEvents,
  assertIssueOperatorChanges, newIssueEventId, journalUpgradeMessage, journalPartialMessage } from './issueEvents';

interface TrackerList { Id: string; Title: string; Description: string; BaseTemplate: number; ListItemEntityTypeFullName: string; HasUniqueRoleAssignments: boolean; EnableVersioning: boolean; ReadSecurity: number; WriteSecurity: number; EnableAttachments?: boolean; RootFolder?: { ServerRelativeUrl: string }; }
interface NativeIssue {
  Id: number; GUID: string; PortableKey?: string; Title: string; Description: string; IssueType: string; Severity: string; Status: string;
  AssignedToId?: number; AssignedTo?: { Title: string }; SolutionId: number; FoundIn?: string; FixedIn?: string; Related?: string; RunReference?: string; SourceArchive?: string;
  PendingEvents?: string; Author: { Id: number; Title: string }; Created: string; Modified: string; __metadata: { etag: string };
}
interface NativeComment { Id: number; GUID: string; PortableKey?: string; Body: string; IssueId: number; SourceArchive?: string; PendingEvents?: string; Author: { Id?: number; Title: string }; Created: string; }
interface NativeJournal { Id: number; GUID: string; EventId: string; Payload: string; Author: { Id: number }; }
const issueReadQuery: string = '?$select=*,Author/Id,Author/Title,AssignedTo/Title&$expand=Author,AssignedTo';
export interface IssueSetupPlan { fingerprint: string; descriptions: string[]; }
export interface IssueConflict {
  key: string; title: string; existing?: IssueRecord; incoming: IssueTransfer['issues'][0];
  attachments?: IssueAttachmentManifest[]; existingFiles?: IssueAttachment[];
}
export interface IssueImportChoice { key: string; action: 'keep' | 'create' | 'replace'; etag?: string; nativeGuid?: string; attachments?: IssueAttachmentChoice[]; }
export interface IssueSaveError extends Error { savedItemId?: number; creationUncertain?: boolean; }
export interface IssueEvidenceReview { issueKey: string; title: string; name: string; size: number; etag: string; }
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(title: string): string { return "/web/lists/getByTitle('" + quote(title) + "')"; }
function validItemId(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && Math.floor(value) === value; }
function word(value: string | number): number {
  const result = Number(value);
  if (!isFinite(result) || Math.floor(result) !== result || result < -2147483648 || result > 4294967295 || value === undefined) {
    throw new Error('Unable to verify tracker permission mask.');
  }
  return result;
}
function permissions(role: AccessRole): SPPermission { return new SPPermission({ Low: word(role.BasePermissions.Low), High: word(role.BasePermissions.High) }); }
export class IssueStore {
  public ready: boolean = false;
  public currentUserId: number;
  public canManage: boolean = false;
  public canAdd: boolean = false;
  public canEdit: boolean = false;
  public canComment: boolean = false;
  public attachmentsReady: boolean = false;
  public journalReady: boolean = false;
  public journalStatus: string = journalUpgradeMessage;
  public journalWarning: string = '';
  public requestTypeReady: boolean = false;
  public readonly reporterDocuments: ReporterDocumentStore;
  private lists: { [name: string]: TrackerList } = {};
  private approvedSetup: string;
  public constructor(private transport: AccessTransport, private people: ManagerAccess, public readonly webUrl: string,
    private prefix: string, private definitionsName: string, private verifyRun?: (id: string, solutionId: string) => Promise<void>, private files?: IssueFileTransport) {
    this.reporterDocuments = new ReporterDocumentStore(transport, webUrl, prefix, definitionsName, files);
  }
  public names(): string[] { return [this.prefix + 'IssueSolutions', this.prefix + 'Issues', this.prefix + 'IssueComments']; }
  public journalName(): string { return this.prefix + 'IssueEvents'; }
  private storageNames(): string[] { return this.names().concat([this.journalName()]); }
  private marker(): string { return '[SPS-SIM:1:' + this.prefix + '] Issue tracker'; }
  private reporterRole(): string { return this.prefix + '_IssueReporter'; }
  private commentRole(): string { return this.prefix + '_IssueCommenter'; }
  private path(index: number): string { return listPath(this.storageNames()[index]); }
  private async storage(): Promise<TrackerList[]> {
    return this.transport.collection<TrackerList>('/web/lists?$select=Id,Title,Description,BaseTemplate,ListItemEntityTypeFullName,HasUniqueRoleAssignments,EnableVersioning,ReadSecurity,WriteSecurity,EnableAttachments,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=' +
      this.storageNames().map(name => "Title eq '" + quote(name) + "'").join(' or '));
  }
  private validateStorage(list: TrackerList): void {
    if (!list || list.BaseTemplate !== 100 || typeof list.Description !== 'string' || list.Description.indexOf(this.marker()) !== 0) {
      throw new Error('Unrelated or unsupported tracker storage. It will not be adopted.');
    }
  }
  private async roles(): Promise<AccessRole[]> {
    return this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions,Description');
  }
  private desiredRoles(reader: AccessRole): AccessRole[] {
    const mask = reader.BasePermissions;
    return [{ Id: 0, Name: this.reporterRole(), RoleTypeKind: 0, BasePermissions: { Low: word(mask.Low) | 2 | 4, High: word(mask.High) } },
      { Id: 0, Name: this.commentRole(), RoleTypeKind: 0, BasePermissions: { Low: word(mask.Low) | 2, High: word(mask.High) } }];
  }
  private validateRole(role: AccessRole, readOnly: boolean): void {
    const value = permissions(role);
    const allowed = [SPPermission.viewListItems, SPPermission.openItems, SPPermission.viewVersions, SPPermission.viewFormPages,
      SPPermission.open, SPPermission.viewPages, SPPermission.layoutsPage, SPPermission.browserUserInfo,
      SPPermission.useClientIntegration, SPPermission.useRemoteAPIs, SPPermission.createAlerts, SPPermission.editMyUserInfo,
      SPPermission.createSSCSite];
    if (!readOnly) { allowed.push(SPPermission.addListItems); }
    if (!readOnly && role.Name === this.reporterRole()) { allowed.push(SPPermission.editListItems); }
    // SPFx 1.5.1 aliases Open to ViewPages; native Read also contains the actual Open bit.
    let low = 0x10000; let high = 0;
    allowed.forEach(permission => { low |= permission.value.Low; high |= permission.value.High; });
    if (!value.hasPermission(SPPermission.viewListItems) ||
      (word(role.BasePermissions.Low) & ~low) !== 0 || (word(role.BasePermissions.High) & ~high) !== 0 ||
      !readOnly && !value.hasPermission(SPPermission.addListItems) ||
      role.Name === this.reporterRole() && !value.hasPermission(SPPermission.editListItems) ||
      [SPPermission.manageLists, SPPermission.managePermissions, SPPermission.deleteListItems, SPPermission.addAndCustomizePages].some(flag => value.hasPermission(flag)) ||
      readOnly && [SPPermission.addListItems, SPPermission.editListItems].some(flag => value.hasPermission(flag)) ||
      role.Name === this.commentRole() && value.hasPermission(SPPermission.editListItems)) {
      throw new Error('Tracker permission level has missing or elevated rights: ' + role.Name);
    }
  }
  public access(operators: AccessPrincipal[]): ManagerAccess {
    const store = this;
    const transport: AccessTransport = { ...this.transport, validateRole: (role, readOnly) => this.validateRole(role, readOnly) };
    return new ManagerAccess(transport, this.webUrl, this.prefix, this.definitionsName, {
      get containers(): AccessStorageOptions['containers'] {
        return [{ title: store.names()[0], template: 100, roleType: 2, readSecurity: 1, writeSecurity: 1, versioning: true },
          { title: store.names()[1], template: 100, roleName: store.reporterRole(), readSecurity: 1, writeSecurity: 2, versioning: true },
          { title: store.names()[2], template: 100, roleName: store.commentRole(), readSecurity: 1, writeSecurity: 1, versioning: true }]
          .concat(store.journalReady ? [{ title: store.journalName(), template: 100, roleName: store.commentRole(), readSecurity: 1, writeSecurity: 1, versioning: true }] : []);
      },
      editRoleName: this.reporterRole(), fullPrincipals: clone(operators), marker: this.marker()
    });
  }
  public async connect(): Promise<boolean> {
    this.ready = false; this.canManage = false; this.canAdd = false; this.canEdit = false; this.canComment = false;
    this.attachmentsReady = false; this.currentUserId = undefined; this.lists = {};
    this.journalReady = false; this.requestTypeReady = false; this.journalStatus = journalUpgradeMessage; this.journalWarning = '';
    const lists = await this.storage();
    const found = this.names().map(name => lists.filter(list => list.Title === name)[0]);
    if (!found.some(list => !!list)) { return false; }
    if (found.some(list => !list)) { throw new Error('Tracker initialization is incomplete. Review Initialize / Repair Issue Storage.'); }
    found.forEach((list, index) => {
      this.validateStorage(list);
      if (!list.HasUniqueRoleAssignments || !list.EnableVersioning || list.ReadSecurity !== 1 ||
          list.WriteSecurity !== (index === 1 ? 2 : 1)) { throw new Error('Tracker security/versioning settings require reviewed repair: ' + list.Title); }
      this.lists[list.Title] = list;
    });
    const expected: { [key: string]: string }[] = [
      { SolutionKey: 'Text', References: 'Note', Releases: 'Note' },
      { Solution: 'Lookup', PortableKey: 'Text', Description: 'Note', IssueType: 'Choice', Severity: 'Choice', Status: 'Choice',
        AssignedTo: 'User', FoundIn: 'Text', FixedIn: 'Text', Related: 'Note', RunReference: 'Text', SourceArchive: 'Note' },
      { Issue: 'Lookup', PortableKey: 'Text', Body: 'Note', SourceArchive: 'Note' }
    ];
    let pendingFields = 0;
    for (let index = 0; index < expected.length; index++) {
      const fields = await this.transport.collection<{ InternalName: string; TypeAsString: string; LookupList?: string; LookupField?: string; RichText?: boolean; Choices?: { results: string[] } }>(this.path(index) + '/fields');
      Object.keys(expected[index]).forEach(name => {
        const field = fields.filter(candidate => candidate.InternalName === name)[0];
        if (!field || field.TypeAsString !== expected[index][name] || field.TypeAsString === 'Note' && field.RichText !== false) {
          throw new Error('Tracker schema requires reviewed repair: ' + this.names()[index] + '/' + name);
        }
        if (name === 'Solution' || name === 'Issue') {
          const parent = found[name === 'Solution' ? 0 : 1];
          if (!field.LookupList || field.LookupList.replace(/[{}]/g, '').toLowerCase() !== parent.Id.toLowerCase() || field.LookupField !== 'Title') {
            throw new Error('Tracker relationship points to unrelated storage: ' + name);
          }
        }
      });
      if (index === 1 || index === 2) {
        if (fields.some(field => field.InternalName === 'PendingEvents' && field.TypeAsString === 'Note' && field.RichText === false)) { pendingFields++; }
      }
      if (index === 1) {
        const type = fields.filter(field => field.InternalName === 'IssueType')[0];
        this.requestTypeReady = !!type.Choices && Array.isArray(type.Choices.results) && issueTypes.every(choice => type.Choices.results.indexOf(choice) >= 0);
      }
    }
    const user = await this.transport.request<{ Id: number }>('/web/currentuser');
    if (!user || user.Id <= 0) { throw new Error('Unable to verify current tracker user.'); }
    this.currentUserId = user.Id;
    this.attachmentsReady = found[1].EnableAttachments === true;
    const mask = await this.transport.request<{ Low: string | number; High: string | number; EffectiveBasePermissions?: { Low: string | number; High: string | number } }>(this.path(1) + '/effectiveBasePermissions');
    const effective = mask.EffectiveBasePermissions || mask;
    const value = new SPPermission({ Low: word(effective.Low), High: word(effective.High) });
    if (!value.hasPermission(SPPermission.viewListItems)) { throw new Error('You do not have access to this issue tracker.'); }
    this.canManage = value.hasPermission(SPPermission.manageLists);
    this.canAdd = value.hasPermission(SPPermission.addListItems); this.canEdit = value.hasPermission(SPPermission.editListItems);
    const commentMask = await this.transport.request<{ Low: string | number; High: string | number; EffectiveBasePermissions?: { Low: string | number; High: string | number } }>(this.path(2) + '/effectiveBasePermissions');
    const commentPermissions = commentMask.EffectiveBasePermissions || commentMask;
    this.canComment = new SPPermission({ Low: word(commentPermissions.Low), High: word(commentPermissions.High) }).hasPermission(SPPermission.addListItems);
    const journal = lists.filter(list => list.Title === this.journalName())[0];
    if (journal) {
      try {
        this.validateStorage(journal);
        if (!journal.HasUniqueRoleAssignments || !journal.EnableVersioning || journal.ReadSecurity !== 1 || journal.WriteSecurity !== 1) {
          throw new Error('Event journal security/versioning requires reviewed repair.');
        }
        const fields = await this.transport.collection<{ InternalName: string; TypeAsString: string; Indexed?: boolean; EnforceUniqueValues?: boolean; RichText?: boolean }>(this.path(3) + '/fields');
        if (!fields.some(field => field.InternalName === 'EventId' && field.TypeAsString === 'Text' && field.Indexed === true && field.EnforceUniqueValues === true) ||
            !fields.some(field => field.InternalName === 'Payload' && field.TypeAsString === 'Note' && field.RichText === false) || pendingFields !== 2) {
          throw new Error('EventId must be uniquely indexed and both source pending fields must be installed.');
        }
        const journalMask = await this.transport.request<{ Low: string | number; High: string | number; EffectiveBasePermissions?: { Low: string | number; High: string | number } }>(this.path(3) + '/effectiveBasePermissions');
        const journalPermissions = journalMask.EffectiveBasePermissions || journalMask;
        const rights = new SPPermission({ Low: word(journalPermissions.Low), High: word(journalPermissions.High) });
        if (!rights.hasPermission(SPPermission.viewListItems) || !rights.hasPermission(SPPermission.addListItems)) {
          throw new Error('Review tracker access: event journal Read and Add permissions are required for submissions and recovery.');
        }
        this.lists[this.journalName()] = journal;
        this.journalReady = true; this.journalStatus = '';
      } catch (error) {
        console.error('[SolutionIssueStore] Event journal readiness failed.', error);
        this.journalStatus = journalUpgradeMessage + ' ' + (error.message || String(error));
      }
    }
    this.ready = true; return true;
  }
  private requireReady(): void { if (!this.ready) { throw new Error('Initialize and secure the separate issue tracker first.'); } }
  public async previewSetup(): Promise<IssueSetupPlan> {
    this.approvedSetup = undefined;
    await this.transport.manageLists(); await this.transport.managePermissions('/web');
    const lists = await this.storage(); const roles = await this.roles();
    const reader = roles.filter(role => role.RoleTypeKind === 2);
    if (reader.length !== 1) { throw new Error('A unique built-in Read permission level is required.'); }
    this.validateRole(reader[0], true);
    const names = this.storageNames();
    if (names.indexOf(this.definitionsName) >= 0) { throw new Error('Issue storage names must not collide with the private definitions library.'); }
    for (const name of names) {
      const existing = lists.filter(list => list.Title === name)[0];
      if (existing) { this.validateStorage(existing); await this.transport.managePermissions(listPath(name)); }
    }
    for (const desired of this.desiredRoles(reader[0])) {
      const existing = roles.filter(role => role.Name === desired.Name);
      if (existing.length > 1 || existing.length && ((word(existing[0].BasePermissions.Low) >>> 0) !== (word(desired.BasePermissions.Low) >>> 0) ||
          (word(existing[0].BasePermissions.High) >>> 0) !== (word(desired.BasePermissions.High) >>> 0) || existing[0].RoleTypeKind !== 0)) {
        throw new Error('Existing tracker permission level differs from the reviewed no-delete role: ' + desired.Name);
      }
    }
    const state = { lists: lists.filter(list => names.indexOf(list.Title) >= 0), roles, names };
    const fingerprint = sha256(JSON.stringify(state));
    this.approvedSetup = fingerprint;
    return { fingerprint, descriptions: ['Create/repair ' + names.join(', ') + ' with versioning and indexed relationships.',
      'Create scoped Read+Add+Edit (own issues) and Read+Add (comments) levels, without Delete Items or management permissions.',
      'New lists are immediately secured for the applying administrator only. Then review participant and administrator access separately.',
      'Enable native attachments on Issues. Supporting files inherit issue permissions, but their binaries do not have independent version history.',
      'Add a central cross-solution IssueEvents journal with native unique indexed EventId, and atomic pending-event fields on Issues/Comments. No historical records or direct native edits are journaled.',
      'Preserve existing IssueType choices and add missing supported choices, including Request. No existing records are rewritten.',
      'Journal participant access uses Read+Add only, with no Edit/Delete. Review and apply issue storage access after setup; existing grants are not silently expanded.',
      'Existing grants are preserved during repair. Existing unique child permissions must be reviewed before granting tracker access.'] };
  }
  public async verifySetup(plan: IssueSetupPlan): Promise<void> {
    if (!this.approvedSetup || plan.fingerprint !== this.approvedSetup) { throw new Error('Review issue storage setup again.'); }
    const fresh = await this.previewSetup();
    if (fresh.fingerprint !== plan.fingerprint) { this.approvedSetup = undefined; throw new Error('Tracker settings changed after setup review.'); }
  }
  public async initialize(plan: IssueSetupPlan): Promise<void> {
    await this.verifySetup(plan); this.approvedSetup = undefined;
    const roles = await this.roles(); const reader = roles.filter(role => role.RoleTypeKind === 2)[0];
    const full = roles.filter(role => role.RoleTypeKind === 5)[0];
    const user = await this.transport.request<{ Id: number }>('/web/currentuser');
    if (!full || !user || user.Id <= 0) { throw new Error('Applying administrator Full Control cannot be verified.'); }
    for (const desired of this.desiredRoles(reader)) {
      if (!roles.some(role => role.Name === desired.Name)) {
        await this.transport.request('/web/roledefinitions', 'POST', JSON.stringify({
          __metadata: { type: 'SP.RoleDefinition' }, Name: desired.Name, Description: this.marker(),
          BasePermissions: { __metadata: { type: 'SP.BasePermissions' }, Low: String(word(desired.BasePermissions.Low) >>> 0), High: String(word(desired.BasePermissions.High) >>> 0) }
        }));
      }
    }
    const schemas: { name: string; type: string; choices?: string[]; lookup?: number; required?: boolean; hidden?: boolean }[][] = [
      [{ name: 'SolutionKey', type: 'Text', required: true }, { name: 'References', type: 'Note' }, { name: 'Releases', type: 'Note' }],
      [{ name: 'Solution', type: 'Lookup', lookup: 0, required: true }, { name: 'PortableKey', type: 'Text', hidden: true },
        { name: 'Description', type: 'Note' }, { name: 'IssueType', type: 'Choice', choices: issueTypes, required: true },
        { name: 'Severity', type: 'Choice', choices: issueSeverities, required: true }, { name: 'Status', type: 'Choice', choices: issueStatuses, required: true },
        { name: 'AssignedTo', type: 'User' }, { name: 'FoundIn', type: 'Text' }, { name: 'FixedIn', type: 'Text' },
        { name: 'Related', type: 'Note' }, { name: 'RunReference', type: 'Text' }, { name: 'SourceArchive', type: 'Note', hidden: true }],
      [{ name: 'Issue', type: 'Lookup', lookup: 1, required: true }, { name: 'PortableKey', type: 'Text', hidden: true },
        { name: 'Body', type: 'Note', required: true }, { name: 'SourceArchive', type: 'Note', hidden: true }],
      [{ name: 'EventId', type: 'Text', required: true }, { name: 'Payload', type: 'Note', required: true }]
    ];
    schemas[1].push({ name: 'PendingEvents', type: 'Note', hidden: true });
    schemas[2].push({ name: 'PendingEvents', type: 'Note', hidden: true });
    const current = await this.storage();
    for (let index = 0; index < this.storageNames().length; index++) {
      const name = this.storageNames()[index]; const path = this.path(index);
      if (!current.some(list => list.Title === name)) {
        await this.transport.request('/web/lists', 'POST', JSON.stringify({ __metadata: { type: 'SP.List' }, Title: name,
          Description: this.marker(), BaseTemplate: 100, EnableVersioning: true, OnQuickLaunch: false }));
        await this.transport.request(path + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)', 'POST');
        const assignments = await this.transport.collection<{ PrincipalId: number; RoleDefinitionBindings: { results: AccessRole[] } }>(path + '/roleassignments?$expand=RoleDefinitionBindings');
        if (!assignments.some(assignment => assignment.PrincipalId === user.Id && assignment.RoleDefinitionBindings.results.some(role => role.Id === full.Id))) {
          await this.transport.request(path + '/roleassignments/addroleassignment(principalid=' + user.Id + ',roledefid=' + full.Id + ')', 'POST');
        }
        const secured = await this.transport.collection<{ PrincipalId: number; RoleDefinitionBindings: { results: AccessRole[] } }>(path + '/roleassignments?$expand=RoleDefinitionBindings');
        if (secured.length !== 1 || secured[0].PrincipalId !== user.Id || secured[0].RoleDefinitionBindings.results.length !== 1 ||
            secured[0].RoleDefinitionBindings.results[0].Id !== full.Id) { throw new Error('New tracker list administrator-only security could not be verified: ' + name); }
      } else if (!current.filter(list => list.Title === name)[0].HasUniqueRoleAssignments) {
        await this.transport.request(path + '/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)', 'POST');
      }
      await this.transport.request(path, 'MERGE', JSON.stringify({ __metadata: { type: 'SP.List' }, EnableVersioning: true,
        OnQuickLaunch: false, ReadSecurity: 1, WriteSecurity: index === 1 ? 2 : 1, ...(index === 1 ? { EnableAttachments: true } : {}) }), '*');
      const fields = await this.transport.collection<{ InternalName: string; TypeAsString: string; Choices?: { results: string[] } }>(path + '/fields');
      for (const field of schemas[index]) {
        const existing = fields.filter(value => value.InternalName === field.name)[0];
        if (existing && existing.TypeAsString !== field.type) { throw new Error('Tracker field type mismatch: ' + name + '/' + field.name); }
        if (!existing) {
          const target = field.lookup !== undefined ? await this.transport.request<{ Id: string }>(this.path(field.lookup) + '?$select=Id') : undefined;
          const xml = '<Field Type="' + field.type + '" Name="' + field.name + '" StaticName="' + field.name + '" DisplayName="' + field.name +
            '" Required="' + (field.required ? 'TRUE' : 'FALSE') + '"' +
            (field.type === 'Note' ? ' RichText="FALSE" AppendOnly="FALSE"' : '') +
            (field.type === 'User' ? ' UserSelectionMode="PeopleOnly"' : '') +
            (target ? ' List="{' + issueKey(target.Id) + '}" ShowField="Title"' : '') + '>' +
            (field.choices ? '<CHOICES>' + field.choices.map(choice => '<CHOICE>' + choice + '</CHOICE>').join('') +
              '</CHOICES><Default>' + field.choices[0] + '</Default>' : '') + '</Field>';
          await this.transport.request(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
            parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 8 }
          }));
        }
        if (existing && field.name === 'IssueType') {
          if (!existing.Choices || !Array.isArray(existing.Choices.results)) { throw new Error('Existing IssueType choices cannot be verified; no choices were replaced.'); }
          const choices = existing.Choices.results.slice();
          issueTypes.forEach(choice => { if (choices.indexOf(choice) < 0) { choices.push(choice); } });
          if (choices.length !== existing.Choices.results.length) {
            await this.transport.request(path + "/fields/getByInternalNameOrTitle('IssueType')", 'MERGE', JSON.stringify({
              __metadata: { type: 'SP.FieldChoice' }, Choices: { results: choices }
            }), '*');
          }
        }
        if (field.hidden || field.name === 'EventId' || field.name === 'SolutionKey' || field.name === 'Solution' || field.name === 'Issue' || field.name === 'PortableKey') {
          await this.transport.request(path + "/fields/getByInternalNameOrTitle('" + field.name + "')", 'MERGE', JSON.stringify({
            __metadata: { type: 'SP.Field' }, ...(field.hidden ? { Hidden: true } : {}),
            ...(field.name === 'EventId' || field.name === 'SolutionKey' || field.name === 'Solution' || field.name === 'Issue' || field.name === 'PortableKey' ? { Indexed: true } : {}),
            ...(field.name === 'SolutionKey' || field.name === 'EventId' ? { EnforceUniqueValues: true } : {})
          }), '*');
        }
      }
    }
    await this.ensureViews(); await this.connect();
  }
  private async ensureViews(): Promise<void> {
    const path = this.path(1); const existing = await this.transport.collection<{ Title: string }>(path + '/views');
    const views = [{ title: 'All Open', query: '<Where><And><Neq><FieldRef Name="Status"/><Value Type="Choice">Closed</Value></Neq><Neq><FieldRef Name="Status"/><Value Type="Choice">Rejected</Value></Neq></And></Where>' },
      { title: 'My Reported', query: '<Where><Eq><FieldRef Name="Author" LookupId="TRUE"/><Value Type="Integer"><UserID/></Value></Eq></Where>' },
      { title: 'Assigned to Me', query: '<Where><Eq><FieldRef Name="AssignedTo" LookupId="TRUE"/><Value Type="Integer"><UserID/></Value></Eq></Where>' }]
      .concat(issueTypes.map(type => ({ title: type === 'Bug' ? 'Bugs' : type === 'Enhancement' ? 'Enhancements' : type === 'Request' ? 'Requests' : type === 'Risk' ? 'Risks' : 'Tasks',
        query: '<Where><Eq><FieldRef Name="IssueType"/><Value Type="Choice">' + type + '</Value></Eq></Where>' })))
      .concat([{ title: 'Closed History', query: '<Where><Or><Eq><FieldRef Name="Status"/><Value Type="Choice">Closed</Value></Eq><Eq><FieldRef Name="Status"/><Value Type="Choice">Rejected</Value></Eq></Or></Where>' }]);
    for (const view of views) {
      if (!existing.some(value => value.Title === view.title)) {
        await this.transport.request(path + '/views/add', 'POST', JSON.stringify({ parameters: { __metadata: { type: 'SP.ViewCreationInformation' },
          Title: view.title, Query: view.query + '<OrderBy><FieldRef Name="Modified" Ascending="FALSE"/></OrderBy>',
          ViewFields: { results: ['LinkTitle', 'Solution', 'IssueType', 'Severity', 'Status', 'AssignedTo', 'FoundIn', 'FixedIn', 'Modified'] },
          RowLimit: 20, Paged: true, PersonalView: false, SetAsDefaultView: false } }));
      }
    }
    const journalViews = await this.transport.collection<{ Title: string }>(this.path(3) + '/views');
    if (!journalViews.some(view => view.Title === 'Event Journal')) {
      await this.transport.request(this.path(3) + '/views/add', 'POST', JSON.stringify({
        parameters: { __metadata: { type: 'SP.ViewCreationInformation' }, Title: 'Event Journal',
          Query: '<OrderBy><FieldRef Name="ID" Ascending="FALSE"/></OrderBy>',
          ViewFields: { results: ['LinkTitle', 'EventId', 'Author', 'Created', 'Payload'] },
          RowLimit: 20, Paged: true, PersonalView: false, SetAsDefaultView: true }
      }));
    }
  }
  public async catalogs(): Promise<IssueCatalog[]> {
    this.requireReady();
    const rows = await this.transport.collection<{ Id: number; Title: string; SolutionKey: string; Releases: string; References: string; __metadata: { etag: string } }>(this.path(0) + '/items?$orderby=Title');
    return rows.map(row => {
      const releases: IssueRelease[] = JSON.parse(row.Releases || '[]'); const references: IssueReference[] = JSON.parse(row.References || '[]');
      if (!Array.isArray(releases) || !Array.isArray(references) || !row.SolutionKey || !row.__metadata.etag) { throw new Error('Malformed public tracker catalog.'); }
      return { id: row.Id, etag: row.__metadata.etag, solutionId: row.SolutionKey, name: row.Title, releases, references };
    });
  }
  public async syncCatalog(definition: SolutionDefinition, release?: IssueRelease | IssueRelease[]): Promise<void> {
    this.requireReady(); if (!this.canManage) { throw new Error('Only administrators may synchronize the shared solution catalog.'); }
    const catalog = (await this.catalogs()).filter(value => value.solutionId === definition.id)[0];
    const projection = publicIssueCatalog(definition);
    const releases = catalog ? catalog.releases.slice() : [];
    const additions: IssueRelease[] = !release ? [] : Array.isArray(release) ? release : [release];
    additions.slice().reverse().forEach(addition => {
      if (!releases.some(value => value.id === addition.id)) { releases.unshift(clone(addition)); }
    });
    const body = { __metadata: { type: this.lists[this.names()[0]].ListItemEntityTypeFullName }, Title: projection.name,
      SolutionKey: projection.solutionId, References: JSON.stringify(projection.references), Releases: JSON.stringify(releases) };
    await this.transport.request(this.path(0) + '/items' + (catalog ? '(' + catalog.id + ')' : ''), catalog ? 'MERGE' : 'POST', JSON.stringify(body), catalog ? catalog.etag : undefined);
  }
  private nativeIssue(row: NativeIssue, catalog: IssueCatalog): IssueRecord {
    const input: IssueInput = { title: row.Title, description: row.Description || '', type: row.IssueType as IssueInput['type'],
      severity: row.Severity, status: row.Status as IssueInput['status'], assignedToId: row.AssignedToId || 0,
      foundIn: row.FoundIn || '', fixedIn: row.FixedIn || '', related: row.Related ? JSON.parse(row.Related) : undefined, runId: row.RunReference || '' };
    validateIssue(input);
    if (row.SolutionId !== catalog.id || !row.Author || !row.__metadata || !row.__metadata.etag) { throw new Error('Issue identity/author/ETag cannot be verified.'); }
    return { ...input, id: row.Id, key: issueKey(row.PortableKey || row.GUID), nativeGuid: issueKey(row.GUID), etag: row.__metadata.etag,
      solutionId: catalog.solutionId, authorId: row.Author.Id, author: row.Author.Title, assignedTo: row.AssignedTo ? row.AssignedTo.Title : '',
      created: row.Created, modified: row.Modified, source: row.SourceArchive || '' };
  }
  public async issues(catalog: IssueCatalog, ownOnly: boolean = false): Promise<IssueRecord[]> {
    this.requireReady();
    const actual = (await this.catalogs()).filter(value => value.id === catalog.id && value.solutionId === catalog.solutionId)[0];
    if (!actual) { throw new Error('The selected tracker solution no longer exists.'); }
    const rows = await this.transport.collection<NativeIssue>(this.path(1) + '/items' + issueReadQuery + '&$filter=SolutionId eq ' + actual.id +
      (ownOnly ? ' and AuthorId eq ' + this.currentUserId : '') + '&$orderby=Modified desc,Id desc');
    return rows.map(row => this.nativeIssue(row, actual));
  }
  private async current(issue: IssueRecord, catalog: IssueCatalog): Promise<IssueRecord> {
    const row = await this.transport.request<NativeIssue>(this.path(1) + '/items(' + issue.id + ')' + issueReadQuery);
    const current = this.nativeIssue(row, catalog);
    if (current.id !== issue.id || current.nativeGuid !== issue.nativeGuid || current.key !== issue.key || current.etag !== issue.etag) { throw new Error('The issue changed. Reload before editing/commenting.'); }
    return current;
  }
  public async issue(catalog: IssueCatalog, id: number): Promise<IssueRecord> {
    this.requireReady();
    if (!isFinite(id) || id <= 0 || Math.floor(id) !== id) { throw new Error('Invalid issue item ID.'); }
    const row = await this.transport.request<NativeIssue>(this.path(1) + '/items(' + id + ')' + issueReadQuery);
    if (!row || row.Id !== id) { throw new Error('SharePoint returned a different issue item identity.'); }
    return this.nativeIssue(row, catalog);
  }
  public async save(catalog: IssueCatalog, input: IssueInput, issue?: IssueRecord, portableKey?: string, source?: string): Promise<IssueRecord> {
    this.requireReady(); validateIssue(input);
    this.journalWarning = '';
    await this.verifyOperator();
    if (issue ? !this.canEdit : !this.canAdd) { throw new Error('You do not have permission to ' + (issue ? 'edit' : 'submit') + ' issues.'); }
    const latestCatalog = (await this.catalogs()).filter(value => value.id === catalog.id && value.solutionId === catalog.solutionId)[0];
    if (!latestCatalog || latestCatalog.etag !== catalog.etag) { throw new Error('The public solution catalog changed. Refresh before saving.'); }
    let previous: IssueRecord;
    let pending: IssueEvent[] = [];
    if (issue) {
      const current = await this.current(issue, catalog); previous = current;
      if (!this.canManage && current.authorId !== this.currentUserId) { throw new Error('You can edit only items you submitted.'); }
      const row = await this.transport.request<NativeIssue>(this.path(1) + '/items(' + issue.id + ')' + issueReadQuery);
      if (row.Id !== issue.id || issueKey(row.GUID) !== current.nativeGuid || row.__metadata.etag !== current.etag) {
        throw new Error('The issue changed while preparing its pending events. Reload before saving.');
      }
      pending = pendingIssueEvents(row.PendingEvents);
    }
    assertIssueOperatorChanges(this.canManage, input, previous);
    if (input.type === 'Request' && !this.requestTypeReady) { throw new Error('Request choice upgrade required. Review Initialize / Repair Issue Storage; existing type choices and records will be preserved.'); }
    if (!source && !this.journalReady) { throw new Error(this.journalStatus || journalUpgradeMessage); }
    if ((input.foundIn && !catalog.releases.some(release => release.id === input.foundIn) && !(issue && issue.foundIn === input.foundIn) ||
        input.fixedIn && !catalog.releases.some(release => release.id === input.fixedIn) && !(issue && issue.fixedIn === input.fixedIn)) && !source) {
      throw new Error('Select a recorded release or preserve an explicitly imported source reference.');
    }
    if (input.related && !catalog.references.some(reference => reference.kind === input.related.kind && reference.id === input.related.id) &&
        !(issue && JSON.stringify(issue.related) === JSON.stringify(input.related)) && !source) { throw new Error('Select a related object in this solution catalog.'); }
    if (source && !this.canManage) { throw new Error('Only reviewed administrator imports may set source provenance.'); }
    if (input.runId && (!issue || input.runId !== issue.runId) && !source) {
      if (!this.canManage || !this.verifyRun) { throw new Error('Only administrators may select a recorded local run reference.'); }
      await this.verifyRun(input.runId, catalog.solutionId);
    }
    if (input.assignedToId) {
      const user = await this.transport.request<{ Id: number; PrincipalType: number }>('/web/siteusers/getbyid(' + input.assignedToId + ')');
      if (!user || user.Id !== input.assignedToId || user.PrincipalType !== 1) { throw new Error('Select a verified destination person, not a group.'); }
    }
    if (portableKey && !this.canManage) { throw new Error('Portable identities are assigned only by reviewed administrator imports.'); }
    const key = portableKey ? issueKey(portableKey) : issue ? issue.key : newIssueEventId();
    const events = source ? [] : issueMutationEvents(catalog, input, this.currentUserId, key, previous);
    const pendingPayload = serializeIssueEvents(pending.concat(events));
    const body = { __metadata: { type: this.lists[this.names()[1]].ListItemEntityTypeFullName }, Title: input.title,
      Description: input.description, IssueType: input.type, Severity: input.severity, Status: input.status,
      SolutionId: catalog.id, FoundIn: input.foundIn, FixedIn: input.fixedIn, Related: input.related ? JSON.stringify(input.related) : '', RunReference: input.runId,
      ...(!issue || portableKey ? { PortableKey: key } : {}), ...(source ? { SourceArchive: source } : {}),
      ...(!source || this.journalReady ? { PendingEvents: pendingPayload } : {}) };
    const serialized = JSON.stringify(body).replace(/}$/, ',"AssignedToId":' + (input.assignedToId ? String(input.assignedToId) : 'null') + '}');
    let savedId = issue && issue.id;
    try {
      const result = await this.transport.request<{ Id: number }>(this.path(1) + '/items' + (issue ? '(' + issue.id + ')' : ''), issue ? 'MERGE' : 'POST', serialized, issue ? issue.etag : undefined);
      if (!issue) {
        if (!result || result.Id <= 0 || !isFinite(result.Id) || Math.floor(result.Id) !== result.Id) { throw new Error('Issue creation response did not include its item ID.'); }
        savedId = result.Id;
      }
      let saved = await this.issue(catalog, savedId);
      const fields: (keyof IssueInput)[] = ['title', 'description', 'type', 'severity', 'status', 'assignedToId', 'foundIn', 'fixedIn', 'related', 'runId'];
      if (fields.some(field => JSON.stringify(saved[field]) !== JSON.stringify(input[field])) ||
          saved.key !== key || issue && saved.nativeGuid !== issue.nativeGuid ||
          source && saved.source !== source) { throw new Error('Saved issue values/identity could not be verified. Refresh before retrying.'); }
      if (!source) {
        try {
          const written = await this.transport.request<NativeIssue>(this.path(1) + '/items(' + savedId + ')' + issueReadQuery);
          const actualPending = pendingIssueEvents(written.PendingEvents);
          if (written.Id !== savedId || issueKey(written.GUID) !== saved.nativeGuid ||
              events.some(event => !actualPending.some(value => value.eventId === event.eventId && JSON.stringify(value) === JSON.stringify(event)))) {
            throw new Error('Source pending-event persistence could not be verified. Inspect source history before another save.');
          }
          await this.flushIssueEvents(catalog, saved);
          saved = await this.issue(catalog, savedId);
        } catch (error) {
          console.error('[SolutionIssueStore] Issue saved; event recording remains pending.', error);
          this.journalWarning = journalPartialMessage + ' ' + (error.message || String(error));
        }
      }
      return saved;
    } catch (error) {
      const failure: IssueSaveError = new Error((savedId ? 'Issue item ' + savedId + ' may already be saved. ' : !issue ? 'Issue creation is uncertain. Refresh the tracker before another submission. ' : '') + (error.message || String(error)));
      failure.savedItemId = savedId; failure.creationUncertain = !issue && !savedId;
      throw failure;
    }
  }
  private async verifyOperator(): Promise<void> {
    const mask = await this.transport.request<{ Low: string | number; High: string | number; EffectiveBasePermissions?: { Low: string | number; High: string | number } }>(this.path(1) + '/effectiveBasePermissions');
    const effective = mask.EffectiveBasePermissions || mask;
    const rights = new SPPermission({ Low: word(effective.Low), High: word(effective.High) });
    this.canManage = rights.hasPermission(SPPermission.manageLists);
    this.canAdd = rights.hasPermission(SPPermission.addListItems); this.canEdit = rights.hasPermission(SPPermission.editListItems);
  }
  private eventPayload(event: IssueEvent, catalog: IssueCatalog, issue: IssueRecord): JournalEvent {
    if (event.issueKey !== issue.key || event.solutionId !== catalog.solutionId || issue.solutionId !== catalog.solutionId) {
      throw new Error('Pending event source identity does not match this solution and issue.');
    }
    const root = this.lists[this.names()[1]].RootFolder;
    if (!root || !root.ServerRelativeUrl || root.ServerRelativeUrl.charAt(0) !== '/' || root.ServerRelativeUrl.indexOf('//') === 0) {
      throw new Error('Native issue list URL cannot be verified.');
    }
    const origin = /^(https?:\/\/[^/]+)/i.exec(this.webUrl);
    if (!origin) { throw new Error('Storage web URL cannot be verified.'); }
    return { ...event, issueItemId: issue.id, issueNativeGuid: issue.nativeGuid,
      issueUrl: origin[1] + root.ServerRelativeUrl + '/DispForm.aspx?ID=' + issue.id };
  }
  private async publishEvent(event: IssueEvent, catalog: IssueCatalog, issue: IssueRecord): Promise<void> {
    const payload = JSON.stringify(this.eventPayload(event, catalog, issue));
    const path = this.path(3) + "/items?$select=Id,GUID,EventId,Payload,Author/Id&$expand=Author&$filter=EventId eq '" + event.eventId + "'";
    let rows = await this.transport.collection<NativeJournal>(path);
    let createdId: number;
    if (!rows.length) {
      try {
        const created = await this.transport.request<{ Id: number }>(this.path(3) + '/items', 'POST', JSON.stringify({
          __metadata: { type: this.lists[this.journalName()].ListItemEntityTypeFullName }, Title: event.kind,
          EventId: event.eventId, Payload: payload
        }));
        if (created) { createdId = created.Id; }
      } catch (error) {
        // A timeout or competing publisher may have committed the unique EventId.
        rows = await this.transport.collection<NativeJournal>(path);
        if (!rows.length) { throw error; }
      }
      if (!rows.length) { rows = await this.transport.collection<NativeJournal>(path); }
    }
    if (rows.length !== 1 || rows[0].EventId !== event.eventId || rows[0].Payload !== payload ||
        !rows[0].Author || !validItemId(rows[0].Author.Id) || !validItemId(rows[0].Id) || createdId !== undefined && rows[0].Id !== createdId) {
      throw new Error('EventId collision or journal payload/native-author verification failed. Pending source data was retained.');
    }
    const row = rows[0]; const guid = issueKey(row.GUID);
    const verified = await this.transport.request<NativeJournal>(this.path(3) + '/items(' + row.Id + ')?$select=Id,GUID,EventId,Payload,Author/Id&$expand=Author');
    if (!verified || verified.Id !== row.Id || issueKey(verified.GUID) !== guid || verified.EventId !== event.eventId ||
        verified.Payload !== payload || !verified.Author || verified.Author.Id !== row.Author.Id) {
      throw new Error('Journal item identity changed during confirmation. Pending source data was retained.');
    }
  }
  private async flushIssueEvents(catalog: IssueCatalog, issue: IssueRecord): Promise<number> {
    if (!this.journalReady) { throw new Error(this.journalStatus || journalUpgradeMessage); }
    const path = this.path(1) + '/items(' + issue.id + ')';
    const row = await this.transport.request<NativeIssue>(path + issueReadQuery);
    const actual = this.nativeIssue(row, catalog);
    if (actual.id !== issue.id || actual.key !== issue.key || actual.nativeGuid !== issue.nativeGuid) { throw new Error('Pending issue identity changed.'); }
    const pending = pendingIssueEvents(row.PendingEvents);
    for (const event of pending) {
      if (event.kind === 'commented') { throw new Error('Comment events must originate from comment storage.'); }
      await this.publishEvent(event, catalog, actual);
    }
    if (pending.length && this.canEdit && (this.canManage || actual.authorId === this.currentUserId)) {
      for (let attempt = 0; attempt < 3; attempt++) {
        const latest = await this.transport.request<NativeIssue>(path + issueReadQuery);
        if (latest.Id !== actual.id || issueKey(latest.GUID) !== actual.nativeGuid || issueKey(latest.PortableKey || latest.GUID) !== actual.key ||
            latest.SolutionId !== catalog.id || !latest.__metadata || !latest.__metadata.etag) { throw new Error('Pending source identity/ETag changed.'); }
        const remaining = pendingIssueEvents(latest.PendingEvents).filter(event => {
          const confirmed = pending.filter(value => value.eventId === event.eventId)[0];
          if (confirmed && JSON.stringify(confirmed) !== JSON.stringify(event)) { throw new Error('Pending event payload changed during confirmation.'); }
          return !confirmed;
        });
        if (remaining.length === pendingIssueEvents(latest.PendingEvents).length) { break; }
        try {
          await this.transport.request(path, 'MERGE', JSON.stringify({
            __metadata: { type: this.lists[this.names()[1]].ListItemEntityTypeFullName }, PendingEvents: serializeIssueEvents(remaining)
          }), latest.__metadata.etag);
          break;
        } catch (error) { if (attempt === 2) { throw error; } }
      }
    }
    return pending.length;
  }
  private async flushCommentEvents(catalog: IssueCatalog, issue: IssueRecord, row: NativeComment): Promise<number> {
    if (!this.journalReady) { throw new Error(this.journalStatus || journalUpgradeMessage); }
    if (!validItemId(row.Id) || row.IssueId !== issue.id || !row.Author || !validItemId(row.Author.Id)) { throw new Error('Pending comment parent/native author cannot be verified.'); }
    issueKey(row.GUID);
    const pending = pendingIssueEvents(row.PendingEvents);
    if (pending.length > 1) { throw new Error('A comment source may retain only one journal event.'); }
    for (const event of pending) {
      if (event.kind !== 'commented' || event.commentKey !== issueKey(row.PortableKey || row.GUID) || event.actorId !== row.Author.Id) {
        throw new Error('Pending comment identity/actor does not match its native source.');
      }
      await this.publishEvent(event, catalog, issue);
    }
    // Commenters have Add, not Edit. Keep the bounded one-event source receipt;
    // subsequent recovery verifies the journal's unique EventId without rewriting it.
    return pending.length;
  }
  public async retryJournal(catalog: IssueCatalog, ownOnly: boolean = false): Promise<JournalRecovery> {
    this.requireReady(); this.journalWarning = '';
    if (!this.journalReady) { return { confirmed: 0, pending: 0, warning: this.journalStatus || journalUpgradeMessage }; }
    const result: JournalRecovery = { confirmed: 0, pending: 0, warning: '' };
    const issues = await this.issues(catalog, ownOnly);
    for (const issue of issues) {
      try { result.confirmed += await this.flushIssueEvents(catalog, issue); } catch (error) {
        console.error('[SolutionIssueStore] Pending issue event recovery failed.', error);
        result.pending++; result.warning = journalPartialMessage + ' ' + (error.message || String(error));
      }
      const rows = await this.transport.collection<NativeComment>(this.path(2) + '/items?$select=*,Author/Id,Author/Title&$expand=Author&$filter=IssueId eq ' + issue.id);
      for (const row of rows.filter(value => !!value.PendingEvents)) {
        try { result.confirmed += await this.flushCommentEvents(catalog, issue, row); } catch (error) {
          console.error('[SolutionIssueStore] Pending comment event recovery failed.', error);
          result.pending++; result.warning = journalPartialMessage + ' ' + (error.message || String(error));
        }
      }
    }
    this.journalWarning = result.warning; return result;
  }
  private requireEvidence(): void {
    this.requireReady();
    if (!this.attachmentsReady || !this.files) { throw new Error('Native issue attachments are unavailable. Review Initialize / Repair Issue Storage.'); }
  }
  private async evidencePath(catalog: IssueCatalog, issue: IssueRecord): Promise<string> {
    const actual = await this.issue(catalog, issue.id);
    if (actual.key !== issue.key || actual.nativeGuid !== issue.nativeGuid) { throw new Error('Issue attachment identity changed.'); }
    return this.path(1) + '/items(' + issue.id + ')/AttachmentFiles';
  }
  public async attachments(catalog: IssueCatalog, issue: IssueRecord): Promise<IssueAttachment[]> {
    this.requireEvidence();
    const path = await this.evidencePath(catalog, issue);
    const rows = await this.transport.collection<{ FileName: string; ServerRelativeUrl: string }>(path + '?$select=FileName,ServerRelativeUrl');
    const root = this.lists[this.names()[1]].RootFolder;
    if (!root || !root.ServerRelativeUrl) { throw new Error('Tracker attachment folder cannot be verified.'); }
    const result: IssueAttachment[] = [];
    for (const row of rows) {
      if (!row || typeof row.FileName !== 'string' || row.ServerRelativeUrl !== root.ServerRelativeUrl + '/Attachments/' + issue.id + '/' + row.FileName) {
        throw new Error('SharePoint returned an attachment outside this issue folder.');
      }
      validateAttachmentName(row.FileName);
      const file = await this.transport.request<{ Length: string; ETag: string }>("/web/getFileByServerRelativeUrl('" + quote(row.ServerRelativeUrl) + "')?$select=Length,ETag");
      const size = Number(file.Length);
      if (!file.ETag || !isFinite(size) || size < 0 || Math.floor(size) !== size || result.some(value => value.name.toLowerCase() === row.FileName.toLowerCase())) {
        throw new Error('Attachment size/identity/ETag cannot be verified: ' + row.FileName);
      }
      result.push({ name: row.FileName, size, etag: file.ETag });
    }
    return result;
  }
  public async attachmentContent(catalog: IssueCatalog, issue: IssueRecord, name: string): Promise<IssueAttachmentContent> {
    validateAttachmentName(name); this.requireEvidence();
    const file = (await this.attachments(catalog, issue)).filter(value => value.name.toLowerCase() === name.toLowerCase())[0];
    if (!file) { throw new Error('Supporting file no longer exists: ' + name); }
    if (file.size > 20000000) { throw new Error('Supporting file exceeds 20 MB: ' + file.name); }
    const path = await this.evidencePath(catalog, issue);
    const bytes = await this.files.read(path + "/getByFileName('" + quote(file.name) + "')/$value", file.size);
    if (bytes.length !== file.size) { throw new Error('Supporting file bytes do not match its recorded size: ' + file.name); }
    const after = (await this.attachments(catalog, issue)).filter(value => value.name === file.name)[0];
    if (!after || after.etag !== file.etag || after.size !== file.size) { throw new Error('Supporting file changed while reading: ' + file.name); }
    return { issueKey: issue.key, attachment: attachmentManifest(file.name, bytes), bytes };
  }
  public async uploadAttachment(catalog: IssueCatalog, issue: IssueRecord, name: string, bytes: Uint8Array, resume: boolean = false): Promise<IssueRecord> {
    const manifest = attachmentManifest(name, bytes); this.requireEvidence();
    const current = await this.current(issue, catalog);
    if (!this.canEdit || !this.canManage && current.authorId !== this.currentUserId) { throw new Error('Only administrators or the person who submitted the issue may attach supporting files.'); }
    const existing = await this.attachments(catalog, current);
    const match = existing.filter(value => value.name.toLowerCase() === name.toLowerCase())[0];
    if (match) {
      if (!resume) { throw new Error('A supporting file with this name already exists. Rename the staged file explicitly; it will not be overwritten.'); }
      const previousContent = await this.attachmentContent(catalog, current, match.name); verifyAttachment(manifest, previousContent.bytes);
      return this.issue(catalog, current.id);
    }
    if (existing.length + 1 > maxIssueAttachmentFiles || existing.reduce((total, file) => total + file.size, 0) + bytes.length > maxIssueAttachmentBytes) {
      throw new Error('This issue would exceed 20 supporting files / 100 MB.');
    }
    const path = await this.evidencePath(catalog, current);
    await this.files.write(path + "/add(FileName='" + quote(name) + "')", bytes);
    const content = await this.attachmentContent(catalog, current, name); verifyAttachment(manifest, content.bytes);
    return this.issue(catalog, current.id);
  }
  public async removeAttachment(catalog: IssueCatalog, issue: IssueRecord, file: IssueAttachment): Promise<IssueRecord> {
    this.requireEvidence(); validateAttachmentName(file.name);
    const current = await this.current(issue, catalog);
    if (!this.canEdit || !this.canManage && current.authorId !== this.currentUserId) { throw new Error('Only administrators or the person who submitted the issue may remove supporting files.'); }
    const actual = (await this.attachments(catalog, current)).filter(value => value.name === file.name)[0];
    if (!actual || actual.etag !== file.etag || actual.size !== file.size) { throw new Error('Supporting file changed. Refresh before removing it.'); }
    await this.transport.request((await this.evidencePath(catalog, current)) + "/getByFileName('" + quote(file.name) + "')", 'DELETE', undefined, file.etag);
    if ((await this.attachments(catalog, current)).some(value => value.name.toLowerCase() === file.name.toLowerCase())) { throw new Error('Supporting file removal could not be verified.'); }
    return this.issue(catalog, current.id);
  }
  public async comments(issue: IssueRecord): Promise<IssueComment[]> {
    this.requireReady();
    const rows = await this.transport.collection<NativeComment>(this.path(2) + '/items?$select=*,Author/Title&$expand=Author&$filter=IssueId eq ' + issue.id + '&$orderby=Created desc,Id desc');
    return rows.map(row => {
      validateComment(row.Body);
      if (row.IssueId !== issue.id || !row.Author) { throw new Error('Comment parent/author cannot be verified.'); }
      return { id: row.Id, key: issueKey(row.PortableKey || row.GUID), body: row.Body, author: row.Author.Title, created: row.Created, source: row.SourceArchive || '' };
    });
  }
  public async comment(catalog: IssueCatalog, issue: IssueRecord, body: string, portableKey?: string, source?: string): Promise<void> {
    validateComment(body); this.requireReady(); await this.current(issue, catalog);
    this.journalWarning = '';
    await this.verifyOperator();
    if (!this.canComment) { throw new Error('You do not have permission to add comments.'); }
    if ((portableKey || source) && !this.canManage) { throw new Error('Only administrator imports may specify portable comment provenance.'); }
    if (!source && !this.journalReady) { throw new Error(this.journalStatus || journalUpgradeMessage); }
    const key = portableKey ? issueKey(portableKey) : newIssueEventId();
    const pending = source ? [] : issueMutationEvents(catalog, issue, this.currentUserId, issue.key, issue, key);
    const payload = JSON.stringify({
      __metadata: { type: this.lists[this.names()[2]].ListItemEntityTypeFullName }, Title: 'Comment', IssueId: issue.id, Body: body,
      PortableKey: key, ...(source ? { SourceArchive: source } : {}),
      ...(!source || this.journalReady ? { PendingEvents: serializeIssueEvents(pending) } : {})
    });
    const path = this.path(2) + "/items?$select=*,Author/Id,Author/Title&$expand=Author&$filter=PortableKey eq '" + key + "'";
    let rows: NativeComment[];
    let createdId: number;
    try {
      try {
        const created = await this.transport.request<{ Id: number }>(this.path(2) + '/items', 'POST', payload);
        if (created) { createdId = created.Id; }
      } catch (error) {
        rows = await this.transport.collection<NativeComment>(path);
        if (!rows.length) { throw error; }
      }
      if (!rows) { rows = await this.transport.collection<NativeComment>(path); }
      if (rows.length !== 1 || !validItemId(rows[0].Id) || rows[0].IssueId !== issue.id || rows[0].Body !== body ||
          issueKey(rows[0].PortableKey || rows[0].GUID) !== key || createdId !== undefined && rows[0].Id !== createdId ||
          !rows[0].Author || rows[0].Author.Id !== this.currentUserId || source && rows[0].SourceArchive !== source ||
          !source && serializeIssueEvents(pendingIssueEvents(rows[0].PendingEvents)) !== serializeIssueEvents(pending)) {
        throw new Error('Saved comment identity/content could not be verified.');
      }
      issueKey(rows[0].GUID);
    } catch (error) {
      const failure: IssueSaveError = new Error('Comment submission is uncertain. Refresh and inspect comments before another submission. ' + (error.message || String(error)));
      failure.creationUncertain = true; throw failure;
    }
    if (!source) {
      try { await this.flushCommentEvents(catalog, issue, rows[0]); } catch (error) {
        console.error('[SolutionIssueStore] Comment saved; event recording remains pending.', error);
        this.journalWarning = journalPartialMessage + ' ' + (error.message || String(error));
      }
    }
  }
  public async export(solutionId: string, mode: 'all' | 'open'): Promise<IssueTransfer> {
    const catalog = (await this.catalogs()).filter(value => value.solutionId === solutionId)[0];
    if (!catalog) { throw new Error('Synchronize this solution in the shared solution catalog before exporting its issues.'); }
    const issues = await this.issues(catalog); const records: IssueTransfer['issues'] = [];
    for (const issue of issues.filter(value => mode === 'all' || value.status !== 'Closed' && value.status !== 'Rejected')) {
      records.push(portableIssue(issue, await this.comments(issue)));
    }
    const result: IssueTransfer = { formatVersion: 1, solutionId, source: this.webUrl, issues: records };
    validateIssueTransfer(result, solutionId); return result;
  }
    public async evidenceReview(solutionId: string, mode: 'all' | 'open'): Promise<IssueEvidenceReview[]> {
      const catalog = (await this.catalogs()).filter(value => value.solutionId === solutionId)[0];
      if (!catalog) { throw new Error('Synchronize this solution before reviewing supporting files.'); }
      const issues = await this.issues(catalog); const result: IssueEvidenceReview[] = [];
      for (const issue of issues.filter(value => mode === 'all' || value.status !== 'Closed' && value.status !== 'Rejected')) {
        const files = await this.attachments(catalog, issue);
        if (files.length > maxIssueAttachmentFiles || files.some(file => file.size > 20000000) ||
            files.reduce((total, file) => total + file.size, 0) > maxIssueAttachmentBytes) {
          throw new Error('Existing native supporting files exceed the supported issue limits. Exclude evidence or review native files.');
        }
        for (const file of files) {
          validateAttachmentName(file.name);
          result.push({ issueKey: issue.key, title: issue.title, name: file.name, size: file.size, etag: file.etag });
        }
      }
      return result;
    }
    public async packageEvidence(transfer: IssueTransfer, reviewed: IssueEvidenceReview[]): Promise<IssueAttachmentContent[]> {
      this.requireEvidence();
      if (reviewed.length > maxPackageAttachmentFiles || reviewed.reduce((total, file) => total + file.size, 0) > maxIssueAttachmentBytes) {
        throw new Error('Supporting package files exceed 500 files / 100 MB.');
      }
      const catalog = (await this.catalogs()).filter(value => value.solutionId === transfer.solutionId)[0];
      if (!catalog) { throw new Error('The solution catalog changed after evidence review.'); }
      const records = await this.issues(catalog); const contents: IssueAttachmentContent[] = [];
      for (const incoming of transfer.issues) {
        const issue = records.filter(value => value.key === incoming.key)[0];
        if (!issue) { throw new Error('An exported issue changed after evidence review.'); }
        const files = await this.attachments(catalog, issue);
        const expected = reviewed.filter(value => value.issueKey === issue.key);
        if (expected.length !== files.length || files.some(file => !expected.some(value => value.name === file.name && value.size === file.size && value.etag === file.etag))) {
          throw new Error('Supporting files changed after export review. Review their manifest again.');
        }
        incoming.attachments = [];
        for (const file of files) {
          const content = await this.attachmentContent(catalog, issue, file.name);
          incoming.attachments.push(content.attachment); contents.push(content);
        }
        const after = await this.attachments(catalog, issue);
        if (after.length !== expected.length || after.some(file => !expected.some(value => value.name === file.name && value.size === file.size && value.etag === file.etag))) {
          throw new Error('Supporting files changed during export. No package was downloaded.');
        }
      }
      if (contents.length !== reviewed.length) { throw new Error('Evidence review no longer matches the selected issues.'); }
      validateIssueTransfer(transfer, transfer.solutionId); return contents;
    }
  public async conflicts(transfer: IssueTransfer): Promise<IssueConflict[]> {
    validateIssueTransfer(transfer, transfer.solutionId);
    const catalog = (await this.catalogs()).filter(value => value.solutionId === transfer.solutionId)[0];
    const existing = catalog ? await this.issues(catalog) : [];
    const result: IssueConflict[] = [];
    for (const incoming of transfer.issues) {
      const issue = existing.filter(value => value.key === incoming.key)[0];
      const attachments: IssueAttachmentManifest[] = [];
      let existingFiles: IssueAttachment[] = [];
      if (issue && (incoming.attachments || []).length) {
        existingFiles = await this.attachments(catalog, issue);
        for (const file of existingFiles) {
          if ((incoming.attachments || []).some(value => value.name.toLowerCase() === file.name.toLowerCase())) {
            attachments.push((await this.attachmentContent(catalog, issue, file.name)).attachment);
          }
        }
      }
      result.push({ key: incoming.key, title: incoming.title, incoming, existing: issue, attachments, existingFiles });
    }
    return result;
  }
  public async importRecord(transfer: IssueTransfer, choice: IssueImportChoice, fingerprint: string, resumed: boolean, evidence: IssueAttachmentContent[] = []): Promise<void> {
    validateIssueTransfer(transfer, transfer.solutionId); this.requireReady();
    if (!this.canManage) { throw new Error('Administrator access is required for issue import.'); }
    const incoming = transfer.issues.filter(issue => issue.key === choice.key)[0];
    if (!incoming || ['keep', 'create', 'replace'].indexOf(choice.action) < 0) { throw new Error('Missing or invalid reviewed issue resolution.'); }
    if (choice.action === 'keep') { return; }
    const attachments = incoming.attachments || [];
    validateAttachmentImport(incoming.key, attachments, choice.attachments, evidence);
    const catalog = (await this.catalogs()).filter(value => value.solutionId === transfer.solutionId)[0];
    if (!catalog) { throw new Error('Synchronize the destination solution catalog before importing its issues.'); }
    let existing = (await this.issues(catalog)).filter(issue => issue.key === choice.key);
    if (existing.length > 1) { throw new Error('Duplicate portable issue identity. No records were overwritten.'); }
    const source = JSON.stringify({ source: transfer.source, author: incoming.author, assignedTo: incoming.assignedTo,
      created: incoming.created, modified: incoming.modified, fingerprint });
    const input: IssueInput = { title: incoming.title, description: incoming.description, type: incoming.type, severity: incoming.severity,
      status: incoming.status, assignedToId: 0, foundIn: incoming.foundIn, fixedIn: incoming.fixedIn, related: incoming.related, runId: incoming.runId };
    const recordInput = (issue: IssueRecord): IssueInput => ({ title: issue.title, description: issue.description, type: issue.type, severity: issue.severity,
      status: issue.status, assignedToId: issue.assignedToId, foundIn: issue.foundIn, fixedIn: issue.fixedIn, related: issue.related, runId: issue.runId });
    const applied = existing.length && existing[0].source === source && JSON.stringify(recordInput(existing[0])) === JSON.stringify(input);
    if (existing.length && attachments.length) {
      const files = await this.attachments(catalog, existing[0]);
      const additions = choice.attachments.filter(value => value.action !== 'keep' &&
        !files.some(file => file.name.toLowerCase() === value.targetName.toLowerCase()));
      if (files.length + additions.length > maxIssueAttachmentFiles ||
          files.reduce((total, file) => total + file.size, 0) + additions.reduce((total, resolution) =>
            total + attachments.filter(file => file.name === resolution.name)[0].size, 0) > maxIssueAttachmentBytes) {
        throw new Error('Incoming supporting files exceed the destination issue limit of 20 files / 100 MB. Skip files before applying.');
      }
      for (const resolution of choice.attachments.filter(value => value.action !== 'keep')) {
        const present = files.filter(value => value.name.toLowerCase() === resolution.targetName.toLowerCase())[0];
        if (present) {
          const content = await this.attachmentContent(catalog, existing[0], present.name);
          const expected = attachments.filter(value => value.name === resolution.name)[0];
          if (!resumed || content.attachment.sha256 !== expected.sha256 || content.attachment.size !== expected.size) {
            throw new Error('Supporting target filename is occupied. Review Keep or Rename; existing evidence is preserved.');
          }
        }
      }
    }
    if (!resumed || !applied) {
      if (choice.action === 'create' && existing.length || choice.action === 'replace' && (!existing.length ||
          existing[0].etag !== choice.etag || existing[0].nativeGuid !== choice.nativeGuid)) {
        throw new Error('Issue changed after conflict review: ' + incoming.title + '. Review again; native version counters are not compared between sites.');
      }
      await this.save(catalog, input, choice.action === 'replace' ? existing[0] : undefined, incoming.key, source);
      existing = (await this.issues(catalog)).filter(issue => issue.key === choice.key);
    }
    if (existing.length !== 1 || existing[0].source !== source || JSON.stringify(recordInput(existing[0])) !== JSON.stringify(input)) {
      throw new Error('Imported issue verification failed. Resume only after inspecting the recorded run.');
    }
    const comments = await this.comments(existing[0]);
    for (const comment of incoming.comments) {
      const commentSource = JSON.stringify({ source: transfer.source, author: comment.author, created: comment.created, fingerprint });
      const matches = comments.filter(value => value.key === comment.key);
      const previousSource: { source: string; author: string; created: string } = matches.length && matches[0].source ? JSON.parse(matches[0].source) : undefined;
      const sameSource = previousSource ? previousSource.source === transfer.source && previousSource.author === comment.author && previousSource.created === comment.created :
        matches.length && transfer.source === this.webUrl && matches[0].author === comment.author && matches[0].created === comment.created;
      if (matches.length > 1 || matches.length && (matches[0].body !== comment.body || !sameSource)) {
        throw new Error('Comment identity conflicts with destination content; no comment is overwritten.');
      }
      if (!matches.length) {
        const other = await this.transport.collection<{ IssueId: number }>(this.path(2) + "/items?$select=IssueId&$filter=PortableKey eq '" + comment.key + "'");
        if (other.length) { throw new Error('Portable comment identity already belongs to another destination issue.'); }
        await this.comment(catalog, existing[0], comment.body, comment.key, commentSource);
      }
    }
    const verified = await this.comments(existing[0]);
    if (incoming.comments.some(comment => {
      const matches = verified.filter(value => value.key === comment.key);
      return matches.length !== 1 || matches[0].body !== comment.body;
    })) { throw new Error('Imported comment verification failed; inspect and resume the recorded run.'); }
    for (let index = 0; index < attachments.length; index++) {
      const resolution = choice.attachments[index];
      if (resolution.action === 'keep') { continue; }
      const content = evidence.filter(value => value.issueKey === incoming.key && value.attachment.name === attachments[index].name)[0];
      existing[0] = await this.issue(catalog, existing[0].id);
      existing[0] = await this.uploadAttachment(catalog, existing[0], resolution.targetName, content.bytes, resumed);
    }
  }
  public nativeUrl(index: number): string { return this.webUrl + '/Lists/' + encodeURIComponent(this.storageNames()[index]) + '/AllItems.aspx'; }
  public searchPeople(query: string): Promise<AccessCandidate[]> { return this.people.search(query); }
  public async resolvePerson(candidate: AccessCandidate): Promise<AccessPrincipal> {
    const principal = await this.people.resolve(candidate);
    const user = await this.transport.request<{ Id: number; PrincipalType: number }>('/web/siteusers/getbyid(' + principal.id + ')');
    if (principal.kind !== 'user' || !user || user.PrincipalType !== 1) { throw new Error('Select a person, not a security/SharePoint group.'); }
    return principal;
  }
}

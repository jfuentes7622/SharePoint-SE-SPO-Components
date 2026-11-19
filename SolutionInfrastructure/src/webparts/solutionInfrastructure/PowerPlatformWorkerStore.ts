import { SPPermission } from '@microsoft/sp-page-context';
import { AccessTransport, AccessRole, AccessPrincipal, ManagerAccess } from './managerAccess';
import { sha256 } from 'js-sha256';
import { clone } from './engine';
import { WorkerRequest, WorkerResult, validateWorkerRequest, validateWorkerResult, workerRequestKey } from './powerPlatformWorker';

interface WorkerList {
  Id: string; Title: string; Description: string; BaseTemplate: number; HasUniqueRoleAssignments: boolean;
  EnableVersioning: boolean; RootFolder: { ServerRelativeUrl: string }; ListItemEntityTypeFullName: string;
}
export interface WorkerSubmission { itemId: number; requestorId: number; etag: string; request: WorkerRequest; }
export interface WorkerSetup { fingerprint: string; worker: AccessPrincipal; workers: AccessPrincipal[]; requester: AccessPrincipal; }
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function path(title: string): string { return "/web/lists/getByTitle('" + quote(title) + "')"; }
export class PowerPlatformWorkerStore {
  private approved: string;
  public constructor(private transport: AccessTransport, private people: ManagerAccess, public readonly webUrl: string,
    private prefix: string, private definitionsName: string) {}
  public names(): string[] { return ['PPRequests', 'PPResults', 'PPStaging', 'PPPolicies'].map(name => this.prefix + name); }
  private marker(): string { return '[SPS-SIM:1:' + this.prefix + '] Power Platform worker'; }
  private roleName(): string { return this.prefix + '_PPRequester'; }
  private async storage(): Promise<WorkerList[]> {
    return this.transport.collection<WorkerList>('/web/lists?$select=Id,Title,Description,BaseTemplate,HasUniqueRoleAssignments,' +
      'EnableVersioning,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=' +
      this.names().map(name => "Title eq '" + quote(name) + "'").join(' or '));
  }
  private validateList(value: WorkerList, index: number, secured: boolean): void {
    if (!value || value.Description !== this.marker() || value.BaseTemplate !== (index === 1 || index === 2 ? 101 : 100) ||
      secured && (!value.HasUniqueRoleAssignments || !value.EnableVersioning)) {
      throw new Error('Review Power Platform worker storage setup and permissions: ' + this.names()[index]);
    }
  }
  private validateRole(role: AccessRole, readOnly: boolean): void {
    const mask = role.BasePermissions;
    const low = Number(mask.Low), high = Number(mask.High);
    if (!isFinite(low) || !isFinite(high) || Math.floor(low) !== low || Math.floor(high) !== high) { throw new Error('Invalid worker permission mask.'); }
    const permissions = new SPPermission({ Low: low, High: high });
    if (!permissions.hasPermission(SPPermission.viewListItems) ||
      [SPPermission.editListItems, SPPermission.deleteListItems, SPPermission.manageLists, SPPermission.managePermissions,
        SPPermission.addAndCustomizePages, SPPermission.manageWeb, SPPermission.manageSubwebs].some(flag => permissions.hasPermission(flag)) ||
      permissions.hasPermission(SPPermission.addListItems) === readOnly) {
      throw new Error('Worker participants require Read-only or Read+Add-only rights, without editing, deletion or management.');
    }
    this.transport.validateRole(role, readOnly);
  }
  public async ready(): Promise<boolean> {
    const lists = await this.storage();
    if (!lists.length) { return false; }
    this.names().forEach((name, index) => this.validateList(lists.filter(value => value.Title === name)[0], index, true));
    return true;
  }
  public async reviewSetup(workerLogin: string, requesterGroupId: number, workerLogins: string[] = []): Promise<WorkerSetup> {
    this.approved = undefined;
    if (!workerLogin || workerLogin.length > 300 || /[\x00-\x1f]/.test(workerLogin) ||
      !isFinite(requesterGroupId) || requesterGroupId <= 0 || Math.floor(requesterGroupId) !== requesterGroupId) {
      throw new Error('Provide the worker connection account and a native SharePoint requester group ID.');
    }
    await this.transport.manageLists(); await this.transport.managePermissions('/web');
    const worker = await this.people.resolve({ kind: 'user', key: workerLogin, title: workerLogin });
    const workers: AccessPrincipal[] = [worker];
    for (const login of workerLogins) {
      if (!workers.some(value => value.loginName.toLowerCase() === login.toLowerCase())) {
        workers.push(await this.people.resolve({ kind: 'user', key: login, title: login }));
      }
    }
    workers.sort((left, right) => left.id - right.id);
    const group = await this.transport.request<{ LoginName: string }>(
      '/web/sitegroups/getbyid(' + requesterGroupId + ')?$select=LoginName');
    const requester = await this.people.resolve({ kind: 'group', key: group.LoginName, title: group.LoginName, id: requesterGroupId });
    const roles = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const readers = roles.filter(value => value.RoleTypeKind === 2);
    if (readers.length !== 1) { throw new Error('A unique built-in Read permission level is required.'); }
    this.validateRole(readers[0], true);
    const low = String((Number(readers[0].BasePermissions.Low) | 2) >>> 0);
    const existing = roles.filter(value => value.Name === this.roleName());
    if (existing.length > 1 || existing.length && (String(Number(existing[0].BasePermissions.Low) >>> 0) !== low ||
      String(existing[0].BasePermissions.High) !== String(readers[0].BasePermissions.High) || existing[0].RoleTypeKind !== 0)) {
      throw new Error('Existing worker requester permission level differs from Read+Add only.');
    }
    const lists = await this.storage(), assignments: Object[] = [];
    if (this.names().indexOf(this.definitionsName) >= 0) { throw new Error('Worker storage conflicts with the definitions library.'); }
    for (const list of lists) {
      this.validateList(list, this.names().indexOf(list.Title), false);
      await this.transport.managePermissions(path(list.Title));
      assignments.push(await this.transport.collection<Object>(path(list.Title) + '/roleassignments?$expand=RoleDefinitionBindings'));
      const children = await this.transport.collection<{ Id: number; HasUniqueRoleAssignments: boolean }>(
        path(list.Title) + '/items?$select=Id,HasUniqueRoleAssignments&$top=200');
      if (children.some(value => value.HasUniqueRoleAssignments)) {
        throw new Error('Review unique child permissions in worker storage before replacing container access.');
      }
    }
    const fingerprint = sha256(JSON.stringify([worker, workers, requester, roles, lists, assignments]));
    this.approved = fingerprint;
    return { fingerprint, worker, workers, requester };
  }
  private access(workers: AccessPrincipal[]): ManagerAccess {
    const options = { containers: this.names().map((title, index) => ({
      title, template: index === 1 || index === 2 ? 101 : 100,
      ...(index === 0 ? { roleName: this.roleName() } : { roleType: 2 }), versioning: true
    })), editRoleName: this.roleName(), fullPrincipals: workers, marker: this.marker() };
    return new ManagerAccess({ ...this.transport, validateRole: (role, readOnly) => this.validateRole(role, readOnly) },
      this.webUrl, this.prefix, this.definitionsName, options);
  }
  public async initialize(setup: WorkerSetup): Promise<void> {
    if (!this.approved || this.approved !== setup.fingerprint) { throw new Error('Review worker storage access before applying it.'); }
    const fresh = await this.reviewSetup(setup.worker.loginName, setup.requester.id, setup.workers.map(value => value.loginName));
    if (JSON.stringify(fresh) !== JSON.stringify(setup)) { this.approved = undefined; throw new Error('Worker setup changed after review.'); }
    this.approved = undefined;
    const roles = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const reader = roles.filter(value => value.RoleTypeKind === 2)[0];
    if (!roles.some(value => value.Name === this.roleName())) {
      await this.transport.request('/web/roledefinitions', 'POST', JSON.stringify({
        __metadata: { type: 'SP.RoleDefinition' }, Name: this.roleName(), Description: this.marker(),
        BasePermissions: { __metadata: { type: 'SP.BasePermissions' }, Low: String((Number(reader.BasePermissions.Low) | 2) >>> 0),
          High: String(reader.BasePermissions.High) }
      }));
    }
    const lists = await this.storage();
    for (let index = 0; index < this.names().length; index++) {
      const name = this.names()[index], found = lists.filter(value => value.Title === name)[0];
      if (this.names().indexOf(this.definitionsName) >= 0) { throw new Error('Worker storage conflicts with the definitions library.'); }
      if (found) { this.validateList(found, index, false); } else {
        await this.transport.request('/web/lists', 'POST', JSON.stringify({ __metadata: { type: 'SP.List' },
          Title: name, Description: this.marker(), BaseTemplate: index === 1 || index === 2 ? 101 : 100,
          EnableVersioning: true, OnQuickLaunch: false }));
        await this.transport.request(path(name) + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)', 'POST');
      }
      await this.transport.request(path(name), 'MERGE', JSON.stringify({
        __metadata: { type: 'SP.List' }, EnableVersioning: true, OnQuickLaunch: false
      }), '*');
      if (index === 0 || index === 3) {
        const fields = await this.transport.collection<{ InternalName: string; TypeAsString: string; RichText?: boolean; AppendOnly?: boolean }>(path(name) + '/fields');
        const field = fields.filter(value => value.InternalName === 'Payload')[0];
        if (field && (field.TypeAsString !== 'Note' || field.RichText !== false || field.AppendOnly !== false)) {
          throw new Error('Worker Payload must be writable plain-text multiline storage without append-only history.');
        }
        if (!field) {
          await this.transport.request(path(name) + '/fields/createFieldAsXml', 'POST', JSON.stringify({
            parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: 8,
              SchemaXml: '<Field Type="Note" Name="Payload" StaticName="Payload" DisplayName="Payload" RichText="FALSE" AppendOnly="FALSE" />' }
          }));
        }
        await this.transport.request(path(name) + "/fields/getByInternalNameOrTitle('Title')", 'MERGE',
          JSON.stringify({ __metadata: { type: 'SP.FieldText' }, Indexed: true, EnforceUniqueValues: true }), '*');
      }
    }
    const access = this.access(setup.workers);
    await access.apply(await access.preview('storage', [setup.requester]));
    await this.ready();
  }
  public async currentUserId(): Promise<number> {
    const user = await this.transport.request<{ Id: number }>('/web/currentuser?$select=Id');
    if (!user || user.Id <= 0 || Math.floor(user.Id) !== user.Id) { throw new Error('Unable to verify the native requester account.'); }
    return user.Id;
  }
  public async locations(): Promise<{ requestsId: string; policiesId: string; results: string; staging: string }> {
    const lists = await this.storage();
    this.names().forEach((name, index) => this.validateList(lists.filter(value => value.Title === name)[0], index, true));
    const list = (index: number): WorkerList => lists.filter(value => value.Title === this.names()[index])[0];
    return { requestsId: list(0).Id, policiesId: list(3).Id,
      results: list(1).RootFolder.ServerRelativeUrl, staging: list(2).RootFolder.ServerRelativeUrl };
  }
  public async submit(request: WorkerRequest): Promise<WorkerSubmission> {
    validateWorkerRequest(request);
    if (Date.parse(request.expires) <= Date.now() || Date.parse(request.created) > Date.now() + 300000) { throw new Error('The worker request expired or has a future creation time.'); }
    const lists = await this.storage(), requests = lists.filter(value => value.Title === this.names()[0])[0];
    this.validateList(requests, 0, true);
    const key = workerRequestKey(request);
    const existing = await this.transport.collection<{ Id: number }>(path(requests.Title) + "/items?$select=Id&$filter=Title eq '" + key + "'");
    if (existing.length) { throw new Error('This request/revision already exists. Refresh its result; do not replay native work.'); }
    const item = await this.transport.request<{ Id: number }>(path(requests.Title) + '/items', 'POST', JSON.stringify({
      __metadata: { type: requests.ListItemEntityTypeFullName }, Title: key, Payload: JSON.stringify(request)
    }));
    return this.submission(item.Id);
  }
  public async submission(itemId: number): Promise<WorkerSubmission> {
    if (!isFinite(itemId) || Math.floor(itemId) !== itemId || itemId <= 0) { throw new Error('Invalid worker request item ID.'); }
    const item = await this.transport.request<{ Id: number; Title: string; Payload: string; AuthorId: number; __metadata: { etag: string } }>(
      path(this.names()[0]) + '/items(' + itemId + ')?$select=Id,Title,Payload,AuthorId');
    const request: WorkerRequest = JSON.parse(item.Payload);
    validateWorkerRequest(request);
    if (item.Title !== workerRequestKey(request) || !item.AuthorId || !item.__metadata || !item.__metadata.etag) { throw new Error('Worker request metadata changed.'); }
    return { itemId, requestorId: item.AuthorId, etag: item.__metadata.etag, request };
  }
  public async recent(solutionId: string): Promise<WorkerSubmission[]> {
    if (!/^[a-z0-9_-]{1,100}$/i.test(solutionId)) { throw new Error('Invalid worker solution ID.'); }
    const items = await this.transport.request<{ results: { Id: number; Payload: string }[] }>(
      path(this.names()[0]) + '/items?$select=Id,Payload&$orderby=Id desc&$top=100');
    const matching = items.results.filter(item => JSON.parse(item.Payload).solutionId === solutionId);
    const result: WorkerSubmission[] = [];
    for (const item of matching) { result.push(await this.submission(item.Id)); }
    return result;
  }
  public async result(submission: WorkerSubmission): Promise<WorkerResult | undefined> {
    const current = await this.submission(submission.itemId);
    if (JSON.stringify(current) !== JSON.stringify(submission)) { throw new Error('The submitted request changed. Its results cannot be accepted.'); }
    const locations = await this.locations(), name = workerRequestKey(submission.request) + '.json';
    const files = await this.transport.collection<{ Name: string; ETag: string }>(
      "/web/getFolderByServerRelativeUrl('" + quote(locations.results) + "')/files?$select=Name,ETag&$filter=Name eq '" + name + "'");
    if (!files.length) { return undefined; }
    if (files.length !== 1) { throw new Error('Ambiguous worker result.'); }
    const file = "/web/getFileByServerRelativeUrl('" + quote(locations.results + '/' + name) + "')";
    const result = await this.transport.request<WorkerResult>(file + '/$value');
    const after = await this.transport.request<{ ETag: string }>(file + '?$select=ETag');
    if (!after.ETag || after.ETag !== files[0].ETag) { throw new Error('Worker result changed while reading. Refresh.'); }
    validateWorkerResult(result, submission.request, submission.itemId, submission.requestorId, submission.etag);
    return clone(result);
  }
}

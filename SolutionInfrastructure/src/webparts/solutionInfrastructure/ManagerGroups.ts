import { AccessTransport, AccessPrincipal, AccessCandidate, ManagerAccess } from './managerAccess';
import { sha256 } from 'js-sha256';

export type ManagerGroupKind = 'managers' | 'reporters';
export interface ManagerGroupRow { Id: number; Title: string; LoginName: string; Description: string; PrincipalType: number; }
export interface ManagerGroupMember { Id: number; Title: string; LoginName: string; PrincipalType: number; }
export interface ManagerGroupChoice {
  kind: ManagerGroupKind; name: string; marker: string; group?: ManagerGroupRow; members: ManagerGroupMember[];
  candidates: ManagerGroupRow[];
}
export interface ManagerGroupsReview {
  fingerprint: string; mappings: { [kind: string]: number }; administrator: AccessPrincipal; groups: ManagerGroupChoice[]; blockers: string[];
}
export interface ManagerGroupsResult { managers: AccessPrincipal; reporters: AccessPrincipal; }
function integer(value: number): boolean { return typeof value === 'number' && isFinite(value) && value > 0 && Math.floor(value) === value; }

export class ManagerGroups {
  private approved: string;
  public constructor(private transport: AccessTransport, private access: ManagerAccess, public readonly webUrl: string,
    private prefix: string, private definitionsName: string) {}
  private marker(kind: ManagerGroupKind): string {
    return '[SPS-SIM:Groups:' + sha256(this.webUrl.toLowerCase() + ':' + this.prefix + ':' + this.definitionsName).slice(0, 24) + ':' + kind + ']';
  }
  private principal(row: ManagerGroupRow): AccessPrincipal {
    if (!row || !integer(row.Id) || row.PrincipalType !== 8 || !row.Title || !row.LoginName || typeof row.Description !== 'string') {
      throw new Error('Unable to verify the selected native SharePoint group.');
    }
    return { id: row.Id, title: row.Title, loginName: row.LoginName, kind: 'group', webUrl: this.webUrl };
  }
  private async groups(): Promise<ManagerGroupRow[]> {
    const rows = await this.transport.collection<ManagerGroupRow>('/web/sitegroups?$select=Id,Title,LoginName,Description,PrincipalType');
    rows.forEach(row => this.principal(row)); return rows.sort((a, b) => a.Id - b.Id);
  }
  private async members(id: number): Promise<ManagerGroupMember[]> {
    const rows = await this.transport.collection<ManagerGroupMember>('/web/sitegroups/getbyid(' + id + ')/users?$select=Id,Title,LoginName,PrincipalType');
    if (rows.some(row => !integer(row.Id) || !row.Title || !row.LoginName || [1, 4].indexOf(row.PrincipalType) < 0)) {
      throw new Error('Unable to verify native group membership.');
    }
    return rows.sort((a, b) => a.Id - b.Id);
  }
  public async preview(mappings: { [kind: string]: number } = {}): Promise<ManagerGroupsReview> {
    this.approved = undefined;
    if (Object.keys(mappings).some(key => ['managers', 'reporters'].indexOf(key) < 0 || !integer(mappings[key]))) {
      throw new Error('Select a valid environment-local SharePoint group mapping.');
    }
    await this.transport.managePermissions('/web');
    const user = await this.transport.request<ManagerGroupMember>('/web/currentuser');
    if (!user || !integer(user.Id) || !user.LoginName || !user.Title || user.PrincipalType !== 1) {
      throw new Error('Unable to verify the initializing user.');
    }
    const administrator: AccessPrincipal = { id: user.Id, title: user.Title, loginName: user.LoginName, kind: 'user', webUrl: this.webUrl };
    const rows = await this.groups(); const groups: ManagerGroupChoice[] = []; const blockers: string[] = [];
    for (const kind of ['managers', 'reporters'] as ManagerGroupKind[]) {
      const name = this.prefix + (kind === 'managers' ? ' Managers' : ' Issue Reporters'); const marker = this.marker(kind);
      const owned = rows.filter(row => row.Description === marker);
      const named = rows.filter(row => row.Title.toLowerCase() === name.toLowerCase());
      const selected = mappings[kind] ? rows.filter(row => row.Id === mappings[kind])[0] : owned.length === 1 ? owned[0] : undefined;
      if (mappings[kind] && !selected || !mappings[kind] && (owned.length > 1 || !selected && named.length)) {
        blockers.push(name + ': explicitly select and review an existing group; unrelated same-name groups are never silently reused.');
      }
      groups.push({ kind, name, marker, group: selected, members: selected ? await this.members(selected.Id) : [], candidates: rows });
    }
    if (groups[0].group && groups[1].group && groups[0].group.Id === groups[1].group.Id) {
      blockers.push('Managers and issue reporters must use separate groups.');
    }
    const result: ManagerGroupsReview = { fingerprint: '', mappings: { ...mappings }, administrator, groups, blockers };
    result.fingerprint = sha256(JSON.stringify({ ...result, fingerprint: '' })); this.approved = result.fingerprint;
    return result;
  }
  public async apply(review: ManagerGroupsReview): Promise<ManagerGroupsResult> {
    if (!review || review.fingerprint !== this.approved || review.blockers.length ||
        sha256(JSON.stringify({ ...review, fingerprint: '' })) !== review.fingerprint) { throw new Error('Review automatic groups before initializing.'); }
    const fresh = await this.preview(review.mappings); this.approved = undefined;
    if (fresh.fingerprint !== review.fingerprint) { throw new Error('Groups, members or the initializing user changed. Review again before any writes.'); }
    const values: AccessPrincipal[] = [];
    for (const choice of fresh.groups) {
      await this.transport.managePermissions('/web');
      let group = choice.group;
      if (!group) {
        try {
          await this.transport.request('/web/sitegroups', 'POST', JSON.stringify({
            __metadata: { type: 'SP.Group' }, Title: choice.name, Description: choice.marker
          }));
        } catch (error) {
          console.error('[ManagerGroups] Group creation response failed; checking the exact managed identity.', error);
          const reconciled = (await this.groups()).filter(row => row.Title === choice.name && row.Description === choice.marker);
          if (reconciled.length !== 1) { throw error; }
        }
        const found = (await this.groups()).filter(row => row.Title === choice.name && row.Description === choice.marker);
        if (found.length !== 1) { throw new Error('The exact created group could not be verified: ' + choice.name); }
        group = found[0];
      }
      const before = await this.members(group.Id);
      const expected = choice.members.slice();
      if (!expected.some(member => member.Id === fresh.administrator.id)) {
        expected.push({ Id: fresh.administrator.id, Title: fresh.administrator.title, LoginName: fresh.administrator.loginName, PrincipalType: 1 });
      }
      if (before.some(member => !expected.some(value => value.Id === member.Id && value.LoginName === member.LoginName))) {
        throw new Error('Unreviewed members appeared in ' + group.Title + '; no group access is implicitly approved.');
      }
      if (!before.some(member => member.Id === fresh.administrator.id)) {
        await this.writeMember(this.principal(group), fresh.administrator, true);
      }
      const after = await this.members(group.Id);
      if (after.length !== expected.length || expected.some(member => !after.some(value => value.Id === member.Id && value.LoginName === member.LoginName))) {
        throw new Error('Preserved membership and initializing-user assignment could not be verified: ' + group.Title);
      }
      values.push(this.principal(group));
    }
    return { managers: values[0], reporters: values[1] };
  }
  public async group(kind: ManagerGroupKind, selected?: AccessPrincipal): Promise<{ principal: AccessPrincipal; members: ManagerGroupMember[] }> {
    const rows = await this.groups();
    const found = selected ? rows.filter(row => row.Id === selected.id && selected.kind === 'group' && selected.webUrl === this.webUrl &&
      row.LoginName === selected.loginName) : rows.filter(row => row.Description === this.marker(kind));
    if (!found.length && !selected) { return undefined; }
    if (found.length !== 1) { throw new Error('Review Initialize / Repair to select the correct managed group.'); }
    return { principal: this.principal(found[0]), members: await this.members(found[0].Id) };
  }
  public async search(query: string): Promise<AccessCandidate[]> { return (await this.access.search(query)).filter(value => value.kind === 'user'); }
  public async add(group: AccessPrincipal, candidate: AccessCandidate): Promise<void> {
    if (!candidate || candidate.kind !== 'user') { throw new Error('Select a verified user or directory security principal, not a nested SharePoint group.'); }
    const user = await this.access.resolve(candidate); await this.writeMember(group, user, true);
  }
  public async remove(group: AccessPrincipal, member: ManagerGroupMember): Promise<void> {
    await this.writeMember(group, { id: member.Id, title: member.Title, loginName: member.LoginName, kind: 'user', webUrl: this.webUrl }, false);
  }
  private async writeMember(group: AccessPrincipal, user: AccessPrincipal, add: boolean): Promise<void> {
    await this.transport.managePermissions('/web');
    if (!group || group.kind !== 'group' || group.webUrl !== this.webUrl || !integer(group.id) ||
        !user || user.kind !== 'user' || user.webUrl !== this.webUrl || !integer(user.id) || !user.loginName) {
      throw new Error('Invalid environment-local membership identity.');
    }
    const native = this.principal(await this.transport.request<ManagerGroupRow>('/web/sitegroups/getbyid(' + group.id + ')'));
    if (native.loginName !== group.loginName) { throw new Error('The group identity changed. Refresh before editing membership.'); }
    const before = await this.members(group.id); const existing = before.filter(value => value.Id === user.id)[0];
    if (add && existing || !add && (!existing || existing.LoginName !== user.loginName)) { throw new Error('Membership changed or is already in the requested state. Refresh the group.'); }
    const path = '/web/sitegroups/getbyid(' + group.id + ')/users';
    try {
      await this.transport.request(add ? path : path + '/removebyid(' + user.id + ')', 'POST',
        add ? JSON.stringify({ __metadata: { type: 'SP.User' }, LoginName: user.loginName }) : undefined);
    } catch (error) {
      console.error('[ManagerGroups] Membership response failed; verifying the requested change.', error);
      const afterFailure = await this.members(group.id);
      if (add ? !afterFailure.some(value => value.Id === user.id && value.LoginName === user.loginName) : afterFailure.some(value => value.Id === user.id)) {
        throw error;
      }
    }
    const after = await this.members(group.id);
    if (add ? !after.some(value => value.Id === user.id && value.LoginName === user.loginName) : after.some(value => value.Id === user.id)) {
      throw new Error('Native membership change could not be verified. Refresh before retrying.');
    }
  }
}

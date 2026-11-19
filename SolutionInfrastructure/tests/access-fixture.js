'use strict';
module.exports = function accessFixture(ManagerAccess, webUrl = 'https://farm.example/sites/test') {
  const clone = value => JSON.parse(JSON.stringify(value));
  const roles = [
    { Id: 105, Name: 'Controle total', RoleTypeKind: 5 }, { Id: 106, Name: 'Modifier', RoleTypeKind: 6 },
    { Id: 102, Name: 'Lecture', RoleTypeKind: 2 }, { Id: 101, Name: 'Acces limite', RoleTypeKind: 1 }
  ];
  roles.forEach(role => { role.BasePermissions = { Low: role.RoleTypeKind === 5 ? '4294967295' : role.RoleTypeKind === 6 ? '2055' : '1', High: '0' }; });
  const principal = (id, name, type) => ({ Id: id, LoginName: name, Title: name, PrincipalType: type });
  const people = [principal(1, 'administrator', 1), principal(2, 'Solution Operators', 8), principal(3, 'i:0#.w|domain\\reader', 1),
    principal(4, 'c:0+.w|directory-group', 4), principal(99, 'Site Members', 8)];
  const fixture = { writes: [], reads: [], denied: [], fail: undefined, people, roles, scopes: {}, lists: [], webUrl };
  const id = index => '10000000-0000-0000-0000-' + String(index).padStart(12, '0');
  const titles = ['SIMSolutions', 'SIMDefinitions', 'SIMRuns', 'SIMDocuments'];
  titles.forEach((title, index) => {
    fixture.lists.push({ Id: id(index + 1), Title: title, Description: '[SPS-SIM:1:SIM] owned',
      BaseTemplate: index % 2 ? 101 : 100, HasUniqueRoleAssignments: true });
    fixture.scopes[id(index + 1)] = { unique: true, grants: { 1: [105], 99: [106] }, children: title === 'SIMDocuments' ? [] : [41], nav: true };
  });
  fixture.page = { webUrl, listId: id(10), itemId: 17, url: new URL(webUrl).pathname + '/SitePages/Manager.aspx' };
  fixture.scopes[id(10) + ':17'] = { unique: false, grants: { 99: [106] }, children: [] };
  fixture.selected = [{ id: 2, loginName: people[1].LoginName, title: people[1].Title, kind: 'group', webUrl }];
  const resolve = path => {
    const match = /\/web\/lists\(guid'([^']+)'\)(?:\/items\((\d+)\))?/.exec(path);
    if (!match) { throw new Error('Unexpected access fixture path: ' + path); }
    return { scope: fixture.scopes[match[1] + (match[2] ? ':' + match[2] : '')], match };
  };
  const assignments = scope => Object.keys(scope.grants).map(key => ({
    PrincipalId: Number(key), Member: { Title: people.filter(p => p.Id === Number(key))[0].Title },
    RoleDefinitionBindings: { results: scope.grants[key].map(role => roles.filter(value => value.Id === role)[0]) }
  }));
  const transport = {
    validateRole: () => {},
    manageLists: async () => { if (fixture.denied.includes('/web/manageLists')) { throw new Error('Manage Lists denied'); } },
    managePermissions: async path => { if (fixture.denied.includes(path)) { throw new Error('Manage Permissions denied: ' + path); } },
    collection: async path => {
      fixture.reads.push(path);
      if (path.startsWith('/web/roledefinitions?')) { return clone(roles); }
      if (path.startsWith('/web/lists?')) {
        return clone(fixture.lists.map(list => Object.assign({}, list, { HasUniqueRoleAssignments: fixture.scopes[list.Id].unique })));
      }
      const { scope } = resolve(path);
      if (!scope) { throw new Error('Unknown scope: ' + path); }
      if (path.endsWith('/fields')) {
        return ['SolutionId', 'DocumentId', 'ContentId', 'Sha256', 'OriginalName', 'ReporterPublication'].map(name =>
          ({ InternalName: name, EntityPropertyName: name, TypeAsString: name === 'ReporterPublication' ? 'Note' : 'Text', ReadOnlyField: false }));
      }
      if (path.includes('/roleassignments?')) { return clone(assignments(scope)); }
      if (path.includes('/items?')) { return scope.children.map(child => ({ Id: child, HasUniqueRoleAssignments: true })); }
      throw new Error('Unexpected access fixture collection: ' + path);
    },
    request: async (path, method = 'GET', body) => {
      if (method === 'GET') { fixture.reads.push(path); } else {
        fixture.writes.push({ path, method, body: body && JSON.parse(body) });
        if (fixture.fail) { fixture.fail(path, method, body); }
      }
      if (path === '/web/currentuser') { return clone(people[0]); }
      if (path.startsWith('/web/sitegroups?')) { return { results: clone(people.filter(p => p.PrincipalType === 8)) }; }
      if (path.startsWith('/web/siteusers?')) { return { results: clone(people.filter(p => p.PrincipalType === 1 || p.PrincipalType === 4)) }; }
      if (path.includes('clientPeoplePickerSearchUser')) { return { ClientPeoplePickerSearchUser: JSON.stringify([
        { Key: people[2].LoginName, DisplayText: people[2].Title, EntityType: 'User', IsResolved: true },
        { Key: people[3].LoginName, DisplayText: people[3].Title, EntityType: 'SecGroup', IsResolved: true }
      ]) }; }
      if (path === '/web/ensureuser') { return clone(people.filter(p => p.LoginName === JSON.parse(body).logonName)[0]); }
      const member = /\/web\/site(users|groups)\/getbyid\((\d+)\)/.exec(path);
      if (member) { return clone(people.filter(p => p.Id === Number(member[2]))[0]); }
      if (path.includes('/resetroleinheritance')) {
        const match = /\/items\((\d+)\)\/resetroleinheritance/.exec(path);
        const parent = resolve(path.replace(/\/items\(\d+\)\/resetroleinheritance$/, '')).scope;
        parent.children = parent.children.filter(child => child !== Number(match[1])); return;
      }
      const { scope, match } = resolve(path);
      if (!scope) { throw new Error('Unknown scope: ' + path); }
      if (path.includes('/breakroleinheritance')) {
        if (!scope.unique) { scope.unique = true; scope.grants = { 1: [105] }; }
        return;
      }
      const add = /addroleassignment\(principalid=(\d+),roledefid=(\d+)\)/.exec(path);
      if (add) {
        const memberId = add[1], role = Number(add[2]);
        if ((scope.grants[memberId] || []).includes(role)) { throw new Error('Duplicate role grant'); }
        scope.grants[memberId] = (scope.grants[memberId] || []).concat([role]); return;
      }
      const remove = /removeroleassignment\(principalid=(\d+),roledefid=(\d+)\)/.exec(path);
      if (remove) {
        scope.grants[remove[1]] = scope.grants[remove[1]].filter(role => role !== Number(remove[2]));
        if (!scope.grants[remove[1]].length) { delete scope.grants[remove[1]]; } return;
      }
      const drop = /getbyprincipalid\((\d+)\)/.exec(path);
      if (drop && method === 'DELETE') {
        if (scope.children.length && scope.grants[drop[1]].includes(101)) { throw new Error('Limited Access still required by children'); }
        delete scope.grants[drop[1]]; return;
      }
      if (method === 'MERGE') { scope.nav = JSON.parse(body).OnQuickLaunch; return; }
      if (path.includes('FileRef')) { return { Id: Number(match[2]), FileRef: fixture.page.url, FileSystemObjectType: 0, HasUniqueRoleAssignments: scope.unique }; }
      if (path.includes('HasUniqueRoleAssignments')) { return { HasUniqueRoleAssignments: scope.unique }; }
      throw new Error('Unexpected access fixture request: ' + path);
    }
  };
  fixture.transport = transport;
  fixture.access = new ManagerAccess(transport, webUrl, 'SIM', 'SIMDefinitions');
  return fixture;
};

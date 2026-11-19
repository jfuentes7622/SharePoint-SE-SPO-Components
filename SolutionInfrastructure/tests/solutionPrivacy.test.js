'use strict';

module.exports = function ({ test, load, assert, solution }) {
  const clone = value => value === undefined ? undefined : JSON.parse(JSON.stringify(value));
  const listPath = "/web/lists(guid'11111111-2222-3333-4444-555555555555')";
  const itemPath = listPath + '/items(7)';
  const folderUrl = '/sites/test/Private/Case One';
  const principal = { Id: 20, Title: 'Explicit Owner', PrincipalType: 1 };
  function fixture(folder = false) {
    const definition = solution(); definition.pages = []; definition.resources = definition.resources.slice(0, 1);
    const resource = definition.resources[0];
    delete definition.security; delete resource.itemPrivacy;
    resource.kind = folder ? 'library' : 'list';
    const state = { writes: [], reads: [], privacy: { ReadSecurity: 1, WriteSecurity: 1, BaseType: 0 },
      exists: false, unique: false, acl: [], descendants: [], claim: undefined, ancestorAccess: false,
      rootAcl: [{ principalId: 1, title: 'Administrator', roleIds: [901] }, { principalId: 101, title: 'Reviewers', roleIds: [902] }] };
    const roles = [
      { Id: 900, Name: 'Limited Access', RoleTypeKind: 1, Description: '', BasePermissions: { Low: '134287360', High: '48' } },
      { Id: 901, Name: 'Full Control', RoleTypeKind: 5, Description: '', BasePermissions: { Low: '4294967295', High: '2147483647' } },
      { Id: 902, Name: 'Read', RoleTypeKind: 2, Description: '', BasePermissions: { Low: '138612833', High: '432' } },
      { Id: 903, Name: 'Contribute', RoleTypeKind: 3, Description: '', BasePermissions: { Low: '1011028719', High: '432' } }
    ];
    let group;
    if (folder) {
      definition.security = { groups: [{ id: 'reviewers', name: 'Reviewers', description: '' }],
        profiles: [], defaultProfileId: '', overrides: [], folders: [{ id: 'case-one', resourceId: resource.id,
          name: 'Case One', ownerPermission: 'Contribute', reviewerGroupIds: ['reviewers'], reviewerPermission: 'Read' }] };
      group = { Id: 101, Title: load('solutionSecurity').securityGroupName(definition, definition.security.groups[0]),
        Description: '[SPS-SIM-SECURITY:1:' + definition.id + ':reviewers]', PrincipalType: 8 };
    }
    const target = { kind: 'resource', objectId: resource.id, title: 'Private', path: listPath };
    const transport = {
      manageLists: async () => { throw new Error('No infrastructure mutations'); },
      managePermissions: async () => {}, validateRole: () => {},
      collection: async path => {
        state.reads.push(path);
        if (path.startsWith('/web/siteusers?')) { return [clone(principal)]; }
        if (path.startsWith('/web/sitegroups?')) { return group ? [clone(group)] : []; }
        if (path === '/web/roledefinitions') { return clone(roles); }
        if ([itemPath, listPath].some(scope => path === scope + '/roleassignments?$expand=Member,RoleDefinitionBindings')) {
          return (path.startsWith(itemPath) ? state.acl : state.rootAcl).map(row => ({ PrincipalId: row.principalId, Member: { Title: row.title },
            RoleDefinitionBindings: { results: row.roleIds.map(Id => ({ Id })) } }));
        }
        if (path === listPath + '/items?$select=Id,HasUniqueRoleAssignments&$top=200') {
          return state.exists ? [{ Id: 7, HasUniqueRoleAssignments: state.unique }].concat(clone(state.descendants)) : [];
        }
        if (path.startsWith(listPath + '/items?')) { return clone(state.descendants); }
        throw new Error('Unexpected privacy collection ' + path);
      },
      request: async (path, method, body) => {
        if (!method) {
          state.reads.push(path);
          if (path === '/web/currentuser') { return { Id: 1, Title: 'Administrator', PrincipalType: 1 }; }
          if (path === '/web/sitegroups/getbyid(101)') { return clone(group); }
          if (path.startsWith('/web/roledefinitions/getbyid(')) {
            return clone(roles.find(row => path === '/web/roledefinitions/getbyid(' + row.Id + ')'));
          }
          if (path === listPath + '?$select=ReadSecurity,WriteSecurity,BaseType') { return clone(state.privacy); }
          if (path === listPath + '?$select=HasUniqueRoleAssignments') { return { HasUniqueRoleAssignments: true }; }
          if (path === listPath + '?$select=RootFolder/ServerRelativeUrl,BaseType&$expand=RootFolder') {
            return { BaseType: 1, RootFolder: { ServerRelativeUrl: '/sites/test/Private' } };
          }
          if (path.startsWith("/web/getfolderbyserverrelativeurl('" + folderUrl + "')?")) {
            if (!state.exists) { const error = new Error('Missing'); error.statusCode = 404; throw error; }
            return { ServerRelativeUrl: folderUrl, ListItemAllFields: { Id: 7, HasUniqueRoleAssignments: state.unique } };
          }
          throw new Error('Unexpected privacy read ' + path);
        }
        state.writes.push({ path, method, body });
        if (path === listPath && method === 'MERGE') {
          const value = JSON.parse(body);
          state.privacy.ReadSecurity = value.ReadSecurity; state.privacy.WriteSecurity = value.WriteSecurity;
        } else if (path === "/web/getfolderbyserverrelativeurl('/sites/test/Private')/folders/add(url='Case One')") {
          state.exists = true; state.acl = [{ principalId: 99, title: 'Inherited Readers', roleIds: [902] }];
        } else if (path === itemPath + '/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)') {
          assert.strictEqual(state.descendants.length, 0);
          state.unique = true; state.acl = [{ principalId: 1, title: 'Administrator', roleIds: [901] }];
        } else {
          const grant = path.match(/\/roleassignments\/addroleassignment\(principalid=(\d+),roledefid=(\d+)\)$/);
          assert(grant, 'Unexpected privacy write ' + path);
          assert.strictEqual(state.unique, true);
          assert(!state.acl.some(row => row.principalId === 99), 'Inherited broad access must be removed before any private grant');
          const id = Number(grant[1]); const role = Number(grant[2]);
          let entry = state.acl.find(row => row.principalId === id);
          if (!entry) { entry = { principalId: id, title: 'Principal ' + id, roleIds: [] }; state.acl.push(entry); }
          entry.roleIds.push(role);
          if (state.ancestorAccess && !state.rootAcl.some(row => row.principalId === id)) {
            state.rootAcl.push({ principalId: id, title: 'Principal ' + id, roleIds: [900] });
          }
        }
      }
    };
    const service = new (load('SolutionSecurityStore').SolutionSecurityStore)(transport, 'https://farm.example/sites/test',
      async () => clone(target), 'selected-target', {
        read: async url => { assert.strictEqual(url, folderUrl); return clone(state.claim); },
        write: async claim => {
          if (state.claim) { const reserved = clone(claim); delete reserved.nativePath; assert.deepStrictEqual(reserved, state.claim); }
          state.claim = clone(claim);
        }
      });
    return { definition, resource, state, service };
  }
  async function review(f, owners = {}) {
    return f.service.review(f.definition, [], {}, owners);
  }
  async function apply(f, result) {
    assert.deepStrictEqual(result.blockers, [], result.blockers.join('\n'));
    await f.service.apply(result, f.definition, [], async () => {});
  }
  test('unset privacy is backward compatible and makes no native privacy reads or writes', async () => {
    const f = fixture(); await apply(f, await review(f));
    assert.deepStrictEqual(f.state.writes, []); assert.deepStrictEqual(f.state.reads, []);
  });
  test('privacy-only definitions review read-only and apply own/none without profiles or security definition', async () => {
    const f = fixture(); f.resource.itemPrivacy = { read: 'own', write: 'none' };
    assert.strictEqual(load('solutionSecurity').requiresSolutionSecurity(f.definition), true);
    const result = await review(f); assert.strictEqual(result.itemPrivacy.length, 1);
    assert.deepStrictEqual(f.state.writes, []);
    assert(result.warnings.some(warning => /Created By.*Manage Lists.*Author/.test(warning)));
    await apply(f, result);
    assert.strictEqual(f.state.privacy.ReadSecurity, 2); assert.strictEqual(f.state.privacy.WriteSecurity, 4);
    assert.strictEqual(f.state.writes.length, 1); assert.strictEqual(f.state.writes[0].method, 'MERGE');
  });
  test('privacy binds review to native read/write state and refuses stale policy before writes', async () => {
    const f = fixture(); f.resource.itemPrivacy = { read: 'own', write: 'own' };
    const result = await review(f); f.state.privacy.WriteSecurity = 4;
    await assert.rejects(() => apply(f, result), /changed after review/);
    assert.deepStrictEqual(f.state.writes, []);
  });
  test('library policies and unsafe private folder paths are rejected rather than silently ignored', async () => {
    const f = fixture(true); f.resource.itemPrivacy = { read: 'own', write: 'none' };
    assert.throws(() => load('engine').validateResource(f.resource), /privacy.*list/i);
    assert((await review(f, { 'case-one': 20 })).blockers.some(value => /privacy.*list/i.test(value)));
    delete f.resource.itemPrivacy;
    for (const name of ['../escape', '%2e%2e', '.', '..', 'a\\b', 'a/b', 'Case.']) {
      f.definition.security.folders[0].name = name;
      assert.throws(() => load('solutionSecurity').validateSolutionSecurity(f.definition), /safe single folder segment/);
    }
  });
  test('private folders require explicit owners and reject existing unowned paths before any writes', async () => {
    const f = fixture(true);
    assert((await review(f)).blockers.some(value => /explicit destination-local owner/.test(value)));
    f.state.exists = true;
    assert((await review(f, { 'case-one': 20 })).blockers.some(value => /never adopted/.test(value)));
    assert.deepStrictEqual(f.state.writes, []);
  });
  test('explicit owner/reviewer folder creation isolates empty admin-only ACL before exact grants and persists local claim', async () => {
    const f = fixture(true); const result = await review(f, { 'case-one': 20 });
    assert.deepStrictEqual(f.state.writes, []); assert.strictEqual(f.state.claim, undefined);
    await apply(f, result);
    assert.deepStrictEqual(f.state.acl.map(row => [row.principalId, row.roleIds]).sort((a, b) => a[0] - b[0]),
      [[1, [901]], [20, [903]], [101, [902]]]);
    assert.strictEqual(f.state.claim.owner.Id, 20); assert.strictEqual(f.state.claim.folderId, 'case-one');
    assert(!JSON.stringify(f.definition.security).includes('Explicit Owner'));
    const reloaded = await review(f);
    assert.strictEqual(reloaded.folders[0].owner.Id, 20);
    assert.deepStrictEqual(reloaded.blockers, []);
    f.state.acl.push({ principalId: 99, title: 'Broad Readers', roleIds: [902] });
    assert((await review(f)).blockers.some(value => /ACL differs/.test(value)));
  });
  test('folder owner changes, collisions and unique child scopes cannot be silently certified or overwritten', async () => {
    const f = fixture(true); await apply(f, await review(f, { 'case-one': 20 }));
    f.state.claim.solutionId = 'another-solution';
    assert((await review(f)).blockers.some(value => /ownership collision/.test(value)));
    f.state.claim.solutionId = f.definition.id;
    f.state.claim.owner.Title = 'Changed Identity';
    assert((await review(f)).blockers.some(value => /identity drift/.test(value)));
    f.state.claim.owner = clone(principal);
    f.state.descendants = [{ Id: 8, FileRef: folderUrl + '/Secret.docx', HasUniqueRoleAssignments: true }];
    assert((await review(f)).blockers.some(value => /unique descendant/.test(value)));
  });
  test('privacy survives resource copy and export without destination identities', () => {
    const f = fixture(); const engine = load('engine');
    f.resource.itemPrivacy = { read: 'own', write: 'none' };
    assert.deepStrictEqual(engine.resourceExportDefinition(f.definition, f.resource).itemPrivacy, f.resource.itemPrivacy);
    assert.deepStrictEqual(engine.copyResourceDefinition(f.definition, f.resource, 'Private Copy', 'Lists/PrivateCopy').itemPrivacy, f.resource.itemPrivacy);
  });
  function analysis(f, result) {
    const api = load('solutionAnalysis');
    const target = { id: 'target-one', url: 'https://farm.example/sites/test', environment: 'Test', active: true,
      siteId: 'site-one', webId: 'web-one', mappingRevision: 'one',
      bindings: [{ resourceId: f.resource.id, listId: '11111111-2222-3333-4444-555555555555',
        url: '/sites/test/Private', fields: {}, views: {} }], pages: [], groupMappings: { reviewers: 101 } };
    const observedAt = '2026-11-17T22:00:00.000Z';
    const evidence = { solutionId: f.definition.id, targetId: target.id, key: api.solutionAnalysisKey(f.definition, target),
      observedAt, resources: [], pages: [], claims: [], dependencies: [], errors: [], exclusions: [],
      security: { review: result, principalKinds: { '1': 'administrator', '101': 'group', '20': 'user' },
        retainedAdministratorIds: [1], descendantsComplete: !result.blockers.length } };
    return api.analyzeSolution(f.definition, [target], [evidence], { now: observedAt, maxAgeMs: 60000 }).targets[0].findings;
  }
  test('Analyze compares list item policies and keeps missing policy evidence Not Verified', async () => {
    const f = fixture(); f.resource.itemPrivacy = { read: 'own', write: 'none' };
    let result = await review(f);
    assert.strictEqual(analysis(f, result).find(row => row.ruleId === 'security.itemPrivacy').outcome, 'nonconforming');
    await apply(f, result); result = await review(f);
    assert.strictEqual(analysis(f, result).find(row => row.ruleId === 'security.itemPrivacy').outcome, 'conforming');
    delete result.itemPrivacy[0].current;
    assert.strictEqual(analysis(f, result).find(row => row.ruleId === 'security.itemPrivacy').outcome, 'not verified');
  });
  test('Analyze binds private-folder ownership and exact ACL evidence to the selected physical target', async () => {
    const f = fixture(true); await apply(f, await review(f, { 'case-one': 20 }));
    let result = await review(f);
    const finding = value => analysis(f, value).find(row => row.ruleId === 'security.privateFolder.case-one');
    assert.strictEqual(finding(result).outcome, 'conforming');
    result.folders[0].current.push({ principalId: 99, title: 'Broad Readers', roleIds: [902] });
    assert.strictEqual(finding(result).outcome, 'nonconforming');
    result = await review(f); result.webUrl = 'https://farm.example/sites/another';
    assert.strictEqual(finding(result).outcome, 'not verified');
    result = await review(f); result.folders = [];
    assert.strictEqual(finding(result).outcome, 'not verified');
  });
  test('reviewed private children and native Limited Access traversal do not become false broad ancestor grants', async () => {
    const f = fixture(true); f.state.ancestorAccess = true;
    f.definition.security.profiles = [{ id: 'library', name: 'Library', mode: 'lockdown', grants: [{ groupId: 'reviewers', permission: 'Read' }] }];
    f.definition.security.defaultProfileId = 'library';
    await apply(f, await review(f, { 'case-one': 20 }));
    assert(f.state.rootAcl.some(row => row.principalId === 20 && row.roleIds.length === 1 && row.roleIds[0] === 900));
    const result = await review(f);
    assert.deepStrictEqual(result.blockers, []);
    assert.strictEqual(analysis(f, result).find(row => row.ruleId === 'security.groups').outcome, 'conforming');
    await apply(f, result);
    assert(f.state.rootAcl.some(row => row.principalId === 20 && row.roleIds[0] === 900));
  });
};

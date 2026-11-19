'use strict';

module.exports = function ({ test, load, assert, solution, dialogHarness, htmlOf }) {
  const portable = () => load('solutionSecurity');
  const securityApi = () => load('SolutionSecurityStore');
  const clone = value => JSON.parse(JSON.stringify(value));
  const resourcePath = "/web/lists(guid'11111111-2222-3333-4444-555555555555')";
  const pagePath = "/web/lists(guid'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee')/items(7)";
  function fixture(mode = 'lockdown') {
    const definition = solution();
    definition.resources = definition.resources.slice(0, 1);
    definition.pages = [{ id: 'page-one', title: 'Registered Page', serverRelativeUrl: '/sites/test/SitePages/Registered.aspx',
      componentIds: [], canvas: '', sourceWeb: '' }];
    definition.security = {
      groups: [{ id: 'end-users', name: 'End Users', description: 'Destination-local membership' }],
      profiles: [{ id: 'default', name: 'Default', mode, grants: [{ groupId: 'end-users', permission: 'Read' }] }],
      defaultProfileId: 'default', overrides: []
    };
    const groupName = portable().securityGroupName(definition, definition.security.groups[0]);
    const nativeGroup = { Id: 101, Title: groupName, PrincipalType: 8,
      Description: '[SPS-SIM-SECURITY:1:' + definition.id + ':end-users]', members: [12, 13], owner: 14 };
    const state = {
      groups: [nativeGroup],
      roles: [
        { Id: 901, Name: 'Controle total', RoleTypeKind: 5, Description: '', BasePermissions: { Low: '4294967295', High: '2147483647' } },
        { Id: 902, Name: 'Lecture', RoleTypeKind: 2, Description: '', BasePermissions: { Low: '138612833', High: '432' } },
        { Id: 903, Name: 'Contribution', RoleTypeKind: 3, Description: '', BasePermissions: { Low: '1011028719', High: '432' } }
      ],
      scopes: {
        [resourcePath]: { unique: false, children: [44], assignments: [{ principalId: 90, title: 'Environment Readers', roleIds: [999] }] },
        [pagePath]: { unique: true, children: [], assignments: [{ principalId: 91, title: 'Page Readers', roleIds: [902] }] }
      },
      denied: '', writes: [], calls: [], missing: false, lost: undefined, userId: 1, nextGroupId: 102
    };
    const target = (kind, objectId) => ({ kind, objectId, title: kind === 'page' ? 'Registered Page' : 'Requests',
      path: kind === 'page' ? pagePath : state.missing ? '' : resourcePath, ...(kind === 'resource' && state.missing ? { missing: true } : {}) });
    const transport = {
      managePermissions: async path => {
        state.calls.push({ path, permission: true });
        if (state.denied === path) { throw new Error('Manage Permissions required for ' + path); }
      },
      manageLists: async () => { throw new Error('Security must not create lists'); },
      validateRole: () => {},
      collection: async path => {
        state.calls.push({ path });
        if (path.startsWith('/web/sitegroups?')) { return clone(state.groups); }
        if (path === '/web/roledefinitions') { return clone(state.roles); }
        const scopePath = Object.keys(state.scopes).find(value => path.startsWith(value + '/'));
        const scope = state.scopes[scopePath];
        if (scope && path.includes('/roleassignments?')) {
          return scope.assignments.map(row => ({ PrincipalId: row.principalId, Member: { Title: row.title },
            RoleDefinitionBindings: { results: row.roleIds.map(Id => ({ Id })) } }));
        }
        if (scope && path.includes('/items?')) { return scope.children.map(Id => ({ Id, HasUniqueRoleAssignments: true })); }
        throw new Error('Unexpected security collection ' + path);
      },
      request: async (path, method, body) => {
        state.calls.push({ path, method, body });
        if (!method) {
          if (path === '/web/currentuser') { return { Id: state.userId, Title: 'Applying Administrator', PrincipalType: 1 }; }
          if (path.startsWith('/web/sitegroups/getbyid(')) {
            return clone(state.groups.find(row => row.Id === Number(path.match(/getbyid\((\d+)\)/)[1])));
          }
          if (path.startsWith('/web/roledefinitions/getbyid(')) {
            return clone(state.roles.find(row => row.Id === Number(path.match(/getbyid\((\d+)\)/)[1])));
          }
          const scopePath = Object.keys(state.scopes).find(value => path === value + '?$select=HasUniqueRoleAssignments');
          if (scopePath) { return { HasUniqueRoleAssignments: state.scopes[scopePath].unique }; }
          throw new Error('Unexpected security read ' + path);
        }
        assert.strictEqual(method, 'POST');
        state.writes.push({ path, body });
        if (path === '/web/sitegroups') {
          const input = JSON.parse(body);
          assert.deepStrictEqual(Object.keys(input).sort(), ['Description', 'Title', '__metadata']);
          state.groups.push({ Id: state.nextGroupId++, Title: input.Title, Description: input.Description, PrincipalType: 8, members: [], owner: state.userId });
        } else if (path === '/web/roledefinitions') {
          const input = JSON.parse(body);
          state.roles.push({ Id: 904, Name: input.Name, Description: input.Description, RoleTypeKind: 0,
            BasePermissions: { Low: input.BasePermissions.Low, High: input.BasePermissions.High } });
        } else {
          const scopePath = Object.keys(state.scopes).find(value => path.startsWith(value + '/'));
          const scope = state.scopes[scopePath];
          if (!scope) { throw new Error('Write outside owned resource/page scope: ' + path); }
          if (path.includes('/breakroleinheritance(')) {
            assert(path.endsWith('copyRoleAssignments=true,clearSubscopes=false)')); scope.unique = true;
          } else {
            const match = path.match(/\/roleassignments\/(add|remove)roleassignment\(principalid=(\d+),roledefid=(\d+)\)$/);
            if (!match) { throw new Error('Unexpected security write ' + path); }
            const principalId = Number(match[2]); const roleId = Number(match[3]);
            let row = scope.assignments.find(value => value.principalId === principalId);
            if (match[1] === 'add') {
              if (!row) { row = { principalId, title: 'Principal ' + principalId, roleIds: [] }; scope.assignments.push(row); }
              if (!row.roleIds.includes(roleId)) { row.roleIds.push(roleId); }
            } else if (row) {
              row.roleIds = row.roleIds.filter(id => id !== roleId);
              scope.assignments = scope.assignments.filter(value => value.roleIds.length);
            }
          }
        }
        if (state.lost && state.lost(path)) { throw new Error('Response lost after native write'); }
        return undefined;
      }
    };
    const service = new (securityApi().SolutionSecurityStore)(transport, 'https://farm.example/sites/test',
      async (value, kind, objectId, bindings, allowMissing) => {
        assert.strictEqual(value.id, definition.id);
        if (!allowMissing && state.missing && kind === 'resource') { throw new Error('Resource not provisioned'); }
        return target(kind, objectId);
      });
    return { definition, state, transport, service };
  }
  async function reviewed(f) {
    const review = await f.service.review(f.definition, []);
    assert.strictEqual(review.blockers.length, 0, review.blockers.join('\n')); return review;
  }
  async function blocked(action, pattern) {
    let error;
    try { await action(); } catch (failure) { error = failure; }
    assert(error, 'Expected explicit security failure'); assert(pattern.test(error.message), error.message); return error;
  }
  const acl = rows => rows.map(row => ({ principalId: row.principalId, roleIds: row.roleIds.slice().sort() })).sort((a, b) => a.principalId - b.principalId);
  test('managed grants replaces outdated defined-group roles but preserves unrelated principals, group membership and page scopes', async () => {
    const f = fixture('managed');
    for (const scope of Object.keys(f.state.scopes)) {
      f.state.scopes[scope].assignments.push({ principalId: 101, title: 'End Users', roleIds: [903] });
    }
    const groups = clone(f.state.groups);
    const review = await reviewed(f);
    const differences = securityApi().solutionSecurityDifferences(review);
    assert(differences.some(row => row.principal === 'Environment Readers' && row.action === 'Preserve'));
    assert.strictEqual(differences.filter(row => row.action === 'Update').length, 2);
    assert(securityApi().solutionSecurityNeedsApply(review));
    await f.service.apply(review, f.definition, [], async () => {});
    assert.deepStrictEqual(f.state.groups, groups);
    assert.deepStrictEqual(f.state.scopes[resourcePath].assignments.find(row => row.principalId === 90).roleIds, [999]);
    assert.deepStrictEqual(f.state.scopes[pagePath].assignments.find(row => row.principalId === 91).roleIds, [902]);
    for (const scope of Object.keys(f.state.scopes)) {
      assert.deepStrictEqual(f.state.scopes[scope].assignments.find(row => row.principalId === 101).roleIds, [902]);
    }
    const next = await reviewed(f);
    assert(!securityApi().solutionSecurityNeedsApply(next));
    assert(securityApi().solutionSecurityDifferences(next).every(row => ['Unchanged', 'Preserve'].includes(row.action)));
    assert(f.state.writes.filter(write => write.path.includes('removeroleassignment')).every(write => write.path.includes('principalid=101,')));
  });
  test('managed-grants drift is repaired on a separately reviewed reapplication without touching unmanaged grants', async () => {
    const f = fixture('managed');
    await f.service.apply(await reviewed(f), f.definition, [], async () => {});
    f.state.scopes[resourcePath].assignments.find(row => row.principalId === 101).roleIds = [903, 902];
    const review = await reviewed(f);
    assert(securityApi().solutionSecurityDifferences(review).some(row => row.action === 'Update'));
    await f.service.apply(review, f.definition, [], async () => {});
    assert.deepStrictEqual(f.state.scopes[resourcePath].assignments.find(row => row.principalId === 101).roleIds, [902]);
    assert(f.state.scopes[resourcePath].assignments.some(row => row.principalId === 90));
  });

  test('portable security rejects membership, owner and destination IDs at every nested level', () => {
    const f = fixture();
    const additions = [
      security => { security.members = []; }, security => { security.groups[0].members = [7]; },
      security => { security.groups[0].owner = 1; }, security => { security.groups[0].nativeId = 101; },
      security => { security.profiles[0].roleId = 901; }, security => { security.profiles[0].grants[0].principalId = 101; },
      security => { security.overrides = [{ kind: 'page', objectId: 'page-one', profileId: 'default', listId: 'native' }]; }
    ];
    for (const add of additions) {
      const definition = clone(f.definition); add(definition.security);
      assert.throws(() => portable().validateSolutionSecurity(definition), /unsupported fields/);
    }
  });
  test('portable security rejects invalid references, duplicate grants and unregistered pages', () => {
    const f = fixture();
    for (const edit of [
      value => { value.profiles[0].grants[0].permission = 'Design'; },
      value => { value.profiles[0].grants[0].groupId = 'missing'; },
      value => { value.profiles[0].grants.push(clone(value.profiles[0].grants[0])); },
      value => { value.overrides.push({ kind: 'page', objectId: 'unregistered', profileId: 'default' }); },
      value => { value.groups[0].name = 'Bad/Group'; }
    ]) {
      const definition = clone(f.definition); edit(definition.security);
      assert.throws(() => portable().validateSolutionSecurity(definition));
    }
  });
  test('undefined security remains backward compatible and performs no native reads or writes', async () => {
    const f = fixture(); delete f.definition.security;
    portable().validateSolutionSecurity(f.definition);
    const review = await reviewed(f);
    await f.service.apply(review, f.definition, [], async () => {});
    assert.strictEqual(f.state.calls.length, 0); assert.strictEqual(f.state.writes.length, 0);
  });
  test('security review is read-only and expands default onto resources and registered individual pages', async () => {
    const f = fixture(); const review = await reviewed(f);
    assert.strictEqual(review.scopes.length, 2);
    assert.deepStrictEqual(review.scopes.map(scope => scope.target.path), [resourcePath, pagePath]);
    assert.strictEqual(f.state.writes.length, 0);
    assert(!f.state.calls.some(call => call.path.includes('ensureuser')));
    assert(review.groups[0].membershipUrl.endsWith('/_layouts/15/people.aspx?MembershipGroupId=101'));
    assert(review.warnings.some(warning => /unique child/.test(warning)));
  });
  test('name collisions require explicit destination-local group mapping; exact markers reuse without member changes', async () => {
    const f = fixture(); f.state.groups[0].Description = 'Environment administrators own this group';
    const blockedReview = await f.service.review(f.definition, []);
    assert(blockedReview.blockers.some(value => /mapping required/.test(value)));
    assert.strictEqual(f.state.writes.length, 0);
    const review = await f.service.review(f.definition, [], { 'end-users': 101 });
    assert.strictEqual(review.blockers.length, 0);
    const members = clone(f.state.groups[0]);
    await f.service.apply(review, f.definition, [], async () => {});
    assert.deepStrictEqual(f.state.groups[0], members);
    assert(!JSON.stringify(f.definition.security).includes('101'));
  });
  test('managed group names always prefix the abbreviation without changing logical references or resource naming', async () => {
    const f = fixture(); f.definition.naming = 'suffix'; f.state.groups = [];
    const before = JSON.stringify(f.definition);
    const review = await reviewed(f);
    assert.strictEqual(review.groups[0].name, f.definition.abbreviation + ' End Users');
    await f.service.apply(review, f.definition, [], async () => {});
    assert.strictEqual(f.state.groups[0].Title, f.definition.abbreviation + ' End Users');
    assert.strictEqual(f.service.lastResult.groups['end-users'], 102);
    assert.strictEqual(JSON.stringify(f.definition), before);
  });
  test('different solutions with the same logical group name create distinct abbreviation-scoped native groups', async () => {
    const first = fixture(); first.state.groups = [];
    await first.service.apply(await reviewed(first), first.definition, [], async () => {});
    const second = fixture(); second.definition.id = 'second-solution'; second.definition.abbreviation = 'OTHER';
    second.state.groups = clone(first.state.groups); second.state.nextGroupId = 103;
    const review = await reviewed(second);
    assert.strictEqual(review.groups[0].create, true);
    await second.service.apply(review, second.definition, [], async () => {});
    assert.deepStrictEqual(second.state.groups.map(group => group.Title),
      [first.definition.abbreviation + ' End Users', 'OTHER End Users']);
    assert.strictEqual(second.service.lastResult.groups['end-users'], 103);
  });
  test('exact ownership markers reuse legacy or renamed groups without renaming or adopting a desired-name collision', async () => {
    for (const legacyName of ['End Users', 'End Users SOL', 'Administrator Renamed Group']) {
      const f = fixture(); f.definition.naming = 'suffix';
      const desiredName = portable().securityGroupName(f.definition, f.definition.security.groups[0]);
      f.state.groups[0].Title = legacyName;
      f.state.groups.push({ Id: 105, Title: desiredName, Description: 'Unrelated group', PrincipalType: 8, members: [88], owner: 89 });
      const before = clone(f.state.groups);
      const review = await reviewed(f);
      assert.strictEqual(review.groups[0].name, legacyName);
      assert.strictEqual(review.groups[0].native.Id, 101);
      assert(review.warnings.some(value => value.includes(legacyName) && /no automatic rename/.test(value)));
      await f.service.apply(review, f.definition, [], async () => {});
      assert.deepStrictEqual(f.state.groups, before);
      assert(!f.state.writes.some(write => write.path.startsWith('/web/sitegroups')));
    }
  });
  test('duplicate exact ownership markers block automatic resolution and require an explicit reviewed mapping', async () => {
    const f = fixture();
    f.state.groups.push({ ...clone(f.state.groups[0]), Id: 105, Title: 'Renamed Duplicate' });
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /Multiple site groups/.test(value)));
    assert.strictEqual(review.groups[0].create, false);
    await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /blocked|stale/);
    assert.strictEqual(f.state.writes.length, 0);
    const mapped = await f.service.review(f.definition, [], { 'end-users': 105 });
    assert.strictEqual(mapped.blockers.length, 0);
    assert.strictEqual(mapped.groups[0].native.Id, 105);
  });
  test('a different solution ownership marker is never automatically adopted even with the same abbreviation', async () => {
    const f = fixture();
    f.state.groups[0].Description = '[SPS-SIM-SECURITY:1:other-solution:end-users]';
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /mapping required/.test(value)));
    assert.strictEqual(review.groups[0].native, undefined);
    assert.strictEqual(review.groups[0].create, false);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('explicit external group mappings retain their identity and native name after abbreviation changes', async () => {
    const f = fixture(); f.definition.abbreviation = 'NEW';
    f.state.groups[0].Title = 'External Reviewers'; f.state.groups[0].Description = 'Externally managed';
    const before = clone(f.state.groups);
    const review = await f.service.review(f.definition, [], { 'end-users': 101 });
    assert.strictEqual(review.blockers.length, 0);
    assert.strictEqual(review.groups[0].name, 'External Reviewers');
    assert.strictEqual(review.groups[0].create, false);
    await f.service.apply(review, f.definition, [], async () => {});
    assert.deepStrictEqual(f.state.groups, before);
    assert.strictEqual(f.service.lastResult.groups['end-users'], 101);
  });
  test('missing groups are only created in Apply and creation never supplies memberships or owners', async () => {
    const f = fixture(); f.state.groups = [];
    const review = await reviewed(f); assert.strictEqual(review.groups[0].create, true);
    assert.strictEqual(f.state.writes.length, 0);
    await f.service.apply(review, f.definition, [], async () => {});
    assert.strictEqual(f.state.groups.length, 1);
    assert.strictEqual(f.service.lastResult.groups['end-users'], 102);
    assert.deepStrictEqual(f.state.groups[0].members, []);
    assert(!f.state.writes.some(write => /users|owner|deletegroup|siteusers/i.test(write.path)));
    assert(f.state.groups[0].Description.endsWith('\nDestination-local membership'));
    const next = await reviewed(f); assert.strictEqual(next.groups[0].create, false);
  });
  test('review blocks operators lacking native ManagePermissions on any selected scope', async () => {
    const f = fixture(); f.state.denied = pagePath;
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /Manage Permissions/.test(value)));
    await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /blocked|stale/);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('creating a missing native group additionally requires web ManagePermissions', async () => {
    const f = fixture(); f.state.groups = []; f.state.denied = '/web';
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /Manage Permissions/.test(value))); assert.strictEqual(f.state.writes.length, 0);
  });
  test('stale ACL and inheritance reviews block all writes before Apply', async () => {
    for (const change of [
      state => state.scopes[resourcePath].assignments.push({ principalId: 88, title: 'New Grant', roleIds: [902] }),
      state => { state.scopes[resourcePath].unique = true; },
      state => { state.scopes[resourcePath].children.push(45); },
      state => { state.userId = 2; }
    ]) {
      const f = fixture(); const review = await reviewed(f); change(f.state);
      await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /changed after review/);
      assert.strictEqual(f.state.writes.length, 0);
    }
  });
  test('review fingerprint and approved definition tampering are rejected', async () => {
    const f = fixture(); const review = await reviewed(f);
    review.scopes[0].profile.mode = 'additive';
    await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /review was changed/);
    assert.strictEqual(f.state.writes.length, 0);
    const fresh = await reviewed(f); f.definition.security.profiles[0].grants[0].permission = 'FullControl';
    await blocked(() => f.service.apply(fresh, f.definition, [], async () => {}), /stale/);
  });
  test('lockdown produces exact reviewed grants plus retained applying administrator and preserves unique children', async () => {
    const f = fixture(); const review = await reviewed(f);
    await f.service.apply(review, f.definition, [], async () => {});
    for (const path of [resourcePath, pagePath]) {
      assert.deepStrictEqual(acl(f.state.scopes[path].assignments),
        [{ principalId: 1, roleIds: [901] }, { principalId: 101, roleIds: [902] }]);
      assert.strictEqual(f.state.scopes[path].unique, true);
    }
    assert.deepStrictEqual(f.state.scopes[resourcePath].children, [44]);
    assert.strictEqual(f.service.lastResult.scopes.length, 2);
    assert(f.service.lastResult.operations.every(operation => operation.status === 'verified'));
    assert(!f.state.writes.some(write => /clearSubscopes=true|resetroleinheritance/.test(write.path)));
    assert(!f.state.writes.some(write => write.path.startsWith(pagePath.split('/items')[0] + '/') && !write.path.startsWith(pagePath + '/')));
  });
  test('additive mode preserves current grants and explicitly warns it cannot guarantee lockdown', async () => {
    const f = fixture('additive'); const review = await reviewed(f);
    assert(review.warnings.some(value => /cannot guarantee lockdown/.test(value)));
    await f.service.apply(review, f.definition, [], async () => {});
    assert(f.state.scopes[resourcePath].assignments.some(row => row.principalId === 90));
    assert(f.state.scopes[pagePath].assignments.some(row => row.principalId === 91));
    assert(!f.state.writes.some(write => /removeroleassignment/.test(write.path)));
  });
  test('per-scope profile overrides leave defaults on other registered scopes', async () => {
    const f = fixture();
    f.definition.security.profiles.push({ id: 'page', name: 'Page', mode: 'additive',
      grants: [{ groupId: 'end-users', permission: 'Contribute' }] });
    f.definition.security.overrides.push({ kind: 'page', objectId: 'page-one', profileId: 'page' });
    const review = await reviewed(f); await f.service.apply(review, f.definition, [], async () => {});
    assert.deepStrictEqual(acl(f.state.scopes[resourcePath].assignments),
      [{ principalId: 1, roleIds: [901] }, { principalId: 101, roleIds: [902] }]);
    assert(f.state.scopes[pagePath].assignments.some(row => row.principalId === 101 && row.roleIds.includes(903)));
    assert(f.state.scopes[pagePath].assignments.some(row => row.principalId === 91));
  });
  test('runtime role safety rejects elevated Read/Contribute and customized Full Control before writes', async () => {
    for (const permission of ['Read', 'Contribute', 'FullControl']) {
      const f = fixture(); f.definition.security.profiles[0].grants[0].permission = permission;
      const native = f.state.roles.find(role => role.RoleTypeKind === (permission === 'Read' ? 2 : permission === 'Contribute' ? 3 : 5));
      native.BasePermissions.Low = permission === 'FullControl' ? '1' : String(Number(native.BasePermissions.Low) | 33554432);
      const review = await f.service.review(f.definition, []);
      assert(review.blockers.length > 0); assert.strictEqual(f.state.writes.length, 0);
    }
  });
  test('ContributeNoDelete is derived exactly from reviewed Contribute excluding item/version deletion', async () => {
    const f = fixture(); f.definition.security.profiles[0].grants[0].permission = 'ContributeNoDelete';
    const review = await reviewed(f);
    const role = review.roles.find(value => value.permission === 'ContributeNoDelete');
    assert.strictEqual(role.create, true); assert.strictEqual(role.low & (8 | 128), 0);
    assert.strictEqual(f.state.writes.length, 0);
    await f.service.apply(review, f.definition, [], async () => {});
    assert.strictEqual(f.service.lastResult.roles.ContributeNoDelete, 904);
    assert(f.state.scopes[resourcePath].assignments.some(row => row.principalId === 101 && row.roleIds.includes(904)));
    const native = f.state.roles.find(value => value.Id === 904); native.BasePermissions.Low = String(Number(native.BasePermissions.Low) | 8);
    const stale = await f.service.review(f.definition, []); assert(stale.blockers.length > 0);
  });
  test('role drift after successful preflight blocks security execution', async () => {
    const f = fixture(); const review = await reviewed(f);
    await f.service.verifyBeforeInfrastructure(review, f.definition, []);
    f.state.roles[1].BasePermissions.Low = String(Number(f.state.roles[1].BasePermissions.Low) | 4);
    await blocked(() => f.service.executeAfterInfrastructure(review, f.definition, [], async () => {}), /Unsafe|permission|changed/);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('reviewed missing resources may be provisioned after locked preflight without invalidating expected new state', async () => {
    const f = fixture(); f.state.missing = true; f.state.scopes[resourcePath].children = [];
    const review = await reviewed(f); assert.strictEqual(review.scopes[0].target.missing, true);
    await f.service.verifyBeforeInfrastructure(review, f.definition, []);
    f.state.missing = false;
    await f.service.executeAfterInfrastructure(review, f.definition, [], async () => {});
    assert.strictEqual(f.service.lastResult.scopes.length, 2);
  });
  test('unexpected unique ACL on newly provisioned resource blocks security without writes', async () => {
    const f = fixture(); f.state.missing = true; f.state.scopes[resourcePath].children = [];
    const review = await reviewed(f); await f.service.verifyBeforeInfrastructure(review, f.definition, []);
    f.state.missing = false; f.state.scopes[resourcePath].unique = true;
    await blocked(() => f.service.executeAfterInfrastructure(review, f.definition, [], async () => {}), /unexpected unique/);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('ACL drift while parent infrastructure is running is not overwritten', async () => {
    const f = fixture(); const review = await reviewed(f); await f.service.verifyBeforeInfrastructure(review, f.definition, []);
    f.state.scopes[pagePath].assignments.push({ principalId: 66, title: 'Intervening grant', roleIds: [902] });
    await blocked(() => f.service.executeAfterInfrastructure(review, f.definition, [], async () => {}), /changed after review/);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('ACL drift during progress callback is detected before subsequent native write', async () => {
    const f = fixture(); const review = await reviewed(f);
    await blocked(() => f.service.apply(review, f.definition, [], async label => {
      if (label.startsWith('Grant Applying')) {
        f.state.scopes[resourcePath].assignments.push({ principalId: 55, title: 'Concurrent grant', roleIds: [902] });
      }
    }), /ACL drift/);
    assert(!f.state.writes.some(write => write.path.includes('addroleassignment')));
    assert(f.state.scopes[resourcePath].assignments.some(row => row.principalId === 55));
  });
  test('lost write responses reconcile exact ACL verification without repeat writes or false failures', async () => {
    const f = fixture(); const review = await reviewed(f);
    f.state.lost = path => path.includes('addroleassignment') || path.includes('removeroleassignment');
    await f.service.apply(review, f.definition, [], async () => {});
    assert(f.service.lastResult.operations.some(operation => operation.reconciled));
    assert.strictEqual(new Set(f.state.writes.map(write => write.path)).size, f.state.writes.length);
    assert(f.service.lastResult.operations.every(operation => operation.status === 'verified'));
  });
  test('unconfirmed native writes fail explicitly with serializable partial operation details', async () => {
    const f = fixture(); const request = f.transport.request;
    f.transport.request = async (path, ...args) => {
      if (path.includes('addroleassignment(principalid=101,')) { throw new Error('Write refused'); }
      return request(path, ...args);
    };
    const review = await reviewed(f);
    const failure = await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /Write refused/);
    const result = JSON.parse(JSON.stringify(failure.securityResult));
    assert(result.operations.some(operation => operation.status === 'failed'));
    assert.strictEqual(result.scopes.length, 0);
    assert.strictEqual(result.groups['end-users'], 101);
  });
  test('security refuses shared Pages library or arbitrary URL targets even with a registered page ID', async () => {
    const f = fixture();
    f.service.resolveTarget = async (definition, kind, objectId) => ({ kind, objectId, title: 'Unsafe', path: kind === 'page' ? resourcePath : resourcePath });
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /GUID-based|individual page/.test(value))); assert.strictEqual(f.state.writes.length, 0);
  });
  test('security UI stages draft edits, displays destination matrix/membership links and has no direct Apply action', async () => {
    const f = fixture(); const review = await reviewed(f); let staged; let mappings;
    const Panel = load('components/SolutionSecurityPanel').SolutionSecurityPanel;
    const panel = dialogHarness(Panel, { solution: f.definition, review, disabled: false,
      onChange: value => { staged = value; }, onReview: value => { mappings = value; } });
    const markup = htmlOf(panel.render());
    assert(markup.includes('Solution End-User Security')); assert(markup.includes('Scope Permission Matrix'));
    assert(markup.includes('people.aspx?MembershipGroupId=101')); assert(markup.includes('Review Destination Security'));
    assert(!markup.includes('>Apply<')); assert(!markup.includes('ensureuser'));
    const original = clone(f.definition.security);
    panel.stage(value => { value.groups[0].name = 'Reviewed users'; });
    assert.strictEqual(staged.groups[0].name, 'Reviewed users'); assert.deepStrictEqual(f.definition.security, original);
    assert.strictEqual(f.state.writes.length, 0);
    panel.props.disabled = true; staged = undefined; panel.stage(value => { value.groups = []; }); assert.strictEqual(staged, undefined);
    panel.props.disabled = false; panel.state.groupMappings = { 'end-users': 101 };
    function findButton(element) {
      if (Array.isArray(element)) { return element.map(findButton).find(Boolean); }
      if (!element || !element.props) { return undefined; }
      if (element.type === 'button' && element.props.title === 'Review Destination Security') { return element; }
      return findButton(element.props.children);
    }
    findButton(panel.render()).props.onClick(); assert.deepStrictEqual(clone(mappings), { 'end-users': 101 });
  });
  test('security setup explains disabled grants, hides logical IDs and separates profile controls', () => {
    const Panel = load('components/SolutionSecurityPanel').SolutionSecurityPanel;
    const definition = solution(); const buttons = {};
    definition.security = { groups: [], profiles: [{ id: 'profile', name: 'Test', mode: 'additive', grants: [] }],
      defaultProfileId: '', overrides: [] };
    const panel = dialogHarness(Panel, { solution: definition, disabled: false,
      onChange: value => { definition.security = value; }, onReview: () => {},
      renderButton: (label, icon, action, disabled) => {
        buttons[label] = { action, disabled };
        return require('react').createElement('button', { disabled, onClick: action }, label);
      } });
    let markup = htmlOf(panel.render());
    assert(markup.includes('Add a group under Portable Group Definitions'));
    assert(markup.includes('Permission Application')); assert(markup.includes('choose its Permission below'));
    assert.strictEqual(buttons['Add Grant'].disabled, true);
    for (const mode of ['lockdown', 'additive']) {
      definition.security.profiles[0].mode = mode; panel.render();
      assert.strictEqual(buttons['Add Grant'].disabled, true);
    }
    buttons['Add Group'].action(); markup = htmlOf(panel.render());
    const groupId = definition.security.groups[0].id;
    assert(groupId); assert(!markup.includes(groupId));
    assert.strictEqual(buttons['Add Grant'].disabled, false);
    buttons['Add Grant'].action(); markup = htmlOf(panel.render());
    assert.strictEqual(definition.security.profiles[0].grants[0].groupId, groupId);
    assert.strictEqual(definition.security.profiles[0].grants[0].permission, 'Read');
    assert(markup.includes('All defined groups already have grants'));
    assert.strictEqual(buttons['Add Grant'].disabled, true);
    assert(markup.includes('class="sim-toolbar"><button>Add Profile</button></div>'));
    assert(markup.includes('class="sim-security-default"'));
  });
  test('execution requires successful locked preflight on the same service instance', async () => {
    const f = fixture(); const review = await reviewed(f);
    await blocked(() => f.service.executeAfterInfrastructure(review, f.definition, [], async () => {}), /preflight/);
    assert.strictEqual(f.state.writes.length, 0);
  });
  test('mapped native group removal or marker drift after review blocks all writes', async () => {
    for (const change of [
      state => { state.groups[0].Description = 'Changed managed marker'; },
      state => { state.groups = []; }
    ]) {
      const f = fixture(); const review = await reviewed(f); change(f.state);
      await blocked(() => f.service.apply(review, f.definition, [], async () => {}), /changed after review/);
      assert.strictEqual(f.state.writes.length, 0);
    }
  });
  test('managed ContributeNoDelete role name collisions never overwrite destination role definitions', async () => {
    const f = fixture(); f.definition.security.profiles[0].grants[0].permission = 'ContributeNoDelete';
    f.state.roles.push({ Id: 904, Name: 'SPS-SIM ' + f.definition.id + ' ContributeNoDelete', Description: 'Destination-owned role',
      RoleTypeKind: 0, BasePermissions: { Low: String((1011028719 & ~(8 | 128)) >>> 0), High: '432' } });
    const review = await f.service.review(f.definition, []);
    assert(review.blockers.some(value => /collision|drift/.test(value))); assert.strictEqual(f.state.writes.length, 0);
  });
  test('lost native group/role creation responses are reconciled without duplicate creation', async () => {
    const f = fixture(); f.state.groups = [];
    f.definition.security.profiles[0].grants[0].permission = 'ContributeNoDelete';
    f.state.lost = path => path === '/web/sitegroups' || path === '/web/roledefinitions';
    const review = await reviewed(f); await f.service.apply(review, f.definition, [], async () => {});
    assert.strictEqual(f.state.groups.length, 1);
    assert.strictEqual(f.state.roles.filter(role => role.Id === 904).length, 1);
    assert.strictEqual(f.service.lastResult.operations.filter(operation => operation.reconciled).length, 2);
  });
  test('permission revocation or native role elevation during progress cannot authorize subsequent ACL writes', async () => {
    for (const change of [
      state => { state.denied = resourcePath; },
      state => { state.roles[1].BasePermissions.Low = String(Number(state.roles[1].BasePermissions.Low) | 33554432); }
    ]) {
      const f = fixture(); const review = await reviewed(f);
      await blocked(() => f.service.apply(review, f.definition, [], async label => {
        if (label.startsWith('Grant Applying')) { change(f.state); }
      }), /Manage Permissions|Unsafe|changed/);
      assert(!f.state.writes.some(write => write.path.includes('addroleassignment')));
    }
  });
  test('group creation name collisions appearing during progress remain untouched', async () => {
    const f = fixture(); f.state.groups = []; const review = await reviewed(f);
    await blocked(() => f.service.apply(review, f.definition, [], async label => {
      if (label.startsWith('Create site group')) {
        f.state.groups.push({ Id: 300, Title: review.groups[0].name, Description: 'Environment owned', PrincipalType: 8, members: [56], owner: 57 });
      }
    }), /collision/);
    assert.strictEqual(f.state.writes.length, 0); assert.deepStrictEqual(f.state.groups[0].members, [56]);
  });
  test('combined Apply permits column-only Compare changes while preserving reviewed security identity', async () => {
    const f = fixture(); const review = await reviewed(f);
    const serialized = JSON.parse(review.definition);
    assert.deepStrictEqual(Object.keys(serialized).sort(), ['abbreviation', 'id', 'naming', 'pages', 'resources', 'security']);
    assert.deepStrictEqual(Object.keys(serialized.resources[0]).sort(), ['description', 'id', 'kind', 'name', 'url', 'versioning']);
    await f.service.verifyBeforeInfrastructure(review, f.definition, []);
    f.definition.resources[0].fields.push({ id: 'reviewed-column', internalName: 'NativeColumn', title: 'Kept native column',
      type: 'Text', required: false, indexed: false, enforceUniqueValues: false, choices: [], defaultValue: '',
      lookupResourceId: '', lookupField: 'ID' });
    f.definition.resources[0].builtInOverrides = [{ internalName: 'Title', hidden: false }];
    f.definition.resources[0].views = [{ id: 'reviewed-view', name: 'Updated field references', fields: ['NativeColumn'] }];
    let progressCalls = 0;
    await f.service.executeAfterInfrastructure(review, f.definition, [], async () => {
      progressCalls++; assert(f.service.lastResult);
      assert.strictEqual(f.service.lastResult.fingerprint, review.fingerprint);
      assert(Array.isArray(f.service.lastResult.operations));
    });
    assert(progressCalls > 0); assert.strictEqual(f.service.lastResult.scopes.length, 2);
  });
  test('combined Apply still rejects changed resource identity/settings or registered page definitions', async () => {
    for (const change of [
      definition => { definition.resources[0].url = 'Lists/DifferentDestination'; },
      definition => { definition.resources[0].name = 'DifferentResource'; },
      definition => { definition.resources[0].versioning = !definition.resources[0].versioning; },
      definition => { definition.pages[0].serverRelativeUrl = '/sites/test/SitePages/Different.aspx'; }
    ]) {
      const f = fixture(); const review = await reviewed(f);
      await f.service.verifyBeforeInfrastructure(review, f.definition, []); change(f.definition);
      await blocked(() => f.service.executeAfterInfrastructure(review, f.definition, [], async () => {}), /stale/);
      assert.strictEqual(f.state.writes.length, 0);
    }
  });
};

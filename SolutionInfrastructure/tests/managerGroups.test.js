module.exports = function ({ test, load, assert, dialogHarness, htmlOf, uiStrings }) {
  const { ManagerGroups } = load('ManagerGroups');
  const webUrl = 'https://farm.example/sites/test';
  const admin = { Id: 1, Title: 'Setup Administrator', LoginName: 'setup', PrincipalType: 1 };
  function harness() {
    const rows = []; const memberships = {}; const writes = [];
    const users = [admin, { Id: 2, Title: 'Tester', LoginName: 'tester', PrincipalType: 1 }];
    const access = {
      search: async () => users.map(user => ({ key: user.LoginName, id: user.Id, title: user.Title, kind: 'user' })),
      resolve: async candidate => {
        const user = users.find(value => value.LoginName === candidate.key);
        if (!user) { throw new Error('Unknown person'); }
        return { id: user.Id, title: user.Title, loginName: user.LoginName, kind: 'user', webUrl };
      }
    };
    const transport = {
      managePermissions: async () => { if (h.denied) { throw new Error('Manage Permissions required'); } },
      collection: async path => {
        if (path.startsWith('/web/sitegroups?')) { return JSON.parse(JSON.stringify(rows)); }
        const group = path.match(/getbyid\((\d+)\)\/users/);
        if (group) { return JSON.parse(JSON.stringify(memberships[group[1]] || [])); }
        throw new Error('Unexpected collection ' + path);
      },
      request: async (path, method, json) => {
        if (path === '/web/currentuser') { return { ...admin }; }
        if (path === '/web/sitegroups' && method === 'POST') {
          const body = JSON.parse(json); const row = { Id: rows.length + 10, Title: body.Title, LoginName: body.Title, Description: body.Description, PrincipalType: 8 };
          rows.push(row); memberships[row.Id] = []; writes.push({ path, body });
          if (h.loseCreate) { h.loseCreate = false; throw new Error('Group response lost'); }
          return row;
        }
        const id = Number((path.match(/getbyid\((\d+)\)/) || [])[1]);
        if (method !== 'POST') { return { ...rows.find(value => value.Id === id) }; }
        writes.push({ path, body: json && JSON.parse(json) });
        const remove = path.match(/removebyid\((\d+)\)/);
        if (remove) { memberships[id] = memberships[id].filter(value => value.Id !== Number(remove[1])); }
        else { memberships[id].push({ ...users.find(value => value.LoginName === JSON.parse(json).LoginName) }); }
        if (h.loseMember) { h.loseMember = false; throw new Error('Member response lost'); }
      }
    };
    const h = { rows, memberships, writes, users, access, transport, denied: false, loseCreate: false, loseMember: false };
    h.groups = new ManagerGroups(transport, access, webUrl, 'SIM', 'SIMDefinitions'); return h;
  }
  test('automatic group preview is readonly and initialization creates two groups and seeds only the initializing user', async () => {
    const h = harness(); const review = await h.groups.preview();
    assert.strictEqual(h.writes.length, 0); assert.strictEqual(review.blockers.length, 0);
    const result = await h.groups.apply(review);
    assert.strictEqual(result.managers.title, 'SIM Managers'); assert.strictEqual(result.reporters.title, 'SIM Issue Reporters');
    assert.notStrictEqual(result.managers.id, result.reporters.id);
    assert.deepStrictEqual(h.memberships[result.managers.id].map(user => user.Id), [1]);
    assert.deepStrictEqual(h.memberships[result.reporters.id].map(user => user.Id), [1]);
    assert(!h.writes.some(write => /roleassignment|Owner|removebyid/.test(JSON.stringify(write))));
    h.memberships[result.managers.id].push(h.users[1]); h.writes.length = 0;
    await h.groups.apply(await h.groups.preview());
    assert.strictEqual(h.writes.length, 0); assert.strictEqual(h.memberships[result.managers.id].length, 2);
  });
  test('unrelated name collisions require explicit mapping with visible members and distinct manager/reporter groups', async () => {
    const h = harness(); h.rows.push({ Id: 33, Title: 'SIM Managers', LoginName: 'SIM Managers', Description: 'Unrelated', PrincipalType: 8 });
    h.memberships[33] = [h.users[1]];
    const blocked = await h.groups.preview(); assert(blocked.blockers.length);
    await assert.rejects(h.groups.apply(blocked), /Review automatic groups/); assert.strictEqual(h.writes.length, 0);
    const mapped = await h.groups.preview({ managers: 33 }); assert.strictEqual(mapped.groups[0].members[0].Title, 'Tester');
    const result = await h.groups.apply(mapped); assert.strictEqual(result.managers.id, 33);
    assert.deepStrictEqual(h.memberships[33].map(value => value.Id).sort(), [1, 2]);
    assert.strictEqual(h.rows[0].Description, 'Unrelated');
    const duplicate = await h.groups.preview({ managers: 33, reporters: 33 }); assert(duplicate.blockers.length);
  });
  test('stale memberships, tampered reviews and missing permissions block bootstrap writes', async () => {
    const h = harness(); await h.groups.apply(await h.groups.preview()); h.writes.length = 0;
    const reviewed = await h.groups.preview(); h.memberships[10].push(h.users[1]);
    await assert.rejects(h.groups.apply(reviewed), /changed/); assert.strictEqual(h.writes.length, 0);
    const fresh = await h.groups.preview(); fresh.administrator.loginName = 'other';
    await assert.rejects(h.groups.apply(fresh), /Review automatic groups/); assert.strictEqual(h.writes.length, 0);
    h.denied = true; await assert.rejects(h.groups.preview(), /Manage Permissions/);
  });
  test('lost create and member responses reconcile exact identities without duplicate groups or users', async () => {
    const h = harness(); h.loseCreate = true; h.loseMember = true;
    const result = await h.groups.apply(await h.groups.preview()); assert.strictEqual(h.rows.length, 2);
    assert.strictEqual(h.memberships[result.managers.id].length, 1); assert.strictEqual(h.memberships[result.reporters.id].length, 1);
    h.loseMember = true; await h.groups.add(result.reporters, { kind: 'user', key: 'tester', id: 2, title: 'Tester' });
    assert.strictEqual(h.memberships[result.reporters.id].length, 2);
    await h.groups.remove(result.reporters, h.users[1]); assert.strictEqual(h.memberships[result.reporters.id].length, 1);
  });
  test('property-pane group members use native add/remove with explicit removal confirmation and no permission-level writes', async () => {
    const h = harness(); const result = await h.groups.apply(await h.groups.preview()); h.writes.length = 0;
    const Component = load('components/ManagerGroupMembers').ManagerGroupMembers;
    const component = dialogHarness(Component, { groups: h.groups, kind: 'reporters', selected: result.reporters, disabled: false,
      renderButton: (label, icon, onClick, disabled) => require('react').createElement('button', { onClick, disabled, 'aria-label': label }, label) });
    component.mounted = true; await component.refresh();
    const markup = htmlOf(component.render()); assert(markup.includes('Setup Administrator')); assert(markup.includes(uiStrings.GroupsMembershipHelp));
    await h.groups.add(result.reporters, { kind: 'user', key: 'tester', id: 2, title: 'Tester' }); await component.refresh();
    component.state.removeId = 2; assert(htmlOf(component.render()).includes(uiStrings.GroupsRemoveConfirm));
    assert(!h.writes.some(write => /roleassign|roledef|Owner/.test(JSON.stringify(write))));
    await assert.rejects(h.groups.add(result.reporters, { kind: 'group', key: 'nested' }), /not a nested/);
  });
  test('reviewed Manager initialization includes the verified automatic group without approving scope drift', async () => {
    const h = harness(); const ManagerAccess = load('managerAccess').ManagerAccess;
    const access = new ManagerAccess({}, webUrl, 'SIM', 'SIMDefinitions');
    const administrator = { id: 1, title: admin.Title, loginName: admin.LoginName, kind: 'user', webUrl };
    const baseline = { mode: 'initialize', administrator, roles: { full: { Id: 5, Name: 'Full Control' }, edit: { Id: 6, Name: 'Edit' } },
      scopes: [{ title: 'SIMSolutions', id: '', path: '', page: false, unique: false, children: [], assignments: [] }] };
    access.build = async (mode, principals) => ({ ...baseline, principals });
    const events = []; let granted; let configured;
    access.apply = async plan => { granted = plan; events.push('grants'); };
    const Pane = load('components/ManagerAccessPane').ManagerAccessPane;
    const component = dialogHarness(Pane, { access, groups: h.groups, principals: [], restrictPage: false, disabled: false, connected: false,
      buttonDisplayMode: 'text', onChange: () => {}, run: async action => action(),
      initialize: async () => events.push('storage'), onGroupsInitialized: result => { configured = result; events.push('configured'); } });
    component.mounted = true; await component.preview('initialize');
    assert.strictEqual(h.writes.length, 0); assert(htmlOf(component.render()).includes('SIM Managers'));
    component.state.reviewed = true; await component.apply();
    assert.deepStrictEqual(events, ['storage', 'grants', 'configured']);
    assert(granted.principals.some(value => value.id === configured.managers.id));
    assert.strictEqual(h.memberships[configured.reporters.id][0].Id, 1);
    const plan = await access.preview('initialize', [], undefined);
    access.build = async (mode, principals) => ({ ...baseline, principals, scopes: [{ ...baseline.scopes[0], unique: true }] });
    await assert.rejects(access.includeInitializedGroup(plan, configured.managers), /permissions changed/);
  });
};

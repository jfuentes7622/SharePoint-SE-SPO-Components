'use strict';
module.exports = function ({ test, assert, load, solution, managerHarness, uiStrings, buttonByLabel, htmlOf }) {
  const React = require('react');
  const Panel = load('components/SolutionSecurityPanel').SolutionSecurityPanel;
  function find(node, predicate) {
    if (!node || typeof node !== 'object') { return undefined; }
    if (predicate(node)) { return node; }
    for (const child of React.Children.toArray(node.props && node.props.children)) {
      const found = find(child, predicate); if (found) { return found; }
    }
  }
  function stored(definition) {
    return { rowId: 1, definition: JSON.parse(JSON.stringify(definition)), bindings: [], captures: [],
      groupMappings: {}, currentRelease: 'release-one', draftEtag: '"draft"', etag: '"registry"', runId: '' };
  }
  function panel(definition, overrides = {}) {
    const component = new Panel(Object.assign({ solution: definition, disabled: false, destinationKey: 'A',
      onChange: () => {}, onReview: () => {},
      renderButton: (label, icon, action, disabled) => React.createElement('button',
        { 'aria-label': label, onClick: action, disabled }, label) }, overrides));
    component.setState = update => { component.state = Object.assign({}, component.state, update); };
    return component;
  }
  test('Security authoring shows abbreviation-prefixed effective names and reviewed retained native names', () => {
    const definition = solution(); definition.naming = 'suffix';
    definition.security = { groups: [{ id: 'readers', name: 'Readers', description: '' }],
      profiles: [{ id: 'default', name: 'Default', mode: 'additive', grants: [{ groupId: 'readers', permission: 'Read' }] }],
      overrides: [], defaultProfileId: 'default' };
    const component = panel(definition);
    const draft = htmlOf(component.render());
    assert(draft.includes(uiStrings.SecScopedDeployedName));
    assert(draft.includes('<code>' + definition.abbreviation + ' Readers</code>'));
    assert(draft.includes('value="readers" aria-selected="true">' + definition.abbreviation + ' Readers</option>'));
    component.props = Object.assign({}, component.props, { review: {
      groups: [{ logicalId: 'readers', name: 'Legacy Reviewers', native: { Id: 101, Title: 'Legacy Reviewers' }, candidates: [] }],
      blockers: [], warnings: [], scopes: [], roles: [], folders: [], itemPrivacy: []
    } });
    const reviewed = htmlOf(component.render());
    assert(reviewed.includes('<code>Legacy Reviewers</code>'));
    assert(reviewed.includes('value="readers" aria-selected="true">Legacy Reviewers</option>'));
    assert.strictEqual(definition.security.profiles[0].grants[0].groupId, 'readers');
  });
  test('Security privacy disclosures start expanded independently and retain authoring values without toggle callbacks', () => {
    const definition = solution(); definition.resources[0].itemPrivacy = { read: 'own', write: 'none' };
    definition.security = { groups: [], profiles: [], overrides: [], defaultProfileId: '',
      folders: [{ id: 'private-one', resourceId: 'library-one', name: 'Private', ownerPermission: 'ContributeNoDelete',
        reviewerPermission: 'Read', reviewerGroupIds: [] }] };
    let changes = 0;
    const component = panel(definition, { onPrivacyChange: () => { changes++; }, onChange: () => { changes++; },
      onReview: () => { changes++; }, onReviewInvalidated: () => { changes++; } });
    const before = JSON.stringify(definition), state = JSON.stringify(component.state);
    const disclosure = label => find(component.render(), node => node.type === 'details' &&
      React.Children.toArray(node.props.children).some(child => child.type === 'summary' && child.props.children === label));
    const privacy = disclosure(uiStrings.SecurityItemPrivacy), folders = disclosure(uiStrings.SecurityPrivateFolders);
    assert(privacy && folders); assert.notStrictEqual(privacy, folders);
    for (const section of [privacy, folders]) {
      assert.strictEqual(section.props.open, true);
      assert.strictEqual(section.props.onToggle, undefined);
      assert.strictEqual(section.props.onClick, undefined);
      assert(find(section, node => node.type === 'fieldset'));
    }
    assert(find(privacy, node => node.type === 'select' && node.props.value === 'none'));
    assert(find(folders, node => node.type === 'input' && node.props.value === 'Private'));
    assert.strictEqual(JSON.stringify(definition), before);
    assert.strictEqual(JSON.stringify(component.state), state);
    assert.strictEqual(changes, 0);
  });
  test('Security exposes destination selection and disables native review when no registered target is active', async () => {
    const definition = solution(); let comparisons = 0, selected;
    const component = managerHarness(definition, { compare: async () => { comparisons++; } });
    component.state.stored = stored(definition); component.state.tab = 'security';
    const target = { id: 'target-a', label: 'Destination A', environment: 'Test',
      destination: { url: 'https://farm.example/sites/a' } };
    component.state.targets = [target];
    component.props.onTargetSelection = async (...args) => { selected = args; };
    const security = component.renderTabContent();
    assert.strictEqual(security.props.reviewDisabled, true);
    const rendered = new Panel(security.props).render();
    const review = buttonByLabel(rendered, uiStrings.SecurityReview);
    assert.strictEqual(review.props.disabled, true); review.props.onClick();
    assert.strictEqual(comparisons, 0);
    assert(htmlOf(security.props.destination).includes('Destination A'));
    component.perform = action => action();
    find(security.props.destination, node => node.type === 'select').props.onChange({ currentTarget: { value: target.id } });
    await Promise.resolve();
    assert.strictEqual(selected[0], target); assert.strictEqual(selected[2], 'security');
  });
  test('Security privacy changes invalidate the old review and require security approval even without profiles', () => {
    const definition = solution(), component = managerHarness(definition);
    component.state.stored = stored(definition); component.state.tab = 'security';
    component.state.securityReview = { fingerprint: 'old', blockers: [] };
    component.renderTabContent().props.onPrivacyChange(definition.resources[0].id, { read: 'own', write: 'own' });
    assert.strictEqual(component.state.design.resources[0].itemPrivacy.read, 'own');
    assert.strictEqual(component.state.securityReview, undefined);
    const plan = load('engine').makePlan(component.state.design, component.props.store.webUrl, [], [], false);
    component.state.stored = stored(component.state.design); component.state.plan = plan;
    assert(component.applyRequirements().includes(uiStrings.SecurityReviewRequired));
  });
  test('activating a destination carries the Security tab into the new destination Manager', async () => {
    const definition = solution(), component = managerHarness(definition);
    component.state.stored = stored(definition); component.mounted = true;
    const target = { id: 'target-b', label: 'Destination B', environment: 'Test',
      destination: { url: 'https://farm.example/sites/b' } };
    component.props.store.forTarget = async () => Object.assign({}, component.props.store, { targetContext: target });
    await component.activateTarget(target, 1, 'security');
    const child = component.render();
    assert.strictEqual(child.props.initialTab, 'security');
    assert.strictEqual(child.props.store.targetContext, target);
  });
  test('a completed owner lookup cannot populate a different destination', async () => {
    let finish;
    const component = panel(solution(), { loadPrincipals: () => new Promise(resolve => { finish = resolve; }) });
    component.componentDidMount();
    const pending = component.loadPrincipals();
    component.componentWillReceiveProps(Object.assign({}, component.props, { destinationKey: 'B' }));
    finish([{ Id: 41, Title: 'Old Destination Owner', PrincipalType: 1 }]); await pending;
    assert.strictEqual(component.state.principals.length, 0);
    assert.strictEqual(component.state.principalsLoading, false);
    component.componentWillUnmount();
  });
  test('folder owners are explicit destination-local selections and are cleared when the destination changes', () => {
    const definition = solution();
    definition.security = { groups: [], profiles: [], overrides: [], defaultProfileId: '',
      folders: [{ id: 'private-one', resourceId: 'library-one', name: 'Private', ownerPermission: 'ContributeNoDelete',
        reviewerPermission: 'Read', reviewerGroupIds: [] }] };
    const portable = JSON.stringify(definition);
    let reviewed, invalidated = 0;
    const component = panel(definition, { onReview: (...args) => { reviewed = args; }, onReviewInvalidated: () => { invalidated++; } });
    component.state.principals = [{ Id: 41, Title: 'Folder Owner', PrincipalType: 1 }];
    const select = find(component.render(), node => node.type === 'select' &&
      node.props['aria-label'] === uiStrings.SecurityFolderOwner + ': Private');
    select.props.onChange({ currentTarget: { value: '41' } });
    assert.strictEqual(invalidated, 1);
    buttonByLabel(component.render(), uiStrings.SecurityReview).props.onClick();
    assert.strictEqual(reviewed[1]['private-one'], 41);
    assert.strictEqual(JSON.stringify(definition), portable);
    component.componentWillReceiveProps(Object.assign({}, component.props, { destinationKey: 'B' }));
    assert.deepStrictEqual(Object.keys(component.state.folderOwners), []);
    assert.strictEqual(component.state.principals.length, 0);
  });
};

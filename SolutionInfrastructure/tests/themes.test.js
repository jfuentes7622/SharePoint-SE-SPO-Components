'use strict';
module.exports = ({ test, assert, load, store, solution, htmlOf, uiStrings }) => {
  const themes = load('themes'), copy = value => JSON.parse(JSON.stringify(value));
  test('themes have a complete portable baseline and reject unsupported or executable visual input', () => {
    const catalog = themes.defaultThemeCatalog(), theme = catalog.themes[0];
    themes.validateThemeCatalog(catalog);
    assert.deepStrictEqual(copy(themes.importTheme(themes.exportTheme(theme))), copy(theme));
    for (const tokens of [{ ...theme.tokens, primaryColor: 'url(javascript:bad)' }, { ...theme.tokens, fontSize: -1 },
      { ...theme.tokens, unsupported: 1 }, { ...theme.tokens, fontFamily: 'url(https://outside.example)' }]) {
      assert.throws(() => themes.validateTheme({ ...theme, tokens }), /theme|fontSize|Color|font family/i);
    }
    assert.throws(() => themes.importTheme('x'.repeat(16001)), /limit/);
    assert.throws(() => themes.importTheme('{"formatVersion":2}'), /version/);
    assert.throws(() => themes.validateThemeTokens(JSON.parse('{"__proto__":{}}'), true), /unsupported/);
  });
  test('solution themes pin their base, apply visual overrides and do not share behavioral settings', () => {
    const catalog = themes.defaultThemeCatalog(), first = themes.initialSolutionTheme(solution().id, catalog);
    first.overrides = { primaryColor: '#112233', fontSize: 16 };
    const resolved = themes.resolveTheme(first);
    assert.strictEqual(resolved.tokens.primaryColor, '#112233');
    assert.strictEqual(resolved.tokens.padding, 8);
    catalog.themes[0].tokens.padding = 20;
    assert.strictEqual(themes.resolveTheme(first).tokens.padding, 8);
    const second = themes.initialSolutionTheme(solution().id, catalog);
    assert.strictEqual(themes.resolveTheme(second).tokens.padding, 20);
    assert.notStrictEqual(resolved.fingerprint, themes.resolveTheme(second).fingerprint);
    assert.throws(() => themes.resolveTheme({ ...first, overrides: { columns: ['Title'] } }), /unsupported/);
    assert.throws(() => themes.validateSolutionTheme(first, 'different-solution'), /match/);
  });
  test('theme catalog revisions detect stale writes and independently advance changed definitions', () => {
    const before = themes.defaultThemeCatalog(), draft = copy(before);
    draft.themes[0].tokens.padding = 12;
    const next = themes.advanceThemeCatalog(draft, before);
    assert.strictEqual(next.revision, 1); assert.strictEqual(next.themes[0].revision, 1);
    assert.strictEqual(themes.advanceThemeCatalog(copy(next), next).themes[0].revision, 1);
    assert.throws(() => themes.advanceThemeCatalog(draft, next), /changed/);
    assert.throws(() => themes.validateThemeCatalog({ ...before, themes: [before.themes[0], before.themes[0]] }), /Duplicate/);
    assert.throws(() => themes.validateThemeCatalog({ ...before, activeThemeId: 'missing' }), /existing/);
  });
  test('resolved themes and snapshots reject altered tokens, cross-solution and cross-release reuse', async () => {
    const definition = solution(), theme = themes.resolveTheme(themes.initialSolutionTheme(definition.id, themes.defaultThemeCatalog()));
    themes.validateResolvedTheme(copy(theme), definition.id);
    const invalid = copy(theme); invalid.tokens.padding++;
    assert.throws(() => themes.validateResolvedTheme(invalid, definition.id), /fingerprint/);
    assert.throws(() => themes.validateResolvedTheme(theme, 'different-solution'), /match/);
    const envelope = { formatVersion: 1, solutionId: definition.id, releaseId: 'release-1', theme };
    themes.validateThemeRelease(envelope, definition.id, 'release-1');
    assert.throws(() => themes.validateThemeRelease(envelope, definition.id, 'release-2'), /match/);
    const s = store(); s.platformRecord = async () => ({ value: envelope, etag: '"1"' });
    assert.strictEqual((await s.publishedTheme(definition.id, 'release-1')).fingerprint, theme.fingerprint);
    await assert.rejects(s.publishedTheme(definition.id, 'release-2'), /match/);
    envelope.theme.tokens.padding++;
    await assert.rejects(s.publishedTheme(definition.id, 'release-1'), /fingerprint/);
  });
  test('snapshot publication verifies its pinned solution theme before advancing the current release', async () => {
    const s = store(), definition = solution(), events = [];
    const stored = { definition, rowId: 7, draftEtag: '"draft"', bindings: [], currentRelease: '' };
    const theme = themes.initialSolutionTheme(definition.id, themes.defaultThemeCatalog());
    theme.overrides = { primaryColor: '#112233' };
    s.readDefinition = async () => ({ definition, etag: '"draft"', version: '2.0' });
    s.themeForPublication = async () => ({ value: theme, etag: '"theme"' });
    s.acquire = async () => events.push('acquired'); s.load = async () => stored;
    let pinned;
    s.writeFile = async (path, value, etag, solutionId, type) => { if (type === 'ThemeRelease') pinned = copy(value); events.push(type); };
    s.platformRecord = async () => ({ value: pinned, etag: '"1"' });
    s.releaseLock = async () => events.push('activated');
    await s.publish(stored);
    assert.strictEqual(pinned.theme.tokens.primaryColor, '#112233');
    assert(events.indexOf('ThemeRelease') < events.indexOf('Release'));
    assert.strictEqual(events[events.length - 1], 'activated');
    events.length = 0;
    s.publishedTheme = async () => { throw new Error('Pinned theme readback failed'); };
    await assert.rejects(s.publish(stored), /readback failed/);
    assert(!events.includes('activated'));
  });
  test('theme-only publication reviews native audience and ETags without replaying Apply', async () => {
    const s = store(), definition = solution(), theme = themes.initialSolutionTheme(definition.id, themes.defaultThemeCatalog());
    const stored = { definition, rowId: 7, currentRelease: 'release-1', lastApplied: 'release-1', runId: '' };
    const destination = { url: s.webUrl, siteId: 'site', webId: 'web' };
    let runtimeEtag = '"runtime-1"', published = 0, passedEtag;
    const partition = { scope: { solutionId: definition.id, destinationWebUrl: s.webUrl }, scopeKey: 'scope',
      publishTheme: async (resolved, releaseId, expectedEtag) => {
        assert.strictEqual(resolved.fingerprint, themes.resolveTheme(theme).fingerprint);
        assert.strictEqual(releaseId, stored.currentRelease); published++; passedEtag = expectedEtag; return {};
      } };
    const root = { forSolution: () => partition, containers: [{}, {}, {}],
      row: async () => ({ item: { __metadata: { etag: runtimeEtag } } }),
      list: async () => ({ Id: 'native-list' }), folder: async () => ({ ListItemAllFields: { Id: 2 } }),
      transport: { collection: async () => [{ Member: { Title: 'Runtime Readers' }, RoleDefinitionBindings: { results: [{ Name: 'Read' }] } }] } };
    s.load = async () => stored; s.identity = async () => destination;
    s.themeForPublication = async () => ({ value: copy(theme), etag: '"theme-1"' });
    s.sharedMakerSettings = async () => ({ value: {}, etag: '"registry-1"' });
    s.sharedMakerStorage = async () => root; s.centralPreflight = async () => {};
    s.acquire = async () => {}; s.releaseLock = async () => {};
    s.apply = async () => { throw new Error('Native Apply must never be replayed for a theme-only update'); };
    const review = await s.reviewThemePublication(stored);
    assert.strictEqual(review.audience[0].Member.Title, 'Runtime Readers');
    await assert.rejects(s.publishReviewedTheme(stored, review, false), /review changed/);
    runtimeEtag = '"runtime-2"';
    await assert.rejects(s.publishReviewedTheme(stored, review, true), /review changed/);
    assert.strictEqual(published, 0);
    await s.publishReviewedTheme(stored, await s.reviewThemePublication(stored), true);
    assert.strictEqual(passedEtag, '"runtime-2"'); assert.strictEqual(published, 1);
    stored.lastApplied = '';
    await assert.rejects(s.reviewThemePublication(stored), /Apply the current/);
  });
  test('failed post-Apply theme publication is explicitly partial and leaves native results intact', async () => {
    const s = store(), definition = solution(), theme = themes.resolveTheme(themes.initialSolutionTheme(definition.id, themes.defaultThemeCatalog()));
    const report = { releaseId: 'release-1', status: 'Succeeded', error: '', operations: [{ status: 'Succeeded' }] };
    s.publishedTheme = async () => theme;
    s.sharedMakerStorage = async () => ({ publishTheme: async () => { throw new Error('Runtime store unavailable'); } });
    const activate = Object.getPrototypeOf(s).activateThemeAfterApply.bind(s);
    assert.strictEqual(await activate({ definition }, report), true);
    assert.strictEqual(report.status, 'CompletedWithErrors');
    assert.strictEqual(report.operations[0].status, 'Succeeded');
    assert.strictEqual(report.themePublication.status, 'Failed');
    assert(report.error.includes('Do not replay native work'));
    assert(report.warnings.some(value => value.includes('Runtime store unavailable')));
    s.publishedTheme = async () => undefined;
    const legacy = { releaseId: 'legacy', status: 'Succeeded' };
    assert.strictEqual(await activate({ definition }, legacy), false);
    assert.strictEqual(legacy.status, 'Succeeded');
  });
  test('global and solution theme saves use exact settings ETags and preserve storage on invalid input', async () => {
    const s = store(), records = {}, writes = [];
    s.centralPreflight = async () => {};
    s.libraryUrl = '/sites/test/SIMDefinitions';
    s.platformRecord = async name => records[name] ? copy(records[name]) : { etag: '' };
    s.writeFile = async (path, value, etag) => {
      const name = path.split('/').pop(), current = records[name];
      assert.strictEqual(etag, current ? current.etag : '');
      records[name] = { value: copy(value), etag: (etag || '') + '1' }; writes.push(name);
    };
    const catalog = await s.themeCatalog();
    await s.saveThemeCatalog(catalog.value, catalog.etag);
    assert.strictEqual((await s.themeCatalog()).value.revision, 1);
    await assert.rejects(s.saveThemeCatalog(catalog.value, catalog.etag), /changed/);
    const stored = { rowId: 7, definition: solution(), runId: '' };
    s.load = async () => stored;
    const draft = await s.solutionTheme(stored.definition.id);
    draft.value.overrides = { gap: 10 };
    await s.saveSolutionTheme(stored, draft.value, draft.etag);
    assert.strictEqual((await s.solutionTheme(stored.definition.id)).value.overrides.gap, 10);
    await assert.rejects(s.saveSolutionTheme(stored, draft.value, draft.etag), /changed/);
    assert.strictEqual(writes.length, 2);
  });
  test('shared Maker registration is global, verified, exact-ETag and never silently redirects existing apps', async () => {
    const s = store(), records = {};
    let ready = false, writes = 0;
    s.libraryUrl = '/sites/test/SIMDefinitions'; s.centralPreflight = async () => {};
    s.platformRecord = async name => records[name] ? copy(records[name]) : { etag: '' };
    s.identity = async url => ({ url, siteId: '11111111-1111-4111-8111-111111111111', webId: '22222222-2222-4222-8222-222222222222' });
    s.sharedMakerCandidate = async () => ({ status: async () => ({ ready }) });
    s.writeFile = async (path, value, etag) => {
      const name = path.split('/').pop();
      assert.strictEqual(etag, records[name] ? records[name].etag : '');
      records[name] = { value: copy(value), etag: '"registered"' }; writes++;
    };
    await assert.rejects(s.saveSharedMakerSettings(s.webUrl, ''), /Apply and verify/);
    assert.strictEqual(writes, 0);
    ready = true;
    await s.saveSharedMakerSettings(s.webUrl, '');
    assert.strictEqual((await s.sharedMakerSettings()).value.storage.url, s.webUrl);
    await assert.rejects(s.saveSharedMakerSettings(s.webUrl, ''), /changed/);
    await assert.rejects(s.saveSharedMakerSettings(s.webUrl + '/another', '"registered"'), /migration/);
    assert.strictEqual(writes, 1);
    assert((await s.sharedMakerStorage()).status);
  });
  test('Power Platform section tabs retain mounted contents and provide keyboard focus without replaying work', () => {
    const React = require('react'), Tabs = load('components/SectionTabs').SectionTabs;
    const sections = [{ key: 'first', title: 'First Section', content: React.createElement('input', { defaultValue: 'keep' }) },
      { key: 'second', title: 'Second Section', content: React.createElement('p', {}, 'Second content') }];
    const tabs = new Tabs({ label: 'Sections', disabled: false, sections });
    tabs.setState = (update, done) => { tabs.state = { ...tabs.state, ...update }; if (done) done(); };
    let tree = tabs.render(), buttons = React.Children.toArray(tree.props.children[0].props.children);
    buttons[1].props.onClick();
    assert.strictEqual(tabs.state.selected, 'second');
    tree = tabs.render();
    const panels = React.Children.toArray(tree.props.children[1]);
    assert.strictEqual(panels.length, 2);
    assert.strictEqual(panels[0].props.hidden, true);
    assert.strictEqual(panels[0].props.children, sections[0].content);
    let focused = false; tabs.buttons.first = { focus: () => { focused = true; } };
    buttons = React.Children.toArray(tree.props.children[0].props.children);
    buttons[1].props.onKeyDown({ key: 'Home', preventDefault() {} });
    assert(focused); assert.strictEqual(tabs.state.selected, 'second');
    assert(htmlOf(tree).includes('aria-controls='));
  });
  test('theme editing preserves unsaved overrides and reports malformed input without a render crash', async () => {
    const React = require('react'), Manager = load('components/ThemeManager').ThemeManager;
    const catalog = themes.defaultThemeCatalog(), definition = solution(), saved = themes.initialSolutionTheme(definition.id, catalog);
    saved.overrides = { gap: 12 };
    let pending, dirty = false, executions = 0;
    const component = new Manager({
      store: { themeCatalog: async () => ({ value: copy(catalog), etag: '"g"' }),
        solutionTheme: async () => ({ value: copy(saved), etag: '"s"' }) },
      stored: { definition }, disabled: false,
      execute: action => { executions++; pending = action().catch(() => {}); },
      onDirtyChange: value => { dirty = value; },
      renderButton: (label, icon, action, disabled) => React.createElement('button', { onClick: action, disabled }, label)
    });
    component.setState = (update, done) => {
      component.state = { ...component.state, ...(typeof update === 'function' ? update(component.state) : update) };
      if (done) done();
    };
    component.componentDidMount(); await new Promise(resolve => setImmediate(resolve));
    assert.strictEqual(executions, 0, 'Initial loading must not consume the parent global operation slot');
    function button(label) {
      let found;
      function walk(node) {
        if (!node || !node.props) return;
        if (node.type === 'button' && node.props.children === label) found = node;
        React.Children.toArray(node.props.children).forEach(walk);
      }
      walk(component.render()); assert(found, label); return found;
    }
    component.edit({ overrides: '{"gap":' }); assert(dirty);
    assert(htmlOf(component.render()).includes('role="alert"'));
    button(uiStrings.ThemeReimportPreserve).props.onClick(); await pending;
    assert(component.state.error); assert.strictEqual(component.state.overrides, '{"gap":');
    component.edit({ overrides: '{"gap":18}' });
    catalog.themes[0].tokens.fontSize = 18;
    button(uiStrings.ThemeReimportPreserve).props.onClick(); await pending;
    assert.strictEqual(component.state.solution.overrides.gap, 18);
    assert.strictEqual(component.state.solution.base.tokens.fontSize, 18);
    button(uiStrings.ThemeReimportReset).props.onClick(); await pending;
    assert.strictEqual(component.state.overrides, '{}');
    component.componentWillUnmount();
  });
};

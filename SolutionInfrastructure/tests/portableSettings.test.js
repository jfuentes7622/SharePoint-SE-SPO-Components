'use strict';
module.exports = ({ test, assert, load, store, solution, e, htmlOf }) => {
  const p = load('portableSettings'), t = load('themes'), packages = load('solutionPackage');
  const copy = value => JSON.parse(JSON.stringify(value));
  const column = (id = 'a', name = 'PortableColumn') => ({
    field: { ...copy(e.blankField()), id: 'policy_' + id.repeat(32), internalName: name, title: name },
    appliesTo: 'both', source: 'site',
    site: { webUrl: 'https://source.example/sites/schema', fieldId: '11111111-1111-4111-8111-111111111111' }
  });
  const destination = () => ({ themes: t.defaultThemeCatalog(), managedColumns: { formatVersion: 1, revision: 10, columns: [column()] } });
  const choose = (value, current, action = 'import') => p.previewPortableSettings(value, current).map(row => ({ key: row.key, action }));
  function harness() {
    const s = store(), records = {}, writes = [];
    delete s.managedColumnPolicy;
    s.libraryUrl = '/sites/test/SIMDefinitions'; s.centralPreflight = async () => {};
    s.identity = async () => ({ url: 'https://farm.example/sites/test', siteId: 'site', webId: 'web' });
    s.platformRecord = async name => records[name] ? copy(records[name]) : { etag: '' };
    s.writeFile = async (path, value, etag) => {
      const name = path.split('/').pop();
      assert.strictEqual(etag, records[name] ? records[name].etag : '');
      records[name] = { value: copy(value), etag: (etag || '') + '1' }; writes.push(name);
    };
    return { s, records, writes };
  }
  test('portable settings ZIP absence is backward compatible and optional inclusion round-trips exact pinned appearance', async () => {
    const definition = solution(), old = { solution: definition, contents: [] };
    assert.strictEqual((await packages.importPackage(await packages.exportPackage(old))).portableSettings, undefined);
    const catalog = t.defaultThemeCatalog(), pinned = t.initialSolutionTheme(definition.id, catalog);
    pinned.base.tokens.padding = 19; pinned.overrides = { primaryColor: '#112233', gap: 13 };
    const settings = { formatVersion: 1, themes: catalog, managedColumns: { formatVersion: 1, revision: 8, columns: [column()] }, solutionTheme: pinned };
    settings.managedColumns.columns[0].field.type = 'DateTime';
    settings.managedColumns.columns[0].field.dateTimeFormat = 'dateOnly';
    settings.managedColumns.columns[0].field.indexed = true;
    settings.managedColumns.columns[0].field.required = true;
    const imported = await packages.importPackage(await packages.exportPackage({ ...old, portableSettings: settings }));
    assert.deepStrictEqual(copy(imported.portableSettings), copy(settings));
    assert.deepStrictEqual(copy(t.resolveTheme(imported.portableSettings.solutionTheme)), copy(t.resolveTheme(pinned)));
    assert.strictEqual((await packages.importPackage(await packages.exportPackage(old))).portableSettings, undefined);
    await assert.rejects(packages.exportPackage({ ...old, portableSettings: { ...settings, solutionTheme: { ...pinned, solutionId: 'other-solution' } } }), /match/);
  });
  test('portable settings reject destination-local bindings at every schema boundary and unknown ZIP entries', async () => {
    const valid = { formatVersion: 1, themes: t.defaultThemeCatalog(), managedColumns: { formatVersion: 1, revision: 0, columns: [column()] } };
    for (const key of ['targets', 'powerPlatform', 'environments', 'workers', 'storage', 'access', 'credentials']) {
      assert.throws(() => p.importPortableSettings(JSON.stringify({ ...valid, [key]: { secret: 'never-portable' } })), /Unsupported/);
    }
    const changed = copy(valid); changed.managedColumns.columns[0].field.credentials = 'bad';
    assert.throws(() => p.validatePortableSettings(changed), /unsupported/i);
    changed.managedColumns.columns[0].field = copy(valid.managedColumns.columns[0].field);
    changed.managedColumns.columns[0].site.webUrl = 'https://user:password@source.example/sites/schema';
    assert.throws(() => p.validatePortableSettings(changed), /reference web/i);
    const zip = new (require('jszip'))();
    zip.file('solution.json', JSON.stringify(solution()), { createFolders: false });
    zip.file('targets.json', '{}', { createFolders: false });
    await assert.rejects(packages.importPackage(await zip.generateAsync({ type: 'uint8array', compression: 'STORE' })), /Unexpected/);
  });
  test('portable settings explicit choices preserve destination entries, immutable identities and monotonic revisions', () => {
    const current = destination(), incoming = copy(current);
    incoming.themes.revision = 80; incoming.themes.themes[0].revision = 70;
    incoming.themes.themes[0].tokens.gap = 17;
    incoming.managedColumns.revision = 1; incoming.managedColumns.columns[0].retired = true;
    incoming.managedColumns.columns.push(column('b', 'NewPortableColumn'));
    current.solutionTheme = t.initialSolutionTheme(solution().id, current.themes); current.solutionTheme.revision = 90;
    incoming.solutionTheme = copy(current.solutionTheme); incoming.solutionTheme.revision = 1;
    incoming.solutionTheme.overrides = { gap: 21 };
    const value = { formatVersion: 1, ...incoming };
    const baseline = JSON.stringify(current);
    assert.throws(() => p.planPortableSettings(value, current, []), /explicitly/);
    const keep = p.planPortableSettings(value, current, choose(value, current, 'keep'));
    assert.deepStrictEqual(copy(keep.changed), { themes: false, managedColumns: false, solutionTheme: false });
    const plan = p.planPortableSettings(value, current, choose(value, current));
    assert.strictEqual(plan.next.themes.revision, 81); assert.strictEqual(plan.next.themes.themes[0].revision, 71);
    assert.strictEqual(plan.next.managedColumns.revision, 11);
    assert.strictEqual(plan.next.solutionTheme.revision, 91);
    assert.strictEqual(t.resolveTheme(plan.next.solutionTheme).tokens.gap, 21);
    assert.strictEqual(plan.next.managedColumns.columns[0].retired, true);
    assert.deepStrictEqual(copy(plan.next.managedColumns.columns[0].site), copy(current.managedColumns.columns[0].site));
    assert.strictEqual(JSON.stringify(current), baseline, 'Preview must not mutate saved definitions');
    const omitted = { formatVersion: 1, managedColumns: { formatVersion: 1, revision: 1, columns: [column('b', 'NewPortableColumn')] } };
    assert.strictEqual(p.planPortableSettings(omitted, current, choose(omitted, current)).next.managedColumns.columns.length, 2);
    for (const mutate of [c => { c.field.type = 'Number'; }, c => { c.field.internalName = 'Renamed'; },
      c => { c.site.fieldId = '22222222-2222-4222-8222-222222222222'; }, c => { c.site.webUrl += '/changed'; }]) {
      const invalid = copy(value); mutate(invalid.managedColumns.columns[0]);
      assert(p.previewPortableSettings(invalid, current).some(row => row.status === 'blocked'));
      assert.throws(() => p.planPortableSettings(invalid, current, choose(invalid, current)), /identity|provenance/i);
    }
  });
  test('portable settings global active theme changes are separate explicit choices and revision overflow fails safely', () => {
    const current = destination(), themes = copy(current.themes), second = copy(themes.themes[0]);
    second.id = 'second-theme'; second.name = 'Second Theme'; themes.themes.push(second); themes.activeThemeId = second.id;
    const value = { formatVersion: 1, themes }, choices = choose(value, current);
    choices.find(row => row.key === 'activeTheme').action = 'keep';
    assert.strictEqual(p.planPortableSettings(value, current, choices).next.themes.activeThemeId, current.themes.activeThemeId);
    choices.find(row => row.key === 'theme:second-theme').action = 'keep';
    choices.find(row => row.key === 'activeTheme').action = 'import';
    assert.throws(() => p.planPortableSettings(value, current, choices), /existing active/);
    current.managedColumns.revision = 2147483647;
    const columns = { formatVersion: 1, managedColumns: { formatVersion: 1, revision: 1, columns: [column('b', 'NewPortableColumn')] } };
    assert.throws(() => p.planPortableSettings(columns, current, choose(columns, current)), /revision limit/);
  });
  test('portable settings review is read-only, requires confirmation and rejects changed destination settings before writes', async () => {
    const h = harness(), value = { formatVersion: 1, managedColumns: { formatVersion: 1, revision: 5, columns: [column()] } };
    const preview = await h.s.reviewPortableSettings(value);
    assert.strictEqual(h.writes.length, 0);
    await assert.rejects(h.s.importReviewedPortableSettings(preview, true), /not confirmed/);
    const reviewed = await h.s.reviewPortableSettings(value, preview.rows.map(row => ({ key: row.key, action: 'import' })));
    await assert.rejects(h.s.importReviewedPortableSettings(reviewed, false), /not confirmed/);
    h.records['managed-columns.json'] = { value: { formatVersion: 1, revision: 2, columns: [] }, etag: '"changed"' };
    await assert.rejects(h.s.importReviewedPortableSettings(reviewed, true), /review changed/);
    assert.strictEqual(h.writes.length, 0);
    const fresh = await h.s.reviewPortableSettings(value, reviewed.choices);
    await h.s.importReviewedPortableSettings(fresh, true);
    assert.deepStrictEqual(h.writes, ['managed-columns.json']);
    assert.strictEqual(h.records['managed-columns.json'].value.revision, 6);
    assert.deepStrictEqual(h.records['managed-columns.json'].value.columns[0].site, value.managedColumns.columns[0].site);
  });
  test('portable settings export selection excludes unrelated global files and reports partial readback failures without replay', async () => {
    const h = harness(), reads = [];
    h.s.platformRecord = async name => { reads.push(name); return { etag: '' }; };
    const value = await h.s.exportedPortableSettings(undefined, true, false, false);
    assert.deepStrictEqual(Object.keys(value).sort(), ['formatVersion', 'themes']);
    assert.deepStrictEqual(reads, ['themes.json']);
    const incoming = copy(value); incoming.themes.themes[0].tokens.gap = 15;
    const preview = await h.s.reviewPortableSettings(incoming);
    const review = await h.s.reviewPortableSettings(incoming, preview.rows.map(row => ({ key: row.key, action: 'import' })));
    await assert.rejects(h.s.importReviewedPortableSettings(review, true), /partially saved.*Themes/);
    assert.deepStrictEqual(h.writes, ['themes.json']);
  });
  test('portable settings selected historical release exports its exact snapshot appearance rather than current draft or release', async () => {
    const h = harness(), definition = solution(), id = definition.id;
    const stored = { definition, rowId: 7, draftEtag: '"draft"', currentRelease: 'release-current', runId: '' };
    h.s.load = async () => stored;
    const historical = t.initialSolutionTheme(id, t.defaultThemeCatalog());
    historical.revision = 7; historical.base.revision = 3; historical.base.tokens.padding = 23;
    historical.overrides = { primaryColor: '#113355', gap: 19 };
    const pinned = t.resolveTheme(historical);
    h.records['theme-release-' + id + '-release-history.json'] = {
      value: { formatVersion: 1, solutionId: id, releaseId: 'release-history', theme: copy(pinned) }, etag: '"historical"'
    };
    const current = t.initialSolutionTheme(id, t.defaultThemeCatalog());
    current.revision = 42; current.overrides = { primaryColor: '#FFAA11', gap: 2 };
    h.records['theme-' + id + '.json'] = { value: copy(current), etag: '"current"' };
    h.records['theme-release-' + id + '-release-current.json'] = {
      value: { formatVersion: 1, solutionId: id, releaseId: 'release-current', theme: t.resolveTheme(current) }, etag: '"current-release"'
    };
    const exported = await h.s.exportedPortableSettings(stored, true, false, true, 'release-history');
    assert.deepStrictEqual(copy(t.resolveTheme(exported.solutionTheme)), copy(pinned));
    assert.deepStrictEqual(copy(exported.solutionTheme.overrides), {}, 'Historical snapshots contain resolved tokens, exported as a complete pinned baseline');
    const selectedDefinition = { ...definition, releaseId: 'release-history' };
    const imported = await packages.importPackage(await packages.exportPackage({
      solution: selectedDefinition, contents: [], portableSettings: exported
    }));
    assert.deepStrictEqual(copy(t.resolveTheme(imported.portableSettings.solutionTheme)), copy(pinned));
    const draft = await h.s.exportedPortableSettings({ ...stored, currentRelease: 'release-history' }, false, false, true);
    assert.deepStrictEqual(copy(draft.solutionTheme), copy(current), 'Spoofing currentRelease must not implicitly choose a snapshot');
    const latestRelease = await h.s.exportedPortableSettings(stored, false, false, true, 'release-current');
    assert.deepStrictEqual(copy(t.resolveTheme(latestRelease.solutionTheme)), copy(t.resolveTheme(current)));
    await assert.rejects(h.s.exportedPortableSettings(stored, false, false, true, 'release-without-theme'), /no saved theme snapshot/);
    assert.deepStrictEqual(h.writes, [], 'Exporting snapshots must not mutate destination theme settings');
    const mismatched = copy(pinned); mismatched.solutionId = 'different-solution';
    assert.throws(() => p.portableSolutionThemeFromSnapshot(mismatched, id), /match/);
  });
  test('portable settings export options and actions have separate wrapping rows while retaining selection and disabled behavior', () => {
    const React = require('react'), Panel = load('components/PortableSettingsPanel').PortableSettingsPanel;
    const panel = new Panel({ store: {}, disabled: false, stored: { definition: solution() },
      execute: action => action(), renderButton: (label, icon, action, disabled) =>
        React.createElement('button', { onClick: action, disabled }, label) });
    panel.setState = update => Object.assign(panel.state, update);
    const controls = () => panel.render().props.children.find(child => child && child.type === 'div');
    const groups = () => controls().props.children.filter(child => child && child.props.className === 'sim-toolbar');
    assert.strictEqual(groups().length, 2);
    const options = groups()[0].props.children.filter(Boolean);
    assert.strictEqual(options.length, 3);
    assert(options.every(option => option.type === 'label' && option.props.className === 'sim-check'));
    const actions = () => groups()[1].props.children.filter(Boolean);
    assert(actions().every(action => action.type === 'button'));
    assert.strictEqual(actions()[0].props.disabled, false);
    options.forEach(option => option.props.children[0].props.onChange({ currentTarget: { checked: false } }));
    assert.strictEqual(actions()[0].props.disabled, true);
    assert.strictEqual(actions()[1].props.disabled, false);
    panel.props = { ...panel.props, disabled: true };
    assert(actions().every(action => action.props.disabled));
  });
  test('portable settings rendered panel has explicit unselected conflict choices and no Apply action before review', async () => {
    const React = require('react'), Panel = load('components/PortableSettingsPanel').PortableSettingsPanel, h = harness();
    const value = { formatVersion: 1, themes: t.defaultThemeCatalog() }; value.themes.themes[0].tokens.gap = 12;
    const panel = new Panel({ store: h.s, disabled: false, imported: value,
      execute: action => action(), renderButton: (label, icon, action, disabled) =>
        React.createElement('button', { onClick: action, disabled, style: { display: 'inline-flex', alignItems: 'center', justifyContent: 'center' } }, label) });
    panel.setState = update => { panel.state = { ...panel.state, ...(typeof update === 'function' ? update(panel.state) : update) }; };
    panel.mounted = true; await panel.loadPreview(value);
    const html = htmlOf(panel.render());
    assert(html.includes('Choose An Action')); assert(html.includes('Keep Destination')); assert(html.includes('Import Definition'));
    assert(!html.includes('Import Reviewed Settings')); assert(html.includes('align-items:center')); assert(html.includes('justify-content:center'));
    assert.strictEqual(h.writes.length, 0);
    panel.componentWillUnmount();
  });
};

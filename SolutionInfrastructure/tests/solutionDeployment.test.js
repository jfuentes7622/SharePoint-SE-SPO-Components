'use strict';
module.exports = function ({ test, assert, load, dataDefinition, portablePageDefinition, dialogHarness, htmlOf }) {
  const engine = load('engine'), deployment = load('solutionDeployment'), React = require('react');
  const Panel = load('components/SolutionDeploymentPanel').SolutionDeploymentPanel;
  function harness() {
    const definition = dataDefinition();
    definition.pages = portablePageDefinition().pages;
    definition.documents = [{ id: engine.newId(), contentId: engine.newId(), asset: true,
      revision: 1, name: 'logo.png', category: 'Solution Asset', description: '', uploaded: '2026-01-01T00:00:00.000Z',
      size: 1, sha256: 'a'.repeat(64) }];
    definition.releaseId = '';
    const snapshot = engine.clone(definition); snapshot.releaseId = 'published-one';
    const target = (id, environment) => ({ id: id.repeat(32), label: environment, environment,
      solutionId: definition.id, storage: {}, registry: 'registry',
      destination: { url: 'https://farm.example/sites/' + environment.toLowerCase(), siteId: id, webId: id } });
    const targets = [target('a', 'Dev'), target('b', 'Test'), target('c', 'Production')];
    const calls = [], journals = [], states = {};
    let defaultTargetId = targets[0].id, failure = '', sourceChanged = false, changePagesDuringData = false;
    const stored = context => ({ rowId: 7, definition: engine.clone(definition), currentRelease: snapshot.releaseId,
      bindings: [], groupMappings: {}, targetContext: context, runId: '' });
    const source = { webUrl: targets[0].destination.url, targetContext: targets[0],
      load: async () => stored(targets[0]), release: async () => {
        const result = engine.clone(snapshot); if (sourceChanged) result.releaseId = 'changed'; return result;
      },
      deploymentTargets: async () => targets,
      deploymentTargetSettings: async () => ({ defaultTargetId }),
      writeSolutionDeploymentJournal: async report => { journals.push(engine.clone(report)); return String(journals.length); },
      forTarget: async context => {
        const state = states[context.id] || (states[context.id] = { infrastructure: false, assets: false, data: false, pages: false });
        const report = kind => ({ id: kind + '-child', status: 'Succeeded', operations: [] });
        const run = async (kind, callback) => {
          calls.push(context.label + ':' + kind); callback(report(kind));
          if (failure === context.label + ':' + kind) throw new Error('simulated retained phase lock');
          state[kind] = true; return report(kind);
        };
        const infrastructure = () => ({ target: context.destination.url, solution: snapshot, blockers: [], issues: [],
          operations: state.infrastructure ? [] : [{ key: 'create-list', label: 'Create solution list' }],
          fingerprint: 'infrastructure-' + state.infrastructure });
        const assets = () => ({ target: context.destination.url, solution: snapshot, folder: '/SiteAssets/ABCAssets',
          blockers: [], warnings: [], references: [], assets: [{ document: snapshot.documents[0],
            url: '/SiteAssets/ABCAssets/logo.png', exists: state.assets }], fingerprint: 'assets-' + state.assets });
        const pages = () => ({ target: context.destination.url, solution: snapshot, blockers: [], warnings: [], controls: [],
          pages: [{ id: 'page', url: new URL(context.destination.url).pathname + '/SitePages/Solution/Home.aspx', exists: state.pages,
            action: state.pages ? 'Unchanged' : 'Create', etag: state.pageEtag || '', values: {} }], fingerprint: 'pages-' + state.pages });
        const data = () => ({ target: context.destination.url, environment: context.environment, solution: snapshot,
          blockers: [], excluded: [], productionSamples: false,
          operations: [{ datasetId: 'countries', rowId: 'us', action: state.data ? 'Skip' : 'Create' }],
          fingerprint: 'data-' + state.data });
        return { webUrl: context.destination.url, targetContext: context, load: async () => stored(context),
          release: source.release, compare: async () => infrastructure(), reviewAssets: async () => assets(),
          validatePages: async () => pages(), reviewPages: async () => pages(), reviewData: async () => data(),
          applyReviewedPlan: async (value, plan, resolutions, cleanup, confirmation, callback) => run('infrastructure', callback),
          deployAssets: async (value, plan, confirmation, callback) => run('assets', callback),
          deployData: async (value, plan, samples, confirmation, callback) => {
            const result = await run('data', callback);
            if (changePagesDuringData) { state.pageEtag = '"concurrent-page-edit"'; }
            return result;
          },
          deployPages: async (value, plan, updates, confirmation, callback) => run('pages', callback) };
      }
    };
    return { source, stored: stored(targets[0]), snapshot, definition, targets, calls, journals, states,
      fail: value => { failure = value; }, changeSource: () => { sourceChanged = true; },
      editPagesDuringData: () => { changePagesDuringData = true; },
      defaultTo: value => { defaultTargetId = value; } };
  }
  const approval = review => ({ acknowledged: true, confirmation: review.solution.name,
    productionSamples: false, updatePages: false, security: false });
  test('whole solution review is read-only and selection excludes the default Dev target', async () => {
    const h = harness();
    await assert.rejects(() => deployment.reviewSolutionDeployment(h.source, h.stored, []), /Select one/);
    await assert.rejects(() => deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[0].id]), /other than/);
    await assert.rejects(() => deployment.reviewSolutionDeployment(h.source, h.stored, ['unknown']), /registered/);
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]);
    assert.strictEqual(reviewed.targets.length, 1); assert.strictEqual(reviewed.targets[0].context.environment, 'Test');
    assert.strictEqual(reviewed.targets[0].deferredData, true);
    assert.deepStrictEqual(h.calls, []); assert.deepStrictEqual(h.journals, []);
  });
  test('whole solution deployment runs only selected destinations in dependency order and verifies them', async () => {
    const h = harness();
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]);
    const report = await deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {});
    assert.strictEqual(report.status, 'Succeeded');
    assert.deepStrictEqual(h.calls, ['Test:infrastructure', 'Test:assets', 'Test:data', 'Test:pages']);
    assert(report.operations.every(operation => operation.status === 'Succeeded'));
    assert.strictEqual(h.journals[h.journals.length - 1].status, 'Succeeded');
    assert(h.journals[h.journals.length - 1].solutionDeployment.targets[0].phases.some(phase => phase.runId === 'data-child'));
    assert(!h.states[h.targets[2].id]);
  });
  test('whole solution failure retains phase evidence and never starts remaining phases or checked destinations', async () => {
    const h = harness(); h.fail('Test:data');
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id, h.targets[2].id]);
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {}), /Remaining phases and targets/);
    assert.deepStrictEqual(h.calls, ['Test:infrastructure', 'Test:assets', 'Test:data']);
    const last = h.journals[h.journals.length - 1];
    assert.strictEqual(last.status, 'Failed');
    assert.strictEqual(last.solutionDeployment.targets[0].phases[2].status, 'Uncertain');
    assert.strictEqual(last.solutionDeployment.targets[0].phases[2].runId, 'data-child');
    assert(last.solutionDeployment.targets[1].phases.every(phase => phase.status === 'Pending'));
  });
  test('whole solution reports pending external native import rather than claiming successful Power Platform runtime deployment', async () => {
    const h = harness();
    h.snapshot.powerPlatform = [{ id: 'a'.repeat(32) }];
    h.definition.powerPlatform = engine.clone(h.snapshot.powerPlatform);
    h.stored.definition.powerPlatform = engine.clone(h.snapshot.powerPlatform);
    const review = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]);
    const report = await deployment.deploySolution(h.source, h.stored, review, approval(review), () => {});
    assert.strictEqual(report.status, 'AwaitingPowerPlatform');
    assert.deepStrictEqual(h.calls, ['Test:infrastructure', 'Test:assets', 'Test:data', 'Test:pages']);
    assert(report.operations.some(operation => operation.status === 'AwaitingExternalImport'));
    assert.strictEqual(report.solutionDeployment.targets[0].phases.slice(-1)[0].kind, 'PowerPlatform');
    assert(report.warnings.some(warning => warning.includes('runtime verification')));
  });
  test('checking multiple destinations runs each selected target sequentially without deploying Dev', async () => {
    const h = harness();
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id, h.targets[2].id]);
    const report = await deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {});
    assert.strictEqual(report.status, 'Succeeded');
    assert.deepStrictEqual(h.calls, ['Test:infrastructure', 'Test:assets', 'Test:data', 'Test:pages',
      'Production:infrastructure', 'Production:assets', 'Production:data', 'Production:pages']);
    assert(!h.states[h.targets[0].id]);
  });
  test('whole solution does not overwrite pages edited during earlier deployment phases', async () => {
    const h = harness(); h.editPagesDuringData();
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]);
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {}), /pages or installed controls changed/);
    assert.deepStrictEqual(h.calls, ['Test:infrastructure', 'Test:assets', 'Test:data']);
    assert.strictEqual(h.journals[h.journals.length - 1].status, 'Failed');
  });
  test('whole solution requires explicit separate approval before deploying sample rows to Production', async () => {
    const h = harness();
    h.definition.dataSets[0].purpose = h.snapshot.dataSets[0].purpose = 'sample';
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[2].id]);
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {}), /separate explicit approval/);
    assert.deepStrictEqual(h.calls, []);
    const accepted = approval(reviewed); accepted.productionSamples = true;
    assert.strictEqual((await deployment.deploySolution(h.source, h.stored, reviewed, accepted, () => {})).status, 'Succeeded');
  });
  test('whole solution rejects snapshot drift, edited reviews and missing explicit approval before writes', async () => {
    const h = harness(), reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]);
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, reviewed,
      Object.assign(approval(reviewed), { acknowledged: false }), () => {}), /authorize/);
    const edited = engine.clone(reviewed); edited.targets[0].context.environment = 'Production';
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, edited, approval(edited), () => {}), /authorize/);
    h.changeSource();
    await assert.rejects(() => deployment.deploySolution(h.source, h.stored, reviewed, approval(reviewed), () => {}), /changed|Publish/);
    assert.deepStrictEqual(h.calls, []); assert.deepStrictEqual(h.journals, []);
  });
  test('whole solution checks environment-specific datasets and rejects non-Dev legacy defaults', async () => {
    const h = harness();
    h.definition.dataSets[0].environments = ['Dev', 'Test']; h.snapshot.dataSets[0].environments = ['Dev', 'Test'];
    const reviewed = await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id, h.targets[2].id]);
    assert.deepStrictEqual(Array.from(reviewed.targets[0].included), ['Countries']);
    assert.deepStrictEqual(Array.from(reviewed.targets[1].excluded), ['Countries']);
    h.defaultTo(h.targets[2].id);
    await assert.rejects(() => deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id]), /Dev target/);
    h.defaultTo(undefined);
    assert.strictEqual((await deployment.reviewSolutionDeployment(h.source, h.stored, [h.targets[1].id])).targets.length, 1);
  });
  test('whole deployment keeps its execute button visible and starts with no destination or Production preselected', () => {
    const h = harness(), component = dialogHarness(Panel, { store: h.source, stored: h.stored, targets: h.targets,
      defaultTargetId: h.targets[0].id, disabled: false, buttonDisplayMode: 'text', onBusy: () => {} });
    const html = htmlOf(React.createElement(Panel, component.props));
    assert(html.includes('Deploy Reviewed Solution')); assert(html.includes('Review Selected Solution Deployments'));
    assert(!html.includes('Dev | Dev')); assert(html.includes('Production'));
    assert.deepStrictEqual(Array.from(component.state.selected), []);
    component.state.selected = [h.targets[1].id]; component.state.review = {};
    component.componentWillReceiveProps(Object.assign({}, component.props, { defaultTargetId: h.targets[1].id }));
    assert.deepStrictEqual(Array.from(component.state.selected), []); assert.strictEqual(component.state.review, undefined);
  });
};

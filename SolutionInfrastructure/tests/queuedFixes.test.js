'use strict';
module.exports = function ({ test, assert, load, e, store, solution, binding, listId, fieldId, target,
  managerHarness, savedDefinition, buttonByLabel, controlByLabel, htmlOf, uiStrings, dataDefinition, dataAdapterHarness, pageAdapterHarness }) {
  const otherId = '92345678-1234-1234-1234-123456789012';
  function inventoryHarness() {
    const s = store(), definition = solution(), reads = [];
    let relevantSchema = '<Field Name="Title" Type="Text" />';
    const rows = [
      { Id: listId, Title: 'WFM Requests', BaseTemplate: 100, EnableVersioning: true, Description: '',
        RootFolder: { ServerRelativeUrl: '/sites/test/Lists/WFMRequests' }, ItemCount: 0 },
      { Id: otherId, Title: 'Another One', BaseTemplate: 100, Description: '',
        RootFolder: { ServerRelativeUrl: '/sites/test/Lists/AnotherOne' }, ItemCount: 0 }
    ];
    s.lists = async () => rows;
    s.preflight = async () => {};
    s.release = async () => e.clone(definition);
    s.collection = async path => {
      reads.push(path);
      if (path.includes('$filter=TypeAsString')) {
        return [{ Id: fieldId, InternalName: 'Incoming', Title: 'Incoming', TypeAsString: 'Lookup', LookupList: '{' + listId + '}', LookupField: 'Title' }];
      }
      if (!path.endsWith('/fields')) { return []; }
      return [{ Id: fieldId, InternalName: path.includes(otherId) ? 'LinkTitleNoMenu' : 'Title', Title: 'Title',
        TypeAsString: 'Computed', SchemaXml: path.includes(otherId) ? '<!DOCTYPE Field><Field />' : relevantSchema }];
    };
    const stored = savedDefinition(definition); stored.bindings = [binding()];
    return { s, definition, stored, rows, reads, malformed: () => { relevantSchema = '<!DOCTYPE Field><Field />'; } };
  }
  test('Compare isolates unrelated malformed field schemas but retains global collisions and registered identities', async () => {
    const h = inventoryHarness();
    const plan = await h.s.compare(h.stored, false);
    assert.strictEqual(plan.solution.id, h.definition.id);
    assert(!h.reads.some(path => path.includes(otherId)));
    const state = await h.s.inventory(undefined, { solution: h.definition, bindings: h.stored.bindings, captures: [], cleanup: false });
    assert(state.some(value => value.id === otherId && value.title === 'Another One' && value.fields.length === 0));
    const collision = e.clone(h.definition); collision.resources[0].url = 'Lists/AnotherOne';
    const collisionPlan = e.makePlan(collision, target, state, [], false);
    assert(collisionPlan.issues.some(issue => issue.code === 'unowned' && issue.actualId === otherId));
    h.malformed();
    await assert.rejects(() => h.s.compare(h.stored, false), /WFM Requests.*field "Title"/);
  });
  test('cleanup retains incoming lookups without parsing unrelated XML and pending captures remain detailed', async () => {
    const h = inventoryHarness();
    const state = await h.s.inventory(undefined, { solution: h.definition, bindings: h.stored.bindings, captures: [], cleanup: true });
    assert.strictEqual(state.find(value => value.id === otherId).fields[0].lookupList, '{' + listId + '}');
    assert(h.reads.some(path => path.includes(otherId) && path.includes('$filter=TypeAsString')));
    await assert.rejects(() => h.s.inventory(undefined, {
      solution: h.definition, bindings: h.stored.bindings, captures: [{ resourceId: 'requests', listId: otherId }], cleanup: false
    }), /Another One.*LinkTitleNoMenu/);
    await assert.rejects(() => h.s.inventory([otherId]), /Another One.*LinkTitleNoMenu/);
  });
  test('published-data review uses scoped Compare inventory and fails loudly only for relevant malformed schemas without writes', async () => {
    const inventory = inventoryHarness(), h = dataAdapterHarness();
    h.s.inventory = (...args) => inventory.s.inventory(...args);
    h.s.compare = load('SharePointStore').SharePointStore.prototype.compare.bind(h.s);
    const plan = await h.s.reviewData(h.stored);
    assert(plan.operations.length > 0);
    assert(!inventory.reads.some(path => path.includes(otherId)));
    assert.strictEqual(h.writes.length, 0);
    inventory.malformed();
    await assert.rejects(() => h.s.reviewData(h.stored), /WFM Requests.*field "Title"/);
    assert.strictEqual(h.writes.length, 0);
  });
  test('native computed display expressions accept nested Field elements but reject multiple schema roots', async () => {
    const h = inventoryHarness();
    h.s.collection = async path => path.endsWith('/fields') ? [{
      Id: fieldId, InternalName: 'LinkTitleNoMenu', Title: 'Title', TypeAsString: 'Computed', ReadOnlyField: true,
      SchemaXml: '<Field Type="Computed"><FieldRefs><FieldRef Name="Title" /></FieldRefs><DisplayPattern>' +
        '<HTML><![CDATA[<a href="]]></HTML><Field Name="FileRef" /><HTML><![CDATA[">]]></HTML>' +
        '<Field Name="Title" HTMLEncode="TRUE" /><HTML><![CDATA[</a>]]></HTML></DisplayPattern></Field>'
    }] : [];
    const result = await h.s.inventory([listId]);
    assert.deepStrictEqual(Array.from(result[0].fields[0].references), ['Title']);
    assert.strictEqual(result[0].fields[0].protected, true);
    h.s.collection = async path => path.endsWith('/fields') ?
      [{ Id: fieldId, InternalName: 'Bad', SchemaXml: '<Field /><Field />' }] : [];
    await assert.rejects(() => h.s.inventory([listId]), /invalid field schema/);
  });
  test('published-page review and environment observations never parse unrelated list schemas', async () => {
    const inventory = inventoryHarness(), h = pageAdapterHarness();
    const published = await h.s.release(h.stored);
    published.resources = e.clone(inventory.definition.resources);
    h.s.release = async () => e.clone(published);
    h.stored.bindings = e.clone(inventory.stored.bindings);
    h.s.inventory = (...args) => inventory.s.inventory(...args);
    h.s.compare = load('SharePointStore').SharePointStore.prototype.compare.bind(h.s);
    const plan = await h.s.reviewPages(h.stored);
    assert(plan.pages.length > 0);
    assert(!inventory.reads.some(path => path.includes(otherId)));
    await h.s.observation(h.stored);
    assert(!inventory.reads.some(path => path.includes(otherId)));
    assert.strictEqual(h.writes.length, 0);
    inventory.malformed();
    await assert.rejects(() => h.s.reviewPages(h.stored), /WFM Requests.*field "Title"/);
    assert.strictEqual(h.writes.length, 0);
  });
  test('Abbreviation and Name Decoration share the native naming lock even without assets', async () => {
    const definition = solution(), stored = savedDefinition(definition), s = store();
    s.isNamingLocked = async () => true;
    for (const change of [value => { value.abbreviation = 'NEW'; }, value => { value.naming = 'suffix'; }]) {
      const imported = e.clone(definition); change(imported);
      await assert.rejects(() => s.save(imported, stored), /Solution naming cannot change/);
    }
    const component = managerHarness(definition); component.state.stored = stored;
    for (const locked of [true, false]) {
      component.namingLocked = () => locked;
      const tree = component.renderSolution();
      assert.strictEqual(!!controlByLabel(tree, uiStrings.Abbreviation, 'input').props.disabled, locked);
      assert.strictEqual(!!controlByLabel(tree, uiStrings.Naming, 'select').props.disabled, locked);
    }
  });
  test('missing lookup dataset imports give exact navigation, setting and key guidance with row/column context', () => {
    const data = load('dataEngine'), definition = dataDefinition(true);
    const dataset = definition.dataSets.find(value => Object.keys(value.lookupDataSets).length);
    const resource = definition.resources.find(value => value.id === dataset.resourceId);
    const lookup = resource.fields.find(value => value.type === 'Lookup');
    dataset.lookupDataSets = {};
    for (const csv of [true, false]) {
      const source = csv ? 'Code,' + lookup.internalName + '\nNY,US\n' : JSON.stringify([{ Code: 'NY', [lookup.internalName]: 'US' }]);
      const parsed = data.parseDataImport(source, csv);
      for (const run of [() => data.importDataRows(source, csv, definition, dataset),
        () => data.mappedDataRows(parsed, data.autoDataMapping(parsed, definition, dataset), definition, dataset, false)]) {
        assert.throws(run, error => {
        for (const expected of ['row 1', 'column "' + lookup.title + '"', dataset.name, 'In Data',
          lookup.title + ' - Lookup Dataset', 'dropdown is empty', 'matching-key', 'not native SharePoint item IDs', 'no deployment is needed']) {
          assert(error.message.includes(expected), error.message);
        }
        return true;
        });
      }
    }
  });
  test('Deploy Reviewed Data stays visible and disabled before and after a failed read-only review', async () => {
    const h = dataAdapterHarness(), component = managerHarness(h.stored.definition, {
      environmentReady: true, environment: 'Dev', reviewData: async () => { throw new Error('Review failed'); }
    });
    component.state.stored = h.stored;
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    assert(htmlOf(component.renderData()).includes(uiStrings.DataDeployReviewRequired));
    await buttonByLabel(component.renderData(), uiStrings.DataReview).props.onClick();
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    assert.strictEqual(component.state.dataReview, undefined);
    const plan = await h.s.reviewData(h.stored);
    component.state.dataReview = plan; component.state.dataReviewContext = component.dataContextKey(); component.state.dataAcknowledged = true;
    assert(!buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    component.state.dataReview = Object.assign({}, plan, { target: 'https://farm.example/sites/other' });
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    component.state.dataReview = plan;
    await buttonByLabel(component.renderData(), uiStrings.DataReview).props.onClick();
    assert.strictEqual(component.state.dataReview, undefined);
    assert(buttonByLabel(component.renderData(), uiStrings.DataDeploy).props.disabled);
    assert.strictEqual(h.writes.length, 0);
  });
};

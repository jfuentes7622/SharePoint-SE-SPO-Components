module.exports = function ({ test, assert, e, load, recreationHarness, columnCopyHarness, managerHarness, htmlOf, uiStrings, field, liveField, fieldId }) {
  const d = load('deferredApply');
  const writes = h => h.events.filter(event => /^(POST:|MERGE:|DELETE:|write:)/.test(event));
  async function stagedRecreation(h) {
    const plan = await h.s.compare(h.saved, false);
    const issue = plan.issues.find(value => value.kind === 'field' && value.objectId === 'status');
    const preview = await h.s.resolutionPreviewStored(h.saved, plan, issue.key, false);
    const review = await h.s.reviewColumnRecreation(preview, 'requests', 'status', false);
    const staged = await h.s.stagePlanResolution(h.saved, plan, issue.key, 'recreate', false, undefined, review, true);
    return { plan, issue, review, staged };
  }
  async function secondColumn(h, type) {
    const desired = field('Other', type); desired.id = 'other';
    if (type === 'Choice') { desired.choices = ['Ready', 'Done']; }
    h.definition.resources[0].fields.push(desired);
    const actual = liveField(field('Other')); actual.id = '99999999-1111-2222-3333-123456789012';
    h.actual.fields.push(actual);
    h.items.forEach(item => { item.Other = item.Status; });
    const bindings = JSON.parse(h.registry.Bindings);
    bindings[0].fields.other = { id: actual.id, name: 'Other' };
    h.registry.Bindings = JSON.stringify(bindings);
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.definition, h.saved.draftEtag);
    await h.refresh(); h.events.length = 0;
  }
  function journalInventory(h) {
    const counts = { SIMSolutions: 1, SIMDefinitions: 1, SIMRuns: 0, SIMDocuments: 0 };
    const storage = Object.create(h.s);
    storage.lists = async () => Object.keys(counts).map((title, index) => ({
      Id: 'aaaaaaaa-1111-2222-3333-' + String(index + 1).padStart(12, '0'), Title: title,
      Description: '[SPS-SIM:1:SIM] Solution Infrastructure storage',
      BaseTemplate: title === 'SIMSolutions' || title === 'SIMRuns' ? 100 : 101,
      EnableVersioning: true, ItemCount: counts[title],
      RootFolder: { ServerRelativeUrl: '/sites/test/' + title }
    }));
    storage.collection = async () => [];
    const nativeInventory = Object.getPrototypeOf(h.s).inventory.bind(storage);
    const inventory = h.s.inventory.bind(h.s);
    h.s.inventory = async () => (await inventory()).concat(await nativeInventory());
    const request = h.s.request.bind(h.s);
    h.s.request = async (path, method, body, etag) => {
      const result = await request(path, method, body, etag);
      if (path === "/web/lists/getByTitle('SIMRuns')/items" && method === 'POST') { counts.SIMRuns++; }
      return result;
    };
    const writeFile = h.s.writeFile.bind(h.s);
    h.s.writeFile = async (url, body, etag, ...metadata) => {
      const newReport = !!body.operations && !h.reports[url];
      const result = await writeFile(url, body, etag, ...metadata);
      if (newReport) { counts.SIMDefinitions++; }
      return result;
    };
    return counts;
  }
  for (const action of ['recreate', 'replace']) {
    test('native Manager journal item-count growth does not invalidate combined ' + action + ' reviews', async () => {
      const h = action === 'recreate' ? recreationHarness([]) : columnCopyHarness();
      const counts = journalInventory(h);
      const plan = await h.s.compare(h.saved, false);
      const issue = plan.issues.find(value => value.objectId === 'status');
      const review = action === 'recreate' ?
        await h.s.reviewColumnRecreation(h.saved, 'requests', 'status', false) :
        await h.s.reviewColumnCopy(h.saved, h.replacement, 'StatusReplacement');
      const choice = await h.s.stagePlanResolution(h.saved, plan, issue.key, action, false,
        action === 'replace' ? review : undefined, action === 'recreate' ? review : undefined, true);
      assert.strictEqual(writes(h).length, 0);
      const report = await h.s.applyReviewedPlan(h.saved, plan, [choice], false, h.definition.name, () => {});
      assert.strictEqual(report.status, 'Succeeded');
      assert(report.operations.every(operation => operation.status === 'Succeeded'));
      assert.strictEqual(counts.SIMRuns, 3);
      assert(counts.SIMDefinitions > 1);
      assert.strictEqual(h.registry.RunId, '');
      const native = (await h.s.inventory()).find(value => value.title === 'SIMRuns');
      assert.strictEqual(native.itemCount, counts.SIMRuns);
    });
  }
  test('real solution item-count drift during journal creation still retains the lock without deleting a column', async () => {
    const h = recreationHarness([]); journalInventory(h);
    const { plan, staged } = await stagedRecreation(h);
    const request = h.s.request.bind(h.s);
    h.s.request = async (path, method, body, etag) => {
      const result = await request(path, method, body, etag);
      if (path === "/web/lists/getByTitle('SIMRuns')/items" && method === 'POST') { h.actual.itemCount++; }
      return result;
    };
    const reports = [];
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name,
      report => reports.push(report)), /reviewed site changed while acquiring/);
    const parent = reports[reports.length - 1];
    assert.strictEqual(h.registry.RunId, parent.id);
    assert.strictEqual(parent.deferredApply.childRuns.length, 0);
    assert(parent.operations.every(operation => operation.status === 'Skipped'));
    assert(!h.events.some(event => event.startsWith('DELETE:')));
  });
  test('staging recreation, Keep and cancellation leaves native fields, items, registrations and draft unchanged', async () => {
    const h = recreationHarness([]);
    const original = e.clone(h.saved);
    const { plan, issue, staged } = await stagedRecreation(h);
    assert.strictEqual(staged.action, 'recreate');
    assert.strictEqual(writes(h).length, 0);
    assert.deepStrictEqual(h.saved, original);
    assert.strictEqual(h.actual.fields[0].type, 'Text');
    const keep = await h.s.stagePlanResolution(h.saved, plan, issue.key, 'keep', false);
    assert.strictEqual(keep.action, 'keep'); assert.strictEqual(writes(h).length, 0);
    const component = managerHarness(h.saved.definition, { stagePlanResolution: h.s.stagePlanResolution.bind(h.s) });
    component.state.stored = h.saved; component.state.plan = plan;
    component.state.resolution = { issue, action: 'recreate', recreation: staged.recreation };
    component.closeResolution();
    assert.strictEqual(component.state.resolution, undefined);
    assert.strictEqual(writes(h).length, 0);
  });
  test('missing registration exposes the actual-versus-published type and stages link-plus-recreation without writes', async () => {
    const h = recreationHarness([]);
    const bindings = JSON.parse(h.registry.Bindings); delete bindings[0].fields.status;
    h.registry.Bindings = JSON.stringify(bindings); await h.refresh();
    const { plan, issue, staged } = await stagedRecreation(h);
    assert.strictEqual(issue.code, 'registration');
    assert(issue.message.includes('Status (Text)')); assert(issue.message.includes('Status (Choice)'));
    assert(issue.message.includes('Registration alone cannot'));
    assert.strictEqual(writes(h).length, 0);
    const component = managerHarness(h.saved.definition); component.state.stored = h.saved; component.state.plan = plan;
    const markup = htmlOf(component.renderPlan());
    assert(markup.includes(uiStrings.ResolutionActionreplace));
    assert(markup.includes(uiStrings.ResolutionActionrecreate));
    const report = await h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(h.actual.fields[0].type, 'Choice');
    assert.strictEqual(h.registry.RunId, '');
  });
  test('registration-only and missing-registration choices expose subsequent constraint blockers before any metadata write', async () => {
    const h = recreationHarness(['Ready', 'Done']); h.definition.resources[0].fields[0].required = true;
    h.actual.fields[0].type = 'Choice'; h.actual.fields[0].choices = ['Ready', 'Done'];
    const bindings = JSON.parse(h.registry.Bindings); delete bindings[0].fields.status; h.registry.Bindings = JSON.stringify(bindings);
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.definition, h.saved.draftEtag); await h.refresh(); h.events.length = 0;
    let plan = await h.s.compare(h.saved, false); let issue = plan.issues.find(value => value.objectId === 'status');
    await assert.rejects(h.s.stagePlanResolution(h.saved, plan, issue.key, 'registration', false), /Registration repair alone/);
    assert.strictEqual(writes(h).length, 0);
    h.actual.fields = []; bindings[0].fields.status = { id: fieldId, name: 'Status' }; h.registry.Bindings = JSON.stringify(bindings); await h.refresh();
    plan = await h.s.compare(h.saved, false); issue = plan.issues.find(value => value.objectId === 'status');
    await assert.rejects(h.s.stagePlanResolution(h.saved, plan, issue.key, 'missing', false), /Registration repair alone/);
    assert.strictEqual(writes(h).length, 0);
  });
  test('staged choices display Pending Apply with Change/Clear and only valid choices resolve all issues on their column', async () => {
    const h = recreationHarness([]); const { plan, staged } = await stagedRecreation(h);
    const component = managerHarness(h.saved.definition);
    component.state.stored = h.saved; component.state.plan = plan; component.state.queuedResolutions = [staged];
    let markup = htmlOf(component.renderPlan());
    assert(markup.includes(uiStrings.ResolutionQueued)); assert(markup.includes(uiStrings.ResolutionChange)); assert(markup.includes(uiStrings.ResolutionClear));
    assert(!component.applyRequirements().includes(uiStrings.ApplyBlockersRequired));
    const extra = { ...staged.issue, key: 'other-setting', code: 'constraints', message: 'Constraint mismatch' };
    const expanded = { ...plan, issues: [...plan.issues, extra], blockers: [...plan.blockers, extra.message] };
    assert.strictEqual(d.unresolvedPlanBlockers(expanded, [staged]).length, 0);
    component.state.queuedResolutions = [];
    assert(component.applyRequirements().includes(uiStrings.ApplyBlockersRequired));
    markup = htmlOf(component.renderPlan()); assert(!markup.includes(uiStrings.ResolutionChange));
  });
  test('two recreated columns execute under exactly one Apply lock with separate durable child journals', async () => {
    const h = recreationHarness([]); journalInventory(h); await secondColumn(h, 'Choice');
    const plan = await h.s.compare(h.saved, false); const choices = [];
    for (const objectId of ['status', 'other']) {
      const issue = plan.issues.find(value => value.kind === 'field' && value.objectId === objectId);
      const review = await h.s.reviewColumnRecreation(h.saved, 'requests', objectId, false);
      choices.push(await h.s.stagePlanResolution(h.saved, plan, issue.key, 'recreate', false, undefined, review, true));
    }
    const lockWrites = []; const request = h.s.request;
    h.s.request = async (path, method, body, etag) => {
      if (path === h.s.registryPath(1) && method === 'MERGE') {
        const value = JSON.parse(body); if (Object.prototype.hasOwnProperty.call(value, 'RunId')) { lockWrites.push(value.RunId); }
      }
      return request(path, method, body, etag);
    };
    const report = await h.s.applyReviewedPlan(h.saved, plan, choices, false, ' ' + h.definition.name + ' ', () => {});
    assert.strictEqual(report.status, 'Succeeded');
    assert.deepStrictEqual(lockWrites, [report.id, '']);
    assert.strictEqual(report.deferredApply.childRuns.length, 3);
    for (const id of report.deferredApply.childRuns) {
      const child = Object.values(h.reports).find(value => value.id === id);
      assert(child); assert.strictEqual(child.parentRunId, report.id); assert.strictEqual(child.status, 'Succeeded');
    }
    assert(h.actual.fields.every(value => value.type === 'Choice'));
    assert.strictEqual(h.registry.LastApplied, 'snapshot');
  });
  test('two data-preserving replacements use fresh item ETags without invalidating the second approved mapping', async () => {
    const h = columnCopyHarness(); await secondColumn(h, 'Number');
    const plan = await h.s.compare(h.saved, false); const choices = [];
    for (const objectId of ['status', 'other']) {
      const issue = plan.issues.find(value => value.kind === 'field' && value.objectId === objectId);
      const replacement = { ...h.replacement, sourceFieldId: objectId, targetFieldId: e.newId() };
      const review = await h.s.reviewColumnCopy(h.saved, replacement, objectId + 'Replacement');
      choices.push(await h.s.stagePlanResolution(h.saved, plan, issue.key, 'replace', false, review));
    }
    assert.strictEqual(writes(h).length, 0);
    const report = await h.s.applyReviewedPlan(h.saved, plan, choices, false, h.definition.name, () => {});
    assert.strictEqual(report.status, 'Succeeded'); assert.strictEqual(report.deferredApply.needsPublish, true);
    assert.strictEqual(report.source, 'draft'); assert.strictEqual(report.releaseId, '');
    assert.strictEqual(report.deferredApply.baseReleaseId, 'snapshot');
    assert.deepStrictEqual(h.items.map(item => item.statusReplacement), [1, 2]);
    assert.deepStrictEqual(h.items.map(item => item.otherReplacement), [1, 2]);
    assert.strictEqual(h.registry.LastApplied, undefined); assert.strictEqual(h.registry.RunId, '');
  });
  test('changed recreation counts and changed replacement source values are rejected before acquiring a lock', async () => {
    const h = recreationHarness([]); const { plan, staged } = await stagedRecreation(h);
    h.actual.itemCount = 1; h.items.push({ Id: 1, Status: 'late', __metadata: { etag: '"late"', type: 'SP.Data.RequestsListItem' } });
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, () => {}), /changed|blockers/);
    assert.strictEqual(writes(h).length, 0); assert.strictEqual(h.registry.RunId, '');
    const copy = columnCopyHarness(); const copyPlan = await copy.s.compare(copy.saved, false);
    const issue = copyPlan.issues.find(value => value.objectId === 'status');
    const review = await copy.s.reviewColumnCopy(copy.saved, copy.replacement, 'StatusReplacement');
    const choice = await copy.s.stagePlanResolution(copy.saved, copyPlan, issue.key, 'replace', false, review);
    copy.items[0].Status = '99';
    await assert.rejects(copy.s.applyReviewedPlan(copy.saved, copyPlan, [choice], false, copy.definition.name, () => {}), /preview changed/);
    assert.strictEqual(writes(copy).length, 0);
  });
  test('lost child delete response keeps the parent lock and links a recoverable child reservation', async () => {
    const h = recreationHarness([]); const { plan, staged } = await stagedRecreation(h); h.loseDeleteResponse = true;
    const reports = [];
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, report => reports.push(report)), /lock retained/);
    const parent = reports[reports.length - 1]; assert.strictEqual(parent.status, 'Failed');
    assert.strictEqual(h.registry.RunId, parent.id); assert(parent.deferredApply.childRuns.length);
    const stored = await h.refresh(); const reservation = stored.definition.columnRecreations[0];
    assert(parent.deferredApply.childRuns.includes(reservation.reservation));
    const child = Object.values(h.reports).find(value => value.id === reservation.reservation);
    assert.strictEqual(child.parentRunId, parent.id);
    assert(parent.operations.some(value => value.key === 'infrastructure' && value.status === 'Skipped'));
    await h.recover();
    const resumed = await h.review();
    await h.commit(resumed);
    assert.strictEqual(h.registry.RunId, ''); assert.strictEqual(h.actual.fields[0].type, 'Choice');
  });
  test('unrelated native drift after a column step withholds remaining infrastructure writes', async () => {
    const h = recreationHarness([]); const { plan, staged } = await stagedRecreation(h);
    let changed = false;
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, report => {
      if (!changed && report.deferredApply.childRuns.length && Object.values(h.reports).some(value => value.parentRunId === report.id && value.status === 'Succeeded')) {
        h.actual.description = 'Unexpected concurrent change'; changed = true;
      }
    }), /Unreviewed site changes/);
    assert(h.registry.RunId); assert(!Object.values(h.reports).some(value => value.operationKind === 'InfrastructureStep'));
  });
  test('staged proof tampering and duplicate column choices cannot authorize writes', async () => {
    const h = recreationHarness([]); const { plan, staged } = await stagedRecreation(h);
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [{ ...staged, writersPaused: false }], false, h.definition.name, () => {}), /Staged resolutions/);
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged, staged], false, h.definition.name, () => {}), /Staged resolutions/);
    assert.strictEqual(writes(h).length, 0);
  });
  test('an already-started column operation permits explicit resume but never immediate unrelated row repairs', async () => {
    const h = recreationHarness([]); const { plan, issue } = await stagedRecreation(h);
    const component = managerHarness(h.saved.definition, {
      keepSiteDefinition: async () => { throw new Error('Unexpected immediate write'); }
    });
    component.state.stored = e.clone(h.saved);
    component.state.stored.definition.columnReplacements = [{ resourceId: 'requests', sourceFieldId: 'status', targetFieldId: e.newId() }];
    component.state.design = e.clone(component.state.stored.definition);
    component.state.plan = plan; component.state.resolution = { issue, action: 'keep' };
    await component.commitResolution(h.definition.name);
    assert.strictEqual(component.state.error, uiStrings.ResolutionFinishPending);
    assert.strictEqual(writes(h).length, 0);
  });
  async function securedHarness() {
    const h = recreationHarness([]);
    h.definition.security = { groups: [{ id: 'users', name: 'Users', description: '' }],
      profiles: [{ id: 'default', name: 'Default', mode: 'lockdown', grants: [{ groupId: 'users', permission: 'Read' }] }],
      defaultProfileId: 'default', overrides: [] };
    await h.s.writeFile(h.s.draftUrl(h.definition.id), h.definition, h.saved.draftEtag); await h.refresh(); h.events.length = 0;
    return h;
  }
  test('security preflight failures withhold every write and legacy Apply cannot bypass the reviewed coordinator', async () => {
    const h = await securedHarness(); const { plan, staged } = await stagedRecreation(h);
    h.s.security.verifyBeforeInfrastructure = async () => { throw new Error('ACL drift'); };
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, () => {}, { fingerprint: 'review' }), /ACL drift/);
    await assert.rejects(h.s.apply(h.saved, plan, false, h.definition.name, () => {}), /must be reviewed/);
    assert.strictEqual(writes(h).length, 0);
    const fresh = await securedHarness(); const approved = await fresh.s.compare(fresh.saved, false);
    fresh.saved.definition.notes = 'Unpublished change';
    await assert.rejects(fresh.s.applyReviewedPlan(fresh.saved, approved, [], false, fresh.definition.name, () => {}, { fingerprint: 'review' }), /Unpublished changes/);
    assert.strictEqual(writes(fresh).length, 0);
  });
  test('reviewed security executes after successful infrastructure under the same retained Apply lock and is journaled', async () => {
    const h = await securedHarness(); const { plan, staged } = await stagedRecreation(h); let preflights = 0; let executions = 0;
    h.s.security.verifyBeforeInfrastructure = async () => { preflights++; };
    h.s.security.executeAfterInfrastructure = async (review, definition, bindings, progress) => {
      executions++; assert(h.registry.RunId); assert.strictEqual(h.actual.fields[0].type, 'Choice');
      assert.strictEqual(bindings[0].fields.status.id, staged.recreation.recreation.targetGuid);
      h.s.security.lastResult = { fingerprint: 'review', groups: { users: 30 }, roles: { Read: 100 }, scopes: [],
        operations: [{ path: '/web/lists', action: 'grant', status: 'verified' }] };
      await progress('Verified security grant');
    };
    const report = await h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, () => {}, { fingerprint: 'review' });
    assert.strictEqual(preflights, 2); assert.strictEqual(executions, 1); assert.strictEqual(h.registry.RunId, '');
    assert.strictEqual(report.solutionSecurity.result.operations[0].status, 'verified');
  });
  test('failed infrastructure withholds security and a failed security write retains its verification journal and lock', async () => {
    const h = await securedHarness(); const { plan, staged } = await stagedRecreation(h); let executions = 0;
    h.s.security.verifyBeforeInfrastructure = async () => {};
    h.s.security.executeAfterInfrastructure = async () => { executions++; };
    h.loseDeleteResponse = true;
    await assert.rejects(h.s.applyReviewedPlan(h.saved, plan, [staged], false, h.definition.name, () => {}, { fingerprint: 'review' }), /lock retained/);
    assert.strictEqual(executions, 0); assert(h.registry.RunId);
    const second = await securedHarness(); const ready = await stagedRecreation(second); const reports = [];
    second.s.security.verifyBeforeInfrastructure = async () => {};
    second.s.security.executeAfterInfrastructure = async () => {
      second.s.security.lastResult = { groups: {}, roles: {}, scopes: [], operations: [{ path: '/web/lists', action: 'grant', status: 'failed', error: 'Rejected' }] };
      throw new Error('Security write rejected');
    };
    await assert.rejects(second.s.applyReviewedPlan(second.saved, ready.plan, [ready.staged], false, second.definition.name,
      report => reports.push(report), { fingerprint: 'review' }), /Security write rejected/);
    assert(second.registry.RunId); assert.strictEqual(reports[reports.length - 1].solutionSecurity.result.operations[0].status, 'failed');
  });
};

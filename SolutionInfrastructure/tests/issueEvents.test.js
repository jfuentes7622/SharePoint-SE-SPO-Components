'use strict';
module.exports = function ({ test, load, assert, dialogHarness, htmlOf, uiStrings }) {
  const React = require('react');
  const model = load('issueModel'), events = load('issueEvents'), Store = load('IssueStore').IssueStore;
  const clone = value => JSON.parse(JSON.stringify(value));
  const guid = (kind, id) => kind + '0000000-0000-0000-0000-' + String(id).padStart(12, '0');
  function harness() {
    const h = { operator: true, rows: [], comments: [], journal: [], writes: [], version: 0,
      failJournal: false, loseJournalResponse: false, loseCommentResponse: false, failAcknowledgement: false,
      collision: false, switchJournalIdentity: false, legacy: false };
    const names = ['SIMIssueSolutions', 'SIMIssues', 'SIMIssueComments', 'SIMIssueEvents'];
    h.input = { title: 'A request', description: 'Issue detail', type: 'Request', severity: 'Medium', status: 'New',
      assignedToId: 0, foundIn: '', fixedIn: '', runId: '' };
    h.catalog = { Id: 10, Title: 'Example Solution', SolutionKey: 'example-solution', Releases: '[]', References: '[]',
      __metadata: { etag: '"catalog-1"' } };
    h.lists = names.map((Title, index) => ({ Id: guid('1', index + 1), Title, BaseTemplate: 100,
      Description: '[SPS-SIM:1:SIM] Issue tracker', HasUniqueRoleAssignments: true, EnableVersioning: true,
      ReadSecurity: 1, WriteSecurity: index === 1 ? 2 : 1, EnableAttachments: true,
      ListItemEntityTypeFullName: 'SP.Data.TrackerItem', RootFolder: { ServerRelativeUrl: '/sites/test/Lists/' + Title } }));
    h.fields = [
      { SolutionKey: 'Text', References: 'Note', Releases: 'Note' },
      { Solution: 'Lookup', PortableKey: 'Text', Description: 'Note', IssueType: 'Choice', Severity: 'Choice', Status: 'Choice',
        AssignedTo: 'User', FoundIn: 'Text', FixedIn: 'Text', Related: 'Note', RunReference: 'Text', SourceArchive: 'Note', PendingEvents: 'Note' },
      { Issue: 'Lookup', PortableKey: 'Text', Body: 'Note', SourceArchive: 'Note', PendingEvents: 'Note' },
      { EventId: 'Text', Payload: 'Note' }
    ].map((schema, index) => Object.keys(schema).map(InternalName => ({ InternalName, TypeAsString: schema[InternalName],
      RichText: false, Indexed: true, EnforceUniqueValues: InternalName === 'EventId',
      ...(InternalName === 'IssueType' ? { Choices: { results: ['Bug', 'Enhancement', 'Request', 'Risk', 'Task'] } } : {}),
      ...(schema[InternalName] === 'Lookup' ? { LookupList: '{' + h.lists[index - 1].Id + '}', LookupField: 'Title' } : {}) })));
    const indexOf = path => names.findIndex(name => path.includes("'" + name + "'"));
    const touch = row => { row.__metadata = { etag: '"v' + (++h.version) + '"' }; };
    h.transport = {
      manageLists: async () => {}, managePermissions: async () => {},
      collection: async path => {
        const index = indexOf(path);
        if (path.startsWith('/web/lists?')) { return clone(h.legacy ? h.lists.slice(0, 3) : h.lists); }
        if (path.startsWith('/web/roledefinitions?')) {
          return [{ Id: 2, Name: 'Read', RoleTypeKind: 2, BasePermissions: { Low: 1, High: 0 } },
            { Id: 5, Name: 'Full Control', RoleTypeKind: 5, BasePermissions: { Low: 2147483647, High: 2147483647 } }];
        }
        if (path.endsWith('/fields')) { return clone(h.fields[index].filter(field => !h.legacy || field.InternalName !== 'PendingEvents')); }
        if (path.endsWith('/views')) { return []; }
        if (path.includes('/items?')) {
          if (index === 0) { return [clone(h.catalog)]; }
          if (index === 1) { return clone(h.rows); }
          if (index === 2) {
            const key = /PortableKey eq '([^']+)'/.exec(path), parent = /IssueId eq (\d+)/.exec(path);
            return clone(h.comments.filter(row => (!key || row.PortableKey === key[1]) && (!parent || row.IssueId === Number(parent[1]))));
          }
          if (index === 3) {
            const key = /EventId eq '([^']+)'/.exec(path);
            const rows = h.journal.filter(row => !key || row.EventId === key[1]);
            return clone(h.collision ? rows.map(row => ({ ...row, Payload: '{}' })) : rows);
          }
        }
        throw new Error('Unexpected collection: ' + path);
      },
      request: async (path, method = 'GET', json, etag) => {
        const index = indexOf(path), match = /\/items\((\d+)\)/.exec(path);
        if (path === '/web/currentuser') { return { Id: 1 }; }
        if (path.endsWith('/effectiveBasePermissions')) { return { Low: index === 1 ? h.operator ? 2055 : 7 : 3, High: 0 }; }
        if (path.includes('/siteusers/getbyid(')) { return { Id: Number(/getbyid\((\d+)\)/.exec(path)[1]), PrincipalType: 1 }; }
        if (method === 'GET' && path.includes('?$select=Id') && !match) { return { Id: h.lists[index].Id }; }
        if (method === 'GET' && match) {
          const row = (index === 3 ? h.journal : h.rows).find(value => value.Id === Number(match[1]));
          assert(row, 'Native row must exist: ' + path);
          return clone(index === 3 && h.switchJournalIdentity ? { ...row, GUID: guid('9', row.Id) } : row);
        }
        const body = json && JSON.parse(json); h.writes.push({ path, method, body: clone(body || {}), etag });
        if (method === 'MERGE' && path.includes("getByInternalNameOrTitle('IssueType')")) {
          h.fields[1].find(field => field.InternalName === 'IssueType').Choices = clone(body.Choices); return;
        }
        if (!path.includes('/items')) { return {}; }
        if (method === 'MERGE') {
          assert.strictEqual(index, 1, 'Comments and journal items must never be edited');
          const row = h.rows.find(value => value.Id === Number(match[1]));
          assert.strictEqual(etag, row.__metadata.etag, 'All source merges must use a real ETag');
          if (Object.keys(body).length === 2 && body.PendingEvents !== undefined && h.failAcknowledgement) { throw new Error('Acknowledgement conflict'); }
          Object.assign(row, body); touch(row); return;
        }
        if (index === 3) {
          if (h.failJournal) { throw new Error('Journal offline'); }
          if (h.journal.some(row => row.EventId === body.EventId)) { throw new Error('Unique EventId violation'); }
          const row = { ...body, Id: h.journal.length + 1, GUID: guid('3', h.journal.length + 1), Author: { Id: 1 } };
          h.journal.push(row);
          if (h.afterJournalPost) { const action = h.afterJournalPost; h.afterJournalPost = undefined; action(); }
          if (h.loseJournalResponse) { h.loseJournalResponse = false; throw new Error('Lost journal response'); }
          return { Id: row.Id };
        }
        const target = index === 2 ? h.comments : h.rows;
        const row = { ...body, Id: target.length + 1, GUID: guid(index === 2 ? '4' : '2', target.length + 1),
          Author: { Id: 1, Title: 'Native Author' }, Created: '2026-11-17T12:00:00Z', Modified: '2026-11-17T12:00:00Z' };
        touch(row); target.push(row);
        if (index === 2 && h.loseCommentResponse) { h.loseCommentResponse = false; throw new Error('Lost comment response'); }
        return { Id: row.Id };
      }
    };
    h.store = new Store(h.transport, {}, 'https://farm.example/sites/test', 'SIM', 'SIMDefinitions');
    h.connect = async () => { await h.store.connect(); return (await h.store.catalogs())[0]; };
    h.touch = touch; return h;
  }
  test('journal failure preserves an atomic pending source event and retries without another submission', async () => {
    const h = harness(), catalog = await h.connect(); h.failJournal = true;
    const issue = await h.store.save(catalog, h.input);
    assert.strictEqual(h.rows.length, 1); assert.strictEqual(issue.type, 'Request');
    assert(h.store.journalWarning.includes('Saved successfully'));
    const initial = h.writes.find(write => write.path.endsWith("'SIMIssues')/items"));
    const pending = events.pendingIssueEvents(initial.body.PendingEvents);
    assert.strictEqual(pending.length, 1); assert.strictEqual(pending[0].kind, 'submitted');
    assert.strictEqual(pending[0].issueKey, initial.body.PortableKey);
    h.failJournal = false; const recovered = await h.store.retryJournal(catalog);
    assert.strictEqual(recovered.warning, ''); assert.strictEqual(h.journal.length, 1);
    assert.strictEqual(h.rows.length, 1); assert.strictEqual(h.rows[0].PendingEvents, '[]');
    const payload = JSON.parse(h.journal[0].Payload);
    assert.strictEqual(payload.eventId, pending[0].eventId); assert.strictEqual(payload.issueItemId, issue.id);
    assert.strictEqual(payload.issueNativeGuid, issue.nativeGuid); assert(payload.issueUrl.endsWith('/DispForm.aspx?ID=1'));
    assert.strictEqual(payload.solutionName, 'Example Solution'); assert.strictEqual(payload.actorId, 1);
    assert.strictEqual(payload.issueType, 'Request');
    assert(!h.journal[0].Payload.includes('Issue detail')); assert.strictEqual(h.journal[0].Author.Id, 1);
  });
  test('every event carries a validated issue type snapshot for dispatch without another source read', async () => {
    const h = harness(), catalog = await h.connect();
    for (const type of model.issueTypes) {
      const event = events.issueMutationEvents(catalog, { ...h.input, type }, 1, guid('5', 1))[0];
      assert.strictEqual(event.issueType, type);
      assert.strictEqual(events.pendingIssueEvents(JSON.stringify([event]))[0].issueType, type);
      for (const issueType of [undefined, '', 'Feature', null, 1]) {
        assert.throws(() => events.validateIssueEvent({ ...event, issueType }), /Invalid pending event/);
      }
    }
    h.failJournal = true;
    await h.store.save(catalog, h.input);
    h.rows[0].IssueType = 'Enhancement'; h.touch(h.rows[0]);
    h.failJournal = false; await h.store.retryJournal(catalog);
    assert.strictEqual(JSON.parse(h.journal[0].Payload).issueType, 'Request');
  });
  test('comment partial success and lost responses retain one receipt without resubmitting comments', async () => {
    const h = harness(), catalog = await h.connect(); const issue = await h.store.save(catalog, h.input);
    h.failJournal = true; h.loseCommentResponse = true;
    await h.store.comment(catalog, issue, 'Private comment body');
    assert(h.store.journalWarning.includes('Saved successfully')); assert.strictEqual(h.comments.length, 1);
    assert.strictEqual(JSON.parse(h.comments[0].PendingEvents).length, 1);
    assert(!h.comments[0].PendingEvents.includes('Private comment body'));
    const writes = h.writes.filter(write => write.path.includes('SIMIssueComments') && write.method === 'POST').length;
    h.failJournal = false; h.loseJournalResponse = true;
    assert.strictEqual((await h.store.retryJournal(catalog)).warning, '');
    assert.strictEqual((await h.store.retryJournal(catalog)).warning, '');
    assert.strictEqual(h.journal.length, 2); assert.strictEqual(h.comments.length, 1);
    assert.strictEqual(JSON.parse(h.journal.find(row => JSON.parse(row.Payload).kind === 'commented').Payload).issueType, 'Request');
    assert.strictEqual(h.writes.filter(write => write.path.includes('SIMIssueComments') && write.method === 'POST').length, writes);
    assert(!h.journal.some(row => row.Payload.includes('Private comment body')));
    assert(!h.writes.some(write => /SIMIssue(?:Comments|Events)/.test(write.path) && write.method === 'MERGE'));
  });
  test('unique EventId collisions and changed native journal identity never acknowledge source pending data', async () => {
    for (const failure of ['collision', 'switchJournalIdentity']) {
      const h = harness(), catalog = await h.connect(); h.failJournal = true;
      await h.store.save(catalog, h.input); h.failJournal = false; h[failure] = true;
      assert((await h.store.retryJournal(catalog)).warning);
      assert.strictEqual(JSON.parse(h.rows[0].PendingEvents).length, 1);
      h[failure] = false;
      assert.strictEqual((await h.store.retryJournal(catalog)).warning, '');
      assert.strictEqual(h.journal.length, 1);
    }
  });
  test('concurrent source changes survive ETag acknowledgement, while stale saves are rejected', async () => {
    const h = harness(), catalog = await h.connect(); h.failJournal = true;
    const issue = await h.store.save(catalog, h.input); h.failJournal = false;
    let concurrent;
    h.afterJournalPost = () => {
      concurrent = events.issueMutationEvents(catalog, { ...h.input, status: 'Triaged' }, 1, issue.key, issue)[0];
      h.rows[0].Status = 'Triaged'; h.rows[0].PendingEvents = JSON.stringify([...JSON.parse(h.rows[0].PendingEvents), concurrent]); h.touch(h.rows[0]);
    };
    await h.store.retryJournal(catalog);
    assert.strictEqual(h.rows[0].Status, 'Triaged');
    assert.strictEqual(JSON.parse(h.rows[0].PendingEvents)[0].eventId, concurrent.eventId);
    await assert.rejects(h.store.save(catalog, h.input, issue), /issue changed/i);
    assert.strictEqual((await h.store.retryJournal(catalog)).warning, '');
    assert.strictEqual(h.journal.length, 2);
  });
  test('acknowledgement conflicts retain confirmed payloads for idempotent retry and queues are bounded', async () => {
    const h = harness(), catalog = await h.connect(); h.failAcknowledgement = true;
    await h.store.save(catalog, h.input);
    assert(h.store.journalWarning); assert.strictEqual(h.journal.length, 1);
    assert.strictEqual(JSON.parse(h.rows[0].PendingEvents).length, 1);
    h.failAcknowledgement = false; await h.store.retryJournal(catalog);
    assert.strictEqual(h.journal.length, 1); assert.strictEqual(h.rows[0].PendingEvents, '[]');
    const issue = await h.store.issue(catalog, 1);
    const event = events.issueMutationEvents(catalog, { ...h.input, status: 'Triaged' }, 1, issue.key, issue)[0];
    h.rows[0].PendingEvents = JSON.stringify(Array.from({ length: 32 }, () => ({ ...event, eventId: events.newIssueEventId() })));
    const before = h.writes.length;
    await assert.rejects(h.store.save(catalog, { ...h.input, status: 'Triaged' }, issue), /32 entries/);
    assert.strictEqual(h.writes.length, before);
  });
  test('real service permissions guard Task and assignment mutations but permit preserving existing restricted values', async () => {
    const h = harness(), catalog = await h.connect();
    let issue = await h.store.save(catalog, { ...h.input, type: 'Task', assignedToId: 3 });
    h.operator = false; h.store.canManage = true;
    await assert.rejects(h.store.save(catalog, { ...h.input, type: 'Task' }), /Only administrators/);
    await assert.rejects(h.store.save(catalog, { ...h.input, assignedToId: 3 }), /Only administrators/);
    await assert.rejects(h.store.save(catalog, { ...h.input, assignedToId: 3 }, issue), /Task type/);
    await assert.rejects(h.store.save(catalog, { ...h.input, type: 'Task', assignedToId: 0 }, issue), /assignee/);
    issue = await h.store.save(catalog, { ...h.input, title: 'Updated title', type: 'Task', assignedToId: 3 }, issue);
    assert.strictEqual(issue.title, 'Updated title'); assert.strictEqual(issue.type, 'Task'); assert.strictEqual(issue.assignedToId, 3);
    const count = h.writes.length; h.rows[0].Author.Id = 9;
    const foreign = await h.store.issue(catalog, issue.id);
    await assert.rejects(h.store.save(catalog, { ...h.input, type: 'Task', assignedToId: 3 }, foreign), /only items you submitted/);
    assert.strictEqual(h.writes.length, count);
  });
  test('normal assignment, reassignment, unassignment and status changes produce distinct transition events', async () => {
    const h = harness(), catalog = await h.connect();
    let issue = await h.store.save(catalog, h.input);
    issue = await h.store.save(catalog, { ...h.input, assignedToId: 3 }, issue);
    issue = await h.store.save(catalog, { ...h.input, assignedToId: 4, status: 'Triaged' }, issue);
    await h.store.save(catalog, { ...h.input, assignedToId: 0, status: 'Triaged' }, issue);
    assert.deepStrictEqual(h.journal.map(row => JSON.parse(row.Payload).kind),
      ['submitted', 'assigned', 'reassigned', 'statusChanged', 'unassigned']);
    const changed = JSON.parse(h.journal[2].Payload);
    assert.strictEqual(changed.previousAssigneeId, 3); assert.strictEqual(changed.newAssigneeId, 4);
    assert.strictEqual(JSON.parse(h.journal[3].Payload).previousStatus, 'New');
    assert.strictEqual(JSON.parse(h.journal[3].Payload).newStatus, 'Triaged');
  });
  test('legacy tracker reads remain available with an actionable reviewed upgrade instead of silent event loss', async () => {
    const h = harness(); h.legacy = true;
    const catalog = await h.connect(); assert.strictEqual(h.store.ready, true); assert.strictEqual(h.store.journalReady, false);
    assert(h.store.journalStatus.includes('Initialize / Repair'));
    assert.strictEqual((await h.store.issues(catalog)).length, 0);
    await assert.rejects(h.store.save(catalog, { ...h.input, type: 'Bug' }), /upgrade required/i);
    assert.strictEqual(h.writes.length, 0);
  });
  test('journal writes require the native unique index and unrelated journal storage cannot be adopted', async () => {
    const h = harness(); h.fields[3].find(field => field.InternalName === 'EventId').EnforceUniqueValues = false;
    const catalog = await h.connect();
    assert.strictEqual(h.store.ready, true); assert.strictEqual(h.store.journalReady, false);
    await assert.rejects(h.store.save(catalog, h.input), /uniquely indexed/);
    assert.strictEqual(h.writes.length, 0);
    h.lists[3].Description = 'Unrelated records';
    await assert.rejects(h.store.previewSetup(), /will not be adopted/);
    assert.strictEqual(h.writes.length, 0);
  });
  test('Request roundtrips distinctly and reviewed setup appends choices without dropping legacy values', async () => {
    const h = harness(); const type = h.fields[1].find(field => field.InternalName === 'IssueType');
    const earlyAccess = h.store.access([]);
    assert.strictEqual(earlyAccess.options.containers.length, 3);
    type.Choices.results = ['Bug', 'Enhancement', 'Risk', 'Task', 'Legacy Choice'];
    h.store.verifySetup = async () => {};
    await h.store.initialize({});
    assert.deepStrictEqual(type.Choices.results, ['Bug', 'Enhancement', 'Risk', 'Task', 'Legacy Choice', 'Request']);
    assert.strictEqual(h.store.requestTypeReady, true);
    assert(h.writes.some(write => write.path.includes('/views/add') && write.body.parameters.Title === 'Requests'));
    const catalog = (await h.store.catalogs())[0]; await h.store.save(catalog, h.input);
    const transfer = await h.store.export(catalog.solutionId, 'all');
    assert.strictEqual(transfer.issues[0].type, 'Request'); model.validateIssueTransfer(transfer, catalog.solutionId);
    assert.strictEqual(earlyAccess.options.containers[3].roleName, 'SIM_IssueCommenter');
  });
  test('Request issue and historical comment imports retain their type without replaying journal events', async () => {
    const source = harness(), catalog = await source.connect();
    const issue = await source.store.save(catalog, source.input);
    await source.store.comment(catalog, issue, 'Historical source comment');
    const transfer = await source.store.export(catalog.solutionId, 'all');
    const destination = harness(); await destination.connect();
    await destination.store.importRecord(transfer, { key: transfer.issues[0].key, action: 'create' }, 'reviewed-import', false);
    assert.strictEqual(destination.rows[0].IssueType, 'Request');
    assert.strictEqual(destination.comments.length, 1); assert.strictEqual(destination.journal.length, 0);
    assert.strictEqual(destination.rows[0].PendingEvents, '[]');
    assert.strictEqual(destination.comments[0].PendingEvents, '[]');
  });
  test('reporter tester mode never offers Task or assignment controls and modal avoids duplicate headings and help', async () => {
    const h = harness(), catalog = await h.connect(), Panel = load('components/IssuesPanel').IssuesPanel;
    const panel = dialogHarness(Panel, { store: h.store, buttonDisplayMode: 'text', reporterMode: true });
    panel.state = { ...panel.state, ready: true, catalogs: [catalog], solutionId: catalog.solutionId, input: { ...h.input } };
    const editor = panel.editor(), markup = htmlOf(React.createElement('div', undefined, editor.props.children));
    assert(!markup.includes('>Task</option>')); assert(!markup.includes(uiStrings.IssuesUnassign));
    assert(markup.includes('Request')); assert(!markup.includes('<h3'));
    assert(!markup.includes(uiStrings.IssuesOwnEditHelp)); assert.strictEqual(editor.props.help, uiStrings.IssuesOwnEditHelp);
    assert.strictEqual(editor.props.title, 'Submit Issue, Request or Comment for Solution: "Example Solution"');
    panel.props = { ...panel.props, reporterMode: false };
    const operator = htmlOf(React.createElement('div', undefined, panel.editor().props.children));
    assert(operator.includes('Task')); assert(operator.includes('class="sim-toolbar"'));
    const transfer = { ...h.input, key: guid('5', 1), nativeGuid: guid('6', 1), id: 1, etag: '"1"', solutionId: catalog.solutionId,
      authorId: 1, author: 'Native Author', created: '2026-11-17', modified: '2026-11-17', assignedTo: '' };
    panel.state.issues = [transfer]; panel.state.filter = 'Request'; assert.strictEqual(panel.visible().length, 1);
  });
  test('comment UI clears a saved submission on partial success and journal retry cannot post it again', async () => {
    const h = harness(), catalog = await h.connect(), Panel = load('components/IssuesPanel').IssuesPanel;
    const issue = await h.store.save(catalog, h.input);
    const panel = dialogHarness(Panel, { store: h.store, buttonDisplayMode: 'text', reporterMode: true });
    panel.mounted = true;
    panel.state = { ...panel.state, ready: true, catalogs: [catalog], solutionId: catalog.solutionId,
      input: { ...h.input }, issue, issues: [issue], comment: 'Submit only once' };
    function buttons(element, result = []) {
      if (!element || typeof element !== 'object') { return result; }
      if (element.type === 'button') { result.push(element); }
      React.Children.forEach(element.props && element.props.children, child => buttons(child, result));
      return result;
    }
    h.failJournal = true;
    await buttons(panel.editor()).find(button => button.props.title === uiStrings.IssuesAddComment).props.onClick();
    assert.strictEqual(panel.state.comment, ''); assert(panel.state.journalWarning.includes('Saved successfully'));
    assert.strictEqual(h.comments.length, 1);
    h.failJournal = false;
    await buttons(panel.editor()).find(button => button.props.title === uiStrings.JournalRetry).props.onClick();
    assert.strictEqual(h.comments.length, 1); assert.strictEqual(panel.state.journalWarning, '');
    assert.strictEqual(panel.state.status, uiStrings.JournalRecovered);
  });
};

// Existing issue/evidence tests in run.js can opt into the new native storage
// contract without replacing their original attachment/import failure fixtures.
module.exports.upgradeTrackerHarness = function (h) {
  const request = h.store.transport.request, collection = h.store.transport.collection;
  const journal = [], clone = value => JSON.parse(JSON.stringify(value));
  h.store.journalReady = true; h.store.journalStatus = ''; h.store.requestTypeReady = true;
  h.store.lists.SIMIssues.RootFolder = { ServerRelativeUrl: '/sites/test/Lists/SIMIssues' };
  h.store.lists.SIMIssueEvents = { ListItemEntityTypeFullName: 'SP.Data.TrackerListItem' };
  h.store.transport.collection = async path => {
    if (path.includes("'SIMIssueEvents'") && path.includes('/items?')) {
      const key = /EventId eq '([^']+)'/.exec(path);
      return clone(journal.filter(row => !key || row.EventId === key[1]));
    }
    const rows = await collection(path);
    if (path.includes("'SIMIssueComments'") && path.includes('/items?')) {
      rows.forEach(row => { if (!row.Author.Id) { row.Author.Id = 1; } });
    }
    return rows;
  };
  h.store.transport.request = async (path, method = 'GET', json, etag) => {
    if (path.endsWith('/effectiveBasePermissions')) { return { Low: h.store.canManage ? 2055 : 7, High: 0 }; }
    if (path.includes("'SIMIssueEvents'")) {
      if (method === 'GET') { return clone(journal.find(row => path.includes('/items(' + row.Id + ')'))); }
      const body = JSON.parse(json), id = journal.length + 1;
      journal.push({ ...body, Id: id, GUID: '70000000-0000-0000-0000-' + String(id).padStart(12, '0'), Author: { Id: 1 } });
      return { Id: id };
    }
    const body = json && JSON.parse(json);
    if (method === 'MERGE' && path.includes("'SIMIssues'") && Object.keys(body).length === 2 && body.PendingEvents !== undefined) {
      const row = h.rows.find(value => path.includes('/items(' + value.Id + ')'));
      if (row.__metadata.etag !== etag) { throw new Error('Pending acknowledgement ETag changed'); }
      row.PendingEvents = body.PendingEvents; row.__metadata.etag += '-ack'; return;
    }
    return request(path, method, json, etag);
  };
  return h;
};

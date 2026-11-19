'use strict';
module.exports = function ({ test, assert, e, solution, managerHarness, htmlOf, uiStrings }) {
  function fixture(resourceMode) {
    const definition = solution();
    const historical = e.clone(definition);
    historical.notes = 'Earlier notes';
    const entry = { id: 512, label: '1.0', author: 'Editor', created: '2026-01-01T12:00:00Z' };
    const stored = { rowId: 1, definition, draftEtag: '"draft-2"', etag: '"registry-2"', bindings: [], runId: '', captures: [] };
    let writes = 0;
    const component = managerHarness(e.clone(definition), {
      historical: async () => e.clone(historical),
      historicalResource: async () => e.clone(historical.resources[0]),
      restore: async (current, value) => { writes++; return { ...stored, definition: e.clone(value) }; },
      restoreResource: async (current, value) => {
        writes++; const next = e.clone(definition); next.resources[0] = e.clone(value);
        return { ...stored, definition: next };
      }
    });
    component.state.stored = stored;
    component.state.history = [entry];
    component.state.historyResourceId = resourceMode ? definition.resources[0].id : '';
    return { component, historical, entry, writes: () => writes };
  }
  test('history preview displays an inventory and explicit no-difference state without restoring', async () => {
    const h = fixture(true);
    await h.component.previewHistory(h.entry);
    assert.strictEqual(h.writes(), 0);
    assert.strictEqual(h.component.state.historyPreviewOpen, true);
    const html = htmlOf(h.component.renderUtilityDialog());
    assert(html.includes(uiStrings.HistoryInventory));
    assert(html.includes(uiStrings.HistoryNoDifferences));
    assert(html.includes(h.historical.resources[0].url));
    assert(!htmlOf(h.component.renderHistory()).includes(uiStrings.HistoryInventory));
    assert(htmlOf(h.component.renderHistory()).includes('aria-current="true"'));
    assert.strictEqual(h.component.state.selectedHistory.id, h.entry.id);
    h.component.closeUtilityDialog();
    assert.strictEqual(h.component.state.historyPreviewOpen, false);
    assert(htmlOf(h.component.renderHistory()).includes('aria-current="true"'));
    assert.strictEqual(h.writes(), 0);
  });
  test('history restore requires review and cancellation does not write', async () => {
    const h = fixture();
    await h.component.previewHistory(h.entry);
    h.component.reviewHistoryRestore();
    assert(h.component.state.historyRestore);
    assert.strictEqual(h.writes(), 0);
    const dialog = h.component.renderUtilityDialog();
    assert.strictEqual(dialog.props.title, uiStrings.HistoryRestoreTitle);
    assert.strictEqual(dialog.props.help, uiStrings.HistoryRestoreHelp);
    h.component.closeUtilityDialog();
    await h.component.confirmHistoryRestore();
    assert.strictEqual(h.writes(), 0);
    assert.strictEqual(h.component.state.error, uiStrings.HistoryRestoreStale);
  });
  test('confirmed solution and resource restoration saves only the reviewed draft scope', async () => {
    for (const resourceMode of [false, true]) {
      const h = fixture(resourceMode);
      await h.component.previewHistory(h.entry);
      h.component.reviewHistoryRestore();
      await h.component.confirmHistoryRestore();
      assert.strictEqual(h.writes(), 1);
      assert.strictEqual(h.component.state.historyRestore, undefined);
      assert.strictEqual(h.component.state.status, uiStrings.Restored);
    }
  });
  test('history restoration refuses changed drafts, execution locks and changed historical content', async () => {
    for (const change of ['draft', 'lock', 'history']) {
      const h = fixture();
      await h.component.previewHistory(h.entry);
      h.component.reviewHistoryRestore();
      if (change === 'draft') { h.component.state.stored.draftEtag = '"changed"'; }
      if (change === 'lock') { h.component.state.stored.runId = 'running'; }
      if (change === 'history') { h.historical.notes = 'Modified outside Manager'; }
      await h.component.confirmHistoryRestore();
      assert.strictEqual(h.writes(), 0);
      assert.strictEqual(h.component.state.error, uiStrings.HistoryRestoreStale);
    }
  });
};

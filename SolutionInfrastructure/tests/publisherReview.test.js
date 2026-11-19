'use strict';
module.exports = function ({ test, assert, load, e, uiStrings }) {
  function fixture() {
    const bytes = new Uint8Array([79, 75]);
    const document = { id: e.newId(), contentId: e.newId(), name: 'guide.txt', category: 'User Guide', description: '',
      revision: 1, uploaded: '2026-01-01T00:00:00.000Z', size: bytes.length,
      sha256: require('crypto').createHash('sha256').update(Buffer.from(bytes)).digest('hex') };
    const source = e.blankSolution(); source.releaseId = e.newId(); source.documents = [document];
    let writes = 0; let executions = 0;
    const Publisher = load('components/ReporterDocumentPublisher').ReporterDocumentPublisher;
    const component = new Publisher({
      store: { initialize: async () => { writes++; }, publish: async () => { writes++; } },
      solutionId: source.id, contextKey: 'draft-1', buttonDisplayMode: 'text', disabled: false,
      source: async () => e.clone(source), content: async () => bytes,
      execute: async action => { executions++; await action(); }
    });
    component.mounted = true;
    component.setState = function (update) { this.state = Object.assign({}, this.state, update); };
    return { component, source, document, bytes, writes: () => writes, executions: () => executions };
  }
  test('reporter publication requires explicit review and uses the Manager operation wrapper', async () => {
    const h = fixture();
    h.component.state.setup = { fingerprint: 'review', libraryName: 'SIMDocuments', exists: true, legacyCount: 0, legacyUrl: '' };
    await assert.rejects(h.component.confirm(), new RegExp(uiStrings.ReporterDocumentsReviewRequired));
    assert.strictEqual(h.writes(), 0);
    h.component.state.reviewed = true;
    await h.component.work(async () => h.component.confirm());
    assert.strictEqual(h.executions(), 1);
    assert.strictEqual(h.writes(), 1);
    assert.strictEqual(h.component.state.setup, undefined);
  });
  test('changed published document revisions cannot be shared using an earlier confirmation', async () => {
    const h = fixture();
    const revision = load('reporterDocuments').reporterDocumentRevision(h.source.id, h.source.releaseId, h.document);
    h.component.state.publication = { revision, replacing: [], audience: [], fingerprint: 'review', published: '2026-01-01T00:00:00.000Z' };
    h.component.state.bytes = h.bytes; h.component.state.reviewed = true;
    h.source.releaseId = 'new-release';
    await assert.rejects(h.component.confirm(), new RegExp(uiStrings.ReporterDocumentsChanged));
    assert.strictEqual(h.writes(), 0);
    h.component.componentWillReceiveProps({ ...h.component.props, contextKey: 'new-draft' });
    assert.strictEqual(h.component.state.publication, undefined);
    assert.strictEqual(h.component.state.reviewed, false);
  });
  test('reporter publication category and context changes invalidate the specific reviewed snapshot', async () => {
    const h = fixture();
    const revision = load('reporterDocuments').reporterDocumentRevision(h.source.id, h.source.releaseId, h.document);
    h.component.state.publication = { revision, replacing: [], audience: [], fingerprint: 'review', published: '2026-01-01T00:00:00.000Z' };
    h.component.state.bytes = h.bytes; h.component.state.reviewed = true;
    h.source.documents[0].category = 'Training';
    await assert.rejects(h.component.confirm(), new RegExp(uiStrings.ReporterDocumentsChanged));
    assert.strictEqual(h.writes(), 0);
    h.source.documents[0].category = revision.category;
    let resolve;
    h.component.props.source = () => new Promise(value => { resolve = value; });
    const confirmation = h.component.confirm();
    h.component.componentWillReceiveProps({ ...h.component.props, documentId: e.newId() });
    resolve(e.clone(h.source));
    await assert.rejects(confirmation, new RegExp(uiStrings.ReporterDocumentsChanged));
    assert.strictEqual(h.writes(), 0);
  });
  test('document properties editor saves metadata through the Manager wrapper without calling upload or sharing implicitly', async () => {
    const h = fixture(), Editor = load('components/DocumentPropertiesEditor').DocumentPropertiesEditor;
    const stored = { definition: h.source, draftEtag: '"draft-1"' }; let executions = 0, saved;
    const editor = new Editor({
      store: { updateDocumentProperties: async (before, id, category, description) => {
        assert.strictEqual(before, stored); assert.strictEqual(id, h.document.id);
        assert.strictEqual(category, 'Training'); assert.strictEqual(description, 'Changed');
        return { ...stored, draftEtag: '"draft-2"' };
      } },
      stored, documentId: h.document.id, contextKey: 'draft-1', buttonDisplayMode: 'text', disabled: false,
      execute: async (action, title) => { assert.strictEqual(title, uiStrings.DocumentSavingProperties); executions++; await action(); },
      onSaved: value => { saved = value; }, onClose: () => {}
    });
    editor.mounted = true; editor.setState = function (update) { this.state = Object.assign({}, this.state, update); };
    editor.state.category = 'Training'; editor.state.description = 'Changed';
    await editor.save();
    assert.strictEqual(executions, 1); assert.strictEqual(saved.draftEtag, '"draft-2"'); assert.strictEqual(h.writes(), 0);
  });
};

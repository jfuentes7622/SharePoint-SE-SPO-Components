'use strict';
module.exports = ({ test, assert, load, e, dataDefinition, dataAdapterHarness, listId, managerHarness, htmlOf, uiStrings }) => {
  const lib = load('libraryData'), data = load('dataEngine'), pkg = load('solutionPackage');
  const JSZip = require('jszip'), { sha256 } = require('js-sha256');
  function definition() {
    const value = dataDefinition();
    value.resources[0].kind = 'library'; value.resources[0].url = 'WFMDocuments';
    value.dataSets[0].rows = []; value.dataSets[0].purpose = 'sample'; value.dataSets[0].environments = ['Dev', 'Test'];
    return value;
  }
  function source(path = 'Examples/Report.txt', mode = 'Generate') {
    return data.parseDataImport('Code,Title,FilePath,FileMode\nUS,Visible Sample,' + path + ',' + mode, true);
  }
  async function imported(path, mode, supplied = [], includeValues = false) {
    const base = definition(), incoming = source(path, mode), options = lib.defaultLibraryImportOptions(incoming);
    const plans = lib.planLibraryImport(incoming, options, supplied);
    const review = data.reviewMappedDataImport(incoming, data.autoDataMapping(incoming, base, base.dataSets[0]), base,
      base.dataSets[0], true, undefined, [], lib.libraryPreviewFiles(plans));
    const uploads = await lib.materializeLibraryFiles(review.solution, review.rows, plans, includeValues, base.resources[0].id);
    review.solution.dataSets[0].rows = review.rows; e.validateSolution(review.solution);
    return { definition: review.solution, uploads, plans };
  }
  function adapter(value, environment = 'Dev') {
    const h = dataAdapterHarness(value.definition, environment), files = {}, uploads = [], folders = [];
    const request = h.s.request, root = '/sites/test/WFMDocuments';
    h.s.request = async (path, method, body, etag) => {
      if (path.includes('getfilebyserverrelativeurl') || path.includes('getFileByServerRelativeUrl')) {
        const found = path.match(/getfilebyserverrelativeurl\('([^']+)'\)/i);
        const url = decodeURIComponent(found[1]).replace(/''/g, "'");
        const file = files[url]; if (!file) throw new Error('Missing native file');
        const item = h.items[listId].find(row => row.FileRef === url);
        return { Length: String(file.bytes.length), ETag: item.__metadata.etag };
      }
      const response = await request(path, method, body, etag);
      if (path.includes("guid'") && !path.includes('/items') && method !== 'MERGE') {
        return { ...response, BaseTemplate: 101, RootFolder: { ServerRelativeUrl: root },
          ForceCheckout: false, EnableModeration: false, ContentTypesEnabled: false, ...(h.s.libraryTestPolicies || {}) };
      }
      return response;
    };
    h.s.documentContent = async (solutionId, document) => {
      const content = value.uploads.find(upload => upload.document.id === document.id);
      if (!content) throw new Error('Missing pinned content'); pkg.verifyDocumentContent(document, content.bytes);
      return content.bytes;
    };
    h.s.readLibraryFile = async (path, size) => {
      assert.strictEqual(files[path].bytes.length, size); return files[path].bytes;
    };
    h.s.ensurePageFolder = async (folder, libraryRoot) => { assert(folder.startsWith(libraryRoot)); folders.push(folder); };
    h.s.migrationUpload = async (web, folder, name, bytes) => {
      const path = folder + '/' + name; assert(!files[path], 'Never overwrite native file bytes');
      uploads.push(path); files[path] = { bytes: new Uint8Array(bytes) };
      h.items[listId].push({ Id: h.items[listId].length + 1, FileRef: path, FSObjType: 0,
        __metadata: { etag: '"1"', type: 'SP.Data.MockItem' } });
    };
    function existing(bytes, fields = {}) {
      const path = root + '/' + h.definition.dataSets[0].rows[0].file.path;
      files[path] = { bytes };
      h.items[listId].push({ Id: 7, FileRef: path, FSObjType: 0, Title: 'Visible Sample', Code: 'US',
        __metadata: { etag: '"3"', type: 'SP.Data.MockItem' }, ...fields });
      return path;
    }
    return { ...h, files, uploads, folders, root, existing };
  }
  test('library import explicitly plans generated modern names and blocks modernization/path/source conflicts', () => {
    const incoming = source('Examples/Report.DOC'), options = lib.defaultLibraryImportOptions(incoming);
    assert.strictEqual(lib.planLibraryImport(incoming, options, [])[0].path, 'Examples/Report.docx');
    incoming.rows.push({ Code: 'CA', FilePath: 'examples/report.docx', FileMode: 'Generate' });
    assert.throws(() => lib.planLibraryImport(incoming, options, []), /Duplicate destination path/);
    for (const path of ['../Bad.txt', '/Bad.txt', 'C:\\Bad.txt', 'folder//Bad.txt', 'Forms/Bad.txt', 'Bad%20.txt']) {
      const bad = source(path); assert.throws(() => lib.planLibraryImport(bad, lib.defaultLibraryImportOptions(bad), []));
    }
    for (const mode of ['Upload', 'Unknown']) {
      const bad = source('Missing.txt', mode);
      assert.throws(() => lib.planLibraryImport(bad, lib.defaultLibraryImportOptions(bad), []), /exactly one supplied file|File Mode/);
    }
    const legacy = source('Report.doc', 'Upload');
    assert.throws(() => lib.planLibraryImport(legacy, lib.defaultLibraryImportOptions(legacy), [{ path: 'Report.doc', size: 2 }]), /legacy files are not/);
  });
  test('library import pins real generated bytes, optionally includes mapped values and preserves row-file associations during merge', async () => {
    for (const includeValues of [false, true]) {
      const value = await imported('Examples/Report.txt', 'Generate', [], includeValues);
      const document = value.uploads[0].document, row = value.definition.dataSets[0].rows[0];
      assert(document.sample); assert(!document.asset);
      assert.strictEqual(row.file.documentId, document.id);
      assert.strictEqual(document.sha256, sha256(value.uploads[0].bytes));
      const text = Buffer.from(value.uploads[0].bytes).toString('utf8');
      assert(text.includes('Report.txt')); assert.strictEqual(text.includes('Visible Sample'), includeValues);
      const merged = data.mergeDataRows([row], [{ ...row, file: { path: 'Examples/Report.txt', mode: 'metadata' } }], 'code');
      assert.strictEqual(merged.length, 1); assert.strictEqual(merged[0].file.mode, 'metadata');
      const copy = e.clone(value.definition); copy.dataSets[0].rows = merged;
      lib.pruneSampleDocuments(copy); assert.strictEqual(copy.documents.length, 0);
    }
  });
  test('sample content survives strict package export/import and invalid or missing associations fail closed', async () => {
    const value = await imported('Sample.doc', 'Generate');
    const packed = { solution: value.definition, contents: value.uploads };
    const roundtrip = await pkg.importPackage(await pkg.exportPackage(packed));
    assert.strictEqual(roundtrip.solution.dataSets[0].rows[0].file.path, 'Sample.docx');
    assert.strictEqual(roundtrip.contents[0].document.sha256, value.uploads[0].document.sha256);
    assert.deepStrictEqual(Array.from(roundtrip.contents[0].bytes), Array.from(value.uploads[0].bytes));
    assert.throws(() => pkg.verifyPackage({ ...packed, contents: [] }), /contents do not match/);
    const broken = e.clone(value.definition); broken.documents[0].sample = undefined;
    assert.throws(() => e.validateSolution(broken), /pinned sample content/);
    const list = e.clone(value.definition); list.resources[0].kind = 'list';
    assert.throws(() => e.validateDataSets(list), /List rows cannot/);
    const missing = e.clone(value.definition); delete missing.dataSets[0].rows[0].file;
    assert.throws(() => e.validateDataSets(missing), /Library rows require/);
  });
  test('draft cleanup preserves referenced bytes and defers incomplete drafts without weakening strict saved validation', async () => {
    const value = await imported(), draft = e.clone(value.definition), ids = draft.documents.map(document => document.id);
    lib.pruneSampleDocuments(draft); assert.deepStrictEqual(draft.documents.map(document => document.id), ids);
    delete draft.dataSets[0].rows;
    lib.pruneSampleDocuments(draft); assert.deepStrictEqual(draft.documents.map(document => document.id), ids);
    assert.throws(() => e.validateDataSets(draft));
    draft.dataSets[0].rows = []; lib.pruneSampleDocuments(draft); assert.strictEqual(draft.documents.length, 0);
  });
  test('original file imports stage pinned bytes atomically and reject a dismissed asynchronous import', async () => {
    for (const dismiss of [false, true]) {
      const base = definition(), incoming = source('Examples/Original.txt', 'Upload'), component = managerHarness(base);
      let finish; const supplied = [{ path: 'Examples/Original.txt', size: 3, read: () => new Promise(resolve => { finish = resolve; }) }];
      component.mounted = true;
      component.state.dataImport = { base: e.clone(base), datasetId: base.dataSets[0].id, source: incoming, replace: false };
      const operation = component.commitDataImport(data.autoDataMapping(incoming, base, base.dataSets[0]), undefined, [],
        lib.defaultLibraryImportOptions(incoming), supplied);
      assert(finish); if (dismiss) component.state.dataImport = undefined;
      finish(new Uint8Array([1, 2, 3]));
      if (dismiss) {
        await assert.rejects(() => operation, /changed/i); assert.strictEqual(component.state.design.dataSets[0].rows.length, 0);
      } else {
        await operation;
        const row = component.state.design.dataSets[0].rows[0], upload = component.state.pageUploads[0];
        assert.strictEqual(row.file.documentId, upload.document.id); assert.strictEqual(row.file.path, 'Examples/Original.txt');
        assert.deepStrictEqual(Array.from(upload.bytes), [1, 2, 3]); assert.strictEqual(component.state.dataImport, undefined);
      }
    }
    const base = definition(); base.documents = Array.from({ length: 50 }, (_, index) => ({ id: 'existing-' + index }));
    let read = false;
    await assert.rejects(() => lib.materializeLibraryFiles(base, [{ values: {} }],
      [{ mode: 'Upload', path: 'One.txt', source: { size: 1, read: () => { read = true; return Promise.resolve(new Uint8Array([1])); } } }],
      false, base.resources[0].id), /50-file/);
    assert.strictEqual(read, false);
  });
  test('supplied compressed ZIPs preserve relative paths and reject CRC corruption, unsafe paths and false expansion sizes', async () => {
    const zip = new JSZip(); zip.file('Samples/One.txt', 'real bytes');
    const archive = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const files = await lib.readLibraryZip(archive);
    assert.strictEqual(files[0].path, 'Samples/One.txt'); assert.strictEqual(Buffer.from(files[0].bytes).toString(), 'real bytes');
    for (const offset of [16, 24]) {
      const corrupt = new Uint8Array(archive);
      const view = new DataView(corrupt.buffer);
      for (let index = 0; index < corrupt.length - 46; index++) {
        if (view.getUint32(index, true) === 0x02014b50 && view.getUint32(index + 24, true) > 0) {
          view.setUint32(index + offset, 1, true); break;
        }
      }
      await assert.rejects(() => lib.readLibraryZip(corrupt), /ZIP|size|CRC|mismatch/i);
    }
    const unsafe = new JSZip(); unsafe.file('../bad.txt', 'bad', { createFolders: false });
    const unsafeBytes = await unsafe.generateAsync({ type: 'uint8array' });
    await assert.rejects(() => lib.readLibraryZip(unsafeBytes));
  });
  test('existing library browsing keeps file paths, selects documents only and exposes lazy original-file capture', async () => {
    const Reader = load('existingListData').ExistingListDataReader, reads = [], download = [];
    const reader = new Reader({
      collection: async path => path.includes('/fields') ? [
        { InternalName: 'Title', Title: 'Title', TypeAsString: 'Text', Hidden: false, ReadOnlyField: false }
      ] : [{ Id: listId, Title: 'Docs', BaseTemplate: 101 }, { Id: 'other', Title: 'List', BaseTemplate: 100 }],
      request: async path => {
        reads.push(path);
        return path.includes('/items?') ? { results: [{ Id: 5, Title: 'Old Title', FileRef: '/sites/test/Docs/Folder/Old.doc',
          File: { Length: '3', ETag: '"file"' }, __metadata: { etag: '"item"' } }] } :
          { BaseTemplate: 101, RootFolder: { ServerRelativeUrl: '/sites/test/Docs' } };
      },
      file: async (...args) => { download.push(args); return new Uint8Array([1, 2, 3]); }
    }, true);
    assert.strictEqual((await reader.lists()).length, 1);
    const page = await reader.page(listId); assert(reads.some(path => path.includes('FSObjType eq 0')));
    const incoming = load('existingListData').existingListImportSource(page.rows);
    assert.strictEqual(incoming.rows[0].FilePath, 'Folder/Old.doc'); assert.strictEqual(download.length, 0);
    const options = lib.defaultLibraryImportOptions(incoming); options.defaultMode = 'Generate';
    assert.strictEqual(lib.planLibraryImport(incoming, options, incoming.files)[0].path, 'Folder/Old.docx');
    await incoming.files[0].read(); assert.strictEqual(download.length, 1); assert.strictEqual(download[0][2], '"item"');
  });
  test('existing library original capture rejects source drift both before and after the binary download', async () => {
    const h = dataAdapterHarness(), prototype = Object.getPrototypeOf(h.s);
    const request = prototype.request, read = prototype.readLibraryFile, path = '/sites/test/Docs/Original.txt';
    try {
      for (const drift of ['none', 'before', 'after']) {
        let version = drift === 'before' ? '"changed"' : '"1"', downloads = 0;
        prototype.request = async () => ({ Id: 5, FileRef: path, File: { Length: '3' }, __metadata: { etag: version } });
        prototype.readLibraryFile = async () => {
          downloads++; if (drift === 'after') version = '"changed"'; return new Uint8Array([1, 2, 3]);
        };
        const reader = h.s.existingListReader(h.s.webUrl, true);
        const capture = () => reader.transport.file(listId, 5, '"1"', path, 3);
        if (drift === 'none') assert.deepStrictEqual(Array.from(await capture()), [1, 2, 3]);
        else await assert.rejects(capture, /Source document or metadata changed/);
        assert.strictEqual(downloads, drift === 'before' ? 0 : 1);
      }
    } finally { prototype.request = request; prototype.readLibraryFile = read; }
  });
  test('library deployment creates files before metadata with no overwrite, verifies content, then skips identical content', async () => {
    const value = await imported(), h = adapter(value);
    const plan = await h.s.reviewData(h.stored);
    assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n'));
    assert.strictEqual(plan.operations[0].action, 'Create'); assert(plan.operations[0].file.path.endsWith('Examples/Report.txt'));
    await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
    assert.strictEqual(h.uploads.length, 1); assert.strictEqual(h.writes.length, 1); assert.strictEqual(h.writes[0].method, 'MERGE');
    assert.strictEqual(h.items[listId][0].Code, 'US'); assert.strictEqual(h.s.lock, false);
    const again = await h.s.reviewData(h.stored); assert.strictEqual(again.operations[0].action, 'Skip');
    assert.strictEqual(h.uploads.length, 1);
  });
  test('create-only library deployment blocks existing changed bytes/metadata and never overwrites', async () => {
    for (const change of ['bytes', 'metadata']) {
      const value = await imported(), h = adapter(value);
      h.existing(change === 'bytes' ? new Uint8Array([9]) : value.uploads[0].bytes,
        change === 'metadata' ? { Title: 'User Changed Title' } : {});
      const plan = await h.s.reviewData(h.stored);
      assert(plan.blockers.some(blocker => /content differs|Metadata Only/.test(blocker)));
      assert.strictEqual(h.uploads.length, 0); assert.strictEqual(h.writes.length, 0);
    }
  });
  test('metadata-only import updates an existing unkeyed file with exact ETag and retains its real bytes', async () => {
    const value = await imported('Original.doc', 'Metadata'), h = adapter(value), bytes = new Uint8Array([1, 5, 9]);
    const path = h.existing(bytes, { Code: undefined, Title: 'Old Native Title' });
    const plan = await h.s.reviewData(h.stored);
    assert.strictEqual(plan.blockers.length, 0, plan.blockers.join('\n')); assert.strictEqual(plan.operations[0].action, 'Update');
    await h.s.deployData(h.stored, plan, false, plan.solution.name, () => {});
    assert.strictEqual(h.writes[0].etag, '"3"'); assert.strictEqual(h.uploads.length, 0);
    assert.strictEqual(h.files[path].bytes, bytes); assert.strictEqual(h.items[listId][0].Code, 'US');
    const absent = adapter(value); assert((await absent.s.reviewData(absent.stored)).blockers.some(blocker => blocker.includes('requires an existing')));
    const occupied = adapter(value); occupied.existing(bytes, { Code: 'ANOTHER-KEY' });
    assert((await occupied.s.reviewData(occupied.stored)).blockers.length > 0);
  });
  test('library drift, unsupported policies and uncertain metadata writes block safely and retain failed-run locks', async () => {
    const value = await imported(), h = adapter(value);
    const path = h.existing(value.uploads[0].bytes);
    const plan = await h.s.reviewData(h.stored); h.files[path].bytes = new Uint8Array([5]);
    await assert.rejects(() => h.s.deployData(h.stored, plan, false, plan.solution.name, () => {}), /changed|conflicts/);
    assert.strictEqual(h.uploads.length, 0); assert.strictEqual(h.writes.length, 0);
    for (const policy of ['ForceCheckout', 'EnableModeration', 'ContentTypesEnabled']) {
      const blocked = adapter(value); blocked.s.libraryTestPolicies = { [policy]: true };
      assert((await blocked.s.reviewData(blocked.stored)).blockers.some(blocker => blocker.includes('checkout')));
    }
    const failed = adapter(value); failed.s.failWrite = true;
    const approved = await failed.s.reviewData(failed.stored);
    await assert.rejects(() => failed.s.deployData(failed.stored, approved, false, approved.solution.name, () => {}), /lock retained/);
    assert.strictEqual(failed.uploads.length, 1); assert.strictEqual(failed.s.lock, true);
    assert.strictEqual(failed.reports[failed.reports.length - 1].operations[0].status, 'Uncertain');
    assert(failed.writes.every(write => write.method !== 'DELETE'));
  });
  test('library mapping UI exposes explicit file choices, a shared close icon and metadata preview without mutating drafts', () => {
    const base = definition(), incoming = source('Report.DOC'), before = JSON.stringify(base);
    const component = managerHarness(base), Dialog = load('components/DataImportDialog').DataImportDialog;
    const dialog = new Dialog({ solution: base, dataset: base.dataSets[0], source: incoming, fileName: 'sample.csv', replace: false,
      onImport: () => {}, onCancel: () => {}, renderButton: (...args) => component.button(...args) });
    dialog.state.library = { ...dialog.state.library, defaultMode: 'Generate' };
    assert.strictEqual(dialog.preview().error, '');
    const rendered = htmlOf(dialog.render());
    assert(rendered.includes('Report.docx')); assert(rendered.includes(uiStrings.LibraryFileMapping));
    assert(rendered.includes('sim-close-icon')); assert(rendered.includes(uiStrings.LibraryIncludeValues));
    assert.strictEqual(JSON.stringify(base), before);
    const upload = new Dialog({ ...dialog.props, source: source('Report.DOC', 'Upload') });
    assert(upload.preview().error.includes('legacy files are not'));
  });
  function nodes(element) {
    if (Array.isArray(element)) return element.reduce((all, child) => all.concat(nodes(child)), []);
    if (!element || !element.props) return [];
    return [element].concat(nodes(element.props.children));
  }
  function modeDialog(incoming) {
    const base = definition(), component = managerHarness(base), Dialog = load('components/DataImportDialog').DataImportDialog;
    const buttons = {};
    const dialog = new Dialog({ solution: base, dataset: base.dataSets[0], source: incoming, fileName: 'modes.csv', replace: false,
      readFile: async () => new Uint8Array([1]), onImport: () => {}, onCancel: () => {},
      renderButton: (label, icon, action, disabled) => {
        buttons[label] = disabled; return component.button(label, icon, action, disabled);
      } });
    dialog.setState = patch => { dialog.state = { ...dialog.state, ...patch }; };
    const controls = () => {
      const root = dialog.renderLibraryFiles(), all = nodes(root);
      const labeled = (label, type) => {
        const container = all.find(node => node.type === 'label' && [].concat(node.props.children).includes(label));
        assert(container, 'Missing label: ' + label);
        return nodes(container).find(node => node.type === type).props;
      };
      return { markup: htmlOf(root), path: labeled(uiStrings.LibraryDestinationPath, 'select'),
        mode: labeled(uiStrings.LibraryFileModeColumn, 'select'), source: labeled(uiStrings.LibrarySourceFile, 'select'),
        defaultMode: labeled(dialog.state.perRowFileMode ? uiStrings.LibraryDefaultFileMode : uiStrings.LibraryFileAction, 'select'),
        perRow: labeled(uiStrings.LibraryPerRowActions, 'input'), values: labeled(uiStrings.LibraryIncludeValues, 'input'),
        files: labeled(uiStrings.LibrarySelectFiles, 'input'), clearDisabled: buttons[uiStrings.LibraryClearFiles] };
    };
    return { dialog, controls };
  }
  test('single library modes disable irrelevant controls and retain selections when the mode changes', () => {
    const { dialog, controls } = modeDialog(source('Example.txt'));
    dialog.state.library = { ...dialog.state.library, modeColumn: '', sourceColumn: 'FilePath', includeValues: true };
    dialog.state.files = [{ path: 'Example.txt', size: 1, bytes: new Uint8Array([1]) }];
    for (const mode of ['Generate', 'Upload', 'Metadata', 'Generate']) {
      dialog.state.library = { ...dialog.state.library, defaultMode: mode };
      const current = controls();
      assert.strictEqual(current.path.disabled, false); assert.strictEqual(current.mode.disabled, true);
      assert.strictEqual(current.defaultMode.disabled, false);
      assert.strictEqual(current.source.disabled, mode !== 'Upload');
      assert.strictEqual(current.files.disabled, mode !== 'Upload');
      assert.strictEqual(current.clearDisabled, mode !== 'Upload');
      assert.strictEqual(current.values.disabled, mode !== 'Generate');
      assert.strictEqual(current.values.checked, true);
      assert.strictEqual(current.source.value, 'FilePath'); assert.strictEqual(dialog.state.files.length, 1);
      assert.strictEqual(current.markup.includes(uiStrings.LibraryGenerationHelp), mode === 'Generate');
      assert.strictEqual(current.markup.includes(uiStrings.LibraryMetadataModeHelp), mode === 'Metadata');
      assert.strictEqual(dialog.preview().error, '');
    }
  });
  test('mixed per-row modes enable all applicable controls even with missing files and only enable defaults for blank modes', () => {
    const incoming = data.parseDataImport('Code,Title,FilePath,FileMode\nGEN,Generated,One.txt,gEnErAtE\n' +
      'UP,Original,Two.txt,UPLOAD\nMETA,Existing,Three.txt,Metadata', true);
    const { dialog, controls } = modeDialog(incoming);
    controls().perRow.onChange({ currentTarget: { checked: true } });
    let current = controls();
    assert.strictEqual(current.defaultMode.disabled, true);
    assert.strictEqual(current.source.disabled, false); assert.strictEqual(current.files.disabled, false);
    assert.strictEqual(current.values.disabled, false); assert.strictEqual(current.clearDisabled, true);
    assert(current.markup.includes(uiStrings.LibraryMixedModesHelp));
    assert(dialog.preview().error.includes('Select exactly one supplied file'));
    dialog.state.files = [{ path: 'Two.txt', size: 1, bytes: new Uint8Array([1]) }];
    assert.strictEqual(dialog.preview().error, '');
    dialog.state.library = { ...dialog.state.library, modeColumn: '', defaultMode: 'Metadata' };
    current = controls(); assert.strictEqual(current.defaultMode.disabled, false);
    assert.strictEqual(current.source.disabled, true); assert.strictEqual(current.values.disabled, true);
    const blank = modeDialog(data.parseDataImport('Code,Title,FilePath,FileMode\nGEN,Generated,One.txt,Generate\n' +
      'META,Existing,Two.txt,', true));
    blank.controls().perRow.onChange({ currentTarget: { checked: true } });
    blank.dialog.state.library = { ...blank.dialog.state.library, defaultMode: 'Metadata' };
    current = blank.controls(); assert.strictEqual(current.defaultMode.disabled, false);
    assert.strictEqual(current.source.disabled, true); assert.strictEqual(current.values.disabled, false);
    assert(current.markup.includes(uiStrings.LibraryMetadataModeHelp));
  });
  test('mode-dependent controls remain correct while paths are invalid and invalid row modes remain explicit errors', () => {
    const broken = modeDialog(source('../Unsafe.txt', 'Generate'));
    broken.controls().defaultMode.onChange({ currentTarget: { value: 'Generate' } });
    let current = broken.controls();
    assert.strictEqual(current.source.disabled, true); assert.strictEqual(current.values.disabled, false);
    assert(broken.dialog.preview().error);
    const invalid = modeDialog(source('Sample.txt', 'Invalid'));
    invalid.controls().perRow.onChange({ currentTarget: { checked: true } });
    current = invalid.controls(); assert.strictEqual(current.mode.disabled, false);
    assert(invalid.dialog.preview().error.includes('File Mode must be'));
    invalid.dialog.state.library = { ...invalid.dialog.state.library, modeColumn: '', defaultMode: 'Generate' };
    assert.strictEqual(invalid.dialog.preview().error, '');
  });
  test('per-row actions stay disabled for Generate until explicitly enabled and turning them off clears their effect', () => {
    const incoming = data.parseDataImport('Code,Title,FilePath,FileMode\nGEN,Generated,One.txt,Generate\n' +
      'UP,Original,Two.txt,Upload', true);
    const { dialog, controls } = modeDialog(incoming);
    controls().defaultMode.onChange({ currentTarget: { value: 'Generate' } });
    let current = controls();
    assert.strictEqual(current.perRow.checked, false);
    assert.strictEqual(current.mode.disabled, true); assert.strictEqual(current.mode.value, '');
    assert.strictEqual(current.defaultMode.disabled, false); assert.strictEqual(current.defaultMode.value, 'Generate');
    assert.strictEqual(current.source.disabled, true); assert.strictEqual(current.files.disabled, true);
    assert(current.markup.includes(uiStrings.LibraryDetectedModeColumn));
    assert.strictEqual(dialog.preview().error, '');
    current.perRow.onChange({ currentTarget: { checked: true } });
    current = controls();
    assert.strictEqual(current.mode.disabled, false); assert.strictEqual(current.mode.value, 'FileMode');
    assert.strictEqual(current.files.disabled, false); assert.strictEqual(current.defaultMode.disabled, true);
    assert(dialog.preview().error.includes('Select exactly one supplied file'));
    current.perRow.onChange({ currentTarget: { checked: false } });
    current = controls();
    assert.strictEqual(current.mode.disabled, true); assert.strictEqual(current.mode.value, '');
    assert.strictEqual(current.defaultMode.disabled, false); assert.strictEqual(current.defaultMode.value, 'Generate');
    assert.strictEqual(dialog.preview().error, '');
    const custom = modeDialog(data.parseDataImport('Code,Title,FilePath,Action\nDOC,Example,Sample.txt,Generate', true));
    custom.controls().perRow.onChange({ currentTarget: { checked: true } });
    current = custom.controls(); assert.strictEqual(current.mode.disabled, false);
    current.mode.onChange({ currentTarget: { value: 'Action' } });
    assert.strictEqual(custom.dialog.preview().error, '');
  });
};

'use strict';
module.exports = ({ test, assert, load }) => {
  const generator = load('sampleFileGenerator');
  const JSZip = require('jszip');
  const DOMParser = require('@xmldom/xmldom').DOMParser;
  const path = require('path').posix;
  const text = bytes => Buffer.from(bytes).toString('utf8');
  async function rejected(promise, pattern) {
    let error;
    try { await promise; } catch (caught) { error = caught; }
    assert(error, 'Expected generation to reject');
    assert(pattern.test(error.message), error.message);
  }
  function parse(source) {
    const errors = [];
    const document = new DOMParser({ errorHandler: {
      warning: message => errors.push(message), error: message => errors.push(message), fatalError: message => errors.push(message)
    } }).parseFromString(source, 'application/xml');
    assert.deepStrictEqual(errors, []);
    assert(document.documentElement);
    return document;
  }
  async function inspectZip(bytes, expectedMain) {
    assert.strictEqual(Buffer.from(bytes).slice(0, 2).toString(), 'PK');
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const names = Object.keys(zip.files).sort();
    const documents = {};
    for (const name of names) {
      assert(!zip.files[name].dir, 'No implicit folders with nondeterministic dates');
      assert.strictEqual(zip.files[name].date.getUTCFullYear(), 2000);
      documents[name] = parse(await zip.file(name).async('string'));
      assert(!/macro|vba|externalLink/i.test(name));
    }
    const types = documents['[Content_Types].xml'];
    const overrides = types.getElementsByTagName('Override');
    for (let index = 0; index < overrides.length; index++) {
      assert(zip.file(overrides[index].getAttribute('PartName').slice(1)));
    }
    assert(Array.from(overrides).some(node => node.getAttribute('PartName') === '/' + expectedMain));
    for (const name of names.filter(entry => /\.rels$/.test(entry))) {
      const relationships = documents[name].getElementsByTagName('Relationship');
      const base = name === '_rels/.rels' ? '' : path.dirname(path.dirname(name));
      for (let index = 0; index < relationships.length; index++) {
        const node = relationships[index];
        assert(!node.getAttribute('TargetMode'));
        assert(zip.file(path.normalize(path.join(base, node.getAttribute('Target')))));
      }
    }
    return { zip, documents, names };
  }
  function nodesText(document, tag) {
    return Array.from(document.getElementsByTagName(tag)).map(node => node.textContent);
  }
  function inspectPdf(bytes) {
    const source = text(bytes);
    assert(source.startsWith('%PDF-1.4\n'));
    assert(/%%EOF\n$/.test(source));
    assert.strictEqual(Buffer.byteLength(source, 'ascii'), bytes.length);
    const start = /startxref\n(\d+)\n%%EOF/.exec(source);
    assert(start);
    const xref = Number(start[1]);
    assert.strictEqual(source.slice(xref, xref + 5), 'xref\n');
    const table = /^xref\n0 (\d+)\n([\s\S]*?)trailer\n/.exec(source.slice(xref));
    assert(table);
    const entries = table[2].trim().split('\n');
    assert.strictEqual(entries.length, Number(table[1]));
    assert.strictEqual(entries[0], '0000000000 65535 f ');
    for (let index = 1; index < entries.length; index++) {
      const offset = Number(entries[index].slice(0, 10));
      assert.strictEqual(source.slice(offset, offset + (index + ' 0 obj\n').length), index + ' 0 obj\n');
    }
    const objects = source.match(/\d+ 0 obj\n[\s\S]*?\nendobj\n/g);
    assert.strictEqual(objects.length, entries.length - 1);
    const count = Number(/\/Type \/Pages \/Count (\d+)/.exec(source)[1]);
    const pages = objects.filter(object => /\/Type \/Page /.test(object));
    const streams = objects.filter(object => /\nstream\n/.test(object));
    assert.strictEqual(pages.length, count);
    assert.strictEqual(streams.length, count);
    streams.forEach(object => {
      const content = /\/Length (\d+) >>\nstream\n([\s\S]*)endstream/.exec(object);
      assert.strictEqual(Number(content[1]), Buffer.byteLength(content[2], 'ascii'));
      assert(content[2].startsWith('BT\n'));
      assert(content[2].endsWith('\nET\n'));
      const lines = content[2].match(/^\((?:\\.|[^\\)])*\) Tj$/gm) || [];
      assert(lines.length <= 60);
      lines.forEach(line => {
        const decoded = line.slice(1, -4).replace(/\\([\\()])/g, '$1');
        assert(decoded.length <= 90);
      });
    });
    return { source, streams, count };
  }

  test('sample names modernize only final legacy extensions and retain safe case/path spelling', () => {
    for (const pair of [
      ['Folder/A.DOC', 'Folder/A.docx'], ['Folder/A.xLs', 'Folder/A.xlsx'],
      ['Doc.doc/Report.docx', 'Doc.doc/Report.docx'], ['Folder/A.PDF', 'Folder/A.PDF'],
      ['A.XLSX', 'A.XLSX'], ['A.TXT', 'A.TXT']
    ]) { assert.strictEqual(generator.modernSamplePath(pair[0]), pair[1]); }
    assert.strictEqual(generator.modernSamplePath('a'.repeat(123) + '.docx').length, 128);
    const path300 = 'a'.repeat(100) + '/' + 'b'.repeat(100) + '/' + 'c'.repeat(94) + '.txt';
    assert.strictEqual(path300.length, 300);
    assert.strictEqual(generator.modernSamplePath(path300), path300);
    assert.throws(() => generator.modernSamplePath(path300.replace(/\.txt$/, 'x.txt')), /safe|300/i);
    assert.throws(() => generator.modernSamplePath(path300.replace(/\.txt$/, '.doc')), /safe|300/i);
    assert.throws(() => generator.modernSamplePath('a'.repeat(124) + '.doc'), /safe|128/i);
    assert.throws(() => generator.modernSamplePath('a'.repeat(124) + '.docx'), /safe|128/i);
    // Namespace collision detection is the caller's responsibility, not a binary conversion.
    assert.strictEqual(generator.modernSamplePath('Same.doc'), generator.modernSamplePath('Same.docx'));
    assert.strictEqual(generator.modernSamplePath('Same.xls'), generator.modernSamplePath('Same.xlsx'));
  });

  test('sample paths reject unsafe names, reserved segments and unsupported formats without sanitizing', async () => {
    const invalid = ['', '/a.txt', '//server/a.txt', 'C:/a.txt', '../a.txt', 'x/../a.txt', './a.txt',
      'x//a.txt', 'x\\a.txt', 'a.txt/', ' a.txt', 'a.txt ', '.a.txt', 'a.txt.', 'x /a.txt', 'x./a.txt',
      '_vti_bin/a.txt', 'x/_VTI_hidden/a.txt', 'Forms/a.txt', 'x/fOrMs/a.txt', 'a%20b.txt', 'a?.txt',
      'a#b.txt', 'a:b.txt', 'a*b.txt', 'a"b.txt', 'a<b.txt', 'a>b.txt', 'a|b.txt', 'a\u0000.txt',
      'a\n.txt', 'a\u007f.txt', 'a', 'a.pptx', 'a.csv', 'a.xlsm', 'a.docm', 'a.doc.exe'];
    for (const name of invalid) {
      assert.throws(() => generator.modernSamplePath(name), undefined, name);
      await rejected(generator.generateSampleFile(name, {}, false), /safe|support|filename|path/i);
    }
  });

  test('TXT uses normalized basename and lossless UTF-8 Unicode, optional sorted values and normalized newlines', async () => {
    const bytes = await generator.generateSampleFile('Folder/日本😀.txt', { Z: 'last', A: ' café 😀\r\nline\rtwo\t ' }, true);
    assert.strictEqual(text(bytes), '日本😀.txt\nGenerated Sample Document\n\nA:  café 😀\nline\ntwo\t \nZ: last\n');
    const omitted = text(await generator.generateSampleFile('Folder/name.txt', { Secret: 'DO-NOT-INCLUDE' }, false));
    assert.strictEqual(omitted, 'name.txt\nGenerated Sample Document\n\n');
  });

  test('DOCX is a complete minimal OpenXML package with escaped Unicode text and real paragraph/tab breaks', async () => {
    const bytes = await generator.generateSampleFile('Folder/日本.doc', {
      '<Label&>': ' "<value>\' & 😀\nNext\tPart ', Formula: '=1+2'
    }, true);
    const result = await inspectZip(bytes, 'word/document.xml');
    assert.deepStrictEqual(result.names, ['[Content_Types].xml', '_rels/.rels', 'word/document.xml']);
    const document = result.documents['word/document.xml'];
    const paragraphs = nodesText(document, 'w:p');
    assert.strictEqual(paragraphs[0], '日本.docx');
    assert.strictEqual(paragraphs[1], 'Generated Sample Document');
    assert(paragraphs.includes('<Label&>:  "<value>\' & 😀'));
    assert(paragraphs.includes('NextPart '));
    assert(paragraphs.includes('Formula: =1+2'));
    assert.strictEqual(document.getElementsByTagName('w:tab').length, 1);
    assert.strictEqual(document.getElementsByTagName('w:sectPr').length, 1);
    const raw = await result.zip.file('word/document.xml').async('string');
    assert(raw.includes('&lt;Label&amp;&gt;'));
    assert(raw.includes('&quot;') && raw.includes('&apos;'));
    assert(!raw.includes('<value>'));
    const omitted = await inspectZip(await generator.generateSampleFile('safe.docx', { Secret: 'PRIVATE' }, false), 'word/document.xml');
    assert(!nodesText(omitted.documents['word/document.xml'], 'w:t').join('').includes('PRIVATE'));
  });

  test('XLSX uses related worksheets and literal inline strings, preserving formulas and Excel escape sequences as text', async () => {
    const result = await inspectZip(await generator.generateSampleFile('Folder/Book.XLS', {
      '=SUM(A1:A2)': '+1', '@Label': '-1', Escape: '_x0041_ _X000D_ & <日本😀> "\''
    }, true), 'xl/workbook.xml');
    assert.deepStrictEqual(result.names, ['[Content_Types].xml', '_rels/.rels',
      'xl/_rels/workbook.xml.rels', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
    const sheet = result.documents['xl/worksheets/sheet1.xml'];
    const cells = Array.from(sheet.getElementsByTagName('c'));
    assert(cells.every(cell => cell.getAttribute('t') === 'inlineStr'));
    assert.strictEqual(sheet.getElementsByTagName('f').length, 0);
    const contents = nodesText(sheet, 't');
    assert.strictEqual(contents[0], 'Book.xlsx');
    assert.strictEqual(contents[1], 'Generated Sample Document');
    assert(contents.includes('=SUM(A1:A2): +1'));
    assert(contents.includes('@Label: -1'));
    assert(contents.includes('Escape: _x005F_x0041_ _x005F_X000D_ & <日本😀> "\''));
    assert.strictEqual(result.documents['xl/workbook.xml'].getElementsByTagName('sheet')[0].getAttribute('r:id'), 'rId1');
  });

  test('sample generation rejects invalid XML controls and malformed Unicode in included names, labels and values', async () => {
    for (const invalid of ['\u0000', '\u0001', '\u000b', '\u000c', '\u001f', '\ufffe', '\uffff', '\ud800', '\udc00', '\ud800A']) {
      for (const extension of ['docx', 'xlsx', 'pdf', 'txt']) {
        await rejected(generator.generateSampleFile('file.' + extension, { Field: invalid }, true), /XML|Unicode/i);
        const values = {}; values[invalid] = 'value';
        await rejected(generator.generateSampleFile('file.' + extension, values, true), /XML|Unicode/i);
      }
    }
    for (const invalid of ['\ufffe', '\uffff', '\ud800', '\udc00']) {
      assert.throws(() => generator.modernSamplePath('file' + invalid + '.txt'), /XML|Unicode/i);
    }
    await rejected(generator.generateSampleFile('file.txt', { Field: 42 }, true), /string/i);
    await rejected(generator.generateSampleFile('file.txt', undefined, true), /object/i);
    assert(text(await generator.generateSampleFile('file.txt', { Field: '\u0000' }, false)).includes('Generated Sample Document'));
  });

  test('sample output has an explicit content bound and XLSX enforces its per-cell text limit without truncation', async () => {
    const allowed = 'v'.repeat(32764); // "A: " brings the complete cell to 32,767.
    const zip = await inspectZip(await generator.generateSampleFile('file.xlsx', { A: allowed }, true), 'xl/workbook.xml');
    assert(nodesText(zip.documents['xl/worksheets/sheet1.xml'], 't').includes('A: ' + allowed));
    await rejected(generator.generateSampleFile('file.xlsx', { A: allowed + 'v' }, true), /32,767/);
    for (const extension of ['docx', 'xlsx', 'pdf', 'txt']) {
      await rejected(generator.generateSampleFile('file.' + extension, { A: 'v'.repeat(200000) }, true), /200,000/);
    }
    const source = 'v'.repeat(100000) + '\nEND-OF-CONTENT';
    const doc = await inspectZip(await generator.generateSampleFile('file.docx', { A: source }, true), 'word/document.xml');
    assert(nodesText(doc.documents['word/document.xml'], 'w:t').includes('A: ' + 'v'.repeat(100000)));
    assert(nodesText(doc.documents['word/document.xml'], 'w:t').includes('END-OF-CONTENT'));
    assert(text(await generator.generateSampleFile('file.txt', { A: source }, true)).endsWith('END-OF-CONTENT\n'));
  });

  test('PDF has byte-correct xref/stream lengths, safe literal escaping, and complete bounded wrapping/pagination', async () => {
    const value = 'A'.repeat(181) + '\n' + Array.from({ length: 130 }, (_, index) => 'Line ' + index).join('\n') + '\nEND(\\)MARKER';
    const result = inspectPdf(await generator.generateSampleFile('Folder/Sample.pdf', { Field: value }, true));
    assert(result.count >= 3);
    assert(result.source.includes('(Sample.pdf) Tj'));
    assert(result.source.includes('(Generated Sample Document) Tj'));
    assert(!result.source.includes('Folder/'));
    assert(result.source.includes('(END\\(\\\\\\)MARKER) Tj'));
    const recovered = [];
    result.streams.forEach(object => {
      const lines = object.match(/^\((?:\\.|[^\\)])*\) Tj$/gm) || [];
      lines.forEach(line => recovered.push(line.slice(1, -4).replace(/\\([\\()])/g, '$1')));
    });
    assert.strictEqual(recovered.slice(3).join(''), ('Field: ' + value).replace(/\n/g, ''));
    assert(!result.source.includes('/JavaScript') && !result.source.includes('/OpenAction'));
    await rejected(generator.generateSampleFile('日本.pdf', {}, false), /ASCII.*DOCX/i);
    await rejected(generator.generateSampleFile('file.pdf', { Field: 'café 😀' }, true), /ASCII.*DOCX/i);
    inspectPdf(await generator.generateSampleFile('file.pdf', { Field: 'café' }, false));
  });

  test('all sample formats have deterministic bytes independent of label insertion order or legacy extension aliases', async () => {
    for (const extension of ['docx', 'xlsx', 'pdf', 'txt']) {
      const first = await generator.generateSampleFile('folder/file.' + extension, { Z: 'last', A: 'first' }, true);
      const second = await generator.generateSampleFile('folder/file.' + extension, { A: 'first', Z: 'last' }, true);
      assert(Buffer.from(first).equals(Buffer.from(second)), extension);
    }
    for (const pair of [['doc', 'docx'], ['xls', 'xlsx']]) {
      assert(Buffer.from(await generator.generateSampleFile('file.' + pair[0], {}, false))
        .equals(Buffer.from(await generator.generateSampleFile('file.' + pair[1], {}, false))));
    }
  });
};
